import os
import io
import json
from typing import Dict, Any, List, Optional
from fastapi import FastAPI, UploadFile, File, Form, HTTPException, Query, Request
from fastapi.responses import HTMLResponse, JSONResponse, FileResponse, StreamingResponse
from fastapi.staticfiles import StaticFiles
from fastapi.middleware.cors import CORSMiddleware
from pydantic import BaseModel
from pathlib import Path

from config import FRONTEND_DIR, DATA_DIR, UPLOADS_DIR, EXPORTS_DIR, HISTORIAL_DIR
from lector_fuentes import LectorFuentesKPIs
from motor_cruce_360 import MotorCruce360
from despacho_BonusEngine import DespachadorBonusEngine
from ia_asistente import AsistenteIA
from historial_BonusEngine import HistorialBonusEngineManager
from conciliador_360 import Conciliador360Manager

app = FastAPI(title="AXIOMA 2.0 Enterprise Suite", version="2.2.0")

app.add_middleware(
    CORSMiddleware,
    allow_origins=["*"],
    allow_credentials=True,
    allow_methods=["*"],
    allow_headers=["*"],
)


@app.middleware("http")
async def disable_static_cache(request: Request, call_next):
    response = await call_next(request)
    if request.url.path.startswith("/static/") or request.url.path == "/":
        response.headers["Cache-Control"] = "no-store, no-cache, must-revalidate, max-age=0"
    return response

# Montar estáticos
static_dir = FRONTEND_DIR / "static"
static_dir.mkdir(parents=True, exist_ok=True)
app.mount("/static", StaticFiles(directory=str(static_dir)), name="static")

# Motores principales
historial_mgr = HistorialBonusEngineManager()
conciliador_mgr = Conciliador360Manager()
motor_cruce = MotorCruce360()
asistente_ia = AsistenteIA()

# Estado en memoria para módulo de Plantilla 4 / Modelos
ESTADO_ACTUAL: Dict[str, Any] = {
    "fuente_cargada": False,
    "nombre_fuente": "Ninguna",
    "resultados": None,
    "paquetes_export": None,
    "archivos_rutas": None,
}


@app.get("/", response_class=HTMLResponse)
def index_page():
    template_path = FRONTEND_DIR / "templates" / "index.html"
    if not template_path.exists():
        return HTMLResponse("<h2>AXIOMA 2.0 Iniciando... Falta plantilla HTML</h2>")
    with open(template_path, "r", encoding="utf-8") as f:
        return HTMLResponse(f.read())


# =============================================================================
# MÓDULO PRINCIPAL: HISTORIAL ORGANIZADO DE BonusEngine (.CSV)
# =============================================================================

@app.get("/api/historial/cortes")
def listar_cortes_historial():
    """Lista todos los cortes/periodos cargados en SQLite."""
    cortes = historial_mgr.listar_cortes()
    return {"total": len(cortes), "cortes": cortes}


@app.post("/api/historial/cargar-csv")
async def cargar_csv_historial(
    file: UploadFile = File(...),
    nombre_corte: Optional[str] = Form(None),
):
    """Carga un CSV oficial de BonusEngine y lo guarda como un nuevo corte en el Historial."""
    content = await file.read()
    if not content:
        raise HTTPException(status_code=400, detail="El archivo está vacío.")

    # Guardar copia física en data/historial
    safe_name = Path(file.filename).name
    dest = HISTORIAL_DIR / safe_name
    with open(dest, "wb") as f:
        f.write(content)

    try:
        res = historial_mgr.cargar_csv(content, archivo_nombre=safe_name, nombre_corte=nombre_corte)
        return res
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando CSV: {str(e)}")


@app.delete("/api/historial/cortes/{corte_id}")
def eliminar_corte_historial(corte_id: int):
    ok = historial_mgr.eliminar_corte(corte_id)
    if not ok:
        raise HTTPException(status_code=404, detail="Corte no encontrado.")
    return {"exito": True, "corte_id": corte_id}


@app.get("/api/historial/{corte_id}/filtros")
def obtener_filtros_historial(
    corte_id: int,
    director: Optional[str] = None,
    accm: Optional[str] = None,
    supervisor: Optional[str] = None,
    lob: Optional[str] = None,
):
    """Retorna opciones de filtros en cascada para el corte seleccionado."""
    return historial_mgr.obtener_filtros_disponibles(
        corte_id=corte_id,
        director=director,
        accm=accm,
        supervisor=supervisor,
        lob=lob,
    )


@app.get("/api/historial/{corte_id}/agentes")
def consultar_agentes_historial(
    corte_id: int,
    director: Optional[str] = None,
    accm: Optional[str] = None,
    supervisor: Optional[str] = None,
    lob: Optional[str] = None,
    sublob: Optional[str] = None,
    tenure: Optional[str] = None,
    site: Optional[str] = None,
    estado_revision: Optional[str] = None,
    llave_estado: Optional[str] = None,
    buscar: Optional[str] = None,
):
    """Vista consolidada: 1 fila por colaborador + totales dinámicos según filtros."""
    return historial_mgr.consultar_agentes_consolidados(
        corte_id=corte_id,
        director=director,
        accm=accm,
        supervisor=supervisor,
        lob=lob,
        sublob=sublob,
        tenure=tenure,
        site=site,
        estado_revision=estado_revision,
        llave_estado=llave_estado,
        buscar=buscar,
    )


@app.get("/api/historial/{corte_id}/agente/{ccms_id}")
def obtener_ficha_agente_historial(
    corte_id: int,
    ccms_id: str,
    lob: Optional[str] = None,
    sublob: Optional[str] = None,
):
    """Ficha 360° individual con desglose por las 6 categorías de BonusEngine."""
    ficha = historial_mgr.obtener_ficha_agente(corte_id, ccms_id, lob=lob, sublob=sublob)
    if not ficha:
        raise HTTPException(status_code=404, detail=f"Agente {ccms_id} no encontrado en este corte.")
    return ficha


class ValidacionRequest(BaseModel):
    employee_ccms_id: str
    lob: str
    sublob: str
    estado: str  # CONFORME | OBJECION | PENDIENTE
    comentario: Optional[str] = ""
    revisor: Optional[str] = "Operación"


@app.post("/api/historial/{corte_id}/validacion")
def guardar_validacion_agente(corte_id: int, req: ValidacionRequest):
    """Permite marcar un agente como Conforme o reportar una Objeción/Novedad."""
    try:
        return historial_mgr.guardar_validacion(
            corte_id=corte_id,
            ccms_id=req.employee_ccms_id,
            lob=req.lob,
            sublob=req.sublob,
            estado=req.estado,
            comentario=req.comentario or "",
            revisor=req.revisor or "Operación",
        )
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))


@app.get("/api/historial/{corte_id}/validaciones")
def listar_validaciones_corte(corte_id: int):
    """Bandeja de todas las revisiones y objeciones registradas en el corte."""
    items = historial_mgr.listar_validaciones(corte_id)
    return {"total": len(items), "validaciones": items}


@app.get("/api/historial/{corte_id}/resumen")
def obtener_resumen_gerencial(
    corte_id: int,
    agrupar_por: str = Query("lob", pattern="^(lob|sublob|supervisor|accm|director|site|ceco)$"),
    director: Optional[str] = None,
    accm: Optional[str] = None,
    supervisor: Optional[str] = None,
    lob: Optional[str] = None,
):
    """Resumen gerencial agrupado dinámicamente por LOB, SubLOB, Supervisor, ACCM, Site o CeCo."""
    grupos = historial_mgr.obtener_resumen_agrupado(
        corte_id=corte_id,
        agrupar_por=agrupar_por,
        director=director,
        accm=accm,
        supervisor=supervisor,
        lob=lob,
    )
    return {"agrupar_por": agrupar_por, "total_grupos": len(grupos), "grupos": grupos}


@app.get("/api/historial/{corte_id}/modelos-aplicados")
def obtener_modelos_aplicados_historial(
    corte_id: int,
    director: Optional[str] = None,
    accm: Optional[str] = None,
    supervisor: Optional[str] = None,
    lob: Optional[str] = None,
    sublob: Optional[str] = None,
    tenure: Optional[str] = None,
):
    """Retorna el/los Modelo(s) de Bonificación aplicados para el Supervisor, LOB o SubLOB seleccionado."""
    return historial_mgr.obtener_modelos_aplicados(
        corte_id=corte_id,
        director=director,
        accm=accm,
        supervisor=supervisor,
        lob=lob,
        sublob=sublob,
        tenure=tenure,
    )


@app.get("/api/historial/{corte_id}/exportar-excel")
def exportar_excel_historial(
    corte_id: int,
    director: Optional[str] = None,
    accm: Optional[str] = None,
    supervisor: Optional[str] = None,
    lob: Optional[str] = None,
    sublob: Optional[str] = None,
    tenure: Optional[str] = None,
    site: Optional[str] = None,
    estado_revision: Optional[str] = None,
    llave_estado: Optional[str] = None,
    buscar: Optional[str] = None,
):
    """Descarga Excel corporativo organizado (Consolidado + Detalle KPIs) respetando los filtros activos."""
    xlsx_bytes = historial_mgr.exportar_excel_organizado(
        corte_id=corte_id,
        director=director,
        accm=accm,
        supervisor=supervisor,
        lob=lob,
        sublob=sublob,
        tenure=tenure,
        site=site,
        estado_revision=estado_revision,
        llave_estado=llave_estado,
        buscar=buscar,
    )
    filename = f"Historial_BonusEngine_Corte_{corte_id}.xlsx"
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": f'attachment; filename="{filename}"'},
    )


# =============================================================================
# MÓDULO AXIOMA: CARGA DE PLANTILLAS DE MODELOS (.TXT / CONSOLIDADO) & KPIS
# =============================================================================

@app.post("/api/modelos/cargar-plantillas")
async def cargar_plantillas_modelos(files: List[UploadFile] = File(...)):
    """Sube 1 o múltiples plantillas de modelos AXIOMA (.txt o Consolidado_Modelos_*.txt)."""
    resultados = []
    total_modelos = 0
    errores = []

    for f in files:
        content = await f.read()
        try:
            r = historial_mgr.cargar_plantilla_modelo_txt(content, archivo_nombre=Path(f.filename).name)
            resultados.append(r)
            total_modelos += r["modelos_guardados"]
        except Exception as e:
            errores.append({"archivo": f.filename, "error": str(e)})

    if total_modelos == 0 and errores:
        raise HTTPException(status_code=400, detail=errores[0]["error"])

    return {
        "exito": True,
        "total_archivos": len(resultados),
        "total_modelos_guardados": total_modelos,
        "detalles": resultados,
        "errores": errores,
    }


@app.get("/api/modelos/catalogo")
def listar_catalogo_modelos():
    """Lista todas las plantillas de modelos cargadas en AXIOMA 2.0."""
    modelos = historial_mgr.listar_modelos_axioma()
    return {"total": len(modelos), "modelos": modelos}


@app.delete("/api/modelos/{modelo_id}")
def eliminar_modelo_catalogo(modelo_id: int):
    ok = historial_mgr.eliminar_modelo_axioma(modelo_id)
    if not ok:
        raise HTTPException(status_code=404, detail="Modelo no encontrado.")
    return {"exito": True, "modelo_id": modelo_id}


@app.post("/api/fuente/cargar-archivo")
async def cargar_archivo_fuente(file: UploadFile = File(...)):
    """Carga archivo de Plantilla 4 (.txt, .xlsx, .xlsm, .xlsb, .csv) y ejecuta el Cruce 360°."""
    ext = Path(file.filename).suffix.lower()
    save_path = UPLOADS_DIR / file.filename
    content = await file.read()
    with open(save_path, "wb") as f:
        f.write(content)

    if ext in [".xlsx", ".xlsm", ".xlsb"]:
        fuente = LectorFuentesKPIs.leer_excel(save_path)
    else:
        fuente = LectorFuentesKPIs.leer_plantilla_4_archivo(save_path)

    if not fuente.get("exito"):
        raise HTTPException(status_code=400, detail=fuente.get("error", "Formato de archivo no soportado"))

    resultados = motor_cruce.procesar_fuente_y_cruzar(fuente)

    ESTADO_ACTUAL["fuente_cargada"] = True
    ESTADO_ACTUAL["nombre_fuente"] = file.filename
    ESTADO_ACTUAL["resultados"] = resultados
    ESTADO_ACTUAL["paquetes_export"] = None
    ESTADO_ACTUAL["archivos_rutas"] = None

    return {
        "exito": True,
        "mensaje": f"Archivo '{file.filename}' procesado exitosamente.",
        "resumen": {
            "total_agentes": resultados.get("total_agentes"),
            "agentes_con_bono": resultados.get("agentes_con_bono"),
            "agentes_en_roster": resultados.get("agentes_en_roster"),
            "monto_total": resultados.get("monto_total_liquidado"),
        },
    }


class IngestaTextoRequest(BaseModel):
    texto: str
    nombre_referencia: Optional[str] = "Pegado_Query_SQL"


@app.post("/api/fuente/parsear-texto")
def parsear_texto_kpis(req: IngestaTextoRequest):
    if not req.texto.strip():
        raise HTTPException(status_code=400, detail="El texto está vacío.")

    fuente = LectorFuentesKPIs.parsear_texto(req.texto)
    if not fuente.get("exito"):
        raise HTTPException(status_code=400, detail=fuente.get("error", "Error al procesar el texto tabulado."))

    resultados = motor_cruce.procesar_fuente_y_cruzar(fuente)

    ESTADO_ACTUAL["fuente_cargada"] = True
    ESTADO_ACTUAL["nombre_fuente"] = req.nombre_referencia
    ESTADO_ACTUAL["resultados"] = resultados
    ESTADO_ACTUAL["paquetes_export"] = None
    ESTADO_ACTUAL["archivos_rutas"] = None

    return {
        "exito": True,
        "mensaje": "Texto de Query/Plantilla 4 procesado correctamente.",
        "resumen": {
            "total_agentes": resultados.get("total_agentes"),
            "agentes_con_bono": resultados.get("agentes_con_bono"),
            "agentes_en_roster": resultados.get("agentes_en_roster"),
            "monto_total": resultados.get("monto_total_liquidado"),
        },
    }


@app.get("/api/liquidacion/resumen")
def obtener_resumen_liquidacion():
    if not ESTADO_ACTUAL["fuente_cargada"] or not ESTADO_ACTUAL["resultados"]:
        return {"fuente_cargada": False, "resumen": {}}
    res = ESTADO_ACTUAL["resultados"]
    return {
        "fuente_cargada": True,
        "nombre_fuente": ESTADO_ACTUAL["nombre_fuente"],
        "total_agentes": res.get("total_agentes", 0),
        "agentes_con_bono": res.get("agentes_con_bono", 0),
        "agentes_sin_bono": res.get("agentes_sin_bono", 0),
        "agentes_en_roster": res.get("agentes_en_roster", 0),
        "agentes_fuera_roster": res.get("agentes_fuera_roster", 0),
        "monto_total_liquidado": res.get("monto_total_liquidado", 0),
        "promedio_bono": res.get("promedio_bono", 0),
    }


@app.post("/api/despacho/generar-paquetes")
def generar_paquetes_despacho(periodo_inicio: str = "2026-10-01", periodo_fin: str = "2026-10-31"):
    if not ESTADO_ACTUAL["resultados"]:
        raise HTTPException(status_code=400, detail="Primero debes cargar una Plantilla 4 o Query en la pestaña Modelos.")
    paquetes = DespachadorBonusEngine.generar_paquetes(ESTADO_ACTUAL["resultados"], periodo_inicio, periodo_fin)
    prefijo = ESTADO_ACTUAL["nombre_fuente"].replace(".xlsx", "").replace(".txt", "").replace(" ", "_")
    rutas = DespachadorBonusEngine.exportar_archivos_planos(paquetes, prefijo)
    ESTADO_ACTUAL["paquetes_export"] = paquetes
    ESTADO_ACTUAL["archivos_rutas"] = rutas
    return {
        "exito": True,
        "mensaje": "Los 4 Paquetes BonusEngine se han generado con éxito.",
        "archivos": rutas,
        "estadisticas": {
            "total_modelos_01": len(paquetes["df_01"]),
            "total_modificadores_02": len(paquetes["df_02"]),
            "total_jerarquia_03": len(paquetes["df_03"]),
            "total_kpis_04": len(paquetes["df_04"]),
        },
    }


@app.get("/api/despacho/descargar-zip")
def descargar_zip_consolidado():
    rutas = ESTADO_ACTUAL.get("archivos_rutas")
    if not rutas or not os.path.exists(rutas.get("zip", "")):
        raise HTTPException(status_code=404, detail="No se ha generado el archivo ZIP aún.")
    return FileResponse(rutas["zip"], media_type="application/zip", filename=os.path.basename(rutas["zip"]))


@app.post("/api/ia/diagnosticar")
def diagnosticar_con_ia():
    if not ESTADO_ACTUAL["resultados"]:
        raise HTTPException(status_code=400, detail="Carga primero una fuente en Modelos/Plantilla 4 para diagnosticar.")
    return asistente_ia.diagnosticar_liquidacion(ESTADO_ACTUAL["resultados"])


@app.post("/api/roster/sincronizar")
def sincronizar_roster():
    return motor_cruce.novedades.sincronizar_endpoint_agentes()


# =============================================================================
# MÓDULOS 2 & 3 + CONCILIACIÓN TRIANGULAR (4 IMPORTS ↔ EXCEL PB ↔ CONSOLIDADO)
# =============================================================================

@app.post("/api/imports/cargar-lote")
async def cargar_lote_4_imports(
    files: List[UploadFile] = File(...),
    nombre_lote: Optional[str] = Form(None),
    lote_id_existente: Optional[int] = Form(None),
):
    """Sube de 1 a N archivos (o carpeta completa) de los 4 Imports (01-04). Soporta modo acumulativo."""
    archivos = []
    for f in files:
        content = await f.read()
        archivos.append((f.filename or "archivo.txt", content))
    try:
        return conciliador_mgr.cargar_lote_imports(
            archivos,
            nombre_lote=nombre_lote,
            lote_id_existente=lote_id_existente,
        )
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando Imports: {str(e)}")


@app.get("/api/imports/lotes")
def listar_lotes_4_imports():
    lotes = conciliador_mgr.listar_lotes_imports()
    return {"total": len(lotes), "lotes": lotes}


@app.delete("/api/imports/lotes/{lote_id}")
def eliminar_lote_4_imports(lote_id: int):
    if not conciliador_mgr.eliminar_lote_imports(lote_id):
        raise HTTPException(status_code=404, detail="Lote no encontrado.")
    return {"exito": True, "lote_id": lote_id}


@app.post("/api/pb/cargar-excel")
async def cargar_plantilla_excel_pb(
    files: List[UploadFile] = File(...),
    nombre_carga: Optional[str] = Form(None),
    carga_pb_id_existente: Optional[int] = Form(None),
):
    """Sube 1 o MÚLTIPLES plantillas Excel PB (.xlsx, .xlsm, .xlsb) o carpeta completa. Soporta modo acumulativo."""
    archivos = []
    for f in files:
        content = await f.read()
        archivos.append((f.filename or "plantilla.xlsx", content))
    try:
        return conciliador_mgr.cargar_multiples_pb(
            archivos,
            nombre_carga=nombre_carga,
            carga_pb_id_existente=carga_pb_id_existente,
        )
    except ValueError as ve:
        raise HTTPException(status_code=400, detail=str(ve))
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"Error procesando Excel PB: {str(e)}")


@app.get("/api/pb/cargas")
def listar_cargas_excel_pb():
    cargas = conciliador_mgr.listar_cargas_pb()
    return {"total": len(cargas), "cargas": cargas}


@app.delete("/api/pb/cargas/{carga_id}")
def eliminar_carga_excel_pb(carga_id: int):
    if not conciliador_mgr.eliminar_carga_pb(carga_id):
        raise HTTPException(status_code=404, detail="Carga PB no encontrada.")
    return {"exito": True, "carga_pb_id": carga_id}


@app.get("/api/conciliacion/match")
def ejecutar_match_3_vias(
    corte_id: Optional[int] = None,
    import_lote_id: Optional[int] = None,
    carga_pb_id: Optional[int] = None,
    solo_alcance_pb: bool = True,
    ocultar_bono_cero: bool = True,
    estado_filtro: Optional[str] = None,
    buscar: Optional[str] = None,
):
    """Cruza Consolidado BonusEngine ↔ 4 Imports ↔ Plantilla Excel PB por CcmsID y KPI."""
    return conciliador_mgr.ejecutar_match_triangular(
        corte_id=corte_id,
        import_lote_id=import_lote_id,
        carga_pb_id=carga_pb_id,
        solo_alcance_pb=solo_alcance_pb,
        ocultar_bono_cero=ocultar_bono_cero,
        estado_filtro=estado_filtro,
        buscar=buscar,
    )


@app.get("/api/conciliacion/exportar-excel")
def exportar_excel_match_3_vias(
    corte_id: Optional[int] = None,
    import_lote_id: Optional[int] = None,
    carga_pb_id: Optional[int] = None,
    solo_alcance_pb: bool = True,
    ocultar_bono_cero: bool = True,
):
    xlsx_bytes = conciliador_mgr.exportar_excel_conciliacion(
        corte_id=corte_id,
        import_lote_id=import_lote_id,
        carga_pb_id=carga_pb_id,
        solo_alcance_pb=solo_alcance_pb,
        ocultar_bono_cero=ocultar_bono_cero,
    )
    return StreamingResponse(
        io.BytesIO(xlsx_bytes),
        media_type="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        headers={"Content-Disposition": 'attachment; filename="Conciliacion_3_Vias_AXIOMA.xlsx"'},
    )


if __name__ == "__main__":
    import uvicorn
    uvicorn.run("app:app", host="127.0.0.1", port=8000, reload=True)

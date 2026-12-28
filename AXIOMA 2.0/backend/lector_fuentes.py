import io
import os
import re
import pandas as pd
from typing import Dict, Any, List, Tuple, Optional
from pathlib import Path

def limpiar_id(val: Any) -> str:
    """Limpia identificadores CCMS / BMS para asegurar formato string sin decimales."""
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"\s+", "", s)
    return s

def limpiar_score(val: Any) -> float:
    """Convierte cadenas con comas, porcentajes o formatos numéricos a float estándar."""
    if val is None or pd.isna(val):
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("%", "").replace("$", "").replace(" ", "")
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    elif "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except:
        return 0.0

class LectorFuentesKPIs:
    """
    Lector Universal para AXIOMA 2.0:
    Ingesta Plantilla 4 (04-Kpi Agentes), Querys SQL directas, Excels PB o Pegado Masivo (Ctrl+V).
    """

    @staticmethod
    def leer_plantilla_4_archivo(ruta_o_buffer: Any) -> Dict[str, Any]:
        """Lee un archivo 04-Kpi Agentes (.txt o .tsv o .csv)."""
        if isinstance(ruta_o_buffer, (str, Path)):
            with open(ruta_o_buffer, "r", encoding="utf-8-sig", errors="replace") as f:
                contenido = f.read()
        elif hasattr(ruta_o_buffer, "read"):
            contenido = ruta_o_buffer.read()
            if isinstance(contenido, bytes):
                contenido = contenido.decode("utf-8-sig", errors="replace")
        else:
            contenido = str(ruta_o_buffer)

        return LectorFuentesKPIs.parsear_texto(contenido)

    @staticmethod
    def parsear_texto(contenido: str) -> Dict[str, Any]:
        """Interpreta texto delimitado por tabuladores (Excel/SQL Ctrl+V) o comas/punto y coma."""
        lineas = [l for l in contenido.strip().splitlines() if l.strip()]
        if not lineas:
            return {"error": "El contenido está vacío", "agentes": {}, "kpis_detectados": []}

        primera_linea = lineas[0]
        delimitador = "\t" if "\t" in primera_linea else (";" if ";" in primera_linea else ",")

        try:
            df = pd.read_csv(io.StringIO(contenido), sep=delimitador, dtype=str)
        except Exception as e:
            return {"error": f"Error al parsear estructura tabular: {str(e)}", "agentes": {}, "kpis_detectados": []}

        return LectorFuentesKPIs.procesar_dataframe(df)

    @staticmethod
    def leer_excel(ruta_o_buffer: Any, hoja_preferida: Optional[str] = None) -> Dict[str, Any]:
        """Lee archivo Excel (.xlsx, .xlsm, .xlsb) buscando automáticamente la hoja y cabecera de KPIs."""
        try:
            excel = pd.ExcelFile(ruta_o_buffer)
            sheets = excel.sheet_names

            candidatos = []
            if hoja_preferida and hoja_preferida in sheets:
                candidatos.append(hoja_preferida)
            
            for p in ["Import_KPIS", "Import_KPIs", "Import", "KPIs", "Kpis", "04-Kpi", "Data", "PB"]:
                for s in sheets:
                    if p.lower() in s.lower() and s not in candidatos:
                        candidatos.append(s)
            
            for s in sheets:
                if s not in candidatos:
                    candidatos.append(s)

            mejor_resultado = None

            for s_name in candidatos:
                raw_head = pd.read_excel(excel, sheet_name=s_name, header=None, nrows=15)
                header_idx = 0
                encontrado = False

                for idx, row in raw_head.iterrows():
                    vals = [str(x).lower().strip() for x in row.values if pd.notna(x)]
                    if any("ccms" in v or "idbms" in v or "kpiname" in v for v in vals):
                        header_idx = idx
                        encontrado = True
                        break

                if encontrado:
                    df = pd.read_excel(excel, sheet_name=s_name, header=header_idx, dtype=str)
                    res = LectorFuentesKPIs.procesar_dataframe(df)
                    if res.get("exito") and res.get("total_agentes", 0) > 0:
                        res["hoja_origen"] = s_name
                        return res
                    elif not mejor_resultado or res.get("total_agentes", 0) > mejor_resultado.get("total_agentes", 0):
                        mejor_resultado = res

            if mejor_resultado:
                return mejor_resultado

            return {"error": "No se encontraron datos válidos de agentes o KPIs en ninguna hoja del Excel.", "agentes": {}, "kpis_detectados": []}

        except Exception as e:
            return {"error": f"Error al procesar archivo Excel: {str(e)}", "agentes": {}, "kpis_detectados": []}

    @staticmethod
    def procesar_dataframe(df: pd.DataFrame) -> Dict[str, Any]:
        """Normaliza el DataFrame a un diccionario estructurado de agentes con sus KPIs."""
        df.columns = [str(c).strip() for c in df.columns]
        cols_lower = {c.lower().strip(): c for c in df.columns}

        id_col = None
        for candidate in ["ccmsid", "idccms", "id_ccms", "idbms", "bms", "ccms", "documento", "id"]:
            if candidate in cols_lower:
                id_col = cols_lower[candidate]
                break

        if not id_col:
            for cl, orig in cols_lower.items():
                if "ccms" in cl or "bms" in cl:
                    id_col = orig
                    break

        if not id_col:
            return {"error": "No se encontró la columna de identificación del agente (CcmsID o IDBMS).", "agentes": {}, "kpis_detectados": []}

        kpi_name_col = None
        score_col = None
        for candidate in ["kpiname", "kpi_name", "kpi", "nombre_kpi", "metrica"]:
            if candidate in cols_lower:
                kpi_name_col = cols_lower[candidate]
                break

        for candidate in ["score", "score ", "valor", "resultado", "real", "cumplimiento", "suma de score"]:
            if candidate in cols_lower:
                score_col = cols_lower[candidate]
                break

        agentes: Dict[str, Dict[str, Any]] = {}
        kpis_detectados = set()

        if kpi_name_col and score_col:
            # FORMATO LARGO: [CcmsID, KpiName, Score, ...]
            for _, row in df.iterrows():
                cid = limpiar_id(row.get(id_col))
                if not cid or cid.lower() in ["ccmsid", "idbms", "total"]:
                    continue
                kpi = str(row.get(kpi_name_col, "")).strip()
                if not kpi or kpi.lower() == "nan":
                    continue
                score = limpiar_score(row.get(score_col))
                kpis_detectados.add(kpi)

                if cid not in agentes:
                    agentes[cid] = {
                        "ccms_id": cid,
                        "kpis": {},
                        "metadata": {
                            "client": str(row.get(cols_lower.get("client", ""), "")).strip(),
                            "lob": str(row.get(cols_lower.get("lobname", cols_lower.get("lob", "")), "")).strip(),
                            "sublob": str(row.get(cols_lower.get("sublobname", cols_lower.get("sublob", "")), "")).strip(),
                            "begin_period": str(row.get(cols_lower.get("beginperiod", ""), "")).strip(),
                            "end_period": str(row.get(cols_lower.get("endperiod", ""), "")).strip(),
                        }
                    }
                agentes[cid]["kpis"][kpi] = score
        else:
            # FORMATO ANCHO: [CcmsID, QA, AHT, FCR, TX, ...]
            cols_excluidas = {
                id_col.lower(), "agente", "nombre", "colaborador", "usuario", "citrix", "red",
                "split", "coordinador", "supervisor", "lob", "sublob", "campaña", "campana",
                "oam", "acm", "om", "wave", "xcxs", "antigüedad", "antiguedad", "fecha", "col_1"
            }

            for _, row in df.iterrows():
                cid = limpiar_id(row.get(id_col))
                if not cid or cid.lower() in ["ccmsid", "idbms", "total"]:
                    continue
                if cid not in agentes:
                    agentes[cid] = {
                        "ccms_id": cid,
                        "kpis": {},
                        "metadata": {
                            "nombre": str(row.get(cols_lower.get("agente", cols_lower.get("nombre", "")), "")).strip(),
                            "coordinador": str(row.get(cols_lower.get("coordinador", cols_lower.get("supervisor", "")), "")).strip(),
                            "lob": str(row.get(cols_lower.get("lob", ""), "")).strip(),
                            "sublob": str(row.get(cols_lower.get("sublob", ""), "")).strip(),
                        }
                    }

                for col in df.columns:
                    if col.lower() in cols_excluidas or col.startswith("Col_") or col.startswith("Unnamed:"):
                        continue
                    val = row.get(col)
                    if pd.notna(val) and str(val).strip() != "":
                        score = limpiar_score(val)
                        agentes[cid]["kpis"][col] = score
                        kpis_detectados.add(col)

        return {
            "exito": True,
            "total_agentes": len(agentes),
            "total_kpis": len(kpis_detectados),
            "kpis_detectados": sorted(list(kpis_detectados)),
            "formato": "largo" if (kpi_name_col and score_col) else "ancho",
            "agentes": agentes
        }

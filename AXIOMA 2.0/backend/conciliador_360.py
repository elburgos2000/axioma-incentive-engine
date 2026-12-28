import io
import json
import re
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

import openpyxl
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from config import HISTORIAL_DB_FILE, CATALOGO_KPIS_FILE


def _clean_id(val: Any) -> str:
    if val is None or pd.isna(val):
        return ""
    s = str(val).strip()
    if s.endswith(".0"):
        s = s[:-2]
    s = re.sub(r"\s+", "", s)
    if s.lower() in ("nan", "none", "0", ""):
        return ""
    return s


def _clean_str(val: Any, default: str = "") -> str:
    if val is None or pd.isna(val):
        return default
    s = str(val).strip()
    return default if s.lower() in ("nan", "none") else s


def _to_float(val: Any) -> Optional[float]:
    if val is None or pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace("%", "").replace("$", "").replace(" ", "")
    if s == "" or s.lower() in ("nan", "none", "-"):
        return None
    if "," in s and "." not in s:
        s = s.replace(",", ".")
    elif "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    try:
        return float(s)
    except Exception:
        return None


def _kpi_match_val(v1: Optional[float], v2: Optional[float]) -> bool:
    """Compara dos valores de KPI tolerando diferencias de escala 0-1 vs 0-100 y redondeo."""
    if v1 is None or v2 is None:
        return True
    if abs(v1 - v2) <= 0.02:
        return True
    # Tolerar 0.7139 vs 71.39
    if abs(v1 * 100.0 - v2) <= 0.15 or abs(v1 - v2 * 100.0) <= 0.15:
        return True
    return False


class Conciliador360Manager:
    """
    Motor Unificado de Auditoría y Conciliación Triangular para AXIOMA 2.0:
      1. Módulo 4 Imports BonusEngine (01-Estructura, 02-Programas, 03-Hierarchy, 04-KPIs) + Auditoría de calidad.
      2. Módulo Plantillas Excel PB enviadas a operación (.xlsx, .xlsm, .xlsb).
      3. Match Triangular: Consolidado BonusEngine (.csv) ↔ 4 Imports ↔ Plantilla Excel PB.
    """

    def __init__(self, db_path: Path = HISTORIAL_DB_FILE):
        self.db_path = db_path
        self.alias_kpis = self._cargar_alias_kpis()
        self._init_db()

    def _conn(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _cargar_alias_kpis(self) -> Dict[str, str]:
        if not CATALOGO_KPIS_FILE.exists():
            return {}
        try:
            with open(CATALOGO_KPIS_FILE, "r", encoding="utf-8") as f:
                data = json.load(f)
                return {k.lower(): v for k, v in data.get("mapa_alias_columnas", {}).items()}
        except Exception:
            return {}

    def normalizar_kpi(self, kpi: str) -> str:
        k = (kpi or "").strip()
        return self.alias_kpis.get(k.lower(), k)

    def _init_db(self):
        with self._conn() as conn:
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS import_lotes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre TEXT NOT NULL,
                    creado_en TEXT NOT NULL,
                    archivos_json TEXT DEFAULT '[]',
                    tiene_01 INTEGER DEFAULT 0,
                    tiene_02 INTEGER DEFAULT 0,
                    tiene_03 INTEGER DEFAULT 0,
                    tiene_04 INTEGER DEFAULT 0,
                    total_01 INTEGER DEFAULT 0,
                    total_02 INTEGER DEFAULT 0,
                    total_03 INTEGER DEFAULT 0,
                    total_04 INTEGER DEFAULT 0,
                    total_agentes_04 INTEGER DEFAULT 0,
                    alertas_json TEXT DEFAULT '[]',
                    estado_salud TEXT DEFAULT 'OK'
                );

                CREATE TABLE IF NOT EXISTS import_03_jerarquia (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    lote_id INTEGER NOT NULL,
                    ccms_id TEXT NOT NULL,
                    period TEXT,
                    client TEXT,
                    lob TEXT,
                    sublob TEXT,
                    supervi TEXT,
                    accm TEXT,
                    dir TEXT,
                    FOREIGN KEY (lote_id) REFERENCES import_lotes(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_imp03_lote ON import_03_jerarquia(lote_id, ccms_id);

                CREATE TABLE IF NOT EXISTS import_04_kpis (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    lote_id INTEGER NOT NULL,
                    ccms_id TEXT NOT NULL,
                    client TEXT,
                    lob TEXT,
                    sublob TEXT,
                    kpi_name TEXT NOT NULL,
                    score REAL,
                    raw_score TEXT,
                    FOREIGN KEY (lote_id) REFERENCES import_lotes(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_imp04_lote ON import_04_kpis(lote_id, ccms_id);

                CREATE TABLE IF NOT EXISTS cargas_pb (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre TEXT NOT NULL,
                    archivo TEXT NOT NULL,
                    hojas_json TEXT DEFAULT '[]',
                    total_agentes INTEGER DEFAULT 0,
                    monto_total_pb REAL DEFAULT 0,
                    creado_en TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS agentes_pb (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    carga_pb_id INTEGER NOT NULL,
                    hoja TEXT NOT NULL,
                    lob TEXT,
                    sublob TEXT,
                    antiguedad TEXT,
                    ccms_id TEXT NOT NULL,
                    nombre TEXT,
                    citrix TEXT,
                    coordinador TEXT,
                    prebono REAL DEFAULT 0,
                    bono_pb REAL DEFAULT 0,
                    kpis_json TEXT DEFAULT '{}',
                    FOREIGN KEY (carga_pb_id) REFERENCES cargas_pb(id) ON DELETE CASCADE
                );
                CREATE INDEX IF NOT EXISTS idx_agpb_carga ON agentes_pb(carga_pb_id, ccms_id);
            """)

    # =========================================================================
    # MÓDULO 2: SUBIDA Y AUDITORÍA DE LOS 4 IMPORTS OFICIALES BonusEngine
    # =========================================================================

    def _leer_tabla_generica(self, content: bytes, filename: str) -> pd.DataFrame:
        ext = Path(filename).suffix.lower()
        if ext in (".xlsx", ".xlsm", ".xlsb"):
            return pd.read_excel(io.BytesIO(content), dtype=str)
        try:
            text = content.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = content.decode("latin-1", errors="replace")
        first = text.splitlines()[0] if text.splitlines() else ""
        sep = "\t" if "\t" in first else (";" if ";" in first else ",")
        return pd.read_csv(io.StringIO(text), sep=sep, dtype=str)

    def _clasificar_import(self, filename: str, columns: List[str]) -> str:
        fname = filename.lower()
        cols_low = {c.strip().lower() for c in columns}

        # Por columnas primero (más confiable)
        if "kpiname" in cols_low and any("score" in c for c in cols_low):
            return "04"
        if "ident" in cols_low and ("supervi" in cols_low or "accm" in cols_low):
            return "03"
        if "modulo" in cols_low and "sublob" in cols_low:
            return "01"
        if "programname" in cols_low or "modfactor" in cols_low or "02-" in fname or "modificacion" in fname or "programa" in fname:
            return "02"

        # Por prefijo/nombre de archivo
        if "04-" in fname or "kpi" in fname:
            return "04"
        if "03-" in fname or "hierarch" in fname or "jerarq" in fname:
            return "03"
        if "01-" in fname or "estruct" in fname or "modelo" in fname:
            return "01"
        return "02"

    def cargar_lote_imports(
        self,
        archivos: List[Tuple[str, bytes]],
        nombre_lote: Optional[str] = None,
        lote_id_existente: Optional[int] = None,
    ) -> Dict[str, Any]:
        """
        Procesa de 1 a N archivos de los 4 Imports (01, 02, 03, 04).
        Si `lote_id_existente` se indica, ACUMULA los nuevos archivos en ese lote y re-audita todo el lote consolidado.
        """
        # Filtrar archivos temporales de Excel (~$) y no soportados
        valid_exts = {".txt", ".tsv", ".csv", ".xlsx", ".xlsm"}
        archivos_validos = [
            (fname, content)
            for fname, content in archivos
            if not Path(fname).name.startswith("~$") and Path(fname).suffix.lower() in valid_exts
        ]
        if not archivos_validos:
            raise ValueError("No se encontraron archivos válidos (.txt, .tsv, .csv, .xlsx) de Imports.")

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        clasificados: Dict[str, List[str]] = {"01": [], "02": [], "03": [], "04": []}
        rows_03: List[Tuple] = []
        rows_04: List[Tuple] = []
        count_01 = 0
        count_02 = 0
        alertas_lectura: List[Dict[str, Any]] = []

        for fname, content in archivos_validos:
            short_name = Path(fname).name
            try:
                df = self._leer_tabla_generica(content, short_name)
            except Exception as e:
                alertas_lectura.append({"nivel": "CRITICO", "tipo": "LECTURA", "titulo": f"Error leyendo {short_name}", "detalle": str(e), "afectados": []})
                continue

            df.columns = [str(c).strip() for c in df.columns]
            cols_map = {c.lower(): c for c in df.columns}
            tipo = self._clasificar_import(short_name, list(df.columns))
            clasificados[tipo].append(short_name)

            if tipo == "01":
                count_01 += len(df)
            elif tipo == "02":
                count_02 += len(df)
            elif tipo == "03":
                id_col = cols_map.get("ident") or cols_map.get("ccmsid") or cols_map.get("idccms")
                if not id_col:
                    alertas_lectura.append({"nivel": "CRITICO", "tipo": "ESTRUCTURA_03", "titulo": f"Falta columna Ident en {short_name}", "detalle": "03-Hierarchy requiere columna Ident/CcmsID.", "afectados": []})
                    continue
                for _, r in df.iterrows():
                    cid = _clean_id(r.get(id_col))
                    if not cid:
                        continue
                    rows_03.append((
                        cid,
                        _clean_str(r.get(cols_map.get("period", ""))),
                        _clean_str(r.get(cols_map.get("client", ""))),
                        _clean_str(r.get(cols_map.get("lob", ""))),
                        _clean_str(r.get(cols_map.get("sublob", ""))),
                        _clean_str(r.get(cols_map.get("supervi", ""))),
                        _clean_str(r.get(cols_map.get("accm", ""))),
                        _clean_str(r.get(cols_map.get("dir", ""))),
                    ))
            elif tipo == "04":
                id_col = cols_map.get("ccmsid") or cols_map.get("idccms") or cols_map.get("idbms")
                kpi_col = cols_map.get("kpiname") or cols_map.get("kpi_name") or cols_map.get("kpi")
                score_col = cols_map.get("score") or next((orig for low, orig in cols_map.items() if "score" in low), None)
                if not (id_col and kpi_col and score_col):
                    alertas_lectura.append({"nivel": "CRITICO", "tipo": "ESTRUCTURA_04", "titulo": f"Columnas faltantes en {short_name}", "detalle": "04-KPIs requiere CcmsID, KpiName y Score.", "afectados": []})
                    continue
                for _, r in df.iterrows():
                    cid = _clean_id(r.get(id_col))
                    kpi = _clean_str(r.get(kpi_col))
                    raw_sc = _clean_str(r.get(score_col))
                    sc = _to_float(raw_sc)
                    if not cid or not kpi:
                        continue
                    rows_04.append((
                        cid,
                        _clean_str(r.get(cols_map.get("client", ""))),
                        _clean_str(r.get(cols_map.get("lobname", cols_map.get("lob", "")))),
                        _clean_str(r.get(cols_map.get("sublobname", cols_map.get("sublob", "")))),
                        kpi,
                        sc,
                        raw_sc,
                    ))

        with self._conn() as conn:
            if lote_id_existente:
                row_ex = conn.execute("SELECT * FROM import_lotes WHERE id = ?", (lote_id_existente,)).fetchone()
                if not row_ex:
                    raise ValueError(f"Lote de imports #{lote_id_existente} no encontrado.")
                lote_id = lote_id_existente
                prev_arch = json.loads(row_ex["archivos_json"] or "{}")
                for k in ("01", "02", "03", "04"):
                    merged_list = list(prev_arch.get(k, [])) + clasificados[k]
                    clasificados[k] = merged_list
                count_01 += int(row_ex["total_01"] or 0)
                count_02 += int(row_ex["total_02"] or 0)
                nombre_final = row_ex["nombre"]
            else:
                nombre_final = nombre_lote or f"Lote Imports — {ahora}"
                cur = conn.execute(
                    "INSERT INTO import_lotes (nombre, creado_en) VALUES (?, ?)",
                    (nombre_final, ahora),
                )
                lote_id = cur.lastrowid

            if rows_03:
                conn.executemany(
                    "INSERT INTO import_03_jerarquia (lote_id, ccms_id, period, client, lob, sublob, supervi, accm, dir) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)",
                    [(lote_id, *r) for r in rows_03],
                )
            if rows_04:
                conn.executemany(
                    "INSERT INTO import_04_kpis (lote_id, ccms_id, client, lob, sublob, kpi_name, score, raw_score) VALUES (?, ?, ?, ?, ?, ?, ?, ?)",
                    [(lote_id, *r) for r in rows_04],
                )

            # Re-auditar TODO el lote consolidado (03 vs 04)
            all_03 = conn.execute("SELECT ccms_id FROM import_03_jerarquia WHERE lote_id = ?", (lote_id,)).fetchall()
            all_04 = conn.execute("SELECT ccms_id, kpi_name, score, raw_score FROM import_04_kpis WHERE lote_id = ?", (lote_id,)).fetchall()

            ids_03_seen: Dict[str, int] = {}
            for r in all_03:
                ids_03_seen[r["ccms_id"]] = ids_03_seen.get(r["ccms_id"], 0) + 1

            kpis_04_seen: Dict[Tuple[str, str], int] = {}
            agentes_04_set = set()
            errores_escala = []
            for r in all_04:
                cid, kpi, sc, raw_sc = r["ccms_id"], r["kpi_name"], r["score"], r["raw_score"] or ""
                agentes_04_set.add(cid)
                kpis_04_seen[(cid, kpi)] = kpis_04_seen.get((cid, kpi), 0) + 1
                kpi_u = kpi.upper()
                if sc is not None:
                    if any(k in kpi_u for k in ("ABS_VDF", "AUS_INJUSTIFICADO")) and sc > 31:
                        errores_escala.append(f"{cid} · {kpi}={raw_sc}")
                    elif any(k in kpi_u for k in ("FCR", "ADH", "TX_VDF", "CALIDAD", "QA_")) and "%" in raw_sc:
                        errores_escala.append(f"{cid} · {kpi}={raw_sc}")

            alertas = list(alertas_lectura)
            ids_03_set = set(ids_03_seen.keys())
            if all_03 and all_04:
                huerfanos_04 = sorted(list(agentes_04_set - ids_03_set))
                if huerfanos_04:
                    alertas.append({
                        "nivel": "CRITICO",
                        "tipo": "HUERFANOS_04_SIN_03",
                        "titulo": f"{len(huerfanos_04)} agente(s) en 04-KPIs NO están en 03-Hierarchy",
                        "detalle": "BonusEngine rechazará estos registros al cargar 04-KPIs porque el agente no existe en la jerarquía 03.",
                        "afectados": huerfanos_04[:20],
                    })
                sin_kpis_03 = sorted(list(ids_03_set - agentes_04_set))
                if sin_kpis_03:
                    alertas.append({
                        "nivel": "ALERTA",
                        "tipo": "SIN_KPIS_EN_04",
                        "titulo": f"{len(sin_kpis_03)} agente(s) en 03-Hierarchy sin métricas en 04-KPIs",
                        "detalle": "Colaboradores en jerarquía sin filas de KPIs cargadas aún.",
                        "afectados": sin_kpis_03[:20],
                    })

            dups_03 = [cid for cid, c in ids_03_seen.items() if c > 1]
            if dups_03:
                alertas.append({"nivel": "ALERTA", "tipo": "DUPLICADOS_03", "titulo": f"{len(dups_03)} ID(s) duplicados en 03-Hierarchy", "detalle": "Verifica si el agente tiene doble asignación.", "afectados": dups_03[:20]})

            dups_04 = [f"{cid} ({kpi})" for (cid, kpi), c in kpis_04_seen.items() if c > 1]
            if dups_04:
                alertas.append({"nivel": "CRITICO", "tipo": "DUPLICADOS_04", "titulo": f"{len(dups_04)} combinación(es) CcmsID + KPI duplicada(s) en 04-KPIs", "detalle": "Métricas duplicadas para el mismo agente.", "afectados": dups_04[:20]})

            if errores_escala:
                alertas.append({"nivel": "ALERTA", "tipo": "ESCALA_KPIS", "titulo": f"{len(errores_escala)} posible(s) error(es) de escala en 04-KPIs", "detalle": "Valores con % o posibles enteros ×100.", "afectados": errores_escala[:15]})

            estado_salud = "CRITICO" if any(a["nivel"] == "CRITICO" for a in alertas) else ("ALERTA" if alertas else "OK")

            conn.execute(
                """
                UPDATE import_lotes SET
                    archivos_json = ?, tiene_01 = ?, tiene_02 = ?, tiene_03 = ?, tiene_04 = ?,
                    total_01 = ?, total_02 = ?, total_03 = ?, total_04 = ?, total_agentes_04 = ?,
                    alertas_json = ?, estado_salud = ?
                WHERE id = ?
                """,
                (
                    json.dumps(clasificados, ensure_ascii=False),
                    1 if clasificados["01"] else 0,
                    1 if clasificados["02"] else 0,
                    1 if clasificados["03"] else 0,
                    1 if clasificados["04"] else 0,
                    count_01,
                    count_02,
                    len(all_03),
                    len(all_04),
                    len(agentes_04_set),
                    json.dumps(alertas, ensure_ascii=False),
                    estado_salud,
                    lote_id,
                ),
            )

        return {
            "exito": True,
            "lote_id": lote_id,
            "nombre": nombre_final,
            "clasificados": clasificados,
            "totales": {"01": count_01, "02": count_02, "03": len(all_03), "04": len(all_04), "agentes_04": len(agentes_04_set)},
            "estado_salud": estado_salud,
            "alertas": alertas,
        }

    def listar_lotes_imports(self) -> List[Dict[str, Any]]:
        with self._conn() as conn:
            rows = conn.execute("SELECT * FROM import_lotes ORDER BY id DESC").fetchall()
        res = []
        for r in rows:
            d = dict(r)
            d["archivos"] = json.loads(d.pop("archivos_json") or "{}")
            d["alertas"] = json.loads(d.pop("alertas_json") or "[]")
            res.append(d)
        return res

    def eliminar_lote_imports(self, lote_id: int) -> bool:
        with self._conn() as conn:
            conn.execute("DELETE FROM import_03_jerarquia WHERE lote_id = ?", (lote_id,))
            conn.execute("DELETE FROM import_04_kpis WHERE lote_id = ?", (lote_id,))
            cur = conn.execute("DELETE FROM import_lotes WHERE id = ?", (lote_id,))
            return cur.rowcount > 0

    def eliminar_carga_pb(self, carga_pb_id: int) -> bool:
        with self._conn() as conn:
            conn.execute("DELETE FROM agentes_pb WHERE carga_pb_id = ?", (carga_pb_id,))
            cur = conn.execute("DELETE FROM cargas_pb WHERE id = ?", (carga_pb_id,))
            return cur.rowcount > 0

    # =========================================================================
    # MÓDULO 3: SUBIDA Y LECTURA DE PLANTILLAS DE EXCEL PB (OPERACIÓN)
    # =========================================================================

    def cargar_multiples_pb(
        self,
        archivos: List[Tuple[str, bytes]],
        nombre_carga: Optional[str] = None,
        carga_pb_id_existente: Optional[int] = None,
    ) -> Dict[str, Any]:
        """
        Procesa 1 o MÚLTIPLES plantillas Excel PB (.xlsx, .xlsm, .xlsb) — incluso desde carpetas completas —
        y permite acumularlos en una misma carga PB consolidada (`carga_pb_id_existente`).
        """
        valid_exts = {".xlsx", ".xlsm", ".xlsb"}
        archivos_validos = [
            (Path(fname).name, content)
            for fname, content in archivos
            if not Path(fname).name.startswith("~$") and Path(fname).suffix.lower() in valid_exts
        ]
        if not archivos_validos:
            raise ValueError("No se encontraron archivos Excel válidos (.xlsx, .xlsm o .xlsb).")

        agentes_totales: List[Tuple] = []
        hojas_totales: List[Dict[str, Any]] = []
        errores: List[Dict[str, str]] = []
        monto_nuevo = 0.0

        for short_name, content in archivos_validos:
            try:
                ags, hojas, monto = self._extraer_agentes_de_un_excel_pb(content, short_name)
                agentes_totales.extend(ags)
                hojas_totales.extend(hojas)
                monto_nuevo += monto
            except Exception as e:
                errores.append({"archivo": short_name, "error": str(e)})

        if not agentes_totales:
            err_msg = errores[0]["error"] if errores else "No se encontraron hojas de agentes válidas."
            raise ValueError(err_msg)

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        archivos_str = ", ".join([a[0] for a in archivos_validos])

        with self._conn() as conn:
            if carga_pb_id_existente:
                row_ex = conn.execute("SELECT * FROM cargas_pb WHERE id = ?", (carga_pb_id_existente,)).fetchone()
                if not row_ex:
                    raise ValueError(f"Consolidado PB #{carga_pb_id_existente} no encontrado.")
                carga_id = carga_pb_id_existente
                prev_hojas = json.loads(row_ex["hojas_json"] or "[]")
                hojas_merged = prev_hojas + hojas_totales
                prev_arch = row_ex["archivo"] or ""
                arch_merged = f"{prev_arch}, {archivos_str}" if prev_arch else archivos_str
                conn.executemany(
                    """
                    INSERT INTO agentes_pb (carga_pb_id, hoja, lob, sublob, antiguedad, ccms_id, nombre, citrix, coordinador, prebono, bono_pb, kpis_json)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    [(carga_id, *a) for a in agentes_totales],
                )
                tot_row = conn.execute("SELECT COUNT(*) AS c, COALESCE(SUM(bono_pb), 0) AS s FROM agentes_pb WHERE carga_pb_id = ?", (carga_id,)).fetchone()
                conn.execute(
                    "UPDATE cargas_pb SET archivo = ?, hojas_json = ?, total_agentes = ?, monto_total_pb = ? WHERE id = ?",
                    (arch_merged, json.dumps(hojas_merged, ensure_ascii=False), tot_row["c"], round(tot_row["s"], 2), carga_id),
                )
                return {
                    "exito": True,
                    "carga_pb_id": carga_id,
                    "nombre": row_ex["nombre"],
                    "hojas_procesadas": hojas_merged,
                    "total_agentes": tot_row["c"],
                    "monto_total_pb": round(tot_row["s"], 2),
                    "archivos_agregados": len(archivos_validos),
                    "errores": errores,
                }
            else:
                nombre_final = nombre_carga or (archivos_validos[0][0] if len(archivos_validos) == 1 else f"Consolidado PB ({len(archivos_validos)} archivos) — {ahora}")
                cur = conn.execute(
                    """
                    INSERT INTO cargas_pb (nombre, archivo, hojas_json, total_agentes, monto_total_pb, creado_en)
                    VALUES (?, ?, ?, ?, ?, ?)
                    """,
                    (nombre_final, archivos_str, json.dumps(hojas_totales, ensure_ascii=False), len(agentes_totales), round(monto_nuevo, 2), ahora),
                )
                carga_id = cur.lastrowid
                conn.executemany(
                    """
                    INSERT INTO agentes_pb (carga_pb_id, hoja, lob, sublob, antiguedad, ccms_id, nombre, citrix, coordinador, prebono, bono_pb, kpis_json)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """,
                    [(carga_id, *a) for a in agentes_totales],
                )
                return {
                    "exito": True,
                    "carga_pb_id": carga_id,
                    "nombre": nombre_final,
                    "hojas_procesadas": hojas_totales,
                    "total_agentes": len(agentes_totales),
                    "monto_total_pb": round(monto_nuevo, 2),
                    "archivos_agregados": len(archivos_validos),
                    "errores": errores,
                }

    def cargar_plantilla_pb(self, content: bytes, filename: str, nombre_carga: Optional[str] = None) -> Dict[str, Any]:
        return self.cargar_multiples_pb([(filename, content)], nombre_carga=nombre_carga)

    def _extraer_agentes_de_un_excel_pb(self, content: bytes, filename: str) -> Tuple[List[Tuple], List[Dict[str, Any]], float]:
        """Extrae agentes, TLs y Managers con sus KPIs y Bono de todas las hojas de modelo (.xlsx, .xlsm, .xlsb)."""
        ext = Path(filename).suffix.lower()
        hojas_ignorar = {
            "resumen", "data", "data_tl", "data_supervisores", "hc",
            "import_kpis", "import kpis", "import kpi", "import_kpi",
            "parametros", "parámetros", "catalogo", "catálogo", "bd",
        }
        cols_meta_skip = {
            "antigüedad", "antiguedad", "agente", "nombre", "idbms", "id_bms", "ccmsid", "id_ccms", "ccms", "bms",
            "citrix", "coordinador", "supervisor", "split", "lob", "sublob", "prebono", "bono", "total",
            "ventas solo", "parcial_esquema", "gateway", "libera", "otros conceptos",
        }

        agentes_extraidos: List[Tuple] = []
        hojas_resumen: List[Dict[str, Any]] = []
        monto_total_pb = 0.0

        def procesar_filas_hoja(sname: str, all_rows: List[List[Any]]):
            nonlocal monto_total_pb
            if not all_rows:
                return
            # Detectar metadatos superiores (CLIENTE, LOB, SUBLOB, ANTIGÜEDAD) dinámicamente en filas 1..8
            lob_meta, sublob_meta, ant_meta = "", sname.strip(), "Todas"
            for r_idx in range(min(8, len(all_rows) - 1)):
                row_u = [str(v).strip().upper() if v is not None else "" for v in all_rows[r_idx]]
                if "LOB" in row_u and "SUBLOB" in row_u:
                    val_row = all_rows[r_idx + 1]
                    i_lob = row_u.index("LOB")
                    i_sub = row_u.index("SUBLOB")
                    if i_lob < len(val_row) and val_row[i_lob]:
                        lob_meta = _clean_str(val_row[i_lob])
                    if i_sub < len(val_row) and val_row[i_sub]:
                        sublob_meta = _clean_str(val_row[i_sub])
                    for k_ant in ("ANTIGÜEDAD", "ANTIGUEDAD"):
                        if k_ant in row_u:
                            i_ant = row_u.index(k_ant)
                            if i_ant < len(val_row) and val_row[i_ant]:
                                ant_meta = _clean_str(val_row[i_ant])
                    break

            header_idx = None
            headers: List[str] = []
            for idx, r in enumerate(all_rows[:65]):
                vals_u = [str(v).strip().upper() if v is not None else "" for v in r]
                if any(x in ("IDBMS", "ID_BMS", "CCMSID", "ID_CCMS", "ID CCMS", "BMS") for x in vals_u) and any(
                    "AGENTE" in x or "NOMBRE" in x or "BONO" in x or "SUPERVISOR" in x or "PREBONO" in x or "TOTAL" in x for x in vals_u
                ):
                    header_idx = idx
                    headers = [str(v).strip() if v is not None else f"Col_{i}" for i, v in enumerate(r)]
                    break

            if header_idx is None:
                return

            h_low = {h.lower(): i for i, h in enumerate(headers)}
            idx_id = next((h_low[k] for k in ("idbms", "id_bms", "ccmsid", "id_ccms", "id ccms", "ccms", "bms") if k in h_low), None)
            idx_nom = next((h_low[k] for k in ("agente", "nombre", "colaborador", "employee_name", "supervisor") if k in h_low), None)
            idx_cit = h_low.get("citrix")
            idx_sup = next((h_low[k] for k in ("coordinador", "supervisor", "tl", "supervisor_name") if k in h_low), None)
            idx_lob = h_low.get("lob")
            idx_sub = h_low.get("sublob")
            idx_ant = next((h_low[k] for k in ("antigüedad", "antiguedad", "tenure") if k in h_low), None)
            idx_pre = h_low.get("prebono")
            idx_bono = next((h_low[k] for k in ("bono", "bono total", "total bono", "total pagar", "bono final", "total") if k in h_low), None)
            if idx_bono is None and idx_pre is not None:
                # En hojas de TLs/Managers donde la columna final después de Otros Conceptos no tiene título explícito
                idx_bono = idx_pre

            if idx_id is None:
                return

            count_hoja = 0
            monto_hoja = 0.0

            for r in all_rows[header_idx + 1 :]:
                if idx_id >= len(r):
                    continue
                cid = _clean_id(r[idx_id])
                if not cid or not any(ch.isdigit() for ch in cid):
                    continue
                nom = _clean_str(r[idx_nom] if (idx_nom is not None and idx_nom < len(r)) else "", f"Agente {cid}")
                if nom.lower() in ("total", "subtotal", "promedio", "0"):
                    continue

                citrix = _clean_str(r[idx_cit] if (idx_cit is not None and idx_cit < len(r)) else "")
                coord = _clean_str(r[idx_sup] if (idx_sup is not None and idx_sup < len(r)) else "", "TL / Manager" if "id_bms" in h_low else "Sin Supervisor")
                lob = _clean_str(r[idx_lob] if (idx_lob is not None and idx_lob < len(r)) else "", lob_meta or sname.strip())
                sublob = _clean_str(r[idx_sub] if (idx_sub is not None and idx_sub < len(r)) else "", sublob_meta or sname.strip())
                ant = _clean_str(r[idx_ant] if (idx_ant is not None and idx_ant < len(r)) else "", ant_meta or "Todas")
                prebono = _to_float(r[idx_pre] if (idx_pre is not None and idx_pre < len(r)) else 0) or 0.0
                bono_val = _to_float(r[idx_bono] if (idx_bono is not None and idx_bono < len(r)) else 0) or 0.0
                # Si la columna Total quedó a la derecha de Otros Conceptos (caso TLs Front)
                if "otros conceptos" in h_low and "total" not in h_low and "bono" not in h_low:
                    oc_idx = h_low["otros conceptos"]
                    if oc_idx + 1 < len(r) and _to_float(r[oc_idx + 1]) is not None:
                        bono_val = _to_float(r[oc_idx + 1]) or bono_val
                    elif oc_idx < len(r) and _to_float(r[oc_idx]) is not None:
                        bono_val = _to_float(r[oc_idx]) or bono_val

                kpis_dict: Dict[str, float] = {}
                for i, h in enumerate(headers):
                    if i >= len(r):
                        continue
                    hl = h.lower()
                    if hl in cols_meta_skip or h.startswith("Col_") or hl.startswith("vlr.") or hl.startswith("vlr_") or hl.startswith("acelerador") or hl.endswith("2") or hl.endswith("3"):
                        continue
                    num_v = _to_float(r[i])
                    if num_v is not None:
                        kpis_dict[self.normalizar_kpi(h)] = round(num_v, 4)

                agentes_extraidos.append((
                    f"{filename} :: {sname.strip()}", lob, sublob, ant, cid, nom, citrix, coord,
                    round(prebono, 2), round(bono_val, 2), json.dumps(kpis_dict, ensure_ascii=False)
                ))
                count_hoja += 1
                monto_hoja += bono_val
                monto_total_pb += bono_val

            if count_hoja > 0:
                hojas_resumen.append({"hoja": f"{filename} :: {sname.strip()}", "agentes": count_hoja, "monto_pb": round(monto_hoja, 2)})

        if ext == ".xlsb":
            import pyxlsb
            with pyxlsb.open_workbook(io.BytesIO(content)) as wb:
                for sname in wb.sheets:
                    if sname.strip().lower() in hojas_ignorar:
                        continue
                    with wb.get_sheet(sname) as sh:
                        all_rows = [[c.v for c in row] for row in sh.rows()]
                    procesar_filas_hoja(sname, all_rows)
        else:
            wb = openpyxl.load_workbook(io.BytesIO(content), data_only=True, read_only=True)
            for sname in wb.sheetnames:
                if sname.strip().lower() in hojas_ignorar:
                    continue
                ws = wb[sname]
                all_rows = [list(row) for row in ws.iter_rows(values_only=True)]
                procesar_filas_hoja(sname, all_rows)
            wb.close()

        if not agentes_extraidos:
            raise ValueError(f"No se encontraron tablas de agentes (IDBMS/CcmsID + Bono) en '{filename}'.")

        return agentes_extraidos, hojas_resumen, monto_total_pb

    def listar_cargas_pb(self) -> List[Dict[str, Any]]:
        with self._conn() as conn:
            rows = conn.execute("SELECT * FROM cargas_pb ORDER BY id DESC").fetchall()
        res = []
        for r in rows:
            d = dict(r)
            d["hojas"] = json.loads(d.pop("hojas_json") or "[]")
            res.append(d)
        return res

    # =========================================================================
    # MOTOR DE MATCH TRIANGULAR (3 VÍAS): CONSOLIDADO ↔ 4 IMPORTS ↔ EXCEL PB
    # =========================================================================

    def ejecutar_match_triangular(
        self,
        corte_id: Optional[int] = None,
        import_lote_id: Optional[int] = None,
        carga_pb_id: Optional[int] = None,
        solo_alcance_pb: bool = True,
        ocultar_bono_cero: bool = True,
        estado_filtro: Optional[str] = None,
        buscar: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Cruza las 3 fuentes por CcmsID:
          - Fuente A: Consolidado BonusEngine (corte_id)
          - Fuente B: 4 Imports BonusEngine (import_lote_id)
          - Fuente C: Plantilla Excel PB enviada a operación (carga_pb_id)
        """
        tp_map: Dict[str, Dict[str, Any]] = {}
        imp03_map: Dict[str, Dict[str, Any]] = {}
        imp04_map: Dict[str, Dict[str, float]] = {}
        pb_map: Dict[str, Dict[str, Any]] = {}

        with self._conn() as conn:
            # 1. Consolidado BonusEngine
            if corte_id:
                rows_tp = conn.execute(
                    "SELECT employee_ccms_id, employee_name, supervisor_name, lob, sublob, tenure, kpi_type, kpi_name, kpi_score, valor FROM registros_kpi WHERE corte_id = ?",
                    (corte_id,),
                ).fetchall()
                for r in rows_tp:
                    cid = r["employee_ccms_id"]
                    if cid not in tp_map:
                        tp_map[cid] = {
                            "nombre": r["employee_name"],
                            "supervisor": r["supervisor_name"],
                            "lob": r["lob"],
                            "sublob": r["sublob"],
                            "tenure": r["tenure"],
                            "bono_tp": 0.0,
                            "kpis": {},
                        }
                    tp_map[cid]["bono_tp"] += float(r["valor"] or 0.0)
                    if r["kpi_score"] is not None:
                        tp_map[cid]["kpis"][self.normalizar_kpi(r["kpi_name"])] = float(r["kpi_score"])

            # 2. 4 Imports (03 y 04)
            if import_lote_id:
                for r in conn.execute("SELECT * FROM import_03_jerarquia WHERE lote_id = ?", (import_lote_id,)).fetchall():
                    imp03_map[r["ccms_id"]] = dict(r)
                for r in conn.execute("SELECT ccms_id, kpi_name, score FROM import_04_kpis WHERE lote_id = ?", (import_lote_id,)).fetchall():
                    if r["score"] is not None:
                        imp04_map.setdefault(r["ccms_id"], {})[self.normalizar_kpi(r["kpi_name"])] = float(r["score"])

            # 3. Plantilla Excel PB
            if carga_pb_id:
                for r in conn.execute("SELECT * FROM agentes_pb WHERE carga_pb_id = ?", (carga_pb_id,)).fetchall():
                    cid = r["ccms_id"]
                    # Si el agente aparece en más de una hoja PB, acumular bono y mezclar KPIs
                    if cid not in pb_map:
                        pb_map[cid] = {
                            "hoja": r["hoja"],
                            "lob": r["lob"],
                            "sublob": r["sublob"],
                            "antiguedad": r["antiguedad"],
                            "nombre": r["nombre"],
                            "coordinador": r["coordinador"],
                            "bono_pb": float(r["bono_pb"] or 0.0),
                            "kpis": json.loads(r["kpis_json"] or "{}"),
                        }
                    else:
                        pb_map[cid]["bono_pb"] += float(r["bono_pb"] or 0.0)
                        pb_map[cid]["kpis"].update(json.loads(r["kpis_json"] or "{}"))

        # Determinar universo de CCMS a conciliar
        if solo_alcance_pb and pb_map:
            # Incluir todos los del PB + los de BonusEngine/Imports que pertenezcan a los mismos LOBs del PB
            lobs_pb = {v["lob"].lower().replace("_", " ") for v in pb_map.values() if v.get("lob")}
            universo = set(pb_map.keys())
            for cid, v in tp_map.items():
                if (v.get("lob") or "").lower().replace("_", " ") in lobs_pb:
                    universo.add(cid)
            for cid in imp04_map.keys():
                universo.add(cid)
        else:
            universo = set(pb_map.keys()) | set(tp_map.keys()) | set(imp04_map.keys()) | set(imp03_map.keys())

        filas = []
        resumen = {
            "total_conciliados": 0,
            "match_perfecto": 0,
            "diferencia_bono": 0,
            "solo_en_pb": 0,
            "solo_en_tp": 0,
            "alerta_import": 0,
            "ocultados_bono_cero": 0,
            "monto_pb_total": 0.0,
            "monto_tp_total": 0.0,
            "diferencia_neta": 0.0,
        }

        for cid in sorted(universo):
            pb = pb_map.get(cid)
            tp = tp_map.get(cid)
            i03 = imp03_map.get(cid)
            i04 = imp04_map.get(cid)

            en_pb = pb is not None
            en_tp = tp is not None
            en_03 = i03 is not None
            en_04 = i04 is not None

            bono_pb = round(pb["bono_pb"], 2) if en_pb else 0.0
            bono_tp = round(tp["bono_tp"], 2) if en_tp else 0.0
            diff = round(bono_tp - bono_pb, 2)

            nombre = (pb or {}).get("nombre") or (tp or {}).get("nombre") or f"Agente {cid}"
            supervisor = (tp or {}).get("supervisor") or (pb or {}).get("coordinador") or (i03 or {}).get("supervi") or "—"
            lob = (pb or {}).get("lob") or (tp or {}).get("lob") or (i03 or {}).get("lob") or "—"
            sublob = (pb or {}).get("sublob") or (tp or {}).get("sublob") or (i03 or {}).get("sublob") or "—"

            # Comparar KPIs en común entre PB, Import 04 y BonusEngine
            kpis_union = sorted(set((pb or {}).get("kpis", {}).keys()) | set((tp or {}).get("kpis", {}).keys()) | set((i04 or {}).keys()))
            kpis_comparados = []
            kpis_con_diff = 0

            for k in kpis_union:
                v_pb = (pb or {}).get("kpis", {}).get(k)
                v_04 = (i04 or {}).get(k)
                v_tp = (tp or {}).get(k)
                # Solo marcar diferencia si al menos dos fuentes traen el KPI y difieren
                ok_pb_tp = _kpi_match_val(v_pb, v_tp)
                ok_pb_04 = _kpi_match_val(v_pb, v_04)
                ok_04_tp = _kpi_match_val(v_04, v_tp)
                hay_diff = not (ok_pb_tp and ok_pb_04 and ok_04_tp)
                if hay_diff:
                    kpis_con_diff += 1
                kpis_comparados.append({
                    "kpi": k,
                    "valor_pb": v_pb,
                    "valor_import_04": v_04,
                    "valor_BonusEngine": v_tp,
                    "diferencia": hay_diff,
                })

            # Determinar estado de conciliación
            if en_pb and en_tp:
                if abs(diff) <= 100:
                    estado = "MATCH_PERFECTO"
                else:
                    estado = "DIFERENCIA_BONO"
            elif en_pb and not en_tp:
                estado = "SOLO_EN_PB"
            elif en_tp and not en_pb:
                estado = "SOLO_EN_TP"
            else:
                estado = "ALERTA_IMPORT"

            if import_lote_id and (en_pb or en_tp) and (not en_04) and estado == "MATCH_PERFECTO":
                estado = "ALERTA_IMPORT"

            # Si está activo ocultar_bono_cero, omitir agentes que solo están en PB con Bono $0 (no liquidan en BonusEngine)
            if ocultar_bono_cero and estado == "SOLO_EN_PB" and bono_pb <= 0:
                resumen["ocultados_bono_cero"] += 1
                continue

            if estado_filtro and estado_filtro != "TODOS" and estado != estado_filtro:
                continue
            if buscar and buscar.strip():
                q = buscar.strip().lower()
                if q not in cid.lower() and q not in nombre.lower() and q not in supervisor.lower() and q not in sublob.lower():
                    continue

            resumen["total_conciliados"] += 1
            resumen["monto_pb_total"] += bono_pb
            resumen["monto_tp_total"] += bono_tp
            if estado == "MATCH_PERFECTO":
                resumen["match_perfecto"] += 1
            elif estado == "DIFERENCIA_BONO":
                resumen["diferencia_bono"] += 1
            elif estado == "SOLO_EN_PB":
                resumen["solo_en_pb"] += 1
            elif estado == "SOLO_EN_TP":
                resumen["solo_en_tp"] += 1
            else:
                resumen["alerta_import"] += 1

            filas.append({
                "ccms_id": cid,
                "nombre": nombre,
                "supervisor": supervisor,
                "lob": lob,
                "sublob": sublob,
                "hoja_pb": (pb or {}).get("hoja", "—"),
                "en_pb": en_pb,
                "en_03": en_03,
                "en_04": en_04,
                "en_tp": en_tp,
                "bono_pb": bono_pb,
                "bono_tp": bono_tp,
                "diferencia_bono": diff,
                "kpis_con_diff": kpis_con_diff,
                "estado_match": estado,
                "kpis_comparados": kpis_comparados,
            })

        # Priorizar diferencias y faltantes arriba
        prioridad = {"SOLO_EN_PB": 0, "DIFERENCIA_BONO": 1, "ALERTA_IMPORT": 2, "SOLO_EN_TP": 3, "MATCH_PERFECTO": 4}
        filas.sort(key=lambda x: (prioridad.get(x["estado_match"], 9), -abs(x["diferencia_bono"]), x["nombre"]))

        resumen["monto_pb_total"] = round(resumen["monto_pb_total"], 2)
        resumen["monto_tp_total"] = round(resumen["monto_tp_total"], 2)
        resumen["diferencia_neta"] = round(resumen["monto_tp_total"] - resumen["monto_pb_total"], 2)

        return {"resumen": resumen, "agentes": filas}

    def exportar_excel_conciliacion(
        self,
        corte_id: Optional[int] = None,
        import_lote_id: Optional[int] = None,
        carga_pb_id: Optional[int] = None,
        solo_alcance_pb: bool = True,
        ocultar_bono_cero: bool = True,
    ) -> bytes:
        data = self.ejecutar_match_triangular(
            corte_id=corte_id,
            import_lote_id=import_lote_id,
            carga_pb_id=carga_pb_id,
            solo_alcance_pb=solo_alcance_pb,
            ocultar_bono_cero=ocultar_bono_cero,
        )
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Conciliacion_3_Vias"

        header_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=10)
        money_fmt = "$#,##0"

        headers = [
            "Estado Match", "CCMS", "Colaborador", "Supervisor", "LOB", "SubLOB", "Hoja PB",
            "En PB", "En Import 03", "En Import 04", "En BonusEngine",
            "Bono Excel PB ($)", "Bono BonusEngine ($)", "Diferencia ($)", "KPIs con Diff"
        ]
        ws.append(headers)
        for idx in range(1, len(headers) + 1):
            c = ws.cell(row=1, column=idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center")

        for a in data["agentes"]:
            ws.append([
                a["estado_match"], a["ccms_id"], a["nombre"], a["supervisor"],
                a["lob"], a["sublob"], a["hoja_pb"],
                "SÍ" if a["en_pb"] else "NO",
                "SÍ" if a["en_03"] else "NO",
                "SÍ" if a["en_04"] else "NO",
                "SÍ" if a["en_tp"] else "NO",
                a["bono_pb"], a["bono_tp"], a["diferencia_bono"], a["kpis_con_diff"]
            ])

        for row in ws.iter_rows(min_row=2, max_row=ws.max_row):
            for idx in (12, 13, 14):
                row[idx - 1].number_format = money_fmt

        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        for idx in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(idx)].width = 18

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

import io
import os
import json
import sqlite3
from datetime import datetime
from pathlib import Path
from typing import Dict, Any, List, Optional, Tuple

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

from config import HISTORIAL_DB_FILE, HISTORIAL_DIR, DATABASE_MODELOS_FILE


def _norm_key(s: str) -> str:
    return (s or "").strip().lower().replace("_", " ").replace("-", " ")


def _to_float(val: Any) -> Optional[float]:
    if val is None or pd.isna(val):
        return None
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip()
    if s == "" or s.lower() == "nan":
        return None
    s = s.replace("%", "").replace("$", "").replace(" ", "")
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


def _clean_str(val: Any, default: str = "") -> str:
    if val is None or pd.isna(val):
        return default
    s = str(val).strip()
    if s.lower() == "nan":
        return default
    return s


def _clean_id(val: Any) -> str:
    s = _clean_str(val)
    if s.endswith(".0"):
        s = s[:-2]
    return s


class HistorialBonusEngineManager:
    """
    Motor persistente (SQLite) para el Historial Oficial de BonusEngine (.csv).
    Permite:
      - Cargar y versionar múltiples cortes/periodos desde CSV oficial de BonusEngine.
      - Consultar vista consolidada (1 fila por colaborador + LOB/SubLOB).
      - Consultar Ficha 360° con desglose por las 6 categorías de KPI.
      - Registrar validaciones de operación (Conforme / Objeción con comentario).
      - Generar resúmenes gerenciales (LOB, SubLOB, Supervisor, ACCM, Site, CeCo).
      - Exportar Excel corporativo organizado respetando filtros activos.
    """

    def __init__(self, db_path: Path = HISTORIAL_DB_FILE):
        self.db_path = db_path
        self._init_db()
        self._auto_precargar_inicial()

    def _conn(self) -> sqlite3.Connection:
        conn = sqlite3.connect(str(self.db_path))
        conn.row_factory = sqlite3.Row
        return conn

    def _init_db(self):
        with self._conn() as conn:
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS cortes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    nombre TEXT NOT NULL,
                    archivo_origen TEXT,
                    period_name TEXT,
                    date_begin TEXT,
                    date_end TEXT,
                    client TEXT,
                    total_filas INTEGER DEFAULT 0,
                    total_agentes INTEGER DEFAULT 0,
                    monto_total REAL DEFAULT 0,
                    estado TEXT DEFAULT 'EN_REVISION',
                    creado_en TEXT NOT NULL
                );

                CREATE TABLE IF NOT EXISTS registros_kpi (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    corte_id INTEGER NOT NULL,
                    period_name TEXT,
                    date_begin TEXT,
                    date_end TEXT,
                    country TEXT,
                    market TEXT,
                    site TEXT,
                    client TEXT,
                    lob TEXT,
                    sublob TEXT,
                    employee_ccms_id TEXT NOT NULL,
                    employee_name TEXT,
                    supervisor_name TEXT,
                    accm_name TEXT,
                    kpi_type TEXT,
                    tenure TEXT,
                    kpi_name TEXT,
                    kpi_score REAL,
                    share REAL,
                    valor REAL DEFAULT 0,
                    bono_base REAL,
                    ceco TEXT,
                    last_day_to_approve TEXT,
                    supervisor_apro TEXT,
                    accm_apro TEXT,
                    director TEXT,
                    sod TEXT,
                    vp TEXT,
                    last_step TEXT,
                    next_step TEXT,
                    estatus_boton_go TEXT,
                    FOREIGN KEY (corte_id) REFERENCES cortes(id) ON DELETE CASCADE
                );

                CREATE INDEX IF NOT EXISTS idx_reg_corte ON registros_kpi(corte_id);
                CREATE INDEX IF NOT EXISTS idx_reg_emp ON registros_kpi(corte_id, employee_ccms_id);
                CREATE INDEX IF NOT EXISTS idx_reg_lob ON registros_kpi(corte_id, lob, sublob);
                CREATE INDEX IF NOT EXISTS idx_reg_sup ON registros_kpi(corte_id, supervisor_name);

                CREATE TABLE IF NOT EXISTS validaciones (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    corte_id INTEGER NOT NULL,
                    employee_ccms_id TEXT NOT NULL,
                    lob TEXT NOT NULL,
                    sublob TEXT NOT NULL,
                    estado TEXT NOT NULL DEFAULT 'PENDIENTE',
                    comentario TEXT DEFAULT '',
                    revisor TEXT DEFAULT 'Operación',
                    actualizado_en TEXT NOT NULL,
                    UNIQUE(corte_id, employee_ccms_id, lob, sublob),
                    FOREIGN KEY (corte_id) REFERENCES cortes(id) ON DELETE CASCADE
                );

                CREATE TABLE IF NOT EXISTS modelos_axioma (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client TEXT NOT NULL,
                    lob TEXT NOT NULL,
                    sublob TEXT NOT NULL,
                    periodo TEXT DEFAULT '',
                    role TEXT DEFAULT 'Agent',
                    tenure TEXT DEFAULT 'Todas',
                    bono_base REAL,
                    archivo_origen TEXT DEFAULT '',
                    reglas_json TEXT NOT NULL,
                    actualizado_en TEXT NOT NULL,
                    UNIQUE(client, lob, sublob, role, tenure)
                );
            """)

    def _auto_precargar_inicial(self):
        """Si la base está vacía y existen CSVs en data/historial, los carga automáticamente."""
        with self._conn() as conn:
            count = conn.execute("SELECT COUNT(*) FROM cortes").fetchone()[0]
        if count == 0 and HISTORIAL_DIR.exists():
            csvs = sorted(HISTORIAL_DIR.glob("*.csv"))
            for csv_path in csvs:
                try:
                    self.cargar_csv(csv_path, nombre_corte=None)
                except Exception as e:
                    print(f"[HistorialBonusEngine] Error precargando {csv_path.name}: {e}")

    def detectar_y_leer_csv(self, ruta_o_bytes: Any) -> pd.DataFrame:
        if isinstance(ruta_o_bytes, (str, Path)):
            with open(ruta_o_bytes, "rb") as f:
                raw = f.read()
        elif isinstance(ruta_o_bytes, bytes):
            raw = ruta_o_bytes
        else:
            raw = ruta_o_bytes.read()

        # Decodificar probando UTF-8-sig y luego latin-1
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("latin-1", errors="replace")

        first_line = text.splitlines()[0] if text.splitlines() else ""
        if first_line.count(";") >= first_line.count(",") and first_line.count(";") > 2:
            sep = ";"
        elif first_line.count("\t") > 2:
            sep = "\t"
        else:
            sep = ","

        df = pd.read_csv(io.StringIO(text), sep=sep, low_memory=False)
        df.columns = [str(c).strip() for c in df.columns]
        return df

    def cargar_csv(
        self,
        ruta_o_bytes: Any,
        archivo_nombre: Optional[str] = None,
        nombre_corte: Optional[str] = None,
    ) -> Dict[str, Any]:
        if isinstance(ruta_o_bytes, (str, Path)) and not archivo_nombre:
            archivo_nombre = Path(ruta_o_bytes).name

        df = self.detectar_y_leer_csv(ruta_o_bytes)
        cols_map = {c.lower(): c for c in df.columns}

        required = ["employee_ccms_id", "kpi_name"]
        for req in required:
            if req not in cols_map:
                raise ValueError(
                    f"El CSV no tiene el formato oficial de BonusEngine (falta columna '{req}')."
                )

        def get_col(row, key, default=""):
            real_col = cols_map.get(key.lower())
            if not real_col:
                return default
            return row.get(real_col, default)

        # Metadatos generales del corte
        period_name = _clean_str(df[cols_map["period_name"]].dropna().iloc[0]) if "period_name" in cols_map and not df[cols_map["period_name"]].dropna().empty else "Periodo General"
        date_begin = _clean_str(df[cols_map["date_begin"]].dropna().iloc[0]) if "date_begin" in cols_map and not df[cols_map["date_begin"]].dropna().empty else ""
        date_end = _clean_str(df[cols_map["date_end"]].dropna().iloc[0]) if "date_end" in cols_map and not df[cols_map["date_end"]].dropna().empty else ""
        client = _clean_str(df[cols_map["client"]].dropna().iloc[0]) if "client" in cols_map and not df[cols_map["client"]].dropna().empty else "Kestrel Telecom"

        if not nombre_corte:
            nombre_corte = f"{period_name} — {client}" + (f" ({archivo_nombre})" if archivo_nombre else "")

        registros = []
        agentes_unicos = set()
        monto_total = 0.0

        for _, row in df.iterrows():
            ccms = _clean_id(get_col(row, "employee_ccms_id"))
            if not ccms:
                continue
            lob = _clean_str(get_col(row, "lob"), "Sin LOB")
            sublob = _clean_str(get_col(row, "sublob"), "Sin SubLOB")
            valor = _to_float(get_col(row, "valor")) or 0.0
            score = _to_float(get_col(row, "kpi_score"))
            share = _to_float(get_col(row, "share"))
            bono_base = _to_float(get_col(row, "BonoBase"))

            agentes_unicos.add((ccms, lob, sublob))
            monto_total += valor

            registros.append((
                _clean_str(get_col(row, "period_name"), period_name),
                _clean_str(get_col(row, "date_begin"), date_begin),
                _clean_str(get_col(row, "date_end"), date_end),
                _clean_str(get_col(row, "country"), "COLOMBIA"),
                _clean_str(get_col(row, "market"), ""),
                _clean_str(get_col(row, "Site"), ""),
                _clean_str(get_col(row, "client"), client),
                lob,
                sublob,
                ccms,
                _clean_str(get_col(row, "employee_name"), f"Agente {ccms}"),
                _clean_str(get_col(row, "supervisor_name"), "Sin Supervisor"),
                _clean_str(get_col(row, "accm_name"), "Sin ACCM"),
                _clean_str(get_col(row, "Type"), "Otro"),
                _clean_str(get_col(row, "tenure"), "Todas"),
                _clean_str(get_col(row, "kpi_name"), ""),
                score,
                share,
                valor,
                bono_base,
                _clean_str(get_col(row, "CeCo"), ""),
                _clean_str(get_col(row, "LastDayToApprove"), ""),
                _clean_str(get_col(row, "SupervisorApro"), "-"),
                _clean_str(get_col(row, "ACCM"), "-"),
                _clean_str(get_col(row, "Director"), "-"),
                _clean_str(get_col(row, "Sod"), "-"),
                _clean_str(get_col(row, "VP"), "-"),
                _clean_str(get_col(row, "LastStep"), "-"),
                _clean_str(get_col(row, "NextStep"), "-"),
                _clean_str(get_col(row, "EstatusBotonGo"), "-"),
            ))

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._conn() as conn:
            cur = conn.execute(
                """
                INSERT INTO cortes (nombre, archivo_origen, period_name, date_begin, date_end, client, total_filas, total_agentes, monto_total, estado, creado_en)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, 'EN_REVISION', ?)
                """,
                (
                    nombre_corte,
                    archivo_nombre or "Carga_Manual.csv",
                    period_name,
                    date_begin,
                    date_end,
                    client,
                    len(registros),
                    len(agentes_unicos),
                    round(monto_total, 2),
                    ahora,
                ),
            )
            corte_id = cur.lastrowid
            conn.executemany(
                """
                INSERT INTO registros_kpi (
                    corte_id, period_name, date_begin, date_end, country, market, site, client,
                    lob, sublob, employee_ccms_id, employee_name, supervisor_name, accm_name,
                    kpi_type, tenure, kpi_name, kpi_score, share, valor, bono_base, ceco,
                    last_day_to_approve, supervisor_apro, accm_apro, director, sod, vp,
                    last_step, next_step, estatus_boton_go
                ) VALUES (
                    ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?
                )
                """,
                [(corte_id, *r) for r in registros],
            )

        return {
            "exito": True,
            "corte_id": corte_id,
            "nombre": nombre_corte,
            "period_name": period_name,
            "client": client,
            "total_filas": len(registros),
            "total_agentes": len(agentes_unicos),
            "monto_total": round(monto_total, 2),
        }

    def listar_cortes(self) -> List[Dict[str, Any]]:
        with self._conn() as conn:
            rows = conn.execute("""
                SELECT c.*,
                    (SELECT COUNT(*) FROM validaciones v WHERE v.corte_id = c.id AND v.estado = 'CONFORME') AS total_conformes,
                    (SELECT COUNT(*) FROM validaciones v WHERE v.corte_id = c.id AND v.estado = 'OBJECION') AS total_objeciones
                FROM cortes c
                ORDER BY c.id DESC
            """).fetchall()
            return [dict(r) for r in rows]

    def eliminar_corte(self, corte_id: int) -> bool:
        with self._conn() as conn:
            conn.execute("DELETE FROM validaciones WHERE corte_id = ?", (corte_id,))
            conn.execute("DELETE FROM registros_kpi WHERE corte_id = ?", (corte_id,))
            cur = conn.execute("DELETE FROM cortes WHERE id = ?", (corte_id,))
            return cur.rowcount > 0

    def obtener_filtros_disponibles(
        self,
        corte_id: int,
        director: Optional[str] = None,
        accm: Optional[str] = None,
        supervisor: Optional[str] = None,
        lob: Optional[str] = None,
    ) -> Dict[str, List[str]]:
        """Retorna opciones para los filtros en cascada."""
        with self._conn() as conn:
            def distinct_vals(col: str, where_extra: str = "", params: Tuple = ()) -> List[str]:
                q = f"SELECT DISTINCT {col} FROM registros_kpi WHERE corte_id = ? {where_extra} ORDER BY {col}"
                rows = conn.execute(q, (corte_id, *params)).fetchall()
                return [r[0] for r in rows if r[0] is not None and str(r[0]).strip() != ""]

            directores = distinct_vals("director")

            w_accm, p_accm = "", []
            if director and director != "TODOS":
                w_accm += " AND director = ?"
                p_accm.append(director)
            accms = distinct_vals("accm_name", w_accm, tuple(p_accm))

            w_sup, p_sup = w_accm, list(p_accm)
            if accm and accm != "TODOS":
                w_sup += " AND accm_name = ?"
                p_sup.append(accm)
            supervisores = distinct_vals("supervisor_name", w_sup, tuple(p_sup))

            w_lob, p_lob = w_sup, list(p_sup)
            if supervisor and supervisor != "TODOS":
                w_lob += " AND supervisor_name = ?"
                p_lob.append(supervisor)
            lobs = distinct_vals("lob", w_lob, tuple(p_lob))

            w_sub, p_sub = w_lob, list(p_lob)
            if lob and lob != "TODOS":
                w_sub += " AND lob = ?"
                p_sub.append(lob)
            sublobs = distinct_vals("sublob", w_sub, tuple(p_sub))

            tenures = distinct_vals("tenure")
            sites = distinct_vals("site")

            return {
                "directores": directores,
                "accms": accms,
                "supervisores": supervisores,
                "lobs": lobs,
                "sublobs": sublobs,
                "tenures": tenures,
                "sites": sites,
            }

    def consultar_agentes_consolidados(
        self,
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
    ) -> Dict[str, Any]:
        """Consolida 1 fila por colaborador (ccms + lob + sublob) con totales exactos por tipo de KPI."""
        where = ["corte_id = ?"]
        params: List[Any] = [corte_id]

        def add_eq(col: str, val: Optional[str]):
            if val and val != "TODOS":
                where.append(f"{col} = ?")
                params.append(val)

        add_eq("director", director)
        add_eq("accm_name", accm)
        add_eq("supervisor_name", supervisor)
        add_eq("lob", lob)
        add_eq("sublob", sublob)
        add_eq("tenure", tenure)
        add_eq("site", site)

        if buscar and buscar.strip():
            term = f"%{buscar.strip().lower()}%"
            where.append("(LOWER(employee_ccms_id) LIKE ? OR LOWER(employee_name) LIKE ? OR LOWER(supervisor_name) LIKE ?)")
            params.extend([term, term, term])

        sql = f"SELECT * FROM registros_kpi WHERE {' AND '.join(where)}"

        with self._conn() as conn:
            rows = conn.execute(sql, tuple(params)).fetchall()
            val_rows = conn.execute("SELECT * FROM validaciones WHERE corte_id = ?", (corte_id,)).fetchall()

        val_map = {
            (r["employee_ccms_id"], r["lob"], r["sublob"]): dict(r)
            for r in val_rows
        }

        agrupado: Dict[Tuple[str, str, str], Dict[str, Any]] = {}

        for r in rows:
            key = (r["employee_ccms_id"], r["lob"], r["sublob"])
            if key not in agrupado:
                v_info = val_map.get(key, {})
                agrupado[key] = {
                    "employee_ccms_id": r["employee_ccms_id"],
                    "employee_name": r["employee_name"],
                    "supervisor_name": r["supervisor_name"],
                    "accm_name": r["accm_name"],
                    "director": r["director"],
                    "sod": r["sod"],
                    "vp": r["vp"],
                    "site": r["site"],
                    "ceco": r["ceco"],
                    "client": r["client"],
                    "lob": r["lob"],
                    "sublob": r["sublob"],
                    "tenure": r["tenure"],
                    "period_name": r["period_name"],
                    "last_day_to_approve": r["last_day_to_approve"],
                    "last_step": r["last_step"],
                    "next_step": r["next_step"],
                    "estatus_boton_go": r["estatus_boton_go"],
                    "llaves_shares": [],
                    "llaves_kpis": [],
                    "umbrales_valor": 0.0,
                    "modificadores_valor": 0.0,
                    "pago_unitario_valor": 0.0,
                    "prorrateo_valor": 0.0,
                    "otros_valor": 0.0,
                    "bono_total": 0.0,
                    "total_kpis": 0,
                    "revision_estado": v_info.get("estado", "PENDIENTE"),
                    "revision_comentario": v_info.get("comentario", ""),
                    "revision_revisor": v_info.get("revisor", ""),
                    "revision_fecha": v_info.get("actualizado_en", ""),
                }

            ag = agrupado[key]
            t = (r["kpi_type"] or "").strip()
            val = float(r["valor"] or 0.0)
            ag["bono_total"] += val
            ag["total_kpis"] += 1

            if t == "Llaves de acceso":
                sh = r["share"]
                ag["llaves_shares"].append(0.0 if sh is None else float(sh))
                ag["llaves_kpis"].append(r["kpi_name"])
            elif t == "Umbrales":
                ag["umbrales_valor"] += val
            elif t in ("Modificadores", "Modificadores Compuestos"):
                ag["modificadores_valor"] += val
            elif t == "Pago Unitario":
                ag["pago_unitario_valor"] += val
            elif t == "Prorrateo abs":
                ag["prorrateo_valor"] += val
            else:
                ag["otros_valor"] += val

        agentes_lista = []
        totales = {
            "total_agentes": 0,
            "agentes_con_bono": 0,
            "agentes_sin_bono": 0,
            "monto_total": 0.0,
            "total_umbrales": 0.0,
            "total_modificadores": 0.0,
            "total_pago_unitario": 0.0,
            "total_prorrateo": 0.0,
            "llaves_aprobadas": 0,
            "llaves_parciales": 0,
            "llaves_bloqueadas": 0,
            "revisados_conforme": 0,
            "revisados_objecion": 0,
            "revisados_pendiente": 0,
        }

        for ag in agrupado.values():
            shares = ag.pop("llaves_shares")
            ag.pop("llaves_kpis")
            if not shares:
                ag["llave_estado"] = "SIN_LLAVE"
            elif all(s >= 1.0 for s in shares):
                ag["llave_estado"] = "APROBADA"
            elif any(s > 0.0 for s in shares):
                ag["llave_estado"] = "PARCIAL"
            else:
                ag["llave_estado"] = "BLOQUEADA"

            ag["bono_total"] = round(ag["bono_total"], 2)
            ag["umbrales_valor"] = round(ag["umbrales_valor"], 2)
            ag["modificadores_valor"] = round(ag["modificadores_valor"], 2)
            ag["pago_unitario_valor"] = round(ag["pago_unitario_valor"], 2)
            ag["prorrateo_valor"] = round(ag["prorrateo_valor"], 2)

            if estado_revision and estado_revision != "TODOS" and ag["revision_estado"] != estado_revision:
                continue
            if llave_estado and llave_estado != "TODOS" and ag["llave_estado"] != llave_estado:
                continue

            agentes_lista.append(ag)

            totales["total_agentes"] += 1
            if ag["bono_total"] > 0:
                totales["agentes_con_bono"] += 1
            else:
                totales["agentes_sin_bono"] += 1
            totales["monto_total"] += ag["bono_total"]
            totales["total_umbrales"] += ag["umbrales_valor"]
            totales["total_modificadores"] += ag["modificadores_valor"]
            totales["total_pago_unitario"] += ag["pago_unitario_valor"]
            totales["total_prorrateo"] += ag["prorrateo_valor"]

            if ag["llave_estado"] in ("APROBADA", "SIN_LLAVE"):
                totales["llaves_aprobadas"] += 1
            elif ag["llave_estado"] == "PARCIAL":
                totales["llaves_parciales"] += 1
            else:
                totales["llaves_bloqueadas"] += 1

            if ag["revision_estado"] == "CONFORME":
                totales["revisados_conforme"] += 1
            elif ag["revision_estado"] == "OBJECION":
                totales["revisados_objecion"] += 1
            else:
                totales["revisados_pendiente"] += 1

        agentes_lista.sort(key=lambda x: (-x["bono_total"], x["employee_name"]))
        totales["monto_total"] = round(totales["monto_total"], 2)
        totales["promedio_bono"] = round(totales["monto_total"] / totales["total_agentes"], 2) if totales["total_agentes"] else 0.0

        return {
            "totales": totales,
            "agentes": agentes_lista,
        }

    def obtener_ficha_agente(self, corte_id: int, ccms_id: str, lob: Optional[str] = None, sublob: Optional[str] = None) -> Optional[Dict[str, Any]]:
        where = ["corte_id = ?", "employee_ccms_id = ?"]
        params: List[Any] = [corte_id, str(ccms_id).strip()]
        if lob:
            where.append("lob = ?")
            params.append(lob)
        if sublob:
            where.append("sublob = ?")
            params.append(sublob)

        with self._conn() as conn:
            rows = conn.execute(
                f"SELECT * FROM registros_kpi WHERE {' AND '.join(where)} ORDER BY kpi_type, kpi_name",
                tuple(params),
            ).fetchall()
            if not rows:
                return None

            first = rows[0]
            val_row = conn.execute(
                "SELECT * FROM validaciones WHERE corte_id = ? AND employee_ccms_id = ? AND lob = ? AND sublob = ?",
                (corte_id, first["employee_ccms_id"], first["lob"], first["sublob"]),
            ).fetchone()

        kpis_por_tipo: Dict[str, List[Dict[str, Any]]] = {}
        subtotales_tipo: Dict[str, float] = {}
        bono_total = 0.0

        for r in rows:
            t = r["kpi_type"] or "Otro"
            v = float(r["valor"] or 0.0)
            bono_total += v
            kpis_por_tipo.setdefault(t, []).append({
                "kpi_name": r["kpi_name"],
                "kpi_score": r["kpi_score"],
                "share": r["share"],
                "valor": round(v, 2),
                "kpi_type": t,
            })
            subtotales_tipo[t] = round(subtotales_tipo.get(t, 0.0) + v, 2)

        return {
            "corte_id": corte_id,
            "employee_ccms_id": first["employee_ccms_id"],
            "employee_name": first["employee_name"],
            "period_name": first["period_name"],
            "date_begin": first["date_begin"],
            "date_end": first["date_end"],
            "country": first["country"],
            "market": first["market"],
            "site": first["site"],
            "client": first["client"],
            "lob": first["lob"],
            "sublob": first["sublob"],
            "tenure": first["tenure"],
            "ceco": first["ceco"],
            "supervisor_name": first["supervisor_name"],
            "accm_name": first["accm_name"],
            "director": first["director"],
            "sod": first["sod"],
            "vp": first["vp"],
            "last_day_to_approve": first["last_day_to_approve"],
            "supervisor_apro": first["supervisor_apro"],
            "accm_apro": first["accm_apro"],
            "last_step": first["last_step"],
            "next_step": first["next_step"],
            "estatus_boton_go": first["estatus_boton_go"],
            "bono_total": round(bono_total, 2),
            "subtotales_tipo": subtotales_tipo,
            "kpis_por_tipo": kpis_por_tipo,
            "validacion": dict(val_row) if val_row else {
                "estado": "PENDIENTE",
                "comentario": "",
                "revisor": "",
                "actualizado_en": "",
            },
        }

    def guardar_validacion(
        self,
        corte_id: int,
        ccms_id: str,
        lob: str,
        sublob: str,
        estado: str,
        comentario: str = "",
        revisor: str = "Operación",
    ) -> Dict[str, Any]:
        estado_norm = estado.upper().strip()
        if estado_norm not in ("PENDIENTE", "CONFORME", "OBJECION"):
            raise ValueError("Estado inválido. Usa PENDIENTE, CONFORME u OBJECION.")

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        with self._conn() as conn:
            conn.execute(
                """
                INSERT INTO validaciones (corte_id, employee_ccms_id, lob, sublob, estado, comentario, revisor, actualizado_en)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?)
                ON CONFLICT(corte_id, employee_ccms_id, lob, sublob)
                DO UPDATE SET estado=excluded.estado, comentario=excluded.comentario, revisor=excluded.revisor, actualizado_en=excluded.actualizado_en
                """,
                (corte_id, str(ccms_id).strip(), lob, sublob, estado_norm, comentario.strip(), revisor.strip() or "Operación", ahora),
            )
        return {
            "exito": True,
            "estado": estado_norm,
            "comentario": comentario.strip(),
            "revisor": revisor.strip() or "Operación",
            "actualizado_en": ahora,
        }

    def listar_validaciones(self, corte_id: int) -> List[Dict[str, Any]]:
        with self._conn() as conn:
            rows = conn.execute(
                """
                SELECT v.*,
                    (SELECT r.employee_name FROM registros_kpi r WHERE r.corte_id = v.corte_id AND r.employee_ccms_id = v.employee_ccms_id AND r.lob = v.lob AND r.sublob = v.sublob LIMIT 1) AS employee_name,
                    (SELECT r.supervisor_name FROM registros_kpi r WHERE r.corte_id = v.corte_id AND r.employee_ccms_id = v.employee_ccms_id AND r.lob = v.lob AND r.sublob = v.sublob LIMIT 1) AS supervisor_name,
                    (SELECT r.accm_name FROM registros_kpi r WHERE r.corte_id = v.corte_id AND r.employee_ccms_id = v.employee_ccms_id AND r.lob = v.lob AND r.sublob = v.sublob LIMIT 1) AS accm_name,
                    (SELECT SUM(r.valor) FROM registros_kpi r WHERE r.corte_id = v.corte_id AND r.employee_ccms_id = v.employee_ccms_id AND r.lob = v.lob AND r.sublob = v.sublob) AS bono_total
                FROM validaciones v
                WHERE v.corte_id = ?
                ORDER BY v.actualizado_en DESC
                """,
                (corte_id,),
            ).fetchall()
            return [dict(r) for r in rows]

    def obtener_resumen_agrupado(
        self,
        corte_id: int,
        agrupar_por: str = "lob",
        director: Optional[str] = None,
        accm: Optional[str] = None,
        supervisor: Optional[str] = None,
        lob: Optional[str] = None,
    ) -> List[Dict[str, Any]]:
        campo_map = {
            "lob": "lob",
            "sublob": "sublob",
            "supervisor": "supervisor_name",
            "accm": "accm_name",
            "director": "director",
            "site": "site",
            "ceco": "ceco",
        }
        campo = campo_map.get(agrupar_por, "lob")

        data = self.consultar_agentes_consolidados(
            corte_id=corte_id,
            director=director,
            accm=accm,
            supervisor=supervisor,
            lob=lob,
        )
        agentes = data["agentes"]

        grupos: Dict[str, Dict[str, Any]] = {}
        for a in agentes:
            k = a.get(campo) or "Sin Definir"
            if k not in grupos:
                grupos[k] = {
                    "grupo": k,
                    "agentes": 0,
                    "con_bono": 0,
                    "llaves_ok": 0,
                    "umbrales": 0.0,
                    "modificadores": 0.0,
                    "ventas": 0.0,
                    "prorrateo": 0.0,
                    "bono_total": 0.0,
                    "conformes": 0,
                    "objeciones": 0,
                }
            g = grupos[k]
            g["agentes"] += 1
            if a["bono_total"] > 0:
                g["con_bono"] += 1
            if a["llave_estado"] in ("APROBADA", "SIN_LLAVE"):
                g["llaves_ok"] += 1
            g["umbrales"] += a["umbrales_valor"]
            g["modificadores"] += a["modificadores_valor"]
            g["ventas"] += a["pago_unitario_valor"]
            g["prorrateo"] += a["prorrateo_valor"]
            g["bono_total"] += a["bono_total"]
            if a["revision_estado"] == "CONFORME":
                g["conformes"] += 1
            elif a["revision_estado"] == "OBJECION":
                g["objeciones"] += 1

        res = []
        for g in grupos.values():
            g["umbrales"] = round(g["umbrales"], 2)
            g["modificadores"] = round(g["modificadores"], 2)
            g["ventas"] = round(g["ventas"], 2)
            g["prorrateo"] = round(g["prorrateo"], 2)
            g["bono_total"] = round(g["bono_total"], 2)
            g["promedio"] = round(g["bono_total"] / g["agentes"], 2) if g["agentes"] else 0.0
            g["pct_con_bono"] = round((g["con_bono"] / g["agentes"]) * 100, 1) if g["agentes"] else 0.0
            res.append(g)

        res.sort(key=lambda x: -x["bono_total"])
        return res

    def exportar_excel_organizado(
        self,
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
    ) -> bytes:
        """Genera un libro Excel corporativo (.xlsx) con Consolidado (1 fila/agente) + Detalle de KPIs."""
        data = self.consultar_agentes_consolidados(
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
        agentes = data["agentes"]
        claves_filtradas = {(a["employee_ccms_id"], a["lob"], a["sublob"]) for a in agentes}

        with self._conn() as conn:
            detalle_rows = conn.execute(
                "SELECT * FROM registros_kpi WHERE corte_id = ? ORDER BY lob, sublob, employee_name, kpi_type",
                (corte_id,),
            ).fetchall()

        wb = openpyxl.Workbook()

        # Estilos corporativos NC
        header_fill = PatternFill(start_color="312E81", end_color="312E81", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True, size=10)
        bold_font = Font(bold=True, size=10)
        thin_border = Border(
            left=Side(style="thin", color="E2E8F0"),
            right=Side(style="thin", color="E2E8F0"),
            top=Side(style="thin", color="E2E8F0"),
            bottom=Side(style="thin", color="E2E8F0"),
        )
        money_fmt = "$#,##0"

        # Hoja 1: Consolidado Agentes
        ws1 = wb.active
        ws1.title = "Consolidado_Agentes"
        headers1 = [
            "Periodo", "CCMS", "Colaborador", "Supervisor", "ACCM", "Director",
            "Site", "LOB", "SubLOB", "Antigüedad", "Llaves Acceso",
            "Umbrales ($)", "Modificadores ($)", "Pago Unitario ($)", "Prorrateo ($)",
            "Bono Total ($)", "Estado BonusEngine", "Validación Operación", "Comentario"
        ]
        ws1.append(headers1)
        for col_idx in range(1, len(headers1) + 1):
            c = ws1.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")

        for a in agentes:
            ws1.append([
                a["period_name"], a["employee_ccms_id"], a["employee_name"],
                a["supervisor_name"], a["accm_name"], a["director"],
                a["site"], a["lob"], a["sublob"], a["tenure"], a["llave_estado"],
                a["umbrales_valor"], a["modificadores_valor"], a["pago_unitario_valor"],
                a["prorrateo_valor"], a["bono_total"], a["next_step"],
                a["revision_estado"], a["revision_comentario"]
            ])

        for row in ws1.iter_rows(min_row=2, max_row=ws1.max_row):
            for idx, cell in enumerate(row, start=1):
                cell.border = thin_border
                if idx in (12, 13, 14, 15, 16):
                    cell.number_format = money_fmt
                if idx == 16:
                    cell.font = bold_font

        ws1.freeze_panes = "A2"
        ws1.auto_filter.ref = ws1.dimensions
        for col_idx in range(1, len(headers1) + 1):
            col_letter = get_column_letter(col_idx)
            ws1.column_dimensions[col_letter].width = 18

        # Hoja 2: Detalle KPIs
        ws2 = wb.create_sheet("Detalle_KPIs")
        headers2 = [
            "Periodo", "CCMS", "Colaborador", "Supervisor", "LOB", "SubLOB",
            "Antigüedad", "Tipo KPI", "Nombre KPI", "Score", "Share", "Valor ($)", "CeCo"
        ]
        ws2.append(headers2)
        for col_idx in range(1, len(headers2) + 1):
            c = ws2.cell(row=1, column=col_idx)
            c.fill = header_fill
            c.font = header_font
            c.alignment = Alignment(horizontal="center", vertical="center")

        for r in detalle_rows:
            if (r["employee_ccms_id"], r["lob"], r["sublob"]) not in claves_filtradas:
                continue
            ws2.append([
                r["period_name"], r["employee_ccms_id"], r["employee_name"],
                r["supervisor_name"], r["lob"], r["sublob"], r["tenure"],
                r["kpi_type"], r["kpi_name"], r["kpi_score"], r["share"],
                r["valor"], r["ceco"]
            ])

        for row in ws2.iter_rows(min_row=2, max_row=ws2.max_row):
            for idx, cell in enumerate(row, start=1):
                cell.border = thin_border
                if idx == 12:
                    cell.number_format = money_fmt

        ws2.freeze_panes = "A2"
        ws2.auto_filter.ref = ws2.dimensions
        for col_idx in range(1, len(headers2) + 1):
            ws2.column_dimensions[get_column_letter(col_idx)].width = 18

        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf.getvalue()

    def _cargar_modelos_oficiales(self) -> Dict[str, Any]:
        modelos: Dict[str, Any] = {}
        # 1. Base histórica de database_modelos.json
        if DATABASE_MODELOS_FILE.exists():
            try:
                with open(DATABASE_MODELOS_FILE, "r", encoding="utf-8") as f:
                    modelos.update(json.load(f))
            except Exception:
                pass
        # 2. Modelos subidos por el usuario en AXIOMA (tienen prioridad)
        with self._conn() as conn:
            rows = conn.execute("SELECT * FROM modelos_axioma ORDER BY id DESC").fetchall()
        for r in rows:
            reglas = json.loads(r["reglas_json"])
            key = f"AXIOMA_DB_{r['id']}"
            modelos[key] = {
                "title": f"{r['lob']} — {r['sublob']} ({r['tenure']} · {r['role']})",
                "source_file": r["archivo_origen"],
                "prioridad_axioma": True,
                "metadata": {
                    "cliente": r["client"],
                    "lob": r["lob"],
                    "sublob": r["sublob"],
                    "antiguedad": r["tenure"],
                    "tipo_modelo": r["role"],
                    "periodo": r["periodo"],
                    "bono_base": r["bono_base"],
                },
                "gateway": reglas.get("gateway", {}),
                "llaves_acceso": reglas.get("llaves_acceso", []),
                "umbrales": reglas.get("umbrales", {}),
                "umbrales_multiples": reglas.get("umbrales_multiples", []),
                "modificadores": reglas.get("modificadores", []),
                "pagos_unitarios": reglas.get("pagos_unitarios", []),
            }
        return modelos

    def cargar_plantilla_modelo_txt(self, contenido_bytes: bytes, archivo_nombre: str) -> Dict[str, Any]:
        """
        Parsea una Plantilla de Modelo AXIOMA (.txt individual o Consolidado_Modelos_*.txt)
        con estructura: Modulo | Country | Market | Client | Lob | SubLob | Periodo | Role | Tenure | campo1..campo8
        y guarda cada modelo encontrado en la tabla SQLite `modelos_axioma`.
        """
        try:
            text = contenido_bytes.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = contenido_bytes.decode("latin-1", errors="replace")

        lines = [l for l in text.splitlines() if l.strip()]
        if not lines:
            raise ValueError(f"El archivo '{archivo_nombre}' está vacío.")

        sep = "\t" if "\t" in lines[0] else (";" if ";" in lines[0] else ",")
        df = pd.read_csv(io.StringIO(text), sep=sep, dtype=str)
        df.columns = [str(c).strip() for c in df.columns]
        cols = {c.lower(): c for c in df.columns}

        if "modulo" not in cols or "sublob" not in cols:
            raise ValueError(
                f"'{archivo_nombre}' no corresponde al formato de Plantilla de Modelo AXIOMA (requiere columnas 'Modulo' y 'SubLob')."
            )

        def g(row, name, default=""):
            c = cols.get(name.lower())
            return _clean_str(row.get(c), default) if c else default

        agrupados: Dict[Tuple[str, str, str, str, str], Dict[str, Any]] = {}

        for _, row in df.iterrows():
            modulo = g(row, "modulo")
            if not modulo or modulo.lower() == "modulo":
                continue
            client = g(row, "client", "Kestrel Telecom")
            lob = g(row, "lob", "Sin LOB")
            sublob = g(row, "sublob", "Sin SubLOB")
            periodo = g(row, "periodo", "")
            role = g(row, "role", "Agent")
            tenure = g(row, "tenure", "Todas")
            c1, c2, c3, c4, c5 = g(row, "campo1"), g(row, "campo2"), g(row, "campo3"), g(row, "campo4"), g(row, "campo5")

            key = (client, lob, sublob, role, tenure)
            if key not in agrupados:
                agrupados[key] = {
                    "client": client,
                    "lob": lob,
                    "sublob": sublob,
                    "periodo": periodo,
                    "role": role,
                    "tenure": tenure,
                    "bono_base": None,
                    "llaves_acceso": [],
                    "umbrales_por_kpi": {},
                    "modificadores": [],
                    "pagos_unitarios": [],
                }
            m = agrupados[key]
            mod_low = modulo.lower()

            if "basebono" in mod_low:
                m["bono_base"] = _to_float(c1)
            elif "llave" in mod_low:
                m["llaves_acceso"].append({
                    "kpi": c1,
                    "meta": _to_float(c2) if _to_float(c2) is not None else c2,
                    "modo": c3 or "Restringido",
                })
            elif "umbral" in mod_low:
                kpi = c1
                peso = _to_float(c2)
                vmin = _to_float(c3)
                vmax = _to_float(c4)
                logro = _to_float(c5)
                m["umbrales_por_kpi"].setdefault(kpi, {"kpi": kpi, "peso": peso, "escalones": []})
                m["umbrales_por_kpi"][kpi]["escalones"].append({
                    "nombre": f"Peso {int((peso or 1)*100)}% — Rango [{vmin} a {vmax}]",
                    "min": vmin,
                    "max": vmax,
                    "impacto": logro if logro is not None else 1.0,
                })
            elif "modificador" in mod_low:
                imp = _to_float(c1) or 0.0
                # Normalizar porcentaje si viene en escala -20 / +15
                imp_norm = imp / 100.0 if abs(imp) > 1.5 else imp
                kpi = c3 or c2
                m["modificadores"].append({
                    "kpi": kpi,
                    "min": _to_float(c4),
                    "max": _to_float(c5),
                    "impacto": round(imp_norm, 4),
                })
            elif "pagounitario" in mod_low or "pago unitario" in mod_low:
                m["pagos_unitarios"].append({
                    "concepto": c1,
                    "valor": _to_float(c2) or 0.0,
                })

        ahora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        guardados = 0
        with self._conn() as conn:
            for m in agrupados.values():
                umbrales_list = list(m["umbrales_por_kpi"].values())
                primer_umbral = umbrales_list[0] if umbrales_list else {}
                primer_gw = m["llaves_acceso"][0] if m["llaves_acceso"] else {}
                reglas = {
                    "gateway": {"kpi": primer_gw.get("kpi", ""), "operador": ">=", "meta": primer_gw.get("meta", 0)} if primer_gw else {},
                    "llaves_acceso": m["llaves_acceso"],
                    "umbrales": primer_umbral,
                    "umbrales_multiples": umbrales_list,
                    "modificadores": m["modificadores"],
                    "pagos_unitarios": m["pagos_unitarios"],
                }
                conn.execute(
                    """
                    INSERT INTO modelos_axioma (client, lob, sublob, periodo, role, tenure, bono_base, archivo_origen, reglas_json, actualizado_en)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(client, lob, sublob, role, tenure)
                    DO UPDATE SET periodo=excluded.periodo, bono_base=excluded.bono_base, archivo_origen=excluded.archivo_origen,
                                  reglas_json=excluded.reglas_json, actualizado_en=excluded.actualizado_en
                    """,
                    (
                        m["client"], m["lob"], m["sublob"], m["periodo"], m["role"],
                        m["tenure"], m["bono_base"], archivo_nombre,
                        json.dumps(reglas, ensure_ascii=False), ahora,
                    ),
                )
                guardados += 1

        return {"exito": True, "archivo": archivo_nombre, "modelos_guardados": guardados}

    def listar_modelos_axioma(self) -> List[Dict[str, Any]]:
        with self._conn() as conn:
            rows = conn.execute("SELECT * FROM modelos_axioma ORDER BY client, lob, sublob, tenure").fetchall()
        res = []
        for r in rows:
            reglas = json.loads(r["reglas_json"])
            res.append({
                "id": r["id"],
                "client": r["client"],
                "lob": r["lob"],
                "sublob": r["sublob"],
                "periodo": r["periodo"],
                "role": r["role"],
                "tenure": r["tenure"],
                "bono_base": r["bono_base"],
                "archivo_origen": r["archivo_origen"],
                "actualizado_en": r["actualizado_en"],
                "n_llaves": len(reglas.get("llaves_acceso", [])),
                "n_umbrales": len(reglas.get("umbrales_multiples", [])),
                "n_modificadores": len(reglas.get("modificadores", [])),
                "n_pagos": len(reglas.get("pagos_unitarios", [])),
            })
        return res

    def eliminar_modelo_axioma(self, modelo_id: int) -> bool:
        with self._conn() as conn:
            cur = conn.execute("DELETE FROM modelos_axioma WHERE id = ?", (modelo_id,))
            return cur.rowcount > 0

    def _buscar_modelo_oficial(self, modelos_db: Dict[str, Any], lob: str, sublob: str, tenure: str) -> Optional[Dict[str, Any]]:
        n_lob = _norm_key(lob)
        n_sub = _norm_key(sublob)
        n_ten = _norm_key(tenure)

        mejor = None
        mejor_score = 0

        for mid, m in modelos_db.items():
            meta = m.get("metadata", {})
            m_lob = _norm_key(meta.get("lob", ""))
            m_sub = _norm_key(meta.get("sublob", ""))
            m_ant = _norm_key(meta.get("antiguedad", ""))

            score = 0
            if m_sub and (m_sub == n_sub or m_sub in n_sub or n_sub in m_sub):
                score += 5
            if m_lob and (m_lob == n_lob or m_lob in n_lob or n_lob in m_lob):
                score += 3
            if score < 5:
                continue

            if m_ant == n_ten:
                score += 4
            elif "antiguo" in n_ten and "antiguo" in m_ant:
                score += 4
            elif ("nuevo" in n_ten or "new hire" in n_ten) and ("nuevo" in m_ant or "new hire" in m_ant):
                score += 4
            elif "todas" in m_ant or "todas" in n_ten:
                score += 2

            if score > mejor_score or (score == mejor_score and m.get("prioridad_axioma")):
                mejor_score = score
                mejor = {
                    "id": mid,
                    "title": m.get("title", mid),
                    "source_file": m.get("source_file", ""),
                    "origen_axioma": bool(m.get("prioridad_axioma")),
                    "bono_base": meta.get("bono_base"),
                    "tipo_modelo": meta.get("tipo_modelo", ""),
                    "periodo_modelo": meta.get("periodo", ""),
                    "gateway": m.get("gateway", {}),
                    "llaves_acceso": m.get("llaves_acceso", []),
                    "umbrales": m.get("umbrales", {}),
                    "umbrales_multiples": m.get("umbrales_multiples", []),
                    "modificadores": m.get("modificadores", []),
                    "pagos_unitarios": m.get("pagos_unitarios", []),
                }
        return mejor

    def obtener_modelos_aplicados(
        self,
        corte_id: int,
        director: Optional[str] = None,
        accm: Optional[str] = None,
        supervisor: Optional[str] = None,
        lob: Optional[str] = None,
        sublob: Optional[str] = None,
        tenure: Optional[str] = None,
    ) -> Dict[str, Any]:
        """
        Reconstruye y enriquece el/los Modelo(s) de Bonificación aplicados para la selección actual
        (Supervisor, LOB, SubLOB, ACCM, Director o Tenure), combinando lo real del CSV con database_modelos.json.
        """
        where = ["corte_id = ?"]
        params: List[Any] = [corte_id]

        def add_eq(col: str, val: Optional[str]):
            if val and val != "TODOS":
                where.append(f"{col} = ?")
                params.append(val)

        add_eq("director", director)
        add_eq("accm_name", accm)
        add_eq("supervisor_name", supervisor)
        add_eq("lob", lob)
        add_eq("sublob", sublob)
        add_eq("tenure", tenure)

        with self._conn() as conn:
            rows = conn.execute(
                f"SELECT lob, sublob, tenure, employee_ccms_id, kpi_type, kpi_name, kpi_score, share, valor FROM registros_kpi WHERE {' AND '.join(where)}",
                tuple(params),
            ).fetchall()

        modelos_db = self._cargar_modelos_oficiales()
        grupos: Dict[Tuple[str, str, str], Dict[str, Any]] = {}

        for r in rows:
            key = (r["lob"] or "Sin LOB", r["sublob"] or "Sin SubLOB", r["tenure"] or "Todas")
            if key not in grupos:
                grupos[key] = {
                    "lob": key[0],
                    "sublob": key[1],
                    "tenure": key[2],
                    "agentes_set": set(),
                    "monto_total": 0.0,
                    "llaves": {},
                    "umbrales": {},
                    "modificadores": {},
                    "pagos_unitarios": {},
                    "tiene_prorrateo": False,
                }
            g = grupos[key]
            g["agentes_set"].add(r["employee_ccms_id"])
            val = float(r["valor"] or 0.0)
            g["monto_total"] += val

            t = (r["kpi_type"] or "").strip()
            kname = (r["kpi_name"] or "").strip()
            sh = r["share"]
            sc = r["kpi_score"]

            if t == "Llaves de acceso":
                g["llaves"].setdefault(kname, set())
                if sh is not None:
                    g["llaves"][kname].add(round(float(sh), 2))
            elif t == "Umbrales":
                cur = g["umbrales"].get(kname, {"max_valor": 0.0, "shares": set()})
                if val > cur["max_valor"]:
                    cur["max_valor"] = val
                if sh is not None:
                    cur["shares"].add(round(float(sh), 2))
                g["umbrales"][kname] = cur
            elif t in ("Modificadores", "Modificadores Compuestos"):
                cur = g["modificadores"].get(kname, {"tipo": t, "shares": set()})
                if sh is not None and float(sh) != 0:
                    cur["shares"].add(round(float(sh), 3))
                g["modificadores"][kname] = cur
            elif t == "Pago Unitario":
                cur = g["pagos_unitarios"].get(kname, {"tarifa_unitaria": None, "total_valor": 0.0})
                cur["total_valor"] += val
                if sc is not None and float(sc) > 0 and val > 0 and kname.lower() != "Ops_Member_979":
                    cur["tarifa_unitaria"] = round(val / float(sc), 0)
                g["pagos_unitarios"][kname] = cur
            elif t == "Prorrateo abs":
                g["tiene_prorrateo"] = True

        modelos_lista = []
        for g in grupos.values():
            oficial = self._buscar_modelo_oficial(modelos_db, g["lob"], g["sublob"], g["tenure"])
            modelos_lista.append({
                "lob": g["lob"],
                "sublob": g["sublob"],
                "tenure": g["tenure"],
                "agentes_count": len(g["agentes_set"]),
                "monto_total": round(g["monto_total"], 2),
                "tiene_prorrateo": g["tiene_prorrateo"],
                "llaves_detectadas": [
                    {"kpi": k, "shares": sorted(list(v))} for k, v in sorted(g["llaves"].items())
                ],
                "umbrales_detectados": [
                    {"kpi": k, "max_valor": round(v["max_valor"], 2), "shares": sorted(list(v["shares"]))}
                    for k, v in sorted(g["umbrales"].items())
                ],
                "modificadores_detectados": [
                    {"kpi": k, "tipo": v["tipo"], "shares": sorted(list(v["shares"]))}
                    for k, v in sorted(g["modificadores"].items())
                ],
                "pagos_unitarios_detectados": [
                    {"kpi": k, "tarifa_unitaria": v["tarifa_unitaria"], "total_valor": round(v["total_valor"], 2)}
                    for k, v in sorted(g["pagos_unitarios"].items())
                ],
                "modelo_oficial": oficial,
            })

        modelos_lista.sort(key=lambda x: (-x["agentes_count"], x["lob"], x["sublob"]))
        return {
            "total_modelos": len(modelos_lista),
            "modelos": modelos_lista,
        }


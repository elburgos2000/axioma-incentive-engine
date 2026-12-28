import json
import os
from typing import Dict, Any, List, Optional
from pathlib import Path
from config import CATALOGO_KPIS_FILE, CONFIG_REGLAS_FILE, DATABASE_MODELOS_FILE, CUSTOM_MODELS_FILE

class ReglasAxioma:
    """Cerebro de Reglas, Modelos y Catálogos de AXIOMA 2.0."""

    def __init__(self):
        self.catalogo_kpis = self._cargar_json(CATALOGO_KPIS_FILE)
        self.config_reglas = self._cargar_json(CONFIG_REGLAS_FILE)
        self.database_modelos = self._cargar_json(DATABASE_MODELOS_FILE)
        self.custom_models = self._cargar_json(CUSTOM_MODELS_FILE)
        self.alias_map = self.catalogo_kpis.get("mapa_alias_columnas", {})

    def _cargar_json(self, path: Path) -> Dict[str, Any]:
        if not path.exists():
            return {}
        try:
            with open(path, "r", encoding="utf-8") as f:
                return json.load(f)
        except:
            return {}

    def normalizar_nombre_kpi(self, nombre_kpi: str) -> str:
        """Resuelve sinónimos y alias usando el catálogo maestro de AXIOMA."""
        k = str(nombre_kpi).strip()
        if k in self.alias_map:
            return self.alias_map[k]
        k_lower = k.lower()
        for alias, canonic in self.alias_map.items():
            if alias.lower() == k_lower:
                return canonic
        return k

    def obtener_modelos_disponibles(self) -> Dict[str, Any]:
        """Retorna todos los modelos de campaña fusionando la base con personalizaciones."""
        merged = {}
        for cid, camp in self.database_modelos.items():
            if cid in self.custom_models:
                c_over = self.custom_models[cid]
                merged[cid] = {
                    **camp,
                    "metadata": {**camp.get("metadata", {}), **c_over.get("metadata", {})},
                    "gateway": {**camp.get("gateway", {}), **c_over.get("gateway", {})},
                    "umbrales": {**camp.get("umbrales", {}), **c_over.get("umbrales", {})},
                    "modificadores": c_over.get("modificadores", camp.get("modificadores", [])),
                    "pagos_unitarios": c_over.get("pagos_unitarios", camp.get("pagos_unitarios", [])),
                    "is_customized": True
                }
            else:
                merged[cid] = {**camp, "is_customized": False}
        return merged

    def buscar_modelo_por_agente(self, lob: str, sublob: str, antiguedad: str) -> Optional[Dict[str, Any]]:
        """Identifica el modelo exacto que le corresponde a un agente según LOB, SubLOB y antigüedad."""
        modelos = self.obtener_modelos_disponibles()
        lob_clean = (lob or "").upper().replace(" ", "_")
        sub_clean = (sublob or "").upper().replace(" ", "_")
        ant_clean = (antiguedad or "").upper()

        es_antiguo = ("ANTIGUO" in ant_clean or "> 3" in ant_clean or "TODAS" in ant_clean)
        es_nuevo = ("NUEVO" in ant_clean or "< 3" in ant_clean)

        # 1. Búsqueda directa por ID de modelo
        for mid, m in modelos.items():
            meta = m.get("metadata", {})
            m_lob = (meta.get("lob", "")).upper().replace(" ", "_")
            m_sub = (meta.get("sublob", "")).upper().replace(" ", "_")
            m_ant = (meta.get("antiguedad", "")).upper()

            if (m_lob in lob_clean or lob_clean in m_lob) and (m_sub in sub_clean or sub_clean in m_sub):
                if es_antiguo and "ANTIGUO" in m_ant:
                    return m
                if es_nuevo and "NUEVO" in m_ant:
                    return m
                if "TODAS" in m_ant:
                    return m

        # Fallback inteligente por LOB o palabra clave (UNIT_A, UNIT_B, BO, LOWI)
        for mid, m in modelos.items():
            if "UNIT_B" in mid.upper() and ("UNIT_A 2" in lob_clean or "UNIT_B" in lob_clean):
                if es_antiguo and "ANTIGUO" in mid.upper():
                    return m
            elif "MASS_NLM" in mid.upper() and ("UNIT_A" in lob_clean and "UNIT_A 2" not in lob_clean):
                if es_antiguo and "ANTIGUO" in mid.upper():
                    return m

        # Si aún no lo encuentra, tomar el primer modelo UNIT_A como base de referencia
        for mid, m in modelos.items():
            if "MASS_NLM_Antiguos" in mid:
                return m

        return list(modelos.values())[0] if modelos else None

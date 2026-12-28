import json
import urllib.request
import urllib.error
from typing import Dict, Any, List, Optional
from pathlib import Path
from config import AGENTES_ROSTER_FILE, NOVEDADES_FILE, DEFAULT_AGENTES_ENDPOINT

class MotorNovedades:
    """Manejo de Roster, Novedades, Ausentismos y consumo de Nómina en Vivo."""

    def __init__(self):
        self.agentes_map: Dict[str, Dict[str, Any]] = {}
        self.novedades_map: Dict[str, List[Dict[str, Any]]] = {}
        self.cargar_datos_locales()

    def cargar_datos_locales(self):
        """Carga roster local y novedades registradas."""
        if AGENTES_ROSTER_FILE.exists():
            try:
                with open(AGENTES_ROSTER_FILE, "r", encoding="utf-8") as f:
                    lista = json.load(f)
                    for ag in lista:
                        cid = str(ag.get("id_ccms", "")).strip()
                        if cid:
                            self.agentes_map[cid] = ag
                        # Mapear también por citrix / usuario red para cruce flexible
                        citrix = str(ag.get("citrix", "")).strip().lower()
                        if citrix:
                            self.agentes_map[f"citrix:{citrix}"] = ag
            except Exception as e:
                print(f"Advertencia al cargar roster: {e}")

        if NOVEDADES_FILE.exists():
            try:
                with open(NOVEDADES_FILE, "r", encoding="utf-8") as f:
                    self.novedades_map = json.load(f)
            except:
                self.novedades_map = {}

    def sincronizar_endpoint_agentes(self, url: str = DEFAULT_AGENTES_ENDPOINT) -> Dict[str, Any]:
        """Intenta sincronizar agentes desde el endpoint remoto o réplica local."""
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "AXIOMA_2.0/Suite"})
            with urllib.request.urlopen(req, timeout=4) as response:
                if response.status == 200:
                    data = json.loads(response.read().decode("utf-8"))
                    if isinstance(data, list) and len(data) > 0:
                        with open(AGENTES_ROSTER_FILE, "w", encoding="utf-8") as f:
                            json.dump(data, f, ensure_ascii=False, indent=2)
                        self.cargar_datos_locales()
                        return {"exito": True, "total": len(data), "mensaje": f"Sincronizados {len(data)} agentes desde {url}"}
        except Exception as e:
            return {"exito": False, "total": len(self.agentes_map), "mensaje": f"Endpoint no disponible ({str(e)}). Usando base local."}
        return {"exito": False, "total": len(self.agentes_map), "mensaje": "Respuesta no válida del endpoint."}

    def buscar_agente(self, identificador: str) -> Optional[Dict[str, Any]]:
        """Busca agente por ID CCMS, BMS o Citrix."""
        if not identificador:
            return None
        clean_id = str(identificador).strip()
        if clean_id.endswith(".0"):
            clean_id = clean_id[:-2]

        if clean_id in self.agentes_map:
            return self.agentes_map[clean_id]

        citrix_key = f"citrix:{clean_id.lower()}"
        if citrix_key in self.agentes_map:
            return self.agentes_map[citrix_key]

        return None

    def obtener_novedad_agente(self, ccms_id: str) -> Dict[str, Any]:
        """Calcula días efectivos y ausentismos registrados para el corte de nómina."""
        clean_id = str(ccms_id).strip()
        novedades = self.novedades_map.get(clean_id, [])
        dias_laborados = 30
        ausentismos = 0
        incapacidades = 0

        for nov in novedades:
            tipo = nov.get("tipo", "").upper()
            dias = int(nov.get("dias", 1))
            if "AUS" in tipo:
                ausentismos += dias
            elif "INCAPACIDAD" in tipo:
                incapacidades += dias

        dias_laborados = max(0, 30 - ausentismos - incapacidades)
        return {
            "dias_laborados": dias_laborados,
            "ausentismos": ausentismos,
            "incapacidades": incapacidades,
            "prorrateo_factor": round(dias_laborados / 30.0, 4),
            "novedades_detalle": novedades
        }

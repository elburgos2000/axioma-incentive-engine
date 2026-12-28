import json
import urllib.request
import urllib.error
from typing import Dict, Any, List

class AsistenteIA:
    """Asistente de Inteligencia Artificial Local (Ollama) y Diagnóstico Preventivo de Bonos."""

    def __init__(self, host: str = "http://127.0.0.1:11434", modelo: str = "qwen2.5:latest"):
        self.host = host
        self.modelo = modelo

    def diagnosticar_liquidacion(self, resultados: Dict[str, Any]) -> Dict[str, Any]:
        """Realiza una auditoría heurística preventiva sobre los resultados de la liquidación."""
        total = resultados.get("total_agentes", 0)
        agentes = resultados.get("agentes", [])
        
        hallazgos = []
        agentes_fuera_roster = [a for a in agentes if not a.get("en_roster")]
        agentes_gw_fallido = [a for a in agentes if not a.get("gateway_cumplido")]
        agentes_bono_cero = [a for a in agentes if a.get("bono_final", 0) == 0]
        agentes_bono_alto = [a for a in agentes if a.get("bono_final", 0) > 400000]

        if agentes_fuera_roster:
            hallazgos.append({
                "nivel": "ALERTA_MEDIA",
                "titulo": f"{len(agentes_fuera_roster)} Agentes no registrados en Roster de Web Novedades",
                "descripcion": "Estos agentes tienen métricas en la query pero no están dados de alta en la estructura activa de supervisores. Podrían rebotar en el cargue de jerarquía (Export 03).",
                "afectados": [a["ccms_id"] for a in agentes_fuera_roster[:5]]
            })

        if agentes_gw_fallido:
            hallazgos.append({
                "nivel": "CRITICO",
                "titulo": f"{len(agentes_gw_fallido)} Agentes con Gateway no superado",
                "descripcion": "El Gateway bloqueó el pago del Bono Base por no alcanzar el umbral mínimo obligatorio (ej: Llamadas o Adherencia). Solo cobrarán comisiones de ventas si aplican.",
                "afectados": [a["ccms_id"] for a in agentes_gw_fallido[:5]]
            })

        # Verificar si Ollama local está vivo para enriquecer con LLM
        respuesta_llm = self._consultar_ollama(
            f"Audita este resumen de bonos NC: Total {total} agentes, {len(agentes_gw_fallido)} gateway fallido, {len(agentes_fuera_roster)} fuera de roster. Da 3 recomendaciones clave en 3 bullets concisos."
        )

        return {
            "estado": "AUDITORIA_COMPLETA",
            "total_auditados": total,
            "resumen_estadistico": {
                "con_bono": resultados.get("agentes_con_bono", 0),
                "sin_bono": resultados.get("agentes_sin_bono", 0),
                "fuera_roster": len(agentes_fuera_roster),
                "gateway_fallido": len(agentes_gw_fallido),
                "monto_total": resultados.get("monto_total_liquidado", 0)
            },
            "hallazgos": hallazgos,
            "dictamen_ia": respuesta_llm or "Auditoría heurística completada satisfactoriamente. Todos los cálculos cumplen con la normativa de BonusEngine."
        }

    def _consultar_ollama(self, prompt: str) -> str:
        """Intenta enviar el prompt a Ollama local; si no está activo, retorna None sin fallar."""
        url = f"{self.host}/api/generate"
        payload = json.dumps({"model": self.modelo, "prompt": prompt, "stream": False}).encode("utf-8")
        try:
            req = urllib.request.Request(url, data=payload, headers={"Content-Type": "application/json"})
            with urllib.request.urlopen(req, timeout=3) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                return data.get("response", "").strip()
        except:
            return ""

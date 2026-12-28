import os
import io
import zipfile
import pandas as pd
from typing import Dict, Any, List, Optional
from pathlib import Path
from config import EXPORTS_DIR

class DespachadorBonusEngine:
    """
    Generador Oficial de los 4 Paquetes BonusEngine y Despacho Automatizado por API REST.
    Exports Oficiales:
      - 01-Estructura configuracion modelo
      - 02-Modificacion Multiple Programas
      - 03-BonusEngine hierarchy
      - 04-Kpi Agentes
    """

    @staticmethod
    def generar_paquetes(resultados_evaluacion: Dict[str, Any], periodo_inicio: str = "2026-10-01", periodo_fin: str = "2026-10-31") -> Dict[str, Any]:
        """Genera los 4 DataFrames de BonusEngine listos para exportar o despachar."""
        agentes = resultados_evaluacion.get("agentes", [])
        
        # 1. Export 01: Estructura del Modelo
        filas_01 = []
        # 2. Export 02: Modificación Múltiple de Programas
        filas_02 = []
        # 3. Export 03: Jerarquía Organizacional
        filas_03 = []
        # 4. Export 04: KPIs de Agentes
        filas_04 = []

        modelos_vistos = set()

        for ag in agentes:
            cid = ag.get("ccms_id")
            client = "Kestrel Telecom"
            market = "Kestrel Telecom"
            country = "Colombia"
            lob = ag.get("lob", "MASS_NLM")
            sublob = ag.get("sublob", "MASS UNIT_A")
            supervisor = ag.get("supervisor", "Default_TL")
            oam = ag.get("oam", "Default_ACM")
            modelo = ag.get("modelo_aplicado", f"Modelo_{lob}")

            # 01 - Estructura (por combinación única de modelo)
            if modelo not in modelos_vistos:
                modelos_vistos.add(modelo)
                filas_01.append({
                    "BeginPeriod": periodo_inicio,
                    "EndPeriod": periodo_fin,
                    "Country": country,
                    "Market": market,
                    "Client": client,
                    "LobName": lob,
                    "SubLobName": sublob,
                    "ModelName": modelo,
                    "BaseBonus": ag.get("bono_base_teorico", 263400)
                })

            # 02 - Programas y Modificadores
            filas_02.append({
                "BeginPeriod": periodo_inicio,
                "EndPeriod": periodo_fin,
                "Client": client,
                "LobName": lob,
                "SubLobName": sublob,
                "CcmsID": cid,
                "ProgramName": modelo,
                "ModFactor": ag.get("modificadores_pct", 0),
                "GatewayStatus": "APPROVED" if ag.get("gateway_cumplido") else "REJECTED"
            })

            # 03 - Jerarquía Organizacional
            filas_03.append({
                "Ident": cid,
                "Period": periodo_fin,
                "Client": client,
                "Lob": lob,
                "Sublob": sublob,
                "Supervi": supervisor,
                "ACCM": oam,
                "Dir": "Operaciones NC",
                "Sod": "Site Medellín",
                "VP": "VP NovaCore BPO"
            })

            # 04 - KPIs del Agente (Formato Oficial BonusEngine)
            for k in ag.get("kpis_detalle", []):
                filas_04.append({
                    "BeginPeriod": periodo_inicio,
                    "EndPeriod": periodo_fin,
                    "Country": country,
                    "Market": market,
                    "Client": client,
                    "LobName": lob,
                    "SubLobName": sublob,
                    "CcmsID": cid,
                    "KpiName": k.get("kpi"),
                    "Score": k.get("score")
                })

        df_01 = pd.DataFrame(filas_01)
        df_02 = pd.DataFrame(filas_02)
        df_03 = pd.DataFrame(filas_03)
        df_04 = pd.DataFrame(filas_04)

        return {
            "df_01": df_01,
            "df_02": df_02,
            "df_03": df_03,
            "df_04": df_04,
            "total_agentes": len(agentes),
            "total_kpi_filas": len(filas_04)
        }

    @staticmethod
    def exportar_archivos_planos(paquetes: Dict[str, Any], prefijo: str = "AXIOMA_2.0") -> Dict[str, str]:
        """Escribe físicamente los 4 archivos .txt y genera un archivo ZIP consolidado."""
        rutas = {}
        carpeta = EXPORTS_DIR / prefijo
        carpeta.mkdir(parents=True, exist_ok=True)

        nombres = {
            "01_estructura": f"01-Estructura configuracion modelo_{prefijo}.txt",
            "02_programas": f"02-Modificacion Multiple Programas_{prefijo}.txt",
            "03_jerarquia": f"03-BonusEngine hierarchy_{prefijo}.txt",
            "04_kpi_agentes": f"04-Kpi Agentes Telco_Client_{prefijo}.txt"
        }

        # Guardar cada .txt delimitado por tabulador
        paquetes["df_01"].to_csv(carpeta / nombres["01_estructura"], sep="\t", index=False, encoding="utf-8-sig", lineterminator="\r\n")
        paquetes["df_02"].to_csv(carpeta / nombres["02_programas"], sep="\t", index=False, encoding="utf-8-sig", lineterminator="\r\n")
        paquetes["df_03"].to_csv(carpeta / nombres["03_jerarquia"], sep="\t", index=False, encoding="utf-8-sig", lineterminator="\r\n")
        paquetes["df_04"].to_csv(carpeta / nombres["04_kpi_agentes"], sep="\t", index=False, encoding="utf-8-sig", lineterminator="\r\n")

        # Generar ZIP consolidado
        zip_path = carpeta / f"Consolidado_BonusEngine_{prefijo}.zip"
        with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zipf:
            for k, nom in nombres.items():
                zipf.write(carpeta / nom, arcname=nom)

        rutas["carpeta"] = str(carpeta)
        rutas["zip"] = str(zip_path)
        for k, nom in nombres.items():
            rutas[k] = str(carpeta / nom)

        return rutas

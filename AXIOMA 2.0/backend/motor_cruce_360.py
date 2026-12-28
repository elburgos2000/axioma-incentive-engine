import os
from typing import Dict, Any, List, Optional, Tuple
from reglas_axioma import ReglasAxioma
from motor_novedades import MotorNovedades
from lector_fuentes import LectorFuentesKPIs

def alinear_escalas(score: float, meta: float, kpi_name: str) -> Tuple[float, float]:
    """
    Normaliza escalas entre proporciones decimales (0.0 a 1.0) y porcentajes base 100 (0 a 100).
    Respeta KPIs enteros como llamadas, segundos AHT, deltas, ausentismos en días o ventas.
    """
    k_upper = kpi_name.upper()
    # Si es métrica entera o de tiempo/ventas, no tocar escala
    if any(term in k_upper for term in ["LLAMADA", "AHT", "VENTA", "FIJO", "MOVIL", "TV", "CANJE", "CASOS", "TICKETS"]):
        return score, meta

    # Si score está entre 0 y 1.2 (ej: 0.9748) y la meta está en escala porcentual > 1.5 (ej: 92.0 o 70.0)
    if 0.0 <= score <= 1.2 and meta > 1.5:
        return score * 100.0, meta
    # Si meta está en proporción decimal <= 1.2 (ej: 0.92) y score está en escala > 1.5 (ej: 97.48)
    if score > 1.5 and 0.0 <= meta <= 1.2:
        return score, meta * 100.0

    return score, meta

class MotorCruce360:
    """
    Motor de Cruce Omnisciente 360° para AXIOMA 2.0:
    Cruza los KPIs de la Plantilla 4 o Query SQL con el Roster de Web Novedades
    y las Reglas de Negocio de AXIOMA / BonusEngine.
    """

    def __init__(self):
        self.reglas = ReglasAxioma()
        self.novedades = MotorNovedades()

    def procesar_fuente_y_cruzar(self, datos_fuente: Dict[str, Any]) -> Dict[str, Any]:
        """Toma el resultado de LectorFuentesKPIs y genera la liquidación y ficha 360° por cada agente."""
        if not datos_fuente.get("exito"):
            return {
                "exito": False,
                "error": datos_fuente.get("error", "Error al procesar fuente de KPIs."),
                "total_agentes": 0,
                "agentes": []
            }

        agentes_crudos = datos_fuente.get("agentes", {})
        resultados_agentes = []
        total_bonos_liquidado = 0.0
        agentes_con_bono = 0
        agentes_en_roster = 0

        for cid, ag_data in agentes_crudos.items():
            kpis_raw = ag_data.get("kpis", {})
            meta_raw = ag_data.get("metadata", {})

            # 1. Búsqueda en Web Novedades
            info_roster = self.novedades.buscar_agente(cid)
            nov_info = self.novedades.obtener_novedad_agente(cid)

            if info_roster:
                nombre = info_roster.get("nombre", meta_raw.get("nombre", "Sin Nombre"))
                supervisor = info_roster.get("coordinador", meta_raw.get("coordinador", "Sin Supervisor"))
                oam = info_roster.get("oam", "N/A")
                lob = info_roster.get("lob", meta_raw.get("lob", "MASS UNIT_A"))
                sublob = info_roster.get("sublob", meta_raw.get("sublob", "MASS UNIT_A"))
                antiguedad = info_roster.get("estado_antiguedad", "ANTIGUO")
                en_roster = True
                agentes_en_roster += 1
            else:
                nombre = meta_raw.get("nombre", f"Agente {cid}")
                supervisor = meta_raw.get("coordinador", "Por Asignar")
                oam = "N/A"
                lob = meta_raw.get("lob", "MASS UNIT_A")
                sublob = meta_raw.get("sublob", "MASS UNIT_A")
                antiguedad = "ANTIGUO"
                en_roster = False

            # 2. Búsqueda de Modelo de Bonos en AXIOMA
            modelo = self.reglas.buscar_modelo_por_agente(lob, sublob, antiguedad)
            if not modelo:
                modelo = {
                    "title": f"Modelo Genérico {lob}",
                    "metadata": {"bono_base": 263400},
                    "gateway": {},
                    "umbrales": {},
                    "modificadores": [],
                    "pagos_unitarios": []
                }

            bono_base = float(modelo.get("metadata", {}).get("bono_base", 263400))
            gateway_cfg = modelo.get("gateway", {})
            umbrales_cfg = modelo.get("umbrales", {})
            modificadores_cfg = modelo.get("modificadores", [])
            pagos_unit_cfg = modelo.get("pagos_unitarios", [])

            # Normalizar los nombres de KPIs leídos con el catálogo maestro
            kpis_normalizados = {}
            for k, val in kpis_raw.items():
                k_norm = self.reglas.normalizar_nombre_kpi(k)
                kpis_normalizados[k_norm] = val

            kpis_detalle = []
            alertas_agente = []

            if not en_roster:
                alertas_agente.append("⚠️ Agente presente en la Query pero NO registrado en el Roster de Web Novedades.")

            # 3. Evaluar Gateway
            gateway_cumplido = True
            if gateway_cfg and gateway_cfg.get("kpi"):
                gw_raw_kpi = gateway_cfg.get("kpi")
                gw_norm_kpi = self.reglas.normalizar_nombre_kpi(gw_raw_kpi)
                gw_op = gateway_cfg.get("operador", ">=")
                gw_meta_raw = float(gateway_cfg.get("meta", 0))
                gw_score_raw = kpis_normalizados.get(gw_norm_kpi, kpis_raw.get(gw_raw_kpi, 0.0))

                # Alinear escalas porcentuales
                gw_score_eval, gw_meta_eval = alinear_escalas(gw_score_raw, gw_meta_raw, gw_raw_kpi)

                if gw_op == "<=" and gw_score_eval > gw_meta_eval:
                    gateway_cumplido = False
                elif gw_op == ">=" and gw_score_eval < gw_meta_eval:
                    gateway_cumplido = False
                elif gw_op == "<" and gw_score_eval >= gw_meta_eval:
                    gateway_cumplido = False
                elif gw_op == ">" and gw_score_eval <= gw_meta_eval:
                    gateway_cumplido = False

                kpis_detalle.append({
                    "kpi": gw_raw_kpi,
                    "tipo": "GATEWAY",
                    "score": round(gw_score_raw, 4),
                    "meta": f"{gw_op} {gw_meta_raw}",
                    "cumple": gateway_cumplido,
                    "impacto_pct": 0 if gateway_cumplido else -100,
                    "estado": "Aprobado" if gateway_cumplido else "Fallido (Bloquea Bono Base)"
                })

                if not gateway_cumplido:
                    alertas_agente.append(f"⛔ Gateway {gw_raw_kpi} fallido (Real: {gw_score_eval:.1f} vs Meta: {gw_op} {gw_meta_eval:.1f}).")

            # 4. Evaluar Umbrales Core
            factor_esquema = 1.0
            if umbrales_cfg and umbrales_cfg.get("kpi"):
                u_raw_kpi = umbrales_cfg.get("kpi")
                u_norm_kpi = self.reglas.normalizar_nombre_kpi(u_raw_kpi)
                u_score_raw = kpis_normalizados.get(u_norm_kpi, kpis_raw.get(u_raw_kpi, 0.0))
                escalones = umbrales_cfg.get("escalones", [])

                factor_esquema = 0.0
                escalon_alcanzado = "Sin Cumplimiento"
                for esc in escalones:
                    emin = float(esc.get("min", 0))
                    emax = float(esc.get("max", 1))
                    s_eval, emin_eval = alinear_escalas(u_score_raw, emin, u_raw_kpi)
                    _, emax_eval = alinear_escalas(u_score_raw, emax, u_raw_kpi)

                    if emin_eval <= s_eval <= emax_eval:
                        factor_esquema = float(esc.get("impacto", 1.0))
                        escalon_alcanzado = esc.get("nombre", "Cumplido")
                        break

                kpis_detalle.append({
                    "kpi": u_raw_kpi,
                    "tipo": "UMBRAL_CORE",
                    "score": round(u_score_raw, 4),
                    "meta": escalon_alcanzado,
                    "cumple": factor_esquema > 0,
                    "impacto_pct": round(factor_esquema * 100, 1),
                    "estado": f"Logro: {round(factor_esquema * 100)}%"
                })

            # 5. Evaluar Modificadores
            total_modificadores_pct = 0.0
            for mod in modificadores_cfg:
                m_raw_kpi = mod.get("kpi", "")
                m_norm_kpi = self.reglas.normalizar_nombre_kpi(m_raw_kpi)
                m_score_raw = kpis_normalizados.get(m_norm_kpi, kpis_raw.get(m_raw_kpi, 0.0))
                m_min = float(mod.get("min", 0))
                m_max = float(mod.get("max", 1))
                m_impacto = float(mod.get("impacto", 0))

                s_eval, m_min_eval = alinear_escalas(m_score_raw, m_min, m_raw_kpi)
                _, m_max_eval = alinear_escalas(m_score_raw, m_max, m_raw_kpi)

                aplica_mod = False
                if m_min_eval <= s_eval <= m_max_eval:
                    aplica_mod = True
                    total_modificadores_pct += m_impacto

                kpis_detalle.append({
                    "kpi": m_raw_kpi,
                    "tipo": "MODIFICADOR",
                    "score": round(m_score_raw, 4),
                    "meta": f"Rango [{m_min} - {m_max}]",
                    "cumple": not aplica_mod if m_impacto < 0 else aplica_mod,
                    "impacto_pct": round(m_impacto * 100, 1) if aplica_mod else 0.0,
                    "estado": f"Afectación {round(m_impacto*100)}%" if aplica_mod else "Sin Penalización"
                })

                if aplica_mod and m_impacto < 0:
                    alertas_agente.append(f"📉 Modificador penalizado: {m_raw_kpi} ({round(m_impacto*100)}%).")

            # 6. Evaluar Ventas / Pagos Unitarios
            total_ventas_dinero = 0.0
            for p_unit in pagos_unit_cfg:
                concepto = p_unit.get("concepto", "")
                val_unit = float(p_unit.get("valor", 0))
                c_norm = self.reglas.normalizar_nombre_kpi(concepto)
                unidades = kpis_normalizados.get(c_norm, kpis_raw.get(concepto, 0.0))

                subtotal = unidades * val_unit
                total_ventas_dinero += subtotal

                if unidades > 0:
                    kpis_detalle.append({
                        "kpi": concepto,
                        "tipo": "VENTA_UNITARIA",
                        "score": int(unidades),
                        "meta": f"${int(val_unit):,} c/u",
                        "cumple": True,
                        "impacto_pct": 0,
                        "impacto_dinero": subtotal,
                        "estado": f"${int(subtotal):,} COP"
                    })

            # 7. Liquidación Monetaria Final
            prorrateo = nov_info.get("prorrateo_factor", 1.0)
            dias_lab = nov_info.get("dias_laborados", 30)

            if gateway_cumplido:
                base_esquema = bono_base * factor_esquema
                base_con_modificadores = base_esquema * max(0.0, (1.0 + total_modificadores_pct))
                bono_base_liquidado = base_con_modificadores * prorrateo
            else:
                bono_base_liquidado = 0.0

            bono_total = max(0.0, round(bono_base_liquidado + total_ventas_dinero))

            if bono_total > 0:
                agentes_con_bono += 1
            total_bonos_liquidado += bono_total

            resultados_agentes.append({
                "ccms_id": cid,
                "nombre": nombre,
                "supervisor": supervisor,
                "oam": oam,
                "lob": lob,
                "sublob": sublob,
                "antiguedad": antiguedad,
                "dias_laborados": dias_lab,
                "prorrateo": prorrateo,
                "en_roster": en_roster,
                "modelo_aplicado": modelo.get("title", f"Modelo {lob}"),
                "bono_base_teorico": bono_base,
                "gateway_cumplido": gateway_cumplido,
                "factor_esquema": factor_esquema,
                "modificadores_pct": round(total_modificadores_pct * 100, 1),
                "ventas_comisiones": total_ventas_dinero,
                "bono_final": bono_total,
                "alertas": alertas_agente,
                "kpis_detalle": kpis_detalle
            })

        return {
            "exito": True,
            "total_agentes": len(resultados_agentes),
            "agentes_en_roster": agentes_en_roster,
            "agentes_fuera_roster": len(resultados_agentes) - agentes_en_roster,
            "agentes_con_bono": agentes_con_bono,
            "agentes_sin_bono": len(resultados_agentes) - agentes_con_bono,
            "monto_total_liquidado": total_bonos_liquidado,
            "promedio_bono": round(total_bonos_liquidado / len(resultados_agentes)) if resultados_agentes else 0,
            "agentes": resultados_agentes
        }

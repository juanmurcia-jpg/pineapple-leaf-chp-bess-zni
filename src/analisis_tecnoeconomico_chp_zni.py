#!/usr/bin/env python3
"""
analisis_tecnoeconomico_chp_zni.py
==================================
Análisis Tecnoeconómico (TEA) completo y de riesgo financiero (Monte Carlo N = 10,000)
del Módulo Energético CHP–BESS Off-Grid (Sección S6: Gasificador Downdraft 115 kWe
Config #2 calibrado con Hoja Exp. PQI-54 + Presecador + Silo Seco + BESS LiFePO4 150 kWh)
acoplado a las demandas horarias reales de SimPy DES-Opt (S1–S6: 351.51 MWh/año).

Incluye:
  1. Desglose bottom-up de CAPEX (PEC -> FCI -> TCI) por equipo S6 (G-601..G-611).
  2. Estructura detallada de OPEX (fijo, variable, diésel residual DES, overhauls años 5/10,
     reemplazo celdas BESS año 10, horizonte 15 años alineado con DES-Opt).
  3. Flujo de Caja Libre (FCL) después de impuestos (renta 35%, WACC 15%, IPC 5.3%)
     modelando explícitamente los incentivos colombianos Ley 1715/2014 y Ley 2099/2021
     (IVA 0%, arancel 0%, deducción especial 50%, depreciación acelerada 33.3%/año en 3 años)
     + cofinanciación FAZNI (0% / 30%) + sensibilidad bonos de carbono (0–20 USD/t CO2e).
  4. Indicadores completos: VPN, TIR, Payback simple, Payback descontado (DPB), B/C,
     LCOE (COP/kWh y USD/kWh), LCOH, Costo de Abatimiento de Carbono (MAC) y puntos de equilibrio.
  5. Análisis de sensibilidad determinístico (Diagrama de Tornado ±25%, 7 variables) y
     estocástico (Monte Carlo N = 10,000 iteraciones -> P(VPN > 0), VaR 5%, P50, P95).
"""

from __future__ import annotations
import json
import math
import os
import numpy as np
from scipy.optimize import brentq

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ==============================================================================
# 0. PARÁMETROS BASE JUSTIFICADOS (COLOMBIA ZNI · HORIZONTE 15 AÑOS · LEY 1715)
# ==============================================================================
HORIZON_YR = 15            # Alineado con vida útil DES-Opt de la biorrefinería (S1-S6)
WACC = 0.15                # Tasa de descuento real/nominal de proyecto industrial ZNI (Tesis)
IPC = 0.053                # Inflación anual proyectada (Tesis 407 / proyección LP Colombia)
TAX_RATE = 0.35            # Tarifa general impuesto de renta Colombia (Art. 240 E.T.)
IVA_RATE = 0.19            # Tarifa general IVA Colombia (excluido bajo Ley 1715/2099)
TRM_BASE = 4150.0          # COP / USD
DIESEL_TARIFF_BASE = 1400.0 # COP / kWh ZNI Bajo Atrato (transporte fluvial diésel)
WC_FRAC = 0.05             # Capital de trabajo = 5% FCI (repuestos/aceite/filtros; recup. año 15)
SALVAGE_FRAC = 0.10        # Valor de salvamento al año 15 = 10% FCI (sin inflación excesiva)

# Demanda energética y métricas físicas acopladas desde SimPy DES (50 campañas × 8,760 h)
DEM_MWH_YR = 351.505
E0_DSL_MWH = 351.505
E1_DSL_MWH = 94.483
E2_DSL_MWH = 7.631
E1_BM_S502_T = 0.213 / 100.0 * (1936.0 * 265 / 1000.0)   # ~1.09 t MS/a de S-502
E2_BM_S502_T = 10.545 / 100.0 * (1936.0 * 265 / 1000.0)  # ~54.10 t MS/a de S-502
E1_CO2_AVOID_T = 196.31
E2_CO2_AVOID_T = 262.69
E1_Q_DH_MWH = 350.82
E2_Q_DH_MWH = 478.01

# Desglose bottom-up de CAPEX por sub-equipo (Ankur FGB-120 base instalado ZNI = $310k + BESS $58k)
CAPEX_BREAKDOWN_USD = {
    "chp_items": [
        {"tag": "G-601 / G-602", "desc": "Picador S-501 + Presecador acoplado (150 kW_th) + Silo Pulmón Seco (6.0 t MS) + Tornillo", "pec_usd": 52000, "share_pct": 16.8},
        {"tag": "G-603 / G-604", "desc": "Gasificador Downdraft 115 kWe (parrilla móvil <880 °C) + Precalentador aire 400 °C", "pec_usd": 68000, "share_pct": 21.9},
        {"tag": "G-605 / G-606", "desc": "Tren limpieza/enfriamiento gas (Ciclón + HB1 + HB2 + Scrubber + Filtro seguridad)", "pec_usd": 34000, "share_pct": 11.0},
        {"tag": "G-607 / G-608 / G-609", "desc": "Motor ICE syngas 115 kWe + Recup. térmica camisa/escape + Tablero sincronismo/ATS", "pec_usd": 82000, "share_pct": 26.5},
        {"tag": "Instalación ZNI", "desc": "Montaje mecánico/eléctrico, tubería térmica, obra civil, flete fluvial Bajo Atrato + Ing. & Cont. 15%", "pec_usd": 74000, "share_pct": 23.9},
    ],
    "bess_items": [
        {"tag": "G-610a", "desc": "Banco baterías LiFePO₄ industrial 150 kWh (rack IP54, 4,500 ciclos @ 85% DoD)", "pec_usd": 33000, "share_pct": 56.9},
        {"tag": "G-610b", "desc": "Inversor bidireccional 60 kW + BMS + protecciones DC/AC", "pec_usd": 14500, "share_pct": 25.0},
        {"tag": "G-610c", "desc": "Contenedor climatizado Chocó + montaje + comisionamiento ZNI", "pec_usd": 10500, "share_pct": 18.1},
    ],
    "fci_chp_ankur_usd": 310000.0,
    "fci_bess_usd": 58000.0,
    "fci_chp_cpc_usd": 520000.0,
    "fci_chp_tesis_usd": 620000.0,
}

# Justificación formal de cada parámetro adoptado (para tabla/prosa de tesis)
PARAMETER_JUSTIFICATIONS = [
    {
        "param": "Horizonte de evaluación = 15 años",
        "value": "15 años (con overhauls ICE años 5/10 y reemplazo BESS año 10)",
        "justification": "Alinea el módulo energético S6 con la vida útil de la biorrefinería completa en DES-Opt (15 años, N_LIFE = 15) y captura la vida económica real de un gasificador industrial (15–20 años), incorporando explícitamente el reemplazo de celdas LiFePO₄ al año 10 (vida útil ~4,500 ciclos @ 85% DoD = 10–12 años) al 60% del costo inicial por curva de aprendizaje."
    },
    {
        "param": "Incentivos Ley 1715 / Ley 2099",
        "value": "IVA 0%, arancel 0%, deducción renta 50%, depr. acelerada 33.3%/a (3 años)",
        "justification": "La gasificación de biomasa residual y el almacenamiento BESS son Fuentes No Convencionales de Energía (FNCE) elegibles ante UPME en Colombia (Ley 1715 de 2014 modificada por Ley 2099 de 2021). Se aplica rigor tributario: la deducción especial del 50% y la depreciación acelerada se calculan únicamente sobre la inversión neta del inversionista (excluyendo la porción subsidiada por FAZNI) con tarifa de renta corporativa del 35% (Art. 240 E.T.)."
    },
    {
        "param": "Cofinanciación FAZNI",
        "value": "0% (base privada) y 30% (escenario institucional ZNI)",
        "justification": "El Fondo de Apoyo Financiero para la Energización de las Zonas No Interconectadas (FAZNI / IPSE–MinMinas) cofinancia proyectos productivos renovables en Chocó/Bajo Atrato; el 30% replica el escenario conservador de Arenas Castellanos (Tesis 407) frente a cofinanciaciones históricas ZNI que superan el 50%."
    },
    {
        "param": "Tasa de descuento (WACC) e IPC",
        "value": "WACC = 15.0% EA · IPC = 5.3% EA · TRM = 4,150 COP/USD",
        "justification": "Mantiene estricta consistencia con el costo de capital de la Tesis Doctoral (15% nominal en COP para proyectos agroindustriales en ZNI) y con la tasa de inflación de largo plazo empleada en la calibración financiera M4 (5.3%/año)."
    },
    {
        "param": "Tarifa de referencia Diésel ZNI",
        "value": "1,400 COP/kWh (sensibilidad 1,050–1,750 COP/kWh)",
        "justification": "Refleja el costo real de autogeneración diésel en el Bajo Atrato (precio ACPM sin subsidio pleno + sobrecosto de transporte fluvial + mantenimiento grupo electrógeno), equivalente a ~4,912 COP/L @ 0.285 L/kWh."
    },
    {
        "param": "Créditos de carbono y ceniza K₂O",
        "value": "Base conservadora = 0 USD/t CO₂e (sensibilidad 10–20 USD/t CO₂e)",
        "justification": "Se fija en $0 en el caso base para no depender de ingresos no garantizados; la sensibilidad cubre el impuesto nacional al carbono en Colombia (~$6–8 USD/t CO₂e) y bonos voluntarios verificados (hasta $20 USD/t CO₂e) sobre 262.7 t CO₂e/año evitadas en E2."
    },
]


# ==============================================================================
# 1. MOTOR DE FLUJO DE CAJA LIBRE (FCL) DESPUÉS DE IMPUESTOS — 15 AÑOS
# ==============================================================================
def evaluate_tea(
    scenario: str,              # "E0_Diesel" | "E1_CHP_Diesel" | "E2_CHP_BESS_Diesel"
    fci_chp_usd: float = 310000.0,
    fci_bess_usd: float = 58000.0,
    fazni_subsidy: float = 0.0,
    use_ley1715: bool = True,
    diesel_tariff: float = DIESEL_TARIFF_BASE,
    trm: float = TRM_BASE,
    wacc: float = WACC,
    ipc: float = IPC,
    bm_s502_cost_cop_kg: float = 0.0,
    carbon_price_usd_t: float = 0.0,
    autonomy_override_pct: float | None = None,
) -> dict:
    """Calcula el Flujo de Caja Libre incremental del módulo S6 frente a E0 (100% Diésel)
    en horizonte de 15 años con impuestos (35%), Ley 1715/2099, FAZNI y overhauls."""
    use_bess = (scenario == "E2_CHP_BESS_Diesel")
    if scenario == "E0_Diesel":
        # Costo nivelado de la línea base 100% diésel (después de escudo fiscal de gasto deducible)
        npv_cost_pre = 0.0
        npv_cost_after = 0.0
        kwh_disc = 0.0
        for yr in range(1, HORIZON_YR + 1):
            infl = (1.0 + ipc) ** (yr - 1)
            disc = (1.0 + wacc) ** yr
            c_dsl = DEM_MWH_YR * 1000.0 * diesel_tariff * infl
            npv_cost_pre += c_dsl / disc
            npv_cost_after += (c_dsl * (1.0 - TAX_RATE)) / disc
            kwh_disc += (DEM_MWH_YR * 1000.0) / disc
        return {
            "scenario": scenario,
            "fci_gross_MM": 0.0, "inv_net_MM": 0.0, "wc_MM": 0.0,
            "VPN_MM": 0.0, "TIR_pct": 0.0, "PB_simple_yr": 0.0, "DPB_yr": 0.0, "BC_ratio": 1.0,
            "LCOE_pretax_COP_kWh": round(npv_cost_pre / kwh_disc, 1),
            "LCOE_pretax_USD_kWh": round((npv_cost_pre / kwh_disc) / trm, 3),
            "LCOE_aftertax_COP_kWh": round(npv_cost_after / kwh_disc, 1),
            "LCOH_COP_kWh_th": 0.0,
            "MAC_USD_tCO2": 0.0,
            "annual_fcf_MM": [0.0] * (HORIZON_YR + 1),
            "cum_disc_fcf_MM": [0.0] * (HORIZON_YR + 1),
        }

    # Demanda residual diésel y emisiones evitadas
    if autonomy_override_pct is not None:
        dsl_mwh = DEM_MWH_YR * (1.0 - autonomy_override_pct / 100.0)
        co2_avoid_t = (DEM_MWH_YR - dsl_mwh) * 1000.0 * 0.285 * 2.68 / 1000.0
    else:
        dsl_mwh = E2_DSL_MWH if use_bess else E1_DSL_MWH
        co2_avoid_t = E2_CO2_AVOID_T if use_bess else E1_CO2_AVOID_T

    bm_s502_t = E2_BM_S502_T if use_bess else E1_BM_S502_T
    q_dh_mwh = E2_Q_DH_MWH if use_bess else E1_Q_DH_MWH

    # 1) CAPEX (FCI bruto, efecto IVA 19% sin Ley 1715, subsidio FAZNI, Capital de Trabajo)
    fci_base_usd = fci_chp_usd + (fci_bess_usd if use_bess else 0.0)
    iva_mult = 1.0 if use_ley1715 else (1.0 + IVA_RATE)
    fci_gross_cop = fci_base_usd * trm * iva_mult
    inv_priv_fci_cop = fci_gross_cop * (1.0 - fazni_subsidy)  # Porción financiada por la planta (base depreciable/deducible)
    wc_cop = fci_base_usd * trm * WC_FRAC
    tci_0 = inv_priv_fci_cop + wc_cop

    # O&M anual base (Año 1)
    om_yr1_cop = (fci_chp_usd * trm) * 0.06 + ((fci_bess_usd * trm) * 0.025 if use_bess else 0.0)

    # Depreciación y deducción especial Ley 1715 (solo sobre inversión privada!)
    dep_years = 3 if use_ley1715 else 10
    dep_annual = inv_priv_fci_cop / dep_years
    ley1715_ded_pool = (0.50 * inv_priv_fci_cop) if use_ley1715 else 0.0

    fcf = [-tci_0]
    cum_disc = [-tci_0]
    pv_inflows = 0.0
    pv_outflows = tci_0
    npv_cost_sys_pre = inv_priv_fci_cop
    npv_cost_sys_after = tci_0
    kwh_disc = 0.0
    co2_disc = 0.0
    dpb = None
    cum_nom = -tci_0
    pb_simple = None

    for yr in range(1, HORIZON_YR + 1):
        infl = (1.0 + ipc) ** (yr - 1)
        disc = (1.0 + wacc) ** yr

        # Ahorro bruto de diésel respecto a E0 + ingresos opcionales de bonos de carbono
        diesel_saved_cop = (DEM_MWH_YR - dsl_mwh) * 1000.0 * diesel_tariff * infl
        carbon_rev_cop = co2_avoid_t * carbon_price_usd_t * trm * infl
        gross_benefit = diesel_saved_cop + carbon_rev_cop

        # OPEX anual del módulo CHP/BESS (O&M + costo oportunidad biomasa S-502)
        opex_yr = om_yr1_cop * infl + (bm_s502_t * 1000.0 * bm_s502_cost_cop_kg * infl)

        # Overhauls / Reinversiones mayores (deducibles en el año de ocurrencia o capitalizadas)
        reinv_yr = 0.0
        if yr == 5:
            reinv_yr += 6560.0 * trm * infl   # Top-end overhaul motor ICE
        elif yr == 10:
            reinv_yr += 9840.0 * trm * infl   # Major overhaul motor ICE
            if use_bess:
                # Reemplazo celdas BESS LiFePO4 al 60% del costo de rack (~$22k USD reales)
                reinv_yr += 22000.0 * trm * infl * (1.0 if use_ley1715 else (1.0 + IVA_RATE))

        # EBITDA incremental antes de impuestos
        ebitda = gross_benefit - opex_yr - (reinv_yr if yr == 5 else 0.0)
        capex_reinv = reinv_yr if yr == 10 else 0.0
        dep_yr = dep_annual if yr <= dep_years else 0.0

        # Base gravable e impuesto de renta (35%) aplicando deducción especial Ley 1715 (tope 50% renta líquida)
        ebt_pre_ded = ebitda - dep_yr
        ded_used = 0.0
        if ley1715_ded_pool > 0.0 and ebt_pre_ded > 0.0:
            ded_used = min(ley1715_ded_pool, 0.50 * ebt_pre_ded)
            ley1715_ded_pool -= ded_used
        taxable_inc = ebt_pre_ded - ded_used
        # Nota: si taxable_inc < 0 (años 1-3 por depreciación acelerada), genera escudo fiscal en la biorrefinería!
        tax = taxable_inc * TAX_RATE

        # Salvamento y recuperación de WC en el año 15
        terminal = 0.0
        if yr == HORIZON_YR:
            salvage_net = (fci_base_usd * trm * SALVAGE_FRAC) * (1.0 - TAX_RATE)
            terminal = salvage_net + wc_cop

        cf_yr = ebitda - tax - capex_reinv + terminal
        fcf.append(cf_yr)

        # Acumulados nominal y descontado (para PB y DPB)
        prev_nom = cum_nom
        cum_nom += cf_yr
        if pb_simple is None and cum_nom >= 0.0 and cf_yr > 0.0:
            pb_simple = (yr - 1) + (-prev_nom) / cf_yr

        prev_disc = cum_disc[-1]
        cur_disc = prev_disc + cf_yr / disc
        cum_disc.append(cur_disc)
        if dpb is None and cur_disc >= 0.0 and cf_yr > 0.0:
            dpb = (yr - 1) + (-prev_disc) / (cf_yr / disc)

        if cf_yr >= 0:
            pv_inflows += cf_yr / disc
        else:
            pv_outflows += (-cf_yr) / disc

        # LCOE total del suministro eléctrico (pre-impuestos y post-impuestos)
        c_dsl_rem = dsl_mwh * 1000.0 * diesel_tariff * infl
        c_sys_pre = opex_yr + reinv_yr + c_dsl_rem - carbon_rev_cop
        npv_cost_sys_pre += c_sys_pre / disc
        # Después de impuestos: costos deducibles * (1-t) - escudo depreciación/Ley1715 - terminal
        c_sys_after = (opex_yr + c_dsl_rem - carbon_rev_cop) * (1.0 - TAX_RATE) + reinv_yr * (1.0 - TAX_RATE if yr == 5 else 1.0) - (dep_yr + ded_used) * TAX_RATE - terminal
        npv_cost_sys_after += c_sys_after / disc

        kwh_disc += (DEM_MWH_YR * 1000.0) / disc
        co2_disc += co2_avoid_t / disc

    vpn_cop = cum_disc[-1]

    # Cálculo exacto de TIR (IRR) por búsqueda de raíz brentq
    def npv_at(r):
        return sum(c / ((1.0 + r) ** t) for t, c in enumerate(fcf))

    try:
        if npv_at(-0.50) * npv_at(3.0) < 0:
            tir = brentq(npv_at, -0.50, 3.0) * 100.0
        else:
            tir = -99.0 if vpn_cop < 0 else 300.0
    except Exception:
        tir = float("nan")

    lcoe_pre = npv_cost_sys_pre / kwh_disc
    lcoe_after = npv_cost_sys_after / kwh_disc
    # LCOH por asignación energética de cogeneración (fracción térmica = Q_DH / (E_el + Q_DH))
    e_ren_mwh = DEM_MWH_YR - dsl_mwh
    th_alloc = q_dh_mwh / max(1.0, (e_ren_mwh + q_dh_mwh))
    lcoh_cop = (npv_cost_sys_pre * th_alloc) / max(1.0, (q_dh_mwh * 1000.0 * (kwh_disc / (DEM_MWH_YR * 1000.0))))

    # Costo Marginal de Abatimiento de Carbono MAC [USD / t CO2e] = -VPN_USD / CO2_disc
    mac_usd = -(vpn_cop / trm) / max(1e-6, co2_disc)

    return {
        "scenario": scenario,
        "fci_gross_MM": round(fci_gross_cop / 1e6, 1),
        "inv_net_MM": round(inv_priv_fci_cop / 1e6, 1),
        "wc_MM": round(wc_cop / 1e6, 1),
        "VPN_MM": round(vpn_cop / 1e6, 1),
        "TIR_pct": round(tir, 2),
        "PB_simple_yr": round(pb_simple, 2) if pb_simple is not None else None,
        "DPB_yr": round(dpb, 2) if dpb is not None else None,
        "BC_ratio": round(pv_inflows / max(1.0, pv_outflows), 3),
        "LCOE_pretax_COP_kWh": round(lcoe_pre, 1),
        "LCOE_pretax_USD_kWh": round(lcoe_pre / trm, 3),
        "LCOE_aftertax_COP_kWh": round(lcoe_after, 1),
        "LCOH_COP_kWh_th": round(lcoh_cop, 1),
        "MAC_USD_tCO2": round(mac_usd, 1),
        "annual_fcf_MM": [round(x / 1e6, 1) for x in fcf],
        "cum_disc_fcf_MM": [round(x / 1e6, 1) for x in cum_disc],
    }


# ==============================================================================
# 2. SENSIBILIDAD TORNADO (±25%) + PUNTOS DE EQUILIBRIO + MONTE CARLO (N=10,000)
# ==============================================================================
def run_tornado(base_kwargs: dict) -> list[dict]:
    base_vpn = evaluate_tea(**base_kwargs)["VPN_MM"]
    tests = [
        ("Tarifa Diésel ZNI (COP/kWh)", "diesel_tariff", 1050.0, 1750.0, "1,050", "1,750"),
        ("CAPEX Bloque CHP (USD)", "fci_chp_usd", base_kwargs["fci_chp_usd"] * 0.75, base_kwargs["fci_chp_usd"] * 1.25, "−25%", "+25%"),
        ("Subsidio FAZNI (%)", "fazni_subsidy", 0.0, 0.50, "0%", "50%"),
        ("Tasa de Descuento WACC (%)", "wacc", 0.1125, 0.1875, "11.3%", "18.8%"),
        ("TRM (COP/USD)", "trm", 3500.0, 4800.0, "3,500", "4,800"),
        ("Costo Oportunidad S-502 (COP/kg)", "bm_s502_cost_cop_kg", 0.0, 120.0, "0", "120"),
        ("Bonos de Carbono (USD/t CO₂e)", "carbon_price_usd_t", 0.0, 20.0, "$0", "$20"),
    ]
    rows = []
    for label, key, v_lo, v_hi, lbl_lo, lbl_hi in tests:
        kw_lo = {**base_kwargs, key: v_lo}
        kw_hi = {**base_kwargs, key: v_hi}
        vpn_lo = evaluate_tea(**kw_lo)["VPN_MM"]
        vpn_hi = evaluate_tea(**kw_hi)["VPN_MM"]
        rows.append({
            "factor": label,
            "low_label": lbl_lo, "high_label": lbl_hi,
            "vpn_low_MM": vpn_lo, "vpn_high_MM": vpn_hi,
            "base_vpn_MM": base_vpn,
            "swing_MM": round(abs(vpn_hi - vpn_lo), 1),
        })
    rows.sort(key=lambda r: r["swing_MM"], reverse=True)
    return rows


def run_breakevens(base_kwargs: dict) -> dict:
    # 1) Tarifa mínima diésel ZNI para VPN = 0
    f_tar = lambda t: evaluate_tea(**{**base_kwargs, "diesel_tariff": t})["VPN_MM"]
    be_tariff = brentq(f_tar, 200.0, 4000.0) if f_tar(200.0) * f_tar(4000.0) < 0 else None
    # 2) CAPEX máximo CHP para VPN = 0
    f_cap = lambda c: evaluate_tea(**{**base_kwargs, "fci_chp_usd": c})["VPN_MM"]
    be_capex = brentq(f_cap, 50000.0, 1500000.0) if f_cap(50000.0) * f_cap(1500000.0) < 0 else None
    return {
        "breakeven_diesel_tariff_COP_kWh": round(be_tariff, 1) if be_tariff else None,
        "breakeven_chp_capex_USD": round(be_capex, 0) if be_capex else None,
    }


def run_monte_carlo_tea(
    scenario: str,
    fci_chp_usd: float,
    fazni_subsidy: float,
    use_ley1715: bool = True,
    n_iter: int = 10000,
    seed: int = 2026,
) -> dict:
    rng = np.random.default_rng(seed)
    # Muestreo vectorial (10,000 escenarios) con distribuciones triangulares/normales realistas ZNI
    tar = rng.triangular(1100.0, 1400.0, 1750.0, n_iter)
    cap_mult = rng.triangular(0.85, 1.00, 1.30, n_iter)
    trm_s = rng.triangular(3700.0, 4150.0, 4700.0, n_iter)
    wacc_s = rng.triangular(0.12, 0.15, 0.18, n_iter)
    bm_cost = rng.triangular(0.0, 30.0, 100.0, n_iter)
    c_price = rng.triangular(0.0, 8.0, 20.0, n_iter)
    if scenario == "E2_CHP_BESS_Diesel":
        aut_s = np.clip(rng.normal(97.83, 0.24, n_iter), 95.0, 99.5)
    else:
        aut_s = np.clip(rng.normal(73.12, 0.35, n_iter), 68.0, 78.0)

    # Evaluación rápida vectorizada exacta del mismo modelo FCL 15 años
    use_bess = (scenario == "E2_CHP_BESS_Diesel")
    fci_chp = fci_chp_usd * cap_mult
    fci_bess = (58000.0 * cap_mult) if use_bess else np.zeros(n_iter)
    fci_base = fci_chp + fci_bess
    iva_m = 1.0 if use_ley1715 else (1.0 + IVA_RATE)
    inv_priv = fci_base * trm_s * iva_m * (1.0 - fazni_subsidy)
    wc = fci_base * trm_s * WC_FRAC
    tci_0 = inv_priv + wc

    om_yr1 = (fci_chp * trm_s) * 0.06 + ((fci_bess * trm_s) * 0.025 if use_bess else 0.0)
    dep_years = 3 if use_ley1715 else 10
    dep_ann = inv_priv / dep_years
    ded_pool = (0.50 * inv_priv) if use_ley1715 else np.zeros(n_iter)

    dsl_mwh = DEM_MWH_YR * (1.0 - aut_s / 100.0)
    co2_av = (DEM_MWH_YR - dsl_mwh) * 1000.0 * 0.285 * 2.68 / 1000.0
    bm_t = E2_BM_S502_T if use_bess else E1_BM_S502_T

    vpn = -tci_0.copy()
    npv_cost_pre = inv_priv.copy()
    kwh_disc = np.zeros(n_iter)

    for yr in range(1, HORIZON_YR + 1):
        infl = (1.0 + IPC) ** (yr - 1)
        disc = (1.0 + wacc_s) ** yr

        gross = (DEM_MWH_YR - dsl_mwh) * 1000.0 * tar * infl + co2_av * c_price * trm_s * infl
        opex = om_yr1 * infl + (bm_t * 1000.0 * bm_cost * infl)
        reinv = np.zeros(n_iter)
        if yr == 5:
            reinv = 6560.0 * trm_s * infl
        elif yr == 10:
            reinv = 9840.0 * trm_s * infl + ((22000.0 * trm_s * infl * iva_m) if use_bess else 0.0)

        ebitda = gross - opex - (reinv if yr == 5 else 0.0)
        cap_reinv = reinv if yr == 10 else 0.0
        dep_y = dep_ann if yr <= dep_years else 0.0
        ebt = ebitda - dep_y
        ded_used = np.where((ded_pool > 0) & (ebt > 0), np.minimum(ded_pool, 0.50 * ebt), 0.0)
        ded_pool = ded_pool - ded_used
        tax = (ebt - ded_used) * TAX_RATE
        term = ((fci_base * trm_s * SALVAGE_FRAC) * (1.0 - TAX_RATE) + wc) if yr == HORIZON_YR else 0.0

        cf = ebitda - tax - cap_reinv + term
        vpn += cf / disc

        c_dsl_rem = dsl_mwh * 1000.0 * tar * infl
        npv_cost_pre += (opex + reinv + c_dsl_rem - co2_av * c_price * trm_s * infl) / disc
        kwh_disc += (DEM_MWH_YR * 1000.0) / disc

    vpn_mm = vpn / 1e6
    lcoe_arr = npv_cost_pre / kwh_disc
    hist_cnt, hist_edges = np.histogram(vpn_mm, bins=32)

    return {
        "n_iter": n_iter,
        "prob_vpn_pos_pct": round(float(np.mean(vpn_mm > 0.0) * 100.0), 2),
        "vpn_mean_MM": round(float(np.mean(vpn_mm)), 1),
        "vpn_std_MM": round(float(np.std(vpn_mm)), 1),
        "vpn_p05_VaR_MM": round(float(np.percentile(vpn_mm, 5)), 1),
        "vpn_p50_MM": round(float(np.percentile(vpn_mm, 50)), 1),
        "vpn_p95_MM": round(float(np.percentile(vpn_mm, 95)), 1),
        "lcoe_mean_COP": round(float(np.mean(lcoe_arr)), 1),
        "lcoe_p05_COP": round(float(np.percentile(lcoe_arr, 5)), 1),
        "lcoe_p95_COP": round(float(np.percentile(lcoe_arr, 95)), 1),
        "hist_counts": [int(x) for x in hist_cnt],
        "hist_edges_MM": [round(float(x), 1) for x in hist_edges],
    }


def main():
    print("=== ANÁLISIS TECNOECONÓMICO (TEA) MÓDULO CHP–BESS ZNI (15 AÑOS · LEY 1715/2099) ===")

    cases = {}
    e0 = evaluate_tea("E0_Diesel")
    cases["E0_Diesel"] = e0
    print(f"  [E0_Diesel         ] LCOE pre-tax={e0['LCOE_pretax_COP_kWh']} COP/kWh (${e0['LCOE_pretax_USD_kWh']}/kWh)")

    matrix = [
        ("E1_Ankur_NoLey1715_0FAZNI", "E1_CHP_Diesel", 310000.0, 0.0, False, 0.0),
        ("E1_Ankur_Ley1715_0FAZNI",   "E1_CHP_Diesel", 310000.0, 0.0, True,  0.0),
        ("E1_Ankur_Ley1715_30FAZNI",  "E1_CHP_Diesel", 310000.0, 0.30, True, 0.0),
        ("E2_Ankur_NoLey1715_0FAZNI", "E2_CHP_BESS_Diesel", 310000.0, 0.0, False, 0.0),
        ("E2_Ankur_Ley1715_0FAZNI",   "E2_CHP_BESS_Diesel", 310000.0, 0.0, True,  0.0),
        ("E2_Ankur_Ley1715_30FAZNI",  "E2_CHP_BESS_Diesel", 310000.0, 0.30, True, 0.0),
        ("E2_Ankur_Ley1715_30FAZNI_CO2_15", "E2_CHP_BESS_Diesel", 310000.0, 0.30, True, 15.0),
        ("E2_CPC_Ley1715_0FAZNI",     "E2_CHP_BESS_Diesel", 520000.0, 0.0, True,  0.0),
        ("E2_CPC_Ley1715_30FAZNI",    "E2_CHP_BESS_Diesel", 520000.0, 0.30, True, 0.0),
        ("E2_Tesis620k_Ley1715_30FAZNI", "E2_CHP_BESS_Diesel", 620000.0, 0.30, True, 0.0),
    ]
    for cid, sc, cap, faz, l17, co2p in matrix:
        r = evaluate_tea(sc, fci_chp_usd=cap, fazni_subsidy=faz, use_ley1715=l17, carbon_price_usd_t=co2p)
        cases[cid] = r
        print(
            f"  [{cid:31s}] Inv={r['inv_net_MM']:6.1f} MM | VPN={r['VPN_MM']:+7.1f} MM | "
            f"TIR={r['TIR_pct']:5.1f}% | DPB={str(r['DPB_yr']):>5s} a | B/C={r['BC_ratio']:.2f} | "
            f"LCOE={r['LCOE_pretax_COP_kWh']:6.0f} COP | MAC={r['MAC_USD_tCO2']:+6.1f} $/t"
        )

    # Tornado y Break-evens sobre el diseño recomendado (E2 Ankur + Ley 1715, 0% y 30% FAZNI)
    base_e2_0 = dict(scenario="E2_CHP_BESS_Diesel", fci_chp_usd=310000.0, fazni_subsidy=0.0, use_ley1715=True)
    base_e2_30 = dict(scenario="E2_CHP_BESS_Diesel", fci_chp_usd=310000.0, fazni_subsidy=0.30, use_ley1715=True)
    tornado_e2_0 = run_tornado(base_e2_0)
    tornado_e2_30 = run_tornado(base_e2_30)
    be_e2_0 = run_breakevens(base_e2_0)
    be_e2_30 = run_breakevens(base_e2_30)
    print(f"\n  Break-even E2 (0% FAZNI):  Tarifa min={be_e2_0['breakeven_diesel_tariff_COP_kWh']} COP/kWh | CAPEX max CHP=${be_e2_0['breakeven_chp_capex_USD']:,.0f} USD")
    print(f"  Break-even E2 (30% FAZNI): Tarifa min={be_e2_30['breakeven_diesel_tariff_COP_kWh']} COP/kWh | CAPEX max CHP=${be_e2_30['breakeven_chp_capex_USD']:,.0f} USD")

    # Monte Carlo TEA (N = 10,000)
    mc = {
        "E1_Ankur_Ley1715_0FAZNI":  run_monte_carlo_tea("E1_CHP_Diesel", 310000.0, 0.0, True, 10000, 2026),
        "E1_Ankur_Ley1715_30FAZNI": run_monte_carlo_tea("E1_CHP_Diesel", 310000.0, 0.30, True, 10000, 2026),
        "E2_Ankur_Ley1715_0FAZNI":  run_monte_carlo_tea("E2_CHP_BESS_Diesel", 310000.0, 0.0, True, 10000, 2026),
        "E2_Ankur_Ley1715_30FAZNI": run_monte_carlo_tea("E2_CHP_BESS_Diesel", 310000.0, 0.30, True, 10000, 2026),
        "E2_CPC_Ley1715_30FAZNI":   run_monte_carlo_tea("E2_CHP_BESS_Diesel", 520000.0, 0.30, True, 10000, 2026),
    }
    print("\n=== MONTE CARLO TEA (N = 10,000 ITERACIONES) ===")
    for k, m in mc.items():
        print(f"  [{k:26s}] P(VPN>0)={m['prob_vpn_pos_pct']:6.2f}% | Media={m['vpn_mean_MM']:+7.1f} MM | VaR 5%={m['vpn_p05_VaR_MM']:+7.1f} MM | P95={m['vpn_p95_MM']:+7.1f} MM")

    payload = {
        "parameters": {
            "horizon_yr": HORIZON_YR, "wacc": WACC, "ipc": IPC, "tax_rate": TAX_RATE,
            "iva_rate": IVA_RATE, "trm_cop_usd": TRM_BASE, "diesel_tariff_cop_kwh": DIESEL_TARIFF_BASE,
            "wc_frac": WC_FRAC, "salvage_frac": SALVAGE_FRAC,
        },
        "justifications": PARAMETER_JUSTIFICATIONS,
        "capex_breakdown": CAPEX_BREAKDOWN_USD,
        "cases": cases,
        "tornado_E2_0FAZNI": tornado_e2_0,
        "tornado_E2_30FAZNI": tornado_e2_30,
        "breakevens": {"E2_0FAZNI": be_e2_0, "E2_30FAZNI": be_e2_30},
        "monte_carlo_10k": mc,
    }
    out_path = os.path.join(SCRIPT_DIR, "resultados_tea_chp_zni.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print(f"\n[OK] Guardado {out_path}")


if __name__ == "__main__":
    main()

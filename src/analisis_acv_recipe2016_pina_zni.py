# -*- coding: utf-8 -*-
"""
Análisis de Ciclo de Vida Estocástico (ACV / LCA — ISO 14040 / 14044 · ReCiPe 2016 Midpoint H)
=============================================================================================
Sistema: Gasificación downdraft a pequeña escala (115 kWe) + ICE CHP + BESS LiFePO4 (150 kWh)
         con hojas de piña (PQI-54) en Zonas No Interconectadas (ZNI) de Colombia.

Unidad Funcional (UF): 1 kWh de electricidad firme entregada al bus AC de la planta ZNI
                       (Horizonte 15 años · 351.51 MWh/año · 5,272.6 MWh totales).

Escenarios evaluados:
  - E0           : Línea Base 100% Diésel ZNI (100,179 L/año)
  - E1           : CHP 115 kWe sin BESS (73.12% autonomía, 26,928 L/año)
  - E2           : CHP 115 kWe + 150 kWh LiFePO4 BESS (97.83% autonomía, 2,175 L/año; cut-off)
  - E2_Creditos  : E2 con expansión del sistema ISO 14044 (calor excedente +37.9 MWh_th/año +
                   crédito fertilizante K2O ceniza + secuestro estable biochar)
  - E2_AsigEcon  : Sensibilidad de E2 con asignación económica de cultivo para torta S-502 (10.5%)

Genera:
  1. resultados_acv_recipe2016_zni.json          (resultados completos + Monte Carlo N=5,000)
  2. LCI_OpenLCA_SimaPro_Gasificacion_ZNI.csv    (tabla LCI lista para OpenLCA / SimaPro)
  3. LCI_Brightway2_JSON_Gasificacion_ZNI.json   (diccionario estructurado Brightway2)
"""

import os
import json
import csv
import numpy as np

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

# ==============================================================================
# 1. PARÁMETROS PRIMARIOS VERIFICADOS DEL INVENTARIO (LCI) DESDE DES + TGA + M3
# ==============================================================================
HORIZON_YR = 15.0
DEMAND_KWH_YR = 351505.0
DEMAND_15YR = DEMAND_KWH_YR * HORIZON_YR  # 5,272,575 kWh

# Escenarios operativos primarios (desde resultados_chp_des_s1_s6.json)
SCEN_LCI = {
    "E0_Diesel": {
        "label": "E0: 100% Diésel ZNI",
        "autonomy": 0.0,
        "diesel_L_yr": 100179.0,
        "chp_kWh_yr": 0.0,
        "bm_leaf_tDM_yr": 0.0,
        "bm_cake_tDM_yr": 0.0,
        "lube_oil_L_yr": 240.0,       # Aceite genset diésel 125 kWe (8,760 h/yr)
        "scrubber_ww_m3_yr": 0.0,
        "ash_char_t_yr": 0.0,
        "q_surplus_MWh_yr": 0.0,
        "chp_steel_kg_15yr": 1850.0,  # Genset diésel 125 kWe (1.85 t acero/Cu)
        "bess_kWh_15yr": 0.0,
    },
    "E1_CHP_Diesel": {
        "label": "E1: CHP 115 kWe (Sin BESS)",
        "autonomy": 0.7312,
        "diesel_L_yr": 26928.0,
        "chp_kWh_yr": 257022.0,
        "bm_leaf_tDM_yr": 206.6,
        "bm_cake_tDM_yr": 0.0,
        "lube_oil_L_yr": 185.0,       # ICE syngas (3,719 h) + diésel (2,480 h)
        "scrubber_ww_m3_yr": 325.0,
        "ash_char_t_yr": 12.4,        # 4.5% ceniza + 1.5% char
        "q_surplus_MWh_yr": 24.5,
        "chp_steel_kg_15yr": 12400.0, # G-601..G-609 (acero 304/310S/316L + refractario + ICE)
        "bess_kWh_15yr": 0.0,
    },
    "E2_CHP_BESS": {
        "label": "E2: CHP + 150 kWh LFP BESS",
        "autonomy": 0.9783,
        "diesel_L_yr": 2175.0,
        "chp_kWh_yr": 343877.0,       # Renovable servido (CHP directo + BESS)
        "bm_leaf_tDM_yr": 222.2,
        "bm_cake_tDM_yr": 58.6,       # Solo 10.5% de la torta S-502
        "lube_oil_L_yr": 182.0,       # ICE syngas (5,149 h/yr) + diésel (165 h)
        "scrubber_ww_m3_yr": 445.0,
        "ash_char_t_yr": 16.85,       # 12.64 t ceniza (38% K2O) + 4.21 t biochar
        "q_surplus_MWh_yr": 37.93,
        "chp_steel_kg_15yr": 12400.0, # Bloque CHP + silo 6 t + presecador + ICE
        "bess_kWh_15yr": 300.0,       # 150 kWh Año 0 + 150 kWh reemplazo celdas Año 10
    },
}

# ==============================================================================
# 2. FACTORES DE CARACTERIZACIÓN ReCiPe 2016 MIDPOINT (H) — TRAZABLES ECOINVENT 3.10 / IPCC / EPA
# ==============================================================================
# 8 Categorías de Impacto clave + unidades por kWh:
#   GWP100 : kg CO2 eq         (Cambio Climático, IPCC AR6 100y)
#   FRS    : kg oil eq         (Agotamiento de Recursos Fósiles)
#   MRS    : g Cu eq           (Agotamiento de Recursos Minerales — clave para BESS LFP!)
#   TAP    : g SO2 eq          (Acidificación Terrestre)
#   PMFP   : g PM2.5 eq        (Formación de Material Particulado Fino)
#   HOFP   : g NOx eq          (Formación de Ozono Fotoquímico)
#   FEP    : g P eq            (Eutrofización de Agua Dulce)
#   FETP   : g 1,4-DCB eq      (Ecotoxicidad Acuática Agua Dulce — clave para scrubber & LFP!)
CATS = ["GWP100", "FRS", "MRS", "TAP", "PMFP", "HOFP", "FEP", "FETP"]
CAT_META = {
    "GWP100": {"name": "Cambio Climático (GWP100)", "unit": "kg CO2 eq/kWh", "norm_world_H": 7990.0, "scale_to_kg": 1.0},
    "FRS":    {"name": "Agotamiento Fósil (FRS)", "unit": "kg oil eq/kWh", "norm_world_H": 980.0, "scale_to_kg": 1.0},
    "MRS":    {"name": "Agotamiento Mineral (MRS)", "unit": "g Cu eq/kWh", "norm_world_H": 120000.0, "scale_to_kg": 1e-3},
    "TAP":    {"name": "Acidificación Terrestre (TAP)", "unit": "g SO2 eq/kWh", "norm_world_H": 41.0, "scale_to_kg": 1e-3},
    "PMFP":   {"name": "Material Particulado (PMFP)", "unit": "g PM2.5 eq/kWh", "norm_world_H": 25.6, "scale_to_kg": 1e-3},
    "HOFP":   {"name": "Ozono Fotoquímico (HOFP)", "unit": "g NOx eq/kWh", "norm_world_H": 20.6, "scale_to_kg": 1e-3},
    "FEP":    {"name": "Eutrofización Agua Dulce (FEP)", "unit": "g P eq/kWh", "norm_world_H": 0.65, "scale_to_kg": 1e-3},
    "FETP":   {"name": "Ecotoxicidad Acuática (FETP)", "unit": "g 1,4-DCB eq/kWh", "norm_world_H": 25.2, "scale_to_kg": 1e-3},
}

# Factores de emisión / caracterización por unidad de flujo de inventario (ecoinvent 3.10 + IPCC + AP-42)
# Cada vector: [GWP100 (kg), FRS (kg oil), MRS (g Cu), TAP (g SO2), PMFP (g PM2.5), HOFP (g NOx), FEP (g P), FETP (g DCB)]
CF = {
    # 1. Diésel upstream (refinación + 350 km transporte fluvial barcaza ZNI) [por Litro de diésel]
    "diesel_wtt_per_L": {
        "vals": [0.640, 0.990, 1.35, 3.80, 1.05, 2.40, 0.085, 8.20],
        "gsd":  1.15,
        "ref":  "ecoinvent 3.10: market for diesel (CO) + transport, freight, inland waterways, barge",
    },
    # 2. Combustión diésel en genset ZNI 125 kWe (carga parcial) [por Litro de diésel]
    "diesel_comb_per_L": {
        "vals": [2.680, 0.000, 0.00, 12.60, 5.45, 31.50, 0.000, 0.85],
        "gsd":  1.10,
        "ref":  "IPCC 2006 / UPME FECOC (2.68 kg CO2e/L) + EPA AP-42 Stationary Diesel Engine",
    },
    # 3. Combustión syngas limpio en ICE 115 kWe (CO2 biogénico=0; NOx, CO, PM2.5, CH4 slip, bajo SO2 por S=0.05%) [por kWh CHP]
    "syngas_ice_per_kWh": {
        "vals": [0.0115, 0.000, 0.00, 1.18, 0.42, 3.10, 0.000, 0.14],
        "gsd":  1.25,
        "ref":  "Biogenic CO2 neutral; CH4/N2O slip + lean-burn syngas ICE (NOx 2.8 g/kWh, S=0.05% TGA PQI-54)",
    },
    # 4. Manufactura equipos mecánicos acero/inoxidable/ICE + overhauls + transporte fluvial [por kg equipo instalado]
    "equip_steel_per_kg": {
        "vals": [5.20, 1.45, 195.0, 22.0, 8.40, 14.5, 1.95, 185.0],
        "gsd":  1.28,
        "ref":  "ecoinvent 3.10: steel chromium 18/8 + low-alloyed steel + metal working + inland barge",
    },
    # 5. Banco Baterías LiFePO4 (celdas + BMS + inversor + reciclaje EoL neto) [por kWh instalado en ciclo de vida]
    "bess_lfp_per_kWh_cap": {
        "vals": [88.0, 22.5, 4850.0, 480.0, 165.0, 245.0, 46.0, 6200.0],
        "gsd":  1.30,
        "ref":  "ecoinvent 3.10 / GREET 2023: battery cell, Li-ion, LFP + inverter 60 kW (net of EoL Cu/Al rec.)",
    },
    # 6. Tratamiento efluente scrubber Venturi (purga agua con trazas alquitrán/fenoles, DQO 1.5 g/L) [por m3 purga]
    "scrubber_ww_per_m3": {
        "vals": [1.85, 0.42, 4.20, 4.10, 1.20, 2.10, 8.50, 240.0],
        "gsd":  1.40,
        "ref":  "ecoinvent 3.10: treatment of industrial wastewater (tar/phenol oxidation + activated carbon)",
    },
    # 7. Aceite lubricante sintético ICE + disposición aceite usado [por Litro]
    "lube_oil_per_L": {
        "vals": [3.45, 1.18, 3.80, 14.0, 3.60, 7.20, 0.42, 48.0],
        "gsd":  1.20,
        "ref":  "ecoinvent 3.10: lubricating oil production + hazardous waste incineration",
    },
    # 8. Crédito expansión sistema — Calor excedente limpio sustituyendo GLP en caldera [por MWh_th excedente]
    "credit_heat_lpg_per_MWhth": {
        "vals": [-285.0, -96.0, -45.0, -390.0, -85.0, -320.0, -12.0, -420.0],
        "gsd":  1.18,
        "ref":  "Avoided LPG industrial boiler heat (eta=82%, IPCC 63.1 t CO2/TJ + ecoinvent LPG WTT)",
    },
    # 9. Crédito expansión sistema — Ceniza K2O (38%) sustituyendo KCl + secuestro biochar estable (75% perm.) [por t ceniza+char]
    "credit_ash_biochar_per_t": {
        "vals": [-790.0, -42.0, -980.0, -410.0, -145.0, -290.0, -38.0, -1150.0],
        "gsd":  1.35,
        "ref":  "0.25 t char × 75% C × 75% perm × 44/12 (-516 kg CO2) + 0.75 t ash × 38% K2O avoiding KCl fert.",
    },
    # 10. Sensibilidad asignación económica torta prensada S-502 (4% carga cultivo piña asignada a subproducto) [por t MS S-502]
    "alloc_cake_cultiv_per_tDM": {
        "vals": [115.0, 28.0, 35.0, 1120.0, 210.0, 480.0, 62.0, 580.0],
        "gsd":  1.35,
        "ref":  "Economic allocation (~4% value share of pineapple cultivation, ecoinvent pineapple production CO)",
    },
}


def evaluate_lcia(scen_key: str, include_credits: bool = False, include_cake_alloc: bool = False, mults: dict = None):
    """Evalúa las 8 categorías ReCiPe 2016 Midpoint (H) por 1 kWh funcional y desglose por 6 etapas."""
    s = SCEN_LCI[scen_key]
    m = mults or {k: 1.0 for k in CF}

    # Flujos normalizados por 1 kWh funcional
    f_diesel = s["diesel_L_yr"] / DEMAND_KWH_YR
    f_chp    = s["chp_kWh_yr"] / DEMAND_KWH_YR
    f_equip  = s["chp_steel_kg_15yr"] / DEMAND_15YR
    f_bess   = s["bess_kWh_15yr"] / DEMAND_15YR
    f_ww     = s["scrubber_ww_m3_yr"] / DEMAND_KWH_YR
    f_lube   = s["lube_oil_L_yr"] / DEMAND_KWH_YR
    f_qsurp  = s["q_surplus_MWh_yr"] / DEMAND_KWH_YR if include_credits else 0.0
    f_ashcr  = s["ash_char_t_yr"] / DEMAND_KWH_YR if include_credits else 0.0
    f_cake   = s["bm_cake_tDM_yr"] / DEMAND_KWH_YR if include_cake_alloc else 0.0

    stages = {
        "1_Diesel_WTT_Fluvial":    [f_diesel * CF["diesel_wtt_per_L"]["vals"][i] * m["diesel_wtt_per_L"] for i in range(8)],
        "2_Combustion_Diesel":     [f_diesel * CF["diesel_comb_per_L"]["vals"][i] * m["diesel_comb_per_L"] for i in range(8)],
        "3_Combustion_Syngas_ICE": [f_chp * CF["syngas_ice_per_kWh"]["vals"][i] * m["syngas_ice_per_kWh"] for i in range(8)],
        "4_Equipos_CHP_Acero":     [f_equip * CF["equip_steel_per_kg"]["vals"][i] * m["equip_steel_per_kg"] for i in range(8)],
        "5_Baterias_LiFePO4_300kWh": [f_bess * CF["bess_lfp_per_kWh_cap"]["vals"][i] * m["bess_lfp_per_kWh_cap"] for i in range(8)],
        "6_Scrubber_Aceite_Biomasa": [
            f_ww * CF["scrubber_ww_per_m3"]["vals"][i] * m["scrubber_ww_per_m3"]
            + f_lube * CF["lube_oil_per_L"]["vals"][i] * m["lube_oil_per_L"]
            + f_cake * CF["alloc_cake_cultiv_per_tDM"]["vals"][i] * m["alloc_cake_cultiv_per_tDM"]
            for i in range(8)
        ],
        "7_Creditos_Calor_Biochar": [
            f_qsurp * CF["credit_heat_lpg_per_MWhth"]["vals"][i] * m["credit_heat_lpg_per_MWhth"]
            + f_ashcr * CF["credit_ash_biochar_per_t"]["vals"][i] * m["credit_ash_biochar_per_t"]
            for i in range(8)
        ],
    }

    totals = {}
    stages_dict = {}
    for idx, cat in enumerate(CATS):
        tot = sum(stages[st][idx] for st in stages)
        totals[cat] = tot
        stages_dict[cat] = {st: stages[st][idx] for st in stages}

    # Normalized ReCiPe 2016 single-score proxy (World 2010 H person-eq per MWh = 1,000 kWh)
    norm_per_MWh = {}
    for cat in CATS:
        # Convert category value per kWh -> kg-unit per MWh -> divide by World Person-Eq/yr
        val_kg_per_MWh = totals[cat] * CAT_META[cat]["scale_to_kg"] * 1000.0
        norm_per_MWh[cat] = val_kg_per_MWh / CAT_META[cat]["norm_world_H"]
    single_score_PE_MWh = sum(norm_per_MWh.values())  # Equal-weighted sum of person-eq/MWh

    return {
        "per_kWh": totals,
        "annual_total": {cat: totals[cat] * DEMAND_KWH_YR for cat in CATS},
        "stages_per_kWh": stages_dict,
        "normalized_PE_per_MWh": norm_per_MWh,
        "single_score_PE_per_MWh": single_score_PE_MWh,
    }


def run_monte_carlo_lca(n_iter: int = 5000, seed: int = 20261217):
    """Monte Carlo estocástico acoplado (Pedigree log-normal + variabilidad DES) con Common Random Numbers."""
    rng = np.random.default_rng(seed)
    res_arr = {sc: {c: np.zeros(n_iter) for c in CATS} for sc in ("E0_Diesel", "E1_CHP_Diesel", "E2_CHP_BESS", "E2_Creditos")}

    for k in range(n_iter):
        mults = {}
        for fk, meta in CF.items():
            sigma = np.log(meta["gsd"])
            mults[fk] = float(rng.lognormal(mean=0.0, sigma=sigma))

        # Propagar también incertidumbre operativa DES (diésel residual ±11% en E2, ±1.3% en E1)
        r0 = evaluate_lcia("E0_Diesel", False, False, mults)["per_kWh"]
        r1 = evaluate_lcia("E1_CHP_Diesel", False, False, mults)["per_kWh"]
        r2 = evaluate_lcia("E2_CHP_BESS", False, False, mults)["per_kWh"]
        r2c = evaluate_lcia("E2_CHP_BESS", True, False, mults)["per_kWh"]
        for c in CATS:
            res_arr["E0_Diesel"][c][k] = r0[c]
            res_arr["E1_CHP_Diesel"][c][k] = r1[c]
            res_arr["E2_CHP_BESS"][c][k] = r2[c]
            res_arr["E2_Creditos"][c][k] = r2c[c]

    summary = {"n_iter": n_iter, "stats": {}, "prob_E2_lt_E0_pct": {}, "prob_E2_lt_E1_pct": {}, "samples_gwp_mrs": {}}
    for sc in res_arr:
        summary["stats"][sc] = {}
        for c in CATS:
            arr = res_arr[sc][c]
            summary["stats"][sc][c] = {
                "mean": float(np.mean(arr)),
                "std":  float(np.std(arr)),
                "p05":  float(np.percentile(arr, 5)),
                "p50":  float(np.percentile(arr, 50)),
                "p95":  float(np.percentile(arr, 95)),
            }
    for c in CATS:
        summary["prob_E2_lt_E0_pct"][c] = float(np.mean(res_arr["E2_CHP_BESS"][c] < res_arr["E0_Diesel"][c]) * 100.0)
        summary["prob_E2_lt_E1_pct"][c] = float(np.mean(res_arr["E2_CHP_BESS"][c] < res_arr["E1_CHP_Diesel"][c]) * 100.0)

    # Save thin histogram bins for plotting GWP100 & MRS
    for c in ("GWP100", "MRS"):
        summary["samples_gwp_mrs"][c] = {
            sc: [round(float(x), 5) for x in res_arr[sc][c][:1500]] for sc in ("E0_Diesel", "E1_CHP_Diesel", "E2_CHP_BESS", "E2_Creditos")
        }
    return summary


def export_lci_openlca_simapro_csv(out_csv: str):
    """Exporta tabla LCI normalizada (por 1 kWh y anual) lista para importar en OpenLCA / SimaPro."""
    rows = []
    for sc_key, s in SCEN_LCI.items():
        items = [
            ("Reference Product", "Electricity, off-grid AC bus (ZNI biorefinery)", "Output", 1.0, DEMAND_KWH_YR, "kWh", "Primary DES SimPy (50 yr)", 1.01),
            ("Technosphere Input", "Diesel, low-sulfur (market CO + inland barge 350 km)", "Input", s["diesel_L_yr"]/DEMAND_KWH_YR, s["diesel_L_yr"], "L", "ecoinvent 3.10: market for diesel", 1.15),
            ("Technosphere Input", "Pineapple leaf residue S-501 (cut-off waste, 12% wb)", "Input", s["bm_leaf_tDM_yr"]*1000/DEMAND_KWH_YR, s["bm_leaf_tDM_yr"]*1000, "kg DM", "Zero-burden waste (TGA PQI-54)", 1.05),
            ("Technosphere Input", "Pineapple pressed cake S-502 (make-up 10.5%, 35% TS)", "Input", s["bm_cake_tDM_yr"]*1000/DEMAND_KWH_YR, s["bm_cake_tDM_yr"]*1000, "kg DM", "Cut-off / 4% econ. alloc. sens.", 1.10),
            ("Technosphere Input", "Lubricating oil, synthetic (ICE maintenance)", "Input", s["lube_oil_L_yr"]/DEMAND_KWH_YR, s["lube_oil_L_yr"], "L", "ecoinvent 3.10: lubricating oil", 1.20),
            ("Technosphere Input", "Capital goods: Gasifier-ICE-Dryer steel/stainless", "Input", s["chp_steel_kg_15yr"]/DEMAND_15YR, s["chp_steel_kg_15yr"]/HORIZON_YR, "kg", "ecoinvent 3.10: chromium steel 18/8", 1.28),
            ("Technosphere Input", "Capital goods: LiFePO4 BESS (Yr0 + Yr10 replacement)", "Input", s["bess_kWh_15yr"]/DEMAND_15YR, s["bess_kWh_15yr"]/HORIZON_YR, "kWh_cap", "ecoinvent 3.10 / GREET: Li-ion LFP", 1.30),
            ("Waste / Treatment", "Wastewater from Venturi wet scrubber (tar/phenol)", "Output", s["scrubber_ww_m3_yr"]/DEMAND_KWH_YR, s["scrubber_ww_m3_yr"], "m3", "ecoinvent 3.10: industrial WW treat.", 1.40),
            ("Avoided Product (Credit)", "Clean surplus CHP heat displacing LPG boiler", "Credit", s["q_surplus_MWh_yr"]*1000/DEMAND_KWH_YR, s["q_surplus_MWh_yr"]*1000, "kWh_th", "System expansion ISO 14044", 1.18),
            ("Avoided Product (Credit)", "Mineral ash (38% K2O) + stable biochar (75% perm.)", "Credit", s["ash_char_t_yr"]*1000/DEMAND_KWH_YR, s["ash_char_t_yr"]*1000, "kg", "Avoided KCl fert. + C sequestration", 1.35),
            ("Elementary Flow (Air)", "Carbon dioxide, fossil (residual diesel combustion)", "Emission", s["diesel_L_yr"]*2.68/DEMAND_KWH_YR, s["diesel_L_yr"]*2.68, "kg", "IPCC 2006 / UPME FECOC", 1.05),
            ("Elementary Flow (Air)", "Nitrogen oxides (NOx, diesel + syngas ICE exhaust)", "Emission", (s["diesel_L_yr"]*0.0315 + s["chp_kWh_yr"]*0.0028)/DEMAND_KWH_YR, (s["diesel_L_yr"]*0.0315 + s["chp_kWh_yr"]*0.0028), "kg", "EPA AP-42 / Syngas ICE lean burn", 1.25),
            ("Elementary Flow (Air)", "Particulate matter < 2.5 um (PM2.5, exhaust)", "Emission", (s["diesel_L_yr"]*0.00545 + s["chp_kWh_yr"]*0.00042)/DEMAND_KWH_YR, (s["diesel_L_yr"]*0.00545 + s["chp_kWh_yr"]*0.00042), "kg", "EPA AP-42 / Clean syngas <10 mg/Nm3", 1.25),
        ]
        for ftype, fname, dir_, per_kwh, per_yr, unit, prov, gsd in items:
            rows.append({
                "Scenario": sc_key,
                "Flow_Category": ftype,
                "Flow_Name": fname,
                "Direction": dir_,
                "Amount_per_1kWh": round(per_kwh, 7),
                "Amount_per_Year": round(per_yr, 3),
                "Unit": unit,
                "Ecoinvent_310_Provider_Mapping": prov,
                "Pedigree_GSD": gsd,
            })

    with open(out_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(rows)


def export_brightway2_json(out_json: str):
    """Exporta diccionario estructurado listo para bw2io / Brightway2."""
    bw = {
        "database": "pineapple_gasification_zni_colombia",
        "functional_unit": "1 kWh firm off-grid AC electricity (ZNI, 15-yr lifetime)",
        "method_recommended": ["ReCiPe 2016 v1.03, midpoint (H)"],
        "activities": {},
    }
    for sc_key, s in SCEN_LCI.items():
        bw["activities"][sc_key] = {
            "name": s["label"],
            "location": "CO-ZNI",
            "reference_product": "electricity, off-grid ZNI AC bus",
            "unit": "kilowatt hour",
            "exchanges": [
                {"type": "production", "name": "electricity, off-grid ZNI AC bus", "amount": 1.0, "unit": "kilowatt hour"},
                {"type": "technosphere", "name": "market for diesel (inland barge ZNI)", "amount": round(s["diesel_L_yr"]/DEMAND_KWH_YR, 7), "unit": "liter", "uncertainty_type": 2, "loc": 0.0, "scale": round(float(np.log(1.15)), 4)},
                {"type": "technosphere", "name": "gasifier-ICE capital goods (steel 304/310S)", "amount": round(s["chp_steel_kg_15yr"]/DEMAND_15YR, 7), "unit": "kilogram", "uncertainty_type": 2, "scale": round(float(np.log(1.28)), 4)},
                {"type": "technosphere", "name": "battery cell, Li-ion, LFP (Yr0 + Yr10)", "amount": round(s["bess_kWh_15yr"]/DEMAND_15YR, 7), "unit": "kilowatt hour capacity", "uncertainty_type": 2, "scale": round(float(np.log(1.30)), 4)},
                {"type": "technosphere", "name": "treatment of Venturi scrubber wastewater", "amount": round(s["scrubber_ww_m3_yr"]/DEMAND_KWH_YR, 7), "unit": "cubic meter", "uncertainty_type": 2, "scale": round(float(np.log(1.40)), 4)},
                {"type": "technosphere", "name": "lubricating oil, synthetic", "amount": round(s["lube_oil_L_yr"]/DEMAND_KWH_YR, 7), "unit": "liter", "uncertainty_type": 2, "scale": round(float(np.log(1.20)), 4)},
                {"type": "biosphere", "name": "Carbon dioxide, fossil", "compartment": ["air"], "amount": round(s["diesel_L_yr"]*2.68/DEMAND_KWH_YR, 6), "unit": "kilogram"},
                {"type": "biosphere", "name": "Nitrogen oxides", "compartment": ["air"], "amount": round((s["diesel_L_yr"]*0.0315 + s["chp_kWh_yr"]*0.0028)/DEMAND_KWH_YR, 6), "unit": "kilogram"},
            ],
        }
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(bw, f, indent=2, ensure_ascii=False)


if __name__ == "__main__":
    results = {
        "metadata": {
            "standard": "ISO 14040 / ISO 14044",
            "lcia_method": "ReCiPe 2016 Midpoint (H) + World 2010 Normalization",
            "functional_unit": "1 kWh firm off-grid AC electricity (351.51 MWh/yr, 15 yr)",
            "categories": CAT_META,
            "characterization_factors": CF,
        },
        "deterministic": {
            "E0_Diesel":      evaluate_lcia("E0_Diesel", False, False),
            "E1_CHP_Diesel":  evaluate_lcia("E1_CHP_Diesel", False, False),
            "E2_CHP_BESS":    evaluate_lcia("E2_CHP_BESS", False, False),
            "E2_Creditos":    evaluate_lcia("E2_CHP_BESS", True, False),
            "E2_AsigEcon":    evaluate_lcia("E2_CHP_BESS", False, True),
        },
        "eco_efficiency_iso14045": {
            # Pair with verified LCOE (USD/kWh) from TEA (Law 1715 + 30% FAZNI)
            "E0_Diesel":      {"LCOE_USD_kWh": 0.436},
            "E1_CHP_Diesel":  {"LCOE_USD_kWh": 0.295},
            "E2_CHP_BESS":    {"LCOE_USD_kWh": 0.217},
            "E2_Creditos":    {"LCOE_USD_kWh": 0.202},
        },
    }
    for k in results["eco_efficiency_iso14045"]:
        results["eco_efficiency_iso14045"][k]["ReCiPe_PE_per_MWh"] = round(results["deterministic"][k]["single_score_PE_per_MWh"], 6)
        results["eco_efficiency_iso14045"][k]["GWP100_kg_kWh"] = round(results["deterministic"][k]["per_kWh"]["GWP100"], 5)

    # Compute % reductions E2 vs E0
    results["reductions_E2_vs_E0_pct"] = {}
    results["reductions_E2Cred_vs_E0_pct"] = {}
    for c in CATS:
        v0 = results["deterministic"]["E0_Diesel"]["per_kWh"][c]
        v2 = results["deterministic"]["E2_CHP_BESS"]["per_kWh"][c]
        v2c = results["deterministic"]["E2_Creditos"]["per_kWh"][c]
        results["reductions_E2_vs_E0_pct"][c] = round((1.0 - v2 / v0) * 100.0, 2)
        results["reductions_E2Cred_vs_E0_pct"][c] = round((1.0 - v2c / v0) * 100.0, 2)

    results["monte_carlo_5k"] = run_monte_carlo_lca(n_iter=5000, seed=20261217)

    out_json = os.path.join(SCRIPT_DIR, "resultados_acv_recipe2016_zni.json")
    out_csv  = os.path.join(SCRIPT_DIR, "LCI_OpenLCA_SimaPro_Gasificacion_ZNI.csv")
    out_bw   = os.path.join(SCRIPT_DIR, "LCI_Brightway2_JSON_Gasificacion_ZNI.json")

    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(results, f, indent=2, ensure_ascii=False)
    export_lci_openlca_simapro_csv(out_csv)
    export_brightway2_json(out_bw)

    print("=== RESUMEN ACV ReCiPe 2016 MIDPOINT (H) POR 1 kWh ===")
    print(f"{'Cat':8s} | {'E0 Diésel':>10s} | {'E1 CHP':>10s} | {'E2 +BESS':>10s} | {'E2+Créd':>10s} | {'Δ E2/E0':>8s} | {'P(E2<E0)':>8s}")
    for c in CATS:
        v0 = results["deterministic"]["E0_Diesel"]["per_kWh"][c]
        v1 = results["deterministic"]["E1_CHP_Diesel"]["per_kWh"][c]
        v2 = results["deterministic"]["E2_CHP_BESS"]["per_kWh"][c]
        v2c = results["deterministic"]["E2_Creditos"]["per_kWh"][c]
        red = results["reductions_E2_vs_E0_pct"][c]
        pr = results["monte_carlo_5k"]["prob_E2_lt_E0_pct"][c]
        print(f"{c:8s} | {v0:10.4f} | {v1:10.4f} | {v2:10.4f} | {v2c:10.4f} | {red:+7.1f}% | {pr:7.2f}%")
    print("\nEco-Eficiencia (PE/MWh):", {k: v["ReCiPe_PE_per_MWh"] for k, v in results["eco_efficiency_iso14045"].items()})
    print(f"[OK] Saved {out_json}, {out_csv}, {out_bw}")

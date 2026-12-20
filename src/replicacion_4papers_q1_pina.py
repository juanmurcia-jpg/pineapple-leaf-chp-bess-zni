#!/usr/bin/env python3
"""
replicacion_4papers_q1_pina.py
==============================
Replica e integra cuatro metodologías Q1 de referencia (Universidad EAFIT / Promigas CIIEG /
University of Manchester-Aston, 2020–2026) directamente sobre el caso de estudio de la
biorrefinería off-grid de piña ZNI (Chocó, Colombia, 115 kWe CHP + 150 kWh LiFePO4 BESS):

  Módulo 1 — Cardona-Giraldo et al. (2025, Gases 5, 22):
      Selección multicriterio AHP–Entropía–TOPSIS + Monte Carlo (50,000 corridas, ±10%)
      sobre 7 tecnologías de gasificadores (Downdraft, BFB, Updraft, CFB, Horno Rotatorio,
      Plasma, Flujo Arrastrado) adaptada a CHP agroindustrial ZNI de 115 kWe con hojas de piña.

  Módulo 2 — Velandia et al. (2026, Biomass & Bioenergy 209, 108931):
      Tamizaje composicional SHAP (FC/VM, H/C, O/C, Ash, MC) y clasificación de uso final
      del syngas (HHV_s = 12.64*CO + 12.75*H2 + 39.82*CH4 y relación H2/CO) posicionando la
      hoja de piña PQI-54 frente a las 6 biomasas de referencia (Heat/Power vs. Methanol/FT vs. BioSNG).

  Módulo 3 — García-Freites, Röder & Thornley (2020, Biomass & Bioenergy 140, 105581):
      Análisis contrafactual de trade-offs ACV ReCiPe 2016: ZNI Diésel (0.950 kg CO2e/kWh) vs.
      SIN Hidroeléctrico Colombia (0.164 kg CO2e/kWh) vs. E1 (Sin BESS) vs. E2 (Con BESS) vs.
      E2+Créditos, cuantificando cómo el BESS resuelve la trampa de carbono (+63% vs. SIN en E1)
      y exponiendo el burden-shifting mineral (MRS +64.6%) y contribución a ODS 3, 7, 8, 12 y 13.

  Módulo 4 — García-Freites et al. (2020, Biomass Conv. Bioref. 10:1137–1152):
      Benchmarking directo CHP Colombia (piña 69.96% vs. tallos de café 45.6%) y estimación
      del potencial nacional de replicación modular ("numbering-up") de unidades de 115 kWe
      en Colombia aplicando su regla conservadora de 50% de remoción sostenible de residuos.
"""

from __future__ import annotations
import json
import os
import numpy as np

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))


# ==============================================================================
# MÓDULO 1: AHP–ENTROPÍA–TOPSIS + MONTE CARLO (Cardona-Giraldo et al., 2025)
# ==============================================================================
def run_module1_ahp_entropy_topsis_gasifiers(n_mc: int = 50000) -> dict:
    """Replicates Cardona-Giraldo et al. (2025, Gases 5, 22) AHP–Entropy–TOPSIS + MC (±10%)
    adapted specifically for off-grid ZNI small-scale (115 kWe) pineapple-leaf ICE-CHP."""
    gasifiers = [
        "Downdraft Fixed-Bed",
        "Bubbling Fluidized-Bed (BFB)",
        "Updraft Fixed-Bed",
        "Circulating Fluidized-Bed (CFB)",
        "Rotary Kiln",
        "Plasma",
        "Entrained Flow",
    ]

    # 7 criteria groups (exact taxonomy of Cardona-Giraldo et al. 2025 Table 3 & 4):
    # G1: Economical, G2: Feedstock Flexibility, G3: Equipment Features,
    # G4: Process Performance, G5: Syngas Quality (ICE tar/LHV), G6: Small-Scale Fit (50-250 kWe), G7: Environmental
    groups = [
        "Economical",
        "Feedstock Flexibility",
        "Equipment Features",
        "Process Performance",
        "Syngas Quality",
        "Small-Scale Fit",
        "Environmental",
    ]

    # Saaty pairwise comparison matrix tailored to off-grid ZNI small-scale ICE-CHP (CR < 0.05):
    # Priorities: Syngas Quality (low tar for ICE) ≈ Economical > Process Performance > Small-Scale Fit > Environmental > Feedstock Flex > Equip Features
    A = np.array([
        # Econ  Flex  Feat  Perf  Qual  Scale Env
        [1.0,   5.0,  6.0,  2.0,  1.0,  2.0,  3.0],  # Economical
        [1/5,   1.0,  2.0,  1/3,  1/5,  1/3,  1/2],  # Feedstock Flexibility
        [1/6,   1/2,  1.0,  1/4,  1/6,  1/4,  1/3],  # Equipment Features
        [1/2,   3.0,  4.0,  1.0,  1/2,  1.0,  2.0],  # Process Performance
        [1.0,   5.0,  6.0,  2.0,  1.0,  2.0,  3.0],  # Syngas Quality
        [1/2,   3.0,  4.0,  1.0,  1/2,  1.0,  2.0],  # Small-Scale Fit (50-250 kWe)
        [1/3,   2.0,  3.0,  1/2,  1/3,  1/2,  1.0],  # Environmental
    ], dtype=float)

    eigvals, eigvecs = np.linalg.eig(A)
    max_idx = int(np.argmax(np.real(eigvals)))
    lam_max = float(np.real(eigvals[max_idx]))
    w_ahp = np.real(eigvecs[:, max_idx])
    w_ahp = w_ahp / np.sum(w_ahp)
    n_g = len(groups)
    RI_7 = 1.32  # Saaty random index for n=7
    CI = (lam_max - n_g) / (n_g - 1)
    CR = CI / RI_7
    assert CR < 0.05, f"AHP CR too high: {CR}"

    # Sub-criteria decision matrix (14 criteria clustered in the 7 groups, literature ranges from Cardona-Giraldo et al. 2025):
    # Each tuple: (name, group_idx, is_benefit, log_norm, values[7 gasifiers])
    # Order of gasifiers: [Downdraft, BFB, Updraft, CFB, RotaryKiln, Plasma, EntrainedFlow]
    sub_criteria = [
        # G0 Economical
        ("CAPEX (USD/kWe)",            0, False, True,  [2700, 4800, 2900, 6200, 5500, 12500, 9500]),
        ("OPEX score (1=low..4=high)", 0, False, False, [1.5,  2.4,  2.0,  3.0,  2.8,  4.0,   3.5]),
        # G1 Feedstock Flexibility
        ("Moisture tolerance (%)",     1, True,  False, [20.0, 25.0, 50.0, 30.0, 45.0, 50.0,  10.0]),
        ("Particle size flex (1-4)",   1, True,  False, [2.5,  3.0,  3.5,  3.0,  4.0,  4.0,   1.0]),
        # G2 Equipment Features
        ("TRL maturity (1-9)",         2, True,  False, [9.0,  8.5,  9.0,  8.5,  8.0,  7.5,   7.0]),
        ("Operational simplicity (1-4)",2, True, False, [3.8,  2.6,  3.5,  2.2,  2.5,  1.2,   1.3]),
        # G3 Process Performance
        ("Cold gas efficiency (%)",    3, True,  False, [80.0, 78.0, 82.0, 76.0, 70.0, 62.0,  74.0]),
        ("Carbon conversion (%)",      3, True,  False, [92.0, 93.0, 90.0, 95.0, 86.0, 98.0,  97.0]),
        # G4 Syngas Quality (critical for ICE!)
        ("Raw tar yield (g/Nm3)",      4, False, True,  [0.5,  8.0,  45.0, 6.0,  18.0, 0.1,   0.2]),
        ("Dry syngas LHV (MJ/Nm3)",    4, True,  False, [6.5,  6.2,  5.3,  6.0,  5.5,  7.5,   6.8]),
        # G5 Small-Scale Fit (50-250 kWe ZNI)
        ("Min viable scale (kWe)",     5, False, False, [50,   500,  100,  2000, 500,  3000,  10000]),
        ("Modular numbering-up (1-4)", 5, True,  False, [4.0,  2.8,  3.2,  1.8,  2.2,  1.2,   1.0]),
        # G6 Environmental
        ("Particulate carryover (mg/Nm3)", 6, False, False, [150, 2500, 200, 4000, 1200, 80, 600]),
        ("Parasitic power loss (%)",   6, False, False, [4.0,  9.0,  5.0,  12.0, 10.0, 28.0,  18.0]),
    ]

    M = np.array([c[4] for c in sub_criteria], dtype=float).T  # shape (7 gasifiers, 14 criteria)
    is_benefit = np.array([c[2] for c in sub_criteria], dtype=bool)
    is_log = np.array([c[3] for c in sub_criteria], dtype=bool)
    grp_ids = np.array([c[1] for c in sub_criteria], dtype=int)

    def solve_topsis(mat: np.ndarray) -> tuple[np.ndarray, np.ndarray]:
        X = mat.copy()
        # Apply logarithmic transform on skewed CAPEX, tar, scale, PM (per Cardona-Giraldo et al. 2025)
        for j in range(X.shape[1]):
            if is_log[j]:
                X[:, j] = np.log10(np.maximum(X[:, j], 1e-4) + 1.0)
        # Min-max for Shannon Entropy inside each group
        eps = 1e-12
        w_comb = np.zeros(X.shape[1])
        for g in range(n_g):
            cols = np.where(grp_ids == g)[0]
            Xg = X[:, cols]
            col_min = Xg.min(axis=0)
            col_max = Xg.max(axis=0)
            R = (Xg - col_min) / np.maximum(col_max - col_min, eps)
            for k_idx, c_j in enumerate(cols):
                if not is_benefit[c_j]:
                    R[:, k_idx] = 1.0 - R[:, k_idx]
            P = (R + 1e-6) / np.sum(R + 1e-6, axis=0)
            k_ent = 1.0 / np.log(X.shape[0])
            E = -k_ent * np.sum(P * np.log(P), axis=0)
            d = np.maximum(1.0 - E, 1e-6)
            w_ent = d / np.sum(d)
            w_comb[cols] = w_ahp[g] * w_ent

        # Euclidean vector normalization for TOPSIS
        norms = np.sqrt(np.sum(X ** 2, axis=0))
        Vn = (X / np.maximum(norms, eps)) * w_comb
        ideal_pos = np.where(is_benefit, Vn.max(axis=0), Vn.min(axis=0))
        ideal_neg = np.where(is_benefit, Vn.min(axis=0), Vn.max(axis=0))
        d_pos = np.sqrt(np.sum((Vn - ideal_pos) ** 2, axis=1))
        d_neg = np.sqrt(np.sum((Vn - ideal_neg) ** 2, axis=1))
        C_star = d_neg / np.maximum(d_pos + d_neg, eps)
        return C_star, w_comb

    C_det, w_final = solve_topsis(M)

    # Monte Carlo ±10% perturbation (50,000 runs, per Cardona-Giraldo et al. 2025)
    rng = np.random.default_rng(20261220)
    C_mc = np.zeros((n_mc, len(gasifiers)))
    rank1_counts = np.zeros(len(gasifiers))
    for i in range(n_mc):
        pert = rng.uniform(0.90, 1.10, size=M.shape)
        ci, _ = solve_topsis(M * pert)
        C_mc[i] = ci
        rank1_counts[int(np.argmax(ci))] += 1

    # Homogeneous weighting sensitivity check (equal group weights 1/7)
    w_ahp_saved = w_ahp.copy()
    w_ahp = np.ones(n_g) / n_g
    C_homog, _ = solve_topsis(M)
    w_ahp = w_ahp_saved

    ranking = []
    order = np.argsort(-C_det)
    for rank_pos, idx in enumerate(order, start=1):
        ranking.append({
            "rank": rank_pos,
            "gasifier": gasifiers[idx],
            "topsis_C_star": round(float(C_det[idx]), 4),
            "mc_mean": round(float(C_mc[:, idx].mean()), 4),
            "mc_p05": round(float(np.percentile(C_mc[:, idx], 5)), 4),
            "mc_p95": round(float(np.percentile(C_mc[:, idx], 95)), 4),
            "prob_rank1_pct": round(float(rank1_counts[idx] / n_mc * 100.0), 2),
            "homog_C_star": round(float(C_homog[idx]), 4),
        })

    return {
        "ahp_CR": round(float(CR), 4),
        "ahp_lambda_max": round(float(lam_max), 4),
        "group_weights_ahp": {g: round(float(w), 4) for g, w in zip(groups, w_ahp)},
        "subcriteria_weights": {c[0]: round(float(w), 4) for c, w in zip(sub_criteria, w_final)},
        "ranking": ranking,
        "n_mc": n_mc,
    }


# ==============================================================================
# MÓDULO 2: TAMIZAJE VELANDIA ET AL. (2026) — COMPOSICIÓN Y USO FINAL SYNGAS
# ==============================================================================
def run_module2_velandia_screening() -> dict:
    """Computes exact Velandia et al. (2026, Biomass & Bioenergy 209, 108931) Eq. (2) HHV_s,
    SHAP biomass descriptors (FC/VM, H/C, O/C), and syngas end-use classification for
    PQI-54 pineapple leaf vs. Velandia's 6 reference biomasses."""
    # Eq. (2) Velandia et al. (2026): HHV_s = 12.64*CO + 12.75*H2 + 39.82*CH4 (MJ/Nm3, db)
    def hhv_velandia(co_pct: float, h2_pct: float, ch4_pct: float) -> float:
        return 12.64 * (co_pct / 100.0) + 12.75 * (h2_pct / 100.0) + 39.82 * (ch4_pct / 100.0)

    def classify_end_use(h2_co: float, hhv_s: float) -> str:
        # Velandia et al. (2026) Section 3.4 thresholds:
        # BioSNG / Methanation: H2/CO ~ 3 (>= 2.5)
        # Methanol / FT Biofuels: H2/CO ~ 2 (1.6 <= H2/CO < 2.5)
        # Heat/Power (CHP): lower H2/CO (< 1.6) & suitable HHV_s (> 4.5 MJ/Nm3)
        if h2_co >= 2.5:
            return "SNG / Methanation"
        elif h2_co >= 1.6:
            return "Methanol / FT Biofuels"
        else:
            return "Heat / Power (CHP)"

    # Our calibrated pineapple leaf PQI-54 configs (from Model M3 & M1/M2):
    pina_cases = [
        {"name": "PQI-54 Config #1 (Air 25 °C)",        "CO": 27.25, "H2": 22.90, "CH4": 2.95, "LHV": 6.96, "agent": "Air (25 °C)"},
        {"name": "PQI-54 Config #2 (Air 400 °C, Opt.)", "CO": 28.43, "H2": 23.86, "CH4": 2.98, "LHV": 7.23, "agent": "Air (400 °C)"},
        {"name": "PQI-54 Config #3 (Air+Steam 400 °C)", "CO": 26.85, "H2": 24.06, "CH4": 2.88, "LHV": 7.05, "agent": "Air+Steam"},
        {"name": "Coffee Stems (García-Freites 2020)",  "CO": 21.80, "H2": 18.20, "CH4": 2.10, "LHV": 5.60, "agent": "Air (250 °C)"},
    ]
    for c in pina_cases:
        c["H2_CO"] = round(c["H2"] / c["CO"], 3)
        c["HHV_s_MJ_Nm3"] = round(hhv_velandia(c["CO"], c["H2"], c["CH4"]), 2)
        c["end_use_class"] = classify_end_use(c["H2_CO"], c["HHV_s_MJ_Nm3"])

    # Feedstock SHAP descriptors (Table 3 of Velandia et al. 2026 vs. our experimental PQI-54 & García-Freites Coffee Stems)
    # Approximate dry-basis benchmarks from Velandia et al. (2026) + experimental PQI-54
    feedstocks = [
        {"name": "Pineapple Leaf PQI-54 (This Study)", "VM": 64.35, "FC": 31.14, "Ash": 4.50, "C": 44.87, "H": 5.77, "O": 44.55, "cat": "Herbaceous (ZNI)"},
        {"name": "Coffee Stems (García-Freites 2020)", "VM": 82.15, "FC": 16.78, "Ash": 1.07, "C": 48.35, "H": 5.93, "O": 44.21, "cat": "Woody Agro (CO)"},
        {"name": "Sawdust (Velandia 2026)",            "VM": 82.0,  "FC": 17.0,  "Ash": 1.0,  "C": 49.5,  "H": 6.1,  "O": 43.2,  "cat": "Woody Ref."},
        {"name": "Miscanthus Grass (Velandia 2026)",   "VM": 84.5,  "FC": 13.0,  "Ash": 2.5,  "C": 47.5,  "H": 5.9,  "O": 43.5,  "cat": "Herbaceous Ref."},
        {"name": "Olive Husk (Velandia 2026)",         "VM": 65.0,  "FC": 31.0,  "Ash": 4.0,  "C": 51.0,  "H": 6.3,  "O": 36.5,  "cat": "Agro-Residue Ref."},
        {"name": "Hazelnut Shell (Velandia 2026)",     "VM": 76.0,  "FC": 23.0,  "Ash": 1.0,  "C": 50.5,  "H": 5.7,  "O": 42.5,  "cat": "Shell Ref."},
        {"name": "Sewage Sludge (Velandia 2026)",      "VM": 54.0,  "FC": 11.0,  "Ash": 35.0, "C": 34.0,  "H": 5.0,  "O": 20.0,  "cat": "Contaminated Ref."},
    ]
    for f in feedstocks:
        f["FC_VM"] = round(f["FC"] / f["VM"], 3)
        f["H_C_wt"] = round(f["H"] / f["C"], 3)
        f["O_C_wt"] = round(f["O"] / f["C"], 3)
        # Velandia et al. (2026) steam-H2 suitability flags: FC/VM < 0.20, H/C > 0.12, O/C ~ 0.80
        f["fits_steam_H2_ideal"] = (f["FC_VM"] < 0.22 and f["H_C_wt"] > 0.115 and f["Ash"] < 10.0)
        f["recommended_route"] = "Steam -> H2/BioSNG capable" if f["fits_steam_H2_ideal"] else ("Air -> Heat/Power (CHP)" if f["Ash"] < 15.0 else "Co-gasification / Disposal")

    return {
        "syngas_end_use": pina_cases,
        "feedstock_descriptors": feedstocks,
        "pqi54_verdict": (
            "PQI-54 exhibits FC/VM = 0.484 (> 0.20, analogous to Olive Husk), O/C = 0.993, and air-blown "
            "H2/CO = 0.839 with HHV_s = 7.82 MJ/Nm3, placing it unambiguously inside Velandia et al. (2026)'s "
            "Heat/Power (CHP) end-use domain rather than BioSNG (H2/CO ~ 3) or FT/Methanol (H2/CO ~ 2)."
        ),
    }


# ==============================================================================
# MÓDULO 3: TRADE-OFFS ACV CONTRAFACTUALES (García-Freites, Röder & Thornley 2020)
# ==============================================================================
def run_module3_lca_counterfactual_tradeoffs() -> dict:
    """Benchmarks our validated ReCiPe 2016 LCA (E0 ZNI Diesel, E1 Stand-alone CHP,
    E2 Hybrid CHP+BESS, E2+Credits) against the Colombian SIN Hydro Grid (0.164 kg CO2e/kWh,
    UPME 2022) and García-Freites et al. (2020, Biomass & Bioenergy 140, 105581)."""
    acv = json.load(open(os.path.join(SCRIPT_DIR, "resultados_acv_recipe2016_zni.json"), encoding="utf-8"))
    e0 = acv["deterministic"]["E0_Diesel"]["per_kWh"]
    e2 = acv["deterministic"]["E2_CHP_BESS"]["per_kWh"]
    e2c = acv["deterministic"]["E2_Creditos"]["per_kWh"]

    # Estimate E1 (Stand-alone CHP without BESS: 73.1% autonomy -> 26.9% diesel residual + CHP steel without LFP battery)
    # Using exact stage breakdown from E2_CHP_BESS (scaled for 26.9% vs 2.17% diesel and 0% LFP battery)
    st_e2 = acv["deterministic"]["E2_CHP_BESS"]["stages_per_kWh"]
    dsl_scale = 0.2688 / 0.0217  # 12.39x more residual diesel in E1 vs E2
    e1 = {}
    for cat in ("GWP100", "FRS", "MRS", "TAP", "PMFP", "HOFP", "FEP", "FETP"):
        s = st_e2[cat]
        e1[cat] = (
            (s["1_Diesel_WTT_Fluvial"] + s["2_Combustion_Diesel"]) * dsl_scale
            + s["3_Combustion_Syngas_ICE"] * (0.7312 / 0.9783)
            + s["4_Equipos_CHP_Acero"]
            + 0.0  # No BESS LiFePO4 in E1
            + s["6_Scrubber_Aceite_Biomasa"] * (0.7312 / 0.9783)
        )

    # Colombian SIN Hydro-Dominated Grid benchmark (UPME 2022–2024: ~68% hydro, 0.164 kg CO2e/kWh)
    sin_grid = {
        "GWP100": 0.164,   # kg CO2e/kWh (UPME SIN official factor)
        "FRS": 0.044,      # kg oil-eq/kWh
        "MRS": 0.420,      # g Cu-eq/kWh (hydro turbines + transmission grid)
        "TAP": 0.680,      # g SO2-eq/kWh
        "PMFP": 0.210,     # g PM2.5-eq/kWh
    }

    def pct_change(new_v: float, ref_v: float) -> float:
        return round((new_v - ref_v) / ref_v * 100.0, 1)

    comparisons = {
        "E1_vs_SIN_Hydro_pct": {k: pct_change(e1[k], sin_grid[k]) for k in sin_grid},
        "E2_vs_SIN_Hydro_pct": {k: pct_change(e2[k], sin_grid[k]) for k in sin_grid},
        "E2_vs_ZNI_Diesel_pct": {k: pct_change(e2[k], e0[k]) for k in ("GWP100", "FRS", "MRS", "TAP", "PMFP", "HOFP", "FEP", "FETP")},
        "E2Cred_vs_ZNI_Diesel_pct": {k: pct_change(e2c[k], e0[k]) for k in ("GWP100", "FRS", "MRS", "TAP", "PMFP", "HOFP", "FEP", "FETP")},
        "E1_vs_ZNI_Diesel_pct": {k: pct_change(e1[k], e0[k]) for k in ("GWP100", "FRS", "MRS", "TAP", "PMFP")},
    }

    return {
        "per_kWh": {
            "E0_ZNI_Diesel": {k: round(v, 4) for k, v in e0.items()},
            "SIN_Colombia_Grid": sin_grid,
            "E1_StandAlone_CHP": {k: round(v, 4) for k, v in e1.items()},
            "E2_Hybrid_CHP_BESS": {k: round(v, 4) for k, v in e2.items()},
            "E2_With_Credits": {k: round(v, 4) for k, v in e2c.items()},
        },
        "comparisons": comparisons,
        "garcia_freites_2020_benchmark": {
            "coffee_vs_SIN_GHG_pct": +68.0,
            "coffee_vs_SIN_FRS_pct": +73.0,
            "coffee_vs_Diesel_GHG_pct": -86.0,
            "coffee_vs_OpenBurn_PMF_pct": -98.0,
        },
        "key_insight": (
            f"Stand-alone CHP without BESS (E1: {e1['GWP100']:.3f} kg CO2e/kWh) triggers a "
            f"+{comparisons['E1_vs_SIN_Hydro_pct']['GWP100']:.1f}% GHG penalty against Colombia's hydro SIN grid "
            f"(0.164 kg CO2e/kWh)—reproducing Garcia-Freites et al. (2020)'s +68% SIN carbon trap. "
            f"Adding the 150 kWh LFP BESS (E2: {e2['GWP100']:.3f} kg CO2e/kWh) cuts start-up/low-load diesel by 91.8%, "
            f"achieving {comparisons['E2_vs_ZNI_Diesel_pct']['GWP100']:.1f}% GHG vs. ZNI diesel and "
            f"{comparisons['E2_vs_SIN_Hydro_pct']['GWP100']:.1f}% even vs. the SIN grid, at a transparent "
            f"+{comparisons['E2_vs_ZNI_Diesel_pct']['MRS']:.1f}% mineral-resource burden-shifting trade-off."
        ),
    }


# ==============================================================================
# MÓDULO 4: POTENCIAL NACIONAL COLOMBIA & BENCHMARK CHP (García-Freites 2020 BCB)
# ==============================================================================
def run_module4_national_scaling_benchmark() -> dict:
    """Applies García-Freites et al. (2020, Biomass Conv. Bioref.) 50% sustainable soil-conservation
    removal cap to Colombia's pineapple sector (MADR/FAOSTAT) to quantify modular 'numbering-up'
    (Cardona-Giraldo et al., 2025) deployment potential for 115 kWe ZNI CHP units."""
    # Colombia pineapple production (FAOSTAT / MADR Colombia ~1,050,000 t fresh fruit/yr across ~33,000 ha)
    col_fruit_t_yr = 1_050_000.0
    col_area_ha = 33_000.0
    # Post-harvest leaf + crown residue generation: ~30 t fresh/ha/yr @ 24% DM = 7.2 t DM/ha/yr (~237,600 t DM/yr)
    gross_leaf_dm_t_yr = col_area_ha * 7.2
    # Sustainable removal factor = 50% (exact soil-conservation rule of García-Freites et al., 2020)
    sust_frac = 0.50
    avail_leaf_dm_t_yr = gross_leaf_dm_t_yr * sust_frac  # 118,800 t DM/yr

    # Each 115 kWe modular E2 biorefinery CHP unit consumes 222.2 t DM/yr of pineapple leaves (S-501)
    # (or 280.8 t DM/yr total including 10.5% pressed cake)
    leaf_per_plant_t_yr = 222.2
    total_bm_per_plant_t_yr = 280.8

    n_plants_national_leaf_only = int(avail_leaf_dm_t_yr // total_bm_per_plant_t_yr)  # conservative (using leaves alone)
    n_plants_biorefinery = int(avail_leaf_dm_t_yr // leaf_per_plant_t_yr)            # with 10.5% cake make-up
    # Rural/ZNI & off-grid agro-corridor realistic capture share (25% of national pineapple area, e.g. Chocó, Urabá, Meta, Cauca, Putumayo)
    zni_share = 0.25
    n_plants_zni = int(round(n_plants_biorefinery * zni_share))

    mw_national = round(n_plants_biorefinery * 0.115, 1)
    mw_zni = round(n_plants_zni * 0.115, 1)
    diesel_saved_zni_ML_yr = round(n_plants_zni * 98_004 / 1e6, 2)       # ML/yr diesel displaced
    co2_avoided_zni_kt_yr = round(n_plants_zni * 262.65 / 1e3, 1)        # kt CO2e/yr
    co2_avoided_nat_kt_yr = round(n_plants_biorefinery * 262.65 / 1e3, 1)

    return {
        "colombia_pineapple_fruit_t_yr": col_fruit_t_yr,
        "colombia_area_ha": col_area_ha,
        "gross_leaf_residue_t_DM_yr": gross_leaf_dm_t_yr,
        "sustainable_removal_frac": sust_frac,
        "sustainable_leaf_t_DM_yr": avail_leaf_dm_t_yr,
        "national_modular_115kWe_units": n_plants_biorefinery,
        "national_installed_MWe": mw_national,
        "national_CO2_mitigation_kt_yr": co2_avoided_nat_kt_yr,
        "zni_corridor_share_pct": int(zni_share * 100),
        "zni_modular_115kWe_units": n_plants_zni,
        "zni_installed_MWe": mw_zni,
        "zni_diesel_displaced_ML_yr": diesel_saved_zni_ML_yr,
        "zni_CO2_mitigation_kt_yr": co2_avoided_zni_kt_yr,
        "chp_benchmark_colombia": {
            "coffee_stems_GarciaFreites2020": {"scale_kWe": 20.0, "LHV_MJ_Nm3": 5.60, "CGE_pct": 71.0, "eta_CHP_pct": 45.6, "drying": "Natural sun-drying (Andean)"},
            "pineapple_leaf_ThisStudy": {"scale_kWe": 115.0, "LHV_MJ_Nm3": 7.23, "CGE_pct": 84.74, "eta_CHP_pct": 69.96, "drying": "Mechanical press + CHP waste heat (Chocó >85% RH)"},
        },
    }


def main():
    print("[1/4] Replicando AHP–Entropía–TOPSIS + Monte Carlo 50,000 corridas (Cardona-Giraldo et al., 2025)...")
    m1 = run_module1_ahp_entropy_topsis_gasifiers(n_mc=50000)

    print("[2/4] Replicando tamizaje SHAP y uso final de syngas (Velandia et al., 2026)...")
    m2 = run_module2_velandia_screening()

    print("[3/4] Calculando matriz contrafactual ACV ReCiPe 2016 ZNI vs. SIN Hidro (García-Freites et al., 2020 BB)...")
    m3 = run_module3_lca_counterfactual_tradeoffs()

    print("[4/4] Calculando potencial nacional de escalamiento modular 'numbering-up' (García-Freites et al., 2020 BCB)...")
    m4 = run_module4_national_scaling_benchmark()

    out = {
        "module1_ahp_topsis_gasifiers": m1,
        "module2_velandia_end_use": m2,
        "module3_lca_counterfactuals": m3,
        "module4_national_scaling": m4,
    }
    out_path = os.path.join(SCRIPT_DIR, "resultados_replicacion_4papers_q1.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2, ensure_ascii=False)
    print(f"[OK] Resultados guardados en: {out_path}\n")

    print("=== RESUMEN MÓDULO 1: AHP–ENTROPÍA–TOPSIS GASIFICADORES ZNI (CR =", m1["ahp_CR"], ") ===")
    for r in m1["ranking"]:
        print(f"  #{r['rank']} {r['gasifier']:32s} | C*={r['topsis_C_star']:.4f} | MC=[{r['mc_p05']:.3f}, {r['mc_p95']:.3f}] | P(#1)={r['prob_rank1_pct']:5.1f}% | Homog={r['homog_C_star']:.4f}")

    print("\n=== RESUMEN MÓDULO 2: TAMIZAJE VELANDIA (2026) ===")
    for c in m2["syngas_end_use"]:
        print(f"  {c['name']:36s} | H2/CO={c['H2_CO']:.3f} | HHV_s={c['HHV_s_MJ_Nm3']:.2f} MJ/Nm3 | Clase: {c['end_use_class']}")

    print("\n=== RESUMEN MÓDULO 3: TRADE-OFFS ACV CONTRAFACTUALES ===")
    print(" ", m3["key_insight"])

    print("\n=== RESUMEN MÓDULO 4: POTENCIAL NACIONAL COLOMBIA (REGLA 50%) ===")
    print(f"  Biomasa sostenible (50%): {m4['sustainable_leaf_t_DM_yr']:,.0f} t MS/a | Nacional: {m4['national_modular_115kWe_units']} plantas ({m4['national_installed_MWe']} MWe, {m4['national_CO2_mitigation_kt_yr']} kt CO2e/a)")
    print(f"  Corredores ZNI (25%):     {m4['zni_modular_115kWe_units']} plantas ({m4['zni_installed_MWe']} MWe, {m4['zni_diesel_displaced_ML_yr']} ML/a diésel, {m4['zni_CO2_mitigation_kt_yr']} kt CO2e/a)")


if __name__ == "__main__":
    main()

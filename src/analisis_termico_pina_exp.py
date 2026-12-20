#!/usr/bin/env python3
"""
analisis_termico_pina_exp.py
============================
Procesamiento riguroso de los datos experimentales crudos TGA/DTG/DTA de hoja de piña
(muestra PQI-54-220214, Tue Mar 08 12:33:08 2022, termopar Tipo S, atmósfera de aire,
rampa de calentamiento β = 10 °C/min desde 21.5 °C hasta 900.1 °C).

Extrae:
  1. Trazas completas TG (Δm rel, %), DTG (%/°C y %/min), DTA (µV) (15,625 puntos).
  2. Descomposición experimental equivalente de análisis próximo (M, VM, FC/Char, Ceniza).
  3. Temperaturas características (T_i, T_p1, T_trans, T_p2, T_f, ΔT_1/2), índice de
     devolatilización D_i y parámetro característico de combustión S.
  4. Cinética aparente de rampa única por Coats-Redfern (β = 10 °C/min) para Etapa I
     (devolatilización hemicelulosa+celulosa) y Etapa II (oxidación de char), con contraste
     metodológico frente a los métodos isoconversionales multi-rampa KAS/Friedman de Manic et al.
  5. Composición elemental renormalizada base seca (Pina_Hoja_Exp_PQI54) para calibrar M1–M4.
"""

from __future__ import annotations
import json
import math
import os
import numpy as np
from docx import Document

DOCX_SRC = "/home/antigravity/upload/0b697781-d944-4ec8-ab5e-17ee294bc909/Análsis_Térmico_Piña.docx"
BETA_C_MIN = 10.0  # °C/min confirmado experimentalmente (atmósfera de aire, hasta 900 °C)
R_GAS_KJ = 8.314462618e-3  # kJ/(mol·K)


def parse_raw_docx(path: str) -> tuple[np.ndarray, np.ndarray, np.ndarray]:
    doc = Document(path)
    paras = [p.text.strip() for p in doc.paragraphs]

    # Detectar fronteras exactas de los 3 bloques por 'Source file:'
    starts = [i for i, t in enumerate(paras) if t.startswith("NONAME:")]
    assert len(starts) == 3, f"Se esperaban 3 bloques térmicos, encontrados {len(starts)}"

    def parse_block(i0: int, i1: int) -> np.ndarray:
        rows = []
        for t in paras[i0:i1]:
            parts = t.replace(",", ".").split()
            if len(parts) == 2:
                try:
                    rows.append((float(parts[0]), float(parts[1])))
                except ValueError:
                    pass
        arr = np.array(rows, dtype=float)
        # Ordenar por temperatura creciente por seguridad
        return arr[np.argsort(arr[:, 0])]

    dta = parse_block(starts[0], starts[1])
    tg = parse_block(starts[1], starts[2])
    dtg = parse_block(starts[2], len(paras))
    return dta, tg, dtg


def coats_redfern_fit(
    T_c: np.ndarray,
    mass_rem: np.ndarray,
    t_lo: float,
    t_hi: float,
    beta: float = BETA_C_MIN,
    orders: tuple[float, ...] = (0.5, 1.0, 1.5, 2.0),
) -> dict:
    """Ajuste cinético integral Coats-Redfern para una etapa aislada [t_lo, t_hi]:
        ln[ g(α) / T² ] = ln[ (A·R)/(β·E_a) · (1 - 2RT/E_a) ] - E_a / (R·T)
    donde g(α) = -ln(1-α) para n=1, y g(α) = [1 - (1-α)^(1-n)]/(1-n) para n ≠ 1."""
    mask = (T_c >= t_lo) & (T_c <= t_hi)
    Ts = T_c[mask]
    ms = mass_rem[mask]
    m0 = float(ms[0])
    mf = float(ms[-1])
    alpha = (m0 - ms) / max(1e-9, (m0 - mf))

    # Usar ventana estable 0.08 <= α <= 0.88 para evitar ruido de colas
    valid = (alpha >= 0.08) & (alpha <= 0.88)
    Tv = Ts[valid] + 273.15  # K
    av = alpha[valid]
    invT = 1.0 / Tv

    fits = {}
    best_n = None
    best_r2 = -1.0
    for n in orders:
        if abs(n - 1.0) < 1e-6:
            g_a = -np.log(1.0 - av)
        else:
            g_a = (1.0 - (1.0 - av) ** (1.0 - n)) / (1.0 - n)
        y = np.log(g_a / (Tv ** 2))
        slope, intercept = np.polyfit(invT, y, 1)
        y_hat = slope * invT + intercept
        ss_res = float(np.sum((y - y_hat) ** 2))
        ss_tot = float(np.sum((y - np.mean(y)) ** 2))
        r2 = 1.0 - ss_res / max(1e-12, ss_tot)
        Ea = -slope * R_GAS_KJ  # kJ/mol
        T_mean = float(np.mean(Tv))
        corr = max(0.1, 1.0 - 2.0 * R_GAS_KJ * T_mean / max(1.0, Ea))
        A_min = math.exp(intercept) * beta * Ea / (R_GAS_KJ * corr)
        fits[str(n)] = {
            "n": n,
            "Ea_kJ_mol": round(float(Ea), 2),
            "log10_A_min": round(math.log10(max(1e-30, A_min)), 3),
            "A_min": float(f"{A_min:.3e}"),
            "R2": round(float(r2), 4),
            "slope": round(float(slope), 2),
            "intercept": round(float(intercept), 4),
        }
        if r2 > best_r2:
            best_r2 = r2
            best_n = str(n)

    # Puntos muestreados para graficar recta de Coats-Redfern (n=1 y best_n)
    idx_sub = np.linspace(0, len(Tv) - 1, min(60, len(Tv)), dtype=int)
    n_plot = float(best_n)
    if abs(n_plot - 1.0) < 1e-6:
        g_plot = -np.log(1.0 - av[idx_sub])
    else:
        g_plot = (1.0 - (1.0 - av[idx_sub]) ** (1.0 - n_plot)) / (1.0 - n_plot)
    y_plot = np.log(g_plot / (Tv[idx_sub] ** 2))

    return {
        "T_range_C": [t_lo, t_hi],
        "m0_pct": round(m0, 3),
        "mf_pct": round(mf, 3),
        "best_order": float(best_n),
        "best_fit": fits[best_n],
        "order1_fit": fits["1.0"],
        "all_orders": fits,
        "plot_1000_over_T": [round(float(x), 4) for x in (1000.0 / Tv[idx_sub])],
        "plot_y": [round(float(v), 4) for v in y_plot],
    }


def analyze() -> dict:
    dta, tg, dtg = parse_raw_docx(DOCX_SRC)

    T_tg = tg[:, 0]
    dM_tg = tg[:, 1]          # % relativo negativo (0 a -95.97%)
    M_rem = 100.0 + dM_tg     # % masa remanente (100 a 4.03%)
    T_dtg = dtg[:, 0]
    dtg_per_C = dtg[:, 1]     # % / °C
    dtg_per_min = dtg_per_C * BETA_C_MIN  # % / min (a β = 10 °C/min)
    T_dta = dta[:, 0]
    dta_uV = dta[:, 1]

    def val_at(T_arr, Y_arr, T_q):
        i = int(np.argmin(np.abs(T_arr - T_q)))
        return float(T_arr[i]), float(Y_arr[i])

    # 1. Picos característicos DTG y DTA
    def find_ext(T_arr, Y_arr, t0, t1, mode="min"):
        m = (T_arr >= t0) & (T_arr <= t1)
        subT, subY = T_arr[m], Y_arr[m]
        idx = int(np.argmin(subY)) if mode == "min" else int(np.argmax(subY))
        return float(subT[idx]), float(subY[idx])

    Tp_deh, dtg_deh = find_ext(T_dtg, dtg_per_C, 30, 140, "min")
    Tp_dev, dtg_dev = find_ext(T_dtg, dtg_per_C, 150, 350, "min")
    T_trans, dtg_trans = find_ext(T_dtg, dtg_per_C, 330, 405, "max")
    Tp_char, dtg_char = find_ext(T_dtg, dtg_per_C, 405, 520, "min")

    Tdta_endo, dta_endo = find_ext(T_dta, dta_uV, 30, 140, "min")
    Tdta_dev, dta_dev = find_ext(T_dta, dta_uV, 180, 370, "max")
    Tdta_char, dta_char = find_ext(T_dta, dta_uV, 400, 520, "max")

    # 2. Temperaturas de inicio extrapolado (T_i, método de tangentes ASTM E2550 / ISO 11358),
    #    burnout (T_f) y ancho a media altura (ΔT_1/2)
    #    Intersección entre la meseta TG a 150 °C y la recta tangente en el pico principal DTG (Tp_dev)
    _, dM_150_ref = val_at(T_tg, dM_tg, 150.0)
    _, dM_p1 = val_at(T_tg, dM_tg, Tp_dev)
    T_onset = float(Tp_dev + (dM_150_ref - dM_p1) / dtg_dev)

    # Ancho a media altura ΔT_1/2 del pico principal DTG (|DTG| >= 0.5 * |DTG_max|)
    m_half = (T_dtg >= 150) & (T_dtg <= 355) & (np.abs(dtg_per_C) >= 0.5 * abs(dtg_dev))
    dT_half = float(T_dtg[m_half][-1] - T_dtg[m_half][0])

    # Burnout T_f: último T > Tp_char donde |DTG| >= 5% del pico de char
    m_bo = (T_dtg >= Tp_char) & (T_dtg <= 600) & (np.abs(dtg_per_C) >= 0.05 * abs(dtg_char))
    T_burnout = float(T_dtg[m_bo][-1])

    # 3. Descomposición de masa por etapa (análisis próximo equivalente en TGA aire)
    _, dM_105 = val_at(T_tg, dM_tg, 105.0)
    _, dM_150 = val_at(T_tg, dM_tg, 150.0)
    _, dM_trans = val_at(T_tg, dM_tg, T_trans)
    _, dM_450 = val_at(T_tg, dM_tg, 450.0)
    _, dM_550 = val_at(T_tg, dM_tg, 550.0)
    _, dM_800 = val_at(T_tg, dM_tg, 800.0)
    dM_900 = float(dM_tg[-1])

    moist_wb = -dM_150                      # 10.47% wb (21-150 °C)
    vm_wb = -(dM_trans - dM_150)            # 57.61% wb (150-349.7 °C)
    char_ox_wb = -(dM_550 - dM_trans)       # 26.49% wb (349.7-550 °C)
    carb_wb = -(dM_900 - dM_550)            # 1.40% wb (550-900 °C, de ellos 0.90% en 800-900 °C)
    fc_total_wb = -(dM_900 - dM_trans)      # 27.88% wb (349.7-900 °C)
    ash_wb = 100.0 + dM_900                 # 4.03% wb

    dry_frac = (100.0 - moist_wb) / 100.0
    vm_db = vm_wb / dry_frac
    fc_db = fc_total_wb / dry_frac
    ash_db = ash_wb / dry_frac

    # Fracción de masa orgánica liberada a T_pyr = 450 °C (M3 Trninić) y 550 °C
    org_total = -dM_900 - moist_wb
    org_at_450_pct = ((-dM_450 - moist_wb) / org_total) * 100.0
    org_at_550_pct = ((-dM_550 - moist_wb) / org_total) * 100.0

    # 4. Índices de reactividad térmica (a β = 10 °C/min)
    R_max_dev = abs(dtg_dev) * BETA_C_MIN        # %/min
    R_max_char = abs(dtg_char) * BETA_C_MIN      # %/min
    # Velocidad media de pérdida de masa entre T_onset y T_burnout
    time_span_min = (T_burnout - T_onset) / BETA_C_MIN
    _, dM_ti = val_at(T_tg, dM_tg, T_onset)
    _, dM_tf = val_at(T_tg, dM_tg, T_burnout)
    R_mean = abs(dM_tf - dM_ti) / max(1e-6, time_span_min)  # %/min

    # Índice de devolatilización D_i = R_max / (T_i * T_max * ΔT_1/2) [10^-7 % min^-1 °C^-3]
    D_i = R_max_dev / (T_onset * Tp_dev * dT_half)
    # Índice integral de combustibilidad S = (R_max * R_mean) / (T_i^2 * T_f) [10^-7 %^2 min^-2 °C^-3]
    S_comb = (R_max_dev * R_mean) / ((T_onset ** 2) * T_burnout)

    # 5. Cinética aparente Coats-Redfern (Etapa I devolatilización y Etapa II oxidación char)
    cr_stage1 = coats_redfern_fit(T_tg, M_rem, 190.0, 335.0, beta=BETA_C_MIN)
    cr_stage2 = coats_redfern_fit(T_tg, M_rem, 405.0, 468.0, beta=BETA_C_MIN)

    # 6. Calibración elemental base seca de Pina_Hoja_Exp_PQI54 (anclada en DAF de corona de piña
    #    COBEM 2025 / da Silva Melo et al., renormalizada al 4.50% db de ceniza experimental!)
    #    Corona bibliográfica: C=43.52, H=5.60, O=43.20, N=0.25, S=0.05, Ash=7.38 (DAF=92.62%)
    daf_ref = 100.0 - 7.38
    daf_exp = 100.0 - ash_db
    scale = daf_exp / daf_ref
    C_exp = round(43.52 * scale, 2)
    H_exp = round(5.60 * scale, 2)
    O_exp = round(43.20 * scale, 2)
    N_exp = round(0.25 * scale, 2)
    S_exp = round(0.05 * scale, 2)
    # Ajuste de redondeo en O para sumar 100.00% exacto
    ash_db_r = round(ash_db, 2)
    O_exp = round(100.0 - (C_exp + H_exp + N_exp + S_exp + ash_db_r), 2)
    # Correlación Channiwala & Parikh (2002)
    hhv_exp = round(0.3491 * C_exp + 1.1783 * H_exp + 0.1005 * S_exp - 0.1034 * O_exp - 0.0151 * N_exp - 0.0211 * ash_db_r, 2)
    lhv_exp = round(hhv_exp - 2.442 * 8.936 * (H_exp / 100.0), 2)

    # 7. Comparativa de referencia contra Manic et al. (Tabla 1 del PDF TGA-DSC-MS)
    manic_ref = [
        {"biomass": "Cáscara de Avellana (Manic et al.)", "M_wb": 9.27, "VM_db": 74.16, "FC_db": 24.42, "Ash_db": 1.42, "HHV_db": 19.62, "Ea_kJ_mol_range": "155–210 (KAS/FR N₂)"},
        {"biomass": "Aserrín de Haya (Manic et al.)", "M_wb": 6.45, "VM_db": 79.62, "FC_db": 19.86, "Ash_db": 0.52, "HHV_db": 18.85, "Ea_kJ_mol_range": "148–195 (KAS/FR N₂)"},
        {"biomass": "Aserrín MDF (Manic et al.)", "M_wb": 5.40, "VM_db": 81.10, "FC_db": 17.55, "Ash_db": 1.35, "HHV_db": 18.70, "Ea_kJ_mol_range": "135–185 (KAS/FR N₂)"},
        {"biomass": "Hoja de Piña Exp. PQI-54 (Este estudio)", "M_wb": round(moist_wb, 2), "VM_db": round(vm_db, 2), "FC_db": round(fc_db, 2), "Ash_db": ash_db_r, "HHV_db": hhv_exp, "Ea_kJ_mol_range": f"{cr_stage1['order1_fit']['Ea_kJ_mol']} (I) / {cr_stage2['order1_fit']['Ea_kJ_mol']} (II) (CR aire)"},
    ]

    # Muestras submuestreadas (450 puntos uniformes) para el tablero interactivo HTML
    t_grid = np.linspace(25.0, 898.0, 450)
    tg_sub = np.interp(t_grid, T_tg, M_rem)
    dtg_sub = np.interp(t_grid, T_dtg, dtg_per_min)
    dta_sub = np.interp(t_grid, T_dta, dta_uV)

    res = {
        "metadata": {
            "sample_id": "PQI-54-220214",
            "date": "2022-03-08 12:33:08",
            "thermocouple": "Type-S",
            "atmosphere": "Aire (oxidante)",
            "heating_rate_C_min": BETA_C_MIN,
            "T_range_C": [round(float(T_tg[0]), 2), round(float(T_tg[-1]), 2)],
            "n_points": {"DTA": len(dta), "TG": len(tg), "DTG": len(dtg), "total": len(dta) + len(tg) + len(dtg)},
        },
        "thermal_events": {
            "T_onset_dev_C": round(T_onset, 2),
            "T_peak_deh_DTG_C": round(Tp_deh, 2),
            "DTG_peak_deh_pct_min": round(dtg_deh * BETA_C_MIN, 3),
            "T_peak_deh_DTA_endo_C": round(Tdta_endo, 2),
            "DTA_endo_uV": round(dta_endo, 3),
            "T_peak_dev_DTG_C": round(Tp_dev, 2),
            "DTG_peak_dev_pct_C": round(dtg_dev, 4),
            "DTG_peak_dev_pct_min": round(dtg_dev * BETA_C_MIN, 3),
            "T_peak_dev_DTA_exo_C": round(Tdta_dev, 2),
            "DTA_dev_exo_uV": round(dta_dev, 2),
            "dT_half_dev_C": round(dT_half, 2),
            "T_transition_C": round(T_trans, 2),
            "T_peak_char_DTG_C": round(Tp_char, 2),
            "DTG_peak_char_pct_C": round(dtg_char, 4),
            "DTG_peak_char_pct_min": round(dtg_char * BETA_C_MIN, 3),
            "T_peak_char_DTA_exo_C": round(Tdta_char, 2),
            "DTA_char_exo_uV": round(dta_char, 2),
            "T_burnout_C": round(T_burnout, 2),
        },
        "proximate_experimental": {
            "moisture_105C_wb_pct": round(-dM_105, 2),
            "moisture_150C_wb_pct": round(moist_wb, 2),
            "volatile_matter_wb_pct": round(vm_wb, 2),
            "volatile_matter_db_pct": round(vm_db, 2),
            "char_oxidation_350_550_wb_pct": round(char_ox_wb, 2),
            "carbonates_800_900_wb_pct": round(-(dM_900 - dM_800), 2),
            "fixed_carbon_total_wb_pct": round(fc_total_wb, 2),
            "fixed_carbon_total_db_pct": round(fc_db, 2),
            "ash_800C_wb_pct": round(100.0 + dM_800, 2),
            "ash_900C_wb_pct": round(ash_wb, 2),
            "ash_900C_db_pct": ash_db_r,
            "organic_loss_completed_at_450C_pct": round(org_at_450_pct, 2),
            "organic_loss_completed_at_550C_pct": round(org_at_550_pct, 2),
        },
        "reactivity_indices": {
            "R_max_dev_pct_min": round(R_max_dev, 3),
            "R_max_char_pct_min": round(R_max_char, 3),
            "R_mean_pct_min": round(R_mean, 3),
            "D_i_1e7": round(D_i * 1e7, 3),
            "S_comb_1e7": round(S_comb * 1e7, 3),
        },
        "kinetics_coats_redfern": {
            "stage1_devolatilization": cr_stage1,
            "stage2_char_oxidation": cr_stage2,
            "methodological_note": (
                "Coats-Redfern de rampa única (β = 10 °C/min en aire) determina energía de activación aparente "
                "para devolatilización y oxidación del char. Los métodos isoconversionales model-free de Manic et al. "
                "(KAS/Friedman) requieren >= 3 rampas en N2 (5/10/20 °C/min) y se plantean como validación experimental futura."
            ),
        },
        "calibrated_biomass_Pina_Hoja_Exp_PQI54": {
            "C": C_exp, "H": H_exp, "O": O_exp, "N": N_exp, "S": S_exp, "Ash": ash_db_r,
            "VM": round(vm_db, 2), "FC": round(fc_db, 2), "moisture_wb": 12.0,
            "hhv_db": hhv_exp, "lhv_db": lhv_exp, "k_ash_pct": 38.0,
            "ash_reduction_vs_lit_corona_pct": round((7.38 - ash_db_r) / 7.38 * 100.0, 1),
        },
        "manic_benchmark": manic_ref,
        "curves_web_450pts": {
            "T_C": [round(float(x), 2) for x in t_grid],
            "TG_rem_pct": [round(float(x), 3) for x in tg_sub],
            "DTG_pct_min": [round(float(x), 4) for x in dtg_sub],
            "DTA_uV": [round(float(x), 3) for x in dta_sub],
        },
    }
    return res


if __name__ == "__main__":
    res = analyze()
    out_dir = os.path.dirname(os.path.abspath(__file__))
    out_json = os.path.join(out_dir, "resultados_tga_hoja_pina_exp.json")
    with open(out_json, "w", encoding="utf-8") as f:
        json.dump(res, f, indent=2, ensure_ascii=False)

    ev = res["thermal_events"]
    pr = res["proximate_experimental"]
    ri = res["reactivity_indices"]
    cr1 = res["kinetics_coats_redfern"]["stage1_devolatilization"]
    cr2 = res["kinetics_coats_redfern"]["stage2_char_oxidation"]
    bm = res["calibrated_biomass_Pina_Hoja_Exp_PQI54"]

    print("=== ANÁLISIS TÉRMICO EXPERIMENTAL HOJA DE PIÑA (PQI-54-220214 · Aire · 10 °C/min) ===")
    print(f"  Puntos crudos: {res['metadata']['n_points']}")
    print(f"  Eventos DTG:   Deshidr. {ev['T_peak_deh_DTG_C']} °C ({ev['DTG_peak_deh_pct_min']} %/min) | "
          f"Devolat. {ev['T_peak_dev_DTG_C']} °C ({ev['DTG_peak_dev_pct_min']} %/min, onset {ev['T_onset_dev_C']} °C, ΔT½={ev['dT_half_dev_C']} °C) | "
          f"Char {ev['T_peak_char_DTG_C']} °C ({ev['DTG_peak_char_pct_min']} %/min, burnout {ev['T_burnout_C']} °C)")
    print(f"  Eventos DTA:   Endo {ev['T_peak_deh_DTA_endo_C']} °C | Exo I {ev['T_peak_dev_DTA_exo_C']} °C ({ev['DTA_dev_exo_uV']} µV) | Exo II {ev['T_peak_char_DTA_exo_C']} °C ({ev['DTA_char_exo_uV']} µV)")
    print(f"  Próximo Exp.:  M={pr['moisture_150C_wb_pct']}% wb | VM={pr['volatile_matter_db_pct']}% db | FC={pr['fixed_carbon_total_db_pct']}% db | Ash={pr['ash_900C_db_pct']}% db (wb {pr['ash_900C_wb_pct']}%)")
    print(f"  Validación M3: A 450 °C -> {pr['organic_loss_completed_at_450C_pct']}% pérdida orgánica | 800-900 °C carbonatos: -{pr['carbonates_800_900_wb_pct']}% wb")
    print(f"  Índices:       D_i = {ri['D_i_1e7']} × 10^-7 %·min^-1·°C^-3 | S = {ri['S_comb_1e7']} × 10^-7 %^2·min^-2·°C^-3")
    print(f"  Coats-Redfern Etapa I  (190-335 °C): n=1 -> Ea={cr1['order1_fit']['Ea_kJ_mol']} kJ/mol (R²={cr1['order1_fit']['R2']}) | best n={cr1['best_order']} -> Ea={cr1['best_fit']['Ea_kJ_mol']} kJ/mol (R²={cr1['best_fit']['R2']})")
    print(f"  Coats-Redfern Etapa II (405-468 °C): n=1 -> Ea={cr2['order1_fit']['Ea_kJ_mol']} kJ/mol (R²={cr2['order1_fit']['R2']}) | best n={cr2['best_order']} -> Ea={cr2['best_fit']['Ea_kJ_mol']} kJ/mol (R²={cr2['best_fit']['R2']})")
    print(f"  Biomasa Calib: Pina_Hoja_Exp_PQI54 -> C={bm['C']}, H={bm['H']}, O={bm['O']}, N={bm['N']}, S={bm['S']}, Ash={bm['Ash']}% | HHV={bm['hhv_db']} MJ/kg, LHV={bm['lhv_db']} MJ/kg (-{bm['ash_reduction_vs_lit_corona_pct']}% ceniza vs lit.)")
    print(f"[OK] Guardado {out_json}")

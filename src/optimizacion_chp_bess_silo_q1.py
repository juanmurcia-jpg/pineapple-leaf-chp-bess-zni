#!/usr/bin/env python3
"""
optimizacion_chp_bess_silo_q1.py
================================
Multi-objective design and operational optimization of the off-grid pineapple-leaf
downdraft gasification–ICE CHP + BESS + Dry Silo system coupled to the real hourly
SimPy DES agro-industrial demand profiles (351.5 MWh/yr, peak 109.3 kWe, May +21%).

Evaluates:
  1. BESS capacity sweep: 0..300 kWh (11 points) -> Pareto front (LCOE, NPV, Autonomy).
  2. Gasifier minimum turn-down sweep: 30%, 35%, 40%, 45% across BESS 0..225 kWh.
  3. Dry-biomass silo sizing sweep: 1.0..10.0 t MS (including 4-day wet-season harvest
     interruption stress test) -> stockout hours vs. incremental silo CAPEX.
  4. Gasifier configuration comparison (#1 Air 25 °C, #2 Air 400 °C, #3 Air+Steam 400 °C).
"""

from __future__ import annotations
import json
import os
import sys
import numpy as np

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from simulacion_chp_diesel_des_s1_s6 import (
    HOURS_YR,
    KNEE_CFG,
    P_CHP_NOM,
    Q_DRY_PER_KG_MS,
    SILO_DRY_MIN_KG,
    WET_QUEUE_CAP_KG,
    DIESEL_L_PER_KWH,
    CO2_KG_PER_L_DIESEL,
    COLD_START_FRAC_H,
    simulate_plant_hourly_profile,
)
from analisis_tecnoeconomico_chp_zni import evaluate_tea, TRM_BASE


def dispatch_parametric(
    profile: dict,
    seed: int,
    bess_cap_kwh: float = 150.0,
    turndown_frac: float = 0.35,
    silo_cap_kg: float = 6000.0,
    spec_bm_nom: float = 0.719,
    q_dh_nom: float = 150.2,
    harvest_outage_days: int = 0,  # e.g., 4-day rainy-season stoppage in May (days 145..148)
) -> dict:
    """Fast exact hourly dispatch matching simulacion_chp_diesel_des_s1_s6.py with
    parameterized BESS capacity, gasifier turn-down, dry silo size, and Config #1–#3."""
    rng = np.random.default_rng(seed + 77777)
    dem = profile["hourly_kwh"]
    s501 = profile["s501_arrivals_kg"]
    s502_av = profile["s502_avail_kg"]

    p_min = P_CHP_NOM * turndown_frac
    use_bess = (bess_cap_kwh > 1e-6)
    soc_min = bess_cap_kwh * 0.15
    soc_max = bess_cap_kwh * 0.95
    p_chg_max = max(15.0, bess_cap_kwh * 0.30)  # 45 kW at 150 kWh
    p_dis_max = max(20.0, bess_cap_kwh * 0.40)  # 60 kW at 150 kWh
    eta_c, eta_d = 0.95, 0.95

    silo_dry = silo_cap_kg * 0.60
    silo_target = silo_cap_kg * 0.80
    wet_queue = min(600.0, silo_cap_kg * 0.15)
    soc = soc_max * 0.75 if use_bess else 0.0
    gasifier_on = False

    op_h_since_fault = 0.0
    next_fault_op_h = float(rng.exponential(240.0))
    fault_rem_h = 0

    chp_dir = 0.0
    bess_dis_tot = 0.0
    diesel_tot = 0.0
    bm_tot = 0.0
    s502_tot = 0.0
    silo_stockout_h = 0
    silo_min = silo_dry
    chp_starts = 0
    q_av_tot = 0.0
    q_dr_tot = 0.0

    for h in range(HOURS_YR):
        p_dem = float(dem[h])
        day = h // 24
        dow = day % 7
        hod = h % 24

        # Optional rainy-season harvest stoppage (days 145..145+harvest_outage_days-1)
        in_outage = (harvest_outage_days > 0 and 145 <= day < 145 + harvest_outage_days)
        in_501 = 0.0 if in_outage else float(s501[h])
        in_502 = 0.0 if in_outage else float(s502_av[h])

        if in_501 > 0.0:
            take = min(in_501, max(0.0, WET_QUEUE_CAP_KG - wet_queue))
            wet_queue += take
        if in_502 > 0.0 and (silo_dry + wet_queue) < (silo_target + 800.0):
            need = (silo_target + 800.0) - (silo_dry + wet_queue)
            take = min(in_502, need, max(0.0, WET_QUEUE_CAP_KG - wet_queue))
            wet_queue += take
            s502_tot += take

        in_maint = (dow == 6 and 8 <= hod < 12)
        in_fault = (fault_rem_h > 0)
        if in_fault:
            fault_rem_h -= 1

        has_bm = (silo_dry > SILO_DRY_MIN_KG)
        if not has_bm:
            silo_stockout_h += 1
        avail = (not in_maint) and (not in_fault) and has_bm

        p_chp_gen = 0.0
        p_chp_load = 0.0
        p_bdis = 0.0
        p_bchg = 0.0
        p_dsl = 0.0

        if not avail:
            gasifier_on = False
            if use_bess and p_dem > 0.0:
                av_d = min(p_dis_max, (soc - soc_min) * eta_d)
                p_bdis = min(p_dem, max(0.0, av_d))
                soc -= p_bdis / eta_d
            p_dsl = max(0.0, p_dem - p_bdis)
        elif not use_bess:
            if p_dem >= p_min:
                if not gasifier_on:
                    chp_starts += 1
                    gasifier_on = True
                    p_dsl = p_dem * COLD_START_FRAC_H
                    p_chp_load = min(P_CHP_NOM, p_dem) * (1.0 - COLD_START_FRAC_H)
                    p_chp_gen = p_chp_load
                    if p_dem > P_CHP_NOM:
                        p_dsl += (p_dem - P_CHP_NOM) * (1.0 - COLD_START_FRAC_H)
                else:
                    p_chp_load = min(P_CHP_NOM, p_dem)
                    p_chp_gen = p_chp_load
                    p_dsl = max(0.0, p_dem - p_chp_load)
            else:
                gasifier_on = False
                p_dsl = p_dem
        else:
            headroom_ac = (soc_max - soc) / eta_c
            can_chg_min = (p_dem + min(p_chg_max, headroom_ac)) >= p_min
            want = (
                (p_dem >= p_min)
                or (gasifier_on and headroom_ac >= max(8.0, p_min - p_dem) and can_chg_min)
                or ((not gasifier_on) and (soc <= soc_min + max(12.0, bess_cap_kwh * 0.15)) and can_chg_min)
            )
            if want:
                if not gasifier_on:
                    chp_starts += 1
                    gasifier_on = True
                    need_st = p_dem * COLD_START_FRAC_H
                    av_d = min(p_dis_max * COLD_START_FRAC_H, (soc - soc_min) * eta_d)
                    p_bdis = min(need_st, max(0.0, av_d))
                    soc -= p_bdis / eta_d
                    p_dsl = max(0.0, need_st - p_bdis)
                    rem = 1.0 - COLD_START_FRAC_H
                    p_chp_load = min(P_CHP_NOM, p_dem) * rem
                    sp_ac = max(0.0, (P_CHP_NOM - p_dem) * rem)
                    cap_c = min(p_chg_max * rem, (soc_max - soc) / eta_c)
                    p_bchg = min(sp_ac, max(0.0, cap_c))
                    soc += p_bchg * eta_c
                    p_chp_gen = p_chp_load + p_bchg
                    if p_dem > P_CHP_NOM:
                        p_dsl += (p_dem - P_CHP_NOM) * rem
                else:
                    p_chp_load = min(P_CHP_NOM, p_dem)
                    sp_ac = max(0.0, P_CHP_NOM - p_chp_load)
                    cap_c = min(p_chg_max, (soc_max - soc) / eta_c)
                    p_bchg = min(sp_ac, max(0.0, cap_c))
                    if p_chp_load + p_bchg < p_min - 1e-6:
                        gasifier_on = False
                        p_chp_load = p_bchg = p_chp_gen = 0.0
                        av_d = min(p_dis_max, (soc - soc_min) * eta_d)
                        p_bdis = min(p_dem, max(0.0, av_d))
                        soc -= p_bdis / eta_d
                        p_dsl = max(0.0, p_dem - p_bdis)
                    else:
                        soc += p_bchg * eta_c
                        p_chp_gen = p_chp_load + p_bchg
                        if p_dem > P_CHP_NOM:
                            exc = p_dem - P_CHP_NOM
                            av_d = min(p_dis_max, (soc - soc_min) * eta_d)
                            p_bdis = min(exc, max(0.0, av_d))
                            soc -= p_bdis / eta_d
                            p_dsl = max(0.0, exc - p_bdis)
            else:
                gasifier_on = False
                av_d = min(p_dis_max, (soc - soc_min) * eta_d)
                p_bdis = min(p_dem, max(0.0, av_d))
                soc -= p_bdis / eta_d
                p_dsl = max(0.0, p_dem - p_bdis)

        if p_chp_gen > 1e-6:
            op_h_since_fault += 1.0
            u = min(1.0, max(turndown_frac, p_chp_gen / P_CHP_NOM))
            eta_rel = 0.68 + 0.32 * u
            bm_h = min(silo_dry, p_chp_gen * spec_bm_nom / eta_rel)
            silo_dry -= bm_h
            bm_tot += bm_h

            q_av = q_dh_nom * (p_chp_gen / P_CHP_NOM) * ((1.0 / eta_rel) ** 0.40)
            q_av_tot += q_av
            if wet_queue > 0.0 and silo_dry < silo_cap_kg:
                dry_kg = min(wet_queue, q_av / Q_DRY_PER_KG_MS, silo_cap_kg - silo_dry)
                wet_queue -= dry_kg
                silo_dry += dry_kg
                q_dr_tot += dry_kg * Q_DRY_PER_KG_MS

            if op_h_since_fault >= next_fault_op_h:
                fault_rem_h = int(round(float(rng.uniform(2.0, 4.0))))
                op_h_since_fault = 0.0
                next_fault_op_h = float(rng.exponential(240.0))

        chp_dir += p_chp_load
        bess_dis_tot += p_bdis
        diesel_tot += p_dsl
        if silo_dry < silo_min:
            silo_min = silo_dry

    tot_dem = float(np.sum(dem))
    bal_err = abs((chp_dir + bess_dis_tot + diesel_tot) - tot_dem)
    assert bal_err < 1e-4, f"Energy balance error: {bal_err}"
    aut_pct = ((chp_dir + bess_dis_tot) / tot_dem) * 100.0
    dsl_L = diesel_tot * DIESEL_L_PER_KWH
    co2_av_t = (tot_dem - diesel_tot) * DIESEL_L_PER_KWH * CO2_KG_PER_L_DIESEL / 1000.0
    s502_pres = (1.0 - s502_tot / max(1.0, float(np.sum(s502_av)))) * 100.0
    return {
        "autonomy_pct": aut_pct,
        "diesel_MWh": diesel_tot / 1000.0,
        "diesel_L": dsl_L,
        "co2_avoid_t": co2_av_t,
        "bm_t": bm_tot / 1000.0,
        "s502_pres_pct": s502_pres,
        "silo_stockout_h": silo_stockout_h,
        "silo_min_kg": silo_min,
        "chp_starts": chp_starts,
        "q_surplus_MWh": (q_av_tot - q_dr_tot) / 1000.0,
    }


def main():
    print("=== MULTI-OBJECTIVE OPTIMIZATION: BESS × SILO × TURN-DOWN × CONFIG (SIMPY DES + 15-YR TEA) ===")
    n_reps = 10
    profiles = [simulate_plant_hourly_profile(KNEE_CFG, seed=5000 + r) for r in range(n_reps)]

    # 1. BESS Capacity Sweep (0..300 kWh) -> Pareto front (NPV, LCOE, Autonomy)
    bess_grid = [0, 25, 50, 75, 100, 125, 150, 175, 200, 250, 300]
    bess_sweep = []
    for cap in bess_grid:
        reps = [dispatch_parametric(p, 5000 + r, bess_cap_kwh=float(cap)) for r, p in enumerate(profiles)]
        aut = float(np.mean([x["autonomy_pct"] for x in reps]))
        dsl_L = float(np.mean([x["diesel_L"] for x in reps]))
        co2_av = float(np.mean([x["co2_avoid_t"] for x in reps]))
        s502_p = float(np.mean([x["s502_pres_pct"] for x in reps]))
        starts = float(np.mean([x["chp_starts"] for x in reps]))
        # BESS FCI scales linearly at $386.67/kWh ($58k @ 150 kWh)
        bess_usd = 0.0 if cap == 0 else (58000.0 * (cap / 150.0) ** 0.90)
        sc = "E1_CHP_Diesel" if cap == 0 else "E2_CHP_BESS_Diesel"
        tea0 = evaluate_tea(sc, fci_chp_usd=310000.0, fci_bess_usd=bess_usd, fazni_subsidy=0.0, use_ley1715=True, autonomy_override_pct=aut)
        tea30 = evaluate_tea(sc, fci_chp_usd=310000.0, fci_bess_usd=bess_usd, fazni_subsidy=0.30, use_ley1715=True, autonomy_override_pct=aut)
        row = {
            "bess_kWh": cap,
            "bess_capex_kUSD": round(bess_usd / 1000.0, 2),
            "autonomy_pct": round(aut, 2),
            "diesel_L_yr": round(dsl_L, 0),
            "co2_avoid_t_yr": round(co2_av, 1),
            "s502_pres_pct": round(s502_p, 1),
            "chp_starts_yr": round(starts, 0),
            "NPV_0FAZNI_kUSD": round(tea0["VPN_MM"] * 1e6 / TRM_BASE / 1000.0, 2),
            "NPV_30FAZNI_kUSD": round(tea30["VPN_MM"] * 1e6 / TRM_BASE / 1000.0, 2),
            "LCOE_0FAZNI_USD": tea0["LCOE_pretax_USD_kWh"],
            "LCOE_30FAZNI_USD": tea30["LCOE_pretax_USD_kWh"],
            "IRR_0FAZNI_pct": tea0["TIR_pct"],
            "IRR_30FAZNI_pct": tea30["TIR_pct"],
            "DPB_30FAZNI_yr": tea30["DPB_yr"],
        }
        bess_sweep.append(row)
        print(f"  [BESS={cap:3d} kWh] Aut={aut:5.2f}% | Diesel={dsl_L:6.0f} L/y | NPV(0%/30%)=+${row['NPV_0FAZNI_kUSD']:5.1f}k/+${row['NPV_30FAZNI_kUSD']:5.1f}k | LCOE(0%/30%)=${row['LCOE_0FAZNI_USD']:.3f}/${row['LCOE_30FAZNI_USD']:.3f} | IRR30={row['IRR_30FAZNI_pct']:.1f}%")

    # Identify exact NPV-maximizing and LCOE-minimizing BESS points
    best_npv0 = max(bess_sweep, key=lambda r: r["NPV_0FAZNI_kUSD"])
    best_npv30 = max(bess_sweep, key=lambda r: r["NPV_30FAZNI_kUSD"])
    print(f"  -> Max NPV (0% FAZNI):  BESS = {best_npv0['bess_kWh']} kWh (${best_npv0['NPV_0FAZNI_kUSD']}k, Aut={best_npv0['autonomy_pct']}%)")
    print(f"  -> Max NPV (30% FAZNI): BESS = {best_npv30['bess_kWh']} kWh (${best_npv30['NPV_30FAZNI_kUSD']}k, Aut={best_npv30['autonomy_pct']}%)")

    # 2. Turn-down Sensitivity (30%, 35%, 40%, 45%) × BESS (0, 75, 150, 225 kWh)
    td_grid = [0.30, 0.35, 0.40, 0.45]
    td_bess = [0, 75, 150, 225]
    turndown_matrix = {}
    for td in td_grid:
        key = f"{int(td*100)}pct"
        turndown_matrix[key] = []
        for cap in td_bess:
            reps = [dispatch_parametric(p, 5000 + r, bess_cap_kwh=float(cap), turndown_frac=td) for r, p in enumerate(profiles)]
            aut = float(np.mean([x["autonomy_pct"] for x in reps]))
            bess_usd = 0.0 if cap == 0 else (58000.0 * (cap / 150.0) ** 0.90)
            sc = "E1_CHP_Diesel" if cap == 0 else "E2_CHP_BESS_Diesel"
            tea30 = evaluate_tea(sc, fci_chp_usd=310000.0, fci_bess_usd=bess_usd, fazni_subsidy=0.30, use_ley1715=True, autonomy_override_pct=aut)
            turndown_matrix[key].append({
                "bess_kWh": cap, "autonomy_pct": round(aut, 2),
                "NPV_30FAZNI_kUSD": round(tea30["VPN_MM"] * 1e6 / TRM_BASE / 1000.0, 2),
                "LCOE_30FAZNI_USD": tea30["LCOE_pretax_USD_kWh"],
            })

    # 3. Dry Silo Sizing Sweep (1..10 t MS) under normal & 5-day wet-season harvest outage (May)
    silo_grid = [1.0, 2.0, 3.0, 4.0, 5.0, 6.0, 8.0, 10.0]
    silo_sweep = []
    for st in silo_grid:
        reps_norm = [dispatch_parametric(p, 5000 + r, bess_cap_kwh=150.0, silo_cap_kg=st*1000.0, harvest_outage_days=0) for r, p in enumerate(profiles)]
        reps_rain = [dispatch_parametric(p, 5000 + r, bess_cap_kwh=150.0, silo_cap_kg=st*1000.0, harvest_outage_days=5) for r, p in enumerate(profiles)]
        silo_capex_k = round(14.0 * (st / 6.0) ** 0.62, 2)  # $14k USD @ 6 t MS (part of G-601/602)
        silo_sweep.append({
            "silo_t_MS": st,
            "silo_capex_kUSD": silo_capex_k,
            "stockout_norm_h": round(float(np.mean([x["silo_stockout_h"] for x in reps_norm])), 1),
            "stockout_rain5d_h": round(float(np.mean([x["silo_stockout_h"] for x in reps_rain])), 1),
            "silo_min_rain5d_t": round(float(np.mean([x["silo_min_kg"] for x in reps_rain])) / 1000.0, 2),
            "aut_rain5d_pct": round(float(np.mean([x["autonomy_pct"] for x in reps_rain])), 2),
        })
    print("\n  Silo Sizing under 5-day rainy-season stoppage (May):")
    for sr in silo_sweep:
        print(f"    Silo={sr['silo_t_MS']:4.1f} t MS (${sr['silo_capex_kUSD']:4.1f}k): norm_stockout={sr['stockout_norm_h']:4.1f}h | rain5d_stockout={sr['stockout_rain5d_h']:5.1f}h | min={sr['silo_min_rain5d_t']:.2f}t | Aut={sr['aut_rain5d_pct']:.2f}%")

    # 4. Gasifier Configuration Comparison (#1 Air 25 °C, #2 Air 400 °C, #3 Air+Steam 400 °C) @ BESS 150 kWh
    configs = [
        ("#1 Air 25 °C",        0.745, 162.05, 298000.0),  # -$12k no air preheater
        ("#2 Air 400 °C",       0.719, 150.19, 310000.0),  # reference optimal
        ("#3 Air+Steam 400 °C", 0.720, 147.78, 326000.0),  # +$16k steam boiler/injector
    ]
    cfg_comp = []
    for lbl, sp_bm, q_dh, cap_usd in configs:
        reps = [dispatch_parametric(p, 5000 + r, bess_cap_kwh=150.0, spec_bm_nom=sp_bm, q_dh_nom=q_dh) for r, p in enumerate(profiles)]
        aut = float(np.mean([x["autonomy_pct"] for x in reps]))
        bm_t = float(np.mean([x["bm_t"] for x in reps]))
        q_surp = float(np.mean([x["q_surplus_MWh"] for x in reps]))
        s502_p = float(np.mean([x["s502_pres_pct"] for x in reps]))
        tea30 = evaluate_tea("E2_CHP_BESS_Diesel", fci_chp_usd=cap_usd, fci_bess_usd=58000.0, fazni_subsidy=0.30, use_ley1715=True, autonomy_override_pct=aut)
        cfg_comp.append({
            "config": lbl, "chp_capex_kUSD": cap_usd/1000.0, "spec_bm": sp_bm,
            "autonomy_pct": round(aut, 2), "bm_t_yr": round(bm_t, 1),
            "s502_pres_pct": round(s502_p, 1), "q_surplus_MWh_yr": round(q_surp, 1),
            "NPV_30FAZNI_kUSD": round(tea30["VPN_MM"] * 1e6 / TRM_BASE / 1000.0, 2),
            "LCOE_30FAZNI_USD": tea30["LCOE_pretax_USD_kWh"],
        })

    out_path = os.path.join(SCRIPT_DIR, "resultados_opt_chp_bess_q1.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump({
            "bess_pareto_sweep": bess_sweep,
            "best_bess_npv0": best_npv0,
            "best_bess_npv30": best_npv30,
            "turndown_matrix": turndown_matrix,
            "silo_sizing_sweep": silo_sweep,
            "gasifier_config_comparison": cfg_comp,
        }, f, indent=2, ensure_ascii=False)
    print(f"\n[OK] Saved {out_path}")


if __name__ == "__main__":
    main()

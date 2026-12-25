#!/usr/bin/env python3
"""
Second-Law Exergy Analysis (Szargut), Conservative Reviewer #2 Stress Test,
Multi-Feedstock Cross-Validation (5 Pineapple Biomass Studies 2018-2025),
and Fuel-N/S Cleanup & Drying Robustness Audit.

Generates: resultados_exergia_sensibilidad_pina.json
"""

import json
import math
import os
import sys

ART = "/home/antigravity/.gemini/jetski/brain/v1/default/jetski_remote_agents_3p_devbox/27297f18-a9e6-47a2-88ac-52542f73af8c"
if ART not in sys.path:
    sys.path.insert(0, ART)

import modelos_gasificacion_pina as mg

# Standard molar chemical exergies (Szargut et al., 1988, kJ/kmol at T0=298.15 K, p0=1 atm)
EX_CH = {
    "CO": 275100.0,
    "CO2": 19870.0,
    "H2": 236100.0,
    "H2O": 9500.0,
    "CH4": 831650.0,
    "N2": 720.0,
}
R_GAS = 8.31446
T0 = 298.15


def beta_szargut(bm: mg.Biomass) -> float:
    """Szargut chemical exergy-to-LHV correlation for solid biomass (O/C <= 2)."""
    oc = bm.O / bm.C
    hc = bm.H / bm.C
    nc = bm.N / bm.C
    return (1.044 + 0.0160 * hc - 0.3493 * oc * (1.0 + 0.0531 * hc) + 0.0493 * nc) / (
        1.0 - 0.4124 * oc
    )


def compute_exergy_and_metrics(bm: mg.Biomass, res: dict, T_th_deliv_C: float = 120.0) -> dict:
    """Computes 1st-Law (CGE, HGE_reactor, HGE_net_ext, CCE) & 2nd-Law Szargut Exergy metrics."""
    beta = beta_szargut(bm)
    Q_bio = res["Q_biomass_kW"]
    Ex_bm = beta * Q_bio

    kmolC_s = (res["m_bm_db_kg_h"] / 3600.0) / bm.M_db_per_kmolC
    moles = res["syngas"]["moles_per_kmolC"]
    n_dry = sum(moles[k] for k in moles if k != "H2O")

    # Dry syngas chemical exergy (kW)
    ex_ch_mol = 0.0
    for sp in ("CO", "CO2", "H2", "CH4", "N2"):
        xk = moles[sp] / n_dry
        if xk > 0.0:
            ex_ch_mol += xk * (EX_CH[sp] + R_GAS * T0 * math.log(xk))
    Ex_syn_ch = kmolC_s * n_dry * ex_ch_mol

    # Physical exergy of hot syngas at reactor exit (500 C = 773.15 K)
    T_ex = 773.15
    ex_ph_mol = sum(
        moles[sp] * (mg.delta_h_sens(sp, T_ex) - T0 * (mg.s_abs(sp, T_ex) - mg.s_abs(sp, T0)))
        for sp in moles
    )
    Ex_syn_ph = kmolC_s * ex_ph_mol

    # Sensible heat of hot syngas (500 C -> 25 C) for HGE (reactor exit vs. external net boundary)
    Q_syn_sens_tot = kmolC_s * sum(moles[sp] * mg.delta_h_sens(sp, T_ex, T0) for sp in moles)
    Q_syn_chem = res["W_e_kW"] / (res["eta_e_pct"] / res["eta_cge_pct"])
    Q_air_ph = res["Q_air_ph_kW"]

    # Reactor-outlet HGE vs. External control-volume HGE_net (deducting recycled Q_air_ph)
    HGE_reactor_pct = (Q_syn_chem + Q_syn_sens_tot) / Q_bio * 100.0
    HGE_net_ext_pct = (Q_syn_chem + max(0.0, Q_syn_sens_tot - Q_air_ph)) / Q_bio * 100.0

    # Carbon Conversion Efficiency (Silva 2022 Eq. 1.31)
    Y_gas = res["syngas"]["Y_gas_Nm3_kg_db"]
    y_dry = res["syngas"]["y_dry_pct"]
    CCE_pct = 12.0 * Y_gas * ((y_dry["CO"] + y_dry["CO2"] + y_dry["CH4"]) / 100.0) / (22.4 * (bm.C / 100.0)) * 100.0

    # Useful CHP thermal exergy at mean delivery temperature T_th_deliv_C
    T_th_K = T_th_deliv_C + 273.15
    Ex_th = res["Q_DH_net_kW"] * (1.0 - T0 / T_th_K)
    Ex_el = res["W_e_kW"]

    # Exergy efficiencies & component exergy destruction
    eta_ex_gasif_cold = Ex_syn_ch / Ex_bm * 100.0
    eta_ex_gasif_hot = (Ex_syn_ch + Ex_syn_ph) / Ex_bm * 100.0
    eta_ex_chp = (Ex_el + Ex_th) / Ex_bm * 100.0

    I_gasif = max(0.0, Ex_bm - (Ex_syn_ch + Ex_syn_ph))
    I_cleanup_hx = max(0.0, Ex_syn_ph - (res["Q_HB1_kW"] * (1.0 - T0 / T_th_K)))
    I_ice_chp = max(0.0, Ex_syn_ch - (Ex_el + (res["Q_ICE_kW"] + res["Q_HB2_kW"]) * (1.0 - T0 / T_th_K)))

    # Estimated raw H2S (ppmv) & NH3 (ppmv) from fuel S and N (conservative 80% S->H2S, 60% N->NH3)
    m_S_mol_h = (res["m_bm_db_kg_h"] * (bm.S / 100.0)) / 0.03206  # mol/h
    m_N_mol_h = (res["m_bm_db_kg_h"] * (bm.N / 100.0)) / 0.014007  # mol/h
    n_gas_mol_h = (res["V_gas_dry_Nm3_h"] / 22.414) * 1000.0  # mol/h
    h2s_ppmv_raw = (0.80 * m_S_mol_h / n_gas_mol_h) * 1e6
    nh3_ppmv_raw = (0.60 * m_N_mol_h / n_gas_mol_h) * 1e6

    return {
        "ER": res["syngas"]["ER"],
        "LHV_dry_MJ_Nm3": res["syngas"]["LHV_dry_MJ_Nm3"],
        "N2_dry_pct": y_dry["N2"],
        "CGE_pct": round(res["eta_cge_pct"], 2),
        "HGE_reactor_pct": round(HGE_reactor_pct, 2),
        "HGE_net_ext_pct": round(HGE_net_ext_pct, 2),
        "CCE_pct": round(CCE_pct, 2),
        "eta_e_pct": round(res["eta_e_pct"], 2),
        "eta_chp_pct": round(res["eta_chp_pct"], 2),
        "m_bm_wb_kg_h": res["m_bm_wb_kg_h"],
        "margin_425_x": round(425.0 / res["m_bm_wb_kg_h"], 2),
        "Q_biomass_kW": Q_bio,
        "Q_DH_net_kW": res["Q_DH_net_kW"],
        "drying_65_to_12_surplus_kW": res["drying_from_65pct_35TS"]["Q_surplus_process_kW"],
        "beta_szargut": round(beta, 4),
        "Ex_bm_kW": round(Ex_bm, 2),
        "Ex_syn_ch_kW": round(Ex_syn_ch, 2),
        "Ex_syn_ph_kW": round(Ex_syn_ph, 2),
        "Ex_th_kW": round(Ex_th, 2),
        "eta_ex_gasif_cold_pct": round(eta_ex_gasif_cold, 2),
        "eta_ex_gasif_hot_pct": round(eta_ex_gasif_hot, 2),
        "eta_ex_chp_pct": round(eta_ex_chp, 2),
        "I_gasif_kW": round(I_gasif, 2),
        "I_gasif_pct_Ex_bm": round(I_gasif / Ex_bm * 100.0, 1),
        "I_cleanup_hx_kW": round(I_cleanup_hx, 2),
        "I_ice_chp_kW": round(I_ice_chp, 2),
        "I_ice_chp_pct_Ex_bm": round(I_ice_chp / Ex_bm * 100.0, 1),
        "raw_H2S_ppmv_est": round(h2s_ppmv_raw, 0),
        "raw_NH3_ppmv_est": round(nh3_ppmv_raw, 0),
    }


def main():
    bm_pqi = mg.BIOMASS_DB["Pina_Hoja_Exp_PQI54"]
    bm_md2 = mg.Biomass(
        key="MD2_Leaf_Mansor2018",
        name="MD2 Pineapple Leaf (Mansor et al., 2018 — O closed by diff.)",
        source="Mansor et al. (2018, CET 63:127–132), HHV=18.75 MJ/kg, Ash=7.35%",
        C=43.43, H=6.69, O=40.75, N=1.74, S=0.04, Ash=7.35,
        VM=51.74, FC=34.16, moisture_wb=12.0,
        hhv_db=18.75, lhv_db=mg.lhv_from_hhv(18.75, 6.69), k_ash_pct=38.0,
    )
    bm_mont_raw = mg.Biomass(
        key="Stubble_CR_Montenegro2021",
        name="Costa Rica Pineapple Stubble (Montenegro et al., 2021 — 11.36% ash)",
        source="Montenegro et al. (2021, JART 19:521–539), C=37.71, H=4.97, O=44.58, N=1.13, S=0.25, Ash=11.36",
        C=37.71, H=4.97, O=44.58, N=1.13, S=0.25, Ash=11.36,
        VM=60.0, FC=28.64, moisture_wb=12.0,
        hhv_db=mg.channiwala_hhv(37.71, 4.97, 44.58, 1.13, 0.25, 11.36),
        lhv_db=mg.lhv_from_hhv(mg.channiwala_hhv(37.71, 4.97, 44.58, 1.13, 0.25, 11.36), 4.97),
        k_ash_pct=38.0,
    )
    bm_kam_cp = mg.Biomass(
        key="CrownPeel_Kamusoko2025",
        name="Pineapple Crown+Peel (Kamusoko & Mukumba, 2025 Table 3 [36] + 4.5% ash)",
        source="Kamusoko & Mukumba (2025, Biomass 5:17), DAF scaled to 4.50% ash",
        C=44.95 * 0.955, H=5.50 * 0.955, O=47.65 * 0.955, N=1.68 * 0.955, S=0.22 * 0.955, Ash=4.50,
        VM=64.35, FC=31.14, moisture_wb=12.0,
        hhv_db=mg.channiwala_hhv(44.95 * 0.955, 5.50 * 0.955, 47.65 * 0.955, 1.68 * 0.955, 0.22 * 0.955, 4.50),
        lhv_db=mg.lhv_from_hhv(mg.channiwala_hhv(44.95 * 0.955, 5.50 * 0.955, 47.65 * 0.955, 1.68 * 0.955, 0.22 * 0.955, 4.50), 5.50 * 0.955),
        k_ash_pct=38.0,
    )
    # Realistic updated N/S sensitivity on PQI-54 (N=1.40%, S=0.20%, adjusting O slightly)
    bm_pqi_ns = mg.Biomass(
        key="PQI54_Realistic_NS",
        name="PQI-54 with Literature-Anchored N=1.40%, S=0.20%",
        source="PQI-54 TGA (4.50% ash) + median N/S from Mansor 2018, Montenegro 2021 & Kamusoko 2025",
        C=44.87, H=5.77, O=43.26, N=1.40, S=0.20, Ash=4.50,
        VM=64.35, FC=31.14, moisture_wb=12.0,
        hhv_db=mg.channiwala_hhv(44.87, 5.77, 43.26, 1.40, 0.20, 4.50),
        lhv_db=mg.lhv_from_hhv(mg.channiwala_hhv(44.87, 5.77, 43.26, 1.40, 0.20, 4.50), 5.77),
        k_ash_pct=38.0,
    )

    # Run Base (Trninic M3) vs Conservative Reviewer #2 Stress Test (850C, 7% loss, 29% ICE, 2% CH4)
    cons_kw = dict(T_gasif_C=850.0, heat_loss_gasif_frac=0.07, eta_el_ice=0.29, ch4_dry_pct=2.0)

    out = {
        "metadata": {
            "exergy_method": "Szargut et al. (1988) standard chemical exergy + ideal-gas physical exergy (T0=298.15 K)",
            "conservative_stress_params": cons_kw,
            "literature_anchors": {
                "Mansor2018_MD2_Leaf": {"HHV_db_MJ_kg": 18.75, "Ash_pct": 7.35, "FC_pct": 34.16, "N_pct": 1.74, "S_pct": 0.04},
                "HernandezChaverri2022_CR_Stubble": {
                    "HHV_as_rec_MJ_kg": 15.1, "moisture_pct": 12.9, "HHV_db_MJ_kg": 17.34,
                    "Ash_mean_pct": 12.7, "HHV_adj_4p5_ash_MJ_kg": 18.98,
                    "drying_energy_to_15_20_MJ_kg": 0.734, "xc_critical": 0.27
                },
                "Montenegro2021_CR_Stubble": {"C": 37.71, "H": 4.97, "O": 44.58, "N": 1.13, "S": 0.25, "Ash": 11.36, "XRF_SiO2_pct": "7.8-11.2"},
                "AmoresMonge2022_Crown": {"Cellulose_pct": 45.53, "Hemicellulose_pct": 21.88, "Lignin_pct": 13.88},
                "Kamusoko2025_Review": {"N_range_pct": "0.80-1.78", "S_range_pct": "0.22-0.36"}
            }
        },
        "scenarios": {
            "PQI54_Base_M3": compute_exergy_and_metrics(bm_pqi, mg.run_model_M3_trninic_chp(bm_pqi, 115.0, 2)),
            "PQI54_Conservative_R2": compute_exergy_and_metrics(bm_pqi, mg.run_model_M3_trninic_chp(bm_pqi, 115.0, 2, **cons_kw)),
            "PQI54_RealisticNS_Conservative": compute_exergy_and_metrics(bm_pqi_ns, mg.run_model_M3_trninic_chp(bm_pqi_ns, 115.0, 2, **cons_kw)),
            "MD2_Leaf_Mansor2018_Conservative": compute_exergy_and_metrics(bm_md2, mg.run_model_M3_trninic_chp(bm_md2, 115.0, 2, **cons_kw)),
            "CrownPeel_Kamusoko2025_Conservative": compute_exergy_and_metrics(bm_kam_cp, mg.run_model_M3_trninic_chp(bm_kam_cp, 115.0, 2, **cons_kw)),
            "Stubble_Montenegro2021_11p4Ash_Conservative": compute_exergy_and_metrics(bm_mont_raw, mg.run_model_M3_trninic_chp(bm_mont_raw, 115.0, 2, **cons_kw)),
        }
    }

    # Add worst-case ash remediation check (Montenegro 11.36% ash dried from 60% pressed -> 18% wb)
    bm_m18 = mg.Biomass(
        key="Stubble_Mont18", name="Montenegro @ 18% wb", source="Montenegro2021",
        C=37.71, H=4.97, O=44.58, N=1.13, S=0.25, Ash=11.36, VM=60.0, FC=28.64,
        moisture_wb=18.0, hhv_db=bm_mont_raw.hhv_db, lhv_db=bm_mont_raw.lhv_db, k_ash_pct=38.0
    )
    r_m18 = mg.run_model_M3_trninic_chp(bm_m18, 115.0, 2, **cons_kw)
    ev18 = ((0.60 / 0.40) - (0.18 / 0.82)) * r_m18["m_bm_db_kg_h"]
    qreq18 = ev18 * 2450.0 / 3600.0 / 0.75
    out["worst_case_high_ash_remediation"] = {
        "Ash_pct": 11.36,
        "pressed_moisture_wb_pct": 60.0,
        "target_dryer_moisture_wb_pct": 18.0,
        "m_bm_wb_kg_h": r_m18["m_bm_wb_kg_h"],
        "margin_425_x": round(425.0 / r_m18["m_bm_wb_kg_h"], 2),
        "Q_DH_net_kW": r_m18["Q_DH_net_kW"],
        "Q_dry_req_kW": round(qreq18, 1),
        "surplus_kW": round(r_m18["Q_DH_net_kW"] - qreq18, 1),
    }

    out_path = os.path.join(ART, "resultados_exergia_sensibilidad_pina.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(out, f, indent=2, ensure_ascii=False)
    print(f"Saved: {out_path}")
    for k, v in out["scenarios"].items():
        print(
            f"  {k:<43} | ER={v['ER']:.3f} LHV={v['LHV_dry_MJ_Nm3']:.2f} CGE={v['CGE_pct']:.1f}% "
            f"HGE_net={v['HGE_net_ext_pct']:.1f}% eta_ex_g={v['eta_ex_gasif_cold_pct']:.1f}% "
            f"eta_ex_chp={v['eta_ex_chp_pct']:.1f}% feed={v['m_bm_wb_kg_h']:5.1f} dry={v['drying_65_to_12_surplus_kW']:+5.1f}kW "
            f"H2S={v['raw_H2S_ppmv_est']:.0f}ppm NH3={v['raw_NH3_ppmv_est']:.0f}ppm"
        )


if __name__ == "__main__":
    main()

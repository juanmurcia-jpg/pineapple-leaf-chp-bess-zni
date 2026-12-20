#!/usr/bin/env python3
"""
generar_fig7_paper_q1_en.py
===========================
Generates Fig. 7 (English, 300 dpi, Elsevier Energy Conversion and Management style)
for Section 4.6 of Manuscript_Q1_Pineapple_CHP_ZNI:
  paper_fig7_ats_bess_ablation_en.png
4 panels:
  (a) Architecture ablation A0–A4 (Fuel-only vs. VOLL/batch-risk NPV, LCOE & autonomy)
  (b) Incremental cumulative discounted cash flows (WACC 15%, DPB & Yr-10 replacement)
  (c) Chemistry & tropical thermal-management comparison (LFP+HVAC vs. No-HVAC vs. OPzS)
  (d) 5,000-run Monte Carlo incremental NPV distributions & break-even thresholds (0% FAZNI)
"""

from __future__ import annotations
import json
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(SCRIPT_DIR, "resultados_tea_ats_bess_lifepo4.json")
OUT_PNG = os.path.join(SCRIPT_DIR, "paper_fig7_ats_bess_ablation_en.png")

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.0,
    "axes.titlesize": 10.0,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.0,
    "axes.labelweight": "bold",
    "axes.edgecolor": "#334155",
    "axes.linewidth": 0.9,
    "xtick.labelsize": 8.1,
    "ytick.labelsize": 8.1,
    "legend.fontsize": 7.4,
    "grid.color": "#CBD5E1",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "#FAFBFD",
})


def main():
    with open(DATA_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    s0f = data["scenarios"]["0FAZNI_FuelOnly"]
    s0v = data["scenarios"]["0FAZNI_WithVOLL"]
    s30f = data["scenarios"]["30FAZNI_FuelOnly"]
    ops = data["operational_metrics"]
    be = data["breakeven"]
    mc = data["monte_carlo_5000"]

    fig, axes = plt.subplots(2, 2, figsize=(14.4, 9.6), dpi=300)
    fig.suptitle(
        "Techno-Economic Ablation of ATS/SCADA (G-609) and Containerized LiFePO4 BESS (G-610)\n"
        "Off-Grid 115 kWe Pineapple-Leaf Gasification–ICE CHP Microgrid (Chocó ZNI | WACC 15% | Law 1715/2099)",
        fontsize=12.0, fontweight="bold", color="#0F172A", y=0.985
    )

    # ------------------------------------------------------------------
    # (a) Architecture Ablation A0–A4 (0% FAZNI)
    # ------------------------------------------------------------------
    ax = axes[0, 0]
    keys = ["A0", "A1", "A2", "A3", "A4"]
    labels = [
        "A0\nManual\n(No ATS/BESS)",
        "A1\nATS Only\n(0 kWh)",
        "A2 (Opt.)\nATS+LFP\n150 kWh+HVAC",
        "A3\nATS+OPzS\n250 kWh",
        "A4\nATS+LFP\nNo HVAC",
    ]
    x = np.arange(len(keys))
    w = 0.36
    npv_f = [s0f[k]["NPV_kUSD"] for k in keys]
    npv_v = [s0v[k]["NPV_kUSD"] for k in keys]
    lcoe_f = [s0f[k]["LCOE_USD_kWh"] for k in keys]
    auts = [s0f[k]["autonomy_pct"] for k in keys]

    b1 = ax.bar(x - w/2, npv_f, w, label="Fuel-Only NPV (VOLL = 0)", color="#2563EB", edgecolor="#1E3A8A", lw=0.8)
    b2 = ax.bar(x + w/2, npv_v, w, label="Continuity NPV (VOLL + Batch Risk)", color="#059669", edgecolor="#064E3B", lw=0.8)
    b1[2].set_facecolor("#1D4ED8")
    b2[2].set_facecolor("#10B981")

    for i in range(len(keys)):
        ax.text(x[i] - w/2, npv_f[i] + 3.5, f"{npv_f[i]:.1f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#1E3A8A")
        ax.text(x[i] + w/2, npv_v[i] + 3.5, f"{npv_v[i]:.1f}", ha="center", va="bottom", fontsize=7.6, fontweight="bold", color="#065F46")
        ax.text(
            x[i], 14,
            f"LCOE {lcoe_f[i]:.3f}\nAut {auts[i]:.1f}%",
            ha="center", va="bottom", fontsize=7.0, fontweight="bold", color="white",
            bbox=dict(boxstyle="round,pad=0.22", facecolor="#0F172A", alpha=0.74, edgecolor="none")
        )

    ax.set_xticks(x)
    ax.set_xticklabels(labels, fontsize=7.8)
    ax.set_ylabel("15-Year After-Tax NPV, 0% FAZNI (kUSD)")
    ax.set_ylim(0, 255)
    ax.set_title("(a) Controlled Architecture Ablation A0–A4 (0% FAZNI)")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.93)
    ax.grid(True, axis="y")

    # ------------------------------------------------------------------
    # (b) Incremental Cumulative Discounted Cash Flows
    # ------------------------------------------------------------------
    ax = axes[0, 1]
    yrs = np.arange(0, 16)
    c_bothv = s0v["inc_ATS_BESS"]["d_cum_disc_kUSD"]
    c_bess30 = s30f["inc_BESS_only"]["d_cum_disc_kUSD"]
    c_bess0 = s0f["inc_BESS_only"]["d_cum_disc_kUSD"]
    c_both0 = s0f["inc_ATS_BESS"]["d_cum_disc_kUSD"]

    ax.axhline(0, color="#334155", lw=1.1)
    ax.plot(yrs, c_bothv, "-o", color="#059669", lw=2.2, ms=4.4,
            label=f"ATS+BESS (A2–A0, With VOLL, 0% F.) | DPB={s0v['inc_ATS_BESS']['DPB_yr']:.2f} yr")
    ax.plot(yrs, c_bess30, "-s", color="#7C3AED", lw=2.1, ms=4.2,
            label=f"BESS Only (A2–A1, VOLL=0, 30% FAZNI) | DPB={s30f['inc_BESS_only']['DPB_yr']:.2f} yr")
    ax.plot(yrs, c_bess0, "-^", color="#2563EB", lw=2.2, ms=4.4,
            label=f"BESS Only (A2–A1, VOLL=0, 0% FAZNI) | DPB={s0f['inc_BESS_only']['DPB_yr']:.2f} yr")
    ax.plot(yrs, c_both0, "--d", color="#D97706", lw=1.8, ms=4.0,
            label=f"ATS+BESS (A2–A0, VOLL=0, 0% FAZNI) | DPB={s0f['inc_ATS_BESS']['DPB_yr']:.2f} yr")

    ax.annotate(
        "Yr-10 LFP cell\nreplacement (-22 kUSD)",
        xy=(10, c_bess0[10]), xytext=(10.2, 16),
        arrowprops=dict(arrowstyle="->", color="#DC2626", lw=1.2),
        fontsize=7.6, fontweight="bold", color="#991B1B",
        bbox=dict(boxstyle="round,pad=0.24", facecolor="#FEF2F2", edgecolor="#FCA5A5")
    )

    ax.text(15.15, c_bothv[-1], f"+{c_bothv[-1]:.1f}k", va="center", fontsize=7.9, fontweight="bold", color="#059669")
    ax.text(15.15, c_bess30[-1], f"+{c_bess30[-1]:.1f}k", va="center", fontsize=7.9, fontweight="bold", color="#7C3AED")
    ax.text(15.15, c_bess0[-1], f"+{c_bess0[-1]:.1f}k", va="center", fontsize=7.9, fontweight="bold", color="#2563EB")
    ax.text(15.15, c_both0[-1], f"+{c_both0[-1]:.1f}k", va="center", fontsize=7.9, fontweight="bold", color="#B45309")

    ax.set_xlim(-0.3, 16.5)
    ax.set_ylim(-95, 138)
    ax.set_xlabel("Operating Year")
    ax.set_ylabel("Incremental Cumulative Discounted FCF (kUSD)")
    ax.set_title("(b) Incremental Discounted Payback Trajectories (WACC = 15%)")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.94, fontsize=7.2)
    ax.grid(True)

    # ------------------------------------------------------------------
    # (c) Chemistry & Tropical Thermal Management (A2 vs A3 vs A4)
    # ------------------------------------------------------------------
    ax = axes[1, 0]
    cats = [
        "LiFePO4 150 kWh\n+ HVAC 22 °C (A2)",
        "LiFePO4 150 kWh\nNo HVAC 34 °C (A4)",
        "Lead-Acid OPzS\n250 kWh (A3)"
    ]
    y_pos = np.arange(len(cats))
    dnpv_vs_a1 = [
        s0f["A2"]["NPV_kUSD"] - s0f["A1"]["NPV_kUSD"],
        s0f["A4"]["NPV_kUSD"] - s0f["A1"]["NPV_kUSD"],
        s0f["A3"]["NPV_kUSD"] - s0f["A1"]["NPV_kUSD"],
    ]
    lives = [ops["life_lfp_hvac_yr"], ops["life_lfp_nohvac_yr"], ops["life_pb_yr"]]
    capexs = [58.0, 50.0, 42.0]
    reps = ["1x (Yr 10)", "2x (Yrs 5 & 10)", "2x (Yrs 5 & 10)"]
    colors_c = ["#059669", "#F59E0B", "#DC2626"]

    bars = ax.barh(y_pos, dnpv_vs_a1, height=0.50, color=colors_c, edgecolor="#1E293B", lw=0.8)
    for idx, bar in enumerate(bars):
        val = dnpv_vs_a1[idx]
        ax.text(
            val + 1.6, bar.get_y() + bar.get_height()/2,
            f"ΔNPV: +{val:.1f} kUSD\nCAPEX: {capexs[idx]:.0f}k | Repl.: {reps[idx]}\nCycle life: {lives[idx]:.1f} yr",
            va="center", ha="left", fontsize=7.8, fontweight="bold", color="#0F172A"
        )

    inc_pb = s0f["inc_LFP_vs_Pb"]
    inc_hv = s0f["inc_HVAC_vs_NoHVAC"]
    ax.text(
        0.50, 0.03,
        f"Incremental Dominance of A2 (0% FAZNI):\n"
        f"vs. OPzS (A3): +{inc_pb['d_NPV_kUSD']:.1f} kUSD (IRR {inc_pb['IRR_incremental_pct']:.1f}%, B/C {inc_pb['BC_incremental']:.2f})  |  "
        f"vs. No-HVAC (A4): +{inc_hv['d_NPV_kUSD']:.1f} kUSD (IRR {inc_hv['IRR_incremental_pct']:.1f}%, B/C {inc_hv['BC_incremental']:.2f})",
        transform=ax.transAxes, ha="center", va="bottom", fontsize=6.7,
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#ECFDF5", edgecolor="#10B981", lw=1.0),
        color="#064E3B", fontweight="bold"
    )

    ax.set_yticks(y_pos)
    ax.set_yticklabels(cats, fontsize=8.2, fontweight="bold")
    ax.set_ylim(3.08, -0.55)
    ax.set_xlim(0, 152)
    ax.set_xlabel("Incremental NPV vs. A1 (No BESS), ΔNPV (kUSD)")
    ax.set_title("(c) Battery Chemistry & Tropical Arrhenius Thermal Management")
    ax.grid(True, axis="x")

    # ------------------------------------------------------------------
    # (d) Monte Carlo (N = 5,000) & Break-Even Thresholds (0% FAZNI)
    # ------------------------------------------------------------------
    ax = axes[1, 1]
    s_bess = np.array(mc["samples_bess_fuel"])
    s_both = np.array(mc["samples_both_voll"])
    st_bess = mc["dNPV_BESS_FuelOnly_0FAZNI"]
    st_both = mc["dNPV_ATS_BESS_WithVOLL_0FAZNI"]

    bins = np.linspace(15, 190, 34)
    ax.hist(s_bess, bins=bins, density=True, alpha=0.58, color="#2563EB", edgecolor="#1E3A8A", lw=0.5,
            label=f"BESS Only (VOLL=0) | P50=+{st_bess['p50']:.1f}k | P(>0)={st_bess['prob_gt_0_pct']:.1f}%")
    ax.hist(s_both, bins=bins, density=True, alpha=0.50, color="#059669", edgecolor="#064E3B", lw=0.5,
            label=f"ATS+BESS (With VOLL) | P50=+{st_both['p50']:.1f}k | P(>0)={st_both['prob_gt_0_pct']:.1f}%")

    ax.axvline(st_bess["p50"], color="#1D4ED8", ls="--", lw=1.8)
    ax.axvline(st_both["p50"], color="#047857", ls="--", lw=1.8)

    ax.text(
        0.97, 0.74,
        f"90% Confidence Interval (P05–P95):\n"
        f"• BESS Only: [+{st_bess['p05']:.1f}, +{st_bess['p95']:.1f}] kUSD\n"
        f"• ATS+BESS: [+{st_both['p05']:.1f}, +{st_both['p95']:.1f}] kUSD\n"
        f"Analytical Break-Even (0% FAZNI):\n"
        f"• BESS diesel floor: {be['diesel_tariff_for_BESS_0FAZNI_USD_kWh']:.3f} USD/kWh ({be['diesel_tariff_for_BESS_0FAZNI_COP_kWh']:.0f} COP)\n"
        f"• ATS event floor: {be['ats_only_event_cost_breakeven_USD']:.1f} USD/event (8 ev./yr)",
        transform=ax.transAxes, ha="right", va="top", fontsize=7.0, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#F8FAFC", edgecolor="#94A3B8"),
        color="#0F172A"
    )

    ax.set_xlim(15, 195)
    ax.set_ylim(0, 0.0255)
    ax.set_xlabel("15-Year Incremental NPV, 0% FAZNI (kUSD)")
    ax.set_ylabel("Probability Density")
    ax.set_title("(d) Stochastic Incremental Viability (Monte Carlo N = 5,000)")
    ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.94, fontsize=7.1)
    ax.grid(True)

    plt.tight_layout(rect=[0, 0, 1, 0.935])
    fig.savefig(OUT_PNG, dpi=300)
    plt.close(fig)
    print(f"[OK] Saved {OUT_PNG}")


if __name__ == "__main__":
    main()

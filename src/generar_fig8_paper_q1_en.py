#!/usr/bin/env python3
"""
generar_fig8_paper_q1_en.py
===========================
Generates Fig. 8 (English, 300 dpi, Elsevier Energy Conversion and Management style)
integrating the 4 replicated Q1 analytical frameworks on Pineapple Leaf PQI-54:
  (a) AHP–Entropy–TOPSIS + 50,000-run Monte Carlo gasifier selection (Cardona-Giraldo et al. 2025)
  (b) Syngas end-use classification & SHAP feedstock screening map (Velandia et al. 2026)
  (c) Counterfactual carbon footprint: ZNI Diesel vs. Colombian SIN Hydro Grid (Garcia-Freites et al. 2020)
  (d) Multi-category ReCiPe 2016 environmental trade-offs & LiFePO4 mineral burden-shifting (SDGs 3, 7, 13)
"""

from __future__ import annotations
import json
import os
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import Patch

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_PATH = os.path.join(SCRIPT_DIR, "resultados_replicacion_4papers_q1.json")
OUT_PNG = os.path.join(SCRIPT_DIR, "paper_fig8_mcdm_ml_lca_en.png")

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.0,
    "axes.titlesize": 9.8,
    "axes.titleweight": "bold",
    "axes.labelsize": 8.8,
    "axes.labelweight": "bold",
    "axes.edgecolor": "#334155",
    "axes.linewidth": 0.9,
    "xtick.labelsize": 8.0,
    "ytick.labelsize": 8.0,
    "legend.fontsize": 7.3,
    "grid.color": "#CBD5E1",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "#FAFBFD",
})


def main():
    with open(DATA_PATH, "r", encoding="utf-8") as f:
        data = json.load(f)

    m1 = data["module1_ahp_topsis_gasifiers"]
    m2 = data["module2_velandia_end_use"]
    m3 = data["module3_lca_counterfactuals"]

    fig, axes = plt.subplots(2, 2, figsize=(14.6, 9.7), dpi=300)
    fig.suptitle(
        "Multicriteria Reactor Selection, Syngas End-Use Screening, and Counterfactual LCA Trade-Offs\n"
        "Off-Grid 115 kWe Pineapple-Leaf CHP + 150 kWh LiFePO4 BESS (Benchmarked Against Colombian Bioenergy Literature)",
        fontsize=11.8, fontweight="bold", color="#0F172A", y=0.985
    )

    # ------------------------------------------------------------------
    # (a) AHP–Entropy–TOPSIS + 50,000 MC Gasifier Selection
    # ------------------------------------------------------------------
    ax = axes[0, 0]
    rk = m1["ranking"]
    names = [r["gasifier"] for r in rk]
    c_det = np.array([r["topsis_C_star"] for r in rk])
    c_lo = np.array([r["topsis_C_star"] - r["mc_p05"] for r in rk])
    c_hi = np.array([r["mc_p95"] - r["topsis_C_star"] for r in rk])
    c_hom = np.array([r["homog_C_star"] for r in rk])
    p1 = [r["prob_rank1_pct"] for r in rk]
    y = np.arange(len(names))

    colors = ["#059669" if i == 0 else ("#2563EB" if i == 1 else "#64748B") for i in range(len(names))]
    ax.barh(y, c_det, height=0.56, color=colors, edgecolor="#1E293B", lw=0.75, alpha=0.92,
            label="AHP–Entropy–TOPSIS C* (Expert ZNI Weights)")
    ax.errorbar(c_det, y, xerr=[np.maximum(0, c_lo), np.maximum(0, c_hi)],
                fmt="none", ecolor="#0F172A", elinewidth=1.4, capsize=3.5, zorder=5,
                label="Monte Carlo ±10% (90% CI, N = 50,000)")
    ax.scatter(c_hom, y, marker="D", s=34, color="#F59E0B", edgecolor="#78350F", zorder=6,
               label="Equal-Weight Sensitivity (1/7)")

    for i in range(len(names)):
        tag = f"C*={c_det[i]:.3f} | P(#1)={p1[i]:.0f}%" if i == 0 else f"C*={c_det[i]:.3f}"
        ax.text(max(c_det[i] + max(0, c_hi[i]), c_hom[i]) + 0.018, y[i], tag,
                va="center", ha="left", fontsize=7.5, fontweight="bold",
                color="#065F46" if i == 0 else "#1E293B")

    ax.set_yticks(y)
    ax.set_yticklabels(names, fontsize=7.9, fontweight="bold")
    ax.set_ylim(8.2, -0.6)
    ax.set_xlim(0, 1.32)
    ax.set_xlabel("TOPSIS Closeness Coefficient, C* (-)")
    ax.set_title(f"(a) Gasifier Selection (AHP CR = {m1['ahp_CR']:.3f} < 0.05; Ref. [44])")
    ax.legend(loc="lower right", frameon=True, facecolor="white", framealpha=0.95, fontsize=6.9)
    ax.grid(True, axis="x")

    # ------------------------------------------------------------------
    # (b) Syngas End-Use Classification Map (Velandia et al. 2026)
    # ------------------------------------------------------------------
    ax = axes[0, 1]
    ax.axvspan(0.0, 1.6, color="#DBEAFE", alpha=0.50, label="Heat / Power (CHP) Domain (H2/CO < 1.6)")
    ax.axvspan(1.6, 2.5, color="#FEF3C7", alpha=0.50, label="Methanol / FT Biofuels (H2/CO ≈ 2.0)")
    ax.axvspan(2.5, 3.6, color="#DCFCE7", alpha=0.50, label="BioSNG / Methanation (H2/CO ≈ 3.0)")
    ax.axvline(1.6, color="#1D4ED8", ls="--", lw=1.1)
    ax.axvline(2.5, color="#059669", ls="--", lw=1.1)

    # Reference steam/air feedstocks from Velandia et al. (2026) — left-aligned to avoid right-edge clip!
    ref_pts = [
        ("Sawdust (Steam, [45])", 2.95, 11.4, "#15803D", "^", (2.86, 11.55), "right"),
        ("Miscanthus (Steam, [45])", 2.68, 10.8, "#0D9488", "^", (2.59, 10.55), "right"),
        ("Olive Husk (Air, [45])", 0.92, 6.40, "#475569", "s", (1.35, 6.65), "left"),
    ]
    for lbl, rx, ry, col, mk, xy_t, ha_t in ref_pts:
        ax.scatter([rx], [ry], s=60, color=col, marker=mk, edgecolor="#0F172A", lw=0.8, zorder=5)
        if "Olive" in lbl:
            ax.annotate(lbl, xy=(rx, ry), xytext=xy_t, ha=ha_t, va="center",
                        arrowprops=dict(arrowstyle="->", color=col, lw=0.9),
                        fontsize=7.1, fontweight="bold", color=col)
        else:
            ax.text(xy_t[0], xy_t[1], lbl, ha=ha_t, va="center", fontsize=7.2, fontweight="bold", color=col)

    # Plot PQI-54 configs + Garcia-Freites Coffee Stems with clean non-overlapping leader arrows
    cases = m2["syngas_end_use"]
    ann_targets = [
        ((1.35, 7.55), "left",  "PQI-54 #1 Air 25 °C (0.84, 7.54)"),
        ((1.22, 9.75), "left",  "PQI-54 #2 Air 400 °C Opt.\n(H2/CO=0.84, HHVs=7.82 MJ/Nm3)"),
        ((1.35, 8.55), "left",  "PQI-54 #3 Air+Steam (0.90, 7.61)"),
        ((0.46, 4.95), "left",  "Coffee Stems [43] (0.84, 5.91)"),
    ]
    cols_c = ["#2563EB", "#DC2626", "#7C3AED", "#B45309"]
    mks_c = ["o", "*", "D", "P"]
    sz_c = [60, 220, 60, 80]
    for idx, c in enumerate(cases):
        xy_t, ha_t, txt = ann_targets[idx]
        ax.scatter([c["H2_CO"]], [c["HHV_s_MJ_Nm3"]], s=sz_c[idx], color=cols_c[idx],
                   marker=mks_c[idx], edgecolor="white" if idx == 1 else "#0F172A", lw=1.0, zorder=8)
        ax.annotate(
            txt, xy=(c["H2_CO"], c["HHV_s_MJ_Nm3"]), xytext=xy_t, ha=ha_t, va="center",
            arrowprops=dict(arrowstyle="->", color=cols_c[idx], lw=1.1),
            fontsize=7.0 if idx != 1 else 7.4, fontweight="bold", color=cols_c[idx],
            bbox=dict(boxstyle="round,pad=0.18", facecolor="white", alpha=0.86, edgecolor=cols_c[idx], lw=0.7) if idx == 1 else None
        )

    ax.text(
        0.98, 0.04,
        "SHAP Compositional Screening [45]:\n"
        "• PQI-54: FC/VM = 0.484 (>0.20), O/C = 0.99\n"
        "• Air-blown H2/CO = 0.84, HHVs = 7.82 MJ/Nm3\n"
        "-> Matched to Heat/Power (CHP) domain",
        transform=ax.transAxes, ha="right", va="bottom", fontsize=6.9, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.26", facecolor="white", edgecolor="#2563EB", lw=0.9),
        color="#0F172A"
    )

    ax.set_xlim(0.40, 3.55)
    ax.set_ylim(4.2, 13.3)
    ax.set_xlabel("Syngas Molar Ratio, H2 / CO (-)")
    ax.set_ylabel("Dry Syngas HHVs (MJ/Nm3, Eq. Velandia [45])")
    ax.set_title("(b) Syngas End-Use Classification Map (Ref. [45])")
    ax.legend(loc="upper left", frameon=True, facecolor="white", framealpha=0.94, fontsize=6.8)
    ax.grid(True)

    # ------------------------------------------------------------------
    # (c) Counterfactual Carbon Footprint: ZNI Diesel vs. SIN Hydro Grid
    # ------------------------------------------------------------------
    ax = axes[1, 0]
    pk = m3["per_kWh"]
    sc_lbls = [
        "E0\nZNI Diesel\n(Chocó)",
        "E1\nCHP Only\n(No BESS)",
        "SIN Grid\nColombia\n(~68% Hydro)",
        "E2 (Opt.)\nCHP + BESS\n(No Credits)",
        "E2 +\nHeat/Biochar\nCredits",
    ]
    gwp_vals = [
        pk["E0_ZNI_Diesel"]["GWP100"],
        pk["E1_StandAlone_CHP"]["GWP100"],
        pk["SIN_Colombia_Grid"]["GWP100"],
        pk["E2_Hybrid_CHP_BESS"]["GWP100"],
        pk["E2_With_Credits"]["GWP100"],
    ]
    bar_cols = ["#DC2626", "#F59E0B", "#0284C7", "#059669", "#047857"]
    x_c = np.arange(len(sc_lbls))
    ax.bar(x_c, gwp_vals, width=0.56, color=bar_cols, edgecolor="#1E293B", lw=0.8)
    ax.axhline(0, color="#0F172A", lw=1.0)
    ax.axhline(pk["SIN_Colombia_Grid"]["GWP100"], color="#0284C7", ls="--", lw=1.3, alpha=0.8)

    for i, val in enumerate(gwp_vals):
        yt = val + 0.025 if val >= 0 else val - 0.035
        ax.text(x_c[i], yt, f"{val:+.3f}" if val < 0 else f"{val:.3f}",
                ha="center", va="bottom" if val >= 0 else "top", fontsize=8.0, fontweight="bold", color="#0F172A")

    e1_vs_sin = m3["comparisons"]["E1_vs_SIN_Hydro_pct"]["GWP100"]
    e2_vs_zni = m3["comparisons"]["E2_vs_ZNI_Diesel_pct"]["GWP100"]
    e2_vs_sin = m3["comparisons"]["E2_vs_SIN_Hydro_pct"]["GWP100"]
    ax.annotate(
        f"SIN Carbon Trap (+{e1_vs_sin:.1f}% vs. Hydro)\nMatches Ref. [46] (+68%)\nDue to 26.9 kL/yr low-load diesel",
        xy=(1.0, gwp_vals[1] + 0.06), xytext=(1.40, 0.64),
        arrowprops=dict(arrowstyle="->", color="#B45309", lw=1.4),
        fontsize=7.3, fontweight="bold", color="#92400E",
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#FEF3C7", edgecolor="#F59E0B")
    )
    ax.annotate(
        f"BESS Breaks Trap:\n{e2_vs_zni:.1f}% vs. ZNI Diesel\n{e2_vs_sin:.1f}% even vs. SIN Hydro",
        xy=(3.12, gwp_vals[3] + 0.05), xytext=(2.48, 0.36),
        arrowprops=dict(arrowstyle="->", color="#059669", lw=1.4),
        fontsize=7.3, fontweight="bold", color="#065F46",
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#ECFDF5", edgecolor="#10B981")
    )

    ax.set_xticks(x_c)
    ax.set_xticklabels(sc_lbls, fontsize=7.8, fontweight="bold")
    ax.set_ylim(-0.14, 1.12)
    ax.set_ylabel("Lifecycle GWP100 (kg CO2e / kWh)")
    ax.set_title("(c) Counterfactual Carbon Footprint: ZNI Diesel vs. SIN Hydro [46]")
    ax.grid(True, axis="y")

    # ------------------------------------------------------------------
    # (d) Multi-Category ReCiPe 2016 Trade-Offs (E2 vs. E0 ZNI Diesel)
    # ------------------------------------------------------------------
    ax = axes[1, 1]
    e2_pct = m3["comparisons"]["E2_vs_ZNI_Diesel_pct"]
    cat_map = [
        ("FRS",    "Fossil Resource Scarcity (FRS)"),
        ("GWP100", "Climate Change (GWP100)"),
        ("PMFP",   "Particulate Matter (PMFP)"),
        ("TAP",    "Terrestrial Acidification (TAP)"),
        ("HOFP",   "Photochemical Ozone (HOFP)"),
        ("FETP",   "Freshwater Ecotoxicity (FETP)"),
        ("FEP",    "Freshwater Eutrophication (FEP)"),
        ("MRS",    "Mineral Resource Scarcity (MRS)"),
    ]
    c_lbls = [c[1] for c in cat_map]
    c_vals = [e2_pct[c[0]] for c in cat_map]
    y_d = np.arange(len(c_lbls))
    d_cols = ["#059669" if v < 0 else "#DC2626" for v in c_vals]

    ax.barh(y_d, c_vals, height=0.56, color=d_cols, edgecolor="#1E293B", lw=0.75)
    ax.axvline(0, color="#0F172A", lw=1.3)
    for i, v in enumerate(c_vals):
        if v < 0:
            ax.text(v - 2.5, y_d[i], f"{v:.1f}%", ha="right", va="center", fontsize=7.7, fontweight="bold", color="#065F46")
        else:
            ax.text(v + 2.5, y_d[i], f"+{v:.1f}%", ha="left", va="center", fontsize=7.7, fontweight="bold", color="#991B1B")

    ax.text(
        0.97, 0.72,
        "Burden-Shifting & SDGs:\n"
        "• 7/8 categories sharply cut\n"
        "• MRS +64.6% from LFP cells\n"
        "  (echoes Ref. [46] trade-off)\n"
        "• Advances SDGs 3, 7, 8, 12, 13",
        transform=ax.transAxes, ha="right", va="center", fontsize=7.0, fontweight="bold",
        bbox=dict(boxstyle="round,pad=0.28", facecolor="#F8FAFC", edgecolor="#94A3B8"),
        color="#0F172A"
    )

    ax.set_yticks(y_d)
    ax.set_yticklabels(c_lbls, fontsize=7.9, fontweight="bold")
    ax.invert_yaxis()
    ax.set_xlim(-122, 108)
    ax.set_xlabel("Relative Impact Change: E2 (CHP+BESS) vs. E0 (ZNI Diesel) (%)")
    ax.set_title("(d) ReCiPe 2016 Midpoint Trade-Offs & Burden-Shifting")
    ax.legend(
        handles=[Patch(facecolor="#059669", edgecolor="#1E293B", label="Environmental Benefit (Reduction)"),
                 Patch(facecolor="#DC2626", edgecolor="#1E293B", label="Burden-Shifting Trade-Off (Increase)")],
        loc="lower left", frameon=True, facecolor="white", framealpha=0.95, fontsize=6.9
    )
    ax.grid(True, axis="x")

    plt.tight_layout(rect=[0, 0, 1, 0.935])
    fig.savefig(OUT_PNG, dpi=300)
    plt.close(fig)
    print(f"[OK] Saved {OUT_PNG}")


if __name__ == "__main__":
    main()

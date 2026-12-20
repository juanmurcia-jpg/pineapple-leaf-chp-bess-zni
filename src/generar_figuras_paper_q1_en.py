#!/usr/bin/env python3
"""
generar_figuras_paper_q1_en.py
==============================
Generates all 7 English-labeled, 300-dpi publication figures for the Q1 manuscript
(Energy Conversion and Management / Applied Energy — strictly NO green hydrogen,
USD primary currency at 4,150 COP/USD, SI units, zero label overlaps):

  1. paper_fig1_pfd_chp_pineapple_en.png       — Engineering PFD + Stream Table
  2. paper_fig2_tga_kinetics_en.png            — Experimental TGA/DTG/DTA + Coats-Redfern
  3. paper_fig3_thermochem_predrying_en.png    — M1–M3 Curves & Coupled Pre-Drying Closure
  4. paper_fig4_pareto_opt_bess_silo_en.png    — Multi-Objective BESS/Silo/Turn-down Optimization
  5. paper_fig5_hourly_des_dispatch_en.png     — 48-h DES Dispatch, Annual Silo & 50-Yr MC
  6. paper_fig6_tea_tornado_mc_en.png          — Bottom-Up FCI, 15-yr FCL, Tornado & 10k MC
  7. paper_graphical_abstract_en.png           — 16:9 Elsevier Graphical Abstract
"""

from __future__ import annotations
import json
import os
import sys
import numpy as np
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch, FancyArrowPatch
from matplotlib.gridspec import GridSpec

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from analisis_termico_pina_exp import parse_raw_docx, DOCX_SRC, BETA_C_MIN

TRM = 4150.0  # COP / USD

plt.rcParams.update({
    "font.family": "DejaVu Sans",
    "font.size": 9.0,
    "axes.titlesize": 10.0,
    "axes.titleweight": "bold",
    "axes.labelsize": 9.0,
    "axes.edgecolor": "#334155",
    "axes.linewidth": 0.9,
    "xtick.labelsize": 8.2,
    "ytick.labelsize": 8.2,
    "legend.fontsize": 7.6,
    "grid.color": "#cbd5e1",
    "grid.linestyle": "--",
    "grid.linewidth": 0.6,
    "figure.facecolor": "white",
    "axes.facecolor": "white",
})


# ==============================================================================
# FIG. 1 — ENGLISH ENGINEERING PFD + STREAM TABLE (300 dpi)
# ==============================================================================
def make_fig1_pfd_en(out_png: str):
    fig = plt.figure(figsize=(15.0, 9.4), dpi=300)
    gs = GridSpec(2, 1, height_ratios=[2.35, 1.0], hspace=0.06)
    ax = fig.add_subplot(gs[0])
    ax.set_xlim(0, 100)
    ax.set_ylim(0, 62)
    ax.axis("off")

    ax.add_patch(FancyBboxPatch((0.5, 0.8), 99.0, 60.4, boxstyle="round,pad=0.3", fc="#ffffff", ec="#1e293b", lw=1.4))
    ax.add_patch(FancyBboxPatch((0.5, 55.6), 99.0, 5.6, boxstyle="round,pad=0.1", fc="#0f172a", ec="#0f172a", lw=1.0))
    ax.text(2.2, 58.4,
            "PROCESS FLOW DIAGRAM (PFD) — OFF-GRID PINEAPPLE-LEAF DOWNDRAFT GASIFICATION–ICE CHP (115 kWe) + BESS (150 kWh)",
            color="white", fontsize=9.6, fontweight="bold", va="center")
    ax.text(98.2, 58.4, "Config #2 (Air 400 °C) · Exp. PQI-54", color="#86efac", fontsize=8.4, fontweight="bold", va="center", ha="right")

    zones = [
        (1.6, 13.5, 22.8, 40.5, "#fefce8", "#ca8a04", "AREA 610: PRE-DRYING & SILO"),
        (25.4, 13.5, 22.2, 40.5, "#fff7ed", "#ea580c", "AREA 620: DOWNDRAFT GASIFIER"),
        (48.6, 13.5, 21.8, 40.5, "#f5f3ff", "#7c3aed", "AREA 630: GAS CLEANING & COOLING"),
        (71.4, 13.5, 27.0, 40.5, "#ecfdf5", "#15803d", "AREA 640: ICE CHP + BESS + ZNI BUS"),
    ]
    for x, y, w, h, fc, ec, title in zones:
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.3", fc=fc, ec=ec, lw=0.9, ls="--", alpha=0.55))
        ax.text(x + w / 2, y + h - 1.5, title, ha="center", va="top", fontsize=7.5, fontweight="bold", color=ec)

    def eq_box(x, y, w, h, tag, title, sub, fc="#ffffff", ec="#1e293b", lw=1.3):
        ax.add_patch(FancyBboxPatch((x, y), w, h, boxstyle="round,pad=0.25", fc=fc, ec=ec, lw=lw, zorder=4))
        ax.text(x + w / 2, y + h - 1.35, tag, ha="center", va="top", fontsize=7.8, fontweight="bold", color=ec, zorder=5)
        ax.text(x + w / 2, y + h / 2 - 0.1, title, ha="center", va="center", fontsize=7.4, fontweight="bold", color="#0f172a", zorder=5)
        if sub:
            ax.text(x + w / 2, y + 1.15, sub, ha="center", va="bottom", fontsize=6.5, color="#475569", zorder=5)

    def arrow(x0, y0, x1, y1, color="#334155", lw=1.6, ls="-"):
        ax.add_patch(FancyArrowPatch((x0, y0), (x1, y1), arrowstyle="-|>,head_length=5.5,head_width=3.2", color=color, lw=lw, linestyle=ls, zorder=6))

    def pill(x, y, txt, fc="white", ec="#334155", tc="#0f172a"):
        ax.text(x, y, txt, ha="center", va="center", fontsize=6.6, fontweight="bold", color=tc,
                bbox=dict(boxstyle="round,pad=0.18", fc=fc, ec=ec, lw=0.8), zorder=8)

    # Area 610
    eq_box(2.4, 34.5, 10.4, 10.5, "G-601", "Shredder &\nCoupled Pre-Dryer", "65%→12% wb · 129.1 kWth", fc="#fef9c3", ec="#a16207")
    eq_box(15.4, 31.0, 8.2, 12.0, "G-602", "Dry Biomass\nBuffer Silo", "6.0 t DM · 12% wb\n0 h stockout", fc="#fef3c7", ec="#b45309")
    arrow(2.8, 49.5, 5.8, 45.2, "#92400e", 2.0)
    pill(6.8, 49.6, "S-601: Leaf S-501 (100%)\n+ Cake S-502 (10.5%) · 236.3 kg/h", "#fffbeb", "#92400e", "#78350f")
    arrow(10.6, 45.2, 10.6, 49.8, "#0284c7", 1.4, "--")
    pill(17.1, 49.6, "S-602: Exhaust Vapor\n142.3 kg/h H₂O · 85 °C", "#e0f2fe", "#0284c7", "#0369a1")
    arrow(12.9, 39.0, 15.3, 39.0, "#92400e", 2.0)
    pill(14.1, 33.2, "S-603\n94.0 kg/h", "#fffbeb", "#92400e", "#78350f")

    # Area 620
    eq_box(26.6, 16.5, 10.2, 8.2, "G-603", "Air Preheater\n(25→400 °C)", "Q = 9.9 kWth · 71 Nm³/h", fc="#e0f2fe", ec="#0369a1")
    rx, ry, rw, rh = 31.0, 28.5, 14.8, 22.0
    ax.add_patch(FancyBboxPatch((rx, ry), rw, rh, boxstyle="round,pad=0.35", fc="#ffffff", ec="#c2410c", lw=1.8, zorder=4))
    ax.text(rx + rw / 2, ry + rh - 1.1, "G-604 · DOWNDRAFT GASIFIER", ha="center", va="top", fontsize=7.4, fontweight="bold", color="#9a3412", zorder=6)
    for by, bh, bfc, blbl in [
        (ry + 14.8, 4.4, "#dbeafe", "1. Drying (100–200 °C)"),
        (ry + 10.2, 4.4, "#fef3c7", "2. Pyrolysis (450 °C · 92.3%)"),
        (ry + 5.6,  4.4, "#fee2e2", "3. Oxidation (ER 0.213 · ~950 °C)"),
        (ry + 1.0,  4.4, "#ffedd5", "4. Reduction (≤880 °C anti-slag)"),
    ]:
        ax.add_patch(FancyBboxPatch((rx + 0.6, by), rw - 1.2, bh, boxstyle="round,pad=0.1", fc=bfc, ec="#fdba74", lw=0.6, zorder=5))
        ax.text(rx + rw / 2, by + bh / 2, blbl, ha="center", va="center", fontsize=6.4, color="#1e293b", fontweight="bold", zorder=6)

    arrow(23.7, 39.5, 30.8, 44.5, "#92400e", 2.2)
    pill(27.0, 44.4, "S-603b: 82.7 kg DM/h\n(379.1 kWth)", "#fffbeb", "#92400e", "#78350f")
    arrow(22.0, 19.5, 26.5, 19.5, "#0284c7", 1.7)
    pill(16.6, 19.5, "S-604: Ambient Air\n71.0 Nm³/h · 25 °C", "#e0f2fe", "#0284c7", "#0369a1")
    arrow(31.7, 24.8, 31.7, 28.4, "#0369a1", 1.8)
    pill(28.3, 26.6, "S-605\n400 °C", "#e0f2fe", "#0369a1", "#0c4a6e")
    arrow(41.8, 28.4, 41.8, 19.5, "#64748b", 1.5, ":")
    pill(42.2, 16.9, "S-606: Ash + Char\n4.92 kg/h (4.5% ash)", "#f1f5f9", "#475569", "#334155")

    # Area 630
    eq_box(50.0, 38.5, 18.8, 10.5, "G-605", "High-Eff. Cyclone\n+ Primary Cooler HB1", "500→220 °C · Q_HB1 = 15.6 kWth", fc="#ede9fe", ec="#6d28d9")
    eq_box(50.0, 21.5, 18.8, 11.5, "G-606", "Wet Scrubber / Cooler HB2\n+ Biomass & Safety Filter", "220→40 °C · Q_HB2 = 17.2 kWth\nTar <50 mg/Nm³ · 160 Nm³/h", fc="#ede9fe", ec="#5b21b6")
    arrow(45.9, 32.0, 49.9, 43.0, "#7c3aed", 2.1)
    pill(48.0, 36.2, "S-607\n500 °C", "#f5f3ff", "#7c3aed", "#5b21b6")
    arrow(59.4, 38.4, 59.4, 33.2, "#7c3aed", 2.0)
    pill(59.4, 35.8, "Syngas 220 °C", "#f5f3ff", "#7c3aed", "#5b21b6")

    # Area 640
    eq_box(73.2, 37.5, 13.4, 11.8, "G-607 / G-608", "Syngas ICE 115 kWe\n+ Jacket/Exhaust Rec.", "η_e=30.3% · η_CHP=70.0%\nQ_ICE = 117.4 kWth", fc="#dcfce7", ec="#15803d", lw=1.6)
    eq_box(88.2, 37.5, 9.2, 11.8, "G-609", "ZNI AC Bus\n+ ATS (<30 s)", "Cap 115 kWe\n351.5 MWh/y\n→ Plant", fc="#bbf7d0", ec="#166534", lw=1.6)
    eq_box(73.2, 21.0, 11.2, 10.0, "G-610", "LiFePO₄ BESS\n150 kWh / 60 kW", "Covers <40.3 kWe\n66.0 MWh/yr", fc="#dbeafe", ec="#1d4ed8", lw=1.4)
    eq_box(86.0, 21.0, 11.4, 10.0, "G-611", "Diesel Backup\n125 kWe (ZNI)", "Only 7.6 MWh/yr\n2,175 L/y (−97.8%)", fc="#fee2e2", ec="#b91c1c", lw=1.4)

    arrow(68.9, 27.5, 73.1, 41.5, "#6d28d9", 2.2)
    pill(70.5, 34.5, "S-608: Clean Gas\n40 °C · 7.23 MJ/Nm³", "#f5f3ff", "#6d28d9", "#4c1d95")
    arrow(86.7, 43.5, 88.1, 43.5, "#15803d", 2.4)
    pill(87.4, 46.8, "E-601\n115 kWe", "#dcfce7", "#15803d", "#14532d")
    arrow(84.5, 29.0, 90.2, 37.4, "#2563eb", 1.8)
    arrow(90.8, 37.4, 85.1, 29.0, "#2563eb", 1.2, "--")
    arrow(92.8, 31.1, 92.8, 37.4, "#dc2626", 1.7, "--")

    # Thermal recovery loop
    ax.plot([75.0, 75.0, 71.8, 71.8, 7.6, 7.6], [37.4, 34.5, 34.5, 7.2, 7.2, 34.3], color="#dc2626", lw=2.1, zorder=3)
    arrow(7.6, 14.0, 7.6, 34.3, "#dc2626", 2.1)
    ax.plot([52.5, 52.5, 31.7, 31.7], [38.4, 11.4, 11.4, 16.3], color="#ea580c", lw=1.4, ls="--", zorder=3)
    arrow(31.7, 13.0, 31.7, 16.4, "#ea580c", 1.4, "--")
    ax.plot([64.0, 64.0], [21.4, 7.2], color="#dc2626", lw=1.5, zorder=3)
    pill(46.5, 7.2, "S-610: Net Thermal Recovery Loop Q_DH = 150.2 kWth (Q_ICE 117.4 + HB1 15.6 + HB2 17.2 − Air 9.9)", "#fef2f2", "#dc2626", "#991b1b")
    arrow(21.0, 7.2, 21.0, 2.8, "#ea580c", 1.7)
    pill(35.2, 3.0, "S-611: Process/CIP Heat Surplus = +21.1 kWth (+37.9 MWh_th/yr)", "#fff7ed", "#ea580c", "#9a3412")
    pill(7.6, 22.0, "Q_drying\n129.1 kWth\n(100% closed)", "#fef2f2", "#dc2626", "#991b1b")

    lx = 58.0
    for col, lbl, sw in [("#92400e", "Biomass", 7.6), ("#0284c7", "Air/Vapor", 8.2), ("#7c3aed", "Syngas", 7.0), ("#dc2626", "Heat Q_DH", 8.5), ("#15803d", "CHP/BESS", 8.0)]:
        ax.plot([lx, lx + 1.8], [3.0, 3.0], color=col, lw=2.0)
        ax.text(lx + 2.2, 3.0, lbl, fontsize=6.5, va="center", color="#334155", fontweight="bold")
        lx += sw

    # Stream table
    ax_t = fig.add_subplot(gs[1])
    ax_t.axis("off")
    cols_t = ["Stream", "Description", "Phase", "Mass / Vol. Flow", "T (°C)", "Key Composition / Moisture", "Power (kW)", "Destination / Role"]
    rows_t = [
        ["S-601", "Pressed wet biomass (100% S-501 + 10.5% S-502)", "Solid", "236.3 kg/h (82.7 DM)", "28", "65.0% wb (35% TS)", "—", "Coupled pre-dryer G-601"],
        ["S-602", "Evaporated moisture exhaust", "Vapor", "142.3 kg/h H₂O", "85", "100% H₂O(v)", "−129.1 (lat.)", "Vent / heat condenser"],
        ["S-603", "Dried pineapple leaf PQI-54 to dry silo (6.0 t)", "Solid", "94.0 kg/h (82.7 DM)", "60", "12.0% wb · 4.50% ash db", "379.1 (LHV)", "Downdraft gasifier G-604"],
        ["S-605", "Preheated gasifying air (ER = 0.213)", "Gas", "71.0 Nm³/h (91.8 kg/h)", "400", "21% O₂ · 79% N₂", "+9.9 (sens.)", "Oxidation zone G-604"],
        ["S-606", "Mineral ash + unconverted char", "Solid", "4.92 kg/h (3.72 ash)", "350", "4.5% K-rich ash + char", "−10.8 (char)", "Soil amendment / biochar"],
        ["S-607/608", "Dry syngas (raw 500 °C → clean 40 °C)", "Gas", "160.0 Nm³/h dry", "500→40", "CO 28.4 · H₂ 23.9 · CH₄ 3.0%", "321.2 (LHV)", "ICE G-607 (LHV 7.23 MJ/Nm³)"],
        ["S-610/611", "Net thermal loop Q_DH (129.1 dry + 21.1 CIP)", "Liquid", "Water/oil 95–120 °C", "110→75", "ICE 117.4 + HB1/2 32.8", "150.2 (+21.1)", "100% G-601 closure + CIP"],
        ["E-601/603", "ZNI AC Bus (CHP 277.9 + BESS 66.0 + Diesel 7.6)", "Elec.", "115 kWe cap (P99 109)", "—", "E2 Autonomy = 97.83%", "115.0 kWe", "Agro-plant (351.5 MWh/yr)"],
    ]
    tbl = ax_t.table(cellText=rows_t, colLabels=cols_t, loc="center", cellLoc="center",
                     colWidths=[0.075, 0.245, 0.055, 0.135, 0.055, 0.175, 0.095, 0.165])
    tbl.auto_set_font_size(False)
    tbl.set_fontsize(7.2)
    tbl.scale(1.0, 1.32)
    for (r, c), cell in tbl.get_celld().items():
        cell.set_edgecolor("#cbd5e1")
        cell.set_linewidth(0.6)
        if r == 0:
            cell.set_facecolor("#1e3a5f"); cell.get_text().set_color("white"); cell.get_text().set_fontweight("bold")
        else:
            cell.set_facecolor("#ecfdf5" if r in (7, 8) else ("#f8fafc" if r % 2 == 0 else "#ffffff"))
            if c in (0, 6): cell.get_text().set_fontweight("bold")
            if c == 1: cell.get_text().set_ha("left")

    fig.subplots_adjust(left=0.015, right=0.985, top=0.985, bottom=0.015)
    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# FIG. 2 — EXPERIMENTAL TGA/DTG/DTA + COATS-REDFERN + BENCHMARK (300 dpi, EN)
# ==============================================================================
def make_fig2_tga_en(tga_res: dict, out_png: str):
    dta, tg, dtg = parse_raw_docx(DOCX_SRC)
    T_tg, M_rem = tg[:, 0], 100.0 + tg[:, 1]
    T_dtg, dtg_min = dtg[:, 0], dtg[:, 1] * BETA_C_MIN
    T_dta, dta_uV = dta[:, 0], dta[:, 1]

    fig = plt.figure(figsize=(13.6, 6.2), dpi=300)
    gs = GridSpec(2, 2, width_ratios=[1.42, 1.0], height_ratios=[1.0, 1.0], hspace=0.40, wspace=0.42)

    ax1 = fig.add_subplot(gs[:, 0])
    ax1.axvspan(21, 150, color="#dbeafe", alpha=0.35)
    ax1.axvspan(150, 349.7, color="#fef3c7", alpha=0.38)
    ax1.axvspan(349.7, 550, color="#fee2e2", alpha=0.32)
    ax1.axvspan(800, 900, color="#e2e8f0", alpha=0.45)

    l1, = ax1.plot(T_tg, M_rem, color="#0f172a", lw=2.0, label="TG: Remaining mass (%)")
    ax1.set_xlabel("Temperature (°C) — Air atmosphere, β = 10 °C/min")
    ax1.set_ylabel("Remaining mass TG (%)", color="#0f172a", fontweight="bold")
    ax1.set_xlim(20, 910); ax1.set_ylim(-2, 108); ax1.grid(True, alpha=0.45)

    ax2 = ax1.twinx()
    l2, = ax2.plot(T_dtg, dtg_min, color="#2563eb", lw=1.4, label="DTG: dM/dt (%/min)")
    ax2.set_ylabel("DTG (%/min)", color="#2563eb", fontweight="bold"); ax2.tick_params(axis="y", colors="#2563eb"); ax2.set_ylim(-9.8, 2.2)

    ax3 = ax1.twinx()
    ax3.spines["right"].set_position(("outward", 44))
    l3, = ax3.plot(T_dta, dta_uV, color="#dc2626", lw=1.35, ls="-.", label="DTA: Thermal signal (µV)")
    ax3.set_ylabel("DTA (µV, exo ↑)", color="#dc2626", fontweight="bold"); ax3.tick_params(axis="y", colors="#dc2626"); ax3.set_ylim(-10, 105)

    ax1.axvline(450.0, color="#7c3aed", lw=1.1, ls=":")
    ax1.text(458, 97.5, "M3 T_pyr = 450 °C\n(92.3% org. loss)", fontsize=7.5, color="#6d28d9", fontweight="bold", va="top")
    ax1.axvline(880.0, color="#b91c1c", lw=1.1, ls="--")
    ax1.text(872, 74.0, "Anti-slagging\nceiling\n880 °C", fontsize=7.3, color="#991b1b", ha="right", va="center", fontweight="bold",
             bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#fecaca", alpha=0.92))

    ax1.text(85, 103.5, "I. Drying\n10.5% wb", ha="center", va="center", fontsize=7.6, color="#1e40af", fontweight="bold")
    ax1.text(250, 103.5, "II. Devolatilization\n57.6% wb (64.4% db)", ha="center", va="center", fontsize=7.6, color="#92400e", fontweight="bold")
    ax1.text(450, 103.5, "III. Char Oxidation\n26.5% wb", ha="center", va="center", fontsize=7.6, color="#991b1b", fontweight="bold")

    ax2.annotate("DTG₁ Peak: 269.9 °C\n(−7.65 %/min; T_i=228.7 °C)", xy=(269.87, -7.645), xytext=(52, -9.0),
                 arrowprops=dict(arrowstyle="->", color="#1d4ed8", lw=1.0), fontsize=7.5, color="#1d4ed8", fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.22", fc="white", ec="#93c5fd", alpha=0.94))
    ax3.annotate("DTA₂ Peak: 437.9 °C\n(87.1 µV · DTG₂ 435.7 °C)", xy=(437.93, 87.06), xytext=(515, 74.0),
                 arrowprops=dict(arrowstyle="->", color="#dc2626", lw=1.0), fontsize=7.5, color="#b91c1c", fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.22", fc="white", ec="#fca5a5", alpha=0.94))
    ax1.annotate("Residual ash (900 °C):\n4.03% wb (4.50% db)\n−39% vs. lit. crown", xy=(895, 4.03), xytext=(570, 22),
                 arrowprops=dict(arrowstyle="->", color="#0f172a", lw=1.0), fontsize=7.6, color="#0f172a", fontweight="bold",
                 bbox=dict(boxstyle="round,pad=0.25", fc="#f8fafc", ec="#64748b", alpha=0.95))
    ax1.text(846, 13.5, "CO₃²⁻\n−0.91%", fontsize=7.1, color="#475569", ha="center")
    ax1.legend([l1, l2, l3], [l.get_label() for l in (l1, l2, l3)], loc="center right", bbox_to_anchor=(0.96, 0.48), frameon=True, facecolor="white")
    ax1.set_title("(a) Experimental Air-TGA / DTG / DTA — Pineapple Leaf (PQI-54)")

    ax_cr = fig.add_subplot(gs[0, 1])
    cr1 = tga_res["kinetics_coats_redfern"]["stage1_devolatilization"]
    cr2 = tga_res["kinetics_coats_redfern"]["stage2_char_oxidation"]
    x1, y1 = np.array(cr1["plot_1000_over_T"]), np.array(cr1["plot_y"])
    x2, y2 = np.array(cr2["plot_1000_over_T"]), np.array(cr2["plot_y"])
    ax_cr.scatter(x1, y1, s=14, color="#d97706", alpha=0.85, label=f"Stage I Devolat. (n=1.5, Ea={cr1['best_fit']['Ea_kJ_mol']} kJ/mol, R²={cr1['best_fit']['R2']})")
    ax_cr.plot(x1, np.polyval(np.polyfit(x1, y1, 1), x1), color="#92400e", lw=1.5)
    ax_cr.scatter(x2, y2, s=14, color="#dc2626", marker="^", alpha=0.85, label=f"Stage II Char Ox. (n=1.5, Ea={cr2['best_fit']['Ea_kJ_mol']} kJ/mol, R²={cr2['best_fit']['R2']})")
    ax_cr.plot(x2, np.polyval(np.polyfit(x2, y2, 1), x2), color="#7f1d1d", lw=1.5)
    ax_cr.set_xlabel("1000 / T  (K⁻¹)"); ax_cr.set_ylabel("ln[ g(α) / T² ]")
    ax_cr.set_title("(b) Coats-Redfern Kinetic Fit (β = 10 °C/min, Air)")
    ax_cr.grid(True, alpha=0.45); ax_cr.legend(loc="lower left", fontsize=7.2, frameon=True, facecolor="white")

    ax_bar = fig.add_subplot(gs[1, 1])
    labels = ["Pineapple Leaf\nExp. PQI-54", "Crown Lit.\nCOBEM", "Pressed Cake\nS-502", "Hazelnut\nManic et al.", "Beech Sawdust\nManic et al."]
    vm, fc, ash = [64.35, 83.80, 78.60, 74.16, 79.62], [31.14, 8.82, 16.80, 24.42, 19.86], [4.50, 7.38, 4.60, 1.42, 0.52]
    x = np.arange(len(labels))
    ax_bar.bar(x, vm, 0.58, label="Volatile Matter (% db)", color="#3b82f6")
    ax_bar.bar(x, fc, 0.58, bottom=vm, label="Fixed Carbon / Char (% db)", color="#f59e0b")
    ax_bar.bar(x, ash, 0.58, bottom=np.array(vm) + np.array(fc), label="Ash (% db)", color="#64748b")
    for i, a in enumerate(ash):
        ax_bar.text(i, 102.0, f"Ash\n{a:.1f}%", ha="center", va="bottom", fontsize=7.2, color="#15803d" if i == 0 else "#0f172a", fontweight="bold" if i == 0 else "normal")
    ax_bar.set_xticks(x); ax_bar.set_xticklabels(labels, fontsize=7.5); ax_bar.set_ylim(0, 118)
    ax_bar.set_ylabel("Dry-basis fraction (% db)"); ax_bar.set_title("(c) Proximate Analysis Benchmark (Dry Basis)")
    ax_bar.grid(True, axis="y", alpha=0.45); ax_bar.legend(loc="lower right", ncol=3, fontsize=6.8, frameon=True, facecolor="white")

    fig.subplots_adjust(left=0.055, right=0.985, top=0.93, bottom=0.10)
    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# FIG. 3 — M1–M3 THERMOCHEMICAL CURVES & COUPLED PRE-DRYING CLOSURE (300 dpi, EN)
# ==============================================================================
def make_fig3_thermochem_en(gas_res: dict, out_png: str):
    fig, axes = plt.subplots(2, 2, figsize=(13.2, 8.2), dpi=300)
    plt.subplots_adjust(left=0.065, right=0.94, top=0.93, bottom=0.08, hspace=0.34, wspace=0.28)

    # (a) M1 Mod I LHV & CGE vs ER
    ax = axes[0, 0]; ax_r = ax.twinx()
    er = gas_res["er_grid"]
    lines = []
    for k, lbl, col, ls, mk in [
        ("Pina_Hoja_Exp_PQI54", "Pineapple Leaf Exp. PQI-54", "#16a34a", "-", "o"),
        ("Pina_Torta_S502", "Pineapple Pressed Cake S-502", "#2563eb", "-", "s"),
        ("Pina_Corona_S501", "Pineapple Crown Lit. S-501", "#ea580c", "--", "^"),
        ("Bagazo_Cana_M1", "Sugarcane Bagasse (M1 Ref.)", "#64748b", ":", "d"),
    ]:
        pts = gas_res["M1_sweeps"][k]["mod1_fock"]
        l, = ax.plot(er, [p["LHV_dry_MJ_Nm3"] for p in pts], color=col, ls=ls, marker=mk, ms=4.0, lw=1.7, label=lbl)
        lines.append(l)
        if k in ("Pina_Hoja_Exp_PQI54", "Pina_Corona_S501"):
            ax_r.plot(er, [p["CGE_pct"] for p in pts], color=col, ls=":", lw=1.2, alpha=0.8)
    ax.axvspan(0.24, 0.31, color="#dcfce7", alpha=0.45)
    ax.text(0.275, 4.15, "Optimal ER\n0.24–0.31", ha="center", fontsize=7.6, color="#166534", fontweight="bold")
    ax.set_xlabel("Equivalence Ratio (ER)"); ax.set_ylabel("Dry Syngas LHV (MJ/Nm³)", fontweight="bold")
    ax_r.set_ylabel("Cold Gas Efficiency CGE (%, dotted)", color="#475569", fontsize=8.4)
    ax.set_ylim(3.6, 8.6); ax_r.set_ylim(50, 96); ax.grid(True, alpha=0.45)
    ax.legend(handles=lines, loc="upper right", fontsize=7.4, frameon=True, facecolor="white")
    ax.set_title("(a) M1 (Modified Gibbs): LHV & CGE vs. ER (12% wb)")

    # (b) M2 Syngas Composition vs Temperature
    ax = axes[0, 1]; ax_r = ax.twinx()
    m2 = gas_res["M2_sweeps"]["Pina_Hoja_Exp_PQI54"]
    Ts = [p["T_C"] for p in m2]
    ax.plot(Ts, [p["y_dry_pct"]["CO"] for p in m2], "-o", ms=3.8, color="#2563eb", lw=1.8, label="CO (% vol)")
    ax.plot(Ts, [p["y_dry_pct"]["H2"] for p in m2], "-s", ms=3.8, color="#16a34a", lw=1.8, label="H₂ (% vol)")
    ax.plot(Ts, [p["y_dry_pct"]["CO2"] for p in m2], "-^", ms=3.8, color="#dc2626", lw=1.6, label="CO₂ (% vol)")
    ax.plot(Ts, [p["y_dry_pct"]["CH4"] for p in m2], "-d", ms=3.5, color="#9333ea", lw=1.4, label="CH₄ (% vol)")
    ll, = ax_r.plot(Ts, [p["LHV_dry_MJ_Nm3"] for p in m2], "--", color="#0f172a", lw=1.9, label="LHV (MJ/Nm³)")
    ax.axvspan(800, 880, color="#fef3c7", alpha=0.50)
    ax.text(840, 29.8, "Safe Bed Zone\n800–880 °C", ha="center", fontsize=7.5, color="#92400e", fontweight="bold")
    ax.set_xlabel("Product Gas Temperature T (°C)"); ax.set_ylabel("Dry Molar Fraction (% vol.)", fontweight="bold")
    ax_r.set_ylabel("Syngas LHV (MJ/Nm³)", color="#0f172a", fontweight="bold"); ax.set_ylim(0, 34); ax_r.set_ylim(3.5, 7.5); ax.grid(True, alpha=0.45)
    h1, lb1 = ax.get_legend_handles_labels()
    ax.legend(h1 + [ll], lb1 + ["LHV (right axis)"], loc="center right", fontsize=7.4, frameon=True, facecolor="white")
    ax.set_title("(b) M2 (Stoichiometric K₁₃/K₁₄): Exp. Pineapple Leaf")

    # (c) M3 Coupled Pre-Drying Thermal Closure @ 115 kWe
    ax = axes[1, 0]
    subs = [("Pina_Hoja_Exp_PQI54", "Leaf Exp.\nPQI-54"), ("Pina_Torta_S502", "Pressed Cake\nS-502"), ("Pina_Mezcla_CHP", "Plant Blend\n65/35"), ("Pina_Corona_S501", "Crown Lit.\nS-501")]
    x = np.arange(len(subs)); w = 0.26
    qa = [gas_res["M3_CHP_115kWe_ZNI"][k][1]["Q_DH_net_kW"] for k, _ in subs]
    q65 = [gas_res["M3_CHP_115kWe_ZNI"][k][1]["drying_from_65pct_35TS"]["Q_dry_req_kW"] for k, _ in subs]
    q73 = [gas_res["M3_CHP_115kWe_ZNI"][k][1]["drying_from_73pct_raw"]["Q_dry_req_kW"] for k, _ in subs]
    ax.bar(x - w, qa, w, color="#16a34a", label="Net CHP Waste Heat Q_DH (Config #2, 400 °C)")
    ax.bar(x, q65, w, color="#2563eb", label="Pre-drying Load 65%→12% (35% TS Pressed)")
    ax.bar(x + w, q73, w, color="#dc2626", alpha=0.85, label="Pre-drying Load 73%→12% (Raw Unpressed)")
    for i in range(len(subs)):
        ax.text(x[i] - w, qa[i] + 3, f"{qa[i]:.0f}", ha="center", fontsize=7.2, color="#15803d", fontweight="bold")
        ax.text(x[i], q65[i] + 3, f"{q65[i]:.0f}\n(+{qa[i]-q65[i]:.0f})", ha="center", fontsize=6.9, color="#1d4ed8", fontweight="bold")
        ax.text(x[i] + w, q73[i] + 3, f"{q73[i]:.0f}", ha="center", fontsize=7.2, color="#b91c1c")
    ax.set_xticks(x); ax.set_xticklabels([l for _, l in subs], fontsize=8.2)
    ax.set_ylabel("Thermal Power (kWth @ 115 kWe)", fontweight="bold"); ax.set_ylim(0, 255); ax.grid(True, axis="y", alpha=0.45)
    ax.legend(loc="upper left", fontsize=7.3, frameon=True, facecolor="white")
    ax.set_title("(c) M3 (115 kWe): Self-Sufficient Pre-Drying Closure")

    # (d) M3 Config #1–#3 Comparison for Pineapple Leaf PQI-54
    ax = axes[1, 1]; ax_r = ax.twinx()
    cfgs = gas_res["M3_CHP_115kWe_ZNI"]["Pina_Hoja_Exp_PQI54"]
    clbls = ["Config #1\nAir 25 °C", "Config #2\nAir 400 °C", "Config #3\nAir+Steam 400 °C"]
    xc = np.arange(3); wc = 0.28
    ax.bar(xc - wc/2, [c["eta_cge_pct"] for c in cfgs], wc, color="#2563eb", label="Cold Gas Eff. CGE (%)")
    ax.bar(xc + wc/2, [c["eta_chp_pct"] for c in cfgs], wc, color="#16a34a", label="Overall CHP Eff. η_CHP (%)")
    for i, c in enumerate(cfgs):
        ax.text(xc[i] - wc/2, c["eta_cge_pct"] + 1.2, f"{c['eta_cge_pct']:.1f}%", ha="center", fontsize=7.5, color="#1d4ed8", fontweight="bold")
        ax.text(xc[i] + wc/2, c["eta_chp_pct"] + 1.2, f"{c['eta_chp_pct']:.1f}%", ha="center", fontsize=7.5, color="#15803d", fontweight="bold")
    lb, = ax_r.plot(xc, [c["m_bm_db_kg_h"] for c in cfgs], "o-", color="#dc2626", ms=6.5, lw=1.9, label="Biomass Rate (kg DM/h)")
    for i, c in enumerate(cfgs):
        ax_r.text(xc[i], c["m_bm_db_kg_h"] + 0.52, f"{c['m_bm_db_kg_h']:.1f} kg/h", ha="center", fontsize=7.5, color="#b91c1c", fontweight="bold",
                  bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="none", alpha=0.88))
    ax.set_xticks(xc); ax.set_xticklabels(clbls, fontsize=8.2)
    ax.set_ylabel("Efficiency (%)", fontweight="bold"); ax.set_ylim(55, 96)
    ax_r.set_ylabel("Biomass Consumption (kg DM/h)", color="#b91c1c", fontweight="bold"); ax_r.tick_params(axis="y", colors="#b91c1c"); ax_r.set_ylim(78, 89)
    ax.grid(True, axis="y", alpha=0.45)
    h1, l1 = ax.get_legend_handles_labels()
    ax.legend(h1 + [lb], l1 + ["Biomass Rate (right)"], loc="lower right", fontsize=7.3, frameon=True, facecolor="white")
    ax.set_title("(d) M3 Configuration Selection (Exp. Pineapple Leaf)")

    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# FIG. 4 — MULTI-OBJECTIVE PARETO OPTIMIZATION: BESS × SILO × TURN-DOWN (300 dpi, EN)
# ==============================================================================
def make_fig4_pareto_opt_en(opt_res: dict, out_png: str):
    fig, axes = plt.subplots(2, 2, figsize=(13.4, 8.4), dpi=300)
    plt.subplots_adjust(left=0.07, right=0.935, top=0.93, bottom=0.08, hspace=0.35, wspace=0.29)

    bs = opt_res["bess_pareto_sweep"]
    caps = [r["bess_kWh"] for r in bs]
    aut = [r["autonomy_pct"] for r in bs]
    npv0 = [r["NPV_0FAZNI_kUSD"] for r in bs]
    npv30 = [r["NPV_30FAZNI_kUSD"] for r in bs]
    lcoe0 = [r["LCOE_0FAZNI_USD"] for r in bs]
    lcoe30 = [r["LCOE_30FAZNI_USD"] for r in bs]

    # (a) BESS Capacity vs NPV (0% & 30% FAZNI) and Renewable Autonomy
    ax = axes[0, 0]; ax_r = ax.twinx()
    l1, = ax.plot(caps, npv30, "o-", color="#16a34a", lw=2.0, ms=4.8, label="NPV 15-yr (30% FAZNI, kUSD)")
    l2, = ax.plot(caps, npv0, "s--", color="#2563eb", lw=1.8, ms=4.5, label="NPV 15-yr (0% FAZNI, kUSD)")
    l3, = ax_r.plot(caps, aut, "^:", color="#9333ea", lw=1.7, ms=4.5, label="Renewable Autonomy (%)")
    ax.axvline(150, color="#0f172a", lw=1.1, ls=":")
    ax.scatter([150], [bs[6]["NPV_30FAZNI_kUSD"]], s=95, color="#facc15", edgecolor="#0f172a", lw=1.3, zorder=8)
    ax.annotate(f"Selected Knee: 150 kWh\nAutonomy = {bs[6]['autonomy_pct']:.1f}%\nNPV = +${bs[6]['NPV_30FAZNI_kUSD']:.0f}k",
                xy=(150, bs[6]["NPV_30FAZNI_kUSD"]), xytext=(168, 210),
                arrowprops=dict(arrowstyle="->", color="#0f172a", lw=1.0),
                fontsize=7.3, fontweight="bold", bbox=dict(boxstyle="round,pad=0.22", fc="#fef9c3", ec="#ca8a04"))
    ax.set_xlabel("LiFePO₄ BESS Capacity (kWh)"); ax.set_ylabel("15-Year NPV (kUSD, Law 1715)", fontweight="bold")
    ax_r.set_ylabel("Renewable Autonomy (%)", color="#7e22ce", fontweight="bold"); ax_r.tick_params(axis="y", colors="#7e22ce")
    ax.set_ylim(95, 315); ax_r.set_ylim(68, 102); ax.grid(True, alpha=0.45)
    ax.legend(handles=[l1, l2, l3], loc="lower right", fontsize=7.2, frameon=True, facecolor="white")
    ax.set_title("(a) BESS Capacity Optimization: NPV & Autonomy vs. kWh")

    # (b) Pareto Front: LCOE ($/kWh) vs Renewable Autonomy (%)
    ax = axes[0, 1]
    ax.plot(aut, lcoe30, "o-", color="#16a34a", lw=2.0, ms=5.0, label="Pareto Front (Law 1715 + 30% FAZNI)")
    ax.plot(aut, lcoe0, "s--", color="#2563eb", lw=1.7, ms=4.5, label="Pareto Front (Law 1715 · 0% FAZNI)")
    ax.axhline(0.436, color="#dc2626", lw=1.2, ls="--", label="Baseline E0 Diesel LCOE ($0.436/kWh)")
    for idx in (0, 2, 4, 6, 10):
        ax.annotate(f"{caps[idx]} kWh", xy=(aut[idx], lcoe30[idx]),
                    xytext=(aut[idx] - (2.2 if idx == 10 else 0.0), lcoe30[idx] + (0.018 if idx != 6 else -0.028)),
                    ha="center", fontsize=7.1, fontweight="bold" if idx == 6 else "normal",
                    color="#15803d" if idx == 6 else "#334155")
    ax.set_xlabel("Annual Renewable Autonomy (%)"); ax.set_ylabel("Levelized Cost of Electricity LCOE (USD/kWh)", fontweight="bold")
    ax.set_xlim(70, 101); ax.set_ylim(0.18, 0.465); ax.grid(True, alpha=0.45)
    ax.legend(loc="upper right", fontsize=7.2, frameon=True, facecolor="white")
    ax.set_title("(b) Multi-Objective Pareto Front: LCOE vs. Autonomy")

    # (c) Turn-Down Sensitivity (30%–45% of 115 kWe) across BESS sizes
    ax = axes[1, 0]
    td_mat = opt_res["turndown_matrix"]
    td_b = [0, 75, 150, 225]
    for k, lbl, col, mk in [("30pct", "Turn-down 30% (34.5 kWe)", "#16a34a", "o"),
                            ("35pct", "Turn-down 35% (40.3 kWe · Base)", "#2563eb", "s"),
                            ("40pct", "Turn-down 40% (46.0 kWe)", "#d97706", "^"),
                            ("45pct", "Turn-down 45% (51.8 kWe)", "#dc2626", "d")]:
        ax.plot(td_b, [r["autonomy_pct"] for r in td_mat[k]], marker=mk, ms=5.0, lw=1.8, color=col, label=lbl)
    ax.set_xlabel("LiFePO₄ BESS Capacity (kWh)"); ax.set_ylabel("Annual Renewable Autonomy (%)", fontweight="bold")
    ax.set_xticks(td_b); ax.set_ylim(58, 102); ax.grid(True, alpha=0.45)
    ax.legend(loc="lower right", fontsize=7.3, frameon=True, facecolor="white")
    ax.set_title("(c) Robustness to Gasifier Turn-Down Constraint (30–45%)")

    # (d) Dry Silo Sizing under 5-Day Wet-Season Harvest Interruption (May)
    ax = axes[1, 1]; ax_r = ax.twinx()
    ss = opt_res["silo_sizing_sweep"]
    st = [r["silo_t_MS"] for r in ss]
    l_st, = ax.plot(st, [r["stockout_rain5d_h"] for r in ss], "o-", color="#dc2626", lw=2.0, ms=5.0, label="Stockout Hours (5-day Rain Outage)")
    l_au, = ax_r.plot(st, [r["aut_rain5d_pct"] for r in ss], "s--", color="#16a34a", lw=1.8, ms=4.5, label="Autonomy under 5-day Outage (%)")
    ax.axvline(6.0, color="#0f172a", lw=1.1, ls=":")
    ax.axvspan(0.8, 5.5, color="#fee2e2", alpha=0.35)
    ax.text(3.15, 2900, "Pre-drying\nthermal deadlock\n(Silo ≤ 5 t DM)", ha="center", va="center", fontsize=7.4, color="#991b1b", fontweight="bold")
    ax.annotate("Optimal Silo: 6.0 t DM\n(USD 14k · 0.0 h stockout\n97.8% autonomy preserved)",
                xy=(6.0, 0.0), xytext=(6.4, 2400),
                arrowprops=dict(arrowstyle="->", color="#15803d", lw=1.1),
                fontsize=7.3, fontweight="bold", bbox=dict(boxstyle="round,pad=0.22", fc="#ecfdf5", ec="#16a34a"))
    ax.set_xlabel("Dry Biomass Buffer Silo Capacity (t DM @ 12% wb)"); ax.set_ylabel("Annual Stockout Duration (h/yr)", color="#b91c1c", fontweight="bold")
    ax_r.set_ylabel("Renewable Autonomy (%)", color="#15803d", fontweight="bold"); ax_r.tick_params(axis="y", colors="#15803d")
    ax.set_xlim(0.8, 10.4); ax.set_ylim(-250, 6200)
    ax_r.set_ylim(30, 108); ax.grid(True, alpha=0.45)
    ax.legend(handles=[l_st, l_au], loc="upper right", fontsize=7.1, frameon=True, facecolor="white")
    ax.set_title("(d) Dry Silo Threshold Preventing Thermal Deadlock (5-Day Rain)")

    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# FIG. 5 — HOURLY STOCHASTIC DES DISPATCH & ANNUAL SILO/DRYING CLOSURE (300 dpi, EN)
# ==============================================================================
def make_fig5_des_en(des_res: dict, out_png: str):
    fig = plt.figure(figsize=(13.2, 8.6), dpi=300)
    gs = GridSpec(2, 2, height_ratios=[1.08, 1.0], hspace=0.35, wspace=0.26)
    tr_e1 = des_res["traces_rep0"]["E1_CHP_Diesel"]
    tr_e2 = des_res["traces_rep0"]["E2_CHP_BESS_Diesel"]

    # (a) E1 48h peak
    ax1 = fig.add_subplot(gs[0, 0])
    w1 = tr_e1["peak_may_2days_d140"]; h = np.array(w1["hours"])
    c1, d1, dm1 = np.array(w1["chp"]), np.array(w1["diesel"]), np.array(w1["dem"])
    ax1.fill_between(h, 0, c1, step="post", color="#16a34a", alpha=0.78, label="CHP Gasifier (115 kWe)")
    ax1.fill_between(h, c1, c1 + d1, step="post", color="#ef4444", alpha=0.78, label="ZNI Diesel Backup")
    ax1.step(h, dm1, where="post", color="#0f172a", lw=1.4, label="SimPy Plant Load")
    ax1.axhline(115.0, color="#1e293b", lw=1.0, ls="--", label="ZNI Cap 115 kWe")
    ax1.axhline(40.25, color="#b45309", lw=1.0, ls=":", label="Turn-down 40.3 kWe")
    ax1.set_xlim(0, 47); ax1.set_ylim(0, 128); ax1.set_xticks(range(0, 49, 6))
    ax1.set_xlabel("Hours in May peak-season week (48 h · Days 140–141)"); ax1.set_ylabel("Electrical Power (kWe)", fontweight="bold")
    ax1.grid(True, alpha=0.4); ax1.legend(loc="upper right", ncol=2, fontsize=6.9, frameon=True, facecolor="white")
    ax1.set_title("(a) Scenario E1 (Stand-Alone CHP): Overnight Lows → Diesel")

    # (b) E2 48h peak
    ax2 = fig.add_subplot(gs[0, 1])
    w2 = tr_e2["peak_may_2days_d140"]
    c2, b2, d2, dm2, soc2 = np.array(w2["chp"]), np.array(w2["bess_dis"]), np.array(w2["diesel"]), np.array(w2["dem"]), np.array(w2["soc_kwh"])
    ax2.fill_between(h, 0, c2, step="post", color="#16a34a", alpha=0.78, label="Direct CHP Power")
    ax2.fill_between(h, c2, c2 + b2, step="post", color="#2563eb", alpha=0.80, label="LiFePO₄ BESS Discharge")
    ax2.fill_between(h, c2 + b2, c2 + b2 + d2, step="post", color="#ef4444", alpha=0.85, label="Residual Diesel")
    ax2.step(h, dm2, where="post", color="#0f172a", lw=1.4, label="SimPy Plant Load")
    ax2_r = ax2.twinx()
    lsoc, = ax2_r.plot(h, soc2, color="#7c3aed", lw=1.6, ls="-.", label="BESS SOC (kWh)")
    ax2_r.set_ylabel("BESS State of Charge (kWh)", color="#7c3aed", fontweight="bold"); ax2_r.tick_params(axis="y", colors="#7c3aed"); ax2_r.set_ylim(0, 175)
    ax2.set_xlim(0, 47); ax2.set_ylim(0, 128); ax2.set_xticks(range(0, 49, 6))
    ax2.set_xlabel("Hours in May peak-season week (48 h · Days 140–141)"); ax2.set_ylabel("Electrical Power (kWe)", fontweight="bold")
    ax2.grid(True, alpha=0.4)
    h2, lb2 = ax2.get_legend_handles_labels()
    ax2.legend(h2 + [lsoc], lb2 + ["BESS SOC (kWh)"], loc="upper right", ncol=2, fontsize=6.8, frameon=True, facecolor="white")
    ax2.set_title("(b) Scenario E2 (CHP + 150 kWh BESS): 97.8% Autonomy")

    # (c) Annual 365-day Silo & Pre-drying
    ax3 = fig.add_subplot(gs[1, 0])
    d365 = tr_e2["daily_365"]; days = np.array(d365["day"])
    savg, smin = np.array(d365["silo_avg_kg"]) / 1000.0, np.array(d365["silo_min_kg"]) / 1000.0
    ax3.fill_between(days, smin, savg, color="#86efac", alpha=0.45, label="Daily Silo Range (t DM)")
    ax3.plot(days, savg, color="#15803d", lw=1.5, label="Mean Dry Silo Inventory (t DM)")
    ax3.axhline(6.0, color="#334155", lw=1.0, ls="--", label="Silo Cap = 6.0 t DM")
    ax3.axhline(0.2, color="#dc2626", lw=1.0, ls=":", label="Min Reserve (0 h stockout)")
    ax3.axvspan(119, 175, color="#fef3c7", alpha=0.45)
    ax3.text(147, 6.45, "May–June Peak (+21%)", ha="center", va="center", fontsize=7.5, color="#92400e", fontweight="bold")
    ax3_r = ax3.twinx()
    lqa, = ax3_r.plot(days, np.cumsum(d365["Q_avail_kWh"]) / 1000.0, color="#ea580c", lw=1.5, ls="--")
    lqd, = ax3_r.plot(days, np.cumsum(d365["Q_dry_kWh"]) / 1000.0, color="#2563eb", lw=1.4, ls="-.")
    ax3_r.set_ylabel("Cumulative Thermal Energy (MWh_th)", color="#c2410c", fontweight="bold"); ax3_r.tick_params(axis="y", colors="#c2410c"); ax3_r.set_ylim(0, 560)
    ax3.set_xlim(0, 364); ax3.set_ylim(0, 6.9)
    ax3.set_xlabel("Day of Year (365 d · 100% S-501 Leaf + 10.5% S-502 Cake)")
    ax3.set_ylabel("Dry Biomass Silo 12% wb (t DM)", color="#15803d", fontweight="bold"); ax3.grid(True, alpha=0.4)
    h3, lb3 = ax3.get_legend_handles_labels()
    ax3.legend(h3[:3] + [lqa, lqd], lb3[:3] + ["Cum. Q_CHP (478 MWh)", "Cum. Q_dry (440 MWh)"], loc="lower right", fontsize=6.8, frameon=True, facecolor="white")
    ax3.set_title("(c) Annual Dry Silo Dynamics & Pre-Drying Thermal Closure (E2)")

    # (d) 50-Campaign Stochastic Summary (USD)
    ax4 = fig.add_subplot(gs[1, 1])
    scks = ["E0_Diesel", "E1_CHP_Diesel", "E2_CHP_BESS_Diesel"]
    sclb = ["E0: Baseline\n100% Diesel", "E1: CHP 115 kWe\n+ Diesel", "E2: CHP 115 kWe\n+ 150 kWh BESS"]
    aut = [des_res["scenarios"][k]["renewable_autonomy_pct"]["mean"] for k in scks]
    dsl = [des_res["scenarios"][k]["diesel_L_yr"]["mean"] / 1000.0 for k in scks]
    co2 = [0.0, des_res["scenarios"]["E1_CHP_Diesel"]["co2_avoided_t_yr"], des_res["scenarios"]["E2_CHP_BESS_Diesel"]["co2_avoided_t_yr"]]
    x4 = np.arange(3); w4 = 0.28
    ax4.bar(x4 - w4/2, aut, w4, color="#16a34a", label="Renewable Autonomy (%)")
    ax4.bar(x4 + w4/2, dsl, w4, color="#ef4444", alpha=0.85, label="Diesel Consumption (kL/yr)")
    for i in range(3):
        ax4.text(x4[i] - w4/2, aut[i] + 2.5, f"{aut[i]:.1f}%", ha="center", fontsize=8.0, color="#15803d", fontweight="bold")
        ax4.text(x4[i] + w4/2, dsl[i] + 2.5, f"{dsl[i]:.1f} kL", ha="center", fontsize=8.0, color="#b91c1c", fontweight="bold")
    ax4_r = ax4.twinx()
    lc, = ax4_r.plot(x4, co2, "o-", color="#7c3aed", ms=6.5, lw=1.9, label="Avoided CO₂e (t/yr)")
    ax4_r.set_ylabel("Avoided GHG Emissions (t CO₂e/yr)", color="#5b21b6", fontweight="bold"); ax4_r.tick_params(axis="y", colors="#5b21b6"); ax4_r.set_ylim(-20, 355)
    ax4_r.annotate(f"{co2[1]:.0f} t/yr", xy=(x4[1], co2[1]), xytext=(x4[1] + 0.14, co2[1] - 25), fontsize=7.5, color="#6d28d9", fontweight="bold",
                   bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="#ddd6fe"))
    ax4_r.annotate(f"{co2[2]:.0f} t/yr", xy=(x4[2], co2[2]), xytext=(x4[2], co2[2] + 20), ha="center", fontsize=7.5, color="#6d28d9", fontweight="bold",
                   bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="#ddd6fe"))
    ax4.set_xticks(x4); ax4.set_xticklabels(sclb, fontsize=8.2); ax4.set_ylim(0, 142)
    ax4.set_ylabel("Autonomy (%)  |  Diesel (kL/yr)", fontweight="bold"); ax4.grid(True, axis="y", alpha=0.45)
    h4, lb4 = ax4.get_legend_handles_labels()
    ax4.legend(h4 + [lc], lb4 + ["Avoided CO₂e (t/yr)"], loc="upper left", fontsize=7.0, frameon=True, facecolor="white")
    ax4.set_title("(d) 50-Campaign Stochastic DES Summary (438,000 h/scen.)")

    fig.subplots_adjust(left=0.06, right=0.935, top=0.94, bottom=0.075)
    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# FIG. 6 — 15-YEAR AFTER-TAX TEA, TORNADO & 10,000-RUN MONTE CARLO (USD, 300 dpi)
# ==============================================================================
def make_fig6_tea_en(tea_res: dict, out_png: str):
    fig, axes = plt.subplots(2, 2, figsize=(13.8, 8.7), dpi=300)
    plt.subplots_adjust(left=0.115, right=0.965, top=0.93, bottom=0.08, hspace=0.36, wspace=0.25)

    # (a) Bottom-Up FCI Breakdown (kUSD)
    ax = axes[0, 0]
    items = [
        ("G-607/609\nICE + ATS", 82.0, "#16a34a"),
        ("ZNI Install +\nFreight+Cont.", 74.0, "#64748b"),
        ("G-603/604\nGasif.+Preh.", 68.0, "#ea580c"),
        ("G-610 BESS\n150 kWh LFP", 58.0, "#2563eb"),
        ("G-601/602\nDryer+Silo", 52.0, "#ca8a04"),
        ("G-605/606\nGas Clean", 34.0, "#7c3aed"),
    ]
    x = np.arange(len(items))
    ax.bar(x, [z[1] for z in items], 0.60, color=[z[2] for z in items], alpha=0.90)
    for i, (_, v, _) in enumerate(items):
        ax.text(i, v + 2.2, f"USD {v:.0f}k\n({v/368*100:.1f}%)", ha="center", va="bottom", fontsize=7.3, fontweight="bold")
    ax.set_xticks(x); ax.set_xticklabels([z[0] for z in items], fontsize=7.5)
    ax.set_ylabel("Fixed Capital Investment FCI (kUSD)", fontweight="bold"); ax.set_ylim(0, 108); ax.grid(True, axis="y", alpha=0.45)
    ax.text(0.98, 0.95, "Total FCI E2 = USD 368k\nCHP USD 310k + BESS USD 58k\nWith 30% FAZNI: USD 257.6k net",
            transform=ax.transAxes, ha="right", va="top", fontsize=7.4, bbox=dict(boxstyle="round,pad=0.25", fc="#f8fafc", ec="#94a3b8"))
    ax.set_title("(a) Bottom-Up FCI Breakdown of CHP–BESS Module (E2)")

    # (b) Cumulative Discounted FCL (15 yr, kUSD)
    ax = axes[0, 1]; yrs = np.arange(0, 16)
    to_kusd = lambda arr: [v * 1e6 / TRM / 1000.0 for v in arr]
    for cid, lbl, col, ls, mk in [
        ("E2_Ankur_Ley1715_30FAZNI",  "E2 Law 1715 + 30% FAZNI (DPB 4.0 yr)", "#15803d", "-",  "o"),
        ("E2_Ankur_Ley1715_0FAZNI",   "E2 Law 1715 · 0% FAZNI (DPB 5.9 yr)",  "#2563eb", "-",  "s"),
        ("E1_Ankur_Ley1715_0FAZNI",   "E1 No BESS · Law 1715 (DPB 7.5 yr)",   "#d97706", "--", "^"),
        ("E2_Ankur_NoLey1715_0FAZNI", "E2 NO Law 1715 · 0% FAZNI (10.9 yr)",  "#dc2626", ":",  "d"),
    ]:
        ax.plot(yrs, to_kusd(tea_res["cases"][cid]["cum_disc_fcf_MM"]), color=col, ls=ls, marker=mk, ms=4.0, lw=1.8, label=lbl)
    ax.axhline(0.0, color="#0f172a", lw=1.1); ax.axvline(10.0, color="#64748b", lw=0.9, ls=":")
    ax.text(9.75, -175, "Year 10:\nBESS Cell Repl.\n+ ICE Overhaul", fontsize=7.0, color="#475569", ha="right", va="center",
            bbox=dict(boxstyle="round,pad=0.18", fc="white", ec="#cbd5e1"))
    ax.annotate("NPV = +USD 280.0k\nIRR = 33.8%", xy=(15, 280.0), xytext=(10.1, 285),
                arrowprops=dict(arrowstyle="->", color="#15803d", lw=1.0), fontsize=7.5, fontweight="bold", color="#15803d",
                bbox=dict(boxstyle="round,pad=0.2", fc="#ecfdf5", ec="#86efac"))
    ax.set_xlim(0, 15.5); ax.set_ylim(-470, 375); ax.set_xticks(range(0, 16, 3))
    ax.set_xlabel("Evaluation Year (15-yr Horizon · WACC 15% · Tax 35%)"); ax.set_ylabel("Cumulative Discounted FCF (kUSD)", fontweight="bold")
    ax.grid(True, alpha=0.45); ax.legend(loc="lower right", fontsize=7.0, frameon=True, facecolor="white")
    ax.set_title("(b) Cumulative Discounted Cash Flow & Policy Leverage")

    # (c) Tornado (±25%, kUSD)
    ax = axes[1, 0]
    tor = tea_res["tornado_E2_0FAZNI"][::-1]
    base_k = tor[0]["base_vpn_MM"] * 1e6 / TRM / 1000.0
    names_en = {
        "Tarifa Diésel ZNI (COP/kWh)": "ZNI Diesel Tariff\n(USD/kWh)",
        "Tasa de Descuento WACC (%)": "Discount Rate\nWACC (%)",
        "CAPEX Bloque CHP (USD)": "CHP Module\nCAPEX (USD)",
        "Subsidio FAZNI (%)": "FAZNI Grant\n(% FCI)",
        "TRM (COP/USD)": "Exchange Rate\n(COP/USD)",
        "Bonos de Carbono (USD/t CO₂e)": "Carbon Price\n(USD/t CO₂e)",
        "Costo Oportunidad S-502 (COP/kg)": "Cake Feedstock\nCost (USD/t)",
    }
    lbl_map = {"1,050": "$0.253", "1,750": "$0.422", "120": "$29/t", "0": "$0"}
    for i, r in enumerate(tor):
        vl = r["vpn_low_MM"] * 1e6 / TRM / 1000.0
        vh = r["vpn_high_MM"] * 1e6 / TRM / 1000.0
        le, re = min(vl, vh), max(vl, vh)
        if le < base_k:
            ax.barh(i, base_k - le, left=le, height=0.58, color="#ef4444", alpha=0.82, label="Unfavorable" if i == len(tor) - 1 else "_nolegend_")
        if re > base_k:
            ax.barh(i, re - base_k, left=base_k, height=0.58, color="#16a34a", alpha=0.82, label="Favorable" if i == len(tor) - 1 else "_nolegend_")
        ll = lbl_map.get(r["low_label"], r["low_label"]) if vl <= vh else lbl_map.get(r["high_label"], r["high_label"])
        lr = lbl_map.get(r["high_label"], r["high_label"]) if vl <= vh else lbl_map.get(r["low_label"], r["low_label"])
        if le < base_k - 3: ax.text(le - 6, i, ll, ha="right", va="center", fontsize=7.2, color="#991b1b", fontweight="bold")
        if re > base_k + 3: ax.text(re + 6, i, lr, ha="left", va="center", fontsize=7.2, color="#166534", fontweight="bold")
    ax.axvline(base_k, color="#0f172a", lw=1.3); ax.axvline(0.0, color="#64748b", lw=1.0, ls="--")
    ax.text(base_k, -0.58, f"Base: +${base_k:.0f}k", ha="center", va="bottom", fontsize=7.3, fontweight="bold",
            bbox=dict(boxstyle="round,pad=0.14", fc="white", ec="#94a3b8"))
    ax.set_yticks(np.arange(len(tor))); ax.set_yticklabels([names_en.get(r["factor"], r["factor"]) for r in tor], fontsize=7.4)
    ax.set_xlim(-20, 425); ax.set_ylim(-0.75, len(tor) - 0.35)
    ax.set_xlabel("15-Year NPV (kUSD) — E2 Law 1715 (0% FAZNI)"); ax.grid(True, axis="x", alpha=0.45)
    ax.legend(loc="lower right", fontsize=7.2, frameon=True, facecolor="white")
    ax.set_title("(c) Tornado Sensitivity Analysis (±25%, 7 Key Drivers)")

    # (d) Monte Carlo (N = 10,000, kUSD)
    ax = axes[1, 1]
    for k, lbl, col, alp in [
        ("E1_Ankur_Ley1715_0FAZNI",  "E1 · 0% FAZNI (P>0: 97.6%)",  "#f59e0b", 0.45),
        ("E2_Ankur_Ley1715_0FAZNI",  "E2 · 0% FAZNI (P>0: 99.85%)", "#2563eb", 0.48),
        ("E2_Ankur_Ley1715_30FAZNI", "E2 · 30% FAZNI (P>0: 100.0%)", "#16a34a", 0.52),
    ]:
        m = tea_res["monte_carlo_10k"][k]
        edges = np.array(m["hist_edges_MM"]) * 1e6 / TRM / 1000.0
        probs = np.array(m["hist_counts"], dtype=float) / m["n_iter"] * 100.0
        centers = 0.5 * (edges[:-1] + edges[1:])
        ax.bar(centers, probs, width=(edges[1:] - edges[:-1]) * 0.95, color=col, alpha=alp, edgecolor=col, lw=0.6, label=lbl)
    ax.axvline(0.0, color="#dc2626", lw=1.4, ls="--", label="NPV = 0 Threshold")
    m0 = tea_res["monte_carlo_10k"]["E2_Ankur_Ley1715_0FAZNI"]
    m3 = tea_res["monte_carlo_10k"]["E2_Ankur_Ley1715_30FAZNI"]
    ax.axvline(m0["vpn_p05_VaR_MM"] * 1e6 / TRM / 1000.0, color="#1d4ed8", lw=1.1, ls=":")
    ax.axvline(m3["vpn_p05_VaR_MM"] * 1e6 / TRM / 1000.0, color="#15803d", lw=1.1, ls=":")
    ax.text(0.02, 0.95,
            f"E2 0% FAZNI:  Mean +USD {m0['vpn_mean_MM']*1e3/TRM:.0f}k · VaR 5% = +USD {m0['vpn_p05_VaR_MM']*1e3/TRM:.0f}k\n"
            f"E2 30% FAZNI: Mean +USD {m3['vpn_mean_MM']*1e3/TRM:.0f}k · VaR 5% = +USD {m3['vpn_p05_VaR_MM']*1e3/TRM:.0f}k\n"
            f"Break-even E2: Diesel ≥ USD 0.175/kWh | CHP ≤ USD 655k",
            transform=ax.transAxes, ha="left", va="top", fontsize=7.1, bbox=dict(boxstyle="round,pad=0.24", fc="white", ec="#cbd5e1", alpha=0.95))
    ax.set_xlim(-55, 520); ax.set_ylim(0, 12.8)
    ax.set_xlabel("15-Year Net Present Value NPV (kUSD)"); ax.set_ylabel("Monte Carlo Relative Frequency (%)", fontweight="bold")
    ax.grid(True, alpha=0.45); ax.legend(loc="upper right", fontsize=7.0, frameon=True, facecolor="white")
    ax.set_title("(d) Stochastic Financial Risk Certification (N = 10,000)")

    fig.savefig(out_png, dpi=300)
    plt.close(fig)


# ==============================================================================
# GRAPHICAL ABSTRACT (16:9, 300 dpi, EN)
# ==============================================================================
def make_graphical_abstract_en(out_png: str):
    fig, ax = plt.subplots(figsize=(13.0, 5.6), dpi=300)
    ax.set_xlim(0, 100); ax.set_ylim(0, 44); ax.axis("off")

    ax.add_patch(FancyBboxPatch((0.5, 0.8), 99.0, 42.4, boxstyle="round,pad=0.4", fc="#f8fafc", ec="#1e293b", lw=1.5))
    ax.add_patch(FancyBboxPatch((0.5, 36.2), 99.0, 7.0, boxstyle="round,pad=0.1", fc="#0f172a", ec="#0f172a"))
    ax.text(50, 39.7, "OFF-GRID PINEAPPLE-LEAF GASIFICATION–ICE CHP + BESS OPTIMIZATION FOR NON-INTERCONNECTED ZONES",
            color="white", fontsize=10.5, fontweight="bold", ha="center", va="center")

    cards = [
        (2.5,  "#fffbeb", "#b45309", "1. Experimental Air-TGA",
         "Ananas comosus leaf (PQI-54)\n• Ash: 4.50% db (−39% vs. lit.)\n• 92.3% org. loss by 450 °C\n• Ea = 80.1 kJ/mol (R²=0.997)\n• Anti-slagging cap: ≤ 880 °C",
         "Alkali Index: 0.96 kg K₂O/GJ"),
        (27.0, "#fff7ed", "#c2410c", "2. Gasifier–ICE CHP (M1–M3)",
         "115 kWe · Config #2 (Air 400 °C)\n• 82.7 kg DM/h · 7.23 MJ/Nm³\n• CGE = 84.7% · η_CHP = 70.0%\n• Net heat Q_DH = 150.2 kWth\n• 65%→12% drying: +21.1 kWth",
         "100% Thermal Self-Sufficiency"),
        (51.5, "#eff6ff", "#1d4ed8", "3. Hourly DES + Pareto Opt.",
         "50 MC yrs (438,000 h/scen.)\n• Stand-alone CHP: 73.1% aut.\n• Pareto knee: 150 kWh LFP\n• Silo ≥ 6.0 t DM avoids thermal\n  deadlock under 5-day rain",
         "Hybrid E2: 97.8% Autonomy"),
        (76.0, "#f0fdf4", "#15803d", "4. 15-Yr TEA & Risk (10k MC)",
         "Law 1715 + 30% FAZNI (USD)\n• Diesel cut: −97.8% (2.2 kL/y)\n• GHG avoided: 262.7 t CO₂e/y\n• LCOE: USD 0.217 vs. 0.436\n• IRR = 33.8% · DPB = 4.0 yr",
         "P(NPV > 0) = 100.0%"),
    ]
    for x, fc, ec, title, body, kpi in cards:
        ax.add_patch(FancyBboxPatch((x, 8.6), 21.5, 25.2, boxstyle="round,pad=0.35", fc=fc, ec=ec, lw=1.6))
        ax.add_patch(FancyBboxPatch((x, 29.8), 21.5, 4.0, boxstyle="round,pad=0.2", fc=ec, ec=ec, lw=1.0))
        ax.text(x + 10.75, 31.8, title, ha="center", va="center", fontsize=8.4, fontweight="bold", color="white")
        ax.text(x + 1.0, 28.4, body, ha="left", va="top", fontsize=7.65, color="#0f172a", linespacing=1.62)
        ax.add_patch(FancyBboxPatch((x + 1.2, 9.6), 19.1, 3.3, boxstyle="round,pad=0.2", fc="white", ec=ec, lw=1.1))
        ax.text(x + 10.75, 11.25, kpi, ha="center", va="center", fontsize=7.6, fontweight="bold", color=ec)

    for xa in (24.2, 48.7, 73.2):
        ax.add_patch(FancyArrowPatch((xa, 21.2), (xa + 2.6, 21.2), arrowstyle="-|>,head_length=6.5,head_width=4.0", color="#0f172a", lw=2.2))

    # Bottom impact ribbon
    ax.add_patch(FancyBboxPatch((2.5, 2.0), 95.0, 4.8, boxstyle="round,pad=0.2", fc="#1e3a5f", ec="#1e3a5f"))
    ax.text(50, 4.4,
            "Key Finding: Pairing a 150 kWh LiFePO₄ BESS and 6.0 t DM buffer silo with a 115 kWe pineapple-leaf CHP gasifier lifts off-grid autonomy from 73.1% to 97.8%,\n"
            "eliminates rainy-season pre-drying thermal deadlock, preserves 89.5% of pressed cake, halves LCOE (−50.2%), and yields MAC = −USD 182/t CO₂e.",
            color="white", fontsize=7.7, fontweight="bold", ha="center", va="center")

    fig.subplots_adjust(left=0.01, right=0.99, top=0.99, bottom=0.01)
    fig.savefig(out_png, dpi=300)
    plt.close(fig)


if __name__ == "__main__":
    tga = json.load(open(os.path.join(SCRIPT_DIR, "resultados_tga_hoja_pina_exp.json"), encoding="utf-8"))
    gas = json.load(open(os.path.join(SCRIPT_DIR, "resultados_gasificacion_pina.json"), encoding="utf-8"))
    des = json.load(open(os.path.join(SCRIPT_DIR, "resultados_chp_des_s1_s6.json"), encoding="utf-8"))
    tea = json.load(open(os.path.join(SCRIPT_DIR, "resultados_tea_chp_zni.json"), encoding="utf-8"))
    opt = json.load(open(os.path.join(SCRIPT_DIR, "resultados_opt_chp_bess_q1.json"), encoding="utf-8"))

    outs = [
        ("paper_fig1_pfd_chp_pineapple_en.png", lambda p: make_fig1_pfd_en(p)),
        ("paper_fig2_tga_kinetics_en.png", lambda p: make_fig2_tga_en(tga, p)),
        ("paper_fig3_thermochem_predrying_en.png", lambda p: make_fig3_thermochem_en(gas, p)),
        ("paper_fig4_pareto_opt_bess_silo_en.png", lambda p: make_fig4_pareto_opt_en(opt, p)),
        ("paper_fig5_hourly_des_dispatch_en.png", lambda p: make_fig5_des_en(des, p)),
        ("paper_fig6_tea_tornado_mc_en.png", lambda p: make_fig6_tea_en(tea, p)),
        ("paper_graphical_abstract_en.png", lambda p: make_graphical_abstract_en(p)),
    ]
    for fn, builder in outs:
        p = os.path.join(SCRIPT_DIR, fn)
        builder(p)
        print(f"[OK] Generated {p}")

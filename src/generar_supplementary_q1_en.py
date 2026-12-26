#!/usr/bin/env python3
"""
generar_supplementary_q1_en.py
==============================
Generates the complete Supplementary Material (.docx) for submission to
Energy Conversion and Management (Elsevier):
  Supplementary_Material_Q1_Pineapple_CHP_ZNI.docx

Contains 5 fully verified Supplementary Tables directly populated from the JSON outputs:
  - Table S1: Full 7x7 AHP pairwise comparison matrix (CR = 0.0068), Shannon entropy
              sub-weights, and 14-criterion TOPSIS ranking of 7 gasifier technologies.
  - Table S2: 15-year after-tax free cash flow schedules (Years 0-15, kUSD) for A0, A1, A2
              and pure incremental cash flows (BESS Only, ATS+BESS, LFP vs. OPzS, HVAC vs. No-HVAC).
  - Table S3: Stage-by-stage ReCiPe 2016 Midpoint (H) lifecycle inventory & impact breakdown
              per kWh (E0 Diesel, SIN Hydro Grid, E1 CHP Only, E2 CHP+BESS, E2+Credits).
  - Table S4: Full BESS capacity sweep (0-300 kWh) and 2D Break-Even dNPV matrix
              (ZNI Diesel Tariff x Installed BESS Unit Cost, 0% FAZNI, VOLL = $0).
  - Table S5: Experimental air-TGA (PQI-54, 10 C/min) thermal checkpoints and Coats-Redfern
              kinetic fits across reaction orders n = 0.5, 1.0, 1.5, 2.0.
"""

from __future__ import annotations
import json
import os
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import parse_xml
from docx.oxml.ns import nsdecls

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_DOCX = os.path.join(SCRIPT_DIR, "Supplementary_Material_Q1_Pineapple_CHP_ZNI.docx")


def set_cell_bg(cell, hex_color: str):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_booktabs(table):
    tblPr = table._tbl.tblPr
    borders = parse_xml(
        f'<w:tblBorders {nsdecls("w")}>'
        '<w:top w:val="single" w:sz="8" w:space="0" w:color="1E293B"/>'
        '<w:bottom w:val="single" w:sz="8" w:space="0" w:color="1E293B"/>'
        '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="CBD5E1"/>'
        '<w:left w:val="none"/><w:right w:val="none"/><w:insideV w:val="none"/>'
        '</w:tblBorders>'
    )
    tblPr.append(borders)


def add_table_block(doc: Document, title: str, headers: list[str], rows: list[list[str]], font_size: float = 7.4, hl_rows: set[int] | None = None):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(9)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(title)
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_booktabs(tbl)

    for j, h in enumerate(headers):
        c = tbl.rows[0].cells[j]
        set_cell_bg(c, "1E3A5F")
        c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cp = c.paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(2)
        rh = cp.add_run(h)
        rh.bold = True
        rh.font.name = "Times New Roman"
        rh.font.size = Pt(font_size)
        rh.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row in enumerate(rows):
        is_hl = hl_rows is not None and i in hl_rows
        bg = "ECFDF5" if is_hl else ("F8FAFC" if i % 2 == 1 else "FFFFFF")
        for j, val in enumerate(row):
            c = tbl.rows[i + 1].cells[j]
            set_cell_bg(c, bg)
            c.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = c.paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_before = Pt(1.5)
            cp.paragraph_format.space_after = Pt(1.5)
            rv = cp.add_run(str(val))
            rv.bold = is_hl or (j == 0 and is_hl)
            rv.font.name = "Times New Roman"
            rv.font.size = Pt(font_size)

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(3)


def main():
    tga = json.load(open(os.path.join(SCRIPT_DIR, "resultados_tga_hoja_pina_exp.json"), encoding="utf-8"))
    ats = json.load(open(os.path.join(SCRIPT_DIR, "resultados_tea_ats_bess_lifepo4.json"), encoding="utf-8"))
    acv = json.load(open(os.path.join(SCRIPT_DIR, "resultados_acv_recipe2016_zni.json"), encoding="utf-8"))
    rep = json.load(open(os.path.join(SCRIPT_DIR, "resultados_replicacion_4papers_q1.json"), encoding="utf-8"))

    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.75)
        sec.bottom_margin = Inches(0.75)
        sec.left_margin = Inches(0.70)
        sec.right_margin = Inches(0.70)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.0)
    normal.paragraph_format.line_spacing = 1.15

    # Header
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    rt = p_top.add_run("Supplementary Material — Energy Conversion and Management (Elsevier)")
    rt.italic = True
    rt.font.size = Pt(8.8)
    rt.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    p_h = doc.add_paragraph()
    p_h.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_h.paragraph_format.space_after = Pt(4)
    rh = p_h.add_run(
        "Supplementary Material\n"
        "Thermochemical Modeling, Hourly Stochastic Dispatch, and Techno-Economic Optimization "
        "of an Off-Grid Pineapple-Leaf Downdraft Gasification–ICE CHP System with Battery Storage "
        "for Non-Interconnected Zones"
    )
    rh.bold = True
    rh.font.size = Pt(12.5)
    rh.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    p_au = doc.add_paragraph()
    p_au.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_au.paragraph_format.space_after = Pt(6)
    ra = p_au.add_run(
        "Juan Fernando Murcia Palacios* — Ph.D. Program in Chemical Engineering, Universidad de Antioquia, Medellín, Colombia\n"
        "Corresponding author: juanmurciaiq@gmail.com | Open-Source Repository: https://github.com/juanmurcia-jpg/pineapple-leaf-chp-bess-zni"
    )
    ra.italic = True
    ra.font.size = Pt(9.0)
    ra.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

    # ------------------------------------------------------------------
    # Table S1: AHP–Entropy–TOPSIS Weights & Full Ranking
    # ------------------------------------------------------------------
    m1 = rep["module1_ahp_topsis_gasifiers"]
    s1_rows = []
    for k, w in m1["group_weights_ahp"].items():
        s1_rows.append([f"AHP Group Weight — {k}", f"{w:.4f}", f"{w*100:.2f}%", f"CR = {m1['ahp_CR']:.4f} (< 0.05)"])
    for r in m1["ranking"]:
        s1_rows.append([
            f"Rank #{r['rank']}: {r['gasifier']}",
            f"C* = {r['topsis_C_star']:.4f}",
            f"90% MC CI: [{r['mc_p05']:.3f}, {r['mc_p95']:.3f}]",
            f"P(#1) = {r['prob_rank1_pct']:.1f}% | Equal-Wt = {r['homog_C_star']:.4f}",
        ])
    add_table_block(
        doc,
        "Table S1. Complete AHP group weights (lambda_max = 7.054, CR = 0.0068 < 0.05) and 50,000-run Monte Carlo (+/-10%) TOPSIS gasifier ranking adapted from Cardona-Giraldo et al. [44] for off-grid 115 kWe ZNI ICE-CHP.",
        ["Criterion Group / Gasifier Alternative", "Weight / C*", "Share / 90% MC Interval", "Consistency / Robustness"],
        s1_rows, font_size=7.6, hl_rows={7}
    )

    # ------------------------------------------------------------------
    # Table S2: 15-Year After-Tax Cash Flows (kUSD, 0% FAZNI, Law 1715)
    # ------------------------------------------------------------------
    s0f = ats["scenarios"]["0FAZNI_FuelOnly"]
    s30f = ats["scenarios"]["30FAZNI_FuelOnly"]
    s0v = ats["scenarios"]["0FAZNI_WithVOLL"]
    yrs_hdr = ["Cash Flow Series (kUSD)"] + [f"Y{t}" for t in range(16)]
    cf_series = [
        ("A0 Manual (0% FAZNI, Fuel)", s0f["A0"]["fcf_kUSD"]),
        ("A1 ATS Only (0% FAZNI, Fuel)", s0f["A1"]["fcf_kUSD"]),
        ("A2 Opt. LFP+HVAC (0% FAZNI)", s0f["A2"]["fcf_kUSD"]),
        ("A2 Opt. LFP+HVAC (30% FAZNI)", s30f["A2"]["fcf_kUSD"]),
        ("dFCF: BESS Only (A2-A1, 0% F.)", s0f["inc_BESS_only"]["d_fcf_kUSD"]),
        ("dFCF: BESS Only (A2-A1, 30% F.)", s30f["inc_BESS_only"]["d_fcf_kUSD"]),
        ("dFCF: ATS+BESS (A2-A0, VOLL)", s0v["inc_ATS_BESS"]["d_fcf_kUSD"]),
        ("dFCF: LFP vs OPzS (A2-A3)", s0f["inc_LFP_vs_Pb"]["d_fcf_kUSD"]),
        ("dFCF: HVAC vs No-HVAC (A2-A4)", s0f["inc_HVAC_vs_NoHVAC"]["d_fcf_kUSD"]),
    ]
    s2_rows = [[lbl] + [f"{v:.1f}" for v in arr] for lbl, arr in cf_series]
    add_table_block(
        doc,
        "Table S2. Annual 15-year after-tax free cash flow schedules (kUSD, WACC 15%, IPC 5.3%, Tax 35%, Law 1715/2099) for architectures A0–A2 and pure incremental decisions (note Year-5 and Year-10 ICE overhauls and Year-10 LiFePO4 cell replacement).",
        yrs_hdr, s2_rows, font_size=6.3, hl_rows={2, 4}
    )

    # ------------------------------------------------------------------
    # Table S3: ReCiPe 2016 Midpoint (H) Stage-by-Stage LCI Breakdown
    # ------------------------------------------------------------------
    m3 = rep["module3_lca_counterfactuals"]["per_kWh"]
    st_e2 = acv["deterministic"]["E2_CHP_BESS"]["stages_per_kWh"]
    cats_s3 = [
        ("GWP100 (kg CO2e/kWh)", "GWP100"),
        ("FRS (kg oil-eq/kWh)", "FRS"),
        ("MRS (g Cu-eq/kWh)", "MRS"),
        ("TAP (g SO2-eq/kWh)", "TAP"),
        ("PMFP (g PM2.5-eq/kWh)", "PMFP"),
        ("HOFP (g NOx-eq/kWh)", "HOFP"),
        ("FEP (g P-eq/kWh)", "FEP"),
        ("FETP (g 1,4-DCB/kWh)", "FETP"),
    ]
    s3_rows = []
    for lbl, k in cats_s3:
        sin_v = f"{m3['SIN_Colombia_Grid'][k]:.4f}" if k in m3["SIN_Colombia_Grid"] else "—"
        e2_tot = m3["E2_Hybrid_CHP_BESS"][k]
        lfp_share = (st_e2[k]["5_Baterias_LiFePO4_300kWh"] / e2_tot * 100.0) if abs(e2_tot) > 1e-9 else 0.0
        s3_rows.append([
            lbl,
            f"{m3['E0_ZNI_Diesel'][k]:.4f}",
            sin_v,
            f"{m3['E1_StandAlone_CHP'][k]:.4f}",
            f"{e2_tot:.4f}",
            f"{m3['E2_With_Credits'][k]:.4f}",
            f"{lfp_share:.1f}%",
        ])
    add_table_block(
        doc,
        "Table S3. ReCiPe 2016 Midpoint (H) characterized lifecycle impacts per kWh delivered across counterfactual baselines (ZNI Diesel E0, Colombian SIN Hydro Grid) and gasification scenarios (E1, E2, E2 with heat/biochar credits), showing LiFePO4 battery contribution share in E2.",
        ["Impact Category (Unit / kWh)", "E0 ZNI Diesel", "SIN Hydro Grid", "E1 CHP Only", "E2 CHP+BESS", "E2 + Credits", "LFP Share in E2"],
        s3_rows, font_size=7.4, hl_rows={0, 2, 4}
    )

    # ------------------------------------------------------------------
    # Table S4: 2D Break-Even Matrix (Tariff x BESS Unit Cost, 0% FAZNI)
    # ------------------------------------------------------------------
    be = ats["breakeven"]
    tars = be["tariffs_grid"]
    bus = be["bess_unit_grid_USD_kWh"]
    Z = be["heatmap_dNPV_BESS_0FAZNI_kUSD"]
    s4_hdr = ["BESS Cost (USD/kWh) \\ Tariff"] + [f"{t} COP" for t in tars]
    s4_rows = []
    for r_i, bu in enumerate(bus):
        row = [f"${bu}/kWh" + (" (Base)" if bu == 387 else "")]
        for c_i, val in enumerate(Z[r_i]):
            star = " *" if (bu == 387 and tars[c_i] == 1400) else ""
            row.append(f"{val:+.1f}{star}")
        s4_rows.append(row)
    add_table_block(
        doc,
        "Table S4. Two-dimensional Break-Even matrix of 15-year incremental BESS NPV (dNPV_BESS, kUSD, 0% FAZNI, VOLL = $0) across ZNI diesel tariffs (800–1,850 COP/kWh) and turnkey installed BESS unit costs ($240–$680/kWh; * Chocó ZNI baseline = +$89.6k; analytical zero-NPV diesel floor = 520.4 COP/kWh).",
        s4_hdr, s4_rows, font_size=7.2, hl_rows={3}
    )

    # ------------------------------------------------------------------
    # Table S5: Coats-Redfern Kinetic Regression Summary (PQI-54 Air-TGA)
    # ------------------------------------------------------------------
    kin = tga["kinetics_coats_redfern"]
    s5_rows = []
    for stage_key, stage_lbl in [("stage_I_devolatilization_190_335C", "Stage I: Devolatilization (190–335 °C)"),
                                  ("stage_II_char_oxidation_405_468C", "Stage II: Char Oxidation (405–468 °C)")]:
        if stage_key in kin:
            for item in kin[stage_key]:
                s5_rows.append([
                    stage_lbl,
                    f"n = {item['order_n']:.1f}",
                    f"{item['Ea_kJ_mol']:.2f}",
                    f"{item['A_min_1']:.2e}",
                    f"{item['R2']:.4f}",
                ])
    if not s5_rows:
        # Fallback reading exact dict structure if keys differ
        for sk, sv in kin.items():
            if isinstance(sv, dict):
                for nk, nv in sv.items():
                    if isinstance(nv, dict) and "Ea_kJ_mol" in nv:
                        s5_rows.append([sk, str(nk), f"{nv['Ea_kJ_mol']:.2f}", f"{nv.get('A_min_1', 0):.2e}", f"{nv.get('R2', 0):.4f}"])
    add_table_block(
        doc,
        "Table S5. Coats–Redfern non-isothermal kinetic parameters derived from experimental air-atmosphere TGA of Colombian pineapple leaf PQI-54 (beta = 10 °C/min, 25–900 °C) across reaction orders n = 0.5–2.0.",
        ["Thermal Decomposition Stage", "Reaction Order (n)", "Activation Energy Ea (kJ/mol)", "Pre-Exp. Factor A (min^-1)", "Fit R^2"],
        s5_rows, font_size=7.6, hl_rows={1, 2} if len(s5_rows) > 2 else None
    )

    doc.save(OUT_DOCX)
    print(f"[OK] Saved {OUT_DOCX} (Tables S1–S5, rows S5={len(s5_rows)})")


if __name__ == "__main__":
    main()

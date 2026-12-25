# Off-Grid Pineapple-Leaf Downdraft Gasification–ICE CHP + LiFePO₄ BESS Microgrid (ZNI)

[![License: MIT](https://img.shields.io/badge/License-MIT-green.svg)](LICENSE)
[![Python 3.12+](https://img.shields.io/badge/Python-3.12%2B-blue.svg)](https://www.python.org/)
[![Target Journal](https://img.shields.io/badge/Journal-Energy%20Conversion%20and%20Management-0F2942.svg)](#citation)

Open-source, fully reproducible multiscale modeling, hourly stochastic discrete-event simulation (**SimPy DES**), multi-objective optimization, after-tax techno-economic assessment (**Chris Burk + Colombian Law 1715/2099 + FAZNI**), multicriteria gasifier selection (**AHP–Entropy–TOPSIS**), syngas end-use screening, and **ReCiPe 2016 Midpoint (H)** lifecycle assessment code accompanying the research manuscript:

> *"Thermochemical Modeling, Hourly Stochastic Dispatch, and Techno-Economic Optimization of an Off-Grid Pineapple-Leaf Downdraft Gasification–ICE CHP System with Battery Storage for Non-Interconnected Zones"*

---

## Key Quantitative Findings

| Layer | Core Metric | Result (`E2` / `A2` Optimal Design) |
| :--- | :--- | :--- |
| **Experimental Air-TGA (PQI-54)** | Dry-basis ash / Alkali slagging index / Ceiling | **4.50% db** (−39.0% vs. crown lit.) / **0.963 kg K₂O/GJ** (−43.5%) / **≤ 880 °C** |
| **Thermochemical CHP (Model M3, #2)** | Dry syngas LHV / CGE / HGE / CCE / $\eta_{\text{CHP}}$ | **7.23 MJ/Nm³** / **84.74%** / **96.00%** / **94.65%** / **69.96%** (94.0 kg/h wb, **4.52×** under 425 kg/h downdraft ceiling) |
| **Waste-Heat Pre-Drying Closure** | 65% → 12% wb (35% TS pressed) | **100% closed** (+21.1 kWth / +37.9 MWh_th/yr surplus vs. −42.5 kWth raw deficit) |
| **Hourly Stochastic DES (50 yrs)** | Renewable autonomy / Residual diesel / Feed preserved | **97.83 ± 0.24%** / **2,175 L/yr** (−97.8%) / **89.5%** pressed cake preserved |
| **Thermal Deadlock Safeguard** | Dry buffer silo threshold (5-day rainy outage) | **≥ 6.0 t DM** (0.0 h/yr stockout vs. 5,170 h/yr deadlock at ≤ 5.0 t DM) |
| **15-yr After-Tax TEA (30% FAZNI)** | LCOE / NPV / MIRR / DPB / MAC / MC $P(\text{NPV}>0)$ | **\$0.217/kWh** (−50.2%) / **+\$280.0k** / **22.20% MIRR** (WACC 15%) / **3.99 yr** / **−\$182.3/t CO₂e** / **100.0%** |
| **MGA-DNP Social & UN SDGs 2030** | Social VPNS / TIRS / MIRR_S / RBC_S / SDG Matrix | **+1,557.6 MM COP** (+\$375.3k) / **27.66%** / **16.99%** / **1.57** / **8 UN SDGs quantified** (Table 9) |
| **ATS + BESS Ablation (0% FAZNI, VOLL=\$0)** | Incremental Solo BESS (`A2 − A1`, 150 kWh LFP+HVAC) | **+\$89.64k ΔNPV** / **41.92% IRR** / **3.14 yr DPB** / **\$0.125/kWh** diesel floor / **100.0% MC** |
| **Second-Law Exergy & R2 Stress Test** | Szargut $\eta_{\text{ex,gasif}}$ / $\eta_{\text{ex,CHP}}$ / `HGE_net` | **70.0% / 33.8% / 91.1%** (Base) · **65.7% / 27.2% / 86.1%** (Conserv. 850 °C, 7% loss, 29% ICE; MD2 leaf **66.5% / 27.6%**) |
| **MCDM & Counterfactual LCA** | AHP–Entropy–TOPSIS / ReCiPe 2016 `GWP100` & `MRS` | **Downdraft #1** ($C^*=0.8815$, `CR=0.0068`) / **0.053 kg CO₂e/kWh** (−94.4% vs. ZNI, −67.6% vs. SIN; `MRS +64.6%`) |

---

## Repository Structure

```text
pineapple-leaf-chp-bess-zni/
├── README.md
├── LICENSE
├── requirements.txt
├── src/
│   ├── analisis_termico_pina_exp.py          # Air-TGA/DTG/DTA & Coats-Redfern kinetics (PQI-54)
│   ├── modelos_gasificacion_pina.py          # Cross-validated thermochemical models M1, M2, M3
│   ├── simulacion_chp_diesel_des_s1_s6.py    # 50-campaign hourly SimPy DES load & dispatch twin
│   ├── optimizacion_chp_bess_silo_q1.py      # BESS (0-300 kWh) x Silo (1-10 t) x Turn-down Pareto opt.
│   ├── analisis_tecnoeconomico_chp_zni.py    # 15-yr after-tax TEA (Law 1715/2099, FAZNI, 10k MC)
│   ├── estudio_tea_ats_bess_lifepo4.py       # Controlled ATS (G-609) + BESS (G-610) ablation (A0-A4)
│   ├── analisis_acv_recipe2016_pina_zni.py   # ISO 14040/44 ReCiPe 2016 Midpoint (H) LCA & 5k MC
│   ├── replicacion_4papers_q1_pina.py        # AHP-Entropy-TOPSIS, SHAP screening & SIN/ZNI LCA
│   ├── generar_figuras_paper_q1_en.py        # Reproduces Figs. 1-6 & Graphical Abstract (300 dpi)
│   ├── generar_fig7_paper_q1_en.py           # Reproduces Fig. 7 (ATS + BESS Ablation, 300 dpi)
│   ├── generar_fig8_paper_q1_en.py           # Reproduces Fig. 8 (MCDM, End-Use & LCA, 300 dpi)
│   ├── generar_tea_gasificacion_zni_burk_excel.py # Generates 19-sheet live Burk + MGA-DNP workbook
│   └── auditoria_exergia_y_sensibilidad_pina.py   # Szargut 2nd-Law exergy & 5-study pineapple stress test
├── models/
│   └── TEA_Gasificacion_ZNI_Burk_v1.0.xlsx   # Live 19-tab Excel model (HGE/CCE, MIRR, MGA_DNP_Social, 0 errors)
├── interactive/
│   └── modelo_interactivo_gasificacion_zni.html # Self-contained interactive CHP+BESS web simulator
├── data/
│   ├── resultados_tga_hoja_pina_exp.json
│   ├── resultados_gasificacion_pina.json
│   ├── resultados_chp_des_s1_s6.json
│   ├── resultados_opt_chp_bess_q1.json
│   ├── resultados_tea_chp_zni.json
│   ├── resultados_tea_ats_bess_lifepo4.json
│   ├── resultados_acv_recipe2016_zni.json
│   ├── resultados_replicacion_4papers_q1.json
│   ├── LCI_OpenLCA_SimaPro_Gasificacion_ZNI.csv
│   └── LCI_Brightway2_JSON_Gasificacion_ZNI.json
├── figures/
│   ├── paper_graphical_abstract_en.png
│   └── paper_fig1..8_*.png (all 300 dpi)
└── manuscript/
    ├── Manuscript_Q1_Pineapple_CHP_ZNI.tex
    ├── references_q1.bib                     # 53 Q1 references (incl. 5 empirical pineapple biomass studies 2018-2025)
    ├── Supplementary_Material_Q1_Pineapple_CHP_ZNI.docx
    └── Cover_Letter_Q1_ECM.md
```

---

## Quick Reproduction

```bash
pip install -r requirements.txt

# 1. Thermochemical models (M1-M3) & coupled pre-drying closure
python3 src/modelos_gasificacion_pina.py

# 2. Multi-objective BESS x Silo x Turn-down hourly DES optimization
python3 src/optimizacion_chp_bess_silo_q1.py

# 3. 15-year after-tax TEA (Law 1715 + FAZNI) & ATS/BESS ablation (A0-A4)
python3 src/analisis_tecnoeconomico_chp_zni.py
python3 src/estudio_tea_ats_bess_lifepo4.py

# 4. ReCiPe 2016 LCA & 4-paper cross-cutting validation (AHP-TOPSIS, SHAP, SIN vs ZNI)
python3 src/analisis_acv_recipe2016_pina_zni.py
python3 src/replicacion_4papers_q1_pina.py
```

---

## Citation

If you use this code, LCI inventories, or optimization framework in your research, please cite the accompanying manuscript (details to be updated with final DOI upon publication in *Energy Conversion and Management*).

## License

This project is released under the [MIT License](LICENSE).

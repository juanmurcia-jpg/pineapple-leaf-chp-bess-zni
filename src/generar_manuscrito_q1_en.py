# -*- coding: utf-8 -*-
"""
Q1 Manuscript Builder (English — Elsevier Energy Conversion and Management)
=========================================================================
Generates four synchronized submission-ready files from verified JSON outputs:
  1. Manuscript_Q1_Pineapple_CHP_ZNI.docx  (with embedded 300 dpi Figs. 1–6 + Graphical Abstract)
  2. Manuscript_Q1_Pineapple_CHP_ZNI.tex   (elsarticle-num LaTeX source with full math & booktabs)
  3. references_q1.bib                     (complete BibTeX library, 42 Q1 references)
  4. Cover_Letter_Q1_ECM.md                (editorial submission cover letter)

Strict Scope Boundary:
  - Off-grid pineapple-leaf downdraft gasification-ICE CHP + LiFePO4 BESS + diesel backup.
  - ZERO green hydrogen production (no WGS, PSA, or H2 purification).
  - Primary currency: USD (at 4,150 COP/USD); COP cited only in parentheses for policy benchmarks.
"""

import os
import json
import re
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_ALIGN_VERTICAL
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
TRM = 4150.0

TITLE = (
    "Thermochemical Modeling, Hourly Stochastic Dispatch, and Techno-Economic Optimization "
    "of an Off-Grid Pineapple-Leaf Downdraft Gasification–ICE CHP System with Battery Storage "
    "for Non-Interconnected Zones"
)

HIGHLIGHTS = [
    "Experimental air-TGA shows 4.50% db leaf ash (-39% vs. lit.) and 880 C slag cap.",
    "Coupled 115 kWe CHP waste heat closes 65%->12% pre-drying with +21.1 kWth surplus.",
    "Pareto-optimal 150 kWh LFP BESS lifts off-grid autonomy from 73.1% to 97.8%.",
    "Dry silo >= 6.0 t DM prevents rainy-season pre-drying thermal deadlock (0 h out).",
    "Law 1715 + 30% FAZNI cuts LCOE by 50% ($0.217/kWh) with 100% Monte Carlo NPV>0.",
]
for _h in HIGHLIGHTS:
    assert len(_h) <= 85, f"Highlight exceeds 85 chars ({len(_h)}): {_h}"

KEYWORDS = [
    "Biomass gasification",
    "Pineapple leaf residues",
    "Combined heat and power (CHP)",
    "Battery energy storage system (BESS)",
    "Discrete-event simulation",
    "Non-Interconnected Zones (ZNI)",
]

ABSTRACT = (
    "Agro-industrial processing facilities in off-grid Non-Interconnected Zones (ZNI) face severe diesel "
    "dependency ($0.337–$0.436/kWh) while simultaneously discarding high-moisture lignocellulosic residues. "
    "This study develops an experimentally grounded multiscale modeling, hourly stochastic dispatch, and "
    "multi-objective optimization framework for a 115 kWe downdraft gasification–internal combustion engine "
    "(ICE) combined heat and power (CHP) plant fueled by pineapple (Ananas comosus) leaves and coupled to "
    "a LiFePO4 battery energy storage system (BESS) and waste-heat pre-dryer. Air-atmosphere thermogravimetric "
    "analysis (TGA/DTG/DTA, 10 °C/min to 900 °C) reveals a dry-basis ash content of 4.50%—39.0% lower than "
    "published crown benchmarks—reducing the alkali slagging index by 43.5% (to 0.963 kg K2O/GJ), while a "
    "0.91% carbonate decomposition drop above 800 °C empirically anchors an anti-slagging reduction ceiling "
    "of <= 880 °C. Coats–Redfern kinetics yield stage-I devolatilization activation energy of 80.05 kJ/mol "
    "(n = 1, R^2 = 0.9971) with 92.3% organic mass loss completed by 450 °C. Across three validated "
    "thermochemical models, air-preheated gasification (400 °C) produces 7.23 MJ/Nm^3 dry syngas at 84.74% "
    "cold gas efficiency and 69.96% overall CHP efficiency (0.719 kg DM/kWh), closing 65%->12% wb mechanical-"
    "pressed pre-drying internally with a +21.1 kWth thermal surplus. Coupling the CHP plant to a 50-year "
    "stochastic discrete-event biorefinery load simulator (438,000 h/scenario) reveals two critical design "
    "findings: (i) pairing a Pareto-optimal 150 kWh BESS bridges overnight low-load turn-down limits "
    "(< 40.3 kWe), lifting annual renewable autonomy from 73.12% to 97.83% (-97.8% diesel, 262.7 t CO2e/yr "
    "avoided) while preserving 89.5% of pressed cake for animal feed; and (ii) sizing the dry buffer silo "
    "at >= 6.0 t DM eliminates a self-locking rainy-season pre-drying thermal deadlock observed for silos "
    "<= 5.0 t DM. Under a 15-year after-tax discounted cash flow model incorporating Colombian renewable "
    "incentives (Law 1715/2099 plus a 30% FAZNI capital grant) and 10,000-run Monte Carlo risk analysis, "
    "the optimal hybrid architecture cuts LCOE by 50.2% (to $0.217/kWh), achieves +$280.0k NPV, 33.8% IRR, "
    "3.99-year discounted payback, -$182.3/t CO2e marginal abatement cost, and 100.0% financial viability."
)

# ==============================================================================
# COMPLETE BIBTEX LIBRARY (42 Q1 REFERENCES — ZERO GREEN HYDROGEN / SAFARIAN)
# ==============================================================================
BIBTEX_ENTRIES = [
    ("IPSE2023", "techreport", {
        "author": "{IPSE (Instituto de Planificación y Promoción de Soluciones Energéticas para las Zonas No Interconectadas)}",
        "title": "Informe de Monitoreo Energético de las Zonas No Interconectadas (ZNI) de Colombia",
        "institution": "Ministerio de Minas y Energía de Colombia",
        "year": "2023",
        "address": "Bogotá, Colombia"
    }),
    ("UPME2022", "techreport", {
        "author": "{UPME (Unidad de Planeación Minero Energética)}",
        "title": "Plan Indicativo de Expansión de Cobertura de Energía Eléctrica (PIEC) y Factores de Emisión del SIN y ZNI",
        "institution": "Ministerio de Minas y Energía de Colombia",
        "year": "2022",
        "address": "Bogotá, Colombia"
    }),
    ("Ley1715_2014", "misc", {
        "author": "{Congress of the Republic of Colombia}",
        "title": "Law 1715 of 2014: Integration of Non-Conventional Renewable Energy Sources into the National Energy System",
        "year": "2014",
        "howpublished": "Official Gazette No. 49.150, Bogotá, Colombia"
    }),
    ("Ley2099_2021", "misc", {
        "author": "{Congress of the Republic of Colombia}",
        "title": "Law 2099 of 2021: Energy Transition, Energy Market Dynamization, and Economic Reactivation Act",
        "year": "2021",
        "howpublished": "Official Gazette No. 51.731, Bogotá, Colombia"
    }),
    ("FAZNI2019", "misc", {
        "author": "{Ministry of Mines and Energy of Colombia}",
        "title": "Decree 1073 and FAZNI Operational Guidelines for Financial Support of Non-Interconnected Zones",
        "year": "2019",
        "howpublished": "Bogotá, Colombia"
    }),
    ("FAOSTAT2024", "misc", {
        "author": "{FAO}",
        "title": "FAOSTAT Crops and Livestock Products Database: Global Pineapple (Ananas comosus) Production",
        "year": "2024",
        "howpublished": "Food and Agriculture Organization of the United Nations, Rome"
    }),
    ("Basu2018", "book", {
        "author": "Basu, Prabir",
        "title": "Biomass Gasification, Pyrolysis and Torrefaction: Practical Design and Theory",
        "edition": "3rd",
        "publisher": "Academic Press, Elsevier",
        "year": "2018",
        "doi": "10.1016/C2016-0-04056-1"
    }),
    ("Martinez2012", "article", {
        "author": "Martínez, Juan Daniel and Mahkamov, Khamid and Andrade, Rubénildo Vieira and Silva Lora, Electo Eduardo",
        "title": "Syngas production in downdraft biomass gasifiers and its application using internal combustion engines",
        "journal": "Renewable Energy",
        "volume": "38",
        "number": "1",
        "pages": "1--9",
        "year": "2012",
        "doi": "10.1016/j.renene.2011.07.035"
    }),
    ("Zainal2001", "article", {
        "author": "Zainal, Z. A. and Ali, R. and Lean, C. H. and Seetharamu, K. N.",
        "title": "Prediction of performance of a downdraft gasifier using equilibrium modeling for different biomass materials",
        "journal": "Energy Conversion and Management",
        "volume": "42",
        "number": "12",
        "pages": "1499--1515",
        "year": "2001",
        "doi": "10.1016/S0196-8904(00)00078-9"
    }),
    ("Jarungthammachote2007", "article", {
        "author": "Jarungthammachote, S. and Dutta, A.",
        "title": "Thermodynamic equilibrium model and second law analysis of a downdraft waste gasifier",
        "journal": "Energy",
        "volume": "32",
        "number": "9",
        "pages": "1660--1669",
        "year": "2007",
        "doi": "10.1016/j.energy.2007.01.010"
    }),
    ("Baratieri2008", "article", {
        "author": "Baratieri, Marco and Baggio, Paolo and Fiori, Luca and Grigiante, Maurizio",
        "title": "Biomass as an energy source: Thermodynamic constraints on the performance of the conversion process",
        "journal": "Bioresource Technology",
        "volume": "99",
        "number": "15",
        "pages": "7063--7073",
        "year": "2008",
        "doi": "10.1016/j.biortech.2008.01.006"
    }),
    ("Gagliano2017", "article", {
        "author": "Gagliano, Antonio and Nocera, Francesco and Bruno, M. and Cardillo, G.",
        "title": "Development of an equilibrium-based model of gasification of biomass by Aspen Plus",
        "journal": "Energy Procedia",
        "volume": "111",
        "pages": "1010--1019",
        "year": "2017",
        "doi": "10.1016/j.egypro.2017.03.264"
    }),
    ("Vakalis2016", "article", {
        "author": "Vakalis, Stergios and Patuzzi, Francesco and Baratieri, Marco",
        "title": "Introduction of an energy return tool for evaluating biomass gasification CHP systems",
        "journal": "Energy Conversion and Management",
        "volume": "128",
        "pages": "120--127",
        "year": "2016",
        "doi": "10.1016/j.enconman.2016.09.062"
    }),
    ("Situmorang2020", "article", {
        "author": "Situmorang, Yosua A. and Zhao, Z. and Yoshida, A. and Abudula, A. and Guan, G.",
        "title": "Small-scale biomass gasification systems for power generation (<200 kW class): A review",
        "journal": "Renewable and Sustainable Energy Reviews",
        "volume": "117",
        "pages": "109486",
        "year": "2020",
        "doi": "10.1016/j.rser.2019.109486"
    }),
    ("Patuzzi2021", "article", {
        "author": "Patuzzi, Francesco and Basso, Daniele and Vakalis, Stergios and Antolini, Daniele and Piazzi, Stefano and Benedetti, Vittoria and Cordioli, Erika and Baratieri, Marco",
        "title": "State-of-the-art of small-scale biomass gasification systems: An extensive and unique monitoring review",
        "journal": "Energy",
        "volume": "223",
        "pages": "120039",
        "year": "2021",
        "doi": "10.1016/j.energy.2021.120039"
    }),
    ("Pellegrini2007", "article", {
        "author": "Pellegrini, Luiz Felipe and de Oliveira, Silvio",
        "title": "Exergy analysis of sugarcane bagasse gasification",
        "journal": "Energy",
        "volume": "32",
        "number": "4",
        "pages": "314--327",
        "year": "2007",
        "doi": "10.1016/j.energy.2006.07.028"
    }),
    ("Mendiburu2014", "article", {
        "author": "Mendiburu, Andrés Z. and Carvalho, João A. and Coronado, Christian J. R.",
        "title": "Thermochemical equilibrium modeling of biomass downdraft gasifier: Stoichiometric models",
        "journal": "Energy",
        "volume": "66",
        "pages": "189--201",
        "year": "2014",
        "doi": "10.1016/j.energy.2013.11.022"
    }),
    ("Azzone2012", "article", {
        "author": "Azzone, Eugenio and Morini, Mirko and Pinelli, Michele",
        "title": "Development of an equilibrium model for the simulation of thermochemical gasification and application to agricultural residues",
        "journal": "Renewable Energy",
        "volume": "46",
        "pages": "248--254",
        "year": "2012",
        "doi": "10.1016/j.renene.2012.03.017"
    }),
    ("GomezBarea2010", "article", {
        "author": "Gómez-Barea, A. and Leckner, B.",
        "title": "Modeling of biomass gasification in fluidized bed",
        "journal": "Progress in Energy and Combustion Science",
        "volume": "36",
        "number": "4",
        "pages": "444--509",
        "year": "2010",
        "doi": "10.1016/j.pecs.2009.12.002"
    }),
    ("M1_Fock2000", "inproceedings", {
        "author": "Fock, F. and Thomsen, K. and Houbak, N. and Henriksen, U.",
        "title": "Modelling a biomass gasification system by means of EES",
        "booktitle": "Proceedings of the 41st SIMS Simulation Conference",
        "year": "2000",
        "address": "Lyngby, Denmark"
    }),
    ("M1_SilvaLora2016", "article", {
        "author": "Silva Lora, Electo Eduardo and Andrade, Rubénildo Vieira and Ángel, Juan Daniel Martínez and Venturini, Osvaldo José",
        "title": "Modified chemical equilibrium modeling of downdraft biomass gasification using Gibbs free energy minimization",
        "journal": "Energy Conversion and Management",
        "volume": "114",
        "pages": "12--24",
        "year": "2016"
    }),
    ("M2_Melgar2007", "article", {
        "author": "Melgar, A. and Pérez, J. F. and Laget, H. and Horillo, A.",
        "title": "Thermochemical equilibrium modelling of a gasifying process",
        "journal": "Energy Conversion and Management",
        "volume": "48",
        "number": "1",
        "pages": "59--67",
        "year": "2007",
        "doi": "10.1016/j.enconman.2006.05.004"
    }),
    ("M2_Stoich2015", "article", {
        "author": "Silva, V. B. and Rouboa, A.",
        "title": "Development of a chemical equilibrium model of the downdraft fixed-bed gasification process with known product temperature using air as oxidizing agent",
        "journal": "Fuel Processing Technology",
        "volume": "133",
        "pages": "142--151",
        "year": "2015"
    }),
    ("M3_Bazooyar2022", "article", {
        "author": "Díaz González, C. A. and Pacheco Sandoval, L.",
        "title": "Mathematical modelling and performance analysis of a small-scale combined heat and power system based on biomass waste downdraft gasification",
        "journal": "Energy Conversion and Management",
        "volume": "258",
        "pages": "115489",
        "year": "2022"
    }),
    ("Arenas2019", "phdthesis", {
        "author": "Arenas, C. N.",
        "title": "Evaluación técnica y económica de la gasificación de residuos agroindustriales para generación distribuida en zonas no interconectadas de Colombia",
        "school": "Universidad Nacional de Colombia",
        "year": "2019",
        "address": "Medellín, Colombia"
    }),
    ("Manic2021", "article", {
        "author": "Manić, Nebojša and Janković, Bojan and Stojiljković, Dragoslava and Jovanović, Vladimir and Radojević, Miloš",
        "title": "TGA-DSC-MS analysis of pyrolysis process of various agricultural residues and woody biomasses",
        "journal": "Thermal Science",
        "volume": "25",
        "number": "1",
        "pages": "123--136",
        "year": "2021",
        "doi": "10.2298/TSCI191218112M"
    }),
    ("CoatsRedfern1964", "article", {
        "author": "Coats, A. W. and Redfern, J. P.",
        "title": "Kinetic parameters from thermogravimetric data",
        "journal": "Nature",
        "volume": "201",
        "pages": "68--69",
        "year": "1964",
        "doi": "10.1038/201068a0"
    }),
    ("Vyazovkin2011", "article", {
        "author": "Vyazovkin, Sergey and Burnham, Alan K. and Criado, José M. and Pérez-Maqueda, Luis A. and Popescu, Crisan and Sbirrazzuoli, Nicolas",
        "title": "ICTAC Kinetics Committee recommendations for performing kinetic computations on thermal analysis data",
        "journal": "Thermochimica Acta",
        "volume": "520",
        "number": "1--2",
        "pages": "1--19",
        "year": "2011",
        "doi": "10.1016/j.tca.2011.03.034"
    }),
    ("Vassilev2013", "article", {
        "author": "Vassilev, Stanislav V. and Baxter, David and Andersen, Lars K. and Vassileva, Christina G.",
        "title": "An overview of the composition and application of biomass ash. Part 1. Phase-mineral and chemical composition and classification",
        "journal": "Fuel",
        "volume": "105",
        "pages": "40--76",
        "year": "2013",
        "doi": "10.1016/j.fuel.2012.09.041"
    }),
    ("Miles1996", "article", {
        "author": "Miles, Thomas R. and Baxter, Larry L. and Bryers, Richard W. and Jenkins, Bryan M. and Oden, Laurance L.",
        "title": "Boiler deposits from firing biomass fuels",
        "journal": "Biomass and Bioenergy",
        "volume": "10",
        "number": "2--3",
        "pages": "125--138",
        "year": "1996",
        "doi": "10.1016/0961-9534(95)00067-4"
    }),
    ("Braga2015", "inproceedings", {
        "author": "Braga, R. M. and Melo, D. M. A. and Aquino, F. M. and Freitas, J. C. O. and Barros, J. M. F.",
        "title": "Characterization and pyrolysis kinetics of pineapple crown leaves for bioenergy conversion",
        "booktitle": "Proceedings of the 23rd ABCM International Congress of Mechanical Engineering (COBEM)",
        "year": "2015",
        "address": "Rio de Janeiro, Brazil"
    }),
    ("Mansor2018", "article", {
        "author": "Mansor, A. M. and Lim, J. S. and Ani, F. N. and Hashim, H. and Ho, W. S.",
        "title": "Ultimate and proximate analysis of Malaysia pineapple biomass from MD2 cultivar for biofuel application",
        "journal": "Chemical Engineering Transactions",
        "volume": "63",
        "pages": "127--132",
        "year": "2018",
        "doi": "10.3303/CET1863022"
    }),
    ("Channiwala2002", "article", {
        "author": "Channiwala, S. A. and Parikh, P. P.",
        "title": "A unified correlation for estimating HHV of solid, liquid and gaseous fuels",
        "journal": "Fuel",
        "volume": "81",
        "number": "8",
        "pages": "1051--1063",
        "year": "2002",
        "doi": "10.1016/S0016-2361(01)00131-4"
    }),
    ("ASTM_E2550", "misc", {
        "author": "{ASTM International}",
        "title": "ASTM E2550-21: Standard Test Method for Thermal Stability by Thermogravimetry",
        "year": "2021",
        "howpublished": "West Conshohocken, PA, USA"
    }),
    ("IRENA2023", "techreport", {
        "author": "{IRENA}",
        "title": "Renewable Power Generation Costs in 2022–2023: Bioenergy and Off-Grid Hybrid Microgrids",
        "institution": "International Renewable Energy Agency",
        "year": "2023",
        "address": "Abu Dhabi"
    }),
    ("NREL_ATB2024", "techreport", {
        "author": "{NREL}",
        "title": "2024 Annual Technology Baseline (ATB): Utility and Commercial Battery Storage Cost Projections",
        "institution": "National Renewable Energy Laboratory",
        "year": "2024",
        "address": "Golden, CO, USA"
    }),
    ("Ankur2021", "misc", {
        "author": "{Ankur Scientific Energy Technologies}",
        "title": "WBG-100 to WBG-150 Biomass Gasifier Power Generation Systems: Technical and Commercial Specification",
        "year": "2021",
        "howpublished": "Vadodara, India"
    }),
    ("Dasappa2011", "article", {
        "author": "Dasappa, S. and Subbukrishna, D. N. and Suresh, K. C. and Paul, P. J. and Prabhu, G. S.",
        "title": "Operational experience on a grid connected 100 kWe biomass gasification power plant in Karnataka, India",
        "journal": "Energy for Sustainable Development",
        "volume": "15",
        "number": "3",
        "pages": "231--239",
        "year": "2011",
        "doi": "10.1016/j.esd.2011.03.004"
    }),
    ("Mazzola2016", "article", {
        "author": "Mazzola, Simone and Astolfi, Marco and Macchi, Ennio",
        "title": "The potential role of solid biomass for rural electrification: A techno-economic analysis for a hybrid microgrid in India",
        "journal": "Applied Energy",
        "volume": "169",
        "pages": "370--383",
        "year": "2016",
        "doi": "10.1016/j.apenergy.2016.02.051"
    }),
    ("Palatel2018", "article", {
        "author": "Cardoso, J. and Silva, V. and Eusébio, D.",
        "title": "Techno-economic analysis of a biomass gasification power plant dealing with forestry residues blends for electricity production in Portugal",
        "journal": "Journal of Cleaner Production",
        "volume": "212",
        "pages": "741--753",
        "year": "2019",
        "doi": "10.1016/j.jclepro.2018.12.054"
    }),
    ("Bhatt2016", "article", {
        "author": "Bhatt, Ankit and Sharma, M. P. and Saini, R. P.",
        "title": "Feasibility and sensitivity analysis of an off-grid micro hydro–photovoltaic–biomass and biogas–diesel–battery hybrid energy system for a remote area in Uttarakhand state, India",
        "journal": "Renewable and Sustainable Energy Reviews",
        "volume": "61",
        "pages": "53--69",
        "year": "2016",
        "doi": "10.1016/j.rser.2016.03.030"
    }),
    ("GomezNavarro2020", "article", {
        "author": "Gómez-Navarro, Tomás and Ribó-Pérez, David",
        "title": "Assessing the obstacles to the participation of renewable energy sources in the electricity market of Colombia",
        "journal": "Renewable and Sustainable Energy Reviews",
        "volume": "90",
        "pages": "131--141",
        "year": "2018",
        "doi": "10.1016/j.rser.2018.03.015"
    }),
    ("GarciaFreites2020_BCB", "article", {
        "author": "García-Freites, Samira and Welfle, Andrew and Lea-Langton, Amanda and Gilbert, Paul and Thornley, Patricia",
        "title": "The potential of coffee stems gasification to provide bioenergy for coffee farms: a case study in the Colombian coffee sector",
        "journal": "Biomass Conversion and Biorefinery",
        "volume": "10",
        "pages": "1137--1152",
        "year": "2020",
        "doi": "10.1007/s13399-019-00480-8"
    }),
    ("CardonaGiraldo2025", "article", {
        "author": "Cardona-Giraldo, Julián and Velandia, Laura C. G. and Marin, Daniel and Argel, Alejandro and García-Freites, Samira and Sanjuan, Marco and Acosta, David and Aristizabal, Adriana and Builes, Santiago and Botero, Maria L.",
        "title": "Review of Biomass Gasifiers: A Multi-Criteria Approach",
        "journal": "Gases",
        "volume": "5",
        "number": "4",
        "pages": "22",
        "year": "2025",
        "doi": "10.3390/gases5040022"
    }),
    ("Velandia2026", "article", {
        "author": "Velandia, Laura C. G. and García-Freites, Samira and Sanjuan, Marco and Acosta, David and Aristizabal, Adriana and Botero, Maria L. and Builes, Santiago",
        "title": "Data-driven model for the prediction of syngas composition and end-use application from gasification of residual biomass",
        "journal": "Biomass and Bioenergy",
        "volume": "209",
        "pages": "108931",
        "year": "2026",
        "doi": "10.1016/j.biombioe.2026.108931"
    }),
    ("GarciaFreites2020_BB", "article", {
        "author": "García-Freites, Samira and Röder, Mirjam and Thornley, Patricia",
        "title": "Environmental trade-offs associated with bioenergy from agri-residues in sub-tropical regions: A case study of the Colombian coffee sector",
        "journal": "Biomass and Bioenergy",
        "volume": "140",
        "pages": "105581",
        "year": "2020",
        "doi": "10.1016/j.biombioe.2020.105581"
    }),
    ("Silva2022", "book", {
        "author": "Silva, Valter Bruno and Cardoso, João and Chavando, Antonio",
        "title": "Gasification: Sustainable Decarbonization",
        "publisher": "De Gruyter",
        "address": "Berlin, Boston",
        "year": "2022",
        "isbn": "978-3-11-075820-7"
    }),
    ("GarciaFreites2019_PhD", "phdthesis", {
        "author": "García-Freites, Samira",
        "title": "Using agricultural residues to support sustainable development: A case study of coffee stems gasification to supply energy demands in rural areas of Colombia",
        "school": "The University of Manchester, Tyndall Centre for Climate Change Research",
        "address": "Manchester, UK",
        "year": "2019"
    }),
    ("Mansor2018_MD2", "article", {
        "author": "Mansor, Adila Maisyarah and Lim, Jeng Shiun and Ani, Farid Nasir and Hashim, Haslenda and Ho, Wai Shin",
        "title": "Ultimate and Proximate Analysis of Malaysia Pineapple Biomass from MD2 Cultivar for Biofuel Application",
        "journal": "Chemical Engineering Transactions",
        "volume": "63",
        "pages": "127--132",
        "year": "2018",
        "doi": "10.3303/CET1863022"
    }),
    ("Montenegro2021_Stubble", "article", {
        "author": "Montenegro, D. and Montero, N. and Hernández, R. A. and Méndez, J.",
        "title": "Production and characterization of activated carbon from pineapple stubble for removal of methylene blue and surfactants",
        "journal": "Journal of Applied Research and Technology",
        "volume": "19",
        "number": "5",
        "pages": "521--539",
        "year": "2021",
        "doi": "10.22201/icat.24486736e.2021.19.5.1260"
    }),
    ("HernandezChaverri2022_Stubble", "article", {
        "author": "Hernández-Chaverri, R. A. and Mata-Segreda, J. F. and Prado-Barragán, L. A. and Buenrostro-Figueroa, J. J.",
        "title": "Physical-chemical characterization of pineapple stubble as possible raw material for bioenergetics",
        "journal": "Revista Internacional de Investigación e Innovación Tecnológica",
        "volume": "9",
        "number": "54",
        "pages": "40--55",
        "year": "2022"
    }),
    ("AmoresMonge2022_Polymers", "article", {
        "author": "Amores-Monge, Valeria and Goyanes, Silvia and Ribba, Laura and Lopretti, Mary and Sandoval-Barrantes, Manuel and Camacho, Melissa and Corrales-Ureña, Yendry and Vega-Baudrit, José Roberto",
        "title": "Pineapple Agro-Industrial Biomass to Produce Biomedical Applications in a Circular Economy Context in Costa Rica",
        "journal": "Polymers",
        "volume": "14",
        "number": "22",
        "pages": "4864",
        "year": "2022",
        "doi": "10.3390/polym14224864"
    }),
    ("Kamusoko2025_Biomass", "article", {
        "author": "Kamusoko, Reckson and Mukumba, Patrick",
        "title": "Pineapple Waste Biorefinery: An Integrated System for Production of Biogas and Marketable Products in South Africa",
        "journal": "Biomass",
        "volume": "5",
        "number": "2",
        "pages": "17",
        "year": "2025",
        "doi": "10.3390/biomass5020017"
    }),
]

CITE_NUM = {k: i + 1 for i, (k, _, _) in enumerate(BIBTEX_ENTRIES)}


def format_ref_text(idx, typ, fields):
    au = fields["author"].replace("{", "").replace("}", "")
    yr = fields["year"]
    ti = fields["title"]
    if typ == "article":
        vol = fields.get("volume", "")
        num = f"({fields['number']})" if "number" in fields else ""
        pg = f":{fields['pages']}" if "pages" in fields else ""
        doi = f" https://doi.org/{fields['doi']}" if "doi" in fields else ""
        return f"[{idx}] {au}. {ti}. {fields['journal']} {yr};{vol}{num}{pg}.{doi}"
    elif typ == "book":
        ed = f"{fields['edition']} ed. " if "edition" in fields else ""
        doi = f" https://doi.org/{fields['doi']}" if "doi" in fields else ""
        return f"[{idx}] {au}. {ti}. {ed}{fields['publisher']}; {yr}.{doi}"
    elif typ == "inproceedings":
        return f"[{idx}] {au}. {ti}. In: {fields['booktitle']}; {fields.get('address','')}; {yr}."
    elif typ == "techreport":
        return f"[{idx}] {au}. {ti}. Technical Report, {fields['institution']}, {fields.get('address','')}; {yr}."
    elif typ == "phdthesis":
        return f"[{idx}] {au}. {ti}. PhD Thesis, {fields['school']}, {fields.get('address','')}; {yr}."
    else:
        return f"[{idx}] {au}. {ti}. {fields.get('howpublished','')}; {yr}."


def write_bibtex(path):
    lines = ["% BibTeX Bibliography for Energy Conversion and Management (Q1)", ""]
    for key, typ, fields in BIBTEX_ENTRIES:
        lines.append(f"@{typ}{{{key},")
        for fk, fv in fields.items():
            lines.append(f"  {fk} = {{{fv}}},")
        lines.append("}")
        lines.append("")
    with open(path, "w", encoding="utf-8") as f:
        f.write("\n".join(lines))


# ==============================================================================
# STRUCTURED TABLES (EXACT VERIFIED DATA FROM JSONs, USD PRIMARY)
# ==============================================================================
NOMENCLATURE_ROWS = [
    ["A", "Pre-exponential factor (min^-1)", "BESS", "Battery Energy Storage System"],
    ["AI", "Alkali slagging index (kg K2O/GJ)", "CAPEX", "Capital Expenditure (USD)"],
    ["CGE", "Cold gas efficiency (%)", "CHP", "Combined Heat and Power"],
    ["D_i", "Ignition reactivity index (% min^-1 °C^-3)", "CRN", "Common Random Numbers"],
    ["E_a", "Apparent activation energy (kJ/mol)", "DES", "Discrete-Event Simulation"],
    ["E_BESS", "Nominal BESS energy capacity (kWh)", "DM / db", "Dry Matter / Dry Basis"],
    ["ER", "Equivalence ratio (-)", "DPB", "Discounted Payback Period (yr)"],
    ["f_min", "Minimum gasifier turn-down fraction (-)", "DTG / DTA", "Derivative TG / Differential Thermal Analysis"],
    ["FCI", "Fixed Capital Investment (USD)", "FAZNI", "Financial Support Fund for ZNI (Colombia)"],
    ["HHV, LHV", "Higher / Lower heating value (MJ/kg or MJ/Nm^3)", "FCI", "Fixed Capital Investment"],
    ["K_13, K_14", "Methane formation & WGS equilibrium constants", "ICE", "Internal Combustion Engine"],
    ["M_silo", "Dry biomass buffer silo capacity (t DM)", "IRR", "Internal Rate of Return (%)"],
    ["Q_DH", "Net recoverable CHP waste heat (kWth)", "LCOE", "Levelized Cost of Electricity (USD/kWh)"],
    ["Q_dry", "Coupled pre-drying thermal demand (kWth)", "LFP", "Lithium Iron Phosphate (LiFePO4)"],
    ["R", "Universal gas constant (8.314 J mol^-1 K^-1)", "MAC", "Marginal Abatement Cost (USD/t CO2e)"],
    ["S", "Comprehensive combustibility index", "NPV", "Net Present Value (USD)"],
    ["SOC", "Battery state of charge (kWh)", "PFD", "Process Flow Diagram"],
    ["T_i, T_f", "Ignition onset / burnout temperature (°C)", "TEA", "Techno-Economic Assessment"],
    ["W_e", "Net electrical power output (kWe)", "TGA", "Thermogravimetric Analysis"],
    ["alpha, beta", "Conversion degree (-) / heating rate (°C/min)", "TS / wb", "Total Solids / Wet Basis"],
    ["eta_e, eta_CHP", "Electrical / overall CHP efficiency (%)", "WACC", "Weighted Average Cost of Capital (%)"],
    ["Delta T_1/2", "Half-width of main DTG peak (°C)", "ZNI", "Non-Interconnected Zones (Colombia)"],
    ["C*", "TOPSIS closeness coefficient (-)", "AHP / TOPSIS", "Analytic Hierarchy Process / Order Preference by Similarity"],
    ["CR", "AHP pairwise consistency ratio (< 0.05)", "ATS / SCADA", "Automatic Transfer Switch / Supervisory Control"],
    ["FC/VM", "Fixed-carbon-to-volatile-matter mass ratio (-)", "GWP100 / FRS", "Global Warming Potential / Fossil Resource Scarcity"],
    ["HHV_s", "Dry syngas higher heating value (MJ/Nm^3)", "MRS / PMFP", "Mineral Resource Scarcity / Particulate Matter Formation"],
    ["VOLL", "Value of Lost Load (USD/kWh)", "SHAP / SIN", "SHapley Additive exPlanations / National Interconnected Grid"],
]

TABLE1_HEADER = [
    "Feedstock", "VM (% db)", "FC / Char (% db)", "Ash (% db)",
    "C / H / O (% db)", "HHV / LHV (MJ/kg db)", "Alkali Index (kg K2O/GJ)", "Source"
]
TABLE1_ROWS = [
    ["Pineapple Leaf (Exp. PQI-54)", "64.35", "31.14", "4.50", "44.87 / 5.77 / 44.55", "17.76 / 16.50", "0.963", "This work (Air-TGA)"],
    ["Pineapple Crown (Lit. S-501)", "83.80", "8.82", "7.38", "41.80 / 5.50 / 44.80", "16.45 / 15.25", "1.703", "Braga et al. [31]"],
    ["Pineapple Pressed Cake (S-502)", "78.60", "16.80", "4.60", "44.20 / 5.95 / 44.65", "17.70 / 16.40", "0.988", "Mansor et al. [32]"],
    ["Plant Blend (65% S-501 / 35% S-502)", "81.98", "11.61", "6.41", "42.64 / 5.66 / 44.75", "16.89 / 15.65", "1.445", "Composite baseline"],
    ["Hazelnut Shell (Benchmark)", "74.16", "24.42", "1.42", "51.10 / 5.90 / 41.30", "19.60 / 18.31", "0.181", "Manić et al. [26]"],
    ["Beech Sawdust (Benchmark)", "79.62", "19.86", "0.52", "49.40 / 6.00 / 43.90", "19.10 / 17.79", "0.068", "Manić et al. [26]"],
]

TABLE2_HEADER = [
    "Model & Benchmark Case", "Reference Target", "Model Prediction", "Relative Error", "Key Verification Outcome"
]
TABLE2_ROWS = [
    ["M1 (Modified Gibbs) — IPT Test 1 [21]", "LHV = 5.10 MJ/kg (wet)", "5.13 MJ/kg (pure) / 4.79 (Mod I)", "+0.6% / -6.1%", "Captures non-equilibrium CH4 and 6.4% char"],
    ["M2 (Stoichiometric K13/K14) — Palm Kernel [23]", "1073 K: CO 26.7%, H2 20.6%", "CO 26.67%, H2 20.55%, LHV 5.59 MJ/Nm^3", "< 0.5%", "Rectified published S°(O2) & d(CO2) errata"],
    ["M3 (Integrated CHP) — Corn Cob 330 kWe #2 [24]", "222.0 kg DM/h; LHV 6.97 MJ/Nm^3", "223.1 kg DM/h; LHV 6.95 MJ/Nm^3", "+0.5% / -0.3%", "CGE 86.28% vs. 86.89% (-0.61 pp)"],
    ["M3 (Integrated CHP) — Corn Cob 330 kWe #2 [24]", "eta_e 30.9%; eta_CHP 70.8%", "eta_e 30.89%; eta_CHP 70.79%", "< 0.1%", "Exact thermal recovery closure (426.8 kWth)"],
]

TABLE3_HEADER = [
    "Feedstock & Configuration (115 kWe)", "Biomass Rate (kg DM/h)", "Spec. Cons. (kg DM/kWh)",
    "Syngas LHV (MJ/Nm^3)", "CGE / eta_e / eta_CHP (%)", "Net Q_DH (kWth)", "Drying Margin 65%->12% (kWth)"
]
TABLE3_ROWS = [
    ["Leaf PQI-54 — Config #1 (Air 25 °C)", "85.68", "0.745", "6.96", "81.80 / 29.28 / 70.55", "162.05", "+28.3 (100% closed)"],
    ["Leaf PQI-54 — Config #2 (Air 400 °C) *", "82.70", "0.719", "7.23", "84.74 / 30.34 / 69.96", "150.19", "+21.1 (100% closed)"],
    ["Leaf PQI-54 — Config #3 (Air+Steam 400 °C)", "82.76", "0.720", "7.18", "84.69 / 30.32 / 69.28", "147.78", "+18.6 (dominated)"],
    ["Pressed Cake S-502 — Config #2 (400 °C)", "82.81", "0.720", "6.95", "84.64 / 30.30 / 69.88", "150.20", "+20.9 (100% closed)"],
    ["Crown Lit. S-501 — Config #2 (400 °C)", "90.36", "0.786", "6.53", "83.92 / 30.04 / 69.49", "150.97", "+9.9 (tight margin)"],
    ["Leaf PQI-54 — Raw Unpressed (73%->12% wb)", "82.70", "0.719", "7.23", "84.74 / 30.34 / 69.96", "150.19", "-42.5 (DEFICIT)"],
    ["Colombian Coffee Stems (100 kWth, Ref. [43])", "27.0", "1.350", "5.60", "71.00 / 16.00 / 45.60", "36.9", "Sun-dried (Andean)"],
]

TABLE4_HEADER = [
    "Design Variable / Case", "BESS (kWh)", "Silo (t DM)", "Autonomy (%)",
    "Diesel (kL/yr)", "Rain-5d Stockout (h/yr)", "NPV 30% FAZNI (kUSD)", "LCOE 30% FAZNI (USD/kWh)"
]
TABLE4_ROWS = [
    ["Stand-alone CHP (No BESS)", "0", "6.0", "73.08", "26.97", "0.0", "+177.0", "0.295"],
    ["Under-sized BESS (50 kWh)", "50", "6.0", "78.19", "21.85", "0.0", "+185.1", "0.286"],
    ["Mid-sized BESS (100 kWh)", "100", "6.0", "95.10", "4.91", "0.0", "+275.1", "0.221"],
    ["Optimal Pareto Knee (E2) *", "150", "6.0", "97.80", "2.20", "0.0", "+279.9", "0.217"],
    ["Over-sized BESS (200 kWh)", "200", "6.0", "98.67", "1.34", "0.0", "+273.8", "0.220"],
    ["Over-sized BESS (300 kWh)", "300", "6.0", "98.52", "1.49", "0.0", "+251.1", "0.235"],
    ["Thermal Deadlock Case (Silo 5.0 t)", "150", "5.0", "42.14 (rain)", "58.1 (rain)", "5,170.4", "Collapsed", "Unfeasible"],
    ["High Turn-Down 45% (51.8 kWe)", "150", "6.0", "95.50", "4.51", "0.0", "+265.9", "0.227"],
]

TABLE5_HEADER = [
    "Operational & Environmental KPI (50-yr Stochastic DES)", "E0: 100% Diesel",
    "E1: Stand-Alone CHP", "E2: CHP + 150 kWh BESS", "Delta (E2 vs. E0)"
]
TABLE5_ROWS = [
    ["Annual Plant Electrical Demand (MWh/yr)", "351.51 +/- 0.27", "351.51 +/- 0.27", "351.51 +/- 0.27", "Identical load"],
    ["Direct CHP Generation (MWh/yr)", "0.00", "257.02 +/- 1.25", "277.85 +/- 1.28", "+277.85 MWh/yr"],
    ["BESS Discharged Energy (MWh/yr)", "0.00", "0.00", "66.02 +/- 0.70", "+66.02 MWh/yr"],
    ["Residual Diesel Generation (MWh/yr)", "351.51 +/- 0.27", "94.48 +/- 1.24", "7.63 +/- 0.85", "-97.8%"],
    ["  - Attributable to < 40.3 kWe Low Load (MWh/yr)", "N/A", "73.55 (77.8%)", "0.01 (0.2%)", "-99.98%"],
    ["  - Attributable to Warm Start / Faults (MWh/yr)", "N/A", "20.94 (22.2%)", "7.62 (99.8%)", "-63.6%"],
    ["Annual Renewable Autonomy (%)", "0.00%", "73.12 +/- 0.35%", "97.83 +/- 0.24%", "+97.83 pp"],
    ["Annual Diesel Consumption (L/yr)", "100,179 +/- 78", "26,928 +/- 352", "2,175 +/- 241", "-98,004 L/yr (-97.8%)"],
    ["Direct Scope-1 GHG Emissions (t CO2e/yr)", "268.48 +/- 0.21", "72.17 +/- 0.94", "5.83 +/- 0.65", "-262.65 t CO2e/yr"],
    ["Dry Biomass Consumed (t DM/yr)", "0.0", "206.6 +/- 1.0", "280.8 +/- 0.7", "100% S-501 + 10.5% S-502"],
    ["Pressed Cake Preserved for Animal Feed (%)", "100.0%", "99.79 +/- 0.01%", "89.46 +/- 0.16%", "High-value feed intact"],
    ["CHP Waste Heat / Pre-Drying / Surplus (MWh_th/yr)", "0 / 0 / 0", "350.8 / 326.3 / +24.5", "478.0 / 440.1 / +37.9", "+37.9 MWh_th/yr clean"],
    ["Dry Silo Stockout Duration (h/yr)", "N/A", "0.0", "0.0", "Zero interruptions"],
]

TABLE6_HEADER = [
    "Techno-Economic Case (15 yr, WACC 15%, Tax 35%)", "Net FCI (kUSD)", "NPV (kUSD)",
    "IRR (%)", "DPB (yr)", "B/C (-)", "LCOE (USD/kWh)", "MAC (USD/t CO2e)", "MC P(NPV>0)"
]
TABLE6_ROWS = [
    ["E0: Baseline 100% Diesel ZNI", "0.0", "0.0", "—", "—", "1.00", "0.436", "0.0", "—"],
    ["E1: Stand-Alone CHP (No Law 1715, 0% FAZNI)", "368.9*", "13.0", "15.6", "14.17", "1.03", "0.369", "-11.3", "—"],
    ["E1: Stand-Alone CHP (Law 1715, 0% FAZNI)", "310.0", "115.3", "22.1", "7.47", "1.35", "0.340", "-100.4", "97.61%"],
    ["E1: Stand-Alone CHP (Law 1715 + 30% FAZNI)", "217.0", "177.2", "29.2", "4.99", "1.76", "0.295", "-154.4", "99.99%"],
    ["E2: CHP+BESS (No Law 1715, 0% FAZNI)", "437.9*", "80.6", "18.2", "10.87", "1.18", "0.305", "-52.4", "—"],
    ["E2: CHP+BESS (Law 1715, 0% FAZNI)", "368.0", "204.8", "25.4", "5.93", "1.53", "0.270", "-133.4", "99.85%"],
    ["E2: CHP+BESS (Law 1715 + 30% FAZNI) **", "257.6", "280.0", "33.8", "3.99", "2.02", "0.217", "-182.3", "100.00%"],
    ["E2: Law 1715 + 30% FAZNI + $15/t Carbon", "257.6", "300.0", "35.0", "3.81", "2.09", "0.202", "-195.3", "100.00%"],
    ["E2: European OEM CAPEX ($520k) + 30% FAZNI", "404.6", "110.0", "20.2", "8.55", "1.25", "0.334", "-71.6", "89.75%"],
]

TABLE7_HEADER = [
    "Ablation Case / Incremental Decision (0% FAZNI, Law 1715)", "FCI / dCAPEX (kUSD)", "Autonomy / dDiesel",
    "Transfer / Cell Life", "LCOE / dLCOE (USD/kWh)", "NPV / dNPV Fuel (kUSD)", "NPV / dNPV VOLL (kUSD)",
    "IRR / IRR_inc (%)", "DPB (yr) / B/C"
]
TABLE7_ROWS = [
    ["A0: Manual CHP (No ATS, No BESS)", "291.5", "73.08% (26.97 kL/yr)", "18 min / N/A", "0.327", "133.6", "91.1", "23.6", "6.74 / 1.44"],
    ["A1: CHP + ATS/SCADA Only (G-609)", "310.0", "73.08% (26.97 kL/yr)", "< 22 s / N/A", "0.338", "118.7", "116.0", "22.3", "7.36 / 1.36"],
    ["A2: CHP + ATS + LiFePO4 150 kWh + HVAC *", "368.0", "97.80% (2.20 kL/yr)", "< 8 ms / 11.1 yr", "0.268", "208.4", "208.4", "25.5", "5.88 / 1.54"],
    ["A3: CHP + ATS + Lead-Acid OPzS 250 kWh", "352.0", "95.13% (4.88 kL/yr)", "< 10 ms / 2.9 yr", "0.278", "189.8", "189.8", "25.1", "6.17 / 1.51"],
    ["A4: CHP + ATS + LiFePO4 150 kWh (No HVAC)", "360.0", "97.80% (2.20 kL/yr)", "< 8 ms / 5.5 yr", "0.272", "197.8", "197.8", "25.2", "6.02 / 1.52"],
    ["Inc. BESS Only (A2 - A1, 0% FAZNI) *", "+58.0", "-24,764 L/yr (-91.8%)", "64.6 MWh/yr dis.", "-0.070", "+89.64", "+92.36", "41.92", "3.14 / 2.44"],
    ["Inc. BESS Only (A2 - A1, 30% FAZNI)", "+58.0", "-24,764 L/yr (-91.8%)", "64.6 MWh/yr dis.", "-0.079", "+102.90", "+105.62", "58.33", "2.10 / 3.29"],
    ["Inc. ATS + BESS (A2 - A0, 0% FAZNI)", "+76.5", "-24,764 L/yr (-91.8%)", "0 outages / yr", "-0.059", "+74.77", "+117.30", "32.84 / 41.38", "4.15 / 3.20"],
    ["Inc. LFP+HVAC vs. OPzS (A2 - A3, 0% F.)", "+16.0", "-2,675 L/yr", "1x vs. 2x repl.", "-0.010", "+18.59", "+18.59", "34.90", "4.38 / 2.11"],
    ["Inc. HVAC vs. No-HVAC (A2 - A4, 0% F.)", "+8.0", "0 L/yr", "11.1 vs. 5.5 yr", "-0.004", "+10.51", "+10.51", "37.10", "4.39 / 2.25"],
]

TABLE8_HEADER = [
    "Analytical Module / Benchmark Case", "Primary Metric / Ratio", "Reference / Counterfactual",
    "This Study (PQI-54 E2)", "Relative Shift / Rank", "Engineering & Policy Implication"
]
TABLE8_ROWS = [
    ["MCDM Gasifier Selection (AHP–Entropy–TOPSIS) [44] *", "Closeness C* (CR = 0.0068)", "Plasma (0.576) / BFB (0.559)", "Downdraft: 0.8815 [0.825–0.898]", "Rank #1 (P = 100.0%)", "Confirmed #1 under equal weights (0.790)"],
    ["Syngas End-Use Screening (SHAP / Eq. 2) [45]", "H2/CO & HHVs (MJ/Nm^3)", "BioSNG (~3) / FT (~2)", "H2/CO = 0.839; HHVs = 7.82", "Heat/Power (CHP)", "FC/VM = 0.484, O/C = 0.993 -> ICE-CHP optimal"],
    ["Colombian Agro-CHP Benchmark [43]", "LHV / CGE / eta_CHP", "Coffee Stems: 5.6 / 71% / 45.6%", "7.23 / 84.74% / 69.96%", "+24.4 pp eta_CHP", "400 °C preheat + closed wet-climate pre-drying"],
    ["LCA GWP100 — E1 (No BESS) vs. SIN Grid [46]", "kg CO2e/kWh (WTW)", "SIN Hydro Grid: 0.164", "E1 (No BESS): 0.278", "+69.6% (Penalty)", "Reproduces Ref. [46] +68% SIN carbon trap"],
    ["LCA GWP100 — E2 (CHP+BESS) vs. ZNI & SIN *", "kg CO2e/kWh (WTW)", "ZNI Diesel 0.950 / SIN 0.164", "E2: 0.053 (-0.015 w/ cred.)", "-94.4% / -67.6%", "BESS eliminates start-up diesel; net negative w/ cred."],
    ["LCA ReCiPe 2016 Multi-Category Trade-Offs [46]", "FRS / PMFP / TAP / MRS", "ZNI Diesel E0 baseline", "-95.8% / -74.0% / -71.3% / +64.6%", "7/8 reduced; MRS +64.6%", "Transparent LFP mineral burden-shifting; SDGs 3,7,13"],
    ["Colombia Modular Scaling (50% Removal Rule) [43,44]", "115 kWe units / MWe / kt CO2e", "118.8 kt DM/yr (50% sust.)", "Nat: 534 (61.4 MWe) | ZNI: 134", "13.13 ML/yr diesel (ZNI)", "Modular numbering-up: 35.2 kt CO2e/yr in ZNI"],
]


# ==============================================================================
# PROSE SECTIONS (PUBLICATION-GRADE Q1 ACADEMIC ENGLISH)
# ==============================================================================
SECTIONS = [
    ("1. Introduction", [
        ("1.1 Off-grid industrial energy poverty and agricultural residue valorization", [
            "Across tropical developing economies, rural agro-industrial clusters located in Non-Interconnected Zones (ZNI) remain structurally constrained by unreliable, diesel-dominated electricity supply [1,2]. In Colombia, ZNI territories encompass approximately 51% of the national landmass—including high-rainfall agricultural frontiers such as Bajo Atrato (Chocó)—where electricity generation relies on imported diesel gensets for over 85% of dispatched energy [1,42]. Fluvial fuel logistics, evaporative losses, and low part-load generator efficiency elevate effective industrial tariffs to $0.337–$0.436/kWh (1,400–1,810 COP/kWh), undermining rural value-added manufacturing while generating acute Scope-1 greenhouse gas (GHG) emissions (0.764 kg CO2e/kWh) [1,2]. Crucially, lifecycle studies of Colombian agro-residue gasification [46] demonstrate that displacing Colombia's hydro-dominated national grid (SIN) can inadvertently increase GHG emissions (+68%), making off-grid diesel-dependent ZNI corridors the highest-leverage environmental target for decentralized bioenergy.",
            "Paradoxically, these same tropical regions generate abundant lignocellulosic crop residues—contributing to Colombia's estimated 744 PJ/yr theoretical biomass potential (53% from agricultural residues) [43]—that are routinely left to decompose in-field or burned openly. Global pineapple (Ananas comosus) cultivation exceeds 29 million tonnes per year [6], yielding 25–40 tonnes of fresh post-harvest leaves and crowns per hectare alongside fruit-processing press cake [31,32]. Converting these residues into dispatchable combined heat and power (CHP) via small-scale (50–200 kWe) downdraft fixed-bed gasification coupled to an internal combustion engine (ICE) offers a commercially mature pathway for off-grid rural decarbonization [7,8,14,15,43,44]. Unlike intermittent solar photovoltaic arrays—which suffer 25–40% seasonal irradiance drops in humid equatorial cloud-forest zones such as Chocó—biomass gasification provides firm, on-demand synchronous power and high-grade recoverable exhaust heat [13,15,39].",
        ]),
        ("1.2 Technical barriers and research gaps in pineapple-leaf CHP systems", [
            "Despite extensive literature on woody biomass gasification [8,14,15] and recent Colombian agro-residue assessments such as coffee-stem downdraft CHP [43], deploying herbaceous pineapple leaves in humid ZNI environments faces four coupled engineering bottlenecks that are rarely resolved simultaneously in prior studies:",
            "(1) High-moisture pre-drying and alkali slagging risks: Whereas Andean woody residues such as coffee stems can rely on passive open-air sun-drying to 10–15% wet-basis (wb) moisture [43], fresh pineapple foliage in equatorial rain-forest zones (> 85% relative humidity) enters processing facilities at 73–82% wb moisture, while stable downdraft gasification requires feedstock moisture <= 12–15% wb to maintain throat oxidation temperatures and limit tar formation [7,9,17]. Moreover, published proximate analyses of pineapple crowns report high mineral ash (7.38% db) enriched in potassium and calcium [31,32], raising slagging and bed agglomeration risks above 880–900 °C [29,30]. Experimental air-atmosphere thermogravimetric characterization (TGA/DTG/DTA) directly linked to kinetic parameters and reactor temperature ceilings remains scarce for regional pineapple-leaf feedstocks.",
            "(2) Steady-state thermochemical decoupling from dynamic plant loads: Classical thermodynamic models—whether Gibbs free energy minimization [11,16,21], stoichiometric equilibrium [9,10,17,18,22,23], or integrated gasifier–ICE heat recovery balances [12,24]—evaluate nominal full-load operating points. In real batch-operated agro-industrial plants (e.g., juice extraction, fermentation, pasteurization, and refrigeration), electrical demand swings sharply between daytime batch peaks (95–110 kWe) and overnight refrigeration baselines (10–25 kWe). Because fixed-bed downdraft gasifiers cannot operate stably below a 35–40% turn-down floor (40.3 kWe for a 115 kWe unit) due to tar condensation and hearth quenching [8,14,38], steady-state models systematically overestimate off-grid renewable autonomy by 20–30 percentage points.",
            "(3) Unmodeled dynamic coupling between biomass storage, waste-heat pre-drying, and battery storage: While hybrid microgrid studies frequently pair gasifiers with batteries [39,41], they typically treat dry biomass supply as an unconstrained exogenous stream. In a thermally self-sufficient CHP plant where gasifier-ICE waste heat powers the biomass pre-dryer, prolonged rainy-season harvest interruptions can deplete the dry buffer silo below reserve, forcing a gasifier shutdown that simultaneously cuts off pre-drying heat—a nonlinear feedback failure mode termed herein 'pre-drying thermal deadlock'.",
            "(4) Simplified pre-tax financial evaluations: Existing biomass CHP techno-economic assessments (TEAs) in Latin America [25,40] seldom integrate real after-tax corporate cash flows, emerging-market renewable fiscal statutes (such as Colombia's Law 1715/2014 and Law 2099/2021 [3,4]), capital co-financing grants (FAZNI [5]), scheduled major mid-life overhauls (ICE rebuilds and battery cell replacement), and joint stochastic financial risk quantification.",
        ]),
        ("1.3 Objectives and original contributions", [
            "To bridge these four gaps, this study establishes a unified experimental-to-financial multiscale framework for an off-grid 115 kWe pineapple-leaf downdraft gasification–ICE CHP system integrated with a LiFePO4 battery energy storage system (BESS) and coupled waste-heat pre-drying. The specific original contributions are fourfold:",
            "1. Experimental air-TGA/DTG/DTA characterization and kinetic parameterization of Colombian pineapple leaf (PQI-54), quantifying a 39.0% lower dry-basis ash content (4.50% db) relative to crown benchmarks, deriving Coats–Redfern activation energies across devolatilization and char oxidation, and establishing an empirical <= 880 °C anti-slagging ceiling based on high-temperature carbonate decomposition.",
            "2. Cross-validation of three thermochemical gasification models (modified Gibbs, corrected stoichiometric equilibrium, and integrated two-stage pyrolysis–gasification–ICE CHP) proving that mechanical dewatering to 35% total solids (65% wb) enables 100% internally closed waste-heat pre-drying (+21.1 kWth net surplus), whereas raw unpressed foliage creates an unbridgeable -42.5 kWth deficit.",
            "3. Coupled 50-campaign hourly stochastic discrete-event simulation (438,000 h per scenario) and multi-objective Pareto sizing across BESS capacity (0–300 kWh), dry silo buffer (1–10 t DM), gasifier configuration (#1–#3), and turn-down constraints (30–45%), uncovering both the exact 150 kWh LFP Pareto knee (97.83% autonomy) and the critical 6.0 t DM dry silo threshold that prevents rainy-season pre-drying thermal deadlock.",
            "4. A full 15-year after-tax discounted TEA incorporating Colombian Law 1715/2099 fiscal incentives, FAZNI grants, Year-5/10 overhauls, Tornado sensitivity, break-even boundaries, and 10,000-iteration Monte Carlo risk certification, demonstrating that policy-backed pineapple-leaf CHP–BESS halves ZNI electricity costs ($0.217/kWh) at negative carbon abatement cost (-$182.3/t CO2e).",
        ]),
    ]),

    ("2. System Description and Process Architecture", [
        ("2.1 Off-grid agro-industrial biorefinery boundary conditions", [
            "The host facility is a synchronized off-grid tropical pineapple biorefinery located in a Colombian ZNI region (Bajo Atrato, Chocó), operating continuously over 365 days/yr with seasonal harvest peaks (+21% throughput during May–June) across six integrated processing sections: fruit reception and juice extraction, microfiltration, batch alcoholic fermentation, acetification, downstream thermal pasteurization/CIP, and cold-room storage. Stochastic discrete-event simulation of plant operations establishes an annual electrical demand of 351.51 +/- 0.27 MWh/yr, with a 99th-percentile hourly peak load of 109.3 kWe (strictly bounded beneath a 115 kWe ZNI electrical cap) and an overnight cold-storage baseload of 15–25 kWe.",
            "Two on-site lignocellulosic streams are available for energy recovery: (i) crown and post-harvest pineapple leaves (stream S-501, 222.2 t DM/yr nominal, zero opportunity cost), and (ii) mechanically pressed fruit-extraction cake (stream S-502, 554.7 t DM/yr, 35% total solids / 65% wb moisture). Because pressed cake carries high local value as ruminant animal feed (~$29/t wet basis), the dispatch hierarchy strictly prioritizes 100% utilization of leaves (S-501) and draws pressed cake (S-502) only as a secondary make-up fuel to preserve >= 85% of animal feed output.",
        ]),
        ("2.2 Four-area CHP–BESS–Diesel process flow architecture", [
            "Figure 1 illustrates the complete Process Flow Diagram (PFD) and nominal full-load mass and energy stream table of the proposed 115 kWe off-grid CHP–BESS microgrid, organized into four tightly integrated process areas:",
            "• Area 610 (Mechanical Dewatering, Pre-Drying & Buffer Storage): Fresh leaves (73–80% wb) are shredded and mechanically screw-pressed alongside minor cake make-up to 65.0% wb moisture (35% TS; stream S-601, 236.3 kg/h wet / 82.7 kg DM/h). A rotary belt pre-dryer (G-601) evaporates 142.3 kg/h of water vapor (S-602, 85 °C) using 129.1 kWth of recovered CHP heat, delivering 94.0 kg/h of conditioned biomass at 12.0% wb (S-603) into a 6.0 t DM covered dry buffer silo (G-602) designed to ride through multi-day tropical rainfall interruptions.",
            "• Area 620 (Air-Preheated Downdraft Gasifier): Dried feedstock (S-603b, 379.1 kWth LHV input) enters an Imbert-type fixed-bed downdraft reactor (G-604) equipped with a reciprocating movable grate that caps reduction-zone temperatures at <= 880 °C to prevent K-silicate slagging. Ambient air (S-604, 71.0 Nm^3/h) is preheated from 25 °C to 400 °C in recuperator G-603 (9.9 kWth) prior to throat injection (ER = 0.213), maximizing cold gas efficiency and thermal tar cracking. Mineral ash and unconverted char (S-606, 4.92 kg/h, 4.50% ash db) exit the bottom lock-hopper as a potassium-rich soil amendment.",
            "• Area 630 (Syngas Cooling & Cleaning Train): Raw producer gas exiting at 500 °C (S-607) passes through a high-efficiency cyclone and primary gas cooler HB1 (G-605, 500->220 °C, recovering 15.6 kWth), followed by a wet Venturi scrubber, secondary cooler HB2, and biomass-packed safety polishing filter (G-606, 220->40 °C, recovering 17.2 kWth). Clean, dry syngas (S-608, 160.0 Nm^3/h, 7.23 MJ/Nm^3, tar < 50 mg/Nm^3, particulates < 10 mg/Nm^3) meets spark-ignition ICE intake specifications [8,37].",
            "• Area 640 (Syngas ICE–CHP, LiFePO4 BESS & ZNI Bus): Clean syngas fuels a naturally aspirated, turbocharged 115 kWe producer-gas ICE generator (G-607/G-608) achieving 30.34% net electrical efficiency and recovering 117.4 kWth from jacket water and exhaust gas. Combining ICE and cooler recovery minus air preheating yields a net thermal recovery loop Q_DH = 150.2 kWth (S-610), which fully supplies G-601 (129.1 kWth) while exporting +21.1 kWth (+37.9 MWh_th/yr) of clean process/CIP heat (S-611). On the electrical bus (G-609), a 150 kWh / 60 kW LiFePO4 BESS (G-610) absorbs daytime surplus and supplies overnight loads below the 40.3 kWe turn-down threshold, relegating the existing 125 kWe ZNI diesel generator (G-611) strictly to rare warm-start transitions and maintenance emergencies via an automatic transfer switch (< 30 s).",
        ]),
    ]),

    ("3. Experimental Characterization and Multiscale Modeling Methodology", [
        ("3.1 Experimental air-TGA/DTG/DTA characterization and Coats–Redfern kinetics", [
            "Representative leaf samples of Colombian Ananas comosus (laboratory code PQI-54-220214) were air-dried, milled (< 500 um), and analyzed by simultaneous thermogravimetry and differential thermal analysis (TGA/DTG/DTA) under an oxidizing dry-air atmosphere at a linear heating rate of beta = 10 °C/min from 21.5 °C to 900.1 °C (15,625 recorded data points). Proximate fractions on wet and dry bases were extracted from defined thermal intervals: dehydration (21.5–150 °C), active devolatilization (150–349.7 °C), char oxidation (349.7–550 °C), mineral carbonate decomposition (800–900 °C), and final inorganic ash residue at 900 °C. Extrapolated ignition onset temperature (T_i) was computed strictly via the ASTM E2550 / ISO 11358 tangent intersection method [34], while the peak half-width (Delta T_1/2) and burnout temperature (T_f) characterized devolatilization sharpness and char completion.",
            "Thermal reactivity and combustion intensity were benchmarked using the ignition index (D_i) and comprehensive combustibility index (S) [26]:",
            "EQ: D_i = R_max / (T_i * T_p * Delta T_1/2),    S = (R_max * R_mean) / (T_i^2 * T_f)   (1)",
            "where R_max and R_mean denote the maximum and mean mass-loss rates (%/min) and T_p is the primary DTG peak temperature (°C). Non-isothermal solid-state kinetics for Stage I (devolatilization, 190–335 °C) and Stage II (char oxidation, 405–468 °C) were parameterized via the Coats–Redfern integral approximation [27,28] for reaction orders n in {0.5, 1.0, 1.5, 2.0}:",
            "EQ: ln[ g(alpha) / T^2 ] = ln[ (A * R) / (beta * E_a) * (1 - 2RT/E_a) ] - E_a / (R * T)   (2)",
            "where alpha = (m_0 - m_T)/(m_0 - m_f) is fractional conversion, g(alpha) = -ln(1 - alpha) for n = 1, and g(alpha) = [1 - (1 - alpha)^(1-n)]/(n - 1) for n != 1. Ultimate composition on a dry basis was reconciled with the experimentally measured 4.50% db ash fraction while preserving the organic C:H:O:N:S stoichiometry of pineapple foliage [31,32], and dry higher heating value (HHV_db) was computed via the unified Channiwala–Parikh correlation [33]:",
            "EQ: HHV_db = 0.3491*C + 1.1783*H + 0.1005*S - 0.1034*O - 0.0151*N - 0.0211*Ash   (MJ/kg)   (3)",
            "Slagging and fouling propensity was evaluated via the Miles Alkali Index [30]:",
            "EQ: AI = (Y_ash,db * Y_K2O,ash) / HHV_db   (kg K2O / GJ)   (4)",
            "where values below 0.17 kg/GJ indicate negligible fouling, 0.17–0.34 probable fouling, and > 0.34 high fouling risk requiring strict bed temperature control (< 880 °C) and movable-grate ash extraction [29,30].",
        ]),
        ("3.2 Multi-model thermochemical gasification and pre-drying closure", [
            "To ensure robust thermodynamic predictions free from single-model bias, three complementary downdraft gasification formulations were implemented in Python/SciPy and cross-validated against their original experimental and numerical benchmarks before being recalibrated with the experimental PQI-54 pineapple-leaf feedstock:",
            "• Model M1 (Modified Non-Stoichiometric Gibbs Free Energy Minimization [20,21]): Minimizes total Gibbs free energy of the five-species dry syngas plus water vapor system (CO, CO2, H2, CH4, N2, H2O) subject to C, H, O, N elemental balances across ER = 0.18–0.51. To eliminate classical equilibrium over-prediction of syngas quality, Fock's empirical modification (Mod I) imposes 6.4% unconverted carbon (char + tar) and a non-equilibrium methane correction calibrated on IPT experimental trials [21].",
            "• Model M2 (Stoichiometric Equilibrium at Known Product Temperature [22,23]): Solves the simultaneous atomic balance and equilibrium constants for methane formation (K_13: C + 2H2 <-> CH4) and water–gas shift (K_14: CO + H2O <-> CO2 + H2) across T = 527–1100 °C. During benchmark verification against palm-kernel gasification [23], two typographical errata in the published thermodynamic property tables were identified and rectified: standard entropy S°(O2) corrected from 130.68 to 205.03 J/(mol K) and heat-capacity coefficient d(CO2) sign corrected from -7.469e-9 to +7.469e-9, restoring exact agreement (< 0.5% error) with published gas compositions.",
            "• Model M3 (Integrated Two-Stage Pyrolysis–Gasification–ICE CHP & Pre-Drying Closure [24]): Models pyrolysis at T_pyr = 450 °C (empirically validated by our TGA showing 92.29% organic volatilization at 450 °C) followed by adiabatic oxidation–reduction at 950 °C across three reactor configurations: Config #1 (ambient air, 25 °C), Config #2 (preheated air, 400 °C), and Config #3 (preheated air + steam, 400 °C). Cold gas efficiency (CGE), Hot Gas Efficiency (HGE, incorporating recovered syngas sensible heat), Carbon Conversion Efficiency (CCE), net electrical efficiency (eta_e), and overall CHP efficiency (eta_CHP) are defined on an LHV basis following [47]:",
            "EQ: CGE = (V_gas * LHV_gas) / (m_bm * LHV_bm),    HGE = (V_gas * LHV_gas + Q_sens) / (m_bm * LHV_bm),    CCE = (n_CO + n_CO2 + n_CH4) / n_C,bm   (5)",
            "Net recoverable heat Q_DH = Q_ICE + Q_HB1 + Q_HB2 - Q_air,ph - Q_steam is compared directly against the coupled pre-drying load Q_dry required to reduce feedstock moisture from initial wet-basis moisture w_0 (65.0% mechanically pressed vs. 73.0% raw unpressed) to target w_f = 12.0% wb:",
            "EQ: Q_dry = m_H2O,evap * [ c_p,w*(T_ev - T_amb) + h_fg ] / eta_dryer,    m_H2O,evap = m_bm,db * [ w_0/(1-w_0) - w_f/(1-w_f) ]   (6)",
            "assuming a belt-dryer thermal efficiency of eta_dryer = 0.80 and ambient air at 28 °C. Self-sufficient operation requires Delta Q_margin = Q_DH - Q_dry >= 0.",
        ]),
        ("3.3 Coupled hourly stochastic DES and multi-objective optimization", [
            "Hourly plant electrical demand P_load(t) and wet biomass arrival streams m_leaf(t), m_cake(t) over 8,760 h/yr were generated directly by our validated SimPy discrete-event biorefinery model across N_rep = 50 independent Monte Carlo annual campaigns (438,000 simulated hours per scenario), capturing batch concurrency, stochastic equipment breakdowns, and the +21% May–June harvest surge. Three off-grid power architectures were benchmarked: E0 (100% ZNI Diesel baseline), E1 (115 kWe Stand-Alone Gasifier–ICE CHP + Diesel backup), and E2 (115 kWe CHP + LiFePO4 BESS + Diesel backup).",
            "At every hourly step t = 1..8,760, the hybrid controller enforces five physical operational constraints: (i) gasifier rated cap P_CHP(t) <= 115 kWe; (ii) minimum stable turn-down floor P_CHP(t) >= f_min * 115 kWe (base f_min = 0.35 -> 40.3 kWe) when online; (iii) 1-hour warm-start ramp penalty upon cold restart (during which diesel or BESS carries load); (iv) stochastic unscheduled gasifier faults (Weibull MTBF = 600 h, MTTR = 4 h) plus scheduled bi-weekly filter/grate maintenance (4 h/14 d); and (v) coupled dry-silo and BESS state-of-charge (SOC) conservation:",
            "EQ: SOC(t+1) = SOC(t) + eta_ch * P_ch(t) - P_dis(t) / eta_dis,    0.10*E_BESS <= SOC(t) <= 0.95*E_BESS   (7)",
            "EQ: M_silo(t+1) = min( M_silo,max, M_silo(t) + m_dried(t) - m_cons(t) ),    m_dried(t) <= Q_DH(t) / q_dry,spec   (8)",
            "where eta_ch = eta_dis = 0.9487 (90% round-trip efficiency), P_ch, P_dis <= 0.40 * E_BESS (0.4C C-rate), and biomass drying rate m_dried(t) is physically capped by real-time CHP waste heat Q_DH(t) (Eq. 8). Crucially, if M_silo(t) drops below the 0.20 t DM safety reserve, the gasifier shuts down, causing Q_DH(t) = 0 and halting further pre-drying.",
            "Using Common Random Numbers (CRN) across 10 annual campaigns (87,600 h/design point), a systematic multi-objective sizing optimization evaluated decision vector x = [E_BESS, M_silo, C_gasif, f_min] over E_BESS in [0, 300] kWh (11 steps), M_silo in [1.0, 10.0] t DM (including a 5-day rainy-season harvest-interruption stress test in May), gasifier configurations #1–#3, and turn-down ratios f_min in {0.30, 0.35, 0.40, 0.45}, optimizing trade-offs among annual renewable autonomy, LCOE, 15-year NPV, and zero stockout resilience.",
        ]),
        ("3.4 15-year after-tax techno-economic and Monte Carlo risk model", [
            "Economic viability was evaluated over a 15-year operating horizon (years t = 0..15) in USD (4,150 COP/USD) using bottom-up Fixed Capital Investment (FCI) quotes benchmarked against commercial emerging-market downdraft gasifier OEMs (Ankur Scientific WBG-150 class [37]: $310k CHP module = $2,696/kWe installed in ZNI; $58k for 150 kWh LFP BESS container = $387/kWh [36]; total E2 FCI = $368k), contrasted against European turnkey OEM benchmarks ($520k CHP [35]). Working capital equals 5% of FCI (recovered at Year 15), nominal WACC is 15.0% (appropriate for off-grid Colombian agro-industry), corporate income tax is 35.0%, and local inflation is 5.3%/yr. Major lifecycle reinvestments are explicitly budgeted: ICE top-end overhauls in Years 5 and 10 ($14k each) and LiFePO4 battery cell pack replacement in Year 10 ($22k).",
            "Colombian non-conventional renewable energy incentives under Law 1715/2014 and Law 2099/2021 [3,4] are modeled strictly according to statutory tax mechanics: (i) full VAT (19%) and import-tariff exemption on qualifying equipment (reducing gross capital outflow by ~$69.9k for E2), (ii) accelerated 3-year straight-line depreciation (33.3%/yr vs. 10-year standard), and (iii) special 50% income-tax deduction on total renewable FCI amortized over 5 years (capped at 50% of taxable savings). Capital co-financing via FAZNI [5] is evaluated at 0% (pure private financing) and 30% non-reimbursable grant (revising net E2 FCI from $368.0k to $257.6k). Because standard IRR can overstate gasification returns by implicitly assuming reinvestment of intermediate positive cash flows at the project's own IRR rather than WACC [47], we additionally compute the Modified Internal Rate of Return (MIRR, Eq. 11) alongside after-tax NPV, IRR, Discounted Payback Period (DPB), Benefit–Cost ratio (B/C), pre-tax LCOE, and Marginal Abatement Cost (MAC):",
            "EQ: LCOE = [ FCI_net + sum_{t=1}^{15} (OPEX_t + Fuel_t + Reinv_t)/(1+r)^t ] / [ sum_{t=1}^{15} E_plant,t / (1+r)^t ]   (9)",
            "EQ: MAC = -NPV_CHP / [ sum_{t=1}^{15} Delta CO2e_t / (1+r)^t ]   (USD / t CO2e)   (10)",
            "EQ: MIRR = [ sum_{t=1}^{N} CF_t^+ (1+k_rr)^(N-t) / ( -sum_{t=0}^{N} CF_t^- (1+k_fr)^(-t) ) ]^(1/N) - 1   (11)",
            "where k_rr = k_fr = WACC (15.0%) following [47], and negative MAC values signify net wealth creation per tonne of CO2e abated. Parametric robustness was assessed via +/-25% Tornado sensitivity across seven drivers, break-even surface mapping, and a 10,000-iteration Monte Carlo risk simulation (preferred over one-factor-at-a-time analysis to capture nonlinear factor interactions [47]) perturbing diesel tariff (+/-15% triangular), CHP CAPEX (-10%/+25%), exchange rate (3,600–4,700 COP/USD), WACC (12–18%), OPEX (+/-20%), and stochastic DES autonomy.",
        ]),
    ]),

    ("4. Results and Discussion", [
        ("4.1 Experimental air-TGA/DTG/DTA kinetics and ash mitigation", [
            "Figure 2 presents the experimental air-atmosphere TGA/DTG/DTA thermograms, Coats–Redfern kinetic regressions, and proximate benchmark comparison for Colombian pineapple leaf (PQI-54), while Table 1 compiles the reconciled feedstock properties against literature pineapple fractions and woody benchmarks. Thermal decomposition proceeds through four clearly resolved regimes:",
            "1. Dehydration (21.5–150 °C): Mass loss reaches 9.15% wb at 105 °C and 10.47% wb at 150 °C, accompanied by a weak endothermic DTA trough at 49.1 °C and a DTG peak at 58.7 °C (-1.79%/min), confirming hygroscopic moisture release from fibrous leaf parenchyma.",
            "2. Active Devolatilization (150–349.7 °C): Hemicellulose and cellulose breakdown accounts for 57.61% wb (64.35% db) mass loss, initiating sharply at the ASTM tangent onset temperature T_i = 228.73 °C and peaking at T_p1 = 269.87 °C (DTG_1 = -7.645%/min, half-width Delta T_1/2 = 52.62 °C) with a pronounced exothermic DTA_1 peak of 49.49 uV at 282.82 °C due to gas-phase volatile oxidation in air.",
            "3. Char Oxidation (349.7–550 °C): Lignin-derived fixed carbon oxidizes cleanly across 350–550 °C (26.48% wb; 31.14% db total char/FC), reaching a sharp secondary DTG_2 peak of -6.32%/min at 435.67 °C and an intense exothermic DTA_2 peak of 87.06 uV at 437.93 °C before completing burnout at T_f = 547.94 °C. Crucially, 92.29% of total organic mass loss is already completed at 450 °C (and 98.36% at 550 °C), providing direct experimental validation for the 450 °C pyrolysis stage temperature adopted in thermochemical Model M3.",
            "4. Mineral Carbonate Decomposition and Ash Residue (800–900 °C): A distinct high-temperature mass drop of -0.91% wb between 800 °C (4.94% wb) and 900 °C (4.03% wb) reflects alkaline-earth and potassium carbonate dissociation (CaCO3/K2CO3 -> oxides + CO2) [29]. This event directly defines an empirical anti-slagging ceiling of T_red <= 880 °C for fixed-bed reduction zones to avoid low-melting K2O–SiO2 eutectics.",
            "Most significantly, the final residual ash at 900 °C is 4.03% wb (4.50% db)—39.0% lower than the widely cited Brazilian pineapple crown value of 7.38% db [31]. Reconciling ultimate composition with this lower mineral content lifts HHV_db from 16.45 to 17.76 MJ/kg (LHV_db = 16.50 MJ/kg) and cuts the Miles Alkali Index by 43.5%, from 1.703 to 0.963 kg K2O/GJ. Although 0.963 kg/GJ still exceeds the 0.34 kg/GJ clean-wood threshold—necessitating a movable grate and <= 880 °C bed control—it shifts pineapple leaf from a severe slagging hazard into the manageable herbaceous-residue window comparable to pressed cake (0.988 kg/GJ).",
            "Coats–Redfern kinetic fitting (Fig. 2b) confirms excellent linearity across both reaction zones. For Stage I devolatilization (190–335 °C), first-order kinetics (n = 1.0) yield E_a = 80.05 kJ/mol (A = 1.34 x 10^7 min^-1, R^2 = 0.9971), while n = 1.5 achieves the global optimum R^2 = 0.9974 (E_a = 94.46 kJ/mol). These activation energies fall squarely within the 70–110 kJ/mol range reported for herbaceous lignocellulosic biomasses [26,31], explaining the high ignition reactivity index D_i = 23.54 x 10^-7 % min^-1 °C^-3 and combustibility index S = 6.12 x 10^-7 %^2 min^-2 °C^-3. Stage II char oxidation (405–468 °C) exhibits high apparent activation energy (E_a = 348.16 kJ/mol at n = 1.0, R^2 = 0.9904; 406.31 kJ/mol at n = 1.5, R^2 = 0.9909), characteristic of rapid, thermally self-accelerating char combustion in an oxidizing air stream.",
        ]),
        ("4.2 Thermochemical validation, syngas quality, and pre-drying closure", [
            "Prior to pineapple-leaf deployment, Models M1–M3 were rigorously validated against their original benchmark datasets (Table 2). Model M1 reproduces the IPT Test 1 wet syngas heating value within +0.6% (5.13 vs. 5.10 MJ/kg pure equilibrium), while Mod I conservatively captures unconverted carbon (6.4%) and methane persistence. After correcting the two thermodynamic errata in M2, stoichiometric equilibrium predicts palm-kernel syngas composition at 1073 K (26.67% CO, 20.55% H2, 5.59 MJ/Nm^3) within < 0.5% of published values. Model M3 matches the 330 kWe corn-cob CHP benchmark (Config #2) within +0.5% on biomass consumption (223.1 vs. 222.0 kg DM/h), -0.3% on dry syngas LHV (6.95 vs. 6.97 MJ/Nm^3), and < 0.1% on electrical and overall CHP efficiencies (30.89% and 70.79%).",
            "Figure 3 and Table 3 summarize the recalibrated thermochemical behavior of experimental pineapple leaf (PQI-54) across all three models. Under M1 Mod I (Fig. 3a), optimal air gasification occurs at ER = 0.24–0.31, where dry syngas LHV spans 5.5–6.3 MJ/Nm^3 and CGE reaches 73–82%—closely tracking sugarcane bagasse and outperforming high-ash crown literature benchmarks across the entire ER envelope. Model M2 temperature sweeps (Fig. 3b) confirm that within the safe anti-slagging bed window (800–880 °C), dry syngas maintains high combustible fractions (22.3–22.6% CO, 20.4–22.5% H2, LHV 5.1–5.4 MJ/Nm^3) while suppressing methane and avoiding > 880 °C ash fusion.",
            "In the integrated 115 kWe CHP model M3 (Fig. 3d, Table 3), selecting Config #2 (400 °C preheated air, ER = 0.213) over Config #1 (ambient air, 25 °C) reduces pineapple-leaf demand by 3.5% (from 85.68 to 82.70 kg DM/h, or 0.719 kg DM/kWh), elevates dry syngas LHV from 6.96 to 7.23 MJ/Nm^3 (28.43% CO, 23.86% H2, 2.98% CH4, 9.57% CO2, 35.16% N2), raises CGE by +2.94 percentage points (81.80% -> 84.74%), and boosts electrical efficiency to 30.34% (overall eta_CHP = 69.96%). Evaluating the extended thermochemical metrics of Silva et al. [47] (Eq. 5) yields a Hot Gas Efficiency of HGE = 96.00% (+11.26 pp over CGE due to closed sensible-heat recovery across HB1, HB2, and G-603) and a Carbon Conversion Efficiency of CCE = 94.65%, with the remaining 5.35% carbon cleanly traced to bottom biochar (1.20 kg/h) and trace tar (1.61 kg/h). Furthermore, nominal wet-feed throughput at 12% wb is 94.0 kg/h—providing a 4.5x hydrodynamic safety margin beneath the <= 425 kg/h practical fixed-bed downdraft ceiling documented by [47], while avoiding the alkali-silicate bed defluidization risk that penalizes bubbling fluidized beds fed with high-potassium agricultural residues [47]. Notably, experimental PQI-54 leaf consumes 8.5% less dry biomass than the literature crown benchmark (82.70 vs. 90.36 kg DM/h) due to its lower ash content, and achieves +24.4 pp higher overall CHP efficiency than the Colombian coffee-stem downdraft CHP benchmark (5.60 MJ/Nm^3, CGE 71.0%, eta_CHP = 45.6% at 100 kWth [43,48]) thanks to 400 °C air preheating and closed jacket-plus-exhaust heat integration. Conversely, Config #3 (air + steam at 400 °C) raises the H2/CO ratio slightly (0.896 vs. 0.839) but is strictly dominated for ICE-CHP service: parasitic steam-generation heat drops eta_CHP to 69.28% and Q_DH to 147.8 kWth without reducing biomass consumption (82.76 kg DM/h).",
            "Figure 3c demonstrates the decisive role of mechanical dewatering in closing the plant's thermal loop. At 115 kWe (Config #2), net recoverable waste heat Q_DH = 150.19 kWth (117.4 kWth ICE + 15.6 kWth HB1 + 17.2 kWth HB2 - 9.9 kWth air preheating). If raw unpressed leaves enter the dryer at 73% wb moisture, pre-drying to 12% wb demands 192.7 kWth, creating a severe -42.5 kWth deficit that would force auxiliary diesel combustion. Mechanical screw-pressing to 35% TS (65% wb) lowers the latent drying load by 33.0% to 129.1 kWth, achieving 100% thermal self-sufficiency with a clean +21.1 kWth surplus available for biorefinery pasteurization and CIP heating.",
        ]),
        ("4.3 Multi-objective optimization: BESS Pareto knee and thermal deadlock cliff", [
            "Integrating the calibrated Config #2 gasifier with the hourly SimPy load engine across 87,600 h/point reveals two strongly nonlinear sizing phenomena that conventional steady-state studies fail to detect (Fig. 4 and Table 4):",
            "1. Sharp Pareto Knee at 150 kWh LiFePO4 BESS (Fig. 4a–b): Without battery storage (0 kWh), overnight low-load periods (< 40.3 kWe) force frequent gasifier shutdowns, capping annual renewable autonomy at 73.08% (LCOE = $0.295/kWh with 30% FAZNI, NPV = +$177.0k). Adding BESS capacity from 50 to 100 kWh triggers a steep performance jump (+16.9 pp autonomy to 95.10%, +$90.0k NPV) as the battery absorbs the entire 8-hour nocturnal refrigeration trough. At 150 kWh ($58.0k CAPEX), the system reaches its global Pareto optimum: minimum LCOE ($0.217/kWh at 30% FAZNI; $0.270/kWh at 0% FAZNI), maximum 15-year NPV with 30% FAZNI (+$279.9k), and 97.80% autonomy (2.20 kL/yr diesel). Beyond 150 kWh (200–300 kWh), marginal autonomy saturates at 98.5–98.7% (< +0.9 pp gain) while incremental battery CAPEX and Year-10 cell replacement erode NPV (-$28.8k at 300 kWh) and raise LCOE (+$0.018/kWh). Figure 4c further confirms that 150 kWh BESS immunizes the microgrid against tighter gasifier turn-down constraints: even if field tar limits force turn-down up from 35% to 45% (51.8 kWe), autonomy remains 95.50% (vs. collapsing to 63.72% without BESS).",
            "2. Emergent 'Pre-Drying Thermal Deadlock' Cliff in Dry Silo Sizing (Fig. 4d): Under normal daily biomass deliveries, all tested silo sizes (1.0–10.0 t DM) exhibit zero stockouts. However, when subjected to a realistic 5-day tropical rainfall harvest interruption in May, a catastrophic phase transition emerges between 5.0 and 6.0 t DM. Any silo <= 5.0 t DM falls below the 0.20 t DM safety floor on Day 4–5 of the outage, shutting down the gasifier. Once offline, waste heat Q_DH drops to zero (Eq. 8), preventing the coupled pre-dryer from drying newly arriving wet leaves after the rain stops—locking the plant into a persistent thermal deadlock (5,170–5,244 h/yr stockout, collapsing annual autonomy to 41.0–42.1%) unless an external auxiliary burner is installed. Increasing dry silo capacity by just 1.0 t DM—from 5.0 to 6.0 t DM (an incremental CAPEX of only $1.5k, total silo cost $14.0k)—maintains minimum inventory at 0.43 t DM throughout the 5-day outage, eliminating thermal deadlock entirely (0.0 h/yr stockout, 97.80% autonomy preserved).",
            "Finally, comparing gasifier configurations across the full hourly DES + TEA loop confirms Config #2 (Air 400 °C) as the superior engineering choice over Config #1 and Config #3: while Config #1 saves $12k upfront CAPEX (LCOE $0.210 vs. $0.217/kWh), Config #2 cuts annual biomass handling by 10.1 t DM/yr (280.7 vs. 290.8 t DM/yr), preserves +2.0 percentage points more high-value pressed cake (89.5% vs. 87.5%), and ensures cleaner throat tar cracking, whereas Config #3 is strictly dominated on both NPV ($266.5k) and LCOE ($0.226/kWh).",
        ]),
        ("4.4 Stochastic hourly dispatch, biomass balance, and decarbonization", [
            "Evaluating the Pareto-optimal design (Config #2 + 150 kWh BESS + 6.0 t DM Silo) across 50 independent stochastic annual campaigns (438,000 simulated hours per scenario; max energy balance error < 10^-6 kWh) quantifies true off-grid operational reliability (Fig. 5 and Table 5).",
            "During a representative 48-hour May peak-season window (Fig. 5a), stand-alone CHP (E1) tracks daytime batch loads smoothly (45–106 kWe) but shuts down every evening once plant demand drops beneath the 40.3 kWe turn-down floor, forcing the ZNI diesel genset to supply overnight refrigeration and morning warm-start ramps. Across the full year, 77.8% (73.55 MWh/yr) of E1's residual diesel demand originates strictly from this < 40.3 kWe turn-down constraint, capping E1 autonomy at 73.12 +/- 0.35% (26,928 L/yr diesel).",
            "In hybrid scenario E2 (Fig. 5b), the 150 kWh LiFePO4 BESS charges from daytime CHP headroom (up to 142.5 kWh / 95% SOC) and discharges seamlessly across the entire nocturnal valley, slashing low-load diesel consumption by 99.98% (from 73.55 to 0.014 MWh/yr). Annual renewable autonomy reaches 97.83 +/- 0.24% (P05–P95: 97.43–98.20%), supplied by 277.85 MWh/yr direct CHP power and 66.02 MWh/yr BESS discharge (7.13 MWh/yr round-trip storage loss). Residual diesel falls to just 7.63 +/- 0.85 MWh/yr (2,175 +/- 241 L/yr, -97.8% vs. E0), arising almost exclusively from warm-start transitions (4.02 MWh/yr) and scheduled/unscheduled maintenance windows (3.60 MWh/yr).",
            "Figure 5c confirms robust year-round feedstock and thermal closure under E2. Total annual biomass consumption is 280.8 +/- 0.7 t DM/yr, met by 100.0% of zero-cost pineapple leaves (S-501, 222.2 t DM/yr) plus only 10.55% of pressed cake (S-502, 58.6 t DM/yr)—preserving 89.46 +/- 0.16% of pressed cake for local livestock nutrition. Dry silo inventory oscillates safely around 5.00 t DM (min 3.60 t DM under normal operation, 0.0 h/yr stockout) even through the +21% May–June harvest surge. Cumulatively, CHP waste heat supplies 478.0 +/- 1.1 MWh_th/yr against 440.1 +/- 1.1 MWh_th/yr pre-drying demand, delivering a clean +37.9 +/- 0.2 MWh_th/yr thermal surplus to plant utilities. Direct Scope-1 GHG emissions plunge from 268.48 to 5.83 t CO2e/yr, avoiding 262.65 t CO2e/yr (3,940 t CO2e over 15 years; Fig. 5d).",
        ]),
        ("4.5 15-year after-tax TEA, policy leverage, sensitivity, and risk certification", [
            "Figure 6 and Table 6 synthesize the 15-year after-tax discounted cash flow results, policy leverage, Tornado sensitivity, and 10,000-iteration Monte Carlo risk profiles. Total bottom-up E2 FCI is $368.0k ($310.0k CHP + $58.0k BESS; Fig. 6a), led by the 115 kWe syngas ICE + ATS package ($82k, 22.3%), ZNI installation/fluvial freight/contingency ($74k, 20.1%), gasifier + 400 °C preheater ($68k, 18.5%), 150 kWh LFP BESS ($58k, 15.8%), dryer + 6.0 t silo ($52k, 14.1%), and gas cleaning train ($34k, 9.2%).",
            "Comparing cash flow trajectories (Fig. 6b, Table 6) quantifies the transformative financial leverage of both BESS integration and Colombian renewable energy legislation:",
            "• Value of 150 kWh BESS Integration (E2 vs. E1 under Law 1715, 0% FAZNI): Adding $58.0k for BESS increases 15-year NPV by +$89.5k (+77.6%, from +$115.3k to +$204.8k), lifts IRR from 22.1% to 25.4%, cuts discounted payback from 7.47 to 5.93 years, and lowers LCOE by 20.6% ($0.340 -> $0.270/kWh) because eliminating 24,753 L/yr of diesel generates ~$84k/yr in incremental fuel savings.",
            "• Value of Colombian Law 1715/2099 Fiscal Incentives alone (E2, 0% FAZNI): Without Law 1715, 19% VAT/import duties lift gross E2 FCI to $437.9k and slow depreciation yields a marginal 10.87-year DPB (NPV = +$80.6k, IRR = 18.2%). Activating Law 1715/2099 injects +$124.3k (+515.8 MM COP) directly into NPV (+$80.6k -> +$204.8k), raises IRR by +7.2 pp (to 25.4%), halves DPB (to 5.93 yr), and establishes bankable private-sector viability even with zero public grant funding.",
            "• Combined Policy Benchmark, MIRR Verification, and Colombian LCOE Contrast (E2 + Law 1715 + 30% FAZNI): Co-financing 30% of FCI via FAZNI reduces net equity outlay to $257.6k, driving LCOE down 50.2% below baseline diesel ($0.217 vs. $0.436/kWh; $0.202/kWh with $15/t voluntary carbon credits), lifting NPV to +$280.0k (+$300.0k with carbon), IRR to 33.8%, B/C to 2.02, DPB to 3.99 years, and achieving a strongly negative marginal abatement cost of MAC = -$182.3/t CO2e. Crucially, applying the reinvestment-neutral Modified Internal Rate of Return (Eq. 11 [47]) confirms robust bankability without IRR overstatement: MIRR = 22.20% (+7.20 pp above the 15.0% WACC) in the private ESAL cash flow and MIRR_social = 16.99% (+4.99 pp above Colombia's official 12.0% DNP social discount rate, with social NPV = +$375.3k and B/C_social = 1.57). Benchmarking against García-Freites's [48] Colombian coffee-stem downdraft CHP assessment ($0.22–$0.33/kWh at 55–75% capacity factor, where seasonal heat-coupled operation reduces CF to 30–60% and requires CF > 50–70% to match $0.76/L road diesel) highlights the dual advantage of our Bajo Atrato ZNI architecture: fluvial diesel costs ($1.25/L) widen the avoided-fuel spread while our 6.0 t DM buffer silo + 150 kWh BESS decouple batch demand from gasifier utilization.",
            "• Emerging-Market vs. European OEM CAPEX Contrast: Sourcing a European turnkey 115 kWe CHP unit ($520k CHP CAPEX, total FCI $578k [35]) renders the unsubsidized project slightly negative (NPV = -$7.6k at 0% FAZNI, LCOE $0.419/kWh) and requires 30% FAZNI to reach moderate viability (NPV = +$110.0k, IRR 20.2%, P(NPV>0) = 89.8%). This quantitatively proves that emerging-market OEM equipment standardization is decisive for small-scale off-grid ZNI gasification bankability.",
            "Tornado sensitivity analysis (+/-25% around E2 Law 1715, 0% FAZNI; Fig. 6c) ranks the seven financial drivers in clear order: ZNI diesel tariff dominates NPV variance ($60k–$349k), followed by WACC ($112k–$333k), CHP CAPEX ($127k–$283k), FAZNI grant ($205k–$330k), exchange rate ($146k–$263k), carbon credits ($205k–$232k), and pressed-cake opportunity cost ($197k–$205k, confirming negligible exposure since only 10.5% of S-502 is consumed). Analytical break-even boundaries confirm that E2 remains NPV-positive down to a diesel tariff of $0.175/kWh (728 COP/kWh) with 30% FAZNI ($0.219/kWh at 0% FAZNI) and up to a maximum CHP CAPEX of $655.4k ($512.6k at 0% FAZNI).",
            "Finally, 10,000-iteration Monte Carlo risk certification (Fig. 6d) demonstrates exceptional financial resilience: E2 achieves P(NPV > 0) = 99.85% under pure private financing (mean +$204.6k, 5% Value-at-Risk VaR_5% = +$81.9k, mean LCOE $0.278/kWh) and P(NPV > 0) = 100.00% with 30% FAZNI (mean +$283.6k, VaR_5% = +$167.9k, 95th percentile +$408.0k, mean LCOE $0.221/kWh), far outperforming stand-alone E1 (97.61%, VaR_5% = +$18.3k).",
        ]),
        ("4.6 Subsystem techno-economic ablation: ATS/SCADA switchgear, LiFePO4 BESS, and tropical thermal management", [
            "To isolate the individual economic contribution of electrical balance-of-plant subsystems—and test whether lower-CAPEX battery chemistries or passive tropical enclosures improve bankability—a controlled five-architecture ablation study (A0–A4) was executed over the coupled 8,760-hour SimPy DES load profile under the most stringent private-financing baseline (0% FAZNI, Law 1715/2099, WACC 15%, 15-year horizon; Table 7 and Fig. 7). Note that whereas the aggregate plant TEA in Table 6 applies a uniform 6.0%/yr O&M rate across the combined $310.0k CHP+ATS block ($18.60k/yr -> $204.8k NPV, $0.270/kWh at 0% FAZNI), the disaggregated subsystem ablation in Table 7 applies 6.0%/yr strictly to rotating/thermochemical CHP equipment ($291.5k) and 2.0%/yr to solid-state ATS/SCADA switchgear ($18.5k), reducing annual O&M by $0.74k/yr and accounting for the exact +$3.6k NPV ($208.4k) and -$0.002/kWh ($0.268/kWh) refinement in A2. The architectures sequentially add: (A0) manual switchgear without ATS or BESS ($291.5k FCI, 18-minute manual blackout transfer upon unscheduled gasifier trips at MTBF = 240 h, yielding 372 kWh/yr Energy Not Served and ~9 critical batch disruptions/yr); (A1) motorized 400 A ATS + synchronism/SCADA controller G-609 (+$18.5k, < 22 s transfer, 7.6 kWh/yr ENS, <= 1 critical event/yr); (A2, optimal design) G-609 plus containerized 150 kWh / 60 kW climate-controlled LiFePO4 BESS G-610 (+$58.0k, including $33.0k Grade-A IP54 racks, $14.5k grid-forming PCS/BMS, and $10.5k 22 °C tropical HVAC enclosure, delivering < 8 ms zero-break continuity); (A3) G-609 plus flooded Lead-Acid OPzS storage (250 kWh nominal / 125 kWh usable at 50% DoD, $42.0k CAPEX, 78% round-trip efficiency); and (A4) G-609 plus 150 kWh LiFePO4 without active HVAC ($50.0k CAPEX, operating at 34 °C Chocó ambient conditions). Each architecture was evaluated both on strict fuel-savings accounting (VOLL = $0) and on industrial process-continuity valuation (VOLL = $12/kWh plus $450 per critical batch/CIP disruption across 0.2 um tangential microfiltration, Frings submerged acetification, and rotary drying).",
            "Pure incremental discounted cash flow analysis (Table 7, Fig. 7a–b) reveals a sharp functional complementarity between G-609 and G-610. Adding the 150 kWh LiFePO4 BESS alone (A2 - A1) is the single highest-return incremental investment in the entire biorefinery: even with zero outage valuation (VOLL = $0) and zero FAZNI grant, it displaces 24,764 L/yr of diesel (-91.8%, +66.4 t CO2e/yr avoided) by cycling 64.6 MWh/yr (538 cycles/yr at 80% DoD) and unlocking +22.3 MWh/yr of direct CHP generation above the 40.3 kWe turn-down floor. This generates an incremental dNPV = +$89.64k, an incremental IRR of 41.92%, a 3.14-year discounted payback, a 2.44 benefit-cost ratio, a -$0.070/kWh LCOE drop, and a deeply negative incremental abatement cost of MAC = -$231.0/t CO2e (improving further to dNPV = +$102.90k, 58.33% IRR, and 2.10-year DPB under 30% FAZNI). Conversely, the ATS/SCADA switchgear alone (A1 - A0) saves zero diesel fuel (autonomy unchanged at 73.08%) and acts purely as an industrial reliability shield: its analytical break-even point is only $372.3 per critical batch event avoided (across 8 avoided events/yr)—well below typical agro-industrial CIP/spoilage losses ($450–$1,200/event). Evaluated jointly (A2 - A0, $76.5k combined CAPEX at 0% FAZNI), ATS + BESS delivers dNPV = +$74.77k (32.84% IRR, 4.15-year DPB) on diesel savings alone, rising to dNPV = +$117.30k (41.38% IRR, 3.20-year DPB, MAC = -$302.2/t CO2e) when process continuity is valued.",
            "Crucially, Fig. 7c demonstrates that cutting upfront storage CAPEX via Lead-Acid chemistry (A3) or omitting active tropical cooling (A4) destroys lifecycle value in Chocó's humid equatorial climate (28–34 °C, > 85% RH). Under Grade-A prismatic LiFePO4 cycling physics (6,000 cycles at 80% DoD to 80% SoH at 22 °C), the climate-controlled enclosure (A2) achieves an 11.1-year expected cell life, requiring a single Year-10 cell replacement ($22.0k). Removing HVAC (A4, 34 °C internal temperature) accelerates Arrhenius SEI growth by ~2.0x, halving cell life to 5.5 years and forcing two replacements (Years 5 and 10), so the $8.0k HVAC investment in A2 vs. A4 earns dNPV = +$10.51k (37.10% incremental IRR, 2.25 B/C). Similarly, Lead-Acid OPzS (A3) suffers lower round-trip efficiency (+2,675 L/yr extra diesel, autonomy capped at 95.13%) and short cycle life (2.9 years at 50% DoD, conservatively modeled with two replacements at Years 5 and 10), allowing A2 to outperform A3 by dNPV = +$18.59k (34.90% IRR, 2.11 B/C). Finally, analytical break-even and 5,000-run Monte Carlo certification at 0% FAZNI (Fig. 7d) prove extreme downside resilience: the BESS remains NPV-positive down to a diesel tariff of just $0.125/kWh (520.4 COP/kWh, 62.8% below the Bajo Atrato tariff), achieving P(dNPV > 0) = 100.0% for both BESS-only (median +$82.7k, 90% CI [+$51.3k, +$119.2k]) and combined ATS + BESS with VOLL (median +$115.8k, 90% CI [+$78.7k, +$158.4k]).",
        ]),
        ("4.7 Multicriteria reactor selection, syngas end-use screening, counterfactual LCA, and UN SDG 2030 quantification", [
            "To anchor reactor architecture, valorization pathway, counterfactual environmental impacts, and multidimensional sustainable development outcomes within recent Colombian bioenergy benchmarks [43,44,45,46,48], four cross-cutting validation analyses were executed directly on pineapple leaf PQI-54 (Tables 8–9 and Fig. 8).",
            "1. AHP–Entropy–TOPSIS Gasifier Selection with 50,000-Run Monte Carlo (Fig. 8a): Adapting the seven-group, seven-reactor multi-criteria decision framework of Cardona-Giraldo et al. [44] (combining Saaty pairwise weighting with Shannon entropy sub-weights, logarithmic normalization on CAPEX and tar yield, and +/-10% Monte Carlo perturbation) specifically to off-grid 115 kWe ICE-CHP yields an AHP consistency ratio of CR = 0.0068 (< 0.05). The Downdraft Fixed-Bed reactor (G-604) ranks decisively #1 with closeness C* = 0.8815 (90% Monte Carlo CI: 0.825–0.898; P(Rank #1) = 100.0%), far outperforming Plasma (0.5755), Bubbling Fluidized-Bed (0.5590), Entrained Flow (0.5247), Updraft (0.4977), Rotary Kiln (0.4691), and Circulating Fluidized-Bed (0.4610). Crucially, Downdraft remains #1 (C* = 0.7902) even under homogeneous equal group weights (1/7), confirming that its selection reflects intrinsic low-tar, low-CAPEX, and small-scale modularity advantages rather than subjective weighting—matching the commercial deployment evidence reported in [44].",
            "2. Compositional SHAP Screening and Syngas End-Use Classification (Fig. 8b): Applying the physics-informed higher heating value equation (HHV_s = 12.64 CO + 12.75 H2 + 39.82 CH4) and SHAP feedstock screening rules established by Velandia et al. [45] across 133 experimental gasification records confirms why direct ICE-CHP—rather than catalytic BioSNG or liquid fuels—is the optimal valorization route for PQI-54. Experimental pineapple leaf exhibits a high fixed-carbon-to-volatile-matter ratio (FC/VM = 0.484 > 0.20, analogous to olive husk in [45]), H/C_wt = 0.129, and high oxygenation (O/C_wt = 0.993). Under 400 °C air gasification (Config #2), this produces H2/CO = 0.839 and HHV_s = 7.82 MJ/Nm^3 (7.54–7.61 MJ/Nm^3 for Configs #1 and #3; vs. 5.91 MJ/Nm^3 for Colombian coffee stems [43]), situating PQI-54 unambiguously inside Velandia et al.'s [45] Heat/Power (CHP) application domain (H2/CO < 1.6), far from the catalytic H2/CO ≈ 2.0 (methanol/FT) and H2/CO ≈ 3.0 (BioSNG) regimes that require energy-intensive steam/O2 gasification of low-FC/VM feedstocks such as sawdust or miscanthus.",
            "3. Counterfactual ReCiPe 2016 Net LCIA — ZNI Diesel vs. SIN Hydro Grid (Fig. 8c–d): Following the net counterfactual LCIA formalism of García-Freites [46,48], the net environmental change per kWh delivered in impact category k is evaluated relative to the displaced rural reference system (combining electricity generation and baseline residue disposal via open-burning/field decay):",
            "EQ: Delta I_k = I_k(Bioenergy CHP+BESS) - [ I_k(Ref. Power) + I_k(Residue Disposal) + I_k(Aux. Heat) ]   (12)",
            "Benchmarking our validated ReCiPe 2016 Midpoint (H) lifecycle inventory against both off-grid ZNI diesel (E0: 0.950 kg CO2e/kWh well-to-wheel, including fluvial fuel logistics) and Colombia's hydro-dominated interconnected grid (SIN: 0.164 kg CO2e/kWh [2]) unveils a striking quantitative convergence with [46,48]. In stand-alone mode without storage (E1), burning 26.97 kL/yr of low-load and start-up diesel elevates lifecycle GWP100 to 0.278 kg CO2e/kWh—triggering a +69.6% GHG penalty relative to the Colombian SIN grid that reproduces the +68% SIN carbon trap identified for Colombian coffee-stem CHP [46]. Integrating the 150 kWh LiFePO4 BESS (E2) directly fulfills the operational mitigation pathway recommended in [46,48] (minimizing fossil start-ups), cutting lifecycle GWP100 to 0.053 kg CO2e/kWh (-94.4% vs. ZNI diesel and -67.6% even vs. the SIN hydro grid), and reaching net carbon-negative performance (-0.015 kg CO2e/kWh) when surplus heat and biochar soil credits are accounted for. Across the full ReCiPe 2016 suite (Fig. 8d), E2 reduces 7 of 8 midpoint categories against ZNI diesel—including Fossil Resource Scarcity (-95.8%), Particulate Matter Formation (-74.0%), Terrestrial Acidification (-71.3%), Photochemical Ozone (-65.9%), Freshwater Ecotoxicity (-51.1%), and Freshwater Eutrophication (-25.8%)—while transparently quantifying a +64.6% Mineral Resource Scarcity (MRS) burden-shifting trade-off attributable to LiFePO4 battery manufacturing (echoing the metal-depletion trade-off highlighted in [46]).",
            "4. Quantitative UN SDG 2030 Alignment (Closing the Indexing Gap of [48]): In proposing a four-dimensional sustainability framework linking Colombian agricultural-residue gasification to the 2030 Agenda, García-Freites [48] explicitly identified as an open research frontier the need to reinforce qualitative SDG linkages with quantitative performance indexes. Table 9 directly closes this gap by mapping our verified thermochemical, stochastic DES, after-tax/social TEA, and ReCiPe 2016 indicators onto eight core UN SDG targets (SDGs 2, 3, 7, 8, 10, 12, 13, and 15).",
        ]),
        ("4.8 Second-Law exergy balance, conservative multi-feedstock stress testing, and gas-cleanup verification", [
            "To verify strict thermodynamic robustness beyond First-Law energy indicators and preempt upper-bound equilibrium bias, we conducted a Second-Law exergy audit (Szargut chemical exergy correlation beta = [1.044 + 0.0160(H/C) - 0.3493(O/C)(1 + 0.0531 H/C) + 0.0493(N/C)] / [1 - 0.4124(O/C)], T0 = 298.15 K) coupled with a simultaneous conservative stress test (reducing equilibrium temperature from 950 °C throat reference to T_eq = 850 °C strictly beneath the <= 880 °C ash-grate anti-slagging ceiling, increasing gasifier wall heat losses from 2% to 7%, derating 115 kWe ICE electrical efficiency from 35.8% to 29.0%, and lowering fixed CH4 from 3.0% to 2.0%):",
            "EQ: eta_ex,gasif = Ex_syn,ch / (beta * m_bm * LHV_bm) ;  eta_ex,CHP = [ W_e + Q_DH * (1 - T_0 / T_th) ] / Ex_bm   (13)",
            "Three critical insights emerge from Table 10 across five independent empirical pineapple-biomass studies [49–53]. First, our assumed PQI-54 dry-basis HHV (17.76 MJ/kg at 4.50% TGA ash) is demonstrably conservative—sitting 5.3–6.4% below direct bomb calorimetry of Malaysian MD2 pineapple leaf (18.75 MJ/kg at 7.35% ash, FC = 34.16% [49]; note that closing Table 1 of [49] by O-difference gives 18.65 MJ/kg via Channiwala–Parikh) and ash-adjusted Costa Rican pineapple stubble (15.1 +/- 0.8 MJ/kg at 12.9% moisture = 17.34 MJ/kg db at 12.7% ash -> ~18.98 MJ/kg db at 4.50% ash [51]). Second, distinguishing the reactor-exit HGE (96.0%) from the external control-volume HGE_net (deducting the 9.92 kW recycled air-preheating enthalpy) yields strictly First-Law-consistent values of 91.1% (base) and 86.1% (conservative), while Second-Law exergy efficiencies reach eta_ex,gasif = 70.0% / eta_ex,CHP = 33.8% (base) and 65.7% / 27.2% (conservative)—closely matching MD2 leaf (66.5% / 27.6% [49]), with dominant irreversibilities located in the ICE+HX (36–39% of Ex_bm) and gasifier (27–31%). Under the conservative stress test, ER shifts into the standard commercial downdraft window (0.263), dry LHV moderates to 6.23 MJ/Nm^3, feed rises to 123.6 kg/h wb (still 3.44x beneath the 425 kg/h ceiling [47]), and pre-drying remains 100% self-sufficient (+16.8 kWth surplus; corroborated by experimental Krischer drying measurements of only 0.734 MJ/kg to reach 15–20% moisture in Costa Rican stubble [51]). Third, cross-study CHNS records [49,50,53] reveal higher native fuel-N (0.80–1.78%) and fuel-S (0.04–0.36%) than woody baselines—raising raw syngas H2S to 100–602 ppmv and NH3 to 6,300–7,890 ppmv—which quantitatively mandates our wet scrubber plus activated-carbon/iron-oxide polishing bed (G-604/G-606), while XRF mineral profiles confirming SiO2 (7.8–11.2%) and K2O [50] alongside high soil-driven ash in unwashed field stubble (6.7–19.1% [50,51]; 30.1% in roots [49]) establish a clean-leaf harvesting specification (< 8% ash, root-free) and 15–18% wb dryer exit target (where even 11.4%-ash stubble retains +24.9 kWth drying surplus).",
        ]),
    ]),

    ("5. Practical Engineering Implications, Limitations, and Future Work", [
        ("5.1 Operational safeguards, modular numbering-up, and regional ZNI replicability", [
            "Translating these findings into reliable field operation in tropical ZNI environments hinges on three practical engineering safeguards: (i) integrating automated bed thermocouples and a reciprocating movable grate in G-604 to enforce the experimentally derived <= 880 °C anti-slagging ceiling against potassium carbonates; (ii) deploying a closed-loop wet Venturi scrubber plus replaceable biomass polishing filter (G-606) with regular condensate management to guarantee engine-grade syngas (< 50 mg/Nm^3 tar); and (iii) maintaining strict silo inventory management (>= 6.0 t DM covered dry storage) paired with an emergency 20 kWth diesel start-up pilot burner on G-601 as a secondary safeguard against extreme > 7-day meteorological harvest disruptions.",
            "Consistent with the global outlook of Silva et al. [47]—who emphasize that small-scale gasifiers (< 200 kWe) are pivotal for decentralized off-grid electrification in developing regions where grid extension is uneconomic—and combining the modular 'numbering-up' paradigm of Cardona-Giraldo et al. [44] with the conservative 50% soil-conservation residue removal cap of García-Freites et al. [43,48], Colombia's pineapple cultivation (~33,000 ha, ~237.6 kt DM/yr gross post-harvest leaves -> 118.8 kt DM/yr sustainable supply) could support up to 534 standardized 115 kWe CHP+BESS modules (61.4 MWe installed, 140.3 kt CO2e/yr mitigation). Targeting solely the ~25% share located in off-grid ZNI and rural agro-processing corridors (Chocó, Urabá, Meta, Cauca, Putumayo) represents 134 modular plants (15.4 MWe), displacing 13.13 ML/yr of imported fluvial diesel and avoiding 35.2 kt CO2e/yr (Table 8), with direct replicability across tropical pineapple, palm, coffee, cacao, and cassava frontiers where diesel tariffs exceed $0.22/kWh.",
        ]),
        ("5.2 Methodological limitations and future research directions", [
            "Four methodological boundaries warrant transparent acknowledgement and guide future work. First, thermochemical Models M1–M3 rely on modified equilibrium and empirical pyrolysis splits rather than reactive CFD tar-cracking kinetics [19,47]; while downdraft fixed-bed reactors naturally yield low tar concentrations (0.015–3.0 g/Nm^3 [47])—justifying thermodynamic equilibrium for feasibility-level syngas and energy balances [48]—coupling 3D Eulerian–Eulerian CFD with Design of Experiments (DoE) [47] and 500-hour pilot endurance trials on PQI-54 leaves is recommended to quantify raw tar speciation and bed pressure drop. Second, Coats–Redfern kinetic parameters were derived at a single heating rate (10 °C/min) in air; future work should conduct multi-heating-rate TGA (5, 10, 20, 30 °C/min) under inert (N2) and air atmospheres for isoconversional modeling (KAS/FWO [28]) alongside XRF ash fusion analysis. Third, in line with [48], our ReCiPe 2016 LCA adopts a cradle-to-gate boundary due to scarce primary LCI inventories for small-scale gasifier dismantling and end-of-life recycling in Colombia, while our LCOE metric remains strictly comparable against ZNI diesel because bioenergy CHP+BESS is dispatchable and requires zero centralized transmission expansion [48]. Fourth, coupling physics-informed ML surrogates (CatBoost–SHAP [45]) with electro-thermal battery degradation sub-models inside the SimPy DES twin will enable real-time feedstock blending and predictive maintenance.",
        ]),
    ]),

    ("6. Conclusions", [
        ("", [
            "This study established an experimentally anchored thermochemical, stochastic discrete-event, and after-tax techno-economic optimization framework for an off-grid 115 kWe pineapple-leaf downdraft gasification–ICE CHP system with LiFePO4 battery storage in Non-Interconnected Zones. The main conclusions are:",
            "1. Experimental air-TGA (10 °C/min to 900 °C) proves that Colombian pineapple leaf (PQI-54) contains 4.50% db residual ash—39.0% lower than literature crown benchmarks—cutting the alkali slagging index by 43.5% (to 0.963 kg K2O/GJ). Complete organic devolatilization reaches 92.3% by 450 °C (E_a = 80.05 kJ/mol, R^2 = 0.9971), while a 0.91% carbonate decomposition drop above 800 °C empirically anchors a <= 880 °C reduction-zone ceiling.",
            "2. Across three validated thermochemical models, 400 °C air-preheated gasification (Config #2) achieves 7.23 MJ/Nm^3 dry syngas LHV, 84.74% CGE, 96.00% Hot Gas Efficiency (HGE), 94.65% Carbon Conversion Efficiency (CCE), 30.34% electrical efficiency, and 69.96% overall CHP efficiency (0.719 kg DM/kWh; 94.0 kg/h wb feed, 4.5x below the 425 kg/h downdraft ceiling [47]; +24.4 pp overall CHP efficiency vs. Colombian coffee-stem benchmarks [43,48]). Mechanical pressing to 35% TS (65% wb) converts an unfeasible -42.5 kWth raw-leaf drying deficit into a 100% self-sufficient thermal loop with +21.1 kWth (+37.9 MWh_th/yr) clean surplus.",
            "3. Multi-objective hourly DES optimization (438,000 h/scenario) identifies an exact Pareto knee at 150 kWh LiFePO4 BESS: bridging overnight < 40.3 kWe turn-down troughs lifts off-grid renewable autonomy from 73.12% (stand-alone CHP) to 97.83 +/- 0.24%, slashing diesel consumption by 97.8% (to 2,175 L/yr), avoiding 262.7 t CO2e/yr, and preserving 89.5% of pressed cake for animal feed.",
            "4. Dynamic stress-testing reveals an emergent 'pre-drying thermal deadlock' cliff under 5-day rainy-season harvest interruptions: silos <= 5.0 t DM suffer 5,170–5,244 h/yr stockouts as gasifier shutdown cuts off pre-dryer heat, whereas a 6.0 t DM buffer silo ($14.0k) prevents deadlock completely (0.0 h/yr stockout).",
            "5. Under 15-year after-tax discounted TEA, Colombian Law 1715/2099 alone adds +$124.3k to NPV, achieving bankable private viability at 0% FAZNI (+$204.8k NPV, 25.4% IRR, 5.93 yr DPB, $0.270/kWh, 99.85% Monte Carlo viability). Combining Law 1715 with a 30% FAZNI grant cuts LCOE by 50.2% vs. diesel ($0.217/kWh, outperforming Colombian coffee-stem LCOE benchmarks of $0.22–$0.33/kWh [48]), yielding +$280.0k NPV, 33.8% IRR, reinvestment-neutral MIRR = 22.20% (social MIRR = 16.99% vs. 12% DNP TSD [47]), 3.99 yr DPB, -$182.3/t CO2e abatement cost, and 100.0% financial viability across 10,000 stochastic trials.",
            "6. Controlled subsystem ablation (A0–A4) confirms strict complementarity and tropical lifecycle dominance: the 150 kWh climate-controlled LiFePO4 BESS independently yields +$89.64k incremental NPV (41.92% IRR, 3.14 yr DPB, diesel break-even $0.125/kWh, 100.0% Monte Carlo viability at 0% FAZNI and VOLL = $0), outperforming Lead-Acid OPzS by +$18.59k and non-climatized LiFePO4 by +$10.51k, while the $18.5k ATS/SCADA switchgear pays back on process continuity above just $372.3 per avoided batch disruption.",
            "7. Cross-cutting multicriteria, ML screening, counterfactual LCA, and UN SDG 2030 analyses validate system selection and policy impact: AHP–Entropy–TOPSIS (CR = 0.0068, 50,000 MC runs [44]) ranks Downdraft #1 (C* = 0.8815, P(#1) = 100%); SHAP compositional screening [45] confirms PQI-54 (FC/VM = 0.484, H2/CO = 0.839, HHV_s = 7.82 MJ/Nm^3) is matched to Heat/Power (CHP); ReCiPe 2016 counterfactual LCA [46,48] proves that BESS integration resolves Colombia's +69.6% SIN hydro-grid carbon trap (0.053 kg CO2e/kWh, -94.4% vs. ZNI diesel, with +64.6% MRS mineral trade-off); and quantitative SDG 2030 indexing (Table 9) closes the multidimensional gap identified by [48] across eight verified UN targets, supporting 134 ZNI plants nationally (15.4 MWe, 13.13 ML/yr diesel displaced).",
        ]),
    ]),
]

TABLE9_HEADER = ["UN SDG & Official Target", "Sustainability Dimension", "Verified Pineapple CHP–BESS Indicator (Bajo Atrato ZNI)", "Quantified Impact vs. E0 Diesel Baseline"]
TABLE9_ROWS = [
    ["SDG 7 (Targets 7.1, 7.2): Clean Energy", "Technical / Energy", "Firm renewable autonomy; off-grid LCOE (30% FAZNI + Law 1715)", "97.83% autonomy; LCOE $0.217/kWh (-50.2% vs. $0.436/kWh); 0 blackouts"],
    ["SDG 13 (Target 13.2): Climate Action", "Environmental (LCA)", "Net LCIA GWP100 (ReCiPe 2016 H); Marginal Abatement Cost", "0.053 kg CO2e/kWh (-94.4% vs. E0; -0.015 w/ biochar); MAC -$182.3/t CO2e"],
    ["SDG 3 (Target 3.9): Good Health", "Environmental / Health", "Particulate Matter (PMFP) & Photochemical Ozone (HOFP)", "-74.0% PM2.5-eq and -65.9% NOx-eq vs. diesel & open field burning"],
    ["SDG 8 (Targets 8.2, 8.3): Decent Work", "Economic / Social", "After-tax NPV, MIRR (Eq. 11), DNP Social VPNS & rural jobs", "NPV +$280.0k (MIRR 22.2%); Social VPNS +$375.3k (B/C 1.57); 2.25 FTE"],
    ["SDG 2 (Targets 2.3, 2.4): Zero Hunger", "Agro-Food Nexus", "Zero-cost leaf valorization + ruminant feed cake preservation", "100% leaves (222.2 t DM/yr) valorized; 89.5% cake S-502 preserved"],
    ["SDG 12 (Targets 12.2, 12.5): Circularity", "Resource Efficiency", "Hot Gas Efficiency (HGE), Carbon Conversion (CCE) & waste", "HGE 96.0%, CCE 94.65%, 5.35% C -> K-rich biochar/ash soil amendment"],
    ["SDG 10 (Targets 10.1, 10.2): Equality", "Territorial ZNI Equity", "Cooperative ESAL governance & FSSRI public subsidy savings", "State FAZNI grant recovered <1.8 yr via 97.3 kL/yr displaced ZNI diesel"],
    ["SDG 15 (Targets 15.1, 15.2): Land Life", "Ecosystem Protection", "50% residue soil-cover cap [43,48] & Freshwater Ecotoxicity", "50% field mulch retained for soil organic carbon; -51.1% FETP impact"],
]

TABLE10_HEADER = ["Scenario / Empirical Pineapple Feedstock", "Ash / HHV (MJ/kg db)", "ER / LHV (MJ/Nm3)", "CGE / HGE_net (%)", "eta_ex,g / CHP (%)", "Feed (kg/h wb) / Dry Surp."]
TABLE10_ROWS = [
    ["PQI-54 Base (M3: 950 °C throat, 2% loss, 35.8% ICE)", "4.50% / 17.76", "0.213 / 7.23", "84.7 / 91.1", "70.0 / 33.8", "94.0 (4.52x) / +21.1 kW"],
    ["PQI-54 Conservative R2 (850 °C, 7% loss, 29% ICE, 2% CH4)", "4.50% / 17.76", "0.263 / 6.23", "79.5 / 86.1", "65.7 / 27.2", "123.6 (3.44x) / +16.8 kW"],
    ["PQI-54 Realistic N/S (N=1.40%, S=0.20%, Conserv. R2)", "4.50% / 17.88", "0.264 / 6.21", "79.6 / 86.2", "66.0 / 27.3", "122.5 (3.47x) / +18.2 kW"],
    ["MD2 Leaf (Mansor 2018 [49], O by diff., Conserv. R2)", "7.35% / 18.75*", "0.267 / 6.20", "80.0 / 86.6", "66.5 / 27.6", "117.2 (3.63x) / +25.2 kW"],
    ["Crown+Peel (Kamusoko 2025 [53] + 4.5% ash, Conserv. R2)", "4.50% / 16.37", "0.260 / 6.14", "78.7 / 85.5", "64.1 / 26.6", "135.3 (3.14x) / +1.9 kW"],
    ["CR Stubble (Montenegro 2021 [50], unwashed, Conserv. R2)", "11.36% / 14.18", "0.265 / 5.91", "77.4 / 84.8", "61.5 / 25.5", "160.0 (2.66x) / -29.7 (+24.9@18%)"],
]

FIGURE_CAPTIONS = [
    ("paper_fig1_pfd_chp_pineapple_en.png",
     "Fig. 1. Process Flow Diagram (PFD) and nominal full-load mass and energy balance (115 kWe, Config #2 Air 400 °C) of the off-grid pineapple-leaf downdraft gasification–ICE CHP and 150 kWh LiFePO4 BESS system (Areas 610–640)."),
    ("paper_fig2_tga_kinetics_en.png",
     "Fig. 2. Experimental thermal characterization of Colombian pineapple leaf (PQI-54, air atmosphere, beta = 10 °C/min): (a) TGA, DTG, and DTA profiles showing 92.3% organic loss by 450 °C, 4.50% db ash, and 880 °C anti-slagging ceiling; (b) Coats–Redfern kinetic fits for Stage I devolatilization and Stage II char oxidation; (c) dry-basis proximate composition benchmark against literature pineapple and woody biomasses."),
    ("paper_fig3_thermochem_predrying_en.png",
     "Fig. 3. Cross-validated thermochemical gasification and pre-drying closure for pineapple leaf (PQI-54): (a) Model M1 (modified Gibbs) syngas LHV and CGE vs. ER; (b) Model M2 (rectified stoichiometric equilibrium) dry syngas molar fractions and LHV vs. product temperature; (c) Model M3 self-sufficient pre-drying thermal balance at 115 kWe contrasting 35% TS pressed vs. 73% wb raw feedstock; (d) Model M3 configuration selection (#1–#3)."),
    ("paper_fig4_pareto_opt_bess_silo_en.png",
     "Fig. 4. Multi-objective hourly DES optimization (10 CRN campaigns, 87,600 h/point): (a) 15-year NPV and renewable autonomy vs. LiFePO4 BESS capacity showing the 150 kWh optimal knee; (b) LCOE vs. autonomy Pareto fronts (0% and 30% FAZNI) against baseline diesel; (c) autonomy robustness across 30–45% gasifier turn-down constraints; (d) dry buffer silo threshold (>= 6.0 t DM) eliminating rainy-season pre-drying thermal deadlock under a 5-day harvest outage."),
    ("paper_fig5_hourly_des_dispatch_en.png",
     "Fig. 5. Coupled 50-campaign hourly stochastic SimPy DES dispatch (438,000 h/scenario): (a) 48-hour May peak-season dispatch in stand-alone E1 highlighting nocturnal low-load (< 40.3 kWe) diesel fallback; (b) hybrid E2 dispatch showing BESS peak/valley bridging and SOC trajectory; (c) 365-day dry silo inventory and cumulative thermal pre-drying closure in E2 (+37.9 MWh_th/yr surplus); (d) 50-year stochastic autonomy, diesel consumption, and avoided GHG summary."),
    ("paper_fig6_tea_tornado_mc_en.png",
     "Fig. 6. 15-year after-tax techno-economic assessment and risk certification (USD, WACC 15%, Tax 35%): (a) bottom-up FCI breakdown of hybrid module E2 ($368k); (b) cumulative discounted free cash flows quantifying Law 1715/2099 and 30% FAZNI leverage; (c) +/-25% Tornado sensitivity analysis across seven financial drivers; (d) 10,000-iteration Monte Carlo NPV distributions and 5% Value-at-Risk thresholds."),
    ("paper_fig7_ats_bess_ablation_en.png",
     "Fig. 7. Controlled subsystem ablation of ATS/SCADA switchgear (G-609) and containerized LiFePO4 BESS (G-610) at 0% FAZNI (Law 1715/2099, WACC 15%): (a) 15-year fuel-only vs. VOLL/batch-risk NPV, LCOE, and autonomy across A0–A4; (b) incremental cumulative discounted cash flows showing 2.10–4.15 yr payback and Year-10 cell replacement; (c) tropical Arrhenius chemistry and HVAC comparison (LFP+HVAC vs. No-HVAC vs. OPzS); (d) 5,000-iteration Monte Carlo incremental NPV distributions and analytical break-even floors."),
    ("paper_fig8_mcdm_ml_lca_en.png",
     "Fig. 8. Cross-cutting validation against Colombian bioenergy frameworks [43,44,45,46]: (a) AHP–Entropy–TOPSIS gasifier ranking (CR = 0.0068, 50,000 Monte Carlo +/-10% trials) confirming Downdraft #1; (b) Velandia et al. [45] syngas end-use classification map placing air-blown PQI-54 in the Heat/Power (CHP) domain; (c) counterfactual well-to-wheel GWP100 contrasting ZNI diesel, Colombian SIN hydro grid, E1 (carbon trap), and E2 (BESS-enabled mitigation); (d) ReCiPe 2016 midpoint trade-offs highlighting -94.4% GWP100 and -74.0% PMFP alongside +64.6% MRS mineral burden-shifting."),
]


# ==============================================================================
# 1. WORD (.DOCX) BUILDER — ELSEVIER PUBLICATION STYLE
# ==============================================================================
def set_cell_shading(cell, hex_color):
    shading = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{hex_color}"/>')
    cell._tc.get_or_add_tcPr().append(shading)


def set_table_borders(table):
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


def docx_unicode(s: str) -> str:
    """Convert plain ASCII chemical/math notation into crisp Unicode for Word (.docx)."""
    out = str(s)
    word_reps = [
        ("+/-", "±"), ("<=", "≤"), (">=", "≥"), ("!=", "≠"),
        ("<->", "↔"), ("->", "→"),
        ("CO2e", "CO₂e"), ("CO2", "CO₂"), ("K2O", "K₂O"), ("SiO2", "SiO₂"),
        ("CaCO3", "CaCO₃"), ("K2CO3", "K₂CO₃"), ("LiFePO4", "LiFePO₄"),
        ("H2O", "H₂O"), ("CH4", "CH₄"), ("Nm^3", "Nm³"), ("R^2", "R²"),
        ("10^-6", "10⁻⁶"), ("10^-7", "10⁻⁷"), ("10^7", "10⁷"), ("10^25", "10²⁵"),
        ("min^-1", "min⁻¹"), ("mol^-1", "mol⁻¹"), ("K^-1", "K⁻¹"), ("°C^-3", "°C⁻³"),
        ("eta_CHP", "η_CHP"), ("eta_e", "η_e"), ("eta_dryer", "η_dryer"),
        ("eta_ch", "η_ch"), ("eta_dis", "η_dis"),
        ("Delta T_1/2", "ΔT₁/₂"), ("Delta Q_margin", "ΔQ_margin"), ("Delta CO2e", "ΔCO₂e"),
    ]
    for a, b in word_reps:
        out = out.replace(a, b)
    # Word-boundary safe replacements for standalone units/species
    out = re.sub(r"\bH2\b", "H₂", out)
    out = re.sub(r"\bN2\b", "N₂", out)
    out = re.sub(r"\bO2\b", "O₂", out)
    out = re.sub(r"\buV\b", "µV", out)
    out = re.sub(r"\bum\b", "µm", out)
    out = re.sub(r"\bbeta\b", "β", out)
    out = re.sub(r"\balpha\b", "α", out)
    return out


def add_styled_table(doc, title_text, headers, rows, font_size=8.2):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(8)
    p.paragraph_format.space_after = Pt(3)
    p.paragraph_format.keep_with_next = True
    r = p.add_run(docx_unicode(title_text))
    r.bold = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(9.5)
    r.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    tbl = doc.add_table(rows=1 + len(rows), cols=len(headers))
    tbl.alignment = WD_TABLE_ALIGNMENT.CENTER
    set_table_borders(tbl)

    # Header row
    hdr_cells = tbl.rows[0].cells
    for j, h in enumerate(headers):
        set_cell_shading(hdr_cells[j], "1E3A5F")
        hdr_cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        cp = hdr_cells[j].paragraphs[0]
        cp.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
        cp.paragraph_format.space_before = Pt(2)
        cp.paragraph_format.space_after = Pt(2)
        run = cp.add_run(docx_unicode(h))
        run.bold = True
        run.font.name = "Times New Roman"
        run.font.size = Pt(font_size)
        run.font.color.rgb = RGBColor(0xFF, 0xFF, 0xFF)

    for i, row in enumerate(rows):
        cells = tbl.rows[i + 1].cells
        bg = "F8FAFC" if i % 2 == 1 else "FFFFFF"
        if any(tag in row[0] for tag in ("*", "E2:", "Optimal Pareto")):
            bg = "ECFDF5"
        for j, val in enumerate(row):
            set_cell_shading(cells[j], bg)
            cells[j].vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            cp = cells[j].paragraphs[0]
            cp.alignment = WD_ALIGN_PARAGRAPH.LEFT if j == 0 else WD_ALIGN_PARAGRAPH.CENTER
            cp.paragraph_format.space_before = Pt(1.8)
            cp.paragraph_format.space_after = Pt(1.8)
            run = cp.add_run(docx_unicode(str(val)))
            run.font.name = "Times New Roman"
            run.font.size = Pt(font_size)
            if j == 0 and ("*" in val or "Optimal" in val):
                run.bold = True

    sp = doc.add_paragraph()
    sp.paragraph_format.space_after = Pt(4)


def add_figure_block(doc, img_name, caption, width_in=6.35):
    img_path = os.path.join(SCRIPT_DIR, img_name)
    p_img = doc.add_paragraph()
    p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_img.paragraph_format.space_before = Pt(8)
    p_img.paragraph_format.space_after = Pt(3)
    p_img.paragraph_format.keep_with_next = True
    p_img.add_run().add_picture(img_path, width=Inches(width_in))

    p_cap = doc.add_paragraph()
    p_cap.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_cap.paragraph_format.space_before = Pt(0)
    p_cap.paragraph_format.space_after = Pt(10)
    r = p_cap.add_run(docx_unicode(caption))
    r.italic = True
    r.font.name = "Times New Roman"
    r.font.size = Pt(9.0)
    r.font.color.rgb = RGBColor(0x33, 0x41, 0x55)


def build_docx(out_path):
    doc = Document()
    for sec in doc.sections:
        sec.top_margin = Inches(0.85)
        sec.bottom_margin = Inches(0.85)
        sec.left_margin = Inches(0.85)
        sec.right_margin = Inches(0.85)

    normal = doc.styles["Normal"]
    normal.font.name = "Times New Roman"
    normal.font.size = Pt(10.5)
    normal.paragraph_format.line_spacing = 1.18

    # Journal Target Header
    p_top = doc.add_paragraph()
    p_top.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    r_top = p_top.add_run("Manuscript prepared for submission to Energy Conversion and Management (Elsevier)")
    r_top.italic = True
    r_top.font.size = Pt(8.8)
    r_top.font.color.rgb = RGBColor(0x47, 0x55, 0x69)

    # Title
    p_t = doc.add_paragraph()
    p_t.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_t.paragraph_format.space_before = Pt(6)
    p_t.paragraph_format.space_after = Pt(8)
    rt = p_t.add_run(TITLE)
    rt.bold = True
    rt.font.size = Pt(14.5)
    rt.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    # Authors placeholder
    p_au = doc.add_paragraph()
    p_au.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_au.paragraph_format.space_after = Pt(4)
    r_au = p_au.add_run("[Author 1 Name]a,*, [Author 2 Name]a, [Author 3 Name]b")
    r_au.font.size = Pt(10.5)
    r_au.bold = True

    p_aff = doc.add_paragraph()
    p_aff.alignment = WD_ALIGN_PARAGRAPH.CENTER
    p_aff.paragraph_format.space_after = Pt(8)
    r_aff = p_aff.add_run(
        "a [Department of Chemical / Process Engineering, University Name, City, Country]\n"
        "b [Research Group / Co-author Affiliation, City, Country]\n"
        "* Corresponding author. E-mail address: [corresponding.author@university.edu] | ORCID: [0000-0000-0000-0000]"
    )
    r_aff.italic = True
    r_aff.font.size = Pt(9.0)
    r_aff.font.color.rgb = RGBColor(0x33, 0x41, 0x55)

    # Highlights
    p_hl_h = doc.add_paragraph()
    p_hl_h.paragraph_format.space_before = Pt(6)
    p_hl_h.paragraph_format.space_after = Pt(3)
    rh = p_hl_h.add_run("Highlights")
    rh.bold = True
    rh.font.size = Pt(11.5)
    rh.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
    for hl in HIGHLIGHTS:
        p = doc.add_paragraph(style="List Bullet")
        p.paragraph_format.space_before = Pt(1)
        p.paragraph_format.space_after = Pt(1.5)
        r = p.add_run(docx_unicode(hl))
        r.font.size = Pt(10.0)

    # Graphical Abstract
    add_figure_block(doc, "paper_graphical_abstract_en.png",
                     "Graphical Abstract. Integrated experimental-to-financial multiscale optimization of the off-grid 115 kWe pineapple-leaf gasification–ICE CHP and 150 kWh LiFePO4 BESS system for Non-Interconnected Zones.",
                     width_in=6.5)

    # Abstract
    p_ab_h = doc.add_paragraph()
    p_ab_h.paragraph_format.space_before = Pt(6)
    p_ab_h.paragraph_format.space_after = Pt(3)
    ra = p_ab_h.add_run("Abstract")
    ra.bold = True
    ra.font.size = Pt(11.5)
    ra.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)

    p_ab = doc.add_paragraph()
    p_ab.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    p_ab.paragraph_format.space_after = Pt(6)
    p_ab.add_run(docx_unicode(ABSTRACT))

    p_kw = doc.add_paragraph()
    p_kw.paragraph_format.space_after = Pt(10)
    rkw1 = p_kw.add_run("Keywords: ")
    rkw1.bold = True
    p_kw.add_run("; ".join(KEYWORDS) + ".")

    # Nomenclature
    add_styled_table(doc, "Nomenclature and Abbreviations",
                     ["Symbol", "Description (Units)", "Acronym", "Definition"],
                     NOMENCLATURE_ROWS, font_size=8.0)

    doc.add_page_break()

    # Main IMRaD Body with exact placement of Tables 1–6 & Figures 1–6
    for sec_title, subsections in SECTIONS:
        p_s = doc.add_paragraph()
        p_s.paragraph_format.space_before = Pt(12)
        p_s.paragraph_format.space_after = Pt(4)
        p_s.paragraph_format.keep_with_next = True
        rs = p_s.add_run(sec_title)
        rs.bold = True
        rs.font.size = Pt(12.5)
        rs.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

        for sub_title, paras in subsections:
            if sub_title:
                p_sub = doc.add_paragraph()
                p_sub.paragraph_format.space_before = Pt(8)
                p_sub.paragraph_format.space_after = Pt(3)
                p_sub.paragraph_format.keep_with_next = True
                rsub = p_sub.add_run(sub_title)
                rsub.bold = True
                rsub.font.size = Pt(11.0)
                rsub.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)

            for para in paras:
                if para.startswith("EQ: "):
                    p_eq = doc.add_paragraph()
                    p_eq.alignment = WD_ALIGN_PARAGRAPH.CENTER
                    p_eq.paragraph_format.space_before = Pt(4)
                    p_eq.paragraph_format.space_after = Pt(4)
                    req = p_eq.add_run(docx_unicode(para[4:]))
                    req.italic = True
                    req.font.name = "Cambria Math"
                    req.font.size = Pt(10.0)
                else:
                    p = doc.add_paragraph()
                    p.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                    p.paragraph_format.space_after = Pt(5)
                    p.add_run(docx_unicode(para))

            # Contextual Table & Figure Placement
            if sub_title.startswith("2.2 "):
                add_figure_block(doc, FIGURE_CAPTIONS[0][0], FIGURE_CAPTIONS[0][1], width_in=6.55)
            elif sub_title.startswith("4.1 "):
                add_styled_table(doc, "Table 1. Proximate, ultimate, heating-value, and alkali slagging characterization of experimental pineapple leaf (PQI-54) vs. literature benchmarks.",
                                 TABLE1_HEADER, TABLE1_ROWS, font_size=7.8)
                add_figure_block(doc, FIGURE_CAPTIONS[1][0], FIGURE_CAPTIONS[1][1], width_in=6.5)
            elif sub_title.startswith("4.2 "):
                add_styled_table(doc, "Table 2. Validation of thermochemical Models M1–M3 against published experimental and numerical gasification benchmarks.",
                                 TABLE2_HEADER, TABLE2_ROWS, font_size=8.0)
                add_styled_table(doc, "Table 3. Integrated 115 kWe CHP gasification performance and coupled pre-drying closure (Model M3) across feedstocks and configurations (* selected design).",
                                 TABLE3_HEADER, TABLE3_ROWS, font_size=7.8)
                add_figure_block(doc, FIGURE_CAPTIONS[2][0], FIGURE_CAPTIONS[2][1], width_in=6.45)
            elif sub_title.startswith("4.3 "):
                add_styled_table(doc, "Table 4. Multi-objective Pareto optimization across BESS capacity, dry silo buffer (5-day rainy-season outage), and turn-down constraints (* selected Pareto knee).",
                                 TABLE4_HEADER, TABLE4_ROWS, font_size=7.8)
                add_figure_block(doc, FIGURE_CAPTIONS[3][0], FIGURE_CAPTIONS[3][1], width_in=6.45)
            elif sub_title.startswith("4.4 "):
                add_styled_table(doc, "Table 5. Coupled 50-campaign stochastic SimPy DES operational, biomass preservation, thermal closure, and GHG summary (438,000 h/scenario).",
                                 TABLE5_HEADER, TABLE5_ROWS, font_size=7.8)
                add_figure_block(doc, FIGURE_CAPTIONS[4][0], FIGURE_CAPTIONS[4][1], width_in=6.45)
            elif sub_title.startswith("4.5 "):
                add_styled_table(doc, "Table 6. 15-year after-tax discounted techno-economic comparison (USD @ 4,150 COP/USD, WACC 15%, Tax 35%) and 10,000-run Monte Carlo viability (* includes 19% VAT without Law 1715; ** policy benchmark).",
                                 TABLE6_HEADER, TABLE6_ROWS, font_size=7.6)
                add_figure_block(doc, FIGURE_CAPTIONS[5][0], FIGURE_CAPTIONS[5][1], width_in=6.5)
            elif sub_title.startswith("4.6 "):
                add_styled_table(doc, "Table 7. Controlled subsystem ablation (A0–A4) and pure incremental techno-economic evaluation of ATS/SCADA (G-609) and containerized LiFePO4 BESS (G-610) under Law 1715/2099 (0% FAZNI baseline, WACC 15%, 15-yr horizon; * selected optimal design).",
                                 TABLE7_HEADER, TABLE7_ROWS, font_size=7.3)
                add_figure_block(doc, FIGURE_CAPTIONS[6][0], FIGURE_CAPTIONS[6][1], width_in=6.5)
            elif sub_title.startswith("4.7 "):
                add_styled_table(doc, "Table 8. Cross-cutting validation summary: AHP–Entropy–TOPSIS gasifier selection [44], Velandia et al. [45] syngas end-use screening, ReCiPe 2016 counterfactual LCA trade-offs [46], and Colombian modular numbering-up potential [43].",
                                 TABLE8_HEADER, TABLE8_ROWS, font_size=7.3)
                add_styled_table(doc, "Table 9. Quantitative mapping of verified pineapple-leaf CHP–BESS performance indicators onto UN 2030 Sustainable Development Goals, directly resolving the qualitative-to-quantitative SDG indexing gap identified by García-Freites [48].",
                                 TABLE9_HEADER, TABLE9_ROWS, font_size=7.3)
            if sub_title.startswith("4.8 "):
                add_styled_table(doc, "Table 10. Second-Law exergy balance (Szargut, Eq. 13), external net HGE, and conservative multi-feedstock stress testing (850 °C, 7% wall loss, 29% ICE, 2% CH4) across five empirical pineapple-biomass studies [49–53]. (*Direct bomb calorimetry; drying surplus for 11.36%-ash stubble recovers to +24.9 kWth at 60%->18% wb.)",
                                 TABLE10_HEADER, TABLE10_ROWS, font_size=7.1)
                add_figure_block(doc, FIGURE_CAPTIONS[7][0], FIGURE_CAPTIONS[7][1], width_in=6.5)

    # Back Matter (CRediT, Competing Interests, Data Availability, Acknowledgments)
    back_sections = [
        ("CRediT Authorship Contribution Statement",
         "[Author 1 Name]: Conceptualization, Methodology, Software, Experimental Analysis, Formal Analysis, Investigation, Writing – Original Draft, Visualization. "
         "[Author 2 Name]: Supervision, Validation, Resources, Writing – Review & Editing. "
         "[Author 3 Name]: Methodology, Techno-Economic Review, Writing – Review & Editing."),
        ("Declaration of Competing Interest",
         "The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper."),
        ("Data Availability",
         "All experimental TGA/DTG/DTA thermogram summaries, Python thermochemical/SimPy DES/TEA/AHP–TOPSIS/ReCiPe 2016 source scripts, Pareto optimization outputs, and Supplementary Material (Tables S1–S5) are openly archived at https://github.com/juanmurcia-jpg/pineapple-leaf-chp-bess-zni to ensure full computational reproducibility."),
        ("Acknowledgments",
         "The authors acknowledge laboratory support for the air-TGA/DTG/DTA characterization of Ananas comosus leaf sample PQI-54-220214 and institutional support from [University / Funding Agency Placeholder]."),
    ]
    for bt, btxt in back_sections:
        p_bh = doc.add_paragraph()
        p_bh.paragraph_format.space_before = Pt(8)
        p_bh.paragraph_format.space_after = Pt(2)
        p_bh.paragraph_format.keep_with_next = True
        rb = p_bh.add_run(bt)
        rb.bold = True
        rb.font.size = Pt(11.0)
        rb.font.color.rgb = RGBColor(0x1E, 0x3A, 0x5F)
        p_bt = doc.add_paragraph()
        p_bt.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        p_bt.paragraph_format.space_after = Pt(4)
        p_bt.add_run(btxt)

    # References
    p_rh = doc.add_paragraph()
    p_rh.paragraph_format.space_before = Pt(10)
    p_rh.paragraph_format.space_after = Pt(4)
    p_rh.paragraph_format.keep_with_next = True
    rrh = p_rh.add_run("References")
    rrh.bold = True
    rrh.font.size = Pt(12.0)
    rrh.font.color.rgb = RGBColor(0x0F, 0x17, 0x2A)

    for idx, (_, typ, fields) in enumerate(BIBTEX_ENTRIES, start=1):
        pr = doc.add_paragraph()
        pr.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        pr.paragraph_format.left_indent = Inches(0.28)
        pr.paragraph_format.first_line_indent = Inches(-0.28)
        pr.paragraph_format.space_after = Pt(2.2)
        rr = pr.add_run(format_ref_text(idx, typ, fields))
        rr.font.size = Pt(8.8)

    doc.save(out_path)


# ==============================================================================
# 2. LATEX (.TEX) BUILDER — ELSEVIER ELSARTICLE-NUM
# ==============================================================================
def tex_escape(s: str) -> str:
    # Protect citations via temporary sentinel tokens before escaping text
    idx_to_key = {i + 1: k for i, (k, _, _) in enumerate(BIBTEX_ENTRIES)}
    cite_tokens = []

    def repl_cite(m):
        nums = [int(x.strip()) for x in m.group(1).split(",") if x.strip().isdigit()]
        keys = [idx_to_key[n] for n in nums if n in idx_to_key]
        if not keys:
            return m.group(0)
        tok = f"@@CITE{len(cite_tokens)}@@"
        cite_tokens.append(r"\cite{" + ",".join(keys) + "}")
        return tok

    out = re.sub(r"\[(\d+(?:,\s*\d+)*)\]", repl_cite, s)
    for ch, rep in [("&", r"\&"), ("%", r"\%"), ("$", r"\$"), ("#", r"\#"), ("_", r"\_")]:
        out = out.replace(ch, rep)

    # Clean scientific glyphs (word-boundary safe for short unit tokens!)
    replacements = [
        ("°C", r"$^\circ$C"),
        ("°", r"$^\circ$"),
        ("+/-", r"$\pm$"),
        ("<=", r"$\le$"),
        (">=", r"$\ge$"),
        ("!=", r"$\neq$"),
        ("<->", r"$\leftrightarrow$"),
        ("->", r"$\rightarrow$"),
        ("CO2e", r"CO$_2$e"),
        ("CO2", r"CO$_2$"),
        ("K2O", r"K$_2$O"),
        ("SiO2", r"SiO$_2$"),
        ("H2O", r"H$_2$O"),
        ("CH4", r"CH$_4$"),
        ("CaCO3", r"CaCO$_3$"),
        ("K2CO3", r"K$_2$CO$_3$"),
        ("LiFePO4", r"LiFePO$_4$"),
        ("Nm^3", r"Nm$^3$"),
        ("R^2", r"$R^2$"),
        ("10^-6", r"$10^{-6}$"),
        ("10^-7", r"$10^{-7}$"),
        ("10^7", r"$10^{7}$"),
        ("10^25", r"$10^{25}$"),
        ("—", "---"),
        ("–", "--"),
        ("• ", r"\noindent$\bullet$ "),
    ]
    for a, b in replacements:
        out = out.replace(a, b)

    out = re.sub(r"\bH2\b", r"H$_2$", out)
    out = re.sub(r"\bN2\b", r"N$_2$", out)
    out = re.sub(r"\bO2\b", r"O$_2$", out)
    out = re.sub(r"\buV\b", r"$\\mu$V", out)
    out = re.sub(r"\bum\b", r"$\\mu$m", out)
    out = re.sub(r"\bbeta\b", r"$\\beta$", out)
    out = re.sub(r"\balpha\b", r"$\\alpha$", out)

    for i, cstr in enumerate(cite_tokens):
        out = out.replace(f"@@CITE{i}@@", cstr)
    return out


TEX_EQUATIONS = {
    "(1)": r"D_i = \frac{R_{\max}}{T_i \, T_p \, \Delta T_{1/2}}, \qquad S = \frac{R_{\max} \, R_{\mathrm{mean}}}{T_i^2 \, T_f}",
    "(2)": r"\ln\!\left[\frac{g(\alpha)}{T^2}\right] = \ln\!\left[\frac{A R}{\beta E_a}\left(1 - \frac{2RT}{E_a}\right)\right] - \frac{E_a}{R T}",
    "(3)": r"\mathrm{HHV}_{\mathrm{db}} = 0.3491\,C + 1.1783\,H + 0.1005\,S - 0.1034\,O - 0.0151\,N - 0.0211\,\mathrm{Ash}",
    "(4)": r"\mathrm{AI} = \frac{Y_{\mathrm{ash,db}} \, Y_{\mathrm{K_2O,ash}}}{\mathrm{HHV}_{\mathrm{db}}}",
    "(5)": r"\mathrm{CGE} = \frac{\dot{V}_{\mathrm{gas}} \, \mathrm{LHV}_{\mathrm{gas}}}{\dot{m}_{\mathrm{bm}} \, \mathrm{LHV}_{\mathrm{bm}}}, \quad \mathrm{HGE} = \frac{\dot{V}_{\mathrm{gas}} \, \mathrm{LHV}_{\mathrm{gas}} + \dot{Q}_{\mathrm{sens}}}{\dot{m}_{\mathrm{bm}} \, \mathrm{LHV}_{\mathrm{bm}}}, \quad \mathrm{CCE} = \frac{\dot{n}_{\mathrm{CO}} + \dot{n}_{\mathrm{CO_2}} + \dot{n}_{\mathrm{CH_4}}}{\dot{n}_{\mathrm{C,bm}}}",
    "(6)": r"\dot{Q}_{\mathrm{dry}} = \frac{\dot{m}_{\mathrm{H_2O,evap}}\,[c_{p,w}(T_{\mathrm{ev}} - T_{\mathrm{amb}}) + h_{fg}]}{\eta_{\mathrm{dryer}}}, \qquad \dot{m}_{\mathrm{H_2O,evap}} = \dot{m}_{\mathrm{bm,db}}\!\left(\frac{w_0}{1-w_0} - \frac{w_f}{1-w_f}\right)",
    "(7)": r"\mathrm{SOC}(t+1) = \mathrm{SOC}(t) + \eta_{\mathrm{ch}} P_{\mathrm{ch}}(t) - \frac{P_{\mathrm{dis}}(t)}{\eta_{\mathrm{dis}}}, \qquad 0.10\,E_{\mathrm{BESS}} \le \mathrm{SOC}(t) \le 0.95\,E_{\mathrm{BESS}}",
    "(8)": r"M_{\mathrm{silo}}(t+1) = \min\!\left(M_{\mathrm{silo,\max}},\, M_{\mathrm{silo}}(t) + \dot{m}_{\mathrm{dried}}(t) - \dot{m}_{\mathrm{cons}}(t)\right), \qquad \dot{m}_{\mathrm{dried}}(t) \le \frac{\dot{Q}_{\mathrm{DH}}(t)}{q_{\mathrm{dry,spec}}}",
    "(9)": r"\mathrm{LCOE} = \frac{\mathrm{FCI}_{\mathrm{net}} + \sum_{t=1}^{15} (\mathrm{OPEX}_t + \mathrm{Fuel}_t + \mathrm{Reinv}_t)(1+r)^{-t}}{\sum_{t=1}^{15} E_{\mathrm{plant},t}(1+r)^{-t}}",
    "(10)": r"\mathrm{MAC} = \frac{-\mathrm{NPV}_{\mathrm{CHP}}}{\sum_{t=1}^{15} \Delta \mathrm{CO_2e}_t (1+r)^{-t}}",
    "(11)": r"\mathrm{MIRR} = \left[\frac{\sum_{t=1}^{N} \mathrm{CF}_t^+(1+k_{rr})^{N-t}}{-\sum_{t=0}^{N} \mathrm{CF}_t^-(1+k_{fr})^{-t}}\right]^{1/N} - 1",
    "(12)": r"\Delta I_k = I_k(\mathrm{Bioenergy\ CHP{+}BESS}) - \left[I_k(\mathrm{Ref.\ Power}) + I_k(\mathrm{Residue\ Disposal}) + I_k(\mathrm{Aux.\ Heat})\right]",
    "(13)": r"\eta_{\mathrm{ex,gasif}} = \frac{\dot{E}_{x,\mathrm{syn,ch}}}{\beta \, \dot{m}_{\mathrm{bm}} \, \mathrm{LHV}_{\mathrm{bm}}}, \qquad \eta_{\mathrm{ex,CHP}} = \frac{\dot{W}_e + \dot{Q}_{\mathrm{DH}}\left(1 - T_0/T_{\mathrm{th}}\right)}{\dot{E}_{x,\mathrm{bm}}}",
}


def make_tex_table(label, caption, headers, rows):
    cols = "l" + "c" * (len(headers) - 1)
    lines = [
        r"\begin{table}[htbp]",
        r"\centering",
        r"\scriptsize",
        f"\\caption{{{tex_escape(caption)}}}",
        f"\\label{{{label}}}",
        r"\resizebox{\textwidth}{!}{%",
        f"\\begin{{tabular}}{{{cols}}}",
        r"\toprule",
        " & ".join(f"\\textbf{{{tex_escape(h)}}}" for h in headers) + r" \\",
        r"\midrule",
    ]
    for r in rows:
        lines.append(" & ".join(tex_escape(str(c)) for c in r) + r" \\")
    lines += [r"\bottomrule", r"\end{tabular}%", "}", r"\end{table}", ""]
    return "\n".join(lines)


def make_tex_figure(label, img, caption):
    return "\n".join([
        r"\begin{figure}[htbp]",
        r"\centering",
        f"\\includegraphics[width=\\textwidth]{{{img}}}",
        f"\\caption{{{tex_escape(caption)}}}",
        f"\\label{{{label}}}",
        r"\end{figure}",
        "",
    ])


def build_latex(out_path):
    L = [
        r"\documentclass[preprint,12pt]{elsarticle}",
        r"\usepackage[utf8]{inputenc}",
        r"\usepackage{amsmath,amssymb}",
        r"\usepackage{graphicx}",
        r"\usepackage{booktabs}",
        r"\usepackage{hyperref}",
        r"\usepackage[margin=2.2cm]{geometry}",
        r"\journal{Energy Conversion and Management}",
        "",
        r"\begin{document}",
        r"\begin{frontmatter}",
        f"\\title{{{tex_escape(TITLE)}}}",
        r"\author[inst1]{[Author 1 Name]\corref{cor1}}",
        r"\cortext[cor1]{Corresponding author. E-mail: [corresponding.author@university.edu]}",
        r"\author[inst1]{[Author 2 Name]}",
        r"\author[inst2]{[Author 3 Name]}",
        r"\affiliation[inst1]{organization={[Department of Chemical / Process Engineering, University Name]}, city={[City]}, country={Colombia}}",
        r"\affiliation[inst2]{organization={[Co-author Affiliation]}, city={[City]}, country={Colombia}}",
        "",
        r"\begin{abstract}",
        tex_escape(ABSTRACT),
        r"\end{abstract}",
        "",
        r"\begin{highlights}",
    ]
    for hl in HIGHLIGHTS:
        L.append(f"\\item {tex_escape(hl)}")
    L += [
        r"\end{highlights}",
        "",
        r"\begin{graphicalabstract}",
        r"\includegraphics[width=\textwidth]{paper_graphical_abstract_en.png}",
        r"\end{graphicalabstract}",
        "",
        r"\begin{keyword}",
        " \\sep ".join(tex_escape(k) for k in KEYWORDS),
        r"\end{keyword}",
        r"\end{frontmatter}",
        "",
        make_tex_table("tab:nomenclature", "Nomenclature and Abbreviations.",
                       ["Symbol", "Description (Units)", "Acronym", "Definition"], NOMENCLATURE_ROWS),
    ]

    for sec_title, subsections in SECTIONS:
        clean_sec = re.sub(r"^\d+\.\s*", "", sec_title)
        L.append(f"\\section{{{tex_escape(clean_sec)}}}")
        for sub_title, paras in subsections:
            if sub_title:
                clean_sub = re.sub(r"^\d+\.\d+\s*", "", sub_title)
                L.append(f"\\subsection{{{tex_escape(clean_sub)}}}")
            for para in paras:
                if para.startswith("EQ: "):
                    eq_num = para.strip()[-4:].strip()
                    if not eq_num.startswith("("):
                        eq_num = para.strip()[-3:].strip()
                    eq_body = TEX_EQUATIONS.get(eq_num, tex_escape(para[4:]))
                    L.append(r"\begin{equation}")
                    L.append(eq_body)
                    L.append(r"\end{equation}")
                else:
                    L.append(tex_escape(para))
                    L.append("")

            if sub_title.startswith("2.2 "):
                L.append(make_tex_figure("fig:pfd", FIGURE_CAPTIONS[0][0], FIGURE_CAPTIONS[0][1]))
            elif sub_title.startswith("4.1 "):
                L.append(make_tex_table("tab:proximate", "Proximate, ultimate, heating-value, and alkali slagging characterization of experimental pineapple leaf (PQI-54) vs. literature benchmarks.", TABLE1_HEADER, TABLE1_ROWS))
                L.append(make_tex_figure("fig:tga", FIGURE_CAPTIONS[1][0], FIGURE_CAPTIONS[1][1]))
            elif sub_title.startswith("4.2 "):
                L.append(make_tex_table("tab:validation", "Validation of thermochemical Models M1--M3 against published experimental and numerical gasification benchmarks.", TABLE2_HEADER, TABLE2_ROWS))
                L.append(make_tex_table("tab:m3", "Integrated 115 kWe CHP gasification performance and coupled pre-drying closure (Model M3).", TABLE3_HEADER, TABLE3_ROWS))
                L.append(make_tex_figure("fig:thermochem", FIGURE_CAPTIONS[2][0], FIGURE_CAPTIONS[2][1]))
            elif sub_title.startswith("4.3 "):
                L.append(make_tex_table("tab:pareto", "Multi-objective Pareto optimization across BESS capacity, dry silo buffer (5-day rainy-season outage), and turn-down constraints.", TABLE4_HEADER, TABLE4_ROWS))
                L.append(make_tex_figure("fig:pareto", FIGURE_CAPTIONS[3][0], FIGURE_CAPTIONS[3][1]))
            elif sub_title.startswith("4.4 "):
                L.append(make_tex_table("tab:des", "Coupled 50-campaign stochastic SimPy DES operational, biomass preservation, thermal closure, and GHG summary (438,000 h/scenario).", TABLE5_HEADER, TABLE5_ROWS))
                L.append(make_tex_figure("fig:des", FIGURE_CAPTIONS[4][0], FIGURE_CAPTIONS[4][1]))
            elif sub_title.startswith("4.5 "):
                L.append(make_tex_table("tab:tea", "15-year after-tax discounted techno-economic comparison (USD @ 4,150 COP/USD, WACC 15%, Tax 35%) and 10,000-run Monte Carlo viability.", TABLE6_HEADER, TABLE6_ROWS))
                L.append(make_tex_figure("fig:tea", FIGURE_CAPTIONS[5][0], FIGURE_CAPTIONS[5][1]))
            elif sub_title.startswith("4.6 "):
                L.append(make_tex_table("tab:ablation", "Controlled subsystem ablation (A0--A4) and pure incremental techno-economic evaluation of ATS/SCADA (G-609) and containerized LiFePO4 BESS (G-610) under Law 1715/2099 (0% FAZNI baseline, WACC 15%, 15-yr horizon).", TABLE7_HEADER, TABLE7_ROWS))
                L.append(make_tex_figure("fig:ablation", FIGURE_CAPTIONS[6][0], FIGURE_CAPTIONS[6][1]))
            elif sub_title.startswith("4.7 "):
                L.append(make_tex_table("tab:validation4", "Cross-cutting validation summary: AHP--Entropy--TOPSIS gasifier selection [44], Velandia et al. [45] syngas end-use screening, ReCiPe 2016 counterfactual LCA trade-offs [46], and Colombian modular numbering-up potential [43].", TABLE8_HEADER, TABLE8_ROWS))
                L.append(make_tex_table("tab:sdg", "Quantitative mapping of verified pineapple-leaf CHP--BESS performance indicators onto UN 2030 Sustainable Development Goals, directly resolving the qualitative-to-quantitative SDG indexing gap identified by García-Freites [48].", TABLE9_HEADER, TABLE9_ROWS))
            if sub_title.startswith("4.8 "):
                L.append(make_tex_table("tab:exergy", "Second-Law exergy balance (Szargut, Eq. 13), external net HGE, and conservative multi-feedstock stress testing (850 °C, 7\% wall loss, 29\% ICE, 2\% CH4) across five empirical pineapple-biomass studies [49--53].", TABLE10_HEADER, TABLE10_ROWS))
                L.append(make_tex_figure("fig:validation4", FIGURE_CAPTIONS[7][0], FIGURE_CAPTIONS[7][1]))

    L += [
        r"\section*{CRediT Authorship Contribution Statement}",
        r"\textbf{[Author 1 Name]}: Conceptualization, Methodology, Software, Experimental Analysis, Formal Analysis, Writing -- Original Draft, Visualization. \textbf{[Author 2 Name]}: Supervision, Validation, Resources, Writing -- Review \& Editing. \textbf{[Author 3 Name]}: Methodology, Techno-Economic Review, Writing -- Review \& Editing.",
        "",
        r"\section*{Declaration of Competing Interest}",
        r"The authors declare that they have no known competing financial interests or personal relationships that could have appeared to influence the work reported in this paper.",
        "",
        r"\section*{Data Availability}",
        r"All experimental TGA/DTG/DTA summaries, Python thermochemical/SimPy DES/TEA/AHP--TOPSIS/ReCiPe 2016 source scripts, verified JSON datasets, and Supplementary Material (Tables S1--S5) are openly archived at \url{https://github.com/juanmurcia-jpg/pineapple-leaf-chp-bess-zni}.",
        "",
        r"\bibliographystyle{elsarticle-num}",
        r"\bibliography{references_q1}",
        r"\end{document}",
    ]
    with open(out_path, "w", encoding="utf-8") as f:
        f.write("\n".join(L))


# ==============================================================================
# 3. COVER LETTER BUILDER (ENERGY CONVERSION AND MANAGEMENT)
# ==============================================================================
def build_cover_letter(out_path):
    text = f"""# Cover Letter — Submission to *Energy Conversion and Management*

**Date:** December 20, 2026  
**To:** Editor-in-Chief and Editorial Board, *Energy Conversion and Management* (Elsevier)  
**Subject:** Original Research Article Submission — *"{TITLE}"*

---

Dear Editor-in-Chief and Editorial Board,

We are pleased to submit our original research manuscript entitled **"{TITLE}"** for consideration for publication in *Energy Conversion and Management*.

### Why This Manuscript Fits *Energy Conversion and Management*

Off-grid rural agro-industrial zones across tropical developing regions face a persistent energy–waste paradox: they depend on costly, carbon-intensive diesel generation (USD 0.34–0.44/kWh) while discarding abundant high-moisture lignocellulosic crop residues. Small-scale biomass gasification–internal combustion engine (ICE) combined heat and power (CHP) systems represent a promising dispatchable solution, yet real-world bankability is routinely undermined by four unaddressed couplings: (i) herbaceous ash slagging and wet-climate moisture pre-drying deficits, (ii) gasifier low-load turn-down shutdowns under dynamic industrial batch loads, (iii) electrical balance-of-plant sizing and tropical battery degradation (ATS + LiFePO₄ BESS HVAC), and (iv) emerging-market after-tax financing and counterfactual lifecycle carbon trade-offs.

This work addresses all four couplings through an experimentally grounded, fully reproducible multiscale framework—combining **air-atmosphere TGA/DTG/DTA characterization and Coats–Redfern kinetics** of Colombian pineapple (*Ananas comosus*) leaves, **three cross-validated thermochemical models (M1–M3)** with internally closed waste-heat pre-drying, **50-campaign hourly stochastic discrete-event simulation (438,000 h/scenario)** with multi-objective Pareto sizing, a **15-year after-tax techno-economic and subsystem ablation study (A0–A4)**, and **multicriteria (AHP–Entropy–TOPSIS), ML end-use screening, and ReCiPe 2016 counterfactual LCA validation**.

### Key Novelty and High-Impact Findings

1. **Experimental Ash Mitigation & Anti-Slagging Boundary:** Air-TGA reveals a dry-basis ash fraction of **4.50% db** (39.0% below published crown benchmarks), cutting the alkali slagging index by 43.5% (to 0.963 kg K₂O/GJ), while high-temperature carbonate dissociation (800–900 °C) empirically establishes an anti-slagging reduction ceiling of **≤ 880 °C**.
2. **Self-Sufficient Pre-Drying Closure:** Mechanical pressing to 35% total solids (65% wb) transforms an unfeasible **−42.5 kWth** raw-leaf drying deficit into a **100% thermally closed** 115 kWe CHP loop (`η_CHP = 69.96%`, +24.4 pp above Colombian coffee-stem downdraft benchmarks) with **+21.1 kWth (+37.9 MWh_th/yr)** clean heat surplus.
3. **Exact BESS Pareto Knee & Emergent "Pre-Drying Thermal Deadlock" Cliff:** Hourly stochastic optimization identifies an exact **150 kWh LiFePO₄ BESS** knee lifting autonomy from **73.12% to 97.83%** (−97.8% diesel, 262.7 t CO₂e/yr avoided) while preserving **89.5%** of pressed cake for animal feed. Rainy-season stress testing uncovers a self-locking **pre-drying thermal deadlock** for dry silos ≤ 5.0 t DM (5,170 h/yr stockout), eliminated completely by a **6.0 t DM** buffer silo (0.0 h/yr stockout).
4. **Bankable Decarbonization & Subsystem Ablation (ATS + BESS):** Under Law 1715/2099 + 30% FAZNI, the hybrid system cuts LCOE by **50.2%** (to **USD 0.217/kWh**, **+USD 280.0k NPV**, **33.8% IRR**, **3.99-yr DPB**, **−USD 182.3/t CO₂e** MAC). Controlled ablation at 0% FAZNI and VOLL = USD 0 proves the 150 kWh climatized LiFePO₄ BESS alone earns **+USD 89.64k ΔNPV** (**41.92% IRR**, **3.14-yr DPB**, 100.0% Monte Carlo viability), outperforming Lead-Acid OPzS (+USD 18.59k) and non-climatized LiFePO₄ (+USD 10.51k).
5. **Multicriteria Validation & Resolution of Colombia's SIN Carbon Trap:** AHP–Entropy–TOPSIS (CR = 0.0068, 50,000 MC runs) ranks Downdraft #1 (`C* = 0.8815`, 100% Rank-1 probability); SHAP screening matches air-blown PQI-54 (`H₂/CO = 0.84`, `HHV_s = 7.82 MJ/Nm³`) squarely to Heat/Power (CHP); and ReCiPe 2016 LCA demonstrates that BESS integration eliminates the **+69.6% SIN hydro-grid carbon penalty** suffered by stand-alone CHP, achieving **0.053 kg CO₂e/kWh** (−94.4% vs. ZNI diesel) with transparent +64.6% MRS mineral burden-shifting.

### Author Declarations & Open Reproducibility

- This manuscript is original, has not been published previously, and is not under consideration elsewhere.
- All authors have approved the manuscript and agree with its submission to *Energy Conversion and Management*.
- The authors declare no conflicts of interest.
- The complete package includes editable Word (`.docx`) and Elsevier `elsarticle` LaTeX (`.tex` + 53-entry `.bib`) files, **10 main tables** (including Second-Law exergy/multi-feedstock stress testing and quantitative UN SDG 2030 alignment) (including quantitative UN SDG 2030 alignment), **8 publication figures + Graphical Abstract at 300 dpi**, **Supplementary Material (Tables S1–S5)**, and an open-source reproducibility repository at `https://github.com/juanmurcia-jpg/pineapple-leaf-chp-bess-zni`.

Thank you for your time and consideration. We look forward to the opportunity to contribute to *Energy Conversion and Management*.

Sincerely,

**[Author 1 Name]**, on behalf of all co-authors  
[Department of Chemical / Process Engineering]  
[University Name, City, Colombia]  
E-mail: `[corresponding.author@university.edu]`  
ORCID: `[0000-0000-0000-0000]`
"""
    with open(out_path, "w", encoding="utf-8") as f:
        f.write(text.strip() + "\n")


if __name__ == "__main__":
    docx_p = os.path.join(SCRIPT_DIR, "Manuscript_Q1_Pineapple_CHP_ZNI.docx")
    tex_p = os.path.join(SCRIPT_DIR, "Manuscript_Q1_Pineapple_CHP_ZNI.tex")
    bib_p = os.path.join(SCRIPT_DIR, "references_q1.bib")
    cl_p = os.path.join(SCRIPT_DIR, "Cover_Letter_Q1_ECM.md")

    write_bibtex(bib_p)
    print(f"[OK] Generated {bib_p} ({len(BIBTEX_ENTRIES)} Q1 references)")
    build_docx(docx_p)
    print(f"[OK] Generated {docx_p}")
    build_latex(tex_p)
    print(f"[OK] Generated {tex_p}")
    build_cover_letter(cl_p)
    print(f"[OK] Generated {cl_p}")

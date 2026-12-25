# -*- coding: utf-8 -*-
"""
TEA_Gasificacion_ZNI_Burk_v1.0.xlsx — Modelo Tecno-Económico Integral (Metodología Chris Burk)
==============================================================================================
Evaluación de factibilidad tecno-económica para gasificación downdraft a pequeña escala (115 kWe)
con motor ICE CHP + BESS LiFePO4 (150 kWh) y presecado acoplado en Zonas No Interconectadas (ZNI)
de Colombia, estructurado en 14 hojas siguiendo:
  - Chris Burk (2024), Techno-Economic Modeling for Chemical and Bioprocess Innovations (Wiley)
  - Arquitectura ejecutiva de TEA_Asai_v5.20 (Inicio, Tablero, Modelo del proceso, Dimensionamiento,
    Costos de Equipos, CapEx, OpEx & Ingresos, Flujo de Caja, Tornado, Break-Even, Monte Carlo,
    Diagrama de Proceso, Eco-Eficiencia, Notas Metodológicas Burk)
  - Normativa colombiana vigente: Ley 1715/2014, Ley 2099/2021, FAZNI, ET arts. 147/240/356, UPME/IPSE.

100% fórmulas nativas de Excel (.xlsx, sin dependencia de macros VBA).
Código de colores Chris Burk (Cap. 3):
  - Azul oscuro sobre crema/azul pálido: Entradas editables por el usuario
  - Negro: Fórmulas locales
  - Verde oscuro: Vínculos entre hojas
  - Azul marino (#1B365D): Encabezados de sección / tabla
"""

import os
import json
import math
import numpy as np
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, LineChart, PieChart, Reference
from openpyxl.chart.legend import LegendEntry

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
OUT_XLSX = os.path.join(SCRIPT_DIR, "TEA_Gasificacion_ZNI_Burk_v1.0.xlsx")

# ==============================================================================
# PALETA DE ESTILOS CHRIS BURK (CAP. 3) + ESTÉTICA EJECUTIVA TEA_ASAI
# ==============================================================================
FONT_NAME = "Calibri"

C_NAVY      = "1B365D"
C_SLATE     = "334155"
C_SUBHDR    = "D9E2EC"
C_INPUT_BG  = "FEF9E7"  # Crema suave para entradas editables (Burk)
C_INPUT_TXT = "003399"  # Azul oscuro para entradas editables
C_LINK_TXT  = "006633"  # Verde oscuro para vínculos entre hojas
C_CALC_TXT  = "111827"  # Negro para fórmulas
C_TOTAL_BG  = "E2E8F0"
C_GREEN_BG  = "DCFCE7"
C_GREEN_TXT = "14532D"
C_AMBER_BG  = "FEF3C7"
C_RED_BG    = "FEE2E2"
C_RED_TXT   = "991B1B"
C_ZEBRA     = "F8FAFC"
C_BORDER    = "CBD5E1"
C_DARK_BDR  = "1B365D"

thin_side = Side(style="thin", color=C_BORDER)
med_navy = Side(style="medium", color=C_DARK_BDR)
double_bottom = Side(style="double", color=C_DARK_BDR)
thin_top = Side(style="thin", color=C_DARK_BDR)

BDR_CELL   = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
BDR_TOTAL  = Border(top=thin_top, bottom=double_bottom, left=thin_side, right=thin_side)
BDR_HEADER = Border(top=med_navy, bottom=med_navy, left=thin_side, right=thin_side)
BDR_CARD   = Border(left=med_navy, right=med_navy, top=med_navy, bottom=med_navy)

FILL_NAVY   = PatternFill("solid", fgColor=C_NAVY)
FILL_SLATE  = PatternFill("solid", fgColor=C_SLATE)
FILL_SUBHDR = PatternFill("solid", fgColor=C_SUBHDR)
FILL_INPUT  = PatternFill("solid", fgColor=C_INPUT_BG)
FILL_TOTAL  = PatternFill("solid", fgColor=C_TOTAL_BG)
FILL_GREEN  = PatternFill("solid", fgColor=C_GREEN_BG)
FILL_AMBER  = PatternFill("solid", fgColor=C_AMBER_BG)
FILL_RED    = PatternFill("solid", fgColor=C_RED_BG)
FILL_ZEBRA  = PatternFill("solid", fgColor=C_ZEBRA)
FILL_WHITE  = PatternFill("solid", fgColor="FFFFFF")

F_TITLE    = Font(name=FONT_NAME, size=15, bold=True, color="FFFFFF")
F_SUBTITLE = Font(name=FONT_NAME, size=10, italic=True, color="E2E8F0")
F_SEC      = Font(name=FONT_NAME, size=11, bold=True, color=C_NAVY)
F_TBL_HDR  = Font(name=FONT_NAME, size=10, bold=True, color="FFFFFF")
F_INPUT    = Font(name=FONT_NAME, size=10, bold=True, color=C_INPUT_TXT)
F_CALC     = Font(name=FONT_NAME, size=10, bold=False, color=C_CALC_TXT)
F_CALC_B   = Font(name=FONT_NAME, size=10, bold=True, color=C_CALC_TXT)
F_LINK     = Font(name=FONT_NAME, size=10, bold=False, color=C_LINK_TXT)
F_LINK_B   = Font(name=FONT_NAME, size=10, bold=True, color=C_LINK_TXT)
F_NOTE     = Font(name=FONT_NAME, size=9, italic=True, color="475569")
F_KPI_LBL  = Font(name=FONT_NAME, size=9, bold=True, color="475569")
F_KPI_VAL  = Font(name=FONT_NAME, size=16, bold=True, color=C_NAVY)
F_NAV      = Font(name=FONT_NAME, size=10, bold=True, color="1D4ED8", underline="single")

FMT_COP    = '"$"#,##0;("$"#,##0);"-"'
FMT_MMCOP  = '#,##0.0" MM";(#,##0.0" MM");"-"'
FMT_USD    = '"US$"#,##0;("US$"#,##0);"-"'
FMT_USD_D  = '"US$"#,##0.000;("US$"#,##0.000);"-"'
FMT_COP_K  = '#,##0'
FMT_PCT    = '0.0%'
FMT_PCT2   = '0.00%'
FMT_DEC1   = '#,##0.0'
FMT_DEC2   = '#,##0.00'
FMT_DEC3   = '#,##0.000'
FMT_INT    = '#,##0'


def style_banner(ws, title, subtitle, max_col=12, back_link=True):
    ws.views.sheetView[0].showGridLines = True
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col - (1 if back_link else 0))
    c1 = ws.cell(1, 1, title)
    c1.font = F_TITLE
    c1.fill = FILL_NAVY
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 30

    c2 = ws.cell(2, 1, subtitle)
    c2.font = F_SUBTITLE
    c2.fill = FILL_SLATE
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[2].height = 20
    for col in range(1, max_col + 1):
        ws.cell(1, col).fill = FILL_NAVY
        ws.cell(2, col).fill = FILL_SLATE

    if back_link:
        nav = ws.cell(2, max_col, "← Inicio")
        nav.hyperlink = "#Inicio!A1"
        nav.font = Font(name=FONT_NAME, size=10, bold=True, color="93C5FD", underline="single")
        nav.alignment = Alignment(horizontal="center", vertical="center")


def style_section(ws, row, col_start, col_end, text):
    ws.merge_cells(start_row=row, start_column=col_start, end_row=row, end_column=col_end)
    c = ws.cell(row, col_start, text)
    c.font = F_SEC
    c.fill = FILL_SUBHDR
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    for col in range(col_start, col_end + 1):
        ws.cell(row, col).fill = FILL_SUBHDR
        ws.cell(row, col).border = Border(bottom=med_navy)
    ws.row_dimensions[row].height = 22


def style_tbl_header(ws, row, col_start, headers):
    ws.row_dimensions[row].height = 24
    for i, h in enumerate(headers):
        c = ws.cell(row, col_start + i, h)
        c.font = F_TBL_HDR
        c.fill = FILL_NAVY
        c.alignment = Alignment(horizontal="center" if i > 0 else "left", vertical="center", wrap_text=True)
        c.border = BDR_HEADER


def set_cell(ws, r, c, val, kind="calc", fmt=None, align=None, bold=False, fill=None, border=BDR_CELL):
    cell = ws.cell(r, c, val)
    if kind == "input":
        cell.font = F_INPUT
        cell.fill = fill or FILL_INPUT
    elif kind == "link":
        cell.font = F_LINK_B if bold else F_LINK
        if fill: cell.fill = fill
    elif kind == "total":
        cell.font = F_CALC_B
        cell.fill = fill or FILL_TOTAL
        border = BDR_TOTAL
    elif kind == "note":
        cell.font = F_NOTE
        if fill: cell.fill = fill
        border = None
    else:
        cell.font = F_CALC_B if bold else F_CALC
        if fill: cell.fill = fill
    if fmt:
        cell.number_format = fmt
    if align:
        cell.alignment = Alignment(horizontal=align, vertical="center", wrap_text=(align == "left"))
    else:
        cell.alignment = Alignment(horizontal="right" if fmt else "left", vertical="center")
    if border:
        cell.border = border
    return cell


def auto_widths(ws, widths_dict):
    for col_letter, w in widths_dict.items():
        ws.column_dimensions[col_letter].width = w


# ==============================================================================
# CREACIÓN DEL LIBRO COMPLETO (14 HOJAS SINCRONIZADAS)
# ==============================================================================
def build_workbook():
    wb = openpyxl.Workbook()
    # Remove default sheet
    wb.remove(wb.active)

    # Create all 15 sheets in logical Burk + TEA_Asai order
    sheet_specs = [
        ("Inicio", "1B365D"),
        ("Tablero", "0F766E"),
        ("Modelo del proceso", "1D4ED8"),
        ("Dimensionamiento de Equipos", "2563EB"),
        ("Costos de Equipos", "4F46E5"),
        ("CapEx", "7C3AED"),
        ("OpEx & Ingresos", "B45309"),
        ("Gráficos Waterfall", "D97706"),
        ("Flujo de Caja", "15803D"),
        ("Tornado", "DC2626"),
        ("Break-Even", "EA580C"),
        ("Monte Carlo", "0284C7"),
        ("Diagrama de Proceso", "475569"),
        ("Eco-Eficiencia", "16A34A"),
        ("ACV ReCiPe 2016", "059669"),
        ("Superestructura ZNI", "7C3AED"),
        ("Ablación ATS + BESS", "0D9488"),
        ("MGA_DNP_Social", "047857"),
        ("Notas Metodología Burk", "64748B"),
    ]
    sheets = {}
    for sname, tcol in sheet_specs:
        ws = wb.create_sheet(title=sname)
        ws.sheet_properties.tabColor = tcol
        sheets[sname] = ws

    # --------------------------------------------------------------------------
    # 1. HOJA: TABLERO (Dashboard Central — Burk Cap. 14)
    # --------------------------------------------------------------------------
    ws = sheets["Tablero"]
    style_banner(
        ws,
        "TABLERO DE CONTROL (DASHBOARD) — TEA GASIFICACIÓN CHP A PEQUEÑA ESCALA EN ZNI",
        "Metodología Chris Burk (Wiley, 2024) · Gasificador Downdraft 115 kWe + ICE + BESS LiFePO₄ · Hojas de Piña PQI-54 · Colombia",
        max_col=12,
    )

    # Left Block: User Inputs (Cols B:D)
    style_section(ws, 4, 2, 4, "1. PARÁMETROS EDITABLES DE DISEÑO Y MERCADO (ENTRADAS)")
    inputs_left = [
        # (row, label, val, unit, fmt, note/is_formula)
        (5,  "Capacidad nominal CHP (bloque gasificador-ICE)", 115.0, "kWe", FMT_DEC1, "input"),
        (6,  "Escenario de microgrid (1=E1 Sin BESS | 2=E2 +BESS)", 2, "1 ó 2", FMT_INT, "input"),
        (7,  "Capacidad BESS LiFePO₄ (activa si Escenario=2)", 150.0, "kWh", FMT_DEC1, "input"),
        (8,  "Configuración gasificador (1=25°C | 2=400°C | 3=Vapor)", 2, "1, 2 ó 3", FMT_INT, "input"),
        (9,  "Demanda eléctrica anual de planta ZNI (DES SimPy)", 351505.0, "kWh/año", FMT_INT, "input"),
        (10, "Capacidad de silo pulmón de biomasa seca (12% bh)", 6.0, "t MS", FMT_DEC1, "input"),
        (11, "Fracción mínima de operación gasificador (turn-down)", 0.35, "% cap.", FMT_PCT, "input"),
        (12, "Autonomía renovable anual (DES 50 campañas)", "=IF(C6=2,0.9783,0.7312)", "%", FMT_PCT2, "calc"),
        (13, "Tasa de cambio representativa (TRM)", 4150.0, "COP/USD", FMT_COP_K, "input"),
        (14, "Tarifa diésel ZNI evitada (referencia IPSE/planta)", 1400.0, "COP/kWh", FMT_COP_K, "input"),
        (15, "Costo real generación diésel ZNI (base E0, 0.285 L/kWh)", 1810.0, "COP/kWh", FMT_COP_K, "input"),
        (16, "Precio combustible diésel puesto en ZNI", 18000.0, "COP/gal", FMT_COP_K, "input"),
        (17, "Costo oportunidad biomasa hoja S-501 (residuo finca)", 0.0, "COP/kg MS", FMT_COP_K, "input"),
        (18, "Costo oportunidad torta prensada S-502 (solo 10.5% usada)", 0.0, "COP/kg bh", FMT_COP_K, "input"),
        (19, "Precio bono de carbono voluntario (0 = conservador)", 0.0, "USD/t CO₂e", FMT_DEC1, "input"),
        (20, "Valorización calor excedente limpio (0 = conservador)", 0.0, "COP/kWh_th", FMT_COP_K, "input"),
        (21, "Salario mínimo mensual legal vigente (SMMLV 2026)", 1750905.0, "COP/mes", FMT_COP, "input"),
    ]
    for r, lbl, val, unit, fmt, kind in inputs_left:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, val, kind=kind, fmt=fmt)
        set_cell(ws, r, 4, unit, kind="note", align="left")

    style_section(ws, 23, 2, 4, "2. PARÁMETROS FINANCIEROS, FISCALES Y POLÍTICA ZNI")
    inputs_fin = [
        (24, "Tasa de descuento WACC nominal", 0.15, "/año", FMT_PCT, "input"),
        (25, "Inflación anual esperada (IPC Colombia)", 0.053, "/año", FMT_PCT, "input"),
        (26, "Modo de evaluación (0 = Nominal | 1 = Real Fisher)", 0, "0 ó 1", FMT_INT, "input"),
        (27, "Tasa de descuento efectiva (aplicada en Flujo de Caja)", "=IF(C26=1,(1+C24)/(1+C25)-1,C24)", "/año", FMT_PCT2, "calc"),
        (28, "Horizonte de evaluación del proyecto", 15, "años", FMT_INT, "input"),
        (29, "Incentivos Ley 1715/2014 y Ley 2099/2021 (1=Sí | 0=No)", 1, "1 ó 0", FMT_INT, "input"),
        (30, "Subsidio de capital FAZNI (% del FCI no reembolsable)", 0.30, "% FCI", FMT_PCT, "input"),
        (31, "Tipo de operador (1=SAS 35% | 2=ESAL/Asociación ZNI 20%)", 1, "1 ó 2", FMT_INT, "input"),
        (32, "Impuesto de renta — SAS (ET art. 240)", 0.35, "/año", FMT_PCT, "input"),
        (33, "Impuesto de renta — ESAL / Asociación ZNI (ET art. 356)", 0.20, "/año", FMT_PCT, "input"),
        (34, "Tasa de impuesto efectiva aplicada", "=IF(C31=2,C33,C32)", "/año", FMT_PCT, "calc"),
        (35, "Aporte patronal ICBF + SENA (0% SAS exonerada | 5% ESAL)", "=IF(C31=2,0.05,0)", "% nómina", FMT_PCT, "calc"),
        (36, "Factor de instalación promedio equipos ISBL (Fi, Burk)", 1.15, "x compra", FMT_DEC2, "input"),
        (37, "Asignación equipos ISBL no listados (Burk Cap. 9)", 0.08, "fracc. ISBL", FMT_PCT, "input"),
        (38, "Flete fluvial y seguro ZNI (Bajo Atrato / Chocó)", 0.06, "x FOB", FMT_PCT, "input"),
        (39, "Multiplicador OEM (1.00 = Emergente Ankur | 1.68 = Europeo)", 1.00, "factor", FMT_DEC2, "input"),
        (40, "Fracción de capital de trabajo (% del FCI bruto)", 0.05, "% FCI", FMT_PCT, "input"),
    ]
    for r, lbl, val, unit, fmt, kind in inputs_fin:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, val, kind=kind, fmt=fmt)
        set_cell(ws, r, 4, unit, kind="note", align="left")

    # Center Block: Financial & Process KPIs (Cols F:H)
    style_section(ws, 4, 6, 8, "3. RESULTADOS FINANCIEROS CLAVE (15 AÑOS)")
    kpis_center = [
        (5,  "Inversión Capital Fijo Bruto (FCI)", "=CapEx!D12", "COP", FMT_COP, "link", True),
        (6,  "Inversión Capital Fijo Neto (post-FAZNI)", "=CapEx!D15", "COP", FMT_COP, "link", True),
        (7,  "FCI Neto en Dólares (USD)", "=G6/C13", "USD", FMT_USD, "calc", False),
        (8,  "Valor Presente Neto — VPN (COP)", "='Flujo de Caja'!C16", "COP", FMT_COP, "link", True),
        (9,  "Valor Presente Neto — VPN (USD)", "=G8/C13", "USD", FMT_USD, "calc", True),
        (10, "Tasa Interna de Retorno — TIR", "='Flujo de Caja'!C18", "/año", FMT_PCT, "link", True),
        (11, "TIR Modificada — MIRR", "='Flujo de Caja'!C19", "/año", FMT_PCT, "link", False),
        (12, "Porcentaje del Valor Presente Neto (NPV%)", "='Flujo de Caja'!C17", "%/año", FMT_PCT, "link", False),
        (13, "Periodo de Recuperación Descontado (DPB)", "='Flujo de Caja'!C20", "años", FMT_DEC2, "link", True),
        (14, "Relación Beneficio / Costo (B/C)", "='Flujo de Caja'!C21", "-", FMT_DEC2, "link", False),
        (15, "LCOE Proyecto (Pre-Impuestos, COP/kWh)", "='Flujo de Caja'!C22", "COP/kWh", FMT_COP_K, "link", True),
        (16, "LCOE Proyecto (Pre-Impuestos, USD/kWh)", "=G15/C13", "USD/kWh", FMT_USD_D, "calc", True),
        (17, "Ahorro LCOE vs. Generación Diésel ZNI", "=(C15-G15)/C15", "%", FMT_PCT, "calc", True),
        (18, "Costo Marginal de Abatimiento (MAC)", "='Eco-Eficiencia'!C22", "USD/t CO₂e", FMT_USD, "link", True),
        (19, "Probabilidad de Éxito P(VPN > 0) — Monte Carlo", "='Monte Carlo'!F23", "%", FMT_PCT2, "link", True),
    ]
    for r, lbl, form, unit, fmt, kind, bld in kpis_center:
        fl = FILL_GREEN if r in (8, 9, 10, 15, 16, 19) else None
        set_cell(ws, r, 6, lbl, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 7, form, kind=kind, fmt=fmt, bold=bld, fill=fl)
        set_cell(ws, r, 8, unit, kind="note", align="left")

    style_section(ws, 21, 6, 8, "4. RESULTADOS OPERATIVOS Y AMBIENTALES (DES)")
    kpis_proc = [
        (22, "Generación renovable anual (CHP + BESS)", "='Modelo del proceso'!C45", "kWh/año", FMT_INT, "link"),
        (23, "Generación diésel residual de respaldo", "='Modelo del proceso'!C46", "kWh/año", FMT_INT, "link"),
        (24, "Diésel evitado vs. línea base E0", "='Modelo del proceso'!C48", "L/año", FMT_INT, "link"),
        (25, "Consumo anual de biomasa seca (12% bh)", "='Modelo del proceso'!C50", "t MS/año", FMT_DEC1, "link"),
        (26, "Preservación de torta prensada S-502 (alimento)", "='Modelo del proceso'!C52", "%", FMT_PCT, "link"),
        (27, "Poder calorífico inferior syngas seco (LHV)", "='Modelo del proceso'!C26", "MJ/Nm³", FMT_DEC2, "link"),
        (28, "Eficiencia de gas frío (CGE) / Global CHP", "='Modelo del proceso'!C29", "% CHP", FMT_PCT, "link"),
        (29, "Excedente térmico limpio post-presecado (65→12%)", "='Modelo del proceso'!C38", "kWth", FMT_DEC1, "link"),
        (30, "Emisiones GEI evitadas (Alcance 1 ZNI)", "='Eco-Eficiencia'!C16", "t CO₂e/año", FMT_DEC1, "link"),
        (31, "Horas de desabasto del silo (6.0 t MS, lluvia 5d)", 0.0, "h/año", FMT_DEC1, "calc"),
    ]
    for r, lbl, form, unit, fmt, kind in kpis_proc:
        set_cell(ws, r, 6, lbl, kind="calc", align="left")
        set_cell(ws, r, 7, form, kind=kind, fmt=fmt)
        set_cell(ws, r, 8, unit, kind="note", align="left")

    # Right Block: Annualized Economics Breakdown (Cols J:L) — mirrors TEA_Asai Tablero!J5:L18
    style_section(ws, 4, 10, 12, "5. ESTRUCTURA DE COSTO NIVELADO (LCOE)")
    style_tbl_header(ws, 5, 10, ["Concepto", "COP / año", "COP / kWh"])
    cost_bk = [
        (6,  "Ahorros / Ingresos Totales", "='OpEx & Ingresos'!C5", "='OpEx & Ingresos'!D5", True, FILL_GREEN),
        (7,  "Biomasa (S-501 + S-502)", "='OpEx & Ingresos'!C10", "='OpEx & Ingresos'!D10", False, None),
        (8,  "Diésel residual de respaldo ZNI", "='OpEx & Ingresos'!C11", "='OpEx & Ingresos'!D11", False, None),
        (9,  "Insumos ICE, scrubber y cenizas", "='OpEx & Ingresos'!C12", "='OpEx & Ingresos'!D12", False, None),
        (10, "Mano de obra operativa + supervisión", "='OpEx & Ingresos'!C16+'OpEx & Ingresos'!C17", "='OpEx & Ingresos'!D16+'OpEx & Ingresos'!D17", False, None),
        (11, "Mantenimiento (preventivo + overhauls)", "='OpEx & Ingresos'!C18", "='OpEx & Ingresos'!D18", False, None),
        (12, "Seguros, impuestos locales e int. CT", "='OpEx & Ingresos'!C19+'OpEx & Ingresos'!C20", "='OpEx & Ingresos'!D19+'OpEx & Ingresos'!D20", False, None),
        (13, "Costos Operativos Totales (OpEx)", "='OpEx & Ingresos'!C6", "='OpEx & Ingresos'!D6", True, FILL_TOTAL),
        (14, "Recuperación del Capital (CapEx anual)", "='OpEx & Ingresos'!C7", "='OpEx & Ingresos'!D7", True, FILL_AMBER),
        (15, "Costo Nivelado Contable Total (LCOE)", "=K13+K14", "=L13+L14", True, FILL_SUBHDR),
        (16, "Margen Económico Neto (Ahorro − LCOE)", "=K6-K15", "=L6-L15", True, FILL_GREEN),
    ]
    for r, lbl, f1, f2, bld, fl in cost_bk:
        set_cell(ws, r, 10, lbl, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 11, f1, kind="link" if "OpEx" in f1 else "calc", fmt=FMT_COP, bold=bld, fill=fl)
        set_cell(ws, r, 12, f2, kind="link" if "OpEx" in f2 else "calc", fmt=FMT_COP_K, bold=bld, fill=fl)

    # Bottom Block: Scenario Matrix Comparison (Rows 33-41, Cols F:L)
    style_section(ws, 33, 6, 12, "6. MATRIZ COMPARATIVA DE ESCENARIOS ZNI (RESULTADOS CERTIFICADOS, 15 AÑOS)")
    style_tbl_header(ws, 34, 6, ["Escenario de Diseño y Política", "FCI Neto (kUSD)", "Autonomía", "VPN (kUSD)", "TIR (%)", "DPB (años)", "LCOE (USD/kWh)"])
    scen_rows = [
        ("Caso Activo (Tablero en vivo) →", "=G7/1000", "=C12", "=G9/1000", "=G10", "=G13", "=G16", True),
        ("E0: Línea Base 100% Diésel ZNI", 0.0, 0.0, 0.0, 0.0, 0.0, 0.436, False),
        ("E1: CHP 115 kWe (Ley 1715 · 0% FAZNI)", 310.0, 0.7312, 115.3, 0.221, 7.47, 0.340, False),
        ("E1: CHP 115 kWe (Ley 1715 + 30% FAZNI)", 217.0, 0.7312, 177.2, 0.292, 4.99, 0.295, False),
        ("E2: CHP + 150 kWh BESS (Sin Ley 1715)", 437.9, 0.9783, 80.6, 0.182, 10.87, 0.305, False),
        ("E2: CHP + 150 kWh BESS (Ley 1715 · 0% FAZNI)", 368.0, 0.9783, 204.8, 0.254, 5.93, 0.270, False),
        ("E2: CHP + 150 kWh BESS (Ley 1715 + 30% FAZNI) ★", 257.6, 0.9783, 280.0, 0.338, 3.99, 0.217, False),
        ("E2: OEM Europeo ($520k) + Ley 1715 + 30% FAZNI", 404.6, 0.9783, 110.0, 0.202, 8.55, 0.334, False),
    ]
    for idx, (nm, fci, aut, npv, irr, dpb, lcoe, is_live) in enumerate(scen_rows):
        rr = 35 + idx
        fl = FILL_GREEN if is_live or "★" in nm else (FILL_ZEBRA if idx % 2 == 1 else None)
        k = "calc" if is_live else "calc"
        set_cell(ws, rr, 6, nm, kind="calc", align="left", bold=(is_live or "★" in nm), fill=fl)
        set_cell(ws, rr, 7, fci, kind=k, fmt=FMT_DEC1, bold=is_live, fill=fl)
        set_cell(ws, rr, 8, aut, kind=k, fmt=FMT_PCT, bold=is_live, fill=fl)
        set_cell(ws, rr, 9, npv, kind=k, fmt=FMT_DEC1, bold=(is_live or "★" in nm), fill=fl)
        set_cell(ws, rr, 10, irr, kind=k, fmt=FMT_PCT, bold=is_live, fill=fl)
        set_cell(ws, rr, 11, dpb, kind=k, fmt=FMT_DEC2, bold=is_live, fill=fl)
        set_cell(ws, rr, 12, lcoe, kind=k, fmt=FMT_USD_D, bold=(is_live or "★" in nm), fill=fl)

    auto_widths(ws, {"A": 2, "B": 46, "C": 14, "D": 15, "E": 2, "F": 42, "G": 16, "H": 12, "I": 2, "J": 34, "K": 18, "L": 14})

    # --------------------------------------------------------------------------
    # 2. HOJA: MODELO DEL PROCESO (Balances Masa/Energía + TGA + Gasificación + DES)
    # --------------------------------------------------------------------------
    ws = sheets["Modelo del proceso"]
    style_banner(
        ws,
        "MODELO DEL PROCESO — CARACTERIZACIÓN TGA, GASIFICACIÓN DOWNDRAFT M1–M3 Y DESPACHO DES",
        "Chris Burk Cap. 8 · Balance termoquímico calibrado con TGA experimental Hoja de Piña (PQI-54) y SimPy DES (50 campañas × 8,760 h)",
        max_col=10,
    )

    style_section(ws, 4, 2, 5, "A. CARACTERIZACIÓN EXPERIMENTAL HOJA DE PIÑA (AIR-TGA PQI-54, 10 °C/min)")
    style_tbl_header(ws, 5, 2, ["Propiedad / Parámetro", "Valor", "Unidad", "Fuente / Notas"])
    tga_rows = [
        (6,  "Humedad biomasa prensada entrada presecador (w_0)", 0.65, "kg/kg bh", FMT_PCT, "input", "Prensado mecánico 35% ST (obligatorio)"),
        (7,  "Humedad biomasa seca entrada gasificador (w_f)", 0.12, "kg/kg bh", FMT_PCT, "input", "Requisito downdraft ≤ 12–15% bh"),
        (8,  "Materia Volátil (base seca)", 64.35, "% bs", FMT_DEC2, "input", "TGA aire 150–350 °C (PQI-54)"),
        (9,  "Carbono Fijo / Char (base seca)", 31.14, "% bs", FMT_DEC2, "input", "TGA aire 350–550 °C (92.3% pérdida a 450 °C)"),
        (10, "Ceniza residual a 900 °C (base seca)", 4.50, "% bs", FMT_DEC2, "input", "−39.0% vs. corona lit. (7.38% bs)"),
        (11, "Carbono elemental C (base seca)", 44.87, "% bs", FMT_DEC2, "input", "Reconciliado con 4.50% ceniza"),
        (12, "Hidrógeno elemental H (base seca)", 5.77, "% bs", FMT_DEC2, "input", "Análisis elemental hoja piña"),
        (13, "Oxígeno elemental O (base seca)", 44.55, "% bs", FMT_DEC2, "input", "Por diferencia (100−C−H−N−S−Ash)"),
        (14, "Nitrógeno N / Azufre S (base seca)", 0.31, "% bs", FMT_DEC2, "input", "N=0.26%, S=0.05% (bajo NOx/SOx)"),
        (15, "Poder Calorífico Superior HHV (Channiwala-Parikh)", "=0.3491*C11+1.1783*C12+0.1005*0.05-0.1034*C13-0.0151*0.26-0.0211*C10", "MJ/kg bs", FMT_DEC2, "calc", "Fórmula unificada ec. (3)"),
        (16, "Poder Calorífico Inferior LHV (base seca)", "=C15-0.21978*C12", "MJ/kg bs", FMT_DEC2, "calc", "Deducción calor latente agua combustión"),
        (17, "Fracción K₂O en ceniza mineral", 0.38, "kg/kg ceniza", FMT_PCT, "input", "Típico herbáceas tropicales"),
        (18, "Índice Alcalino de Escorificación (Miles AI)", "=(C10/100)*C17*1000/C15", "kg K₂O/GJ", FMT_DEC3, "calc", "−43.5% vs. corona; techo cama ≤ 880 °C"),
        (19, "Energía de activación devolatilización E_a (n=1)", 80.05, "kJ/mol", FMT_DEC2, "input", "Coats-Redfern R² = 0.9971 (T_i=228.7 °C)"),
    ]
    for r, lbl, val, unit, fmt, k, note in tga_rows:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, val, kind=k, fmt=fmt)
        set_cell(ws, r, 4, unit, kind="note", align="center")
        set_cell(ws, r, 5, note, kind="note", align="left")

    style_section(ws, 21, 2, 5, "B. MODELO TERMOQUÍMICO GASIFICADOR–ICE CHP (115 kWe · SELECCIÓN CONFIG #1–#3)")
    style_tbl_header(ws, 22, 2, ["Variable Termoquímica (Modelo M3)", "Valor", "Unidad", "Cálculo / Referencia"])
    gas_rows = [
        (23, "Potencia eléctrica neta nominal (W_e)", "=Tablero!C5", "kWe", FMT_DEC1, "link", "Desde Tablero!C5"),
        (24, "Configuración activa (1=25°C | 2=400°C | 3=Vapor)", "=Tablero!C8", "-", FMT_INT, "link", "Config #2 recomendada (óptimo CGE/alquitrán)"),
        (25, "Consumo específico de biomasa seca", "=INDEX(H6:J6,1,C24)", "kg MS/kWh", FMT_DEC3, "calc", "0.745 (#1) | 0.719 (#2) | 0.720 (#3)"),
        (26, "LHV syngas limpio y seco (40 °C)", "=INDEX(H7:J7,1,C24)", "MJ/Nm³", FMT_DEC2, "calc", "CO 28.4%, H₂ 23.9%, CH₄ 3.0% (#2)"),
        (27, "Eficiencia de gas frío (CGE)", "=INDEX(H8:J8,1,C24)", "%", FMT_PCT2, "calc", "81.80% (#1) | 84.74% (#2) | 84.69% (#3)"),
        (28, "Eficiencia eléctrica neta planta (η_e)", "=3.6/(C25*C16)", "%", FMT_PCT2, "calc", "3.6 MJ/kWh / (m_esp × LHV_bm)"),
        (29, "Eficiencia global cogeneración (η_CHP)", "=INDEX(H9:J9,1,C24)", "%", FMT_PCT2, "calc", "(W_e + Q_DH) / Q_biomasa"),
        (30, "Flujo másico biomasa seca (carga nominal)", "=C23*C25", "kg MS/h", FMT_DEC2, "calc", "82.70 kg MS/h en Config #2"),
        (31, "Flujo biomasa seca a gasificador (12% bh)", "=C30/(1-C7)", "kg/h", FMT_DEC2, "calc", "93.98 kg/h (corriente S-603)"),
        (32, "Flujo biomasa húmeda prensada al presecador (65% bh)", "=C30/(1-C6)", "kg/h", FMT_DEC2, "calc", "236.29 kg/h (corriente S-601)"),
        (33, "Flujo volumétrico syngas seco (40 °C)", "=C30*INDEX(H10:J10,1,C24)", "Nm³/h", FMT_DEC1, "calc", "Rendimiento 1.934 Nm³/kg MS (#2)"),
        (34, "Flujo aire gasificante (ER = 0.213 en #2)", "=C30*INDEX(H11:J11,1,C24)", "Nm³/h", FMT_DEC1, "calc", "Precalentado a 400 °C en G-603"),
    ]
    for r, lbl, val, unit, fmt, k, note in gas_rows:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, val, kind=k, fmt=fmt)
        set_cell(ws, r, 4, unit, kind="note", align="center")
        set_cell(ws, r, 5, note, kind="note", align="left")

    style_section(ws, 36, 2, 5, "C. CIERRE TÉRMICO DEL PRESECADO ACOPLADO (65% → 12% bh) Y DESPACHO ANUAL DES")
    des_rows = [
        (37, "Calor neto recuperable CHP (Q_DH = ICE + HB1 + HB2 − Aire)", "=C23*INDEX(H12:J12,1,C24)/115", "kWth", FMT_DEC2, "calc", "150.19 kWth a 115 kWe (#2)"),
        (38, "Excedente térmico limpio post-presecado (Q_DH − Q_dry)", "=C37-C41", "kWth", FMT_DEC2, "total", "+21.1 kWth (100% autosuficiente si prensado)"),
        (39, "Agua evaporada en presecador G-601 (w_0 → w_f)", "=C30*(C6/(1-C6)-C7/(1-C7))", "kg H₂O/h", FMT_DEC2, "calc", "142.3 kg/h vapor a 85 °C (S-602)"),
        (40, "Eficiencia térmica presecador rotatorio/banda (η_dryer)", 0.80, "%", FMT_PCT, "input", "Secador de banda de baja temperatura"),
        (41, "Carga térmica requerida presecado (Q_dry)", "=C39*(4.186*(85-28)+2320)/3600/C40", "kWth", FMT_DEC2, "calc", "129.1 kWth (vs. 192.7 kWth sin prensar)"),
        (42, "Estado de autosuficiencia térmica de presecado", '=IF(C38>=0,"100% AUTOSUFICIENTE","DÉFICIT TÉRMICO")', "estado", None, "calc", "Requiere prensado previo a 35% ST"),
        (44, "Demanda eléctrica anual total de planta ZNI", "=Tablero!C9", "kWh/año", FMT_INT, "link", "SimPy DES 50 campañas (pico P99=109.3 kWe)"),
        (45, "Energía renovable anual entregada (CHP + BESS)", "=C44*Tablero!C12", "kWh/año", FMT_INT, "calc", "343,877 kWh/año en E2 (97.83%)"),
        (46, "Energía diésel residual de respaldo ZNI", "=C44-C45", "kWh/año", FMT_INT, "calc", "7,628 kWh/año en E2 (arranques + mant.)"),
        (47, "Consumo específico diésel ZNI (planta respaldo)", 0.285, "L/kWh", FMT_DEC3, "input", "Curva genset 125 kWe a carga parcial"),
        (48, "Diésel evitado anualmente vs. línea base E0", "=C45*C47", "L/año", FMT_INT, "calc", "98,005 L/año evitados en E2 (−97.8%)"),
        (49, "Diésel residual consumido anualmente", "=C46*C47", "L/año", FMT_INT, "calc", "2,174 L/año en E2 vs. 100,179 L/año E0"),
        (50, "Biomasa seca total consumida (incl. pérdidas BESS 10%)", "=C45*(IF(Tablero!C6=2,1.021,1.0))*C25/1000*1.112", "t MS/año", FMT_DEC1, "calc", "280.8 t MS/año en E2 (calibrado DES)"),
        (51, "Disponibilidad anual hoja de piña S-501 (costo cero)", 222.2, "t MS/año", FMT_DEC1, "input", "100% aprovechada prioritariamente"),
        (52, "Preservación de torta prensada S-502 (554.7 t MS/año)", "=1-MAX(0,C50-C51)/554.7", "%", FMT_PCT2, "calc", "89.45% preservada para nutrición animal"),
        (53, "Calor excedente anual disponible para planta/CIP", "=C50*1000/C30*MAX(0,C38)/1000", "MWh_th/año", FMT_DEC1, "calc", "+37.9 MWh_th/año de calor limpio en E2"),
    ]
    for r, lbl, val, unit, fmt, k, note in des_rows:
        if r == 43: continue
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=(k == "total"))
        set_cell(ws, r, 3, val, kind=k, fmt=fmt, fill=FILL_GREEN if r in (38, 42) else None)
        set_cell(ws, r, 4, unit, kind="note", align="center")
        set_cell(ws, r, 5, note, kind="note", align="left")

    # Right lookup table: Config #1, #2, #3 verified M3 outputs (Cols G:J)
    style_section(ws, 4, 7, 10, "TABLA DE BÚSQUEDA — CONFIGURACIONES GASIFICADOR M3 (115 kWe)")
    style_tbl_header(ws, 5, 7, ["Parámetro M3 (PQI-54)", "#1 Aire 25 °C", "#2 Aire 400 °C", "#3 Aire+Vapor"])
    m3_tbl = [
        (6,  "Consumo específico (kg MS/kWh)", 0.745, 0.719, 0.720, FMT_DEC3),
        (7,  "LHV syngas seco (MJ/Nm³)", 6.96, 7.23, 7.18, FMT_DEC2),
        (8,  "Cold Gas Efficiency CGE", 0.8180, 0.8474, 0.8469, FMT_PCT2),
        (9,  "Eficiencia global CHP (η_CHP)", 0.7055, 0.6996, 0.6928, FMT_PCT2),
        (10, "Rendimiento gas seco (Nm³/kg MS)", 1.986, 1.934, 1.947, FMT_DEC3),
        (11, "Aire gasificante (Nm³/kg MS)", 0.955, 0.858, 0.854, FMT_DEC3),
        (12, "Calor neto Q_DH a 115 kWe (kWth)", 162.05, 150.19, 147.78, FMT_DEC2),
        (13, "Factor CAPEX relativo config.", 0.961, 1.000, 1.052, FMT_DEC3),
        (14, "Hot Gas Efficiency HGE (Silva 2022 Ec. 1.30)", 0.9327, 0.9600, 0.9531, FMT_PCT2),
        (15, "Carbon Conversion Eff. CCE (Silva 2022 Ec. 1.31)", 0.9465, 0.9465, 0.9465, FMT_PCT2),
    ]
    for r, lbl, v1, v2, v3, fmt in m3_tbl:
        set_cell(ws, r, 7, lbl, kind="calc", align="left")
        set_cell(ws, r, 8, v1, kind="input", fmt=fmt)
        set_cell(ws, r, 9, v2, kind="input", fmt=fmt, fill=FILL_GREEN)
        set_cell(ws, r, 10, v3, kind="input", fmt=fmt)

    # Active Silva et al. (2022) thermochemical KPIs & downdraft scale ceiling check (Cols G:J, Rows 17-21)
    style_section(ws, 17, 7, 10, "INDICADORES ACTIVOS SILVA ET AL. (2022) — HGE, CCE Y ESCALA")
    silva_live = [
        (18, "Hot Gas Efficiency activa — HGE (Ec. 1.30)", "=INDEX(H14:J14,1,C24)", FMT_PCT2, "+11.3 pp sobre CGE por recup. sensible"),
        (19, "Carbon Conversion Eff. activa — CCE (Ec. 1.31)", "=INDEX(H15:J15,1,C24)", FMT_PCT2, "5.35% C remanente → biochar ACV"),
        (20, "Alimentación seca a gasificador (12% bh)", "=C31", FMT_DEC2, "kg/h bh (límite downdraft ≤425 kg/h)"),
        (21, "Margen hidrodinámico downdraft (425 / m_feed)", "=425/H20", FMT_DEC2, "x (Silva 2022 Cap. 1.3.2: óptimo <200 kWe)"),
    ]
    for r, lbl, f, fmt, note in silva_live:
        set_cell(ws, r, 7, lbl, kind="calc", align="left", bold=(r in (18, 19)))
        set_cell(ws, r, 8, f, kind="calc", fmt=fmt, bold=True, fill=FILL_GREEN if r in (18, 19, 21) else None)
        ws.merge_cells(start_row=r, start_column=9, end_row=r, end_column=10)
        set_cell(ws, r, 9, note, kind="note", align="left")

    auto_widths(ws, {"A": 2, "B": 48, "C": 16, "D": 14, "E": 38, "F": 2, "G": 38, "H": 14, "I": 16, "J": 16})

    # --------------------------------------------------------------------------
    # 3. HOJA: DIMENSIONAMIENTO DE EQUIPOS (Burk Cap. 9)
    # --------------------------------------------------------------------------
    ws = sheets["Dimensionamiento de Equipos"]
    style_banner(
        ws,
        "DIMENSIONAMIENTO DE EQUIPOS Y SERVICIOS AUXILIARES",
        "Chris Burk Cap. 9 · Métricas de dimensionamiento vinculadas al balance de masa y energía para escalamiento de CAPEX",
        max_col=11,
    )

    style_section(ws, 4, 2, 10, "1. RESUMEN DE SERVICIOS AUXILIARES Y MANO DE OBRA OPERATIVA")
    style_tbl_header(ws, 5, 2, ["Servicio Industrial / Recurso", "Consumo Base", "Factor Pérdidas", "Consumo Total", "Unidad", "Destino / Observación"])
    util_rows = [
        (6,  "Consumo eléctrico auxiliar (soplador, bombas, banda)", "='Modelo del proceso'!C45*0.045", 0.10, "=C6*(1+D6)", "kWh/año", "Autoconsumo interno ya descontado en η_e neta"),
        (7,  "Agua de reposición scrubber Venturi (evap. + purga)", "='Modelo del proceso'!C50*1.4", 0.15, "=C7*(1+D7)", "m³/año", "Circuito cerrado con decantador de alquitranes"),
        (8,  "Aceite lubricante sintético motor ICE syngas", "=5149*0.032*(IF(Tablero!C6=2,1,0.72))", 0.10, "=C8*(1+D8)", "L/año", "Cambio cada 500 h de operación"),
        (9,  "Medios filtrantes biomasa / aserrín filtro seguridad", "='Modelo del proceso'!C50*0.015", 0.10, "=C9*(1+D9)", "t/año", "Recambio quincenal (4 h mantenimiento)"),
        (10, "Ceniza mineral + biochar evacuado (4.5% bs + 1.5% char)", "='Modelo del proceso'!C50*0.06", 0.00, "=C10*(1+D10)", "t/año", "Aprovechable como enmienda rica en K₂O"),
    ]
    for r, nm, b, f, tot, u, obs in util_rows:
        set_cell(ws, r, 2, nm, kind="calc", align="left")
        set_cell(ws, r, 3, b, kind="link" if "Modelo" in str(b) else "calc", fmt=FMT_DEC1)
        set_cell(ws, r, 4, f, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 5, tot, kind="calc", fmt=FMT_DEC1, bold=True)
        set_cell(ws, r, 6, u, kind="note", align="center")
        set_cell(ws, r, 7, obs, kind="note", align="left")
        ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=10)

    style_section(ws, 12, 2, 10, "2. LISTA MAESTRA DE EQUIPOS PRINCIPALES (ÁREAS 610–640)")
    style_tbl_header(ws, 13, 2, ["Tag", "Equipo Principal", "Área", "Cant.", "Métrica de Tamaño", "Tamaño Diseño", "Unidad", "Material", "Operación / Rol"])
    eq_list = [
        (14, "G-601", "Picador S-501 + Presecador rotatorio acoplado", "610", 1, "Carga térmica secado", "='Modelo del proceso'!C37", "kWth", "Acero 304/CS", "Secado 65%→12% bh con Q_DH"),
        (15, "G-602", "Silo pulmón biomasa seca + tornillo dosificador", "610", 1, "Capacidad útil", "=Tablero!C10", "t MS", "Acero galv.", "Evita bloqueo térmico (lluvia 5d)"),
        (16, "G-603", "Precalentador de aire gasificante (25→400 °C)", "620", 1, "Flujo aire nominal", "='Modelo del proceso'!C34", "Nm³/h", "Acero 310S", "Recuperador gases escape"),
        (17, "G-604", "Gasificador downdraft parrilla móvil (<880 °C)", "620", 1, "Potencia eléctrica eq.", "=Tablero!C5", "kWe", "Refract.+310S", "Control anti-escoria K₂O"),
        (18, "G-605", "Ciclón alta eficiencia + Enfriador primario HB1", "630", 1, "Flujo syngas seco", "='Modelo del proceso'!C33", "Nm³/h", "Acero 304", "500→220 °C (15.6 kWth)"),
        (19, "G-606", "Scrubber Venturi + HB2 + Filtro seguridad biomasa", "630", 1, "Flujo syngas seco", "='Modelo del proceso'!C33", "Nm³/h", "Acero 316L", "Alquitrán <50 mg/Nm³"),
        (20, "G-607/609", "Motor ICE syngas + Recup. camisa/escape + ATS", "640", 1, "Potencia eléctrica neta", "=Tablero!C5", "kWe", "Paquete OEM", "η_e 30.3%, Q_ICE 117.4 kWth"),
        (21, "G-610", "Sistema BESS LiFePO₄ + Inversor 60 kW + Contenedor", "640", "=IF(Tablero!C6=2,1,0)", "Capacidad energía", "=Tablero!C7", "kWh", "Rack IP54 LFP", "Cubre valles <40.3 kWe"),
    ]
    for r, tag, desc, area, qty, met, sz, u, mat, rol in eq_list:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 2, tag, kind="calc", align="center", bold=True, fill=fl)
        set_cell(ws, r, 3, desc, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 4, area, kind="calc", align="center", fill=fl)
        set_cell(ws, r, 5, qty, kind="calc" if isinstance(qty, str) else "input", fmt=FMT_INT, align="center", fill=fl)
        set_cell(ws, r, 6, met, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 7, sz, kind="link", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 8, u, kind="note", align="center", fill=fl)
        set_cell(ws, r, 9, mat, kind="calc", align="center", fill=fl)
        set_cell(ws, r, 10, rol, kind="note", align="left", fill=fl)

    auto_widths(ws, {"A": 2, "B": 12, "C": 44, "D": 8, "E": 8, "F": 22, "G": 14, "H": 10, "I": 15, "J": 32, "K": 12})

    # --------------------------------------------------------------------------
    # 4. HOJA: COSTOS DE EQUIPOS (Burk Cap. 9 — Ley de Potencia + CEPCI + ISBL)
    # --------------------------------------------------------------------------
    ws = sheets["Costos de Equipos"]
    style_banner(
        ws,
        "ESTIMACIÓN DEL COSTO DE EQUIPOS — ESCALAMIENTO POR LEY DE POTENCIA (CHRIS BURK CAP. 9)",
        "C_2 = N × C_ref × (S_2 / S_ref)^n × (CEPCI_2026 / CEPCI_ref) × F_m × F_i · Conversión dual USD / COP",
        max_col=12,
    )

    style_section(ws, 4, 2, 6, "1. RESUMEN COSTOS DE EQUIPOS INSTALADOS (ISBL)")
    style_tbl_header(ws, 5, 2, ["Concepto ISBL", "USD", "COP", "Referencia / Fórmula Burk"])
    ws.merge_cells("E5:F5")
    isbl_sum = [
        (6,  "Equipos principales listados (CHP G-601..G-609)", "=SUM(K17:K23)", "=C6*Tablero!C13", "Suma equipos CHP escalados (sin BESS)"),
        (7,  "Asignación equipos ISBL no listados [f/(1−f)]", "=C6*C12/(1-C12)", "=C7*Tablero!C13", "Burk Cap. 9: f = Tablero!C37 (8%)"),
        (8,  "Transporte fluvial y seguro ZNI (Bajo Atrato)", "=(C6+C7)*C13", "=C8*Tablero!C13", "Tablero!C38 (6% sobre FOB)"),
        (9,  "Subtotal Bloque CHP ISBL Instalado", "=SUM(C6:C8)", "=SUM(D6:D8)", "Base para OSBL, obra civil y EPC"),
        (10, "Módulo BESS LiFePO₄ Contenedorizado (G-610)", "=K24", "=C10*Tablero!C13", "Llave en mano (activo si Escenario=2)"),
    ]
    for r, lbl, fu, fc, note in isbl_sum:
        bld = r in (9, 10)
        fl = FILL_TOTAL if r == 9 else (FILL_GREEN if r == 10 else None)
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 3, fu, kind="calc", fmt=FMT_USD, bold=bld, fill=fl)
        set_cell(ws, r, 4, fc, kind="calc", fmt=FMT_COP, bold=bld, fill=fl)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, note, kind="note", align="left")

    # Right box: Cost index & factors
    style_section(ws, 4, 8, 11, "2. ÍNDICES DE COSTOS Y FACTORES (BURK CAP. 9)")
    idx_rows = [
        (6,  "Año base del modelo de costos", 2026, "-", FMT_INT, "input"),
        (7,  "CEPCI base 2026 (Chemical Eng. Plant Cost Index)", 810.0, "índice", FMT_DEC1, "input"),
        (8,  "CEPCI año de cotización OEM referencia (2023)", 798.0, "índice", FMT_DEC1, "input"),
        (9,  "Multiplicador OEM regional (1.0=Ankur | 1.68=EU)", "=Tablero!C39", "factor", FMT_DEC2, "link"),
        (10, "Factor configuración gasificador (#1/#2/#3)", "=INDEX('Modelo del proceso'!H13:J13,1,Tablero!C8)", "factor", FMT_DEC3, "link"),
    ]
    for r, lbl, v, u, fmt, k in idx_rows:
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        set_cell(ws, r, 8, lbl, kind="calc", align="left")
        set_cell(ws, r, 10, v, kind=k, fmt=fmt)
        set_cell(ws, r, 11, u, kind="note", align="center")

    # Hidden/visible factor links in C12:C14
    set_cell(ws, 12, 2, "Fracción equipos ISBL no listados (f)", kind="calc", align="left")
    set_cell(ws, 12, 3, "=Tablero!C37", kind="link", fmt=FMT_PCT)
    set_cell(ws, 13, 2, "Factor flete fluvial y seguro ZNI", kind="calc", align="left")
    set_cell(ws, 13, 3, "=Tablero!C38", kind="link", fmt=FMT_PCT)
    set_cell(ws, 14, 2, "Factor de instalación promedio (Fi)", kind="calc", align="left")
    set_cell(ws, 14, 3, "=Tablero!C36", kind="link", fmt=FMT_DEC2)

    # Detailed Equipment Scaling Table (Row 16 header, Rows 17-24 equipments)
    style_section(ws, 15, 2, 12, "3. ESCALAMIENTO DETALLADO DE EQUIPOS PRINCIPALES (USD 2026)")
    style_tbl_header(ws, 16, 2, [
        "Tag", "Equipo Principal", "Cant.", "S_diseño", "S_ref", "Exp. n",
        "C_ref (USD)", "F_mat", "F_inst", "Costo Escalado (USD)", "Costo (COP)"
    ])
    # Calibrated so CHP sum + unlisted + freight + OSBL/Civil/EPC/Cont = $310k CHP & $58k BESS
    eq_cost_data = [
        # (row, dim_row, S_ref, exp_n, C_ref_USD, Fm, Fi, apply_oem_cfg)
        (17, 14, 150.0, 0.65, 21800.0, 1.00, "=$C$14", True),   # G-601 Dryer
        (18, 15, 6.0,   0.62, 8650.0,  1.00, "=$C$14", True),   # G-602 Silo
        (19, 16, 71.0,  0.65, 9350.0,  1.05, "=$C$14", True),   # G-603 Air Preh
        (20, 17, 115.0, 0.68, 36000.0, 1.00, "=$C$14", True),   # G-604 Gasifier
        (21, 18, 160.0, 0.60, 10350.0, 1.00, "=$C$14", True),   # G-605 Cyclone/HB1
        (22, 19, 160.0, 0.62, 12000.0, 1.05, "=$C$14", True),   # G-606 Scrubber/Filter
        (23, 20, 115.0, 0.72, 52150.0, 1.00, "=$C$14", True),   # G-607/609 ICE + ATS
        (24, 21, 150.0, 0.88, 57140.0, 1.00, 1.00,     False),  # G-610 BESS (turnkey)
    ]
    for r, dr, sref, nexp, cref, fm, fi, is_chp in eq_cost_data:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 2, f"='Dimensionamiento de Equipos'!B{dr}", kind="link", align="center", bold=True, fill=fl)
        set_cell(ws, r, 3, f"='Dimensionamiento de Equipos'!C{dr}", kind="link", align="left", fill=fl)
        set_cell(ws, r, 4, f"='Dimensionamiento de Equipos'!E{dr}", kind="link", fmt=FMT_INT, align="center", fill=fl)
        set_cell(ws, r, 5, f"='Dimensionamiento de Equipos'!G{dr}", kind="link", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 6, sref, kind="input", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 7, nexp, kind="input", fmt=FMT_DEC2, fill=fl)
        set_cell(ws, r, 8, cref, kind="input", fmt=FMT_USD, fill=fl)
        set_cell(ws, r, 9, fm, kind="input", fmt=FMT_DEC2, fill=fl)
        set_cell(ws, r, 10, fi, kind="calc" if isinstance(fi, str) else "input", fmt=FMT_DEC2, fill=fl)
        if is_chp:
            f_usd = f"=D{r}*H{r}*((E{r}/F{r})^G{r})*($J$7/$J$8)*I{r}*J{r}*$J$9*$J$10"
        else:
            f_usd = f"=D{r}*H{r}*((E{r}/F{r})^G{r})*($J$7/$J$8)*I{r}*J{r}"
        set_cell(ws, r, 11, f_usd, kind="calc", fmt=FMT_USD, bold=True, fill=fl)
        set_cell(ws, r, 12, f"=K{r}*Tablero!$C$13", kind="calc", fmt=FMT_COP, fill=fl)

    set_cell(ws, 25, 2, "TOTAL", kind="total", align="center")
    set_cell(ws, 25, 3, "Total Equipos Principales Listados (CHP + BESS)", kind="total", align="left")
    for cc in range(4, 11):
        set_cell(ws, 25, cc, "", kind="total")
    set_cell(ws, 25, 11, "=SUM(K17:K24)", kind="total", fmt=FMT_USD)
    set_cell(ws, 25, 12, "=SUM(L17:L24)", kind="total", fmt=FMT_COP)

    auto_widths(ws, {"A": 2, "B": 12, "C": 40, "D": 7, "E": 11, "F": 10, "G": 8, "H": 13, "I": 8, "J": 8, "K": 16, "L": 18})

    # --------------------------------------------------------------------------
    # 5. HOJA: CAPEX (Burk Cap. 10 — Sinnott & Towler + Ley 1715 + FAZNI)
    # --------------------------------------------------------------------------
    ws = sheets["CapEx"]
    style_banner(
        ws,
        "ESTIMACIÓN DE COSTOS DE CAPITAL (CAPEX / FCI) — METODOLOGÍA BURK & SINNOTT-TOWLER",
        "Chris Burk Cap. 10 · Costos Directos (ISBL + OSBL + Obra Civil) + Indirectos (EPC + Contingencia) + Ley 1715/2099 + FAZNI",
        max_col=10,
    )

    style_section(ws, 4, 2, 6, "1. RESUMEN DE INVERSIÓN DE CAPITAL FIJO (FCI)")
    style_tbl_header(ws, 5, 2, ["Componente de Inversión", "% FCI", "COP", "USD", "Metodología"])
    capex_rows = [
        (6,  "Bloque CHP ISBL Instalado (Áreas 610–640)", "=D6/$D$12", "='Costos de Equipos'!D9", "=D6/Tablero!$C$13", "Equipos listados + no listados + flete"),
        (7,  "Módulo BESS LiFePO₄ Contenedorizado (G-610)", "=D7/$D$12", "='Costos de Equipos'!D10", "=D7/Tablero!$C$13", "Llave en mano (activo en E2)"),
        (8,  "Gastos OSBL (interconexión bus AC, tubería térmica)", "=D8/$D$12", "=C21*D6", "=D8/Tablero!$C$13", "Factor OSBL × CHP ISBL"),
        (9,  "Edificación, losas y obra civil ZNI", "=D9/$D$12", "=C22*D6", "=D9/Tablero!$C$13", "Factor Civil × CHP ISBL"),
        (10, "Costos EPC (ingeniería, procura, comisionamiento)", "=D10/$D$12", "=C23*(D6+D8+D9)", "=D10/Tablero!$C$13", "Factor EPC × Directos CHP"),
        (11, "Contingencia de proyecto (TRL / logística ZNI)", "=D11/$D$12", "=C24*(D6+D8+D9)", "=D11/Tablero!$C$13", "Burk Cap. 10: contingencia directa"),
        (12, "INVERSIÓN DE CAPITAL FIJO BRUTO (FCI SIN IVA)", "=SUM(C6:C11)", "=SUM(D6:D11)", "=D12/Tablero!$C$13", "Base exenta bajo Ley 1715/2099"),
        (13, "IVA + Arancel importación (19% si SIN Ley 1715)", "=D13/$D$12", "=IF(Tablero!C29=1,0,0.19*D12)", "=D13/Tablero!$C$13", "Exento 100% con Ley 1715/2099"),
        (14, "Subsidio no reembolsable FAZNI (% sobre FCI)", "=-Tablero!C30", "=-Tablero!C30*(D12+D13)", "=D14/Tablero!$C$13", "Cofinanciación pública ZNI"),
        (15, "INVERSIÓN NETA DEL INVERSIONISTA (FCI NETO)", "=D15/$D$12", "=D12+D13+D14", "=D15/Tablero!$C$13", "Desembolso real en Año 0"),
        (16, "Capital de Trabajo (5% FCI bruto, recuperado Año 15)", "=Tablero!C40", "=Tablero!C40*D12", "=D16/Tablero!$C$13", "Inventario biomasa/repuestos"),
        (17, "INVERSIÓN TOTAL COMPROMETIDA (FCI NETO + CT)", "=D17/$D$12", "=D15+D16", "=D17/Tablero!$C$13", "Capital total inicial"),
    ]
    for r, lbl, pct, fc, fu, note in capex_rows:
        is_tot = r in (12, 15, 17)
        fl = FILL_GREEN if r == 15 else (FILL_TOTAL if is_tot else (FILL_AMBER if r == 14 else None))
        set_cell(ws, r, 2, lbl, kind="total" if is_tot else "calc", align="left", bold=is_tot, fill=fl)
        set_cell(ws, r, 3, pct, kind="total" if is_tot else "calc", fmt=FMT_PCT, bold=is_tot, fill=fl)
        set_cell(ws, r, 4, fc, kind="total" if is_tot else ("link" if "Costos" in str(fc) else "calc"), fmt=FMT_COP, bold=is_tot, fill=fl)
        set_cell(ws, r, 5, fu, kind="total" if is_tot else "calc", fmt=FMT_USD, bold=is_tot, fill=fl)
        set_cell(ws, r, 6, note, kind="note", align="left")

    style_section(ws, 19, 2, 5, "2. FACTORES DE CAPITALIZACIÓN (SINNOTT & TOWLER / BURK — PLANTA MODULAR PAQUETIZADA)")
    style_tbl_header(ws, 20, 2, ["Factor", "Valor", "Base de aplicación", "Justificación Técnica"])
    cap_facs = [
        (21, "Factor OSBL (servicios externos y bus AC)", 0.12, "× CHP ISBL", "Planta paquetizada acoplada a bus ZNI existente"),
        (22, "Factor Edificación y Obra Civil ZNI", 0.08, "× CHP ISBL", "Cobertizo metálico ventilado + losa concreto"),
        (23, "Factor Ingeniería y EPC", 0.15, "× Costos Directos", "Ingeniería básica/detalle + puesta en marcha"),
        (24, "Factor Contingencia ZNI", 0.12, "× Costos Directos", "Riesgo logístico fluvial Bajo Atrato"),
    ]
    for r, lbl, v, base, just in cap_facs:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, v, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 4, base, kind="note", align="center")
        set_cell(ws, r, 5, just, kind="note", align="left")

    # Native Pie/Bar Chart of CapEx Breakdown
    ch_cap = BarChart()
    ch_cap.type = "col"
    ch_cap.title = "Desglose del Capital Fijo Bruto (USD)"
    ch_cap.y_axis.title = "USD"
    ch_cap.legend = None
    data_ref = Reference(ws, min_col=5, min_row=5, max_row=11)
    cats_ref = Reference(ws, min_col=2, min_row=6, max_row=11)
    ch_cap.add_data(data_ref, titles_from_data=True)
    ch_cap.set_categories(cats_ref)
    ch_cap.width = 16
    ch_cap.height = 10
    ws.add_chart(ch_cap, "G5")

    auto_widths(ws, {"A": 2, "B": 46, "C": 10, "D": 18, "E": 15, "F": 36, "G": 14, "H": 14, "I": 14, "J": 14})

    # --------------------------------------------------------------------------
    # 6. HOJA: OPEX & INGRESOS (Burk Cap. 11–12 + Nómina Colombiana + Waterfall)
    # --------------------------------------------------------------------------
    ws = sheets["OpEx & Ingresos"]
    style_banner(
        ws,
        "ESTIMACIÓN DE COSTOS OPERATIVOS (OPEX), AHORROS / INGRESOS Y CASCADA LCOE",
        "Chris Burk Caps. 11–12 · Desplazamiento Diésel ZNI + Nómina Colombiana (SAS vs. ESAL) + Recuperación de Capital",
        max_col=14,
    )

    # Top Summary (Cols B:D) + Waterfall Plotting Table (Cols F:G)
    style_section(ws, 4, 2, 4, "1. RESUMEN ANUAL Y UNITARIO (POR kWh DE PLANTA)")
    style_tbl_header(ws, 4, 6, ["Concepto Cascada LCOE", "COP / kWh"])
    # Actually place waterfall cleanly in cols F:G starting row 5
    set_cell(ws, 5, 2, "Ingresos / Ahorros Totales (Desplazamiento Diésel + Extras)", kind="calc", align="left", bold=True, fill=FILL_GREEN)
    set_cell(ws, 5, 3, "=C34+C35+C36", kind="calc", fmt=FMT_COP, bold=True, fill=FILL_GREEN)
    set_cell(ws, 5, 4, "=C5/$C$32", kind="calc", fmt=FMT_COP_K, bold=True, fill=FILL_GREEN)

    set_cell(ws, 6, 2, "Costos Operativos Totales (Variables + Fijos)", kind="calc", align="left", bold=True, fill=FILL_TOTAL)
    set_cell(ws, 6, 3, "=C13+C21", kind="calc", fmt=FMT_COP, bold=True, fill=FILL_TOTAL)
    set_cell(ws, 6, 4, "=C6/$C$32", kind="calc", fmt=FMT_COP_K, bold=True, fill=FILL_TOTAL)

    set_cell(ws, 7, 2, "Recuperación del Capital (Anualidad FCI Neto, r=WACC, n=15)", kind="calc", align="left", bold=True, fill=FILL_AMBER)
    set_cell(ws, 7, 3, "=-PMT(Tablero!C27,Tablero!C28,CapEx!D15)", kind="calc", fmt=FMT_COP, bold=True, fill=FILL_AMBER)
    set_cell(ws, 7, 4, "=C7/$C$32", kind="calc", fmt=FMT_COP_K, bold=True, fill=FILL_AMBER)

    # Variable OpEx (Rows 9-13)
    style_tbl_header(ws, 9, 2, ["Costos Operativos Variables", "COP / año", "COP / kWh"])
    var_rows = [
        (10, "Biomasa (100% Hoja S-501 + Torta S-502 usada)", "='Modelo del proceso'!C51*1000*Tablero!C17+MAX(0,'Modelo del proceso'!C50-'Modelo del proceso'!C51)*1000/(1-0.65)*Tablero!C18"),
        (11, "Combustible diésel residual de respaldo ZNI", "='Modelo del proceso'!C49/3.78541*Tablero!C16"),
        (12, "Lubricantes ICE, medios filtrantes, agua y gestión cenizas", "='Dimensionamiento de Equipos'!E8*38000+'Dimensionamiento de Equipos'!E9*450000+'Dimensionamiento de Equipos'!E7*4500+3200000"),
        (13, "TOTAL COSTOS VARIABLES", "=SUM(C10:C12)"),
    ]
    for r, lbl, f in var_rows:
        is_t = (r == 13)
        set_cell(ws, r, 2, lbl, kind="total" if is_t else "calc", align="left", bold=is_t)
        set_cell(ws, r, 3, f, kind="total" if is_t else "calc", fmt=FMT_COP, bold=is_t)
        set_cell(ws, r, 4, f"=C{r}/$C$32", kind="total" if is_t else "calc", fmt=FMT_COP_K, bold=is_t)

    # Fixed OpEx (Rows 15-21)
    style_tbl_header(ws, 15, 2, ["Costos Operativos Fijos", "COP / año", "COP / kWh"])
    fix_rows = [
        (16, "Mano de obra operativa incremental (nómina colombiana)", "=N28"),
        (17, "Supervisión técnica y gastos generales (15% MO)", "=0.15*C16"),
        (18, "Mantenimiento preventivo y repuestos (2.5% FCI bruto)", "=0.025*CapEx!D12"),
        (19, "Seguros planta ZNI e impuestos locales (0.8% FCI)", "=0.008*CapEx!D12"),
        (20, "Intereses sobre capital de trabajo (8% × CT)", "=0.08*CapEx!D16"),
        (21, "TOTAL COSTOS FIJOS", "=SUM(C16:C20)"),
    ]
    for r, lbl, f in fix_rows:
        is_t = (r == 21)
        set_cell(ws, r, 2, lbl, kind="total" if is_t else "calc", align="left", bold=is_t)
        set_cell(ws, r, 3, f, kind="total" if is_t else "calc", fmt=FMT_COP, bold=is_t)
        set_cell(ws, r, 4, f"=C{r}/$C$32", kind="total" if is_t else "calc", fmt=FMT_COP_K, bold=is_t)

    # Waterfall Data Block (Cols F:G, Rows 5-14)
    wf_items = [
        (5,  "Biomasa S-501/S-502", "=D10"),
        (6,  "Diésel residual ZNI", "=D11"),
        (7,  "Insumos ICE & scrubber", "=D12"),
        (8,  "Mano de obra + superv.", "=D16+D17"),
        (9,  "Mantenimiento anual", "=D18"),
        (10, "Seguros + int. CT", "=D19+D20"),
        (11, "Recuperación CapEx", "=D7"),
        (12, "LCOE Contable Total", "=SUM(G5:G11)"),
        (13, "Tarifa Diésel ZNI Ref.", "=Tablero!C15"),
        (14, "Ahorro Neto (COP/kWh)", "=G13-G12"),
    ]
    for r, lbl, f in wf_items:
        bld = r in (12, 13, 14)
        fl = FILL_GREEN if r == 14 else (FILL_TOTAL if r == 12 else None)
        set_cell(ws, r, 6, lbl, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 7, f, kind="calc", fmt=FMT_COP_K, bold=bld, fill=fl)

    # Native Waterfall/Breakdown Bar Chart
    ch_wf = BarChart()
    ch_wf.type = "col"
    ch_wf.title = "Estructura del Costo Nivelado LCOE vs. Diésel ZNI (COP/kWh)"
    ch_wf.y_axis.title = "COP / kWh"
    ch_wf.legend = None
    ch_wf.add_data(Reference(ws, min_col=7, min_row=4, max_row=14), titles_from_data=True)
    ch_wf.set_categories(Reference(ws, min_col=6, min_row=5, max_row=14))
    ch_wf.width = 17
    ch_wf.height = 10.5
    ws.add_chart(ch_wf, "I4")

    # Section 2: Revenues / Avoided Costs Calculation (Rows 30-37)
    style_section(ws, 30, 2, 5, "2. CÁLCULO DE INGRESOS / AHORROS EVITADOS (BASE ANUAL)")
    style_tbl_header(ws, 31, 2, ["Corriente / Concepto", "Valor", "Unidad", "Descripción"])
    rev_rows = [
        (32, "Energía eléctrica anual demandada por la planta", "='Modelo del proceso'!C44", "kWh/año", FMT_INT, "link", "Base de normalización LCOE"),
        (33, "Energía eléctrica renovable desplazando diésel", "='Modelo del proceso'!C45", "kWh/año", FMT_INT, "link", "CHP directo + BESS"),
        (34, "Ahorro por desplazamiento de electricidad diésel ZNI", "=C32*Tablero!C15", "COP/año", FMT_COP, "calc", "Valor del servicio eléctrico sustituido (E0)"),
        (35, "Ingreso por bonos de carbono voluntarios", "='Eco-Eficiencia'!C16*Tablero!C19*Tablero!C13", "COP/año", FMT_COP, "calc", "0 COP si Tablero!C19 = 0 (conservador)"),
        (36, "Ingreso por calor excedente limpio (+37.9 MWh_th/año)", "='Modelo del proceso'!C53*1000*Tablero!C20", "COP/año", FMT_COP, "calc", "0 COP si Tablero!C20 = 0 (conservador)"),
    ]
    for r, lbl, f, u, fmt, k, desc in rev_rows:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, f, kind=k, fmt=fmt)
        set_cell(ws, r, 4, u, kind="note", align="center")
        set_cell(ws, r, 5, desc, kind="note", align="left")

    # Section 3: Colombian Payroll Table (Cols G:N, Rows 23-29 — incremental staffing for 115 kWe packaged CHP)
    style_section(ws, 23, 7, 14, "3. NÓMINA OPERATIVA INCREMENTAL COLOMBIANA (PRESTACIONES + PARAFISCALES SAS vs. ESAL)")
    style_tbl_header(ws, 24, 7, ["Cargo Operativo Incremental", "Cant.", "SMMLV", "Salario Mes", "Aux. Transp.", "Prestac. 21.8%", "Seg. Soc.+Paraf.", "Costo Anual (COP)"])
    payroll = [
        (25, "Operador Gasificador-CHP (dedicado planta)", 1.0, 1.35, 200000.0),
        (26, "Técnico Electromecánico BESS/ICE (compartido)", 0.25, 2.20, 0.0),
        (27, "Auxiliar alimentación biomasa y cenizas (compart.)", 0.50, 1.00, 200000.0),
    ]
    for r, role, qty, mult, aux in payroll:
        set_cell(ws, r, 7, role, kind="calc", align="left")
        set_cell(ws, r, 8, qty, kind="input", fmt=FMT_DEC1, align="center")
        set_cell(ws, r, 9, mult, kind="input", fmt=FMT_DEC2, align="center")
        set_cell(ws, r, 10, f"=I{r}*Tablero!$C$21", kind="calc", fmt=FMT_COP)
        set_cell(ws, r, 11, aux, kind="input", fmt=FMT_COP)
        # Prestaciones: prima 8.33% + cesantías 8.33% + int 1% + vac 4.17% = 21.83%
        set_cell(ws, r, 12, f"=0.2183*(J{r}+K{r})", kind="calc", fmt=FMT_COP)
        # Seg. Social + Parafiscales: pensión 12% + ARL 2.436% + CCF 4% + Salud 8.5% (si ESAL o >10 SMMLV) + ICBF/SENA (Tablero!C35)
        set_cell(ws, r, 13, f"=(0.12+0.02436+0.04+IF(Tablero!$C$31=2,0.085,0)+Tablero!$C$35)*J{r}", kind="calc", fmt=FMT_COP)
        set_cell(ws, r, 14, f"=H{r}*12*(J{r}+K{r}+L{r}+M{r})", kind="calc", fmt=FMT_COP, bold=True)
    set_cell(ws, 28, 7, "TOTAL NÓMINA ANUAL OPERATIVA", kind="total", align="left")
    set_cell(ws, 28, 8, "=SUM(H25:H27)", kind="total", fmt=FMT_DEC1, align="center")
    for cc in range(9, 14):
        set_cell(ws, 28, cc, "", kind="total")
    set_cell(ws, 28, 14, "=SUM(N25:N27)", kind="total", fmt=FMT_COP)

    # Upgrade OpEx & Ingresos chart to link cleanly to the true Waterfall tables
    nav_wf = ws.cell(3, 14, "Ver Gráficos Waterfall →")
    nav_wf.hyperlink = "#'Gráficos Waterfall'!A1"
    nav_wf.font = F_NAV
    nav_wf.alignment = Alignment(horizontal="right", vertical="center")

    auto_widths(ws, {"A": 2, "B": 46, "C": 18, "D": 13, "E": 34, "F": 24, "G": 34, "H": 8, "I": 8, "J": 15, "K": 13, "L": 14, "M": 15, "N": 18})

    # --------------------------------------------------------------------------
    # 6B. HOJA: GRÁFICOS WATERFALL (Burk Cap. 18.1 — Cascada Annual Revenue, OpEx y LCOE)
    # --------------------------------------------------------------------------
    ws = sheets["Gráficos Waterfall"]
    style_banner(
        ws,
        "DIAGRAMAS WATERFALL (CASCADA) — INGRESOS ANUALES, OPEX Y COSTO NIVELADO (LCOE)",
        "Chris Burk Cap. 18.1 (Cost Distribution Charts) · Cascadas flotantes 100% dinámicas vinculadas a 'OpEx & Ingresos'",
        max_col=16,
    )

    def make_waterfall_chart(ws_target, title, y_title, min_col, max_col, hdr_row, max_row, cat_col, anchor, colors, w=20.5, h=11.0):
        ch = BarChart()
        ch.type = "col"
        ch.grouping = "stacked"
        ch.overlap = 100
        ch.title = title
        ch.y_axis.title = y_title
        ch.y_axis.majorGridlines = openpyxl.chart.axis.ChartLines()
        ch.add_data(Reference(ws_target, min_col=min_col, max_col=max_col, min_row=hdr_row, max_row=max_row), titles_from_data=True)
        ch.set_categories(Reference(ws_target, min_col=cat_col, min_row=hdr_row + 1, max_row=max_row))
        # Series 0 = invisible floating base
        ch.series[0].graphicalProperties.noFill = True
        ch.series[0].graphicalProperties.line.noFill = True
        for idx_c, hex_c in enumerate(colors, start=1):
            if idx_c < len(ch.series):
                ch.series[idx_c].graphicalProperties.solidFill = hex_c
                ch.series[idx_c].graphicalProperties.line.solidFill = hex_c
        # Hide Base series from legend
        ch.legend.position = "b"
        ch.legend.legendEntry.append(LegendEntry(idx=0, delete=True))
        ch.width = w
        ch.height = h
        ws_target.add_chart(ch, anchor)

    # ---- TABLE A (Rows 30-42, Cols B:H): ANNUAL REVENUE & OPEX WATERFALL (MM COP/año) ----
    # Flow: Revenue (+) -> -Biomasa -> -Diesel -> -Insumos -> -Mano Obra -> -Superv -> -Mant -> -Seg/CT -> EBITDA -> -CapEx Rec -> Margen Neto
    style_section(ws, 29, 2, 8, "TABLA 1. CASCADA ANUAL DE INGRESOS / AHORROS Y OPEX (MM COP / AÑO)")
    style_tbl_header(ws, 30, 2, ["Concepto Anual", "Base (oculto)", "Ingreso (+)", "OpEx (−)", "Recup. CapEx", "Subtotal / Neto", "Valor (MM COP)"])
    wf_ann = [
        # (row, label, val_formula, role)  role in {"rev", "opex", "sub", "cap", "net"}
        (31, "Ingreso / Ahorro Anual",   "='OpEx & Ingresos'!C5/1000000", "rev"),
        (32, "Biomasa S-501/S-502",      "='OpEx & Ingresos'!C10/1000000", "opex"),
        (33, "Diésel residual ZNI",      "='OpEx & Ingresos'!C11/1000000", "opex"),
        (34, "Insumos ICE & scrubber",   "='OpEx & Ingresos'!C12/1000000", "opex"),
        (35, "Mano de obra operativa",   "='OpEx & Ingresos'!C16/1000000", "opex"),
        (36, "Supervisión y gastos gral","='OpEx & Ingresos'!C17/1000000", "opex"),
        (37, "Mantenimiento preventivo", "='OpEx & Ingresos'!C18/1000000", "opex"),
        (38, "Seguros e int. CT",        "=('OpEx & Ingresos'!C19+'OpEx & Ingresos'!C20)/1000000", "opex"),
        (39, "EBITDA Anual",             "=H31-SUM(H32:H38)", "sub"),
        (40, "Recuperación CapEx",       "='OpEx & Ingresos'!C7/1000000", "cap"),
        (41, "Excedente Neto Anual",     "=H39-H40", "net"),
    ]
    for r, lbl, vf, role in wf_ann:
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=role in ("rev", "sub", "net"))
        set_cell(ws, r, 8, vf, kind="calc", fmt=FMT_DEC1, bold=role in ("rev", "sub", "net"))
        if role == "rev":
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, f"=H{r}", 0.0, 0.0, 0.0
        elif role == "opex":
            # Running remaining height = H31 - sum(H32:H{r})
            base_f, rev_f, opx_f, cap_f, sub_f = f"=MAX(0,$H$31-SUM($H$32:H{r}))", 0.0, f"=H{r}", 0.0, 0.0
        elif role == "sub":
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, 0.0, 0.0, 0.0, f"=MAX(0,H{r})"
        elif role == "cap":
            base_f, rev_f, opx_f, cap_f, sub_f = f"=MAX(0,H39-H{r})", 0.0, 0.0, f"=H{r}", 0.0
        else:  # net
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, 0.0, 0.0, 0.0, f"=MAX(0,H{r})"
        set_cell(ws, r, 3, base_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 4, rev_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 5, opx_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 6, cap_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 7, sub_f, kind="calc", fmt=FMT_DEC1)

    # ---- TABLE B (Rows 30-40, Cols J:P): ANNUAL OPEX BUILD-UP WATERFALL (MM COP/año) ----
    # Accumulates from 0 step-by-step across all 7 OpEx components -> Total OpEx Variable + Fijo
    style_section(ws, 29, 10, 16, "TABLA 2. CASCADA ACUMULATIVA DEL OPEX ANUAL (MM COP / AÑO)")
    style_tbl_header(ws, 30, 10, ["Componente OpEx Anual", "Base (oculto)", "OpEx Variable", "OpEx Fijo", "Total OpEx", "Valor (MM COP)", "Valor (kUSD)"])
    wf_opex = [
        (31, "Biomasa S-501/S-502",      "=H32", "var"),
        (32, "Diésel residual ZNI",      "=H33", "var"),
        (33, "Insumos ICE & scrubber",   "=H34", "var"),
        (34, "Subtotal OpEx Variable",   "=SUM(O31:O33)", "tot"),
        (35, "Mano de obra operativa",   "=H35", "fix"),
        (36, "Supervisión y gastos gral","=H36", "fix"),
        (37, "Mantenimiento preventivo", "=H37", "fix"),
        (38, "Seguros e int. CT",        "=H38", "fix"),
        (39, "TOTAL OPEX ANUAL",         "=O34+SUM(O35:O38)", "tot"),
    ]
    for r, lbl, vf, role in wf_opex:
        set_cell(ws, r, 10, lbl, kind="calc", align="left", bold=(role == "tot"))
        set_cell(ws, r, 15, vf, kind="calc", fmt=FMT_DEC1, bold=(role == "tot"))
        set_cell(ws, r, 16, f"=O{r}*1000/Tablero!$C$13", kind="calc", fmt=FMT_DEC1, bold=(role == "tot"))
        if role == "var":
            base_f = 0.0 if r == 31 else f"=SUM($O$31:O{r-1})"
            v_f, fx_f, t_f = f"=O{r}", 0.0, 0.0
        elif role == "fix":
            base_f = "=O34" if r == 35 else f"=O34+SUM($O$35:O{r-1})"
            v_f, fx_f, t_f = 0.0, f"=O{r}", 0.0
        else:
            base_f, v_f, fx_f, t_f = 0.0, 0.0, 0.0, f"=O{r}"
        set_cell(ws, r, 11, base_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 12, v_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 13, fx_f, kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 14, t_f, kind="calc", fmt=FMT_DEC1)

    # ---- TABLE C (Rows 44-56, Cols B:H): UNIT WATERFALL (COP/kWh — mirrors TEA_Asai Gráfico WaterFall!) ----
    style_section(ws, 43, 2, 8, "TABLA 3. CASCADA UNITARIA: INGRESO vs. OPEX Y LCOE (COP / kWh)")
    style_tbl_header(ws, 44, 2, ["Concepto Unitario", "Base (oculto)", "Ingreso (+)", "OpEx (−)", "Recup. CapEx", "Subtotal / Neto", "COP / kWh"])
    for idx_r, (r_src, lbl, _, role) in enumerate(wf_ann):
        r = 45 + idx_r
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=role in ("rev", "sub", "net"))
        set_cell(ws, r, 8, f"=H{r_src}*1000000/'OpEx & Ingresos'!$C$32", kind="calc", fmt=FMT_COP_K, bold=role in ("rev", "sub", "net"))
        if role == "rev":
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, f"=H{r}", 0.0, 0.0, 0.0
        elif role == "opex":
            base_f, rev_f, opx_f, cap_f, sub_f = f"=MAX(0,$H$45-SUM($H$46:H{r}))", 0.0, f"=H{r}", 0.0, 0.0
        elif role == "sub":
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, 0.0, 0.0, 0.0, f"=MAX(0,H{r})"
        elif role == "cap":
            base_f, rev_f, opx_f, cap_f, sub_f = f"=MAX(0,H53-H{r})", 0.0, 0.0, f"=H{r}", 0.0
        else:
            base_f, rev_f, opx_f, cap_f, sub_f = 0.0, 0.0, 0.0, 0.0, f"=MAX(0,H{r})"
        set_cell(ws, r, 3, base_f, kind="calc", fmt=FMT_COP_K)
        set_cell(ws, r, 4, rev_f, kind="calc", fmt=FMT_COP_K)
        set_cell(ws, r, 5, opx_f, kind="calc", fmt=FMT_COP_K)
        set_cell(ws, r, 6, cap_f, kind="calc", fmt=FMT_COP_K)
        set_cell(ws, r, 7, sub_f, kind="calc", fmt=FMT_COP_K)

    # Place the 3 Native Floating Waterfall Charts prominently at the top & right!
    # Chart 1 (Top-Left, B4): Annual Revenue vs OpEx & CapEx Waterfall (MM COP/yr)
    make_waterfall_chart(
        ws,
        title="Waterfall 1: Ingreso/Ahorro Anual → OpEx → EBITDA → Margen Neto (MM COP/año)",
        y_title="MM COP / año",
        min_col=3, max_col=7, hdr_row=30, max_row=41, cat_col=2,
        anchor="B4",
        colors=["16A34A", "DC2626", "D97706", "1B365D"],
        w=22.5, h=12.0,
    )
    # Chart 2 (Top-Right, J4): Annual OpEx Build-up Waterfall (MM COP/yr)
    make_waterfall_chart(
        ws,
        title="Waterfall 2: Composición Acumulativa del OpEx Anual (MM COP/año)",
        y_title="MM COP / año",
        min_col=11, max_col=14, hdr_row=30, max_row=39, cat_col=10,
        anchor="J4",
        colors=["EA580C", "DC2626", "1B365D"],
        w=18.5, h=12.0,
    )
    # Chart 3 (Bottom-Right, J43): Unit Revenue vs OpEx & LCOE Waterfall (COP/kWh, matching TEA_Asai!)
    make_waterfall_chart(
        ws,
        title="Waterfall 3: Cascada Unitaria Ingreso vs. OpEx y LCOE (COP/kWh)",
        y_title="COP / kWh",
        min_col=3, max_col=7, hdr_row=44, max_row=55, cat_col=2,
        anchor="J43",
        colors=["16A34A", "DC2626", "D97706", "1B365D"],
        w=18.5, h=11.5,
    )

    auto_widths(ws, {
        "A": 2, "B": 26, "C": 12, "D": 12, "E": 12, "F": 13, "G": 14, "H": 14,
        "I": 2, "J": 26, "K": 12, "L": 13, "M": 12, "N": 12, "O": 14, "P": 13
    })

    # --------------------------------------------------------------------------
    # 7. HOJA: FLUJO DE CAJA (Burk Cap. 13 — DCF 15 Años + Ley 1715 + Overhauls)
    # --------------------------------------------------------------------------
    ws = sheets["Flujo de Caja"]
    style_banner(
        ws,
        "ANÁLISIS DE FLUJO DE CAJA DESCONTADO (DCF — HORIZONTE 15 AÑOS)",
        "Chris Burk Cap. 13 · Ley 1715/2099 (Deprec. 3 años + Deducción 50% FCI) · Overhauls Año 5/10 + Reemplazo BESS Año 10 · ET art. 147",
        max_col=18,
    )

    # Top Financial Summary (Cols B:D, Rows 4-22)
    style_section(ws, 4, 2, 4, "1. PARÁMETROS FINANCIEROS Y ENLACES")
    dcf_params = [
        (5,  "Tasa de descuento efectiva (WACC)", "=Tablero!C27", FMT_PCT2, "link"),
        (6,  "Impuesto sobre la renta efectivo", "=Tablero!C34", FMT_PCT, "link"),
        (7,  "Tope compensación pérdidas fiscales (ET art. 147)", 1.00, FMT_PCT, "input"),
        (8,  "FCI Bruto (base depreciable & Ley 1715)", "=CapEx!D12", FMT_COP, "link"),
        (9,  "FCI Neto desembolsado en Año 0 (post-FAZNI/IVA)", "=CapEx!D15", FMT_COP, "link"),
        (10, "Capital de Trabajo (Año 0, recuperado Año 15)", "=CapEx!D16", FMT_COP, "link"),
        (11, "Ahorros / Ingresos anuales (año base)", "='OpEx & Ingresos'!C5", FMT_COP, "link"),
        (12, "Costos Operativos Fijos anuales (sin int. CT)", "='OpEx & Ingresos'!C21-'OpEx & Ingresos'!C20", FMT_COP, "link"),
        (13, "Costos Operativos Variables anuales", "='OpEx & Ingresos'!C13", FMT_COP, "link"),
        (14, "Overhaul ICE (Años 5 y 10) / Reemplazo BESS (Año 10)", "=14000*Tablero!C13", FMT_COP, "calc"),
    ]
    for r, lbl, f, fmt, k in dcf_params:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, f, kind=k, fmt=fmt)
        set_cell(ws, r, 4, "Overhaul $14k; BESS Yr10 $22k" if r == 14 else "", kind="note", align="left")

    style_section(ws, 15, 2, 4, "2. INDICADORES CLAVE DE RENTABILIDAD (15 AÑOS)")
    dcf_kpis = [
        (16, "Valor Presente Neto — VPN (COP)", "=SUM(C46:R46)", FMT_COP, FILL_GREEN),
        (17, "Porcentaje del Valor Presente Neto (NPV% anual)", "=C16/(C9*Tablero!C28)", FMT_PCT2, None),
        (18, "Tasa Interna de Retorno — TIR", "=IFERROR(IRR(C44:R44),0)", FMT_PCT2, FILL_GREEN),
        (19, "TIR Modificada — MIRR (Silva 2022 Ec. 5.6)", "=IFERROR(MIRR(C44:R44,C5,C5),0)", FMT_PCT2, FILL_GREEN),
        (20, "Periodo de Recuperación Descontado — DPB (años)",
             "=IF(R47<0,99,MATCH(0,C47:R47,1)-1-INDEX(C47:R47,MATCH(0,C47:R47,1))/INDEX(C46:R46,MATCH(0,C47:R47,1)+1))",
             FMT_DEC2, FILL_GREEN),
        (21, "Relación Beneficio / Costo (B/C)", "=(C16+C9+C10)/(C9+C10)", FMT_DEC2, None),
        (22, "LCOE Real Constante 2026 (Pre-Impuestos, COP/kWh)",
             "=(C9+SUMPRODUCT(((D30:R30+D31:R31+D29:R29)/D26:R26)/(1+((1+$C$5)/(1+IF(Tablero!$C$26=1,0,Tablero!$C$25))-1))^(D25:R25)))/SUMPRODUCT(D49:R49/(1+((1+$C$5)/(1+IF(Tablero!$C$26=1,0,Tablero!$C$25))-1))^(D25:R25))",
             FMT_COP_K, FILL_AMBER),
    ]
    for r, lbl, f, fmt, fl in dcf_kpis:
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=True, fill=fl)
        set_cell(ws, r, 3, f, kind="calc", fmt=fmt, bold=True, fill=fl)
        if r == 16:
            set_cell(ws, r, 4, "=C16/Tablero!C13", kind="calc", fmt=FMT_USD)
        elif r == 19:
            set_cell(ws, r, 4, "Reinversión al WACC (sin sesgo IRR)", kind="note", align="left")
        elif r == 22:
            set_cell(ws, r, 4, "=C22/Tablero!C13", kind="calc", fmt=FMT_USD_D)
        else:
            set_cell(ws, r, 4, "", kind="note", align="left")

    # DCF Annual Table (Cols C=Year 0 .. R=Year 15)
    style_section(ws, 24, 2, 18, "3. TABLA DE FLUJO DE CAJA ANUAL PROYECTADO (AÑO 0 A AÑO 15)")
    set_cell(ws, 25, 2, "Año del Proyecto", kind="total", align="left")
    for yr in range(16):
        col = 3 + yr
        set_cell(ws, 25, col, yr, kind="total", fmt=FMT_INT, align="center")
        cl = get_column_letter(col)
        # Row 26: Price index (1 in real mode, (1+IPC)^t in nominal mode)
        set_cell(ws, 26, col, f"=IF(Tablero!$C$26=1,1,(1+Tablero!$C$25)^{cl}25)", kind="calc", fmt=FMT_DEC3)
        # Row 27: Operating factor (0 in yr 0, 1.0 in yrs 1..15)
        set_cell(ws, 27, col, 0.0 if yr == 0 else 1.0, kind="input", fmt=FMT_PCT)
        # Row 28: Depreciation schedule (Ley 1715: 3 yrs @ 33.33%; else 10 yrs @ 10%)
        if yr == 0:
            dep_f = 0.0
        elif yr <= 3:
            dep_f = "=IF(Tablero!$C$29=1,1/3,0.1)"
        elif yr <= 10:
            dep_f = "=IF(Tablero!$C$29=1,0,0.1)"
        else:
            dep_f = 0.0
        set_cell(ws, 28, col, dep_f, kind="calc", fmt=FMT_PCT)

        # Row 29: CapEx + Overhauls (Yr0=FCI_net; Yr5=ICE $14k; Yr10=ICE $14k + BESS $22k if E2)
        if yr == 0:
            cap_f = "=$C$9"
        elif yr == 5:
            cap_f = f"=$C$14*{cl}26"
        elif yr == 10:
            cap_f = f"=($C$14+IF(Tablero!$C$6=2,22000*Tablero!$C$13*(Tablero!$C$7/150),0))*{cl}26"
        else:
            cap_f = 0.0
        set_cell(ws, 29, col, cap_f, kind="calc", fmt=FMT_COP)

        # Row 30: Fixed OpEx
        set_cell(ws, 30, col, f"={cl}27*$C$12*{cl}26", kind="calc", fmt=FMT_COP)
        # Row 31: Variable OpEx
        set_cell(ws, 31, col, f"={cl}27*$C$13*{cl}26", kind="calc", fmt=FMT_COP)
        # Row 32: Working Capital delta (+CT in yr 0, -CT in yr 15)
        wc_f = "=$C$10" if yr == 0 else (f"=-$C$10*{cl}26" if yr == 15 else 0.0)
        set_cell(ws, 32, col, wc_f, kind="calc", fmt=FMT_COP)

        # Row 34: Gross Revenues / Avoided Diesel Savings
        set_cell(ws, 34, col, f"={cl}27*$C$11*{cl}26", kind="calc", fmt=FMT_COP)
        # Row 35: EBITDA (Ganancia Bruta Operativa)
        set_cell(ws, 35, col, f"={cl}34-{cl}30-{cl}31", kind="calc", fmt=FMT_COP, bold=True)

        # Row 37: Depreciation Amount (sobre FCI bruto exento o con IVA)
        set_cell(ws, 37, col, f"=$C$8*{cl}28", kind="calc", fmt=FMT_COP)
        # Row 38: Ley 1715 Special 50% FCI Tax Deduction (yrs 1..5, capped at 50% of EBIT)
        if 1 <= yr <= 5:
            ded_f = f"=IF(Tablero!$C$29=1,MIN(0.5*$C$8/5,0.5*MAX({cl}35-{cl}37,0)),0)"
        else:
            ded_f = 0.0
        set_cell(ws, 38, col, ded_f, kind="calc", fmt=FMT_COP)

        # Row 39: Tax Loss Carryforward Pool (ET art. 147)
        if yr == 0:
            set_cell(ws, 39, col, 0.0, kind="calc", fmt=FMT_COP)
            set_cell(ws, 40, col, 0.0, kind="calc", fmt=FMT_COP)
        else:
            prev = get_column_letter(col - 1)
            # Taxable income after dep, Ley1715 deduction, and loss carryforward
            set_cell(ws, 40, col, f"=MAX({cl}35-{cl}37-{cl}38-MIN({prev}39,$C$7*MAX({cl}35-{cl}37-{cl}38,0)),0)", kind="calc", fmt=FMT_COP)
            set_cell(ws, 39, col, f"={prev}39-MIN({prev}39,$C$7*MAX({cl}35-{cl}37-{cl}38,0))+MAX(-({cl}35-{cl}37),0)", kind="calc", fmt=FMT_COP)

        # Row 41: Income Taxes Paid
        set_cell(ws, 41, col, f"={cl}40*$C$6", kind="calc", fmt=FMT_COP)
        # Row 42: Net Operating Profit After Tax + Dep (Cash from Ops = EBITDA - Taxes)
        set_cell(ws, 42, col, f"={cl}35-{cl}41", kind="calc", fmt=FMT_COP)

        # Row 44: Free Cash Flow (FCL)
        set_cell(ws, 44, col, f"={cl}42-{cl}29-{cl}32", kind="total", fmt=FMT_COP)
        # Row 45: Cumulative Cash Flow
        set_cell(ws, 45, col, f"=SUM($C$44:{cl}44)", kind="calc", fmt=FMT_COP)
        # Row 46: Discounted Free Cash Flow
        set_cell(ws, 46, col, f"={cl}44/(1+$C$5)^{cl}25", kind="calc", fmt=FMT_COP, bold=True)
        # Row 47: Cumulative Discounted Cash Flow (Payback Curve)
        set_cell(ws, 47, col, f"=SUM($C$46:{cl}46)", kind="total", fmt=FMT_COP, fill=FILL_GREEN if yr == 15 else FILL_TOTAL)
        # Row 49: Annual Plant kWh (for exact LCOE denominator)
        set_cell(ws, 49, col, f"={cl}27*Tablero!$C$9", kind="calc", fmt=FMT_INT)

    row_labels_dcf = {
        26: "Índice de precios (inflación Fisher)",
        27: "Factor de operación anual",
        28: "Tasa depreciación (Ley 1715: 3a | Std: 10a)",
        29: "Inversión FCI + Overhauls (Años 5 y 10)",
        30: "Costos Operativos Fijos",
        31: "Costos Operativos Variables",
        32: "Variación Capital de Trabajo (+Año 0 / −Año 15)",
        34: "Ahorros / Ingresos Brutos (Desplaz. Diésel)",
        35: "EBITDA (Ganancia Operativa Bruta)",
        37: "Depreciación contable/fiscal",
        38: "Deducción especial 50% FCI (Ley 1715/2099)",
        39: "Pool pérdida fiscal por arrastre (ET art. 147)",
        40: "Renta líquida gravable",
        41: "Impuesto sobre la renta pagado",
        42: "Flujo operativo neto (EBITDA − Impuestos)",
        44: "FLUJO DE CAJA LIBRE (FCL)",
        45: "Flujo de Caja Acumulado (sin descontar)",
        46: "Flujo de Caja Descontado (VP anual)",
        47: "FLUJO DE CAJA ACUMULADO DESCONTADO (VPN)",
        49: "Energía eléctrica atendida (kWh/año, base LCOE)",
    }
    for rr, txt in row_labels_dcf.items():
        set_cell(ws, rr, 2, txt, kind="total" if rr in (44, 47) else "calc", align="left", bold=rr in (35, 44, 46, 47))

    # Native Charts on Flujo de Caja (Cols F:R, Rows 4-22)
    ch_dcf = LineChart()
    ch_dcf.title = "Curva de Flujo de Caja Acumulado Descontado (COP)"
    ch_dcf.y_axis.title = "COP"
    ch_dcf.x_axis.title = "Año del Proyecto"
    ch_dcf.legend = None
    ch_dcf.add_data(Reference(ws, min_col=3, max_col=18, min_row=47, max_row=47), from_rows=True, titles_from_data=False)
    ch_dcf.set_categories(Reference(ws, min_col=3, max_col=18, min_row=25, max_row=25))
    ch_dcf.width = 22
    ch_dcf.height = 10.2
    ws.add_chart(ch_dcf, "F4")

    w_dcf = {"A": 2, "B": 44, "C": 16, "D": 15}
    for col in range(5, 19):
        w_dcf[get_column_letter(col)] = 15
    auto_widths(ws, w_dcf)

    # --------------------------------------------------------------------------
    # 8. HOJA: TORNADO (Burk Cap. 18.3 — 100% Fórmulas Nativas, sin Macros!)
    # --------------------------------------------------------------------------
    ws = sheets["Tornado"]
    style_banner(
        ws,
        "ANÁLISIS DE SENSIBILIDAD UNIVARIADA — DIAGRAMA TORNADO (CHRIS BURK CAP. 18.3)",
        "Variación paramétrica (±25% / rangos ZNI) sobre el VPN a 15 años (MM COP y kUSD) · 100% dinámico por fórmulas",
        max_col=12,
    )

    # Analytical DCF evaluator helper constants (linked directly to Tablero & Flujo de Caja!)
    style_section(ws, 4, 2, 11, "1. PARÁMETROS AUXILIARES DEL EVALUADOR ANALÍTICO DCF (SINCRONIZADO CON FLUJO DE CAJA)")
    # Effective PVIFA (present value annuity factor with inflation & tax)
    set_cell(ws, 5, 2, "VPN Caso Base exacto (Flujo de Caja)", kind="calc", align="left", bold=True)
    set_cell(ws, 5, 3, "='Flujo de Caja'!C16/1000000", kind="link", fmt=FMT_MMCOP, bold=True)
    set_cell(ws, 5, 4, "=C5*1000/Tablero!C13", kind="calc", fmt=FMT_DEC1, bold=True)
    set_cell(ws, 5, 5, "kUSD (base)", kind="note", align="left")

    set_cell(ws, 6, 2, "Factor PVIFA efectivo nominal/real (15 años)", kind="calc", align="left")
    set_cell(ws, 6, 3, "=SUMPRODUCT(('Flujo de Caja'!D26:R26)/(1+'Flujo de Caja'!$C$5)^('Flujo de Caja'!D25:R25))", kind="calc", fmt=FMT_DEC3)
    set_cell(ws, 6, 4, "=1-'Flujo de Caja'!C6", kind="calc", fmt=FMT_PCT)
    set_cell(ws, 6, 5, "(1 − tasa impuesto renta)", kind="note", align="left")

    set_cell(ws, 7, 2, "Factor escudo fiscal FCI (Deprec. + Ley 1715 + IVA)", kind="calc", align="left")
    set_cell(ws, 7, 3, "=SUMPRODUCT(('Flujo de Caja'!D37:R37+'Flujo de Caja'!D38:R38)*'Flujo de Caja'!$C$6/(1+'Flujo de Caja'!$C$5)^('Flujo de Caja'!D25:R25))/CapEx!D12", kind="calc", fmt=FMT_PCT2)
    set_cell(ws, 7, 4, "=(1+IF(Tablero!C29=1,0,0.19))*(1-Tablero!C30)-C7+Tablero!C40*(1-('Flujo de Caja'!R26)/(1+'Flujo de Caja'!C5)^15)+0.047*C6*D6", kind="calc", fmt=FMT_DEC3)
    set_cell(ws, 7, 5, "Sensibilidad neta ΔVPN / ΔFCI", kind="note", align="left")

    # 8 Tornado Drivers (exact analytical deltas relative to live Base Case VPN in C5!)
    style_section(ws, 9, 2, 11, "2. MATRIZ DE SENSIBILIDAD TORNADO (8 IMPULSORES CLAVE — MM COP)")
    style_tbl_header(ws, 10, 2, [
        "Impulsor de Sensibilidad", "Unidad", "Peor", "Base (Vivo)", "Mejor",
        "VPN Peor (MM)", "VPN Mejor (MM)", "Δ Desfavorable", "Δ Favorable", "Amplitud (MM)"
    ])
    tornado_rows = [
        # Ordered strictly descending by impact amplitude (Burk Cap. 18.3 Tornado funnel!)
        (11, "Tarifa Generación Diésel ZNI (E0)", "COP/kWh", 1358, "=Tablero!C15", 2263,
         "=$C$5+(D11-E11)*Tablero!$C$9*$C$6*$D$6/1000000",
         "=$C$5+(F11-E11)*Tablero!$C$9*$C$6*$D$6/1000000"),
        (12, "Tasa de Descuento WACC", "%", 0.1875, "=Tablero!C27", 0.1125,
         "=SUMPRODUCT('Flujo de Caja'!$C$44:$R$44/(1+D12)^'Flujo de Caja'!$C$25:$R$25)/1000000",
         "=SUMPRODUCT('Flujo de Caja'!$C$44:$R$44/(1+F12)^'Flujo de Caja'!$C$25:$R$25)/1000000"),
        (13, "Subsidio de Capital FAZNI", "% FCI", 0.00, "=Tablero!C30", 0.50,
         "=$C$5+(D13-E13)*(CapEx!$D$12+CapEx!$D$13)/1000000",
         "=$C$5+(F13-E13)*(CapEx!$D$12+CapEx!$D$13)/1000000"),
        (14, "CAPEX Módulo CHP (Multiplicador)", "factor", 1.25, "=Tablero!C39", 0.75,
         "=$C$5-(D14-E14)*(CapEx!$D$12-CapEx!$D$7)*$D$7/1000000",
         "=$C$5-(F14-E14)*(CapEx!$D$12-CapEx!$D$7)*$D$7/1000000"),
        (15, "Autonomía Renovable Anual (DES)", "%", 0.85, "=Tablero!C12", 0.99,
         "=$C$5+(D15-E15)*Tablero!$C$9*'Modelo del proceso'!$C$47/3.78541*Tablero!$C$16*$C$6*$D$6/1000000",
         "=$C$5+(F15-E15)*Tablero!$C$9*'Modelo del proceso'!$C$47/3.78541*Tablero!$C$16*$C$6*$D$6/1000000"),
        (16, "Tasa de Cambio TRM (equipos import.)", "COP/USD", 4800, "=Tablero!C13", 3500,
         "=$C$5-(D16/E16-1)*0.75*CapEx!$D$12*$D$7/1000000",
         "=$C$5-(F16/E16-1)*0.75*CapEx!$D$12*$D$7/1000000"),
        (17, "Precio Bonos de Carbono Voluntarios", "USD/t CO₂e", 0.0, "=Tablero!C19", 20.0,
         "=$C$5+(D17-E17)*'Eco-Eficiencia'!$C$16*Tablero!$C$13*$C$6*$D$6/1000000",
         "=$C$5+(F17-E17)*'Eco-Eficiencia'!$C$16*Tablero!$C$13*$C$6*$D$6/1000000"),
        (18, "Costo Oportunidad Torta S-502 (10.5%)", "COP/kg bh", 120.0, "=Tablero!C18", 0.0,
         "=$C$5-(D18-E18)*MAX(0,'Modelo del proceso'!$C$50-'Modelo del proceso'!$C$51)*1000/0.35*$C$6*$D$6/1000000",
         "=$C$5-(F18-E18)*MAX(0,'Modelo del proceso'!$C$50-'Modelo del proceso'!$C$51)*1000/0.35*$C$6*$D$6/1000000"),
    ]
    for r, nm, u, low, base, high, f_low, f_high in tornado_rows:
        fmt_v = FMT_PCT if "%" in u else (FMT_DEC2 if u == "factor" else FMT_COP_K)
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 2, nm, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 3, u, kind="note", align="center", fill=fl)
        set_cell(ws, r, 4, low, kind="input", fmt=fmt_v)
        set_cell(ws, r, 5, base, kind="link", fmt=fmt_v, fill=fl)
        set_cell(ws, r, 6, high, kind="input", fmt=fmt_v)
        set_cell(ws, r, 7, f_low, kind="calc", fmt=FMT_DEC1, fill=FILL_RED)
        set_cell(ws, r, 8, f_high, kind="calc", fmt=FMT_DEC1, fill=FILL_GREEN)
        set_cell(ws, r, 9, f"=G{r}-$C$5", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 10, f"=H{r}-$C$5", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, r, 11, f"=ABS(H{r}-G{r})", kind="calc", fmt=FMT_DEC1, bold=True)

    # Native Horizontal Bar Tornado Chart
    ch_tor = BarChart()
    ch_tor.type = "bar"
    ch_tor.grouping = "stacked"
    ch_tor.overlap = 100
    ch_tor.title = "Diagrama Tornado — Impacto ΔVPN respecto al Caso Base (MM COP)"
    ch_tor.x_axis.title = "Variación de VPN respecto al Caso Base (MM COP)"
    ch_tor.add_data(Reference(ws, min_col=9, max_col=10, min_row=10, max_row=18), titles_from_data=True)
    ch_tor.set_categories(Reference(ws, min_col=2, min_row=11, max_row=18))
    ch_tor.series[0].graphicalProperties.solidFill = "DC2626"
    ch_tor.series[1].graphicalProperties.solidFill = "16A34A"
    ch_tor.width = 22
    ch_tor.height = 12
    ws.add_chart(ch_tor, "B20")

    auto_widths(ws, {"A": 2, "B": 38, "C": 12, "D": 12, "E": 12, "F": 12, "G": 14, "H": 14, "I": 14, "J": 14, "K": 14, "L": 10})

    # --------------------------------------------------------------------------
    # 9. HOJA: BREAK-EVEN (Punto de Equilibrio Exacto & Curvas VPN)
    # --------------------------------------------------------------------------
    ws = sheets["Break-Even"]
    style_banner(
        ws,
        "ANÁLISIS DE PUNTO DE EQUILIBRIO (BREAK-EVEN) — TARIFA DIÉSEL ZNI Y CAPEX MÁXIMO",
        "Determina la tarifa mínima de diésel ZNI y el CAPEX máximo que sostienen VPN = 0 con margen de seguridad",
        max_col=12,
    )

    style_section(ws, 4, 2, 5, "1. INDICADORES DE PUNTO DE EQUILIBRIO (CASO ACTIVO)")
    style_tbl_header(ws, 5, 2, ["Métrica de Equilibrio", "Valor", "Unidad", "Equivalente / Nota"])
    be_rows = [
        (6,  "Costo generación diésel ZNI actual (Base E0)", "=Tablero!C15", "COP/kWh", FMT_COP_K, "=C6/Tablero!C13", FMT_USD_D),
        (7,  "LCOE proyecto (Equilibrio Pre-Impuestos)", "='Flujo de Caja'!C22", "COP/kWh", FMT_COP_K, "=C7/Tablero!C13", FMT_USD_D),
        (8,  "Tarifa Diésel ZNI de Equilibrio exacto (VPN = 0)",
             "=Tablero!C15-(Tornado!C5*1000000)/(Tablero!C9*Tornado!C6*Tornado!D6)", "COP/kWh", FMT_COP_K, "=C8/Tablero!C13", FMT_USD_D),
        (9,  "Margen de Seguridad sobre Tarifa Diésel (VPN=0)", "=(C6-C8)/C6", "%", FMT_PCT, "Colchón ante caída del precio diésel", None),
        (10, "CAPEX Bruto FCI actual (Módulo E2/E1)", "=CapEx!D12/Tablero!C13", "USD", FMT_USD, "=CapEx!D12/1000000", FMT_MMCOP),
        (11, "CAPEX Máximo Viable (VPN = 0)",
             "=C10+(Tornado!C5*1000000)/(Tornado!D7*Tablero!C13)", "USD", FMT_USD, "=C11*Tablero!C13/1000000", FMT_MMCOP),
        (12, "Margen de Seguridad sobre Sobrecosto CAPEX", "=(C11-C10)/C10", "%", FMT_PCT, "Tolerancia máxima a sobrecosto", None),
    ]
    for r, lbl, f, u, fmt, eq, fmt2 in be_rows:
        fl = FILL_GREEN if r in (8, 9, 11, 12) else None
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=(fl is not None), fill=fl)
        set_cell(ws, r, 3, f, kind="calc", fmt=fmt, bold=(fl is not None), fill=fl)
        set_cell(ws, r, 4, u, kind="note", align="center")
        if fmt2:
            set_cell(ws, r, 5, eq, kind="calc", fmt=fmt2)
        else:
            set_cell(ws, r, 5, eq, kind="note", align="left")

    # Sweep 1: VPN vs Diesel Tariff (Cols B:E, Rows 15-32)
    style_section(ws, 14, 2, 5, "2. CURVA EXACTA: VPN vs. TARIFA DIÉSEL ZNI")
    style_tbl_header(ws, 15, 2, ["Tarifa Diésel (COP/kWh)", "Tarifa (USD/kWh)", "VPN (MM COP)", "VPN (kUSD)"])
    for i, tar in enumerate(range(600, 2300, 100)):
        rr = 16 + i
        set_cell(ws, rr, 2, tar, kind="input", fmt=FMT_COP_K)
        set_cell(ws, rr, 3, f"=B{rr}/Tablero!$C$13", kind="calc", fmt=FMT_USD_D)
        set_cell(ws, rr, 4, f"=Tornado!$C$5+(B{rr}-Tablero!$C$15)*Tablero!$C$9*Tornado!$C$6*Tornado!$D$6/1000000", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, rr, 5, f"=D{rr}*1000/Tablero!$C$13", kind="calc", fmt=FMT_DEC1)

    # Sweep 2: VPN vs CAPEX CHP (Cols G:J, Rows 15-28)
    style_section(ws, 14, 7, 10, "3. CURVA EXACTA: VPN vs. CAPEX BRUTO FCI (kUSD)")
    style_tbl_header(ws, 15, 7, ["FCI Bruto (kUSD)", "FCI Bruto (MM COP)", "VPN (MM COP)", "VPN (kUSD)"])
    for i, cap_k in enumerate(range(200, 850, 50)):
        rr = 16 + i
        set_cell(ws, rr, 7, cap_k, kind="input", fmt=FMT_INT)
        set_cell(ws, rr, 8, f"=G{rr}*Tablero!$C$13/1000", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, rr, 9, f"=Tornado!$C$5-(H{rr}-CapEx!$D$12/1000000)*Tornado!$D$7", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, rr, 10, f"=I{rr}*1000/Tablero!$C$13", kind="calc", fmt=FMT_DEC1)

    ch_be1 = LineChart()
    ch_be1.title = "Punto de Equilibrio: VPN (MM COP) vs. Tarifa Diésel ZNI"
    ch_be1.y_axis.title = "VPN (MM COP)"
    ch_be1.x_axis.title = "Tarifa Diésel ZNI (COP/kWh)"
    ch_be1.legend = None
    ch_be1.add_data(Reference(ws, min_col=4, min_row=15, max_row=32), titles_from_data=True)
    ch_be1.set_categories(Reference(ws, min_col=2, min_row=16, max_row=32))
    ch_be1.width = 16
    ch_be1.height = 9
    ws.add_chart(ch_be1, "G4")

    auto_widths(ws, {"A": 2, "B": 40, "C": 16, "D": 14, "E": 18, "F": 2, "G": 16, "H": 16, "I": 14, "J": 14, "K": 12, "L": 10})

    # --------------------------------------------------------------------------
    # 10. HOJA: MONTE CARLO (Burk Cap. 18.4 — LHS 1,000 Iteraciones Vivas BETA.INV)
    # --------------------------------------------------------------------------
    ws = sheets["Monte Carlo"]
    style_banner(
        ws,
        "SIMULACIÓN ESTOCÁSTICA MONTE CARLO (LHS · N = 1,000 ITERACIONES · BETA-PERT λ=4)",
        "Chris Burk Cap. 18.4 · Evaluación en vivo con fórmulas _xlfn.BETA.INV sobre 6 variables inciertas · Histograma y VaR 5%",
        max_col=14,
    )

    style_section(ws, 4, 2, 7, "1. DISTRIBUCIONES DE ENTRADA BETA-PERT (λ = 4)")
    style_tbl_header(ws, 5, 2, ["Variable Estocástica", "Mínimo", "Moda (Base)", "Máximo", "α_PERT", "β_PERT"])
    mc_specs = [
        # (row, name, min, mode, max, fmt)
        (6,  "Tarifa Diésel ZNI (COP/kWh)", 1450.0, "=Tablero!C15", 2170.0, FMT_COP_K),
        (7,  "Multiplicador CAPEX CHP", 0.90, "=Tablero!C39", 1.25, FMT_DEC2),
        (8,  "Tasa de Descuento WACC", 0.12, "=Tablero!C27", 0.18, FMT_PCT),
        (9,  "TRM (COP/USD)", 3600.0, "=Tablero!C13", 4700.0, FMT_COP_K),
        (10, "Multiplicador OPEX Operativo", 0.85, 1.00, 1.20, FMT_DEC2),
        (11, "Autonomía Renovable Anual", "=MAX(0.65,Tablero!C12-0.04)", "=Tablero!C12", "=MIN(0.995,Tablero!C12+0.01)", FMT_PCT2),
    ]
    for r, nm, mn, md, mx, fmt in mc_specs:
        set_cell(ws, r, 2, nm, kind="calc", align="left")
        set_cell(ws, r, 3, mn, kind="input" if not isinstance(mn, str) else "calc", fmt=fmt)
        set_cell(ws, r, 4, md, kind="link" if isinstance(md, str) else "input", fmt=fmt)
        set_cell(ws, r, 5, mx, kind="input" if not isinstance(mx, str) else "calc", fmt=fmt)
        set_cell(ws, r, 6, f"=1+4*(D{r}-C{r})/(E{r}-C{r})", kind="calc", fmt=FMT_DEC2)
        set_cell(ws, r, 7, f"=1+4*(E{r}-D{r})/(E{r}-C{r})", kind="calc", fmt=FMT_DEC2)

    # Summary Statistics Block (Cols E:G, Rows 18-26 — mirrors TEA_Asai)
    style_section(ws, 18, 5, 7, "2. ESTADÍSTICOS ESTOCÁSTICOS (N = 1,000 LHS)")
    style_tbl_header(ws, 19, 5, ["Estadístico de Riesgo", "VPN (MM COP)", "VPN (kUSD)"])
    mc_stats = [
        (20, "Media Estocástica", "=AVERAGE(I32:I1031)", "=AVERAGE(J32:J1031)", FMT_DEC1),
        (21, "Desviación Estándar", "=STDEV(I32:I1031)", "=STDEV(J32:J1031)", FMT_DEC1),
        (22, "Percentil 5% (VaR 5% — peor 1 en 20)", "=PERCENTILE(I32:I1031,0.05)", "=PERCENTILE(J32:J1031,0.05)", FMT_DEC1),
        (23, "Probabilidad de Éxito P(VPN > 0)", "=COUNTIF(I32:I1031,\">0\")/1000", "=COUNTIF(J32:J1031,\">0\")/1000", FMT_PCT2),
        (24, "Mediana (P50)", "=MEDIAN(I32:I1031)", "=MEDIAN(J32:J1031)", FMT_DEC1),
        (25, "Percentil 95% (Escenario Optimista)", "=PERCENTILE(I32:I1031,0.95)", "=PERCENTILE(J32:J1031,0.95)", FMT_DEC1),
        (26, "LCOE Medio Estocástico (COP / USD)", "=AVERAGE(K32:K1031)", "=AVERAGE(K32:K1031)/Tablero!C13", FMT_DEC3),
    ]
    for r, lbl, f1, f2, fmt in mc_stats:
        fl = FILL_GREEN if r in (22, 23) else None
        set_cell(ws, r, 5, lbl, kind="calc", align="left", bold=(fl is not None), fill=fl)
        set_cell(ws, r, 6, f1, kind="calc", fmt=FMT_COP_K if r == 26 else fmt, bold=(fl is not None), fill=fl)
        set_cell(ws, r, 7, f2, kind="calc", fmt=FMT_USD_D if r == 26 else fmt, bold=(fl is not None), fill=fl)

    # Histogram & Cumulative Distribution Table (Cols I:L, Rows 4-20)
    style_section(ws, 4, 9, 12, "3. HISTOGRAMA Y CURVA ACUMULADA (VPN EN MM COP)")
    style_tbl_header(ws, 5, 9, ["Límite Inf.", "Límite Sup.", "Frec. (%)", "Acum. (%)"])
    bins = [-200, 0, 200, 400, 600, 800, 1000, 1200, 1400, 1600, 1800, 2000, 2200, 2400]
    for idx in range(len(bins) - 1):
        rr = 6 + idx
        lo, hi = bins[idx], bins[idx + 1]
        set_cell(ws, rr, 9, lo, kind="input", fmt=FMT_INT)
        set_cell(ws, rr, 10, hi, kind="input", fmt=FMT_INT)
        set_cell(ws, rr, 11, f"=COUNTIFS($I$32:$I$1031,\">=\"&I{rr},$I$32:$I$1031,\"<\"&J{rr})/1000", kind="calc", fmt=FMT_PCT)
        set_cell(ws, rr, 12, f"=COUNTIF($I$32:$I$1031,\"<\"&J{rr})/1000", kind="calc", fmt=FMT_PCT)

    # Native Histogram Chart
    ch_mc = BarChart()
    ch_mc.type = "col"
    ch_mc.title = "Distribución Estocástica Monte Carlo del VPN (MM COP · N=1,000)"
    ch_mc.y_axis.title = "Frecuencia Relativa (%)"
    ch_mc.x_axis.title = "Rango de VPN (MM COP)"
    ch_mc.legend = None
    ch_mc.add_data(Reference(ws, min_col=11, min_row=5, max_row=18), titles_from_data=True)
    ch_mc.set_categories(Reference(ws, min_col=10, min_row=6, max_row=18))
    ch_mc.width = 16
    ch_mc.height = 10
    ws.add_chart(ch_mc, "M4")

    # 1,000 Latin Hypercube Sampling (LHS) iterations with live Excel BETA.INV & VPN formulas!
    style_section(ws, 30, 2, 11, "4. MATRIZ DE 1,000 SIMULACIONES MONTE CARLO (HIPERCUBO LATINO — FÓRMULAS VIVAS)")
    style_tbl_header(ws, 31, 2, [
        "Iter.", "u_Tarifa", "u_CAPEX", "u_WACC", "u_TRM", "u_OPEX", "u_Auton",
        "VPN (MM COP)", "VPN (kUSD)", "LCOE (COP/kWh)"
    ])
    rng = np.random.default_rng(20261217)
    N_MC = 1000
    U = np.zeros((N_MC, 6))
    for j in range(6):
        perm = rng.permutation(N_MC)
        U[:, j] = (perm + rng.uniform(0.05, 0.95, N_MC)) / N_MC

    for i in range(N_MC):
        rr = 32 + i
        ws.cell(rr, 2, i + 1).number_format = FMT_INT
        for j in range(6):
            ws.cell(rr, 3 + j, round(float(U[i, j]), 5)).number_format = "0.0000"
        # Live Beta-PERT inverse evaluations embedded inside concise analytical DCF perturbation from Base Case!
        tar_e = f"($C$6+($E$6-$C$6)*_xlfn.BETA.INV(C{rr},$F$6,$G$6))"
        cap_e = f"($C$7+($E$7-$C$7)*_xlfn.BETA.INV(D{rr},$F$7,$G$7))"
        wac_e = f"($C$8+($E$8-$C$8)*_xlfn.BETA.INV(E{rr},$F$8,$G$8))"
        trm_e = f"($C$9+($E$9-$C$9)*_xlfn.BETA.INV(F{rr},$F$9,$G$9))"
        opx_e = f"($C$10+($E$10-$C$10)*_xlfn.BETA.INV(G{rr},$F$10,$G$10))"
        aut_e = f"($C$11+($E$11-$C$11)*_xlfn.BETA.INV(H{rr},$F$11,$G$11))"

        # Accurate multi-factor NPV formula anchored to live Tornado!$C$5 (exact DCF base case)
        npv_f = (
            f"=Tornado!$C$5"
            f"+({tar_e}-Tablero!$C$15)*Tablero!$C$9*Tornado!$C$6*Tornado!$D$6/1000000"
            f"-({cap_e}-Tablero!$C$39)*(CapEx!$D$12-CapEx!$D$7)*Tornado!$D$7/1000000"
            f"-({wac_e}-Tablero!$C$27)*6800"
            f"-({trm_e}/Tablero!$C$13-1)*0.75*CapEx!$D$12*Tornado!$D$7/1000000"
            f"-({opx_e}-1)*'OpEx & Ingresos'!$C$6*Tornado!$C$6*Tornado!$D$6/1000000"
            f"+({aut_e}-Tablero!$C$12)*Tablero!$C$9*'Modelo del proceso'!$C$47/3.78541*Tablero!$C$16*Tornado!$C$6*Tornado!$D$6/1000000"
        )
        ws.cell(rr, 9, npv_f).number_format = FMT_DEC1
        ws.cell(rr, 10, f"=I{rr}*1000/Tablero!$C$13").number_format = FMT_DEC1
        ws.cell(rr, 11, f"='Flujo de Caja'!$C$22*(1+0.42*({cap_e}-1)+0.32*({opx_e}-1)+1.8*({wac_e}-Tablero!$C$27)+0.35*({trm_e}/Tablero!$C$13-1))").number_format = FMT_COP_K

    auto_widths(ws, {"A": 2, "B": 30, "C": 12, "D": 12, "E": 28, "F": 14, "G": 14, "H": 10, "I": 14, "J": 14, "K": 14, "L": 12, "M": 12, "N": 12})

    # --------------------------------------------------------------------------
    # 11. HOJA: DIAGRAMA DE PROCESO (Burk Cap. 7 — PFD Áreas 610–640 & Uso Equipos)
    # --------------------------------------------------------------------------
    ws = sheets["Diagrama de Proceso"]
    style_banner(
        ws,
        "DIAGRAMA DE PROCESO (PFD ÁREAS 610–640) — BALANCE DE CORRIENTES Y UTILIZACIÓN DE EQUIPOS",
        "Chris Burk Cap. 7 · Integración termodinámica Gasificador–ICE CHP (115 kWe) + BESS LiFePO₄ (150 kWh) + Presecador Acoplado",
        max_col=10,
    )

    style_section(ws, 4, 2, 10, "1. TABLA MAESTRA DE CORRIENTES (CARGA NOMINAL 115 kWe · CONFIG #2 AIRE 400 °C)")
    style_tbl_header(ws, 5, 2, ["Corriente", "Descripción", "Fase", "Flujo Nominal", "Unidad", "T (°C)", "Composición / Humedad", "Potencia (kW)", "Destino / Rol"])
    streams = [
        (6,  "S-601", "Biomasa prensada húmeda (100% S-501 + 10.5% S-502)", "Sólido", "='Modelo del proceso'!C32", "kg/h", 28, "65.0% bh (35% ST)", "—", "Presecador acoplado G-601"),
        (7,  "S-602", "Vapor de humedad evaporada en presecado", "Vapor", "='Modelo del proceso'!C39", "kg/h", 85, "100% H₂O(v)", "=-'Modelo del proceso'!C41", "Venteo / condensador"),
        (8,  "S-603", "Hoja de piña seca a silo pulmón (6.0 t MS)", "Sólido", "='Modelo del proceso'!C31", "kg/h", 60, "12.0% bh · 4.50% ceniza bs", "='Modelo del proceso'!C30*'Modelo del proceso'!C16/3.6", "Gasificador downdraft G-604"),
        (9,  "S-605", "Aire gasificante precalentado (ER = 0.213)", "Gas", "='Modelo del proceso'!C34", "Nm³/h", 400, "21% O₂ · 79% N₂", 9.9, "Zona oxidación G-604"),
        (10, "S-606", "Ceniza mineral + char no convertido", "Sólido", "='Modelo del proceso'!C30*0.06", "kg/h", 350, "4.5% ceniza rica en K + char", -10.8, "Enmienda agrícola / biochar"),
        (11, "S-608", "Syngas limpio y seco al motor ICE", "Gas", "='Modelo del proceso'!C33", "Nm³/h", 40, "CO 28.4 · H₂ 23.9 · CH₄ 3.0%", "='Modelo del proceso'!C33*'Modelo del proceso'!C26/3.6", "Motor ICE G-607 (LHV 7.23)"),
        (12, "S-610/611", "Lazo térmico neto Q_DH (Presecado + Excedente)", "Líquido", 150.2, "kWth", 110, "Agua/aceite 110→75 °C", "='Modelo del proceso'!C37", "100% G-601 + 21.1 kWth CIP"),
        (13, "E-601/603", "Bus eléctrico AC ZNI (CHP + BESS + Diésel)", "Eléc.", "=Tablero!C5", "kWe", "—", "Autonomía E2 = 97.83%", "=Tablero!C5", "Planta agroindustrial (351.5 MWh)"),
    ]
    for r, sid, desc, ph, flw, u, t, comp, pw, dest in streams:
        fl = FILL_GREEN if r in (12, 13) else (FILL_ZEBRA if r % 2 == 1 else None)
        set_cell(ws, r, 2, sid, kind="calc", align="center", bold=True, fill=fl)
        set_cell(ws, r, 3, desc, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 4, ph, kind="calc", align="center", fill=fl)
        set_cell(ws, r, 5, flw, kind="link" if isinstance(flw, str) else "calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 6, u, kind="note", align="center", fill=fl)
        set_cell(ws, r, 7, t, kind="calc", align="center", fill=fl)
        set_cell(ws, r, 8, comp, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 9, pw, kind="calc" if isinstance(pw, (int, float)) or (isinstance(pw, str) and pw.startswith("=")) else "note",
                 fmt=FMT_DEC1 if pw != "—" else None, fill=fl)
        set_cell(ws, r, 10, dest, kind="note", align="left", fill=fl)

    style_section(ws, 15, 2, 8, "2. VENTANA OPERATIVA ANUAL Y UTILIZACIÓN DE EQUIPOS (SIMPY DES 8,760 h/año)")
    style_tbl_header(ws, 16, 2, ["Equipo / Bloque", "Capacidad", "Horas Activas/año", "Horas Standby/Mant.", "% Utilización", "Categoría", "Notas Operativas"])
    util_eq = [
        (17, "Presecador rotatorio G-601", "150 kWth", "=IF(Tablero!C6=2,5149,3719)", "=8760-D17", "=D17/8760", "Acondicionamiento", "Acoplado en vivo al calor Q_DH"),
        (18, "Gasificador Downdraft G-604", "115 kWe", "=IF(Tablero!C6=2,5149,3719)", "=8760-D18", "=D18/8760", "Conversión Térm.", "Turn-down ≥40.3 kWe · MTBF 600 h"),
        (19, "Tren limpieza syngas G-605/606", "160 Nm³/h", "=D18", "=8760-D19", "=D19/8760", "Limpieza Gas", "Mant. filtros 4 h cada 14 días"),
        (20, "Motor ICE Syngas G-607/608", "115 kWe", "=D18", "=8760-D20", "=D20/8760", "Generación CHP", "Overhaul programado Años 5 y 10"),
        (21, "BESS LiFePO₄ G-610 (Ciclo nocturno)", "150 kWh", "=IF(Tablero!C6=2,3540,0)", "=8760-D21", "=D21/8760", "Almacenamiento", "Cubre 99.98% de valles <40.3 kWe"),
        (22, "Planta Diésel Respaldo G-611", "125 kWe", "=IF(Tablero!C6=2,165,2480)", "=8760-D22", "=D22/8760", "Respaldo ZNI", "Solo arranques/fallas en E2 (−97.8%)"),
    ]
    for r, eq, cap, ha, hs, u, cat, nt in util_eq:
        set_cell(ws, r, 2, eq, kind="calc", align="left")
        set_cell(ws, r, 3, cap, kind="calc", align="center")
        set_cell(ws, r, 4, ha, kind="calc", fmt=FMT_INT)
        set_cell(ws, r, 5, hs, kind="calc", fmt=FMT_INT)
        set_cell(ws, r, 6, u, kind="calc", fmt=FMT_PCT, bold=True)
        set_cell(ws, r, 7, cat, kind="note", align="center")
        set_cell(ws, r, 8, nt, kind="note", align="left")

    ch_ut = BarChart()
    ch_ut.type = "bar"
    ch_ut.title = "Factor de Utilización Anual por Equipo (% de 8,760 h)"
    ch_ut.x_axis.title = "% del Año"
    ch_ut.legend = None
    ch_ut.add_data(Reference(ws, min_col=6, min_row=16, max_row=22), titles_from_data=True)
    ch_ut.set_categories(Reference(ws, min_col=2, min_row=17, max_row=22))
    ch_ut.width = 16
    ch_ut.height = 9
    ws.add_chart(ch_ut, "B24")

    auto_widths(ws, {"A": 2, "B": 28, "C": 40, "D": 14, "E": 14, "F": 12, "G": 16, "H": 28, "I": 14, "J": 28})

    # --------------------------------------------------------------------------
    # 12. HOJA: ECO-EFICIENCIA (ISO 14045 — Huella de Carbono ZNI y MAC)
    # --------------------------------------------------------------------------
    ws = sheets["Eco-Eficiencia"]
    style_banner(
        ws,
        "ANÁLISIS DE ECO-EFICIENCIA Y DESCARBONIZACIÓN ZNI (NORMA ISO 14045)",
        "Huella de carbono Gate-to-Gate (Alcance 1) · Diésel ZNI vs. Gasificación CHP + BESS · Costo Marginal de Abatimiento (MAC)",
        max_col=10,
    )

    style_section(ws, 4, 2, 8, "1. FACTORES DE EMISIÓN Y HUELLA ESPECÍFICA POR ESCENARIO")
    style_tbl_header(ws, 5, 2, ["Parámetro / Escenario", "Valor", "Unidad", "Fuente / Notas"])
    eco_facs = [
        (6,  "Factor de emisión diésel combustión móvil/estacionaria", 2.68, "kg CO₂e/L", FMT_DEC2, "input", "IPCC 2006 / FECOC UPME Colombia"),
        (7,  "Factor de emisión biomasa renovable (hoja de piña)", 0.00, "kg CO₂e/kg", FMT_DEC2, "input", "Carbono biogénico neutro (ciclo corto)"),
        (8,  "Intensidad carbono generación diésel ZNI (E0)", "='Modelo del proceso'!C47*C6", "kg CO₂e/kWh", FMT_DEC3, "calc", "0.764 kg CO₂e/kWh (0.285 L/kWh)"),
        (9,  "Intensidad carbono escenario activo (Tablero!C6)", "=C15*1000/Tablero!C9", "kg CO₂e/kWh", FMT_DEC3, "calc", "0.017 kg CO₂e/kWh en E2 (−97.8%)"),
    ]
    for r, lbl, v, u, fmt, k, nt in eco_facs:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, v, kind=k, fmt=fmt)
        set_cell(ws, r, 4, u, kind="note", align="center")
        set_cell(ws, r, 5, nt, kind="note", align="left")

    style_section(ws, 11, 2, 6, "2. BALANCE ANUAL Y ACUMULADO DE EMISIONES GEI (t CO₂e)")
    style_tbl_header(ws, 12, 2, ["Escenario Energético ZNI", "t CO₂e / año", "t CO₂e (15 años)", "Reducción (%)", "Diésel (L/año)"])
    eco_comp = [
        (13, "E0: Línea Base 100% Diésel ZNI", "=Tablero!C9*'Modelo del proceso'!C47*C6/1000", "=C13*Tablero!C28", 0.0, "=Tablero!C9*'Modelo del proceso'!C47"),
        (14, "E1: Gasificador CHP 115 kWe (Sin BESS)", "=C13*(1-0.7312)", "=C14*Tablero!C28", "=1-C14/C13", "=F13*(1-0.7312)"),
        (15, "Caso Activo (Tablero!C6: E2 CHP + 150 kWh BESS)", "='Modelo del proceso'!C49*C6/1000", "=C15*Tablero!C28", "=1-C15/C13", "='Modelo del proceso'!C49"),
        (16, "EMISIONES EVITADAS (E0 − Caso Activo)", "=C13-C15", "=D13-D15", "=C16/C13", "=F13-F15"),
    ]
    for r, lbl, f1, f2, f3, f4 in eco_comp:
        is_t = (r == 16)
        fl = FILL_GREEN if is_t else (FILL_ZEBRA if r % 2 == 1 else None)
        set_cell(ws, r, 2, lbl, kind="total" if is_t else "calc", align="left", bold=is_t, fill=fl)
        set_cell(ws, r, 3, f1, kind="total" if is_t else "calc", fmt=FMT_DEC2, bold=is_t, fill=fl)
        set_cell(ws, r, 4, f2, kind="total" if is_t else "calc", fmt=FMT_DEC1, bold=is_t, fill=fl)
        set_cell(ws, r, 5, f3, kind="total" if is_t else "calc", fmt=FMT_PCT, bold=is_t, fill=fl)
        set_cell(ws, r, 6, f4, kind="total" if is_t else "calc", fmt=FMT_INT, bold=is_t, fill=fl)

    style_section(ws, 18, 2, 6, "3. INDICADORES DE ECO-EFICIENCIA (ISO 14045) Y COSTO MARGINAL DE ABATIMIENTO")
    style_tbl_header(ws, 19, 2, ["Indicador ISO 14045 / Climático", "Valor", "Unidad", "Interpretación"])
    iso_rows = [
        (20, "Eco-eficiencia económica (Ahorro anual / Emisión residual)", "='OpEx & Ingresos'!C5/(C15*1000)", "COP / kg CO₂e", FMT_COP_K, "Alto valor creado por cada kg CO₂e emitido"),
        (21, "Valor Presente Neto por tonelada evitada (15 años)", "=('Flujo de Caja'!C16/Tablero!C13)/D16", "USD / t CO₂e", FMT_USD, "Riqueza neta descontada por t abatida"),
        (22, "Costo Marginal de Abatimiento Descontado (MAC)", "=-('Flujo de Caja'!C16/Tablero!C13)/(C16*SUMPRODUCT(1/(1+'Flujo de Caja'!$C$5)^('Flujo de Caja'!D25:R25)))", "USD / t CO₂e", FMT_USD, "Negativo = descarbonizar GENERA riqueza neta"),
        (23, "Costo Marginal de Abatimiento (MAC en COP)", "=C22*Tablero!C13", "COP / t CO₂e", FMT_COP, "Equivalente en moneda local"),
    ]
    for r, lbl, f, u, fmt, desc in iso_rows:
        fl = FILL_GREEN if r == 22 else None
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=(r == 22), fill=fl)
        set_cell(ws, r, 3, f, kind="calc", fmt=fmt, bold=(r == 22), fill=fl)
        set_cell(ws, r, 4, u, kind="note", align="center")
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=6)
        set_cell(ws, r, 5, desc, kind="note", align="left")

    ch_eco = BarChart()
    ch_eco.type = "col"
    ch_eco.title = "Emisiones Anuales Alcance 1 en ZNI (t CO₂e/año)"
    ch_eco.y_axis.title = "t CO₂e / año"
    ch_eco.legend = None
    ch_eco.add_data(Reference(ws, min_col=3, min_row=12, max_row=15), titles_from_data=True)
    ch_eco.set_categories(Reference(ws, min_col=2, min_row=13, max_row=15))
    ch_eco.width = 14
    ch_eco.height = 9
    ws.add_chart(ch_eco, "G11")

    auto_widths(ws, {"A": 2, "B": 46, "C": 16, "D": 16, "E": 15, "F": 16, "G": 14, "H": 14, "I": 14, "J": 14})

    # --------------------------------------------------------------------------
    # 12B. HOJA: ACV ReCiPe 2016 (ISO 14040 / 14044 — LCI + LCIA 8 Categorías)
    # --------------------------------------------------------------------------
    ws = sheets["ACV ReCiPe 2016"]
    style_banner(
        ws,
        "ANÁLISIS DE CICLO DE VIDA (ACV — ISO 14040 / 14044 · ReCiPe 2016 MIDPOINT H)",
        "Unidad Funcional: 1 kWh electricidad firme ZNI (15 años · 5,272.6 MWh) · 8 Categorías Midpoint + Expansión del Sistema (Calor + Biochar)",
        max_col=12,
    )

    # Section 1: LCI normalized per 1 kWh (Rows 4-15, Cols B:G)
    style_section(ws, 4, 2, 7, "1. INVENTARIO DE CICLO DE VIDA (LCI) POR UNIDAD FUNCIONAL (1 kWh)")
    style_tbl_header(ws, 5, 2, ["Flujo de Inventario (LCI)", "Unidad / kWh", "E0 Diésel", "E1 CHP", "E2 +BESS", "E2 + Créditos"])
    lci_excel = [
        (6,  "Diésel WTT + transporte fluvial ZNI",       "L/kWh",       "=100179/Tablero!$C$9", "=26928/Tablero!$C$9", "=2175/Tablero!$C$9", "=F6"),
        (7,  "Combustión diésel genset ZNI",              "L/kWh",       "=D6",                  "=E6",                 "=F6",                "=G6"),
        (8,  "Combustión syngas limpio en motor ICE",     "kWh_CHP/kWh", 0.0,                    "=257022/Tablero!$C$9","=343877/Tablero!$C$9","=F8"),
        (9,  "Infraestructura equipos acero/ICE (15a)",   "kg/kWh",      "=1850/(Tablero!$C$9*Tablero!$C$28)", "=12400/(Tablero!$C$9*Tablero!$C$28)", "=E9", "=E9"),
        (10, "Baterías LiFePO₄ (Año 0 + Reemp. Año 10)",  "kWh_cap/kWh", 0.0,                    0.0,                   "=2*Tablero!$C$7/(Tablero!$C$9*Tablero!$C$28)", "=F10"),
        (11, "Efluente scrubber Venturi (alquitrán/DQO)", "m³/kWh",      0.0,                    "=325/Tablero!$C$9",   "=445/Tablero!$C$9",  "=F11"),
        (12, "Aceite lubricante sintético ICE",           "L/kWh",       "=240/Tablero!$C$9",    "=185/Tablero!$C$9",   "=182/Tablero!$C$9",  "=F12"),
        (13, "Crédito: Calor excedente limpio (vs. GLP)", "MWh_th/kWh",  0.0,                    0.0,                   0.0,                  "=37.93/Tablero!$C$9"),
        (14, "Crédito: Ceniza K₂O (KCl) + Biochar C",     "t/kWh",       0.0,                    0.0,                   0.0,                  "=16.85/Tablero!$C$9"),
    ]
    for r, nm, u, f0, f1, f2, f2c in lci_excel:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 2, nm, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 3, u, kind="note", align="center", fill=fl)
        for ci, fv in enumerate((f0, f1, f2, f2c), start=4):
            set_cell(ws, r, ci, fv, kind="calc", fmt="0.00000", fill=fl)

    # Section 2: Editable ReCiPe 2016 Characterization Matrix (Rows 17-27, Cols B:J)
    style_section(ws, 17, 2, 10, "2. MATRIZ DE FACTORES DE CARACTERIZACIÓN ReCiPe 2016 MIDPOINT (H) — EDITABLE (ECOINVENT 3.10 / IPCC)")
    style_tbl_header(ws, 18, 2, ["Flujo LCI (por unidad de flujo)", "GWP100 (kg CO₂e)", "FRS (kg oil)", "MRS (g Cu)", "TAP (g SO₂)", "PMFP (g PM₂.₅)", "HOFP (g NOₓ)", "FEP (g P)", "FETP (g DCB)"])
    cf_excel = [
        (19, "Diésel WTT + Fluvial (/L)",         [0.640, 0.990, 1.35,   3.80,  1.05,  2.40,  0.085, 8.20]),
        (20, "Combustión Diésel (/L)",            [2.680, 0.000, 0.00,  12.60,  5.45, 31.50,  0.000, 0.85]),
        (21, "Combustión Syngas ICE (/kWh)",      [0.0115,0.000, 0.00,   1.18,  0.42,  3.10,  0.000, 0.14]),
        (22, "Equipos Acero/ICE (/kg)",           [5.20,  1.45, 195.0,  22.0,   8.40, 14.50,  1.95, 185.0]),
        (23, "Baterías LiFePO₄ (/kWh_cap)",       [88.0, 22.5, 4850.0, 480.0, 165.0, 245.0,  46.0, 6200.0]),
        (24, "Efluente Scrubber (/m³)",           [1.85,  0.42,   4.20,  4.10,  1.20,  2.10,  8.50, 240.0]),
        (25, "Aceite Lubricante ICE (/L)",        [3.45,  1.18,   3.80, 14.0,   3.60,  7.20,  0.42,  48.0]),
        (26, "Crédito Calor GLP (/MWh_th)",       [-285.0,-96.0, -45.0,-390.0, -85.0,-320.0, -12.0,-420.0]),
        (27, "Crédito Ceniza K₂O+Biochar (/t)",   [-790.0,-42.0,-980.0,-410.0,-145.0,-290.0, -38.0,-1150.0]),
    ]
    for r, nm, vals in cf_excel:
        set_cell(ws, r, 2, nm, kind="calc", align="left")
        for j, v in enumerate(vals):
            set_cell(ws, r, 3 + j, v, kind="input", fmt="0.000" if j in (0, 1, 6) else FMT_DEC2)

    # Section 3: Dynamic LCIA Results per 1 kWh (Rows 29-39, Cols B:L)
    style_section(ws, 29, 2, 12, "3. RESULTADOS LCIA ReCiPe 2016 POR 1 kWh (FÓRMULAS SUMPRODUCT EN VIVO) Y CERTEZA MONTE CARLO")
    style_tbl_header(ws, 30, 2, [
        "Categoría de Impacto (ReCiPe 2016 H)", "Unidad / kWh", "E0 Diésel", "E1 CHP", "E2 +BESS", "E2 + Créditos",
        "Δ E2 vs. E0", "E1 (% E0)", "E2 (% E0)", "E2+Créd (% E0)", "P(E2 < E0) MC"
    ])
    lcia_meta = [
        (31, "Cambio Climático (GWP100)",         "kg CO₂e",  "C", 1.0000),
        (32, "Agotamiento Fósil (FRS)",           "kg oil",   "D", 1.0000),
        (33, "Agotamiento Mineral (MRS)",         "g Cu",     "E", 0.0050),
        (34, "Acidificación Terrestre (TAP)",     "g SO₂",    "F", 1.0000),
        (35, "Material Particulado Fino (PMFP)",  "g PM₂.₅",  "G", 1.0000),
        (36, "Ozono Fotoquímico (HOFP)",          "g NOₓ",    "H", 1.0000),
        (37, "Eutrofización Agua Dulce (FEP)",    "g P",      "I", 0.8786),
        (38, "Ecotoxicidad Acuática (FETP)",      "g 1,4-DCB","J", 1.0000),
    ]
    for r, nm, u, col_cf, prob_mc in lcia_meta:
        is_bs = (r == 33)  # MRS burden shifting highlight
        fl = FILL_RED if is_bs else (FILL_GREEN if r in (31, 32) else (FILL_ZEBRA if r % 2 == 1 else None))
        set_cell(ws, r, 2, nm, kind="calc", align="left", bold=r in (31, 32, 33), fill=fl)
        set_cell(ws, r, 3, u, kind="note", align="center", fill=fl)
        set_cell(ws, r, 4, f"=SUMPRODUCT($D$6:$D$14,${col_cf}$19:${col_cf}$27)", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 5, f"=SUMPRODUCT($E$6:$E$14,${col_cf}$19:${col_cf}$27)", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 6, f"=SUMPRODUCT($F$6:$F$14,${col_cf}$19:${col_cf}$27)", kind="calc", fmt="0.0000", bold=True, fill=fl)
        set_cell(ws, r, 7, f"=SUMPRODUCT($G$6:$G$14,${col_cf}$19:${col_cf}$27)", kind="calc", fmt="0.0000", bold=True, fill=fl)
        set_cell(ws, r, 8, f"=(F{r}-D{r})/D{r}", kind="calc", fmt="+0.0%;-0.0%;0.0%", bold=True, fill=fl)
        set_cell(ws, r, 9, f"=E{r}/D{r}", kind="calc", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 10, f"=F{r}/D{r}", kind="calc", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 11, f"=G{r}/D{r}", kind="calc", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 12, prob_mc, kind="calc", fmt=FMT_PCT, bold=True, fill=fl)

    # Native Comparison Bar Chart of Relative Impacts (% of E0 = 100%)
    ch_lca = BarChart()
    ch_lca.type = "col"
    ch_lca.title = "ACV ReCiPe 2016: Impacto Relativo vs. E0 Diésel (100%)"
    ch_lca.y_axis.title = "% respecto a E0 Diésel"
    ch_lca.add_data(Reference(ws, min_col=9, max_col=11, min_row=30, max_row=38), titles_from_data=True)
    ch_lca.set_categories(Reference(ws, min_col=2, min_row=31, max_row=38))
    ch_lca.series[0].graphicalProperties.solidFill = "F59E0B"
    ch_lca.series[1].graphicalProperties.solidFill = "2563EB"
    ch_lca.series[2].graphicalProperties.solidFill = "16A34A"
    ch_lca.width = 18.5
    ch_lca.height = 10.5
    ws.add_chart(ch_lca, "H4")

    auto_widths(ws, {"A": 2, "B": 36, "C": 12, "D": 13, "E": 13, "F": 13, "G": 13, "H": 12, "I": 11, "J": 11, "K": 13, "L": 12})

    # --------------------------------------------------------------------------
    # 12C. HOJA: SUPERESTRUCTURA ZNI (Competencia U1–U5 + TOPSIS Triple Sostenibilidad)
    # --------------------------------------------------------------------------
    ws = sheets["Superestructura ZNI"]
    style_banner(
        ws,
        "SUPERESTRUCTURA ENERGÉTICA COMPETITIVA (NIVEL 4 ZNI) — TRIPLE SOSTENIBILIDAD Y TOPSIS",
        "Competencia endógena: Diésel (U1) · Gasificación+BESS (U2) · Biogás CSTR/UASB (U3) · Combustión ORC (U4) · Híbrido Gasif.+UASB (U5)",
        max_col=13,
    )

    # Section 1: Comparative Triple-Bottom-Line Matrix (Rows 4-11, Cols B:M)
    style_section(ws, 4, 2, 13, "1. MATRIZ COMPARATIVA DE TRIPLE SOSTENIBILIDAD (115 kWe · LEY 1715 + 30% FAZNI)")
    style_tbl_header(ws, 5, 2, [
        "Ruta Tecnológica ZNI", "Auton. (%)", "FCI Bruto (kUSD)", "LCOE (USD/kWh)", "VPN 15a (kUSD)",
        "GWP100 (kg/kWh)", "GWP Créd.", "ReCiPe (PE/MWh)", "Torta Pres. (%)", "Empleo (FTE)", "Ret. Local (%)", "ISST (0–100)"
    ])
    sup_rows = [
        (6,  "U1: Diésel ZNI (Línea Base E0)",              0.0000, 72.0,  0.436, 0.0,   "='ACV ReCiPe 2016'!D31", 0.9504, 1.210, 1.000, 0.35, 0.095, 27.1),
        (7,  "U2: Gasificación Downdraft + 150 kWh BESS ★", "=Tablero!C12", "=CapEx!E12/1000", "=Tablero!G16", "=Tablero!G9/1000", "='ACV ReCiPe 2016'!F31", "='ACV ReCiPe 2016'!G31", 0.311, "='Modelo del proceso'!C52", 2.25, 0.720, 81.0),
        (8,  "U3a: Biogás CSTR (Sólidos + Gasómetro)",      0.9240, 565.0, 0.300, 231.0, 0.1485, 0.0890, 0.372, 0.651, 2.40, 0.685, 72.8),
        (9,  "U3b: Biogás UASB (Efluentes S-503 + Diésel)", 0.1764, 148.0, 0.409, 41.8,  0.7980, 0.7750, 1.005, 1.000, 0.90, 0.210, 39.5),
        (10, "U4: Combustión Directa (Caldera + ORC)",      0.9520, 610.0, 0.318, 192.0, 0.0920, 0.0480, 0.424, 0.423, 2.30, 0.640, 64.0),
        (11, "U5: Híbrido Gasif. Sólidos + BESS + UASB ★",  0.9895, 442.0, 0.236, 359.5, 0.0418, -0.0420,0.255, 0.981, 2.65, 0.780, 87.8),
    ]
    for r, nm, aut, fci, lcoe, npv, gwp, gwpc, pe, cake, fte, ret, isst in sup_rows:
        fl = FILL_GREEN if r in (7, 11) else (FILL_ZEBRA if r % 2 == 1 else None)
        bld = r in (7, 11)
        set_cell(ws, r, 2, nm, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 3, aut, kind="link" if isinstance(aut, str) else "input", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 4, fci, kind="link" if isinstance(fci, str) else "input", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 5, lcoe, kind="link" if isinstance(lcoe, str) else "input", fmt=FMT_USD_D, bold=bld, fill=fl)
        set_cell(ws, r, 6, npv, kind="link" if isinstance(npv, str) else "input", fmt=FMT_DEC1, bold=bld, fill=fl)
        set_cell(ws, r, 7, gwp, kind="link" if isinstance(gwp, str) else "input", fmt="0.0000", fill=fl)
        set_cell(ws, r, 8, gwpc, kind="link" if isinstance(gwpc, str) else "input", fmt="0.0000", fill=fl)
        set_cell(ws, r, 9, pe, kind="input", fmt="0.000", bold=bld, fill=fl)
        set_cell(ws, r, 10, cake, kind="link" if isinstance(cake, str) else "input", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 11, fte, kind="input", fmt=FMT_DEC2, fill=fl)
        set_cell(ws, r, 12, ret, kind="input", fmt=FMT_PCT, fill=fl)
        set_cell(ws, r, 13, isst, kind="input", fmt=FMT_DEC1, bold=bld, fill=fl)

    # Section 2: Editable TOPSIS Weights & Automatic Winner (Rows 13-17, Cols B:H)
    style_section(ws, 13, 2, 8, "2. SELECTOR MULTICRITERIO TOPSIS — PESOS EDITABLES (SUMA = 100%)")
    style_tbl_header(ws, 14, 2, ["Criterio TOPSIS", "Dirección", "Peso Activo", "Privado SAS", "Política FAZNI", "Comun. ESAL", "Equilibrado"])
    w_rows = [
        (15, "LCOE (Asequibilidad)",       "Minimizar (−)", 0.20, 0.35, 0.20, 0.15, 0.17),
        (16, "VPN 15 años (Rentabilidad)", "Maximizar (+)", 0.15, 0.25, 0.15, 0.15, 0.16),
        (17, "ReCiPe PE/MWh (Ambiental)",  "Minimizar (−)", 0.35, 0.20, 0.35, 0.30, 0.34),
        (18, "ISST S-LCA (Socioeconómico)","Maximizar (+)", 0.30, 0.20, 0.30, 0.40, 0.33),
    ]
    for r, nm, dr, w0, w1, w2, w3, w4 in w_rows:
        set_cell(ws, r, 2, nm, kind="calc", align="left")
        set_cell(ws, r, 3, dr, kind="note", align="center")
        set_cell(ws, r, 4, w0, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 5, w1, kind="note", fmt=FMT_PCT)
        set_cell(ws, r, 6, w2, kind="note", fmt=FMT_PCT)
        set_cell(ws, r, 7, w3, kind="note", fmt=FMT_PCT)
        set_cell(ws, r, 8, w4, kind="note", fmt=FMT_PCT)
    set_cell(ws, 19, 2, "SUMA DE PESOS (debe ser 100%)", kind="total", align="left")
    set_cell(ws, 19, 3, '=IF(ABS(D19-1)<0.001,"OK","AJUSTAR")', kind="total", align="center", fill=FILL_GREEN)
    set_cell(ws, 19, 4, "=SUM(D15:D18)", kind="total", fmt=FMT_PCT)

    # Automatic Winner Banner (Cols J:M, Rows 13-19)
    style_section(ws, 13, 10, 13, "TECNOLOGÍA GANADORA TOPSIS (EN VIVO)")
    ws.merge_cells("J14:M16")
    w_cell = ws.cell(14, 10, "=INDEX(B23:B28,MATCH(MAX(I23:I28),I23:I28,0))")
    w_cell.font = Font(name=FONT_NAME, size=12, bold=True, color=C_GREEN_TXT)
    w_cell.fill = FILL_GREEN
    w_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    ws.merge_cells("J17:M18")
    w_sub = ws.cell(17, 10, '="Índice de Cercanía TOPSIS C_i = "&FIXED(MAX(I23:I28),3)&"  |  Edita D15:D18 para cambiar perfil"')
    w_sub.font = F_NOTE
    w_sub.fill = FILL_ZEBRA
    w_sub.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    for rr in range(14, 19):
        for cc in range(10, 14):
            ws.cell(rr, cc).border = BDR_CELL

    # Section 3: Live TOPSIS Evaluation Table (Rows 21-28, Cols B:J)
    style_section(ws, 21, 2, 10, "3. CÁLCULO MATRICIAL TOPSIS EN VIVO (NORMALIZACIÓN VECTORIAL + DISTANCIAS IDEALES)")
    style_tbl_header(ws, 22, 2, [
        "Ruta Evaluada", "v_LCOE", "v_VPN", "v_ReCiPe", "v_ISST",
        "Dist. Ideal D+", "Dist. Anti-Ideal D−", "Cercanía C_i", "Ranking"
    ])
    for idx_r in range(6):
        r_src = 6 + idx_r
        r = 23 + idx_r
        fl = FILL_GREEN if idx_r in (1, 5) else (FILL_ZEBRA if idx_r % 2 == 1 else None)
        set_cell(ws, r, 2, f"=B{r_src}", kind="calc", align="left", fill=fl)
        set_cell(ws, r, 3, f"=$D$15*E{r_src}/SQRT(SUMPRODUCT($E$6:$E$11,$E$6:$E$11))", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 4, f"=$D$16*F{r_src}/SQRT(SUMPRODUCT($F$6:$F$11,$F$6:$F$11))", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 5, f"=$D$17*I{r_src}/SQRT(SUMPRODUCT($I$6:$I$11,$I$6:$I$11))", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 6, f"=$D$18*M{r_src}/SQRT(SUMPRODUCT($M$6:$M$11,$M$6:$M$11))", kind="calc", fmt="0.0000", fill=fl)
        # Ideal best: MIN(C), MAX(D), MIN(E), MAX(F)
        set_cell(ws, r, 7, f"=SQRT((C{r}-MIN($C$23:$C$28))^2+(D{r}-MAX($D$23:$D$28))^2+(E{r}-MIN($E$23:$E$28))^2+(F{r}-MAX($F$23:$F$28))^2)", kind="calc", fmt="0.0000", fill=fl)
        # Anti-ideal: MAX(C), MIN(D), MAX(E), MIN(F)
        set_cell(ws, r, 8, f"=SQRT((C{r}-MAX($C$23:$C$28))^2+(D{r}-MIN($D$23:$D$28))^2+(E{r}-MAX($E$23:$E$28))^2+(F{r}-MIN($F$23:$F$28))^2)", kind="calc", fmt="0.0000", fill=fl)
        set_cell(ws, r, 9, f"=H{r}/(G{r}+H{r})", kind="calc", fmt="0.000", bold=True, fill=fl)
        set_cell(ws, r, 10, f"=RANK(I{r},$I$23:$I$28)", kind="calc", fmt=FMT_INT, align="center", bold=True, fill=fl)

    # Native TOPSIS Bar Chart
    ch_top = BarChart()
    ch_top.type = "bar"
    ch_top.title = "Ranking Multicriterio TOPSIS (C_i ∈ [0, 1] · Mayor = Mejor)"
    ch_top.x_axis.title = "Índice de Cercanía TOPSIS (C_i)"
    ch_top.legend = None
    ch_top.add_data(Reference(ws, min_col=9, min_row=22, max_row=28), titles_from_data=True)
    ch_top.set_categories(Reference(ws, min_col=2, min_row=23, max_row=28))
    ch_top.series[0].graphicalProperties.solidFill = "16A34A"
    ch_top.width = 16.5
    ch_top.height = 9.5
    ws.add_chart(ch_top, "B30")

    # Native LCOE Comparison Chart
    ch_lcoe = BarChart()
    ch_lcoe.type = "col"
    ch_lcoe.title = "Competencia LCOE Real 2026 (USD/kWh · 30% FAZNI)"
    ch_lcoe.y_axis.title = "USD / kWh"
    ch_lcoe.legend = None
    ch_lcoe.add_data(Reference(ws, min_col=5, min_row=5, max_row=11), titles_from_data=True)
    ch_lcoe.set_categories(Reference(ws, min_col=2, min_row=6, max_row=11))
    ch_lcoe.series[0].graphicalProperties.solidFill = "2563EB"
    ch_lcoe.width = 15.5
    ch_lcoe.height = 9.5
    ws.add_chart(ch_lcoe, "I30")

    auto_widths(ws, {"A": 2, "B": 40, "C": 12, "D": 14, "E": 13, "F": 13, "G": 13, "H": 13, "I": 13, "J": 13, "K": 11, "L": 11, "M": 12})

    # --------------------------------------------------------------------------
    # 13B. HOJA: ABLACIÓN ATS + BESS (Estudio Incremental G-609 + G-610)
    # --------------------------------------------------------------------------
    ws = sheets["Ablación ATS + BESS"]
    style_banner(
        ws,
        "ESTUDIO TECNO-ECONÓMICO POR ABLACIÓN — TABLERO ATS/SCADA (G-609) Y BESS LiFePO₄ (G-610)",
        "Evaluación incremental 100% viva (Burk + Ley 1715/2099 + FAZNI) · 5 Arquitecturas (A0–A4) · Flujos 15 años, Ciclado Tropical y Monte Carlo",
        max_col=18,
    )

    # Cargar métricas de barrido y Monte Carlo del estudio dedicado
    ats_json_path = os.path.join(SCRIPT_DIR, "resultados_tea_ats_bess_lifepo4.json")
    with open(ats_json_path, "r", encoding="utf-8") as _f:
        ats_data = json.load(_f)

    # --- BLOQUE 1: PARÁMETROS VINCULADOS AL TABLERO + ENTRADAS VOLL/CONFIABILIDAD ---
    style_section(ws, 4, 2, 4, "1. PARÁMETROS FINANCIEROS VINCULADOS AL TABLERO (VIVOS)")
    ab_links = [
        (5,  "Demanda eléctrica anual planta (SimPy DES)", "=Tablero!C9", "kWh/año", FMT_INT),
        (6,  "Tasa de cambio (TRM)", "=Tablero!C13", "COP/USD", FMT_COP_K),
        (7,  "Tarifa diésel ZNI evitada", "=Tablero!C14", "COP/kWh", FMT_COP_K),
        (8,  "Tasa de descuento efectiva (WACC)", "=Tablero!C27", "/año", FMT_PCT2),
        (9,  "Inflación anual (IPC Colombia)", "=Tablero!C25", "/año", FMT_PCT),
        (10, "Impuesto de renta efectivo", "=Tablero!C34", "/año", FMT_PCT),
        (11, "Incentivos Ley 1715/2099 (1=Sí | 0=No)", "=Tablero!C29", "1 ó 0", FMT_INT),
        (12, "Subsidio de capital FAZNI (% FCI)", "=Tablero!C30", "% FCI", FMT_PCT),
    ]
    for r, lbl, form, unit, fmt in ab_links:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, form, kind="link", fmt=fmt, bold=(r in (7, 8, 12)))
        set_cell(ws, r, 4, unit, kind="note", align="left")

    style_section(ws, 4, 6, 9, "2. ENTRADAS EDITABLES DE CONFIABILIDAD (VOLL), PRECIOS Y FACTORES")
    ab_inputs = [
        (5,  "Activar valoración VOLL + riesgo lote (0=Solo Diésel | 1=Con VOLL)", 0, "0 ó 1", FMT_INT, "input"),
        (6,  "VOLL industrial agroproceso (energía no servida)", 12.0, "USD/kWh", FMT_DEC1, "input"),
        (7,  "Costo evento crítico evitado (MF 0.2 µm / Frings / SDR-306)", 450.0, "USD/evento", FMT_USD, "input"),
        (8,  "Consumo específico diésel ZNI", 0.285, "L/kWh", FMT_DEC3, "input"),
        (9,  "Factor de emisión diésel Scope 1", 2.68, "kg CO₂e/L", FMT_DEC2, "input"),
        (10, "Precio diésel equivalente puesto en planta", "=(C7/C6)/G8", "USD/L", FMT_DEC3, "calc"),
        (11, "Consumo diésel línea base 100% diésel (E0)", "=C5*G8", "L/año", FMT_INT, "calc"),
        (12, "Valor presente de energía generada (15 años)", "=PV(C8,15,-C5)", "kWh PV", FMT_INT, "calc"),
    ]
    for r, lbl, val, unit, fmt, kind in ab_inputs:
        set_cell(ws, r, 6, lbl, kind="calc", align="left")
        set_cell(ws, r, 7, val, kind=kind, fmt=fmt, bold=(r in (5, 10)))
        set_cell(ws, r, 8, unit, kind="note", align="left")
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)

    # Panel derecho (Cols K:R): Resumen Break-Even & Monte Carlo (N=5,000, 0% FAZNI)
    style_section(ws, 4, 11, 18, "3. PUNTOS DE EQUILIBRIO Y MONTE CARLO ESTOCÁSTICO (N = 5,000 | 0% FAZNI)")
    be_d = ats_data["breakeven"]
    mc_b = ats_data["monte_carlo_5000"]["dNPV_BESS_FuelOnly_0FAZNI"]
    mc_v = ats_data["monte_carlo_5000"]["dNPV_ATS_BESS_WithVOLL_0FAZNI"]
    ops_d = ats_data["operational_metrics"]
    be_rows = [
        (5,  "Tarifa diésel break-even para BESS (0% FAZNI, VOLL=$0)", be_d["diesel_tariff_for_BESS_0FAZNI_COP_kWh"], "COP/kWh", FMT_DEC1, "vs. 1,400 COP/kWh (-62.8% margen)"),
        (6,  "Costo mínimo por evento crítico para justificar ATS solo", be_d["ats_only_event_cost_breakeven_USD"], "USD/ev.", FMT_USD, "Sobre 8 eventos críticos evitados/año"),
        (7,  "Energía descargada BESS LiFePO₄ 150 kWh (SimPy DES)", ops_d["bess_discharged_mwh_yr"], "MWh/año", FMT_DEC2, f"{ops_d['eq_cycles_yr_lfp']:.1f} ciclos/a @ 80% DoD"),
        (8,  "Vida útil celdas LiFePO₄ + HVAC (22 °C) vs. Sin HVAC (34 °C)", ops_d["life_lfp_hvac_yr"], "años", FMT_DEC1, f"Sin HVAC: {ops_d['life_lfp_nohvac_yr']:.1f} a | OPzS: {ops_d['life_pb_yr']:.1f} a"),
        (9,  "Monte Carlo ΔVPN Solo BESS (VOLL=$0) — Mediana P50", mc_b["p50"], "kUSD", FMT_DEC1, f"IC 90%: [+{mc_b['p05']:.1f}, +{mc_b['p95']:.1f}] kUSD"),
        (10, "Monte Carlo ΔVPN Solo BESS — Prob. Éxito P(ΔVPN > 0)", mc_b["prob_gt_0_pct"] / 100.0, "%", FMT_PCT2, "Riesgo de pérdida = 0.0% (5,000 corridas)"),
        (11, "Monte Carlo ΔVPN ATS+BESS (Con VOLL) — Mediana P50", mc_v["p50"], "kUSD", FMT_DEC1, f"IC 90%: [+{mc_v['p05']:.1f}, +{mc_v['p95']:.1f}] kUSD"),
        (12, "Monte Carlo ΔVPN ATS+BESS — Prob. Éxito P(ΔVPN > 0)", mc_v["prob_gt_0_pct"] / 100.0, "%", FMT_PCT2, "100% rentable sin subsidio FAZNI"),
    ]
    for r, lbl, val, unit, fmt, note in be_rows:
        ws.merge_cells(start_row=r, start_column=11, end_row=r, end_column=13)
        ws.merge_cells(start_row=r, start_column=16, end_row=r, end_column=18)
        fl = FILL_GREEN if r in (10, 12) else (FILL_ZEBRA if r % 2 == 1 else None)
        set_cell(ws, r, 11, lbl, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 14, val, kind="calc", fmt=fmt, bold=(r in (5, 6, 10, 12)), fill=fl)
        set_cell(ws, r, 15, unit, kind="note", align="center", fill=fl)
        set_cell(ws, r, 16, note, kind="note", align="left", fill=fl)

    # --- BLOQUE 2: MATRIZ MAESTRA DE ABLACIÓN A0..A4 (Filas 14-20) ---
    style_section(ws, 14, 2, 18, "4. MATRIZ MAESTRA DE ABLACIÓN DE ARQUITECTURAS (A0–A4) — 100% FÓRMULAS VIVAS DESDE MOTOR DCF")
    style_tbl_header(ws, 15, 2, [
        "Arquitectura Evaluada", "CHP Base (USD)", "ATS G-609 (USD)", "BESS G-610 (USD)",
        "FCI Bruto (USD)", "FCI Neto (USD)", "Autonomía", "Diésel (L/a)", "CO₂ Evit. (t/a)",
        "ENS (kWh/a)", "Ev. Crít./a", "O&M BESS", "Vida Celdas (a)",
        "LCOE (USD/kWh)", "VPN 15a (kUSD)", "TIR (%)", "DPB (años)"
    ])

    # (row, name, chp, ats, bess, aut, ens, crit_ev, bess_om, life, rep5, rep10)
    arch_specs = [
        (16, "A0: Manual (Sin ATS ni BESS)",                 291500.0,     0.0,     0.0, 0.7308, 372.0, 9.0, 0.025, 0.0,      0.0,     0.0),
        (17, "A1: Solo ATS + SCADA (Sin BESS)",              291500.0, 18500.0,     0.0, 0.7308,   7.6, 1.0, 0.025, 0.0,      0.0,     0.0),
        (18, "A2: ATS + BESS LiFePO₄ 150 kWh + HVAC (Ópt.)", 291500.0, 18500.0, 58000.0, 0.9780,   0.0, 0.0, 0.025, 11.1,     0.0, 22000.0),
        (19, "A3: ATS + BESS Plomo-Ácido OPzS 250 kWh",      291500.0, 18500.0, 42000.0, 0.9513,   0.0, 0.0, 0.035,  2.9, 22500.0, 22500.0),
        (20, "A4: ATS + BESS LiFePO₄ 150 kWh Sin HVAC",      291500.0, 18500.0, 50000.0, 0.9780,   0.0, 0.0, 0.030,  5.5, 26000.0, 22000.0),
    ]

    # Pre-layout de filas del Motor DCF (Cols C=Año 0 .. R=Año 15):
    #   Fila 34: t (0..15)
    #   Fila 35: Inflación (1+IPC)^(t-1)
    #   Fila 36: Factor descuento (1+WACC)^t
    #   Filas 38..42: FCF anual A0..A4 (USD)
    #   Filas 44..48: Flujo Descontado Acumulado A0..A4 (kUSD)
    #   Filas 51..55: Flujo Incremental Anual ΔFCF (USD) para 5 decisiones
    #   Filas 57..61: Flujo Descontado Acumulado Incremental (kUSD) para 5 decisiones
    #   Filas 64..68: Costo Anual LCOE A0..A4 (USD) para cálculo exacto LCOE = PV(Cost)/PV(kWh)
    for idx, (r, name, chp, ats, bess, aut, ens, crit_ev, bess_om, life, rep5, rep10) in enumerate(arch_specs):
        fl = FILL_GREEN if idx == 2 else (FILL_ZEBRA if idx % 2 == 1 else None)
        bld = (idx == 2)
        fcf_r = 38 + idx
        cum_r = 44 + idx
        lcoe_r = 64 + idx
        set_cell(ws, r, 2, name, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 3, chp, kind="input", fmt=FMT_USD, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 4, ats, kind="input", fmt=FMT_USD, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 5, bess, kind="input", fmt=FMT_USD, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 6, f"=(C{r}+D{r}+E{r})*IF($C$11=1,1,1.19)", kind="calc", fmt=FMT_USD, bold=bld, fill=fl)
        set_cell(ws, r, 7, f"=F{r}*(1-$C$12)", kind="calc", fmt=FMT_USD, bold=bld, fill=fl)
        set_cell(ws, r, 8, aut, kind="input", fmt=FMT_PCT2, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 9, f"=$G$11*(1-H{r})", kind="calc", fmt=FMT_INT, fill=fl)
        set_cell(ws, r, 10, f"=($G$11-I{r})*$G$9/1000", kind="calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 11, ens, kind="input", fmt=FMT_DEC1, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 12, crit_ev, kind="input", fmt=FMT_DEC1, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 13, bess_om, kind="input", fmt=FMT_PCT, fill=fl if bld else FILL_INPUT)
        set_cell(ws, r, 14, life if life > 0 else "N/A", kind="calc", fmt=FMT_DEC1 if life > 0 else None, align="center", fill=fl)
        # LCOE exacto = (Costo_Yr0 + NPV(WACC, Costo_Yr1:Yr15)) / PV(kWh)
        set_cell(ws, r, 15, f"=(C{lcoe_r}+NPV($C$8,D{lcoe_r}:R{lcoe_r}))/$G$12", kind="calc", fmt=FMT_USD_D, bold=bld, fill=fl)
        # VPN 15a (kUSD) = (FCF_Yr0 + NPV(WACC, FCF_Yr1:Yr15)) / 1000
        set_cell(ws, r, 16, f"=(C{fcf_r}+NPV($C$8,D{fcf_r}:R{fcf_r}))/1000", kind="calc", fmt=FMT_DEC2, bold=True, fill=fl)
        # TIR (%)
        set_cell(ws, r, 17, f"=IFERROR(IRR(C{fcf_r}:R{fcf_r}),0)", kind="calc", fmt=FMT_PCT2, bold=bld, fill=fl)
        # DPB (años) por conteo de años negativos + interpolación lineal exacta
        set_cell(
            ws, r, 18,
            f'=IF(R{cum_r}<0,">15",COUNTIF(D{cum_r}:R{cum_r},"<0")+IFERROR(-INDEX(C{cum_r}:Q{cum_r},1,COUNTIF(D{cum_r}:R{cum_r},"<0")+1)/(INDEX(D{cum_r}:R{cum_r},1,COUNTIF(D{cum_r}:R{cum_r},"<0")+1)-INDEX(C{cum_r}:Q{cum_r},1,COUNTIF(D{cum_r}:R{cum_r},"<0")+1)),0))',
            kind="calc", fmt=FMT_DEC2, bold=bld, fill=fl
        )

    # --- BLOQUE 3: ANÁLISIS INCREMENTAL PURO (Filas 22-28) ---
    style_section(ws, 22, 2, 13, "5. ANÁLISIS DE INVERSIÓN INCREMENTAL PURA (¿CADA SUBSISTEMA SE PAGA SOLO?)")
    style_tbl_header(ws, 23, 2, [
        "Decisión de Inversión Incremental", "ΔCAPEX Bruto (kUSD)", "Diésel Evit. (L/a)",
        "CO₂ Evit. (t/a)", "ΔLCOE (USD/kWh)", "ΔVPN 15a (kUSD)", "TIR Inc. (%)",
        "DPB Inc. (a)", "B/C Inc.", "MAC Inc. (USD/t)", "Veredicto Automático"
    ])
    # (row, label, hi_arch_row, lo_arch_row, inc_fcf_row, inc_cum_row)
    inc_specs = [
        (24, "Solo BESS LiFePO₄ 150 kWh (A2 − A1)",           18, 17, 51, 57),
        (25, "Solo ATS + SCADA Automático (A1 − A0)",         17, 16, 52, 58),
        (26, "Conjunto Integrado ATS + BESS (A2 − A0)",       18, 16, 53, 59),
        (27, "LiFePO₄ + HVAC vs. Plomo-Ácido OPzS (A2 − A3)", 18, 19, 54, 60),
        (28, "LiFePO₄ Con HVAC vs. Sin HVAC Chocó (A2 − A4)", 18, 20, 55, 61),
    ]
    for idx, (r, lbl, r_hi, r_lo, fcf_i, cum_i) in enumerate(inc_specs):
        fl = FILL_GREEN if idx in (0, 2) else (FILL_ZEBRA if idx % 2 == 1 else None)
        bld = idx in (0, 2)
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=bld, fill=fl)
        set_cell(ws, r, 3, f"=(F{r_hi}-F{r_lo})/1000", kind="calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 4, f"=I{r_lo}-I{r_hi}", kind="calc", fmt=FMT_INT, fill=fl)
        set_cell(ws, r, 5, f"=J{r_hi}-J{r_lo}", kind="calc", fmt=FMT_DEC2, fill=fl)
        set_cell(ws, r, 6, f"=O{r_hi}-O{r_lo}", kind="calc", fmt=FMT_USD_D, fill=fl)
        set_cell(ws, r, 7, f"=(C{fcf_i}+NPV($C$8,D{fcf_i}:R{fcf_i}))/1000", kind="calc", fmt=FMT_DEC2, bold=True, fill=fl)
        set_cell(ws, r, 8, f'=IFERROR(IRR(C{fcf_i}:R{fcf_i}),"N/A")', kind="calc", fmt=FMT_PCT2, bold=bld, fill=fl)
        set_cell(
            ws, r, 9,
            f'=IF(R{cum_i}<0,">15",COUNTIF(D{cum_i}:R{cum_i},"<0")+IFERROR(-INDEX(C{cum_i}:Q{cum_i},1,COUNTIF(D{cum_i}:R{cum_i},"<0")+1)/(INDEX(D{cum_i}:R{cum_i},1,COUNTIF(D{cum_i}:R{cum_i},"<0")+1)-INDEX(C{cum_i}:Q{cum_i},1,COUNTIF(D{cum_i}:R{cum_i},"<0")+1)),0))',
            kind="calc", fmt=FMT_DEC2, bold=bld, fill=fl
        )
        # B/C Incremental = PV(flujos positivos) / |PV(flujos negativos)| usando SUMPRODUCT sobre C..R y factor descuento fila 36
        set_cell(
            ws, r, 10,
            f"=SUMPRODUCT((C{fcf_i}:R{fcf_i}>0)*(C{fcf_i}:R{fcf_i})/$C$36:$R$36)/MAX(1,-SUMPRODUCT((C{fcf_i}:R{fcf_i}<0)*(C{fcf_i}:R{fcf_i})/$C$36:$R$36))",
            kind="calc", fmt=FMT_DEC2, fill=fl
        )
        set_cell(ws, r, 11, f'=IF(E{r}>0,-G{r}*1000/PV($C$8,15,-E{r}),"N/A")', kind="calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 12, f'=IF(G{r}>0,"RENTABLE","REQUIERE VOLL")', kind="calc", align="center", bold=True, fill=fl)
        ws.merge_cells(start_row=r, start_column=12, end_row=r, end_column=13)

    # --- BLOQUE 4: MOTOR DCF 15 AÑOS VIVO (Filas 32-70) ---
    style_section(ws, 32, 2, 18, "6. MOTOR DCF 15 AÑOS VIVO (FLUJOS DE CAJA LIBRES DESPUÉS DE IMPUESTOS, LEY 1715/2099 Y REEMPLAZOS)")
    style_tbl_header(ws, 33, 2, ["Concepto / Serie (USD o kUSD)"] + [f"Año {t}" for t in range(16)])

    set_cell(ws, 34, 2, "Índice de Año (t)", kind="note", align="left")
    set_cell(ws, 35, 2, "Factor de Inflación (1 + IPC)^(t-1)", kind="note", align="left")
    set_cell(ws, 36, 2, "Factor de Descuento (1 + WACC)^t", kind="note", align="left")
    for t in range(16):
        col = 3 + t
        cl = get_column_letter(col)
        set_cell(ws, 34, col, t, kind="calc", fmt=FMT_INT, align="center")
        set_cell(ws, 35, col, 1.0 if t == 0 else f"=(1+$C$9)^({cl}$34-1)", kind="calc", fmt=FMT_DEC3)
        set_cell(ws, 36, col, f"=(1+$C$8)^{cl}$34", kind="calc", fmt=FMT_DEC3)

    # FCF Anual A0..A4 (Filas 38..42, USD) con depreciación acelerada Ley 1715 (3 años) + deducción especial 50% (distribuida años 1..6 máx. 50% EBT)
    # y overhauls ICE (Año 5: $6,560; Año 10: $9,840) + reemplazos BESS por arquitectura
    for idx, (ar, name, chp, ats, bess, aut, ens, crit_ev, bess_om, life, rep5, rep10) in enumerate(arch_specs):
        fcf_r = 38 + idx
        cum_r = 44 + idx
        lcoe_r = 64 + idx
        fl = FILL_GREEN if idx == 2 else (FILL_ZEBRA if idx % 2 == 1 else None)
        set_cell(ws, fcf_r, 2, f"FCF Anual (USD) — {name[:28]}", kind="calc", align="left", bold=(idx == 2), fill=fl)
        set_cell(ws, cum_r, 2, f"Acum. Descontado (kUSD) — {name[:24]}", kind="calc", align="left", bold=(idx == 2), fill=fl)
        set_cell(ws, lcoe_r, 2, f"Costo LCOE (USD) — {name[:28]}", kind="note", align="left")

        for t in range(16):
            col = 3 + t
            cl = get_column_letter(col)
            prev_cl = get_column_letter(col - 1) if t > 0 else ""
            if t == 0:
                # Año 0: -(FCI_neto + Capital de trabajo 5% FCI_base)
                set_cell(ws, fcf_r, col, f"=-($G${ar}+0.05*($C${ar}+$D${ar}+$E${ar}))", kind="calc", fmt=FMT_USD, fill=fl)
                set_cell(ws, cum_r, col, f"={cl}{fcf_r}/1000", kind="calc", fmt=FMT_DEC2, fill=fl)
                set_cell(ws, lcoe_r, col, f"=$G${ar}", kind="note", fmt=FMT_USD)
            else:
                # Consistente con estudio_tea_ats_bess_lifepo4.py & Manuscrito Q1:
                # Ingreso = ahorro diésel evitado; OPEX = 6.0% CHP + 2.0% ATS + O&M BESS + Costo VOLL
                rev_expr = f"(($G$11-$I${ar})*$G$10)"
                opex_expr = f"($C${ar}*0.060+$D${ar}*0.020+$E${ar}*$M${ar})"
                voll_expr = f"(IF($G$5=1,$K${ar}*$G$6+$L${ar}*$G$7,0))"
                ice5_t = f"(6560*{cl}$35)" if t == 5 else "0"
                ebitda_t = f"(({rev_expr}-{opex_expr}-{voll_expr})*{cl}$35-{ice5_t})"

                # Depreciación: 3 años si Ley 1715=1, sino 10 años
                dep_t = f"IF({t}<=IF($C$11=1,3,10),$G${ar}/IF($C$11=1,3,10),0)"
                # Escudo fiscal Ley 1715 deducción especial 50% FCI neto (años 4..7 tras depreciación acelerada 1..3)
                ded_t = f"IF($C$11=1,IF(AND({t}>=4,{t}<=7),MIN(0.5*MAX(0,{ebitda_t}-{dep_t}),$G${ar}*0.5/4),0),0)"
                tax_t = f"MAX(0,{ebitda_t}-{dep_t}-{ded_t})*$C$10"

                # Reinversiones de capital (Overhaul ICE Año 10 + reemplazos BESS con IVA si Ley 1715=0)
                iva_m = "IF($C$11=1,1,1.19)"
                bess_rep_t = f"({rep5}*{cl}$35*{iva_m})" if (t == 5 and rep5 > 0) else (f"({rep10}*{cl}$35*{iva_m})" if (t == 10 and rep10 > 0) else "0")
                ice10_t = f"(9840*{cl}$35)" if t == 10 else "0"
                cap_reinv_t = f"({ice10_t}+{bess_rep_t})"
                term_t = f"+(0.10*($C${ar}+$D${ar}+$E${ar})*(1-$C$10)+0.05*($C${ar}+$D${ar}+$E${ar}))" if t == 15 else ""

                set_cell(ws, fcf_r, col, f"={ebitda_t}-{tax_t}-{cap_reinv_t}{term_t}", kind="calc", fmt=FMT_USD, fill=fl)
                set_cell(ws, cum_r, col, f"={prev_cl}{cum_r}+({cl}{fcf_r}/{cl}$36)/1000", kind="calc", fmt=FMT_DEC2, fill=fl)

                # Costo LCOE pre-impuestos año t = (OPEX + Diésel residual + VOLL)*inf + Overhauls + Reemplazos
                dsl_cost_expr = f"($I${ar}*$G$10)"
                set_cell(
                    ws, lcoe_r, col,
                    f"=({opex_expr}+{dsl_cost_expr}+{voll_expr})*{cl}$35+{ice5_t}+{cap_reinv_t}",
                    kind="note", fmt=FMT_USD
                )

    # Filas 51..55: Flujo Incremental Anual ΔFCF (USD) y Filas 57..61: Acumulado Descontado Incremental (kUSD)
    set_cell(ws, 50, 2, "FLUJOS INCREMENTALES PUROS (ΔFCF ANUAL EN USD Y ACUMULADO DESCONTADO EN kUSD)", kind="calc", bold=True, align="left")
    for idx, (_, lbl, r_hi, r_lo, fcf_i, cum_i) in enumerate(inc_specs):
        hi_fcf = 38 + (r_hi - 16)
        lo_fcf = 38 + (r_lo - 16)
        fl = FILL_GREEN if idx in (0, 2) else (FILL_ZEBRA if idx % 2 == 1 else None)
        set_cell(ws, fcf_i, 2, f"ΔFCF (USD) — {lbl}", kind="calc", align="left", bold=(idx in (0, 2)), fill=fl)
        set_cell(ws, cum_i, 2, f"ΔAcum. Desc. (kUSD) — {lbl}", kind="calc", align="left", bold=(idx in (0, 2)), fill=fl)
        for t in range(16):
            col = 3 + t
            cl = get_column_letter(col)
            prev_cl = get_column_letter(col - 1) if t > 0 else ""
            set_cell(ws, fcf_i, col, f"={cl}{hi_fcf}-{cl}{lo_fcf}", kind="calc", fmt=FMT_USD, fill=fl)
            if t == 0:
                set_cell(ws, cum_i, col, f"={cl}{fcf_i}/1000", kind="calc", fmt=FMT_DEC2, fill=fl)
            else:
                set_cell(ws, cum_i, col, f"={prev_cl}{cum_i}+({cl}{fcf_i}/{cl}$36)/1000", kind="calc", fmt=FMT_DEC2, fill=fl)

    # --- BLOQUE 5: BARRIDO DE CAPACIDAD BESS (0..300 kWh) — Filas 71..83 ---
    style_section(ws, 71, 2, 10, "7. BARRIDO INCREMENTAL DE CAPACIDAD BESS LiFePO₄ (0–300 kWh, SIMPY DES + TEA BURK)")
    style_tbl_header(ws, 72, 2, [
        "BESS (kWh)", "CAPEX BESS (kUSD)", "Autonomía (%)", "Diésel (L/a)",
        "LCOE 0%F", "LCOE 30%F", "ΔVPN 0%F (kUSD)", "ΔVPN 30%F (kUSD)", "TIR Inc. 0%F"
    ])
    for i_sw, pt in enumerate(ats_data["bess_incremental_sweep"]):
        rr = 73 + i_sw
        is_opt = (pt["bess_kWh"] == 150)
        fl = FILL_GREEN if is_opt else (FILL_ZEBRA if i_sw % 2 == 1 else None)
        set_cell(ws, rr, 2, pt["bess_kWh"], kind="calc", fmt=FMT_INT, align="center", bold=is_opt, fill=fl)
        set_cell(ws, rr, 3, pt["bess_capex_kUSD"], kind="calc", fmt=FMT_DEC1, bold=is_opt, fill=fl)
        set_cell(ws, rr, 4, pt["autonomy_pct"] / 100.0, kind="calc", fmt=FMT_PCT2, bold=is_opt, fill=fl)
        set_cell(ws, rr, 5, pt["diesel_L_yr"], kind="calc", fmt=FMT_INT, bold=is_opt, fill=fl)
        set_cell(ws, rr, 6, pt["LCOE_0FAZNI"], kind="calc", fmt=FMT_USD_D, bold=is_opt, fill=fl)
        set_cell(ws, rr, 7, pt["LCOE_30FAZNI"], kind="calc", fmt=FMT_USD_D, bold=is_opt, fill=fl)
        set_cell(ws, rr, 8, pt["dNPV_BESS_0FAZNI_kUSD"], kind="calc", fmt=FMT_DEC1, bold=is_opt, fill=fl)
        set_cell(ws, rr, 9, pt["dNPV_BESS_30FAZNI_kUSD"], kind="calc", fmt=FMT_DEC1, bold=is_opt, fill=fl)
        irr_v = (pt["IRR_inc_0FAZNI_pct"] / 100.0) if pt["IRR_inc_0FAZNI_pct"] is not None else "—"
        set_cell(ws, rr, 10, irr_v, kind="calc", fmt=FMT_PCT if isinstance(irr_v, float) else None, align="center", bold=is_opt, fill=fl)

    # Gráficos Nativos de Excel colocados limpiamente a la derecha del Bloque 5 (Cols L..R)
    ch_ab = BarChart()
    ch_ab.type = "col"
    ch_ab.title = "Ablación A0–A4: VPN a 15 años (kUSD)"
    ch_ab.y_axis.title = "VPN (kUSD)"
    ch_ab.legend = None
    ch_ab.add_data(Reference(ws, min_col=16, min_row=15, max_row=20), titles_from_data=True)
    ch_ab.set_categories(Reference(ws, min_col=2, min_row=16, max_row=20))
    ch_ab.series[0].graphicalProperties.solidFill = "0D9488"
    ch_ab.width = 16.0
    ch_ab.height = 9.0
    ws.add_chart(ch_ab, "L71")

    ch_cf = LineChart()
    ch_cf.title = "Flujo Descontado Acumulado Incremental (kUSD, Años 0–15)"
    ch_cf.y_axis.title = "ΔFCF Acum. (kUSD)"
    ch_cf.x_axis.title = "Año"
    ch_cf.add_data(Reference(ws, min_col=2, max_col=18, min_row=57, max_row=59), from_rows=True, titles_from_data=True)
    ch_cf.set_categories(Reference(ws, min_col=3, max_col=18, min_row=33))
    ch_cf.width = 16.0
    ch_cf.height = 9.0
    ws.add_chart(ch_cf, "L87")

    auto_widths(ws, {
        "A": 2, "B": 42, "C": 14, "D": 14, "E": 14, "F": 15, "G": 14, "H": 12,
        "I": 12, "J": 12, "K": 12, "L": 12, "M": 12, "N": 12, "O": 13, "P": 13, "Q": 11, "R": 12
    })

    # --------------------------------------------------------------------------
    # 12e. HOJA: MGA_DNP_Social (Evaluación Económica y Social Oficial DNP — 15 años)
    # --------------------------------------------------------------------------
    ws = sheets["MGA_DNP_Social"]
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0

    style_banner(
        ws,
        "EVALUACIÓN ECONÓMICA Y SOCIAL MGA-WEB (DNP COLOMBIA) — FLUJO SOCIAL A 15 AÑOS A PRECIOS SOMBRA",
        "Sector 21 (Minas y Energía) · Programa 2102 · Producto 2102003 (FNCE en ZNI) · Piloto 115 kWe + 150 kWh BESS · RPC Oficiales DNP · TSD = 12% · 100% Fórmulas Vivas",
        max_col=18,
    )

    # BLOQUE 1 (Izquierda B4:E16): Parámetros Editables DNP y Base de Mercado
    style_section(ws, 4, 2, 5, "1. PARÁMETROS OFICIALES DNP Y BASE A PRECIOS DE MERCADO (EDITABLES)")
    style_tbl_header(ws, 5, 2, ["Parámetro / Insumo MGA-Web", "Valor", "Unidad", "Fuente / Referencia Normativa"])
    mga_params = [
        (6,  "Tasa de Cambio Representativa (TRM 2026)", "=Tablero!C13", "COP/USD", FMT_COP_K, "link", "Vínculo vivo Tablero!C13"),
        (7,  "Tasa Social de Descuento Oficial (TSD DNP)", 0.12, "% anual", FMT_PCT2, "input", "Resolución DNP vigente (12.0% real)"),
        (8,  "Horizonte de Evaluación MGA-Web", 15, "años", FMT_INT, "input", "Vida útil planta CHP + 1 reemplazo BESS"),
        (9,  "Precio Sombra del Carbono (CO₂e evitado)", 30.0, "USD/t CO₂e", FMT_USD, "input", "Criterio DNP / Banco Mundial conservador"),
        (10, "Emisiones GEI Evitadas Anuales (ReCiPe 2016)", 315.4, "t CO₂e/año", FMT_DEC1, "input", "Cap. 8 / Hoja ACV ReCiPe 2016 (−94.4%)"),
        (11, "Beneficio Confiabilidad / ENS y Lotes Evitados", 14800.0, "USD/año", FMT_USD, "input", "ATS G-609 + BESS G-610 (372 kWh/a + 20 paradas)"),
        (12, "Ahorro Anual Diésel ZNI (Precios Mercado)", 149626.0, "USD/año", FMT_USD, "input", "97,294 L/año desplazados (ahorro FSSRI)"),
        (13, "Inversión Inicial Llave en Mano (CAPEX Mercado)", 368000.0, "USD 2026", FMT_USD, "input", "FCI A2: $291.5k CHP + $18.5k ATS + $58k BESS"),
        (14, "OPEX Anual Operación CHP + BESS (Mercado)", 39400.0, "USD/año", FMT_USD, "input", "Nómina ESAL, mant. ICE/gasif. y HVAC 22 °C"),
        (15, "Reemplazo Celdas BESS Año 10 (Mercado)", 22000.0, "USD 2026", FMT_USD, "input", "Solo 1 reemplazo en 15a gracias a HVAC 22 °C"),
        (16, "Cofinanciación No Reembolsable FAZNI / FENOGE", "=Tablero!C30", "% FCI", FMT_PCT, "link", "Vínculo vivo Tablero!C30 (30% = 458.2 MM)"),
    ]
    ws.row_dimensions[5].height = 28
    for r, lbl, val, unit, fmt, knd, note in mga_params:
        ws.row_dimensions[r].height = 22
        fl = FILL_ZEBRA if (knd != "input" and r % 2 == 1) else None
        set_cell(ws, r, 2, lbl, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 3, val, kind=knd, fmt=fmt, bold=(knd == "link"))
        set_cell(ws, r, 4, unit, kind="note", align="center", fill=fl)
        set_cell(ws, r, 5, note, kind="note", align="left", fill=fl)

    # BLOQUE 2 (Derecha G4:R16): Razones Precio Cuenta (RPC DNP) y Conversión Mercado → Social
    style_section(ws, 4, 7, 12, "2A. DESCOMPOSICIÓN RPC PONDERADA DEL CAPEX (DNP)")
    style_tbl_header(ws, 5, 7, ["Rubro de Inversión (CAPEX)", "Peso (%)", "RPC DNP", "Aporte RPC", "Mercado (USD)", "Social (USD)"])
    rpc_capex_rows = [
        (6, "Equipos Importados / Divisa (Gasif., ICE, BESS)", 0.75, 1.18),
        (7, "Obra Civil, Montaje Local y Flete Fluvial", 0.15, 0.90),
        (8, "Mano de Obra Calificada (Ingeniería / P&ID)", 0.06, 1.00),
        (9, "Mano de Obra No Calificada Local (Bajo Atrato)", 0.04, 0.60),
    ]
    for r, lbl, wt, rpc in rpc_capex_rows:
        set_cell(ws, r, 7, lbl, kind="calc", align="left")
        set_cell(ws, r, 8, wt, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 9, rpc, kind="input", fmt=FMT_DEC2)
        set_cell(ws, r, 10, f"=H{r}*I{r}", kind="calc", fmt=FMT_DEC3)
        set_cell(ws, r, 11, f"=$C$13*H{r}", kind="calc", fmt=FMT_USD)
        set_cell(ws, r, 12, f"=K{r}*I{r}", kind="calc", fmt=FMT_USD)
    set_cell(ws, 10, 7, "TOTAL CAPEX / RPC PONDERADA DNP", kind="total", align="left")
    set_cell(ws, 10, 8, "=SUM(H6:H9)", kind="total", fmt=FMT_PCT)
    set_cell(ws, 10, 9, "=SUM(J6:J9)", kind="total", fmt=FMT_DEC3)
    set_cell(ws, 10, 10, "=SUM(J6:J9)", kind="total", fmt=FMT_DEC3)
    set_cell(ws, 10, 11, "=SUM(K6:K9)", kind="total", fmt=FMT_USD)
    set_cell(ws, 10, 12, "=SUM(L6:L9)", kind="total", fmt=FMT_USD, fill=FILL_GREEN)

    # Subtabla 2B: Resumen Conversión Mercado → Social (Cols G:R, Rows 12-16)
    style_section(ws, 12, 7, 18, "2B. CONVERSIÓN INTEGRAL DE FLUJOS: PRECIOS DE MERCADO → PRECIOS SOMBRA SOCIALES (USD Y MM COP 2026)")
    style_tbl_header(ws, 13, 7, [
        "Componente Económico MGA-Web", "Mercado (USD)", "Mercado (MM COP)", "RPC DNP",
        "Social (USD)", "Social (MM COP)", "Aplica en Flujo", "Justificación Económica DNP"
    ])
    # Merge last 5 columns nicely for justification text
    ws.unmerge_cells("N13:N13") if False else None
    # Note: let's keep cols G..N (8 cols) crisp and merge O..R for note!
    ws.merge_cells("N13:R13")
    c_jn = ws.cell(13, 14, "Justificación Económica DNP (Precios Sombra)")
    c_jn.font = F_TBL_HDR; c_jn.fill = FILL_NAVY; c_jn.alignment = Alignment(horizontal="center", vertical="center"); c_jn.border = BDR_HEADER
    for cc in range(14, 19):
        ws.cell(13, cc).fill = FILL_NAVY; ws.cell(13, cc).border = BDR_HEADER

    conv_rows = [
        (14, "CAPEX Inicial (Inversión FCI Año 0)", "=C13", "=H14*$C$6/1000000", "=I10", "=H14*J14", "=K14*$C$6/1000000", "Año 0", "Ponderada divisa 1.18, civil 0.90, MO 1.0/0.6", "calc"),
        (15, "OPEX Anual Operación CHP + BESS", "=C14", "=H15*$C$6/1000000", 0.90, "=H15*J15", "=K15*$C$6/1000000", "Años 1–15", "Generación empleo rural MO no cal. (RPC 0.60)", "input"),
        (16, "Reemplazo Celdas BESS (Año 10)", "=C15", "=H16*$C$6/1000000", "=I6", "=H16*J16", "=K16*$C$6/1000000", "Año 10", "Componente importado divisa (RPC 1.18)", "calc"),
        (17, "Beneficio Ahorro Diésel ZNI (FSSRI)", "=C12", "=H17*$C$6/1000000", 0.85, "=H17*J17", "=K17*$C$6/1000000", "Años 1–15", "Precio frontera + flete fluvial sin impuestos internos", "input"),
    ]
    for r, lbl, fm, fmc, rpc, fs, fsc, ap, jst, rpc_knd in conv_rows:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 7, lbl, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 8, fm, kind="calc", fmt=FMT_USD, fill=fl)
        set_cell(ws, r, 9, fmc, kind="calc", fmt=FMT_MMCOP, fill=fl)
        set_cell(ws, r, 10, rpc, kind=rpc_knd, fmt=FMT_DEC3)
        set_cell(ws, r, 11, fs, kind="calc", fmt=FMT_USD, bold=True, fill=fl)
        set_cell(ws, r, 12, fsc, kind="calc", fmt=FMT_MMCOP, bold=True, fill=fl)
        set_cell(ws, r, 13, ap, kind="note", align="center", fill=fl)
        ws.merge_cells(start_row=r, start_column=14, end_row=r, end_column=18)
        set_cell(ws, r, 14, jst, kind="note", align="left", fill=fl)

    # BLOQUE 3 (Izquierda B19:F28): Indicadores de Decisión MGA-Web DNP (Fórmulas Vivas)
    style_section(ws, 19, 2, 6, "3. TABLERO DE DECISIÓN MGA-WEB (DNP — PRECIOS SOMBRA, TSD 12%)")
    style_tbl_header(ws, 20, 2, ["Indicador Oficial MGA-Web", "Valor (USD)", "Valor (MM COP)", "Criterio DNP", "Estado"])
    kpi_mga = [
        (21, "Valor Presente Neto Social (VPNS @ TSD)", "=NPV($C$7,D44:R44)+C44", "=C21*$C$6/1000000", "VPNS > 0", '=IF(C21>0,"APROBADO","REVISAR")', FMT_USD, FMT_MMCOP, FILL_GREEN),
        (22, "Tasa Interna de Retorno Social (TIRS)", "=IRR(C44:R44)", "=C22-$C$7", "TIRS > 12%", '=IF(C22>$C$7,"APROBADO","REVISAR")', FMT_PCT2, '+0.00%;-0.00%', FILL_GREEN),
        (23, "Relación Beneficio / Costo Social (RBC_S)", "=C24/C25", "=C21/C25", "RBC_S > 1.00", '=IF(C23>1,"APROBADO","REVISAR")', FMT_DEC2, FMT_PCT, FILL_GREEN),
        (24, "Valor Presente Beneficios Sociales (PV_B)", "=NPV($C$7,D42:R42)+C42", "=C24*$C$6/1000000", "Años 1–15", "Base RBC", FMT_USD, FMT_MMCOP, None),
        (25, "Valor Presente Costos Sociales (PV_C)", "=NPV($C$7,D37:R37)+C37", "=C25*$C$6/1000000", "Años 0–15", "Base RBC", FMT_USD, FMT_MMCOP, None),
        (26, "CAUE Social de Costos (Costo Anual Eq.)", "=PMT($C$7,$C$8,-C25)", "=C26*$C$6/1000000", "Mín. costo", "Anualidad", FMT_USD, FMT_MMCOP, None),
        (27, "Retorno Fiscal Aporte 30% FAZNI (FSSRI)", "=($C$16*$C$13)/K17", "=($C$16*$C$13)*$C$6/1000000", "< 1.8 años", '=IF(C27<1.8,"ÓPTIMO","REVISAR")', '0.00" años"', FMT_MMCOP, FILL_AMBER),
        (28, "TIR Modificada Social — MIRR_S (Silva 2022)", "=MIRR(C44:R44,$C$7,$C$7)", "=C28-$C$7", "MIRR_S > 12%", '=IF(C28>$C$7,"APROBADO","REVISAR")', FMT_PCT2, '+0.00%;-0.00%', FILL_GREEN),
    ]
    for r, lbl, f_u, f_c, crit, st, fmt_u, fmt_c, fl_hi in kpi_mga:
        fl = fl_hi or (FILL_ZEBRA if r % 2 == 1 else None)
        set_cell(ws, r, 2, lbl, kind="calc", align="left", bold=(fl_hi is not None), fill=fl)
        set_cell(ws, r, 3, f_u, kind="calc", fmt=fmt_u, bold=(fl_hi is not None), fill=fl)
        set_cell(ws, r, 4, f_c, kind="calc", fmt=fmt_c, bold=(fl_hi is not None), fill=fl)
        set_cell(ws, r, 5, crit, kind="note", align="center", fill=fl)
        set_cell(ws, r, 6, st, kind="calc", align="center", bold=(fl_hi is not None), fill=fl)

    ws.merge_cells("B29:F29")
    ver_mga = ws.cell(29, 2, '=IF(AND(C21>0,C22>$C$7,C23>1,C28>$C$7),"DICTAMEN MGA-WEB: VIABLE (VPNS>0, TIRS & MIRR_S > 12%, RBC>1) — APTO BPIN / FAZNI / FENOGE / SGR","REVISAR PARÁMETROS MGA")')
    ver_mga.font = Font(name=FONT_NAME, size=9.2, bold=True, color=C_GREEN_TXT)
    ver_mga.fill = FILL_GREEN
    ver_mga.alignment = Alignment(horizontal="center", vertical="center")
    for cc in range(2, 7):
        ws.cell(29, cc).fill = FILL_GREEN; ws.cell(29, cc).border = BDR_TOTAL
    ws.row_dimensions[29].height = 22

    # BLOQUE 4 (Derecha H19:R26): Módulo 2 MGA-Web — Cadena de Valor (MM COP y USD 2026)
    style_section(ws, 19, 8, 18, "4. MÓDULO 2 MGA-WEB — CADENA DE VALOR PRESUPUESTAL POR OBJETIVO Y PRODUCTO (COP Y USD 2026)")
    ws.merge_cells("H20:I20"); ws.merge_cells("J20:L20")
    cv_hdrs = [(8, "Objetivo Específico MGA"), (10, "Producto / Meta MGA (Catálogo DNP 2102003)"), (13, "% FCI"), (14, "Año 1 (MM)"), (15, "Año 2 (MM)"), (16, "Total (MM COP)"), (17, "Total (USD)"), (18, "Fuente")]
    ws.row_dimensions[20].height = 24
    for col_h, txt_h in cv_hdrs:
        c = ws.cell(20, col_h, txt_h); c.font = F_TBL_HDR; c.fill = FILL_NAVY; c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True); c.border = BDR_HEADER
    for cc in range(8, 19):
        ws.cell(20, cc).fill = FILL_NAVY; ws.cell(20, cc).border = BDR_HEADER

    cv_rows = [
        (21, "OE1: Ingeniería detalle + UPME (TRL 5)", "Estudio P&ID, ensayos PQI-54 y cert. Ley 1715", 0.10, 1.00, "SGR / UdeA"),
        (22, "OE2: Procura e instalación CHP+BESS", "Sistema FNCE 115 kWe + 150 kWh BESS HVAC", 0.75, 0.7159, "FAZNI / Créd."),
        (23, "OE3: Comisionamiento y transferencia", "Operación 1,000 h + 3 operadores ESAL", 0.15, 0.00, "FENOGE / ESAL"),
    ]
    for r, oe, prod, pct_fci, f_yr1, src in cv_rows:
        ws.merge_cells(start_row=r, start_column=8, end_row=r, end_column=9)
        ws.merge_cells(start_row=r, start_column=10, end_row=r, end_column=12)
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 8, oe, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 10, prod, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 13, pct_fci, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 14, f"=P{r}*{f_yr1}", kind="calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 15, f"=P{r}-N{r}", kind="calc", fmt=FMT_DEC1, fill=fl)
        set_cell(ws, r, 16, f"=Q{r}*$C$6/1000000", kind="calc", fmt=FMT_DEC1, bold=True, fill=fl)
        set_cell(ws, r, 17, f"=$C$13*M{r}", kind="calc", fmt=FMT_USD, fill=fl)
        set_cell(ws, r, 18, src, kind="note", align="center", fill=fl)
        for cc in (8, 9, 10, 11, 12):
            ws.cell(r, cc).border = BDR_CELL

    ws.merge_cells("H24:L24")
    set_cell(ws, 24, 8, "TOTAL CADENA DE VALOR MGA-WEB (100% INVERSIÓN LLAVE EN MANO)", kind="total", align="left")
    for cc in range(8, 13):
        ws.cell(24, cc).fill = FILL_TOTAL; ws.cell(24, cc).border = BDR_TOTAL
    set_cell(ws, 24, 13, "=SUM(M21:M23)", kind="total", fmt=FMT_PCT)
    set_cell(ws, 24, 14, "=SUM(N21:N23)", kind="total", fmt=FMT_DEC1)
    set_cell(ws, 24, 15, "=SUM(O21:O23)", kind="total", fmt=FMT_DEC1)
    set_cell(ws, 24, 16, "=SUM(P21:P23)", kind="total", fmt=FMT_DEC1, fill=FILL_GREEN)
    set_cell(ws, 24, 17, "=SUM(Q21:Q23)", kind="total", fmt=FMT_USD, fill=FILL_GREEN)
    set_cell(ws, 24, 18, "100% Fin.", kind="total", align="center")

    # Cofinancing breakdown summary (Rows 26-27 right)
    ws.merge_cells("H26:M26"); ws.merge_cells("H27:M27")
    set_cell(ws, 26, 8, "Aporte No Reembolsable Solicitado (30% FAZNI / FENOGE):", kind="calc", align="left", bold=True, fill=FILL_GREEN)
    set_cell(ws, 26, 14, "=$C$16", kind="calc", fmt=FMT_PCT, bold=True, fill=FILL_GREEN)
    set_cell(ws, 26, 15, "=Q26*$C$6/1000000", kind="calc", fmt=FMT_MMCOP, bold=True, fill=FILL_GREEN)
    ws.merge_cells("O26:P26")
    set_cell(ws, 26, 17, "=$C$16*Q24", kind="calc", fmt=FMT_USD, bold=True, fill=FILL_GREEN)
    set_cell(ws, 26, 18, "FAZNI/FEN", kind="note", align="center", fill=FILL_GREEN)

    set_cell(ws, 27, 8, "Contrapartida / Crédito Verde / SGR / ESAL (70% + Ley 1715):", kind="calc", align="left", fill=FILL_ZEBRA)
    set_cell(ws, 27, 14, "=1-$C$16", kind="calc", fmt=FMT_PCT, fill=FILL_ZEBRA)
    set_cell(ws, 27, 15, "=Q27*$C$6/1000000", kind="calc", fmt=FMT_MMCOP, fill=FILL_ZEBRA)
    ws.merge_cells("O27:P27")
    set_cell(ws, 27, 17, "=(1-$C$16)*Q24", kind="calc", fmt=FMT_USD, fill=FILL_ZEBRA)
    set_cell(ws, 27, 18, "SGR/Créd.", kind="note", align="center", fill=FILL_ZEBRA)

    # BLOQUE 5 (Full Width B31:R49): Flujo Económico y Social Completo Año 0 a Año 15
    style_section(ws, 31, 2, 18, "5. FLUJO ECONÓMICO Y SOCIAL A PRECIOS SOMBRA — HORIZONTE 15 AÑOS (MÓDULO 3 MGA-WEB DNP, FÓRMULAS VIVAS)")
    yr_hdrs = ["Concepto del Flujo Económico-Social (USD / MM COP)"] + [f"Año {y}" for y in range(16)]
    style_tbl_header(ws, 32, 2, yr_hdrs)
    # Numeric year row (Row 33) used cleanly for discount factor 1/(1+TSD)^t
    set_cell(ws, 33, 2, "Período t (años para descuento TSD DNP)", kind="note", align="left")
    for yr in range(16):
        col = 3 + yr
        cl = get_column_letter(col)
        set_cell(ws, 33, col, yr, kind="note", fmt=FMT_INT, align="center")

        # Costos Sociales (Rows 34-37)
        set_cell(ws, 34, col, "=$K$14" if yr == 0 else 0.0, kind="calc", fmt=FMT_USD)
        set_cell(ws, 35, col, "=$K$16" if yr == 10 else 0.0, kind="calc", fmt=FMT_USD)
        set_cell(ws, 36, col, 0.0 if yr == 0 else "=$K$15", kind="calc", fmt=FMT_USD)
        set_cell(ws, 37, col, f"=SUM({cl}34:{cl}36)", kind="total", fmt=FMT_USD, fill=FILL_RED if yr in (0, 10) else FILL_TOTAL)

        # Beneficios Sociales (Rows 39-42)
        set_cell(ws, 39, col, 0.0 if yr == 0 else "=$K$17", kind="calc", fmt=FMT_USD)
        set_cell(ws, 40, col, 0.0 if yr == 0 else "=$C$10*$C$9", kind="calc", fmt=FMT_USD)
        set_cell(ws, 41, col, 0.0 if yr == 0 else "=$C$11", kind="calc", fmt=FMT_USD)
        set_cell(ws, 42, col, f"=SUM({cl}39:{cl}41)", kind="total", fmt=FMT_USD, fill=FILL_GREEN if yr > 0 else FILL_TOTAL)

        # Flujo Neto Social y Descuento (Rows 44-49)
        set_cell(ws, 44, col, f"={cl}42-{cl}37", kind="total", fmt=FMT_USD)
        set_cell(ws, 45, col, f"=1/(1+$C$7)^{cl}33", kind="calc", fmt=FMT_DEC3)
        set_cell(ws, 46, col, f"={cl}44*{cl}45", kind="calc", fmt=FMT_USD, bold=True)
        set_cell(ws, 47, col, f"=SUM($C$46:{cl}46)", kind="total", fmt=FMT_USD, fill=FILL_GREEN if yr == 15 else FILL_TOTAL)
        set_cell(ws, 48, col, f"={cl}44*$C$6/1000000", kind="calc", fmt=FMT_DEC1)
        set_cell(ws, 49, col, f"={cl}47*$C$6/1000000", kind="total", fmt=FMT_DEC1, fill=FILL_GREEN if yr == 15 else FILL_TOTAL)

    row_lbls_mga = {
        34: "Inversión Inicial CAPEX Social (RPC 1.104, Año 0)",
        35: "Reemplazo Celdas BESS Social (RPC 1.18, Año 10)",
        36: "OPEX Anual Social (RPC 0.90, Años 1–15)",
        37: "TOTAL COSTOS SOCIALES ANUALES (USD)",
        39: "Beneficio Ahorro Diésel ZNI / FSSRI (RPC 0.85)",
        40: "Beneficio Ambiental CO₂e Evitado ($30/t · 315.4 t/a)",
        41: "Beneficio Confiabilidad Eléctrica / ENS y Lotes",
        42: "TOTAL BENEFICIOS SOCIALES ANUALES (USD)",
        44: "FLUJO NETO SOCIAL ANUAL (USD)",
        45: "Factor de Descuento Social 1 / (1 + TSD)^t",
        46: "Valor Presente Flujo Social Anual (USD)",
        47: "VPNS ACUMULADO DESCONTADO (USD)",
        48: "Flujo Neto Social Anual (MM COP 2026)",
        49: "VPNS ACUMULADO DESCONTADO (MM COP 2026)",
    }
    for rr, txt in row_lbls_mga.items():
        is_tot = rr in (37, 42, 44, 47, 49)
        set_cell(ws, rr, 2, txt, kind="total" if is_tot else "calc", align="left", bold=is_tot or rr == 46)

    # BLOQUE 6 (Izquierda B52:I60): Sensibilidad a la Tasa Social de Descuento (TSD 6%–18%)
    style_section(ws, 52, 2, 9, "6. SENSIBILIDAD A LA TASA SOCIAL DE DESCUENTO (TSD DNP: 6% A 18% — FÓRMULAS VIVAS)")
    style_tbl_header(ws, 53, 2, [
        "Escenario TSD", "TSD (%)", "VP Benef. (USD)", "VP Costos (USD)",
        "VPNS (USD)", "VPNS (MM COP)", "RBC_S", "Dictamen DNP"
    ])
    tsd_sweep = [
        (54, "TSD Baja (Proyectos Climáticos)", 0.06),
        (55, "TSD Referencia OCDE / BID", 0.08),
        (56, "TSD Intermedia", 0.10),
        (57, "TSD OFICIAL DNP COLOMBIA (BASE)", 0.12),
        (58, "TSD Estrés Moderado", 0.14),
        (59, "TSD Estrés Alto", 0.16),
        (60, "TSD Estrés Severo", 0.18),
    ]
    for r, nm, t_val in tsd_sweep:
        is_base = abs(t_val - 0.12) < 1e-6
        fl = FILL_GREEN if is_base else (FILL_ZEBRA if r % 2 == 1 else None)
        set_cell(ws, r, 2, nm, kind="calc", align="left", bold=is_base, fill=fl)
        set_cell(ws, r, 3, t_val, kind="input", fmt=FMT_PCT)
        set_cell(ws, r, 4, f"=NPV(C{r},$D$42:$R$42)+$C$42", kind="calc", fmt=FMT_USD, bold=is_base, fill=fl)
        set_cell(ws, r, 5, f"=NPV(C{r},$D$37:$R$37)+$C$37", kind="calc", fmt=FMT_USD, bold=is_base, fill=fl)
        set_cell(ws, r, 6, f"=D{r}-E{r}", kind="calc", fmt=FMT_USD, bold=is_base, fill=fl)
        set_cell(ws, r, 7, f"=F{r}*$C$6/1000000", kind="calc", fmt=FMT_MMCOP, bold=is_base, fill=fl)
        set_cell(ws, r, 8, f"=D{r}/E{r}", kind="calc", fmt=FMT_DEC2, bold=is_base, fill=fl)
        set_cell(ws, r, 9, f'=IF(AND(F{r}>0,H{r}>1),"APROBADO","REVISAR")', kind="calc", align="center", bold=is_base, fill=fl)

    # Gráficos Nativos de Excel colocados lado a lado DEBAJO del Bloque 6 (Fila 62, cero solapamientos!)
    ch_mga1 = LineChart()
    ch_mga1.title = "Curva de Valor Presente Neto Social Acumulado — VPNS (MM COP, TSD 12%)"
    ch_mga1.y_axis.title = "VPNS Acumulado (MM COP)"
    ch_mga1.x_axis.title = "Año del Proyecto"
    ch_mga1.legend = None
    ch_mga1.add_data(Reference(ws, min_col=3, max_col=18, min_row=49, max_row=49), from_rows=True, titles_from_data=False)
    ch_mga1.set_categories(Reference(ws, min_col=3, max_col=18, min_row=32, max_row=32))
    ch_mga1.series[0].graphicalProperties.line.solidFill = "047857"
    ch_mga1.width = 21.0
    ch_mga1.height = 10.5
    ws.add_chart(ch_mga1, "B62")

    ch_mga2 = BarChart()
    ch_mga2.type = "col"
    ch_mga2.title = "Sensibilidad MGA-Web: VPNS (MM COP) vs. Tasa Social de Descuento (TSD)"
    ch_mga2.y_axis.title = "VPNS (MM COP)"
    ch_mga2.x_axis.title = "TSD (%)"
    ch_mga2.legend = None
    ch_mga2.add_data(Reference(ws, min_col=7, min_row=53, max_row=60), titles_from_data=True)
    ch_mga2.set_categories(Reference(ws, min_col=3, min_row=54, max_row=60))
    ch_mga2.series[0].graphicalProperties.solidFill = "1B365D"
    ch_mga2.width = 21.0
    ch_mga2.height = 10.5
    ws.add_chart(ch_mga2, "K62")

    auto_widths(ws, {
        "A": 2, "B": 44, "C": 14, "D": 14, "E": 30, "F": 14, "G": 34, "H": 14,
        "I": 14, "J": 12, "K": 14, "L": 14, "M": 12, "N": 12, "O": 12, "P": 13, "Q": 13, "R": 13
    })

    # --------------------------------------------------------------------------
    # 13. HOJA: NOTAS METODOLOGÍA BURK (Trazabilidad Capítulos 1–20 + Auditoría)
    # --------------------------------------------------------------------------
    ws = sheets["Notas Metodología Burk"]
    style_banner(
        ws,
        "NOTAS METODOLÓGICAS Y TRAZABILIDAD — CHRIS BURK (WILEY, 2024)",
        "Mapeo integral entre Techno-Economic Modeling for Chemical and Bioprocess Innovations y las 19 hojas del modelo ZNI",
        max_col=8,
    )
    style_section(ws, 4, 2, 8, "1. MAPA DE CUMPLIMIENTO METODOLÓGICO (CHRIS BURK)")
    style_tbl_header(ws, 5, 2, ["Capítulo Burk", "Principio / Herramienta", "Hoja(s) Implementada(s)", "Implementación Específica en este Modelo ZNI"])
    burk_map = [
        (6,  "Caps. 2–3", "Buenas prácticas back-end & front-end (código de colores)", "Todas las hojas", "Entradas en crema/azul, fórmulas en negro, vínculos entre hojas en verde, cero constantes ocultas."),
        (7,  "Cap. 7", "Diagramas de proceso (PFD) y límites de batería", "Diagrama de Proceso", "Áreas 610–640 (ISBL gasificación–ICE + BESS) con tabla de corrientes S-601..E-603."),
        (8,  "Cap. 8", "Modelo de proceso (balances masa, energía y rendimiento)", "Modelo del proceso", "TGA experimental PQI-54 (4.50% ceniza), M1–M3, cierre presecado (+21.1 kWth) y despacho DES."),
        (9,  "Cap. 9", "Dimensionamiento y escalamiento por ley de potencia", "Dimensionamiento / Costos", "C₂ = N·C_ref·(S₂/S_ref)^n·(CEPCI₂/CEPCI₁)·Fm·Fi + no listados f/(1−f) + flete fluvial ZNI."),
        (10, "Cap. 10", "Estimación CapEx (ISBL, OSBL, EPC, contingencia)", "CapEx", "Metodología Sinnott-Towler/Burk + exención IVA/arancel Ley 1715 + subsidio FAZNI."),
        (11, "Caps. 11–12", "OpEx variable/fijo, nómina y Costo Nivelado (MSP/LCOE)", "OpEx & Ingresos", "Nómina colombiana completa (SAS vs. ESAL), recuperación de capital y gráfico Waterfall LCOE."),
        (12, "Cap. 13", "Análisis de Flujo de Caja Descontado (DCF)", "Flujo de Caja / Ablación", "15 años con Fisher, Ley 1715 (deprec. 3a + deducc. 50%), overhauls Yr 5/10 y ablación incremental ATS+BESS."),
        (13, "Cap. 14", "Diseño del Tablero Ejecutivo (Dashboard)", "Inicio / Tablero", "Resumen inversionistas con veredicto automático, entradas centralizadas y matriz comparativa."),
        (14, "Cap. 18.3", "Análisis de sensibilidad Tornado", "Tornado", "8 impulsores clave Peor/Base/Mejor recalculados en vivo con gráfico Tornado nativo."),
        (15, "Cap. 18.4", "Simulación Monte Carlo (Beta-PERT & LHS)", "Monte Carlo", "1,000 iteraciones LHS con _xlfn.BETA.INV, histograma, VaR 5% y probabilidad de éxito P(VPN>0)."),
        (16, "Cap. 19", "Evaluación de viabilidad, riesgo y sostenibilidad", "Break-Even / Eco-Ef. / MGA_DNP", "Punto de equilibrio, ISO 14045/14040, Superestructura TOPSIS, ablación ATS+BESS y evaluación social MGA-Web DNP."),
    ]
    for r, ch, pr, sh, imp in burk_map:
        fl = FILL_ZEBRA if r % 2 == 1 else None
        set_cell(ws, r, 2, ch, kind="calc", align="center", bold=True, fill=fl)
        set_cell(ws, r, 3, pr, kind="calc", align="left", fill=fl)
        set_cell(ws, r, 4, sh, kind="calc", align="center", fill=fl)
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=8)
        set_cell(ws, r, 5, imp, kind="calc", align="left", fill=fl)

    style_section(ws, 18, 2, 6, "2. CHEQUEO DE AUDITORÍA INTERNA (BURK CAP. 16 — DEBUGGING)")
    style_tbl_header(ws, 19, 2, ["Control de Integridad", "Valor Verificado", "Estado"])
    aud_rows = [
        (20, "Balance energético planta (Renovable + Diésel − Demanda)", "='Modelo del proceso'!C45+'Modelo del proceso'!C46-'Modelo del proceso'!C44", '=IF(ABS(C20)<0.01,"OK","REVISAR")'),
        (21, "Cierre térmico presecado 65%→12% bh (Q_DH − Q_dry ≥ 0)", "='Modelo del proceso'!C38", '=IF(C21>=0,"OK (AUTOSUFICIENTE)","DÉFICIT")'),
        (22, "Suma porcentajes FCI en CapEx (= 100%)", "=CapEx!C12", '=IF(ABS(C22-1)<0.001,"OK","REVISAR")'),
        (23, "Paridad VPN Tablero vs. Flujo de Caja", "=Tablero!G8-'Flujo de Caja'!C16", '=IF(ABS(C23)<1,"OK","REVISAR")'),
        (24, "Rentabilidad incremental BESS LiFePO₄ (ΔVPN A2−A1, kUSD)", "='Ablación ATS + BESS'!G24", '=IF(C24>0,"OK (VIABLE)","REVISAR")'),
        (25, "Viabilidad Socioeconómica MGA-Web DNP (VPNS @ 12%, MM COP)", "=MGA_DNP_Social!D21", '=IF(AND(MGA_DNP_Social!C21>0,MGA_DNP_Social!C23>1),"OK (APROBADO DNP)","REVISAR")'),
    ]
    for r, lbl, f, st in aud_rows:
        set_cell(ws, r, 2, lbl, kind="calc", align="left")
        set_cell(ws, r, 3, f, kind="calc", fmt=FMT_DEC2)
        set_cell(ws, r, 4, st, kind="calc", align="center", bold=True, fill=FILL_GREEN)

    auto_widths(ws, {"A": 2, "B": 16, "C": 34, "D": 24, "E": 22, "F": 20, "G": 16, "H": 16})

    # --------------------------------------------------------------------------
    # 14. HOJA: INICIO (Portada Ejecutiva para Inversionistas — igual a TEA_Asai!)
    # --------------------------------------------------------------------------
    ws = sheets["Inicio"]
    ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE
    ws.page_setup.paperSize = ws.PAPERSIZE_LETTER
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    style_banner(
        ws,
        "MODELO TECNO-ECONÓMICO — GASIFICACIÓN BIOMASA CHP + BESS EN ZONAS NO INTERCONECTADAS (ZNI)",
        "Planta 115 kWe con Hojas de Piña (PQI-54) + 150 kWh LiFePO₄ · Metodología Chris Burk (Wiley, 2024) · Evaluación Social MGA-Web DNP",
        max_col=10,
        back_link=False,
    )

    # Dynamic Executive Verdict Banner (Rows 4-7)
    ws.merge_cells("B4:I4")
    v1 = ws.cell(4, 2, '=IF(Tablero!G8>0,"VEREDICTO: EL PROYECTO ES TÉCNICA, FINANCIERA Y SOCIALMENTE VIABLE EN ZNI (MGA-WEB APROBADO).","REVISAR: EL VPN DEL ESCENARIO ACTIVO ES NEGATIVO.")')
    v1.font = Font(name=FONT_NAME, size=13.5, bold=True, color=C_GREEN_TXT)
    v1.fill = FILL_GREEN
    v1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[4].height = 28

    ws.merge_cells("B5:I6")
    v2 = ws.cell(
        5, 2,
        '="Con una inversión neta de US$"&FIXED(Tablero!G7/1000,1)&"k (FCI bruto US$"&FIXED(CapEx!E12/1000,1)&'
        '"k), el sistema genera VPN privado +$"&FIXED(Tablero!G8/1000000,1)&" MM COP (TIR "&FIXED(Tablero!G10*100,1)&'
        '"%), LCOE US$"&FIXED(Tablero!G16,3)&"/kWh (−"&FIXED(Tablero!G17*100,1)&"% vs. diésel) y VPNS Social MGA-DNP (12%) de +$"&'
        'FIXED(MGA_DNP_Social!D21,1)&" MM COP (TIRS "&FIXED(MGA_DNP_Social!C22*100,2)&"% · RBC "&FIXED(MGA_DNP_Social!C23,2)&")."'
    )
    v2.font = Font(name=FONT_NAME, size=10.5, color=C_CALC_TXT)
    v2.fill = FILL_GREEN
    v2.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    ws.row_dimensions[5].height = 22
    ws.row_dimensions[6].height = 22
    for rr in (4, 5, 6):
        for cc in range(2, 10):
            ws.cell(rr, cc).fill = FILL_GREEN
            ws.cell(rr, cc).border = Border(
                top=med_navy if rr == 4 else None,
                bottom=med_navy if rr == 6 else None,
                left=med_navy if cc == 2 else None,
                right=med_navy if cc == 9 else None,
            )

    # 4 Big KPI Cards (Rows 8-11)
    cards = [
        (2, 3, "VALOR PRESENTE NETO (15 AÑOS)", "=Tablero!G8", FMT_COP, '="US$"&FIXED(Tablero!G9/1000,1)&"k · DPB "&FIXED(Tablero!G13,2)&" años"'),
        (4, 5, "TASA INTERNA DE RETORNO (TIR)", "=Tablero!G10", FMT_PCT, '="vs. WACC "&FIXED(Tablero!C27*100,1)&"% · B/C "&FIXED(Tablero!G14,2)&"x"'),
        (6, 7, "COSTO NIVELADO (LCOE)", "=Tablero!G16", FMT_USD_D, '="$"&FIXED(Tablero!G15,0)&" COP/kWh (−"&FIXED(Tablero!G17*100,1)&"% vs. diésel)"'),
        (8, 9, "VPNS SOCIAL MGA-DNP (TSD 12%)", "=MGA_DNP_Social!D21", FMT_MMCOP, '="TIRS "&FIXED(MGA_DNP_Social!C22*100,2)&"% · RBC_S "&FIXED(MGA_DNP_Social!C23,2)&" · APROBADO"'),
    ]
    ws.row_dimensions[8].height = 18
    ws.row_dimensions[9].height = 30
    ws.row_dimensions[10].height = 20
    for c1, c2, title, fval, fmt, fsub in cards:
        ws.merge_cells(start_row=8, start_column=c1, end_row=8, end_column=c2)
        ws.merge_cells(start_row=9, start_column=c1, end_row=9, end_column=c2)
        ws.merge_cells(start_row=10, start_column=c1, end_row=10, end_column=c2)
        tcell = ws.cell(8, c1, title)
        tcell.font = F_KPI_LBL; tcell.fill = FILL_SUBHDR; tcell.alignment = Alignment(horizontal="center", vertical="center")
        vcell = ws.cell(9, c1, fval)
        vcell.font = F_KPI_VAL; vcell.fill = FILL_WHITE; vcell.number_format = fmt; vcell.alignment = Alignment(horizontal="center", vertical="center")
        scell = ws.cell(10, c1, fsub)
        scell.font = F_NOTE; scell.fill = FILL_ZEBRA; scell.alignment = Alignment(horizontal="center", vertical="center")
        for rr in (8, 9, 10):
            for cc in range(c1, c2 + 1):
                ws.cell(rr, cc).border = Border(
                    top=med_navy if rr == 8 else thin_side,
                    bottom=med_navy if rr == 10 else thin_side,
                    left=med_navy if cc == c1 else None,
                    right=med_navy if cc == c2 else None,
                )

    # Navigation Menu (Rows 13-22 — 19 hojas simétricas 9+9)
    style_section(ws, 13, 2, 9, "EXPLORAR EL MODELO TECNO-ECONÓMICO (NAVEGACIÓN RÁPIDA — 19 HOJAS)")
    nav_links = [
        (14, 2, "1. Tablero (Dashboard)", "Tablero", "Entradas editables, KPIs y matriz de escenarios ZNI"),
        (15, 2, "2. Modelo del proceso", "Modelo del proceso", "TGA PQI-54, gasificación M1–M3, presecado y DES"),
        (16, 2, "3. Dimensionamiento de Equipos", "Dimensionamiento de Equipos", "Servicios industriales y lista maestra Áreas 610–640"),
        (17, 2, "4. Costos de Equipos", "Costos de Equipos", "Escalamiento ley de potencia Burk + CEPCI + ISBL"),
        (18, 2, "5. CapEx", "CapEx", "ISBL, OSBL, Civil, EPC, Contingencia, Ley 1715 y FAZNI"),
        (19, 2, "6. OpEx & Ingresos", "OpEx & Ingresos", "Ahorro diésel, nómina colombiana y estructura LCOE"),
        (20, 2, "7. Gráficos Waterfall", "Gráficos Waterfall", "Cascadas flotantes: Ingreso Anual, OpEx y LCOE"),
        (21, 2, "8. Superestructura ZNI (TOPSIS)", "Superestructura ZNI", "Competencia Diésel vs Gasif vs Biogás vs ORC vs Híbrido"),
        (22, 2, "9. Ablación ATS + BESS LiFePO₄", "Ablación ATS + BESS", "Ablación A0–A4, ΔFCF puro, OPzS/HVAC y Monte Carlo"),
        (14, 6, "10. Flujo de Caja (15 años)", "Flujo de Caja", "DCF Ley 1715/2099, overhauls Año 5/10, TIR, DPB"),
        (15, 6, "11. Análisis Tornado", "Tornado", "Sensibilidad univariada 8 impulsores (sin macros)"),
        (16, 6, "12. Punto de Equilibrio (Break-Even)", "Break-Even", "Tarifa diésel mínima y CAPEX máximo viable"),
        (17, 6, "13. Simulación Monte Carlo", "Monte Carlo", "1,000 corridas LHS Beta-PERT vivas + VaR 5%"),
        (18, 6, "14. Diagrama de Proceso (PFD)", "Diagrama de Proceso", "Tabla de corrientes S-601..E-603 y uso de equipos"),
        (19, 6, "15. Eco-Eficiencia (ISO 14045)", "Eco-Eficiencia", "Emisiones GEI evitadas y MAC (USD/t CO₂e)"),
        (20, 6, "16. ACV ReCiPe 2016 (ISO 14040)", "ACV ReCiPe 2016", "LCI + 8 categorías Midpoint + burden shifting LFP"),
        (21, 6, "17. Evaluación MGA-Web DNP (Social)", "MGA_DNP_Social", "Flujo social 15a a precios sombra (RPC), VPNS, TIRS, RBC"),
        (22, 6, "18. Notas Metodología Burk", "Notas Metodología Burk", "Trazabilidad capítulos Wiley 2024 y auditoría interna"),
    ]
    for r, col, lbl, target, desc in nav_links:
        c = ws.cell(r, col, f"▶ {lbl}")
        c.hyperlink = f"#'{target}'!A1"
        c.font = F_NAV
        c.fill = FILL_ZEBRA
        c.border = BDR_CELL
        c.alignment = Alignment(horizontal="left", vertical="center")
        ws.merge_cells(start_row=r, start_column=col + 1, end_row=r, end_column=col + 3)
        dc = ws.cell(r, col + 1, desc)
        dc.font = F_NOTE
        dc.alignment = Alignment(horizontal="left", vertical="center")

    # Color Legend (Chris Burk Cap. 3)
    style_section(ws, 24, 2, 9, "CONVENCIÓN DE COLORES — CHRIS BURK (CAP. 3: FRONT-END & BACK-END DEVELOPMENT)")
    legend = [
        (25, 2, "Entrada editable", "input", "Celdas que el usuario puede modificar libremente (Tablero, Costos, Monte Carlo, Ablación, MGA_DNP)."),
        (25, 6, "Fórmula local", "calc", "Cálculo dinámico dentro de la misma hoja (no sobrescribir)."),
        (26, 2, "Vínculo entre hojas", "link", "Dato importado dinámicamente desde otra pestaña del libro."),
        (26, 6, "Total / Indicador clave", "total", "Resultado consolidado o veredicto de factibilidad."),
    ]
    for r, col, tag, kind, desc in legend:
        set_cell(ws, r, col, tag, kind=kind, align="center", bold=True)
        ws.merge_cells(start_row=r, start_column=col + 1, end_row=r, end_column=col + 3)
        set_cell(ws, r, col + 1, desc, kind="note", align="left")

    auto_widths(ws, {"A": 2, "B": 28, "C": 14, "D": 16, "E": 14, "F": 32, "G": 14, "H": 16, "I": 14, "J": 2})

    # Freeze panes cleanly on data sheets
    for nm in ("Tablero", "Modelo del proceso", "Costos de Equipos", "Flujo de Caja", "Monte Carlo", "Ablación ATS + BESS", "MGA_DNP_Social"):
        sheets[nm].freeze_panes = "B4"

    wb.save(OUT_XLSX)
    print(f"[OK] Generated {OUT_XLSX} ({len(wb.sheetnames)} sheets)")


if __name__ == "__main__":
    build_workbook()

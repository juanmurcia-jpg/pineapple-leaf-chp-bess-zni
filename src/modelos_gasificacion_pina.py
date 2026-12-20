#!/usr/bin/env python3
"""
modelos_gasificacion_pina.py
============================
Recreación rigurosa, validación contra literatura original y adaptación completa a
biomasa residual de piña (Ananas comosus) de los 4 modelos de gasificación y CHP:

  M1 — Pellegrini & de Oliveira Jr. (COBEM 2005, USP):
       Minimización de energía libre de Gibbs (no estequiométrico) + Balance de energía
       + Mod. I (Fock & Thomsen: CH4 fijo + char) + Mod. II (Li et al. 2004).
  M2 — Quintero-Coronel, Espinel-Blanco & Flórez-Solano (Ing. Univ. PUJ 2020):
       Equilibrio estequiométrico a temperatura de productos conocida T (K13, K14,
       polinomios Cp(T) de Cengel/Jarungthammachote, balance 1ª Ley -> ER).
  M3 — Trninić, Todorović, Jovović, Skreiberg et al. (Springer 2019, SINTEF/Belgrade):
       Gasificador Downdraft multi-etapa (Secado -> Pirólisis Eqs. 4–12 -> Equilibrio
       modificado 950 °C con 5% char/tar y CH4 fijado) + Enfriamiento Syngas + Precal.
       aire/vapor (400 °C) + Motor ICE CHP (Jenbacher / ZNI 115 kWe) + Recuperación calor.
  M4 — Arenas Castellanos (Tesis 407, PUJ Colombia 2010):
       Diseño comercial downdraft (Ankur FGB / CPC Biomax), balance diario biomasa vs.
       demanda eléctrica, balance de presecado (65% -> 12% humedad con calor CHP),
       riesgo de escorificación por K en cenizas y flujo de caja descontado a 10 años (VPN).

Sustratos de piña evaluados (alineados con biopro_sim v6.4 Escala B: 3.0 t/h, 6,146 t/año,
265 lotes/año, ZNI Bajo Atrato 115 kWe / 145 kW_th):
  - Pina_Torta_S502:  Torta prensada cáscara+corazón+retentado MF (LHV_db = 16.50 MJ/kg)
  - Pina_Corona_S501: Corona de piña (100% PC, COBEM 2025, HHV_db = 16.47 MJ/kg)
  - Pina_Mezcla_CHP:  Mezcla integrada biorrefinería (65% S-502 + 35% S-501)
"""

from __future__ import annotations
import json
import math
import os
from dataclasses import dataclass, asdict
import numpy as np
from scipy.optimize import minimize, brentq, root

R_GAS = 8.314462618  # kJ / (kmol·K)
T_REF = 298.15       # K
V_MOL_NM3 = 22.414   # Nm3 / kmol (0 °C, 1 atm)

# ==============================================================================
# 0. BASE TERMODINÁMICA UNIFICADA (Cengel & Boles / Jarungthammachote / JANAF)
# ==============================================================================
# Coeficientes Cp(T) = a + b*T + c*T^2 + d*T^3  [kJ / (kmol·K)] (Doc 2, Tabla 3)
# Nota: en Tabla 3 del Doc 2, d de CO2 es +7.469e-9 en Cengel (en el paper aparece con signo - por errata);
# usamos los valores exactos de Cengel & Boles (Table A-2c) para consistencia física en 300–1800 K.
CP_COEFFS = {
    "H2":    (29.11, -0.1916e-2,  0.4003e-5, -0.8704e-9),
    "CO":    (28.16,  0.1675e-2,  0.5372e-5, -2.222e-9),
    "CO2":   (22.26,  5.981e-2,  -3.501e-5,   7.469e-9),
    "H2O":   (32.24,  0.1923e-2,  1.055e-5,  -3.595e-9),
    "CH4":   (19.89,  5.024e-2,   1.269e-5, -11.01e-9),
    "N2":    (28.90, -0.1571e-2,  0.8081e-5, -2.873e-9),
    "O2":    (25.48,  1.520e-2,  -0.7155e-5,  1.312e-9),
    "C_s":   (11.18,  1.095e-2,  -0.489e-5,   0.0),  # grafito aprox. 300-1500 K
}

# Entalpías estándar de formación h_f°(298.15 K) [kJ/kmol] y entropías s°(298.15 K) [kJ/(kmol·K)]
HF_298 = {
    "H2":     0.0,
    "CO":    -110530.0,
    "CO2":   -393520.0,
    "H2O":   -241820.0,   # vapor (g)
    "H2O_l": -285830.0,   # líquido (l)
    "CH4":   -74850.0,
    "N2":     0.0,
    "O2":     0.0,
    "C_s":    0.0,
}

S_298 = {
    "H2":  130.68,
    "CO":  197.65,
    "CO2": 213.80,
    "H2O": 188.83,
    "CH4": 186.16,
    "N2":  191.61,
    "O2":  205.03,  # Corregido: Doc 2 Tabla 5 tenía errata 130.68 (=H2)!
    "C_s": 5.74,
}

MW = {
    "H2": 2.016, "CO": 28.010, "CO2": 44.010, "H2O": 18.015,
    "CH4": 16.043, "N2": 28.013, "O2": 31.999, "C": 12.011, "H": 1.008, "O": 15.999, "N": 14.007, "S": 32.06
}

# Poder calorífico inferior molar de gases combustibles [kJ/kmol] (298.15 K, H2O vapor)
LHV_GAS_MOL = {
    "CO":  282990.0,   # 12.626 MJ/Nm3
    "H2":  241820.0,   # 10.789 MJ/Nm3
    "CH4": 802310.0,   # 35.795 MJ/Nm3
}


def delta_h_sens(sp: str, T: float, T0: float = T_REF) -> float:
    """Entalpía sensible ∫_{T0}^{T} Cp(T) dT [kJ/kmol]."""
    a, b, c, d = CP_COEFFS[sp]
    return (
        a * (T - T0)
        + 0.5 * b * (T**2 - T0**2)
        + (1.0 / 3.0) * c * (T**3 - T0**3)
        + 0.25 * d * (T**4 - T0**4)
    )


def h_abs(sp: str, T: float) -> float:
    """Entalpía absoluta h°_f(298) + Δh_sens(298 -> T) [kJ/kmol]."""
    return HF_298[sp] + delta_h_sens(sp, T)


def s_abs(sp: str, T: float) -> float:
    """Entropía absoluta estándar s°(T, 1 atm) [kJ/(kmol·K)]."""
    a, b, c, d = CP_COEFFS[sp]
    return (
        S_298[sp]
        + a * math.log(T / T_REF)
        + b * (T - T_REF)
        + 0.5 * c * (T**2 - T_REF**2)
        + (1.0 / 3.0) * d * (T**3 - T_REF**3)
    )


def g_abs(sp: str, T: float) -> float:
    """Energía libre de Gibbs molar estándar g°(T) = h(T) - T·s°(T) [kJ/kmol]."""
    return h_abs(sp, T) - T * s_abs(sp, T)


def dG_f_pellegrini(sp: str, T: float) -> float:
    """Correlaciones lineales ΔG°_f(T) [kJ/kmol] de Pellegrini & Oliveira Jr. (2005), Eqs. (12–15)."""
    if sp == "CH4": return 108.41 * T - 88635.0
    if sp == "CO2": return -1.3503 * T - 394353.0
    if sp == "CO":  return -88.381 * T - 111713.0
    if sp == "H2O": return 55.186 * T - 247676.0
    return 0.0  # H2, N2


def dG_f_exact(sp: str, T: float) -> float:
    """Energía libre de Gibbs de formación exacta ΔG°_f(T) desde C(s), H2, O2, N2 [kJ/kmol]."""
    if sp in ("H2", "N2", "O2", "C_s"):
        return 0.0
    if sp == "CO":
        return g_abs("CO", T) - g_abs("C_s", T) - 0.5 * g_abs("O2", T)
    if sp == "CO2":
        return g_abs("CO2", T) - g_abs("C_s", T) - g_abs("O2", T)
    if sp == "H2O":
        return g_abs("H2O", T) - g_abs("H2", T) - 0.5 * g_abs("O2", T)
    if sp == "CH4":
        return g_abs("CH4", T) - g_abs("C_s", T) - 2.0 * g_abs("H2", T)
    raise ValueError(sp)


# ==============================================================================
# 1. DEFINICIÓN DE BIOMASAS (ORIGINALES DE LOS 4 PAPERS + 3 FRACCIONES DE PIÑA)
# ==============================================================================
@dataclass
class Biomass:
    key: str
    name: str
    source: str
    # Análisis elemental base seca (% p/p, sumando C+H+O+N+S+Ash = 100)
    C: float
    H: float
    O: float
    N: float
    S: float
    Ash: float
    # Análisis próximo (% base seca) y humedad operativa (% base húmeda)
    VM: float
    FC: float
    moisture_wb: float
    hhv_db: float       # MJ/kg base seca
    lhv_db: float       # MJ/kg base seca
    k_ash_pct: float    # % K2O aproximado en ceniza (riesgo escorificación)

    @property
    def x(self) -> float: return (self.H / MW["H"]) / (self.C / MW["C"])
    @property
    def y(self) -> float: return (self.O / MW["O"]) / (self.C / MW["C"])
    @property
    def z(self) -> float: return (self.N / MW["N"]) / (self.C / MW["C"])
    @property
    def M_daf(self) -> float:
        """Masa molar de 1 kmol de CH_x O_y N_z [kg/kmol]."""
        return MW["C"] + self.x * MW["H"] + self.y * MW["O"] + self.z * MW["N"]
    @property
    def M_db_per_kmolC(self) -> float:
        """kg de biomasa seca total (incl. ceniza y S) por kmol de C."""
        return 100.0 * MW["C"] / self.C
    @property
    def a_stoich(self) -> float:
        """Moles estequiométricos de O2 para combustión completa por mol de C."""
        return 1.0 + self.x / 4.0 - self.y / 2.0
    @property
    def w_mol(self) -> float:
        """Moles de H2O(l) por mol de C dada moisture_wb (% base húmeda)."""
        m = self.moisture_wb / 100.0
        return (m / (1.0 - m)) * self.M_db_per_kmolC / MW["H2O"]
    @property
    def hf_mol(self) -> float:
        """Entalpía de formación molar de CH_x O_y N_z [kJ/kmol C] desde LHV_db."""
        # En combustión completa: CHxOyNz + a_th O2 -> CO2 + (x/2) H2O(g) + (z/2) N2
        # LHV_mol = hf_biom - (hf_CO2 + (x/2)*hf_H2O_g)  =>  hf_biom = LHV_mol + hf_CO2 + (x/2)*hf_H2O_g
        lhv_mol_daf = self.lhv_db * 1000.0 * self.M_db_per_kmolC  # kJ / kmol C
        return lhv_mol_daf + HF_298["CO2"] + 0.5 * self.x * HF_298["H2O"]


def channiwala_hhv(C, H, O, N, S, Ash) -> float:
    """Correlación universal Channiwala & Parikh (2002) [MJ/kg base seca]."""
    return 0.3491 * C + 1.1783 * H + 0.1005 * S - 0.1034 * O - 0.0151 * N - 0.0211 * Ash


def lhv_from_hhv(hhv_db: float, H_db: float) -> float:
    """LHV base seca [MJ/kg] = HHV - 2.442 * 8.936 * (H/100)."""
    return hhv_db - 2.442 * 8.936 * (H_db / 100.0)


BIOMASS_DB: dict[str, Biomass] = {
    # --- BIOMASAS ORIGINALES DE LOS 4 DOCUMENTOS ---
    "Bagazo_Cana_M1": Biomass(
        key="Bagazo_Cana_M1", name="Bagazo de Caña (Doc 1: Pellegrini 2005)",
        source="Pellegrini & Oliveira Jr. (COBEM 2005) — CH1.61O0.70",
        C=46.60, H=6.30, O=43.50, N=0.20, S=0.05, Ash=3.35,
        VM=80.5, FC=16.15, moisture_wb=0.0, hhv_db=18.20, lhv_db=16.82, k_ash_pct=12.0,
    ),
    "Eucalipto_IPT_M1": Biomass(
        key="Eucalipto_IPT_M1", name="Chips de Eucalipto (Doc 1: IPT Tests 1–3)",
        source="Ushima (2004) / Pellegrini (2005)",
        C=49.50, H=6.00, O=43.50, N=0.30, S=0.05, Ash=0.65,
        VM=82.0, FC=17.35, moisture_wb=8.0, hhv_db=19.20, lhv_db=17.89, k_ash_pct=6.0,
    ),
    "Cuesco_Palma_M2": Biomass(
        key="Cuesco_Palma_M2", name="Cuesco de Palma de Aceite (Doc 2: Quintero 2020)",
        source="Quintero-Coronel et al. (Ing. Univ. PUJ 2020) — CH1.366O0.544N0.014",
        C=48.75, H=5.55, O=35.33, N=0.80, S=0.10, Ash=3.56,
        VM=76.82, FC=13.71, moisture_wb=5.91, hhv_db=19.69, lhv_db=18.48, k_ash_pct=8.5,
    ),
    "Tusa_Maiz_M3": Biomass(
        key="Tusa_Maiz_M3", name="Tusa de Maíz / Corn Cob (Doc 3: Trninić 2019)",
        source="Trninić et al. (Springer 2019, SINTEF/Belgrade)",
        C=47.61, H=6.27, O=43.89, N=0.55, S=0.23, Ash=1.45,
        VM=81.08, FC=17.47, moisture_wb=5.80, hhv_db=18.63, lhv_db=17.26, k_ash_pct=25.0,
    ),
    # --- SUSTITUCIÓN POR BIOMASA RESIDUAL DE PIÑA (Ananas comosus) ---
    "Pina_Torta_S502": Biomass(
        key="Pina_Torta_S502", name="Piña · Torta Prensada S-502 (Cáscara+Corazón+MF)",
        source="Tesis Doctoral Tabla 56 (LHV=16.50 MJ/kg bs, 35% TS -> presecado 12%) + Braga/Banerjee",
        C=45.20, H=5.85, O=43.35, N=0.85, S=0.15, Ash=4.60,
        VM=78.60, FC=16.80, moisture_wb=12.0, hhv_db=17.78, lhv_db=16.50, k_ash_pct=34.0,
    ),
    "Pina_Corona_S501": Biomass(
        key="Pina_Corona_S501", name="Piña · Corona 100% S-501 (Lit. COBEM 2025)",
        source="COBEM 2025 Pineapple Harvest Residues / da Silva Melo et al. (2022)",
        C=43.52, H=5.60, O=43.20, N=0.25, S=0.05, Ash=7.38,
        VM=83.80, FC=8.82, moisture_wb=12.0, hhv_db=16.47, lhv_db=15.25, k_ash_pct=38.0,
    ),
    "Pina_Hoja_Exp_PQI54": Biomass(
        key="Pina_Hoja_Exp_PQI54", name="Piña · Hoja/Corona Exp. TGA PQI-54 (Aire 10 °C/min)",
        source="Ensayo TGA/DTG/DTA PQI-54-220214 (4.50% ceniza db, -39% vs lit.) + DAF Ananas comosus",
        C=44.87, H=5.77, O=44.55, N=0.26, S=0.05, Ash=4.50,
        VM=64.35, FC=31.14, moisture_wb=12.0, hhv_db=17.76, lhv_db=16.50, k_ash_pct=38.0,
    ),
    "Pina_Mezcla_CHP": Biomass(
        key="Pina_Mezcla_CHP", name="Piña · Mezcla Biorrefinería CHP (65% S-502 + 35% S-501)",
        source="Balance másico integrado Escala B (biopro_sim v6.4, 3.0 t/h, presecado 12% wb)",
        C=44.61, H=5.76, O=43.30, N=0.64, S=0.12, Ash=5.57,
        VM=80.42, FC=14.01, moisture_wb=12.0, hhv_db=17.32, lhv_db=16.06, k_ash_pct=35.4,
    ),
}


def syngas_metrics(moles: dict[str, float], bm: Biomass, a_O2: float, T_gas: float) -> dict:
    """Calcula fracciones molares secas/húmedas, LHV (MJ/Nm3 y MJ/kg), rendimiento y η_CGE."""
    n_tot_wet = sum(moles.values())
    n_tot_dry = n_tot_wet - moles["H2O"]
    y_wet = {k: moles[k] / n_tot_wet * 100.0 for k in moles}
    y_dry = {k: (moles[k] / n_tot_dry * 100.0 if k != "H2O" else 0.0) for k in moles}

    # LHV gas seco [MJ/Nm3]
    lhv_nm3_dry = (
        (y_dry["CO"] / 100.0) * (LHV_GAS_MOL["CO"] / V_MOL_NM3)
        + (y_dry["H2"] / 100.0) * (LHV_GAS_MOL["H2"] / V_MOL_NM3)
        + (y_dry["CH4"] / 100.0) * (LHV_GAS_MOL["CH4"] / V_MOL_NM3)
    ) / 1000.0  # MJ/Nm3

    # LHV gas húmedo [MJ/Nm3] y [MJ/kg]
    lhv_mol_gas = (
        moles["CO"] * LHV_GAS_MOL["CO"]
        + moles["H2"] * LHV_GAS_MOL["H2"]
        + moles["CH4"] * LHV_GAS_MOL["CH4"]
    )  # kJ / kmol C biomasa
    mass_gas_wet = sum(moles[k] * MW[k] for k in moles)  # kg gas / kmol C
    mass_gas_dry = sum(moles[k] * MW[k] for k in moles if k != "H2O")
    lhv_mj_kg_wet = (lhv_mol_gas / 1000.0) / mass_gas_wet
    lhv_mj_kg_dry = (lhv_mol_gas / 1000.0) / mass_gas_dry

    # Rendimiento de gas seco [Nm3 / kg biomasa seca] y [Nm3 / kg biomasa húmeda]
    nm3_dry_per_kg_db = (n_tot_dry * V_MOL_NM3) / bm.M_db_per_kmolC
    m_wet_per_kmolC = bm.M_db_per_kmolC / (1.0 - bm.moisture_wb / 100.0)
    nm3_dry_per_kg_wb = (n_tot_dry * V_MOL_NM3) / m_wet_per_kmolC

    # Cold Gas Efficiency (base seca LHV_db)
    cge_pct = (nm3_dry_per_kg_db * lhv_nm3_dry / bm.lhv_db) * 100.0
    er = a_O2 / bm.a_stoich

    return {
        "T_K": round(T_gas, 2),
        "T_C": round(T_gas - 273.15, 2),
        "ER": round(er, 4),
        "a_O2": round(a_O2, 4),
        "y_dry_pct": {k: round(y_dry[k], 2) for k in ("CO", "H2", "CH4", "CO2", "N2")},
        "y_wet_pct": {k: round(y_wet[k], 2) for k in ("CO", "H2", "CH4", "CO2", "N2", "H2O")},
        "LHV_dry_MJ_Nm3": round(lhv_nm3_dry, 3),
        "LHV_wet_MJ_kg": round(lhv_mj_kg_wet, 3),
        "LHV_dry_MJ_kg": round(lhv_mj_kg_dry, 3),
        "Y_gas_Nm3_kg_db": round(nm3_dry_per_kg_db, 3),
        "Y_gas_Nm3_kg_wb": round(nm3_dry_per_kg_wb, 3),
        "CGE_pct": round(cge_pct, 2),
        "H2_CO_ratio": round(y_dry["H2"] / max(1e-6, y_dry["CO"]), 3),
        "moles_per_kmolC": {k: round(v, 5) for k, v in moles.items()},
    }


# ==============================================================================
# MODELO M1 — PELLEGRINI & DE OLIVEIRA JR. (COBEM 2005)
# Minimización de Gibbs (no estequiométrico) + Balance de Energía + Mod I & Mod II
# ==============================================================================
def solve_gibbs_fixed_T(
    A_C: float, A_H: float, A_O: float, A_N: float, T: float,
    use_pellegrini_dG: bool = True,
    fix_CH4_mol: float | None = None,
) -> dict[str, float]:
    """Minimiza G(n)/(R·T) = Σ n_j [ΔG°_f,j(T)/(RT) + ln(n_j / n_tot)] sujeto a
    balances elementales exactos de C, H, O, N (6 especies: CO, CO2, H2, H2O, CH4, N2)."""
    n_N2 = 0.5 * A_N
    dG_fn = dG_f_pellegrini if use_pellegrini_dG else dG_f_exact

    if fix_CH4_mol is not None:
        # Fock & Thomsen (Mod. I) o Li et al. (Mod. II): CH4 fijado fuera del equilibrio;
        # las otras 4 especies (CO, CO2, H2, H2O) se resuelven en equilibrio exacto WGS!
        n_CH4 = min(fix_CH4_mol, A_C * 0.99, A_H / 4.0 * 0.99)
        C_rem = max(1e-7, A_C - n_CH4)
        H_rem = max(1e-7, A_H - 4.0 * n_CH4)
        O_rem = max(1e-7, A_O)

        # Con C_rem, H_rem, O_rem y 4 especies (CO, CO2, H2, H2O), hay 1 grado de libertad: n_CO = u
        # n_CO2 = C_rem - u
        # n_H2O = O_rem - u - 2*(C_rem - u) = O_rem - 2*C_rem + u
        # n_H2  = 0.5*H_rem - n_H2O = 0.5*H_rem - O_rem + 2*C_rem - u
        u_lo = max(1e-9, 2.0 * C_rem - O_rem + 1e-9)
        u_hi = min(C_rem - 1e-9, 0.5 * H_rem - O_rem + 2.0 * C_rem - 1e-9)
        if u_lo >= u_hi:
            u = max(1e-7, min(C_rem - 1e-7, 0.5 * (u_lo + u_hi)))
        else:
            dG_wgs = (dG_fn("CO2", T) + dG_fn("H2", T)) - (dG_fn("CO", T) + dG_fn("H2O", T))
            K_wgs = math.exp(-dG_wgs / (R_GAS * T))

            def wgs_res(u_val):
                n_co = u_val
                n_co2 = C_rem - u_val
                n_h2o = O_rem - 2.0 * C_rem + u_val
                n_h2 = 0.5 * H_rem - n_h2o
                return math.log((n_co2 * n_h2) / (n_co * n_h2o)) - math.log(K_wgs)

            f_lo, f_hi = wgs_res(u_lo), wgs_res(u_hi)
            u = brentq(wgs_res, u_lo, u_hi, xtol=1e-11) if f_lo * f_hi < 0 else (u_lo if abs(f_lo) < abs(f_hi) else u_hi)

        n_co = max(1e-9, u)
        n_co2 = max(1e-9, C_rem - u)
        n_h2o = max(1e-9, O_rem - 2.0 * C_rem + u)
        n_h2 = max(1e-9, 0.5 * H_rem - n_h2o)
        return {"CO": n_co, "CO2": n_co2, "H2": n_h2, "H2O": n_h2o, "CH4": n_CH4, "N2": n_N2}

    # Equilibrio completo de 5 especies reactivas (CO, CO2, H2, H2O, CH4) + N2 inerte:
    # 2 grados de libertad: (n_CO, n_CH4) -> minimización convexa exacta de G(n)/(RT)!
    mu0 = {sp: dG_fn(sp, T) / (R_GAS * T) for sp in ("CO", "CO2", "H2", "H2O", "CH4", "N2")}

    def unpack(v):
        # Parametrización estrictamente factible en el politopo elemental
        # Sea n_CH4 = s_ch4 * min(A_C, A_H/4)
        # Luego u = n_CO dentro de [u_lo(n_CH4), u_hi(n_CH4)]
        sig = lambda z: 1.0 / (1.0 + math.exp(-np.clip(z, -30.0, 30.0)))
        c_max_ch4 = min(A_C, A_H / 4.0) * 0.999999
        # También se requiere que u_lo <= u_hi => 2*(A_C - n_CH4) - A_O <= min(A_C - n_CH4, 0.5*(A_H - 4*n_CH4) - A_O + 2*(A_C - n_CH4))
        # Segunda desigualdad: 0 <= 0.5*A_H - 2*n_CH4 (siempre cierta);
        # Primera: 2*(A_C - n_CH4) - A_O <= A_C - n_CH4  =>  n_CH4 >= A_C - A_O
        ch4_lo = max(1e-11, A_C - A_O + 1e-10)
        ch4_hi = max(ch4_lo + 1e-10, c_max_ch4)
        n_ch4 = ch4_lo + sig(v[0]) * (ch4_hi - ch4_lo)

        C_rem = A_C - n_ch4
        H_rem = A_H - 4.0 * n_ch4
        u_lo = max(1e-11, 2.0 * C_rem - A_O + 1e-11)
        u_hi = min(C_rem - 1e-11, 0.5 * H_rem - A_O + 2.0 * C_rem - 1e-11)
        if u_hi <= u_lo:
            n_co = max(1e-11, 0.5 * (u_lo + u_hi))
        else:
            n_co = u_lo + sig(v[1]) * (u_hi - u_lo)

        n_co2 = max(1e-12, C_rem - n_co)
        n_h2o = max(1e-12, A_O - 2.0 * C_rem + n_co)
        n_h2 = max(1e-12, 0.5 * H_rem - n_h2o)
        return n_co, n_co2, n_h2, n_h2o, n_ch4

    def gibbs_obj(v):
        n_co, n_co2, n_h2, n_h2o, n_ch4 = unpack(v)
        n_tot = n_co + n_co2 + n_h2 + n_h2o + n_ch4 + n_N2
        return (
            n_co * (mu0["CO"] + math.log(n_co / n_tot))
            + n_co2 * (mu0["CO2"] + math.log(n_co2 / n_tot))
            + n_h2 * (mu0["H2"] + math.log(n_h2 / n_tot))
            + n_h2o * (mu0["H2O"] + math.log(n_h2o / n_tot))
            + n_ch4 * (mu0["CH4"] + math.log(n_ch4 / n_tot))
            + n_N2 * (mu0["N2"] + math.log(max(1e-15, n_N2) / n_tot))
        )

    res = minimize(gibbs_obj, x0=np.array([-5.0, 0.5]), method="Nelder-Mead", options={"xatol": 1e-9, "fatol": 1e-11, "maxiter": 800})
    n_co, n_co2, n_h2, n_h2o, n_ch4 = unpack(res.x)
    return {"CO": n_co, "CO2": n_co2, "H2": n_h2, "H2O": n_h2o, "CH4": n_ch4, "N2": n_N2}


def run_model_M1_pellegrini(
    bm: Biomass,
    er: float,
    mode: str = "pure",     # "pure" | "mod1_fock" | "mod2_li"
    T_air: float = 298.15,
    heat_loss_frac: float = 0.02,
    ch4_target_dry_pct: float = 2.0,
    unconverted_C_frac: float = 0.03,
    steam_to_biomass_mass: float = 0.0,
    T_steam: float = 473.15,
) -> dict:
    """Recrea M1 (Pellegrini & Oliveira Jr., COBEM 2005):
    Resuelve simultáneamente equilibrio de Gibbs y balance de energía para hallar T_gasif."""
    a_O2 = er * bm.a_stoich
    w = bm.w_mol
    n_steam = steam_to_biomass_mass * bm.M_db_per_kmolC / MW["H2O"]

    A_C_init = 1.0
    A_H_init = bm.x + 2.0 * (w + n_steam)
    A_O = bm.y + w + n_steam + 2.0 * a_O2
    A_N = bm.z + 2.0 * 3.76 * a_O2

    # Ajuste no-equilibrio según variante
    c_unconv = 0.0
    fix_ch4 = None
    if mode == "mod1_fock":
        c_unconv = unconverted_C_frac
        # Estimación iterativa de n_CH4 para que y_CH4_dry ≈ ch4_target_dry_pct
        A_C = A_C_init * (1.0 - c_unconv)
        n_dry_est = A_C + 0.5 * bm.x + 0.5 * A_N
        fix_ch4 = (ch4_target_dry_pct / 100.0) * n_dry_est
    elif mode == "mod2_li":
        # Correlaciones empíricas Li et al. (2004), Eqs. (18–23) de Doc 1
        beta_ch4 = 0.11 * (1.0 - er)
        beta_C_conv = 0.25 + 0.75 * math.exp(-0.23 * er)  # fracción de C que reacciona en gas
        # Nota: en Li et al., beta_C es C enviado a gas; C sin convertir = 1 - beta_C_conv
        c_unconv = max(0.0, 1.0 - beta_C_conv)
        A_C = A_C_init * (1.0 - c_unconv)
        fix_ch4 = beta_ch4 * A_C_init
    else:
        A_C = A_C_init

    # Entalpía de entrada [kJ / kmol C]
    H_in = (
        bm.hf_mol
        + w * HF_298["H2O_l"]
        + n_steam * h_abs("H2O", T_steam)
        + a_O2 * (delta_h_sens("O2", T_air) + 3.76 * delta_h_sens("N2", T_air))
    )
    # Pérdida de calor como fracción del LHV de la biomasa
    Q_loss = heat_loss_frac * (bm.lhv_db * 1000.0 * bm.M_db_per_kmolC)

    def energy_residual(T: float) -> float:
        moles = solve_gibbs_fixed_T(A_C, A_H_init, A_O, A_N, T, use_pellegrini_dG=True, fix_CH4_mol=fix_ch4)
        H_out = sum(moles[sp] * h_abs(sp, T) for sp in moles) + c_unconv * delta_h_sens("C_s", T)
        return (H_out + Q_loss) - H_in

    T_lo, T_hi = 620.0, 2200.0
    f_lo, f_hi = energy_residual(T_lo), energy_residual(T_hi)
    if f_lo * f_hi < 0:
        T_eq = brentq(energy_residual, T_lo, T_hi, xtol=0.05)
    else:
        T_eq = T_lo if abs(f_lo) < abs(f_hi) else T_hi

    moles = solve_gibbs_fixed_T(A_C, A_H_init, A_O, A_N, T_eq, use_pellegrini_dG=True, fix_CH4_mol=fix_ch4)
    # Refinar fix_ch4 en mod1_fock para clavar exactamente ch4_target_dry_pct
    if mode == "mod1_fock":
        n_dry = sum(moles[k] for k in moles if k != "H2O")
        fix_ch4 = (ch4_target_dry_pct / 100.0) * n_dry
        if energy_residual(T_lo) * energy_residual(T_hi) < 0:
            T_eq = brentq(energy_residual, T_lo, T_hi, xtol=0.05)
        moles = solve_gibbs_fixed_T(A_C, A_H_init, A_O, A_N, T_eq, use_pellegrini_dG=True, fix_CH4_mol=fix_ch4)

    out = syngas_metrics(moles, bm, a_O2, T_eq)
    out["mode"] = mode
    out["unconverted_C_pct"] = round(c_unconv * 100.0, 2)
    return out


# ==============================================================================
# MODELO M2 — QUINTERO-CORONEL, ESPINEL-BLANCO & FLÓREZ-SOLANO (ING. UNIV. 2020)
# Equilibrio estequiométrico a temperatura de salida T conocida -> despeja a (ER)
# ==============================================================================
def run_model_M2_quintero(
    bm: Biomass,
    T_K: float,
    heat_loss_frac: float = 0.0,
) -> dict:
    """Recrea M2 (Quintero-Coronel et al., 2020):
    Dada la temperatura de productos T_K, resuelve simultáneamente:
      (8)  x2 + x3 + x5 = 1
      (9)  2*x1 + 2*x4 + 4*x5 = x + 2*w
      (10) x2 + 2*x3 + x4 = y + w + 2*a
      (15) K13(T) = (x5 * n_tot) / x1^2     [C + 2 H2 <-> CH4, 1 atm]
      (16) K14(T) = (x1 * x3) / (x2 * x4)   [CO + H2O <-> CO2 + H2]
      (18) Balance de energía 1ª Ley -> determina aire a y ER = a / a_stoich.
    Nota de auditoría: corregimos la errata S°(O2)=130.68 de la Tabla 5 del paper
    usando S°(O2)=205.03 kJ/(kmol·K), y aplicamos g°(C_s) en K13."""
    w = bm.w_mol
    x, y, z = bm.x, bm.y, bm.z

    # Constantes de equilibrio a T_K (1 atm)
    dG_13 = g_abs("CH4", T_K) - g_abs("C_s", T_K) - 2.0 * g_abs("H2", T_K)
    dG_14 = (g_abs("CO2", T_K) + g_abs("H2", T_K)) - (g_abs("CO", T_K) + g_abs("H2O", T_K))
    K13 = math.exp(-dG_13 / (R_GAS * T_K))
    K14 = math.exp(-dG_14 / (R_GAS * T_K))

    Q_loss = heat_loss_frac * (bm.lhv_db * 1000.0 * bm.M_db_per_kmolC)
    H_reag_base = bm.hf_mol + w * HF_298["H2O_l"]

    def solve_for_air(a_O2: float) -> tuple[dict[str, float], float]:
        # Usa el solver de equilibrio exacto con ΔG°_f exacto (matemáticamente idéntico a K13+K14!)
        A_C = 1.0
        A_H = x + 2.0 * w
        A_O = y + w + 2.0 * a_O2
        A_N = z + 2.0 * 3.76 * a_O2
        moles = solve_gibbs_fixed_T(A_C, A_H, A_O, A_N, T_K, use_pellegrini_dG=False)
        H_prod = sum(moles[sp] * h_abs(sp, T_K) for sp in moles)
        return moles, (H_prod + Q_loss) - H_reag_base

    # Despejar a_O2 > 0 que cierra el balance de energía a T_K
    a_lo = max(0.05, 0.08 * bm.a_stoich)
    a_hi = 0.98 * bm.a_stoich
    _, r_lo = solve_for_air(a_lo)
    _, r_hi = solve_for_air(a_hi)
    if r_lo * r_hi < 0:
        a_sol = brentq(lambda a: solve_for_air(a)[1], a_lo, a_hi, xtol=1e-5)
    else:
        a_sol = a_lo if abs(r_lo) < abs(r_hi) else a_hi

    moles, _ = solve_for_air(a_sol)
    out = syngas_metrics(moles, bm, a_sol, T_K)
    # También reportar LHV con la fórmula empírica Eq. (26) de Quintero-Coronel
    yd = out["y_dry_pct"]
    lhv_eq26 = (30.0 * yd["CO"] + 25.7 * yd["H2"] + 85.4 * yd["CH4"]) * 4.2 / 1000.0
    out["LHV_eq26_MJ_Nm3"] = round(lhv_eq26, 3)
    out["K13"] = round(K13, 6)
    out["K14"] = round(K14, 4)
    return out


# ==============================================================================
# MODELO M3 — TRNINIĆ, TODOROVIĆ, JOVOVIĆ, SKREIBERG ET AL. (SPRINGER 2019)
# Gasificador Downdraft Multi-Etapa + Precalentamiento Aire/Vapor + Motor ICE CHP
# ==============================================================================
def trninic_pyrolysis_yields(T_pyr_C: float = 450.0) -> dict[str, float]:
    """Correlaciones empíricas de pirólisis de Trninić et al. (2019), Eqs. (6–12) [% daf],
    normalizadas para garantizar conservación exacta de masa Ycc + YT + YG = 100%."""
    T = T_pyr_C
    Ycc_raw = 7.97e-5 * T**2 - 0.125 * T + 68.87
    YT_raw  = -1.38e-4 * T**2 + 0.12 * T + 12.64
    YG_raw  = 1.12e-4 * T**2 - 0.058 * T + 30.77
    tot = Ycc_raw + YT_raw + YG_raw
    return {
        "Ycc_pct": round(Ycc_raw / tot * 100.0, 2),
        "YT_pct":  round(YT_raw / tot * 100.0, 2),
        "YG_pct":  round(YG_raw / tot * 100.0, 2),
    }


def run_model_M3_trninic_chp(
    bm: Biomass,
    target_We_kW: float = 115.0,
    config_id: int = 1,            # 1: Aire 25 °C | 2: Aire 400 °C | 3: Aire+Vapor 400 °C
    T_pyr_C: float = 450.0,
    T_gasif_C: float = 950.0,
    T_exit_gasif_C: float = 500.0,
    char_leave_frac_of_pyr: float = 0.05,
    tar_leave_frac_of_pyr: float = 0.05,
    ch4_dry_pct: float = 3.0,
    eta_el_ice: float = 0.358,     # Jenbacher JMS 208 GS-B.L (Doc 3, pág. 8)
    eta_th_ice: float = 0.419,     # Agua/aceite + radiación recuperable motor
    steam_ratio_kg_per_kg_db: float = 0.0437,  # 10 kg/h / 229 kg/h en Config #3 de Trninić
    heat_loss_gasif_frac: float = 0.02,
) -> dict:
    """Recrea el sistema completo Gasificador Downdraft + Recuperadores + Motor ICE CHP
    de Trninić et al. (2019) para cualquier biomasa y potencia eléctrica objetivo."""
    pyr = trninic_pyrolysis_yields(T_pyr_C)
    T_air_K = 298.15 if config_id == 1 else 673.15       # 25 °C o 400 °C
    use_steam = (config_id == 3)
    s_bm = steam_ratio_kg_per_kg_db if use_steam else 0.0
    T_steam_K = 673.15 if use_steam else 298.15

    # Fracción de carbono que sale como char + tar sin gasificar (5% del char/tar de pirólisis)
    # Char ~ 85% C, Tar ~ 60% C
    daf_frac = (100.0 - bm.Ash) / 100.0
    char_out_kg_per_kg_db = daf_frac * (pyr["Ycc_pct"] / 100.0) * char_leave_frac_of_pyr
    tar_out_kg_per_kg_db  = daf_frac * (pyr["YT_pct"] / 100.0) * tar_leave_frac_of_pyr
    c_loss_frac = min(0.15, (0.85 * char_out_kg_per_kg_db + 0.60 * tar_out_kg_per_kg_db) / (bm.C / 100.0))

    # Resolver ER tal que el balance global del gasificador cierre con gas saliendo a T_exit_gasif_C (500 °C)
    # y equilibrio químico congelado en la zona de reducción a T_gasif_C (950 °C), tal como modela Trninić (2019) p. 161 & 167.
    T_eq_K = T_gasif_C + 273.15
    T_exit_K = T_exit_gasif_C + 273.15
    w = bm.w_mol
    n_steam = s_bm * bm.M_db_per_kmolC / MW["H2O"]
    A_C = 1.0 * (1.0 - c_loss_frac)
    A_H = bm.x + 2.0 * (w + n_steam)
    Q_loss = heat_loss_gasif_frac * (bm.lhv_db * 1000.0 * bm.M_db_per_kmolC)

    def eval_at_er(er_val: float):
        a_O2 = er_val * bm.a_stoich
        A_O = bm.y + w + n_steam + 2.0 * a_O2
        A_N = bm.z + 2.0 * 3.76 * a_O2
        n_dry_est = A_C + 0.5 * bm.x + 0.5 * A_N
        fix_ch4 = (ch4_dry_pct / 100.0) * n_dry_est
        moles = solve_gibbs_fixed_T(A_C, A_H, A_O, A_N, T_eq_K, use_pellegrini_dG=False, fix_CH4_mol=fix_ch4)
        # 1 iteración de ajuste exacto de CH4
        n_dry = sum(moles[k] for k in moles if k != "H2O")
        fix_ch4 = (ch4_dry_pct / 100.0) * n_dry
        moles = solve_gibbs_fixed_T(A_C, A_H, A_O, A_N, T_eq_K, use_pellegrini_dG=False, fix_CH4_mol=fix_ch4)

        H_in = (
            bm.hf_mol
            + w * HF_298["H2O_l"]
            + n_steam * h_abs("H2O", T_steam_K)
            + a_O2 * (delta_h_sens("O2", T_air_K) + 3.76 * delta_h_sens("N2", T_air_K))
        )
        # En un gasificador downdraft, el gas caliente de reducción (950 °C) cede calor internamente
        # a las zonas de pirólisis/secado y abandona el reactor a T_exit = 500 °C (773.15 K).
        H_out = sum(moles[sp] * h_abs(sp, T_exit_K) for sp in moles) + c_loss_frac * delta_h_sens("C_s", T_exit_K)
        return moles, a_O2, (H_out + Q_loss) - H_in

    er_lo, er_hi = 0.10, 0.50
    _, _, r_lo = eval_at_er(er_lo)
    _, _, r_hi = eval_at_er(er_hi)
    er_sol = brentq(lambda e: eval_at_er(e)[2], er_lo, er_hi, xtol=1e-5) if r_lo * r_hi < 0 else 0.25
    moles, a_O2, _ = eval_at_er(er_sol)
    sg = syngas_metrics(moles, bm, a_O2, T_eq_K)

    # Escalamiento del flujo de biomasa seca [kg/h] para entregar exactamente target_We_kW en el motor ICE
    # W_e [kW] = eta_el_ice * V_gas_dry [Nm3/s] * LHV_dry [kJ/Nm3]
    Q_pgas_req_kW = target_We_kW / eta_el_ice
    V_gas_dry_Nm3_h = (Q_pgas_req_kW * 3600.0) / (sg["LHV_dry_MJ_Nm3"] * 1000.0)
    m_bm_db_kg_h = V_gas_dry_Nm3_h / sg["Y_gas_Nm3_kg_db"]
    m_bm_wb_kg_h = m_bm_db_kg_h / (1.0 - bm.moisture_wb / 100.0)
    kmolC_s = (m_bm_db_kg_h / 3600.0) / bm.M_db_per_kmolC

    Q_biomass_kW = (m_bm_db_kg_h / 3600.0) * (bm.lhv_db * 1000.0)
    V_air_Nm3_h = (a_O2 * 4.76) * (kmolC_s * 3600.0) * V_MOL_NM3
    m_steam_kg_h = s_bm * m_bm_db_kg_h

    # --- Balances térmicos de recuperación (Trninić Sección 4.3 & 5) ---
    # 1) Calor disponible al enfriar syngas crudo de T_exit_gasif_C (500 °C) a 150 °C (423.15 K)
    T_sg_in, T_sg_out = T_exit_gasif_C + 273.15, 423.15
    Q_sg_cool_tot_kW = kmolC_s * sum(moles[sp] * delta_h_sens(sp, T_sg_in, T_sg_out) for sp in moles)

    # 2) Demanda interna de precalentamiento de aire (25 -> 400 °C) y generación de vapor (25 -> 400 °C)
    Q_air_ph_kW = kmolC_s * a_O2 * (delta_h_sens("O2", T_air_K) + 3.76 * delta_h_sens("N2", T_air_K)) if config_id >= 2 else 0.0
    Q_steam_gen_kW = kmolC_s * n_steam * (h_abs("H2O", T_steam_K) - HF_298["H2O_l"]) if use_steam else 0.0
    Q_HB1_kW = max(0.0, Q_sg_cool_tot_kW - Q_air_ph_kW - Q_steam_gen_kW)

    # 3) Motor ICE: calor recuperado de camisa/aceite + escape (500 -> 180 °C en motor, luego HB2 180 -> 85 °C)
    # En Trninić: W_th_ICE ≈ 0.343 * Q_pgas (camisa+aceite+1ra etapa) + Q_HB2 (escapes 180->85 °C)
    # Calculamos estequiometría exacta de combustión en el motor (λ_ICE = 1.4 exceso de aire)
    lam_ice = 1.40
    n_O2_comb = 0.5 * moles["CO"] + 0.5 * moles["H2"] + 2.0 * moles["CH4"]
    n_exh = {
        "CO2": moles["CO2"] + moles["CO"] + moles["CH4"],
        "H2O": moles["H2"] + 2.0 * moles["CH4"],  # syngas seco entra a 25 °C
        "N2":  moles["N2"] + 3.76 * lam_ice * n_O2_comb,
        "O2":  (lam_ice - 1.0) * n_O2_comb,
    }
    Q_HB2_kW = kmolC_s * sum(n_exh[sp] * delta_h_sens(sp, 453.15, 358.15) for sp in n_exh)  # 180 -> 85 °C
    Q_ICE_jacket_exh_kW = eta_th_ice * Q_pgas_req_kW - Q_HB2_kW
    Q_DH_net_kW = Q_ICE_jacket_exh_kW + Q_HB1_kW + Q_HB2_kW
    Q_th_total_rec_kW = Q_DH_net_kW + Q_air_ph_kW + Q_steam_gen_kW

    # Eficiencias globales (Eqs. 15–18 de Trninić)
    eta_cge = (Q_pgas_req_kW / Q_biomass_kW) * 100.0
    eta_e   = (target_We_kW / Q_biomass_kW) * 100.0
    eta_t   = (Q_DH_net_kW / Q_biomass_kW) * 100.0
    eta_chp = ((target_We_kW + Q_DH_net_kW) / Q_biomass_kW) * 100.0

    # Balance integrado de presecado para biomasa húmeda de piña (35% TS = 65% wb -> 12% wb, y 27% TS = 73% wb -> 12% wb)
    def drying_closure(m_init_wb: float, eta_dryer: float = 0.75) -> dict:
        w_init = m_init_wb / (1.0 - m_init_wb)
        w_fin = (bm.moisture_wb / 100.0) / (1.0 - bm.moisture_wb / 100.0)
        h2o_evap_kg_h = max(0.0, (w_init - w_fin) * m_bm_db_kg_h)
        q_dry_req_kW = (h2o_evap_kg_h * 2450.0 / 3600.0) / eta_dryer
        q_surplus_kW = Q_DH_net_kW - q_dry_req_kW
        return {
            "moisture_init_pct": round(m_init_wb * 100.0, 1),
            "H2O_evap_kg_h": round(h2o_evap_kg_h, 1),
            "Q_dry_req_kW": round(q_dry_req_kW, 1),
            "Q_surplus_process_kW": round(q_surplus_kW, 1),
            "self_sufficient_drying": q_surplus_kW >= 0.0,
        }

    return {
        "config_id": config_id,
        "config_label": {1: "#1 Aire 25 °C", 2: "#2 Aire 400 °C", 3: "#3 Aire+Vapor 400 °C"}[config_id],
        "biomass": bm.key,
        "pyrolysis_yields": pyr,
        "syngas": sg,
        "m_bm_db_kg_h": round(m_bm_db_kg_h, 2),
        "m_bm_wb_kg_h": round(m_bm_wb_kg_h, 2),
        "V_air_Nm3_h": round(V_air_Nm3_h, 2),
        "m_steam_kg_h": round(m_steam_kg_h, 2),
        "V_gas_dry_Nm3_h": round(V_gas_dry_Nm3_h, 2),
        "ash_kg_h": round(m_bm_db_kg_h * bm.Ash / 100.0, 2),
        "char_out_kg_h": round(m_bm_db_kg_h * char_out_kg_per_kg_db, 2),
        "tar_out_kg_h": round(m_bm_db_kg_h * tar_out_kg_per_kg_db, 2),
        "Q_biomass_kW": round(Q_biomass_kW, 2),
        "W_e_kW": round(target_We_kW, 2),
        "Q_ICE_kW": round(Q_ICE_jacket_exh_kW, 2),
        "Q_HB1_kW": round(Q_HB1_kW, 2),
        "Q_HB2_kW": round(Q_HB2_kW, 2),
        "Q_air_ph_kW": round(Q_air_ph_kW, 2),
        "Q_steam_gen_kW": round(Q_steam_gen_kW, 2),
        "Q_DH_net_kW": round(Q_DH_net_kW, 2),
        "Q_th_total_rec_kW": round(Q_th_total_rec_kW, 2),
        "eta_cge_pct": round(eta_cge, 2),
        "eta_e_pct": round(eta_e, 2),
        "eta_t_pct": round(eta_t, 2),
        "eta_chp_pct": round(eta_chp, 2),
        "spec_bm_kg_db_per_kWh": round(m_bm_db_kg_h / target_We_kW, 3),
        "drying_from_65pct_35TS": drying_closure(0.65),
        "drying_from_73pct_raw": drying_closure(0.73),
    }


# ==============================================================================
# MODELO M4 — ARENAS CASTELLANOS (TESIS 407, PUJ 2010) ADAPTADO A ZNI BAJO ATRATO
# Dimensionamiento comercial downdraft, balance diario biomasa y VPN 10 años
# ==============================================================================
def run_model_M4_arenas_zni(
    chp_ref: dict,
    bm: Biomass,
    elec_demand_MWh_yr: float = 352.0,     # Exacto de nuestra DES-Opt S1–S6 (Punto Codo!)
    op_days_yr: int = 265,
    op_hours_day: float = 16.0,            # Operación activa diurna+vespertina (06:00-22:00)
    zni_tariff_cop_kwh: float = 1400.0,    # Tarifa diésel ZNI Bajo Atrato (Tesis)
    grid_tariff_cop_kwh: float = 650.0,    # Referencia red rural interconectada 2026
    discount_rate: float = 0.15,           # WACC 15% Tesis
    ipc_rate: float = 0.053,               # IPC proyección (Tabla 31 Tesis 407)
    horizon_yr: int = 10,
    trm_cop_usd: float = 4150.0,
) -> dict:
    """Recrea la metodología de diseño y evaluación financiera de Arenas Castellanos (Tesis 407)
    escalada de finca cafetera (20 kWe, red interconectada) a la Biorrefinería de Piña ZNI
    Bajo Atrato (115 kWe nominal, 352 MWh/año, biomasa propia S-501 + S-502)."""
    # 1) Balance de disponibilidad de biomasa de piña en Escala B (23,192.5 kg/lote, 265 lotes/año)
    #    - S-502 Torta prensada (35% TS): 5,531 kg/lote húmedos @ 35% TS = 1,936 kg MS/lote (513 t MS/año)
    #      o @ 27% TS (73% H2O) = 1,493 kg MS/lote (395.7 t MS/año)
    #    - S-501 Coronas frescas: 3,479 kg/lote @ 25% TS = 870 kg MS/lote (230.5 t MS/año)
    avail_s502_db_kg_day = 1936.0
    avail_s501_db_kg_day = 870.0
    avail_total_db_kg_day = avail_s502_db_kg_day + avail_s501_db_kg_day  # 2,806 kg MS/día operativo

    # 2) Consumo específico del bloque CHP (de M3) y demanda diaria
    kwh_day = (elec_demand_MWh_yr * 1000.0) / op_days_yr  # ~1,328 kWh/día operativo
    avg_load_kW = kwh_day / op_hours_day                  # ~83.0 kWe promedio (pico 109.3 <= 115 kWe)
    spec_kg_kwh = chp_ref["spec_bm_kg_db_per_kWh"]        # ~0.77–0.85 kg MS/kWh
    req_bm_db_kg_day = kwh_day * spec_kg_kwh
    req_bm_db_t_yr = req_bm_db_kg_day * op_days_yr / 1000.0

    # 3) Índice de riesgo de escorificación por álcalis (K2O en ceniza * Ash%)
    #    Alkali Index AI [kg K2O / GJ] = (Ash%/100) * (K2O_in_ash%/100) * 1000 / HHV_db
    #    Umbral literatura (Miles et al. / NREL): AI < 0.17 seguro; 0.17–0.34 probable; > 0.34 severo
    alkali_index = (bm.Ash / 100.0) * (bm.k_ash_pct / 100.0) * 1000.0 / bm.hhv_db
    slagging_risk = "BAJO" if alkali_index < 0.17 else ("MODERADO" if alkali_index < 0.34 else "ALTO (requiere parrilla móvil/T<900 °C o co-gasificación)")

    # 4) Escalamiento CAPEX de las dos tecnologías de Tesis 407 (Ankur FGB vs CPC Biomax) a 115 kWe + presecador
    #    Ankur FGB-20: $19,000 USD @ 20 kWe -> escala Guthrie n=0.65 a 115 kWe (~$59k gasif + $65k motor/gen + $55k limpieza/presecador)
    #    En Tesis Doctoral Tabla 75: Bloque Gasificación Downdraft + Motor CHP 115 kWe = $620k USD instalados (con Lang / llave en mano)
    techs = [
        {"name": "Ankur FGB-120 + Motor Gas 115 kWe (Escala Tesis 407)", "capex_usd": 310000.0, "om_frac": 0.06, "spec_factor": 1.05},
        {"name": "CPC Biomax-125 Automatizado + Presecador (Llave en mano)", "capex_usd": 520000.0, "om_frac": 0.05, "spec_factor": 0.96},
        {"name": "Bloque CHP Tesis Doctoral (Tabla 75: $620k USD C_eq)", "capex_usd": 620000.0, "om_frac": 0.06, "spec_factor": 1.00},
    ]

    fin_scenarios = []
    for t in techs:
        capex_cop = t["capex_usd"] * trm_cop_usd
        om_yr0 = capex_cop * t["om_frac"]
        bm_cost_yr0 = 0.0  # Residuo propio en planta (vs 87 COP/kg en Tesis 407!)

        for scen_lbl, tariff, tax_ex, subsidy in [
            ("ZNI Bajo Atrato (1,400 COP/kWh · Ley 1715 exento · 0% subsidio)", zni_tariff_cop_kwh, True, 0.0),
            ("ZNI Bajo Atrato + 30% FAZNI (análoga Esc. 2 Tesis 407)", zni_tariff_cop_kwh, True, 0.30),
            ("Red Rural Interconectada (650 COP/kWh · 0% subsidio)", grid_tariff_cop_kwh, True, 0.0),
        ]:
            inv = capex_cop * (1.0 - subsidy) * (1.0 if tax_ex else 1.15)
            # Flujo de ahorro neto vs compra de energía/diésel durante 10 años con IPC
            npv_savings = -inv
            npv_cost_chp = inv
            npv_cost_ref = 0.0
            total_kwh_disc = 0.0
            for yr in range(1, horizon_yr + 1):
                infl = (1.0 + ipc_rate) ** (yr - 1)
                disc = (1.0 + discount_rate) ** yr
                c_ref = elec_demand_MWh_yr * 1000.0 * tariff * infl
                # Incluye 10% respaldo diésel ZNI como en Tabla 56 de Tesis
                c_chp = (om_yr0 + bm_cost_yr0 + 0.10 * c_ref) * (1.0 if yr == 1 else infl)
                # Ajuste correcto: O&M escala con infl, respaldo 10% ya tiene infl
                c_chp = (om_yr0 + bm_cost_yr0) * infl + 0.10 * c_ref
                npv_savings += (c_ref - c_chp) / disc
                npv_cost_chp += c_chp / disc
                npv_cost_ref += c_ref / disc
                total_kwh_disc += (elec_demand_MWh_yr * 1000.0) / disc
            lcoe = npv_cost_chp / total_kwh_disc
            payback = inv / max(1.0, (elec_demand_MWh_yr * 1000.0 * tariff * 0.90 - om_yr0))
            fin_scenarios.append({
                "tech": t["name"],
                "scenario": scen_lbl,
                "capex_MM_COP": round(inv / 1e6, 1),
                "NPV_savings_MM_COP": round(npv_savings / 1e6, 1),
                "LCOE_COP_kWh": round(lcoe, 1),
                "simple_payback_yr": round(payback, 2),
                "viable": npv_savings > 0,
            })

    return {
        "biomass": bm.key,
        "elec_demand_MWh_yr": elec_demand_MWh_yr,
        "kwh_per_op_day": round(kwh_day, 1),
        "avg_load_kW": round(avg_load_kW, 1),
        "req_bm_db_kg_day": round(req_bm_db_kg_day, 1),
        "req_bm_db_t_yr": round(req_bm_db_t_yr, 1),
        "avail_s502_db_kg_day": avail_s502_db_kg_day,
        "avail_s501_db_kg_day": avail_s501_db_kg_day,
        "avail_total_db_kg_day": avail_total_db_kg_day,
        "biomass_surplus_pct_total": round((avail_total_db_kg_day - req_bm_db_kg_day) / req_bm_db_kg_day * 100.0, 1),
        "biomass_coverage_s501_only_pct": round(avail_s501_db_kg_day / req_bm_db_kg_day * 100.0, 1),
        "alkali_index_kg_K2O_GJ": round(alkali_index, 3),
        "slagging_risk": slagging_risk,
        "financial_scenarios": fin_scenarios,
    }


# ==============================================================================
# 2. EJECUCIÓN COMPLETA: VALIDACIÓN ORIGINALES + RECREACIÓN PARA PIÑA
# ==============================================================================
if __name__ == "__main__":
    print("=== 1. VALIDACIÓN CONTRA LOS 4 DOCUMENTOS ORIGINALES ===")

    # Validación M1: Pellegrini (2005) — IPT Test 1 Eucalipto (19.3 kg/h @ 8% M, 33.1 kg/h aire -> ER ≈ 0.305)
    bm_euc = BIOMASS_DB["Eucalipto_IPT_M1"]
    m1_val_pure = run_model_M1_pellegrini(bm_euc, er=0.305, mode="pure", heat_loss_frac=0.04)
    m1_val_mod1 = run_model_M1_pellegrini(bm_euc, er=0.305, mode="mod1_fock", heat_loss_frac=0.04, ch4_target_dry_pct=2.0, unconverted_C_frac=0.064)
    print(f"  [M1 Val IPT Test 1 Pure]  CO={m1_val_pure['y_dry_pct']['CO']}% (ref 24.8), H2={m1_val_pure['y_dry_pct']['H2']}% (ref 23.1), LHV={m1_val_pure['LHV_wet_MJ_kg']} MJ/kg (ref 5.5)")
    print(f"  [M1 Val IPT Test 1 Mod1]  CO={m1_val_mod1['y_dry_pct']['CO']}% (ref 21.2/exp 21.7), H2={m1_val_mod1['y_dry_pct']['H2']}% (ref 16.0/exp 17.1), CH4={m1_val_mod1['y_dry_pct']['CH4']}% (exp 2.0)")

    # Validación M2: Quintero-Coronel (2020) — Cuesco de Palma a T = 1073 K y 1200 K
    bm_palm = BIOMASS_DB["Cuesco_Palma_M2"]
    m2_val_1073 = run_model_M2_quintero(bm_palm, T_K=1073.15)
    m2_val_1200 = run_model_M2_quintero(bm_palm, T_K=1200.0)
    print(f"  [M2 Val Palma 1073 K]     ER={m2_val_1073['ER']}, CO={m2_val_1073['y_dry_pct']['CO']}%, H2={m2_val_1073['y_dry_pct']['H2']}%, CO2={m2_val_1073['y_dry_pct']['CO2']}%, LHV={m2_val_1073['LHV_dry_MJ_Nm3']} MJ/Nm3")
    print(f"  [M2 Val Palma 1200 K]     ER={m2_val_1200['ER']}, CO={m2_val_1200['y_dry_pct']['CO']}%, H2={m2_val_1200['y_dry_pct']['H2']}%, LHV={m2_val_1200['LHV_dry_MJ_Nm3']} MJ/Nm3")

    # Validación M3: Trninić et al. (2019) — Corn Cob 330 kWe (Configs #1, #2, #3)
    bm_corn = BIOMASS_DB["Tusa_Maiz_M3"]
    m3_val_c1 = run_model_M3_trninic_chp(bm_corn, target_We_kW=329.7, config_id=1)
    m3_val_c2 = run_model_M3_trninic_chp(bm_corn, target_We_kW=330.4, config_id=2)
    m3_val_c3 = run_model_M3_trninic_chp(bm_corn, target_We_kW=330.5, config_id=3)
    print(f"  [M3 Val Corn #1 330 kWe]  bm={m3_val_c1['m_bm_db_kg_h']} kg/h (ref 239), LHV={m3_val_c1['syngas']['LHV_dry_MJ_Nm3']} (ref 6.39), CGE={m3_val_c1['eta_cge_pct']}% (ref 85.35), CHP={m3_val_c1['eta_chp_pct']}% (ref 67.86)")
    print(f"  [M3 Val Corn #2 400°C]    bm={m3_val_c2['m_bm_db_kg_h']} kg/h (ref 222), LHV={m3_val_c2['syngas']['LHV_dry_MJ_Nm3']} (ref 6.97), CGE={m3_val_c2['eta_cge_pct']}% (ref 86.89), CHP={m3_val_c2['eta_chp_pct']}% (ref 68.76)")
    print(f"  [M3 Val Corn #3 St+Air]   bm={m3_val_c3['m_bm_db_kg_h']} kg/h (ref 229), LHV={m3_val_c3['syngas']['LHV_dry_MJ_Nm3']} (ref 6.87), CGE={m3_val_c3['eta_cge_pct']}% (ref 88.20), CHP={m3_val_c3['eta_chp_pct']}% (ref 68.32)")

    print("\n=== 2. ADAPTACIÓN COMPLETA A BIOMASA DE PIÑA (Ananas comosus) ===")
    er_grid = [round(0.18 + 0.03 * i, 2) for i in range(12)]  # 0.18 .. 0.51
    T_grid = [800, 873, 950, 1023, 1073, 1123, 1173, 1223, 1273, 1373]  # K
    moist_grid = [5.0, 10.0, 12.0, 15.0, 20.0, 25.0, 30.0]

    pine_keys = ["Pina_Torta_S502", "Pina_Corona_S501", "Pina_Hoja_Exp_PQI54", "Pina_Mezcla_CHP"]
    ref_keys = ["Bagazo_Cana_M1", "Cuesco_Palma_M2", "Tusa_Maiz_M3"]

    m1_sweeps = {}
    m2_sweeps = {}
    m1_moisture_sweep = {}
    m3_chp_115 = {}
    m3_chp_330 = {}

    for k in pine_keys + ref_keys:
        bm = BIOMASS_DB[k]
        m1_sweeps[k] = {
            "pure": [run_model_M1_pellegrini(bm, er=e, mode="pure") for e in er_grid],
            "mod1_fock": [run_model_M1_pellegrini(bm, er=e, mode="mod1_fock", ch4_target_dry_pct=2.5, unconverted_C_frac=0.04) for e in er_grid],
        }
        m2_sweeps[k] = [run_model_M2_quintero(bm, T_K=float(T)) for T in T_grid]
        m3_chp_115[k] = [run_model_M3_trninic_chp(bm, target_We_kW=115.0, config_id=cid) for cid in (1, 2, 3)]
        m3_chp_330[k] = [run_model_M3_trninic_chp(bm, target_We_kW=330.0, config_id=cid) for cid in (1, 2, 3)]

    # Sensibilidad de humedad en Piña Torta S-502 (M1 Mod. I a ER=0.28)
    for m_val in moist_grid:
        bm_tmp = Biomass(**{**asdict(BIOMASS_DB["Pina_Torta_S502"]), "moisture_wb": m_val})
        m1_moisture_sweep[str(m_val)] = run_model_M1_pellegrini(bm_tmp, er=0.28, mode="mod1_fock", ch4_target_dry_pct=2.5, unconverted_C_frac=0.04)

    # Modelo M4 (Arenas Castellanos) aplicado a las 3 fracciones de piña en ZNI Bajo Atrato (115 kWe)
    m4_results = {}
    for k in pine_keys:
        # Usar Config #2 (Aire precalentado 400 °C) como referencia eficiente de M3
        m4_results[k] = run_model_M4_arenas_zni(m3_chp_115[k][1], BIOMASS_DB[k])

    for k in pine_keys:
        c1, c2, c3 = m3_chp_115[k]
        m4 = m4_results[k]
        print(
            f"  [{k:17s} @ 115 kWe ZNI] "
            f"#1: {c1['m_bm_db_kg_h']:5.1f} kg/h (LHV {c1['syngas']['LHV_dry_MJ_Nm3']:.2f}, CGE {c1['eta_cge_pct']:.1f}%, CHP {c1['eta_chp_pct']:.1f}%) | "
            f"#2(400°C): {c2['m_bm_db_kg_h']:5.1f} kg/h (LHV {c2['syngas']['LHV_dry_MJ_Nm3']:.2f}, CGE {c2['eta_cge_pct']:.1f}%, CHP {c2['eta_chp_pct']:.1f}%, Dry65->12 surplus {c2['drying_from_65pct_35TS']['Q_surplus_process_kW']:+.1f} kW) | "
            f"AI={m4['alkali_index_kg_K2O_GJ']:.3f}"
        )

    out_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "resultados_gasificacion_pina.json")
    payload = {
        "biomass_db": {k: {**asdict(v), "x": round(v.x, 4), "y": round(v.y, 4), "z": round(v.z, 4), "M_daf": round(v.M_daf, 2), "a_stoich": round(v.a_stoich, 4)} for k, v in BIOMASS_DB.items()},
        "validation_original_papers": {
            "M1_IPT_Test1_pure": m1_val_pure,
            "M1_IPT_Test1_mod1": m1_val_mod1,
            "M2_Palma_1073K": m2_val_1073,
            "M2_Palma_1200K": m2_val_1200,
            "M3_Corn_330kWe": [m3_val_c1, m3_val_c2, m3_val_c3],
        },
        "er_grid": er_grid,
        "T_grid_K": T_grid,
        "moisture_grid_pct": moist_grid,
        "M1_sweeps": m1_sweeps,
        "M1_moisture_Pina_S502": m1_moisture_sweep,
        "M2_sweeps": m2_sweeps,
        "M3_CHP_115kWe_ZNI": m3_chp_115,
        "M3_CHP_330kWe_Ref": m3_chp_330,
        "M4_Arenas_ZNI": m4_results,
    }
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print(f"\n[OK] Resultados completos guardados en {out_path}")

#!/usr/bin/env python3
"""
simulacion_chp_diesel_des_s1_s6.py
==================================
Acoplamiento horario en tiempo real del Bloque Energético Off-Grid (Gasificador Downdraft
115 kWe Config #2 calibrado con hoja de piña experimental PQI-54-220214 + Presecador Térmico
acoplado + Silo Pulmón Seco + Banco BESS LiFePO4 opcional + Respaldo Diésel ZNI + ATS)
directamente sobre el Gemelo Digital SimPy DES-Opt de Planta Completa S1–S6
(Punto Codo Pareto: N206=3, P-209=2,200 bot/h, F401=2, P-403=6 m³, P-404=1×8 m³, P-408=60 m³).

Evalúa 3 escenarios operativos sobre 50 campañas anuales estocásticas (8,760 h/año cada una,
438,000 horas simuladas por escenario, incluyendo pico estacional mayo–junio +21%):
  - E0: Línea Base ZNI 100% Diésel (1,400 COP/kWh).
  - E1: Gasificador CHP 115 kWe + Respaldo Diésel ZNI (sin BESS).
  - E2: Gasificador CHP 115 kWe + BESS LiFePO4 150 kWh + Respaldo Diésel ZNI.
"""

from __future__ import annotations
import json
import math
import os
import sys
import numpy as np
import simpy

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
if SCRIPT_DIR not in sys.path:
    sys.path.insert(0, SCRIPT_DIR)

from optimizacion_des_estocastica_s1_s6 import (
    ANNUAL_CAL,
    BATCHES_YR,
    BOTTLES_BATCH,
    CC_WINE_M3,
    CRF,
    DIVERSITY_F,
    F_LANG,
    F_MAINT,
    OAK_V23_M3,
    PlantConfig,
    W1_FEED_L,
    ZNI_ELEC_LIMIT,
    ZNI_TH_LIMIT,
    compute_capex_and_base_tac,
)

# ==============================================================================
# 0. PARÁMETROS CALIBRADOS DESDE M3 (Pina_Hoja_Exp_PQI54, Config #2 Aire 400 °C)
# ==============================================================================
KNEE_CFG = PlantConfig(
    name="Knee_N206=3_B2200_F401=2_Buf6_1x8_Oak60",
    n_p206=3, v_p209=2200.0, t_p209=8.0,
    r_p210=450.0, t_p210=15.5, t_v304=14.0,
    n_p401=2, buf_p403_m3=6.0, cfg_p404="1x8", v_p408_m3=60.0,
)

HOURS_YR = 8760
P_CHP_NOM = 115.0          # kWe nominal (ZNI Bajo Atrato)
P_CHP_MIN = 40.25          # kWe (35% turn-down mínimo estable anti-alquitranes)
SPEC_BM_NOM = 0.719        # kg MS/kWh (M3 Config #2 con Pina_Hoja_Exp_PQI54: 82.7 kg/h @ 115 kWe)
Q_DH_NOM = 150.2           # kW_th calor recuperable neto (ICE + HB1 + HB2 - aire 400 °C)
Q_DRY_PER_KG_MS = 1.561    # kWh_th/kg MS para secar 65% wb -> 12% wb (η_secador = 80%)
COLD_START_FRAC_H = 0.65   # 39 min de rampa de arranque en frío cubiertos por respaldo/BESS

# Disponibilidad diaria de biomasa por lote (Escala B: 23,192.5 kg/lote, 265 lotes/año)
S501_MS_PER_BATCH = 870.0   # kg MS/lote (coronas/hoja, prioridad 100%, Pina_Hoja_Exp_PQI54)
S502_MS_PER_BATCH = 1936.0  # kg MS/lote (torta prensada 35% TS, solo complemento faltante)

# Silo pulmón de biomasa seca (12% wb) y patio húmedo temporal
SILO_DRY_CAP_KG = 6000.0    # ~5–6 días de autonomía seca continua
SILO_DRY_INIT_KG = 3600.0   # 60% inicial (arranque de campaña)
SILO_DRY_TARGET_KG = 4800.0 # consigna para solicitar complemento de S-502
SILO_DRY_MIN_KG = 200.0     # reserva mínima operativa
WET_QUEUE_CAP_KG = 5000.0   # tolva húmeda pre-secador (48 h máx para evitar fermentación)

# BESS LiFePO4 (Escenario E2)
BESS_CAP_KWH = 150.0
BESS_DOD_MAX = 0.85
BESS_SOC_MIN = BESS_CAP_KWH * (1.0 - BESS_DOD_MAX)  # 22.5 kWh
BESS_SOC_MAX = BESS_CAP_KWH * 0.95                  # 142.5 kWh
BESS_P_CHG_MAX = 45.0       # kWe máx carga
BESS_P_DIS_MAX = 60.0       # kWe máx descarga
BESS_ETA_CHG = 0.95         # η_rt = 0.95 * 0.95 = 90.25%
BESS_ETA_DIS = 0.95

# Diésel ZNI y emisiones
DIESEL_TARIFF_COP_KWH = 1400.0
DIESEL_L_PER_KWH = 0.285    # consumo específico grupo electrógeno diésel ~125 kWe a carga variable
CO2_KG_PER_L_DIESEL = 2.68  # factor emisión IPCC diésel estacionario

# Financiero (10 años, WACC 15%, IPC 5.3%, TRM 4,150 COP/USD)
TRM_COP_USD = 4150.0
WACC = 0.15
IPC = 0.053
HORIZON_YR = 10
CHP_CAPEX_USD = 310000.0    # Ankur FGB-120 + Motor Gas 115 kWe + Presecador (M4 ref.)
CHP_CAPEX_TESIS_USD = 620000.0  # Bloque CHP llave en mano Tesis Tabla 75
BESS_CAPEX_USD = 58000.0    # 150 kWh LiFePO4 industrial + inversor bidireccional + BMS (~$387/kWh)
CHP_OM_FRAC = 0.06
BESS_OM_FRAC = 0.025


# ==============================================================================
# 1. BUS ENERGÉTICO HORARIO EN SIMPY (EXACTO EVENTO A EVENTO -> PERFIL 8,760 h)
# ==============================================================================
class HourlyZniBus:
    """Registra exactamente la potencia eléctrica y térmica en cada transición SimPy
    e integra con precisión sub-segundo dentro de cada balde horario h = 0..8759."""

    def __init__(self, env: simpy.Environment):
        self.env = env
        self.cur_kw = 0.0
        self.cur_th = 0.0
        self.last_t = 0.0
        self.hourly_kwh = np.zeros(HOURS_YR, dtype=float)
        self.hourly_th_kwh = np.zeros(HOURS_YR, dtype=float)
        self.hourly_kw_peak = np.zeros(HOURS_YR, dtype=float)
        self.total_kwh = 0.0
        self.max_kw = 0.0
        self.over_elec_h = 0.0

    def _integrate(self):
        t0 = self.last_t
        t1 = min(float(self.env.now), float(HOURS_YR))
        if t1 <= t0 + 1e-12:
            self.last_t = float(self.env.now)
            return
        kw_eff = self.cur_kw * DIVERSITY_F
        th = self.cur_th
        self.total_kwh += kw_eff * (t1 - t0)
        if kw_eff > self.max_kw:
            self.max_kw = kw_eff
        if kw_eff > ZNI_ELEC_LIMIT + 1e-6:
            self.over_elec_h += (t1 - t0)

        h = int(math.floor(t0))
        cur = t0
        while cur < t1 - 1e-12 and h < HOURS_YR:
            nxt = min(t1, float(h + 1))
            dt = nxt - cur
            self.hourly_kwh[h] += kw_eff * dt
            self.hourly_th_kwh[h] += th * dt
            if kw_eff > self.hourly_kw_peak[h]:
                self.hourly_kw_peak[h] = kw_eff
            cur = nxt
            h += 1
        self.last_t = float(self.env.now)

    def add(self, dkw: float, dth: float):
        self._integrate()
        self.cur_kw += dkw
        self.cur_th += dth

    def finalize(self):
        self._integrate()


def simulate_plant_hourly_profile(cfg: PlantConfig, seed: int) -> dict:
    """Ejecuta el gemelo digital SimPy S1–S6 completo y devuelve el perfil horario exacto
    de demanda eléctrica (8,760 h) y calendario de descarga de biomasa S-501 / S-502."""
    rng = np.random.default_rng(seed)
    env = simpy.Environment()
    bus = HourlyZniBus(env)

    res_p101 = simpy.Resource(env, capacity=1)
    res_p204 = simpy.Resource(env, capacity=1)
    res_p206 = simpy.Resource(env, capacity=cfg.n_p206)
    res_p209 = simpy.Resource(env, capacity=1)
    res_p210 = simpy.Resource(env, capacity=1)
    res_p301 = simpy.Resource(env, capacity=1)
    res_v304 = simpy.Resource(env, capacity=1)
    res_ds305 = simpy.Resource(env, capacity=1)
    res_sdr306 = simpy.Resource(env, capacity=1)
    res_p401 = simpy.Resource(env, capacity=cfg.n_p401)

    n_frings = 2 if cfg.cfg_p404 == "2x6" else 1
    tau_frings_nom = 21.0 if cfg.cfg_p404 == "1x10" else 23.3
    kw_frings = {"1x8": 14.5, "1x10": 16.0, "2x6": 17.5}[cfg.cfg_p404] / n_frings
    th_frings = {"1x8": 8.0, "1x10": 8.8, "2x6": 9.0}[cfg.cfg_p404] / n_frings
    res_p404 = simpy.Resource(env, capacity=n_frings)

    buf_p403 = simpy.Container(env, capacity=max(0.01, cfg.buf_p403_m3), init=0.0)
    res_p407 = simpy.Resource(env, capacity=1)
    res_p408_fill = simpy.Resource(env, capacity=1)
    res_p501 = simpy.Resource(env, capacity=1)
    res_p504 = simpy.Resource(env, capacity=1)

    kw_p209 = 9.5 * (cfg.v_p209 / 1500.0) ** 0.70
    kw_p210 = 14.0 * (cfg.r_p210 / 400.0) ** 0.70
    th_p210 = 55.2 * (cfg.r_p210 / 400.0) ** 0.85

    # Biomasa húmeda depositada por hora (S-501 coronas en fin de P-101; S-502 torta tras prensado)
    s501_arrivals_kg = np.zeros(HOURS_YR, dtype=float)
    s502_avail_kg = np.zeros(HOURS_YR, dtype=float)

    def run_use(res, dur, kw, th):
        with res.request() as req:
            yield req
            bus.add(kw, th)
            yield env.timeout(dur)
            bus.add(-kw, -th)

    def frings_worker():
        while True:
            yield buf_p403.get(CC_WINE_M3)
            with res_p404.request() as req4:
                yield req4
                ats = float(rng.uniform(0.25, 0.85)) if rng.random() < 0.04 else 0.0
                t_ac = float(np.clip(rng.normal(tau_frings_nom, 1.1), tau_frings_nom - 2.5, tau_frings_nom + 3.0)) + ats
                bus.add(kw_frings, th_frings)
                yield env.timeout(t_ac)
                bus.add(-kw_frings, -th_frings)

    for _ in range(n_frings):
        env.process(frings_worker())

    def day_orchestrator(day_idx: int, is_peak: bool):
        d0 = day_idx * 24.0

        def run_aux_day():
            yield env.timeout(max(0.0, d0 - env.now))
            bus.add(4.5, 0.0)
            yield env.timeout(7.5)
            bus.add(2.5, 0.0)
            yield env.timeout(5.5)
            bus.add(-2.5, 0.0)
            yield env.timeout(11.0)
            bus.add(-4.5, 0.0)
        env.process(run_aux_day())

        arr_delay = float(rng.triangular(0.0, 0.25, 1.5))
        yield env.timeout(max(0.0, d0 + 6.0 + arr_delay - env.now))

        t_p101 = float(rng.triangular(7.3, 7.73, 8.3))

        def run_p101_and_biomass():
            with res_p101.request() as req:
                yield req
                bus.add(18.0, 0.0)
                # La descarga de coronas S-501 y torta S-502 ocurre de forma continua durante P-101 (~8 h)
                h_start = int(env.now)
                yield env.timeout(t_p101)
                bus.add(-18.0, 0.0)
                h_end = min(HOURS_YR - 1, max(h_start, int(env.now)))
                n_h = max(1, h_end - h_start + 1)
                var_bm = float(rng.triangular(0.95, 1.00, 1.05))
                for hh in range(h_start, min(HOURS_YR, h_end + 1)):
                    s501_arrivals_kg[hh] += (S501_MS_PER_BATCH * var_bm) / n_h
                    s502_avail_kg[hh] += (S502_MS_PER_BATCH * var_bm) / n_h

        env.process(run_p101_and_biomass())

        yield env.timeout(0.5)
        t_mf = float(rng.triangular(5.8, 6.2, 7.0))
        env.process(run_use(res_p204, t_mf, 30.5, 0.0))
        t_cc = float(rng.triangular(4.3, 4.64, 5.2))
        env.process(run_use(res_p301, t_cc, 29.0, 0.0))

        t_dry = float(rng.triangular(13.5, 14.8, 16.2))
        def run_s5():
            yield env.timeout(0.5)
            with res_p501.request() as r5:
                yield r5
                bus.add(19.0, 0.0)
                yield env.timeout(t_dry)
                bus.add(-19.0, 0.0)
        env.process(run_s5())

        def run_s2_ferm():
            with res_p206.request() as req_f:
                yield req_f
                t_ocu = (t_mf + float(np.clip(rng.normal(42.0, 2.5), 36.0, 50.0))
                         + float(rng.triangular(3.0, 3.5, 4.3))
                         + float(rng.triangular(1.5, 2.0, 3.0)))
                bus.add(2.5, 6.0)
                yield env.timeout(t_ocu)
                bus.add(-2.5, -6.0)
        env.process(run_s2_ferm())

        def run_s4_chain():
            with res_p401.request() as req1:
                yield req1
                t_f4 = float(np.clip(rng.normal(36.0, 2.0), 31.0, 42.0)) + float(rng.triangular(6.5, 8.0, 9.5))
                bus.add(2.0, 2.0)
                yield env.timeout(t_f4)
                bus.add(-2.0, -2.0)
                yield buf_p403.put(CC_WINE_M3)
                yield env.timeout(0.5)
        env.process(run_s4_chain())

        def run_p209():
            yield env.timeout(max(0.0, d0 + cfg.t_p209 - env.now))
            with res_p209.request() as r9:
                yield r9
                oee = float(rng.triangular(0.78, 0.85, 0.92))
                chg = float(rng.triangular(0.35, 0.50, 0.75))
                dt = float(rng.exponential(0.45)) if rng.random() < 0.22 else 0.0
                dur = BOTTLES_BATCH / (cfg.v_p209 * oee) + chg + dt
                bus.add(kw_p209, 0.0)
                yield env.timeout(dur)
                bus.add(-kw_p209, 0.0)
        env.process(run_p209())

        def run_optb_chain():
            yield env.timeout(max(0.0, d0 + cfg.t_v304 - env.now))
            yield env.process(run_use(res_v304, float(rng.triangular(2.3, 2.5, 2.75)), 3.0, 57.7))
            yield env.process(run_use(res_ds305, float(rng.triangular(2.5, 2.75, 3.1)), 10.0, 0.0))
            yield env.process(run_use(res_sdr306, float(rng.triangular(3.2, 3.5, 3.9)), 8.0, 0.0))
        env.process(run_optb_chain())

        def run_p210():
            yield env.timeout(max(0.0, d0 + cfg.t_p210 - env.now))
            with res_p210.request() as rw:
                yield rw
                dur = (W1_FEED_L / cfg.r_p210) * float(rng.triangular(0.95, 1.00, 1.08))
                bus.add(kw_p210, th_p210)
                yield env.timeout(dur)
                bus.add(-kw_p210, -th_p210)
        env.process(run_p210())

        def run_s4_pack():
            yield env.timeout(max(0.0, d0 + 14.0 - env.now))
            yield env.process(run_use(res_p407, float(rng.triangular(3.5, 3.8, 4.2)), 7.0, 0.0))
            yield env.process(run_use(res_p408_fill, float(rng.triangular(3.0, 3.2, 3.6)), 5.5, 0.0))
        env.process(run_s4_pack())

        def run_ptar():
            yield env.timeout(max(0.0, d0 + 14.0 - env.now))
            yield env.process(run_use(res_p504, float(rng.triangular(6.0, 6.5, 7.2)), 9.0, 0.0))
        env.process(run_ptar())

    for d_idx, is_pk in ANNUAL_CAL:
        env.process(day_orchestrator(d_idx, is_pk))
    env.run(until=float(HOURS_YR))
    bus.finalize()

    return {
        "hourly_kwh": bus.hourly_kwh,
        "hourly_th_kwh": bus.hourly_th_kwh,
        "hourly_kw_peak": bus.hourly_kw_peak,
        "total_kwh": bus.total_kwh,
        "max_kw": bus.max_kw,
        "over_elec_h": bus.over_elec_h,
        "s501_arrivals_kg": s501_arrivals_kg,
        "s502_avail_kg": s502_avail_kg,
    }


# ==============================================================================
# 2. MOTOR DE DESPACHO HORARIO ACOPLADO: GASIFICADOR CHP + PRESECADOR + SILO + BESS + DIÉSEL
# ==============================================================================
def simulate_chp_dispatch(
    profile: dict,
    scenario: str,   # "E0_Diesel" | "E1_CHP_Diesel" | "E2_CHP_BESS_Diesel"
    seed: int,
    save_trace: bool = False,
) -> dict:
    rng = np.random.default_rng(seed + 77777)
    dem = profile["hourly_kwh"]        # kWh demand in hour h (= average kWe in hour h)
    s501 = profile["s501_arrivals_kg"] # kg MS arriving in hour h
    s502_av = profile["s502_avail_kg"] # kg MS available from S-502 in hour h

    # --- E0: Línea Base 100% Diésel ---
    if scenario == "E0_Diesel":
        tot_dem = float(np.sum(dem))
        diesel_L = tot_dem * DIESEL_L_PER_KWH
        co2_t = diesel_L * CO2_KG_PER_L_DIESEL / 1000.0
        out = {
            "total_dem_MWh": tot_dem / 1000.0,
            "chp_direct_MWh": 0.0,
            "bess_dis_MWh": 0.0,
            "bess_loss_MWh": 0.0,
            "diesel_MWh": tot_dem / 1000.0,
            "renewable_autonomy_pct": 0.0,
            "diesel_L_yr": diesel_L,
            "co2_t_yr": co2_t,
            "chp_op_hours": 0.0,
            "chp_starts": 0,
            "chp_fault_hours": 0.0,
            "bm_consumed_t_MS": 0.0,
            "s501_used_pct": 0.0,
            "s502_used_pct": 0.0,
            "s502_preserved_pct": 100.0,
            "silo_min_kg": 0.0,
            "silo_avg_kg": 0.0,
            "silo_stockout_h": 0,
            "Q_dh_avail_MWh": 0.0,
            "Q_dry_used_MWh": 0.0,
            "Q_surplus_MWh": 0.0,
            "energy_balance_err_kWh": 0.0,
        }
        return out

    use_bess = (scenario == "E2_CHP_BESS_Diesel")

    # Estado dinámico del subsistema energético S6
    silo_dry = SILO_DRY_INIT_KG
    wet_queue = 600.0  # kg MS húmedo listo en tolva pre-secador
    soc = BESS_SOC_MAX * 0.75 if use_bess else 0.0
    gasifier_on = False

    # Generación estocástica de fallas del gasificador (MTBF = 240 op-h, MTTR ~ U(2,4) h)
    op_h_since_fault = 0.0
    next_fault_op_h = float(rng.exponential(240.0))
    fault_rem_h = 0

    # Acumuladores
    chp_direct_kwh = 0.0
    chp_total_gen_kwh = 0.0
    bess_dis_kwh = 0.0
    bess_chg_kwh = 0.0
    diesel_kwh = 0.0
    diesel_startup_kwh = 0.0
    diesel_lowload_kwh = 0.0
    diesel_maint_fault_kwh = 0.0

    chp_op_hours = 0.0
    chp_starts = 0
    chp_fault_hours = 0.0
    bm_consumed_kg = 0.0
    s501_taken_kg = 0.0
    s502_taken_kg = 0.0
    silo_min_kg = silo_dry
    silo_sum_kg = 0.0
    silo_stockout_h = 0
    Q_dh_avail_kwh = 0.0
    Q_dry_used_kwh = 0.0

    # Trazas opcionales (para gráficas 300 dpi y tablero web, guardadas en la réplica mediana)
    if save_trace:
        tr_dem = np.zeros(HOURS_YR)
        tr_chp = np.zeros(HOURS_YR)
        tr_bess_dis = np.zeros(HOURS_YR)
        tr_bess_chg = np.zeros(HOURS_YR)
        tr_diesel = np.zeros(HOURS_YR)
        tr_silo = np.zeros(HOURS_YR)
        tr_soc = np.zeros(HOURS_YR)
        tr_q_avail = np.zeros(HOURS_YR)
        tr_q_dry = np.zeros(HOURS_YR)

    for h in range(HOURS_YR):
        p_dem = float(dem[h])
        dow = (h // 24) % 7   # 0=Lun .. 6=Dom
        hod = h % 24          # 0..23

        # 1) Ingreso horario de biomasa húmeda a tolva del presecador (prioridad 100% S-501)
        in_501 = float(s501[h])
        if in_501 > 0.0:
            take_501 = min(in_501, max(0.0, WET_QUEUE_CAP_KG - wet_queue))
            wet_queue += take_501
            s501_taken_kg += take_501

        # Complemento desde torta prensada S-502 SOLO si (silo_dry + wet_queue) < consigna objetivo
        in_502 = float(s502_av[h])
        if in_502 > 0.0 and (silo_dry + wet_queue) < (SILO_DRY_TARGET_KG + 800.0):
            need_502 = (SILO_DRY_TARGET_KG + 800.0) - (silo_dry + wet_queue)
            take_502 = min(in_502, need_502, max(0.0, WET_QUEUE_CAP_KG - wet_queue))
            wet_queue += take_502
            s502_taken_kg += take_502

        # 2) Disponibilidad mecánica del gasificador (mant. semanal Dom 08-12 h + fallas estocásticas)
        in_sched_maint = (dow == 6 and 8 <= hod < 12)
        in_fault = (fault_rem_h > 0)
        if in_fault:
            fault_rem_h -= 1
            chp_fault_hours += 1.0

        gasifier_avail = (not in_sched_maint) and (not in_fault) and (silo_dry > SILO_DRY_MIN_KG)
        if not (silo_dry > SILO_DRY_MIN_KG):
            silo_stockout_h += 1

        # 3) Lógica de despacho horario (E1 vs E2)
        p_chp_gen = 0.0
        p_chp_to_load = 0.0
        p_bess_chg = 0.0
        p_bess_dis = 0.0
        p_diesel = 0.0

        if not gasifier_avail:
            gasifier_on = False
            # En E2, el BESS intenta cubrir la falta del gasificador antes de encender diésel
            if use_bess and p_dem > 0.0:
                avail_dis = min(BESS_P_DIS_MAX, (soc - BESS_SOC_MIN) * BESS_ETA_DIS)
                p_bess_dis = min(p_dem, max(0.0, avail_dis))
                soc -= p_bess_dis / BESS_ETA_DIS
            p_diesel = max(0.0, p_dem - p_bess_dis)
            diesel_maint_fault_kwh += p_diesel

        else:
            # Determinar si el gasificador debe operar en esta hora
            if not use_bess:
                # --- E1: sin BESS, opera solo si p_dem >= turn-down mínimo (40.25 kWe) ---
                if p_dem >= P_CHP_MIN:
                    if not gasifier_on:
                        # Arranque en frío (39 min diésel, 21 min CHP)
                        chp_starts += 1
                        gasifier_on = True
                        p_diesel = p_dem * COLD_START_FRAC_H
                        diesel_startup_kwh += p_diesel
                        p_chp_to_load = min(P_CHP_NOM, p_dem) * (1.0 - COLD_START_FRAC_H)
                        p_chp_gen = p_chp_to_load
                        # Si p_dem > P_CHP_NOM (improbable con DES-Opt P99=109.3), diésel cubre exceso
                        if p_dem > P_CHP_NOM:
                            exc = (p_dem - P_CHP_NOM) * (1.0 - COLD_START_FRAC_H)
                            p_diesel += exc
                    else:
                        p_chp_to_load = min(P_CHP_NOM, p_dem)
                        p_chp_gen = p_chp_to_load
                        p_diesel = max(0.0, p_dem - p_chp_to_load)
                else:
                    gasifier_on = False
                    p_diesel = p_dem
                    diesel_lowload_kwh += p_diesel

            else:
                # --- E2: con BESS LiFePO4 150 kWh ---
                # El gasificador opera si:
                #  (a) p_dem >= P_CHP_MIN (turno activo -> también recarga BESS con margen libre <= 115 kWe), O
                #  (b) el BESS está bajo (SOC < 38% cap) y conviene arrancar CHP a >= 40.25 kWe para recargarlo
                #      (evitando encender diésel nocturno!), O
                #  (c) el gasificador YA está encendido y el BESS aún tiene espacio >= (P_CHP_MIN - p_dem)
                #      para cargarlo antes de apagar al anochecer (histeresis inteligente anti-ciclado!)
                headroom_bess_ac = (BESS_SOC_MAX - soc) / BESS_ETA_CHG  # kWh AC que caben en BESS
                can_charge_above_min = (p_dem + min(BESS_P_CHG_MAX, headroom_bess_ac)) >= P_CHP_MIN

                want_chp = (
                    (p_dem >= P_CHP_MIN)
                    or (gasifier_on and headroom_bess_ac >= max(10.0, P_CHP_MIN - p_dem) and can_charge_above_min)
                    or ((not gasifier_on) and (soc <= BESS_SOC_MIN + 22.0) and can_charge_above_min)
                )

                if want_chp:
                    if not gasifier_on:
                        # Arranque en frío: el BESS cubre los 39 min de rampa si tiene energía!
                        chp_starts += 1
                        gasifier_on = True
                        need_start = p_dem * COLD_START_FRAC_H
                        avail_dis = min(BESS_P_DIS_MAX * COLD_START_FRAC_H, (soc - BESS_SOC_MIN) * BESS_ETA_DIS)
                        p_bess_dis = min(need_start, max(0.0, avail_dis))
                        soc -= p_bess_dis / BESS_ETA_DIS
                        p_diesel = max(0.0, need_start - p_bess_dis)
                        diesel_startup_kwh += p_diesel

                        # Durante los 21 min restantes opera el gasificador
                        rem_frac = 1.0 - COLD_START_FRAC_H
                        p_chp_to_load = min(P_CHP_NOM, p_dem) * rem_frac
                        # Puede además cargar BESS en ese tramo si hay margen
                        spare_ac = max(0.0, (P_CHP_NOM - p_dem) * rem_frac)
                        cap_chg = min(BESS_P_CHG_MAX * rem_frac, (BESS_SOC_MAX - soc) / BESS_ETA_CHG)
                        p_bess_chg = min(spare_ac, max(0.0, cap_chg))
                        soc += p_bess_chg * BESS_ETA_CHG
                        p_chp_gen = p_chp_to_load + p_bess_chg
                        if p_dem > P_CHP_NOM:
                            p_diesel += (p_dem - P_CHP_NOM) * rem_frac
                    else:
                        p_chp_to_load = min(P_CHP_NOM, p_dem)
                        spare_ac = max(0.0, P_CHP_NOM - p_chp_to_load)
                        cap_chg = min(BESS_P_CHG_MAX, (BESS_SOC_MAX - soc) / BESS_ETA_CHG)
                        # Asegurar carga mínima >= P_CHP_MIN sumando carga a BESS
                        min_chg = max(0.0, P_CHP_MIN - p_chp_to_load)
                        p_bess_chg = min(spare_ac, max(0.0, cap_chg))
                        if p_chp_to_load + p_bess_chg < P_CHP_MIN - 1e-6:
                            # Ya se llenó BESS y demanda < P_CHP_MIN -> apagar gasificador y usar BESS!
                            gasifier_on = False
                            p_chp_to_load = 0.0
                            p_bess_chg = 0.0
                            p_chp_gen = 0.0
                            avail_dis = min(BESS_P_DIS_MAX, (soc - BESS_SOC_MIN) * BESS_ETA_DIS)
                            p_bess_dis = min(p_dem, max(0.0, avail_dis))
                            soc -= p_bess_dis / BESS_ETA_DIS
                            p_diesel = max(0.0, p_dem - p_bess_dis)
                            diesel_lowload_kwh += p_diesel
                        else:
                            soc += p_bess_chg * BESS_ETA_CHG
                            p_chp_gen = p_chp_to_load + p_bess_chg
                            if p_dem > P_CHP_NOM:
                                exc = p_dem - P_CHP_NOM
                                avail_dis = min(BESS_P_DIS_MAX, (soc - BESS_SOC_MIN) * BESS_ETA_DIS)
                                p_bess_dis = min(exc, max(0.0, avail_dis))
                                soc -= p_bess_dis / BESS_ETA_DIS
                                p_diesel = max(0.0, exc - p_bess_dis)
                else:
                    # Apagar gasificador y despachar BESS para carga nocturna / valle
                    gasifier_on = False
                    avail_dis = min(BESS_P_DIS_MAX, (soc - BESS_SOC_MIN) * BESS_ETA_DIS)
                    p_bess_dis = min(p_dem, max(0.0, avail_dis))
                    soc -= p_bess_dis / BESS_ETA_DIS
                    p_diesel = max(0.0, p_dem - p_bess_dis)
                    diesel_lowload_kwh += p_diesel

        # 4) Consumo de biomasa seca del silo y calor recuperado para el Presecador
        q_avail = 0.0
        q_dry_used = 0.0
        if p_chp_gen > 1e-6:
            chp_op_hours += 1.0
            op_h_since_fault += 1.0
            # Fracción de carga efectiva (acotada a [0.35, 1.0] para curva de rendimiento ICE)
            u_load = min(1.0, max(0.35, p_chp_gen / P_CHP_NOM))
            eta_rel = 0.68 + 0.32 * u_load
            bm_h = p_chp_gen * SPEC_BM_NOM / eta_rel
            # Limitar por inventario disponible en silo seco
            if bm_h > silo_dry:
                bm_h = silo_dry
            silo_dry -= bm_h
            bm_consumed_kg += bm_h

            # Calor neto recuperado CHP disponible para presecado (M3: 150.2 kW_th @ 115 kWe)
            q_avail = Q_DH_NOM * (p_chp_gen / P_CHP_NOM) * ((1.0 / eta_rel) ** 0.40)
            Q_dh_avail_kwh += q_avail

            # Presecado acoplado 65% wb -> 12% wb usando q_avail hacia silo_dry
            if wet_queue > 0.0 and silo_dry < SILO_DRY_CAP_KG:
                max_dry_by_heat = q_avail / Q_DRY_PER_KG_MS
                dry_kg = min(wet_queue, max_dry_by_heat, SILO_DRY_CAP_KG - silo_dry)
                wet_queue -= dry_kg
                silo_dry += dry_kg
                q_dry_used = dry_kg * Q_DRY_PER_KG_MS
                Q_dry_used_kwh += q_dry_used

            # Revisar si ocurre falla estocástica de gasificador tras esta hora operativa
            if op_h_since_fault >= next_fault_op_h:
                fault_rem_h = int(round(float(rng.uniform(2.0, 4.0))))
                op_h_since_fault = 0.0
                next_fault_op_h = float(rng.exponential(240.0))

        # 5) Acumular métricas
        chp_direct_kwh += p_chp_to_load
        chp_total_gen_kwh += p_chp_gen
        bess_dis_kwh += p_bess_dis
        bess_chg_kwh += p_bess_chg
        diesel_kwh += p_diesel
        if silo_dry < silo_min_kg:
            silo_min_kg = silo_dry
        silo_sum_kg += silo_dry

        if save_trace:
            tr_dem[h] = p_dem
            tr_chp[h] = p_chp_to_load
            tr_bess_dis[h] = p_bess_dis
            tr_bess_chg[h] = p_bess_chg
            tr_diesel[h] = p_diesel
            tr_silo[h] = silo_dry
            tr_soc[h] = soc
            tr_q_avail[h] = q_avail
            tr_q_dry[h] = q_dry_used

    tot_dem = float(np.sum(dem))
    supplied_ren = chp_direct_kwh + bess_dis_kwh
    bal_err = abs((supplied_ren + diesel_kwh) - tot_dem)
    autonomy_pct = (supplied_ren / max(1e-6, tot_dem)) * 100.0
    diesel_L = diesel_kwh * DIESEL_L_PER_KWH
    co2_t = diesel_L * CO2_KG_PER_L_DIESEL / 1000.0

    tot_s501_avail = float(np.sum(s501))
    tot_s502_avail = float(np.sum(s502_av))
    s501_pct = (s501_taken_kg / max(1.0, tot_s501_avail)) * 100.0
    s502_pct = (s502_taken_kg / max(1.0, tot_s502_avail)) * 100.0

    res = {
        "total_dem_MWh": tot_dem / 1000.0,
        "chp_direct_MWh": chp_direct_kwh / 1000.0,
        "chp_total_gen_MWh": chp_total_gen_kwh / 1000.0,
        "bess_dis_MWh": bess_dis_kwh / 1000.0,
        "bess_loss_MWh": (bess_chg_kwh - bess_dis_kwh) / 1000.0,
        "diesel_MWh": diesel_kwh / 1000.0,
        "diesel_startup_MWh": diesel_startup_kwh / 1000.0,
        "diesel_lowload_MWh": diesel_lowload_kwh / 1000.0,
        "diesel_maint_fault_MWh": diesel_maint_fault_kwh / 1000.0,
        "renewable_autonomy_pct": autonomy_pct,
        "diesel_L_yr": diesel_L,
        "co2_t_yr": co2_t,
        "chp_op_hours": chp_op_hours,
        "chp_starts": chp_starts,
        "chp_fault_hours": chp_fault_hours,
        "bm_consumed_t_MS": bm_consumed_kg / 1000.0,
        "s501_used_pct": s501_pct,
        "s502_used_pct": s502_pct,
        "s502_preserved_pct": 100.0 - s502_pct,
        "silo_min_kg": silo_min_kg,
        "silo_avg_kg": silo_sum_kg / HOURS_YR,
        "silo_stockout_h": silo_stockout_h,
        "Q_dh_avail_MWh": Q_dh_avail_kwh / 1000.0,
        "Q_dry_used_MWh": Q_dry_used_kwh / 1000.0,
        "Q_surplus_MWh": (Q_dh_avail_kwh - Q_dry_used_kwh) / 1000.0,
        "energy_balance_err_kWh": bal_err,
    }
    if save_trace:
        res["trace"] = {
            "dem": tr_dem, "chp": tr_chp, "bess_dis": tr_bess_dis, "bess_chg": tr_bess_chg,
            "diesel": tr_diesel, "silo": tr_silo, "soc": tr_soc,
            "q_avail": tr_q_avail, "q_dry": tr_q_dry,
        }
    return res


def compute_financials_coupled(
    mean_dem_MWh: float,
    mean_diesel_MWh: float,
    scenario: str,
    capex_chp_usd: float,
    fazni_subsidy: float = 0.0,
    diesel_tariff: float = DIESEL_TARIFF_COP_KWH,
) -> dict:
    """Flujo de caja descontado a 10 años (WACC 15%, IPC 5.3%) y TAC integrado con DES-Opt."""
    pec_plant, cap_maint_plant_ann = compute_capex_and_base_tac(KNEE_CFG)

    if scenario == "E0_Diesel":
        inv_cop = 0.0
        om_yr0 = 0.0
    elif scenario == "E1_CHP_Diesel":
        inv_cop = capex_chp_usd * TRM_COP_USD * (1.0 - fazni_subsidy)
        om_yr0 = (capex_chp_usd * TRM_COP_USD) * CHP_OM_FRAC
    else:  # E2_CHP_BESS_Diesel
        inv_cop = (capex_chp_usd + BESS_CAPEX_USD) * TRM_COP_USD * (1.0 - fazni_subsidy)
        om_yr0 = (capex_chp_usd * TRM_COP_USD) * CHP_OM_FRAC + (BESS_CAPEX_USD * TRM_COP_USD) * BESS_OM_FRAC

    npv_savings = -inv_cop
    npv_cost_sys = inv_cop
    tot_kwh_disc = 0.0

    for yr in range(1, HORIZON_YR + 1):
        infl = (1.0 + IPC) ** (yr - 1)
        disc = (1.0 + WACC) ** yr
        c_ref = mean_dem_MWh * 1000.0 * diesel_tariff * infl
        c_sys = om_yr0 * infl + mean_diesel_MWh * 1000.0 * diesel_tariff * infl
        npv_savings += (c_ref - c_sys) / disc
        npv_cost_sys += c_sys / disc
        tot_kwh_disc += (mean_dem_MWh * 1000.0) / disc

    lcoe = npv_cost_sys / max(1.0, tot_kwh_disc)
    yr1_saving = (mean_dem_MWh - mean_diesel_MWh) * 1000.0 * diesel_tariff - om_yr0
    payback = (inv_cop / yr1_saving) if (inv_cop > 0 and yr1_saving > 0) else 0.0

    # TAC integrado de planta completa [MM COP/año] (anualidad energía 10 años WACC 15% + planta DES-Opt)
    crf_10 = WACC / (1.0 - (1.0 + WACC) ** (-HORIZON_YR))
    energy_ann_MM = (inv_cop * crf_10 + om_yr0 + mean_diesel_MWh * 1000.0 * diesel_tariff) / 1e6
    tac_plant_total_MM = cap_maint_plant_ann + energy_ann_MM

    return {
        "capex_energy_MM_COP": round(inv_cop / 1e6, 1),
        "om_energy_yr0_MM_COP": round(om_yr0 / 1e6, 1),
        "diesel_cost_yr0_MM_COP": round(mean_diesel_MWh * 1000.0 * diesel_tariff / 1e6, 1),
        "NPV_savings_10yr_MM_COP": round(npv_savings / 1e6, 1),
        "LCOE_COP_kWh": round(lcoe, 1),
        "simple_payback_yr": round(payback, 2),
        "energy_ann_cost_MM_COP": round(energy_ann_MM, 1),
        "plant_TAC_integrated_MM_COP": round(tac_plant_total_MM, 1),
    }


def run_monte_carlo(n_reps: int = 50, seed_base: int = 5000) -> dict:
    print(f"=== SIMULACIÓN HORARIA ACOPLADA SIMPY DES (S1–S6) + CHP/BESS/DIÉSEL ({n_reps} campañas × 8,760 h) ===")
    profiles = [simulate_plant_hourly_profile(KNEE_CFG, seed=seed_base + r) for r in range(n_reps)]

    # Verificar coherencia de energía con DES-Opt previo (~351.9 MWh/a)
    mwh_arr = [p["total_kwh"] / 1000.0 for p in profiles]
    max_kw_arr = [p["max_kw"] for p in profiles]
    print(f"  Demanda SimPy S1–S6 (Punto Codo): {np.mean(mwh_arr):.2f} ± {np.std(mwh_arr):.2f} MWh/a | "
          f"Pico máx medio: {np.mean(max_kw_arr):.1f} kWe | Horas >115 kWe: {np.mean([p['over_elec_h'] for p in profiles]):.3f} h/a")

    scenarios = ["E0_Diesel", "E1_CHP_Diesel", "E2_CHP_BESS_Diesel"]
    summary = {}
    traces_rep0 = {}

    for sc in scenarios:
        reps_res = []
        for r, prof in enumerate(profiles):
            res_r = simulate_chp_dispatch(prof, sc, seed=seed_base + r, save_trace=(r == 0 and sc != "E0_Diesel"))
            if r == 0 and "trace" in res_r:
                traces_rep0[sc] = res_r.pop("trace")
            reps_res.append(res_r)

        def st(key):
            arr = np.array([x[key] for x in reps_res], dtype=float)
            return {"mean": round(float(np.mean(arr)), 3), "std": round(float(np.std(arr)), 3),
                    "p05": round(float(np.percentile(arr, 5)), 3), "p95": round(float(np.percentile(arr, 95)), 3)}

        mean_dem = float(np.mean([x["total_dem_MWh"] for x in reps_res]))
        mean_dsl = float(np.mean([x["diesel_MWh"] for x in reps_res]))
        max_err = max(x["energy_balance_err_kWh"] for x in reps_res)
        assert max_err < 1e-4, f"Error de balance energético en {sc}: {max_err} kWh"

        fin_ankur_0 = compute_financials_coupled(mean_dem, mean_dsl, sc, CHP_CAPEX_USD, fazni_subsidy=0.0)
        fin_ankur_30 = compute_financials_coupled(mean_dem, mean_dsl, sc, CHP_CAPEX_USD, fazni_subsidy=0.30)
        fin_tesis_0 = compute_financials_coupled(mean_dem, mean_dsl, sc, CHP_CAPEX_TESIS_USD, fazni_subsidy=0.0)
        fin_tesis_30 = compute_financials_coupled(mean_dem, mean_dsl, sc, CHP_CAPEX_TESIS_USD, fazni_subsidy=0.30)

        summary[sc] = {
            "total_dem_MWh": st("total_dem_MWh"),
            "chp_direct_MWh": st("chp_direct_MWh"),
            "bess_dis_MWh": st("bess_dis_MWh"),
            "bess_loss_MWh": st("bess_loss_MWh"),
            "diesel_MWh": st("diesel_MWh"),
            "diesel_startup_MWh": st("diesel_startup_MWh") if sc != "E0_Diesel" else {"mean": 0.0, "std": 0.0, "p05": 0.0, "p95": 0.0},
            "diesel_lowload_MWh": st("diesel_lowload_MWh") if sc != "E0_Diesel" else {"mean": 0.0, "std": 0.0, "p05": 0.0, "p95": 0.0},
            "diesel_maint_fault_MWh": st("diesel_maint_fault_MWh") if sc != "E0_Diesel" else {"mean": 0.0, "std": 0.0, "p05": 0.0, "p95": 0.0},
            "renewable_autonomy_pct": st("renewable_autonomy_pct"),
            "diesel_L_yr": st("diesel_L_yr"),
            "co2_t_yr": st("co2_t_yr"),
            "chp_op_hours": st("chp_op_hours"),
            "chp_starts": st("chp_starts"),
            "chp_fault_hours": st("chp_fault_hours"),
            "bm_consumed_t_MS": st("bm_consumed_t_MS"),
            "s501_used_pct": st("s501_used_pct"),
            "s502_used_pct": st("s502_used_pct"),
            "s502_preserved_pct": st("s502_preserved_pct"),
            "silo_min_kg": st("silo_min_kg"),
            "silo_avg_kg": st("silo_avg_kg"),
            "silo_stockout_h": st("silo_stockout_h"),
            "Q_dh_avail_MWh": st("Q_dh_avail_MWh"),
            "Q_dry_used_MWh": st("Q_dry_used_MWh"),
            "Q_surplus_MWh": st("Q_surplus_MWh"),
            "max_balance_err_kWh": round(max_err, 6),
            "financials": {
                "ankur_0pct_FAZNI": fin_ankur_0,
                "ankur_30pct_FAZNI": fin_ankur_30,
                "tesis_620k_0pct_FAZNI": fin_tesis_0,
                "tesis_620k_30pct_FAZNI": fin_tesis_30,
            },
        }
        print(
            f"  [{sc:18s}] Autonomía={summary[sc]['renewable_autonomy_pct']['mean']:5.2f}% ± {summary[sc]['renewable_autonomy_pct']['std']:.2f}% | "
            f"CHP={summary[sc]['chp_direct_MWh']['mean']:5.1f} + BESS={summary[sc]['bess_dis_MWh']['mean']:4.1f} + Diésel={summary[sc]['diesel_MWh']['mean']:5.1f} MWh | "
            f"Diésel={summary[sc]['diesel_L_yr']['mean']:7.0f} L/a | CO2={summary[sc]['co2_t_yr']['mean']:5.1f} t/a | "
            f"S502 preservada={summary[sc]['s502_preserved_pct']['mean']:5.1f}% | "
            f"VPN Ankur(0%/30%)={fin_ankur_0['NPV_savings_10yr_MM_COP']:+.1f}/{fin_ankur_30['NPV_savings_10yr_MM_COP']:+.1f} MM COP | "
            f"LCOE={fin_ankur_0['LCOE_COP_kWh']:.0f} COP/kWh"
        )

    # Extraer ventanas ilustrativas de la réplica 0 para figuras 300 dpi y tablero web:
    # - Semana típica (semana 10: días 70..76, h = 1680..1847)
    # - Semana pico de mayo (semana 20: días 140..146, h = 3360..3527)
    # - Serie diaria anual (365 días) del silo seco, presecado y autonomía diaria
    def pack_window(tr, d_start, n_days):
        h0, h1 = d_start * 24, (d_start + n_days) * 24
        return {
            "hours": list(range(h1 - h0)),
            "dem": [round(float(x), 2) for x in tr["dem"][h0:h1]],
            "chp": [round(float(x), 2) for x in tr["chp"][h0:h1]],
            "bess_dis": [round(float(x), 2) for x in tr["bess_dis"][h0:h1]],
            "bess_chg": [round(float(x), 2) for x in tr["bess_chg"][h0:h1]],
            "diesel": [round(float(x), 2) for x in tr["diesel"][h0:h1]],
            "silo_kg": [round(float(x), 1) for x in tr["silo"][h0:h1]],
            "soc_kwh": [round(float(x), 2) for x in tr["soc"][h0:h1]],
        }

    def pack_daily_365(tr):
        days = list(range(365))
        dem_d = [round(float(np.sum(tr["dem"][d*24:(d+1)*24])), 1) for d in days]
        ren_d = [round(float(np.sum(tr["chp"][d*24:(d+1)*24] + tr["bess_dis"][d*24:(d+1)*24])), 1) for d in days]
        dsl_d = [round(float(np.sum(tr["diesel"][d*24:(d+1)*24])), 1) for d in days]
        silo_min_d = [round(float(np.min(tr["silo"][d*24:(d+1)*24])), 1) for d in days]
        silo_avg_d = [round(float(np.mean(tr["silo"][d*24:(d+1)*24])), 1) for d in days]
        q_av_d = [round(float(np.sum(tr["q_avail"][d*24:(d+1)*24])), 1) for d in days]
        q_dr_d = [round(float(np.sum(tr["q_dry"][d*24:(d+1)*24])), 1) for d in days]
        return {
            "day": days, "dem_kWh": dem_d, "ren_kWh": ren_d, "diesel_kWh": dsl_d,
            "silo_min_kg": silo_min_d, "silo_avg_kg": silo_avg_d,
            "Q_avail_kWh": q_av_d, "Q_dry_kWh": q_dr_d,
        }

    # También calcular emisiones evitadas y ahorro diésel vs E0
    e0_co2 = summary["E0_Diesel"]["co2_t_yr"]["mean"]
    e0_dsl_L = summary["E0_Diesel"]["diesel_L_yr"]["mean"]
    for sc in ("E1_CHP_Diesel", "E2_CHP_BESS_Diesel"):
        summary[sc]["co2_avoided_t_yr"] = round(e0_co2 - summary[sc]["co2_t_yr"]["mean"], 2)
        summary[sc]["diesel_avoided_L_yr"] = round(e0_dsl_L - summary[sc]["diesel_L_yr"]["mean"], 1)

    payload = {
        "config": {
            "knee_plant": KNEE_CFG.name,
            "feedstock_primary": "Pina_Hoja_Exp_PQI54 (100% S-501)",
            "feedstock_supplement": "Pina_Torta_S502 (solo faltante)",
            "n_mc_campaigns": n_reps,
            "hours_per_campaign": HOURS_YR,
            "P_chp_nom_kWe": P_CHP_NOM,
            "P_chp_min_turndown_kWe": P_CHP_MIN,
            "spec_bm_nom_kg_MS_kWh": SPEC_BM_NOM,
            "Q_dh_nom_kW_th": Q_DH_NOM,
            "Q_dry_per_kg_MS_kWh_th": Q_DRY_PER_KG_MS,
            "silo_dry_cap_kg": SILO_DRY_CAP_KG,
            "bess_cap_kWh": BESS_CAP_KWH,
            "cold_start_min": round(COLD_START_FRAC_H * 60.0, 1),
        },
        "scenarios": summary,
        "traces_rep0": {
            "E1_CHP_Diesel": {
                "typical_2days_d70": pack_window(traces_rep0["E1_CHP_Diesel"], 70, 2),
                "peak_may_2days_d140": pack_window(traces_rep0["E1_CHP_Diesel"], 140, 2),
                "daily_365": pack_daily_365(traces_rep0["E1_CHP_Diesel"]),
            },
            "E2_CHP_BESS_Diesel": {
                "typical_2days_d70": pack_window(traces_rep0["E2_CHP_BESS_Diesel"], 70, 2),
                "peak_may_2days_d140": pack_window(traces_rep0["E2_CHP_BESS_Diesel"], 140, 2),
                "daily_365": pack_daily_365(traces_rep0["E2_CHP_BESS_Diesel"]),
            },
        },
    }

    out_path = os.path.join(SCRIPT_DIR, "resultados_chp_des_s1_s6.json")
    with open(out_path, "w", encoding="utf-8") as f:
        json.dump(payload, f, indent=2, ensure_ascii=False)
    print(f"[OK] Guardado {out_path}")
    return payload


if __name__ == "__main__":
    run_monte_carlo(n_reps=50, seed_base=5000)

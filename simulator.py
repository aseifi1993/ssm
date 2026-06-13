"""
SSM-iCrop2 — Python port of the Excel/VBA model
Soltani et al. (2020) Agricultural Systems 182: 102855
"""

from __future__ import annotations
import math
from dataclasses import dataclass, field
from typing import Optional
import pandas as pd


# ─────────────────────────────────────────────
#  Data classes for inputs
# ─────────────────────────────────────────────

@dataclass
class LocationParams:
    name: str = "Location"
    lat: float = 35.0
    vpdf: float = 0.75        # VPD factor
    tchng: float = 0.0        # temperature change (°C)
    pchng: float = 1.0        # precipitation multiplier
    co2: float = 400.0        # ppm


@dataclass
class ManagParams:
    name: str = "Management"
    pyear: int = 2000         # planting year
    yrno: int = 1             # number of years
    fix_find: int = 0         # sowing date rule (0=fixed, 1-7=dynamic, 91=bud burst)
    sim_doy: int = 1          # simulation start DOY
    pdoy: int = 100           # planting DOY
    search_dur: int = 60      # max search duration (days)
    rfree_p: int = 5          # rain-free period
    sow_tmp: float = 10.0     # sowing temperature threshold
    sow_wat: float = 0.5      # sowing soil water threshold
    water: int = 0            # 0=rainfed, 1=auto-irrigated, 2=fixed-irrigated
    irg_lvl: float = 0.5      # irrigation trigger (FTSW)
    stop_doy: int = 400       # forced stop DOY
    clip_no: int = 0          # forage clipping number
    min_wh: float = 0.0       # min water height (rice)
    max_wh: float = 0.0       # max water height (rice)
    mai1: float = 0.5         # initial soil water fraction layer 1
    mai: float = 0.5          # initial soil water fraction


@dataclass
class SoilParams:
    name: str = "Soil"
    sol_dep: float = 1200.0   # total soil depth (mm)
    dep1: float = 150.0       # top layer depth (mm)
    salb: float = 0.13        # soil albedo
    cn2: float = 75.0         # curve number
    drain_f: float = 0.5      # drainage fraction
    sat: float = 0.50         # saturation (mm/mm)
    dul: float = 0.32         # drained upper limit (mm/mm)
    extr: float = 0.15        # extractable water (mm/mm)
    s_drain_f: float = 0.1    # surface drainage fraction
    slope: float = 0.005      # slope (m/m)
    ec: float = 0.0           # electrical conductivity (dS/m)


@dataclass
class CropParams:
    name: str = "Crop"
    # Phenology
    tbd: float = 0.0
    tp1d: float = 25.0
    tp2d: float = 28.0
    tcd: float = 40.0
    tu_har: float = 2400.0
    fr_emr: float = 0.055
    fr_bsg: float = 0.675
    fr_tsg: float = 0.9042
    fr_pm: float = 0.9042
    fr_bls: float = 0.675
    forc_req: float = 0.0     # forcing req for bud burst
    # LAI
    x1nds: float = 0.2
    y1lai: float = 0.06
    x2nds: float = 0.5
    y2lai: float = 0.88
    laimx: float = 6.5
    srate: float = 1.0
    frz_th: float = -5.0
    frz_ldr: float = 0.01
    heat_th: float = 30.0
    ht_ldr: float = 0.1
    # DM Production
    tbrue: float = 0.0
    tp1rue: float = 15.0
    tp2rue: float = 22.0
    tcrue: float = 35.0
    kpar: float = 0.65
    irue: float = 2.2
    himax: float = 0.5
    himin: float = 0.1
    gcc: float = 1.0
    c3c4: float = 0.8         # 0.8=C3, 0.4=C4
    # Water relations
    de_port_init: float = 200.0
    meed: float = 1000.0
    tec_ref: float = 5.8
    wssg: float = 0.3
    wssl: float = 0.4
    wssd: float = 0.4
    fr_brg: float = 0.055
    fr_trg: float = 0.675
    # Yield / salinity
    mc: float = 12.0          # moisture content %
    salt_th: float = 6.0
    salt_slope: float = 10.0


# ─────────────────────────────────────────────
#  Daily state (mutable during simulation)
# ─────────────────────────────────────────────

@dataclass
class State:
    # Phenology
    nds: float = 0.0
    das: int = 0
    dap: int = 0
    ctu: float = 0.0
    mat: int = 0
    dtu: float = 0.0
    # LAI
    lai: float = 0.0
    lai1: float = 0.0
    lai2: float = 0.0
    bls_lai: float = 0.0
    mxx_lai: float = 0.0
    glai: float = 0.0
    dlai: float = 0.0
    # DM
    wveg: float = 1.0
    wgrn: float = 0.0
    wtop: float = 1.0
    sgr: float = 0.0
    ddmp: float = 0.0
    hi: float = 0.0
    transl: float = 0.0
    fint: float = 0.0
    tcfrue: float = 0.0
    bsg_dm: float = 0.0
    trl_dm: float = 0.0
    sum_fint: float = 0.0
    sum_ipar: float = 0.0
    avg_fint: float = 0.0
    clip_count: int = 0
    dor_doy: int = 400
    # Water
    atsw: float = 0.0
    atsw1: float = 0.0
    atsw60: float = 0.0
    ttsw: float = 0.0
    ttsw1: float = 0.0
    ttsw60: float = 0.0
    ftsw: float = 1.0
    ftsw1: float = 1.0
    wstorg: float = 0.0
    deport: float = 200.0
    drain: float = 0.0
    drain1: float = 0.0
    drain60: float = 0.0
    runof: float = 0.0
    irgw: float = 0.0
    irgno: int = 0
    sevp: float = 0.0
    tr: float = 0.0
    pet: float = 0.0
    dyse: float = 1.0
    wat1: float = 0.0
    wat60: float = 0.0
    # Stress factors
    wsfl: float = 1.0
    wsfg: float = 1.0
    wsfds: float = 1.0
    # Cumulative
    c_rain: float = 0.0
    c_irgw: float = 0.0
    c_runof: float = 0.0
    ce: float = 0.0
    ctr: float = 0.0
    iso_lwat: float = 0.0
    # WF green/blue
    smg: float = 0.0
    smb: float = 0.0
    sm: float = 0.0
    wstorg_g: float = 0.0
    wstorg_b: float = 0.0
    sum_eg: float = 0.0
    sum_eb: float = 0.0
    sum_tg: float = 0.0
    sum_tb: float = 0.0
    # Environmental sums
    dayt: int = 0
    sraint: float = 0.0
    stmint: float = 0.0
    stmaxt: float = 0.0
    ssradt: float = 0.0
    sumett: float = 0.0
    day2: int = 0
    srain2: float = 0.0
    stmin2: float = 0.0
    stmax2: float = 0.0
    ssrad2: float = 0.0
    sumet2: float = 0.0
    day3: int = 0
    srain3: float = 0.0
    stmin3: float = 0.0
    stmax3: float = 0.0
    ssrad3: float = 0.0
    sumet3: float = 0.0
    # Saved milestones
    dt_bsg: int = 0
    dt_tsg: int = 0
    dt_har: int = 0
    pdoy_saved: int = 0
    snow: float = 0.0
    # Precomputed crop constants
    al: float = 0.0
    bl: float = 0.0
    pdhi: float = 0.0
    irue_adj: float = 0.0
    tec: float = 0.0
    grtdp: float = 0.0
    etlaimn: float = 0.0
    wat_dep: float = 0.0


# ─────────────────────────────────────────────
#  Helper math
# ─────────────────────────────────────────────

def _temp_fun(tmp, tb, tp1, tp2, tc):
    if tmp <= tb or tmp >= tc:
        return 0.0
    elif tmp < tp1:
        return (tmp - tb) / (tp1 - tb)
    elif tmp > tp2:
        return (tc - tmp) / (tc - tp2)
    else:
        return 1.0


# ─────────────────────────────────────────────
#  Sub-models
# ─────────────────────────────────────────────

def init_crop_constants(s: State, c: CropParams, loc: LocationParams):
    """Pre-compute crop constants (called once per season)."""
    # LAI logistic coefficients
    part1 = math.log((1 / c.y1lai - 1) / (1 / c.x1nds))
    part2 = math.log((1 / c.y2lai - 1) / (1 / c.x2nds))
    s.bl = (part2 - part1) / (c.x1nds - c.x2nds)
    s.al = part1 + s.bl * c.x1nds
    # RUE CO2 adjustment
    rue385 = 1.0 * (1 + c.c3c4 * (math.log(385 / 330) / math.log(10)))
    rue_co2 = 1.0 * (1 + c.c3c4 * (math.log(loc.co2 / 330) / math.log(10)))
    co2_rue = rue_co2 / rue385
    s.irue_adj = c.irue * co2_rue
    # PDHI
    s.pdhi = c.himax / (c.tu_har * (c.fr_tsg - c.fr_bsg))
    # TEC CO2 adjustment
    co2_tec = co2_rue
    s.tec = c.tec_ref * co2_tec
    # Root growth rate (mm per °C)
    s.grtdp = (c.meed - c.de_port_init) / ((c.fr_trg - c.fr_brg) * c.tu_har)
    s.etlaimn = 1.0 if c.de_port_init > 800 else 0.0


def init_soil(s: State, soil: SoilParams, manag: ManagParams, crop: CropParams):
    """Initialise soil water state."""
    cll = soil.dul - soil.extr
    s.deport = crop.de_port_init

    s.atsw = s.deport * soil.extr * manag.mai
    s.ttsw = s.deport * soil.extr
    s.ftsw = s.atsw / s.ttsw if s.ttsw > 0 else 1.0

    iso_total = soil.sol_dep * soil.extr * manag.mai
    s.wstorg = iso_total - s.atsw
    s.wstorg_g = s.wstorg
    s.wstorg_b = 0.0

    s.atsw1 = soil.dep1 * soil.extr * manag.mai1
    s.ttsw1 = soil.dep1 * soil.extr
    s.ftsw1 = s.atsw1 / s.ttsw1 if s.ttsw1 > 0 else 1.0
    wll1 = soil.dep1 * cll
    s.wat1 = wll1 + s.atsw1

    hyddep = min(600.0, soil.sol_dep)
    s.atsw60 = hyddep * soil.extr * manag.mai
    s.ttsw60 = hyddep * soil.extr
    wll60 = hyddep * cll
    s.wat60 = wll60 + s.atsw60

    s.smg = s.atsw
    s.smb = 0.0
    s.sm = s.smg
    s.iso_lwat = iso_total
    s.dyse = 1.0
    s.irgno = 0
    s.c_irgw = 0.0
    s.c_rain = 0.0
    s.c_runof = 0.0
    s.ce = 0.0
    s.ctr = 0.0
    s.wat_dep = 0.0


def step_phenology(s: State, c: CropParams, tmp: float, doy: int):
    tf = _temp_fun(tmp, c.tbd, c.tp1d, c.tp2d, c.tcd)
    s.dtu = (c.tp1d - c.tbd) * tf
    if s.nds > c.fr_emr:
        s.dtu *= s.wsfds
    s.ctu += s.dtu
    s.nds = s.ctu / c.tu_har
    s.dap += 1

    if s.nds < c.fr_bsg:
        s.dt_bsg = s.dap + 1
    if s.nds < c.fr_tsg:
        s.dt_tsg = s.dap + 1
    if s.nds < 1.0:
        s.dt_har = s.dap + 1

    if s.nds >= 1.0:
        s.mat = 1
    if doy == s.dor_doy:
        s.mat = 1


def step_lai(s: State, c: CropParams, tmin: float, tmax: float):
    s.glai = 0.0
    s.dlai = 0.0

    if c.fr_emr <= s.nds < c.fr_bls:
        x = s.nds
        s.lai2 = x / (x + math.exp(s.al - s.bl * x)) * c.laimx
        s.glai = (s.lai2 - s.lai1) * s.wsfl
        s.lai1 = s.lai2
        s.bls_lai = s.lai
    elif s.nds >= c.fr_bls:
        denom = 1.0 - c.fr_bls
        ratio = (1.000001 - s.nds) / denom if denom > 0 else 0.0
        s.lai2 = s.bls_lai * (ratio ** c.srate)
        s.dlai = (s.lai - s.lai2) * s.wsfds

    # Frost
    dlai_f = 0.0
    if s.nds > c.fr_emr and tmin < c.frz_th:
        frstf = abs(tmin - c.frz_th) * c.frz_ldr
        frstf = max(0.0, min(1.0, frstf))
        dlai_f = s.lai * frstf
    if s.dlai < dlai_f:
        s.dlai = dlai_f

    # Heat
    dlai_h = s.dlai
    if s.nds > c.fr_emr and tmax > c.heat_th:
        heatf = 1.0 + (tmax - c.heat_th) * c.ht_ldr
        heatf = max(1.0, heatf)
        dlai_h = s.dlai * heatf
    if s.dlai < dlai_h:
        s.dlai = dlai_h

    s.lai = max(0.0, s.lai + s.glai - s.dlai)
    if s.lai > s.mxx_lai:
        s.mxx_lai = s.lai


def step_dm(s: State, c: CropParams, srad: float, tmp: float):
    tf = _temp_fun(tmp, c.tbrue, c.tp1rue, c.tp2rue, c.tcrue)
    s.tcfrue = tf
    rue = s.irue_adj * tf * s.wsfg
    if s.nds < c.fr_emr or s.nds > c.fr_pm:
        rue = 0.0

    s.fint = 1.0 - math.exp(-c.kpar * s.lai)
    s.ddmp = srad * 0.48 * s.fint * rue

    s.hi = s.wgrn / s.wtop if s.wtop > 0 else 0.0
    s.transl = 0.0
    s.sgr = 0.0

    if s.nds < c.fr_bsg:
        s.bsg_dm = s.wtop
        s.trl_dm = s.bsg_dm * c.himin
    elif c.fr_bsg <= s.nds <= c.fr_tsg:
        dhi = s.pdhi * s.dtu
        s.sgr = dhi * (s.wtop + s.ddmp) + s.ddmp * s.hi
        if s.hi >= c.himax:
            s.sgr = 0.0
        if (s.sgr / c.gcc) > s.ddmp:
            s.transl = (s.sgr / c.gcc) - s.ddmp
            s.transl = min(s.transl, s.trl_dm)
        else:
            s.transl = 0.0
        s.trl_dm -= s.transl
        if s.sgr > (s.ddmp + s.transl) * c.gcc:
            s.sgr = (s.ddmp + s.transl) * c.gcc

    s.wgrn += s.sgr
    s.wveg += s.ddmp - (s.sgr / c.gcc)
    s.wtop = s.wveg + s.wgrn

    s.sum_fint += s.fint
    s.avg_fint = s.sum_fint / s.dap if s.dap > 0 else 0.0
    s.sum_ipar += srad * 0.48


def step_soil_water(s: State, c: CropParams, soil: SoilParams,
                    manag: ManagParams, rain: float, tmax: float,
                    tmin: float, srad: float, loc: LocationParams):
    cll = soil.dul - soil.extr
    ket = 0.5
    calb = 0.23
    eosmin = 1.5
    wetwat = 10.0
    hyddep = min(600.0, soil.sol_dep)

    # LAI for evaporation
    etlai = s.bls_lai if s.nds >= c.fr_bls else s.lai
    etlai = max(etlai, s.etlaimn)

    # Drainage
    s.drain1 = max(0.0, (s.atsw1 - s.ttsw1) * soil.drain_f) if s.atsw1 > s.ttsw1 else 0.0
    s.drain = max(0.0, (s.atsw - s.ttsw) * soil.drain_f) if s.atsw > s.ttsw else 0.0
    s.drain60 = max(0.0, (s.atsw60 - s.ttsw60) * soil.drain_f) if s.atsw60 > s.ttsw60 else 0.0

    ewat_prev = s.wstorg * 0.01  # placeholder; recomputed below after root growth
    s.wstorg = max(0.0, s.wstorg + s.drain - ewat_prev)

    dg = s.drain * s.smg / (s.sm + 1e-6)
    db = s.drain * s.smb / (s.sm + 1e-6)

    # Irrigation
    s.irgw = 0.0
    if manag.water == 1 and s.ftsw <= manag.irg_lvl and 0 < s.nds < 0.95 * c.fr_pm:
        s.irgw = s.ttsw - s.atsw
        s.irgno += 1

    # Rice water balance
    if manag.min_wh > 0:
        s.wat_dep = max(0.0, s.wat1 - s.drain1 - soil.dep1 * soil.sat)
        if manag.water == 1 and s.wat_dep <= manag.min_wh and 0 < s.nds < 0.95 * c.fr_tsg:
            s.irgw = manag.max_wh - s.wat_dep
            s.irgno += 1

    # Root growth
    grtd = s.grtdp * s.dtu
    if s.nds < c.fr_brg or s.nds > c.fr_trg:
        grtd = 0.0
    if s.ddmp == 0:
        grtd = 0.0
    if s.deport >= soil.sol_dep or s.deport >= c.meed:
        grtd = 0.0
    if s.wstorg <= 0:
        grtd = 0.0
    s.deport += grtd

    ewat = grtd * soil.extr
    ewat = min(ewat, s.wstorg)
    s.wstorg = max(0.0, s.wstorg + s.drain - ewat)
    nwg = ewat * s.wstorg_g / (s.wstorg + ewat + 1e-6)
    nwb = ewat * s.wstorg_b / (s.wstorg + ewat + 1e-6)
    s.wstorg_g = max(0.0, s.wstorg_g + dg - nwg)
    s.wstorg_b = max(0.0, s.wstorg_b + db - nwb)

    # Runoff (SCS curve number)
    s.runof = 0.0
    rain2 = rain
    if (manag.water in (1, 2)) and manag.min_wh == 0:
        cn3 = soil.cn2 * math.exp(0.00673 * (100 - soil.cn2))
        cn2s = 0.333 * (cn3 - soil.cn2) * (1 - 2 * math.exp(-13.86 * soil.slope)) + soil.cn2
        cover = (1 - math.exp(-ket * etlai)) * 100
        cn2c = cn2s - cover * 0.25
        if (cn2s - cn2c) > 20:
            cn2c = cn2s - 20
        cn1_num = 20 * (100 - cn2c)
        cn1_den = 100 - cn2c + math.exp(2.533 - 0.0636 * (100 - cn2c))
        cn1 = max(0.0001, cn2c - cn1_num / cn1_den)
        smax = 254 * (100 / cn1 - 1)
        smc_fac = max(0.0, 1 - s.atsw60 / (1.12 * s.ttsw60))
        s_val = smax * smc_fac
        if rain2 > 0.2 * s_val:
            s.runof = ((rain2 - 0.2 * s_val) ** 2) / (rain2 + 0.8 * s_val)

    # Saturated runoff
    wsat60 = hyddep * soil.sat
    if (s.wat60 - s.drain60 - s.runof) > wsat60 and manag.min_wh == 0:
        runof60 = max(0.0, (s.wat60 - wsat60 - s.drain60 - s.runof) * soil.s_drain_f)
        s.runof += runof60

    s.c_rain += rain
    s.c_runof += s.runof

    # Potential ET (Priestley-Taylor style)
    td = 0.6 * tmax + 0.4 * tmin
    albedo = calb * (1 - math.exp(-ket * etlai)) + soil.salb * math.exp(-ket * etlai)
    eeq = srad * (0.004876 - 0.004374 * albedo) * (td + 29)
    s.pet = eeq * 1.1
    if tmax > 34:
        s.pet = eeq * ((tmax - 34) * 0.05 + 1.1)
    if tmax < 5:
        s.pet = eeq * 0.01 * math.exp(0.18 * (tmax + 20))

    # Soil evaporation
    eos = s.pet * math.exp(-ket * etlai)
    if s.pet > eosmin and eos < eosmin:
        eos = eosmin
    s.sevp = eos
    if (rain + s.irgw) > wetwat:
        s.dyse = 1.0
    if s.dyse > 1 or s.ftsw < 0.5 or s.atsw1 <= 1:
        s.sevp = eos * ((s.dyse + 1) ** 0.5 - s.dyse ** 0.5)
        s.dyse += 1
    s.ce += s.sevp

    # Transpiration
    vptmin = 0.6108 * math.exp(17.27 * tmin / (tmin + 237.3))
    vptmax = 0.6108 * math.exp(17.27 * tmax / (tmax + 237.3))
    vpd = loc.vpdf * (vptmax - vptmin)
    s.tr = max(0.0, s.ddmp * vpd / s.tec) if s.tec > 0 else 0.0
    s.ctr += s.tr

    if s.deport <= soil.dep1:
        tr1 = s.tr
    else:
        rt1 = 1.0 if s.ftsw1 > c.wssg else s.ftsw1 / c.wssg
        tr1 = s.tr * rt1

    # Update layers
    s.atsw1 = max(0.0, s.atsw1 + rain + s.irgw - s.drain1 - s.runof - tr1 - s.sevp)
    s.ftsw1 = s.atsw1 / s.ttsw1 if s.ttsw1 > 0 else 0.0
    wll1 = soil.dep1 * cll
    s.wat1 = wll1 + s.atsw1

    s.atsw = max(0.0, s.atsw + rain + s.irgw + ewat - s.drain - s.runof - s.tr - s.sevp)
    s.ttsw = s.deport * soil.extr
    s.ftsw = s.atsw / s.ttsw if s.ttsw > 0 else 0.0

    s.atsw60 = max(0.0, s.atsw60 + rain + s.irgw - s.drain60 - s.runof - s.tr - s.sevp)
    wll60 = hyddep * cll
    s.wat60 = wll60 + s.atsw60

    # Green/blue water footprint
    rg = s.runof * rain / (rain + s.irgw + 1e-5)
    rb = s.runof * s.irgw / (rain + s.irgw + 1e-5)
    eg = s.sevp * s.smg / (s.sm + 1e-6)
    eb = s.sevp * s.smb / (s.sm + 1e-6)
    tg = s.tr * s.smg / (s.sm + 1e-6)
    tb = s.tr * s.smb / (s.sm + 1e-6)

    s.smg = max(0.0, s.smg + rain + nwg - dg - rg - tg - eg)
    s.smb = max(0.0, s.smb + s.irgw + nwb - db - rb - tb - eb)
    s.sm = s.smg + s.smb
    s.sum_eg += eg
    s.sum_eb += eb
    s.sum_tg += tg
    s.sum_tb += tb
    s.c_irgw += s.irgw

    # Stress factors
    s.wsfl = 1.0 if s.ftsw > c.wssl else s.ftsw / c.wssl
    s.wsfg = 1.0 if s.ftsw > c.wssg else s.ftsw / c.wssg
    s.wsfds = (1 - s.wsfg) * c.wssd + 1.0

    watrl = s.deport * cll + s.atsw
    wsatrl = s.deport * soil.sat
    if watrl > 0.99 * wsatrl and manag.min_wh == 0:
        s.wsfg = 0.0
        s.wsfl = 0.0


# ─────────────────────────────────────────────
#  Main simulation engine
# ─────────────────────────────────────────────

def run_season(
    weather_df: pd.DataFrame,
    loc: LocationParams,
    manag: ManagParams,
    soil: SoilParams,
    crop: CropParams,
) -> tuple[list[dict], dict]:
    """
    Run one season.
    weather_df must have columns: year, doy, srad, tmax, tmin, rain
    Returns (daily_records, summary_dict)
    """
    s = State()
    init_crop_constants(s, crop, loc)
    if manag.water in (1, 2):
        init_soil(s, soil, manag, crop)
    s.dor_doy = manag.stop_doy

    # Apply climate change
    wdf = weather_df.copy()
    wdf['tmax'] = wdf['tmax'] + loc.tchng
    wdf['tmin'] = wdf['tmin'] + loc.tchng
    wdf['rain'] = wdf['rain'] * loc.pchng

    # Snow melt
    snow = 0.0
    processed_rain = []
    for _, row in wdf.iterrows():
        r = row['rain']
        snomlt = 0.0
        if row['tmax'] <= 1:
            snow += r
            r = 0.0
        elif row['tmax'] > 1 and snow > 0:
            snomlt = row['tmax'] + r * 0.4
            snomlt = min(snomlt, snow)
            snow -= snomlt
            r = r + snomlt
        processed_rain.append(r)
    wdf['rain_eff'] = processed_rain

    # Find sowing date window
    mask_start = (wdf['year'] == manag.pyear) & (wdf['doy'] >= manag.pdoy)
    if not mask_start.any():
        return [], {"error": f"Sowing DOY {manag.pdoy} not found in year {manag.pyear}"}

    start_idx = wdf[mask_start].index[0]
    s.pdoy_saved = manag.pdoy

    daily_records = []

    for idx in range(start_idx, len(wdf)):
        row = wdf.iloc[idx]
        yr = int(row['year'])
        doy = int(row['doy'])
        srad = float(row['srad'])
        tmax = float(row['tmax'])
        tmin = float(row['tmin'])
        tmp = (tmax + tmin) / 2.0
        rain = float(row['rain_eff'])

        # Phenology
        step_phenology(s, crop, tmp, doy)
        # LAI
        step_lai(s, crop, tmin, tmax)
        # DM
        step_dm(s, crop, srad, tmp)
        # Soil water
        if manag.water in (1, 2):
            step_soil_water(s, crop, soil, manag, rain, tmax, tmin, srad, loc)
        else:
            # rainfed: still track rain
            s.c_rain += rain

        # Environmental accumulators
        s.dayt += 1
        s.sraint += rain
        s.stmint += tmin
        s.stmaxt += tmax
        s.ssradt += srad
        s.sumett += s.sevp + s.tr
        if s.nds <= crop.fr_bsg:
            s.day2 += 1
            s.srain2 += rain
            s.stmin2 += tmin
            s.stmax2 += tmax
            s.ssrad2 += srad
            s.sumet2 += s.sevp + s.tr
        if crop.fr_bsg < s.nds <= 1.0:
            s.day3 += 1
            s.srain3 += rain
            s.stmin3 += tmin
            s.stmax3 += tmax
            s.ssrad3 += srad
            s.sumet3 += s.sevp + s.tr

        # Record daily output
        daily_records.append({
            'year': yr, 'doy': doy, 'dap': s.dap, 'tmp': round(tmp, 2),
            'dtu': round(s.dtu, 3), 'nds': round(s.nds, 4),
            'lai': round(s.lai, 4), 'tcfrue': round(s.tcfrue, 3),
            'fint': round(s.fint, 4), 'ddmp': round(s.ddmp, 3),
            'sgr': round(s.sgr, 3), 'wveg': round(s.wveg, 2),
            'wgrn': round(s.wgrn, 2), 'wtop': round(s.wtop, 2),
            'deport': round(s.deport, 1), 'rain': round(rain, 2),
            'irgw': round(s.irgw, 2), 'runof': round(s.runof, 3),
            'pet': round(s.pet, 3), 'sevp': round(s.sevp, 3),
            'tr': round(s.tr, 3), 'drain': round(s.drain, 3),
            'atsw': round(s.atsw, 2), 'ftsw': round(s.ftsw, 4),
            'c_rain': round(s.c_rain, 1), 'c_irgw': round(s.c_irgw, 1),
            'irgno': s.irgno, 'c_runof': round(s.c_runof, 2),
            'ce': round(s.ce, 2), 'ctr': round(s.ctr, 2),
            'wstorg': round(s.wstorg, 2), 'wat_dep': round(s.wat_dep, 2),
            'wsfl': round(s.wsfl, 3), 'wsfg': round(s.wsfg, 3),
        })

        # Forage clipping
        if manag.clip_no > 0:
            if doy > 166 and tmin < -2.8:
                s.mat = 1
                s.dor_doy = doy
            elif s.mat == 1 and doy != manag.stop_doy:
                s.clip_count += 1
                if s.clip_count < manag.clip_no:
                    s.mat = 0
                    s.nds = 0.0
                    s.ctu = 0.0
                    s.lai = 0.0
                    s.lai1 = 0.0
                    s.lai2 = 0.0

        if s.mat == 1:
            break

    # ── Summary ──────────────────────────────
    wgrn = s.wgrn if s.wgrn > 0 else 0.00001
    ec = soil.ec
    salt_slope = crop.salt_slope / 100.0
    ry_salt = 1.0 if ec <= crop.salt_th else max(0.0, 1 - salt_slope * (ec - crop.salt_th))
    y_salt = wgrn * ry_salt
    y_wet = y_salt / (1 - crop.mc / 100) * 10  # kg/ha

    wi = s.iso_lwat + s.c_rain + s.c_irgw - s.atsw
    et = s.ce + s.ctr
    summary = {
        'year': manag.pyear,
        'pdoy': s.pdoy_saved,
        'dt_bsg': s.dt_bsg,
        'dt_tsg': s.dt_tsg,
        'dt_har': s.dt_har,
        'wtop': round(s.wtop, 1),
        'wgrn': round(s.wgrn, 1),
        'hi': round(s.wgrn / s.wtop, 3) if s.wtop > 0 else 0,
        'iso_lwat': round(s.iso_lwat, 1),
        'c_rain': round(s.c_rain, 1),
        'c_irgw': round(s.c_irgw, 1),
        'irgno': s.irgno,
        'fatsw': round(s.atsw, 1),
        'c_runof': round(s.c_runof, 1),
        'ce': round(s.ce, 1),
        'ctr': round(s.ctr, 1),
        'cdrain': round(s.wstorg, 1),
        'et': round(et, 1),
        'e_et': round(s.ce / et, 3) if et > 0 else 0,
        'cum_ipar': round(s.sum_ipar, 1),
        'fi': round(s.avg_fint, 3),
        'rue': round(s.wtop / (s.sum_ipar * s.avg_fint + 1e-7), 3),
        'wi': round(wi, 1),
        'ft': round(s.ctr / (wi + 1e-6), 3),
        'te': round(s.wtop / (s.ctr + 1e-6), 3),
        'dor_doy': s.dor_doy,
        'mxlai': round(s.mxx_lai, 3),
        'y_salt': round(y_salt, 1),
        'y_wet': round(y_wet, 1),
        'eg': round(s.sum_eg, 1),
        'eb': round(s.sum_eb, 1),
        'tg': round(s.sum_tg, 1),
        'tb': round(s.sum_tb, 1),
        'wfg': round((s.sum_eg + s.sum_tg) * 10 / (y_wet / 1000), 1) if y_wet > 0 else -99,
        'wfb': round((s.sum_eb + s.sum_tb) * 10 / (y_wet / 1000), 1) if y_wet > 0 else -99,
        # Env. summaries
        'rain_t': round(s.sraint, 1),
        'tmin_t': round(s.stmint / max(s.dayt, 1), 2),
        'tmax_t': round(s.stmaxt / max(s.dayt, 1), 2),
        'srad_t': round(s.ssradt, 1),
        'sumet_t': round(s.sumett, 1),
        'rain2': round(s.srain2, 1),
        'tmin2': round(s.stmin2 / max(s.day2, 1), 2),
        'tmax2': round(s.stmax2 / max(s.day2, 1), 2),
        'srad2': round(s.ssrad2, 1),
        'sumet2': round(s.sumet2, 1),
        'rain3': round(s.srain3, 1),
        'tmin3': round(s.stmin3 / max(s.day3, 1), 2),
        'tmax3': round(s.stmax3 / max(s.day3, 1), 2),
        'srad3': round(s.ssrad3, 1),
        'sumet3': round(s.sumet3, 1),
    }
    return daily_records, summary

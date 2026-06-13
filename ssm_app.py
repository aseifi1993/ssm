"""
SSM-iCrop2 Web Application — Streamlit UI
Run with:  streamlit run app.py
"""

import streamlit as st
import pandas as pd
import numpy as np
import plotly.graph_objects as go
import plotly.express as px
from plotly.subplots import make_subplots
import io, json, math
from simulator import (
    LocationParams, ManagParams, SoilParams, CropParams, run_season
)

# ── Default crop presets (wheat) ──────────────────────────────────────────────
WHEAT_PRESET = dict(
    name="Wheat", tbd=0, tp1d=25, tp2d=28, tcd=40,
    tu_har=2400, fr_emr=0.055, fr_bsg=0.675, fr_tsg=0.9042,
    fr_pm=0.9042, fr_bls=0.675, forc_req=0,
    x1nds=0.2, y1lai=0.06, x2nds=0.5, y2lai=0.88,
    laimx=6.5, srate=1.0, frz_th=-5, frz_ldr=0.01,
    heat_th=30, ht_ldr=0.1,
    tbrue=0, tp1rue=15, tp2rue=22, tcrue=35,
    kpar=0.65, irue=2.2, himax=0.5, himin=0.1, gcc=1.0, c3c4=0.8,
    de_port_init=200, meed=1000, tec_ref=5.8,
    wssg=0.3, wssl=0.4, wssd=0.4, fr_brg=0.055, fr_trg=0.675,
    mc=12, salt_th=6, salt_slope=10,
)
MAIZE_PRESET = dict(
    name="Maize", tbd=8, tp1d=34, tp2d=37, tcd=45,
    tu_har=1600, fr_emr=0.05, fr_bsg=0.55, fr_tsg=0.9,
    fr_pm=0.9, fr_bls=0.55, forc_req=0,
    x1nds=0.15, y1lai=0.05, x2nds=0.45, y2lai=0.85,
    laimx=5.0, srate=1.5, frz_th=-1, frz_ldr=0.05,
    heat_th=35, ht_ldr=0.15,
    tbrue=8, tp1rue=28, tp2rue=34, tcrue=44,
    kpar=0.65, irue=3.0, himax=0.55, himin=0.1, gcc=1.0, c3c4=0.4,
    de_port_init=150, meed=1200, tec_ref=8.0,
    wssg=0.35, wssl=0.45, wssd=0.5, fr_brg=0.05, fr_trg=0.55,
    mc=14, salt_th=1.7, salt_slope=12,
)
SOYBEAN_PRESET = dict(
    name="Soybean", tbd=6, tp1d=30, tp2d=35, tcd=43,
    tu_har=1700, fr_emr=0.055, fr_bsg=0.6, fr_tsg=0.95,
    fr_pm=0.95, fr_bls=0.6, forc_req=0,
    x1nds=0.2, y1lai=0.06, x2nds=0.5, y2lai=0.88,
    laimx=6.0, srate=1.2, frz_th=-2, frz_ldr=0.03,
    heat_th=32, ht_ldr=0.12,
    tbrue=6, tp1rue=26, tp2rue=32, tcrue=42,
    kpar=0.7, irue=2.5, himax=0.5, himin=0.1, gcc=1.0, c3c4=0.8,
    de_port_init=150, meed=900, tec_ref=5.5,
    wssg=0.3, wssl=0.4, wssd=0.4, fr_brg=0.055, fr_trg=0.6,
    mc=13, salt_th=5.0, salt_slope=20,
)
CROP_PRESETS = {"Wheat": WHEAT_PRESET, "Maize": MAIZE_PRESET, "Soybean": SOYBEAN_PRESET}

# ── Page config ───────────────────────────────────────────────────────────────
st.set_page_config(
    page_title="SSM-iCrop2",
    page_icon="🌾",
    layout="wide",
    initial_sidebar_state="expanded",
)

# ── Custom CSS ────────────────────────────────────────────────────────────────
st.markdown("""
<style>
    .main-header {
        background: linear-gradient(135deg, #1a5276, #27ae60);
        color: white; padding: 1.2rem 1.5rem; border-radius: 10px;
        margin-bottom: 1rem;
    }
    .metric-card {
        background: #f8f9fa; border-left: 4px solid #27ae60;
        padding: 0.6rem 1rem; border-radius: 6px; margin: 0.3rem 0;
    }
    .section-header {
        background: #eaf4fb; padding: 0.4rem 0.8rem;
        border-radius: 6px; font-weight: 600; color: #1a5276;
        margin: 0.8rem 0 0.4rem 0;
    }
    .stTabs [data-baseweb="tab-list"] { gap: 8px; }
    .stTabs [data-baseweb="tab"] {
        background: #eaf4fb; border-radius: 6px 6px 0 0;
        padding: 0.3rem 1rem; font-weight: 500;
    }
</style>
""", unsafe_allow_html=True)

st.markdown("""
<div class="main-header">
    <h2 style="margin:0">🌾 SSM-iCrop2 Web Application</h2>
    <p style="margin:0.3rem 0 0 0; opacity:0.85">
        Simple Simulation Model for Diverse Crop Species — Soltani et al. (2020)
    </p>
</div>
""", unsafe_allow_html=True)

# ═══════════════════════════════════════════════════════════════════════════════
#  SIDEBAR — All inputs
# ═══════════════════════════════════════════════════════════════════════════════
with st.sidebar:
    st.markdown("## ⚙️ Input Parameters")

    # ── Weather file ──────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">📁 Weather Data</div>', unsafe_allow_html=True)
    wth_file = st.file_uploader(
        "Upload weather file (Excel or CSV)",
        type=["xlsx", "xls", "csv"],
        help="Columns order: year, doy, srad, tmax, tmin, rain"
    )
    if wth_file:
        st.success(f"✅ {wth_file.name}")

    st.markdown("---")

    # ── Location ──────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">📍 Location</div>', unsafe_allow_html=True)
    loc_name = st.text_input("Location name", "Tabriz")
    lat      = st.number_input("Latitude (°)", value=38.08, step=0.01)
    vpdf     = st.number_input("VPD factor", value=0.75, min_value=0.1, max_value=1.0, step=0.05)
    co2      = st.number_input("CO₂ concentration (ppm)", value=410.0, step=10.0)

    st.markdown("**Climate change adjustments**")
    tchng = st.slider("ΔT temperature (°C)", -5.0, 5.0, 0.0, 0.5)
    pchng = st.slider("Precipitation multiplier", 0.5, 1.5, 1.0, 0.05)

    st.markdown("---")

    # ── Management ────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">🌱 Management</div>', unsafe_allow_html=True)
    pyear    = st.number_input("Simulation year", value=2020, step=1)
    pdoy     = st.number_input("Planting DOY", value=280, min_value=1, max_value=365)
    sim_doy  = st.number_input("Simulation start DOY", value=270, min_value=1, max_value=365)

    fix_find = st.selectbox("Sowing date rule", options=[
        (0, "0 — Fixed sowing date"),
        (1, "1 — 5-day rain-free period"),
        (2, "2 — Rain-free + T > threshold"),
        (3, "3 — Rain-free + T < threshold"),
        (4, "4 — FTSW1 ≥ threshold"),
        (5, "5 — FTSW1 ≤ threshold"),
        (6, "6 — Cumulative rain ≥ threshold"),
        (7, "7 — Cum. rain + T < threshold"),
    ], format_func=lambda x: x[1])[0]

    water_opt = st.selectbox("Water management", [
        (0, "0 — Rainfed (no soil water)"),
        (1, "1 — Auto irrigation"),
        (2, "2 — Rainfed (with soil water balance)"),
    ], format_func=lambda x: x[1])[0]

    irg_lvl  = st.slider("Irrigation trigger FTSW", 0.1, 0.9, 0.5, 0.05,
                          disabled=(water_opt != 1))
    stop_doy = st.number_input("Force-stop DOY (400=disabled)", value=400, min_value=1, max_value=400)
    clip_no  = st.number_input("Forage clipping number (0=disabled)", value=0, min_value=0, max_value=10)

    st.markdown("---")

    # ── Soil ──────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">🪨 Soil</div>', unsafe_allow_html=True)
    sol_name = st.text_input("Soil name", "Clay loam")
    sol_dep  = st.number_input("Total soil depth (mm)", value=1200.0, step=50.0)
    dep1     = st.number_input("Top layer depth (mm)", value=150.0, step=10.0)
    salb     = st.number_input("Soil albedo", value=0.13, step=0.01)
    cn2      = st.number_input("Curve number (CN2)", value=75.0, step=1.0)
    drain_f  = st.slider("Drainage fraction", 0.0, 1.0, 0.5, 0.05)
    sat      = st.number_input("Saturation (mm/mm)", value=0.50, step=0.01)
    dul      = st.number_input("Drained upper limit (mm/mm)", value=0.32, step=0.01)
    extr     = st.number_input("Extractable water (mm/mm)", value=0.15, step=0.01)
    slope    = st.number_input("Slope (m/m)", value=0.005, step=0.001, format="%.3f")
    ec       = st.number_input("EC (dS/m)", value=0.0, step=0.1)
    mai      = st.slider("Initial soil water fraction (full profile)", 0.0, 1.0, 0.5, 0.05)
    mai1     = st.slider("Initial soil water fraction (top layer)", 0.0, 1.0, 0.5, 0.05)

    st.markdown("---")

    # ── Crop ──────────────────────────────────────────────────────────────────
    st.markdown('<div class="section-header">🌿 Crop / Cultivar</div>', unsafe_allow_html=True)
    preset_name = st.selectbox("Load preset", ["Custom"] + list(CROP_PRESETS.keys()))

    if preset_name != "Custom":
        preset = CROP_PRESETS[preset_name]
    else:
        preset = WHEAT_PRESET  # default values for custom

    with st.expander("📐 Phenology parameters", expanded=False):
        cr_name  = st.text_input("Crop name", preset["name"])
        tbd      = st.number_input("Base temp TBD (°C)",  value=float(preset["tbd"]))
        tp1d     = st.number_input("Lower opt temp TP1D (°C)", value=float(preset["tp1d"]))
        tp2d     = st.number_input("Upper opt temp TP2D (°C)", value=float(preset["tp2d"]))
        tcd      = st.number_input("Ceiling temp TCD (°C)", value=float(preset["tcd"]))
        tu_har   = st.number_input("TU to harvest (°C·d)", value=float(preset["tu_har"]))
        fr_emr   = st.number_input("Fraction TU to EMR", value=float(preset["fr_emr"]), format="%.4f")
        fr_bsg   = st.number_input("Fraction TU to BSG", value=float(preset["fr_bsg"]), format="%.4f")
        fr_tsg   = st.number_input("Fraction TU to TSG", value=float(preset["fr_tsg"]), format="%.4f")
        fr_pm    = st.number_input("Fraction TU to PM",  value=float(preset["fr_pm"]),  format="%.4f")
        fr_bls   = st.number_input("Fraction TU to BLS", value=float(preset["fr_bls"]), format="%.4f")

    with st.expander("🌿 LAI parameters", expanded=False):
        x1nds   = st.number_input("x1 NDS", value=float(preset["x1nds"]), format="%.3f")
        y1lai   = st.number_input("y1 LAI", value=float(preset["y1lai"]), format="%.3f")
        x2nds   = st.number_input("x2 NDS", value=float(preset["x2nds"]), format="%.3f")
        y2lai   = st.number_input("y2 LAI", value=float(preset["y2lai"]), format="%.3f")
        laimx   = st.number_input("Max LAI", value=float(preset["laimx"]), step=0.1)
        srate   = st.number_input("Senescence rate coeff", value=float(preset["srate"]), step=0.1)
        frz_th  = st.number_input("Frost threshold (°C)", value=float(preset["frz_th"]))
        frz_ldr = st.number_input("Frost leaf death rate", value=float(preset["frz_ldr"]), format="%.3f")
        heat_th = st.number_input("Heat threshold (°C)", value=float(preset["heat_th"]))
        ht_ldr  = st.number_input("Heat senescence rate", value=float(preset["ht_ldr"]), format="%.3f")

    with st.expander("☀️ DM production parameters", expanded=False):
        tbrue   = st.number_input("Base temp TBRUE (°C)", value=float(preset["tbrue"]))
        tp1rue  = st.number_input("Lower opt temp TP1RUE (°C)", value=float(preset["tp1rue"]))
        tp2rue  = st.number_input("Upper opt temp TP2RUE (°C)", value=float(preset["tp2rue"]))
        tcrue   = st.number_input("Ceiling temp TCRUE (°C)", value=float(preset["tcrue"]))
        kpar    = st.number_input("KPAR extinction coeff", value=float(preset["kpar"]), format="%.3f")
        irue    = st.number_input("RUE (g MJ⁻¹)", value=float(preset["irue"]), step=0.1)
        c3c4    = st.number_input("C3/C4 CO₂ response (0.8=C3, 0.4=C4)", value=float(preset["c3c4"]), step=0.1)
        himax   = st.number_input("Max harvest index HImax", value=float(preset["himax"]), step=0.01)
        himin   = st.number_input("Min HI (translocation fraction)", value=float(preset["himin"]), step=0.01)
        gcc     = st.number_input("Grain conversion coeff GCC", value=float(preset["gcc"]), step=0.05)

    with st.expander("💧 Water relations", expanded=False):
        de_port_init = st.number_input("Initial root depth (mm)", value=float(preset["de_port_init"]))
        meed         = st.number_input("Max effective root depth (mm)", value=float(preset["meed"]))
        tec_ref      = st.number_input("Transpiration efficiency coeff TEC (Pa)", value=float(preset["tec_ref"]), step=0.1)
        wssg         = st.number_input("FTSW threshold for DM (WSSG)", value=float(preset["wssg"]), step=0.01)
        wssl         = st.number_input("FTSW threshold for LAI (WSSL)", value=float(preset["wssl"]), step=0.01)
        wssd         = st.number_input("Dev. water stress coeff (WSSD)", value=float(preset["wssd"]), step=0.01)
        fr_brg       = st.number_input("Fraction TU to BRG", value=float(preset["fr_brg"]), format="%.4f")
        fr_trg       = st.number_input("Fraction TU to TRG", value=float(preset["fr_trg"]), format="%.4f")

    with st.expander("🧂 Yield & Salinity", expanded=False):
        mc         = st.number_input("Moisture content %", value=float(preset["mc"]), step=0.5)
        salt_th    = st.number_input("Salinity threshold (dS/m)", value=float(preset["salt_th"]), step=0.1)
        salt_slope = st.number_input("Salinity yield slope (%/dS/m)", value=float(preset["salt_slope"]), step=0.5)

    st.markdown("---")
    run_btn = st.button("▶️ Run Simulation", type="primary", use_container_width=True)


# ═══════════════════════════════════════════════════════════════════════════════
#  Helper — load weather
# ═══════════════════════════════════════════════════════════════════════════════
@st.cache_data
def load_weather(file_bytes, fname):
    if fname.endswith(".csv"):
        df = pd.read_csv(io.BytesIO(file_bytes), header=None)
    else:
        df = pd.read_excel(io.BytesIO(file_bytes), header=None)
    df.columns = ['year','doy','srad','tmax','tmin','rain'] + list(df.columns[6:])
    df = df[['year','doy','srad','tmax','tmin','rain']].dropna()
    df = df.astype(float)
    return df


# ═══════════════════════════════════════════════════════════════════════════════
#  Build parameter objects from sidebar values
# ═══════════════════════════════════════════════════════════════════════════════
def build_params():
    loc = LocationParams(
        name=loc_name, lat=lat, vpdf=vpdf,
        tchng=tchng, pchng=pchng, co2=co2,
    )
    manag = ManagParams(
        name="Scenario-1", pyear=int(pyear), yrno=1,
        fix_find=fix_find, sim_doy=int(sim_doy), pdoy=int(pdoy),
        water=water_opt, irg_lvl=irg_lvl,
        stop_doy=int(stop_doy), clip_no=int(clip_no),
        mai=mai, mai1=mai1,
    )
    soil = SoilParams(
        name=sol_name, sol_dep=sol_dep, dep1=dep1, salb=salb,
        cn2=cn2, drain_f=drain_f, sat=sat, dul=dul, extr=extr,
        slope=slope, ec=ec,
    )
    crop = CropParams(
        name=cr_name if preset_name == "Custom" else preset_name,
        tbd=tbd, tp1d=tp1d, tp2d=tp2d, tcd=tcd, tu_har=tu_har,
        fr_emr=fr_emr, fr_bsg=fr_bsg, fr_tsg=fr_tsg,
        fr_pm=fr_pm, fr_bls=fr_bls,
        x1nds=x1nds, y1lai=y1lai, x2nds=x2nds, y2lai=y2lai,
        laimx=laimx, srate=srate, frz_th=frz_th, frz_ldr=frz_ldr,
        heat_th=heat_th, ht_ldr=ht_ldr,
        tbrue=tbrue, tp1rue=tp1rue, tp2rue=tp2rue, tcrue=tcrue,
        kpar=kpar, irue=irue, himax=himax, himin=himin, gcc=gcc, c3c4=c3c4,
        de_port_init=de_port_init, meed=meed, tec_ref=tec_ref,
        wssg=wssg, wssl=wssl, wssd=wssd, fr_brg=fr_brg, fr_trg=fr_trg,
        mc=mc, salt_th=salt_th, salt_slope=salt_slope,
    )
    return loc, manag, soil, crop


# ═══════════════════════════════════════════════════════════════════════════════
#  Plotting helpers
# ═══════════════════════════════════════════════════════════════════════════════
COLORS = px.colors.qualitative.Set2

def plot_growth(df):
    fig = make_subplots(rows=3, cols=1, shared_xaxes=True,
                        subplot_titles=("LAI & NDS", "Dry Matter (g m⁻²)", "Daily DM Production"),
                        vertical_spacing=0.08)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['lai'], name='LAI',
                             line=dict(color='#27ae60', width=2)), row=1, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['nds'], name='NDS',
                             line=dict(color='#8e44ad', width=1.5, dash='dot'),
                             yaxis='y2'), row=1, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['wtop'], name='WTOP',
                             fill='tonexty', line=dict(color='#2980b9')), row=2, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['wgrn'], name='WGRN',
                             fill='tozeroy', line=dict(color='#e67e22')), row=2, col=1)
    fig.add_trace(go.Bar(x=df['doy'], y=df['ddmp'], name='DDMP',
                         marker_color='#1abc9c', opacity=0.7), row=3, col=1)
    fig.update_layout(height=600, template='plotly_white',
                      legend=dict(orientation='h', y=1.05))
    fig.update_yaxes(title_text="LAI", row=1, col=1)
    fig.update_yaxes(title_text="g m⁻²", row=2, col=1)
    fig.update_yaxes(title_text="g m⁻² d⁻¹", row=3, col=1)
    fig.update_xaxes(title_text="Day of Year", row=3, col=1)
    return fig


def plot_water(df):
    fig = make_subplots(rows=3, cols=1, shared_xaxes=True,
                        subplot_titles=("Rain & Irrigation", "FTSW & ATSW", "ET components"),
                        vertical_spacing=0.08)
    fig.add_trace(go.Bar(x=df['doy'], y=df['rain'], name='Rain',
                         marker_color='#3498db', opacity=0.7), row=1, col=1)
    fig.add_trace(go.Bar(x=df['doy'], y=df['irgw'], name='Irrigation',
                         marker_color='#e74c3c', opacity=0.7), row=1, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['ftsw'], name='FTSW',
                             line=dict(color='#27ae60', width=2)), row=2, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['atsw'], name='ATSW',
                             line=dict(color='#2980b9', width=1.5, dash='dash')), row=2, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['tr'], name='Transpiration',
                             line=dict(color='#16a085')), row=3, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['sevp'], name='Evaporation',
                             line=dict(color='#d35400')), row=3, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['pet'], name='PET',
                             line=dict(color='#95a5a6', dash='dot')), row=3, col=1)
    fig.update_layout(height=600, template='plotly_white', barmode='stack',
                      legend=dict(orientation='h', y=1.05))
    fig.update_xaxes(title_text="Day of Year", row=3, col=1)
    return fig


def plot_stress(df):
    fig = go.Figure()
    fig.add_trace(go.Scatter(x=df['doy'], y=df['wsfl'], name='WSFL (LAI stress)',
                             line=dict(color='#e74c3c', width=2)))
    fig.add_trace(go.Scatter(x=df['doy'], y=df['wsfg'], name='WSFG (DM stress)',
                             line=dict(color='#f39c12', width=2)))
    fig.add_trace(go.Scatter(x=df['doy'], y=df['nds'], name='NDS',
                             line=dict(color='#8e44ad', dash='dot')))
    fig.update_layout(title="Water Stress Factors", xaxis_title="Day of Year",
                      yaxis_title="Stress factor (0–1)", height=350,
                      template='plotly_white', legend=dict(orientation='h'))
    return fig


def plot_weather_overview(df):
    fig = make_subplots(rows=2, cols=1, shared_xaxes=True,
                        subplot_titles=("Temperature (°C)", "Rain & SRAD"),
                        vertical_spacing=0.1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['tmax'], name='Tmax',
                             line=dict(color='#e74c3c')), row=1, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['tmin'], name='Tmin',
                             line=dict(color='#3498db')), row=1, col=1)
    fig.add_trace(go.Bar(x=df['doy'], y=df['rain'], name='Rain',
                         marker_color='#2980b9', opacity=0.6), row=2, col=1)
    fig.add_trace(go.Scatter(x=df['doy'], y=df['srad'], name='SRAD',
                             line=dict(color='#f39c12')), row=2, col=1)
    fig.update_layout(height=400, template='plotly_white',
                      legend=dict(orientation='h', y=1.08))
    return fig


def summary_metrics(s):
    c1, c2, c3, c4 = st.columns(4)
    c1.metric("🌾 Grain yield (g m⁻²)", f"{s.get('wgrn', 0):.1f}")
    c2.metric("🌿 Total DM (g m⁻²)",    f"{s.get('wtop', 0):.1f}")
    c3.metric("📊 Harvest index",        f"{s.get('hi', 0):.3f}")
    c4.metric("🌧️ Season rain (mm)",     f"{s.get('c_rain', 0):.1f}")
    c1.metric("💧 Irrigation (mm)",      f"{s.get('c_irgw', 0):.1f}")
    c2.metric("♻️ ET (mm)",              f"{s.get('et', 0):.1f}")
    c3.metric("📅 Days to harvest",      f"{s.get('dt_har', 0)}")
    c4.metric("🌿 Max LAI",              f"{s.get('mxlai', 0):.2f}")
    c1.metric("🧂 Corrected yield (g m⁻²)", f"{s.get('y_salt', 0):.1f}")
    c2.metric("🌾 Fresh yield (kg ha⁻¹)",   f"{s.get('y_wet', 0):.0f}")
    c3.metric("🔵 Blue WF (m³ t⁻¹)",    f"{s.get('wfb', -99):.0f}" if s.get('wfb',-99) > 0 else "N/A")
    c4.metric("🟢 Green WF (m³ t⁻¹)",   f"{s.get('wfg', -99):.0f}" if s.get('wfg',-99) > 0 else "N/A")


def to_excel_bytes(daily_df, summary_df):
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine='openpyxl') as writer:
        daily_df.to_excel(writer, sheet_name='DailyO', index=False)
        summary_df.to_excel(writer, sheet_name='YearlyO', index=False)
    return buf.getvalue()


# ═══════════════════════════════════════════════════════════════════════════════
#  MAIN AREA
# ═══════════════════════════════════════════════════════════════════════════════
tabs = st.tabs(["🏠 Overview", "📈 Growth", "💧 Water", "⚠️ Stress",
                "📋 Daily Output", "📊 Summary", "ℹ️ Help"])

# ── Tab: Overview ─────────────────────────────────────────────────────────────
with tabs[0]:
    if not wth_file:
        st.info("👈 Upload a weather file and click **▶️ Run Simulation** to start.")
        st.markdown("""
### Quick Start
1. **Upload** your weather Excel/CSV file (columns: year, doy, srad, tmax, tmin, rain)
2. **Set** Location, Management, Soil and Crop parameters in the sidebar
3. **Click** ▶️ Run Simulation
4. **Explore** results in the tabs above

### About SSM-iCrop2
SSM-iCrop2 simulates **phenology, LAI, dry matter accumulation, yield formation
and soil water balance** for 30+ crop species in a daily time step.
It was developed by Soltani et al. (2020) at Gorgan University, Iran.
        """)
    else:
        file_bytes = wth_file.read()
        wth_df = load_weather(file_bytes, wth_file.name)
        st.subheader(f"📁 Weather file: **{wth_file.name}**")
        col1, col2 = st.columns([2, 1])
        with col1:
            yr_sel = st.selectbox("Preview year", sorted(wth_df['year'].unique().astype(int)))
            sub = wth_df[wth_df['year'] == yr_sel]
            st.plotly_chart(plot_weather_overview(sub), use_container_width=True)
        with col2:
            st.markdown("**Weather file summary**")
            st.dataframe(wth_df.describe().round(2), height=280)
            yrs = wth_df['year'].unique()
            st.info(f"Years: {int(min(yrs))} – {int(max(yrs))}  \n"
                    f"Total records: {len(wth_df):,}")


# ── Run simulation ─────────────────────────────────────────────────────────────
if run_btn:
    if not wth_file:
        st.error("❌ Please upload a weather file first.")
    else:
        file_bytes = wth_file.getvalue()
        wth_df = load_weather(file_bytes, wth_file.name)
        loc, manag, soil, crop = build_params()

        with st.spinner("⏳ Running simulation..."):
            try:
                daily_recs, summary = run_season(wth_df, loc, manag, soil, crop)
            except Exception as e:
                st.error(f"❌ Simulation error: {e}")
                st.stop()

        if "error" in summary:
            st.error(f"❌ {summary['error']}")
            st.stop()

        daily_df   = pd.DataFrame(daily_recs)
        summary_df = pd.DataFrame([summary])
        st.session_state['daily_df']   = daily_df
        st.session_state['summary_df'] = summary_df
        st.session_state['summary']    = summary
        st.success(f"✅ Simulation complete! {len(daily_df)} days simulated.")

# Load from session if already run
daily_df   = st.session_state.get('daily_df')
summary_df = st.session_state.get('summary_df')
summary    = st.session_state.get('summary', {})

# ── Tab: Growth ───────────────────────────────────────────────────────────────
with tabs[1]:
    if daily_df is not None and len(daily_df):
        st.subheader("🌿 Crop Growth")
        summary_metrics(summary)
        st.plotly_chart(plot_growth(daily_df), use_container_width=True)
    else:
        st.info("Run the simulation to see growth charts.")

# ── Tab: Water ────────────────────────────────────────────────────────────────
with tabs[2]:
    if daily_df is not None and len(daily_df):
        st.subheader("💧 Soil Water Balance")
        st.plotly_chart(plot_water(daily_df), use_container_width=True)
    else:
        st.info("Run the simulation to see water balance charts.")

# ── Tab: Stress ───────────────────────────────────────────────────────────────
with tabs[3]:
    if daily_df is not None and len(daily_df):
        st.subheader("⚠️ Water Stress Factors")
        st.plotly_chart(plot_stress(daily_df), use_container_width=True)

        stressed_days = (daily_df['wsfg'] < 0.9).sum()
        pct = stressed_days / len(daily_df) * 100
        st.metric("Stress days (WSFG < 0.9)", f"{stressed_days} days ({pct:.1f}%)")
    else:
        st.info("Run the simulation to see stress analysis.")

# ── Tab: Daily Output ─────────────────────────────────────────────────────────
with tabs[4]:
    if daily_df is not None:
        st.subheader("📋 Daily Output (DailyO)")
        cols_show = st.multiselect(
            "Select columns to display",
            options=daily_df.columns.tolist(),
            default=['doy','dap','tmp','nds','lai','ddmp','wveg','wgrn','wtop',
                     'rain','irgw','ftsw','atsw','tr','sevp']
        )
        st.dataframe(daily_df[cols_show], height=420, use_container_width=True)

        # Download
        xls = to_excel_bytes(daily_df, summary_df)
        st.download_button(
            "⬇️ Download results (Excel)",
            data=xls,
            file_name=f"SSMiCrop2_{loc_name}_{pyear}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        )
    else:
        st.info("Run the simulation to see daily output.")

# ── Tab: Summary ──────────────────────────────────────────────────────────────
with tabs[5]:
    if summary_df is not None:
        st.subheader("📊 Seasonal Summary (YearlyO)")

        col1, col2 = st.columns(2)
        with col1:
            st.markdown("**Phenology**")
            pheno = {
                "Planting DOY":       summary.get("pdoy"),
                "Days to BSG":        summary.get("dt_bsg"),
                "Days to TSG":        summary.get("dt_tsg"),
                "Days to Harvest":    summary.get("dt_har"),
                "Dormancy DOY":       summary.get("dor_doy"),
            }
            st.table(pd.DataFrame(pheno.items(), columns=["Parameter", "Value"]))

            st.markdown("**Yield & LAI**")
            yld = {
                "Total DM WTOP (g m⁻²)":       summary.get("wtop"),
                "Grain DM WGRN (g m⁻²)":        summary.get("wgrn"),
                "Harvest index HI":              summary.get("hi"),
                "Max LAI":                       summary.get("mxlai"),
                "Grain yield (g m⁻², adjusted)": summary.get("y_salt"),
                "Fresh yield (kg ha⁻¹)":         summary.get("y_wet"),
            }
            st.table(pd.DataFrame(yld.items(), columns=["Parameter", "Value"]))

        with col2:
            st.markdown("**Water balance (mm)**")
            wb = {
                "Initial soil water ISOLWAT": summary.get("iso_lwat"),
                "Season rainfall CRAIN":      summary.get("c_rain"),
                "Irrigation CIRGW":           summary.get("c_irgw"),
                "Irrigation no. IRGNO":       summary.get("irgno"),
                "Final ATSW":                 summary.get("fatsw"),
                "Runoff":                     summary.get("c_runof"),
                "Evaporation CE":             summary.get("ce"),
                "Transpiration CTR":          summary.get("ctr"),
                "Deep drainage":              summary.get("cdrain"),
                "ET total":                   summary.get("et"),
                "E/ET ratio":                 summary.get("e_et"),
            }
            st.table(pd.DataFrame(wb.items(), columns=["Parameter", "Value"]))

            st.markdown("**Efficiency indicators**")
            eff = {
                "Cum. IPAR (MJ m⁻²)":  summary.get("cum_ipar"),
                "Avg. light intercept Fi": summary.get("fi"),
                "RUE (g MJ⁻¹)":        summary.get("rue"),
                "Water input WI (mm)":  summary.get("wi"),
                "Transpiration fraction Ft": summary.get("ft"),
                "TE (g mm⁻¹)":         summary.get("te"),
                "Green WF (m³ t⁻¹)":   summary.get("wfg"),
                "Blue WF (m³ t⁻¹)":    summary.get("wfb"),
            }
            st.table(pd.DataFrame(eff.items(), columns=["Parameter", "Value"]))

        st.dataframe(summary_df.T.rename(columns={0: "Value"}), height=400)
    else:
        st.info("Run the simulation to see summary output.")

# ── Tab: Help ─────────────────────────────────────────────────────────────────
with tabs[6]:
    st.markdown("""
## ℹ️ Help & Variable Definitions

### Phenology
| Variable | Description |
|---|---|
| NDS | Normalized development stage (0=sowing, 1=maturity) |
| DTU | Daily thermal unit (°C·d) |
| CTU | Cumulative thermal unit (°C·d) |
| frEMR | Fraction of TU to emergence |
| frBSG | Fraction of TU to beginning seed growth |
| frBLS | Fraction of TU to beginning leaf senescence |
| frTSG | Fraction of TU to termination seed growth |
| frPM  | Fraction of TU to physiological maturity |

### LAI
| Variable | Description |
|---|---|
| LAI | Leaf area index (m² m⁻²) |
| LAIMX | Maximum expected LAI |
| GLAI | Daily LAI gain |
| DLAI | Daily LAI loss |
| MXXLAI | Actual maximum LAI achieved |

### Dry Matter
| Variable | Description |
|---|---|
| DDMP | Daily dry matter production (g m⁻² d⁻¹) |
| WVEG | Vegetative dry mass (g m⁻²) |
| WGRN | Grain/fruit dry mass (g m⁻²) |
| WTOP | Total above-ground dry mass (g m⁻²) |
| SGR | Seed growth rate (g m⁻² d⁻¹) |
| HI | Harvest index |
| RUE | Radiation use efficiency (g MJ⁻¹) |
| FINT | Fraction of intercepted PAR |

### Soil Water
| Variable | Description |
|---|---|
| ATSW | Available transpirable soil water (mm) |
| TTSW | Total transpirable soil water (mm) |
| FTSW | Fraction transpirable soil water (0–1) |
| IRGW | Daily irrigation water applied (mm) |
| SEVP | Soil evaporation (mm d⁻¹) |
| TR | Plant transpiration (mm d⁻¹) |
| PET | Potential evapotranspiration (mm d⁻¹) |
| DRAIN | Drainage (mm d⁻¹) |
| RUNOF | Surface runoff (mm d⁻¹) |
| DEPORT | Root depth (mm) |

### Stress Factors
| Variable | Description |
|---|---|
| WSFL | Water stress factor for leaf growth (0–1) |
| WSFG | Water stress factor for DM production (0–1) |
| WSFDS | Water stress acceleration of development |

### Water Footprint
| Variable | Description |
|---|---|
| WFg | Green water footprint (m³ t⁻¹) |
| WFb | Blue water footprint (m³ t⁻¹) |

### Reference
Soltani A. et al. (2020). SSM-iCrop2: A simple model for diverse crop species over large areas.
*Agricultural Systems*, 182, 102855. https://doi.org/10.1016/j.agsy.2020.102855
    """)

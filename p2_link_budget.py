# -*- coding: utf-8 -*-
# ==============================================================================
# TTPU — Satellite Communication 2026/27 | Team 2 (Topic P2)
# Full Unified Script: Rural Mobile Backhaul in Karakalpakstan (GEO Ka vs LEO Ku)
#
# Covers ALL P2 requirements:
#   1. GEO HTS (Ka-band) vs LEO (Ku-band: Starlink 463 km & OneWeb 1200 km)
#   2. Geometry, slant range, Doppler shift & E2E latency breakdown (ITU-T G.114)
#   3. Downlink & Uplink link budgets (Clear sky, Parametric storm, ITU-Rpy P.618)
#   4. Rain (ITU-R P.838-3) & Aral dust/salt storm attenuation + wet radome film
#   5. DVB-S2 ACM throughput, capacity per site (25% 4G/IPsec OH) & GB/day / TB/mo
#   6. Terminal specs, power (UZ tariff 2026) & 3-year TCO per site
#   7. Capacity for clear sky, 99.9%, storm and 99.99% cases
#   8. Exports 6 PNG figures (300 DPI), CSV tables & team2_p2_outputs.zip
#
# Install first (terminal):  pip install itur numpy pandas matplotlib
# Run:                       python p2_link_budget.py
# In Colab, run "!pip install -q itur" in its own cell before this script.
#
# Not modelled: interference (C/I) and satellite-to-gateway (feeder) link noise.
# ==============================================================================

import os
import zipfile
import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

# ------------------------------------------------------------------------------
# 0. RUNTIME FLAGS & PLOT STYLE
# ------------------------------------------------------------------------------
USE_ITUR = True  # Automatically falls back if `itur` is not installed
OUTPUT_DIR = "p2_outputs"
os.makedirs(OUTPUT_DIR, exist_ok=True)

plt.rcParams.update({
    "figure.dpi": 130,
    "savefig.dpi": 300,
    "font.size": 10,
    "axes.titlesize": 11,
    "axes.labelsize": 10,
    "legend.fontsize": 8.2,
    "axes.grid": True,
    "grid.alpha": 0.3,
    "grid.linestyle": "--",
})

# Colorblind-friendly palette
C_GEO_DL, C_GEO_UL = "#1f4e79", "#4f81bd"
C_LEO_DL, C_LEO_UL = "#c0504d", "#e08214"
C_ONEWEB = "#6a3d9a"

# ------------------------------------------------------------------------------
# 1. PHYSICAL CONSTANTS & SCENARIO PARAMETERS (2026 VERIFIED REFERENCES)
# ------------------------------------------------------------------------------
EARTH_RADIUS_KM = 6378.137
C_LIGHT = 2.99792458e8                  # m/s
MU_EARTH = 3.986004418e14               # m^3/s^2
K_BOLTZMANN = 1.380649e-23              # J/K
K_B_DBW = 10.0 * np.log10(K_BOLTZMANN)  # -228.599 dBW/(Hz*K)

# Representative remote rural cell site: Muynak, Karakalpakstan
# (To switch to Kungrad region, change to e.g. 43.08, 58.90, 0.06)
SITE_NAME = "Muynak, Karakalpakstan"
SITE_LAT_DEG = 43.77
SITE_LON_DEG = 59.03
SITE_ALT_KM = 0.041                     # ~41 m above sea level

# Orbital references (Dec 2026)
# Nearby GEO slots covering Central Asia: Al Yah 1 (52.5°E Ka),
# Express-AM6 (53.0°E Ku), KazSat-3 (58°E), Intelsat 39 (62.0°E C/Ku).
GEO_SAT_LON_DEG = 60.0                  # Reference GEO HTS slot
GEO_ALT_KM = 35786.0
STARLINK_ALT_KM = 463.0                 # Lowered 53° shell (late 2026; historical: 550 km)
ONEWEB_ALT_KM = 1200.0                  # Nominal polar shell (87.9°)
LEO_EL_REF_DEG = 25.0                   # Minimum design elevation angle

# Weather / propagation scenario parameters
RAIN_RATE_STORM_MMH = 12.0              # Parametric fallback shower (~99.9% avail.)
DUST_ZENITH_20GHZ_DB = 0.45             # Light dry Aral dust storm (zenith @ 20 GHz)
GEO_RADOME_DEPOSIT_DB = 0.50            # Wet/salty dust film on dish/feed in storm
LEO_RADOME_DEPOSIT_DB = 0.30            # Wet/salty dust film on flat panel in storm

# Backhaul traffic & cost parameters (Dec 2026)
OVERHEAD_FRAC = 0.25                    # ~10% GTP + ~14% IPsec + L2 framing (Cisco LTE)
UTIL_FACTOR_24H = 0.25                  # Avg 24h utilization relative to peak CIR
TARGET_SITE_DL_MBPS = 10.0              # Rural 4G site net busy-hour target (DL)
TARGET_SITE_UL_MBPS = 3.0               # Rural 4G site net busy-hour target (UL)
SITES_GRID = [4, 6, 8, 10, 12, 16, 20, 30]
SITES_REF = 10                          # Reference sites sharing one carrier beam

# Uzbekistan legal-entity electricity tariff (Cabinet Res. No. 243, eff. 01.06.2026)
# & CBU exchange rate on 23.12.2026: 1,100 UZS/kWh / 12,058.04 UZS/USD
YEARS = 3
UZS_PER_KWH = 1100.0
UZS_PER_USD = 12058.04
ELEC_USD_PER_KWH = UZS_PER_KWH / UZS_PER_USD  # ~0.0912 USD/kWh

# ITU-R P.838-3 exact coefficients: f_GHz: (kH, alphaH, kV, alphaV)
P838_COEFFS = {
    12: (0.02386, 1.1825, 0.02455, 1.1216),
    14: (0.03738, 1.1396, 0.04126, 1.0646),
    20: (0.09164, 1.0568, 0.09611, 0.9847),
    30: (0.2403,  0.9485, 0.2291,  0.9129),
}

# ETSI EN 302 307-1 (DVB-S2) ideal Es/N0 thresholds (QEF, AWGN, Normal FECFRAME)
# Rows without directly tabulated spectral efficiency use log2(M)*R*0.989 estimate.
DVB_S2_MODCODS = [
    ("QPSK 1/4",   2 * 0.25 * 0.989,  -2.35),
    ("QPSK 1/2",   0.989,              1.00),
    ("QPSK 3/5",   1.188,              2.23),
    ("QPSK 2/3",   1.322,              3.10),
    ("QPSK 3/4",   1.487,              4.03),
    ("QPSK 5/6",   2 * (5/6) * 0.989,  5.18),
    ("8PSK 2/3",   1.981,              6.62),
    ("8PSK 3/4",   2.228,              7.91),
    ("8PSK 5/6",   3 * (5/6) * 0.989,  9.35),
    ("16APSK 3/4", 2.967,             10.21),
    ("16APSK 4/5", 3.166,             11.03),
    ("16APSK 5/6", 4 * (5/6) * 0.989, 11.61),
    ("32APSK 3/4", 5 * 0.75 * 0.989,  12.73),
    ("32APSK 5/6", 5 * (5/6) * 0.989, 14.28),
]

# ------------------------------------------------------------------------------
# 2. GEOMETRY, ANTENNA, PROPAGATION & LINK BUDGET FUNCTIONS
# ------------------------------------------------------------------------------
def geo_geometry(lat_deg, lon_deg, sat_lon_deg, h_km=GEO_ALT_KM):
    """Look angles, slant range, and symmetric 4-hop physical RTT to a GEO slot."""
    phi = np.deg2rad(lat_deg)
    dlon = np.deg2rad(lon_deg - sat_lon_deg)  # negative if sat is East of site
    cos_gamma = np.cos(phi) * np.cos(dlon)
    sin_gamma = np.sqrt(max(0.0, 1.0 - cos_gamma**2))
    r_s = EARTH_RADIUS_KM + h_km
    d_km = np.sqrt(EARTH_RADIUS_KM**2 + r_s**2 - 2.0 * EARTH_RADIUS_KM * r_s * cos_gamma)
    el_deg = np.rad2deg(np.arctan2(cos_gamma - EARTH_RADIUS_KM / r_s, sin_gamma))
    az_deg = (180.0 + np.rad2deg(np.arctan2(np.tan(dlon), np.sin(phi)))) % 360.0
    rtt_phys_ms = 4.0 * (d_km * 1e3) / C_LIGHT * 1e3
    return {
        "el_deg": float(el_deg),
        "az_deg": float(az_deg),
        "d_km": float(d_km),
        "one_way_ms": float((d_km * 1e3) / C_LIGHT * 1e3),
        "rtt_phys_ms": float(rtt_phys_ms),
    }


def leo_geometry(el_deg, h_km=STARLINK_ALT_KM, f_ghz=12.0):
    """Slant range, symmetric 4-hop physical RTT, and max overhead Doppler (scalar/array)."""
    el_rad = np.deg2rad(el_deg)
    r_s = EARTH_RADIUS_KM + h_km
    d_km = np.sqrt(r_s**2 - (EARTH_RADIUS_KM * np.cos(el_rad))**2) - EARTH_RADIUS_KM * np.sin(el_rad)
    v_sat = np.sqrt(MU_EARTH / (r_s * 1e3))  # m/s
    v_rad_max = v_sat * (EARTH_RADIUS_KM / r_s) * np.cos(el_rad)
    doppler_khz = (f_ghz * 1e9 * v_rad_max / C_LIGHT) / 1e3
    rtt_phys_ms = 4.0 * (d_km * 1e3) / C_LIGHT * 1e3
    return {
        "el_deg": el_deg,
        "d_km": d_km,
        "one_way_ms": (d_km * 1e3) / C_LIGHT * 1e3,
        "rtt_phys_ms": rtt_phys_ms,
        "v_rad_max_kms": v_rad_max / 1e3,
        "doppler_khz": doppler_khz,
    }


def fspl_db(d_km, f_ghz):
    return 20.0 * np.log10(4.0 * np.pi * (d_km * 1e3) * (f_ghz * 1e9) / C_LIGHT)


def dish_gain_dbi(diameter_m, f_ghz, eta=0.62):
    # eta=0.62 matches Global Skyware VS-1215915 closely (~45.6 dBi @ 19.2 GHz, 49.0 dBi @ 29 GHz)
    lam = C_LIGHT / (f_ghz * 1e9)
    return 10.0 * np.log10(eta * (np.pi * diameter_m / lam)**2)


def flat_array_gain_dbi(side_m, f_ghz, el_deg, eta=0.60, scan_exp=1.2):
    lam = C_LIGHT / (f_ghz * 1e9)
    g0 = 10.0 * np.log10(eta * (4.0 * np.pi * side_m**2 / lam**2))
    theta = np.deg2rad(90.0 - el_deg)
    scan_loss = 10.0 * scan_exp * np.log10(np.maximum(np.cos(theta), 1e-3))
    return g0 + scan_loss


def rain_atten_db(f_ghz, el_deg, rain_rate_mmh, tau_deg=45.0,
                  h_rain_km=3.0, h_site_km=SITE_ALT_KM):
    """Specific rain attenuation (ITU-R P.838-3) + parametric slant path."""
    if rain_rate_mmh <= 0:
        return 0.0
    kH, aH, kV, aV = P838_COEFFS[int(round(f_ghz))]
    cos2_el = np.cos(np.deg2rad(el_deg))**2
    cos_2tau = np.cos(np.deg2rad(2.0 * tau_deg))
    k = 0.5 * (kH + kV + (kH - kV) * cos2_el * cos_2tau)
    alpha = 0.5 * (kH * aH + kV * aV + (kH * aH - kV * aV) * cos2_el * cos_2tau) / k
    gamma_r = k * (rain_rate_mmh ** alpha)
    el_eff = np.maximum(el_deg, 5.0)
    l_s = (h_rain_km - h_site_km) / np.sin(np.deg2rad(el_eff))
    l_g = l_s * np.cos(np.deg2rad(el_eff))
    r_factor = 1.0 / (1.0 + 0.055 * l_g)
    return float(gamma_r * l_s * r_factor)


def dust_atten_db(f_ghz, el_deg, zenith_20ghz_db):
    """Parametric slant-path attenuation for suspended dry desert/salt dust."""
    if zenith_20ghz_db <= 0:
        return 0.0
    el_eff = np.maximum(el_deg, 5.0)
    return float(zenith_20ghz_db * (f_ghz / 20.0) / np.sin(np.deg2rad(el_eff)))


def select_modcod(esno_eff_db):
    best = ("OUTAGE", 0.0, np.nan)
    for name, eff, thr in DVB_S2_MODCODS:
        if esno_eff_db >= thr:
            best = (name, eff, thr)
    return best


def compute_link(
    name, direction, d_km, f_ghz, el_deg, eirp_dbw, rs_msps,
    rain_rate_mmh, dust_zenith_20_db, radome_loss_db,
    gas_zenith_db, l_misc_db, impl_loss_db=1.0,
    rx_gain_dbi=None, t_gnd_k=None, t_rx_k=None, g_over_t_sat_dbk=None,
    override_l_atm_db=None
):
    l_fspl = fspl_db(d_km, f_ghz)
    l_dust = dust_atten_db(f_ghz, el_deg, dust_zenith_20_db)

    if override_l_atm_db is not None:
        # Use ITU-Rpy combined gas+cloud+rain+scintillation (prevents double-counting gas)
        l_gas = np.nan
        l_rain = np.nan
        l_itur = float(override_l_atm_db)
        l_atm = max(0.0, l_itur + l_dust + radome_loss_db)
    else:
        l_gas = gas_zenith_db / np.sin(np.deg2rad(np.maximum(el_deg, 5.0)))
        l_rain = rain_atten_db(f_ghz, el_deg, rain_rate_mmh)
        l_itur = np.nan
        l_atm = max(0.0, l_gas + l_rain + l_dust + radome_loss_db)

    if direction == "DL":
        # Radiometric sky-noise increase from atmospheric & wet radome absorption
        l_lin = 10.0 ** (l_atm / 10.0)
        t_sky = 270.0 * (1.0 - 1.0 / l_lin) + 2.7 / l_lin
        t_sys = t_sky + t_gnd_k + t_rx_k
        g_over_t = rx_gain_dbi - 10.0 * np.log10(t_sys)
    else:
        # Uplink: satellite antenna views warm Earth (~290 K), so G/T_sat stays ~constant
        t_sys = np.nan
        g_over_t = g_over_t_sat_dbk

    c_n0 = eirp_dbw - l_fspl - l_atm - l_misc_db + g_over_t - K_B_DBW
    esno_raw = c_n0 - 10.0 * np.log10(rs_msps * 1e6)
    esno_eff = esno_raw - impl_loss_db
    modcod, eff, _ = select_modcod(esno_eff)
    throughput_mbps = rs_msps * eff
    margin_qpsk34 = esno_eff - 4.03

    return {
        "Link": name,
        "Dir": direction,
        "f_GHz": f_ghz,
        "El_deg": round(float(el_deg), 2),
        "Range_km": round(float(d_km), 1),
        "EIRP_dBW": round(float(eirp_dbw), 2),
        "FSPL_dB": round(float(l_fspl), 2),
        "L_gas_dB": round(float(l_gas), 2) if not np.isnan(l_gas) else np.nan,
        "L_rain_dB": round(float(l_rain), 2) if not np.isnan(l_rain) else np.nan,
        "L_atm_ITUR_dB": round(float(l_itur), 2) if not np.isnan(l_itur) else np.nan,
        "L_dust_dB": round(float(l_dust), 2),
        "L_radome_dB": round(float(radome_loss_db), 2),
        "L_misc_dB": round(float(l_misc_db), 2),
        "T_sys_K": round(float(t_sys), 1) if direction == "DL" else np.nan,
        "G/T_dB/K": round(float(g_over_t), 2),
        "C/N0_dBHz": round(float(c_n0), 2),
        "Rs_Msps": rs_msps,
        "Es/N0_raw_dB": round(float(esno_raw), 2),
        "Es/N0_eff_dB": round(float(esno_eff), 2),
        "MODCOD": modcod,
        "Carrier_Mbps": round(float(throughput_mbps), 1),
        "Margin_QPSK3/4_dB": round(float(margin_qpsk34), 2),
    }


def eval_all_links(rain_mmh=0.0, dust_20=0.0, is_storm=False,
                   leo_el=LEO_EL_REF_DEG, itur_atm_dict=None):
    """Evaluate all 4 primary links: GEO Ka DL/UL and Starlink-class LEO Ku DL/UL."""
    g_leo = leo_geometry(leo_el, h_km=STARLINK_ALT_KM, f_ghz=12.0)
    geo_rad = GEO_RADOME_DEPOSIT_DB if is_storm else 0.0
    leo_rad = LEO_RADOME_DEPOSIT_DB if is_storm else 0.0

    # GEO Ka-band terminal: 1.2 m parabolic dish (Global Skyware VS-1215915 class) + 10 W BUC assumption
    g_geo_dl = dish_gain_dbi(1.2, 20.0, eta=0.62)
    g_geo_ul = dish_gain_dbi(1.2, 30.0, eta=0.62)
    eirp_geo_ul = g_geo_ul + 10.0 * np.log10(10.0) - 1.0  # 10 W BUC, 1 dB feeder loss

    # LEO Ku-band terminal: 0.6 x 0.6 m flat phased array + 4 W total PA assumption
    g_leo_dl = flat_array_gain_dbi(0.6, 12.0, leo_el, eta=0.60, scan_exp=1.2)
    g_leo_ul = flat_array_gain_dbi(0.6, 14.0, leo_el, eta=0.60, scan_exp=1.2)
    eirp_leo_ul = g_leo_ul + 10.0 * np.log10(4.0) - 1.0   # 4 W PA, 1 dB feeder loss

    def _ovr(k):
        return itur_atm_dict[k] if itur_atm_dict else None

    return [
        compute_link(
            "GEO HTS Ka DL", "DL", geo["d_km"], 20.0, geo["el_deg"],
            eirp_dbw=52.0, rs_msps=30.0,
            rain_rate_mmh=rain_mmh, dust_zenith_20_db=dust_20, radome_loss_db=geo_rad,
            gas_zenith_db=0.32, l_misc_db=1.2, impl_loss_db=1.0,
            rx_gain_dbi=g_geo_dl, t_gnd_k=25.0, t_rx_k=103.0,
            override_l_atm_db=_ovr("GEO HTS Ka DL"),
        ),
        compute_link(
            "GEO HTS Ka UL", "UL", geo["d_km"], 30.0, geo["el_deg"],
            eirp_dbw=eirp_geo_ul, rs_msps=10.0,
            rain_rate_mmh=rain_mmh, dust_zenith_20_db=dust_20, radome_loss_db=geo_rad,
            gas_zenith_db=0.26, l_misc_db=1.4, impl_loss_db=1.0,
            g_over_t_sat_dbk=14.0,
            override_l_atm_db=_ovr("GEO HTS Ka UL"),
        ),
        compute_link(
            "LEO Ku DL", "DL", float(g_leo["d_km"]), 12.0, leo_el,
            eirp_dbw=35.0, rs_msps=100.0,
            rain_rate_mmh=rain_mmh, dust_zenith_20_db=dust_20, radome_loss_db=leo_rad,
            gas_zenith_db=0.17, l_misc_db=1.2, impl_loss_db=1.0,
            rx_gain_dbi=g_leo_dl, t_gnd_k=35.0, t_rx_k=119.0,
            override_l_atm_db=_ovr("LEO Ku DL"),
        ),
        compute_link(
            "LEO Ku UL", "UL", float(g_leo["d_km"]), 14.0, leo_el,
            eirp_dbw=eirp_leo_ul, rs_msps=20.0,
            rain_rate_mmh=rain_mmh, dust_zenith_20_db=dust_20, radome_loss_db=leo_rad,
            gas_zenith_db=0.17, l_misc_db=1.4, impl_loss_db=1.0,
            g_over_t_sat_dbk=1.0,
            override_l_atm_db=_ovr("LEO Ku UL"),
        ),
    ]


# ------------------------------------------------------------------------------
# 3. GEOMETRY + OPTIONAL ITU-Rpy (P.837-7 / P.618-13 / P.676-12 / P.840-8)
# ------------------------------------------------------------------------------
geo = geo_geometry(SITE_LAT_DEG, SITE_LON_DEG, GEO_SAT_LON_DEG)
sl_40 = leo_geometry(40.0, h_km=STARLINK_ALT_KM, f_ghz=12.0)
sl_25 = leo_geometry(LEO_EL_REF_DEG, h_km=STARLINK_ALT_KM, f_ghz=12.0)
sl_25_ul = leo_geometry(LEO_EL_REF_DEG, h_km=STARLINK_ALT_KM, f_ghz=14.0)
sl_550_25 = leo_geometry(LEO_EL_REF_DEG, h_km=550.0, f_ghz=12.0)
ow_25 = leo_geometry(LEO_EL_REF_DEG, h_km=ONEWEB_ALT_KM, f_ghz=12.0)
ow_40 = leo_geometry(40.0, h_km=ONEWEB_ALT_KM, f_ghz=12.0)

geom_df = pd.DataFrame([
    {
        "System": f"GEO HTS ({GEO_SAT_LON_DEG:.1f}°E)",
        "Alt_km": GEO_ALT_KM, "El_deg": round(geo["el_deg"], 2),
        "Az_deg": round(geo["az_deg"], 1), "Range_km": round(geo["d_km"], 1),
        "RTT_phys_ms": round(geo["rtt_phys_ms"], 1), "Max_Doppler_12GHz_kHz": 0.0,
    },
    {
        "System": f"Starlink ({STARLINK_ALT_KM:.0f} km, El=40°)",
        "Alt_km": STARLINK_ALT_KM, "El_deg": 40.0,
        "Az_deg": "tracking", "Range_km": round(float(sl_40["d_km"]), 1),
        "RTT_phys_ms": round(float(sl_40["rtt_phys_ms"]), 1),
        "Max_Doppler_12GHz_kHz": round(float(sl_40["doppler_khz"]), 1),
    },
    {
        "System": f"Starlink ({STARLINK_ALT_KM:.0f} km, El=25°)",
        "Alt_km": STARLINK_ALT_KM, "El_deg": 25.0,
        "Az_deg": "tracking", "Range_km": round(float(sl_25["d_km"]), 1),
        "RTT_phys_ms": round(float(sl_25["rtt_phys_ms"]), 1),
        "Max_Doppler_12GHz_kHz": round(float(sl_25["doppler_khz"]), 1),
    },
    {
        "System": "Starlink hist. (550 km, El=25°)",
        "Alt_km": 550.0, "El_deg": 25.0,
        "Az_deg": "tracking", "Range_km": round(float(sl_550_25["d_km"]), 1),
        "RTT_phys_ms": round(float(sl_550_25["rtt_phys_ms"]), 1),
        "Max_Doppler_12GHz_kHz": round(float(sl_550_25["doppler_khz"]), 1),
    },
    {
        "System": f"OneWeb ({ONEWEB_ALT_KM:.0f} km, El=40°)",
        "Alt_km": ONEWEB_ALT_KM, "El_deg": 40.0,
        "Az_deg": "tracking", "Range_km": round(float(ow_40["d_km"]), 1),
        "RTT_phys_ms": round(float(ow_40["rtt_phys_ms"]), 1),
        "Max_Doppler_12GHz_kHz": round(float(ow_40["doppler_khz"]), 1),
    },
    {
        "System": f"OneWeb ({ONEWEB_ALT_KM:.0f} km, El=25°)",
        "Alt_km": ONEWEB_ALT_KM, "El_deg": 25.0,
        "Az_deg": "tracking", "Range_km": round(float(ow_25["d_km"]), 1),
        "RTT_phys_ms": round(float(ow_25["rtt_phys_ms"]), 1),
        "Max_Doppler_12GHz_kHz": round(float(ow_25["doppler_khz"]), 1),
    },
])
geom_df.to_csv(f"{OUTPUT_DIR}/geometry_summary.csv", index=False)

def _to_float(val):
    return float(np.squeeze(val.value if hasattr(val, "value") else val))

itur_p01_dict = None
itur_p001_dict = None
if USE_ITUR:
    try:
        import itur
        r001 = _to_float(itur.models.itu837.rainfall_rate(SITE_LAT_DEG, SITE_LON_DEG, 0.01))
        print(f"[ITU-Rpy 0.4.0] {SITE_NAME} ({SITE_LAT_DEG}N, {SITE_LON_DEG}E): R_0.01 = {r001:.2f} mm/h")

        itur_specs = [
            ("GEO HTS Ka DL", 20.0, geo["el_deg"], 1.2),
            ("GEO HTS Ka UL", 30.0, geo["el_deg"], 1.2),
            ("LEO Ku DL",     12.0, LEO_EL_REF_DEG, 0.6),
            ("LEO Ku UL",     14.0, LEO_EL_REF_DEG, 0.6),
        ]
        itur_rows = []
        itur_p01_dict = {}
        itur_p001_dict = {}
        for lbl, f_ghz, el, d_ant in itur_specs:
            a_01 = _to_float(itur.atmospheric_attenuation_slant_path(
                SITE_LAT_DEG, SITE_LON_DEG, f_ghz * itur.u.GHz, el, 0.1, d_ant * itur.u.m
            ))
            a_001 = _to_float(itur.atmospheric_attenuation_slant_path(
                SITE_LAT_DEG, SITE_LON_DEG, f_ghz * itur.u.GHz, el, 0.01, d_ant * itur.u.m
            ))
            itur_p01_dict[lbl] = a_01
            itur_p001_dict[lbl] = a_001
            itur_rows.append({
                "Link": lbl, "f_GHz": f_ghz, "El_deg": round(el, 2),
                "D_m": d_ant, "R_0.01_mmh": round(r001, 2),
                "A_tot_99.9pct_dB": round(a_01, 2),
                "A_tot_99.99pct_dB": round(a_001, 2),
            })
        itur_df = pd.DataFrame(itur_rows)
        itur_df.to_csv(f"{OUTPUT_DIR}/itur_p618_summary.csv", index=False)
        print(itur_df.to_string(index=False))
    except Exception as exc:
        print(f"[ITU-Rpy] Unavailable ({exc}). Using parametric model (run `!pip install -q itur` to enable).")
        itur_p01_dict = None
        itur_p001_dict = None

# ------------------------------------------------------------------------------
# 4. RUN LINK BUDGETS (CLEAR, PARAMETRIC STORM, OPTIONAL ITU-Rpy p=0.1%)
# ------------------------------------------------------------------------------
rows_clear = eval_all_links(rain_mmh=0.0, dust_20=0.0, is_storm=False, leo_el=LEO_EL_REF_DEG)
rows_storm = eval_all_links(rain_mmh=RAIN_RATE_STORM_MMH, dust_20=DUST_ZENITH_20GHZ_DB,
                            is_storm=True, leo_el=LEO_EL_REF_DEG)
rows_itur = (
    eval_all_links(dust_20=DUST_ZENITH_20GHZ_DB, is_storm=True,
                   leo_el=LEO_EL_REF_DEG, itur_atm_dict=itur_p01_dict)
    if itur_p01_dict is not None else None
)
rows_itur4 = (  # 99.99% stress check
    eval_all_links(dust_20=DUST_ZENITH_20GHZ_DB, is_storm=True,
                   leo_el=LEO_EL_REF_DEG, itur_atm_dict=itur_p001_dict)
    if itur_p001_dict is not None else None
)

frames = [
    pd.DataFrame(rows_clear).assign(Scenario="Clear sky"),
    pd.DataFrame(rows_storm).assign(Scenario=f"Storm (R={RAIN_RATE_STORM_MMH:.0f} mm/h + dust)"),
]
if rows_itur is not None:
    frames.append(pd.DataFrame(rows_itur).assign(Scenario="ITU-Rpy p=0.1% + dust"))
if rows_itur4 is not None:
    frames.append(pd.DataFrame(rows_itur4).assign(Scenario="ITU-Rpy p=0.01% + dust"))

df_all = pd.concat(frames, ignore_index=True)
df_all.to_csv(f"{OUTPUT_DIR}/link_budget_results.csv", index=False)

# ------------------------------------------------------------------------------
# 5. CAPACITY PER SITE & DATA VOLUME (25% 4G/IPsec OVERHEAD)
# ------------------------------------------------------------------------------
def get_carrier_mbps(rows, link_name):
    for r in rows:
        if r["Link"] == link_name:
            return r["Carrier_Mbps"]
    return 0.0

net_factor = 1.0 - OVERHEAD_FRAC
# Use ITU-Rpy p=0.1% + dust as the adverse-weather baseline if available; else parametric storm
adverse_rows = rows_itur if rows_itur is not None else rows_storm
adverse_label = "ITU-Rpy 99.9%+dust" if rows_itur is not None else f"Storm {RAIN_RATE_STORM_MMH:.0f} mm/h+dust"

cap_raw = {
    "GEO_DL_clear": get_carrier_mbps(rows_clear, "GEO HTS Ka DL") * net_factor,
    "GEO_UL_clear": get_carrier_mbps(rows_clear, "GEO HTS Ka UL") * net_factor,
    "LEO_DL_clear": get_carrier_mbps(rows_clear, "LEO Ku DL") * net_factor,
    "LEO_UL_clear": get_carrier_mbps(rows_clear, "LEO Ku UL") * net_factor,
    "GEO_DL_adv":   get_carrier_mbps(adverse_rows, "GEO HTS Ka DL") * net_factor,
    "GEO_UL_adv":   get_carrier_mbps(adverse_rows, "GEO HTS Ka UL") * net_factor,
    "LEO_DL_adv":   get_carrier_mbps(adverse_rows, "LEO Ku DL") * net_factor,
    "LEO_UL_adv":   get_carrier_mbps(adverse_rows, "LEO Ku UL") * net_factor,
}

cap_rows = []
for n_sites in SITES_GRID:
    for sys_lbl, k_dl_c, k_ul_c, k_dl_a, k_ul_a in [
        ("GEO HTS (Ka)",     "GEO_DL_clear", "GEO_UL_clear", "GEO_DL_adv", "GEO_UL_adv"),
        ("LEO (Ku, El=25°)", "LEO_DL_clear", "LEO_UL_clear", "LEO_DL_adv", "LEO_UL_adv"),
    ]:
        dl_c = cap_raw[k_dl_c] / n_sites
        ul_c = cap_raw[k_ul_c] / n_sites
        dl_a = cap_raw[k_dl_a] / n_sites
        ul_a = cap_raw[k_ul_a] / n_sites
        gb_day_c = (dl_c + ul_c) * 1e6 * 86400 / 8 / 1e9 * UTIL_FACTOR_24H
        gb_day_a = (dl_a + ul_a) * 1e6 * 86400 / 8 / 1e9 * UTIL_FACTOR_24H
        cap_rows.append({
            "System": sys_lbl,
            "Sites_per_Beam": n_sites,
            "DL_CIR_Clear_Mbps": round(dl_c, 2),
            "UL_CIR_Clear_Mbps": round(ul_c, 2),
            "DL_CIR_Adverse_Mbps": round(dl_a, 2),
            "UL_CIR_Adverse_Mbps": round(ul_a, 2),
            "Est_GB_day_Clear": round(gb_day_c, 1),
            "Est_TB_mo_Clear": round(gb_day_c * 30.0 / 1000.0, 2),
            "Est_GB_day_Adverse": round(gb_day_a, 1),
        })

cap_df = pd.DataFrame(cap_rows)
cap_df.to_csv(f"{OUTPUT_DIR}/capacity_per_site.csv", index=False)

max_sites_rows = []
for sys_lbl, dl_c, ul_c, dl_a, ul_a in [
    ("GEO HTS (Ka)",     cap_raw["GEO_DL_clear"], cap_raw["GEO_UL_clear"],
     cap_raw["GEO_DL_adv"], cap_raw["GEO_UL_adv"]),
    ("LEO (Ku, El=25°)", cap_raw["LEO_DL_clear"], cap_raw["LEO_UL_clear"],
     cap_raw["LEO_DL_adv"], cap_raw["LEO_UL_adv"]),
]:
    n_c = int(min(dl_c // TARGET_SITE_DL_MBPS, ul_c // TARGET_SITE_UL_MBPS))
    n_a = int(min(dl_a // TARGET_SITE_DL_MBPS, ul_a // TARGET_SITE_UL_MBPS))
    lim_a = "UL" if (ul_a / TARGET_SITE_UL_MBPS) < (dl_a / TARGET_SITE_DL_MBPS) else "DL"
    max_sites_rows.append({
        "System": sys_lbl,
        "Net_Beam_DL_Clear_Mbps": round(dl_c, 1),
        "Net_Beam_UL_Clear_Mbps": round(ul_c, 1),
        "Net_Beam_DL_Adverse_Mbps": round(dl_a, 1),
        "Net_Beam_UL_Adverse_Mbps": round(ul_a, 1),
        "Max_Sites_Clear": n_c,
        "Max_Sites_Adverse": n_a,
        "Adverse_Bottleneck": lim_a,
    })

max_sites_df = pd.DataFrame(max_sites_rows)
max_sites_df.to_csv(f"{OUTPUT_DIR}/max_sites_per_beam.csv", index=False)

# Sites per beam for EVERY scenario (the storm case is not the same as the 99.9% case)
scen_rows = []
for scen, rows in [("Clear sky", rows_clear), ("99.9% + dust", rows_itur),
                   ("Storm (12 mm/h + dust)", rows_storm), ("99.99% + dust", rows_itur4)]:
    if rows is None:
        continue
    out = {"Scenario": scen}
    for tag, dl_name, ul_name in [("GEO", "GEO HTS Ka DL", "GEO HTS Ka UL"),
                                  ("LEO", "LEO Ku DL", "LEO Ku UL")]:
        dl = get_carrier_mbps(rows, dl_name) * net_factor
        ul = get_carrier_mbps(rows, ul_name) * net_factor
        out[f"{tag}_DL_net_Mbps"] = round(dl, 1)
        out[f"{tag}_UL_net_Mbps"] = round(ul, 1)
        out[f"{tag}_Max_Sites"] = int(min(dl // TARGET_SITE_DL_MBPS, ul // TARGET_SITE_UL_MBPS))
    scen_rows.append(out)
scen_df = pd.DataFrame(scen_rows)
scen_df.to_csv(f"{OUTPUT_DIR}/max_sites_all_scenarios.csv", index=False)

# Target-traffic check vs Starlink Business 1 TB / 2 TB tiers
target_tb_mo = (TARGET_SITE_DL_MBPS + TARGET_SITE_UL_MBPS) * 1e6 * 86400 / 8 / 1e9 * UTIL_FACTOR_24H * 30 / 1000

# ------------------------------------------------------------------------------
# 6. END-TO-END LATENCY BREAKDOWN (WITH ITU-T G.114 CONTEXT)
# ------------------------------------------------------------------------------
lat_df = pd.DataFrame([
    {
        "System": f"GEO HTS (Ka, {GEO_SAT_LON_DEG:.0f}°E)",
        "Propagation_RTT_ms": round(geo["rtt_phys_ms"], 1),
        "Modem_FEC_Proc_ms": 60.0,     # Illustrative interleaving/FEC/modem
        "Gateway_Core_ms": 30.0,       # Illustrative terrestrial routing
        "Queue_Handover_ms": 10.0,     # Illustrative jitter buffer
    },
    {
        "System": f"OneWeb LEO ({ONEWEB_ALT_KM:.0f} km, El=25°)",
        "Propagation_RTT_ms": round(float(ow_25["rtt_phys_ms"]), 1),
        "Modem_FEC_Proc_ms": 15.0,
        "Gateway_Core_ms": 12.0,
        "Queue_Handover_ms": 12.0,
    },
    {
        "System": f"Starlink LEO ({STARLINK_ALT_KM:.0f} km, El=25°)",
        "Propagation_RTT_ms": round(float(sl_25["rtt_phys_ms"]), 1),
        "Modem_FEC_Proc_ms": 12.0,
        "Gateway_Core_ms": 10.0,
        "Queue_Handover_ms": 12.0,
    },
    {
        "System": f"Starlink LEO ({STARLINK_ALT_KM:.0f} km, El=40°)",
        "Propagation_RTT_ms": round(float(sl_40["rtt_phys_ms"]), 1),
        "Modem_FEC_Proc_ms": 12.0,
        "Gateway_Core_ms": 10.0,
        "Queue_Handover_ms": 8.0,
    },
])
comp_cols = ["Propagation_RTT_ms", "Modem_FEC_Proc_ms", "Gateway_Core_ms", "Queue_Handover_ms"]
lat_df["Total_E2E_RTT_ms"] = lat_df[comp_cols].sum(axis=1).round(1)
lat_df["One_Way_ms"] = (lat_df["Total_E2E_RTT_ms"] / 2.0).round(1)
lat_df.to_csv(f"{OUTPUT_DIR}/latency_breakdown.csv", index=False)

# ------------------------------------------------------------------------------
# 7. TERMINAL COST, POWER & 3-YEAR TCO (2026 UZ TARIFF + PUBLIC BENCHMARKS)
# ------------------------------------------------------------------------------
cost_inputs = [
    {
        "System": "GEO HTS (Ka, 1.2m VSAT)*",
        "Terminal_HW_USD": 3500.0,     # Illustrative B2B assumption (dish + 10W BUC + modem)
        "Install_Align_USD": 1200.0,   # Foundation + precision manual pointing (assumption)
        "Enclosure_Surge_USD": 600.0,  # IP66 cabinet + lightning protection (assumption)
        "Power_W": 65.0,               # Avg draw (assumption)
        "Service_USD_per_mo": 450.0,   # Illustrative B2B backhaul plan/site
        "Maint_Dust_USD_yr": 400.0,    # Periodic salt/dust cleaning visit (assumption)
        "DL_CIR_Adv_Mbps": cap_raw["GEO_DL_adv"] / SITES_REF,
    },
    {
        "System": "Starlink Perf. Gen 3 (LEO)**",
        "Terminal_HW_USD": 1999.0,     # Public US hardware price (2026)
        "Install_Align_USD": 500.0,    # Mount & auto-alignment (assumption)
        "Enclosure_Surge_USD": 600.0,  # IP66 cabinet + lightning protection (assumption)
        "Power_W": 90.0,               # Midpoint of 75-100 W datasheet range
        "Service_USD_per_mo": 530.0,   # US list Business 2 TB plan ref. (local UZ unlaunched)
        "Maint_Dust_USD_yr": 300.0,    # Radome wipe & remote diagnostics (assumption)
        "DL_CIR_Adv_Mbps": cap_raw["LEO_DL_adv"] / SITES_REF,
    },
]

tco_rows = []
for c in cost_inputs:
    capex = c["Terminal_HW_USD"] + c["Install_Align_USD"] + c["Enclosure_Surge_USD"]
    energy_kwh_yr = c["Power_W"] * 24.0 * 365.0 / 1000.0
    power_usd_yr = energy_kwh_yr * ELEC_USD_PER_KWH
    service_usd_yr = c["Service_USD_per_mo"] * 12.0
    opex_yr = service_usd_yr + power_usd_yr + c["Maint_Dust_USD_yr"]
    tco_3yr = capex + YEARS * opex_yr
    cost_per_mbps_mo = (tco_3yr / (YEARS * 12.0)) / max(c["DL_CIR_Adv_Mbps"], 0.1)
    tco_rows.append({
        "System": c["System"],
        "Power_W": c["Power_W"],
        "Energy_kWh_yr": round(energy_kwh_yr, 0),
        "Power_USD_yr_UZ2026": round(power_usd_yr, 2),
        "CapEx_HW_USD": c["Terminal_HW_USD"],
        "CapEx_Install_Prot_USD": c["Install_Align_USD"] + c["Enclosure_Surge_USD"],
        "Total_CapEx_USD": round(capex, 0),
        "OpEx_Service_yr": round(service_usd_yr, 0),
        "OpEx_Power_Maint_yr": round(power_usd_yr + c["Maint_Dust_USD_yr"], 2),
        "Total_OpEx_yr": round(opex_yr, 2),
        "TCO_3yr_per_site_USD": round(tco_3yr, 0),
        "TCO_3yr_10_sites_USD": round(tco_3yr * 10, 0),
        "USD_per_DL_Mbps_mo_Adv": round(cost_per_mbps_mo, 1),
    })

tco_df = pd.DataFrame(tco_rows)
tco_df.to_csv(f"{OUTPUT_DIR}/tco_per_site.csv", index=False)

# ------------------------------------------------------------------------------
# 8. EXPORT VERIFIED 2026 CONTEXT & REFERENCE TABLES (CSV)
# ------------------------------------------------------------------------------
context_df = pd.DataFrame([
    {"Region": "Karakalpakstan (total)", "Population_Q3_2026_k": 2166.1,
     "Area_km2": 166600, "Density_per_km2": round(2166100 / 166600, 2)},
    {"Region": "Kungrad District", "Population_Q3_2026_k": 159.8,
     "Area_km2": 74400, "Density_per_km2": round(159800 / 74400, 2)},
    {"Region": "Muynak District", "Population_Q3_2026_k": 36.0,
     "Area_km2": 37880, "Density_per_km2": round(36000 / 37880, 2)},
])
context_df.to_csv(f"{OUTPUT_DIR}/karakalpakstan_context.csv", index=False)

dust_ref_df = pd.DataFrame([
    {"Storm_Class": "Light",    "Visibility_km": 1.0460, "Atten_14.4GHz_DL_dB": 0.49,
     "Atten_22GHz_UL_dB": 0.64,  "Total_E2E_dB": 1.13,  "Source": "MDPI Electronics 2025, 14(22), 4377"},
    {"Storm_Class": "Moderate", "Visibility_km": 0.3022, "Atten_14.4GHz_DL_dB": 3.84,
     "Atten_22GHz_UL_dB": 4.42,  "Total_E2E_dB": 8.26,  "Source": "MDPI Electronics 2025, 14(22), 4377"},
    {"Storm_Class": "Extreme",  "Visibility_km": 0.0837, "Atten_14.4GHz_DL_dB": 18.20,
     "Atten_22GHz_UL_dB": 20.66, "Total_E2E_dB": 38.85, "Source": "MDPI Electronics 2025, 14(22), 4377"},
])
dust_ref_df.to_csv(f"{OUTPUT_DIR}/dust_storm_reference_mdpi2025.csv", index=False)

term_specs_df = pd.DataFrame([
    {"Terminal": "Starlink Performance (Gen 3)", "Orbit_Band": "LEO Ku",
     "Dimensions_mm": "609x396x40", "Mass_kg": 5.2, "Power_W": "75-100",
     "Ingress_Temp": "IP68/IP69K; -40 to +60 C", "RF_Throughput": "400+ Mbps DL",
     "Public_Price_2026": "~$1,999 HW; $55-$530/mo US Business (50GB-2TB)"},
    {"Terminal": "Hughes HL1120W (OneWeb)", "Orbit_Band": "LEO Ku",
     "Dimensions_mm": "598x827x146", "Mass_kg": 24.0, "Power_W": "150 avg / 300 peak",
     "Ingress_Temp": "Outdoor; -40 to +55 C", "RF_Throughput": "EIRP +36.6 dBW; ~190-195/32-35 Mbps",
     "Public_Price_2026": "B2B on request"},
    {"Terminal": "Intellian OW11FL (OneWeb)", "Orbit_Band": "LEO Ku",
     "Dimensions_mm": "973x505x132", "Mass_kg": 20.5, "Power_W": "250 avg / 380 peak",
     "Ingress_Temp": "IP66; -40 to +55 C", "RF_Throughput": "~190-195/32-35 Mbps",
     "Public_Price_2026": "B2B on request"},
    {"Terminal": "Global Skyware VS-1215915 (1.2m Ka)", "Orbit_Band": "GEO Ka",
     "Dimensions_mm": "1200 mm aperture", "Mass_kg": 50.3, "Power_W": "BUC/modem dependent",
     "Ingress_Temp": "-50 to +80 C; 720h salt fog ASTM B-117",
     "RF_Throughput": "Rx 45.6 dBi @19.2 GHz; Tx 49.0 dBi @29 GHz",
     "Public_Price_2026": "B2B on request"},
])
term_specs_df.to_csv(f"{OUTPUT_DIR}/terminal_specs_reference.csv", index=False)

# Print key console summaries
print(f"\n=== GEOMETRY SUMMARY ({SITE_NAME}: {SITE_LAT_DEG}°N, {SITE_LON_DEG}°E) ===")
print(geom_df.to_string(index=False))

print("\n=== LINK BUDGET SUMMARY (Effective Es/N0 incl. 1.0 dB impl. loss) ===")
cols_show = ["Scenario", "Link", "G/T_dB/K", "L_rain_dB", "L_atm_ITUR_dB",
             "L_dust_dB", "Es/N0_eff_dB", "MODCOD", "Carrier_Mbps", "Margin_QPSK3/4_dB"]
print(df_all[cols_show].to_string(index=False))

print(f"\n=== MAX RURAL 4G SITES PER BEAM (25% OH; adverse = {adverse_label}) ===")
print(max_sites_df.to_string(index=False))
print("\n=== MAX SITES PER BEAM, ALL SCENARIOS ===")
print(scen_df.to_string(index=False))
print(f"Target site traffic ({TARGET_SITE_DL_MBPS:.0f} DL + {TARGET_SITE_UL_MBPS:.0f} UL @ {UTIL_FACTOR_24H*100:.0f}% avg util.) ≈ {target_tb_mo:.2f} TB/month")

print(f"\n=== CAPACITY PER SITE @ {SITES_REF} SITES/BEAM ===")
print(cap_df[cap_df["Sites_per_Beam"] == SITES_REF].to_string(index=False))

print("\n=== END-TO-END LATENCY BREAKDOWN ===")
print(lat_df.to_string(index=False))

print(f"\n=== 3-YEAR TCO PER SITE (UZ elec. tariff = ${ELEC_USD_PER_KWH:.4f}/kWh) ===")
print(tco_df.to_string(index=False))

# ------------------------------------------------------------------------------
# 9. GENERATE 6 PUBLICATION-READY PNG FIGURES (300 DPI)
# ------------------------------------------------------------------------------
el_grid = np.linspace(15, 90, 76)

# --- Figure 1: Es/N0 vs Elevation Angle ---
leo_dl_clr, leo_dl_stm, leo_ul_clr, leo_ul_stm = [], [], [], []
for el in el_grid:
    c = eval_all_links(0.0, 0.0, False, leo_el=el)
    s = eval_all_links(RAIN_RATE_STORM_MMH, DUST_ZENITH_20GHZ_DB, True, leo_el=el)
    leo_dl_clr.append(c[2]["Es/N0_eff_dB"])
    leo_ul_clr.append(c[3]["Es/N0_eff_dB"])
    leo_dl_stm.append(s[2]["Es/N0_eff_dB"])
    leo_ul_stm.append(s[3]["Es/N0_eff_dB"])

fig, ax = plt.subplots(figsize=(8.8, 5.2))
ax.plot(el_grid, leo_dl_clr, color=C_LEO_DL, lw=2.2, label=f"LEO Ku DL ({STARLINK_ALT_KM:.0f} km) — Clear")
ax.plot(el_grid, leo_dl_stm, color=C_LEO_DL, lw=1.9, ls="--", label=f"LEO Ku DL — Storm ({RAIN_RATE_STORM_MMH:.0f} mm/h + dust)")
ax.plot(el_grid, leo_ul_clr, color=C_LEO_UL, lw=2.2, label="LEO Ku UL (14 GHz) — Clear")
ax.plot(el_grid, leo_ul_stm, color=C_LEO_UL, lw=1.9, ls="--", label="LEO Ku UL — Storm + dust")
ax.axhline(rows_clear[0]["Es/N0_eff_dB"], color=C_GEO_DL, lw=1.4, ls=":", label=f"GEO Ka DL Clear (El={geo['el_deg']:.1f}°)")
ax.axhline(rows_storm[0]["Es/N0_eff_dB"], color=C_GEO_DL, lw=1.4, ls="-.", label=f"GEO Ka DL Storm (El={geo['el_deg']:.1f}°)")
ax.axhline(rows_storm[1]["Es/N0_eff_dB"], color=C_GEO_UL, lw=1.4, ls="-.", label=f"GEO Ka UL Storm (El={geo['el_deg']:.1f}°)")

for lbl, thr in [("QPSK 3/4", 4.03), ("8PSK 3/4", 7.91), ("16APSK 3/4", 10.21)]:
    ax.axhline(thr, color="gray", lw=0.85, alpha=0.6)
    ax.text(90.6, thr, lbl, va="center", ha="left", fontsize=7.5, color="#444")

ax.axvline(LEO_EL_REF_DEG, color="black", lw=0.9, ls=":", alpha=0.6)
y_top = max(max(leo_dl_clr), max(leo_ul_clr), rows_clear[0]["Es/N0_eff_dB"]) + 2.0
ax.set_xlim(15, 90)
ax.set_ylim(2, y_top)
ax.text(LEO_EL_REF_DEG + 0.7, y_top - 0.6, f"Min. design\nEl = {LEO_EL_REF_DEG:.0f}°", fontsize=8, va="top")
ax.set_xlabel("Elevation Angle [deg]")
ax.set_ylabel("Effective $E_s/N_0$ [dB] (incl. 1.0 dB impl. loss)")
ax.set_title(f"LEO Ku-band $E_s/N_0$ vs. Elevation Angle ({SITE_NAME})")
ax.legend(loc="lower right", ncol=2, frameon=True, framealpha=0.92, fontsize=7.6)
plt.tight_layout(rect=[0, 0, 0.91, 1])
fig.savefig(f"{OUTPUT_DIR}/fig1_esno_vs_elevation_leo_geo.png")
plt.close(fig)

# --- Figure 2: Es/N0 vs Rain Rate ---
rain_grid = np.linspace(0, 40, 81)
curves = {k: [] for k in ["g_dl_r", "g_ul_r", "l_dl_r", "l_ul_r",
                          "g_dl_rd", "g_ul_rd", "l_dl_rd", "l_ul_rd"]}
cap_curves = {k: [] for k in ["g_dl", "g_ul", "l_dl", "l_ul"]}

for r in rain_grid:
    ro = eval_all_links(r, dust_20=0.0, is_storm=False, leo_el=LEO_EL_REF_DEG)
    rd = eval_all_links(r, dust_20=DUST_ZENITH_20GHZ_DB, is_storm=True, leo_el=LEO_EL_REF_DEG)
    for k, src, idx in [
        ("g_dl_r", ro, 0), ("g_ul_r", ro, 1), ("l_dl_r", ro, 2), ("l_ul_r", ro, 3),
        ("g_dl_rd", rd, 0), ("g_ul_rd", rd, 1), ("l_dl_rd", rd, 2), ("l_ul_rd", rd, 3),
    ]:
        curves[k].append(src[idx]["Es/N0_eff_dB"])
    cap_curves["g_dl"].append(rd[0]["Carrier_Mbps"])
    cap_curves["g_ul"].append(rd[1]["Carrier_Mbps"])
    cap_curves["l_dl"].append(rd[2]["Carrier_Mbps"])
    cap_curves["l_ul"].append(rd[3]["Carrier_Mbps"])

y_min_2 = min(-10.0, np.floor(min(curves["g_ul_rd"]) - 2.0))
y_max_2 = max(20.0, np.ceil(max(curves["g_dl_r"]) + 2.0))

fig, ax = plt.subplots(figsize=(8.6, 5.2))
ax.plot(rain_grid, curves["g_dl_r"],  color=C_GEO_DL, lw=2.0, label="GEO Ka DL — Rain only")
ax.plot(rain_grid, curves["g_dl_rd"], color=C_GEO_DL, lw=1.8, ls="--", label="GEO Ka DL — Rain + dust")
ax.plot(rain_grid, curves["g_ul_r"],  color=C_GEO_UL, lw=2.0, label="GEO Ka UL (30 GHz) — Rain only")
ax.plot(rain_grid, curves["g_ul_rd"], color=C_GEO_UL, lw=1.8, ls="--", label="GEO Ka UL — Rain + dust")
ax.plot(rain_grid, curves["l_dl_r"],  color=C_LEO_DL, lw=2.0, label="LEO Ku DL (25°) — Rain only")
ax.plot(rain_grid, curves["l_dl_rd"], color=C_LEO_DL, lw=1.8, ls="--", label="LEO Ku DL — Rain + dust")
ax.plot(rain_grid, curves["l_ul_r"],  color=C_LEO_UL, lw=2.0, label="LEO Ku UL (25°) — Rain only")
ax.plot(rain_grid, curves["l_ul_rd"], color=C_LEO_UL, lw=1.8, ls="--", label="LEO Ku UL — Rain + dust")
ax.axhspan(y_min_2, -2.35, color="red", alpha=0.07, label="Outage (< QPSK 1/4: -2.35 dB)")
ax.axhline(1.00, color="black", lw=0.9, ls=":", alpha=0.6)
ax.text(39.5, 1.35, "QPSK 1/2 (1.0 dB)", ha="right", fontsize=7.5)
ax.set_xlim(0, 40)
ax.set_ylim(y_min_2, y_max_2)
ax.set_xlabel("Rain Rate [mm/h] (ITU-R P.838-3 + parametric path)")
ax.set_ylabel("Effective $E_s/N_0$ [dB]")
ax.set_title(f"Link Degradation vs. Rain Rate: GEO Ka (El={geo['el_deg']:.1f}°) vs. LEO Ku (El={LEO_EL_REF_DEG:.0f}°)")
ax.legend(loc="lower left", ncol=2, frameon=True, framealpha=0.92, fontsize=7.6)
plt.tight_layout()
fig.savefig(f"{OUTPUT_DIR}/fig2_esno_vs_rain_rate.png")
plt.close(fig)

# --- Figure 3: ACM Carrier Capacity vs Rain | LEO Slant Range & Doppler ---
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.4, 4.6))
ax1.step(rain_grid, cap_curves["l_dl"], where="post", color=C_LEO_DL, lw=2.1, label="LEO Ku DL (100 Msps beam)")
ax1.step(rain_grid, cap_curves["g_dl"], where="post", color=C_GEO_DL, lw=2.1, label="GEO Ka DL (30 Msps beam)")
ax1.step(rain_grid, cap_curves["l_ul"], where="post", color=C_LEO_UL, lw=1.9, ls="--", label="LEO Ku UL (20 Msps beam)")
ax1.step(rain_grid, cap_curves["g_ul"], where="post", color=C_GEO_UL, lw=1.9, ls="--", label="GEO Ka UL (10 Msps beam)")
ax1.set_xlim(0, 40)
ax1.set_ylim(0, max(max(cap_curves["l_dl"]), max(cap_curves["g_dl"])) * 1.15)
ax1.set_xlabel("Rain Rate [mm/h] (+ Dust & Radome Loss)")
ax1.set_ylabel("Shared Carrier Throughput [Mbps]")
ax1.set_title("DVB-S2 ACM Throughput vs. Rain Rate")
ax1.legend(loc="upper right", fontsize=7.9)

sl_sw_12 = leo_geometry(el_grid, h_km=STARLINK_ALT_KM, f_ghz=12.0)
sl_sw_14 = leo_geometry(el_grid, h_km=STARLINK_ALT_KM, f_ghz=14.0)
ow_sw_12 = leo_geometry(el_grid, h_km=ONEWEB_ALT_KM, f_ghz=12.0)

l1 = ax2.plot(el_grid, sl_sw_12["d_km"], color="#2b5b84", lw=2.1, label=f"Starlink {STARLINK_ALT_KM:.0f} km range")
l2 = ax2.plot(el_grid, ow_sw_12["d_km"], color=C_ONEWEB, lw=1.9, ls="-.", label=f"OneWeb {ONEWEB_ALT_KM:.0f} km range")
ax2.set_xlabel("Elevation Angle [deg]")
ax2.set_ylabel("Slant Range [km]", color="#2b5b84")
ax2.tick_params(axis="y", labelcolor="#2b5b84")
ax2.set_xlim(15, 90)
ax2.set_title("LEO Slant Range & Max Doppler (Starlink vs. OneWeb)")

ax2r = ax2.twinx()
l3 = ax2r.plot(el_grid, sl_sw_12["doppler_khz"], color=C_LEO_DL, lw=1.9, ls="--", label="Starlink Doppler @ 12 GHz")
l4 = ax2r.plot(el_grid, sl_sw_14["doppler_khz"], color=C_LEO_UL, lw=1.7, ls=":", label="Starlink Doppler @ 14 GHz")
l5 = ax2r.plot(el_grid, ow_sw_12["doppler_khz"], color="#33a02c", lw=1.7, ls="--", label="OneWeb Doppler @ 12 GHz")
ax2r.set_ylabel("Max |Doppler Shift| [kHz]", color=C_LEO_DL)
ax2r.tick_params(axis="y", labelcolor=C_LEO_DL)
ax2r.grid(False)

lines = l1 + l2 + l3 + l4 + l5
ax2.legend(lines, [l.get_label() for l in lines], loc="upper right", fontsize=7.2)
plt.tight_layout()
fig.savefig(f"{OUTPUT_DIR}/fig3_acm_capacity_and_doppler.png")
plt.close(fig)

# --- Figure 4: Grouped Bar Comparison (Clear vs Storm vs Optional ITU-Rpy) ---
labels_4 = [r["Link"] for r in rows_clear]
x = np.arange(len(labels_4))
bar_sets = [
    ("Clear sky", [r["Es/N0_eff_dB"] for r in rows_clear], "#2b5b84"),
    (f"Storm ({RAIN_RATE_STORM_MMH:.0f} mm/h + dust)", [r["Es/N0_eff_dB"] for r in rows_storm], "#d95f02"),
]
if rows_itur is not None:
    bar_sets.append(("ITU-Rpy p=0.1% + dust", [r["Es/N0_eff_dB"] for r in rows_itur], "#7570b3"))
if rows_itur4 is not None:
    bar_sets.append(("ITU-Rpy p=0.01% + dust", [r["Es/N0_eff_dB"] for r in rows_itur4], "#7f7f7f"))

n_b = len(bar_sets)
w = 0.84 / n_b
all_vals = [v for _, vals, _ in bar_sets for v in vals]
y_lo = min(0.0, np.floor(min(all_vals) - 2.0))
y_hi = max(22.0, np.ceil(max(all_vals) + 5.0))

fig, ax = plt.subplots(figsize=(8.6, 4.8))
for i, (lbl, vals, clr) in enumerate(bar_sets):
    offs = (i - (n_b - 1) / 2.0) * w
    bars = ax.bar(x + offs, vals, width=w, color=clr, label=lbl)
    for b in bars:
        h = b.get_height()
        ax.text(
            b.get_x() + b.get_width() / 2.0,
            h + 0.35 if h >= 0 else h - 0.35,
            f"{h:.1f}", ha="center",
            va="bottom" if h >= 0 else "top",
            fontsize=7.4, fontweight="bold",
        )

ax.axhline(4.03, color="#2ca02c", lw=1.3, ls="--", label="QPSK 3/4 threshold (4.03 dB)")
ax.set_xticks(x)
ax.set_xticklabels(labels_4)
ax.set_ylim(y_lo, y_hi)
ax.set_ylabel("Effective $E_s/N_0$ [dB] (incl. 1.0 dB impl. loss)")
ax.set_title(f"GEO HTS Ka vs. LEO Ku (El={LEO_EL_REF_DEG:.0f}°): Clear Sky vs. Adverse Weather")
ax.legend(loc="upper center", ncol=3, fontsize=7.6)
plt.tight_layout()
fig.savefig(f"{OUTPUT_DIR}/fig4_link_budget_summary.png")
plt.close(fig)

# --- Figure 5: End-to-End RTT Latency Breakdown (ITU-T G.114 Ref) ---
fig, ax = plt.subplots(figsize=(8.8, 4.2))
y = np.arange(len(lat_df))
colors_lat = ["#1f4e79", "#4f81bd", "#e08214", "#8c564b"]
labels_lat = ["Propagation (4 hops)", "Modem / FEC / proc.", "Gateway & core routing", "Queue / handover"]

left = np.zeros(len(lat_df))
for col, clr, lbl in zip(comp_cols, colors_lat, labels_lat):
    vals = lat_df[col].values
    ax.barh(y, vals, left=left, height=0.56, color=clr, label=lbl)
    left += vals

for i, total in enumerate(lat_df["Total_E2E_RTT_ms"].values):
    ax.text(total + 10, i, f"{total:.1f} ms RTT", va="center", fontsize=8.6, fontweight="bold")

ax.axvline(300.0, color="#2ca02c", lw=1.4, ls="--")
ax.text(306.0, 2.5, "ITU-T G.114 limit\n(150 ms 1-way ≈ 300 ms RTT)",
        color="#2ca02c", fontsize=7.8, va="center")
ax.set_yticks(y)
ax.set_yticklabels(lat_df["System"])
ax.invert_yaxis()
ax.set_xlim(0, max(760.0, lat_df["Total_E2E_RTT_ms"].max() + 140.0))
ax.set_xlabel("Round-Trip Time [ms] (illustrative processing terms)")
ax.set_title("End-to-End Latency Breakdown: GEO HTS vs. OneWeb vs. Starlink")
ax.legend(loc="lower right", ncol=2, frameon=True, framealpha=0.92, fontsize=7.8)
plt.tight_layout()
fig.savefig(f"{OUTPUT_DIR}/fig5_latency_breakdown.png")
plt.close(fig)

# --- Figure 6: Net DL Capacity per Site | 3-Year TCO per Site ---
fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(11.4, 4.8))

geo_sub = cap_df[cap_df["System"] == "GEO HTS (Ka)"]
leo_sub = cap_df[cap_df["System"] == "LEO (Ku, El=25°)"]
ax1.plot(leo_sub["Sites_per_Beam"], leo_sub["DL_CIR_Clear_Mbps"], "o-", color=C_LEO_DL, lw=2.0, label="LEO Ku DL — Clear")
ax1.plot(leo_sub["Sites_per_Beam"], leo_sub["DL_CIR_Adverse_Mbps"], "o--", color=C_LEO_DL, lw=1.8, label=f"LEO Ku DL — {adverse_label}")
ax1.plot(geo_sub["Sites_per_Beam"], geo_sub["DL_CIR_Clear_Mbps"], "s-", color=C_GEO_DL, lw=2.0, label="GEO Ka DL — Clear")
ax1.plot(geo_sub["Sites_per_Beam"], geo_sub["DL_CIR_Adverse_Mbps"], "s--", color=C_GEO_DL, lw=1.8, label=f"GEO Ka DL — {adverse_label}")
ax1.axhline(TARGET_SITE_DL_MBPS, color="#2ca02c", lw=1.3, ls=":", label=f"Target ({TARGET_SITE_DL_MBPS:.0f} Mbps/site)")
ax1.set_xlabel("Rural Cell Sites Sharing One Carrier Beam")
ax1.set_ylabel(f"Net DL CIR per Site [Mbps] (after {OVERHEAD_FRAC*100:.0f}% OH)")
ax1.set_title("Per-Site Capacity vs. Beam Sharing")
ax1.set_xlim(3, 31)
ax1.set_ylim(0, max(leo_sub["DL_CIR_Clear_Mbps"].max(), geo_sub["DL_CIR_Clear_Mbps"].max(), 20) * 1.12)
ax1.legend(loc="upper right", fontsize=7.6)

x_t = np.arange(len(tco_df))
hw = tco_df["CapEx_HW_USD"].values
inst = tco_df["CapEx_Install_Prot_USD"].values
svc3 = YEARS * tco_df["OpEx_Service_yr"].values
pm3 = YEARS * tco_df["OpEx_Power_Maint_yr"].values

ax2.bar(x_t, hw, width=0.50, color="#1f4e79", label="Terminal HW")
ax2.bar(x_t, inst, width=0.50, bottom=hw, color="#4f81bd", label="Install & IP66/surge")
ax2.bar(x_t, svc3, width=0.50, bottom=hw + inst, color="#d95f02", label=f"Service plan ({YEARS} yr)")
ax2.bar(x_t, pm3, width=0.50, bottom=hw + inst + svc3, color="#7f7f7f", label=f"UZ elec. & dust maint. ({YEARS} yr)")

for i, total in enumerate(tco_df["TCO_3yr_per_site_USD"].values):
    ax2.text(i, total + 500, f"${total:,.0f}", ha="center", va="bottom", fontsize=9, fontweight="bold")

ax2.set_xticks(x_t)
ax2.set_xticklabels(tco_df["System"])
ax2.set_ylim(0, tco_df["TCO_3yr_per_site_USD"].max() * 1.28)
ax2.set_ylabel("3-Year TCO per Site [USD] (mixed public/assumptions)")
ax2.set_title("3-Year Rural Site TCO Breakdown")
ax2.legend(loc="upper center", ncol=2, frameon=True, framealpha=0.92, fontsize=7.6)

plt.tight_layout()
fig.savefig(f"{OUTPUT_DIR}/fig6_capacity_and_tco.png")
plt.close(fig)

# ------------------------------------------------------------------------------
# 10. PACKAGE ALL OUTPUTS INTO A SINGLE ZIP ARCHIVE
# ------------------------------------------------------------------------------
zip_path = "team2_p2_outputs.zip"
with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
    for fname in sorted(os.listdir(OUTPUT_DIR)):
        zf.write(os.path.join(OUTPUT_DIR, fname), arcname=fname)

print(f"\nPackaged {len(os.listdir(OUTPUT_DIR))} files into '{zip_path}':")
for f in sorted(os.listdir(OUTPUT_DIR)):
    print("  -", f)

# file: BusinessIntelligence.py
from __future__ import annotations

import datetime as dt
import os
import re
import zipfile
from pathlib import Path
from typing import Any, Iterable, Sequence

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st

# =============================================================================
# THEME — dark liquid glass, aligned with the dashboard home page
# =============================================================================
AMUNDI_COLORS: dict[str, str] = {
    "AmundiCyan": "#00B6ED",
    "AmundiCyan100": "#00A0E3",
    "AmundiBlue100": "#004F9F",
    "AmundiBlueGray": "#457296",
    "AmundiAquaGreen": "#39B2B6",
    "AmundiMagenta": "#E6325E",
    "AmundiOrange": "#F07D00",
    "AmundiGold": "#C19135",
    "AmundiBlue": "#009EE0",
    "AmundiRed": "#C94F39",
    "AmundiGrey": "#767A7E",
    "AmundiGreen": "#97BF0D",
    "AmundiCobalt": "#006A82",
    "AmundiDarkBlue": "#001C4B",
    "AmundiPurple": "#8A4185",
    "AmundiBeige": "#B5A48C",
}

THEME: dict[str, str] = {
    "primary": AMUNDI_COLORS["AmundiCyan100"],
    "primary_dark": AMUNDI_COLORS["AmundiBlue100"],
    "accent": AMUNDI_COLORS["AmundiAquaGreen"],
    "bg": "#151D2A",
    "bg2": "#1C2634",
    "panel": "rgba(10, 15, 25, 0.62)",
    "panel2": "rgba(9, 16, 30, 0.80)",
    "text": "#EEF5FF",
    "muted": "rgba(238,245,255,0.74)",
    "muted2": "rgba(238,245,255,0.58)",
    "danger": AMUNDI_COLORS["AmundiRed"],
    "success": AMUNDI_COLORS["AmundiGreen"],
    "card_border": "rgba(0, 160, 227, 0.18)",
    "card_border_strong": "rgba(0, 160, 227, 0.38)",
    "grid": "rgba(255,255,255,0.12)",
    "grid2": "rgba(255,255,255,0.20)",
    "shadow": "0 24px 70px rgba(0, 0, 0, 0.42)",
    "shadow2": "0 12px 30px rgba(0, 0, 0, 0.24)",
    "chart_secondary": AMUNDI_COLORS["AmundiDarkBlue"],
    "chart_accent": AMUNDI_COLORS["AmundiAquaGreen"],
}

PLOTLY_COLORWAY = [
    AMUNDI_COLORS["AmundiCyan100"],
    AMUNDI_COLORS["AmundiBlue100"],
    AMUNDI_COLORS["AmundiAquaGreen"],
    AMUNDI_COLORS["AmundiOrange"],
    AMUNDI_COLORS["AmundiGold"],
    AMUNDI_COLORS["AmundiPurple"],
    AMUNDI_COLORS["AmundiBlueGray"],
    AMUNDI_COLORS["AmundiGrey"],
    AMUNDI_COLORS["AmundiCobalt"],
    AMUNDI_COLORS["AmundiMagenta"],
]
px.defaults.template = "plotly_dark"

# =============================================================================
# CONFIG
# =============================================================================

SHEET_NAME = "Data BR (modified)"

# PROJECT_DIR doit être fourni par Dashboard.py lorsque le module est ouvert
# depuis le dashboard principal.
#
# En fonctionnement autonome, le dossier contenant BusinessIntelligence.py
# est utilisé comme racine de secours.
PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

try:
    _secrets_comp_dir = st.secrets.get(
        "COMPETITORS_DIR"
    )  # type: ignore[attr-defined]
except Exception:
    _secrets_comp_dir = None

# Priorité :
# 1. COMPETITORS_DIR transmis par configuration ;
# 2. secret Streamlit COMPETITORS_DIR ;
# 3. chemins relatifs au Project Dir.
#
# Adaptez uniquement les dossiers relatifs ci-dessous si votre fichier
# Business Intelligence est rangé dans un autre sous-dossier du projet.
_DATA_DIR_CANDIDATES = [
    os.environ.get("COMPETITORS_DIR", "").strip(),
    str(_secrets_comp_dir).strip()
    if _secrets_comp_dir
    else "",
    str(PROJECT_DIR / "Business Intelligence" / "2026"),
    str(PROJECT_DIR / "BusinessIntelligence" / "2026"),
    str(PROJECT_DIR / "data" / "Business Intelligence" / "2026"),
    str(PROJECT_DIR / "data" / "BusinessIntelligence" / "2026"),
]

DATA_DIR = next(
    (
        Path(candidate).resolve()
        for candidate in _DATA_DIR_CANDIDATES
        if candidate
        and Path(candidate).is_dir()
    ),
    Path(
        _DATA_DIR_CANDIDATES[2]
        or PROJECT_DIR / "data" / "Business Intelligence" / "2026"
    ).resolve(),
)

# =============================================================================
# COLUMN NAMES
# =============================================================================
COL_FUND_NAME = "Fund Name"
COL_ISIN = "Share Class ISIN Code"

COL_MG_NAME = "Master Group Name"
COL_MGMT_TYPE = "Fund Management Type"
COL_ASSET_TYPE = "Asset Type"
COL_DETAILED_ASSET_TYPE = "Detailled Asset Type"
COL_DISTRIBUTION = "Fund Distribution Type"
COL_MARKET = "Fund Market"
COL_RI_FLAG = "RI fund ?"
COL_RI_APPROACH = "Responsible Investing"
COL_DOMICILE = "Fund Domicile"

COL_TNA_LATEST = "TNA latest M"

ENS_MONTH_COLS = [
    "ENS M-12",
    "ENS M-11",
    "ENS M-10",
    "ENS M-9",
    "ENS M-8",
    "ENS M-7",
    "ENS M-6",
    "ENS M-5",
    "ENS M-4",
    "ENS M-3",
    "ENS M-2",
    "ENS M-1",
    "ENS latest M",
]
ENS_PERIOD_COLS = ["ENS 3M", "ENS 6M", "ENS YTD", "ENS 1Y", "ENS 3Y", "ENS 5Y"]

# =============================================================================
# UI HELPERS
# =============================================================================
def ui_segmented(label: str, options: list[str], default: str, key: str | None = None) -> str:
    seg = getattr(st, "segmented_control", None)
    if callable(seg):
        try:
            return seg(label, options=options, default=default, key=key)
        except TypeError:
            pass
    return st.radio(label, options, index=options.index(default), horizontal=True, key=key)


# =============================================================================
# STYLE / CSS
# =============================================================================
def apply_bi_css() -> None:
    st.markdown(
        f"""
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {{
  background:
    radial-gradient(circle at 10% 0%, rgba(0,160,227,0.20), transparent 22%),
    radial-gradient(circle at 85% 10%, rgba(57,178,182,0.10), transparent 18%),
    radial-gradient(circle at 50% 100%, rgba(0,160,227,0.08), transparent 24%),
    linear-gradient(180deg, {THEME["bg"]} 0%, {THEME["bg2"]} 100%) !important;
  color: {THEME["text"]} !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1440px;
  padding-top: 1.15rem;
  padding-bottom: 1.25rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.94), rgba(8,12,22,0.92)) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
  box-shadow: inset -1px 0 0 rgba(255,255,255,0.02);
}}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div {{
  color: rgba(244,250,255,0.92) !important;
}}

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: #DDEBFA !important;
}}

[data-testid="stSidebar"] hr {{
  border-color: rgba(255,255,255,0.10) !important;
}}

.section-title {{
  font-size: 1.05rem;
  font-weight: 850;
  color: #DDEBFA;
  margin: 0.2rem 0 0.65rem 0;
  letter-spacing: -0.01em;
}}

.bi-hero {{
  display: flex;
  justify-content: center;
  align-items: center;
  margin-top: 0.5rem;
  margin-bottom: 1rem;
}}

.bi-hero-shell {{
  width: min(100%, 1180px);
  text-align: center;
  padding: 1.25rem 1.35rem 1.05rem;
  border-radius: 30px;
  background: linear-gradient(180deg, rgba(11,17,30,0.78), rgba(7,13,25,0.58));
  border: 1px solid rgba(0, 160, 227, 0.22);
  box-shadow: {THEME["shadow"]};
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
  position: relative;
  overflow: hidden;
}}

.bi-hero-shell::before {{
  content: "";
  position: absolute;
  inset: -2px;
  background:
    radial-gradient(circle at 20% 20%, rgba(0, 160, 227, 0.18), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57, 178, 182, 0.10), transparent 16%),
    radial-gradient(circle at 50% 100%, rgba(0, 160, 227, 0.08), transparent 20%);
  pointer-events: none;
}}

.bi-hero-title {{
  font-size: clamp(2rem, 5.6vw, 4.15rem);
  line-height: 0.98;
  font-weight: 850;
  margin: 0;
  color: #F4FBFF;
  letter-spacing: -0.05em;
  text-shadow: 0 0 40px rgba(0, 160, 227, 0.18);
}}

.bi-hero-subtitle {{
  margin: 0.75rem auto 0;
  max-width: 860px;
  font-size: 1rem;
  line-height: 1.55;
  color: rgba(238,245,255,0.72);
}}

.bi-kpi-card {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.84), rgba(12, 18, 31, 0.82));
  border: 1px solid {THEME["card_border_strong"]};
  border-radius: 18px;
  padding: 16px 18px;
  box-shadow: {THEME["shadow"]};
  backdrop-filter: blur(16px) saturate(140%);
  -webkit-backdrop-filter: blur(16px) saturate(140%);
  overflow: hidden;
  position: relative;
}}

.bi-kpi-card::before {{
  content: "";
  position: absolute;
  inset: 0;
  background: linear-gradient(145deg, rgba(0,160,227,0.08), transparent 38%);
  pointer-events: none;
}}

.bi-kpi-label {{
  color: rgba(244,250,255,0.72);
  font-size: 0.83rem;
  margin-bottom: 6px;
  letter-spacing: 0.01em;
}}

.bi-kpi-value {{
  color: #F4FAFF;
  font-size: 1.55rem;
  font-weight: 800;
  line-height: 1.08;
}}

.bi-kpi-sub {{
  color: rgba(244,250,255,0.64);
  font-size: 0.84rem;
  margin-top: 6px;
}}

.kpi-row {{
  display: flex;
  gap: 0.75rem;
  flex-wrap: wrap;
}}

.kpi-chip {{
  display: inline-flex;
  align-items: center;
  gap: 0.4rem;
  padding: 0.35rem 0.7rem;
  border-radius: 999px;
  background: rgba(0,160,227,0.10);
  border: 1px solid rgba(0,160,227,0.18);
  color: rgba(244,250,255,0.92);
  font-size: 0.78rem;
  font-weight: 750;
}}

.stButton > button {{
  background: linear-gradient(135deg, rgba(0,160,227,0.95), rgba(0,79,159,0.90)) !important;
  color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.46) !important;
  border-radius: 12px !important;
  padding: 0.56rem 0.9rem !important;
  font-weight: 750 !important;
  box-shadow: 0 12px 26px rgba(0,0,0,0.20);
}}
.stButton > button,
.stButton > button * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}
.stButton > button:hover {{
  background: linear-gradient(135deg, rgba(0,160,227,1), rgba(0,79,159,0.98)) !important;
}}

div[data-testid="stSegmentedControl"] {{
  background: linear-gradient(180deg, rgba(18, 25, 40, 0.86), rgba(12, 18, 31, 0.82)) !important;
  border: 1px solid rgba(0,160,227,0.28) !important;
  border-radius: 18px !important;
  padding: 0.35rem !important;
  box-shadow:
    0 14px 32px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
  backdrop-filter: blur(14px) saturate(150%) !important;
  -webkit-backdrop-filter: blur(14px) saturate(150%) !important;
}}

div[data-testid="stSegmentedControl"] button,
div[data-testid="stSegmentedControl"] [role="radio"] {{
  min-height: 44px !important;
  padding: 0.55rem 0.9rem !important;
  border-radius: 14px !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
  background: rgba(255,255,255,0.96) !important;
  border: 1px solid rgba(16,24,40,0.08) !important;
  transition: transform 0.16s ease, background 0.16s ease, color 0.16s ease, border-color 0.16s ease;
  font-weight: 700 !important;
  opacity: 1 !important;
  text-shadow: none !important;
}}

div[data-testid="stSegmentedControl"] button *,
div[data-testid="stSegmentedControl"] [role="radio"] * {{
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
  opacity: 1 !important;
  text-shadow: none !important;
  font-weight: 700 !important;
}}

div[data-testid="stSegmentedControl"] button:hover,
div[data-testid="stSegmentedControl"] [role="radio"]:hover {{
  background: rgba(245,248,252,0.98) !important;
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
  border-color: rgba(0,160,227,0.20) !important;
  transform: translateY(-1px);
}}

div[data-testid="stSegmentedControl"] button[aria-pressed="true"],
div[data-testid="stSegmentedControl"] button[aria-selected="true"],
div[data-testid="stSegmentedControl"] [role="radio"][aria-checked="true"] {{
  background: rgba(255,255,255,0.98) !important;
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
  border-color: rgba(0,160,227,0.42) !important;
  box-shadow:
    0 10px 24px rgba(0,160,227,0.12),
    inset 0 1px 0 rgba(255,255,255,0.12) !important;
  font-weight: 850 !important;
}}

div[data-testid="stSegmentedControl"] button[aria-pressed="true"] *,
div[data-testid="stSegmentedControl"] button[aria-selected="true"] *,
div[data-testid="stSegmentedControl"] [role="radio"][aria-checked="true"] * {{
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
  opacity: 1 !important;
  text-shadow: none !important;
  font-weight: 850 !important;
}}

div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.96) !important;
  border: 1px solid {THEME["card_border_strong"]} !important;
  box-shadow: 0 10px 26px rgba(0,0,0,0.20) !important;
  border-radius: 12px !important;
  min-height: 46px !important;
}}

div[data-baseweb="select"] * {{
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
}}

div[data-baseweb="select"] input {{
  color: #000000 !important;
  -webkit-text-fill-color: #000000 !important;
}}

div[data-baseweb="menu"] [role="option"],
div[data-baseweb="popover"] [role="option"] {{
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}}

div[data-testid="stMultiSelect"] [data-baseweb="tag"] {{
  background: rgba(0,160,227,0.16) !important;
  color: #F4FAFF !important;
}}

div[data-testid="stTextInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stDateInput"] input,
section[data-testid="stSidebar"] textarea,
section[data-testid="stSidebar"] input {{
  background: rgba(255,255,255,0.96) !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
  border: 1px solid rgba(0,160,227,0.22) !important;
}}

div[data-testid="stTextInput"] input::placeholder {{
  color: rgba(16,24,40,0.45) !important;
}}

div[data-testid="stToggle"] {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.90), rgba(12, 18, 31, 0.82)) !important;
  border: 1px solid rgba(0,160,227,0.30) !important;
  border-radius: 16px !important;
  padding: 0.55rem 0.75rem !important;
  margin-bottom: 0.50rem !important;
  box-shadow:
    0 14px 32px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06),
    0 0 0 1px rgba(0,160,227,0.06) !important;
  backdrop-filter: blur(14px) saturate(150%) !important;
  -webkit-backdrop-filter: blur(14px) saturate(150%) !important;
}}

div[data-testid="stToggle"] label {{
  color: #FFFFFF !important;
  font-weight: 800 !important;
}}

div[data-testid="stToggle"] button[role="switch"][aria-checked="true"] {{
  box-shadow:
    0 0 0 2px rgba(0,160,227,0.22),
    0 0 16px rgba(0,160,227,0.18) !important;
}}

button[data-baseweb="tab"] {{
  color: rgba(244,250,255,0.72) !important;
}}
button[data-baseweb="tab"][aria-selected="true"] {{
  color: #F4FAFF !important;
}}

.stTabs [data-baseweb="tab-list"] {{
  background: rgba(10, 15, 25, 0.35);
  border-radius: 14px;
  padding: 0.25rem;
}}

.stCaption {{
  color: rgba(244,250,255,0.68) !important;
}}

div[data-testid="stPlotlyChart"],
div[data-testid="stPlotlyChart"] > div,
.js-plotly-plot,
.plot-container,
.svg-container {{
  background: transparent !important;
}}
.js-plotly-plot .main-svg {{
  background: transparent !important;
}}

.bi-table-wrap {{
  width: 100%;
  background:
    linear-gradient(180deg, rgba(11, 17, 30, 0.82), rgba(8, 13, 24, 0.72));
  border: 1px solid rgba(0, 160, 227, 0.18);
  border-radius: 18px;
  overflow: hidden;
  box-shadow:
    0 18px 46px rgba(0, 0, 0, 0.32),
    inset 0 1px 0 rgba(255, 255, 255, 0.04);
}}

.bi-table-head {{
  padding: 0.85rem 0.9rem 0.45rem 0.9rem;
  border-bottom: 1px solid rgba(255,255,255,0.10);
}}

.bi-table-title {{
  font-size: 0.96rem;
  font-weight: 850;
  color: #FFFFFF;
  line-height: 1.1;
}}

.bi-table-subtitle {{
  margin-top: 4px;
  font-size: 0.74rem;
  color: rgba(255,255,255,0.68);
}}

.bi-table-note {{
  padding: 0 0.9rem 0.85rem 0.9rem;
  font-size: 0.72rem;
  color: rgba(255,255,255,0.64);
}}

.bi-table-scroll {{
  max-height: 650px;
  overflow: auto;
  position: relative;
  isolation: isolate;
}}

table.bi-table {{
  width: 100%;
  border-collapse: separate;
  border-spacing: 0;
  color: #F4FAFF;
  font-size: 0.84rem;
}}

table.bi-table thead {{
  position: sticky;
  top: 0;
  z-index: 30;
}}

table.bi-table thead th {{
  position: sticky;
  top: 0;
  z-index: 30;
  background: linear-gradient(180deg, rgba(10,16,28,0.98), rgba(8,12,22,0.98));
  color: #FFFFFF;
  text-align: left;
  padding: 8px 10px;
  border-bottom: 1px solid rgba(255,255,255,0.18);
  font-weight: 850;
  white-space: nowrap;
  box-shadow: 0 2px 0 rgba(255,255,255,0.06);
}}

table.bi-table tbody td {{
  padding: 8px 10px;
  border-bottom: 1px solid rgba(255,255,255,0.06);
  vertical-align: top;
}}

table.bi-table tbody tr:nth-child(even) td {{
  background: rgba(255,255,255,0.025);
}}

table.bi-table tbody tr:hover td {{
  background: rgba(0,160,227,0.10);
}}

.bi-num-pos {{ color: #33C481; font-weight: 800; }}
.bi-num-neg {{ color: #FF6B6B; font-weight: 800; }}
.bi-num-neutral {{ color: rgba(255,255,255,0.85); font-weight: 700; }}

.bi-row-total td {{
  background: rgba(0,160,227,0.10) !important;
  font-weight: 900 !important;
}}

.bi-row-highlight td {{
  background: rgba(0,160,227,0.16) !important;
  font-weight: 900 !important;
}}

.bi-row-parent td {{
  background: rgba(0,160,227,0.10) !important;
  font-weight: 850 !important;
}}

.bi-pill-up, .bi-pill-down, .bi-pill-flat {{
  display:inline-flex; align-items:center; justify-content:center;
  padding: 2px 8px; border-radius: 999px;
  font-weight: 900; font-size: 0.8rem;
}}
.bi-pill-up {{
  background: rgba(51,196,129,0.14);
  color: #8AF0B8;
}}
.bi-pill-down {{
  background: rgba(255,107,107,0.14);
  color: #FFB2B2;
}}
.bi-pill-flat {{
  background: rgba(255,255,255,0.08);
  color: rgba(255,255,255,0.9);
}}

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: #DDF7FF !important;
}}

hr {{
  border-color: rgba(255,255,255,0.10) !important;
}}
</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# HTML TABLE HELPERS
# =============================================================================
def _is_blank_cell(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    s = str(v).replace("\xa0", " ").strip()
    return s == "" or s.lower() in {"nan", "none", "na"}


def _fmt_cell(v: Any, *, pct: bool = False, decimals: int = 2) -> str:
    if _is_blank_cell(v):
        return "—"
    if isinstance(v, (pd.Timestamp, dt.date, dt.datetime)):
        try:
            return pd.Timestamp(v).strftime("%d/%m/%Y")
        except Exception:
            return str(v)
    try:
        x = float(v)
        if pct:
            if abs(x) <= 1:
                return f"{x:.2%}"
            return f"{x:.2f}%"
        s = f"{x:,.{decimals}f}"
        return s.replace(",", " ")
    except Exception:
        return str(v)


def _render_html_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    pct_cols: set[str] | None = None,
    num_cols: set[str] | None = None,
    highlight_col: str | None = None,
    highlight_values: set[str] | None = None,
    highlight_total_rows: bool = False,
    highlight_parent_rows: bool = False,
    render_trend_pill: bool = False,
    note: str = "",
) -> None:
    if df is None or df.empty:
        st.info("No data available.")
        return

    pct_cols = pct_cols or set()
    num_cols = num_cols or set()
    highlight_values = {str(v).strip().lower() for v in (highlight_values or set())}

    body_rows: list[str] = []
    for _, row in df.iterrows():
        row_classes: list[str] = []
        row_label = str(row.get(highlight_col, "")) if highlight_col else ""
        row_label_norm = row_label.strip().lower()

        if highlight_total_rows and ("total" in row_label_norm):
            row_classes.append("bi-row-total")
        if highlight_parent_rows and row_label_norm in {"rates", "credit", "crédit", "currencies"}:
            row_classes.append("bi-row-parent")
        if highlight_col and highlight_values and row_label_norm in highlight_values:
            row_classes.append("bi-row-highlight")

        tds: list[str] = []
        for c in df.columns:
            v = row.get(c, "")
            if render_trend_pill and c == "Trend":
                vv = str(v).strip()
                if vv == "▲":
                    cell = "<span class='bi-pill-up'>▲</span>"
                elif vv == "▼":
                    cell = "<span class='bi-pill-down'>▼</span>"
                else:
                    cell = "<span class='bi-pill-flat'>▶</span>"
                tds.append(f"<td>{cell}</td>")
                continue

            if c in pct_cols:
                txt = _fmt_cell(v, pct=True)
                tds.append(f"<td>{txt}</td>")
                continue

            if c in num_cols:
                try:
                    x = float(v)
                    txt = f"{x:,.2f}".replace(",", " ")
                    if x > 0:
                        cls = "bi-num-pos"
                    elif x < 0:
                        cls = "bi-num-neg"
                    else:
                        cls = "bi-num-neutral"
                    tds.append(f"<td><span class='{cls}'>{txt}</span></td>")
                except Exception:
                    tds.append(f"<td>{'—' if pd.isna(v) else str(v)}</td>")
                continue

            if isinstance(v, (pd.Timestamp, dt.date, dt.datetime)):
                tds.append(f"<td>{pd.Timestamp(v).strftime('%d/%m/%Y')}</td>")
            else:
                txt = "—" if pd.isna(v) else str(v)
                tds.append(f"<td>{txt}</td>")

        body_rows.append(f"<tr class='{' '.join(row_classes)}'>{''.join(tds)}</tr>")

    header_html = "".join(f"<th>{str(c)}</th>" for c in df.columns)
    table_html = f"""
<div class="bi-table-wrap">
  <div class="bi-table-head">
    <div class="bi-table-title">{title}</div>
    {f'<div class="bi-table-subtitle">{subtitle}</div>' if subtitle else ''}
  </div>
  <div class="bi-table-scroll">
    <table class="bi-table">
      <thead><tr>{header_html}</tr></thead>
      <tbody>
        {''.join(body_rows)}
      </tbody>
    </table>
  </div>
  {f'<div class="bi-table-note">{note}</div>' if note else ''}
</div>
"""
    st.markdown(table_html, unsafe_allow_html=True)


# =============================================================================
# NUMERIC / TEXT HELPERS
# =============================================================================
def _hex_to_rgb(h: str) -> tuple[int, int, int]:
    s = h.strip().lstrip("#")
    if len(s) != 6:
        return (0, 0, 0)
    return (int(s[0:2], 16), int(s[2:4], 16), int(s[4:6], 16))


def _rgb_to_hex(rgb: tuple[int, int, int]) -> str:
    r, g, b = rgb
    return f"#{max(0, min(255, r)):02X}{max(0, min(255, g)):02X}{max(0, min(255, b)):02X}"


def _interp_hex(c1: str, c2: str, t: float) -> str:
    r1, g1, b1 = _hex_to_rgb(c1)
    r2, g2, b2 = _hex_to_rgb(c2)
    r = int(round(r1 + (r2 - r1) * t))
    g = int(round(g1 + (g2 - g1) * t))
    b = int(round(b1 + (b2 - b1) * t))
    return _rgb_to_hex((r, g, b))


def _gradient(c_start: str, c_end: str, n: int) -> list[str]:
    if n <= 1:
        return [c_end]
    return [_interp_hex(c_start, c_end, i / (n - 1)) for i in range(n)]


def _to_num(x: Any) -> float:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return np.nan
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = str(x).replace("\xa0", " ").strip()
    s = re.sub(r"[^0-9\-\.,]", "", s)
    s = s.replace(",", "")
    v = pd.to_numeric(s, errors="coerce")
    return float(v) if pd.notna(v) else np.nan


def _scale_pct_series_if_needed(s: pd.Series) -> pd.Series:
    x = pd.to_numeric(s, errors="coerce")
    mx = x.dropna().abs().max() if x is not None else np.nan
    if pd.notna(mx) and mx > 1.5 and mx <= 1000:
        return x / 100.0
    return x


def _scale_pct_df_if_needed(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    if df is None or df.empty or not cols:
        return df
    existing = [c for c in cols if c in df.columns]
    if not existing:
        return df
    out = df.copy()
    vals = pd.to_numeric(out[existing].stack(), errors="coerce")
    mx = vals.abs().max()
    if pd.notna(mx) and mx > 1.5:
        out[existing] = out[existing] / 100.0
    return out


def _empty_mask(s: pd.Series) -> pd.Series:
    ss = s.astype(str).str.strip()
    return ss.eq("") | ss.str.lower().eq("nan")


def _parse_yyyymm_from_filename(p: Path) -> tuple[int, int] | None:
    s = p.stem
    m = re.search(r"(?:\(|\b)(\d{4})\s+(\d{2})(?:\)|\b)\s*$", s)
    if not m:
        return None
    y = int(m.group(1))
    mm = int(m.group(2))
    if 1900 <= y <= 2100 and 1 <= mm <= 12:
        return (y, mm)
    return None


def _month_labels_from_file(latest_file: Path) -> list[str]:
    yymm = _parse_yyyymm_from_filename(latest_file)
    if yymm is None:
        base = pd.Timestamp.today().replace(day=1)
    else:
        y, m = yymm
        base = pd.Timestamp(y, m, 1)

    dts: list[pd.Timestamp] = []
    for c in ENS_MONTH_COLS:
        if c == "ENS latest M":
            k = 0
        else:
            mm = re.search(r"ENS\s+M-(\d+)", c)
            k = int(mm.group(1)) if mm else 0
        dts.append(base - pd.DateOffset(months=k))

    labels = [f"{dt:%m/%y}" for dt in dts]
    if len(set(labels)) != len(labels):
        labels = [f"{dt:%Y-%m}" for dt in dts]
    return labels


def _is_valid_xlsb_zip(p: Path) -> bool:
    try:
        if not p.exists() or not p.is_file():
            return False
        if p.name.startswith("~$"):
            return False
        if p.stat().st_size < 50_000:
            return False
        with zipfile.ZipFile(p, "r") as zf:
            _ = zf.namelist()
        return True
    except Exception:
        return False


def find_latest_xlsb(data_dir: Path) -> Path:
    if not data_dir.exists():
        raise FileNotFoundError(f"Folder not found: {data_dir}")

    files = [p for p in data_dir.glob("*.xlsb") if p.is_file() and not p.name.startswith("~$")]
    if not files:
        raise FileNotFoundError(f"No .xlsb files found in: {data_dir}")

    scored: list[tuple[tuple[int, int] | None, float, Path]] = []
    for p in files:
        try:
            if p.stat().st_size < 50_000:
                continue
            mt = p.stat().st_mtime
        except Exception:
            mt = 0.0
        scored.append((_parse_yyyymm_from_filename(p), mt, p))

    if not scored:
        raise FileNotFoundError(f"No usable .xlsb files found in: {data_dir}")

    def _key(t):
        yymm, mt, _p = t
        y = yymm[0] if yymm else -1
        m = yymm[1] if yymm else -1
        return (y, m, mt)

    scored.sort(key=_key, reverse=True)

    for _, _, p in scored[:10]:
        if _is_valid_xlsb_zip(p):
            return p

    for _, _, p in scored[10:]:
        if _is_valid_xlsb_zip(p):
            return p

    raise FileNotFoundError(
        f"No valid .xlsb (zip) file found in: {data_dir}. "
        "Possible causes: temp files (~$), corrupted files, or incomplete network copies."
    )


# =============================================================================
# DATA LOADING
# =============================================================================
@st.cache_data(show_spinner=False)
def load_bi_xlsb(path: str) -> pd.DataFrame:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(str(p))

    try:
        raw = pd.read_excel(p, sheet_name=SHEET_NAME, engine="pyxlsb")
    except ImportError as e:
        raise ImportError("Missing dependency: pip install pyxlsb") from e
    except zipfile.BadZipFile as e:
        raise zipfile.BadZipFile(
            f"BadZipFile: file is not a valid .xlsb (zip): {p}\n"
            "Common causes: Excel temp file (~$...), corrupted file, or incomplete copy."
        ) from e

    raw = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
    raw.columns = [str(c).strip() for c in raw.columns]

    required = [
        COL_MG_NAME,
        COL_MGMT_TYPE,
        COL_ASSET_TYPE,
        COL_DETAILED_ASSET_TYPE,
        COL_DISTRIBUTION,
        COL_MARKET,
        COL_RI_FLAG,
        COL_RI_APPROACH,
        COL_DOMICILE,
        COL_TNA_LATEST,
        COL_FUND_NAME,
        COL_ISIN,
    ] + ENS_MONTH_COLS + ENS_PERIOD_COLS

    missing = [c for c in required if c not in raw.columns]
    if missing:
        raise ValueError(
            f"Missing columns in '{SHEET_NAME}': {', '.join(missing[:12])}"
            f"{'...' if len(missing) > 12 else ''}"
        )

    df = raw.copy()

    text_cols = [
        COL_MG_NAME,
        COL_MGMT_TYPE,
        COL_ASSET_TYPE,
        COL_DETAILED_ASSET_TYPE,
        COL_DISTRIBUTION,
        COL_MARKET,
        COL_RI_FLAG,
        COL_RI_APPROACH,
        COL_DOMICILE,
        COL_FUND_NAME,
        COL_ISIN,
    ]
    for c in text_cols:
        df[c] = df[c].astype(str).str.replace("\xa0", " ").str.strip().replace({"nan": "", "None": ""})

    for c in [COL_TNA_LATEST] + ENS_MONTH_COLS + ENS_PERIOD_COLS:
        df[c] = df[c].map(_to_num)

    df = df[~_empty_mask(df[COL_FUND_NAME])].copy()
    df.reset_index(drop=True, inplace=True)
    return df


def _sum_by(df: pd.DataFrame, group_col: str, value_col: str) -> pd.DataFrame:
    out = (
        df.groupby(group_col, dropna=False, as_index=False)[value_col]
        .sum(numeric_only=True)
        .rename(columns={value_col: "Value"})
    )
    out[group_col] = out[group_col].replace({"": "(Blank)"}).fillna("(Blank)")
    out["Value"] = pd.to_numeric(out["Value"], errors="coerce")
    out = out.sort_values("Value", ascending=False, na_position="last")
    return out


def _pie_with_right_legend(df: pd.DataFrame, names_col: str, values_col: str = "Value", height: int = 320) -> go.Figure:
    fig = px.pie(
        df,
        names=names_col,
        values=values_col,
        hole=0.68,
        template="plotly_dark",
        color_discrete_sequence=PLOTLY_COLORWAY,
    )
    fig.update_traces(
        textposition="inside",
        texttemplate="%{percent:.1%}",
        hovertemplate="%{label}<br>AuM: %{value:,.1f}<br>Share: %{percent:.1%}<extra></extra>",
        marker=dict(line=dict(color="rgba(255,255,255,0.18)", width=1)),
        textfont=dict(color="#FFFFFF"),
    )
    fig.update_layout(
        height=height,
        margin=dict(l=10, r=180, t=10, b=10),
        showlegend=True,
        legend=dict(
            orientation="v",
            x=1.02,
            y=0.5,
            yanchor="middle",
            font=dict(color="#FFFFFF"),
        ),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#FFFFFF"),
    )
    return fig


def _is_amundi_mask(df: pd.DataFrame) -> pd.Series:
    s = df[COL_MG_NAME].fillna("").astype(str)
    return s.str.contains(r"\bamundi\b", case=False, regex=True)


def _kpi_card(title: str, value: str, sub: str) -> None:
    st.markdown(
        f"""
<div class="bi-kpi-card">
  <div class="bi-kpi-label">{title}</div>
  <div class="bi-kpi-value">{value}</div>
  <div class="bi-kpi-sub">{sub}</div>
</div>
""",
        unsafe_allow_html=True,
    )


def _monthly_total_bn(df: pd.DataFrame, month_labels: list[str], group: str) -> pd.DataFrame:
    s = df[ENS_MONTH_COLS].sum(numeric_only=True)
    x = pd.DataFrame({"MonthCol": s.index, "Sales_MEUR": s.values})
    x["Month"] = x["MonthCol"].map({c: lab for c, lab in zip(ENS_MONTH_COLS, month_labels)})
    x["Month"] = pd.Categorical(x["Month"], categories=month_labels, ordered=True)
    x["Sales_BNEUR"] = pd.to_numeric(x["Sales_MEUR"], errors="coerce") / 1000.0
    x["Group"] = group
    return x[["Month", "Sales_BNEUR", "Group"]].copy()


# =============================================================================
# BRAND COLORS
# =============================================================================
def _normalize_am_name(name: str) -> str:
    return re.sub(r"\s+", " ", str(name or "").strip()).lower()


def _am_brand_color(name: str) -> str | None:
    n = _normalize_am_name(name)
    mapping = [
        (r"\bblackrock\b|\bi ?shares\b", "#000000"),
        (r"\bnatixis\b", AMUNDI_COLORS["AmundiPurple"]),
        (r"\bamundi\b", AMUNDI_COLORS["AmundiCyan100"]),
        (r"\bpimco\b", "#003A5D"),
        (r"\bvanguard\b", "#C41230"),
        (r"\bfidelity\b", "#006643"),
        (r"\bstate street\b|\bssga\b", "#0077C8"),
        (r"\bubs\b", "#E60000"),
        (r"\ballianz\b", "#003781"),
        (r"\baxa\b", "#00008F"),
        (r"\bbnp paribas\b|\bbnp\b", "#00915A"),
        (r"\bj\.?p\.? ?morgan\b|\bjpmorgan\b", "#6D6E71"),
        (r"\bgoldman sachs\b", "#7399C6"),
        (r"\bhsbc\b", "#DB0011"),
        (r"\bdeutsche\b", "#0018A8"),
        (r"\binvesco\b", "#1A1A1A"),
        (r"\blegal & general\b|\bl&g\b", "#00A88E"),
        (r"\bcredit suisse\b", "#005EB8"),
        (r"\bfranklin\b|\bfranklin templeton\b", "#1B4F8B"),
        (r"\bjanus henderson\b", "#000000"),
        (r"\bschroders\b", "#00613C"),
        (r"\bnomura\b", "#D4001A"),
        (r"\bpgim\b", "#0B1F5B"),
    ]
    for pat, col in mapping:
        if re.search(pat, n):
            return col
    return None


def _fallback_color_cycle(keys: Iterable[str]) -> dict[str, str]:
    out: dict[str, str] = {}
    cyc = PLOTLY_COLORWAY
    for i, k in enumerate(keys):
        out[str(k)] = cyc[i % len(cyc)]
    return out


def _am_color_map_for_categories(categories: list[str]) -> dict[str, str]:
    m: dict[str, str] = {}
    missing: list[str] = []
    for c in categories:
        col = _am_brand_color(c)
        if col:
            m[c] = col
        else:
            missing.append(c)
    if missing:
        m.update(_fallback_color_cycle(missing))
    return m


# =============================================================================
# PLOT LAYOUT HELPERS
# =============================================================================
def _apply_plot_layout(
    fig: go.Figure,
    *,
    title: str | None = None,
    y_title: str | None = None,
    x_title: str | None = None,
    height: int = 380,
    legend: bool = True,
    right_margin: int = 70,
    theme: dict[str, str] | None = None,
) -> go.Figure:
    t = theme or THEME
    fig.update_layout(
        template="plotly_dark",
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=t["text"]),
        margin=dict(l=40, r=right_margin, t=70 if title else 20, b=55),
        title=dict(
            text=title or "",
            x=0,
            xanchor="left",
            font=dict(color="#FFFFFF", size=16),
        ),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            font=dict(color="#FFFFFF", size=11),
            groupclick="togglegroup",
        ) if legend else dict(orientation="h", yanchor="top", y=-0.18, xanchor="center", x=0.5),
        hoverlabel=dict(bgcolor="#0B1120", font_size=12, font_family="Segoe UI, Inter, Arial, sans-serif"),
    )
    fig.update_xaxes(
        showgrid=True,
        gridcolor=t["grid"],
        zeroline=False,
        ticks="outside",
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        linecolor="rgba(255,255,255,0.20)",
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor=t["grid"],
        zeroline=False,
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        linecolor="rgba(255,255,255,0.20)",
    )
    if y_title is not None:
        fig.update_yaxes(title_text=y_title)
    if x_title is not None:
        fig.update_xaxes(title_text=x_title)
    return fig


def _plot_line(
    df: pd.DataFrame,
    y_cols: list[str],
    names: dict[str, str],
    y_title: str,
    theme: dict[str, str],
    height: int = 320,
    pct: bool = False,
    dashed: set[str] | None = None,
) -> None:
    if df is None or df.empty or "Date" not in df.columns:
        st.info("No data available.")
        return

    dashed = dashed or set()
    y_cols = [c for c in y_cols if c in df.columns and pd.Series(df[c]).notna().any()]
    if not y_cols:
        st.info("No data available.")
        return

    fig = go.Figure()
    color_map = {
        "PTF": theme["primary"],
        "REF": theme.get("chart_secondary", "#9BC4E8"),
        "ALT": theme.get("chart_accent", "#39B2B6"),
    }

    for c in y_cols:
        label = names.get(c, c)
        key = "REF" if "REF" in c else ("PTF" if "PTF" in c else "ALT")
        fig.add_trace(
            go.Scatter(
                x=df["Date"],
                y=df[c],
                name=label,
                mode="lines",
                line=dict(width=2.8 if key == "PTF" else 2.0, color=color_map.get(key), dash="dot" if c in dashed else "solid"),
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>" + label + ": %{y:.2%}<extra></extra>"
                    if pct
                    else "%{x|%d/%m/%Y}<br>" + label + ": %{y}<extra></extra>"
                ),
            )
        )

    _apply_plot_layout(fig, height=height, y_title=y_title, title=None, legend=True)
    if pct:
        fig.update_yaxes(tickformat=".0%")
    st.plotly_chart(fig, use_container_width=True)


def _plot_ptf_ref_with_optional_diff(
    df: pd.DataFrame,
    col_ptf: str,
    col_ref: str,
    label_ptf: str,
    label_ref: str,
    y_title: str,
    theme: dict[str, str],
    show_ref: bool,
    show_diff_y2: bool,
    pct: bool,
    height: int = 360,
) -> None:
    if df is None or df.empty or "Date" not in df.columns or col_ptf not in df.columns:
        st.info("No data available.")
        return

    x = df["Date"]
    y_ptf = pd.to_numeric(df[col_ptf], errors="coerce")
    y_ref = (
        pd.to_numeric(df[col_ref], errors="coerce")
        if (col_ref in df.columns and show_ref)
        else pd.Series(np.nan, index=df.index)
    )

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=x,
            y=y_ptf,
            name=label_ptf,
            mode="lines",
            line=dict(width=2.8, color=theme["primary"]),
            hovertemplate=(
                ("%{x|%d/%m/%Y}<br>" + label_ptf + ": %{y:.2%}<extra></extra>")
                if pct
                else ("%{x|%d/%m/%Y}<br>" + label_ptf + ": %{y}<extra></extra>")
            ),
        )
    )

    if show_ref and col_ref in df.columns and pd.Series(y_ref).notna().any():
        fig.add_trace(
            go.Scatter(
                x=x,
                y=y_ref,
                name=label_ref,
                mode="lines",
                line=dict(width=2.2, color=theme.get("chart_secondary", "#9BC4E8"), dash="dot"),
                hovertemplate=(
                    ("%{x|%d/%m/%Y}<br>" + label_ref + ": %{y:.2%}<extra></extra>")
                    if pct
                    else ("%{x|%d/%m/%Y}<br>" + label_ref + ": %{y}<extra></extra>")
                ),
            )
        )

    if show_diff_y2 and show_ref and col_ref in df.columns and pd.Series(y_ref).notna().any():
        diff = (y_ptf - y_ref).astype(float)
        fig.add_trace(
            go.Bar(
                x=x,
                y=diff,
                name="PTF - REF (rhs)",
                marker=dict(color="rgba(153, 230, 153, 0.38)"),
                yaxis="y2",
                hovertemplate=(
                    ("%{x|%d/%m/%Y}<br>Diff (PTF-REF): %{y:.2%}<extra></extra>")
                    if pct
                    else ("%{x|%d/%m/%Y}<br>Diff (PTF-REF): %{y}<extra></extra>")
                ),
            )
        )
        fig.update_layout(
            barmode="overlay",
            yaxis2=dict(
                title=dict(text="PTF - REF", font=dict(color="#FFFFFF")),
                overlaying="y",
                side="right",
                showgrid=False,
                zeroline=True,
                zerolinecolor="rgba(255,255,255,0.16)",
                tickfont=dict(color="#FFFFFF"),
            ),
        )

    _apply_plot_layout(fig, height=height, y_title=y_title, title=None, legend=True, right_margin=95, theme=theme)
    if pct:
        fig.update_yaxes(tickformat=".0%")
    st.plotly_chart(fig, use_container_width=True)


def _plot_stacked_area(
    df: pd.DataFrame,
    value_cols: list[str],
    theme: dict[str, str],
    pct: bool = True,
    height: int = 520,
    title_text: str | None = None,
    color_map: dict[str, str] | None = None,
) -> None:
    if df is None or df.empty or "Date" not in df.columns:
        st.info("No data available.")
        return

    value_cols = [c for c in value_cols if c in df.columns and pd.Series(df[c]).notna().any()]
    if not value_cols:
        st.info("No data available.")
        return

    plot_df = df[["Date"] + value_cols].copy()
    if pct:
        plot_df = _scale_pct_df_if_needed(plot_df, value_cols)

    fig = go.Figure()
    palette = [
        theme.get("primary", THEME["primary"]),
        theme.get("chart_secondary", THEME["chart_secondary"]),
        theme.get("chart_accent", THEME["chart_accent"]),
        "#8B5CF6",
        "#F59E0B",
        "#F97316",
        "#22C55E",
        "#E6325E",
    ]
    for i, c in enumerate(value_cols):
        color = (color_map or {}).get(_display_plot_label(c), palette[i % len(palette)])
        fig.add_trace(
            go.Scatter(
                x=plot_df["Date"],
                y=plot_df[c],
                name=_display_plot_label(c),
                mode="lines",
                line=dict(width=0.8, color=color),
                stackgroup="one",
                groupnorm="fraction" if pct else None,
                hovertemplate=(
                    "<b>%{fullData.name}</b>: %{y:.2%}<extra></extra>"
                    if pct
                    else "<b>%{fullData.name}</b>: %{y}<extra></extra>"
                ),
            )
        )

    _apply_plot_layout(fig, title=title_text, height=height, legend=True, right_margin=40, theme=theme)
    fig.update_layout(hovermode="x unified")
    fig.update_xaxes(showspikes=True, spikemode="across", spikesnap="cursor", spikethickness=1)
    if pct:
        fig.update_yaxes(range=[0, 1], tickformat=".0%")
    st.plotly_chart(fig, use_container_width=True)


def _display_plot_label(label: Any) -> str:
    s = "" if label is None else str(label).strip()
    if not s or s.lower() in {"unknown", "nan", "none", "(blank)"}:
        return "Others"
    return s


def _add_bar_annotations(
    fig: go.Figure,
    *,
    y_values: Sequence[Any],
    x_values: Sequence[float],
    decimals: int = 2,
    font_size: int = 12,
    color: str = "#FFFFFF",
    pad_ratio: float = 0.10,
) -> None:
    if not x_values:
        return

    vals = [float(v) for v in x_values if pd.notna(v)]
    if not vals:
        return

    max_abs = max(abs(min(vals)), abs(max(vals)))
    pad = max_abs * pad_ratio if max_abs > 0 else 0.15

    for y, x in zip(y_values, x_values):
        if pd.isna(x):
            continue
        x = float(x)
        if x >= 0:
            xpos = x + pad
            anchor = "left"
        else:
            xpos = x - pad
            anchor = "right"

        fig.add_annotation(
            x=xpos,
            y=y,
            text=f"{x:.{decimals}f}",
            showarrow=False,
            xanchor=anchor,
            yanchor="middle",
            font=dict(color=color, size=font_size),
        )


# =============================================================================
# MARKET SHARE TABLE HELPERS
# =============================================================================
def _market_share_block(
    dff: pd.DataFrame,
    category_value: str,
    category_col: str,
    top_n_groups: int = 15,
) -> tuple[str, pd.DataFrame, str]:
    sub = dff[dff[category_col].astype(str).eq(str(category_value))].copy()
    if sub.empty:
        return str(category_value), pd.DataFrame(), ""

    g = (
        sub.groupby(COL_MG_NAME, dropna=False, as_index=False)
        .agg(
            aum=(COL_TNA_LATEST, "sum"),
            s3m=("ENS 3M", "sum"),
            sytd=("ENS YTD", "sum"),
            s1y=("ENS 1Y", "sum"),
        )
        .rename(columns={COL_MG_NAME: "Group"})
    )
    for c in ["aum", "s3m", "sytd", "s1y"]:
        g[c] = pd.to_numeric(g[c], errors="coerce")

    total_aum = float(g["aum"].sum())
    g["AuM (Bn€)"] = g["aum"] / 1000.0
    g["Mkt Share"] = np.where(total_aum > 0, g["aum"] / total_aum, np.nan)
    g["Sales 3M (Bn€)"] = g["s3m"] / 1000.0
    g["Sales YTD (Bn€)"] = g["sytd"] / 1000.0
    g["Sales 1Y (Bn€)"] = g["s1y"] / 1000.0

    g = g.sort_values("aum", ascending=False, na_position="last").reset_index(drop=True)
    am_row = g[g["Group"].astype(str).str.strip().str.lower().eq("amundi")]
    caption = ""
    if not am_row.empty:
        rank = int(am_row.index[0]) + 1
        aum_bn = float(am_row["aum"].iloc[0]) / 1000.0
        caption = f"N° {rank} — Amundi: {aum_bn:,.2f} bn"

    top = g.head(top_n_groups).copy()
    top.insert(0, "#", range(1, len(top) + 1))
    out = top[["#", "Group", "AuM (Bn€)", "Mkt Share", "Sales 3M (Bn€)", "Sales YTD (Bn€)", "Sales 1Y (Bn€)"]].copy()

    total_row = pd.DataFrame(
        [
            {
                "#": "",
                "Group": "Total Market",
                "AuM (Bn€)": total_aum / 1000.0,
                "Mkt Share": 1.0,
                "Sales 3M (Bn€)": float(sub["ENS 3M"].sum(numeric_only=True)) / 1000.0,
                "Sales YTD (Bn€)": float(sub["ENS YTD"].sum(numeric_only=True)) / 1000.0,
                "Sales 1Y (Bn€)": float(sub["ENS 1Y"].sum(numeric_only=True)) / 1000.0,
            }
        ]
    )
    out = pd.concat([out, total_row], ignore_index=True)
    return str(category_value), out, caption


def _render_market_share(dff: pd.DataFrame, category_col: str = COL_DETAILED_ASSET_TYPE) -> None:
    st.markdown("<div class='section-title'>Market Share</div>", unsafe_allow_html=True)
    st.caption(f"Category: **{category_col}** • Ranking by **AuM** • Net sales in **Bn€**")

    cat_tot = (
        dff.groupby(category_col, dropna=False, as_index=False)[COL_TNA_LATEST]
        .sum(numeric_only=True)
        .rename(columns={COL_TNA_LATEST: "AUM"})
    )
    cat_tot[category_col] = cat_tot[category_col].replace({"": "(Blank)"}).fillna("(Blank)").astype(str)
    cat_tot = cat_tot.sort_values("AUM", ascending=False, na_position="last")
    categories = cat_tot[category_col].tolist()

    if not categories:
        st.info("No categories found.")
        return

    for i in range(0, len(categories), 2):
        c_left, c_right = st.columns(2)

        cat1 = categories[i]
        with c_left:
            title, tbl, cap = _market_share_block(dff, cat1, category_col=category_col, top_n_groups=15)
            st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)
            if cap:
                st.caption(cap)
            if tbl.empty:
                st.info("No data.")
            else:
                _render_html_table(
                    tbl,
                    title=title,
                    subtitle="Top groups by AuM + total market line",
                    num_cols={"AuM (Bn€)", "Sales 3M (Bn€)", "Sales YTD (Bn€)", "Sales 1Y (Bn€)"},
                    pct_cols={"Mkt Share"},
                    highlight_col="Group",
                    highlight_values={"amundi"},
                    highlight_total_rows=True,
                )

        if i + 1 < len(categories):
            cat2 = categories[i + 1]
            with c_right:
                title, tbl, cap = _market_share_block(dff, cat2, category_col=category_col, top_n_groups=15)
                st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)
                if cap:
                    st.caption(cap)
                if tbl.empty:
                    st.info("No data.")
                else:
                    _render_html_table(
                        tbl,
                        title=title,
                        subtitle="Top groups by AuM + total market line",
                        num_cols={"AuM (Bn€)", "Sales 3M (Bn€)", "Sales YTD (Bn€)", "Sales 1Y (Bn€)"},
                        pct_cols={"Mkt Share"},
                        highlight_col="Group",
                        highlight_values={"amundi"},
                        highlight_total_rows=True,
                    )
        else:
            with c_right:
                st.empty()


# =============================================================================
# CHARTS / SECTIONS
# =============================================================================
def _top_worst_bar(
    df: pd.DataFrame,
    group_col: str,
    value_col: str,
    title: str,
    n: int = 10,
    height: int = 520,
) -> None:
    st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)

    agg = _sum_by(df, group_col, value_col)
    top = agg.head(n).copy().sort_values("Value", ascending=False, na_position="last")
    worst = agg.tail(n).copy().sort_values("Value", ascending=True, na_position="last")

    top["Value_BN"] = pd.to_numeric(top["Value"], errors="coerce") / 1000.0
    worst["Value_BN"] = pd.to_numeric(worst["Value"], errors="coerce") / 1000.0

    top_cols = _gradient("#DCEEFF", THEME["primary_dark"], len(top))
    worst_cols = _gradient("#FDECEC", AMUNDI_COLORS["AmundiMagenta"], len(worst))

    c1, c2 = st.columns(2)

    with c1:
        st.markdown("<div class='section-title'>Top 10</div>", unsafe_allow_html=True)
        order = top[group_col].tolist()
        fig = go.Figure(
            go.Bar(
                x=top["Value_BN"],
                y=top[group_col],
                orientation="h",
                marker=dict(color=top_cols, line=dict(width=0)),
                hovertemplate="%{y}<br>Value: %{x:,.2f} Bn€<extra></extra>",
            )
        )
        _add_bar_annotations(
            fig,
            y_values=top[group_col].tolist(),
            x_values=top["Value_BN"].tolist(),
            decimals=2,
            font_size=12,
            color="#F4FAFF",
            pad_ratio=0.10,
        )
        max_abs = float(pd.concat([top["Value_BN"], pd.Series([0.0])]).abs().max())
        fig.update_xaxes(
            zeroline=True,
            zerolinecolor="rgba(255,255,255,0.15)",
            range=[0, max_abs * 1.20 if max_abs > 0 else 1],
        )
        fig.update_yaxes(categoryorder="array", categoryarray=order, autorange="reversed", automargin=True)
        _apply_plot_layout(fig, height=height, legend=False, right_margin=120)
        st.plotly_chart(fig, use_container_width=True)

    with c2:
        st.markdown("<div class='section-title'>Worst 10</div>", unsafe_allow_html=True)
        order = worst[group_col].tolist()
        fig = go.Figure(
            go.Bar(
                x=worst["Value_BN"],
                y=worst[group_col],
                orientation="h",
                marker=dict(color=worst_cols, line=dict(width=0)),
                hovertemplate="%{y}<br>Value: %{x:,.2f} Bn€<extra></extra>",
            )
        )
        _add_bar_annotations(
            fig,
            y_values=worst[group_col].tolist(),
            x_values=worst["Value_BN"].tolist(),
            decimals=2,
            font_size=12,
            color="#F4FAFF",
            pad_ratio=0.10,
        )
        xvals = pd.to_numeric(worst["Value_BN"], errors="coerce")
        min_x = float(xvals.min()) if xvals.notna().any() else 0.0
        max_x = float(xvals.max()) if xvals.notna().any() else 0.0
        pad = max(abs(min_x), abs(max_x)) * 0.18 if max(abs(min_x), abs(max_x)) > 0 else 1.0
        fig.update_xaxes(
            zeroline=True,
            zerolinecolor="rgba(255,255,255,0.15)",
            range=[min_x - pad, max_x + pad],
        )
        fig.update_yaxes(categoryorder="array", categoryarray=order, autorange="reversed", automargin=True)
        _apply_plot_layout(fig, height=height, legend=False, right_margin=120)
        st.plotly_chart(fig, use_container_width=True)


def _top_flop_bar(
    df: pd.DataFrame,
    group_col: str,
    value_col: str,
    title: str,
    n: int = 10,
    height: int = 420,
    unit: str = "Bn€",
    decimals: int = 0,
    top_color: str | None = None,
    flop_color: str | None = None,
) -> None:
    st.markdown(f"<div class='section-title'>{title}</div>", unsafe_allow_html=True)

    x = _sum_by(df, group_col, value_col).rename(columns={"Value": "Sales_MEUR"})
    x["Sales_MEUR"] = pd.to_numeric(x["Sales_MEUR"], errors="coerce")

    if unit == "M€":
        x["Sales_X"] = x["Sales_MEUR"]
        xaxis_title = "(M€)"
        hover_suffix = " M€"
    else:
        x["Sales_X"] = x["Sales_MEUR"] / 1000.0
        xaxis_title = "(Bn€)"
        hover_suffix = " Bn€"

    top = x.head(n).copy()
    flop = x.tail(n).copy().sort_values("Sales_X", ascending=False, na_position="last")
    top["Bucket"] = "Top"
    flop["Bucket"] = "Flop"

    out = pd.concat([top, flop], ignore_index=True)
    out["Bucket"] = pd.Categorical(out["Bucket"], categories=["Top", "Flop"], ordered=True)
    y_order = top[group_col].tolist() + flop[group_col].tolist()

    tc = top_color or THEME["primary_dark"]
    fc = flop_color or AMUNDI_COLORS["AmundiMagenta"]

    fig = px.bar(
        out,
        x="Sales_X",
        y=group_col,
        orientation="h",
        color="Bucket",
        template="plotly_dark",
        color_discrete_map={"Top": tc, "Flop": fc},
    )
    fig.update_layout(
        height=height,
        margin=dict(l=10, r=40, t=10, b=10),
        xaxis_title=xaxis_title,
        yaxis_title="",
        legend_title_text="",
        bargap=0.25,
    )
    fig.update_xaxes(zeroline=True, zerolinecolor="rgba(255,255,255,0.15)")
    fig.update_yaxes(categoryorder="array", categoryarray=y_order, autorange="reversed", automargin=True)

    # Add readable bar-end labels with offsets, instead of text on top of bars
    # (prevents overlap with the bar body and the category labels)
    _add_bar_annotations(
        fig,
        y_values=out[group_col].tolist(),
        x_values=pd.to_numeric(out["Sales_X"], errors="coerce").tolist(),
        decimals=decimals,
        font_size=12,
        color="#F4FAFF",
        pad_ratio=0.10,
    )

    # Expand x-range to keep labels visible
    vals = pd.to_numeric(out["Sales_X"], errors="coerce")
    if vals.notna().any():
        min_x = float(vals.min())
        max_x = float(vals.max())
        span = max(abs(min_x), abs(max_x))
        pad = span * 0.22 if span > 0 else 1.0
        fig.update_xaxes(range=[min_x - pad if min_x < 0 else -pad * 0.2, max_x + pad])

    _apply_plot_layout(fig, height=height, legend=True, right_margin=120)
    st.plotly_chart(fig, use_container_width=True)


def _render_market_overview(dff: pd.DataFrame, ens_col: str, month_labels: list[str]) -> None:
    st.markdown("<div class='section-title'>Market Overview</div>", unsafe_allow_html=True)

    st.markdown("<div class='section-title'>Monthly Net Sales — by Detailed Asset Type</div>", unsafe_allow_html=True)
    tmp = dff[[COL_DETAILED_ASSET_TYPE] + ENS_MONTH_COLS].copy()
    tmp[COL_DETAILED_ASSET_TYPE] = tmp[COL_DETAILED_ASSET_TYPE].replace({"": "(Blank)"}).fillna("(Blank)")
    tmp = tmp.melt(
        id_vars=[COL_DETAILED_ASSET_TYPE],
        value_vars=ENS_MONTH_COLS,
        var_name="MonthCol",
        value_name="Sales_MEUR",
    )

    month_map = {c: lab for c, lab in zip(ENS_MONTH_COLS, month_labels)}
    tmp["Month"] = tmp["MonthCol"].map(month_map)
    tmp["Month"] = pd.Categorical(tmp["Month"], categories=month_labels, ordered=True)

    tmp["Sales_BNEUR"] = pd.to_numeric(tmp["Sales_MEUR"], errors="coerce") / 1000.0
    area = tmp.groupby(["Month", COL_DETAILED_ASSET_TYPE], as_index=False)["Sales_BNEUR"].sum(numeric_only=True)

    fig_area = px.area(
        area,
        x="Month",
        y="Sales_BNEUR",
        color=COL_DETAILED_ASSET_TYPE,
        template="plotly_dark",
        color_discrete_sequence=PLOTLY_COLORWAY,
    )
    fig_area.update_layout(
        height=660,
        margin=dict(l=10, r=18, t=10, b=90),
        legend_title_text="",
        legend=dict(
            orientation="h",
            x=0,
            y=-0.20,
            xanchor="left",
            yanchor="top",
            font=dict(color="#FFFFFF"),
        ),
        hovermode="x unified",
        hoverlabel=dict(namelength=-1),
    )
    fig_area.update_xaxes(title="", type="category", showspikes=True, spikemode="across", spikesnap="cursor", spikethickness=1)
    fig_area.update_yaxes(title="Sales (Bn€)", tickformat=",.1f", zeroline=True, zerolinecolor="rgba(255,255,255,0.15)")
    fig_area.update_traces(hovertemplate="%{x}<br>%{fullData.name}: %{y:,.1f} Bn€<extra></extra>")
    _apply_plot_layout(fig_area, height=660, legend=True, right_margin=10)
    st.plotly_chart(fig_area, use_container_width=True)

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("<div class='section-title'>AuM by Distribution</div>", unsafe_allow_html=True)
        aum_by_dist = _sum_by(dff, COL_DISTRIBUTION, COL_TNA_LATEST).head(12)
        st.plotly_chart(_pie_with_right_legend(aum_by_dist, names_col=COL_DISTRIBUTION, height=340), use_container_width=True)
    with c2:
        st.markdown("<div class='section-title'>AuM by Market</div>", unsafe_allow_html=True)
        aum_by_mkt = _sum_by(dff, COL_MARKET, COL_TNA_LATEST).head(12)
        fig = _pie_with_right_legend(aum_by_mkt, names_col=COL_MARKET, height=340)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    _top_worst_bar(
        dff,
        group_col=COL_MG_NAME,
        value_col="ENS YTD",
        title="Top & Worst 10 Asset Managers — Collecte YTD",
        n=10,
        height=520,
    )


def _render_amundi_vs_market(dff_amundi: pd.DataFrame, dff_market: pd.DataFrame, ens_col: str, month_labels: list[str]) -> None:
    st.markdown("<div class='section-title'>Amundi Vs Market</div>", unsafe_allow_html=True)
    if dff_amundi.empty:
        st.warning("Aucun fond Amundi détecté (Master Group Name ne contient pas 'Amundi') avec ces filtres.")
        return

    st.markdown("<div class='section-title'>Monthly Net Sales — Total</div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)
    with c1:
        st.markdown("<div class='section-title'>Amundi</div>", unsafe_allow_html=True)
        ts_a = _monthly_total_bn(dff_amundi, month_labels, "Amundi")
        fig = px.line(ts_a, x="Month", y="Sales_BNEUR", template="plotly_dark", markers=True, color_discrete_sequence=[THEME["primary_dark"]])
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=10, b=10))
        fig.update_xaxes(title="")
        fig.update_yaxes(title="Sales (Bn€)", tickformat=",.1f")
        fig.update_traces(
            hovertemplate="%{x}<br>Sales: %{y:,.1f} Bn€<extra></extra>",
            line=dict(color=THEME["primary_dark"], width=3),
            marker=dict(color=THEME["primary_dark"]),
        )
        _apply_plot_layout(fig, height=320, legend=False)
        st.plotly_chart(fig, use_container_width=True)
    with c2:
        st.markdown("<div class='section-title'>Market (ex-Amundi)</div>", unsafe_allow_html=True)
        ts_m = _monthly_total_bn(dff_market, month_labels, "Market")
        fig = px.line(ts_m, x="Month", y="Sales_BNEUR", template="plotly_dark", markers=True, color_discrete_sequence=[AMUNDI_COLORS["AmundiGrey"]])
        fig.update_layout(height=320, margin=dict(l=10, r=10, t=10, b=10))
        fig.update_xaxes(title="")
        fig.update_yaxes(title="Sales (Bn€)", tickformat=",.1f")
        fig.update_traces(
            hovertemplate="%{x}<br>Sales: %{y:,.1f} Bn€<extra></extra>",
            line=dict(color=AMUNDI_COLORS["AmundiGrey"], width=3),
            marker=dict(color=AMUNDI_COLORS["AmundiGrey"]),
        )
        _apply_plot_layout(fig, height=320, legend=False)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("<div class='section-title'>Sales — by Detailed Asset Type</div>", unsafe_allow_html=True)
    c3, c4 = st.columns(2)

    a = _sum_by(dff_amundi, COL_DETAILED_ASSET_TYPE, ens_col).rename(columns={"Value": "Sales_MEUR"})
    m = _sum_by(dff_market, COL_DETAILED_ASSET_TYPE, ens_col).rename(columns={"Value": "Sales_MEUR"})
    comb = pd.concat([a.assign(Group="Amundi"), m.assign(Group="Market")], ignore_index=True)
    comb["Sales_BNEUR"] = pd.to_numeric(comb["Sales_MEUR"], errors="coerce") / 1000.0
    top_cats = (
        comb.groupby(COL_DETAILED_ASSET_TYPE, as_index=False)["Sales_BNEUR"]
        .sum(numeric_only=True)
        .sort_values("Sales_BNEUR", ascending=False)
        .head(12)[COL_DETAILED_ASSET_TYPE]
        .tolist()
    )

    with c3:
        st.markdown("<div class='section-title'>Amundi</div>", unsafe_allow_html=True)
        aa = a.copy()
        aa["Sales_BNEUR"] = pd.to_numeric(aa["Sales_MEUR"], errors="coerce") / 1000.0
        aa = aa[aa[COL_DETAILED_ASSET_TYPE].isin(top_cats)].sort_values("Sales_BNEUR", ascending=False)
        fig = px.bar(
            aa,
            x=COL_DETAILED_ASSET_TYPE,
            y="Sales_BNEUR",
            template="plotly_dark",
            color_discrete_sequence=[THEME["primary_dark"]],
        )
        fig.update_layout(height=380, margin=dict(l=10, r=20, t=10, b=10))
        fig.update_xaxes(title="", tickangle=-25, automargin=True)
        fig.update_yaxes(title="Sales (Bn€)", tickformat=",.0f")
        fig.update_traces(
            marker_color=THEME["primary_dark"],
            hovertemplate="%{x}<br>Sales: %{y:,.1f} Bn€<extra></extra>",
        )
        _apply_plot_layout(fig, height=380, legend=False, right_margin=20)
        st.plotly_chart(fig, use_container_width=True)

    with c4:
        st.markdown("<div class='section-title'>Market (ex-Amundi)</div>", unsafe_allow_html=True)
        mm = m.copy()
        mm["Sales_BNEUR"] = pd.to_numeric(mm["Sales_MEUR"], errors="coerce") / 1000.0
        mm = mm[mm[COL_DETAILED_ASSET_TYPE].isin(top_cats)].sort_values("Sales_BNEUR", ascending=False)
        fig = px.bar(
            mm,
            x=COL_DETAILED_ASSET_TYPE,
            y="Sales_BNEUR",
            template="plotly_dark",
            color_discrete_sequence=[AMUNDI_COLORS["AmundiGrey"]],
        )
        fig.update_layout(height=380, margin=dict(l=10, r=20, t=10, b=10))
        fig.update_xaxes(title="", tickangle=-25, automargin=True)
        fig.update_yaxes(title="Sales (Bn€)", tickformat=",.0f")
        fig.update_traces(
            marker_color=AMUNDI_COLORS["AmundiGrey"],
            hovertemplate="%{x}<br>Sales: %{y:,.1f} Bn€<extra></extra>",
        )
        _apply_plot_layout(fig, height=380, legend=False, right_margin=20)
        st.plotly_chart(fig, use_container_width=True)

    st.markdown("<div class='section-title'>AuM split</div>", unsafe_allow_html=True)
    cA, cB, cC, cD = st.columns(4)
    with cA:
        st.caption("Amundi — AuM by Distribution")
        am_dist = _sum_by(dff_amundi, COL_DISTRIBUTION, COL_TNA_LATEST).head(10)
        st.plotly_chart(_pie_with_right_legend(am_dist, names_col=COL_DISTRIBUTION, height=320), use_container_width=True)
    with cB:
        st.caption("Market — AuM by Distribution")
        mk_dist = _sum_by(dff_market, COL_DISTRIBUTION, COL_TNA_LATEST).head(10)
        st.plotly_chart(_pie_with_right_legend(mk_dist, names_col=COL_DISTRIBUTION, height=320), use_container_width=True)
    with cC:
        st.caption("Amundi — AuM by Market")
        am_mkt = _sum_by(dff_amundi, COL_MARKET, COL_TNA_LATEST).head(10)
        st.plotly_chart(_pie_with_right_legend(am_mkt, names_col=COL_MARKET, height=320), use_container_width=True)
    with cD:
        st.caption("Market — AuM by Market")
        mk_mkt = _sum_by(dff_market, COL_MARKET, COL_TNA_LATEST).head(10)
        st.plotly_chart(_pie_with_right_legend(mk_mkt, names_col=COL_MARKET, height=320), use_container_width=True)


def _render_best_worst_sellers(dff: pd.DataFrame, dff_amundi: pd.DataFrame, ens_col: str) -> None:
    st.markdown("<div class='section-title'>Best & Worst Sellers</div>", unsafe_allow_html=True)

    st.markdown("<div class='section-title'>Top 10 AUM by Asset Manager</div>", unsafe_allow_html=True)
    aum_am = _sum_by(dff, COL_MG_NAME, COL_TNA_LATEST).rename(columns={"Value": "AUM"})
    aum_am["AUM_BN"] = pd.to_numeric(aum_am["AUM"], errors="coerce") / 1000.0
    aum_top10 = aum_am.head(10).copy()
    cats = aum_top10[COL_MG_NAME].astype(str).tolist()
    color_map = _am_color_map_for_categories(cats)

    fig = px.treemap(
        aum_top10,
        path=[COL_MG_NAME],
        values="AUM_BN",
        color=COL_MG_NAME,
        color_discrete_map=color_map,
        template="plotly_dark",
    )
    fig.update_traces(
        texttemplate="%{label}<br>%{value:,.2f} bn",
        hovertemplate="%{label}<br>AUM: %{value:,.2f} bn<extra></extra>",
        marker=dict(line=dict(color="rgba(255,255,255,0.18)", width=1)),
    )
    fig.update_layout(height=380, margin=dict(l=10, r=10, t=10, b=10))
    _apply_plot_layout(fig, height=380, legend=False, right_margin=10)
    st.plotly_chart(fig, use_container_width=True)

    st.markdown("<div class='section-title'>Top 10 Net Sales by Asset Manager</div>", unsafe_allow_html=True)
    ns_am = _sum_by(dff, COL_MG_NAME, ens_col).rename(columns={"Value": "Sales"})
    ns_am["Sales_BN"] = pd.to_numeric(ns_am["Sales"], errors="coerce") / 1000.0
    ns_top10 = ns_am.head(10).copy()
    cats = ns_top10[COL_MG_NAME].astype(str).tolist()
    color_map = _am_color_map_for_categories(cats)

    fig = px.treemap(
        ns_top10,
        path=[COL_MG_NAME],
        values="Sales_BN",
        color=COL_MG_NAME,
        color_discrete_map=color_map,
        template="plotly_dark",
    )
    fig.update_traces(
        texttemplate="%{label}<br>%{value:,.2f} bn",
        hovertemplate="%{label}<br>Sales: %{value:,.2f} bn<extra></extra>",
        marker=dict(line=dict(color="rgba(255,255,255,0.18)", width=1)),
    )
    fig.update_layout(height=380, margin=dict(l=10, r=10, t=10, b=10))
    _apply_plot_layout(fig, height=380, legend=False, right_margin=10)
    st.plotly_chart(fig, use_container_width=True)

    _top_worst_bar(
        dff,
        group_col=COL_MG_NAME,
        value_col="ENS YTD",
        title="Top & Worst 10 Asset Managers — Collecte YTD",
        n=10,
        height=520,
    )

    st.markdown("<div class='section-title'>Top & Flop Sales by Fund</div>", unsafe_allow_html=True)
    c1, c2 = st.columns(2)

    with c1:
        _top_flop_bar(
            dff,
            group_col=COL_FUND_NAME,
            value_col=ens_col,
            title="Market — Top & Flop Funds (Sales Period)",
            n=10,
            height=440,
            unit="Bn€",
            decimals=0,
            top_color=THEME["primary_dark"],
            flop_color=AMUNDI_COLORS["AmundiMagenta"],
        )

    with c2:
        if dff_amundi.empty:
            st.info("Amundi: aucun fond détecté avec les filtres.")
        else:
            _top_flop_bar(
                dff_amundi,
                group_col=COL_FUND_NAME,
                value_col=ens_col,
                title="Amundi — Top & Flop Funds (Sales Period)",
                n=10,
                height=440,
                unit="M€",
                decimals=0,
                top_color=THEME["primary_dark"],
                flop_color=AMUNDI_COLORS["AmundiMagenta"],
            )


# =============================================================================
# MAIN
# =============================================================================
def main() -> None:
    apply_bi_css()

    st.markdown("<div class='section-title'>Business Intelligence</div>", unsafe_allow_html=True)
    st.markdown(
        """
<div class="bi-hero">
  <div class="bi-hero-shell">
    <div class="bi-hero-title">Business Intelligence</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    with st.sidebar:
        st.divider()
        st.subheader("Business Intelligence")
        st.caption(f"Source: {SHEET_NAME} (.xlsb) • ENS in **M€**")

    try:
        latest = find_latest_xlsb(DATA_DIR)
    except Exception as e:
        st.error("Unable to find a valid .xlsb file.")
        st.exception(e)
        return

    st.caption(f"File used: **{latest.name}** • Folder: `{latest.parent}`")

    try:
        df = load_bi_xlsb(str(latest))
    except Exception as e:
        st.error("Unable to load BI sheet from competitors file (.xlsb).")
        st.exception(e)
        return

    month_labels = _month_labels_from_file(latest)

    view = ui_segmented(
        "View",
        options=["Market Overview", "Market Share", "Amundi Vs Market", "Best & Worst Sellers"],
        default="Market Overview",
        key="bi_view_mode",
    )

    st.sidebar.markdown("### Filters")

    sales_period_map = {
        "Sales 1Y": "ENS 1Y",
        "Sales YTD": "ENS YTD",
        "Sales 6M": "ENS 6M",
        "Sales 3M": "ENS 3M",
        "Monthly (ENS latest M)": "ENS latest M",
    }
    sp_label = st.sidebar.selectbox("Sales Period", list(sales_period_map.keys()), index=0, key="bi_sales_period")
    ens_col = sales_period_map[sp_label]

    def _opt(col: str) -> list[str]:
        vals = df[col].replace({"": "(Blank)"}).fillna("(Blank)").astype(str).unique().tolist()
        vals = sorted(vals)
        return ["All"] + vals

    def _apply_one(x: pd.DataFrame, col: str, sel: str) -> pd.DataFrame:
        if sel == "All":
            return x
        if sel == "(Blank)":
            return x[_empty_mask(x[col])].copy()
        return x[x[col].astype(str).eq(sel)].copy()

    sel_mg = st.sidebar.selectbox("Asset Manager", _opt(COL_MG_NAME), index=0, key="bi_am")
    sel_mgmt = st.sidebar.selectbox("Management Type", _opt(COL_MGMT_TYPE), index=0, key="bi_mgmt")
    sel_asset = st.sidebar.selectbox("Asset Class", _opt(COL_ASSET_TYPE), index=0, key="bi_asset")
    sel_dist = st.sidebar.selectbox("Distribution", _opt(COL_DISTRIBUTION), index=0, key="bi_dist")
    sel_market = st.sidebar.selectbox("Fund Market", _opt(COL_MARKET), index=0, key="bi_market")
    sel_ri = st.sidebar.selectbox("Responsible Investing", _opt(COL_RI_FLAG), index=0, key="bi_ri")
    sel_ri_app = st.sidebar.selectbox("RI approach", _opt(COL_RI_APPROACH), index=0, key="bi_ri_app")
    sel_dom = st.sidebar.selectbox("Fund Domicile", _opt(COL_DOMICILE), index=0, key="bi_dom")

    dff = df.copy()
    dff = _apply_one(dff, COL_MG_NAME, sel_mg)
    dff = _apply_one(dff, COL_MGMT_TYPE, sel_mgmt)
    dff = _apply_one(dff, COL_ASSET_TYPE, sel_asset)
    dff = _apply_one(dff, COL_DISTRIBUTION, sel_dist)
    dff = _apply_one(dff, COL_MARKET, sel_market)
    dff = _apply_one(dff, COL_RI_FLAG, sel_ri)
    dff = _apply_one(dff, COL_RI_APPROACH, sel_ri_app)
    dff = _apply_one(dff, COL_DOMICILE, sel_dom)

    am_mask = _is_amundi_mask(dff)
    dff_amundi = dff[am_mask].copy()
    dff_market = dff[~am_mask].copy()

    total_sales_bn = pd.to_numeric(dff[ens_col], errors="coerce").sum() / 1000.0
    total_aum = pd.to_numeric(dff[COL_TNA_LATEST], errors="coerce").sum()
    am_sales_bn = pd.to_numeric(dff_amundi[ens_col], errors="coerce").sum() / 1000.0 if not dff_amundi.empty else 0.0
    mk_sales_bn = pd.to_numeric(dff_market[ens_col], errors="coerce").sum() / 1000.0 if not dff_market.empty else 0.0
    share = (am_sales_bn / (am_sales_bn + mk_sales_bn) * 100.0) if (am_sales_bn + mk_sales_bn) > 0 else 0.0

    st.markdown("<div class='kpi-row' style='margin:0.15rem 0 0.75rem 0;'></div>", unsafe_allow_html=True)
    k0, k1, k2 = st.columns([2.2, 1.2, 1.2])

    with k0:
        _kpi_card(
            "Market Overview",
            f"Period: {sp_label}",
            f"Funds: {len(dff):,} • Total sales: {total_sales_bn:,.1f} Bn€ • Total AuM: {total_aum:,.1f}",
        )
    with k1:
        _kpi_card("Amundi", f"{am_sales_bn:,.1f} Bn€", f"Sales ({ens_col}) • Funds: {len(dff_amundi):,}")
    with k2:
        _kpi_card("Share", f"{share:,.1f}%", "Amundi / (Amundi+Market)")

    st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

    if view == "Market Overview":
        _render_market_overview(dff, ens_col=ens_col, month_labels=month_labels)
    elif view == "Market Share":
        _render_market_share(dff, category_col=COL_DETAILED_ASSET_TYPE)
    elif view == "Amundi Vs Market":
        _render_amundi_vs_market(dff_amundi, dff_market, ens_col=ens_col, month_labels=month_labels)
    elif view == "Best & Worst Sellers":
        _render_best_worst_sellers(dff, dff_amundi=dff_amundi, ens_col=ens_col)


main()

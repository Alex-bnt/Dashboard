from __future__ import annotations

import base64
import html
import io
import json
import os
import re
import subprocess
import sys
import textwrap
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable, Sequence

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components


# =============================================================================
# CONFIGURATION DES FICHIERS MARKET DATA
# =============================================================================

PROJECT_DIR = Path(__file__).resolve().parent

MARKET_DATA_WORKFLOW_DIR = (
    PROJECT_DIR
    / "data"
    / "Sabot Youssef"
)

MARKET_DATA_FILE = (
    MARKET_DATA_WORKFLOW_DIR
    / "Market_Data.xlsx"
)

MARKET_DATA_REFRESH_SCRIPT = (
    MARKET_DATA_WORKFLOW_DIR
    / "Market_Data.py"
)

# Overrides facultatifs par variables d'environnement.
# Aucun chemin P: ou L: n'est utilisé par défaut.
configured_market_data_file = os.environ.get(
    "MARKET_DATA_FILE",
    "",
).strip()

if configured_market_data_file:
    MARKET_DATA_FILE = Path(
        os.path.expandvars(
            configured_market_data_file
        )
    ).expanduser()

configured_refresh_script = os.environ.get(
    "MARKET_DATA_REFRESH_SCRIPT",
    "",
).strip()

if configured_refresh_script:
    MARKET_DATA_REFRESH_SCRIPT = Path(
        os.path.expandvars(
            configured_refresh_script
        )
    ).expanduser()

MARKET_DATA_FILE_CANDIDATES: list[Path] = [
    MARKET_DATA_FILE,
]


def _path_is_file(path: Path) -> bool:
    """
    Vérifie qu'un fichier est accessible sans faire planter le dashboard.
    """
    try:
        return path.is_file()
    except (OSError, PermissionError):
        return False


CACHE_TTL_SECONDS = int(
    os.environ.get(
        "MARKET_DATA_CACHE_TTL_SECONDS",
        str(30 * 60),
    )
)

DEFAULT_PERIOD = os.environ.get(
    "MARKET_DATA_DEFAULT_PERIOD",
    "5Y",
)

MAX_TABLE_ROWS = int(
    os.environ.get(
        "MARKET_DATA_MAX_TABLE_ROWS",
        "24",
    )
)

PERIOD_OPTIONS = [
    "1M",
    "3M",
    "6M",
    "YTD",
    "1Y",
    "3Y",
    "5Y",
    "10Y",
    "MAX",
]

CHANGE_PERIOD_OPTIONS = [
    "1D",
    "1W",
    "1M",
    "3M",
    "6M",
    "YTD",
    "1Y",
]

COMPARISON_OPTIONS = [
    "1W",
    "1M",
    "3M",
    "6M",
    "YTD",
    "1Y",
]


# =============================================================================
# THEME
# =============================================================================

THEME: dict[str, str] = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "primary_soft": "#38C2FF",
    "secondary": "#9BC4E8",
    "accent": "#39B2B6",
    "success": "#33C481",
    "danger": "#FF6B6B",
    "warning": "#F59E0B",
    "purple": "#8B5CF6",
    "orange": "#F97316",
    "magenta": "#E6325E",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.70)",
    "muted2": "rgba(244,250,255,0.52)",
    "bg": "#0B1220",
    "bg2": "#111B2D",
    "panel": "rgba(11,17,30,0.94)",
    "panel2": "rgba(8,13,24,0.96)",
    "border": "rgba(0,160,227,0.26)",
    "border_strong": "rgba(56,194,255,0.52)",
    "grid": "rgba(255,255,255,0.10)",
}

SERIES_COLORS = [
    THEME["primary"],
    THEME["secondary"],
    THEME["accent"],
    THEME["warning"],
    THEME["purple"],
    THEME["success"],
    THEME["magenta"],
    THEME["orange"],
    "#60A5FA",
    "#14B8A6",
    "#F43F5E",
    "#A3E635",
]


# =============================================================================
# DATA MODELS
# =============================================================================

@dataclass(frozen=True)
class SeriesDefinition:
    sheet: str
    name: str
    metric: str
    column: str

    @property
    def key(self) -> str:
        return f"{self.sheet}::{self.name}::{self.metric}"

    @property
    def label(self) -> str:
        return self.name


@dataclass(frozen=True)
class TabDefinition:
    key: str
    title: str
    sheets: tuple[str, ...]
    description: str


TAB_DEFINITIONS: tuple[TabDefinition, ...] = (
    TabDefinition(
        key="Sovereign",
        title="Sovereign",
        sheets=("Sovereign", "Money Market"),
        description=(
            "Government yields, curves, slopes, central-bank rates "
            "and sovereign spreads versus Germany."
        ),
    ),
    TabDefinition(
        key="Credit IG",
        title="Credit IG",
        sheets=("Euro IG", "US & Global Credit", "Money Market"),
        description=(
            "Investment-grade spreads, yields, ratings, sectors, "
            "maturities, subordinated credit and swap spreads."
        ),
    ),
    TabDefinition(
        key="Credit HY",
        title="Credit HY",
        sheets=("Euro HY", "US & Global Credit"),
        description=(
            "High-yield spreads, yields, rating buckets, total returns "
            "and comparisons with investment-grade markets."
        ),
    ),
    TabDefinition(
        key="FX",
        title="FX",
        sheets=("FX",),
        description=(
            "FX spot and forward levels, historical moves "
            "and forward premiums."
        ),
    ),
    TabDefinition(
        key="Indexes",
        title="Indexes",
        sheets=(
            "Bloomberg Aggregate",
            "Green Bonds",
            "ABS",
            "Euro Government",
            "Cross-Asset & Volatility",
        ),
        description=(
            "Aggregate, green bond, ABS, government, equity "
            "and volatility indexes."
        ),
    ),
)


# =============================================================================
# MARKET DEFINITIONS
# =============================================================================

SOVEREIGN_COUNTRIES: dict[str, dict[str, str]] = {
    "France": {
        "2Y": "OAT 2Y",
        "5Y": "OAT 5Y",
        "10Y": "OAT 10Y",
        "15Y": "OAT 15Y",
        "30Y": "OAT 30Y",
    },
    "Germany": {
        "2Y": "Bund 2Y",
        "5Y": "Bund 5Y",
        "10Y": "Bund 10Y",
        "15Y": "Bund 15Y",
        "30Y": "Bund 30Y",
    },
    "Italy": {
        "2Y": "BTP 2Y",
        "5Y": "BTP 5Y",
        "10Y": "BTP 10Y",
        "30Y": "BTP 30Y",
    },
    "Spain": {
        "2Y": "Bonos 2Y",
        "5Y": "Bonos 5Y",
        "10Y": "Bonos 10Y",
        "30Y": "Bonos 30Y",
    },
    "Portugal": {
        "2Y": "Portugal 2Y",
        "5Y": "Portugal 5Y",
        "10Y": "Portugal 10Y",
        "30Y": "Portugal 30Y",
    },
    "United States": {
        "2Y": "UST 2Y",
        "5Y": "UST 5Y",
        "10Y": "UST 10Y",
        "30Y": "UST 30Y",
    },
    "United Kingdom": {
        "2Y": "Gilt 2Y",
        "5Y": "Gilt 5Y",
        "10Y": "Gilt 10Y",
        "30Y": "Gilt 30Y",
    },
    "Japan": {
        "2Y": "JGB 2Y",
        "5Y": "JGB 5Y",
        "10Y": "JGB 10Y",
        "30Y": "JGB 30Y",
    },
}

SOVEREIGN_TENORS = ["2Y", "5Y", "10Y", "15Y", "30Y"]

CENTRAL_BANK_SERIES = [
    "€STR",
    "Euribor 3M",
    "Fed Funds Effective",
    "USD LIBOR 3M",
    "BCE Deposit Facility",
]

SWAP_SPREAD_SERIES = [
    "EUR Swap Spread 2Y",
    "EUR Swap Spread 5Y",
    "EUR Swap Spread 10Y",
    "EUR Swap Spread 30Y",
]

IG_SECTOR_SERIES = [
    "Euro Corporate",
    "Euro Financial",
    "Euro Non-Financial",
    "Euro Auto",
    "Euro Telecom",
    "Euro Utilities",
]

IG_RATING_SERIES = [
    "Euro Corporate",
    "Euro Corp AAA",
    "Euro Corp AA",
    "Euro Corp A",
    "Euro Corp BBB",
]

IG_SUBORDINATED_SERIES = [
    "Euro Corporate",
    "Euro Senior Banking",
    "Euro Banking",
    "Euro Lower Tier 2",
    "Euro Sub Insurance",
    "Global Hybrid Non-Financials",
]

IG_MATURITY_SERIES = [
    "Euro Corp 1-3Y",
    "Euro Corp 3-5Y",
    "Euro Corp 5-7Y",
    "Euro Corp 7-10Y",
]

HY_SPREAD_SERIES = [
    "European Currency HY",
    "Euro HY BB",
    "Euro HY Single-B",
    "Euro HY CCC & Lower",
    "Euro HY Short Term",
    "US Cash Pay High Yield",
]

HY_YIELD_SERIES = [
    "European Currency HY",
    "Euro HY Constrained",
    "Euro HY BB",
    "Euro HY Single-B",
    "Euro HY CCC & Lower",
    "Euro HY Short Term",
    "US Cash Pay High Yield",
]

FX_SERIES = [
    "EUR/USD Spot",
    "EUR/USD Forward 12M",
    "EUR/JPY Spot",
    "EUR/JPY Forward 12M",
    "EUR/GBP Spot",
    "EUR/CHF Spot",
    "EUR/CHF Forward 12M",
]

FX_DEFAULT_SERIES = [
    "EUR/USD Spot",
    "EUR/JPY Spot",
    "EUR/GBP Spot",
    "EUR/CHF Spot",
]

# =============================================================================
# STREAMLIT FRAGMENT COMPATIBILITY
# =============================================================================

_streamlit_fragment = getattr(
    st,
    "fragment",
    None,
)


def isolated_fragment(function):
    """
    Streamlit 1.61+ exécute uniquement le fragment concerné lorsqu'un
    contrôle interne change. Cela évite le rafraîchissement visuel complet.
    """
    if callable(_streamlit_fragment):
        return _streamlit_fragment(function)

    return function


# =============================================================================
# CSS
# =============================================================================

def apply_market_data_css() -> None:
    st.markdown(
        f"""
<style>
html,
body,
[data-testid="stAppViewContainer"],
.stApp {{
  background:
    radial-gradient(circle at 12% 8%, rgba(0,160,227,0.17), transparent 21%),
    radial-gradient(circle at 82% 12%, rgba(57,178,182,0.10), transparent 22%),
    linear-gradient(180deg, {THEME["bg"]} 0%, {THEME["bg2"]} 100%) !important;
  color: {THEME["text"]} !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1800px !important;
  padding-top: 0.85rem !important;
  padding-bottom: 1.5rem !important;
}}

div[data-testid="stVerticalBlock"] {{
  gap: 0.55rem !important;
}}

div[data-testid="stElementContainer"] {{
  margin-bottom: 0 !important;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(
      180deg,
      rgba(10,16,28,0.98),
      rgba(8,12,22,0.96)
    ) !important;
  border-right: 1px solid rgba(0,160,227,0.14);
}}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {{
  color: rgba(244,250,255,0.92) !important;
}}

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: #DDF7FF !important;
}}

/* Widgets toujours entourés de bleu */
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div,
div[data-testid="stDateInput"] div[data-baseweb="input"],
div[data-testid="stDateInput"] div[data-baseweb="base-input"],
section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
section[data-testid="stSidebar"] div[data-baseweb="input"],
section[data-testid="stSidebar"] div[data-baseweb="base-input"] {{
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(56,194,255,0.70) !important;
  border-radius: 12px !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 8px 24px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}}

div[data-testid="stSelectbox"] div[data-baseweb="select"] *,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] *,
section[data-testid="stSidebar"] div[data-baseweb="select"] *,
div[data-testid="stDateInput"] input,
section[data-testid="stSidebar"] input {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

div[data-testid="stMultiSelect"] [data-baseweb="tag"] {{
  background: rgba(0,160,227,0.20) !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 999px !important;
}}

div[data-testid="stSelectbox"] label,
div[data-testid="stMultiSelect"] label,
div[data-testid="stDateInput"] label,
div[data-testid="stRadio"] label,
div[data-testid="stSegmentedControl"] label {{
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  font-weight: 800 !important;
}}

/* Selecteurs radio */
div[data-testid="stRadio"],
div[data-testid="stSegmentedControl"] {{
  padding: 0.30rem 0.42rem !important;
  border: 1px solid rgba(56,194,255,0.66) !important;
  border-radius: 14px !important;
  background:
    linear-gradient(
      180deg,
      rgba(14,22,37,0.96),
      rgba(9,15,27,0.94)
    ) !important;
  box-shadow:
    0 8px 24px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] {{
  display: flex !important;
  flex-wrap: wrap !important;
  gap: 0.30rem !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] > label {{
  min-height: 34px !important;
  margin: 0 !important;
  padding: 0.25rem 0.55rem !important;
  border: 1px solid rgba(56,194,255,0.40) !important;
  border-radius: 10px !important;
  color: #F4FAFF !important;
  background: rgba(255,255,255,0.025) !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] > label:hover {{
  border-color: #38C2FF !important;
  background: rgba(0,160,227,0.16) !important;
}}

div[data-testid="stSegmentedControl"] button,
div[data-testid="stSegmentedControl"] [role="radio"] {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  border: 1px solid rgba(56,194,255,0.40) !important;
  border-radius: 10px !important;
  background: rgba(255,255,255,0.025) !important;
}}

div[data-testid="stSegmentedControl"]
button[aria-selected="true"],
div[data-testid="stSegmentedControl"]
button[aria-pressed="true"],
div[data-testid="stSegmentedControl"]
[role="radio"][aria-checked="true"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-color: #61D5F8 !important;
  background:
    linear-gradient(135deg, #00A0E3, #004F9F) !important;
}}

/* Tabs */
div[data-testid="stTabs"] [data-baseweb="tab-list"] {{
  gap: 0.40rem !important;
  padding: 0.35rem !important;
  border: 1px solid rgba(56,194,255,0.44) !important;
  border-radius: 16px !important;
  background: rgba(8,13,24,0.86) !important;
}}

div[data-testid="stTabs"] button[role="tab"] {{
  flex: 1 1 0 !important;
  min-height: 44px !important;
  border: 1px solid rgba(56,194,255,0.34) !important;
  border-radius: 11px !important;
  color: rgba(244,250,255,0.76) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.76) !important;
  background: rgba(14,20,34,0.68) !important;
  font-weight: 850 !important;
}}

div[data-testid="stTabs"]
button[role="tab"][aria-selected="true"] {{
  border-color: #61D5F8 !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background:
    linear-gradient(135deg, #00A0E3, #004F9F) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.12),
    0 9px 22px rgba(0,160,227,0.20) !important;
}}

div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {{
  display: none !important;
}}

/* Hero */
.md-hero {{
  width: min(100%, 1160px);
  margin: 0.15rem auto 0.65rem;
  padding: 1.25rem 1.4rem 1.05rem;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 26px;
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57,178,182,0.10), transparent 16%),
    linear-gradient(180deg, rgba(11,17,30,0.90), rgba(7,13,25,0.70));
  box-shadow:
    0 22px 64px rgba(0,0,0,0.40),
    inset 0 1px 0 rgba(255,255,255,0.05);
}}

.md-hero-title {{
  color: #F4FAFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 0.98;
  letter-spacing: -0.05em;
}}

.md-hero-subtitle {{
  margin-top: 0.45rem;
  color: rgba(244,250,255,0.66);
  font-size: 0.90rem;
}}

.md-section-title {{
  margin: 0.65rem 0 0.32rem;
  padding: 0.55rem 0.78rem;
  border-left: 4px solid #00A0E3;
  border-radius: 0 12px 12px 0;
  color: #DDF7FF;
  background:
    linear-gradient(
      90deg,
      rgba(0,160,227,0.14),
      rgba(0,160,227,0.02)
    );
  font-size: 1.02rem;
  font-weight: 900;
  line-height: 1.2;
}}

.md-card {{
  margin: 0.35rem 0 0.45rem;
  padding: 0.72rem 0.9rem;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 14px;
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.88),
      rgba(10,15,26,0.82)
    );
}}

.md-card-title {{
  color: #DDF7FF;
  font-size: 0.94rem;
  font-weight: 850;
}}

.md-card-subtitle {{
  margin-top: 0.20rem;
  color: rgba(244,250,255,0.56);
  font-size: 0.74rem;
  line-height: 1.35;
}}

/* Loader fixe : couvre aussi l'ancien DOM de la page Home */
.md-v2-loading-overlay {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  background:
    radial-gradient(
      circle at 50% 40%,
      rgba(0,160,227,0.12),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      #0B1220 0%,
      #111B2D 100%
    ) !important;
  opacity: 1;
  visibility: visible;
  pointer-events: all;
}}

.md-v2-loading-card {{
  width: min(90vw, 520px);
  padding: 1.5rem;
  text-align: center;
  border: 1px solid rgba(56,194,255,0.44);
  border-radius: 22px;
  background:
    linear-gradient(
      180deg,
      rgba(13,21,35,0.99),
      rgba(8,14,26,0.99)
    );
  box-shadow:
    0 28px 90px rgba(0,0,0,0.55),
    0 0 32px rgba(0,160,227,0.10);
}}

.md-v2-loading-spinner {{
  width: 52px;
  height: 52px;
  margin: 0 auto 1rem;
  border: 4px solid rgba(255,255,255,0.10);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;
  animation: mdV2Spin 0.82s linear infinite;
}}

.md-v2-loading-title {{
  color: #F4FAFF;
  font-size: 1.05rem;
  font-weight: 900;
}}

.md-v2-loading-detail {{
  margin-top: 0.4rem;
  color: rgba(244,250,255,0.62);
  font-size: 0.80rem;
}}

.md-v2-loading-track {{
  height: 6px;
  margin-top: 1rem;
  overflow: hidden;
  border-radius: 999px;
  background: rgba(255,255,255,0.08);
}}

.md-v2-loading-value {{
  width: 34%;
  height: 100%;
  border-radius: 999px;
  background:
    linear-gradient(90deg,#004F9F,#00A0E3,#39B2B6);
  animation: mdV2LoadingBar 1.05s ease-in-out infinite;
}}

@keyframes mdV2Spin {{
  from {{ transform: rotate(0deg); }}
  to {{ transform: rotate(360deg); }}
}}

@keyframes mdV2LoadingBar {{
  0% {{ transform: translateX(-120%); }}
  100% {{ transform: translateX(300%); }}
}}

@keyframes mdV2Dismiss {{
  0% {{
    opacity: 1;
    visibility: visible;
    pointer-events: all;
  }}
  99% {{
    opacity: 0;
    visibility: visible;
    pointer-events: all;
  }}
  100% {{
    opacity: 0;
    visibility: hidden;
    pointer-events: none;
  }}
}}

/* =========================================================================
   Full-screen Market Data refresh loader
   ========================================================================= */

html,
body {{
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
}}

.md-refresh-loader {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;

  display: flex !important;
  align-items: center !important;
  justify-content: center !important;

  width: 100vw !important;
  height: 100vh !important;
  min-height: 100vh !important;
  padding: 1.5rem !important;
  overflow: hidden !important;

  background:
    radial-gradient(
      circle at 50% 38%,
      rgba(0,160,227,0.14),
      transparent 30%
    ),
    radial-gradient(
      circle at 50% 100%,
      rgba(57,178,182,0.08),
      transparent 34%
    ),
    linear-gradient(
      180deg,
      #0B1220 0%,
      #111B2D 100%
    ) !important;

  color: #F4FAFF !important;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
}}

.md-refresh-card {{
  position: relative;
  width: min(92vw, 560px);
  padding: 1.55rem 1.6rem 1.4rem;
  overflow: hidden;

  border: 1px solid rgba(56,194,255,0.42);
  border-radius: 24px;

  background:
    radial-gradient(
      circle at 50% 0%,
      rgba(0,160,227,0.15),
      transparent 38%
    ),
    linear-gradient(
      145deg,
      rgba(18,31,52,0.98),
      rgba(7,14,28,0.99)
    );

  box-shadow:
    0 28px 90px rgba(0,0,0,0.58),
    0 0 0 1px rgba(0,160,227,0.08),
    0 0 38px rgba(0,160,227,0.12),
    inset 0 1px 0 rgba(255,255,255,0.07);

  color: #F4FAFF !important;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
}}

.md-refresh-header {{
  display: flex;
  align-items: center;
  gap: 0.85rem;
}}

.md-refresh-icon {{
  width: 52px;
  height: 52px;
  display: flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 auto;

  border: 4px solid rgba(255,255,255,0.10);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;

  color: #00A0E3;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
  font-size: 1.35rem;
  font-weight: 900;

  box-shadow:
    0 0 18px rgba(0,160,227,0.22),
    inset 0 0 12px rgba(0,160,227,0.08);

  animation: mdRefreshSpin 0.82s linear infinite;
}}

.md-refresh-icon-success,
.md-refresh-icon-error {{
  border: 1px solid currentColor;
  background: rgba(255,255,255,0.06);
  animation: none;
}}

.md-refresh-copy {{
  min-width: 0;
  flex: 1;
}}

.md-refresh-title {{
  color: #F4FAFF !important;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
  font-size: 1.08rem;
  font-weight: 850;
  line-height: 1.25;
}}

.md-refresh-detail {{
  margin-top: 0.35rem;
  overflow: hidden;
  color: rgba(244,250,255,0.64) !important;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
  font-size: 0.78rem;
  line-height: 1.4;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.md-refresh-percent {{
  min-width: 72px;
  padding: 0.38rem 0.55rem;

  border: 1px solid rgba(56,194,255,0.34);
  border-radius: 999px;
  background: rgba(0,160,227,0.11);

  color: #38C2FF !important;
  font-family:
    Inter,
    "Segoe UI",
    Aptos,
    Arial,
    sans-serif !important;
  font-size: 0.78rem;
  font-weight: 850;
  text-align: center;
}}

.md-refresh-track {{
  height: 7px;
  margin-top: 1.15rem;
  overflow: hidden;

  border: 1px solid rgba(255,255,255,0.08);
  border-radius: 999px;
  background: rgba(255,255,255,0.08);
}}

.md-refresh-value {{
  height: 100%;
  border-radius: 999px;

  background:
    linear-gradient(
      90deg,
      #004F9F,
      #00A0E3,
      #39B2B6
    );

  box-shadow: 0 0 14px rgba(0,160,227,0.42);
  transition: width 0.22s ease;
}}

@keyframes mdRefreshSpin {{
  from {{
    transform: rotate(0deg);
  }}

  to {{
    transform: rotate(360deg);
  }}
}}

@media (max-width: 640px) {{
  .md-refresh-card {{
    width: 94vw;
    padding: 1.25rem;
  }}

  .md-refresh-icon {{
    width: 44px;
    height: 44px;
    font-size: 1.1rem;
  }}

  .md-refresh-title {{
    font-size: 0.96rem;
  }}

  .md-refresh-detail {{
    font-size: 0.70rem;
  }}

  .md-refresh-percent {{
    min-width: 62px;
    font-size: 0.70rem;
  }}
}} 

</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# LOADER
# =============================================================================
def _loader_markup() -> str:
    title = "Loading Market Data V2 Beta"
    detail = (
        "Reading the Excel workbook and preparing "
        "all market analytics."
    )

    return (
        '<div class="md-v2-loading-overlay">'
        '<div class="md-v2-loading-card">'
        '<div class="md-v2-loading-spinner"></div>'
        f'<div class="md-v2-loading-title">{html.escape(title)}</div>'
        f'<div class="md-v2-loading-detail">{html.escape(detail)}</div>'
        '<div class="md-v2-loading-track">'
        '<div class="md-v2-loading-value"></div>'
        '</div>'
        '</div>'
        '</div>'
    )

def _refresh_loader_markup(
    completed: int,
    total: int,
    detail: str,
    *,
    state: str = "running",
) -> str:
    """
    Build the refresh loader HTML.

    Important:
    the returned HTML intentionally contains no blank lines between
    HTML elements because it is rendered through st.markdown().
    """

    total = max(int(total), 1)
    completed = max(0, min(int(completed), total))
    percentage = int(round(completed / total * 100))

    if state == "success":
        title = "Market Data refresh completed"
        icon = "✓"
        progress_color = "#33C481"
        icon_class = "md-refresh-icon-success"
    elif state == "error":
        title = "Market Data refresh failed"
        icon = "!"
        progress_color = "#FF6B6B"
        icon_class = "md-refresh-icon-error"
    else:
        title = "Refreshing Market Data"
        icon = ""
        progress_color = "#00A0E3"
        icon_class = ""

    safe_title = html.escape(title)
    safe_detail = html.escape(str(detail or ""))
    safe_icon = html.escape(icon)

    return (
        f'<div class="md-refresh-loader">'
        f'<div class="md-refresh-card">'
        f'<div class="md-refresh-header">'
        f'<div class="md-refresh-icon {icon_class}" '
        f'style="color:{progress_color};">'
        f'{safe_icon}'
        f'</div>'
        f'<div class="md-refresh-copy">'
        f'<div class="md-refresh-title">{safe_title}</div>'
        f'<div class="md-refresh-detail">{safe_detail}</div>'
        f'</div>'
        f'<div class="md-refresh-percent">'
        f'{completed} / {total}'
        f'</div>'
        f'</div>'
        f'<div class="md-refresh-track">'
        f'<div class="md-refresh-value" '
        f'style="width:{percentage}%;"></div>'
        f'</div>'
        f'</div>'
        f'</div>'
    )


def _render_refresh_loader(
    placeholder: Any,
    markup: str,
) -> None:
    """
    Render the refresh loader without Markdown parsing issues.
    """

    clean_markup = str(markup).strip()

    placeholder.markdown(
        clean_markup,
        unsafe_allow_html=True,
    )


def _run_market_data_refresh_script(
    loader_placeholder: Any,
) -> bool:
    """
    Lance Market_Data.py et affiche sa progression en temps réel.

    Le script externe doit écrire des lignes JSON comme :
        {"type": "start", "total": 95}
        {"type": "progress", "completed": 1, "total": 95, "index": "ESTRON"}
        {"type": "done", "completed": 95, "total": 95}
        {"type": "error", "message": "..."}
    """

    if not MARKET_DATA_REFRESH_SCRIPT.is_file():
        _render_refresh_loader(
            loader_placeholder,
            _refresh_loader_markup(
                0,
                1,
                (
                    "Script not found: "
                    f"{MARKET_DATA_REFRESH_SCRIPT}"
                ),
                state="error",
            ),
        )
        return False

    command = [
        sys.executable,
        "-u",
        str(MARKET_DATA_REFRESH_SCRIPT),
    ]

    environment = os.environ.copy()
    environment["PYTHONUNBUFFERED"] = "1"
    environment["MARKET_DATA_OUTPUT_FILE"] = str(
        MARKET_DATA_FILE
    )


    process: subprocess.Popen[str] | None = None
    total = 1
    completed = 0
    last_detail = "Starting Market_Data.py…"

    try:
        process = subprocess.Popen(
            command,
            cwd=str(MARKET_DATA_REFRESH_SCRIPT.parent),
            env=environment,
            stdout=subprocess.PIPE,
            stderr=subprocess.DEVNULL,
            text=True,
            encoding="utf-8",
            errors="replace",
            bufsize=1,
        )

        if process.stdout is None:
            raise RuntimeError(
                "Unable to read Market_Data.py output."
            )

        for raw_line in process.stdout:
            line = raw_line.strip()

            if not line:
                continue

            # Le script peut aussi envoyer des logs classiques.
            # Ils sont affichés comme détail sans casser le parsing.
            try:
                event = json.loads(line)
            except json.JSONDecodeError:
                # Les logs texte du script externe ne doivent pas être injectés
                # dans le HTML du loader.
                continue

            event_type = str(
                event.get("type", "")
            ).strip().lower()

            if event_type == "start":
                total = max(
                    int(event.get("total", 1)),
                    1,
                )
                completed = 0
                last_detail = (
                    f"0 / {total} indices retrieved"
                )

            elif event_type == "progress":
                total = max(
                    int(event.get("total", total)),
                    1,
                )
                completed = max(
                    0,
                    min(
                        int(event.get("completed", completed)),
                        total,
                    ),
                )

                index_label = (
                    event.get("index")
                    or event.get("series")
                    or event.get("sf")
                    or "index"
                )

                last_detail = (
                    f"{completed} / {total} indices retrieved"
                    f" — {index_label}"
                )

            elif event_type == "done":
                total = max(
                    int(event.get("total", total)),
                    1,
                )
                completed = total
                last_detail = (
                    f"{total} / {total} indices retrieved"
                )

            elif event_type == "error":
                last_detail = str(
                    event.get(
                        "message",
                        "Unknown error",
                    )
                )

            _render_refresh_loader(
                loader_placeholder,
                _refresh_loader_markup(
                    completed,
                    total,
                    last_detail,
                ),
            )


        return_code = process.wait()

        if return_code != 0:
            _render_refresh_loader(
                loader_placeholder,
                _refresh_loader_markup(
                    completed,
                    total,
                    (
                        f"Market_Data.py returned exit code "
                        f"{return_code}"
                    ),
                    state="error",
                ),
            )
            return False

        # Vérification importante : le fichier Excel doit exister
        # après l'exécution du script.
        if not _path_is_file(MARKET_DATA_FILE):
            _render_refresh_loader(
                loader_placeholder,
                _refresh_loader_markup(
                    completed,
                    total,
                    (
                        "The script completed, but the Excel output "
                        f"was not found: {MARKET_DATA_FILE}"
                    ),
                    state="error",
                ),
            )
            return False

        _render_refresh_loader(
            loader_placeholder,
            _refresh_loader_markup(
                total,
                total,
                (
                    f"{total} indices retrieved. "
                    "Reloading the Excel workbook…"
                ),
                state="success",
            ),
        )
        return True

    except Exception as exc:
        if process is not None:
            try:
                process.kill()
            except OSError:
                pass

        _render_refresh_loader(
            loader_placeholder,
            _refresh_loader_markup(
                completed,
                total,
                f"Refresh failed: {exc}",
                state="error",
            ),
        )
        return False

# =============================================================================
# GENERIC HELPERS
# =============================================================================

def _file_mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except OSError:
        return 0.0


def _clean_text(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = str(value).replace("\xa0", " ").strip()
    text = re.sub(r"\s+", " ", text)

    if text.casefold() in {
        "",
        "nan",
        "none",
        "nat",
        "<na>",
    }:
        return ""

    return text


def _normalize_key(value: Any) -> str:
    """
    Normalisation forte avec conservation des lettres accentuées utiles.
    """
    text = _clean_text(value).casefold()

    replacements = {
        "é": "e",
        "è": "e",
        "ê": "e",
        "ë": "e",
        "à": "a",
        "â": "a",
        "ä": "a",
        "ù": "u",
        "û": "u",
        "ü": "u",
        "î": "i",
        "ï": "i",
        "ô": "o",
        "ö": "o",
        "ç": "c",
        "€": "eur",
    }

    for old, new in replacements.items():
        text = text.replace(old, new)

    return re.sub(
        r"[^a-z0-9]+",
        "",
        text,
    )


def _safe_id(value: str) -> str:
    return (
        re.sub(
            r"[^a-zA-Z0-9_-]+",
            "_",
            str(value),
        )
        .strip("_")
        .lower()
        or "market_data"
    )


def _parse_number(value: Any) -> float:
    if value is None:
        return np.nan

    try:
        if pd.isna(value):
            return np.nan
    except (TypeError, ValueError):
        pass

    if isinstance(
        value,
        (
            int,
            float,
            np.integer,
            np.floating,
        ),
    ):
        return float(value)

    text = _clean_text(value)

    if not text:
        return np.nan

    text = (
        text.replace("\xa0", "")
        .replace(" ", "")
        .replace("M€", "")
        .replace("EUR", "")
        .replace("€", "")
        .replace("$", "")
    )

    text = re.sub(
        r"[^0-9,.\-]",
        "",
        text,
    )

    if not text:
        return np.nan

    if "," in text and "." in text:
        if text.rfind(",") > text.rfind("."):
            text = (
                text.replace(".", "")
                .replace(",", ".")
            )
        else:
            text = text.replace(",", "")

    elif "," in text:
        text = text.replace(",", ".")

    try:
        return float(text)
    except ValueError:
        return np.nan


def _parse_excel_date(value: Any) -> pd.Timestamp:
    if value is None:
        return pd.NaT

    if isinstance(
        value,
        (
            pd.Timestamp,
            np.datetime64,
        ),
    ):
        return pd.Timestamp(value).normalize()

    if isinstance(
        value,
        (
            int,
            float,
            np.integer,
            np.floating,
        ),
    ):
        if pd.isna(value):
            return pd.NaT

        try:
            return (
                pd.Timestamp("1899-12-30")
                + pd.to_timedelta(float(value), unit="D")
            ).normalize()
        except Exception:
            return pd.NaT

    parsed = pd.to_datetime(
        value,
        errors="coerce",
        dayfirst=True,
    )

    if pd.isna(parsed):
        return pd.NaT

    return pd.Timestamp(parsed).normalize()


def _split_series_column(
    column: str,
) -> tuple[str, str]:
    if " | " not in str(column):
        return str(column), "Value"

    name, metric = str(column).split(
        " | ",
        1,
    )

    return name.strip(), metric.strip()


def _metric_unit(metric: str) -> str:
    normalized = _normalize_key(metric)

    if "oas" in normalized or "spread" in normalized:
        return "bp"

    if "yield" in normalized or "taux" in normalized:
        return "%"

    if (
        "return" in normalized
        or normalized in {"closetr", "close", "tr"}
    ):
        return "index"

    if (
        "mktvalue" in normalized
        or "marketvalue" in normalized
    ):
        return "value"

    return ""


def _format_level(
    value: Any,
    metric: str,
) -> str:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return "—"

    if not np.isfinite(numeric):
        return "—"

    unit = _metric_unit(metric)

    if unit == "bp":
        return f"{numeric:,.0f}".replace(",", " ")

    if unit == "%":
        return f"{numeric:.2f}%"

    if unit == "value":
        return f"{numeric:,.0f}".replace(",", " ")

    return f"{numeric:,.2f}".replace(",", " ")


def _format_change(
    value: Any,
    metric: str,
) -> str:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return "—"

    if not np.isfinite(numeric):
        return "—"

    unit = _metric_unit(metric)

    if unit in {"bp", "%"}:
        return f"{numeric:+.1f} bp"

    if unit == "index":
        return f"{numeric:+.2%}"

    if unit == "value":
        return f"{numeric:+,.0f}".replace(",", " ")

    return f"{numeric:+.2f}"


def _period_start(
    end_date: pd.Timestamp,
    period: str,
    minimum_date: pd.Timestamp | None = None,
) -> pd.Timestamp:
    end_date = pd.Timestamp(end_date).normalize()
    normalized_period = str(period).upper()

    if normalized_period == "1D":
        start = end_date - pd.Timedelta(days=1)
    elif normalized_period == "1W":
        start = end_date - pd.Timedelta(days=7)
    elif normalized_period == "1M":
        start = end_date - pd.DateOffset(months=1)
    elif normalized_period == "3M":
        start = end_date - pd.DateOffset(months=3)
    elif normalized_period == "6M":
        start = end_date - pd.DateOffset(months=6)
    elif normalized_period == "YTD":
        start = pd.Timestamp(
            year=end_date.year,
            month=1,
            day=1,
        )
    elif normalized_period == "1Y":
        start = end_date - pd.DateOffset(years=1)
    elif normalized_period == "3Y":
        start = end_date - pd.DateOffset(years=3)
    elif normalized_period == "5Y":
        start = end_date - pd.DateOffset(years=5)
    elif normalized_period == "10Y":
        start = end_date - pd.DateOffset(years=10)
    else:
        start = (
            pd.Timestamp(minimum_date).normalize()
            if minimum_date is not None
            else pd.Timestamp("1900-01-01")
        )

    if minimum_date is not None:
        start = max(
            start,
            pd.Timestamp(minimum_date).normalize(),
        )

    return start


def _comparison_date(
    latest_date: pd.Timestamp,
    comparison: str,
) -> pd.Timestamp:
    return _period_start(
        latest_date,
        comparison,
    )


def _period_selector(
    label: str,
    *,
    key: str,
    default: str = DEFAULT_PERIOD,
    options: Sequence[str] = PERIOD_OPTIONS,
) -> str:
    available = list(options)

    if not available:
        return default

    if default not in available:
        default = available[0]

    segmented = getattr(
        st,
        "segmented_control",
        None,
    )

    if callable(segmented):
        try:
            selected = segmented(
                label,
                options=available,
                default=default,
                key=key,
            )

            return str(selected or default)

        except TypeError:
            pass

    return st.radio(
        label,
        options=available,
        index=available.index(default),
        horizontal=True,
        key=key,
    )


def _render_section_title(title: str) -> None:
    st.markdown(
        (
            '<div class="md-section-title">'
            f"{html.escape(title)}"
            "</div>"
        ),
        unsafe_allow_html=True,
    )


# =============================================================================
# EXCEL LOADING
# =============================================================================

@st.cache_data(
    show_spinner=False,
    ttl=CACHE_TTL_SECONDS,
)
def load_market_data_workbook(
    path_str: str,
    mtime: float,
) -> dict[str, pd.DataFrame]:
    """
    Charge toutes les feuilles à double en-tête.

    - Ligne 1 : nom de série.
    - Ligne 2 : métrique.
    - Colonne A : date.
    """
    del mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Market Data file not found: {path}"
        )

    excel_file = pd.ExcelFile(
        path,
        engine="openpyxl",
    )

    output: dict[str, pd.DataFrame] = {}

    for sheet_name in excel_file.sheet_names:
        raw = pd.read_excel(
            path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=None,
            dtype=object,
        )

        raw = (
            raw.dropna(axis=0, how="all")
            .dropna(axis=1, how="all")
            .reset_index(drop=True)
        )

        if raw.empty or raw.shape[0] < 3:
            output[sheet_name] = pd.DataFrame(
                columns=["Date"]
            )
            continue

        series_names = raw.iloc[0].ffill()
        metrics = raw.iloc[1]

        data = pd.DataFrame(
            {
                "Date": (
                    raw.iloc[2:, 0]
                    .map(_parse_excel_date)
                    .to_numpy()
                )
            }
        )

        used_columns: dict[str, int] = {}

        for column_index in range(
            1,
            raw.shape[1],
        ):
            series_name = _clean_text(
                series_names.iloc[column_index]
            )

            metric = (
                _clean_text(
                    metrics.iloc[column_index]
                )
                or "Value"
            )

            if not series_name:
                continue

            base_column = (
                f"{series_name} | {metric}"
            )

            occurrence = (
                used_columns.get(
                    base_column,
                    0,
                )
                + 1
            )

            used_columns[base_column] = occurrence

            column_name = (
                base_column
                if occurrence == 1
                else f"{base_column} ({occurrence})"
            )

            data[column_name] = (
                raw.iloc[2:, column_index]
                .map(_parse_number)
                .to_numpy()
            )

        data = data.dropna(
            subset=["Date"]
        )

        for column in data.columns:
            if column == "Date":
                continue

            data[column] = pd.to_numeric(
                data[column],
                errors="coerce",
            )

        output[sheet_name] = (
            data.sort_values("Date")
            .drop_duplicates(
                subset=["Date"],
                keep="last",
            )
            .reset_index(drop=True)
        )

    return output


# =============================================================================
# SERIES ACCESS
# =============================================================================

def _series_definitions(
    workbook: dict[str, pd.DataFrame],
    sheets: Iterable[str] | None = None,
) -> list[SeriesDefinition]:
    selected_sheets = (
        set(sheets)
        if sheets is not None
        else None
    )

    output: list[SeriesDefinition] = []

    for sheet_name, dataframe in workbook.items():
        if (
            selected_sheets is not None
            and sheet_name not in selected_sheets
        ):
            continue

        if dataframe is None or dataframe.empty:
            continue

        for column in dataframe.columns:
            if column == "Date":
                continue

            name, metric = _split_series_column(
                str(column)
            )

            output.append(
                SeriesDefinition(
                    sheet=sheet_name,
                    name=name,
                    metric=metric,
                    column=str(column),
                )
            )

    return output


def _find_definition(
    workbook: dict[str, pd.DataFrame],
    name: str,
    metric: str | None = None,
    sheets: Iterable[str] | None = None,
) -> SeriesDefinition | None:
    target_name = _normalize_key(name)

    target_metric = (
        _normalize_key(metric)
        if metric is not None
        else None
    )

    definitions = _series_definitions(
        workbook,
        sheets,
    )

    # Correspondance stricte.
    for definition in definitions:
        if _normalize_key(definition.name) != target_name:
            continue

        if (
            target_metric is not None
            and _normalize_key(definition.metric)
            != target_metric
        ):
            continue

        return definition

    # Fallback tolérant si l'intitulé Excel diffère légèrement.
    for definition in definitions:
        definition_name = _normalize_key(
            definition.name
        )

        name_matches = (
            target_name in definition_name
            or definition_name in target_name
        )

        metric_matches = (
            target_metric is None
            or target_metric
            in _normalize_key(definition.metric)
            or _normalize_key(definition.metric)
            in target_metric
        )

        if name_matches and metric_matches:
            return definition

    return None


def _definitions_for_names(
    workbook: dict[str, pd.DataFrame],
    names: Iterable[str],
    *,
    metric: str,
    sheets: Iterable[str],
) -> list[SeriesDefinition]:
    output: list[SeriesDefinition] = []
    seen: set[str] = set()

    for name in names:
        definition = _find_definition(
            workbook,
            name,
            metric,
            sheets,
        )

        if (
            definition is not None
            and definition.key not in seen
        ):
            output.append(definition)
            seen.add(definition.key)

    return output


def _build_series_frame(
    workbook: dict[str, pd.DataFrame],
    definitions: Sequence[SeriesDefinition],
) -> pd.DataFrame:
    output: pd.DataFrame | None = None

    for definition in definitions:
        source = workbook.get(
            definition.sheet,
            pd.DataFrame(),
        )

        source_column = definition.column

        # Les séries synthétiques peuvent déjà être stockées sous definition.key.
        if (
            source_column not in source.columns
            and definition.key in source.columns
        ):
            source_column = definition.key

        if (
            source.empty
            or source_column not in source.columns
        ):
            continue

        frame = source[
            ["Date", source_column]
        ].copy()

        frame[definition.key] = pd.to_numeric(
            frame[source_column],
            errors="coerce",
        )

        frame = frame[
            ["Date", definition.key]
        ]

        if output is None:
            output = frame
        else:
            output = output.merge(
                frame,
                on="Date",
                how="outer",
            )

    if output is None:
        return pd.DataFrame(
            columns=["Date"]
        )

    return (
        output.sort_values("Date")
        .drop_duplicates(
            subset=["Date"],
            keep="last",
        )
        .reset_index(drop=True)
    )


def _filter_period(
    dataframe: pd.DataFrame,
    period: str,
) -> pd.DataFrame:
    if (
        dataframe is None
        or dataframe.empty
        or "Date" not in dataframe.columns
    ):
        return pd.DataFrame(
            columns=["Date"]
        )

    output = dataframe.copy()

    output["Date"] = pd.to_datetime(
        output["Date"],
        errors="coerce",
    )

    output = (
        output.dropna(subset=["Date"])
        .sort_values("Date")
        .reset_index(drop=True)
    )

    if output.empty:
        return output

    end_date = pd.Timestamp(
        output["Date"].max()
    ).normalize()

    minimum_date = pd.Timestamp(
        output["Date"].min()
    ).normalize()

    start_date = _period_start(
        end_date,
        period,
        minimum_date,
    )

    return (
        output[
            output["Date"].between(
                start_date,
                end_date,
                inclusive="both",
            )
        ]
        .copy()
        .reset_index(drop=True)
    )


def _value_on_or_before(
    dataframe: pd.DataFrame,
    column: str,
    target_date: pd.Timestamp,
) -> float:
    if (
        dataframe is None
        or dataframe.empty
        or column not in dataframe.columns
    ):
        return np.nan

    temporary = dataframe[
        ["Date", column]
    ].copy()

    temporary["Date"] = pd.to_datetime(
        temporary["Date"],
        errors="coerce",
    )

    temporary[column] = pd.to_numeric(
        temporary[column],
        errors="coerce",
    )

    temporary = temporary[
        temporary["Date"].le(
            pd.Timestamp(target_date)
        )
        & temporary[column].notna()
    ]

    if temporary.empty:
        return np.nan

    return float(
        temporary.iloc[-1][column]
    )


def _latest_value(
    dataframe: pd.DataFrame,
    column: str,
) -> float:
    if (
        dataframe is None
        or dataframe.empty
        or column not in dataframe.columns
    ):
        return np.nan

    values = pd.to_numeric(
        dataframe[column],
        errors="coerce",
    ).dropna()

    if values.empty:
        return np.nan

    return float(values.iloc[-1])


def _change_between(
    dataframe: pd.DataFrame,
    definition: SeriesDefinition,
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
) -> float:
    latest = _value_on_or_before(
        dataframe,
        definition.key,
        end_date,
    )

    reference = _value_on_or_before(
        dataframe,
        definition.key,
        start_date,
    )

    if pd.isna(latest) or pd.isna(reference):
        return np.nan

    unit = _metric_unit(
        definition.metric
    )

    if unit == "%":
        return (latest - reference) * 100.0

    if unit == "bp":
        return latest - reference

    if unit == "index":
        if reference == 0:
            return np.nan

        return latest / reference - 1.0

    return latest - reference


def _period_change(
    dataframe: pd.DataFrame,
    definition: SeriesDefinition,
    period: str,
) -> float:
    if dataframe.empty:
        return np.nan

    end_date = pd.Timestamp(
        dataframe["Date"].max()
    ).normalize()

    minimum_date = pd.Timestamp(
        dataframe["Date"].min()
    ).normalize()

    if str(period).upper() == "YTD":
        start_date = max(
            pd.Timestamp(
                year=end_date.year - 1,
                month=12,
                day=31,
            ),
            minimum_date,
        )
    else:
        start_date = _period_start(
            end_date,
            period,
            minimum_date,
        )

    return _change_between(
        dataframe,
        definition,
        start_date,
        end_date,
    )


# =============================================================================
# SYNTHETIC SOVEREIGN SERIES
# =============================================================================

def _build_sovereign_slope_data(
    workbook: dict[str, pd.DataFrame],
    countries: Sequence[str],
    *,
    long_tenor: str = "10Y",
    short_tenor: str = "2Y",
) -> tuple[pd.DataFrame, list[SeriesDefinition]]:
    """
    Calcule directement depuis l'onglet Sovereign :

        slope = taux long - taux court

    Le résultat est exprimé en points de base.
    """
    output: pd.DataFrame | None = None
    definitions: list[SeriesDefinition] = []

    for country in countries:
        curve = SOVEREIGN_COUNTRIES.get(
            country,
            {},
        )

        short_name = curve.get(short_tenor)
        long_name = curve.get(long_tenor)

        if not short_name or not long_name:
            continue

        short_definition = _find_definition(
            workbook,
            short_name,
            "Taux (%)",
            ["Sovereign"],
        )

        long_definition = _find_definition(
            workbook,
            long_name,
            "Taux (%)",
            ["Sovereign"],
        )

        if (
            short_definition is None
            or long_definition is None
        ):
            continue

        source = _build_series_frame(
            workbook,
            [
                short_definition,
                long_definition,
            ],
        )

        if source.empty:
            continue

        synthetic_definition = SeriesDefinition(
            sheet="Synthetic Sovereign",
            name=country,
            metric=(
                f"{long_tenor}-{short_tenor} slope (bp)"
            ),
            column=(
                f"Synthetic Sovereign::{country}::"
                f"{long_tenor}-{short_tenor} slope (bp)"
            ),
        )

        synthetic_key = synthetic_definition.key

        source[synthetic_key] = (
            pd.to_numeric(
                source[long_definition.key],
                errors="coerce",
            )
            - pd.to_numeric(
                source[short_definition.key],
                errors="coerce",
            )
        ) * 100.0

        source = source[
            ["Date", synthetic_key]
        ]

        if output is None:
            output = source
        else:
            output = output.merge(
                source,
                on="Date",
                how="outer",
            )

        definitions.append(
            synthetic_definition
        )

    if output is None:
        return (
            pd.DataFrame(columns=["Date"]),
            [],
        )

    return (
        output.sort_values("Date")
        .drop_duplicates("Date", keep="last")
        .reset_index(drop=True),
        definitions,
    )


def _build_spread_vs_germany_data(
    workbook: dict[str, pd.DataFrame],
    countries: Sequence[str],
    tenor: str,
) -> tuple[pd.DataFrame, list[SeriesDefinition]]:
    """
    Calcule directement depuis l'onglet Sovereign :

        country yield - German yield

    Le résultat est exprimé en points de base.
    """
    german_name = (
        SOVEREIGN_COUNTRIES
        .get("Germany", {})
        .get(tenor)
    )

    german_definition = _find_definition(
        workbook,
        german_name or "",
        "Taux (%)",
        ["Sovereign"],
    )

    if german_definition is None:
        return (
            pd.DataFrame(columns=["Date"]),
            [],
        )

    output: pd.DataFrame | None = None
    definitions: list[SeriesDefinition] = []

    for country in countries:
        if country == "Germany":
            continue

        country_name = (
            SOVEREIGN_COUNTRIES
            .get(country, {})
            .get(tenor)
        )

        if not country_name:
            continue

        country_definition = _find_definition(
            workbook,
            country_name,
            "Taux (%)",
            ["Sovereign"],
        )

        if country_definition is None:
            continue

        source = _build_series_frame(
            workbook,
            [
                german_definition,
                country_definition,
            ],
        )

        if source.empty:
            continue

        synthetic_definition = SeriesDefinition(
            sheet="Synthetic Sovereign",
            name=country,
            metric=f"{tenor} spread versus Germany (bp)",
            column=(
                f"Synthetic Sovereign::{country}::"
                f"{tenor} spread versus Germany (bp)"
            ),
        )

        synthetic_key = synthetic_definition.key

        source[synthetic_key] = (
            pd.to_numeric(
                source[country_definition.key],
                errors="coerce",
            )
            - pd.to_numeric(
                source[german_definition.key],
                errors="coerce",
            )
        ) * 100.0

        source = source[
            ["Date", synthetic_key]
        ]

        if output is None:
            output = source
        else:
            output = output.merge(
                source,
                on="Date",
                how="outer",
            )

        definitions.append(
            synthetic_definition
        )

    if output is None:
        return (
            pd.DataFrame(columns=["Date"]),
            [],
        )

    return (
        output.sort_values("Date")
        .drop_duplicates("Date", keep="last")
        .reset_index(drop=True),
        definitions,
    )


# =============================================================================
# EXCEL EXPORT
# =============================================================================

def _excel_bytes(
    dataframe: pd.DataFrame,
    sheet_name: str,
) -> bytes:
    buffer = io.BytesIO()

    safe_sheet_name = re.sub(
        r"[$$\]:*?/$$+",
        "_",
        str(sheet_name),
    )[:31].strip()

    if not safe_sheet_name:
        safe_sheet_name = "Data"

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            sheet_name=safe_sheet_name,
            index=False,
        )

        worksheet = writer.book[
            safe_sheet_name
        ]

        worksheet.freeze_panes = "A2"

        if worksheet.max_row > 1:
            worksheet.auto_filter.ref = (
                worksheet.dimensions
            )

        for column_cells in worksheet.columns:
            width = max(
                (
                    len(str(cell.value))
                    if cell.value is not None
                    else 0
                )
                for cell in column_cells
            )

            worksheet.column_dimensions[
                column_cells[0].column_letter
            ].width = min(
                max(width + 2, 12),
                48,
            )

    buffer.seek(0)

    return buffer.getvalue()


def _excel_base64(
    dataframe: pd.DataFrame,
    sheet_name: str,
) -> str:
    try:
        return base64.b64encode(
            _excel_bytes(
                dataframe,
                sheet_name,
            )
        ).decode("ascii")
    except Exception:
        return ""


# =============================================================================
# TABLE COMPONENT
# =============================================================================

def _render_html_table(
    dataframe: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    key: str,
    max_rows: int = MAX_TABLE_ROWS,
) -> None:
    source = (
        dataframe.copy()
        if dataframe is not None
        else pd.DataFrame()
    )

    displayed = source.head(
        max_rows
    ).copy()

    safe_key = _safe_id(key)

    columns = [
        str(column)
        for column in displayed.columns
    ]

    rows_payload: list[dict[str, Any]] = []

    change_columns = {
        "1D",
        "1W",
        "1M",
        "3M",
        "6M",
        "YTD",
        "1Y",
    }

    for _, row in displayed.iterrows():
        cells: list[dict[str, Any]] = []

        for column in columns:
            value = row.get(column)

            try:
                missing = pd.isna(value)
            except (TypeError, ValueError):
                missing = False

            if missing:
                display_value = "—"
                sort_value: Any = None
            else:
                display_value = str(value)
                sort_value = value

            css_class = ""

            if (
                column.startswith("Δ")
                or column in change_columns
            ):
                match = re.search(
                    r"[-+]?\d+(?:[.,]\d+)?",
                    display_value.replace(" ", ""),
                )

                if match:
                    try:
                        numeric = float(
                            match.group(0).replace(",", ".")
                        )

                        if numeric > 0:
                            css_class = "positive"
                        elif numeric < 0:
                            css_class = "negative"

                    except ValueError:
                        pass

            cells.append(
                {
                    "text": display_value,
                    "sort": (
                        float(sort_value)
                        if isinstance(
                            sort_value,
                            (
                                int,
                                float,
                                np.integer,
                                np.floating,
                            ),
                        )
                        and pd.notna(sort_value)
                        else (
                            display_value.casefold()
                            if display_value != "—"
                            else None
                        )
                    ),
                    "className": css_class,
                }
            )

        rows_payload.append(
            {
                "cells": cells,
            }
        )

    payload_json = json.dumps(
        {
            "columns": columns,
            "rows": rows_payload,
        },
        ensure_ascii=False,
        default=str,
    ).replace("</", "<\\/")

    excel_data = _excel_base64(
        source,
        title,
    )

    visible_rows = min(
        max(len(displayed), 1),
        max_rows,
    )

    component_height = min(
        900,
        102 + visible_rows * 46,
    )

    component = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{
  box-sizing: border-box;
}}

html,
body {{
  margin: 0;
  padding: 0;
  background: transparent;
  color: #F4FAFF;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.table-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 16px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.99),
      rgba(8,13,24,0.97)
    );
  box-shadow:
    0 14px 38px rgba(0,0,0,0.28),
    inset 0 1px 0 rgba(255,255,255,0.04);
}}

.table-toolbar {{
  min-height: 58px;
  padding: 9px 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}

.table-title {{
  color: #DDF7FF;
  font-size: 0.92rem;
  font-weight: 850;
}}

.table-subtitle {{
  margin-top: 2px;
  color: rgba(244,250,255,0.57);
  font-size: 0.70rem;
}}

.table-actions {{
  display: flex;
  gap: 6px;
}}

.table-action {{
  width: 30px;
  height: 30px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid rgba(56,194,255,0.58);
  border-radius: 8px;
  background: rgba(14,20,34,0.96);
  color: #F4FAFF;
  cursor: pointer;
}}

.table-action:hover {{
  border-color: #61D5F8;
  background: rgba(0,160,227,0.18);
}}

.table-scroll {{
  width: 100%;
  max-height: {visible_rows * 46 + 48}px;
  overflow: auto;
  scrollbar-width: thin;
  scrollbar-color: rgba(0,160,227,0.42) transparent;
}}

table {{
  width: 100%;
  min-width: max-content;
  border-collapse: collapse;
  color: #F4FAFF;
  font-size: 12px;
}}

thead th {{
  position: sticky;
  top: 0;
  z-index: 3;
  min-width: 118px;
  padding: 10px 12px;
  border-right: 1px solid rgba(255,255,255,0.07);
  border-bottom: 1px solid rgba(0,160,227,0.28);
  background: rgba(0,79,159,0.82);
  color: #FFFFFF;
  font-size: 11px;
  font-weight: 850;
  text-align: left;
  white-space: nowrap;
  cursor: pointer;
}}

thead th:first-child {{
  min-width: 210px;
}}

tbody td {{
  padding: 9px 12px;
  border-right: 1px solid rgba(255,255,255,0.045);
  border-bottom: 1px solid rgba(255,255,255,0.055);
  background: rgba(255,255,255,0.014);
  white-space: nowrap;
}}

tbody tr:nth-child(even) td {{
  background: rgba(255,255,255,0.030);
}}

tbody tr:hover td {{
  background: rgba(0,160,227,0.10);
}}

.positive {{
  color: #33C481 !important;
  font-weight: 850;
}}

.negative {{
  color: #FF6B6B !important;
  font-weight: 850;
}}

.table-shell:fullscreen {{
  position: fixed;
  inset: 0;
  z-index: 2147483647;
  width: 100vw;
  height: 100vh;
  min-height: 100vh;
  border-radius: 0;
  background: linear-gradient(180deg,#0B1220,#111B2D);
}}

.table-shell:fullscreen .table-scroll {{
  height: calc(100vh - 58px);
  max-height: calc(100vh - 58px);
}}
</style>
</head>

<body>
<div class="table-shell" id="{safe_key}_shell">
  <div class="table-toolbar">
    <div>
      <div class="table-title">{html.escape(title)}</div>
      <div class="table-subtitle">{html.escape(subtitle)}</div>
    </div>

    <div class="table-actions">
      <button class="table-action" id="{safe_key}_excel"
              title="Download Excel">📥</button>
      <button class="table-action" id="{safe_key}_png"
              title="Download PNG">🖼</button>
      <button class="table-action" id="{safe_key}_fullscreen"
              title="Fullscreen">⛶</button>
    </div>
  </div>

  <div class="table-scroll">
    <table id="{safe_key}_table">
      <thead>
        <tr id="{safe_key}_header"></tr>
      </thead>
      <tbody id="{safe_key}_body"></tbody>
    </table>
  </div>
</div>

<script>
(function () {{
  "use strict";

  const payload = {payload_json};
  const excelData = "{excel_data}";

  const shell = document.getElementById("{safe_key}_shell");
  const table = document.getElementById("{safe_key}_table");
  const header = document.getElementById("{safe_key}_header");
  const body = document.getElementById("{safe_key}_body");

  let rows = payload.rows.slice();
  let sortColumn = -1;
  let sortDirection = "none";

  function render() {{
    header.innerHTML = "";
    body.innerHTML = "";

    payload.columns.forEach(function (column, index) {{
      const th = document.createElement("th");

      th.textContent =
        column
        + (
          sortColumn === index
            ? sortDirection === "asc"
              ? " ▲"
              : " ▼"
            : " ↕"
        );

      th.addEventListener("click", function () {{
        const direction =
          sortColumn === index && sortDirection === "asc"
            ? "desc"
            : "asc";

        rows.sort(function (rowA, rowB) {{
          const a = rowA.cells[index].sort;
          const b = rowB.cells[index].sort;

          if (a === null && b === null) return 0;
          if (a === null) return 1;
          if (b === null) return -1;

          let comparison;

          if (
            typeof a === "number"
            && typeof b === "number"
          ) {{
            comparison = a - b;
          }} else {{
            comparison = String(a).localeCompare(
              String(b),
              undefined,
              {{
                numeric: true,
                sensitivity: "base"
              }}
            );
          }}

          return direction === "asc"
            ? comparison
            : -comparison;
        }});

        sortColumn = index;
        sortDirection = direction;

        render();
      }});

      header.appendChild(th);
    }});

    if (!rows.length) {{
      const tr = document.createElement("tr");
      const td = document.createElement("td");

      td.colSpan = Math.max(payload.columns.length, 1);
      td.textContent = "No data available.";
      td.style.textAlign = "center";
      td.style.color = "rgba(244,250,255,0.58)";

      tr.appendChild(td);
      body.appendChild(tr);
      return;
    }}

    rows.forEach(function (row) {{
      const tr = document.createElement("tr");

      row.cells.forEach(function (cell) {{
        const td = document.createElement("td");

        td.textContent = cell.text || "—";

        if (cell.className) {{
          td.classList.add(cell.className);
        }}

        tr.appendChild(td);
      }});

      body.appendChild(tr);
    }});
  }}

  const frameElement = window.frameElement;
  const originalFrameStyle = frameElement
    ? frameElement.getAttribute("style") || ""
    : "";

  function setFrameFullscreenStyle(active) {{
    if (!frameElement) return;

    if (active) {{
      frameElement.style.position = "fixed";
      frameElement.style.inset = "0";
      frameElement.style.width = "100vw";
      frameElement.style.height = "100vh";
      frameElement.style.minWidth = "100vw";
      frameElement.style.minHeight = "100vh";
      frameElement.style.maxWidth = "none";
      frameElement.style.maxHeight = "none";
      frameElement.style.zIndex = "2147483647";
      frameElement.style.border = "0";
      frameElement.style.margin = "0";
      frameElement.style.padding = "0";
      frameElement.style.background = "#0B1220";
    }} else if (originalFrameStyle) {{
      frameElement.setAttribute("style", originalFrameStyle);
    }} else {{
      frameElement.removeAttribute("style");
    }}
  }}

  function resizeFullscreenContent() {{
    if (!document.fullscreenElement) return;

    const viewportHeight = window.innerHeight || document.documentElement.clientHeight;
    const toolbar = shell.querySelector(".table-toolbar");
    const scroll = shell.querySelector(".table-scroll");
    const toolbarHeight = toolbar ? toolbar.getBoundingClientRect().height : 58;

    shell.style.width = "100vw";
    shell.style.height = "100vh";
    shell.style.minHeight = "100vh";

    if (scroll) {{
      scroll.style.height = Math.max(0, viewportHeight - toolbarHeight) + "px";
      scroll.style.maxHeight = Math.max(0, viewportHeight - toolbarHeight) + "px";
    }}
  }}

  function restoreFullscreenContent() {{
    shell.style.width = "";
    shell.style.height = "";
    shell.style.minHeight = "";

    const scroll = shell.querySelector(".table-scroll");
    if (scroll) {{
      scroll.style.height = "";
      scroll.style.maxHeight = "";
    }}
  }}

  document
    .getElementById("{safe_key}_fullscreen")
    .addEventListener("click", async function () {{
      try {{
        if (document.fullscreenElement) {{
          await document.exitFullscreen();
          return;
        }}

        await shell.requestFullscreen();
        resizeFullscreenContent();
        window.setTimeout(resizeFullscreenContent, 100);
        window.setTimeout(resizeFullscreenContent, 350);
      }} catch (error) {{
        restoreFullscreenContent();
        setFrameFullscreenStyle(false);
        console.warn("Fullscreen unavailable:", error);
      }}
    }});

  document.addEventListener("fullscreenchange", function () {{
    const active = document.fullscreenElement === shell;
    setFrameFullscreenStyle(active);

    if (active) {{
      resizeFullscreenContent();
      window.setTimeout(resizeFullscreenContent, 100);
      window.setTimeout(resizeFullscreenContent, 350);
      window.setTimeout(resizeFullscreenContent, 600);
    }} else {{
      restoreFullscreenContent();
    }}
  }});

  window.addEventListener("resize", resizeFullscreenContent);

  document
    .getElementById("{safe_key}_excel")
    .addEventListener("click", function () {{
      if (!excelData) return;

      const binary = atob(excelData);
      const bytes = new Uint8Array(binary.length);

      for (let index = 0; index < binary.length; index += 1) {{
        bytes[index] = binary.charCodeAt(index);
      }}

      const blob = new Blob(
        [bytes],
        {{
          type:
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
        }}
      );

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");

      link.href = url;
      link.download = "{safe_key}.xlsx";

      document.body.appendChild(link);
      link.click();
      link.remove();

      URL.revokeObjectURL(url);
    }});

  document
    .getElementById("{safe_key}_png")
    .addEventListener("click", function () {{
      const widths = payload.columns.map(function (column, index) {{
        let longest = String(column).length;

        rows.forEach(function (row) {{
          longest = Math.max(
            longest,
            String(row.cells[index].text || "").length
          );
        }});

        return Math.min(
          Math.max(
            longest * 7 + 28,
            index === 0 ? 220 : 120
          ),
          420
        );
      }});

      const totalWidth = widths.reduce(
        (sum, value) => sum + value,
        0
      );

      const rowHeight = 42;
      const titleHeight = 64;
      const totalHeight =
        titleHeight + rowHeight * (rows.length + 1) + 12;

      const scale = 2;
      const canvas = document.createElement("canvas");

      canvas.width = totalWidth * scale;
      canvas.height = totalHeight * scale;

      const context = canvas.getContext("2d");

      context.scale(scale, scale);
      context.fillStyle = "#0B1220";
      context.fillRect(0, 0, totalWidth, totalHeight);

      context.fillStyle = "#DDF7FF";
      context.font = "bold 16px Segoe UI, Arial";
      context.fillText("{html.escape(title)}", 14, 25);

      context.fillStyle = "rgba(244,250,255,0.62)";
      context.font = "11px Segoe UI, Arial";
      context.fillText("{html.escape(subtitle)}", 14, 44);

      let x = 0;

      payload.columns.forEach(function (column, index) {{
        context.fillStyle = "#004F9F";
        context.fillRect(
          x,
          titleHeight,
          widths[index],
          rowHeight
        );

        context.fillStyle = "#FFFFFF";
        context.font = "bold 11px Segoe UI, Arial";
        context.fillText(
          column,
          x + 10,
          titleHeight + 26
        );

        x += widths[index];
      }});

      rows.forEach(function (row, rowIndex) {{
        const y =
          titleHeight
          + rowHeight
          + rowIndex * rowHeight;

        x = 0;

        row.cells.forEach(function (cell, columnIndex) {{
          context.fillStyle =
            rowIndex % 2 === 0
              ? "#111B2D"
              : "#162237";

          context.fillRect(
            x,
            y,
            widths[columnIndex],
            rowHeight
          );

          context.fillStyle =
            cell.className === "positive"
              ? "#33C481"
              : cell.className === "negative"
                ? "#FF6B6B"
                : "#F4FAFF";

          context.font =
            cell.className
              ? "bold 11px Segoe UI, Arial"
              : "11px Segoe UI, Arial";

          context.fillText(
            String(cell.text || "—"),
            x + 10,
            y + 26
          );

          x += widths[columnIndex];
        }});
      }});

      const link = document.createElement("a");

      link.download = "{safe_key}.png";
      link.href = canvas.toDataURL("image/png");

      document.body.appendChild(link);
      link.click();
      link.remove();
    }});

  render();
}})();
</script>
</body>
</html>"""

    components.html(
        component,
        height=component_height,
        scrolling=False,
    )


# =============================================================================
# CHART COMPONENT
# =============================================================================

def _figure_export_dataframe(
    figure: go.Figure,
) -> pd.DataFrame:
    """
    Extrait les données des traces Plotly pour l'export Excel.

    Les tableaux NumPy sont traités explicitement afin d'éviter :
    ValueError: The truth value of an array with more than one element
    is ambiguous.
    """
    rows: list[dict[str, Any]] = []

    for trace_index, trace in enumerate(figure.data):
        mode = str(
            getattr(trace, "mode", "") or ""
        ).lower()

        # Ignore les traces techniques utilisées uniquement
        # pour les labels de fin de courbe.
        if mode == "text":
            continue

        trace_name = str(
            getattr(trace, "name", None)
            or f"Series {trace_index + 1}"
        )

        raw_x = getattr(trace, "x", None)
        raw_y = getattr(trace, "y", None)

        # Ne pas utiliser `raw_x or []` ou `raw_y or []` :
        # ces objets peuvent être des numpy.ndarray.
        x_values = (
            list(raw_x)
            if raw_x is not None
            else []
        )

        y_values = (
            list(raw_y)
            if raw_y is not None
            else []
        )

        point_count = max(
            len(x_values),
            len(y_values),
        )

        for point_index in range(point_count):
            x_value = (
                x_values[point_index]
                if point_index < len(x_values)
                else None
            )

            y_value = (
                y_values[point_index]
                if point_index < len(y_values)
                else None
            )

            if isinstance(
                x_value,
                (
                    pd.Timestamp,
                    np.datetime64,
                ),
            ):
                x_value = pd.Timestamp(
                    x_value
                ).to_pydatetime()

            if isinstance(
                y_value,
                (
                    np.integer,
                    np.floating,
                ),
            ):
                y_value = float(y_value)

            rows.append(
                {
                    "Series": trace_name,
                    "X": x_value,
                    "Y": y_value,
                }
            )

    return pd.DataFrame(
        rows,
        columns=[
            "Series",
            "X",
            "Y",
        ],
    )

def _spread_label_positions(
    values: list[float],
) -> list[float]:
    """
    Évite la superposition des labels de fin de courbe.
    """
    if not values:
        return []

    finite_values = [
        value
        for value in values
        if np.isfinite(value)
    ]

    if not finite_values:
        return values

    minimum = min(finite_values)
    maximum = max(finite_values)

    gap = max(
        (maximum - minimum) * 0.045,
        0.05,
    )

    order = sorted(
        range(len(values)),
        key=lambda index: values[index],
    )

    output = list(values)

    for position in range(1, len(order)):
        current = order[position]
        previous = order[position - 1]

        output[current] = max(
            output[current],
            output[previous] + gap,
        )

    return output


def _apply_chart_layout(
    figure: go.Figure,
    *,
    height: int = 430,
    y_title: str = "",
    categorical_x: bool = False,
    has_end_labels: bool = False,
    legend_items: int = 0,
    percent_axis: bool = False,
) -> go.Figure:
    legend_rows = max(
        1,
        int(np.ceil(max(legend_items, 1) / 4)),
    )

    bottom_margin = (
        90
        + legend_rows * 28
    )

    figure.update_layout(
        template="plotly_dark",
        height=height,
        autosize=True,
        title=dict(text=""),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            family="Segoe UI, Inter, Arial, sans-serif",
            color="#F4FAFF",
            size=11,
        ),
        margin=dict(
            l=62,
            r=190 if has_end_labels else 50,
            t=28,
            b=bottom_margin,
        ),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            traceorder="normal",
            entrywidth=150,
            entrywidthmode="pixels",
            font=dict(
                size=10,
                color="#F4FAFF",
            ),
            bgcolor="rgba(0,0,0,0)",
        ),
        hovermode="x unified",
        hoverlabel=dict(
            bgcolor="#0B1220",
            bordercolor="#00A0E3",
            font=dict(
                color="#F4FAFF",
            ),
        ),
    )

    figure.update_xaxes(
        showgrid=not categorical_x,
        gridcolor=THEME["grid"],
        zeroline=False,
        linecolor="rgba(255,255,255,0.26)",
        tickfont=dict(
            color="#F4FAFF",
            size=10,
        ),
        automargin=True,
    )

    figure.update_yaxes(
        title=y_title,
        showgrid=True,
        gridcolor=THEME["grid"],
        zeroline=True,
        zerolinecolor="rgba(255,255,255,0.22)",
        linecolor="rgba(255,255,255,0.26)",
        tickfont=dict(
            color="#F4FAFF",
            size=10,
        ),
        automargin=True,
        tickformat=".1%" if percent_axis else None,
    )

    return figure


def _render_chart_component(
    figure: go.Figure,
    *,
    title: str,
    subtitle: str,
    key: str,
    height: int = 430,
) -> None:
    safe_key = _safe_id(key)

    display_figure = go.Figure(figure)
    display_figure.update_layout(
        title=dict(text=""),
        height=height,
        autosize=True,
    )

    plot_html = display_figure.to_html(
        full_html=False,
        include_plotlyjs=True,
        config={
            "displaylogo": False,
            "responsive": True,
            "displayModeBar": False,
        },
        div_id=f"{safe_key}_plot",
    )

    export_data = _figure_export_dataframe(figure)
    excel_data = _excel_base64(export_data, title)
    component_height = min(900, height + 60)

    component = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; }}
html, body {{
  width: 100%; height: 100%; margin: 0; padding: 0;
  overflow: hidden; background: transparent;
  color: #F4FAFF;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}
.chart-shell {{
  width: 100%; height: {height + 54}px; overflow: hidden;
  border: 1px solid rgba(0,160,227,0.24); border-radius: 16px;
  background: linear-gradient(180deg,rgba(11,17,30,0.99),rgba(8,13,24,0.97));
  box-shadow: 0 14px 38px rgba(0,0,0,0.28), inset 0 1px 0 rgba(255,255,255,0.04);
}}
.chart-toolbar {{
  height: 54px; padding: 8px 11px; display: flex; align-items: center;
  justify-content: space-between; gap: 10px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}
.chart-title {{ color: #DDF7FF; font-size: .92rem; font-weight: 850; line-height: 1.25; }}
.chart-subtitle {{ margin-top: 2px; color: rgba(244,250,255,0.56); font-size: .69rem; line-height: 1.25; }}
.chart-actions {{ display: flex; gap: 6px; }}
.chart-action {{
  width: 30px; height: 30px; display: inline-flex; align-items: center;
  justify-content: center; border: 1px solid rgba(56,194,255,0.58);
  border-radius: 8px; background: rgba(14,20,34,0.96); color: #F4FAFF; cursor: pointer;
}}
.chart-action:hover {{ border-color: #61D5F8; background: rgba(0,160,227,0.18); }}
.chart-content {{ width: 100%; height: calc(100% - 54px); overflow: hidden; }}
.chart-content .plotly-graph-div {{ width: 100% !important; height: 100% !important; }}
.chart-shell:fullscreen {{
  position: fixed; inset: 0; z-index: 2147483647;
  width: 100vw; height: 100vh; min-width: 100vw; min-height: 100vh;
  border: 0; border-radius: 0; background: linear-gradient(180deg,#0B1220,#111B2D);
}}
.chart-shell:fullscreen .chart-toolbar {{ height: 56px; padding: 10px 16px; }}
.chart-shell:fullscreen .chart-content {{ width: 100vw; height: calc(100vh - 56px); padding: 8px 12px 12px; }}
.chart-shell:fullscreen .chart-content .plotly-graph-div {{ width: 100% !important; height: 100% !important; }}
</style>
</head>
<body>
<div class="chart-shell" id="{safe_key}_shell">
  <div class="chart-toolbar">
    <div>
      <div class="chart-title">{html.escape(title)}</div>
      <div class="chart-subtitle">{html.escape(subtitle)}</div>
    </div>
    <div class="chart-actions">
      <button class="chart-action" id="{safe_key}_excel" title="Download Excel">📥</button>
      <button class="chart-action" id="{safe_key}_png" title="Download PNG">🖼</button>
      <button class="chart-action" id="{safe_key}_fullscreen" title="Fullscreen">⛶</button>
    </div>
  </div>
  <div class="chart-content" id="{safe_key}_content">{plot_html}</div>
</div>
<script>
(function () {{
  "use strict";
  const shell = document.getElementById("{safe_key}_shell");
  const plot = document.getElementById("{safe_key}_plot");
  const frameElement = window.frameElement;
  const originalFrameStyle = frameElement ? frameElement.getAttribute("style") || "" : "";
  const excelData = "{excel_data}";

  function resizePlot() {{
    if (!plot || !window.Plotly || !window.Plotly.Plots) return;

    const content = document.getElementById("{safe_key}_content");
    if (content) {{
      const availableHeight = Math.max(
        240,
        window.innerHeight - 72
      );
      content.style.height = document.fullscreenElement
        ? availableHeight + "px"
        : "calc(100% - 54px)";
    }}

    window.Plotly.Plots.resize(plot);
  }}

  const resizeObserver = typeof ResizeObserver === "function"
    ? new ResizeObserver(resizePlot)
    : null;

  if (resizeObserver) {{
    resizeObserver.observe(shell);
  }}

  function setFrameFullscreenStyle(active) {{
    if (!frameElement) return;
    if (active) {{
      frameElement.style.position = "fixed";
      frameElement.style.inset = "0";
      frameElement.style.width = "100vw";
      frameElement.style.height = "100vh";
      frameElement.style.minWidth = "100vw";
      frameElement.style.minHeight = "100vh";
      frameElement.style.maxWidth = "none";
      frameElement.style.maxHeight = "none";
      frameElement.style.zIndex = "2147483647";
      frameElement.style.border = "0";
      frameElement.style.margin = "0";
      frameElement.style.padding = "0";
      frameElement.style.background = "#0B1220";
    }} else if (originalFrameStyle) {{
      frameElement.setAttribute("style", originalFrameStyle);
    }} else {{
      frameElement.removeAttribute("style");
    }}
  }}

  function restoreChartLayout() {{
    shell.style.width = "";
    shell.style.height = "";
    shell.style.minHeight = "";

    const content = document.getElementById("{safe_key}_content");
    if (content) content.style.height = "calc(100% - 54px)";

    setFrameFullscreenStyle(false);
    window.setTimeout(resizePlot, 80);
  }}

  document.getElementById("{safe_key}_fullscreen").addEventListener("click", async function () {{
    try {{
      if (document.fullscreenElement) {{
        await document.exitFullscreen();
        return;
      }}

      await shell.requestFullscreen();
      shell.style.width = "100vw";
      shell.style.height = "100vh";
      shell.style.minHeight = "100vh";
      window.setTimeout(resizePlot, 80);
      window.setTimeout(resizePlot, 250);
      window.setTimeout(resizePlot, 600);
    }} catch (error) {{
      restoreChartLayout();
      console.warn("Fullscreen unavailable:", error);
    }}
  }});

  document.addEventListener("fullscreenchange", function () {{
    if (document.fullscreenElement !== shell) {{
      restoreChartLayout();
      return;
    }}

    setFrameFullscreenStyle(true);
    shell.style.width = "100vw";
    shell.style.height = "100vh";
    shell.style.minHeight = "100vh";
    window.setTimeout(resizePlot, 80);
    window.setTimeout(resizePlot, 250);
    window.setTimeout(resizePlot, 600);
  }});

  document.getElementById("{safe_key}_png").addEventListener("click", function () {{
    if (!plot || !window.Plotly) return;
    window.Plotly.downloadImage(plot, {{format: "png", filename: "{safe_key}", width: 1600, height: {height}, scale: 2}});
  }});

  document.getElementById("{safe_key}_excel").addEventListener("click", function () {{
    if (!excelData) return;
    const binary = atob(excelData);
    const bytes = new Uint8Array(binary.length);
    for (let index = 0; index < binary.length; index += 1) bytes[index] = binary.charCodeAt(index);
    const blob = new Blob([bytes], {{type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}});
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = "{safe_key}.xlsx";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }});

  window.addEventListener("resize", resizePlot);
  window.setTimeout(resizePlot, 120);
}})();
</script>
</body>
</html>"""

    components.html(
        component,
        height=component_height,
        scrolling=False,
    )


# =============================================================================
# CHART BUILDERS
# =============================================================================

def _line_chart(
    dataframe: pd.DataFrame,
    definitions: Sequence[SeriesDefinition],
    *,
    period: str,
    rebase: bool = False,
    performance_pct: bool = False,
    y_title: str = "",
    height: int = 430,
    value_suffix: str = "",
) -> go.Figure:
    figure = go.Figure()

    period_data = _filter_period(
        dataframe,
        period,
    )

    if period_data.empty:
        return _apply_chart_layout(
            figure,
            height=height,
            y_title=y_title,
            legend_items=0,
            percent_axis=performance_pct,
        )

    prepared_series: list[
        tuple[
            SeriesDefinition,
            pd.Series,
            str,
            float,
            pd.Timestamp,
        ]
    ] = []

    endpoint_values: list[float] = []

    for index, definition in enumerate(definitions):
        if definition.key not in period_data.columns:
            continue

        values = pd.to_numeric(
            period_data[definition.key],
            errors="coerce",
        ).astype(float)

        valid_values = values.dropna()

        if valid_values.empty:
            continue

        first_value = float(valid_values.iloc[0])

        if performance_pct:
            if first_value == 0:
                continue

            values = values / first_value - 1.0

        elif rebase:
            if first_value == 0:
                continue

            values = values / first_value * 100.0

        valid_mask = values.notna()

        if valid_mask.sum() < 2:
            continue

        valid_positions = np.flatnonzero(
            valid_mask.to_numpy()
        )

        last_position = int(valid_positions[-1])
        last_value = float(values.iloc[last_position])
        last_date = pd.Timestamp(
            period_data["Date"].iloc[last_position]
        )

        color = SERIES_COLORS[
            index % len(SERIES_COLORS)
        ]

        endpoint_values.append(last_value)

        prepared_series.append(
            (
                definition,
                values,
                color,
                last_value,
                last_date,
            )
        )

    annotation_offsets = _annotation_pixel_offsets(
        endpoint_values,
        minimum_gap_px=22,
    )

    for index, (
        definition,
        values,
        color,
        last_value,
        last_date,
    ) in enumerate(prepared_series):
        figure.add_trace(
            go.Scatter(
                x=period_data["Date"],
                y=values,
                mode="lines",
                name=definition.label,
                legendgroup=definition.label,
                line=dict(
                    width=2.35,
                    color=color,
                ),
                connectgaps=False,
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>"
                    "%{fullData.name}: %{y:.2f}"
                    "<extra></extra>"
                ),
            )
        )

        figure.add_trace(
            go.Scatter(
                x=[last_date],
                y=[last_value],
                mode="markers",
                name=definition.label,
                legendgroup=definition.label,
                showlegend=False,
                marker=dict(
                    size=7,
                    color=color,
                    line=dict(
                        width=1,
                        color="#0B1220",
                    ),
                ),
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>"
                    f"{html.escape(definition.label)}: "
                    "%{y:.2f}<extra></extra>"
                ),
            )
        )

        if performance_pct:
            label_value = f"{last_value:+.1%}"
        elif rebase:
            label_value = f"{last_value:.1f}"
        else:
            label_value = f"{last_value:.2f}{value_suffix}"

        figure.add_annotation(
            x=last_date,
            y=last_value,
            text=label_value,
            showarrow=True,
            arrowhead=0,
            ax=62,
            ay=annotation_offsets[index],
            arrowcolor=color,
            font=dict(
                color=color,
                size=10,
            ),
            bgcolor="rgba(11,18,32,0.94)",
            bordercolor=color,
            borderwidth=1,
            borderpad=3,
            xanchor="left",
        )

    return _apply_chart_layout(
        figure,
        height=height,
        y_title=y_title,
        has_end_labels=bool(prepared_series),
        legend_items=len(prepared_series),
        percent_axis=performance_pct,
    )

def _annotation_pixel_offsets(
    values: Sequence[float],
    *,
    minimum_gap_px: int = 20,
) -> list[int]:
    """
    Répartit verticalement les labels de fin de courbe en pixels.

    Les valeurs réelles restent inchangées. Seule la position visuelle
    des annotations est décalée.
    """
    if not values:
        return []

    output = [0] * len(values)

    valid_indexes = [
        index
        for index, value in enumerate(values)
        if pd.notna(value) and np.isfinite(float(value))
    ]

    if len(valid_indexes) <= 1:
        return output

    ordered_indexes = sorted(
        valid_indexes,
        key=lambda index: float(values[index]),
    )

    center = (len(ordered_indexes) - 1) / 2

    for rank, source_index in enumerate(ordered_indexes):
        output[source_index] = int(
            (center - rank) * minimum_gap_px
        )

    return output

def _latest_bar_chart(
    dataframe: pd.DataFrame,
    definitions: Sequence[SeriesDefinition],
    *,
    y_title: str,
    height: int = 430,
) -> go.Figure:
    rows: list[tuple[str, float]] = []

    for definition in definitions:
        value = _latest_value(
            dataframe,
            definition.key,
        )

        if pd.notna(value):
            rows.append(
                (
                    definition.label,
                    float(value),
                )
            )

    rows.sort(
        key=lambda item: item[1],
    )

    figure = go.Figure()

    if not rows:
        return _apply_chart_layout(
            figure,
            height=height,
            y_title=y_title,
            legend_items=0,
        )

    labels = [item[0] for item in rows]
    values = [item[1] for item in rows]

    figure.add_trace(
        go.Bar(
            x=values,
            y=labels,
            orientation="h",
            marker=dict(
                color=[
                    SERIES_COLORS[
                        index % len(SERIES_COLORS)
                    ]
                    for index in range(len(rows))
                ]
            ),
            text=[
                f"{value:.2f}"
                for value in values
            ],
            texttemplate="%{text}",
            textposition="outside",
            textfont=dict(
                color="#F4FAFF",
                size=11,
            ),
            cliponaxis=False,
            hovertemplate=(
                "%{y}<br>%{x:.2f}"
                "<extra></extra>"
            ),
        )
    )

    figure.update_layout(
        showlegend=False,
        margin=dict(
            l=40,
            r=100,
            t=25,
            b=60,
        ),
    )

    return _apply_chart_layout(
        figure,
        height=height,
        y_title=y_title,
        legend_items=0,
    )

def _wrap_axis_label(
    value: str,
    max_chars: int = 16,
) -> str:
    words = str(value).split()

    lines: list[str] = []
    current = ""

    for word in words:
        candidate = (
            f"{current} {word}".strip()
            if current
            else word
        )

        if len(candidate) <= max_chars:
            current = candidate
        else:
            if current:
                lines.append(current)

            current = word

    if current:
        lines.append(current)

    return "<br>".join(lines[:3])

def _grouped_return_chart(
    dataframe: pd.DataFrame,
    definitions: Sequence[SeriesDefinition],
) -> go.Figure:
    figure = go.Figure()

    if dataframe.empty:
        return _apply_chart_layout(
            figure,
            height=520,
            y_title="Performance",
            categorical_x=True,
            legend_items=0,
            percent_axis=True,
        )

    latest_date = pd.Timestamp(
        dataframe["Date"].max()
    )

    current_year = latest_date.year
    previous_year = current_year - 1

    labels: list[str] = []
    ytd_values: list[float] = []
    previous_values: list[float] = []

    for definition in definitions:
        current_change = _period_change(
            dataframe,
            definition,
            "YTD",
        )

        previous_change = _change_between(
            dataframe,
            definition,
            pd.Timestamp(
                year=previous_year - 1,
                month=12,
                day=31,
            ),
            pd.Timestamp(
                year=previous_year,
                month=12,
                day=31,
            ),
        )

        if (
            pd.isna(current_change)
            and pd.isna(previous_change)
        ):
            continue

        labels.append(
            _wrap_axis_label(
                definition.label,
                max_chars=16,
            )
        )

        ytd_values.append(current_change)
        previous_values.append(previous_change)

    figure.add_trace(
        go.Bar(
            x=labels,
            y=ytd_values,
            name=f"YTD {current_year}",
            marker_color=THEME["accent"],
            text=[
                f"{value:+.1%}"
                if pd.notna(value)
                else ""
                for value in ytd_values
            ],
            texttemplate="%{text}",
            textposition="outside",
            textfont=dict(
                color=THEME["accent"],
                size=10,
            ),
            cliponaxis=False,
            hovertemplate=(
                "%{x}<br>YTD: %{y:.2%}"
                "<extra></extra>"
            ),
        )
    )

    figure.add_trace(
        go.Bar(
            x=labels,
            y=previous_values,
            name=str(previous_year),
            marker_color=THEME["primary_dark"],
            text=[
                f"{value:+.1%}"
                if pd.notna(value)
                else ""
                for value in previous_values
            ],
            texttemplate="%{text}",
            textposition="outside",
            textfont=dict(
                color=THEME["secondary"],
                size=10,
            ),
            cliponaxis=False,
            hovertemplate=(
                "%{x}<br>"
                f"{previous_year}: "
                "%{y:.2%}<extra></extra>"
            ),
        )
    )

    figure.update_layout(
        barmode="group",
        bargap=0.34,
        bargroupgap=0.10,
        uniformtext_minsize=8,
        uniformtext_mode="show",
    )

    figure.update_xaxes(
        tickangle=0,
        automargin=True,
    )

    return _apply_chart_layout(
        figure,
        height=520,
        y_title="Performance",
        categorical_x=True,
        legend_items=2,
        percent_axis=True,
    )


# =============================================================================
# SNAPSHOT DATA
# =============================================================================

def _snapshot_dataframe(
    dataframe: pd.DataFrame,
    definitions: Sequence[SeriesDefinition],
    *,
    periods: Sequence[str],
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []

    for definition in definitions:
        if definition.key not in dataframe.columns:
            continue

        latest = _latest_value(
            dataframe,
            definition.key,
        )

        row: dict[str, Any] = {
            "Series": definition.label,
            "Metric": definition.metric,
            "Latest": _format_level(
                latest,
                definition.metric,
            ),
        }

        for period in periods:
            row[period] = _format_change(
                _period_change(
                    dataframe,
                    definition,
                    period,
                ),
                definition.metric,
            )

        rows.append(row)

    return pd.DataFrame(rows)


def _sovereign_snapshot_dataframe(
    workbook: dict[str, pd.DataFrame],
    variation_period: str,
) -> pd.DataFrame:
    definitions: list[
        tuple[str, str, SeriesDefinition]
    ] = []

    for country, curve in SOVEREIGN_COUNTRIES.items():
        for tenor, series_name in curve.items():
            definition = _find_definition(
                workbook,
                series_name,
                "Taux (%)",
                ["Sovereign"],
            )

            if definition is not None:
                definitions.append(
                    (
                        country,
                        tenor,
                        definition,
                    )
                )

    frame = _build_series_frame(
        workbook,
        [
            definition
            for _, _, definition in definitions
        ],
    )

    rows: list[dict[str, Any]] = []

    for country, curve in SOVEREIGN_COUNTRIES.items():
        row: dict[str, Any] = {
            "Country": country,
        }

        for tenor in SOVEREIGN_TENORS:
            definition = next(
                (
                    item_definition
                    for (
                        item_country,
                        item_tenor,
                        item_definition,
                    ) in definitions
                    if (
                        item_country == country
                        and item_tenor == tenor
                    )
                ),
                None,
            )

            if definition is None:
                row[tenor] = "—"
                row[f"Δ {tenor}"] = "—"
                continue

            level = _latest_value(
                frame,
                definition.key,
            )

            variation = _period_change(
                frame,
                definition,
                variation_period,
            )

            row[tenor] = (
                f"{level:.2f}%"
                if pd.notna(level)
                else "—"
            )

            row[f"Δ {tenor}"] = (
                f"{variation:+.1f} bp"
                if pd.notna(variation)
                else "—"
            )

        rows.append(row)

    return pd.DataFrame(rows)


# =============================================================================
# SOVEREIGN FRAGMENTS
# =============================================================================

@isolated_fragment
def _sovereign_snapshot_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Variation",
        key="md_v2_sovereign_snapshot_period",
        default="1W",
        options=CHANGE_PERIOD_OPTIONS,
    )

    snapshot = _sovereign_snapshot_dataframe(
        workbook,
        period,
    )

    _render_html_table(
        snapshot,
        title="Sovereign yields snapshot",
        subtitle=(
            f"Latest yields and {period} changes in basis points. "
            "Green = higher yield, red = lower yield."
        ),
        key="md_v2_sovereign_snapshot",
    )


@isolated_fragment
def _sovereign_tenor_chart_fragment(
    workbook: dict[str, pd.DataFrame],
    tenor: str,
) -> None:
    period = _period_selector(
        f"{tenor} chart period",
        key=f"md_v2_sovereign_{tenor}_period",
        default="5Y",
    )

    countries = st.multiselect(
        f"{tenor} countries",
        options=list(
            SOVEREIGN_COUNTRIES.keys()
        ),
        default=[
            country
            for country in [
                "France",
                "Germany",
                "Italy",
                "Spain",
                "United Kingdom",
            ]
            if tenor
            in SOVEREIGN_COUNTRIES.get(
                country,
                {},
            )
        ],
        key=f"md_v2_sovereign_{tenor}_countries",
    )

    definitions: list[SeriesDefinition] = []

    for country in countries:
        series_name = (
            SOVEREIGN_COUNTRIES
            .get(country, {})
            .get(tenor)
        )

        if not series_name:
            continue

        definition = _find_definition(
            workbook,
            series_name,
            "Taux (%)",
            ["Sovereign"],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="Yield (%)",
            height=430,
            value_suffix="%",
        ),
        title=f"Sovereign {tenor}",
        subtitle=(
            f"{period} history · values at the end of each curve"
        ),
        key=f"md_v2_sovereign_{tenor}_{period}",
        height=430,
    )


@isolated_fragment
def _sovereign_slope_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Slope period",
        key="md_v2_slope_period",
        default="10Y",
    )

    countries = st.multiselect(
        "Slope countries",
        options=list(
            SOVEREIGN_COUNTRIES.keys()
        ),
        default=[
            "France",
            "Germany",
            "Italy",
            "Spain",
        ],
        key="md_v2_slope_countries",
    )

    long_tenor = st.selectbox(
        "Long maturity",
        options=["10Y", "15Y", "30Y"],
        index=0,
        key="md_v2_slope_long_tenor",
    )

    frame, definitions = (
        _build_sovereign_slope_data(
            workbook,
            countries,
            long_tenor=long_tenor,
            short_tenor="2Y",
        )
    )

    if frame.empty or not definitions:
        st.info(
            "No compatible 2Y/long-maturity sovereign series "
            "were found in the Sovereign worksheet."
        )
        return

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title=f"{long_tenor} - 2Y (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title=f"Sovereign curve slope {long_tenor} - 2Y",
        subtitle=(
            f"Calculated directly from Sovereign worksheet yields · "
            f"{period} history"
        ),
        key=(
            f"md_v2_slope_{long_tenor}_{period}"
        ),
        height=430,
    )


@isolated_fragment
def _sovereign_curve_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    control_1, control_2 = st.columns(
        2,
        gap="small",
    )

    with control_1:
        country = st.selectbox(
            "Curve country",
            options=list(
                SOVEREIGN_COUNTRIES.keys()
            ),
            key="md_v2_curve_country",
        )

    with control_2:
        comparison = _period_selector(
            "Comparison",
            key="md_v2_curve_comparison",
            default="1M",
            options=COMPARISON_OPTIONS,
        )

    labelled_definitions: list[
        tuple[str, SeriesDefinition]
    ] = []

    # Money-market points only for European curves.
    if country in {
        "France",
        "Germany",
        "Italy",
        "Spain",
        "Portugal",
    }:
        for label, name in [
            ("€STR", "€STR"),
            ("Euribor 3M", "Euribor 3M"),
        ]:
            definition = _find_definition(
                workbook,
                name,
                "Close / TR",
                ["Money Market"],
            )

            if definition is not None:
                labelled_definitions.append(
                    (
                        label,
                        definition,
                    )
                )

    for tenor in SOVEREIGN_TENORS:
        series_name = (
            SOVEREIGN_COUNTRIES
            .get(country, {})
            .get(tenor)
        )

        if not series_name:
            continue

        definition = _find_definition(
            workbook,
            series_name,
            "Taux (%)",
            ["Sovereign"],
        )

        if definition is not None:
            labelled_definitions.append(
                (
                    tenor,
                    definition,
                )
            )

    definitions = [
        definition
        for _, definition in labelled_definitions
    ]

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    figure = go.Figure()

    if not frame.empty:
        latest_date = pd.Timestamp(
            frame["Date"].max()
        )

        reference_target = _comparison_date(
            latest_date,
            comparison,
        )

        x_labels: list[str] = []
        latest_values: list[float] = []
        reference_values: list[float] = []

        for label, definition in labelled_definitions:
            x_labels.append(label)

            latest_values.append(
                _value_on_or_before(
                    frame,
                    definition.key,
                    latest_date,
                )
            )

            reference_values.append(
                _value_on_or_before(
                    frame,
                    definition.key,
                    reference_target,
                )
            )

        figure.add_trace(
            go.Scatter(
                x=x_labels,
                y=latest_values,
                mode="lines+markers+text",
                text=[
                    (
                        f"{value:.2f}"
                        if pd.notna(value)
                        else ""
                    )
                    for value in latest_values
                ],
                textposition="top center",
                textfont=dict(
                    color=THEME["secondary"],
                    size=10,
                ),
                name=f"{latest_date:%d/%m/%Y}",
                line=dict(
                    width=3,
                    color=THEME["secondary"],
                ),
                marker=dict(size=7),
            )
        )

        figure.add_trace(
            go.Scatter(
                x=x_labels,
                y=reference_values,
                mode="lines+markers+text",
                text=[
                    (
                        f"{value:.2f}"
                        if pd.notna(value)
                        else ""
                    )
                    for value in reference_values
                ],
                textposition="bottom center",
                textfont=dict(
                    color=THEME["primary"],
                    size=10,
                ),
                name=f"{comparison} comparison",
                line=dict(
                    width=3,
                    color=THEME["primary"],
                ),
                marker=dict(size=7),
            )
        )

    _apply_chart_layout(
        figure,
        height=430,
        y_title="Yield / rate (%)",
        categorical_x=True,
    )

    _render_chart_component(
        figure,
        title=f"{country} yield curve",
        subtitle=(
            f"Current curve versus {comparison} reference date"
        ),
        key=f"md_v2_curve_{country}_{comparison}",
        height=430,
    )


@isolated_fragment
def _central_bank_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    definitions = _definitions_for_names(
        workbook,
        CENTRAL_BANK_SERIES,
        metric="Close / TR",
        sheets=["Money Market"],
    )

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    if frame.empty:
        st.info(
            "No central-bank or money-market series available."
        )
        return

    table_period = _period_selector(
        "Table variation",
        key="md_v2_central_table_period",
        default="YTD",
        options=[
            "1M",
            "3M",
            "6M",
            "YTD",
            "1Y",
        ],
    )

    snapshot = _snapshot_dataframe(
        frame,
        definitions,
        periods=[table_period],
    )

    _render_html_table(
        snapshot,
        title="Central-bank and reference rates",
        subtitle=(
            f"Latest levels and {table_period} variation. "
            "The 1D and 1W columns are not displayed."
        ),
        key="md_v2_central_snapshot",
    )

    chart_period = _period_selector(
        "Chart period",
        key="md_v2_central_chart_period",
        default="5Y",
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=chart_period,
            y_title="Rate (%)",
            height=430,
            value_suffix="%",
        ),
        title="Central-bank and money-market rates",
        subtitle=(
            f"{chart_period} historical evolution"
        ),
        key=f"md_v2_central_chart_{chart_period}",
        height=430,
    )


@isolated_fragment
def _sovereign_spread_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    control_1, control_2 = st.columns(
        2,
        gap="small",
    )

    with control_1:
        tenor = st.selectbox(
            "Spread tenor",
            options=[
                tenor_name
                for tenor_name in SOVEREIGN_TENORS
                if tenor_name
                in SOVEREIGN_COUNTRIES["Germany"]
            ],
            index=2,
            key="md_v2_spread_tenor",
        )

    with control_2:
        period = _period_selector(
            "Spread period",
            key="md_v2_spread_period",
            default="YTD",
        )

    countries = st.multiselect(
        "Countries versus Germany",
        options=[
            "France",
            "Italy",
            "Spain",
            "Portugal",
        ],
        default=[
            "France",
            "Italy",
            "Spain",
            "Portugal",
        ],
        key="md_v2_spread_countries",
    )

    frame, definitions = (
        _build_spread_vs_germany_data(
            workbook,
            countries,
            tenor,
        )
    )

    if frame.empty or not definitions:
        st.info(
            "No compatible sovereign series were found for this tenor. "
            "The spread requires both the selected country yield "
            "and the corresponding German yield."
        )
        return

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="Spread versus Germany (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title=f"Sovereign {tenor} spread versus Germany",
        subtitle=(
            f"Calculated directly from Sovereign worksheet yields · "
            f"{period} history"
        ),
        key=f"md_v2_spread_{tenor}_{period}",
        height=430,
    )


def _render_sovereign_tab(
    workbook: dict[str, pd.DataFrame],
) -> None:
    if workbook.get(
        "Sovereign",
        pd.DataFrame(),
    ).empty:
        st.warning(
            "No Sovereign data available."
        )
        return

    _render_section_title(
        "Sovereign yields snapshot"
    )
    _sovereign_snapshot_fragment(
        workbook
    )

    _render_section_title(
        "Govies yields close-up — 5Y"
    )
    _sovereign_tenor_chart_fragment(
        workbook,
        "5Y",
    )

    _render_section_title(
        "Govies yields close-up — 10Y"
    )
    _sovereign_tenor_chart_fragment(
        workbook,
        "10Y",
    )

    _render_section_title(
        "Sovereign curve slope"
    )
    _sovereign_slope_fragment(
        workbook
    )

    _render_section_title(
        "Sovereign curve comparison"
    )
    _sovereign_curve_fragment(
        workbook
    )

    _render_section_title(
        "Central-bank and money-market rates"
    )
    _central_bank_fragment(
        workbook
    )

    _render_section_title(
        "Sovereign spread versus Germany"
    )
    _sovereign_spread_fragment(
        workbook
    )


# =============================================================================
# CREDIT IG FRAGMENTS
# =============================================================================

@isolated_fragment
def _credit_ig_snapshot_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Snapshot variation",
        key="md_v2_ig_snapshot_period",
        default="1W",
        options=CHANGE_PERIOD_OPTIONS,
    )

    definitions: list[SeriesDefinition] = []

    for name in [
        "Euro Corporate",
        "Euro Financial",
        "Euro Non-Financial",
        "US Corporate IG",
        "US Corporate Yankees",
        "Global Corporate",
    ]:
        sheets = (
            ["Euro IG"]
            if name.startswith("Euro")
            else ["US & Global Credit"]
        )

        for metric in [
            "OAS (bp)",
            "Yield (%)",
            "Total Return",
        ]:
            definition = _find_definition(
                workbook,
                name,
                metric,
                sheets,
            )

            if definition is not None:
                definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    snapshot = _snapshot_dataframe(
        frame,
        definitions,
        periods=[period],
    )

    _render_html_table(
        snapshot,
        title="Credit IG snapshot",
        subtitle=f"Latest values and {period} variation.",
        key="md_v2_ig_snapshot",
    )


@isolated_fragment
def _swap_spread_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Swap spread period",
        key="md_v2_swap_period",
        default="10Y",
    )

    definitions = _definitions_for_names(
        workbook,
        SWAP_SPREAD_SERIES,
        metric="Close / TR",
        sheets=["Money Market"],
    )

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="Swap spread (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title="EUR swap spreads",
        subtitle=(
            f"{period} history · end values displayed"
        ),
        key=f"md_v2_swap_{period}",
        height=430,
    )


@isolated_fragment
def _credit_spread_group_fragment(
    workbook: dict[str, pd.DataFrame],
    *,
    title: str,
    names: Sequence[str],
    key_prefix: str,
    default_period: str = "10Y",
) -> None:
    period = _period_selector(
        f"{title} period",
        key=f"{key_prefix}_period",
        default=default_period,
    )

    definitions: list[SeriesDefinition] = []

    for name in names:
        sheet = (
            "Euro HY"
            if name == "Global Hybrid Non-Financials"
            else "Euro IG"
        )

        definition = _find_definition(
            workbook,
            name,
            "OAS (bp)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="OAS (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title=title,
        subtitle=(
            f"{period} history · end values displayed"
        ),
        key=f"{key_prefix}_{period}",
        height=430,
    )


@isolated_fragment
def _credit_ig_yields_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Credit IG yield period",
        key="md_v2_ig_yield_period",
        default="5Y",
    )

    names = [
        "Euro Corporate",
        "Euro Financial",
        "Euro Non-Financial",
        "Global Corporate",
        "US Corporate IG",
        "US Corporate Yankees",
    ]

    definitions: list[SeriesDefinition] = []

    for name in names:
        sheet = (
            "Euro IG"
            if name.startswith("Euro")
            else "US & Global Credit"
        )

        definition = _find_definition(
            workbook,
            name,
            "Yield (%)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="Yield (%)",
            height=430,
            value_suffix="%",
        ),
        title="Credit IG yields",
        subtitle=(
            f"{period} history · end values displayed"
        ),
        key=f"md_v2_ig_yields_{period}",
        height=430,
    )


@isolated_fragment
def _credit_ig_latest_yield_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    names = [
        "Euro Corporate",
        "Euro Financial",
        "Euro Non-Financial",
        "Euro Corp AAA",
        "Euro Corp AA",
        "Euro Corp A",
        "Euro Corp BBB",
        "US Corporate IG",
        "US Corporate Yankees",
        "Global Corporate",
    ]

    definitions: list[SeriesDefinition] = []

    for name in names:
        sheet = (
            "Euro IG"
            if name.startswith("Euro")
            else "US & Global Credit"
        )

        definition = _find_definition(
            workbook,
            name,
            "Yield (%)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _latest_bar_chart(
            frame,
            definitions,
            y_title="Yield (%)",
            height=430,
        ),
        title="Yield to worst across the IG universe",
        subtitle="Latest available yield",
        key="md_v2_ig_latest_yield",
        height=430,
    )


@isolated_fragment
def _credit_ig_total_return_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Credit IG total-return period",
        key="md_v2_ig_return_period",
        default="5Y",
    )

    names = [
        "Euro Corporate",
        "Euro Financial",
        "Euro Non-Financial",
        "US Corporate IG",
        "US Corporate Yankees",
        "Global Corporate",
    ]

    definitions: list[SeriesDefinition] = []

    for name in names:
        sheet = (
            "Euro IG"
            if name.startswith("Euro")
            else "US & Global Credit"
        )

        definition = _find_definition(
            workbook,
            name,
            "Total Return",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            performance_pct=True,
            y_title="Performance",
            height=430,
        ),
        title="Credit IG total return",
        subtitle=(
            f"{period} history · performance shown in %"
        ),
        key=f"md_v2_ig_return_{period}",
        height=430,
    )


def _render_credit_ig_tab(
    workbook: dict[str, pd.DataFrame],
) -> None:
    _render_section_title(
        "Credit IG snapshot"
    )
    _credit_ig_snapshot_fragment(
        workbook
    )

    _render_section_title(
        "Swap spreads"
    )
    _swap_spread_fragment(
        workbook
    )

    _render_section_title(
        "Euro credit spreads — subordinated versus senior"
    )
    _credit_spread_group_fragment(
        workbook,
        title="Euro credit spreads — subordinated versus senior",
        names=IG_SUBORDINATED_SERIES,
        key_prefix="md_v2_ig_subordinated",
    )

    _render_section_title(
        "Euro credit spreads — sector"
    )
    _credit_spread_group_fragment(
        workbook,
        title="Euro credit spreads — sector",
        names=IG_SECTOR_SERIES,
        key_prefix="md_v2_ig_sector",
    )

    _render_section_title(
        "Euro credit spreads — rating"
    )
    _credit_spread_group_fragment(
        workbook,
        title="Euro credit spreads — rating",
        names=IG_RATING_SERIES,
        key_prefix="md_v2_ig_rating",
    )

    _render_section_title(
        "Euro IG spreads — maturity"
    )
    _credit_spread_group_fragment(
        workbook,
        title="Euro IG spreads — maturity",
        names=IG_MATURITY_SERIES,
        key_prefix="md_v2_ig_maturity",
        default_period="5Y",
    )

    _render_section_title(
        "Credit IG yields"
    )
    _credit_ig_yields_fragment(
        workbook
    )

    _render_section_title(
        "Yield to worst across the IG universe"
    )
    _credit_ig_latest_yield_fragment(
        workbook
    )

    _render_section_title(
        "Credit IG total return"
    )
    _credit_ig_total_return_fragment(
        workbook
    )


# =============================================================================
# CREDIT HY FRAGMENTS
# =============================================================================

@isolated_fragment
def _credit_hy_snapshot_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Snapshot variation",
        key="md_v2_hy_snapshot_period",
        default="1W",
        options=CHANGE_PERIOD_OPTIONS,
    )

    definitions: list[SeriesDefinition] = []

    for name in [
        "European Currency HY",
        "Euro HY Constrained",
        "Euro HY BB",
        "Euro HY Single-B",
        "Euro HY CCC & Lower",
        "Euro HY Short Term",
        "US Cash Pay High Yield",
        "Global Hybrid Non-Financials",
    ]:
        sheet = (
            "US & Global Credit"
            if name == "US Cash Pay High Yield"
            else "Euro HY"
        )

        for metric in [
            "OAS (bp)",
            "Yield (%)",
            "Total Return",
        ]:
            definition = _find_definition(
                workbook,
                name,
                metric,
                [sheet],
            )

            if definition is not None:
                definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    snapshot = _snapshot_dataframe(
        frame,
        definitions,
        periods=[period],
    )

    _render_html_table(
        snapshot,
        title="Credit HY snapshot",
        subtitle=f"Latest values and {period} variation.",
        key="md_v2_hy_snapshot",
    )


@isolated_fragment
def _credit_hy_spread_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "High-yield spread period",
        key="md_v2_hy_spread_period",
        default="10Y",
    )

    definitions: list[SeriesDefinition] = []

    for name in HY_SPREAD_SERIES:
        sheet = (
            "US & Global Credit"
            if name == "US Cash Pay High Yield"
            else "Euro HY"
        )

        definition = _find_definition(
            workbook,
            name,
            "OAS (bp)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="OAS (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title="Euro and US high-yield spreads",
        subtitle=(
            f"{period} history · end values displayed"
        ),
        key=f"md_v2_hy_spread_{period}",
        height=430,
    )


@isolated_fragment
def _credit_hy_yield_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "High-yield period",
        key="md_v2_hy_yield_period",
        default="5Y",
    )

    definitions: list[SeriesDefinition] = []

    for name in HY_YIELD_SERIES:
        sheet = (
            "US & Global Credit"
            if name == "US Cash Pay High Yield"
            else "Euro HY"
        )

        definition = _find_definition(
            workbook,
            name,
            "Yield (%)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="Yield (%)",
            height=430,
            value_suffix="%",
        ),
        title="High-yield yields",
        subtitle=(
            f"{period} history · end values displayed"
        ),
        key=f"md_v2_hy_yield_{period}",
        height=430,
    )


@isolated_fragment
def _credit_hy_latest_yield_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    definitions: list[SeriesDefinition] = []

    for name in HY_YIELD_SERIES:
        sheet = (
            "US & Global Credit"
            if name == "US Cash Pay High Yield"
            else "Euro HY"
        )

        definition = _find_definition(
            workbook,
            name,
            "Yield (%)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _latest_bar_chart(
            frame,
            definitions,
            y_title="Yield (%)",
            height=430,
        ),
        title="Yield to worst across the HY universe",
        subtitle="Latest available yield",
        key="md_v2_hy_latest_yield",
        height=430,
    )


@isolated_fragment
def _ig_hy_comparison_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "IG / HY comparison period",
        key="md_v2_ig_hy_period",
        default="10Y",
    )

    definitions: list[SeriesDefinition] = []

    for sheet, name in [
        ("Euro IG", "Euro Corporate"),
        ("Euro HY", "European Currency HY"),
        ("US & Global Credit", "US Corporate IG"),
        ("US & Global Credit", "US Cash Pay High Yield"),
    ]:
        definition = _find_definition(
            workbook,
            name,
            "OAS (bp)",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="OAS (bp)",
            height=430,
            value_suffix=" bp",
        ),
        title="Investment Grade versus High Yield spreads",
        subtitle=f"{period} history",
        key=f"md_v2_ig_hy_{period}",
        height=430,
    )


@isolated_fragment
def _credit_hy_return_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "High-yield total-return period",
        key="md_v2_hy_return_period",
        default="5Y",
    )

    definitions: list[SeriesDefinition] = []

    for name in [
        "Global Hybrid Non-Financials",
        "European Currency HY",
        "Euro HY Constrained",
        "Euro HY BB",
        "Euro HY Single-B",
        "Euro HY CCC & Lower",
        "Euro HY Short Term",
        "Global HY Segment",
        "US Cash Pay High Yield",
    ]:
        sheet = (
            "US & Global Credit"
            if name == "US Cash Pay High Yield"
            else "Euro HY"
        )

        definition = _find_definition(
            workbook,
            name,
            "Total Return",
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            performance_pct=True,
            y_title="Performance",
            height=430,
        ),
        title="High-yield total return indexes",
        subtitle=(
            f"{period} history · performance shown in %"
        ),
        key=f"md_v2_hy_return_{period}",
        height=430,
    )


def _render_credit_hy_tab(
    workbook: dict[str, pd.DataFrame],
) -> None:
    _render_section_title(
        "Credit HY snapshot"
    )
    _credit_hy_snapshot_fragment(
        workbook
    )

    _render_section_title(
        "High-yield credit spreads"
    )
    _credit_hy_spread_fragment(
        workbook
    )

    _render_section_title(
        "High-yield yields"
    )
    _credit_hy_yield_fragment(
        workbook
    )

    _render_section_title(
        "Yield to worst across the HY universe"
    )
    _credit_hy_latest_yield_fragment(
        workbook
    )

    _render_section_title(
        "Investment Grade versus High Yield"
    )
    _ig_hy_comparison_fragment(
        workbook
    )

    _render_section_title(
        "High-yield total return"
    )
    _credit_hy_return_fragment(
        workbook
    )


# =============================================================================
# FX FRAGMENTS
# =============================================================================

@isolated_fragment
def _fx_snapshot_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Snapshot variation",
        key="md_v2_fx_snapshot_period",
        default="YTD",
        options=CHANGE_PERIOD_OPTIONS,
    )

    definitions = _definitions_for_names(
        workbook,
        FX_SERIES,
        metric="Close / TR",
        sheets=["FX"],
    )

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    snapshot = _snapshot_dataframe(
        frame,
        definitions,
        periods=[period],
    )

    _render_html_table(
        snapshot,
        title="FX snapshot",
        subtitle=f"Latest values and {period} variation.",
        key="md_v2_fx_snapshot",
    )


@isolated_fragment
def _fx_history_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    definitions = _definitions_for_names(
        workbook,
        FX_SERIES,
        metric="Close / TR",
        sheets=["FX"],
    )

    available_names = [
        definition.name
        for definition in definitions
    ]

    default_names = [
        name
        for name in FX_DEFAULT_SERIES
        if name in available_names
    ]

    period = _period_selector(
        "FX chart period",
        key="md_v2_fx_period",
        default="5Y",
        options=PERIOD_OPTIONS,
    )

    selected_names = st.multiselect(
        "FX series",
        options=available_names,
        default=default_names,
        key="md_v2_fx_selected",
    )

    selected_definitions = [
        definition
        for definition in definitions
        if definition.name in selected_names
    ]

    frame = _build_series_frame(
        workbook,
        selected_definitions,
    )

    _render_chart_component(
        _line_chart(
            frame,
            selected_definitions,
            period=period,
            performance_pct=True,
            y_title="Historical change",
            height=440,
        ),
        title="FX historical percentage change",
        subtitle=(
            f"{period} change from the first available observation"
        ),
        key=f"md_v2_fx_history_{period}",
        height=440,
    )


@isolated_fragment
def _fx_forward_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Forward premium period",
        key="md_v2_fx_forward_period",
        default="3Y",
    )

    pairs = [
        (
            "EUR/USD",
            "EUR/USD Spot",
            "EUR/USD Forward 12M",
        ),
        (
            "EUR/JPY",
            "EUR/JPY Spot",
            "EUR/JPY Forward 12M",
        ),
        (
            "EUR/CHF",
            "EUR/CHF Spot",
            "EUR/CHF Forward 12M",
        ),
    ]

    output: pd.DataFrame | None = None
    definitions: list[SeriesDefinition] = []

    for pair_label, spot_name, forward_name in pairs:
        spot_definition = _find_definition(
            workbook,
            spot_name,
            "Close / TR",
            ["FX"],
        )

        forward_definition = _find_definition(
            workbook,
            forward_name,
            "Close / TR",
            ["FX"],
        )

        if (
            spot_definition is None
            or forward_definition is None
        ):
            continue

        source = _build_series_frame(
            workbook,
            [
                spot_definition,
                forward_definition,
            ],
        )

        synthetic_definition = SeriesDefinition(
            sheet="Synthetic FX",
            name=pair_label,
            metric="12M forward premium (%)",
            column=(
                f"Synthetic FX::{pair_label}::"
                "12M forward premium (%)"
            ),
        )

        synthetic_key = synthetic_definition.key

        source[synthetic_key] = (
            source[forward_definition.key]
            / source[spot_definition.key]
            - 1.0
        ) * 100.0

        source = source[
            ["Date", synthetic_key]
        ]

        if output is None:
            output = source
        else:
            output = output.merge(
                source,
                on="Date",
                how="outer",
            )

        definitions.append(
            synthetic_definition
        )

    frame = (
        output
        if output is not None
        else pd.DataFrame(columns=["Date"])
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=period,
            y_title="12M forward premium (%)",
            height=430,
            value_suffix="%",
        ),
        title="FX 12M forward premium / discount",
        subtitle=(
            f"{period} history · calculated as forward / spot - 1"
        ),
        key=f"md_v2_fx_forward_{period}",
        height=430,
    )


def _render_fx_tab(
    workbook: dict[str, pd.DataFrame],
) -> None:
    if workbook.get(
        "FX",
        pd.DataFrame(),
    ).empty:
        st.warning(
            "No FX data available."
        )
        return

    _render_section_title(
        "FX snapshot"
    )
    _fx_snapshot_fragment(
        workbook
    )

    _render_section_title(
        "FX historical evolution"
    )
    _fx_history_fragment(
        workbook
    )

    _render_section_title(
        "FX forward premium / discount"
    )
    _fx_forward_fragment(
        workbook
    )


# =============================================================================
# INDEX FRAGMENTS
# =============================================================================

@isolated_fragment
def _index_family_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    index_sheets = [
        sheet
        for sheet in [
            "Bloomberg Aggregate",
            "Green Bonds",
            "ABS",
            "Euro Government",
            "Cross-Asset & Volatility",
        ]
        if sheet in workbook
        and not workbook[sheet].empty
    ]

    if not index_sheets:
        st.info(
            "No index worksheet is available."
        )
        return

    family = st.selectbox(
        "Index family",
        options=index_sheets,
        key="md_v2_index_family",
    )

    family_definitions = _series_definitions(
        workbook,
        [family],
    )

    metrics = list(
        dict.fromkeys(
            definition.metric
            for definition in family_definitions
        )
    )

    if not metrics:
        st.info(
            "No metric was detected in the selected worksheet."
        )
        return

    metric = st.selectbox(
        "Metric",
        options=metrics,
        key="md_v2_index_metric",
    )

    metric_definitions = [
        definition
        for definition in family_definitions
        if definition.metric == metric
    ]

    selected_names = st.multiselect(
        "Index series",
        options=[
            definition.name
            for definition in metric_definitions
        ],
        default=[
            definition.name
            for definition in metric_definitions[:8]
        ],
        key="md_v2_index_series",
    )

    definitions = [
        definition
        for definition in metric_definitions
        if definition.name in selected_names
    ]

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    snapshot_period = _period_selector(
        "Snapshot variation",
        key="md_v2_index_snapshot_period",
        default="1W",
        options=CHANGE_PERIOD_OPTIONS,
    )

    snapshot = _snapshot_dataframe(
        frame,
        definitions,
        periods=[snapshot_period],
    )

    _render_html_table(
        snapshot,
        title=f"{family} snapshot",
        subtitle=(
            f"Latest values and {snapshot_period} variation."
        ),
        key="md_v2_index_snapshot",
    )

    history_period = _period_selector(
        "Historical period",
        key="md_v2_index_history_period",
        default="5Y",
    )

    is_performance_metric = (
        _metric_unit(metric) == "index"
    )

    _render_chart_component(
        _line_chart(
            frame,
            definitions,
            period=history_period,
            performance_pct=is_performance_metric,
            y_title=(
                "Performance"
                if is_performance_metric
                else _metric_unit(metric)
            ),
            height=440,
        ),
        title=f"{family} — {metric}",
        subtitle=(
            f"{history_period} history"
            + (
                " · performance shown in %"
                if is_performance_metric
                else " · end values displayed"
            )
        ),
        key=(
            f"md_v2_index_{family}_"
            f"{metric}_{history_period}"
        ),
        height=440,
    )



@isolated_fragment
def _cross_asset_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    sources = [
        (
            "Cross-Asset & Volatility",
            "Euro Stoxx 50 Net Return",
            "Close / TR",
        ),
        (
            "Cross-Asset & Volatility",
            "S&P 500 Total Return",
            "Close / TR",
        ),
        (
            "US & Global Credit",
            "US Corporate IG",
            "Total Return",
        ),
        (
            "US & Global Credit",
            "US Cash Pay High Yield",
            "Total Return",
        ),
        (
            "Euro HY",
            "European Currency HY",
            "Total Return",
        ),
        (
            "Euro HY",
            "Global Hybrid Non-Financials",
            "Total Return",
        ),
        (
            "Euro IG",
            "Euro Corporate",
            "Total Return",
        ),
        (
            "Bloomberg Aggregate",
            "Euro Aggregate",
            "Total Return",
        ),
        (
            "Euro Government",
            "Euro Government",
            "Total Return",
        ),
    ]

    definitions: list[SeriesDefinition] = []

    for sheet, name, metric in sources:
        definition = _find_definition(
            workbook,
            name,
            metric,
            [sheet],
        )

        if definition is not None:
            definitions.append(definition)

    frame = _build_series_frame(
        workbook,
        definitions,
    )

    if frame.empty:
        st.info(
            "No compatible cross-asset total-return series available."
        )
        return

    _render_chart_component(
        _grouped_return_chart(
            frame,
            definitions,
        ),
        title="Cross-asset performance",
        subtitle=(
            "Current YTD performance versus previous calendar year"
        ),
        key="md_v2_cross_asset",
        height=450,
    )


@isolated_fragment
def _volatility_fragment(
    workbook: dict[str, pd.DataFrame],
) -> None:
    period = _period_selector(
        "Volatility period",
        key="md_v2_volatility_period",
        default="5Y",
        options=PERIOD_OPTIONS,
    )

    definitions = _definitions_for_names(
        workbook,
        [
            "VIX",
            "V2X",
            "MOVE Index",
            "TYVIX",
        ],
        metric="Close / TR",
        sheets=[
            "Cross-Asset & Volatility"
        ],
    )

    if not definitions:
        st.info(
            "No volatility series available."
        )
        return

    for definition in definitions:
        frame = _build_series_frame(
            workbook,
            [definition],
        )

        _render_chart_component(
            _line_chart(
                frame,
                [definition],
                period=period,
                y_title=definition.name,
                height=390,
            ),
            title=definition.name,
            subtitle=(
                f"{period} history · one curve per chart"
            ),
            key=(
                f"md_v2_volatility_"
                f"{definition.name}_{period}"
            ),
            height=390,
        )


def _render_indexes_tab(
    workbook: dict[str, pd.DataFrame],
) -> None:
    _render_section_title(
        "Index family"
    )
    _index_family_fragment(
        workbook
    )

    _render_section_title(
        "Cross-asset performance comparison"
    )
    _cross_asset_fragment(
        workbook
    )

    _render_section_title(
        "Cross-asset volatility"
    )
    _volatility_fragment(
        workbook
    )


# =============================================================================
# SIDEBAR
# =============================================================================

def _render_sidebar(
    workbook: dict[str, pd.DataFrame],
    refresh_loader: Any,
) -> None:
    with st.sidebar:
        st.divider()
        st.subheader(
            "Market Data V2 Beta"
        )

        st.caption(
            f"Source: {MARKET_DATA_FILE.name}"
        )

        try:
            updated_at = pd.Timestamp(
                MARKET_DATA_FILE.stat().st_mtime,
                unit="s",
            ).strftime("%d/%m/%Y %H:%M")
        except OSError:
            updated_at = "—"

        st.caption(
            f"Last file update: {updated_at}"
        )

        if st.button(
            "Refresh Market data",
            type="secondary",
            use_container_width=True,
            key="md_v2_refresh",
        ):
            _render_refresh_loader(
                refresh_loader,
                _refresh_loader_markup(
                    0,
                    1,
                    "Starting Market_Data.py…",
                ),
            )

            refresh_success = _run_market_data_refresh_script(
                refresh_loader
            )

            if refresh_success:
                # 1. Purge du cache Streamlit du workbook.
                clear_method = getattr(
                    load_market_data_workbook,
                    "clear",
                    None,
                )

                if callable(clear_method):
                    clear_method()

                # 2. Le mtime du fichier Excel sera recalculé au prochain run.
                # 3. Le nouveau fichier sera donc relu.
                st.session_state[
                    "md_v2_refresh_completed"
                ] = True

                # Petite pause pour laisser le message de succès être visible.
                time.sleep(0.5)

                st.rerun()


        expected_sheets = {
            sheet
            for definition in TAB_DEFINITIONS
            for sheet in definition.sheets
        }

        missing_sheets = sorted(
            expected_sheets
            - set(workbook.keys())
        )

        if missing_sheets:
            st.warning(
                "Missing worksheet(s): "
                + ", ".join(missing_sheets)
            )


# =============================================================================
# MAIN RENDERER
# =============================================================================

def render_market_data_tab() -> None:
    apply_market_data_css()

    if not st.session_state.get(
        "md_v2_initial_scroll_done",
        False,
    ):
        components.html(
            """
<script>
(function () {
  function scrollToTop() {
    try {
      const parentWindow = window.parent;
      const parentDocument = parentWindow.document;
      const targets = [
        parentDocument.querySelector('[data-testid="stAppViewContainer"]'),
        parentDocument.querySelector('[data-testid="stMain"]'),
        parentDocument.querySelector('section.main'),
        parentDocument.scrollingElement,
        parentDocument.documentElement,
        parentDocument.body,
      ].filter(Boolean);

      targets.forEach(function (target) {
        try {
          target.scrollTo({top: 0, left: 0, behavior: "auto"});
        } catch (error) {
          target.scrollTop = 0;
          target.scrollLeft = 0;
        }
      });

      parentWindow.scrollTo(0, 0);
    } catch (error) {
      console.warn("Unable to scroll Market Data to top:", error);
    }
  }

  scrollToTop();
  window.setTimeout(scrollToTop, 120);
  window.setTimeout(scrollToTop, 450);
})();
</script>
""",
            height=0,
            scrolling=False,
        )
        st.session_state["md_v2_initial_scroll_done"] = True

    if st.session_state.pop(
        "md_v2_refresh_completed",
        False,
    ):
        st.success(
            "Market Data refreshed successfully. "
            "The Excel workbook has been reloaded."
        )

    loader_placeholder = st.empty()

    loader_placeholder.markdown(
        _loader_markup(),
        unsafe_allow_html=True,
    )

    try:
        if not _path_is_file(MARKET_DATA_FILE):
            checked_paths = "\n".join(
                f"  - {candidate}"
                for candidate in MARKET_DATA_FILE_CANDIDATES
            )

            raise FileNotFoundError(
                "Market Data Excel file was not found.\n"
                "Paths checked:\n"
                f"{checked_paths}"
            )

        workbook = load_market_data_workbook(
            str(MARKET_DATA_FILE),
            _file_mtime(MARKET_DATA_FILE),
        )

        if not workbook:
            raise ValueError(
                "The Market Data workbook does not contain usable worksheets."
            )

    except Exception as exc:
        # Indispensable : retire l'overlay même en cas d'erreur.
        loader_placeholder.empty()

        st.error("Unable to load Market_Data.xlsx.")
        st.exception(exc)
        return

    # Le fichier Excel est entièrement chargé.
    # Le hero est envoyé avant de retirer l'overlay afin d'éviter
    # de réafficher brièvement l'ancienne page.
    st.markdown(
        """
<div class="md-hero">
  <div class="md-hero-title">
    Market Data V2
  </div>
  <div class="md-hero-subtitle">
    Sovereign rates · Credit IG · Credit HY · FX · Market indexes
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    # IMPORTANT : retirer le loader ici, avant de générer tous les graphiques.
    loader_placeholder.empty()

    # Placeholder situé dans le contenu principal.
    # Il permet de centrer le loader indépendamment de la sidebar.
    refresh_loader = st.empty()

    _render_sidebar(
        workbook,
        refresh_loader,
    )

    (
        tab_sovereign,
        tab_credit_ig,
        tab_credit_hy,
        tab_fx,
        tab_indexes,
    ) = st.tabs(
        [
            "Sovereign",
            "Credit IG",
            "Credit HY",
            "FX",
            "Indexes",
        ]
    )

    with tab_sovereign:
        st.markdown(
            """
<div class="md-card">
  <div class="md-card-title">Sovereign</div>
  <div class="md-card-subtitle">
    Government yields, curve comparison, slopes, central-bank rates
    and spreads versus Germany calculated from the Sovereign worksheet.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        _render_sovereign_tab(workbook)

    with tab_credit_ig:
        st.markdown(
            """
<div class="md-card">
  <div class="md-card-title">Credit IG</div>
  <div class="md-card-subtitle">
    Investment-grade spreads, yields, sectors, ratings, maturities,
    subordinated credit, total returns and EUR swap spreads.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        _render_credit_ig_tab(workbook)

    with tab_credit_hy:
        st.markdown(
            """
<div class="md-card">
  <div class="md-card-title">Credit HY</div>
  <div class="md-card-subtitle">
    Euro and US high-yield spreads, yields, total returns,
    rating buckets and IG/HY comparisons.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        _render_credit_hy_tab(workbook)

    with tab_fx:
        st.markdown(
            """
<div class="md-card">
  <div class="md-card-title">FX</div>
  <div class="md-card-subtitle">
    FX spot and forward levels, historical evolution
    and calculated 12-month forward premium or discount.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        _render_fx_tab(workbook)

    with tab_indexes:
        st.markdown(
            """
<div class="md-card">
  <div class="md-card-title">Indexes</div>
  <div class="md-card-subtitle">
    Aggregate, green bond, ABS, government, equity,
    cross-asset and volatility indexes.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )
        _render_indexes_tab(workbook)

# =============================================================================
# RUNPY / STANDALONE ENTRY POINT
# =============================================================================

if __name__ == "__main__":
    render_market_data_tab()

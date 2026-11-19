# file: Cube_overviewV2.py
from __future__ import annotations

import datetime
import html as html_lib
import os
import re
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import streamlit.components.v1 as components


# NOTE:
# - No auto-launch subprocess here (handled by app.py).
# - No st.set_page_config here (already called in app.py).
# - Theme intentionally matches app.py home page: dark / liquid glass.
px.defaults.template = "plotly_dark"


# =============================================================================
# THEME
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

HOME_THEME: dict[str, str] = {
    "primary": AMUNDI_COLORS["AmundiCyan100"],
    "primary_dark": AMUNDI_COLORS["AmundiBlue100"],
    "bg": "#151D2A",
    "bg2": "#1C2634",
    "panel": "rgba(10, 15, 25, 0.58)",
    "panel2": "rgba(9, 16, 30, 0.76)",
    "text": "#EEF5FF",
    "muted": "rgba(238,245,255,0.74)",
    "muted2": "rgba(238,245,255,0.58)",
    "danger": AMUNDI_COLORS["AmundiRed"],
    "success": AMUNDI_COLORS["AmundiGreen"],
    "card_border": "rgba(0, 160, 227, 0.18)",
    "card_border_strong": "rgba(0, 160, 227, 0.38)",
    "chart_secondary": AMUNDI_COLORS["AmundiDarkBlue"],
    "chart_accent": AMUNDI_COLORS["AmundiAquaGreen"],
    "grid": "rgba(255,255,255,0.10)",
    "grid2": "rgba(0,160,227,0.14)",
    "shadow": "0 24px 70px rgba(0, 0, 0, 0.42)",
    "shadow2": "0 10px 28px rgba(0, 0, 0, 0.24)",
}
THEME = HOME_THEME


# =============================================================================
# FILES / CONFIG
# =============================================================================

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

CUBE_DATA_DIR = Path(
    os.environ.get(
        "CUBE_DATA_DIR",
        str(PROJECT_DIR / "data" / "Cube"),
    )
).resolve()

OVERVIEW_FILE = Path(
    os.environ.get(
        "OVERVIEW_FILE",
        str(
            CUBE_DATA_DIR
            / "v3 FLOW credit monitoring.xlsm"
        ),
    )
).resolve()

FLOWS_FILE = Path(
    os.environ.get(
        "FLOWS_FILE",
        str(CUBE_DATA_DIR / "Flows_Data.xlsx"),
    )
).resolve()

SHEETS_CLIENT: dict[str, str] = {"YTD": "YTD1", "MTD": "MTD1", "WTD": "WTD1"}
SHEETS_COUNTRY: dict[str, str] = {"YTD": "YTD2", "MTD": "MTD2", "WTD": "WTD2"}

OVERVIEW_HEADER = 6
OV_STRATEGY_COL_PREFERRED = "Investment Business Line Level 3"
OV_AUM_COL_PREFERRED = "AUM Euro"
OV_FLOWS_COL_PREFERRED = "Net Flows Euro"

FUND_SHEETS = {"YTD": "Fund_YTD", "MTD": "Fund_MTD", "WTD": "Fund_WTD"}

STRATEGIES_ALL = [
    "FIMM - B&M 3rd party clients",
    "FIMM - Banking Solutions",
    "FIMM - EM Aggregate",
    "FIMM - EM IG & HY Corporate",
    "FIMM - EM Sovereign",
    "FIMM - EM Unconstrained Solutions",
    "FIMM - European Aggregate",
    "FIMM - European HY Corporate",
    "FIMM - European IG Corporate",
    "FIMM - Global Aggregate",
    "FIMM - Global Corporate",
    "FIMM - Global FX",
    "FIMM - Hub Austria",
    "FIMM - Hub Germany",
    "FIMM - Hub Italy",
    "FIMM - Hub Spain",
    "FIMM - Institutional Structuring",
    "FIMM - Insurance - CA",
    "FIMM - Insurance - Italy",
    "FIMM - Insurance - SG",
    "FIMM - Insurance - UK",
    "FIMM - Investment Lab",
    "FIMM - Investment Lab (US)",
    "FIMM - Money Market - Amundi",
    "FIMM - Money Market - S2G",
    "FIMM - Securitized Products",
    "FIMM - Short Term Strategies",
    "FIMM - Yen Fixed Income & Money Market",
    "CPR - Money Market",
    "Green Bond Strategy",
]


STRATEGIES_CREDIT = [
    "FIMM - European HY Corporate",
    "FIMM - European IG Corporate",
    "FIMM - Institutional Structuring",
    "FIMM - Investment Lab",
    "FIMM - Investment Lab (US)",
    "FIMM - Securitized Products",
    "FIMM - Short Term Strategies",
]

STRATEGIES_EU_AGG_SOLUTIONS = [
    "FIMM - Banking Solutions",
    "FIMM - European Aggregate",
]

STRATEGIES_EMERGING_FI = [
    "FIMM - EM Aggregate",
    "FIMM - EM IG & HY Corporate",
    "FIMM - EM Sovereign",
    "FIMM - EM Unconstrained Solutions",
]

STRATEGIES_GLOBAL_FI = [
    "FIMM - Global Aggregate",
    "FIMM - Global Corporate",
    "FIMM - Global FX",
]

STRATEGIES_LOCAL_HUBS = [
    "FIMM - Hub Austria",
    "FIMM - Hub Germany",
    "FIMM - Hub Italy",
    "FIMM - Hub Spain",
]

STRATEGIES_MONEY_MARKET = [
    "FIMM - Money Market - Amundi",
    "FIMM - Money Market - S2G",
    "CPR - Money Market",
]

STRATEGIES_YEN = [
    "FIMM - Yen Fixed Income & Money Market",
]

STRATEGIES_INSURANCE_BM = [
    "FIMM - Insurance - CA",
    "FIMM - Insurance - Italy",
    "FIMM - Insurance - SG",
    "FIMM - Insurance - UK",
    "FIMM - B&M 3rd party clients",
]

GROUPS_MAP: dict[str, list[str]] = {
    "Credit":                          STRATEGIES_CREDIT,
    "European Aggregate Solutions":    STRATEGIES_EU_AGG_SOLUTIONS,
    "Emerging Fixed Income":           STRATEGIES_EMERGING_FI,
    "Global Fixed Income":             STRATEGIES_GLOBAL_FI,
    "Insurance, Buy & Maintain":       STRATEGIES_INSURANCE_BM,
    "Local Hubs":                      STRATEGIES_LOCAL_HUBS,
    "Money Markets":                   STRATEGIES_MONEY_MARKET,
    "Yen Fixed Income & Money Market": STRATEGIES_YEN,
}


DETAIL_SHEETS = {
    "Funds": {"YTD": "Fund_YTD", "MTD": "Fund_MTD", "WTD": "Fund_WTD", "label": "Compartment Name"},
    "Client": {"YTD": "Client_YTD", "MTD": "Client_MTD", "WTD": "Client_WTD", "label": "Account Name"},
    "Country": {"YTD": "Country_YTD", "MTD": "Country_MTD", "WTD": "Country_WTD", "label": "Country"},
    "Client type": {"YTD": "Type_YTD", "MTD": "Type_MTD", "WTD": "Type_WTD", "label": "Account Type"},
}

# ── Green Bond Strategy : feuilles dédiées ───────────────────────────────────
GBS_SHEETS: dict[str, dict[str, str]] = {
    "Funds":   {"YTD": "GBs YTD Fund",    "MTD": "GBs MTD Fund",    "WTD": "GBs WTD Fund"},
    "Client":  {"YTD": "GBs YTD Client",  "MTD": "GBs MTD Client",  "WTD": "GBs WTD Client"},
    "Country": {"YTD": "GBs YTD Country", "MTD": "GBs MTD Country", "WTD": "GBs WTD Country"},
}
GBS_QUARTER_SHEET = "GBs Quarter"
GBS_STRATEGY_NAME = "Green Bond Strategy"

# =============================================================================
# HELPERS
# =============================================================================
def _ensure_file(path: Path) -> None:
    if not path.exists():
        st.error(f"Fichier introuvable : {path}")
        st.stop()


def _mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except Exception:
        return 0.0


def _norm_spaces(s: Any) -> str:
    if s is None or (isinstance(s, float) and np.isnan(s)):
        return ""
    s = str(s).replace("\xa0", " ").strip()
    s = s.replace("–", "-").replace("—", "-")
    return re.sub(r"\s+", " ", s)


def _norm_key(x: Any) -> str:
    return _norm_spaces("" if pd.isna(x) else str(x)).lower()


def _move_total_last(df: pd.DataFrame, label_col: str) -> pd.DataFrame:
    if df is None or df.empty or label_col not in df.columns:
        return df
    total_mask = df[label_col].astype(str).map(_norm_key).eq("total")
    if not total_mask.any():
        return df
    return pd.concat([df.loc[~total_mask].copy(), df.loc[total_mask].copy()], ignore_index=True)


def _to_num(v: Any) -> float:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return np.nan
    if isinstance(v, (int, float, np.integer, np.floating)):
        return float(v)

    s = str(v).strip()
    if not s:
        return np.nan

    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1].strip()

    s = s.replace("\xa0", " ").replace(" ", "")
    s = s.replace("€", "").replace("EUR", "").replace("MEUR", "").replace("M€", "")
    s = re.sub(r"[^0-9,\.\-]", "", s)

    if "." in s and "," in s and re.fullmatch(r"-?\d{1,3}(\.\d{3})+,\d+", s):
        s = s.replace(".", "").replace(",", ".")
    else:
        if "." in s and "," not in s and re.fullmatch(r"-?\d{1,3}(\.\d{3})+", s):
            s = s.replace(".", "")
        if "," in s and "." not in s:
            s = s.replace(",", ".")
        else:
            s = s.replace(",", "")

    try:
        x = float(s)
        return -x if neg else x
    except Exception:
        return np.nan


def _to_millions_series(s: pd.Series) -> pd.Series:
    x = s.map(_to_num)
    mx = x.abs().max(skipna=True)
    if pd.notna(mx) and float(mx) > 1e5:
        return x / 1_000_000
    return x


def _find_col(df: pd.DataFrame, preferred: str, contains_any: list[str]) -> str | None:
    if df is None or df.empty:
        return None

    cols = [str(c) for c in df.columns]
    if preferred in cols:
        return preferred

    low = {c.lower(): c for c in cols}
    if preferred.lower() in low:
        return low[preferred.lower()]

    tokens = [t.lower() for t in contains_any]
    for c in cols:
        cl = c.lower()
        if any(t in cl for t in tokens):
            return c
    return None


def _sort_and_keep_order(df: pd.DataFrame, strategies: list[str], sort_by: str) -> pd.DataFrame:
    out = df[df["Strategy"].isin(strategies)].copy()
    out = _move_total_last(out, "Strategy")
    if sort_by in out.columns:
        total = out[out["Strategy"].astype(str).map(_norm_key).eq("total")].copy()
        non_total = out[~out["Strategy"].astype(str).map(_norm_key).eq("total")].copy()
        non_total = non_total.sort_values(sort_by, ascending=False, na_position="last")
        out = pd.concat([non_total, total], ignore_index=True)
    return out.reset_index(drop=True)


def _wrap_label(s: Any, max_len: int = 28) -> str:
    text = "" if s is None else str(s).strip()
    if len(text) <= max_len:
        return text

    parts = re.split(r"(\s+|-)", text)
    lines: list[str] = []
    cur = ""
    for p in parts:
        if len(cur) + len(p) <= max_len:
            cur += p
        else:
            if cur.strip():
                lines.append(cur.strip())
            cur = p.strip()
    if cur.strip():
        lines.append(cur.strip())

    return "<br>".join(lines[:3])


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

def _dashboard_lock_svg(
    *,
    unlocked: bool = False,
    css_class: str = "cube-lock-svg",
) -> str:
    """
    Icône cadenas alignée avec le style SVG de la page d'accueil.
    """
    lock_path = (
        '<path d="M7 10V7a5 5 0 0 1 9.4-2.4"/>'
        if unlocked
        else '<path d="M7 10V7a5 5 0 0 1 10 0v3"/>'
    )

    return (
        f'<svg class="{css_class}" '
        'viewBox="0 0 24 24" '
        'fill="none" '
        'stroke="currentColor" '
        'stroke-width="1.8" '
        'stroke-linecap="round" '
        'stroke-linejoin="round" '
        'aria-hidden="true">'
        f"{lock_path}"
        '<rect x="4" y="10" width="16" height="11" rx="2.5"/>'
        '<path d="M12 14v3"/>'
        "</svg>"
    )


def _login_lock_icon_html() -> str:
    """
    Cadenas compact avec dimensions et couleur forcées directement
    dans le HTML afin d'éviter les overrides CSS de Streamlit.
    """
    return """
<div
  class="cube-login-lock-icon"
  style="
    position:relative;
    width:48px;
    height:48px;
    margin:0 auto 0.75rem;
    display:flex;
    align-items:center;
    justify-content:center;
    color:#61D5F8;
    border:1px solid rgba(56,194,255,0.62);
    border-radius:14px;
    background:
      radial-gradient(
        circle at 50% 18%,
        rgba(56,194,255,0.22),
        transparent 52%
      ),
      linear-gradient(
        180deg,
        rgba(0,160,227,0.16),
        rgba(0,79,159,0.08)
      );
    box-shadow:
      0 0 0 1px rgba(0,160,227,0.08),
      0 0 12px rgba(0,160,227,0.28),
      0 0 26px rgba(0,160,227,0.14),
      inset 0 1px 0 rgba(255,255,255,0.09);
  "
>
  <svg
    class="cube-login-lock-svg"
    viewBox="0 0 24 24"
    width="23"
    height="23"
    fill="none"
    stroke="#61D5F8"
    stroke-width="1.8"
    stroke-linecap="round"
    stroke-linejoin="round"
    aria-hidden="true"
    style="
      display:block;
      width:23px;
      height:23px;
      min-width:23px;
      max-width:23px;
      filter:
        drop-shadow(0 0 3px rgba(97,213,248,0.82))
        drop-shadow(0 0 7px rgba(0,160,227,0.44));
    "
  >
    <path d="M7 10V7a5 5 0 0 1 10 0v3"></path>
    <rect x="4" y="10" width="16" height="11" rx="2.5"></rect>
    <path d="M12 14v3"></path>
  </svg>
</div>
"""


# =============================================================================
# DESIGN / CSS
# =============================================================================
def _apply_chart_aesthetics(
    fig: go.Figure,
    *,
    height: int = 380,
    title_text: str | None = None,
    y_title: str = "",
    x_title: str = "",
    legend: bool = True,
    y_tickformat: str | None = None,
    right_margin: int = 90,
    white_legend: bool = True,
) -> go.Figure:
    fig.update_layout(
        template="plotly_dark",
        height=height,
        margin=dict(l=20, r=right_margin, t=58, b=35),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        hovermode="x unified",
        font=dict(color="#FFFFFF"),
        title=dict(
            text=title_text or "",
            x=0,
            xanchor="left",
            font=dict(color="#FFFFFF", size=16),
        ),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.04,
            xanchor="left",
            x=0,
            font=dict(color="#FFFFFF" if white_legend else THEME["text"], size=11),
            bgcolor="rgba(0,0,0,0)",
            title_text="",
        ) if legend else dict(orientation="h", yanchor="bottom", y=1.04, xanchor="left", x=0),
    )
    fig.update_xaxes(
        gridcolor=THEME["grid"],
        zeroline=False,
        linecolor="rgba(255,255,255,0.25)",
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        ticks="outside",
    )
    fig.update_yaxes(
        gridcolor=THEME["grid"],
        zeroline=False,
        linecolor="rgba(255,255,255,0.25)",
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        ticks="outside",
    )
    if y_tickformat:
        fig.update_yaxes(tickformat=y_tickformat)
    if y_title:
        fig.update_yaxes(title_text=y_title)
    if x_title:
        fig.update_xaxes(title_text=x_title)
    return fig


def _apply_dark_glass_css() -> None:
    st.markdown(
        f"""
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {{
  background:
    radial-gradient(circle at 12% 10%, rgba(0, 160, 227, 0.18), transparent 18%),
    radial-gradient(circle at 78% 16%, rgba(57, 178, 182, 0.10), transparent 20%),
    radial-gradient(circle at 50% 90%, rgba(0, 160, 227, 0.06), transparent 24%),
    linear-gradient(180deg, {THEME["bg"]} 0%, {THEME["bg2"]} 100%) !important;
  color: {THEME["text"]} !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1440px;
  padding-top: 1.15rem;
  padding-bottom: 2rem;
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
  color: #DDF7FF !important;
}}

.section-title {{
  font-size: 1.06rem;
  font-weight: 850;
  color: #DDF7FF;
  margin: 0.2rem 0 0.65rem 0;
  letter-spacing: -0.01em;
}}


.flows-hero {{
  padding: 1.05rem 1.2rem;
  border-radius: 28px;
  background: linear-gradient(180deg, rgba(11,17,30,0.78), rgba(7,13,25,0.56));
  border: 1px solid rgba(0,160,227,0.20);
  box-shadow: {THEME["shadow"]};
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}}

.kpi-card {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.84), rgba(12, 18, 31, 0.82));
  border: 1px solid {THEME["card_border_strong"]};
  border-radius: 18px;
  padding: 16px 18px;
  box-shadow: {THEME["shadow"]};
  backdrop-filter: blur(16px) saturate(140%);
  -webkit-backdrop-filter: blur(16px) saturate(140%);
  position: relative;
  overflow: hidden;
}}
.kpi-card::before {{
  content: "";
  position: absolute;
  inset: 0;
  background: linear-gradient(145deg, rgba(0,160,227,0.08), transparent 38%);
  pointer-events: none;
}}
.kpi-label {{
  color: rgba(244,250,255,0.72);
  font-size: 0.83rem;
  margin-bottom: 6px;
  letter-spacing: 0.01em;
}}
.kpi-value {{
  color: #F4FAFF;
  font-size: 1.6rem;
  font-weight: 800;
  line-height: 1.08;
}}
.kpi-sub {{
  color: rgba(244,250,255,0.64);
  font-size: 0.84rem;
  margin-top: 6px;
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

div[data-testid="stRadio"] {{
  background: linear-gradient(180deg, rgba(18, 25, 40, 0.86), rgba(12, 18, 31, 0.82)) !important;
  border: 1px solid rgba(0,160,227,0.22) !important;
  border-radius: 16px !important;
  padding: 0.45rem 0.7rem !important;
  box-shadow:
    0 14px 32px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] {{
  display: flex !important;
  flex-direction: column !important;
  gap: 0.25rem !important;
  align-items: stretch !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] > label {{
  display: flex !important;
  align-items: center !important;
  gap: 0.65rem !important;
  margin: 0 !important;
  padding: 0.55rem 0.75rem !important;
  white-space: nowrap !important;
  color: #F4FAFF !important;
  font-weight: 700 !important;
  border-radius: 10px !important;
  transition: background 0.15s ease !important;
}}

div[data-testid="stRadio"] div[role="radiogroup"] > label:hover {{
  background: rgba(0, 160, 227, 0.10) !important;
}}


div[data-testid="stRadio"] label,
div[data-testid="stRadio"] span {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

/* cercle sélectionné */
div[data-testid="stRadio"] input[type="radio"] {{
  accent-color: #FF4B4B !important;
  transform: scale(1.05);
}}

div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.96) !important;
  border: 1px solid {THEME["card_border_strong"]} !important;
  box-shadow: 0 10px 26px rgba(0,0,0,0.20) !important;
  border-radius: 12px !important;
  min-height: 46px !important;
}}

/* Texte sélectionné dans la case */
div[data-baseweb="select"] * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

/* Texte de la liste déroulante */
div[data-baseweb="menu"] [role="option"],
div[data-baseweb="popover"] [role="option"] {{
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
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
div[data-testid="stToggle"]:hover {{
  border-color: rgba(0,160,227,0.52) !important;
  box-shadow:
    0 16px 36px rgba(0,0,0,0.26),
    0 0 0 1px rgba(0,160,227,0.14),
    0 0 18px rgba(0,160,227,0.10) !important;
  transform: translateY(-1px);
}}
div[data-testid="stToggle"] label {{
  color: #FFFFFF !important;
  font-weight: 800 !important;
  text-shadow: 0 0 10px rgba(255,255,255,0.06);
}}
div[data-testid="stToggle"] button[role="switch"] {{
  border: 1px solid rgba(255,255,255,0.95) !important;
  box-shadow:
    0 0 0 1px rgba(255,255,255,0.35) !important,
    0 0 10px rgba(255,255,255,0.10) !important;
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

details[data-testid="stExpander"] {{
  background:
    linear-gradient(180deg, rgba(18, 25, 40, 0.82), rgba(10, 15, 26, 0.78)) !important;
  border: 1px solid rgba(0,160,227,0.18) !important;
  border-radius: 16px !important;
  box-shadow: {THEME["shadow2"]};
}}
details[data-testid="stExpander"] summary {{
  color: #FFFFFF !important;
  background: rgba(0,160,227,0.18) !important;
  border-radius: 14px !important;
}}
details[data-testid="stExpander"] > div {{
  color: rgba(244,250,255,0.90) !important;
}}

div[data-testid="stDataFrame"],
div[data-testid="stTable"] {{
  background: rgba(10, 15, 26, 0.78) !important;
  border: 1px solid rgba(0,160,227,0.18) !important;
  border-radius: 16px !important;
  overflow: hidden !important;
  box-shadow: {THEME["shadow2"]};
}}
div[data-testid="stDataFrame"] * {{
  color: #F4FAFF !important;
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


.table-shell {{
  width: 100%;
  background: linear-gradient(180deg, rgba(11, 17, 30, 0.80), rgba(8, 13, 24, 0.72));
  border: 1px solid rgba(0, 160, 227, 0.18);
  border-radius: 18px;
  overflow: hidden;
  box-shadow:
    0 18px 46px rgba(0, 0, 0, 0.32),
    inset 0 1px 0 rgba(255, 255, 255, 0.04);
}}
.table-title {{
  padding: 0.9rem 1rem 0.35rem 1rem;
  color: #DDF7FF;
  font-weight: 850;
  font-size: 0.95rem;
  letter-spacing: 0.01em;
}}
.table-subtitle {{
  padding: 0 1rem 0.75rem 1rem;
  color: rgba(244,250,255,0.64);
  font-size: 0.78rem;
}}
.table-scroll {{
  width: 100%;
  overflow-x: auto;
  overflow-y: hidden;
}}
.sortable-table {{
  width: 100%;
  border-collapse: collapse;
  table-layout: fixed;
  min-width: 100%;
  color: #F4FAFF;
  font-family: Calibri, Arial, sans-serif;
}}

.sortable-table thead th {{
  position: sticky;
  top: 0;
  z-index: 2;
  background: linear-gradient(180deg, rgba(16, 24, 40, 0.98), rgba(10, 15, 26, 0.98));
  color: #F4FAFF;
  border-bottom: 1px solid rgba(255,255,255,0.08);
  padding: 0.66rem 0.65rem;
  text-align: left;
  font-size: 0.72rem;
  font-weight: 850;
  letter-spacing: 0.01em;
  user-select: none;
  overflow: visible !important;   /* ← AJOUT : était hidden/clip, bloquait le resizer */
  box-sizing: border-box;
}}


.th-wrap {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.5rem;
  min-height: 2.2rem;
}}
.th-label {{
  display: inline-block;
  white-space: normal;
  line-height: 1.15;
  word-break: break-word;
}}
.sort-indicator {{
  flex: 0 0 auto;
  font-size: 0.72rem;
  opacity: 0.85;
}}
.sortable-table tbody td {{
  border-bottom: 1px solid rgba(255,255,255,0.05);
  padding: 0.7rem 0.75rem;
  vertical-align: top;
  font-size: 0.88rem;
  color: #F4FAFF;
  overflow: hidden;
}}
.sortable-table tbody tr:nth-child(even) {{
  background: rgba(255,255,255,0.025);
}}
.sortable-table tbody tr:hover {{
  background: rgba(0, 160, 227, 0.10);
}}
.cell {{
  white-space: normal;
  word-break: break-word;
  line-height: 1.35;
}}
.cell-lines-2 {{
  display: -webkit-box;
  -webkit-line-clamp: 2;
  -webkit-box-orient: vertical;
  overflow: hidden;
}}
.cell-lines-3 {{
  display: -webkit-box;
  -webkit-line-clamp: 3;
  -webkit-box-orient: vertical;
  overflow: hidden;
}}
.td-left {{ text-align: left; }}
.td-center {{ text-align: center; }}
.td-right {{ text-align: right; }}
.th-center {{ text-align: center; }}
.empty-row {{
  text-align: center;
  padding: 1rem;
  color: rgba(244,250,255,0.70);
}}
.row-total {{
  background: rgba(0,160,227,0.12) !important;
  font-weight: 800 !important;
}}
.row-highlight {{
  background: rgba(0,160,227,0.10) !important;
  font-weight: 800 !important;
}}
.num-pos {{ color: {THEME["success"]}; font-weight: 800; }}
.num-neg {{ color: {THEME["danger"]}; font-weight: 800; }}
.num-neutral {{ color: rgba(255,255,255,0.85); font-weight: 700; }}


div[data-testid="stRadio"] label,
div[data-testid="stRadio"] span {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  background: #000000 !important;
  border: 1px solid rgba(0, 160, 227, 0.45) !important;
  border-radius: 12px !important;
  min-height: 46px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] *,
section[data-testid="stSidebar"] div[data-baseweb="select"] span,
section[data-testid="stSidebar"] div[data-baseweb="select"] div {{
  color: #00A0E3 !important;
  -webkit-text-fill-color: #00A0E3 !important;
  font-weight: 700 !important;
}}

/* ============================================================
   DISCONNECT — CADENAS SVG
   ============================================================ */

.cube-logout-anchor {{
  display: block;
  width: 100%;
  height: 0;
  overflow: hidden;
}}

div[data-testid="stElementContainer"]:has(.cube-logout-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  position: relative !important;
  min-height: 44px !important;
  padding:
    0.55rem
    0.9rem
    0.55rem
    2.8rem !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      180deg,
      rgba(14,20,34,0.96),
      rgba(9,15,27,0.94)
    ) !important;
  box-shadow:
    0 10px 24px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.045) !important;
  text-align: left !important;
}}

div[data-testid="stElementContainer"]:has(.cube-logout-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button::before {{
  content: "";
  position: absolute;
  top: 50%;
  left: 0.9rem;
  width: 24px;
  height: 24px;
  border: 1px solid rgba(0,160,227,0.28);
  border-radius: 8px;
  background-color: rgba(0,160,227,0.10);
  background-image:
    url("data:image/svg+xml,%3Csvg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 24 24' fill='none' stroke='%2361D5F8' stroke-width='1.8' stroke-linecap='round' stroke-linejoin='round'%3E%3Cpath d='M7 10V7a5 5 0 0 1 9.4-2.4'/%3E%3Crect x='4' y='10' width='16' height='11' rx='2.5'/%3E%3Cpath d='M12 14v3'/%3E%3C/svg%3E");
  background-repeat: no-repeat;
  background-position: center;
  background-size: 15px 15px;
  transform: translateY(-50%);
}}

div[data-testid="stElementContainer"]:has(.cube-logout-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-color: rgba(56,194,255,0.66) !important;
  background:
    linear-gradient(
      180deg,
      rgba(0,160,227,0.18),
      rgba(0,79,159,0.12)
    ) !important;
  box-shadow:
    0 12px 28px rgba(0,0,0,0.24),
    0 0 18px rgba(0,160,227,0.10) !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )



# =============================================================================
# COMPETITORS-STYLE SORTABLE TABLES
# =============================================================================
def _build_sortable_html_table(
    df: pd.DataFrame,
    columns_spec: list[dict[str, Any]],
    *,
    table_title: str | None = None,
    subtitle: str = "",
    empty_message: str = "No data available.",
    note: str = "",
    highlight_col: str | None = None,
    highlight_value: str | None = None,
    max_height_px: int = 620,
    min_table_width_px: int = 1400,
) -> str:
    table_id = f"comp-table-{abs(hash((table_title or '', subtitle, len(df)))) % 10_000_000}"
    shell_id = f"comp-shell-{abs(hash((table_title or '', subtitle, len(df)))) % 10_000_000}"

    header_cells = []
    colgroup = []
    for idx, spec in enumerate(columns_spec):
        label = spec["label"]
        width = spec.get("width", "auto")
        kind = spec.get("kind", "text")
        align = spec.get("align", "left")

        header_cells.append(
            f"""
        <th data-col-index="{idx}" data-kind="{kind}" data-sort-dir="none" class="th-{align}">
        <div class="th-wrap">
            <span class="th-label">{label}</span>
            <span class="sort-indicator" style="{'margin-left:auto;' if align == 'center' else ''}">↕</span>
        </div>
        <div class="col-resizer" data-col-index="{idx}"></div>
        </th>
        """
        )

        colgroup.append(f'<col style="width:{width};" />')

    body_rows = []
    if df is not None and not df.empty:
        for _, row in df.iterrows():
            cells = []
            row_key = str(row.get(highlight_col, "")).strip() if highlight_col else ""
            row_classes = []
            if highlight_value is not None and row_key == str(highlight_value).strip():
                row_classes.append("row-highlight")
            first_col_val = str(row.get(columns_spec[0]["key"], "")).strip().lower() if columns_spec else ""
            if first_col_val == "total":
                row_classes.append("row-total")

            for spec in columns_spec:
                key = spec["key"]
                kind = spec.get("kind", "text")
                align = spec.get("align", "left")
                max_lines = spec.get("max_lines", 3)

                value = row.get(key, np.nan)
                if value is None or (isinstance(value, float) and np.isnan(value)) or pd.isna(value):
                    display, sort_value = "—", ""
                else:
                    if kind == "number":
                        try:
                            x = float(value)
                            display = f"{x:,.2f}".replace(",", " ")
                            sort_value = f"{x:.10f}"
                        except Exception:
                            txt = str(value).strip()
                            display, sort_value = txt, txt.lower()
                    else:
                        txt = str(value).strip()
                        display, sort_value = html_lib.escape(txt, quote=False), txt.lower()

                title_attr = html_lib.escape(str(display), quote=True)
                cells.append(
                    f"""
<td data-sort="{html_lib.escape(sort_value, quote=True)}" class="td-{align}">
  <div class="cell cell-lines-{max_lines}" title="{title_attr}">{display}</div>
</td>
"""
                )
            body_rows.append(f"<tr class=\"{' '.join(row_classes)}\">{''.join(cells)}</tr>")
    else:
        body_rows.append(
            f"""
<tr>
  <td colspan="{len(columns_spec)}" class="empty-row">{html_lib.escape(empty_message)}</td>
</tr>
"""
        )

    title_html = f"<div class='table-title'>{html_lib.escape(table_title)}</div>" if table_title else ""
    subtitle_html = f"<div class='table-subtitle'>{html_lib.escape(subtitle)}</div>" if subtitle else ""
    note_html = f"<div class='table-note'>{html_lib.escape(note)}</div>" if note else ""

    # ── Excel base64 ──────────────────────────────────────────────
    import base64, io as _io
    excel_b64 = ""
    try:
        if df is not None and not df.empty:
            buf = _io.BytesIO()
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df.to_excel(writer, index=False, sheet_name="Data")
            buf.seek(0)
            excel_b64 = base64.b64encode(buf.read()).decode("utf-8")
    except Exception:
        excel_b64 = ""

    safe_title = (table_title or "table").replace('"', '').replace("'", '')[:40]
    fname_esc  = html_lib.escape(f"{safe_title}.xlsx")

    png_btn_html = f"""<button class="table-action-btn" id="png-btn-{table_id}" title="Download PNG">🖼</button>"""

    excel_btn_html = ""
    excel_dl_js    = ""
    if excel_b64:
        excel_btn_html = f"""<button class="table-action-btn" id="xl-btn-{table_id}" title="Download Excel">📥</button>"""

        excel_dl_js = f"""
(function(){{
  var btn = document.getElementById('xl-btn-{table_id}');
  if(!btn) return;
  btn.addEventListener('click', function(e){{
    e.preventDefault();
    var b64='{excel_b64}';
    var bin=atob(b64);
    var bytes=new Uint8Array(bin.length);
    for(var i=0;i<bin.length;i++) bytes[i]=bin.charCodeAt(i);
    var blob=new Blob([bytes],{{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}});
    var url=URL.createObjectURL(blob);
    var a=document.createElement('a');
    a.href=url; a.download='{fname_esc}';
    document.body.appendChild(a); a.click();
    document.body.removeChild(a); URL.revokeObjectURL(url);
  }});
}})();"""

    return f"""
<style>
.table-shell {{
  width:100%;
  background:linear-gradient(180deg,rgba(11,17,30,0.80),rgba(8,13,24,0.72));
  border:1px solid rgba(0,160,227,0.22); border-radius:18px; overflow:hidden;
  box-shadow:0 18px 46px rgba(0,0,0,0.32),inset 0 1px 0 rgba(255,255,255,0.04);
  position:relative;
}}
.table-headbar {{
  display:flex; align-items:flex-start; justify-content:space-between;
  gap:0.8rem; padding:0.5rem 0.75rem 0 0.75rem;
}}
.table-head-actions {{
  flex:0 0 auto; display:flex; align-items:center; gap:6px; padding-top:0.22rem;
}}
.table-action-btn {{
  border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95); color:#F4FAFF;
  width:28px; height:28px; border-radius:8px; cursor:pointer; font-size:13px; font-weight:800;
  display:inline-flex; align-items:center; justify-content:center; user-select:none;
  transition: background 0.15s, border-color 0.15s;
}}
.table-action-btn:hover {{
  background:rgba(0,160,227,0.18); border-color:rgba(0,160,227,0.65);
}}
.table-title {{
  padding:0.75rem 1rem 0.15rem 0.25rem;
  color:#DDEBFA; font-weight:700; font-size:1rem;
  font-family:"Segoe UI", Arial, sans-serif;
  letter-spacing:-0.01em;
}}

.table-subtitle {{
  padding:0 1rem 0.45rem 0.25rem;
  color:rgba(244,250,255,0.58); font-size:0.78rem;
}}
.table-note {{
  padding:0.45rem 1rem 0.9rem 1rem; font-size:0.76rem; color:rgba(244,250,255,0.52);
  border-top:1px solid rgba(255,255,255,0.05);
}}
.table-scroll {{
  width:100%; overflow-x:auto; overflow-y:hidden;
  scrollbar-width:thin;
  scrollbar-color:rgba(0,160,227,0.40) transparent;
}}
.table-scroll::-webkit-scrollbar {{ height:5px; }}
.table-scroll::-webkit-scrollbar-track {{ background:transparent; }}
.table-scroll::-webkit-scrollbar-thumb {{
  background:rgba(0,160,227,0.35); border-radius:999px;
}}
.table-scroll::-webkit-scrollbar-thumb:hover {{
  background:rgba(0,160,227,0.65);
}}
.sortable-table {{
  border-collapse:collapse; table-layout:fixed;
  color:#F4FAFF; font-family:Inter,"Segoe UI",Arial,sans-serif;
  font-size:0.88rem;
}}
.sortable-table colgroup col {{ min-width:8ch; }}
.sortable-table thead th {{
  position:sticky; top:0; z-index:3;
  background:linear-gradient(180deg,rgba(0,79,159,0.55),rgba(0,50,110,0.48));
  color:#DDEBFA;
  border-bottom:2px solid rgba(0,160,227,0.45);
  padding:0.72rem 0.75rem;
  text-align:left; font-size:0.76rem; font-weight:850; letter-spacing:0.01em;
  user-select:none; overflow:visible!important; box-sizing:border-box;
  white-space:nowrap;
}}
.sortable-table thead th:first-child {{
  position:sticky; left:0; top:0; z-index:4;
  background:linear-gradient(180deg,rgba(0,79,159,0.60),rgba(0,50,110,0.52));
}}
.sortable-table thead th:hover {{
  background:linear-gradient(180deg,rgba(0,100,180,0.60),rgba(0,70,140,0.52));
  color:#FFFFFF;
}}
.sortable-table tbody td {{
  border-bottom:1px solid rgba(255,255,255,0.04);
  padding:0.62rem 0.75rem;
  vertical-align:middle; color:#F4FAFF; overflow:hidden;
  transition: background 0.12s ease;
}}
.sortable-table tbody td:first-child {{
  position:sticky; left:0; z-index:1;
  background:rgba(11,17,30,0.96);
  font-weight:600; color:#EEF5FF;
  border-right:1px solid rgba(0,160,227,0.10);
  padding-left:1rem;
}}
.sortable-table tbody tr:nth-child(even) td {{
  background:rgba(255,255,255,0.035);
}}
.sortable-table tbody tr:nth-child(even) td:first-child {{
  background:rgba(20,28,46,0.96);
}}
.sortable-table tbody tr:hover td {{
  background:rgba(0,140,220,0.12) !important;
  color:#FFFFFF;
}}
.sortable-table tbody tr:hover td:first-child {{
  background:rgba(0,140,220,0.18) !important;
  border-right-color:rgba(0,160,227,0.22);
}}
.row-total td {{
  background:linear-gradient(90deg,rgba(0,160,227,0.16),rgba(0,79,159,0.10)) !important;
  font-weight:900 !important; color:#FFFFFF !important;
  border-top:1px solid rgba(0,160,227,0.30) !important;
  border-bottom:none !important;
}}
.row-total td:first-child {{
  background:linear-gradient(90deg,rgba(0,160,227,0.22),rgba(0,79,159,0.14)) !important;
  border-right-color:rgba(0,160,227,0.25) !important;
}}
.row-highlight td {{ background:rgba(0,160,227,0.10) !important; }}
.num-pos {{ color:#33C481 !important; font-weight:800 !important; }}
.num-neg {{ color:#FF6B6B !important; font-weight:800 !important; }}
.num-neutral {{ color:rgba(255,255,255,0.85) !important; font-weight:700 !important; }}
.cell {{ white-space:normal; word-break:break-word; line-height:1.3; overflow:hidden; }}
.cell-lines-1 {{ display:-webkit-box; -webkit-line-clamp:1; -webkit-box-orient:vertical; overflow:hidden; }}
.cell-lines-2 {{ display:-webkit-box; -webkit-line-clamp:2; -webkit-box-orient:vertical; overflow:hidden; }}
.cell-lines-3 {{ display:-webkit-box; -webkit-line-clamp:3; -webkit-box-orient:vertical; overflow:hidden; }}
.td-left {{ text-align:left; }}
.td-center {{ text-align:center; }}
.td-right {{ text-align:right; font-variant-numeric:tabular-nums; }}
.empty-row {{ text-align:center; padding:1.5rem; color:rgba(244,250,255,0.50); font-style:italic; }}
.th-wrap {{ display:flex; align-items:center; justify-content:space-between; gap:0.45rem; min-height:1.85rem; }}
.th-center .th-wrap {{ justify-content:center; }}
.th-center .th-label {{ text-align:center; }}
.th-label {{ display:inline-block; white-space:normal; line-height:1.08; word-break:break-word; }}
.sort-indicator {{ flex:0 0 auto; font-size:0.72rem; opacity:0.70; transition:opacity 0.15s; }}
.sortable-table thead th:hover .sort-indicator {{ opacity:1; }}
.col-resizer {{
  position:absolute; right:-3px; top:0; bottom:0; width:8px;
  cursor:col-resize; user-select:none; z-index:20; background:transparent; transition:background 0.15s;
}}
.col-resizer:hover, .col-resizer.resizing {{ background:rgba(0,160,227,0.65); border-radius:2px; }}
</style>

<div id="{shell_id}" class="table-shell" style="width:100%;">
  <div class="table-headbar">
    <div>
      {title_html}
      {subtitle_html}
    </div>
    <div class="table-head-actions">
      {excel_btn_html}
      {png_btn_html}
      <button class="table-action-btn" id="fs-btn-{table_id}" title="Fullscreen">⛶</button>
    </div>

  </div>

  <div class="table-scroll" style="max-height:{max_height_px}px; overflow-y:auto; overflow-x:auto;">
    <table id="{table_id}" class="sortable-table" style="min-width:{min_table_width_px}px; width:max-content;">
      <colgroup>
        {''.join(colgroup)}
      </colgroup>
      <thead>
        <tr>{''.join(header_cells)}</tr>
      </thead>
      <tbody>
        {''.join(body_rows)}
      </tbody>
    </table>
  </div>

  {note_html}
</div>

<script>
(function() {{
  const shell = document.getElementById("{shell_id}");
  if (!shell) return;

  function compareValues(a, b, kind, dir) {{
    const blankA = a === "" || a === "—";
    const blankB = b === "" || b === "—";
    if (blankA && blankB) return 0;
    if (blankA) return 1;
    if (blankB) return -1;
    if (kind === "number") {{
      const diff = Number(a) - Number(b);
      return dir === "asc" ? diff : -diff;
    }}
    const cmp = String(a).localeCompare(String(b), undefined, {{ numeric: true, sensitivity: "base" }});
    return dir === "asc" ? cmp : -cmp;
  }}

  // ── Fullscreen ──────────────────────────────────────────────────
  const fsBtn = document.getElementById("fs-btn-{table_id}");
  if (fsBtn) {{
    fsBtn.addEventListener("click", function(ev) {{
      ev.preventDefault(); ev.stopPropagation();
      try {{
        const pd = (window.parent && window.parent.document) ? window.parent.document : document;
        const existing = pd.getElementById("tbl-fs-overlay-{table_id}");
        if (existing) {{ existing.remove(); pd.body.style.overflow = ""; return; }}

        if (!pd.getElementById("tbl-fs-style-{table_id}")) {{
          const st = pd.createElement("style");
          st.id = "tbl-fs-style-{table_id}";
          st.textContent = `
            .tbl-fs-overlay {{
              position:fixed; inset:0; z-index:999999;
              background:rgba(3,7,18,0.82); backdrop-filter:blur(7px);
              display:flex; align-items:center; justify-content:center;
              padding:12px; box-sizing:border-box;
              width:100vw; height:100vh;
            }}
            .tbl-fs-inner {{
              background:linear-gradient(180deg,rgba(11,17,30,0.98),rgba(8,13,24,0.96));
              border:1px solid rgba(0,160,227,0.24); border-radius:18px;
              padding:18px;
              width:calc(100vw - 24px); height:calc(100vh - 24px);
              display:flex; flex-direction:column; overflow:hidden;
              box-shadow:0 24px 80px rgba(0,0,0,0.60);
              box-sizing:border-box;
            }}
            .tbl-fs-topbar {{
              display:flex; align-items:center; justify-content:space-between;
              margin-bottom:12px; flex-shrink:0;
            }}
            .tbl-fs-title {{
              font-size:1rem; font-weight:850; color:#DDEBFA;
              font-family:'Segoe UI',Inter,Arial,sans-serif;
            }}
            .tbl-fs-close {{
              border:1px solid rgba(0,160,227,0.34);
              background:rgba(14,20,34,0.95); color:#F4FAFF;
              width:34px; height:34px; border-radius:8px;
              cursor:pointer; font-size:20px; font-weight:800;
              display:inline-flex; align-items:center; justify-content:center; flex-shrink:0;
            }}
            .tbl-fs-scroll {{
              flex:1 1 auto; overflow:auto; min-height:0; width:100%;
            }}
            .tbl-fs-scroll::-webkit-scrollbar {{ width:5px; height:5px; }}
            .tbl-fs-scroll::-webkit-scrollbar-track {{ background:transparent; }}
            .tbl-fs-scroll::-webkit-scrollbar-thumb {{ background:rgba(0,160,227,0.35); border-radius:999px; }}
            .tbl-fs-scroll table {{
              width:100% !important; border-collapse:collapse;
              color:#F4FAFF; font-family:Inter,'Segoe UI',Arial,sans-serif; font-size:0.90rem;
            }}
            
            .tbl-fs-scroll thead th {{
              position:sticky; top:0; z-index:2;
              background:linear-gradient(180deg,rgba(0,79,159,0.60),rgba(0,50,110,0.52));
              color:#DDEBFA; padding:0.72rem 0.75rem;
              border-bottom:2px solid rgba(0,160,227,0.45);
              font-size:0.82rem; font-weight:850; white-space:nowrap;
            }}
            .tbl-fs-scroll tbody td {{
              padding:0.62rem 0.75rem;
              border-bottom:1px solid rgba(255,255,255,0.05);
              font-size:0.90rem; color:#F4FAFF; vertical-align:middle;
            }}
            .tbl-fs-scroll tbody tr:nth-child(even) {{ background:rgba(255,255,255,0.035); }}
            .tbl-fs-scroll tbody tr:hover {{ background:rgba(0,140,220,0.12) !important; }}
            .tbl-fs-scroll .row-total {{
              background:linear-gradient(90deg,rgba(0,160,227,0.16),rgba(0,79,159,0.10)) !important;
              font-weight:900 !important;
              border-top:1px solid rgba(0,160,227,0.30) !important;
            }}
          `;
          pd.head.appendChild(st);
        }}

        const tableNode = shell.querySelector("table.sortable-table");
        if (!tableNode) return;
        const cloned = pd.importNode(tableNode, true);
        cloned.style.minWidth = "unset";
        cloned.style.tableLayout = "auto";

        const titleTxt = {repr(table_title or "")};

        const overlay = pd.createElement("div");
        overlay.id = "tbl-fs-overlay-{table_id}";
        overlay.className = "tbl-fs-overlay";

        const inner = pd.createElement("div");
        inner.className = "tbl-fs-inner";

        const topbar = pd.createElement("div");
        topbar.className = "tbl-fs-topbar";
        topbar.innerHTML = `<div class="tbl-fs-title">${{titleTxt}}</div>`;

        const closeBtn = pd.createElement("button");
        closeBtn.className = "tbl-fs-close";
        closeBtn.title = "Fermer";
        closeBtn.textContent = "×";
        topbar.appendChild(closeBtn);

        const scroll = pd.createElement("div");
        scroll.className = "tbl-fs-scroll";
        scroll.appendChild(cloned);

        inner.appendChild(topbar);
        inner.appendChild(scroll);
        overlay.appendChild(inner);

        function closeOverlay() {{
          overlay.remove();
          pd.body.style.overflow = "";
          pd.removeEventListener("keydown", escH);
        }}
        closeBtn.addEventListener("click", closeOverlay);
        overlay.addEventListener("click", function(ev) {{
          if (ev.target === overlay) closeOverlay();
        }});
        function escH(ev) {{ if (ev.key === "Escape") closeOverlay(); }}
        pd.addEventListener("keydown", escH);

        // ── Tri dans le fullscreen ──────────────────────────────
        setTimeout(function() {{
          var fsTable = pd.querySelector(".tbl-fs-scroll table");
          if (!fsTable) return;
          var fsThs = Array.from(fsTable.querySelectorAll("thead th"));
          var fsTbody = fsTable.querySelector("tbody");
          if (!fsTbody) return;

          function compareFsValues(a, b, kind, dir) {{
            var blankA = a === "" || a === "—";
            var blankB = b === "" || b === "—";
            if (blankA && blankB) return 0;
            if (blankA) return 1;
            if (blankB) return -1;
            if (kind === "number") {{
              var diff = Number(a) - Number(b);
              return dir === "asc" ? diff : -diff;
            }}
            var cmp = String(a).localeCompare(String(b), undefined, {{ numeric: true, sensitivity: "base" }});
            return dir === "asc" ? cmp : -cmp;
          }}

          fsThs.forEach(function(th, idx) {{
            th.style.cursor = "pointer";
            th.addEventListener("click", function() {{
              var kind = th.dataset.kind || "text";
              var current = th.dataset.sortDir || "none";
              var dir = current === "asc" ? "desc" : "asc";

              var rows = Array.from(fsTbody.querySelectorAll("tr"));
              rows.sort(function(ra, rb) {{
                var isTotal = function(r) {{ return r.classList.contains("row-total"); }};
                if (isTotal(ra) && !isTotal(rb)) return 1;
                if (!isTotal(ra) && isTotal(rb)) return -1;
                var ca = ra.children[idx];
                var cb = rb.children[idx];
                var a = ca ? (ca.dataset.sort || "") : "";
                var b = cb ? (cb.dataset.sort || "") : "";
                return compareFsValues(a, b, kind, dir);
              }});
              rows.forEach(function(r) {{ fsTbody.appendChild(r); }});

              fsThs.forEach(function(h, i) {{
                if (i === idx) {{
                  h.dataset.sortDir = dir;
                  h.style.cursor = "pointer";
                  var lbl = h.querySelector(".th-label") || h;
                  var ind = h.querySelector(".sort-indicator");
                  if (ind) ind.textContent = dir === "asc" ? "▲" : "▼";
                }} else {{
                  h.dataset.sortDir = "none";
                  var ind2 = h.querySelector(".sort-indicator");
                  if (ind2) ind2.textContent = "↕";
                }}
              }});
            }});
          }});
        }}, 80);
  

        pd.body.appendChild(overlay);
        pd.body.style.overflow = "hidden";

        requestAnimationFrame(function() {{
          requestAnimationFrame(function() {{
            var availH = inner.clientHeight - topbar.offsetHeight - 36;
            scroll.style.maxHeight = availH + "px";
          }});
        }});

      }} catch(e) {{ console.warn("Table fullscreen error:", e); }}
    }});
  }}

  // ── Tri colonnes ────────────────────────────────────────────────
  const tableNode = shell.querySelector("table.sortable-table");
  if (!tableNode) return;
  const hdrs = Array.from(tableNode.querySelectorAll("thead th"));
  const body = tableNode.querySelector("tbody");
  if (!body) return;
  let _wasResizing = false;

  hdrs.forEach((th, idx) => {{
    th.style.cursor = "pointer";
    th.addEventListener("click", (e) => {{
      if (_wasResizing) {{ _wasResizing = false; return; }}
      if (e.target.classList.contains("col-resizer")) return;
      const kind = th.dataset.kind || "text";
      const current = th.dataset.sortDir || "none";
      const dir = current === "asc" ? "desc" : "asc";
      const rows = Array.from(body.querySelectorAll("tr"));
      rows.sort((ra, rb) => {{
        const isTotal = (r) => r.classList.contains("row-total");
        if (isTotal(ra) && !isTotal(rb)) return 1;
        if (!isTotal(ra) && isTotal(rb)) return -1;
        const ca = ra.children[idx]; const cb = rb.children[idx];
        const a = ca ? (ca.dataset.sort || "") : "";
        const b = cb ? (cb.dataset.sort || "") : "";
        return compareValues(a, b, kind, dir);
      }});
      rows.forEach(r => body.appendChild(r));
      hdrs.forEach((h, i) => {{
        const ind = h.querySelector(".sort-indicator");
        if (!ind) return;
        if (i === idx) {{ ind.textContent = dir === "asc" ? "▲" : "▼"; h.dataset.sortDir = dir; }}
        else {{ ind.textContent = "↕"; h.dataset.sortDir = "none"; }}
      }});
    }});
  }});

  // ── Resize colonnes ─────────────────────────────────────────────
  const resizers = Array.from(tableNode.querySelectorAll(".col-resizer"));
  resizers.forEach((resizer) => {{
    resizer.addEventListener("mousedown", (e) => {{
      e.preventDefault(); e.stopPropagation();
      const th = resizer.closest("th");
      if (!th) return;
      const startX = e.clientX;
      const startWidth = th.getBoundingClientRect().width;
      resizer.classList.add("resizing");
      const onMove = (ev) => {{
        const newW = Math.max(40, startWidth + (ev.clientX - startX));
        th.style.width = th.style.minWidth = th.style.maxWidth = newW + "px";
        const ci = parseInt(th.dataset.colIndex, 10);
        const cols = tableNode.querySelectorAll("colgroup col");
        if (cols[ci]) cols[ci].style.width = newW + "px";
      }};
      const onUp = () => {{
        resizer.classList.remove("resizing");
        _wasResizing = true;
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
      }};
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    }});
  }});

}})();


// ── PNG export (canvas pur, sans librairie externe) ────────────
(function() {{
  var shell  = document.getElementById("{shell_id}");
  var pngBtn = document.getElementById("png-btn-{table_id}");
  if (!shell || !pngBtn) return;

  pngBtn.addEventListener("click", function(e) {{
    e.preventDefault();

    var tableNode = shell.querySelector("table.sortable-table");
    if (!tableNode) return;

    // ── 1. Collecter les données du tableau ──────────────────
    var headers = [];
    tableNode.querySelectorAll("thead th").forEach(function(th) {{
      // Prendre le texte du th-label si présent, sinon textContent brut
      var lbl = th.querySelector(".th-label");
      headers.push((lbl ? lbl.textContent : th.textContent).trim().replace(/↕|▲|▼/g, "").trim());
    }});

    var rows = [];
    tableNode.querySelectorAll("tbody tr").forEach(function(tr) {{
      var cells = [];
      tr.querySelectorAll("td").forEach(function(td) {{
        cells.push(td.textContent.trim());
      }});
      rows.push({{ cells: cells, isTotal: tr.classList.contains("row-total") }});
    }});

    // ── 2. Calcul des largeurs de colonnes ────────────────────
    var scale      = 2;
    var padH       = 32;   // padding horizontal intérieur cellule
    var padV       = 14;   // padding vertical
    var fontSize   = 13;
    var titleSize  = 15;
    var rowH       = fontSize + padV * 2;
    var headerH    = fontSize + padV * 2 + 4;
    var titleH     = titleSize + 28;

    // Canvas temporaire pour mesurer les textes
    var tmpCanvas  = document.createElement("canvas");
    var tmpCtx     = tmpCanvas.getContext("2d");
    tmpCtx.font    = "bold " + fontSize + "px Segoe UI, Arial, sans-serif";

    var colWidths = headers.map(function(h) {{
      return Math.max(tmpCtx.measureText(h).width + padH * 2, 80);
    }});

    tmpCtx.font = fontSize + "px Segoe UI, Arial, sans-serif";
    rows.forEach(function(row) {{
      row.cells.forEach(function(cell, ci) {{
        var w = tmpCtx.measureText(String(cell)).width + padH * 2;
        if (w > colWidths[ci]) colWidths[ci] = w;
      }});
    }});

    var totalW = colWidths.reduce(function(a, b) {{ return a + b; }}, 0);
    var totalH = titleH + headerH + rows.length * rowH + 16;

    // ── 3. Dessiner ───────────────────────────────────────────
    var canvas    = document.createElement("canvas");
    canvas.width  = totalW * scale;
    canvas.height = totalH * scale;
    var ctx       = canvas.getContext("2d");
    ctx.scale(scale, scale);

    // Fond blanc
    ctx.fillStyle = "#FFFFFF";
    ctx.fillRect(0, 0, totalW, totalH);

    // Titre
    var titleEl = shell.querySelector(".table-title");
    var titleTxt = titleEl ? titleEl.textContent.trim() : "{html_lib.escape(table_title or '', quote=True)}";
    ctx.fillStyle  = "#0B1220";
    ctx.font       = "bold " + titleSize + "px Segoe UI, Arial, sans-serif";
    ctx.fillText(titleTxt, 16, titleSize + 12);

    // Ligne sous le titre
    ctx.strokeStyle = "rgba(0,160,227,0.35)";
    ctx.lineWidth   = 1;
    ctx.beginPath();
    ctx.moveTo(16, titleH - 4);
    ctx.lineTo(totalW - 16, titleH - 4);
    ctx.stroke();

    // En-têtes
    var x = 0;
    headers.forEach(function(h, ci) {{
      var w = colWidths[ci];
      ctx.fillStyle = "#004F9F";
      ctx.fillRect(x, titleH, w, headerH);
      // Border bottom header
      ctx.fillStyle = "#00A0E3";
      ctx.fillRect(x, titleH + headerH - 2, w, 2);
      // Séparateur vertical
      if (ci > 0) {{
        ctx.fillStyle = "rgba(255,255,255,0.15)";
        ctx.fillRect(x, titleH, 1, headerH);
      }}
      ctx.fillStyle  = "#FFFFFF";
      ctx.font       = "bold " + fontSize + "px Segoe UI, Arial, sans-serif";
      ctx.fillText(h, x + padH, titleH + padV + fontSize);
      x += w;
    }});

    // Lignes de données
    rows.forEach(function(row, ri) {{
      var y  = titleH + headerH + ri * rowH;
      var bg = row.isTotal
        ? "#E8F4FD"
        : (ri % 2 === 1 ? "#F5F8FC" : "#FFFFFF");

      x = 0;
      row.cells.forEach(function(cell, ci) {{
        var w = colWidths[ci];
        // Fond de cellule
        ctx.fillStyle = bg;
        ctx.fillRect(x, y, w, rowH);
        // Border bottom
        ctx.fillStyle = "#E2E8F0";
        ctx.fillRect(x, y + rowH - 1, w, 1);
        // Texte
        var isNum = !isNaN(parseFloat(String(cell).replace(/\s/g, "").replace(",", ".")));
        var isNeg = isNum && parseFloat(String(cell).replace(/\s/g, "").replace(",", ".")) < 0;
        var isPos = isNum && parseFloat(String(cell).replace(/\s/g, "").replace(",", ".")) > 0;
        ctx.fillStyle = row.isTotal
          ? "#0B3A6E"
          : (isNeg ? "#DC2626" : (isPos && ci > 0 ? "#15803D" : "#0B1220"));
        ctx.font = (row.isTotal ? "bold " : "") + fontSize + "px Segoe UI, Arial, sans-serif";
        // Alignement : numbers à droite, texte à gauche
        var txt     = String(cell);
        var txtW    = ctx.measureText(txt).width;
        var txt_x   = isNum ? (x + w - padH) : (x + padH);
        ctx.textAlign = isNum ? "right" : "left";
        ctx.fillText(txt, txt_x, y + padV + fontSize);
        ctx.textAlign = "left";
        x += w;
      }});
    }});

    // Border globale
    ctx.strokeStyle = "rgba(0,160,227,0.30)";
    ctx.lineWidth   = 1;
    ctx.strokeRect(0.5, 0.5, totalW - 1, totalH - 1);

    // ── 4. Télécharger ────────────────────────────────────────
    var link      = document.createElement("a");
    link.download = "{safe_title}.png";
    link.href     = canvas.toDataURL("image/png");
    document.body.appendChild(link);
    link.click();
    document.body.removeChild(link);
  }});
}})();



{excel_dl_js}
</script>
"""



def render_html_table(
    df: pd.DataFrame,
    *,
    title: str,
    label_col: str,
    numeric_cols: list[str],
    subtitle: str = "",
    show_total: bool = False,
    hide_all_zero_rows: bool = False,
    table_height: int | None = None,        # ← NOUVEAU
) -> None:
    if df is None or df.empty:
        st.info("Aucune donnée.")
        return

    x = df.copy()
    if label_col in x.columns:
        total_mask = x[label_col].astype(str).str.strip().str.lower().eq("total")
        body = x.loc[~total_mask].copy()
    else:
        body = x.copy()

    num_existing = [c for c in numeric_cols if c in body.columns]
    if num_existing:
        body[num_existing] = body[num_existing].apply(pd.to_numeric, errors="coerce")

    if hide_all_zero_rows and num_existing:
        zero_mask = body[num_existing].fillna(0).abs().sum(axis=1).eq(0)
        body = body.loc[~zero_mask].copy()

    if show_total and label_col in body.columns:
        total_row = {c: "" for c in body.columns}
        total_row[label_col] = "Total"
        for c in num_existing:
            total_row[c] = pd.to_numeric(body[c], errors="coerce").sum(min_count=1)
        x = pd.concat([body, pd.DataFrame([total_row])], ignore_index=True)
    else:
        x = body

    base_cols = list(x.columns)
    cols_spec = []
    for c in base_cols:
        if c == label_col:
            cols_spec.append(
                {
                    "key": c,
                    "label": str(c),
                    "kind": "text",
                    "width": "34%",
                    "align": "left",
                    "max_lines": 3,
                    "font_size": "1.0rem",
                }
            )

        elif c in numeric_cols:
            cols_spec.append(
                {
                    "key": c,
                    "label": str(c),
                    "kind": "number",
                    "width": "16%",
                    "align": "center",
                    "max_lines": 1,
                }
            )

        else:
            cols_spec.append(
                {
                    "key": c,
                    "label": str(c),
                    "kind": "text",
                    "width": "16%",
                    "align": "left",
                    "max_lines": 2,
                }
            )

    html_table = _build_sortable_html_table(
        x,
        cols_spec,
        table_title=title,
        subtitle=subtitle,
        empty_message="No data available.",
    )

    height = table_height if table_height is not None else min(850, 120 + (max(len(x), 1) * 30))
    components.html(html_table, height=height, scrolling=True)




# =============================================================================
# EXCEL REPORT EXPORT
# =============================================================================
def _request_cube_excel_export() -> None:
    st.session_state["_cube_excel_export_requested"] = True


def _build_cube_report_excel(
    active_section: str,
    auth: dict[str, Any],
) -> bytes:
    import io
    from openpyxl.chart import BarChart, LineChart, Reference
    from openpyxl.styles import Font, PatternFill

    sections: list[tuple[str, pd.DataFrame, str]] = []

    if active_section == "Overview":
        strategies = (
            STRATEGIES_ALL
            if auth.get("level") == "admin"
            else auth.get("strategies", STRATEGIES_ALL)
        )
        sections.append(
            (
                "Overview",
                build_overview_table_from_tabular(
                    OVERVIEW_FILE,
                    strategies,
                ),
                "bar",
            )
        )
        sections.append(
            (
                "Groups Summary",
                build_groups_summary_table(OVERVIEW_FILE),
                "bar",
            )
        )
        sections.extend(
            [
                (
                    "Year Flows",
                    load_year_flows(
                        str(OVERVIEW_FILE),
                        _mtime(OVERVIEW_FILE),
                    ),
                    "line",
                ),
                (
                    "Year AUM",
                    load_year_aum(
                        str(OVERVIEW_FILE),
                        _mtime(OVERVIEW_FILE),
                    ),
                    "line",
                ),
            ]
        )

    elif active_section == "Desk Flows":
        strategy = st.session_state.get(
            "sfa_strategy",
            STRATEGIES_ALL[0],
        )

        for block in ("Funds", "Client", "Country"):
            sections.append(
                (
                    f"{block} Analysis",
                    build_strategy_detail_table(
                        OVERVIEW_FILE,
                        block,
                        strategy,
                    ),
                    "bar",
                )
            )

        year_flows = load_year_flows(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
        year_aum = load_year_aum(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
        sections.extend(
            [
                (
                    "Year Flows",
                    year_flows[
                        year_flows["Strategy"].eq(strategy)
                    ],
                    "line",
                ),
                (
                    "Year AUM",
                    year_aum[
                        year_aum["Strategy"].eq(strategy)
                    ],
                    "line",
                ),
            ]
        )

        management = load_management_strategy(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
        sections.append(
            (
                "Desk Composition",
                management[
                    management["Desk"].eq(strategy)
                ],
                "bar",
            )
        )

    elif active_section == "Strategy Flows":
        data = load_flows_data(FLOWS_FILE)
        selected_fund = st.session_state.get(
            "flows_fund_sel",
            "",
        )
        aggregated_client = aggregate_flows(
            data,
            by_country=False,
        )
        aggregated_country = aggregate_flows(
            data,
            by_country=True,
        )
        year_funds = load_year_funds(
            str(FLOWS_FILE),
            _mtime(FLOWS_FILE),
        )
        aum_funds = load_aum_funds(
            str(FLOWS_FILE),
            _mtime(FLOWS_FILE),
        )
        sections.extend(
            [
                (
                    "Client Analysis",
                    aggregated_client[
                        aggregated_client["Compartment Name"].eq(
                            selected_fund
                        )
                    ],
                    "bar",
                ),
                (
                    "Country Analysis",
                    aggregated_country[
                        aggregated_country["Compartment Name"].eq(
                            selected_fund
                        )
                    ],
                    "bar",
                ),
                (
                    "Quarterly Flows",
                    year_funds[
                        year_funds["Fund"].eq(selected_fund)
                    ],
                    "line",
                ),
                (
                    "Annual Flows and AUM",
                    aum_funds[
                        aum_funds["Fund"].eq(selected_fund)
                    ],
                    "line",
                ),
            ]
        )

    output = io.BytesIO()

    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        report = pd.DataFrame(
            {
                "Report": ["Cube Overview V2"],
                "Section": [active_section],
                "Generated at": [
                    datetime.datetime.now().isoformat(
                        timespec="seconds"
                    )
                ],
            }
        )
        report.to_excel(
            writer,
            sheet_name="Report",
            index=False,
        )

        for index, (title, dataframe, chart_type) in enumerate(
            sections,
            start=1,
        ):
            if dataframe is None or dataframe.empty:
                continue

            sheet_name = re.sub(
                r"[\\/*?:\[\]]",
                "_",
                str(title),
            )[:31] or f"Data {index}"

            if sheet_name in writer.book.sheetnames:
                sheet_name = f"{sheet_name[:27]}_{index}"

            dataframe.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
            )

            worksheet = writer.book[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions

            for cell in worksheet[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill(
                    fill_type="solid",
                    fgColor="004F9F",
                )

            numeric_columns = [
                column
                for column in dataframe.columns
                if pd.api.types.is_numeric_dtype(
                    dataframe[column]
                )
            ]

            if numeric_columns and len(dataframe) > 0:
                label_index = 1
                numeric_indexes = [
                    dataframe.columns.get_loc(column) + 1
                    for column in numeric_columns[:6]
                ]
                chart = (
                    LineChart()
                    if chart_type == "line"
                    else BarChart()
                )
                chart.title = title
                chart.style = 10
                chart.height = 8
                chart.width = 16
                chart.legend.position = "b"

                for numeric_index in numeric_indexes:
                    chart.add_data(
                        Reference(
                            worksheet,
                            min_col=numeric_index,
                            max_col=numeric_index,
                            min_row=1,
                            max_row=len(dataframe) + 1,
                        ),
                        titles_from_data=True,
                    )

                chart.set_categories(
                    Reference(
                        worksheet,
                        min_col=label_index,
                        min_row=2,
                        max_row=len(dataframe) + 1,
                    )
                )
                worksheet.add_chart(chart, "J2")

            for column_cells in worksheet.columns:
                width = max(
                    len(str(cell.value))
                    if cell.value is not None
                    else 0
                    for cell in column_cells
                )
                worksheet.column_dimensions[
                    column_cells[0].column_letter
                ].width = min(
                    max(width + 2, 12),
                    42,
                )

    output.seek(0)
    return output.getvalue()


# =============================================================================
# FLUID GLASS KPI FOR FLOWS
# =============================================================================
def _render_flows_glass_card(ov_all: pd.DataFrame) -> None:
    ytd = pd.to_numeric(ov_all.get("Flows YTD (M€)", pd.Series(dtype=float)), errors="coerce").sum()
    mtd = pd.to_numeric(ov_all.get("Flows MTD (M€)", pd.Series(dtype=float)), errors="coerce").sum()
    wtd = pd.to_numeric(ov_all.get("Flows WTD (M€)", pd.Series(dtype=float)), errors="coerce").sum()
    aum = pd.to_numeric(ov_all.get("AUM (M€)", pd.Series(dtype=float)), errors="coerce").sum()

    st.markdown(
        f"""
<div class="flows-hero" style="margin: 0.20rem 0 0.95rem 0;">
  <div style="font-size:0.78rem; color:rgba(244,250,255,0.66); line-height:1.1;">
    Flows
  </div>
  <div style="display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:0.8rem; margin-top:0.75rem;">
    <div class="kpi-card">
      <div class="kpi-label">AUM</div>
      <div class="kpi-value">{aum:,.1f}</div>
      <div class="kpi-sub">M€</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">YTD</div>
      <div class="kpi-value">{ytd:,.1f}</div>
      <div class="kpi-sub">M€</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">MTD</div>
      <div class="kpi-value">{mtd:,.1f}</div>
      <div class="kpi-sub">M€</div>
    </div>
    <div class="kpi-card">
      <div class="kpi-label">WTD</div>
      <div class="kpi-value">{wtd:,.1f}</div>
      <div class="kpi-sub">M€</div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# CHART HELPERS
# =============================================================================
def _dark_layout(
    fig: go.Figure,
    *,
    height: int | None = None,
    y_title: str = "",
    x_title: str = "",
    title_text: str | None = None,
    legend: bool = True,
    y_tickformat: str | None = None,
) -> go.Figure:
    return _apply_chart_aesthetics(
        fig,
        height=height or 380,
        title_text=title_text,
        y_title=y_title,
        x_title=x_title,
        legend=legend,
        y_tickformat=y_tickformat,
        right_margin=90,
    )



def make_groups_bar(df: pd.DataFrame, y_col: str, title: str) -> go.Figure:
    """Graphique horizontal par groupe — même style que make_overview_bar."""
    x = df[["Group", y_col]].copy()
    x = x[~x["Group"].astype(str).map(_norm_key).eq("total")].copy()
    x[y_col] = pd.to_numeric(x[y_col], errors="coerce")
    x = x.dropna(subset=[y_col])

    fig = go.Figure()
    if x.empty:
        return _dark_layout(fig, height=340, title_text=title, y_title="Flows (M€)", legend=False)

    x = x.sort_values(y_col, ascending=True).reset_index(drop=True)



    pos = x[x[y_col] >= 0].copy().sort_values(y_col, ascending=False).reset_index(drop=True)
    neg = x[x[y_col] < 0].copy().sort_values(y_col, ascending=True).reset_index(drop=True)

    if not pos.empty:
        pos_colors = _gradient(THEME["primary_dark"], "#DCEEFF", len(pos))
        fig.add_trace(
            go.Bar(
                x=pos[y_col],
                y=pos["Group"],
                orientation="h",
                marker=dict(color=pos_colors, line=dict(width=0)),
                text=pos[y_col].map(lambda v: f"{v:,.2f} M€"),
                textposition="outside",
                cliponaxis=False,
                hovertemplate="%{y}<br>Flows: %{x:,.2f} M€<extra></extra>",
                showlegend=False,
                textfont=dict(size=12, color="#B9D6EE"),
            )
        )

    if not neg.empty:
        neg_colors = _gradient(THEME["danger"], "#FDE8E8", len(neg))
        fig.add_trace(
            go.Bar(
                x=neg[y_col],
                y=neg["Group"],
                orientation="h",
                marker=dict(color=neg_colors, line=dict(width=0)),
                text=neg[y_col].map(lambda v: f"{v:,.2f} M€"),
                textposition="inside",
                cliponaxis=False,
                hovertemplate="%{y}<br>Flows: %{x:,.2f} M€<extra></extra>",
                showlegend=False,
                textfont=dict(size=12, color="white"),
            )
        )

    abs_max = float(x[y_col].abs().max()) if x[y_col].notna().any() else 1.0
    pad = abs_max * 0.22
    x_min = float(x[y_col].min())
    x_max = float(x[y_col].max())
    left = x_min - pad if x_min < 0 else -pad
    right = x_max + pad if x_max > 0 else pad

    n_groups = len(x)
    height = max(320, 60 + n_groups * 52)

    _apply_chart_aesthetics(
        fig,
        height=height,
        title_text=title,
        y_title="",
        x_title="Flows (M€)",
        legend=False,
        right_margin=80,
    )
    fig.update_xaxes(automargin=True, range=[left, right], tickfont=dict(size=12))
    fig.update_yaxes(
        automargin=True,
        tickfont=dict(size=13, color="#F4FAFF"),
        categoryorder="array",
        categoryarray=x["Group"].tolist(),
    )
    return fig


def make_overview_bar(df: pd.DataFrame, y_col: str, title: str) -> go.Figure:
    x = df[["Strategy", y_col]].copy()
    x = x[~x["Strategy"].astype(str).map(_norm_key).eq("total")].copy()
    x[y_col] = pd.to_numeric(x[y_col], errors="coerce")
    x = x.dropna(subset=[y_col])

    fig = go.Figure()
    if x.empty:
        return _dark_layout(fig, height=380, title_text=title, y_title="Flows (M€)", legend=False)

    x["Strategy"] = x["Strategy"].astype(str).map(lambda t: _wrap_label(t, max_len=32))
    x = x.sort_values(y_col, ascending=True).reset_index(drop=True)

    pos = x[x[y_col] >= 0].copy().sort_values(y_col, ascending=False).reset_index(drop=True)
    neg = x[x[y_col] < 0].copy().sort_values(y_col, ascending=True).reset_index(drop=True)

    if not pos.empty:
        pos_colors = _gradient(THEME["primary_dark"], "#DCEEFF", len(pos))
        fig.add_trace(
            go.Bar(
                x=pos[y_col],
                y=pos["Strategy"],
                orientation="h",
                marker=dict(color=pos_colors, line=dict(width=0)),
                text=pos[y_col].map(lambda v: f"{v:.2f} M€"),
                textposition="outside",
                cliponaxis=False,
                hovertemplate="%{y}<br>Flows: %{x:.2f} M€<extra></extra>",
                showlegend=False,
                textfont=dict(size=12, color="#B9D6EE"),
            )
        )

    if not neg.empty:
        neg_colors = _gradient(THEME["danger"], "#FDE8E8", len(neg))
        fig.add_trace(
            go.Bar(
                x=neg[y_col],
                y=neg["Strategy"],
                orientation="h",
                marker=dict(color=neg_colors, line=dict(width=0)),
                text=neg[y_col].map(lambda v: f"{v:.2f} M€"),
                textposition="inside",
                cliponaxis=False,
                hovertemplate="%{y}<br>Flows: %{x:.2f} M€<extra></extra>",
                showlegend=False,
                textfont=dict(size=12, color="white"),
            )
        )

    abs_max = float(x[y_col].abs().max()) if x[y_col].notna().any() else 1.0
    pad = abs_max * 0.14
    x_min = float(x[y_col].min())
    x_max = float(x[y_col].max())
    left = x_min - pad if x_min < 0 else -pad
    right = x_max + pad if x_max > 0 else pad

    n_bars = len(x)
    height = max(460, 80 + n_bars * 48)

    _apply_chart_aesthetics(
        fig,
        height=height,
        title_text=title,

        y_title="",
        x_title="Flows (M€)",
        legend=False,
        right_margin=70,
    )
    fig.update_xaxes(automargin=True, range=[left, right], tickfont=dict(size=12))
    fig.update_yaxes(automargin=True, tickfont=dict(size=11), categoryorder="array", categoryarray=x["Strategy"].tolist())
    return fig

def _build_top_bottom_html_chart(
    df: pd.DataFrame,
    col: str,
    label_col: str,
    title: str,
    top: bool = True,
    n: int = 10,
) -> str:
    """
    Graphique Top/Bottom en HTML pur — barres horizontales, style liquid glass.
    """
    if df is None or df.empty or col not in df.columns or label_col not in df.columns:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data available.</div>"

    x = df[[label_col, col]].copy()
    x = x[~x[label_col].astype(str).map(_norm_key).eq("total")].copy()
    x[col] = pd.to_numeric(x[col], errors="coerce").fillna(0.0)

    if top:
        data = (
            x[x[col] > 0]
            .sort_values(col, ascending=False)
            .head(n)
            .reset_index(drop=True)
        )
        bar_color = "#00A0E3"
        bar_color_dim = "#004F9F"
        sign = "+"
    else:
        data = (
            x[x[col] < 0]
            .sort_values(col, ascending=True)
            .head(n)
            .reset_index(drop=True)
        )
        bar_color = "#FF6B6B"
        bar_color_dim = "#C94F39"
        sign = ""

    if data.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data.</div>"

    max_abs = float(data[col].abs().max()) or 1.0

    # ── Dimensions ───────────────────────────────────────────────

    row_h      = 44
    pad_top    = 10   # plus de titre SVG → réduire l'espace en haut
    pad_bottom = 18
    pad_left   = 14
    pad_right  = 14
    label_w    = 200
    bar_area_w = 220   # ← réduit pour laisser de la place à la valeur
    value_w    = 110   # ← agrandi pour que la valeur soit toujours visible
    chart_w    = pad_left + label_w + bar_area_w + value_w + pad_right
    chart_h    = pad_top + n * row_h + pad_bottom


    # ── Gradient colors ──────────────────────────────────────────
    colors = [
        _interp_hex(bar_color, bar_color_dim, i / max(n - 1, 1))
        for i in range(n)
    ]

    # ── SVG ──────────────────────────────────────────────────────
    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_w}" height="{chart_h}" '
        f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )
    # Titre retiré du SVG (affiché par le wrapper _wrap_chart_with_controls)


    tooltips: list[str] = []   # ← DÉCLARATION ICI

    for i, row in data.iterrows():
        label = str(row[label_col])
        val   = float(row[col])
        color = colors[i % len(colors)]

        y_center = pad_top + i * row_h + row_h // 2



        y_text   = y_center + 5

        # ── Dimensions barre (définies ICI avant tout usage) ─────
        bar_max_w = bar_area_w - 12
        bar_w     = max(3, int(abs(val) / max_abs * bar_max_w))
        bar_h     = 18
        bar_y     = y_center - bar_h // 2
        bar_x_start = pad_left + label_w + 6

        # Fond de ligne alterné
        if i % 2 == 0:
            svg.append(
                f'<rect x="0" y="{pad_top + i * row_h}" '
                f'width="{chart_w}" height="{row_h}" '
                f'fill="rgba(255,255,255,0.025)" rx="0"/>'
            )

        # Label (tronqué si trop long) avec tooltip nom complet
        short_label = label[:32] + "…" if len(label) > 32 else label
        tid_lbl = f"tip_lbl_{i}"
        svg.append(
            f'<text x="{pad_left + label_w - 8}" y="{y_text}" '
            f'text-anchor="end" font-size="11" '
            f'fill="rgba(244,250,255,0.88)" '
            f'data-full="{html_lib.escape(label, quote=True)}" '
            f'class="lbl-truncated" '
            f'style="cursor:default;" '
            f'onmouseenter="showTip(\'{tid_lbl}\')" '
            f'onmouseleave="hideTip(\'{tid_lbl}\')">'
            f'{html_lib.escape(short_label)}</text>'
        )


        # Tooltip nom complet (maintenant bar_h est connu)
        tip_lx = pad_left + label_w - 8
        tip_ly = y_center - bar_h // 2
        tip_w  = min(len(label) * 7 + 20, 340)
        # ── Tooltip nom complet avec retour à la ligne ────────────
        max_chars_per_line = 38
        words = label.split(" ")
        tip_lines: list[str] = []
        cur_line = ""
        for w in words:
            test = (cur_line + " " + w).strip()
            if len(test) > max_chars_per_line and cur_line:
                tip_lines.append(cur_line)
                cur_line = w
            else:
                cur_line = test
        if cur_line:
            tip_lines.append(cur_line)

        tip_line_h = 16
        tip_pad    = 8
        tip_box_h  = len(tip_lines) * tip_line_h + tip_pad * 2
        tip_box_w  = min(max(len(l) for l in tip_lines) * 7 + 20, 340)
        # Positionner à droite du label, mais jamais hors du SVG
        tip_box_x = min(pad_left + label_w + 10, chart_w - tip_box_w - 4)
        tip_box_x = max(tip_box_x, 2)  # jamais < 0
        tip_box_y = max(tip_ly - tip_box_h // 2, pad_top)


        tip_svg = (
            f'<g id="{tid_lbl}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_box_x:.1f}" y="{tip_box_y:.1f}" '
            f'width="{tip_box_w}" height="{tip_box_h}" rx="6" '
            f'fill="rgba(10,15,26,0.96)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
        )
        for li, line_txt in enumerate(tip_lines):
            line_y = tip_box_y + tip_pad + (li + 1) * tip_line_h - 2
            tip_svg += (
                f'<text x="{tip_box_x + tip_pad:.1f}" y="{line_y:.1f}" '
                f'font-size="11" fill="#F4FAFF">'
                f'{html_lib.escape(line_txt)}</text>'
            )
        tip_svg += '</g>'
        tooltips.append(tip_svg)


        # Séparateur vertical
        svg.append(
            f'<line x1="{pad_left + label_w}" y1="{pad_top + i * row_h + 6}" '
            f'x2="{pad_left + label_w}" y2="{pad_top + (i+1) * row_h - 6}" '
            f'stroke="rgba(255,255,255,0.12)" stroke-width="1"/>'
        )

        # Barre
        svg.append(
            f'<rect x="{bar_x_start}" y="{bar_y}" '
            f'width="{bar_w}" height="{bar_h}" '
            f'fill="{color}" rx="4" opacity="0.90"/>'
        )

        # Valeur
        val_str = f"{sign}{val:,.1f}".replace(",", "\u00a0") + " M€"
        val_x   = min(bar_x_start + bar_w + 8, chart_w - value_w + 4)
        val_color = "#33C481" if val > 0 else "#FF6B6B"
        svg.append(
            f'<text x="{val_x}" y="{y_text}" '
            f'font-size="11" font-weight="bold" '
            f'fill="{val_color}">{html_lib.escape(val_str)}</text>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")


    excel_rows = [
        {label_col: str(row[label_col]), col: round(float(row[col]), 2)}
        for _, row in data.iterrows()
    ]
    svg_content = "".join(svg)
    return _wrap_chart_with_controls(
        svg_html=svg_content,
        title=title,
        excel_rows=excel_rows,
        excel_filename=f"{'top' if top else 'bottom'}_{col[:20]}.xlsx",
    )




def make_type_pie(df: pd.DataFrame, period: str, title: str, *, label_col: str) -> go.Figure:
    # Utiliser AUM si disponible, sinon Flows
    aum_col = f"{period} AUM"
    flows_col = f"{period} Flows"
    col = aum_col if aum_col in df.columns else flows_col

    fig = go.Figure()
    if df is None or df.empty or col not in df.columns or label_col not in df.columns:
        return _dark_layout(fig, title_text=title, y_title="", height=420, legend=False)

    x = df[[label_col, col]].copy()
    x = x[~x[label_col].astype(str).map(_norm_key).eq("total")].copy()
    x[col] = pd.to_numeric(x[col], errors="coerce").fillna(0.0)
    x[label_col] = x[label_col].astype(str).map(_norm_spaces)

    x = x.groupby(label_col, dropna=False, as_index=False)[col].sum()


    # ── Séparer positifs et négatifs ──────────────────────────────
    pos = x[x[col] > 0].copy().sort_values(col, ascending=False)
    neg = x[x[col] < 0].copy().sort_values(col, ascending=True)

    # Si tout est négatif → inverser les valeurs pour les afficher
    if pos.empty and not neg.empty:
        neg[col] = neg[col].abs()
        pos = neg.copy()
        neg = pd.DataFrame(columns=[label_col, col])

    # Si mix positif/négatif → ajouter une ligne "Outflows" qui résume les négatifs
    if not neg.empty:
        outflows_sum = float(neg[col].abs().sum())
        outflows_row = pd.DataFrame([{label_col: f"Outflows ({len(neg)} types)", col: outflows_sum}])
        pos = pd.concat([pos, outflows_row], ignore_index=True)

    top10 = pos.head(10).copy()
    rest = pos.iloc[10:]
    if not rest.empty:
        top10 = pd.concat([top10, pd.DataFrame([{label_col: "Others", col: rest[col].sum()}])], ignore_index=True)

    # Garde uniquement les valeurs positives (px.pie ne supporte pas les négatifs)
    top10 = top10[top10[col] > 0].copy()
    if top10.empty:
        return _dark_layout(fig, title_text=title, y_title="", height=420, legend=False)


    fig = px.pie(top10, names=label_col, values=col, title=title, hole=0.35, template="plotly_dark")
    fig.update_layout(
        height=420,
        margin=dict(l=10, r=10, t=40, b=10),
        legend_title_text="",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#FFFFFF"),
        legend=dict(font=dict(color="#FFFFFF")),
        title=dict(font=dict(color="#FFFFFF")),
    )
    fig.update_traces(
        textinfo="percent+label",
        marker=dict(line=dict(color="rgba(255,255,255,0.18)", width=1)),
        textfont=dict(color="#FFFFFF"),
    )

    # ── Masquer les labels < 1% ───────────────────────────────────
    total = float(top10[col].abs().sum())
    if total > 0:
        custom_text = []
        for _, row in top10.iterrows():
            pct = abs(float(row[col])) / total
            if pct < 0.01:
                custom_text.append("")
            else:
                lbl = str(row[label_col])
                custom_text.append(f"{lbl}<br>{pct:.1%}")
        fig.update_traces(
            text=custom_text,
            textinfo="text",
        )

    return fig


# =============================================================================
# BANNER
# =============================================================================
@st.cache_data(show_spinner=False)
def load_last_update_date(path_str: str, mtime: float) -> datetime.date | None:
    path = Path(path_str)
    if not path.exists():
        return None

    try:
        df = pd.read_excel(path, sheet_name="Date", engine="openpyxl", header=None, usecols="A")
    except Exception:
        return None

    if df is None or df.empty:
        return None

    col = df.iloc[:, 0].copy()
    col_text = col.astype(str).map(_norm_spaces).str.lower()

    gt_mask = col_text.eq("grand total")
    if gt_mask.any():
        stop_idx = int(gt_mask.idxmax())
        if stop_idx <= 0:
            stop_idx = len(df)
    else:
        stop_idx = len(df)

    def _coerce_date_cell(v: Any) -> datetime.date | None:
        if v is None or (isinstance(v, float) and np.isnan(v)):
            return None
        try:
            d = pd.to_datetime(v, errors="coerce", dayfirst=True)
            if pd.notna(d):
                return d.date()
        except Exception:
            pass
        try:
            if isinstance(v, (int, float, np.integer, np.floating)):
                d = pd.to_datetime("1899-12-30") + pd.to_timedelta(float(v), unit="D")
                if pd.notna(d):
                    return d.date()
        except Exception:
            pass
        try:
            s = str(v).strip()
            if not s or s.lower() in {"nan", "none"}:
                return None
            d = pd.to_datetime(s, errors="coerce", dayfirst=True)
            if pd.notna(d):
                return d.date()
        except Exception:
            pass
        return None

    candidates = col.iloc[:stop_idx].dropna().tolist()
    for raw in reversed(candidates):
        d = _coerce_date_cell(raw)
        if d is not None:
            return d

    return None


def render_last_update_banner() -> None:
    d = None
    try:
        d = load_last_update_date(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        d = None

    value = d.strftime("%d/%m/%Y") if d else "—"
    st.markdown(
        f"""
<div class="flows-hero" style="margin: 0.15rem 0 0.85rem 0;">
  <div style="font-size:0.78rem; color:rgba(244,250,255,0.66); line-height:1.1;">
    Last Update
  </div>
  <div style="font-size:1.0rem; font-weight:800; color:#DDF7FF; line-height:1.15; margin-top:0.2rem;">
    {value}
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

# =============================================================================
# DATA LOADERS
# =============================================================================


@st.cache_data(show_spinner=False)
def load_fund_tabular_sheet(path_str: str, mtime: float, sheet_name: str) -> pd.DataFrame:
    path = Path(path_str)
    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl", header=OVERVIEW_HEADER)
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]

    strategy_col = OV_STRATEGY_COL_PREFERRED if OV_STRATEGY_COL_PREFERRED in df.columns else df.columns[0]
    aum_col = _find_col(df, OV_AUM_COL_PREFERRED, ["aum"])
    flows_col = _find_col(df, OV_FLOWS_COL_PREFERRED, ["net flows", "flows"])

    out = pd.DataFrame()
    out["Strategy"] = df[strategy_col].map(_norm_spaces)
    out["__key__"] = out["Strategy"].map(_norm_key)
    out["AUM_EUR"] = df[aum_col].map(_to_num) if aum_col is not None else np.nan
    out["FLOWS_EUR"] = df[flows_col].map(_to_num) if flows_col is not None else np.nan

    out = out[out["__key__"].str.len().gt(0)].copy()
    out = out[~out["__key__"].isin({"grand total", "total"})].copy()
    return out


def build_overview_table_from_tabular(path: Path, strategies: list[str]) -> pd.DataFrame:
    ytd = load_fund_tabular_sheet(str(path), _mtime(path), FUND_SHEETS["YTD"])
    mtd = load_fund_tabular_sheet(str(path), _mtime(path), FUND_SHEETS["MTD"])
    wtd = load_fund_tabular_sheet(str(path), _mtime(path), FUND_SHEETS["WTD"])

    keys = [_norm_key(s) for s in strategies]

    ytd_g = ytd[ytd["__key__"].isin(keys)].groupby("__key__", dropna=False).agg(
        AUM_EUR=("AUM_EUR", "sum"),
        FLOWS_EUR=("FLOWS_EUR", "sum"),
    )
    mtd_g = mtd[mtd["__key__"].isin(keys)].groupby("__key__", dropna=False).agg(FLOWS_EUR=("FLOWS_EUR", "sum"))
    wtd_g = wtd[wtd["__key__"].isin(keys)].groupby("__key__", dropna=False).agg(FLOWS_EUR=("FLOWS_EUR", "sum"))

    out = pd.DataFrame({"Strategy": strategies})
    out["__key__"] = out["Strategy"].map(_norm_key)

    out["AUM (M€)"] = out["__key__"].map(lambda k: ytd_g.loc[k, "AUM_EUR"] if k in ytd_g.index else np.nan)
    out["Flows YTD (M€)"] = out["__key__"].map(lambda k: ytd_g.loc[k, "FLOWS_EUR"] if k in ytd_g.index else np.nan)
    out["Flows MTD (M€)"] = out["__key__"].map(lambda k: mtd_g.loc[k, "FLOWS_EUR"] if k in mtd_g.index else np.nan)
    out["Flows WTD (M€)"] = out["__key__"].map(lambda k: wtd_g.loc[k, "FLOWS_EUR"] if k in wtd_g.index else np.nan)

    out["AUM (M€)"] = _to_millions_series(out["AUM (M€)"])
    out["Flows YTD (M€)"] = _to_millions_series(out["Flows YTD (M€)"])
    out["Flows MTD (M€)"] = _to_millions_series(out["Flows MTD (M€)"])
    out["Flows WTD (M€)"] = _to_millions_series(out["Flows WTD (M€)"])

    return out.drop(columns=["__key__"])



def build_groups_summary_table(path: Path) -> pd.DataFrame:
    """Agrège AUM + Flows YTD/MTD/WTD par groupe défini dans GROUPS_MAP."""
    ov_all = build_overview_table_from_tabular(path, STRATEGIES_ALL)
    rows = []
    for group_label, strategies in GROUPS_MAP.items():
        sub = ov_all[ov_all["Strategy"].isin(strategies)]
        rows.append({
            "Group":           group_label,
            "AUM (M€)":        pd.to_numeric(sub["AUM (M€)"],       errors="coerce").sum(),
            "Flows YTD (M€)":  pd.to_numeric(sub["Flows YTD (M€)"], errors="coerce").sum(),
            "Flows MTD (M€)":  pd.to_numeric(sub["Flows MTD (M€)"], errors="coerce").sum(),
            "Flows WTD (M€)":  pd.to_numeric(sub["Flows WTD (M€)"], errors="coerce").sum(),
        })
    return pd.DataFrame(rows)


@st.cache_data(show_spinner=False)
def load_year_flows(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Year Flows' :
      - header ligne 3  → header=2
      - col B → Strategy
      - col C → Year
      - col D → Net Flows
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Year Flows",
            engine="openpyxl",
            header=2,
            usecols="B:D",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Year", "Net Flows"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Year", "Net Flows"]

    raw["Strategy"] = raw["Strategy"].map(_norm_spaces)
    raw["Year"] = pd.to_numeric(raw["Year"], errors="coerce")
    raw["Net Flows"] = raw["Net Flows"].map(_to_num) / 1_000_000  # → M€

    raw = raw.dropna(subset=["Strategy", "Year"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    return raw.reset_index(drop=True)

@st.cache_data(show_spinner=False)
def load_year_aum(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Year AUM' :
      - header ligne 3  → header=2
      - col B → Strategy
      - col C → Year
      - col D → AUM
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Year AUM",
            engine="openpyxl",
            header=2,
            usecols="B:D",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Year", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Year", "AUM"]

    raw["Strategy"] = raw["Strategy"].map(_norm_spaces)
    raw["Year"]     = pd.to_numeric(raw["Year"], errors="coerce")
    raw["AUM"]      = raw["AUM"].map(_to_num) / 1_000_000  # → M€

    raw = raw.dropna(subset=["Strategy", "Year"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    return raw.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_quarter_desk(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Quarter Desk' :
      - header ligne 3 → header=2
      - col B → Strategy
      - col C → Year
      - col D → Quarter
      - col E → AUM
      - col F → Net Flows
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Quarter Desk",
            engine="openpyxl",
            header=2,
            usecols="B:F",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Year", "Quarter", "AUM", "Net Flows"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Year", "Quarter", "AUM", "Net Flows"]

    raw["Strategy"]  = raw["Strategy"].map(_norm_spaces)
    raw["Year"]      = pd.to_numeric(raw["Year"], errors="coerce")
    raw["Quarter"]   = raw["Quarter"].map(_norm_spaces)
    raw["AUM"]       = raw["AUM"].map(_to_num) / 1_000_000       # → M€
    raw["Net Flows"] = raw["Net Flows"].map(_to_num) / 1_000_000  # → M€

    raw = raw.dropna(subset=["Strategy", "Year", "Quarter"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    return raw.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_access_matrix(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'MP' :
    - Col C : Strategy (ligne 6 = header → header=5)
    - Col D : Fund
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="MP",
            engine="openpyxl",
            header=5,
            usecols="C:D",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Fund"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Fund"]
    raw["Strategy"] = raw["Strategy"].map(_norm_spaces)
    raw["Fund"]     = raw["Fund"].map(_norm_spaces)
    raw = raw[raw["Strategy"].str.len() > 0].copy()
    return raw.reset_index(drop=True)



@st.cache_data(show_spinner=False)
def load_mtd_flows_details(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'MTD FLOWS details' :
    - Col B : Strategy
    - Col C : Year
    - Col D : Quarter
    - Col E : Month
    - Col F : Client Name
    - Col G : Flows
    header ligne 3 → header=2
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="MTD FLOWS details",
            engine="openpyxl",
            header=2,
            usecols="B:G",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Year", "Quarter", "Month", "Client", "Flows"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Year", "Quarter", "Month", "Client", "Flows"]

    raw["Strategy"] = raw["Strategy"].map(_norm_spaces)
    raw["Year"]     = pd.to_numeric(raw["Year"], errors="coerce")
    raw["Quarter"]  = raw["Quarter"].map(_norm_spaces)
    raw["Month"]    = pd.to_numeric(raw["Month"], errors="coerce")
    raw["Client"]   = raw["Client"].map(_norm_spaces)
    raw["Flows"]    = raw["Flows"].map(_to_num) / 1_000_000  # → M€

    raw = raw.dropna(subset=["Strategy", "Year", "Month"]).copy()
    raw["Year"]  = raw["Year"].astype(int)
    raw["Month"] = raw["Month"].astype(int)

    # Garder uniquement les 2 dernières années disponibles
    all_years = sorted(raw["Year"].dropna().unique().tolist(), reverse=True)
    keep_years = all_years[:2]
    raw = raw[raw["Year"].isin(keep_years)].copy()

    raw = raw[~raw["Client"].str.lower().isin({"grand total", "total", ""})].copy()
    return raw.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_year_funds(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Year Funds' dans Flows_Data.xlsx :
      - header ligne 5  → header=4
      - col B → Fund Name
      - col C → Year
      - col D → Quarter
      - col E → Net Flows
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Year Funds",
            engine="openpyxl",
            header=4,
            usecols="B:E",
        )
    except Exception:
        return pd.DataFrame(columns=["Fund", "Year", "Quarter", "Net Flows"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Fund", "Year", "Quarter", "Net Flows"]

    raw["Fund"]      = raw["Fund"].map(_norm_spaces)
    raw["Year"]      = pd.to_numeric(raw["Year"], errors="coerce")
    raw["Quarter"]   = raw["Quarter"].map(_norm_spaces)
    raw["Net Flows"] = raw["Net Flows"].map(_to_num) / 1_000_000  # → M€

    raw = raw.dropna(subset=["Fund", "Year", "Quarter"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    return raw.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_aum_funds(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Aum Funds' dans Flows_Data.xlsx :
      - header ligne 4  → header=3
      - col B → Fund Name
      - col C → Year
      - col D → Net Flows
      - col E → AUM
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Aum Funds",
            engine="openpyxl",
            header=3,
            usecols="B:E",
        )
    except Exception:
        return pd.DataFrame(columns=["Fund", "Year", "Net Flows", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Fund", "Year", "Net Flows", "AUM"]

    raw["Fund"]      = raw["Fund"].map(_norm_spaces)
    raw["Year"]      = pd.to_numeric(raw["Year"], errors="coerce")
    raw["Net Flows"] = raw["Net Flows"].map(_to_num) / 1_000_000  # → M€
    raw["AUM"]       = raw["AUM"].map(_to_num) / 1_000_000        # → M€

    raw = raw.dropna(subset=["Fund", "Year"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    return raw.reset_index(drop=True)

@st.cache_data(show_spinner=False)
def load_year_client_aum(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'Year Client AUM' :
    - Col B : Strategy, Col C : Client, Col D : Year, Col E : AUM
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Year Client AUM",
            engine="openpyxl",
            header=0,
            usecols="B:E",
        )
    except Exception:
        return pd.DataFrame(columns=["Strategy", "Client", "Year", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Strategy", "Client", "Year", "AUM"]

    raw["Strategy"] = raw["Strategy"].map(_norm_spaces)
    raw["Client"]   = raw["Client"].map(_norm_spaces)
    raw["Year"]     = pd.to_numeric(raw["Year"], errors="coerce")
    raw["AUM"]      = raw["AUM"].map(_to_num) / 1_000_000

    raw = raw.dropna(subset=["Strategy", "Client", "Year"]).copy()
    raw["Year"] = raw["Year"].astype(int)
    raw = raw[~raw["Client"].str.strip().str.lower().isin({"grand total", "total"})].copy()
    return raw.reset_index(drop=True)


@st.cache_data(show_spinner=False)
def load_management_strategy(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge la feuille 'Management strategy'.

    Structure Excel :
    - B : Desk
    - C : Management strategy
    - D : AUM
    - E : YTD Net flows

    Les titres sont en ligne 5 : header=4.
    """
    columns = [
        "Desk",
        "Management strategy",
        "AUM",
        "YTD Net Flows",
    ]

    path = Path(path_str)

    try:
        raw = pd.read_excel(
            path,
            sheet_name="Management strategy",
            engine="openpyxl",
            header=4,
            usecols="B:E",
        )
    except Exception:
        return pd.DataFrame(columns=columns)

    if raw is None or raw.empty or raw.shape[1] < 4:
        return pd.DataFrame(columns=columns)

    raw = raw.iloc[:, :4].copy()
    raw.columns = columns
    raw = raw.dropna(axis=0, how="all")

    for column in ["Desk", "Management strategy"]:
        raw[column] = raw[column].map(_norm_spaces)

    raw["AUM"] = raw["AUM"].map(_to_num)
    raw["YTD Net Flows"] = raw["YTD Net Flows"].map(_to_num)

    raw = raw[
        raw["Desk"].str.len().gt(0)
        & raw["Management strategy"].str.len().gt(0)
    ].copy()

    # Conversion automatique en M€ si les valeurs sont en euros.
    for column in ["AUM", "YTD Net Flows"]:
        maximum = raw[column].abs().max()

        if pd.notna(maximum) and float(maximum) > 100_000:
            raw[column] = raw[column] / 1_000_000

    # Suppression des lignes de total éventuelles.
    total_mask = (
        raw["Desk"]
        .str.lower()
        .isin({"total", "grand total"})
        | raw["Management strategy"]
        .str.lower()
        .isin({"total", "grand total"})
    )

    raw = raw.loc[~total_mask].copy()

    return (
        raw[columns]
        .sort_values(
            ["Desk", "Management strategy"],
            kind="stable",
        )
        .reset_index(drop=True)
    )



@st.cache_data(show_spinner=False)
def load_client_analysis(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge la feuille 'Client Analysis'.

    Structure Excel :
    - colonne B : Client
    - colonne C : Fund
    - colonne D : Strategy / Business Line
    - colonne E : Year
    - colonne F : AUM
    - colonne G : Net Flows

    Les titres sont en ligne Excel 5, donc header=4.
    Les montants sont convertis automatiquement en M€ si les valeurs
    semblent être exprimées en euros.
    """
    path = Path(path_str)

    empty_columns = [
        "Client",
        "Fund",
        "Strategy",
        "Year",
        "AUM",
        "Net Flows",
    ]

    try:
        raw = pd.read_excel(
            path,
            sheet_name="Client Analysis",
            engine="openpyxl",
            header=4,
            usecols="B:G",
        )
    except Exception:
        return pd.DataFrame(columns=empty_columns)

    if raw is None or raw.empty:
        return pd.DataFrame(columns=empty_columns)

    raw = raw.dropna(axis=0, how="all").copy()

    if raw.shape[1] < 6:
        return pd.DataFrame(columns=empty_columns)

    # Mapping positionnel volontaire :
    # il reste fiable même si les intitulés Excel changent légèrement.
    raw = raw.iloc[:, :6].copy()
    raw.columns = empty_columns

    for column in ["Client", "Fund", "Strategy"]:
        raw[column] = raw[column].map(_norm_spaces)

    raw["Year"] = pd.to_numeric(
        raw["Year"],
        errors="coerce",
    )

    raw["AUM"] = raw["AUM"].map(_to_num)
    raw["Net Flows"] = raw["Net Flows"].map(_to_num)

    raw = raw.dropna(
        subset=["Client", "Fund", "Strategy", "Year"],
    ).copy()

    raw = raw[
        raw["Client"].str.len().gt(0)
        & raw["Fund"].str.len().gt(0)
        & raw["Strategy"].str.len().gt(0)
    ].copy()

    raw["Year"] = raw["Year"].astype(int)

    # Conversion automatique en M€ :
    # si la valeur maximale dépasse 100 000, les données sont probablement
    # exprimées en euros.
    for column in ["AUM", "Net Flows"]:
        maximum = raw[column].abs().max()

        if pd.notna(maximum) and float(maximum) > 100_000:
            raw[column] = raw[column] / 1_000_000

    # Suppression des éventuelles lignes de total.
    total_mask = (
        raw["Client"]
        .str.strip()
        .str.lower()
        .isin({"total", "grand total"})
        | raw["Fund"]
        .str.strip()
        .str.lower()
        .isin({"total", "grand total"})
    )

    raw = raw.loc[~total_mask].copy()

    return (
        raw[
            [
                "Client",
                "Fund",
                "Strategy",
                "Year",
                "AUM",
                "Net Flows",
            ]
        ]
        .sort_values(
            ["Strategy", "Client", "Year", "Fund"],
            kind="stable",
        )
        .reset_index(drop=True)
    )



def _build_track_client_analysis_chart(
    client_analysis_df: pd.DataFrame,
    *,
    strategy: str,
    client: str,
) -> go.Figure | None:
    """
    Graphique des Net Flows par année et par fonds pour un client donné.

    Les barres sont empilées par fonds.
    Le tooltip affiche :
    - le fonds ;
    - les Net Flows ;
    - l'AUM ;
    - l'année.
    """
    if (
        client_analysis_df is None
        or client_analysis_df.empty
    ):
        return None

    filtered = client_analysis_df[
        client_analysis_df["Strategy"].eq(strategy)
        & client_analysis_df["Client"].eq(client)
    ].copy()

    if filtered.empty:
        return None

    grouped = (
        filtered
        .groupby(
            ["Year", "Fund"],
            as_index=False,
            dropna=False,
        )
        .agg(
            AUM=("AUM", "sum"),
            NetFlows=("Net Flows", "sum"),
        )
        .sort_values(
            ["Year", "Fund"],
            kind="stable",
        )
    )

    if grouped.empty:
        return None

    years = sorted(
        grouped["Year"]
        .dropna()
        .astype(int)
        .unique()
        .tolist()
    )

    funds = (
        grouped["Fund"]
        .dropna()
        .astype(str)
        .drop_duplicates()
        .tolist()
    )

    palette = [
        "#00A0E3",
        "#004F9F",
        "#39B2B6",
        "#F07D00",
        "#C19135",
        "#8A4185",
        "#457296",
        "#97BF0D",
        "#E6325E",
        "#006A82",
        "#33C481",
        "#8B5CF6",
    ]

    figure = go.Figure()

    for fund_index, fund in enumerate(funds):
        fund_data = grouped[
            grouped["Fund"].eq(fund)
        ].copy()

        # Reindex pour afficher explicitement les années sans flux.
        fund_data = (
            fund_data
            .set_index("Year")
            .reindex(years)
            .reset_index()
        )

        fund_data["Fund"] = fund
        fund_data["AUM"] = pd.to_numeric(
            fund_data["AUM"],
            errors="coerce",
        ).fillna(0.0)

        fund_data["NetFlows"] = pd.to_numeric(
            fund_data["NetFlows"],
            errors="coerce",
        ).fillna(0.0)

        figure.add_trace(
            go.Bar(
                x=fund_data["Year"],
                y=fund_data["NetFlows"],
                name=fund,
                marker_color=palette[
                    fund_index % len(palette)
                ],
                customdata=np.column_stack(
                    [
                        fund_data["Fund"],
                        fund_data["AUM"],
                        fund_data["NetFlows"],
                    ]
                ),
                hovertemplate=(
                    "<b>%{customdata[0]}</b><br>"
                    "Year: %{x}<br>"
                    "Net Flows: %{customdata[2]:,.2f} M€<br>"
                    "AUM: %{customdata[1]:,.2f} M€"
                    "<extra></extra>"
                ),
            )
        )

    figure.update_layout(
        template="plotly_dark",
        title={
            "text": (
                f"{client} — {strategy}"
            ),
            "x": 0,
            "xanchor": "left",
            "font": {
                "color": "#FFFFFF",
                "size": 16,
            },
        },
        barmode="relative",
        height=520,
        margin=dict(
            l=55,
            r=25,
            t=70,
            b=70,
        ),
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            color="#FFFFFF",
        ),
        hovermode="closest",
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            font=dict(
                color="#FFFFFF",
                size=10,
            ),
        ),
    )

    figure.update_xaxes(
        title="Year",
        type="category",
        tickmode="array",
        tickvals=years,
        ticktext=[str(year) for year in years],
        gridcolor="rgba(255,255,255,0.10)",
        zeroline=False,
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
    )

    figure.update_yaxes(
        title="Net Flows (M€)",
        gridcolor="rgba(255,255,255,0.10)",
        zeroline=True,
        zerolinecolor="rgba(255,255,255,0.35)",
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
    )

    return figure



# ── Mots de passe fixes ───────────────────────────────────────
ADMIN_PASSWORD = "ADMIN"

def _build_password_map() -> dict[str, dict]:
    """
    Construit le dictionnaire :
    password → {
        "level": "admin" | "group" | "strategy",
        "groups": [...],        # groupes accessibles
        "strategies": [...],    # stratégies accessibles
        "funds": [...],         # fonds accessibles
    }
    """
    mapping: dict[str, dict] = {}

    # ADMIN
    mapping[ADMIN_PASSWORD] = {
        "level":      "admin",
        "groups":     list(GROUPS_MAP.keys()),
        "strategies": STRATEGIES_ALL,
        "funds":      [],   # tous
    }

    # Niveau 1 : 2025_<groupe>
    for group_label, strategies in GROUPS_MAP.items():
        pwd = f"2025_{group_label}"
        mapping[pwd] = {
            "level":      "group",
            "groups":     [group_label],
            "strategies": strategies,
            "funds":      [],   # résolu dynamiquement depuis la feuille MP
        }

    # Niveau 2 : 2026_<stratégie>
    for strat in STRATEGIES_ALL:
        pwd = f"2026_{strat}"
        # Trouver le groupe parent
        parent_group = None
        for g, strats in GROUPS_MAP.items():
            if strat in strats:
                parent_group = g
                break
        mapping[pwd] = {
            "level":      "strategy",
            "groups":     [parent_group] if parent_group else [],
            "strategies": [strat],
            "funds":      [],   # résolu dynamiquement depuis la feuille MP
        }

    return mapping


def _resolve_funds(
    access_info: dict,
    access_matrix: pd.DataFrame,
) -> list[str]:
    """Résout la liste des fonds accessibles depuis la feuille MP."""
    if access_info["level"] == "admin" or access_matrix.empty:
        return []  # [] = tous

    strategies = access_info["strategies"]
    funds = access_matrix[
        access_matrix["Strategy"].isin(strategies)
    ]["Fund"].dropna().unique().tolist()
    return [f for f in funds if f]


def _check_password(
    pwd: str,
    password_map: dict,
    access_matrix: pd.DataFrame,
) -> dict | None:
    """
    Vérifie le mot de passe et retourne l'access_info résolu,
    ou None si invalide.
    """
    info = password_map.get(pwd.strip())
    if info is None:
        return None

    resolved = dict(info)
    resolved["funds"] = _resolve_funds(info, access_matrix)
    return resolved


def _wrap_chart_with_controls(
    svg_html: str,
    title: str,
    legend_html: str = "",
    excel_rows: list[dict] | None = None,
    excel_filename: str = "chart_data.xlsx",
) -> str:
    """
    Enveloppe un SVG brut avec :
    - Bouton fullscreen (injecte dans window.parent.document)
    - Bouton download PNG
    - Bouton download Excel (données encodées en base64)
    - Légende avec tooltip hover
    """
    import json
    import base64
    import io

    # Encoder les données Excel en base64 pour les embarquer dans le HTML
    excel_b64 = ""
    if excel_rows:
        try:
            buf = io.BytesIO()
            df_export = pd.DataFrame(excel_rows)
            with pd.ExcelWriter(buf, engine="openpyxl") as writer:
                df_export.to_excel(writer, index=False, sheet_name="Data")
            buf.seek(0)
            excel_b64 = base64.b64encode(buf.read()).decode("utf-8")
        except Exception:
            excel_b64 = ""

    title_esc = html_lib.escape(title)
    fname_esc = html_lib.escape(excel_filename)
    title_repr = repr(title_esc)

    excel_btn = ""
    excel_js = ""
    if excel_b64:
        excel_btn = f"""
      <button class="action-btn" id="xl-btn" title="Download Excel">📥</button>"""
        excel_js = f"""
(function() {{
  var xlBtn = document.getElementById('xl-btn');
  if (!xlBtn) return;
  xlBtn.addEventListener('click', function(e) {{
    e.preventDefault();
    var b64 = '{excel_b64}';
    var bin = atob(b64);
    var bytes = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) bytes[i] = bin.charCodeAt(i);
    var blob = new Blob([bytes], {{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}});
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = '{fname_esc}';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
    URL.revokeObjectURL(url);
  }});
}})();"""

    return f"""<!DOCTYPE html>
<html>
<head><meta charset="utf-8">
<style>
body {{ margin:0; font-family:'Segoe UI',Inter,Arial,sans-serif; background:transparent; }}
.cw-shell {{
  background:linear-gradient(180deg,rgba(18,25,40,0.88),rgba(10,15,26,0.82));
  border:1px solid rgba(0,160,227,0.22); border-radius:18px;
  padding:14px 16px 12px; box-shadow:0 18px 46px rgba(0,0,0,0.30); position:relative;
}}
.cw-topbar {{ display:flex; align-items:center; justify-content:space-between; margin-bottom:10px; gap:10px; }}
.cw-title {{ font-size:0.94rem; font-weight:850; color:#DDEBFA; flex:1; }}
.cw-actions {{ display:flex; gap:7px; flex-shrink:0; }}
.action-btn {{
  border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95); color:#F4FAFF;
  width:30px; height:30px; border-radius:8px; cursor:pointer; font-size:14px; font-weight:800;
  display:inline-flex; align-items:center; justify-content:center; user-select:none;
  transition:background 0.15s,border-color 0.15s; text-decoration:none; border:none;
}}
.action-btn:hover {{ background:rgba(0,160,227,0.18); outline:1px solid rgba(0,160,227,0.55); }}
.cw-body {{ display:flex; align-items:flex-start; gap:14px; }}
.cw-svg-wrap {{
  overflow-x:auto; flex:1 1 auto; min-width:0;
  display:flex; justify-content:center; align-items:flex-start;
}}

.cw-legend {{
  flex:0 0 auto; display:flex; flex-direction:column; gap:5px; padding:4px 0;
  min-width:150px; max-width:200px; max-height:400px; overflow-y:auto; overflow-x:visible;
}}
.legend-item {{ display:flex; align-items:center; gap:7px; margin-bottom:4px; position:relative; cursor:default; }}
.legend-dot {{ display:inline-block; width:11px; height:11px; border-radius:3px; flex-shrink:0; }}
.legend-label {{ font-size:11px; color:rgba(244,250,255,0.84); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:170px; }}
.legend-tooltip {{
  display: none;
  position: fixed;
  z-index: 2147483647;
  width: max-content;
  max-width: 360px;
  padding: 8px 11px;
  border: 1px solid rgba(0,160,227,0.48);
  border-radius: 8px;
  background: rgba(10,15,26,0.98);
  color: #F4FAFF;
  font-size: 11px;
  font-weight: 650;
  line-height: 1.45;
  white-space: normal;
  overflow-wrap: break-word;
  pointer-events: none;
  box-shadow: 0 10px 28px rgba(0,0,0,0.52);
}}

</style>
</head>
<body>
<div class="cw-shell" id="cw-shell">
  <div class="cw-topbar">
    <div class="cw-title">{title_esc}</div>
    <div class="cw-actions">
      <button class="action-btn" id="dl-png-btn" title="Download PNG">⬇</button>
      {excel_btn}
      <button class="action-btn" id="fs-btn" title="Fullscreen" onclick="openFS()">⛶</button>
    </div>
  </div>
  <div class="cw-body">
    <div class="cw-svg-wrap" id="cw-svg-wrap">
      {svg_html}
    </div>
    {"<div class='cw-legend' id='cw-legend'>" + legend_html + "</div>" if legend_html else ""}
  </div>
</div>
<script>
function showTip(id){{var e=document.getElementById(id);if(e)e.style.display='block';}}
function hideTip(id){{var e=document.getElementById(id);if(e)e.style.display='none';}}

// ── Tooltip légende ───────────────────────────────────────────
document.querySelectorAll('.legend-item').forEach(function(item) {{
  var tip = item.querySelector('.legend-tooltip');
  if (!tip) return;
  item.addEventListener('mouseenter', function(e) {{
    tip.style.display='block';
    tip.style.left=(e.clientX+14)+'px';
    tip.style.top=(e.clientY-10)+'px';
  }});
  item.addEventListener('mousemove', function(e) {{
    tip.style.left=(e.clientX+14)+'px';
    tip.style.top=(e.clientY-10)+'px';
  }});
  item.addEventListener('mouseleave', function() {{ tip.style.display='none'; }});
}});

// ── Download PNG ──────────────────────────────────────────────
(function() {{
  var btn = document.getElementById('dl-png-btn');
  if (!btn) return;
  btn.addEventListener('click', function(e) {{
    e.preventDefault();
    var svgOrig = document.querySelector('#cw-svg-wrap svg');
    if (!svgOrig) return;

    var w = svgOrig.width ? svgOrig.width.baseVal.value : 800;
    var h = svgOrig.height ? svgOrig.height.baseVal.value : 400;

    // ── Construire la légende PNG (noms complets, fond blanc) ──
    var legWrap = document.getElementById('cw-legend');
    var legItems = legWrap ? legWrap.querySelectorAll('.legend-item') : [];
    var legLines = [];
    legItems.forEach(function(item) {{
      var dot = item.querySelector('.legend-dot');
      var tip = item.querySelector('.legend-tooltip');
      var lbl = item.querySelector('.legend-label');
      var color = dot ? dot.style.background : '#999';
      // Priorité : .legend-tooltip (nom complet) > .legend-label
      var name = '';
      if (tip && tip.textContent.trim()) {{
        name = tip.textContent.trim();
      }} else if (lbl) {{
        name = lbl.getAttribute('data-full') || lbl.textContent.trim();
      }}

      if (name) legLines.push({{ color: color, name: name }});
    }});

    var lineH   = 18;
    var legPad  = 14;
    var legW    = legLines.length > 0 ? 280 : 0;
    // Estimer la hauteur réelle en tenant compte du wrap
    var maxLegW = legW - 22;
    var estCharsPerLine = Math.floor(maxLegW / 7);
    var estTotalLines = 0;
    legLines.forEach(function(item) {{
      var words = item.name.split(' ');
      var lineCount = 1; var cur = '';
      words.forEach(function(w) {{
        var test = cur ? cur + ' ' + w : w;
        if (test.length > estCharsPerLine && cur) {{ lineCount++; cur = w; }}
        else {{ cur = test; }}
      }});
      estTotalLines += lineCount;
    }});
    var legH    = estTotalLines * lineH + legPad * 2 + legLines.length * 4;
    var totalH  = Math.max(h, legH) + 60;
    var totalW  = w + (legW > 0 ? legW + 24 : 0);

    var totalW  = w + legW + (legW > 0 ? 24 : 0);

    var scale = 2;
    var canvas = document.createElement('canvas');
    canvas.width  = totalW * scale;
    canvas.height = totalH * scale;
    var ctx = canvas.getContext('2d');
    ctx.scale(scale, scale);

    // Fond blanc
    ctx.fillStyle = '#FFFFFF';
    ctx.fillRect(0, 0, totalW, totalH);

    // ── Titre ──────────────────────────────────────────────────
    var titleEl = document.querySelector('.cw-title');
    var titleTxt = titleEl ? titleEl.textContent.trim() : '';
    ctx.fillStyle = '#101828';
    ctx.font = 'bold 14px "Segoe UI", Arial, sans-serif';
    ctx.fillText(titleTxt, 14, 36);

    // ── SVG → image : adapter couleurs pour fond blanc ─────────
    var svgClone = svgOrig.cloneNode(true);

    // Remplacer les labels tronqués par les noms complets avec wrap
    var lblNodes = svgClone.querySelectorAll('text.lbl-truncated');
    lblNodes.forEach(function(t) {{
      var full = t.getAttribute('data-full');
      if (!full) return;

      var maxChars = 38;
      var words    = full.split(' ');
      var lines    = [];
      var cur      = '';
      words.forEach(function(w) {{
        var test = cur ? cur + ' ' + w : w;
        if (test.length > maxChars && cur) {{ lines.push(cur); cur = w; }}
        else {{ cur = test; }}
      }});
      if (cur) lines.push(cur);

      if (lines.length <= 1) {{
        t.textContent = full;
        return;
      }}

      // Remplacer le <text> par un <text> multi-ligne via <tspan>
      var x   = t.getAttribute('x');
      var y   = parseFloat(t.getAttribute('y') || '0');
      var lineH = 14;
      var startY = y - (lines.length - 1) * lineH / 2;

      // Vider le contenu et ajouter des tspan
      while (t.firstChild) t.removeChild(t.firstChild);
      lines.forEach(function(line, idx) {{
        var ts = document.createElementNS('http://www.w3.org/2000/svg', 'tspan');
        ts.setAttribute('x', x);
        ts.setAttribute('y', String(startY + idx * lineH));
        ts.textContent = line;
        t.appendChild(ts);
      }});
    }});


    // Remplacer couleurs de texte blanches/claires → sombres
    svgClone.querySelectorAll('text').forEach(function(t) {{
      var fill = t.getAttribute('fill') || '';
      if (!fill || fill === 'none') return;
      // textes blancs/clairs → gris foncé
      var light = ['#ffffff','#f4faff','#ddebfa','rgba(244,250,255','rgba(255,255,255'];
      var isLight = light.some(function(c) {{ return fill.toLowerCase().startsWith(c); }});
      if (isLight) t.setAttribute('fill', '#1a2033');
      // textes muted → gris moyen
      if (fill.toLowerCase().includes('rgba(244,250,255,0.6') ||
          fill.toLowerCase().includes('rgba(244,250,255,0.8')) {{
        t.setAttribute('fill', '#4a5568');
      }}
    }});

    // Lignes de grille → plus visibles sur fond blanc
    svgClone.querySelectorAll('line').forEach(function(l) {{
      var stroke = l.getAttribute('stroke') || '';
      if (stroke.includes('255,255,255')) {{
        l.setAttribute('stroke', 'rgba(0,0,0,0.15)');
      }}
    }});

    var svgData = new XMLSerializer().serializeToString(svgClone);
    var blob = new Blob([svgData], {{type:'image/svg+xml;charset=utf-8'}});
    var url  = URL.createObjectURL(blob);
    var img  = new Image();

    img.onload = function() {{
      ctx.drawImage(img, 0, 48, w, h);
      URL.revokeObjectURL(url);

      // ── Légende à droite ────────────────────────────────────
      if (legLines.length > 0) {{
        var lx = w + 24;
        var ly = 48 + legPad;
        ctx.font = '12px "Segoe UI", Arial, sans-serif';
        legLines.forEach(function(item) {{
          // Carré couleur
          ctx.fillStyle = item.color;
          ctx.fillRect(lx, ly - 10, 12, 12);
          // Texte sombre sur fond blanc avec retour à la ligne
          ctx.fillStyle = '#1a2033';
          ctx.font = '12px "Segoe UI", Arial, sans-serif';
          var words = item.name.split(' ');

          var line = '';
          var maxW = legW - 22;
          var tx = lx + 18;
          var ty = ly;
          words.forEach(function(word) {{
            var test = line ? line + ' ' + word : word;
            if (ctx.measureText(test).width > maxW && line) {{
              ctx.fillText(line, tx, ty);
              line = word;
              ty += lineH - 4;
            }} else {{
              line = test;
            }}
          }});
          if (line) ctx.fillText(line, tx, ty);
          ly += lineH + (ty > ly ? ty - ly + 2 : 0);
        }});
      }}

      var a = document.createElement('a');
      a.href = canvas.toDataURL('image/png');
      a.download = 'chart_white.png';
      document.body.appendChild(a); a.click(); document.body.removeChild(a);
    }};
    img.src = url;
  }});
}})();


{excel_js}

// ── Fullscreen dans le document parent ───────────────────────
function openFS() {{
  var svgWrap = document.getElementById('cw-svg-wrap');
  var legWrap = document.getElementById('cw-legend');
  var mainSvg = svgWrap ? svgWrap.querySelector('svg') : null;
  if (!mainSvg) return;

  var svgData = new XMLSerializer().serializeToString(mainSvg);
  var legendHtml = legWrap ? legWrap.innerHTML : '';
  var titleText = {title_repr};

  try {{
    var pd = window.parent.document;
    var old = pd.getElementById('cw-fs-overlay');
    if (old) old.remove();

    if (!pd.getElementById('cw-fs-style')) {{
      var st = pd.createElement('style');
      st.id = 'cw-fs-style';
      st.textContent = `
        #cw-fs-overlay {{
          position:fixed; inset:0; z-index:999999;
          background:rgba(3,7,18,0.82); backdrop-filter:blur(7px);
          display:flex; align-items:center; justify-content:center;
          padding:10px; box-sizing:border-box;
        }}
        #cw-fs-inner {{
          background:linear-gradient(180deg,rgba(11,17,30,0.98),rgba(8,13,24,0.96));
          border:1px solid rgba(0,160,227,0.24); border-radius:18px;
          padding:18px; width:98vw; height:96vh;
          display:flex; flex-direction:column; overflow:hidden;
          box-shadow:0 24px 80px rgba(0,0,0,0.60);
        }}
        #cw-fs-topbar {{
          display:flex; align-items:center; justify-content:space-between;
          margin-bottom:12px; flex-shrink:0;
        }}
        #cw-fs-title {{ font-size:1rem; font-weight:850; color:#DDEBFA; font-family:'Segoe UI',Inter,Arial,sans-serif; }}
        #cw-fs-close {{
          border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95); color:#F4FAFF;
          width:34px; height:34px; border-radius:8px; cursor:pointer; font-size:18px;
          display:inline-flex; align-items:center; justify-content:center;
        }}
        #cw-fs-body {{ display:flex; flex:1 1 auto; overflow:hidden; gap:16px; min-height:0; }}
        #cw-fs-svg {{
          flex:1 1 auto; overflow:auto; min-width:0;
          display:flex; align-items:flex-start; justify-content:flex-start;
        }}

        #cw-fs-legend {{
          flex:0 0 220px; max-width:220px; overflow-y:auto; overflow-x:visible;
          padding:4px 8px 4px 0;
          font-family:'Segoe UI',Inter,Arial,sans-serif;
          align-self:flex-start;
        }}

        .cw-leg-item {{ display:flex; align-items:center; gap:7px; margin-bottom:5px; position:relative; }}
        .cw-leg-dot {{ display:inline-block; width:11px; height:11px; border-radius:3px; flex-shrink:0; }}
        .cw-leg-lbl {{ font-size:11px; color:rgba(244,250,255,0.88); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:175px; }}
        .cw-leg-tip {{
          display:none; position:fixed; z-index:999999;
          background:rgba(10,15,26,0.97); border:1px solid rgba(0,160,227,0.35);
          border-radius:8px; padding:8px 12px; color:#F4FAFF; font-size:12px;
          white-space:normal; max-width:320px; word-break:break-word;
          line-height:1.5;
          pointer-events:none; box-shadow:0 8px 24px rgba(0,0,0,0.40);
        }}

      `;
      pd.head.appendChild(st);
    }}

    // Convertir legend-item → cw-leg-item pour le parent
    var legConverted = legendHtml
      .replace(/legend-item/g, 'cw-leg-item')
      .replace(/legend-dot/g, 'cw-leg-dot')
      .replace(/legend-label/g, 'cw-leg-lbl')
      .replace(/legend-tooltip/g, 'cw-leg-tip');

    var overlay = pd.createElement('div');
    overlay.id = 'cw-fs-overlay';
    overlay.innerHTML = `
      <div id="cw-fs-inner">
        <div id="cw-fs-topbar">
          <div id="cw-fs-title">` + titleText + `</div>
          <button id="cw-fs-close" onclick="document.getElementById('cw-fs-overlay').remove();document.body.style.overflow='';">×</button>
        </div>
        <div id="cw-fs-body">
          <div id="cw-fs-svg"></div>
          ` + (legendHtml ? '<div id="cw-fs-legend">' + legConverted + '</div>' : '') + `
        </div>
      </div>`;
    pd.body.appendChild(overlay);
    pd.body.style.overflow = 'hidden';

    // ── Tooltip légende dans le parent (mousemove) ─────────────
    setTimeout(function() {{
      pd.querySelectorAll('#cw-fs-legend .cw-leg-item').forEach(function(item) {{
        var tip = item.querySelector('.cw-leg-tip');
        if (!tip) return;
        item.addEventListener('mouseenter', function(e) {{
          tip.style.display = 'block';
          tip.style.left = (e.clientX + 14) + 'px';
          tip.style.top  = (e.clientY - 10) + 'px';
        }});
        item.addEventListener('mousemove', function(e) {{
          tip.style.left = (e.clientX + 14) + 'px';
          tip.style.top  = (e.clientY - 10) + 'px';
        }});
        item.addEventListener('mouseleave', function() {{
          tip.style.display = 'none';
        }});
      }});
    }}, 120);


    var parser = new DOMParser();
    var svgElem = pd.importNode(parser.parseFromString(svgData,'image/svg+xml').documentElement, true);
    svgElem.setAttribute('width','100%'); svgElem.setAttribute('height','100%');
    svgElem.style.width  = '100%';
    svgElem.style.height = '100%';
    svgElem.style.display = 'block';

    // ── Injecter showTip/hideTip dans le parent pour que les tooltips SVG fonctionnent ──
    if (!pd.getElementById('cw-tip-fns')) {{
      var tipScript = pd.createElement('script');
      tipScript.id = 'cw-tip-fns';
      tipScript.textContent = `
        function showTip(id) {{ var e = document.getElementById(id); if (e) e.style.display = 'block'; }}
        function hideTip(id) {{ var e = document.getElementById(id); if (e) e.style.display = 'none'; }}
      `;
      pd.head.appendChild(tipScript);
    }}

    // ── Injecter showChurned depuis l'iframe vers le parent ───
    // Chaque chart MTD expose ses données via window.MTD_CHURN_DATA
    if (window.MTD_CHURN_DATA && window.MTD_CHURN_IDS) {{
      try {{
        // Stocker les données dans le parent
        var parentWin = window.parent;
        parentWin.MTD_CHURN_DATA = window.MTD_CHURN_DATA;
        parentWin.MTD_MONTH_LABELS = window.MTD_MONTH_LABELS;
        parentWin.YEAR_N  = window.MTD_YEAR_N;
        parentWin.YEAR_N1 = window.MTD_YEAR_N1;

        // Injecter showChurned dans le parent si absent
        if (!pd.getElementById('mtd-churn-fns')) {{
          var sc = pd.createElement('script');
          sc.id = 'mtd-churn-fns';
          sc.textContent = `
            function showChurnedParent(month) {{
              var CHURNED_DATA  = window.MTD_CHURN_DATA || {{}};
              var MONTH_LABELS  = window.MTD_MONTH_LABELS || [];
              var YEAR_N        = window.YEAR_N;
              var YEAR_N1       = window.YEAR_N1;
              var data   = CHURNED_DATA[String(month)] || [];
              var mLabel = MONTH_LABELS[month - 1] || '';

              var old = document.getElementById('mtd-fs-churn-overlay');
              if (old) old.remove();

              var rows = data.map(function(d, idx) {{
                var fn1 = parseFloat(d.flows_n1) || 0;
                var fn  = parseFloat(d.flows_n)  || 0;
                var sn1 = fn1 >= 0 ? '+' : '';
                var sn  = fn  >= 0 ? '+' : '';
                var cn1 = fn1 > 0 ? 'color:#33C481;font-weight:800;' : (fn1 < 0 ? 'color:#FF6B6B;font-weight:800;' : '');
                var cn  = fn  > 0 ? 'color:#33C481;font-weight:800;' : (fn  < 0 ? 'color:#FF6B6B;font-weight:800;' : '');
                var diff = (fn >= 0 && fn1 >= 0) ? fn + fn1 : (fn < 0 && fn1 < 0) ? fn + fn1 : fn - fn1;
                var trend = diff > 0 ? '<span style="color:#33C481;">▲</span>' :
                            diff < 0 ? '<span style="color:#FF6B6B;">▼</span>' :
                                       '<span style="color:rgba(255,255,255,0.5);">▶</span>';
                var fn1s = fn1.toLocaleString('fr-FR',{{minimumFractionDigits:2,maximumFractionDigits:2}});
                var fns  = fn.toLocaleString('fr-FR', {{minimumFractionDigits:2,maximumFractionDigits:2}});
                return '<tr style="border-bottom:1px solid rgba(255,255,255,0.05);">' +
                  '<td style="padding:9px 14px;font-weight:600;color:#EEF5FF;">' + (idx+1) + '. ' + d.client + '</td>' +
                  '<td style="padding:9px 14px;' + cn1 + '">' + (fn1!==0 ? sn1+fn1s+'&nbsp;M€' : '<span style="opacity:0.4">—</span>') + '</td>' +
                  '<td style="padding:9px 14px;' + cn  + '">' + (fn !==0 ? sn+fns+'&nbsp;M€'   : '<span style="opacity:0.4">—</span>') + '</td>' +
                  '<td style="padding:9px 14px;text-align:center;">' + trend + '</td>' +
                  '</tr>';
              }}).join('');

              var html = '<div id="mtd-fs-churn-overlay" style="' +
                'position:fixed;inset:0;z-index:9999999999;' +
                'background:rgba(3,7,18,0.82);backdrop-filter:blur(7px);' +
                'display:flex;align-items:center;justify-content:center;' +
                'padding:16px;box-sizing:border-box;">' +
                '<div style="' +
                  'background:linear-gradient(180deg,rgba(18,25,40,0.98),rgba(10,15,26,0.96));' +
                  'border:1px solid rgba(0,160,227,0.30);border-radius:18px;' +
                  'width:min(96vw,1100px);height:min(88vh,800px);' +
                  'display:flex;flex-direction:column;overflow:hidden;' +
                  'font-family:Segoe UI,Inter,Arial,sans-serif;' +
                  'box-shadow:0 24px 70px rgba(0,0,0,0.55);">' +
                  '<div style="display:flex;align-items:center;justify-content:space-between;' +
                    'padding:14px 16px 10px;border-bottom:1px solid rgba(255,255,255,0.10);flex-shrink:0;">' +
                    '<div style="font-size:0.96rem;font-weight:850;color:#DDEBFA;">📊 ' + mLabel + ' ' + YEAR_N + ' vs ' + (YEAR_N1||'N-1') + '</div>' +
                    '<div style="display:flex;gap:6px;">' +
                      '<button onclick="exportChurnCsv()" style="border:1px solid rgba(0,160,227,0.34);background:rgba(14,20,34,0.95);color:#F4FAFF;width:30px;height:30px;border-radius:8px;cursor:pointer;font-size:13px;display:inline-flex;align-items:center;justify-content:center;">📥</button>' +
                      '<button onclick="document.getElementById(\'mtd-fs-churn-overlay\').remove();document.body.style.overflow=\'\';" style="border:1px solid rgba(0,160,227,0.34);background:rgba(14,20,34,0.95);color:#F4FAFF;width:30px;height:30px;border-radius:8px;cursor:pointer;font-size:16px;font-weight:800;display:inline-flex;align-items:center;justify-content:center;">×</button>' +
                    '</div>' +
                  '</div>' +
                  '<div style="padding:7px 16px 5px;font-size:0.78rem;color:rgba(244,250,255,0.62);border-bottom:1px solid rgba(255,255,255,0.06);flex-shrink:0;">' +
                    data.length + ' client(s) — ' + mLabel + '</div>' +
                  '<div style="flex:1 1 auto;overflow:auto;scrollbar-width:thin;scrollbar-color:rgba(0,160,227,0.35) transparent;">' +
                    '<table id="mtd-churn-fs-tbl" style="width:100%;border-collapse:collapse;color:#F4FAFF;font-size:0.86rem;">' +
                      '<thead><tr>' +
                        '<th style="position:sticky;top:0;z-index:2;background:linear-gradient(180deg,rgba(0,79,159,0.65),rgba(0,50,110,0.58));color:#DDEBFA;padding:9px 14px;text-align:left;border-bottom:2px solid rgba(0,160,227,0.45);font-weight:850;">Client</th>' +
                        '<th style="position:sticky;top:0;z-index:2;background:linear-gradient(180deg,rgba(0,79,159,0.65),rgba(0,50,110,0.58));color:#DDEBFA;padding:9px 14px;text-align:left;border-bottom:2px solid rgba(0,160,227,0.45);font-weight:850;">Flux ' + (YEAR_N1||'N-1') + '</th>' +
                        '<th style="position:sticky;top:0;z-index:2;background:linear-gradient(180deg,rgba(0,79,159,0.65),rgba(0,50,110,0.58));color:#DDEBFA;padding:9px 14px;text-align:left;border-bottom:2px solid rgba(0,160,227,0.45);font-weight:850;">Flux ' + YEAR_N + '</th>' +
                        '<th style="position:sticky;top:0;z-index:2;background:linear-gradient(180deg,rgba(0,79,159,0.65),rgba(0,50,110,0.58));color:#DDEBFA;padding:9px 14px;text-align:center;border-bottom:2px solid rgba(0,160,227,0.45);font-weight:850;">Tendance</th>' +
                      '</tr></thead>' +
                      '<tbody>' + rows + '</tbody>' +
                    '</table>' +
                  '</div>' +
                '</div>' +
              '</div>';

              var div = document.createElement('div');
              div.innerHTML = html;
              document.body.appendChild(div.firstElementChild);
              document.body.style.overflow = 'hidden';

              document.getElementById('mtd-fs-churn-overlay').addEventListener('click', function(ev) {{
                if (ev.target === this) {{ this.remove(); document.body.style.overflow=''; }}
              }});
            }}

            function exportChurnCsv() {{
              var tbl = document.getElementById('mtd-churn-fs-tbl');
              if (!tbl) return;
              var h = Array.from(tbl.querySelectorAll('thead th')).map(function(th){{return '"'+th.textContent.trim()+'"';}});
              var r = Array.from(tbl.querySelectorAll('tbody tr')).map(function(tr){{
                return Array.from(tr.cells).map(function(td){{return '"'+td.textContent.trim().replace(/"/g,'""')+'"';}}).join(',');
              }});
              var blob = new Blob([h.join(',')+'\n'+r.join('\n')],{{type:'text/csv'}});
              var url  = URL.createObjectURL(blob);
              var a    = document.createElement('a'); a.href=url; a.download='churn_fs.csv';
              document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
            }}
          `;
          pd.head.appendChild(sc);
        }}

        // Recâbler les clics sur le SVG cloné dans le parent
        setTimeout(function() {{
          var ids = window.MTD_CHURN_IDS || [];
          ids.forEach(function(item) {{
            var el = pd.getElementById(item.id) || pd.querySelector('[id="' + item.id + '"]');
            if (el) {{
              el.style.cursor = 'pointer';
              el.addEventListener('click', function(e) {{
                e.stopPropagation();
                parentWin.showChurnedParent(item.month);
              }});
            }}
          }});
        }}, 300);

      }} catch(e) {{ console.warn('MTD churn FS inject error:', e); }}
    }}


    pd.getElementById('cw-fs-svg').appendChild(svgElem);


    // Forcer le SVG à remplir tout l'espace disponible
    svgElem.setAttribute('width',  '100%');
    svgElem.setAttribute('height', '100%');
    svgElem.style.width  = '100%';
    svgElem.style.height = '100%';
    svgElem.style.display = 'block';

    // Ajouter viewBox si absent pour que SVG scale proprement
    if (!svgElem.getAttribute('viewBox')) {{
      var origW = mainSvg.width.baseVal.value;
      var origH = mainSvg.height.baseVal.value;
      if (origW > 0 && origH > 0) {{
        svgElem.setAttribute('viewBox', '0 0 ' + origW + ' ' + origH);
      }}
    }}
    svgElem.setAttribute('preserveAspectRatio', 'xMidYMid meet');

    requestAnimationFrame(function() {{
      requestAnimationFrame(function() {{
        var inner  = pd.getElementById('cw-fs-inner');
        var body   = pd.getElementById('cw-fs-body');
        var leg    = pd.getElementById('cw-fs-legend');
        var topbar = pd.getElementById('cw-fs-topbar');
        if (!inner || !body || !svgElem) return;

        var legendW = (leg && leg.offsetWidth > 0) ? (leg.offsetWidth + 20) : 0;
        var topbarH = topbar ? (topbar.offsetHeight + 18) : 60;
        var paddingExtra = 24;

        var availW = inner.clientWidth  - legendW - paddingExtra * 2;
        var availH = inner.clientHeight - topbarH - paddingExtra;

        // Appliquer la taille calculée au conteneur SVG
        var fssvgDiv = pd.getElementById('cw-fs-svg');
        if (fssvgDiv) {{
          fssvgDiv.style.width  = availW + 'px';
          fssvgDiv.style.height = availH + 'px';
          fssvgDiv.style.overflow = 'auto';
        }}

        // Recalculer le scale précis
        var origW = mainSvg.width.baseVal.value  || 800;
        var origH = mainSvg.height.baseVal.value || 400;
        var sc = Math.min(availW / origW, availH / origH);
        sc = Math.max(sc, 0.5);   // plancher pour éviter trop petit
        sc = Math.min(sc, 3.5);   // plafond

        svgElem.setAttribute('width',  Math.round(origW * sc));
        svgElem.setAttribute('height', Math.round(origH * sc));
        svgElem.style.width  = '';
        svgElem.style.height = '';
      }});
    }});


    overlay.addEventListener('click', function(ev) {{
      if (ev.target === overlay) {{ overlay.remove(); pd.body.style.overflow=''; }}
    }});
    function escH(ev) {{
      if (ev.key==='Escape') {{ overlay.remove(); pd.body.style.overflow=''; pd.removeEventListener('keydown',escH); }}
    }}
    pd.addEventListener('keydown', escH);
  }} catch(err) {{
    console.warn('FS error:', err);
    var w = window.open('','_blank','width=1400,height=900');
    if (w) {{ w.document.write('<html><body style="background:#12192A;margin:0;">' + svgData + '</body></html>'); w.document.close(); }}
  }}
}}
</script>
</body>
</html>"""



def _build_year_flows_html_chart(
    year_df: pd.DataFrame,
    strategies: list[str],
    group_label: str,
    value_label: str = "Net Flows",        # ← NOUVEAU
) -> str:
    if year_df is None or year_df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No year flows data available.</div>"

    sub = year_df[year_df["Strategy"].isin(strategies)].copy()
    if sub.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No year flows data for this group.</div>"

    years  = sorted(sub["Year"].unique().tolist())
    strats = [s for s in strategies if s in sub["Strategy"].unique()]

    PALETTE = [
        "#00A0E3", "#004F9F", "#39B2B6", "#F07D00",
        "#C19135", "#8A4185", "#457296", "#97BF0D",
        "#E6325E", "#006A82",
    ]

    pivot = sub.pivot_table(index="Year", columns="Strategy", values="Net Flows", aggfunc="sum")
    pivot = pivot.reindex(columns=strats, fill_value=0).fillna(0)

    # ── Calcul des limites Y ──────────────────────────────────────
    # Pour chaque année : somme des positifs et somme des négatifs séparément
    yearly_pos = {
        y: sum(max(float(pivot.loc[y, s]), 0) for s in strats if y in pivot.index)
        for y in years
    }
    yearly_neg = {
        y: sum(min(float(pivot.loc[y, s]), 0) for s in strats if y in pivot.index)
        for y in years
    }

    y_max = max(yearly_pos.values(), default=0) * 1.18 or 1
    y_min = min(yearly_neg.values(), default=0) * 1.18 or -1
    if y_max == 0 and y_min == 0:
        y_max, y_min = 1, -1

    y_span = y_max - y_min
    if y_span == 0:
        y_span = 1

    # ── Dimensions ───────────────────────────────────────────────
    n_years = len(years)
    bar_width = max(32, min(80, int(640 / max(n_years, 1))))
    gap = max(14, bar_width // 3)
    chart_width  = max(700, n_years * (bar_width + gap) + 100)
    chart_height = 400
    pad_left, pad_right, pad_top, pad_bottom = 74, 24, 44, 64
    plot_w = chart_width - pad_left - pad_right
    plot_h = chart_height - pad_top - pad_bottom

    def to_py(val: float) -> float:
        """Convertit une valeur M€ en coordonnée Y pixel (SVG, y croît vers le bas)."""
        return pad_top + plot_h * (1.0 - (val - y_min) / y_span)

    zero_y = to_py(0.0)

    # ── SVG ──────────────────────────────────────────────────────
    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_width}" height="{chart_height}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # Grille horizontale + labels Y
    n_ticks = 6
    for i in range(n_ticks + 1):
        val = y_min + y_span * i / n_ticks
        py  = to_py(val)
        svg.append(
            f'<line x1="{pad_left}" y1="{py:.1f}" '
            f'x2="{pad_left + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.09)" stroke-width="1"/>'
        )
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" '
            f'fill="rgba(244,250,255,0.62)">{lbl}</text>'
        )

    # Ligne zéro (plus visible)
    svg.append(
        f'<line x1="{pad_left}" y1="{zero_y:.1f}" '
        f'x2="{pad_left + plot_w}" y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.36)" stroke-width="1.8"/>'
    )

    tooltips: list[str] = []

    for yi, year in enumerate(years):
        bx = pad_left + gap // 2 + yi * (bar_width + gap)
        cx = bx + bar_width / 2

        # Label année
        svg.append(
            f'<text x="{cx:.1f}" y="{chart_height - pad_bottom + 18}" '
            f'text-anchor="middle" font-size="11" '
            f'fill="rgba(244,250,255,0.80)">{year}</text>'
        )

        # ── Segments POSITIFS : empilés depuis zéro vers le haut ──
        # cursor_pos = sommet courant (en valeur M€), part de 0
        cursor_pos = 0.0
        for si, strat in enumerate(strats):
            val = float(pivot.loc[year, strat]) if year in pivot.index else 0.0
            if val <= 0:
                continue

            color = PALETTE[si % len(PALETTE)]
            top_val = cursor_pos + val      # sommet du segment
            bot_val = cursor_pos            # base du segment

            # En SVG : y croît vers le bas → top_val donne y plus petit (plus haut)
            py_top = to_py(top_val)
            py_bot = to_py(bot_val)         # = to_py(cursor_pos) = zero_y au début

            bh = max(py_bot - py_top, 1.0)
            cursor_pos = top_val

            tid   = f"tip_p_{yi}_{si}"
            short = strat.replace("FIMM - ", "")
            val_f = f"{val:,.1f} M€".replace(",", "\u00a0")

            svg.append(
                f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
                f'width="{bar_width}" height="{bh:.1f}" '
                f'fill="{color}" rx="2" opacity="0.88" '
                f'onmouseenter="showTip(\'{tid}\')" '
                f'onmouseleave="hideTip(\'{tid}\')" '
                f'style="cursor:pointer;"/>'
            )

            tip_x = min(bx + bar_width + 4, chart_width - 172)
            tip_y = max(py_top - 6, pad_top)
            tooltips.append(
                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="164" height="44" rx="8" '
                f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" '
                f'font-size="10" fill="rgba(244,250,255,0.72)">'
                f'{html_lib.escape(short[:32])}</text>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" '
                f'font-size="12" font-weight="bold" fill="{color}">'
                f'{val_f}</text></g>'
            )

        # ── Segments NÉGATIFS : empilés depuis zéro vers le bas ───
        # cursor_neg = base courante (en valeur M€, négative), part de 0
        cursor_neg = 0.0
        for si, strat in enumerate(strats):
            val = float(pivot.loc[year, strat]) if year in pivot.index else 0.0
            if val >= 0:
                continue

            color = PALETTE[si % len(PALETTE)]
            bot_val = cursor_neg + val      # bas du segment (plus négatif)
            top_val = cursor_neg            # haut du segment (= 0 au premier)

            py_top = to_py(top_val)         # to_py(0) = zero_y au premier segment
            py_bot = to_py(bot_val)         # plus bas en pixels car val < 0

            bh = max(py_bot - py_top, 1.0)
            cursor_neg = bot_val

            tid   = f"tip_n_{yi}_{si}"
            short = strat.replace("FIMM - ", "")
            val_f = f"{val:,.1f} M€".replace(",", "\u00a0")

            svg.append(
                f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
                f'width="{bar_width}" height="{bh:.1f}" '
                f'fill="{color}" rx="2" opacity="0.72" '
                f'onmouseenter="showTip(\'{tid}\')" '
                f'onmouseleave="hideTip(\'{tid}\')" '
                f'style="cursor:pointer;"/>'
            )

            tip_x = min(bx + bar_width + 4, chart_width - 172)
            tip_y = min(py_bot + 4, chart_height - pad_bottom - 50)
            tooltips.append(
                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="164" height="44" rx="8" '
                f'fill="rgba(10,15,26,0.94)" stroke="rgba(255,107,107,0.35)" stroke-width="1"/>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" '
                f'font-size="10" fill="rgba(244,250,255,0.72)">'
                f'{html_lib.escape(short[:32])}</text>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" '
                f'font-size="12" font-weight="bold" fill="{color}">'
                f'{val_f}</text></g>'
            )

        # ── Label total net (pos+neg) au-dessus ou en-dessous ─────
        total_net = yearly_pos[year] + yearly_neg[year]
        if total_net >= 0:
            lbl_y = to_py(yearly_pos[year]) - 5
        else:
            lbl_y = to_py(yearly_neg[year]) + 13

        lbl_color = "#33C481" if total_net >= 0 else "#FF6B6B"
        sign = "+" if total_net > 0 else ""
        total_f = f"{sign}{total_net:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{cx:.1f}" y="{lbl_y:.1f}" '
            f'text-anchor="middle" font-size="11" font-weight="bold" '
            f'fill="{lbl_color}">{total_f}</text>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")

    # ── Légende avec tooltip plein nom ───────────────────────────
    legend = ""
    for ci, strat in enumerate(strats):
        color = PALETTE[ci % len(PALETTE)]
        short = strat[:28] + "…" if len(strat) > 28 else strat
        legend += (
            f'<div class="legend-item">'
            f'<span class="legend-dot" style="background:{color};"></span>'
            f'<span class="legend-label">{html_lib.escape(short)}</span>'
            f'<div class="legend-tooltip">{html_lib.escape(strat)}</div>'
            f'</div>'
        )

    # Construire les données Excel
    excel_rows = []
    for yi, year in enumerate(years):
        for si, strat in enumerate(strats):
            val = float(pivot.loc[year, strat]) if year in pivot.index else 0.0
            if val != 0:
                excel_rows.append({"Year": year, "Strategy": strat, "Net Flows (M€)": round(val, 2)})

    svg_content = "".join(svg)
    return _wrap_chart_with_controls(
        svg_html=svg_content,
        title=f"{value_label} by Year — {group_label} (M€)",
        legend_html=legend,
        excel_rows=excel_rows,
        excel_filename=f"{value_label.lower().replace(' ', '_')}_{group_label[:30]}.xlsx",
    )






    # ── Dimensions ───────────────────────────────────────────────
    n_years = len(years)
    bar_width = max(32, min(72, int(580 / max(n_years, 1))))
    gap = max(14, bar_width // 3)
    chart_width  = max(700, n_years * (bar_width + gap) + 120)
    chart_height = 380
    pad_left, pad_right = 78, 78   # pad_right agrandi pour l'axe AUM
    pad_top, pad_bottom = 44, 60
    plot_w = chart_width - pad_left - pad_right
    plot_h = chart_height - pad_top - pad_bottom

    def to_py_f(val: float) -> float:
        return pad_top + plot_h * (1.0 - (val - yf_min) / yf_span)

    def to_py_a(val: float) -> float:
        return pad_top + plot_h * (1.0 - (val - ya_min) / ya_span)

    zero_y = to_py_f(0.0)

    # ── SVG ──────────────────────────────────────────────────────
    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_width}" height="{chart_height}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # ── Grille + axe Y gauche (Flows) ─────────────────────────────
    n_ticks = 5
    for i in range(n_ticks + 1):
        val = yf_min + yf_span * i / n_ticks
        py  = to_py_f(val)
        svg.append(
            f'<line x1="{pad_left}" y1="{py:.1f}" '
            f'x2="{pad_left + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.08)" stroke-width="1"/>'
        )
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" fill="rgba(244,250,255,0.55)">{lbl}</text>'
        )

    # Label axe Y gauche
    svg.append(
        f'<text x="12" y="{pad_top + plot_h // 2}" '
        f'text-anchor="middle" font-size="10" fill="rgba(244,250,255,0.55)" '
        f'transform="rotate(-90, 12, {pad_top + plot_h // 2})">Flows (M€)</text>'
    )

    # ── Axe Y droite (AUM) ────────────────────────────────────────
    for i in range(n_ticks + 1):
        val = ya_min + ya_span * i / n_ticks
        py  = to_py_a(val)
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left + plot_w + 8}" y="{py + 4:.1f}" '
            f'text-anchor="start" font-size="10" fill="rgba(57,178,182,0.80)">{lbl}</text>'
        )

    # Label axe Y droite
    rx = chart_width - 12
    ry = pad_top + plot_h // 2
    svg.append(
        f'<text x="{rx}" y="{ry}" '
        f'text-anchor="middle" font-size="10" fill="rgba(57,178,182,0.80)" '
        f'transform="rotate(90, {rx}, {ry})">AUM (M€)</text>'
    )

    # Ligne zéro
    svg.append(
        f'<line x1="{pad_left}" y1="{zero_y:.1f}" '
        f'x2="{pad_left + plot_w}" y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.30)" stroke-width="1.5"/>'
    )

    tooltips: list[str] = []
    aum_line_pts: list[tuple[float, float]] = []

    for yi, year in enumerate(years):
        bx = pad_left + gap // 2 + yi * (bar_width + gap)
        cx = bx + bar_width / 2

        # Label année
        svg.append(
            f'<text x="{cx:.1f}" y="{chart_height - pad_bottom + 18}" '
            f'text-anchor="middle" font-size="11" '
            f'fill="rgba(244,250,255,0.80)">{year}</text>'
        )

        # ── Barres Flows positifs ──────────────────────────────────
        cursor_pos = 0.0
        for si, strat in enumerate(strats):
            val = float(pivot_f.loc[year, strat]) if year in pivot_f.index else 0.0
            if val <= 0:
                continue
            color = PALETTE[si % len(PALETTE)]
            py_top = to_py_f(cursor_pos + val)
            py_bot = to_py_f(cursor_pos)
            bh = max(py_bot - py_top, 1.0)
            cursor_pos += val

            tid = f"tip_fp_{yi}_{si}"
            short = strat.replace("FIMM - ", "")
            val_f = f"{val:,.1f} M€".replace(",", "\u00a0")

            svg.append(
                f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
                f'width="{bar_width}" height="{bh:.1f}" '
                f'fill="{color}" rx="2" opacity="0.88" '
                f'onmouseenter="showTip(\'{tid}\')" '
                f'onmouseleave="hideTip(\'{tid}\')" '
                f'style="cursor:pointer;"/>'
            )
            tip_x = min(bx + bar_width + 4, chart_width - 172)
            tip_y = max(py_top - 6, pad_top)
            tooltips.append(
                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="164" height="44" rx="8" '
                f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
                f'fill="rgba(244,250,255,0.72)">{html_lib.escape(short[:32])}</text>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
                f'font-weight="bold" fill="{color}">{val_f}</text></g>'
            )

        # ── Barres Flows négatifs ──────────────────────────────────
        cursor_neg = 0.0
        for si, strat in enumerate(strats):
            val = float(pivot_f.loc[year, strat]) if year in pivot_f.index else 0.0
            if val >= 0:
                continue
            color = PALETTE[si % len(PALETTE)]
            py_top = to_py_f(cursor_neg)
            py_bot = to_py_f(cursor_neg + val)
            bh = max(py_bot - py_top, 1.0)
            cursor_neg += val

            tid = f"tip_fn_{yi}_{si}"
            short = strat.replace("FIMM - ", "")
            val_f = f"{val:,.1f} M€".replace(",", "\u00a0")

            svg.append(
                f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
                f'width="{bar_width}" height="{bh:.1f}" '
                f'fill="{color}" rx="2" opacity="0.72" '
                f'onmouseenter="showTip(\'{tid}\')" '
                f'onmouseleave="hideTip(\'{tid}\')" '
                f'style="cursor:pointer;"/>'
            )
            tip_x = min(bx + bar_width + 4, chart_width - 172)
            tip_y = min(py_bot + 4, chart_height - pad_bottom - 50)
            tooltips.append(
                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="164" height="44" rx="8" '
                f'fill="rgba(10,15,26,0.94)" stroke="rgba(255,107,107,0.35)" stroke-width="1"/>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
                f'fill="rgba(244,250,255,0.72)">{html_lib.escape(short[:32])}</text>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
                f'font-weight="bold" fill="{color}">{val_f}</text></g>'
            )

        # ── Point AUM pour la ligne ────────────────────────────────
        aum_val = aum_by_year.get(year, 0.0)
        if aum_val != 0:
            aum_line_pts.append((cx, to_py_a(aum_val), aum_val))

    # ── Ligne AUM ─────────────────────────────────────────────────
    AUM_COLOR = "#39B2B6"
    if len(aum_line_pts) >= 2:
        d_path = " ".join(
            f"{'M' if i == 0 else 'L'}{x:.1f},{y:.1f}"
            for i, (x, y, _) in enumerate(aum_line_pts)
        )
        svg.append(
            f'<path d="{d_path}" stroke="{AUM_COLOR}" stroke-width="2.5" '
            f'fill="none" stroke-linejoin="round" stroke-linecap="round"/>'
        )

    # Cercles + tooltips AUM
    for xi, (cx, cy, aum_val) in enumerate(aum_line_pts):
        tid = f"tip_aum_{xi}"
        aum_f = f"{aum_val:,.1f} M€".replace(",", "\u00a0")
        svg.append(
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="5" '
            f'fill="{AUM_COLOR}" stroke="rgba(10,15,26,0.9)" stroke-width="2" '
            f'onmouseenter="showTip(\'{tid}\')" '
            f'onmouseleave="hideTip(\'{tid}\')" '
            f'style="cursor:pointer;"/>'
        )
        tip_x = min(cx + 8, chart_width - 140)
        tip_y = max(cy - 52, pad_top)
        tooltips.append(
            f'<g id="{tid}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="130" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.94)" stroke="rgba(57,178,182,0.45)" stroke-width="1"/>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
            f'fill="rgba(244,250,255,0.72)">AUM</text>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
            f'font-weight="bold" fill="{AUM_COLOR}">{aum_f}</text></g>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")

    # ── Légende ──────────────────────────────────────────────────
    legend = ""
    for si, strat in enumerate(strats):
        color = PALETTE[si % len(PALETTE)]
        short = strat.replace("FIMM - ", "")
        legend += (
            f'<div style="display:flex;align-items:center;gap:7px;">'
            f'<span style="display:inline-block;width:12px;height:12px;'
            f'border-radius:3px;background:{color};flex-shrink:0;"></span>'
            f'<span style="font-size:11px;color:rgba(244,250,255,0.84);'
            f'line-height:1.3;">{html_lib.escape(short)}</span></div>'
        )
    legend += (
        f'<div style="display:flex;align-items:center;gap:7px;margin-top:6px;">'
        f'<span style="display:inline-block;width:22px;height:3px;'
        f'background:{AUM_COLOR};border-radius:2px;flex-shrink:0;"></span>'
        f'<span style="font-size:11px;color:rgba(57,178,182,0.90);">AUM</span></div>'
    )

    return f"""
<div style="
  background:linear-gradient(180deg,rgba(18,25,40,0.88),rgba(10,15,26,0.82));
  border:1px solid rgba(0,160,227,0.22);
  border-radius:18px;
  padding:16px 18px 14px;
  box-shadow:0 18px 46px rgba(0,0,0,0.30);
  margin-bottom:14px;
">
  <div style="font-size:0.96rem;font-weight:850;color:#DDEBFA;margin-bottom:12px;">
    Net Flows &amp; AUM by Year — {html_lib.escape(group_label)}
    <span style="font-size:0.78rem;color:rgba(244,250,255,0.60);
    font-weight:500;margin-left:8px;">(M€)</span>
  </div>
  <div style="display:flex;align-items:flex-start;gap:18px;">
    <div style="overflow-x:auto;flex:1 1 auto;min-width:0;">
      {"".join(svg)}
    </div>
    <div style="flex:0 0 auto;display:flex;flex-direction:column;
    gap:7px;padding:6px 0;min-width:150px;max-width:190px;">
      {legend}
    </div>
  </div>
</div>
<script>
function showTip(id){{var e=document.getElementById(id);if(e)e.style.display='block';}}
function hideTip(id){{var e=document.getElementById(id);if(e)e.style.display='none';}}
</script>
"""


def _build_quarter_combo_chart(
    quarter_df: pd.DataFrame,
    strategy: str,
) -> str:
    if quarter_df is None or quarter_df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No quarterly data available.</div>"

    sub = quarter_df[quarter_df["Strategy"].eq(strategy)].copy()
    if sub.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No quarterly data for {html_lib.escape(strategy)}.</div>"

    # ── Trier par année puis quarter ─────────────────────────────
    q_order = {"Q1": 1, "Q2": 2, "Q3": 3, "Q4": 4}
    sub["q_num"] = sub["Quarter"].map(lambda q: q_order.get(str(q).strip().upper(), 99))
    sub = sub.sort_values(["Year", "q_num"]).reset_index(drop=True)

    # ── Filtrer les 5 dernières années ───────────────────────────
    all_years_sorted = sorted(sub["Year"].unique().tolist())
    last_5_years = all_years_sorted[-5:]
    sub = sub[sub["Year"].isin(last_5_years)].reset_index(drop=True)

    labels     = [str(row["Quarter"]) for _, row in sub.iterrows()]
    years_list = sub["Year"].tolist()
    flows_list = sub["Net Flows"].tolist()
    n_bars     = len(sub)

    if n_bars == 0:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No quarterly data after filtering.</div>"

    unique_years = sorted(sub["Year"].unique().tolist())
    n_years_shown = len(unique_years)

    # ── Limites Y flows ───────────────────────────────────────────
    pos_vals = [v for v in flows_list if v > 0]
    neg_vals = [v for v in flows_list if v < 0]
    yf_max = max(pos_vals, default=0) * 1.30 if pos_vals else 50
    yf_min = min(neg_vals, default=0) * 1.30 if neg_vals else -50
    if yf_max <= 0:
        yf_max = 50
    if yf_min >= 0:
        yf_min = -50
    yf_span = yf_max - yf_min

    # ── Dimensions ───────────────────────────────────────────────
    bar_width  = max(32, min(58, int(480 / max(n_bars, 1))))
    gap        = max(6,  bar_width // 8)
    year_gap   = 28   # espace supplémentaire ENTRE années


    # Largeur totale
    chart_width = (
        78 + 24
        + n_bars * (bar_width + gap)
        + (n_years_shown - 1) * year_gap
        + 60
    )
    chart_width  = max(960, chart_width)
    chart_height = 420
    pad_left, pad_right = 68, 20
    pad_top,  pad_bottom = 74, 72
    plot_w = chart_width - pad_left - pad_right
    plot_h = chart_height - pad_top - pad_bottom

    def to_py(val: float) -> float:
        return pad_top + plot_h * (1.0 - (val - yf_min) / yf_span)

    zero_y = to_py(0.0)

    QUARTER_COLORS = {
        "Q1": "#00A0E3",
        "Q2": "#39B2B6",
        "Q3": "#F07D00",
        "Q4": "#8A4185",
    }

    # ── SVG ──────────────────────────────────────────────────────
    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_width}" height="{chart_height}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # Grille + labels Y
    n_ticks = 6
    for i in range(n_ticks + 1):
        val = yf_min + yf_span * i / n_ticks
        py  = to_py(val)
        svg.append(
            f'<line x1="{pad_left}" y1="{py:.1f}" '
            f'x2="{pad_left + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.08)" stroke-width="1"/>'
        )
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" fill="rgba(244,250,255,0.58)">{lbl}</text>'
        )

    # Label axe Y
    svg.append(
        f'<text x="13" y="{pad_top + plot_h // 2}" '
        f'text-anchor="middle" font-size="10" fill="rgba(244,250,255,0.55)" '
        f'transform="rotate(-90,13,{pad_top + plot_h // 2})">Flows (M€)</text>'
    )

    # Ligne zéro
    svg.append(
        f'<line x1="{pad_left}" y1="{zero_y:.1f}" '
        f'x2="{pad_left + plot_w}" y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.35)" stroke-width="2"/>'
    )

    tooltips: list[str] = []
    prev_year = None

    for bi in range(n_bars):
        val_f = float(flows_list[bi])
        lbl   = labels[bi]
        year  = years_list[bi]

        yi_local  = unique_years.index(year)
        year_offset = yi_local * year_gap
        bx = pad_left + bi * (bar_width + gap) + year_offset
        cx = bx + bar_width / 2

        # ── Séparateur d'année ────────────────────────────────────
        if year != prev_year:
            # Fond zone alternée
            quarters_in_year = [j for j, y in enumerate(years_list) if y == year]
            zone_x = pad_left + quarters_in_year[0] * (bar_width + gap) + yi_local * year_gap
            zone_w = (len(quarters_in_year) * (bar_width + gap)) - gap // 2
            if yi_local % 2 == 0:
                svg.append(
                    f'<rect x="{zone_x:.1f}" y="{pad_top}" '
                    f'width="{zone_w:.1f}" height="{plot_h}" '
                    f'fill="rgba(255,255,255,0.035)" rx="0"/>'
                )

            # Séparateur vertical
            if bi > 0:
                sep_x = bx - year_gap // 2 - gap // 2
                svg.append(
                    f'<line x1="{sep_x:.1f}" y1="{pad_top - 6}" '
                    f'x2="{sep_x:.1f}" y2="{pad_top + plot_h + 6}" '
                    f'stroke="rgba(255,255,255,0.60)" stroke-width="2"/>'
                )

            # Label année centré
            cx_year = (
                pad_left
                + ((quarters_in_year[0] + quarters_in_year[-1]) / 2) * (bar_width + gap)
                + bar_width / 2
                + yi_local * year_gap
            )
            svg.append(
                f'<text x="{cx_year:.1f}" y="{chart_height - pad_bottom + 32}" '
                f'text-anchor="middle" font-size="12" font-weight="900" '
                f'fill="#FFFFFF">{year}</text>'
            )

            # ── Vignette annuelle au-dessus de la zone ────────────
            total_y = sum(
                float(flows_list[k])
                for k, yr in enumerate(years_list)
                if yr == year
            )
            vig_color = "#33C481" if total_y >= 0 else "#FF6B6B"
            vig_sign  = "+" if total_y >= 0 else ""
            vig_val   = f"{vig_sign}{total_y:,.0f}".replace(",", "\u00a0")

            # Largeur et position de la vignette centrée sur l'année
            vig_w  = max(len(vig_val) * 7 + 22, 62)
            vig_h  = 36
            vig_x  = cx_year - vig_w / 2
            vig_y  = 6  # tout en haut du SVG

            # Fond de la vignette
            svg.append(
                f'<rect x="{vig_x:.1f}" y="{vig_y}" '
                f'width="{vig_w:.1f}" height="{vig_h}" rx="8" '
                f'fill="rgba(22,31,48,0.88)" '
                f'stroke="{vig_color}" stroke-width="1.2" stroke-opacity="0.55"/>'
            )
            # Année
            svg.append(
                f'<text x="{cx_year:.1f}" y="{vig_y + 14}" '
                f'text-anchor="middle" font-size="10" font-weight="900" '
                f'fill="#FFFFFF">{year}</text>'
            )
            # Total annuel
            svg.append(
                f'<text x="{cx_year:.1f}" y="{vig_y + 28}" '
                f'text-anchor="middle" font-size="11" font-weight="800" '
                f'fill="{vig_color}">{html_lib.escape(vig_val)}</text>'
            )

            prev_year = year


        # Label quarter
        svg.append(
            f'<text x="{cx:.1f}" y="{chart_height - pad_bottom + 14}" '
            f'text-anchor="middle" font-size="9" '
            f'fill="rgba(244,250,255,0.75)">{html_lib.escape(lbl)}</text>'
        )

        # ── Barre ─────────────────────────────────────────────────
        q_key = str(lbl).strip().upper()[:2]
        color = QUARTER_COLORS.get(q_key, "#457296")

        if val_f > 0:
            py_top = to_py(val_f)
            py_bot = zero_y
        elif val_f < 0:
            py_top = zero_y
            py_bot = to_py(val_f)
        else:
            py_top = zero_y - 1
            py_bot = zero_y + 1

        bh = max(abs(py_bot - py_top), 1.5)

        tid_f = f"tip_f_{bi}"
        val_str = f"{val_f:,.1f} M€".replace(",", "\u00a0")

        svg.append(
            f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
            f'width="{bar_width}" height="{bh:.1f}" '
            f'fill="{color}" rx="3" opacity="0.92" '
            f'onmouseenter="showTip(\'{tid_f}\')" '
            f'onmouseleave="hideTip(\'{tid_f}\')" '
            f'style="cursor:pointer;"/>'
        )

        # Label valeur sur la barre
        if abs(val_f) >= 1.0:
            val_lbl = f"{val_f:+,.0f}".replace(",", "\u00a0")
            lbl_color = "#33C481" if val_f > 0 else "#FF6B6B"
            lbl_y = (py_top - 6) if val_f > 0 else (py_bot + 14)
            lbl_y = max(lbl_y, pad_top + 11)
            lbl_y = min(lbl_y, pad_top + plot_h - 4)
            svg.append(
                f'<text x="{cx:.1f}" y="{lbl_y:.1f}" '
                f'text-anchor="middle" font-size="9" font-weight="bold" '
                f'fill="{lbl_color}">{html_lib.escape(val_lbl)}</text>'
            )

        # Tooltip
        tip_x = min(bx + bar_width + 4, chart_width - 155)
        tip_y = max(min(py_top, py_bot) - 6, pad_top)
        val_color = "#33C481" if val_f > 0 else "#FF6B6B"
        tooltips.append(
            f'<g id="{tid_f}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="148" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
            f'fill="rgba(244,250,255,0.72)">{year} {html_lib.escape(lbl)} — Flows</text>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
            f'font-weight="bold" fill="{val_color}">{val_str}</text></g>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")



    excel_rows = [
        {"Year": years_list[i], "Quarter": labels[i], "Net Flows (M€)": round(flows_list[i], 2)}
        for i in range(n_bars)
    ]
    svg_content = "".join(svg)
    return _wrap_chart_with_controls(
        svg_html=svg_content,
        title=f"Net Flows by Quarter — {strategy} (M€)",
        excel_rows=excel_rows,
        excel_filename=f"quarterly_{strategy[:30]}.xlsx",
    )



def _build_mtd_comparison_chart(
    mtd_df: pd.DataFrame,
    strategy: str,
) -> str:
    """
    Graphique comparaison mensuelle N vs N-1.
    Barres groupées : mois 1-12, deux barres côte à côte (N-1 gris, N couleur).
    Clic sur une barre → popup liste des clients sortis (présents N-1, absents N).
    """
    if mtd_df is None or mtd_df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No MTD details data available.</div>"

    sub = mtd_df[mtd_df["Strategy"].eq(strategy)].copy()
    if sub.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No MTD data for {html_lib.escape(strategy)}.</div>"

    years = sorted(sub["Year"].unique().tolist(), reverse=True)
    if len(years) < 1:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data.</div>"

    year_n   = years[0]
    year_n1  = years[1] if len(years) > 1 else None

    MONTH_LABELS = ["Jan","Feb","Mar","Apr","May","Jun",
                    "Jul","Aug","Sep","Oct","Nov","Dec"]

    # ── Agrégation flows par mois ─────────────────────────────────
    flows_n:  dict[int, float] = {}
    flows_n1: dict[int, float] = {}
    for m in range(1, 13):
        r = sub[(sub["Year"].eq(year_n)) & (sub["Month"].eq(m))]
        flows_n[m] = float(r["Flows"].sum()) if not r.empty else 0.0
        if year_n1:
            r1 = sub[(sub["Year"].eq(year_n1)) & (sub["Month"].eq(m))]
            flows_n1[m] = float(r1["Flows"].sum()) if not r1.empty else 0.0

    # ── Clients sortis : présents en N-1 mais absents en N ────────
    # Pour chaque mois : clients ayant eu des flux en N-1 mais 0 en N
    # ── Tableau comparatif : tous clients actifs N-1 ou N ─────────
    # Affiche : clients présents en N-1 (flux≠0) avec flux N-1 et flux N
    # Triés par |flux N-1| décroissant, puis clients nouveaux en N
    churned_by_month: dict[int, list[dict]] = {}
    if year_n1:
        for m in range(1, 13):
            # Tous les clients ayant eu des flux ≠ 0 en N-1
            df_n1 = sub[(sub["Year"].eq(year_n1)) & (sub["Month"].eq(m)) & (sub["Flows"].abs().gt(0.001))]

            # Tous les clients ayant eu des flux ≠ 0 en N
            df_n  = sub[(sub["Year"].eq(year_n))  & (sub["Month"].eq(m)) & (sub["Flows"].abs().gt(0.001))]


            clients_n1 = set(df_n1["Client"].unique().tolist())
            clients_n  = set(df_n["Client"].unique().tolist())

            # Garder uniquement les clients avec flux N ≠ 0
            # (les "sortis" purs N-1 sans flux N sont exclus)
            all_clients = clients_n


            rows_all = []
            for c in sorted(all_clients):
                fl_n1_series = sub[
                    (sub["Year"].eq(year_n1)) & (sub["Month"].eq(m)) & (sub["Client"].eq(c))
                ]["Flows"]
                fl_n1 = float(fl_n1_series.sum()) if not fl_n1_series.empty else 0.0

                fl_n_series = sub[
                    (sub["Year"].eq(year_n)) & (sub["Month"].eq(m)) & (sub["Client"].eq(c))
                ]["Flows"]
                fl_n = float(fl_n_series.sum()) if not fl_n_series.empty else 0.0


                # Statut
                if c in clients_n1 and c not in clients_n:
                    status = "sorti"
                elif c not in clients_n1 and c in clients_n:
                    status = "nouveau"
                else:
                    status = "présent"

                rows_all.append({
                    "client":   c,
                    "flows_n1": fl_n1,
                    "flows_n":  fl_n,
                    "status":   status,
                })
            
            # Trier : présents (avec N-1) d'abord par |flux N| desc, puis nouveaux
            # Garder uniquement les clients présents dans les deux années
            rows_present = [r for r in rows_all if r["status"] == "présent"]
            rows_present.sort(key=lambda x: -abs(x["flows_n"]))
            churned_by_month[m] = rows_present



    # ── Limites Y ─────────────────────────────────────────────────
    all_vals = list(flows_n.values()) + list(flows_n1.values())
    pos_vals = [v for v in all_vals if v > 0]
    neg_vals = [v for v in all_vals if v < 0]
    y_max = max(pos_vals, default=0) * 1.30 or 50
    y_min = min(neg_vals, default=0) * 1.30 or -50
    if y_max <= 0: y_max = 50
    if y_min >= 0: y_min = -50
    y_span = y_max - y_min

    # ── Dimensions ───────────────────────────────────────────────
    n_months   = 12
    grp_w      = 80   # largeur groupe (2 barres)
    bar_w      = 28
    bar_gap    = 6
    grp_gap    = 18
    chart_w    = 80 + n_months * (grp_w + grp_gap) + 40
    chart_h    = 460
    pad_l, pad_r = 72, 20
    pad_t, pad_b = 44, 80
    plot_w = chart_w - pad_l - pad_r
    plot_h = chart_h - pad_t - pad_b

    def to_py(val: float) -> float:
        return pad_t + plot_h * (1.0 - (val - y_min) / y_span)

    zero_y = to_py(0.0)

    COLOR_N   = "#00A0E3"
    COLOR_N1  = "#7B8EAD"
    COLOR_NEG_N  = "#FF6B6B"
    COLOR_NEG_N1 = "#C94F39"

    # ── Sérialiser churned pour JS ────────────────────────────────
    import json as _json
    churned_json = _json.dumps(churned_by_month)

    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" id="mtd-svg-main" '
        f'width="{chart_w}" height="{chart_h}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # Grille + axe Y
    n_ticks = 6
    for i in range(n_ticks + 1):
        val = y_min + y_span * i / n_ticks
        py  = to_py(val)
        svg.append(
            f'<line x1="{pad_l}" y1="{py:.1f}" '
            f'x2="{pad_l + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.08)" stroke-width="1"/>'
        )
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_l - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" '
            f'fill="rgba(244,250,255,0.60)">{lbl}</text>'
        )

    svg.append(
        f'<text x="13" y="{pad_t + plot_h // 2}" '
        f'text-anchor="middle" font-size="10" fill="rgba(244,250,255,0.55)" '
        f'transform="rotate(-90,13,{pad_t + plot_h // 2})">Flows (M€)</text>'
    )

    # Ligne zéro
    svg.append(
        f'<line x1="{pad_l}" y1="{zero_y:.1f}" '
        f'x2="{pad_l + plot_w}" y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.35)" stroke-width="2"/>'
    )

    tooltips: list[str] = []

    for mi, month in enumerate(range(1, 13)):
        grp_x = pad_l + grp_gap // 2 + mi * (grp_w + grp_gap)
        cx    = grp_x + grp_w / 2

        # Label mois
        svg.append(
            f'<text x="{cx:.1f}" y="{chart_h - pad_b + 18}" '
            f'text-anchor="middle" font-size="11" font-weight="700" '
            f'fill="rgba(244,250,255,0.85)">{MONTH_LABELS[month-1]}</text>'
        )

        # ── Barre N-1 (gauche) ────────────────────────────────────
        if year_n1:
            val1 = flows_n1[month]
            color1 = COLOR_N1 if val1 >= 0 else COLOR_NEG_N1
            bx1 = grp_x
            if val1 >= 0:
                py_top1 = to_py(val1)
                py_bot1 = zero_y
            else:
                py_top1 = zero_y
                py_bot1 = to_py(val1)
            bh1 = max(abs(py_bot1 - py_top1), 2.0)

            tid1 = f"tip_n1_{mi}"
            svg.append(
                f'<rect x="{bx1:.1f}" y="{py_top1:.1f}" '
                f'width="{bar_w}" height="{bh1:.1f}" '
                f'fill="{color1}" rx="3" opacity="0.72" '
                f'onmouseenter="showTip(\'{tid1}\')" '
                f'onmouseleave="hideTip(\'{tid1}\')" '
                f'style="cursor:pointer;"/>'
            )
            lbl1_color = "#9BC4E8" if val1 >= 0 else "#FFAAAA"
            sign1 = "+" if val1 >= 0 else ""
            svg.append(
                f'<text x="{bx1 + bar_w/2:.1f}" y="{(py_top1 - 5) if val1 >= 0 else (py_bot1 + 14):.1f}" '
                f'text-anchor="middle" font-size="8" font-weight="bold" '
                f'fill="{lbl1_color}">'
                f'{sign1}{val1:,.0f}'.replace(",", "\u00a0") + '</text>'
            )
            tip1_x = min(bx1 + bar_w + 4, chart_w - 165)
            tip1_y = max(min(py_top1, py_bot1) - 6, pad_t)
            tooltips.append(
                f'<g id="{tid1}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip1_x:.1f}" y="{tip1_y:.1f}" width="158" height="44" rx="8" '
                f'fill="rgba(10,15,26,0.96)" stroke="rgba(123,142,173,0.45)" stroke-width="1"/>'
                f'<text x="{tip1_x+8:.1f}" y="{tip1_y+15:.1f}" font-size="10" '
                f'fill="rgba(244,250,255,0.72)">{MONTH_LABELS[month-1]} {year_n1}</text>'
                f'<text x="{tip1_x+8:.1f}" y="{tip1_y+32:.1f}" font-size="12" '
                f'font-weight="bold" fill="{lbl1_color}">'
                f'{sign1}{val1:,.1f}'.replace(",", "\u00a0") + ' M€</text></g>'
            )

        # ── Barre N (droite) ──────────────────────────────────────
        val_n = flows_n[month]
        color_n = COLOR_N if val_n >= 0 else COLOR_NEG_N
        bx_n = grp_x + bar_w + bar_gap
        if val_n >= 0:
            py_top_n = to_py(val_n)
            py_bot_n = zero_y
        else:
            py_top_n = zero_y
            py_bot_n = to_py(val_n)
        bh_n = max(abs(py_bot_n - py_top_n), 2.0)

        # Nombre de clients sortis pour ce mois
        n_churned = len(churned_by_month.get(month, []))
        churn_indicator = f" ⚠ {n_churned}" if n_churned > 0 else ""

        tid_n = f"tip_n_{mi}"
        bar_click_id = f"churn-bar-{month}"
        svg.append(
            f'<rect id="{bar_click_id}" x="{bx_n:.1f}" y="{py_top_n:.1f}" '
            f'width="{bar_w}" height="{bh_n:.1f}" '
            f'fill="{color_n}" rx="3" opacity="0.92" '
            f'onmouseenter="showTip(\'{tid_n}\')" '
            f'onmouseleave="hideTip(\'{tid_n}\')" '
            f'style="cursor:pointer;"/>'
        )



        # Indicateur clients sortis (point orange)
        if n_churned > 0:
            dot_x = bx_n + bar_w / 2   # centré sur la barre N
            # Placer le point AU-DESSUS du label valeur pour éviter l'overlap
            # label valeur est à py_top_n - 5 (si positif) ou py_bot_n + 14 (si négatif)
            if val_n >= 0:
                # barre monte vers le haut → point encore plus haut que le label
                dot_y = py_top_n - 18
            else:
                # barre descend → point au-dessus de la barre (côté zéro)
                dot_y = py_top_n - 12
            dot_y = max(dot_y, pad_t + 8)
            dot_y = min(dot_y, pad_t + plot_h - 8)

            dot_click_id = f"churn-dot-{month}"
            svg.append(
                f'<circle id="{dot_click_id}" cx="{dot_x:.1f}" cy="{dot_y:.1f}" r="7" '
                f'fill="#F07D00" stroke="rgba(255,255,255,0.7)" stroke-width="1.5" '
                f'style="cursor:pointer;" '
                f'onmouseenter="showTip(\'tip_churn_{mi}\')" '
                f'onmouseleave="hideTip(\'tip_churn_{mi}\')" />'
            )


            tooltips.append(
                f'<g id="tip_churn_{mi}" style="display:none;pointer-events:none;">'
                f'<rect x="{min(dot_x + 10, chart_w - 200):.1f}" y="{max(dot_y - 14, pad_t):.1f}" '

                f'width="192" height="28" rx="6" '
                f'fill="rgba(10,15,26,0.96)" stroke="#F07D00" stroke-width="1"/>'
                f'<text x="{min(dot_x + 16, chart_w - 192):.1f}" y="{max(dot_y - 6, pad_t + 16):.1f}" '
                f'font-size="11" fill="#F07D00" font-weight="bold">'
                f'⚠ {n_churned} client(s) sorti(s) — cliquer</text>'
                f'</g>'
            )

        lbl_n_color = "#33C481" if val_n >= 0 else "#FF6B6B"
        sign_n = "+" if val_n >= 0 else ""
        svg.append(
            f'<text x="{bx_n + bar_w/2:.1f}" y="{(py_top_n - 5) if val_n >= 0 else (py_bot_n + 14):.1f}" '
            f'text-anchor="middle" font-size="8" font-weight="bold" '
            f'fill="{lbl_n_color}">'
            f'{sign_n}{val_n:,.0f}'.replace(",", "\u00a0") + '</text>'
        )

        tip_n_x = min(bx_n + bar_w + 4, chart_w - 165)
        tip_n_y = max(min(py_top_n, py_bot_n) - 6, pad_t)
        tooltips.append(
            f'<g id="{tid_n}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_n_x:.1f}" y="{tip_n_y:.1f}" width="158" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.96)" stroke="rgba(0,160,227,0.45)" stroke-width="1"/>'
            f'<text x="{tip_n_x+8:.1f}" y="{tip_n_y+15:.1f}" font-size="10" '
            f'fill="rgba(244,250,255,0.72)">{MONTH_LABELS[month-1]} {year_n}</text>'
            f'<text x="{tip_n_x+8:.1f}" y="{tip_n_y+32:.1f}" font-size="12" '
            f'font-weight="bold" fill="{lbl_n_color}">'
            f'{sign_n}{val_n:,.1f}'.replace(",", "\u00a0") + f' M€{churn_indicator}</text></g>'
        )

    svg.extend(tooltips)

    # Légende
    legend_y = chart_h - pad_b + 42
    legend_items = [
        (COLOR_N,   f"{year_n} (current)"),
        (COLOR_N1,  f"{year_n1} (prev)" if year_n1 else "N-1"),
        ("#F07D00", "📊 Clients actifs — cliquer pour détail"),

    ]
    lx = pad_l
    for c, lbl in legend_items:
        svg.append(f'<rect x="{lx}" y="{legend_y - 10}" width="12" height="12" rx="3" fill="{c}"/>')
        svg.append(
            f'<text x="{lx + 16}" y="{legend_y}" font-size="11" '
            f'fill="rgba(244,250,255,0.84)">{html_lib.escape(lbl)}</text>'
        )
        lx += 180

    svg.append("</svg>")

    # ── Excel ─────────────────────────────────────────────────────
    excel_rows = []
    for m in range(1, 13):
        excel_rows.append({
            "Month": MONTH_LABELS[m-1],
            f"Flows {year_n} (M€)":  round(flows_n[m], 2),
            f"Flows {year_n1} (M€)": round(flows_n1.get(m, 0), 2) if year_n1 else 0,
            "Clients sortis": len(churned_by_month.get(m, [])),
        })


    # IDs des éléments cliquables (barres N + points orange)
    clickable_ids: list[str] = []
    for m in range(1, 13):
        clickable_ids.append({"id": f"churn-bar-{m}", "month": m})
        if len(churned_by_month.get(m, [])) > 0:
            clickable_ids.append({"id": f"churn-dot-{m}", "month": m})
    
    import json as _json
    clickable_ids_json = _json.dumps(clickable_ids)

    svg_content = "".join(svg)

    # ── Wrapping avec _wrap_chart_with_controls pour fullscreen/PNG/Excel ──
    chart_html = _wrap_chart_with_controls(
        svg_html=svg_content,
        title=f"MTD Flows — {strategy} : {year_n} vs {year_n1 or 'N-1'}",
        excel_rows=excel_rows,
        excel_filename=f"mtd_{strategy[:25]}.xlsx",
    )

    return f"""<!DOCTYPE html>


<html>
<head><meta charset="utf-8">
<style>
* {{ box-sizing: border-box; margin:0; padding:0; }}
body {{ font-family:'Segoe UI',Inter,Arial,sans-serif; background:transparent; overflow-x:hidden; }}

.mtd-shell {{
  background:linear-gradient(180deg,rgba(18,25,40,0.88),rgba(10,15,26,0.82));
  border:1px solid rgba(0,160,227,0.22); border-radius:18px;
  padding:14px 16px 12px; box-shadow:0 18px 46px rgba(0,0,0,0.30);
}}
.mtd-topbar {{ display:flex; align-items:center; justify-content:space-between; margin-bottom:10px; gap:10px; }}
.mtd-title {{ font-size:0.94rem; font-weight:850; color:#DDEBFA; flex:1; }}
.mtd-actions {{ display:flex; gap:7px; flex-shrink:0; }}
.action-btn {{
  border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95); color:#F4FAFF;
  width:30px; height:30px; border-radius:8px; cursor:pointer; font-size:14px; font-weight:800;
  display:inline-flex; align-items:center; justify-content:center;
}}
.action-btn:hover {{ background:rgba(0,160,227,0.18); }}

/* ── Modal — positionné dans le flux, pas en fixed ── */
#churn-panel {{
  display:none;
  margin-top:12px;
  background:linear-gradient(180deg,rgba(18,25,40,0.98),rgba(10,15,26,0.96));
  border:1px solid rgba(0,160,227,0.30); border-radius:18px;
  box-shadow:0 24px 70px rgba(0,0,0,0.55);
  overflow:hidden;
}}
#churn-panel.open {{ display:block; }}
.churn-header {{
  display:flex; align-items:center; justify-content:space-between;
  padding:14px 16px 10px; border-bottom:1px solid rgba(255,255,255,0.10);
}}
.churn-title {{ font-size:0.96rem; font-weight:850; color:#DDEBFA; }}
.churn-close {{
  border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95); color:#F4FAFF;
  width:28px; height:28px; border-radius:8px; cursor:pointer; font-size:16px; font-weight:800;
  display:inline-flex; align-items:center; justify-content:center;
}}
.churn-subtitle {{
  padding:7px 16px 5px; font-size:0.78rem; color:rgba(244,250,255,0.62);
  border-bottom:1px solid rgba(255,255,255,0.06);
}}
.churn-body {{
  max-height:320px; overflow-y:auto;
  scrollbar-width:thin; scrollbar-color:rgba(0,160,227,0.35) transparent;
}}
.churn-body::-webkit-scrollbar {{ width:4px; }}
.churn-body::-webkit-scrollbar-thumb {{ background:rgba(0,160,227,0.35); border-radius:4px; }}
table.churn-table {{
  width:100%; border-collapse:collapse; color:#F4FAFF; font-size:0.86rem;
}}
table.churn-table thead th {{
  position:sticky; top:0; z-index:2;
  background:linear-gradient(180deg,rgba(0,79,159,0.65),rgba(0,50,110,0.58));
  color:#DDEBFA; padding:9px 14px; text-align:left;
  border-bottom:2px solid rgba(0,160,227,0.45); font-weight:850;
}}
table.churn-table tbody td {{ padding:9px 14px; border-bottom:1px solid rgba(255,255,255,0.05); }}
table.churn-table tbody tr:nth-child(even) {{ background:rgba(255,255,255,0.03); }}
table.churn-table tbody tr:hover {{ background:rgba(0,160,227,0.10); }}
.churn-neg {{ color:#FF6B6B; font-weight:800; }}
.churn-pos {{ color:#33C481; font-weight:800; }}
.churn-empty {{ padding:22px; text-align:center; color:rgba(244,250,255,0.55); font-style:italic; }}
.churn-footer {{
  padding:8px 16px; font-size:0.74rem; color:rgba(244,250,255,0.45);
  border-top:1px solid rgba(255,255,255,0.08);
}}
</style>
</head>
<body>

{chart_html}


<!-- Panel clients sortis — dans le flux, pas en fixed -->
<div id="churn-panel">
  <div class="churn-header">
    <div class="churn-title" id="churn-title">Clients sortis</div>
    <div style="display:flex;gap:6px;align-items:center;">
      <button class="churn-close" id="churn-xl-btn" title="Download Excel" style="font-size:13px;">📥</button>
      <button class="churn-close" id="churn-fs-btn" title="Fullscreen" style="font-size:13px;">⛶</button>
      <button class="churn-close" id="churn-close-btn">×</button>
    </div>
  </div>

  <div class="churn-subtitle" id="churn-subtitle"></div>
  <div class="churn-body" id="churn-body"></div>
  <div class="churn-footer">
    Clients présents en N-1 sur ce mois, absents en N — à relancer commercialement.
  </div>
</div>

<script>
var MONTH_LABELS = {_json.dumps(MONTH_LABELS)};
var CHURNED_DATA = {churned_json};
var YEAR_N  = {year_n};
var YEAR_N1 = {year_n1 or 'null'};

function showTip(id) {{ var e=document.getElementById(id); if(e) e.style.display='block'; }}
function hideTip(id) {{ var e=document.getElementById(id); if(e) e.style.display='none'; }}

function showChurned(month) {{
  var data   = CHURNED_DATA[String(month)] || [];
  var mLabel = MONTH_LABELS[month - 1];

  document.getElementById('churn-title').textContent =
    '📊 Comparaison clients — ' + mLabel + ' ' + YEAR_N + ' vs ' + (YEAR_N1||'N-1');


  var sub = document.getElementById('churn-subtitle');
  // Tous les éléments sont "présent" (filtrés en Python)

  sub.textContent = data.length + ' client(s) présent(s) en ' +
    YEAR_N + ' et en ' + (YEAR_N1||'N-1') + ' — ' + mLabel;




  var bodyEl = document.getElementById('churn-body');
  if (data.length === 0) {{
    bodyEl.innerHTML = '<div class="churn-empty">Aucun client présent dans les deux années sur ce mois.</div>';
  }} else {{


    var rows = data.map(function(d, idx) {{
      var fn1  = parseFloat(d.flows_n1) || 0;
      var fn   = parseFloat(d.flows_n)  || 0;
      var sn1  = fn1 >= 0 ? '+' : '';
      var sn   = fn  >= 0 ? '+' : '';
      var cn1  = fn1 > 0 ? 'churn-pos' : (fn1 < 0 ? 'churn-neg' : '');
      var cn   = fn  > 0 ? 'churn-pos' : (fn  < 0 ? 'churn-neg' : '');
      var fn1s = fn1.toLocaleString('fr-FR', {{minimumFractionDigits:2,maximumFractionDigits:2}});
      var fns  = fn.toLocaleString('fr-FR',  {{minimumFractionDigits:2,maximumFractionDigits:2}});


      // Variation selon règle métier :
      // N- et N-1-  → somme (N + N-1) → résultat négatif
      // N+ et N-1+  → somme (N + N-1) → résultat positif
      // N- et N-1+  → différence (N - N-1) → valeur nette
      // N+ et N-1-  → différence (N - N-1)
      var diff;
      if (fn >= 0 && fn1 >= 0) {{
        diff = fn + fn1;           // deux positifs → somme
      }} else if (fn < 0 && fn1 < 0) {{
        diff = fn + fn1;           // deux négatifs → somme (résultat négatif)
      }} else {{
        diff = fn - fn1;           // signes opposés → différence nette
      }}
      var sdiff = diff >= 0 ? '+' : '';
      var cdiff = diff > 0 ? 'churn-pos' : (diff < 0 ? 'churn-neg' : '');
      var diffs = diff.toLocaleString('fr-FR', {{minimumFractionDigits:2,maximumFractionDigits:2}});



      // Symbole tendance basé sur la variation
      var trend;
      if (diff > 0) {{
        trend = '<span style="font-size:1.1rem;color:#33C481;">▲</span>';
      }} else if (diff < 0) {{
        trend = '<span style="font-size:1.1rem;color:#FF6B6B;">▼</span>';
      }} else {{
        trend = '<span style="font-size:1.1rem;color:rgba(244,250,255,0.55);">▶</span>';
      }}

      return '<tr>' +
        '<td style="font-weight:600;color:#EEF5FF;">' + (idx+1) + '. ' + d.client + '</td>' +
        '<td class="' + cn1 + '">' + (fn1 !== 0 ? sn1+fn1s+'&nbsp;M€' : '<span style="opacity:0.4">—</span>') + '</td>' +
        '<td class="' + cn  + '">' + (fn  !== 0 ? sn+fns+'&nbsp;M€'   : '<span style="opacity:0.4">—</span>') + '</td>' +

        '<td style="text-align:center;">' + trend + '</td>' +
        '</tr>';

    }}).join('');

    bodyEl.innerHTML =
      '<table class="churn-table" id="churn-data-table"><thead><tr>' +
      '<th data-col="0" data-dir="none" style="cursor:pointer;">Client ↕</th>' +
      '<th data-col="1" data-dir="none" style="cursor:pointer;">Flux ' + (YEAR_N1||'N-1') + ' (M€) ↕</th>' +
      '<th data-col="2" data-dir="none" style="cursor:pointer;">Flux ' + YEAR_N + ' (M€) ↕</th>' +
      '<th style="text-align:center;">Tendance</th>' +
      '</tr></thead><tbody>' + rows + '</tbody></table>';

    // Tri des colonnes
    setTimeout(function() {{
      var tbl   = document.getElementById('churn-data-table');
      if (!tbl) return;
      var ths   = Array.from(tbl.querySelectorAll('thead th[data-col]'));
      var tbody = tbl.querySelector('tbody');
      ths.forEach(function(th) {{
        th.addEventListener('click', function() {{
          var col = parseInt(th.getAttribute('data-col'), 10);
          var dir = th.getAttribute('data-dir') === 'asc' ? 'desc' : 'asc';
          var trs = Array.from(tbody.querySelectorAll('tr'));
          trs.sort(function(a, b) {{
            var ca = a.cells[col] ? a.cells[col].textContent.trim() : '';
            var cb = b.cells[col] ? b.cells[col].textContent.trim() : '';
            var na = parseFloat(ca.replace(/[^0-9,\.\-]/g,'').replace(',','.'));
            var nb = parseFloat(cb.replace(/[^0-9,\.\-]/g,'').replace(',','.'));
            var diff = (!isNaN(na) && !isNaN(nb)) ? na - nb :
              ca.localeCompare(cb, undefined, {{numeric:true, sensitivity:'base'}});
            return dir === 'asc' ? diff : -diff;
          }});
          trs.forEach(function(r) {{ tbody.appendChild(r); }});
          ths.forEach(function(h) {{
            h.setAttribute('data-dir', 'none');
            h.textContent = h.textContent.replace(/ [▲▼↕]$/,'') + ' ↕';
          }});
          th.setAttribute('data-dir', dir);
          th.textContent = th.textContent.replace(/ [▲▼↕]$/,'') + (dir==='asc'?' ▲':' ▼');
        }});
      }});
    }}, 50);

  }}


  var panel = document.getElementById('churn-panel');
  panel.classList.add('open');

  // Scroll vers le panel
  panel.scrollIntoView({{behavior:'smooth', block:'start'}});

  // Notifier Streamlit d'augmenter la hauteur de l'iframe
  window.parent.postMessage({{type:'streamlit:setFrameHeight', height: document.body.scrollHeight + 40}}, '*');
}}

function closeChurned() {{
  document.getElementById('churn-panel').classList.remove('open');
  window.parent.postMessage({{type:'streamlit:setFrameHeight', height: document.body.scrollHeight}}, '*');
}}

document.getElementById('churn-close-btn').addEventListener('click', closeChurned);
// ── Excel du panel ────────────────────────────────────────────
document.getElementById('churn-xl-btn').addEventListener('click', function() {{
  var tbl = document.getElementById('churn-data-table');
  if (!tbl) return;
  var headers = Array.from(tbl.querySelectorAll('thead th'))
    .map(function(th) {{ return '"' + th.textContent.replace(/ [▲▼↕]$/,'').trim() + '"'; }});
  var rows_csv = Array.from(tbl.querySelectorAll('tbody tr')).map(function(tr) {{
    return Array.from(tr.cells).map(function(td) {{
      return '"' + td.textContent.trim().replace(/"/g,'""') + '"';
    }}).join(',');
  }});
  var csv = headers.join(',') + '\\n' + rows_csv.join('\\n');
  var blob = new Blob([csv], {{type:'text/csv;charset=utf-8;'}});
  var url = URL.createObjectURL(blob);
  var a = document.createElement('a'); a.href=url; a.download='clients_comparaison.csv';
  document.body.appendChild(a); a.click(); document.body.removeChild(a); URL.revokeObjectURL(url);
}});

// ── Fullscreen du panel ───────────────────────────────────────
document.getElementById('churn-fs-btn').addEventListener('click', function() {{
  var panel = document.getElementById('churn-panel');
  if (!panel) return;
  var isFs = panel.getAttribute('data-fs') === '1';

  if (isFs) {{
    // Sortir du fullscreen
    panel.removeAttribute('data-fs');
    panel.style.cssText = '';
    document.body.style.overflow = '';
  }} else {{
    // Entrer en fullscreen dans l'iframe
    panel.setAttribute('data-fs', '1');
    panel.style.cssText =
      'position:fixed;inset:0;z-index:999999;margin:0;border-radius:0;' +
      'background:linear-gradient(180deg,rgba(18,25,40,0.99),rgba(10,15,26,0.98));' +
      'display:flex;flex-direction:column;overflow:hidden;';
    document.body.style.overflow = 'hidden';

    // Ajuster la churn-body pour occuper tout l'espace
    var body = document.getElementById('churn-body');
    if (body) body.style.maxHeight = 'calc(100vh - 130px)';
  }}
  document.getElementById('churn-fs-btn').textContent = isFs ? '⛶' : '⊡';
  window.parent.postMessage({{type:'streamlit:setFrameHeight', height: document.body.scrollHeight + 40}}, '*');
}});

document.addEventListener('keydown', function(ev) {{
  if (ev.key === 'Escape') closeChurned();
}});

// ── Attacher les clics sur barres + points ────────────────────
(function() {{
  var ids = {clickable_ids_json};
  ids.forEach(function(item) {{
    var el = document.getElementById(item.id);
    if (!el) return;
    el.addEventListener('click', function() {{
      showChurned(item.month);
    }});
  }});
}})();



</script>



</body>
</html>"""



@st.cache_data(show_spinner=False)
def load_strategy_detail_sheet(path_str: str, mtime: float, sheet_name: str) -> pd.DataFrame:
    path = Path(path_str)
    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl", header=OVERVIEW_HEADER)
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()
    df.columns = [str(c).strip() for c in df.columns]
    return df

@st.cache_data(show_spinner=False)
def load_type_sheet_with_aum(path_str: str, mtime: float, sheet_name: str) -> pd.DataFrame:
    """
    Charge une feuille TYPE_YTD/MTD/WTD avec la nouvelle structure :
    Col A : Strategy  |  Col B : Client Type  |  Col C : Client Name
    Col D : Flows     |  Col G : AUM
    header = OVERVIEW_HEADER (ligne 7 → header=6)
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=OVERVIEW_HEADER,
            usecols="A:G",
        )
    except Exception:
        return pd.DataFrame()

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = [str(c).strip() for c in raw.columns]

    # Mapper les colonnes par position (A=0, B=1, C=2, D=3, G=6)
    cols = list(raw.columns)
    if len(cols) < 7:
        return pd.DataFrame()

    out = pd.DataFrame()
    out["Strategy"]    = raw.iloc[:, 0].map(_norm_spaces)
    out["ClientType"]  = raw.iloc[:, 1].map(_norm_spaces)
    out["ClientName"]  = raw.iloc[:, 2].map(_norm_spaces)
    out["Flows"]       = raw.iloc[:, 3].map(_to_num)
    out["AUM"]         = raw.iloc[:, 6].map(_to_num)

    # Convertir en M€ si nécessaire
    for col in ["Flows", "AUM"]:
        mx = out[col].abs().max()
        if pd.notna(mx) and float(mx) > 1e5:
            out[col] = out[col] / 1_000_000

    out = out[out["Strategy"].str.len() > 0].copy()
    out = out[~out["Strategy"].str.lower().isin({"grand total", "total"})].copy()
    out = out[~out["ClientType"].str.lower().isin({"grand total", "total", ""})].copy()
    return out.reset_index(drop=True)


def build_client_type_aum_table(path: Path, strategy: str) -> pd.DataFrame:
    """
    Construit le tableau Client Type | AUM (M€) | Nb Clients
    pour une stratégie donnée depuis la feuille Type_YTD.
    """
    cfg = DETAIL_SHEETS["Client type"]
    raw = load_type_sheet_with_aum(str(path), _mtime(path), cfg["YTD"])

    if raw is None or raw.empty:
        return pd.DataFrame()

    df = raw[raw["Strategy"].eq(strategy)].copy()
    if df.empty:
        return pd.DataFrame()

    # Agréger par ClientType
    agg = df.groupby("ClientType", dropna=False, as_index=False).agg(
        AUM_sum=("AUM", "sum"),
        NbClients=("ClientName", lambda x: x[x.str.len() > 0].nunique()),
    ).rename(columns={"ClientType": "Client Type", "AUM_sum": "AUM (M€)"})

    agg["AUM (M€)"] = pd.to_numeric(agg["AUM (M€)"], errors="coerce").fillna(0.0)
    total_aum = agg["AUM (M€)"].sum()
    agg["% AUM"] = agg["AUM (M€)"].apply(
        lambda x: round(x / total_aum * 100, 1) if total_aum > 0 else 0.0
    )

    agg = agg[~agg["Client Type"].str.lower().isin({"", "grand total", "total"})].copy()
    agg = agg.sort_values("AUM (M€)", ascending=False, na_position="last").reset_index(drop=True)

    # Ligne Total
    total_row = pd.DataFrame([{
        "Client Type": "Total",
        "AUM (M€)": total_aum,
        "% AUM": 100.0,
        "NbClients": int(agg["NbClients"].sum()),
    }])
    return pd.concat([agg, total_row], ignore_index=True)


# =============================================================================
# OVERVIEW / STRATEGY / FLOWS
# =============================================================================
@st.cache_data(show_spinner=False)
def load_gbs_block(path_str: str, mtime: float, block: str, period: str) -> pd.DataFrame:
    """
    Charge une feuille GBS (Fund / Client / Country) pour une période donnée.
    Structure : données à partir de la ligne 6 → header=5
    Col B : label, Col C : Flows, Col D : AUM
    """
    path = Path(path_str)
    sheet_name = GBS_SHEETS[block][period]
    try:
        raw = pd.read_excel(
            path,
            sheet_name=sheet_name,
            engine="openpyxl",
            header=4,
            usecols="B:D",
        )

    except Exception:
        return pd.DataFrame(columns=["Label", "Flows", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Label", "Flows", "AUM"]
    raw["Label"]  = raw["Label"].map(_norm_spaces)
    raw["Flows"]  = raw["Flows"].map(_to_num) / 1_000_000   # → M€
    raw["AUM"]    = raw["AUM"].map(_to_num) / 1_000_000     # → M€
    raw = raw[raw["Label"].str.len() > 0].copy()
    # Exclure les lignes "Grand Total" / "Total"
    raw = raw[~raw["Label"].str.strip().str.lower().isin({"grand total", "total"})].copy()
    return raw.reset_index(drop=True)



@st.cache_data(show_spinner=False)
def load_gbs_quarter(path_str: str, mtime: float) -> pd.DataFrame:
    """
    Feuille 'GBs Quarter' :
    - header ligne 5 → header=4
    - Col B : Year
    - Col C : Quarter
    - Col D : Net Flows
    - Col E : AUM
    """
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name=GBS_QUARTER_SHEET,
            engine="openpyxl",
            header=4,
            usecols="B:E",
        )
    except Exception:
        return pd.DataFrame(columns=["Year", "Quarter", "Net Flows", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Year", "Quarter", "Net Flows", "AUM"]

    # ── Year : propager vers le bas ───────────────────────────────
    raw["Year"] = pd.to_numeric(raw["Year"], errors="coerce").ffill()

    # ── Quarter : nettoyer préfixe ⊞ éventuel ────────────────────
    raw["Quarter"] = (
        raw["Quarter"]
        .astype(str)
        .str.replace(r"[⊞\+\s]", "", regex=True)
        .str.strip()
        .str.upper()
    )

    # Garder uniquement Q1/Q2/Q3/Q4
    raw = raw[raw["Quarter"].str.match(r"^Q[1-4]$")].copy()

    # ── Flows / AUM ───────────────────────────────────────────────
    raw["Net Flows"] = raw["Net Flows"].map(_to_num) / 1_000_000
    raw["AUM"]       = raw["AUM"].map(_to_num) / 1_000_000

    raw = raw.dropna(subset=["Year"]).copy()
    raw["Year"] = raw["Year"].astype(int)

    # Colonne Strategy pour _build_quarter_combo_chart
    raw["Strategy"] = GBS_STRATEGY_NAME

    return raw.reset_index(drop=True)



def _groups_bar_height(df: pd.DataFrame) -> int:
    n = len(df[~df["Group"].astype(str).map(_norm_key).eq("total")]) if "Group" in df.columns else 8
    return max(420, 120 + n * 60) + 110



def _build_groups_bar_svg(df: pd.DataFrame, y_col: str, period_sel: str) -> str:
    """
    Graphique horizontal Groups par flows — SVG custom via _wrap_chart_with_controls.
    Même style que _build_top_bottom_html_chart.
    """
    if df is None or df.empty or "Group" not in df.columns or y_col not in df.columns:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data available.</div>"

    x = df[["Group", y_col]].copy()
    x = x[~x["Group"].astype(str).map(_norm_key).eq("total")].copy()
    x[y_col] = pd.to_numeric(x[y_col], errors="coerce")
    x = x.dropna(subset=[y_col])

    if x.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data available.</div>"

    x = x.sort_values(y_col, ascending=True).reset_index(drop=True)

    max_abs = float(x[y_col].abs().max()) or 1.0
    x_min   = float(x[y_col].min())
    x_max   = float(x[y_col].max())
    pad     = max_abs * 0.22

    # ── Dimensions ───────────────────────────────────────────────
    n_bars     = len(x)
    row_h      = 56
    pad_top    = 18
    pad_bottom = 50
    pad_left   = 16
    pad_right  = 16
    label_w    = 280
    bar_area_w = 560
    value_w    = 150
    chart_w    = pad_left + label_w + bar_area_w + value_w + pad_right
    chart_h    = pad_top + n_bars * row_h + pad_bottom



    x_span = (x_max + pad) - (x_min - pad) if (x_max + pad) != (x_min - pad) else 1.0

    def _bar_x(val: float) -> float:
        """Convertit une valeur M€ en position X pixel dans la zone bar."""
        zero_frac = (0 - (x_min - pad)) / x_span
        return pad_left + label_w + zero_frac * bar_area_w + (val / x_span) * bar_area_w

    zero_x = pad_left + label_w + ((0 - (x_min - pad)) / x_span) * bar_area_w

    # ── SVG ──────────────────────────────────────────────────────
    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_w}" height="{chart_h}" '
        f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # Grille verticale légère
    for tick_frac in [0.0, 0.25, 0.5, 0.75, 1.0]:
        tick_val = (x_min - pad) + tick_frac * x_span
        tx = pad_left + label_w + tick_frac * bar_area_w
        svg.append(
            f'<line x1="{tx:.1f}" y1="{pad_top}" '
            f'x2="{tx:.1f}" y2="{pad_top + n_bars * row_h}" '
            f'stroke="rgba(255,255,255,0.08)" stroke-width="1"/>'
        )
        lbl = f"{tick_val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{tx:.1f}" y="{pad_top + n_bars * row_h + 16}" '
            f'text-anchor="middle" font-size="9" '
            f'fill="rgba(244,250,255,0.55)">{lbl}</text>'
        )

    # Ligne zéro
    svg.append(
        f'<line x1="{zero_x:.1f}" y1="{pad_top - 4}" '
        f'x2="{zero_x:.1f}" y2="{pad_top + n_bars * row_h + 4}" '
        f'stroke="rgba(255,255,255,0.35)" stroke-width="1.8"/>'
    )

    tooltips: list[str] = []

    for i, row in x.iterrows():
        label = str(row["Group"])
        val   = float(row[y_col])

        row_idx  = n_bars - 1 - i
        y_center = pad_top + row_idx * row_h + row_h // 2

        y_text   = y_center + 5

        bar_h    = 22
        bar_y    = y_center - bar_h // 2

        # Fond ligne alterné
        if i % 2 == 0:
            svg.append(
                f'<rect x="0" y="{pad_top + i * row_h}" '
                f'width="{chart_w}" height="{row_h}" '
                f'fill="rgba(255,255,255,0.022)" rx="0"/>'
            )

        # Label groupe
        short_label = label[:34] + "…" if len(label) > 34 else label
        tid_lbl = f"tip_grp_lbl_{i}"
        svg.append(
            f'<text x="{pad_left + label_w - 10}" y="{y_text}" '
            f'text-anchor="end" font-size="12" font-weight="700" '
            f'fill="rgba(244,250,255,0.90)" '
            f'data-full="{html_lib.escape(label, quote=True)}" '
            f'class="lbl-truncated" style="cursor:default;" '
            f'onmouseenter="showTip(\'{tid_lbl}\')" '
            f'onmouseleave="hideTip(\'{tid_lbl}\')">'
            f'{html_lib.escape(short_label)}</text>'
        )

        # Tooltip label
        tip_lines: list[str] = []
        cur = ""
        for w in label.split(" "):
            test = (cur + " " + w).strip()
            if len(test) > 36 and cur:
                tip_lines.append(cur)
                cur = w
            else:
                cur = test
        if cur:
            tip_lines.append(cur)

        tip_h = len(tip_lines) * 16 + 16
        tip_w = min(max(len(l) for l in tip_lines) * 7 + 20, 340)
        tip_x = max(min(pad_left + label_w + 8, chart_w - tip_w - 4), 2)
        tip_y = max(y_center - bar_h // 2 - tip_h // 2, pad_top)

        tip_svg = (
            f'<g id="{tid_lbl}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" '
            f'width="{tip_w}" height="{tip_h}" rx="6" '
            f'fill="rgba(10,15,26,0.96)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
        )
        for li, line_txt in enumerate(tip_lines):
            line_y = tip_y + 8 + (li + 1) * 16 - 2
            tip_svg += (
                f'<text x="{tip_x + 8:.1f}" y="{line_y:.1f}" '
                f'font-size="11" fill="#F4FAFF">'
                f'{html_lib.escape(line_txt)}</text>'
            )
        tip_svg += "</g>"
        tooltips.append(tip_svg)

        # Séparateur vertical label/barre
        svg.append(
            f'<line x1="{pad_left + label_w}" '
            f'y1="{pad_top + i * row_h + 6}" '
            f'x2="{pad_left + label_w}" '
            f'y2="{pad_top + (i + 1) * row_h - 6}" '
            f'stroke="rgba(255,255,255,0.10)" stroke-width="1"/>'
        )


        # Barre
        if val >= 0:
            bar_x   = zero_x
            bar_w   = max(3, _bar_x(val) - zero_x)
            color   = THEME["primary"]
            color2  = THEME["primary_dark"]
        else:
            bar_x   = _bar_x(val)
            bar_w   = max(3, zero_x - _bar_x(val))
            color   = THEME["danger"]
            color2  = "#C94F39"

        grad_id = f"grad_grp_{i}"
        if val >= 0:
            svg.append(
                f'<defs><linearGradient id="{grad_id}" x1="0" y1="0" x2="1" y2="0">'
                f'<stop offset="0%" stop-color="{color2}"/>'
                f'<stop offset="100%" stop-color="{color}"/>'
                f'</linearGradient></defs>'
            )
        else:
            svg.append(
                f'<defs><linearGradient id="{grad_id}" x1="0" y1="0" x2="1" y2="0">'
                f'<stop offset="0%" stop-color="{color}"/>'
                f'<stop offset="100%" stop-color="{color2}"/>'
                f'</linearGradient></defs>'
            )

        tid = f"tip_grp_{i}"
        svg.append(
            f'<rect x="{bar_x:.1f}" y="{bar_y}" '
            f'width="{bar_w:.1f}" height="{bar_h}" '
            f'fill="url(#{grad_id})" rx="4" opacity="0.90" '
            f'onmouseenter="showTip(\'{tid}\')" '
            f'onmouseleave="hideTip(\'{tid}\')" '
            f'style="cursor:pointer;"/>'
        )

        # Valeur
        sign      = "+" if val > 0 else ""
        val_str   = f"{sign}{val:,.1f}\u00a0M€"
        val_color = "#33C481" if val > 0 else "#FF6B6B" if val < 0 else "rgba(244,250,255,0.72)"
        val_x     = bar_x + bar_w + 8 if val >= 0 else bar_x - 8
        val_anchor = "start" if val >= 0 else "end"
        svg.append(
            f'<text x="{val_x:.1f}" y="{y_text}" '
            f'text-anchor="{val_anchor}" font-size="11" font-weight="bold" '
            f'fill="{val_color}">{html_lib.escape(val_str)}</text>'
        )

        # Tooltip barre
        tip_bx = min(bar_x + bar_w + 4, chart_w - 172)
        tip_by = max(bar_y - 6, pad_top)
        tooltips.append(
            f'<g id="{tid}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_bx:.1f}" y="{tip_by:.1f}" width="164" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
            f'<text x="{tip_bx+8:.1f}" y="{tip_by+15:.1f}" '
            f'font-size="10" fill="rgba(244,250,255,0.72)">'
            f'{html_lib.escape(label[:32])}</text>'
            f'<text x="{tip_bx+8:.1f}" y="{tip_by+32:.1f}" '
            f'font-size="12" font-weight="bold" fill="{val_color}">'
            f'{html_lib.escape(val_str)}</text>'
            f'</g>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")

    # Excel
    excel_rows = [
        {"Group": str(row["Group"]), y_col: round(float(row[y_col]), 2)}
        for _, row in x.iterrows()
    ]

    return _wrap_chart_with_controls(
        svg_html="".join(svg),
        title=f"Groups — {period_sel} Flows (M€)",
        excel_rows=excel_rows,
        excel_filename=f"groups_flows_{period_sel.lower()}.xlsx",
    )



def render_overview_tab(*, auth: dict | None = None) -> None:
    if auth is None:
        auth = {"level": "admin", "groups": list(GROUPS_MAP.keys()), "strategies": STRATEGIES_ALL, "funds": []}
    auth_level      = auth.get("level", "admin")
    auth_strategies = auth.get("strategies", STRATEGIES_ALL)

    if not OVERVIEW_FILE.exists():
        st.error(f"Fichier introuvable : {OVERVIEW_FILE}")
        return

    try:
        if auth_level == "admin":
            _strats_for_overview = STRATEGIES_ALL
        elif auth_level == "strategy":
            _parent_groups = auth.get("groups", [])
            if _parent_groups:
                # A un groupe parent → toutes les stratégies du groupe
                _strats_for_overview = []
                for _g in _parent_groups:
                    _strats_for_overview.extend(GROUPS_MAP.get(_g, []))
                seen = set()
                _strats_for_overview = [
                    s for s in _strats_for_overview
                    if not (s in seen or seen.add(s))
                ]
            else:
                # Pas de groupe parent (ex: Green Bond Strategy)
                # → Overview ALL avec toutes les stratégies visibles
                _strats_for_overview = STRATEGIES_ALL

        else:
            # Niveau 1 (group) : déjà toutes les stratégies du groupe
            _strats_for_overview = auth_strategies

        ov_all = build_overview_table_from_tabular(OVERVIEW_FILE, _strats_for_overview)


    except Exception as e:
        st.error("Erreur lecture/construction Overview depuis le .xlsm.")
        st.exception(e)
        return

    # ── Year Flows ────────────────────────────────────────────────
    try:
        year_flows_df = load_year_flows(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        year_flows_df = pd.DataFrame(columns=["Strategy", "Year", "Net Flows"])

        # ── Year AUM ──────────────────────────────────────────────────
    try:
        year_aum_df = load_year_aum(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        year_aum_df = pd.DataFrame(columns=["Strategy", "Year", "AUM"])


    # ── Year Client AUM ───────────────────────────────────────────
    try:
        year_client_aum_df = load_year_client_aum(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        year_client_aum_df = pd.DataFrame(columns=["Strategy", "Client", "Year", "AUM"])



    selected_group = st.session_state.get("overview_group_sel", "All")


    # ── Period selector : lu depuis la sidebar ────────────────────
    period_sel = st.session_state.get("overview_period", "YTD")


    sort_map = {"YTD": "Flows YTD (M€)", "MTD": "Flows MTD (M€)", "WTD": "Flows WTD (M€)"}
    sort_col = sort_map[period_sel]

    # ── Vue globale ───────────────────────────────────────────────
    if selected_group == "All":
        _render_flows_glass_card(ov_all)  # KPI = total toutes stratégies

        st.markdown("<div class='section-title'>Summary by Group</div>", unsafe_allow_html=True)
        try:
            groups_tbl = build_groups_summary_table(OVERVIEW_FILE)
            groups_tbl = groups_tbl.sort_values(sort_col, ascending=False, na_position="last").reset_index(drop=True)
            # ✅ APRÈS
            n_rows_groups = len(groups_tbl) + 1  # +1 pour la ligne Total
            render_html_table(
                groups_tbl,
                title="Groups Summary",
                label_col="Group",
                numeric_cols=["AUM (M€)", "Flows YTD (M€)", "Flows MTD (M€)", "Flows WTD (M€)"],
                subtitle="Aggregated flows per management group",
                show_total=True,
                table_height=120 + n_rows_groups * 48,
            )

            groups_bar_html = _build_groups_bar_svg(groups_tbl, sort_col, period_sel)
            components.html(groups_bar_html, height=_groups_bar_height(groups_tbl), scrolling=False)


            # Graphique AUM by Year — toutes stratégies agrégées par groupe
            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

            # Agréger year_aum_df par groupe
            year_aum_groups = []
            for grp_label, grp_strategies in GROUPS_MAP.items():
                sub = year_aum_df[year_aum_df["Strategy"].isin(grp_strategies)].copy()
                if sub.empty:
                    continue
                agg = sub.groupby("Year", as_index=False)["AUM"].sum()
                agg["Strategy"] = grp_label
                year_aum_groups.append(agg)

            year_flows_groups = []
            for grp_label, grp_strategies in GROUPS_MAP.items():
                sub = year_flows_df[year_flows_df["Strategy"].isin(grp_strategies)].copy()
                if sub.empty:
                    continue
                agg = sub.groupby("Year", as_index=False)["Net Flows"].sum()
                agg["Strategy"] = grp_label
                year_flows_groups.append(agg)

            if year_flows_groups:
                year_flows_by_group = pd.concat(year_flows_groups, ignore_index=True)
                year_flows_groups_html = _build_year_flows_html_chart(
                    year_flows_by_group,
                    list(GROUPS_MAP.keys()),
                    "All Groups",
                    value_label="Net Flows",
                )
                components.html(year_flows_groups_html, height=440, scrolling=False)

            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)

            # ── Graphique AUM by Year — agrégé par groupe ─────────
            if year_aum_groups:
                year_aum_by_group = pd.concat(year_aum_groups, ignore_index=True)
                year_aum_groups_html = _build_year_flows_html_chart(
                    year_aum_by_group.rename(columns={"AUM": "Net Flows"}),
                    list(GROUPS_MAP.keys()),
                    "All Groups",
                    value_label="AUM",
                )
                components.html(year_aum_groups_html, height=440, scrolling=False)

            # ── AUM by Year & Client — agrégé tous groupes ────────
            if not year_client_aum_df.empty:
                st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                yca_all = year_client_aum_df.copy()
                yca_all["Strategy"] = "All Groups"
                stacked_html = _build_client_aum_stacked_chart(yca_all, "All Groups")
                components.html(stacked_html, height=500, scrolling=False)

            # ── Pie chart Client Type AUM — agrégé tous groupes ───
            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
            frames_ct_all: list[pd.DataFrame] = []
            for strat in STRATEGIES_ALL:
                try:
                    df_ct = build_client_type_aum_table(OVERVIEW_FILE, strat)
                    if df_ct is not None and not df_ct.empty:
                        df_ct = df_ct[~df_ct["Client Type"].str.lower().eq("total")].copy()
                        frames_ct_all.append(df_ct)
                except Exception:
                    continue

            if frames_ct_all:
                all_ct_all = pd.concat(frames_ct_all, ignore_index=True)
                agg_ct_all = (
                    all_ct_all
                    .groupby("Client Type", as_index=False)
                    .agg(
                        AUM_sum=("AUM (M€)", "sum"),
                        NbClients=("NbClients", "sum"),
                    )
                    .rename(columns={"AUM_sum": "AUM (M€)"})
                )
                total_ct_all = float(agg_ct_all["AUM (M€)"].sum())
                agg_ct_all["% AUM"] = agg_ct_all["AUM (M€)"].apply(
                    lambda x: round(x / total_ct_all * 100, 1) if total_ct_all > 0 else 0.0
                )
                agg_ct_all = agg_ct_all.sort_values(
                    "AUM (M€)", ascending=False
                ).reset_index(drop=True)

                show_tbl_all = st.session_state.get("overview_show_tables", False)
                if show_tbl_all:
                    total_row_ct_all = pd.DataFrame([{
                        "Client Type": "Total",
                        "AUM (M€)":    total_ct_all,
                        "% AUM":       100.0,
                        "NbClients":   int(agg_ct_all["NbClients"].sum()),
                    }])
                    render_html_table(
                        pd.concat([agg_ct_all, total_row_ct_all], ignore_index=True),
                        title="Client Type AUM — All Groups",
                        label_col="Client Type",
                        numeric_cols=["AUM (M€)", "% AUM", "NbClients"],
                        subtitle="AUM agrégé par type de client — toutes stratégies (YTD)",
                        show_total=False,
                        table_height=min(700, 120 + (len(agg_ct_all) + 2) * 48),
                    )

                # Pie chart via _build_client_type_aum_pie synthétique
                data_pie_all = agg_ct_all[agg_ct_all["AUM (M€)"] > 0].reset_index(drop=True)
                if not data_pie_all.empty:
                    try:
                        import math as _math
                        PALETTE = [
                            "#00A0E3","#004F9F","#39B2B6","#F07D00","#C19135",
                            "#8A4185","#457296","#97BF0D","#E6325E","#006A82",
                            "#33C481","#FF6B6B","#9BC4E8","#F59E0B","#8B5CF6",
                        ]
                        W, H             = 620, 480
                        pcx, pcy         = 230, 240
                        r_outer, r_inner = 175, 85

                        slices_all: list[dict] = []
                        angle = -_math.pi / 2
                        for _, row in data_pie_all.iterrows():
                            frac  = float(row["AUM (M€)"]) / total_ct_all if total_ct_all > 0 else 0
                            sweep = 2 * _math.pi * frac
                            slices_all.append({
                                "label": str(row["Client Type"]),
                                "aum":   float(row["AUM (M€)"]),
                                "nb":    int(row.get("NbClients", 0)),
                                "pct":   float(row.get("% AUM", 0)),
                                "frac":  frac,
                                "start": angle,
                                "end":   angle + sweep,
                                "color": PALETTE[len(slices_all) % len(PALETTE)],
                            })
                            angle += sweep

                        def _polar_all(a: float, r: float):
                            return pcx + r * _math.cos(a), pcy + r * _math.sin(a)

                        def _arc_all(s: dict) -> str:
                            x1, y1   = _polar_all(s["start"], r_outer)
                            x2, y2   = _polar_all(s["end"],   r_outer)
                            xi1, yi1 = _polar_all(s["start"], r_inner)
                            xi2, yi2 = _polar_all(s["end"],   r_inner)
                            lg = 1 if (s["end"] - s["start"]) > _math.pi else 0
                            return (
                                f"M {x1:.2f} {y1:.2f} "
                                f"A {r_outer} {r_outer} 0 {lg} 1 {x2:.2f} {y2:.2f} "
                                f"L {xi2:.2f} {yi2:.2f} "
                                f"A {r_inner} {r_inner} 0 {lg} 0 {xi1:.2f} {yi1:.2f} Z"
                            )

                        svg_all: list[str] = [
                            f'<svg xmlns="http://www.w3.org/2000/svg" '
                            f'width="{W}" height="{H}" '
                            f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;background:transparent;">'
                        ]
                        tips_all: list[str] = []

                        for i_s, s in enumerate(slices_all):
                            tid = f"tip_all_pie_{i_s}"
                            mid = (s["start"] + s["end"]) / 2
                            svg_all.append(
                                f'<path d="{_arc_all(s)}" fill="{s["color"]}" '
                                f'stroke="rgba(255,255,255,0.18)" stroke-width="1.5" '
                                f'opacity="0.92" '
                                f'onmouseenter="showTip(\'{tid}\')" '
                                f'onmouseleave="hideTip(\'{tid}\')" '
                                f'style="cursor:pointer;"/>'
                            )
                            if s["frac"] > 0.04:
                                lx, ly = _polar_all(mid, (r_outer + r_inner) / 2)
                                svg_all.append(
                                    f'<text x="{lx:.1f}" y="{ly:.1f}" '
                                    f'text-anchor="middle" dominant-baseline="middle" '
                                    f'font-size="11" font-weight="bold" '
                                    f'fill="#FFFFFF" pointer-events="none">'
                                    f'{s["pct"]:.1f}%</text>'
                                )
                            aum_s = f"{s['aum']:,.1f}\u00a0M€"
                            tw, th = 190, 58
                            tx = max(min(pcx + (r_outer+18)*_math.cos(mid), W-tw-4), 2)
                            ty = max(min(pcy + (r_outer+8)*_math.sin(mid) - th/2, H-th-4), 4)
                            tips_all.append(
                                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                                f'<rect x="{tx:.1f}" y="{ty:.1f}" width="{tw}" height="{th}" '
                                f'rx="8" fill="rgba(10,15,26,0.96)" '
                                f'stroke="{s["color"]}" stroke-width="1.5"/>'
                                f'<text x="{tx+10:.1f}" y="{ty+18:.1f}" '
                                f'font-size="11" font-weight="bold" fill="{s["color"]}">'
                                f'{html_lib.escape(s["label"][:28])}</text>'
                                f'<text x="{tx+10:.1f}" y="{ty+34:.1f}" '
                                f'font-size="11" fill="rgba(244,250,255,0.90)">'
                                f'AUM\u00a0: {html_lib.escape(aum_s)}</text>'
                                f'<text x="{tx+10:.1f}" y="{ty+50:.1f}" '
                                f'font-size="10" fill="rgba(244,250,255,0.72)">'
                                f'Clients\u00a0: {s["nb"]} — {s["pct"]:.1f}%</text>'
                                f'</g>'
                            )

                        aum_tot_s = f"{total_ct_all:,.0f}".replace(",", "\u00a0")
                        svg_all += [
                            f'<circle cx="{pcx}" cy="{pcy}" r="{r_inner-4}" '
                            f'fill="rgba(10,15,26,0.82)"/>',
                            f'<text x="{pcx}" y="{pcy-10}" text-anchor="middle" '
                            f'font-size="11" fill="rgba(244,250,255,0.70)">Total AUM</text>',
                            f'<text x="{pcx}" y="{pcy+10}" text-anchor="middle" '
                            f'font-size="14" font-weight="bold" fill="#DDEBFA">'
                            f'{aum_tot_s}</text>',
                            f'<text x="{pcx}" y="{pcy+26}" text-anchor="middle" '
                            f'font-size="10" fill="rgba(244,250,255,0.60)">M€</text>',
                        ]
                        svg_all.extend(tips_all)
                        svg_all.append("</svg>")

                        legend_all = "".join(
                            f'<div class="legend-item">'
                            f'<span class="legend-dot" style="background:{s["color"]};"></span>'
                            f'<span class="legend-label">'
                            f'{html_lib.escape(s["label"][:32] + ("…" if len(s["label"]) > 32 else ""))}'
                            f'</span>'
                            f'<div class="legend-tooltip">'
                            f'{html_lib.escape(s["label"])} — '
                            f'{s["aum"]:,.1f}\u00a0M€ — {s["nb"]} clients'
                            f'</div></div>'
                            for s in slices_all
                        )
                        excel_rows_all = [
                            {
                                "Client Type": s["label"],
                                "AUM (M€)":    round(s["aum"], 2),
                                "% AUM":       round(s["pct"], 1),
                                "Nb Clients":  s["nb"],
                            }
                            for s in slices_all
                        ]
                        components.html(
                            _wrap_chart_with_controls(
                                svg_html="".join(svg_all),
                                title="Client Type AUM — All Groups",
                                legend_html=legend_all,
                                excel_rows=excel_rows_all,
                                excel_filename="client_type_aum_all_groups.xlsx",
                            ),
                            height=560, scrolling=False,
                        )
                    except Exception as e_pie:
                        st.warning(f"Pie chart Client Type indisponible : {e_pie}")
            else:
                st.info("Aucune donnée Client Type AUM disponible.")

        except Exception as e:
            st.warning(f"Impossible de construire le tableau groupes : {e}")




    # ── Vue groupe spécifique ─────────────────────────────────────
    else:
        strategies      = GROUPS_MAP[selected_group]
        group_df        = _sort_and_keep_order(ov_all, strategies, sort_by=sort_col)
        show_tables_ov  = st.session_state.get("overview_show_tables", False)

        # KPI
        _render_flows_glass_card(group_df)

        st.markdown(
            f"<div class='section-title'>{html_lib.escape(selected_group)}</div>",
            unsafe_allow_html=True,
        )

        # Tableau strategies
        n_rows = len(group_df) + 1
        render_html_table(
            group_df,
            title=selected_group,
            label_col="Strategy",
            numeric_cols=["AUM (M€)", "Flows YTD (M€)", "Flows MTD (M€)", "Flows WTD (M€)"],
            subtitle=f"Strategies in {selected_group}",
            show_total=True,
            table_height=min(900, 120 + n_rows * 48),
        )

        # Year Flows
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
        components.html(
            _build_year_flows_html_chart(year_flows_df, strategies, selected_group),
            height=440, scrolling=False,
        )

        # Year AUM
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
        components.html(
            _build_year_flows_html_chart(
                year_aum_df.rename(columns={"AUM": "Net Flows"}),
                strategies, selected_group, value_label="AUM",
            ),
            height=440, scrolling=False,
        )

        # ── AUM by Year & Client ──────────────────────────────────
        if not year_client_aum_df.empty:
            st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
            yca_group = year_client_aum_df[
                year_client_aum_df["Strategy"].isin(strategies)
            ].copy()

            if not yca_group.empty:
                yca_group = (
                    yca_group
                    .groupby(["Client", "Year"], as_index=False)["AUM"]
                    .sum()
                )
                yca_group["Strategy"] = selected_group

                # Graphique stacked — toujours visible
                components.html(
                    _build_client_aum_stacked_chart(yca_group, selected_group),
                    height=500, scrolling=False,
                )

                # Tableau AUM by Client — conditionné à show_tables
                st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
                last_year = (
                    int(yca_group["Year"].dropna().max())
                    if "Year" in yca_group.columns and yca_group["Year"].notna().any()
                    else None
                )
                if last_year is not None and show_tables_ov:
                    aum_last = yca_group[yca_group["Year"].eq(last_year)].copy()
                    aum_last = (
                        aum_last
                        .groupby("Client", as_index=False)["AUM"]
                        .sum()
                        .rename(columns={"AUM": "AUM (M€)"})
                    )
                    aum_last["AUM (M€)"] = pd.to_numeric(
                        aum_last["AUM (M€)"], errors="coerce"
                    ).fillna(0.0)
                    total_aum = aum_last["AUM (M€)"].sum()
                    aum_last["% AUM"] = aum_last["AUM (M€)"].apply(
                        lambda x: round(x / total_aum * 100, 2) if total_aum != 0 else 0.0
                    )
                    aum_last = aum_last[
                        aum_last["Client"].str.strip().ne("") &
                        ~aum_last["Client"].str.lower().eq("total")
                    ].sort_values("AUM (M€)", ascending=False).reset_index(drop=True)

                    aum_last = pd.concat([
                        aum_last,
                        pd.DataFrame([{
                            "Client": "Total",
                            "AUM (M€)": total_aum,
                            "% AUM": 100.0,
                        }])
                    ], ignore_index=True)

                    render_html_table(
                        aum_last,
                        title=f"AUM by Client — {selected_group} ({last_year})",
                        label_col="Client",
                        numeric_cols=["AUM (M€)", "% AUM"],
                        subtitle=f"AUM agrégé par client — dernière année ({last_year})",
                        show_total=False,
                        table_height=min(900, 120 + (len(aum_last) + 1) * 48),
                    )

        # ── Client Type AUM ───────────────────────────────────────
        st.markdown("<div style='height:8px;'></div>", unsafe_allow_html=True)
        st.markdown("### Client Type AUM")

        frames_ct: list[pd.DataFrame] = []
        for strat in strategies:
            try:
                df_ct = build_client_type_aum_table(OVERVIEW_FILE, strat)
                if df_ct is not None and not df_ct.empty:
                    df_ct = df_ct[~df_ct["Client Type"].str.lower().eq("total")].copy()
                    frames_ct.append(df_ct)
            except Exception:
                continue

        if frames_ct:
            all_ct  = pd.concat(frames_ct, ignore_index=True)
            agg_ct  = (
                all_ct
                .groupby("Client Type", as_index=False)
                .agg(
                    AUM_sum=("AUM (M€)", "sum"),
                    NbClients=("NbClients", "sum"),
                )
                .rename(columns={"AUM_sum": "AUM (M€)"})
            )
            total_ct = agg_ct["AUM (M€)"].sum()
            agg_ct["% AUM"] = agg_ct["AUM (M€)"].apply(
                lambda x: round(x / total_ct * 100, 1) if total_ct > 0 else 0.0
            )
            agg_ct = agg_ct.sort_values(
                "AUM (M€)", ascending=False
            ).reset_index(drop=True)

            total_row_ct = pd.DataFrame([{
                "Client Type": "Total",
                "AUM (M€)":    total_ct,
                "% AUM":       100.0,
                "NbClients":   int(agg_ct["NbClients"].sum()),
            }])
            agg_ct_with_total = pd.concat([agg_ct, total_row_ct], ignore_index=True)

            # Tableau Client Type — conditionné à show_tables
            if show_tables_ov:
                render_html_table(
                    agg_ct_with_total,
                    title=f"Client Type AUM — {selected_group}",
                    label_col="Client Type",
                    numeric_cols=["AUM (M€)", "% AUM", "NbClients"],
                    subtitle=f"AUM agrégé par type de client — {selected_group} (YTD)",
                    show_total=False,
                    table_height=min(700, 120 + (len(agg_ct_with_total) + 1) * 48),
                )

            # Pie chart — toujours visible
            try:
                import math

                data_pie = agg_ct[agg_ct["AUM (M€)"] > 0].reset_index(drop=True)
                if not data_pie.empty:
                    PALETTE = [
                        "#00A0E3","#004F9F","#39B2B6","#F07D00","#C19135",
                        "#8A4185","#457296","#97BF0D","#E6325E","#006A82",
                        "#33C481","#FF6B6B","#9BC4E8","#F59E0B","#8B5CF6",
                    ]
                    W, H             = 620, 480
                    pcx, pcy         = 230, 240
                    r_outer, r_inner = 175, 85

                    slices: list[dict] = []
                    angle = -math.pi / 2
                    for _, row in data_pie.iterrows():
                        frac  = float(row["AUM (M€)"]) / total_ct if total_ct > 0 else 0
                        sweep = 2 * math.pi * frac
                        slices.append({
                            "label": str(row["Client Type"]),
                            "aum":   float(row["AUM (M€)"]),
                            "nb":    int(row.get("NbClients", 0)),
                            "pct":   float(row.get("% AUM", 0)),
                            "frac":  frac,
                            "start": angle,
                            "end":   angle + sweep,
                            "color": PALETTE[len(slices) % len(PALETTE)],
                        })
                        angle += sweep

                    def _polar(a: float, r: float):
                        return pcx + r * math.cos(a), pcy + r * math.sin(a)

                    def _arc(s: dict) -> str:
                        x1, y1   = _polar(s["start"], r_outer)
                        x2, y2   = _polar(s["end"],   r_outer)
                        xi1, yi1 = _polar(s["start"], r_inner)
                        xi2, yi2 = _polar(s["end"],   r_inner)
                        lg = 1 if (s["end"] - s["start"]) > math.pi else 0
                        return (
                            f"M {x1:.2f} {y1:.2f} "
                            f"A {r_outer} {r_outer} 0 {lg} 1 {x2:.2f} {y2:.2f} "
                            f"L {xi2:.2f} {yi2:.2f} "
                            f"A {r_inner} {r_inner} 0 {lg} 0 {xi1:.2f} {yi1:.2f} Z"
                        )

                    svg_parts: list[str] = [
                        f'<svg xmlns="http://www.w3.org/2000/svg" '
                        f'width="{W}" height="{H}" '
                        f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;'
                        f'background:transparent;">'
                    ]
                    tips: list[str] = []

                    for i, s in enumerate(slices):
                        tid = f"tip_ov_pie_{i}"
                        mid = (s["start"] + s["end"]) / 2
                        svg_parts.append(
                            f'<path d="{_arc(s)}" fill="{s["color"]}" '
                            f'stroke="rgba(255,255,255,0.18)" stroke-width="1.5" '
                            f'opacity="0.92" '
                            f'onmouseenter="showTip(\'{tid}\')" '
                            f'onmouseleave="hideTip(\'{tid}\')" '
                            f'style="cursor:pointer;"/>'
                        )
                        if s["frac"] > 0.04:
                            lx, ly = _polar(mid, (r_outer + r_inner) / 2)
                            svg_parts.append(
                                f'<text x="{lx:.1f}" y="{ly:.1f}" '
                                f'text-anchor="middle" dominant-baseline="middle" '
                                f'font-size="11" font-weight="bold" '
                                f'fill="#FFFFFF" pointer-events="none">'
                                f'{s["pct"]:.1f}%</text>'
                            )
                        aum_s  = f"{s['aum']:,.1f}\u00a0M€"
                        tw, th = 190, 58
                        tx = max(min(pcx + (r_outer+18)*math.cos(mid), W-tw-4), 2)
                        ty = max(min(pcy + (r_outer+8)*math.sin(mid) - th/2, H-th-4), 4)
                        tips.append(
                            f'<g id="{tid}" style="display:none;pointer-events:none;">'
                            f'<rect x="{tx:.1f}" y="{ty:.1f}" width="{tw}" height="{th}" '
                            f'rx="8" fill="rgba(10,15,26,0.96)" '
                            f'stroke="{s["color"]}" stroke-width="1.5"/>'
                            f'<text x="{tx+10:.1f}" y="{ty+18:.1f}" '
                            f'font-size="11" font-weight="bold" fill="{s["color"]}">'
                            f'{html_lib.escape(s["label"][:28])}</text>'
                            f'<text x="{tx+10:.1f}" y="{ty+34:.1f}" '
                            f'font-size="11" fill="rgba(244,250,255,0.90)">'
                            f'AUM\u00a0: {html_lib.escape(aum_s)}</text>'
                            f'<text x="{tx+10:.1f}" y="{ty+50:.1f}" '
                            f'font-size="10" fill="rgba(244,250,255,0.72)">'
                            f'Clients\u00a0: {s["nb"]} — {s["pct"]:.1f}%</text>'
                            f'</g>'
                        )

                    aum_tot_s = f"{total_ct:,.0f}".replace(",", "\u00a0")
                    svg_parts += [
                        f'<circle cx="{pcx}" cy="{pcy}" r="{r_inner-4}" '
                        f'fill="rgba(10,15,26,0.82)"/>',
                        f'<text x="{pcx}" y="{pcy-10}" text-anchor="middle" '
                        f'font-size="11" fill="rgba(244,250,255,0.70)">Total AUM</text>',
                        f'<text x="{pcx}" y="{pcy+10}" text-anchor="middle" '
                        f'font-size="14" font-weight="bold" fill="#DDEBFA">'
                        f'{aum_tot_s}</text>',
                        f'<text x="{pcx}" y="{pcy+26}" text-anchor="middle" '
                        f'font-size="10" fill="rgba(244,250,255,0.60)">M€</text>',
                    ]
                    svg_parts.extend(tips)
                    svg_parts.append("</svg>")

                    legend_ct = "".join(
                        f'<div class="legend-item">'
                        f'<span class="legend-dot" style="background:{s["color"]};"></span>'
                        f'<span class="legend-label">'
                        f'{html_lib.escape(s["label"][:32] + ("…" if len(s["label"]) > 32 else ""))}'
                        f'</span>'
                        f'<div class="legend-tooltip">'
                        f'{html_lib.escape(s["label"])} — '
                        f'{s["aum"]:,.1f}\u00a0M€ — {s["nb"]} clients'
                        f'</div></div>'
                        for s in slices
                    )
                    excel_rows_ct = [
                        {
                            "Client Type": s["label"],
                            "AUM (M€)":    round(s["aum"], 2),
                            "% AUM":       round(s["pct"], 1),
                            "Nb Clients":  s["nb"],
                        }
                        for s in slices
                    ]
                    components.html(
                        _wrap_chart_with_controls(
                            svg_html="".join(svg_parts),
                            title=f"Client Type AUM — {selected_group}",
                            legend_html=legend_ct,
                            excel_rows=excel_rows_ct,
                            excel_filename=f"client_type_aum_{selected_group[:30]}.xlsx",
                        ),
                        height=560, scrolling=False,
                    )

            except Exception as e:
                st.warning(f"Pie chart Client Type indisponible : {e}")

        else:
            st.info("Aucune donnée Client Type AUM pour ce groupe.")



def _build_year_flows_aum_combo_chart(
    year_flows_df: pd.DataFrame,
    year_aum_df: pd.DataFrame,
    strategy: str,
) -> str:
    """
    Bar chart = Net Flows par année (axe Y gauche)
    Line chart = AUM par année (axe Y droite)
    """
    sub_f = year_flows_df[year_flows_df["Strategy"].eq(strategy)].copy()
    sub_a = year_aum_df[year_aum_df["Strategy"].eq(strategy)].copy()

    if sub_f.empty and sub_a.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No annual data available.</div>"

    years = sorted(set(
        sub_f["Year"].unique().tolist() + sub_a["Year"].unique().tolist()
    ))

    flows_by_year: dict[int, float] = {}
    for y in years:
        row = sub_f[sub_f["Year"].eq(y)]
        flows_by_year[y] = float(row["Net Flows"].sum()) if not row.empty else 0.0

    aum_by_year: dict[int, float] = {}
    for y in years:
        row = sub_a[sub_a["Year"].eq(y)]
        aum_by_year[y] = float(row["AUM"].sum()) if not row.empty else 0.0

    # ── Limites Y flows ───────────────────────────────────────────
    f_vals = list(flows_by_year.values())
    yf_max = max((v for v in f_vals if v > 0), default=0) * 1.28 or 50
    yf_min = min((v for v in f_vals if v < 0), default=0) * 1.28 or -50
    if yf_max <= 0: yf_max = 50
    if yf_min >= 0: yf_min = -50
    yf_span = yf_max - yf_min

    # ── Limites Y AUM ─────────────────────────────────────────────
    a_vals = [v for v in aum_by_year.values() if v != 0]
    ya_max = max(a_vals, default=1) * 1.18
    ya_min = min(a_vals, default=0) * 0.82
    if ya_max == ya_min:
        ya_max = ya_min + 1
    ya_span = ya_max - ya_min

    # ── Dimensions ───────────────────────────────────────────────
    n_years    = len(years)
    bar_width  = max(42, min(90, int(560 / max(n_years, 1))))
    gap        = max(18, bar_width // 2)
    chart_width  = max(700, n_years * (bar_width + gap) + 160)
    chart_height = 380
    pad_left, pad_right = 78, 78
    pad_top,  pad_bottom = 44, 58
    plot_w = chart_width - pad_left - pad_right
    plot_h = chart_height - pad_top - pad_bottom

    def to_py_f(val: float) -> float:
        return pad_top + plot_h * (1.0 - (val - yf_min) / yf_span)

    def to_py_a(val: float) -> float:
        return pad_top + plot_h * (1.0 - (val - ya_min) / ya_span)

    zero_y = to_py_f(0.0)

    BAR_COLOR_POS = "#00A0E3"
    BAR_COLOR_NEG = "#FF6B6B"
    AUM_COLOR     = "#1A56DB"

    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_width}" height="{chart_height}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # ── Grille + axe Y gauche (Flows) ─────────────────────────────
    n_ticks = 5
    for i in range(n_ticks + 1):
        val = yf_min + yf_span * i / n_ticks
        py  = to_py_f(val)
        svg.append(
            f'<line x1="{pad_left}" y1="{py:.1f}" '
            f'x2="{pad_left + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.08)" stroke-width="1"/>'
        )
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" fill="rgba(244,250,255,0.58)">{lbl}</text>'
        )

    # Label axe Y gauche
    svg.append(
        f'<text x="13" y="{pad_top + plot_h // 2}" '
        f'text-anchor="middle" font-size="10" fill="rgba(244,250,255,0.55)" '
        f'transform="rotate(-90,13,{pad_top + plot_h // 2})">Flows (M€)</text>'
    )

    # ── Axe Y droite (AUM) ────────────────────────────────────────
    for i in range(n_ticks + 1):
        val = ya_min + ya_span * i / n_ticks
        py  = to_py_a(val)
        lbl = f"{val:,.0f}".replace(",", "\u00a0")
        svg.append(
            f'<text x="{pad_left + plot_w + 8}" y="{py + 4:.1f}" '
            f'text-anchor="start" font-size="10" fill="rgba(57,178,182,0.80)">{lbl}</text>'
        )

    rx = chart_width - 13
    ry = pad_top + plot_h // 2
    svg.append(
        f'<text x="{rx}" y="{ry}" text-anchor="middle" font-size="10" '
        f'fill="rgba(26,86,219,0.85)" '
        f'transform="rotate(90,{rx},{ry})">AUM (M€)</text>'
    )


    # Ligne zéro
    svg.append(
        f'<line x1="{pad_left}" y1="{zero_y:.1f}" '
        f'x2="{pad_left + plot_w}" y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.30)" stroke-width="1.8"/>'
    )

    tooltips: list[str] = []
    aum_pts:  list[tuple[float, float, float]] = []

    for yi, year in enumerate(years):
        val_f = flows_by_year.get(year, 0.0)
        val_a = aum_by_year.get(year, 0.0)

        bx = pad_left + gap // 2 + yi * (bar_width + gap)
        cx = bx + bar_width / 2

        # Label année
        svg.append(
            f'<text x="{cx:.1f}" y="{chart_height - pad_bottom + 16}" '
            f'text-anchor="middle" font-size="12" font-weight="900" '
            f'fill="#FFFFFF">{year}</text>'
        )

        # ── Barre Flows ───────────────────────────────────────────
        color = BAR_COLOR_POS if val_f >= 0 else BAR_COLOR_NEG
        if val_f >= 0:
            py_top = to_py_f(val_f)
            py_bot = zero_y
        else:
            py_top = zero_y
            py_bot = to_py_f(val_f)

        bh = max(abs(py_bot - py_top), 2.0)
        tid = f"tip_y_{yi}"
        val_str = f"{val_f:,.0f}".replace(",", "\u00a0") + " M€"

        svg.append(
            f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
            f'width="{bar_width}" height="{bh:.1f}" '
            f'fill="{color}" rx="4" opacity="0.88" '
            f'onmouseenter="showTip(\'{tid}\')" '
            f'onmouseleave="hideTip(\'{tid}\')" '
            f'style="cursor:pointer;"/>'
        )

        # Label valeur sur la barre
        lbl_color = "#33C481" if val_f >= 0 else "#FF6B6B"
        sign = "+" if val_f >= 0 else ""
        lbl_val = f"{sign}{val_f:,.0f}".replace(",", "\u00a0")
        lbl_y = (py_top - 6) if val_f >= 0 else (py_bot + 14)
        lbl_y = max(lbl_y, pad_top + 11)
        svg.append(
            f'<text x="{cx:.1f}" y="{lbl_y:.1f}" '
            f'text-anchor="middle" font-size="10" font-weight="bold" '
            f'fill="{lbl_color}">{html_lib.escape(lbl_val)}</text>'
        )

        # Tooltip barre
        tip_x = min(bx + bar_width + 4, chart_width - 160)
        tip_y = max(min(py_top, py_bot) - 6, pad_top)
        tooltips.append(
            f'<g id="{tid}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="148" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
            f'fill="rgba(244,250,255,0.72)">{year} — Net Flows</text>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
            f'font-weight="bold" fill="{lbl_color}">{html_lib.escape(val_str)}</text></g>'
        )

        # Point AUM
        if val_a != 0:
            aum_pts.append((cx, to_py_a(val_a), val_a, year))

    # ── Ligne AUM ─────────────────────────────────────────────────
    if len(aum_pts) >= 2:
        d = " ".join(
            f"{'M' if i == 0 else 'L'}{x:.1f},{y:.1f}"
            for i, (x, y, _, _) in enumerate(aum_pts)
        )
        svg.append(
            f'<path d="{d}" stroke="{AUM_COLOR}" stroke-width="2.5" '
            f'fill="none" stroke-linejoin="round" stroke-linecap="round" opacity="0.90"/>'
        )

    for xi, (cx, cy, aum_val, year) in enumerate(aum_pts):
        tid_a = f"tip_ya_{xi}"
        aum_str = f"{aum_val:,.0f}".replace(",", "\u00a0") + " M€"
        svg.append(
            f'<circle cx="{cx:.1f}" cy="{cy:.1f}" r="5" '
            f'fill="{AUM_COLOR}" stroke="rgba(10,15,26,0.9)" stroke-width="2" '
            f'onmouseenter="showTip(\'{tid_a}\')" '
            f'onmouseleave="hideTip(\'{tid_a}\')" '
            f'style="cursor:pointer;"/>'
        )
        tip_x = min(cx + 8, chart_width - 150)
        tip_y = max(cy - 52, pad_top)
        tooltips.append(
            f'<g id="{tid_a}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="142" height="44" rx="8" '
            f'fill="rgba(10,15,26,0.94)" stroke="rgba(26,86,219,0.55)" stroke-width="1"/>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+15:.1f}" font-size="10" '
            f'fill="rgba(244,250,255,0.72)">{year} — AUM</text>'
            f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="12" '
            f'font-weight="bold" fill="{AUM_COLOR}">{html_lib.escape(aum_str)}</text></g>'
        )

    svg.extend(tooltips)
    svg.append("</svg>")

    # ── Légende ──────────────────────────────────────────────────
    legend = (
        f'<div style="display:flex;flex-direction:column;align-items:flex-start;'
        f'gap:8px;padding:4px 0;">'
        f'<div style="display:flex;align-items:center;gap:8px;">'
        f'<span style="display:inline-block;width:14px;height:14px;'
        f'border-radius:3px;background:{BAR_COLOR_POS};flex-shrink:0;"></span>'
        f'<span style="font-size:11px;color:rgba(244,250,255,0.84);">Net Flows (positifs)</span></div>'
        f'<div style="display:flex;align-items:center;gap:8px;">'
        f'<span style="display:inline-block;width:14px;height:14px;'
        f'border-radius:3px;background:{BAR_COLOR_NEG};flex-shrink:0;"></span>'
        f'<span style="font-size:11px;color:rgba(244,250,255,0.84);">Net Flows (négatifs)</span></div>'
        f'<div style="display:flex;align-items:center;gap:8px;">'
        f'<span style="display:inline-block;width:22px;height:3px;'
        f'background:{AUM_COLOR};border-radius:2px;flex-shrink:0;"></span>'
        f'<span style="font-size:11px;color:rgba(26,86,219,0.95);">AUM</span></div>'
        f'</div>'
    )


    excel_rows = [
        {"Year": y, "Net Flows (M€)": round(flows_by_year.get(y, 0), 2), "AUM (M€)": round(aum_by_year.get(y, 0), 2)}
        for y in years
    ]
    svg_content = "".join(svg)
    return _wrap_chart_with_controls(
        svg_html=svg_content,
        title=f"Net Flows & AUM by Year — {strategy} (M€)",
        legend_html=legend,
        excel_rows=excel_rows,
        excel_filename=f"flows_aum_{strategy[:30]}.xlsx",
    )




def render_block_with_charts(block_name: str, df: pd.DataFrame, *, period_sel: str, show_tables: bool = False) -> None:
    label_col = DETAIL_SHEETS[block_name]["label"]

    if df is None or df.empty:
        st.info("Aucune donnée.")
        return

    col = f"{period_sel} Flows"

    # ── Titre de section ─────────────────────────────────────────
    title_map = {
        "Funds":   "Fund Analysis",
        "Client":  "Client Analysis",
        "Country": "Country Analysis",
    }
    section_title = title_map.get(block_name, block_name)
    st.markdown(
        f"""
<div style="
  font-size:1.15rem;
  font-weight:900;
  color:#DDEBFA;
  letter-spacing:-0.02em;
  margin:0.35rem 0 0.65rem 0;
  padding-left:2px;
  border-left:3px solid #00A0E3;
  padding-left:10px;
">{section_title}</div>
""",
        unsafe_allow_html=True,
    )

    # Tableau conditionnel
    if show_tables:

        render_html_table(
            df[[label_col, "YTD Flows", "MTD Flows", "WTD Flows"]],
            title=block_name,
            label_col=label_col,
            numeric_cols=["YTD Flows", "MTD Flows", "WTD Flows"],
            subtitle=f"{block_name} by flows",
            show_total=True,
            hide_all_zero_rows=True,
        )

    x_tmp = df.copy()
    x_tmp[col] = pd.to_numeric(x_tmp[col], errors="coerce").fillna(0.0)
    n_top = max(len(x_tmp[x_tmp[col] > 0].head(10)), 1)
    n_bot = max(len(x_tmp[x_tmp[col] < 0].head(10)), 1)

    c1, c2 = st.columns(2)
    with c1:
        top_html = _build_top_bottom_html_chart(
            df, col, label_col,
            title=f"Top 10 — {block_name} ({period_sel})",
            top=True, n=10,
        )
        components.html(top_html, height=44 + n_top * 44 + 62, scrolling=False)

    with c2:
        bottom_html = _build_top_bottom_html_chart(
            df, col, label_col,
            title=f"Bottom 10 — {block_name} ({period_sel})",
            top=False, n=10,
        )
        components.html(bottom_html, height=44 + n_bot * 44 + 62, scrolling=False)


def _build_quarter_combo_chart_fund(year_funds_df: pd.DataFrame, fund: str) -> str:
    """
    Graphique Net Flows by Quarter pour un fond spécifique.
    Même rendu que _build_quarter_combo_chart mais source = Year Funds.
    """
    if year_funds_df is None or year_funds_df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No quarterly data available.</div>"

    sub = year_funds_df[year_funds_df["Fund"].eq(fund)].copy()
    if sub.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No quarterly data for {html_lib.escape(fund)}.</div>"

    # Réutiliser _build_quarter_combo_chart en adaptant la colonne Strategy
    sub = sub.rename(columns={"Fund": "Strategy"})
    return _build_quarter_combo_chart(sub, fund)


def _build_year_flows_aum_combo_chart_fund(aum_funds_df: pd.DataFrame, fund: str) -> str:
    """
    Graphique Net Flows & AUM by Year pour un fond spécifique.
    Source = Aum Funds.
    """
    if aum_funds_df is None or aum_funds_df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No annual data available.</div>"

    sub = aum_funds_df[aum_funds_df["Fund"].eq(fund)].copy()
    if sub.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No annual data for {html_lib.escape(fund)}.</div>"

    # Adapter au format attendu par _build_year_flows_aum_combo_chart
    year_flows = sub[["Fund", "Year", "Net Flows"]].rename(columns={"Fund": "Strategy"})
    year_aum   = sub[["Fund", "Year", "AUM"]].rename(columns={"Fund": "Strategy"})

    return _build_year_flows_aum_combo_chart(year_flows, year_aum, fund)


def build_aum_client_table_from_flows(data: dict[str, pd.DataFrame], fund_name: str | None = None) -> pd.DataFrame:
    """
    Construit le tableau Client | AUM (M€) | % AUM
    à partir de la feuille YTD (sheet YTD1 / YTD2).
    Si fund_name est fourni, filtre sur ce fonds.
    """
    sheet = SHEETS_CLIENT.get("YTD", "YTD1")
    if sheet not in data:
        return pd.DataFrame()

    df = data[sheet].copy()
    if df is None or df.empty:
        return pd.DataFrame()

    # Filtre fonds si demandé
    if fund_name:
        df = df[df["Compartment Name"].eq(fund_name)].copy()

    if df.empty:
        return pd.DataFrame()

    # Agréger AUM par client
    aum = (
        df.groupby("Client", dropna=False, as_index=False)["AUM Euro"]
        .sum(numeric_only=True)
        .rename(columns={"AUM Euro": "AUM (M€)"})
    )
    aum["AUM (M€)"] = pd.to_numeric(aum["AUM (M€)"], errors="coerce").fillna(0.0)
    total = aum["AUM (M€)"].sum()
    aum["% AUM"] = aum["AUM (M€)"].apply(
        lambda x: round(x / total * 100, 2) if total != 0 else 0.0
    )
    aum = aum[aum["Client"].str.strip().ne("") & ~aum["Client"].str.lower().eq("total")].copy()
    aum = aum.sort_values("AUM (M€)", ascending=False, na_position="last").reset_index(drop=True)

    # Ligne Total
    total_row = pd.DataFrame([{
        "Client": "Total",
        "AUM (M€)": total,
        "% AUM": 100.0,
    }])
    return pd.concat([aum, total_row], ignore_index=True)


def build_aum_client_table_from_overview(path: Path, strategy: str) -> pd.DataFrame:
    """
    Construit le tableau Client | AUM (M€) | % AUM
    pour une stratégie donnée depuis le fichier overview (.xlsm).
    Utilise la feuille Client_YTD.
    """
    cfg = DETAIL_SHEETS["Client"]
    try:
        raw = load_strategy_detail_sheet(str(path), _mtime(path), cfg["YTD"])
    except Exception:
        return pd.DataFrame()

    if raw is None or raw.empty:
        return pd.DataFrame()

    if OV_STRATEGY_COL_PREFERRED not in raw.columns:
        return pd.DataFrame()

    label_col = cfg["label"]  # "Client Name"
    if label_col not in raw.columns:
        return pd.DataFrame()

    # Colonne AUM
    aum_col = _find_col(raw, OV_AUM_COL_PREFERRED, ["aum"])
    if aum_col is None:
        return pd.DataFrame()

    df = raw[[OV_STRATEGY_COL_PREFERRED, label_col, aum_col]].copy()
    df[OV_STRATEGY_COL_PREFERRED] = df[OV_STRATEGY_COL_PREFERRED].map(_norm_spaces)
    df[label_col] = df[label_col].map(_norm_spaces)
    df[aum_col] = df[aum_col].map(_to_num)

    # Filtre stratégie
    df = df[df[OV_STRATEGY_COL_PREFERRED].eq(strategy)].copy()
    if df.empty:
        return pd.DataFrame()

    # Agréger par client
    aum = (
        df.groupby(label_col, dropna=False, as_index=False)[aum_col]
        .sum(numeric_only=True)
        .rename(columns={label_col: "Client", aum_col: "AUM (M€)"})
    )
    aum["AUM (M€)"] = pd.to_numeric(aum["AUM (M€)"], errors="coerce").fillna(0.0)
    # Convertir en M€ si nécessaire
    mx = aum["AUM (M€)"].abs().max()
    if pd.notna(mx) and float(mx) > 1e5:
        aum["AUM (M€)"] = aum["AUM (M€)"] / 1_000_000

    total = aum["AUM (M€)"].sum()
    aum["% AUM"] = aum["AUM (M€)"].apply(
        lambda x: round(x / total * 100, 2) if total != 0 else 0.0
    )
    aum = aum[aum["Client"].str.strip().ne("") & ~aum["Client"].str.lower().eq("total")].copy()
    aum = aum.sort_values("AUM (M€)", ascending=False, na_position="last").reset_index(drop=True)

    total_row = pd.DataFrame([{
        "Client": "Total",
        "AUM (M€)": total,
        "% AUM": 100.0,
    }])
    return pd.concat([aum, total_row], ignore_index=True)


def render_flows_tab() -> None:
    if not FLOWS_FILE.exists():
        st.error(f"Fichier introuvable : {FLOWS_FILE}")
        return

    data = load_flows_data(FLOWS_FILE)

    base_sheet = SHEETS_CLIENT.get("YTD", "YTD1")
    if base_sheet not in data:
        st.error(f"Feuille introuvable dans {FLOWS_FILE.name}: {base_sheet}")
        return

    all_funds = sorted(set(data[base_sheet]["Compartment Name"].dropna().unique()))
    if not all_funds:
        st.info("Aucun fonds trouvé dans le fichier Flows.")
        return

    # ── Lire la sélection depuis session_state (sidebar) ──────────
    selected_fund = st.session_state.get("flows_fund_sel", all_funds[0])
    if selected_fund not in all_funds:
        selected_fund = all_funds[0]

    period_sel  = st.session_state.get("flows_period_sel", "YTD")
    show_tables = st.session_state.get("flows_show_tables", False)

    # ── KPI cards ─────────────────────────────────────────────────
    df_client_all = aggregate_flows(data, by_country=False)
    fund_rows = df_client_all[df_client_all["Compartment Name"].eq(selected_fund)]

    ytd_val = pd.to_numeric(fund_rows.get("YTD Flows", pd.Series(dtype=float)), errors="coerce").sum()
    mtd_val = pd.to_numeric(fund_rows.get("MTD Flows", pd.Series(dtype=float)), errors="coerce").sum()
    wtd_val = pd.to_numeric(fund_rows.get("WTD Flows", pd.Series(dtype=float)), errors="coerce").sum()

    # AUM depuis Aum Funds (dernière année disponible)
    try:
        aum_funds_df = load_aum_funds(str(FLOWS_FILE), _mtime(FLOWS_FILE))
        fund_aum_rows = aum_funds_df[aum_funds_df["Fund"].eq(selected_fund)]
        if not fund_aum_rows.empty:
            last_year_aum = int(fund_aum_rows["Year"].max())
            aum_val = float(fund_aum_rows[fund_aum_rows["Year"].eq(last_year_aum)]["AUM"].sum())
        else:
            aum_val = 0.0
    except Exception:
        aum_val = 0.0

    st.markdown(
        f"""
<div class="flows-hero" style="margin: 0.20rem 0 0.95rem 0;">
  <div style="font-size:0.78rem;color:rgba(244,250,255,0.66);line-height:1.1;">
    {html_lib.escape(selected_fund)}
  </div>
  <div style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:0.8rem;margin-top:0.75rem;">
    <div class="kpi-card"><div class="kpi-label">AUM</div>
      <div class="kpi-value">{aum_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">YTD</div>
      <div class="kpi-value">{ytd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">MTD</div>
      <div class="kpi-value">{mtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">WTD</div>
      <div class="kpi-value">{wtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    # ── Net Flows by Quarter ───────────────────────────────────────
    try:
        year_funds_df = load_year_funds(str(FLOWS_FILE), _mtime(FLOWS_FILE))
        quarter_html = _build_quarter_combo_chart_fund(year_funds_df, selected_fund)
        components.html(quarter_html, height=480, scrolling=False)
    except Exception as e:
        st.warning(f"Graphique quarterly indisponible : {e}")

    # ── Net Flows & AUM by Year ────────────────────────────────────
    try:
        aum_funds_df = load_aum_funds(str(FLOWS_FILE), _mtime(FLOWS_FILE))
        combo_html = _build_year_flows_aum_combo_chart_fund(aum_funds_df, selected_fund)
        components.html(combo_html, height=480, scrolling=False)
    except Exception as e:
        st.warning(f"Graphique annuel indisponible : {e}")

    # ── Tables client / pays ──────────────────────────────────────
    col_flows = f"{period_sel} Flows"

    st.markdown("### Client Analysis")
    df_client = df_client_all[df_client_all["Compartment Name"].eq(selected_fund)].drop(
        columns="Compartment Name", errors="ignore"
    )
    if df_client is None or df_client.empty:
        st.info("Aucune donnée client pour ce fonds.")
    else:
        df_client = _sort_flows_table(df_client, period_sel=period_sel, label_col="Client")
        if show_tables:
            render_html_table(
                df_client,
                title=f"Client Analysis — {selected_fund}",
                label_col="Client",
                numeric_cols=["YTD Flows", "MTD Flows", "WTD Flows"],
                subtitle="Client flows",
                show_total=True,
                hide_all_zero_rows=True,
            )
        c1, c2 = st.columns(2)
        with c1:
            components.html(
                _build_top_bottom_html_chart(df_client, col_flows, "Client",
                    title=f"Top 10 Clients ({period_sel})", top=True, n=10),
                height=502, scrolling=False,
            )
        with c2:
            components.html(
                _build_top_bottom_html_chart(df_client, col_flows, "Client",
                    title=f"Bottom 10 Clients ({period_sel})", top=False, n=10),
                height=502, scrolling=False,
            )


    # ── Tableau AUM % par client (YTD) — conditionné à show_tables ──
    if show_tables:
        st.markdown("### AUM by Client — YTD")
        aum_client_df = build_aum_client_table_from_flows(data, fund_name=selected_fund)
        if aum_client_df.empty:
            st.info("Aucune donnée AUM client disponible.")
        else:
            render_html_table(
                aum_client_df,
                title=f"AUM by Client — {selected_fund} (YTD)",
                label_col="Client",
                numeric_cols=["AUM (M€)", "% AUM"],
                subtitle="AUM agrégé par client sur la période YTD",
                show_total=False,
            )


    # ── AUM by Year & Client — 100% stacked ───────────────────────
    st.markdown("### AUM by Year & Client")
    try:
        yca_flows = load_year_client_aum(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
        if yca_flows is not None and not yca_flows.empty:
            # Chercher la stratégie correspondant au fonds sélectionné
            # On agrège toutes les stratégies qui ont des données pour ce fonds
            # via un match sur le nom du fonds dans year_client_aum
            # (la feuille Year Client AUM est par stratégie, pas par fonds)
            # → on affiche le stacked chart de la stratégie la plus proche
            # En pratique : chercher dans ov_all la stratégie du fonds
            try:
                ov_tmp = build_overview_table_from_tabular(OVERVIEW_FILE, STRATEGIES_ALL)
            except Exception:
                ov_tmp = pd.DataFrame()

            # Trouver la stratégie qui contient ce fonds
            matched_strategy = None
            for strat in STRATEGIES_ALL:
                try:
                    df_check = build_strategy_detail_table(OVERVIEW_FILE, "Funds", strat)
                    label_col_check = DETAIL_SHEETS["Funds"]["label"]
                    if label_col_check in df_check.columns:
                        if df_check[label_col_check].str.strip().eq(selected_fund.strip()).any():
                            matched_strategy = strat
                            break
                except Exception:
                    continue

            if matched_strategy is not None:
                stacked_html_flows = _build_client_aum_stacked_chart(
                    yca_flows, matched_strategy
                )
                components.html(stacked_html_flows, height=500, scrolling=False)
            else:
                st.info("Aucune donnée AUM by Year & Client disponible pour ce fonds.")
        else:
            st.info("Aucune donnée AUM by Year & Client disponible.")
    except Exception as e_stacked:
        st.warning(f"Graphique AUM by Year & Client indisponible : {e_stacked}")


    # ── Track Client Analysis — selected fund ─────────────────────
    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='section-title'>Track Client Analysis</div>",
        unsafe_allow_html=True,
    )

    try:
        client_analysis_df = load_client_analysis(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
    except Exception as exc:
        client_analysis_df = pd.DataFrame(
            columns=[
                "Client",
                "Fund",
                "Strategy",
                "Year",
                "AUM",
                "Net Flows",
            ]
        )

        st.warning(
            "Impossible de charger la feuille "
            f"'Client Analysis' : {exc}"
        )

    if client_analysis_df.empty:
        st.info(
            "Aucune donnée disponible dans la feuille "
            "'Client Analysis'."
        )
    else:
        selected_fund_client_data = client_analysis_df[
            client_analysis_df["Fund"].eq(selected_fund)
        ].copy()

        clients_for_selected_fund = (
            selected_fund_client_data["Client"]
            .dropna()
            .astype(str)
            .str.strip()
            .drop_duplicates()
            .sort_values(
                key=lambda values: values.str.casefold()
            )
            .tolist()
        )

        if not clients_for_selected_fund:
            st.info(
                "Aucun client trouvé pour le fonds sélectionné."
            )
        else:
            track_client_key = (
                "track_client_strategy_flows_"
                + re.sub(
                    r"[^a-zA-Z0-9]+",
                    "_",
                    selected_fund,
                ).strip("_").lower()
            )

            selected_track_client = st.selectbox(
                "Select a client",
                options=clients_for_selected_fund,
                index=0,
                key=track_client_key,
            )

            track_client_html = (
                _build_track_client_analysis_svg(
                    client_analysis_df,
                    client=selected_track_client,
                    fund=selected_fund,
                )
            )

            components.html(
                track_client_html,
                height=720,
                scrolling=False,
            )



    # ── Client Type AUM ───────────────────────────────────────────
    st.markdown("### Client Type AUM")
    type_df_all = data.get("__type__", pd.DataFrame())
    df_ct_fund = build_client_type_aum_from_flows(type_df_all, selected_fund)

    if df_ct_fund is None or df_ct_fund.empty:
        st.info("Aucune donnée Client Type AUM pour ce fonds.")
    else:
        total_ct_fund = float(
            df_ct_fund.loc[~df_ct_fund["Client Type"].str.lower().eq("total"), "AUM (M€)"].sum()
        )
        data_pie_fund = df_ct_fund[
            ~df_ct_fund["Client Type"].str.lower().eq("total") &
            df_ct_fund["AUM (M€)"].gt(0)
        ].reset_index(drop=True)

        if show_tables:
            render_html_table(
                df_ct_fund,
                title=f"Client Type AUM — {selected_fund}",
                label_col="Client Type",
                numeric_cols=["AUM (M€)", "% AUM", "NbClients"],
                subtitle="AUM agrégé par type de client (feuille Type)",
                show_total=False,
                table_height=min(700, 120 + len(df_ct_fund) * 48),
            )

        if not data_pie_fund.empty:
            try:
                import math as _math
                PALETTE = [
                    "#00A0E3","#004F9F","#39B2B6","#F07D00","#C19135",
                    "#8A4185","#457296","#97BF0D","#E6325E","#006A82",
                    "#33C481","#FF6B6B","#9BC4E8","#F59E0B","#8B5CF6",
                ]
                W, H             = 620, 480
                pcx, pcy         = 230, 240
                r_outer, r_inner = 175, 85

                slices_f: list[dict] = []
                angle = -_math.pi / 2
                for _, row in data_pie_fund.iterrows():
                    frac  = float(row["AUM (M€)"]) / total_ct_fund if total_ct_fund > 0 else 0
                    sweep = 2 * _math.pi * frac
                    slices_f.append({
                        "label": str(row["Client Type"]),
                        "aum":   float(row["AUM (M€)"]),
                        "nb":    int(row.get("NbClients", 0)),
                        "pct":   float(row.get("% AUM", 0)),
                        "frac":  frac,
                        "start": angle,
                        "end":   angle + sweep,
                        "color": PALETTE[len(slices_f) % len(PALETTE)],
                    })
                    angle += sweep

                def _polar_f(a: float, r: float):
                    return pcx + r * _math.cos(a), pcy + r * _math.sin(a)

                def _arc_f(s: dict) -> str:
                    x1, y1   = _polar_f(s["start"], r_outer)
                    x2, y2   = _polar_f(s["end"],   r_outer)
                    xi1, yi1 = _polar_f(s["start"], r_inner)
                    xi2, yi2 = _polar_f(s["end"],   r_inner)
                    lg = 1 if (s["end"] - s["start"]) > _math.pi else 0
                    return (
                        f"M {x1:.2f} {y1:.2f} "
                        f"A {r_outer} {r_outer} 0 {lg} 1 {x2:.2f} {y2:.2f} "
                        f"L {xi2:.2f} {yi2:.2f} "
                        f"A {r_inner} {r_inner} 0 {lg} 0 {xi1:.2f} {yi1:.2f} Z"
                    )

                svg_f: list[str] = [
                    f'<svg xmlns="http://www.w3.org/2000/svg" '
                    f'width="{W}" height="{H}" '
                    f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;background:transparent;">'
                ]
                tips_f: list[str] = []

                for i_s, s in enumerate(slices_f):
                    tid = f"tip_fund_pie_{i_s}"
                    mid = (s["start"] + s["end"]) / 2
                    svg_f.append(
                        f'<path d="{_arc_f(s)}" fill="{s["color"]}" '
                        f'stroke="rgba(255,255,255,0.18)" stroke-width="1.5" '
                        f'opacity="0.92" '
                        f'onmouseenter="showTip(\'{tid}\')" '
                        f'onmouseleave="hideTip(\'{tid}\')" '
                        f'style="cursor:pointer;"/>'
                    )
                    if s["frac"] > 0.04:
                        lx, ly = _polar_f(mid, (r_outer + r_inner) / 2)
                        svg_f.append(
                            f'<text x="{lx:.1f}" y="{ly:.1f}" '
                            f'text-anchor="middle" dominant-baseline="middle" '
                            f'font-size="11" font-weight="bold" '
                            f'fill="#FFFFFF" pointer-events="none">'
                            f'{s["pct"]:.1f}%</text>'
                        )
                    aum_s = f"{s['aum']:,.1f}\u00a0M€"
                    tw, th = 190, 58
                    tx = max(min(pcx + (r_outer+18)*_math.cos(mid), W-tw-4), 2)
                    ty = max(min(pcy + (r_outer+8)*_math.sin(mid) - th/2, H-th-4), 4)
                    tips_f.append(
                        f'<g id="{tid}" style="display:none;pointer-events:none;">'
                        f'<rect x="{tx:.1f}" y="{ty:.1f}" width="{tw}" height="{th}" '
                        f'rx="8" fill="rgba(10,15,26,0.96)" '
                        f'stroke="{s["color"]}" stroke-width="1.5"/>'
                        f'<text x="{tx+10:.1f}" y="{ty+18:.1f}" '
                        f'font-size="11" font-weight="bold" fill="{s["color"]}">'
                        f'{html_lib.escape(s["label"][:28])}</text>'
                        f'<text x="{tx+10:.1f}" y="{ty+34:.1f}" '
                        f'font-size="11" fill="rgba(244,250,255,0.90)">'
                        f'AUM\u00a0: {html_lib.escape(aum_s)}</text>'
                        f'<text x="{tx+10:.1f}" y="{ty+50:.1f}" '
                        f'font-size="10" fill="rgba(244,250,255,0.72)">'
                        f'Clients\u00a0: {s["nb"]} — {s["pct"]:.1f}%</text>'
                        f'</g>'
                    )

                aum_tot_s = f"{total_ct_fund:,.0f}".replace(",", "\u00a0")
                svg_f += [
                    f'<circle cx="{pcx}" cy="{pcy}" r="{r_inner-4}" '
                    f'fill="rgba(10,15,26,0.82)"/>',
                    f'<text x="{pcx}" y="{pcy-10}" text-anchor="middle" '
                    f'font-size="11" fill="rgba(244,250,255,0.70)">Total AUM</text>',
                    f'<text x="{pcx}" y="{pcy+10}" text-anchor="middle" '
                    f'font-size="14" font-weight="bold" fill="#DDEBFA">'
                    f'{aum_tot_s}</text>',
                    f'<text x="{pcx}" y="{pcy+26}" text-anchor="middle" '
                    f'font-size="10" fill="rgba(244,250,255,0.60)">M€</text>',
                ]
                svg_f.extend(tips_f)
                svg_f.append("</svg>")

                legend_f = "".join(
                    f'<div class="legend-item">'
                    f'<span class="legend-dot" style="background:{s["color"]};"></span>'
                    f'<span class="legend-label">'
                    f'{html_lib.escape(s["label"][:32] + ("…" if len(s["label"]) > 32 else ""))}'
                    f'</span>'
                    f'<div class="legend-tooltip">'
                    f'{html_lib.escape(s["label"])} — '
                    f'{s["aum"]:,.1f}\u00a0M€ — {s["nb"]} clients'
                    f'</div></div>'
                    for s in slices_f
                )
                excel_rows_f = [
                    {
                        "Client Type": s["label"],
                        "AUM (M€)":    round(s["aum"], 2),
                        "% AUM":       round(s["pct"], 1),
                        "Nb Clients":  s["nb"],
                    }
                    for s in slices_f
                ]
                components.html(
                    _wrap_chart_with_controls(
                        svg_html="".join(svg_f),
                        title=f"Client Type AUM — {selected_fund}",
                        legend_html=legend_f,
                        excel_rows=excel_rows_f,
                        excel_filename=f"client_type_aum_{selected_fund[:30]}.xlsx",
                    ),
                    height=560, scrolling=False,
                )
            except Exception as e_pie:
                st.warning(f"Pie chart Client Type indisponible : {e_pie}")



    st.markdown("### Country Analysis")
    df_country_all = aggregate_flows(data, by_country=True)
    df_country = df_country_all[df_country_all["Compartment Name"].eq(selected_fund)].drop(
        columns="Compartment Name", errors="ignore"
    )
    if df_country is None or df_country.empty:
        st.info("Aucune donnée pays pour ce fonds.")
    else:
        df_country = _sort_flows_table(df_country, period_sel=period_sel, label_col="Client")
        if show_tables:
            render_html_table(
                df_country,
                title=f"Country Analysis — {selected_fund}",
                label_col="Client",
                numeric_cols=["YTD Flows", "MTD Flows", "WTD Flows"],
                subtitle="Country flows",
                show_total=True,
                hide_all_zero_rows=True,
            )
        c3, c4 = st.columns(2)
        with c3:
            components.html(
                _build_top_bottom_html_chart(df_country, col_flows, "Client",
                    title=f"Top 10 Pays ({period_sel})", top=True, n=10),
                height=502, scrolling=False,
            )
        with c4:
            components.html(
                _build_top_bottom_html_chart(df_country, col_flows, "Client",
                    title=f"Bottom 10 Pays ({period_sel})", top=False, n=10),
                height=502, scrolling=False,
            )





def _load_flows_data_cached(path_str: str, mtime: float) -> dict[str, pd.DataFrame]:
    path = Path(path_str)
    data: dict[str, pd.DataFrame] = {}

    sheet_names = list(SHEETS_CLIENT.values()) + list(SHEETS_COUNTRY.values())
    for name in sheet_names:
        df = pd.read_excel(path, sheet_name=name, engine="openpyxl", header=4, usecols="A:D")
        df = df.dropna(how="all")
        df = df.iloc[:, :4].copy()
        df.columns = ["Compartment Name", "Client", "AUM Euro", "Net Flows"]

        df["Compartment Name"] = df["Compartment Name"].map(_norm_spaces)
        df["Client"] = df["Client"].map(_norm_spaces)
        df["AUM Euro"] = df["AUM Euro"].map(_to_num) / 1_000_000
        df["Net Flows"] = df["Net Flows"].map(_to_num) / 1_000_000
        data[name] = df

    return data


def _load_type_flows_cached(path_str: str, mtime: float) -> pd.DataFrame:
    path = Path(path_str)
    try:
        raw = pd.read_excel(
            path,
            sheet_name="Type",
            engine="openpyxl",
            header=0,
            usecols="A:D",
        )
    except Exception:
        return pd.DataFrame(columns=["Fund", "ClientType", "ClientName", "AUM"])

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = ["Fund", "ClientType", "ClientName", "AUM"]

    raw["Fund"]       = raw["Fund"].map(_norm_spaces)
    raw["ClientType"] = raw["ClientType"].map(_norm_spaces)
    raw["ClientName"] = raw["ClientName"].map(_norm_spaces)
    raw["AUM"]        = raw["AUM"].map(_to_num)

    # Convertir en M€ si nécessaire
    mx = raw["AUM"].abs().max()
    if pd.notna(mx) and float(mx) > 1e5:
        raw["AUM"] = raw["AUM"] / 1_000_000

    raw = raw[raw["Fund"].str.len() > 0].copy()
    raw = raw[~raw["Fund"].str.lower().isin({"grand total", "total"})].copy()
    raw = raw[~raw["ClientType"].str.lower().isin({"grand total", "total", ""})].copy()
    return raw.reset_index(drop=True)


def build_client_type_aum_from_flows(type_df: pd.DataFrame, fund_name: str) -> pd.DataFrame:
    if type_df is None or type_df.empty:
        return pd.DataFrame()

    df = type_df[type_df["Fund"].eq(fund_name)].copy()
    if df.empty:
        return pd.DataFrame()

    agg = (
        df.groupby("ClientType", dropna=False, as_index=False)
        .agg(
            AUM_sum=("AUM", "sum"),
            NbClients=("ClientName", lambda x: x[x.str.len() > 0].nunique()),
        )
        .rename(columns={"ClientType": "Client Type", "AUM_sum": "AUM (M€)"})
    )

    agg["AUM (M€)"] = pd.to_numeric(agg["AUM (M€)"], errors="coerce").fillna(0.0)
    total_aum = float(agg["AUM (M€)"].sum())
    agg["% AUM"] = agg["AUM (M€)"].apply(
        lambda x: round(x / total_aum * 100, 1) if total_aum > 0 else 0.0
    )
    agg = agg[~agg["Client Type"].str.lower().isin({"", "grand total", "total"})].copy()
    agg = agg.sort_values("AUM (M€)", ascending=False, na_position="last").reset_index(drop=True)

    total_row = pd.DataFrame([{
        "Client Type": "Total",
        "AUM (M€)":    total_aum,
        "% AUM":       100.0,
        "NbClients":   int(agg["NbClients"].sum()),
    }])
    return pd.concat([agg, total_row], ignore_index=True)



def load_flows_data(path: Path) -> dict[str, pd.DataFrame]:
    _ensure_file(path)
    data = _load_flows_data_cached(str(path), _mtime(path))
    data["__type__"] = _load_type_flows_cached(str(path), _mtime(path))
    return data



def aggregate_flows(data: dict[str, pd.DataFrame], by_country: bool = False) -> pd.DataFrame:
    sheets = SHEETS_COUNTRY if by_country else SHEETS_CLIENT
    merged: pd.DataFrame | None = None

    for period, sheet in sheets.items():
        if sheet not in data:
            continue
        df = data[sheet].copy()
        df = df[["Compartment Name", "Client", "Net Flows"]]
        df = df.rename(columns={"Net Flows": f"{period} Flows"})
        merged = df if merged is None else pd.merge(merged, df, on=["Compartment Name", "Client"], how="outer")

    return merged if merged is not None else pd.DataFrame(columns=["Compartment Name", "Client"])


def _sort_flows_table(df: pd.DataFrame, *, period_sel: str, label_col: str) -> pd.DataFrame:
    col = f"{period_sel} Flows"
    if df is None or df.empty or col not in df.columns:
        return df
    out = df.copy()
    out = _move_total_last(out, label_col=label_col)
    out[col] = pd.to_numeric(out[col], errors="coerce")
    total = out[out[label_col].astype(str).map(_norm_key).eq("total")].copy()
    non_total = out[~out[label_col].astype(str).map(_norm_key).eq("total")].copy()
    non_total = non_total.sort_values(col, ascending=False, na_position="last").reset_index(drop=True)
    out = pd.concat([non_total, total], ignore_index=True)
    cols = [label_col] + [c for c in out.columns if c != label_col]
    return out[cols]



# =============================================================================
# MAIN
# =============================================================================
render_last_update_banner()

def _build_gbs_block_table(block: str, period: str) -> pd.DataFrame:
    """Charge + formate un bloc GBS en DataFrame avec colonnes YTD/MTD/WTD Flows."""
    frames = {}
    for p in ["YTD", "MTD", "WTD"]:
        df = load_gbs_block(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE), block, p)
        if not df.empty:
            frames[p] = df[["Label", "Flows"]].rename(columns={"Flows": f"{p} Flows"})

    if not frames:
        return pd.DataFrame(columns=["Label", "YTD Flows", "MTD Flows", "WTD Flows"])

    out = frames.get("YTD", pd.DataFrame(columns=["Label", "YTD Flows"]))
    for p in ["MTD", "WTD"]:
        if p in frames:
            out = out.merge(frames[p], on="Label", how="outer")

    for c in ["YTD Flows", "MTD Flows", "WTD Flows"]:
        if c not in out.columns:
            out[c] = 0.0
    out = out.fillna(0.0).sort_values("YTD Flows", ascending=False).reset_index(drop=True)
    return out


def render_green_bond_strategy_tab() -> None:
    """Rendu de l'onglet Green Bond Strategy dans Desk Flows."""

    period_sel  = st.session_state.get("sfa_period", "YTD")
    show_tables = st.session_state.get("sfa_show_tables", False)

    # ── KPI cards ────────────────────────────────────────────────
    try:
        ytd_df = load_gbs_block(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE), "Funds", "YTD")
        mtd_df = load_gbs_block(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE), "Funds", "MTD")
        wtd_df = load_gbs_block(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE), "Funds", "WTD")

        aum_val = float(ytd_df["AUM"].sum()) if not ytd_df.empty else 0.0
        ytd_val = float(ytd_df["Flows"].sum()) if not ytd_df.empty else 0.0
        mtd_val = float(mtd_df["Flows"].sum()) if not mtd_df.empty else 0.0
        wtd_val = float(wtd_df["Flows"].sum()) if not wtd_df.empty else 0.0
    except Exception:
        aum_val = ytd_val = mtd_val = wtd_val = 0.0

    st.markdown(f"""
<div class="flows-hero" style="margin: 0.20rem 0 0.95rem 0;">
  <div style="font-size:0.78rem;color:rgba(244,250,255,0.66);">{GBS_STRATEGY_NAME}</div>
  <div style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:0.8rem;margin-top:0.75rem;">
    <div class="kpi-card"><div class="kpi-label">AUM</div><div class="kpi-value">{aum_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">YTD</div><div class="kpi-value">{ytd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">MTD</div><div class="kpi-value">{mtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">WTD</div><div class="kpi-value">{wtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
  </div>
</div>""", unsafe_allow_html=True)

    # ── Net Flows by Quarter ──────────────────────────────────────
    try:
        gbs_quarter_df = load_gbs_quarter(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
        quarter_html = _build_quarter_combo_chart(gbs_quarter_df, GBS_STRATEGY_NAME)
        components.html(quarter_html, height=480, scrolling=False)
    except Exception as e:
        st.warning(f"Graphique quarterly indisponible : {e}")

    # ── Blocs Funds / Client / Country ────────────────────────────
    col_flows = f"{period_sel} Flows"
    label_map = {"Funds": "Compartment Name", "Client": "Client", "Country": "Country"}

    for block in ["Funds", "Client", "Country"]:
        label_col = label_map[block]
        df = _build_gbs_block_table(block, period_sel)
        if df.empty:
            st.info(f"Aucune donnée {block}.")
            continue

        # Renommer Label → label_col pour réutiliser render_block_with_charts
        df = df.rename(columns={"Label": label_col})
        df = df.rename(columns={
            "YTD Flows": "YTD Flows",
            "MTD Flows": "MTD Flows",
            "WTD Flows": "WTD Flows",
        })

        title_map = {"Funds": "Fund Analysis", "Client": "Client Analysis", "Country": "Country Analysis"}
        st.markdown(f"""
<div style="font-size:1.15rem;font-weight:900;color:#DDEBFA;letter-spacing:-0.02em;
  margin:0.35rem 0 0.65rem 0;border-left:3px solid #00A0E3;padding-left:10px;">
  {title_map[block]}
</div>""", unsafe_allow_html=True)

        if show_tables:
            render_html_table(
                df[[label_col, "YTD Flows", "MTD Flows", "WTD Flows"]],
                title=block,
                label_col=label_col,
                numeric_cols=["YTD Flows", "MTD Flows", "WTD Flows"],
                subtitle=f"{block} by flows",
                show_total=True,
                hide_all_zero_rows=True,
            )

        x_tmp = df.copy()
        x_tmp[col_flows] = pd.to_numeric(x_tmp[col_flows], errors="coerce").fillna(0.0)
        n_top = max(len(x_tmp[x_tmp[col_flows] > 0].head(10)), 1)
        n_bot = max(len(x_tmp[x_tmp[col_flows] < 0].head(10)), 1)

        c1, c2 = st.columns(2)
        with c1:
            components.html(
                _build_top_bottom_html_chart(df, col_flows, label_col,
                    title=f"Top 10 — {block} ({period_sel})", top=True, n=10),
                height=44 + n_top * 44 + 62, scrolling=False,
            )
        with c2:
            components.html(
                _build_top_bottom_html_chart(df, col_flows, label_col,
                    title=f"Bottom 10 — {block} ({period_sel})", top=False, n=10),
                height=44 + n_bot * 44 + 62, scrolling=False,
            )
        st.divider()


def _build_client_aum_stacked_chart(year_client_aum: pd.DataFrame, strategy: str) -> str:
    """
    100% stacked bar chart (HTML/SVG) :
    AUM par année, empilé par client.
    Clients < 5% du total annuel → regroupés dans 'Others'.
    """
    if year_client_aum is None or year_client_aum.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No client AUM data available.</div>"

    sub = year_client_aum[year_client_aum["Strategy"].eq(strategy)].copy()
    if sub.empty:
        return f"<div style='color:rgba(244,250,255,0.6);padding:12px;'>No data for {html_lib.escape(strategy)}.</div>"

    years = sorted(sub["Year"].unique().tolist())

    # ── Pivot AUM par client et par année ─────────────────────────
    pivot = sub.pivot_table(index="Year", columns="Client", values="AUM", aggfunc="sum").fillna(0)

    # ── Regrouper clients dont la moyenne annuelle < 2% en "Others" ──
    total_by_year = pivot.sum(axis=1)
    pct = pivot.div(total_by_year, axis=0)
    mean_pct = pct.mean(axis=0)                          # moyenne sur toutes les années
    small_clients = mean_pct[mean_pct < 0.01].index.tolist()
    big_clients   = mean_pct[mean_pct >= 0.01].index.tolist()
    # Trier les grands clients par AUM total croissant
    # → le plus petit empilé en bas, le plus grand empilé en haut
    big_clients = (
        pivot[big_clients].sum(axis=0)
        .sort_values(ascending=True)
        .index.tolist()
    )


    if small_clients:
        pivot["Others"] = pivot[small_clients].sum(axis=1)
        pivot = pivot.drop(columns=small_clients)
        # Others (petits clients agrégés) → en bas, donc en premier
        big_clients = ["Others"] + big_clients


    clients = big_clients if big_clients else list(pivot.columns)

    PALETTE = [
        "#00A0E3","#004F9F","#39B2B6","#F07D00","#C19135",
        "#8A4185","#457296","#97BF0D","#E6325E","#006A82",
        "#33C481","#FF6B6B","#9BC4E8","#F59E0B","#8B5CF6",
    ]

    # ── Dimensions ───────────────────────────────────────────────
    n_years    = len(years)
    bar_width  = max(40, min(90, int(560 / max(n_years, 1))))
    gap        = max(18, bar_width // 2)
    chart_w    = max(700, n_years * (bar_width + gap) + 160)
    chart_h    = 420
    pad_l, pad_r = 68, 20
    pad_t, pad_b = 44, 60
    plot_w = chart_w - pad_l - pad_r
    plot_h = chart_h - pad_t - pad_b

    def to_py(frac: float) -> float:
        """0.0 → bas (pad_t+plot_h), 1.0 → haut (pad_t)"""
        return pad_t + plot_h * (1.0 - frac)

    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" '
        f'width="{chart_w}" height="{chart_h}" '
        f'style="background:transparent;font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
    )

    # Grille horizontale (0%, 25%, 50%, 75%, 100%)
    for pct_tick in [0, 0.25, 0.5, 0.75, 1.0]:
        py = to_py(pct_tick)
        svg.append(
            f'<line x1="{pad_l}" y1="{py:.1f}" '
            f'x2="{pad_l + plot_w}" y2="{py:.1f}" '
            f'stroke="rgba(255,255,255,0.10)" stroke-width="1"/>'
        )
        lbl = f"{int(pct_tick*100)}%"
        svg.append(
            f'<text x="{pad_l - 7}" y="{py + 4:.1f}" '
            f'text-anchor="end" font-size="10" fill="rgba(244,250,255,0.60)">{lbl}</text>'
        )

    tooltips: list[str] = []

    for yi, year in enumerate(years):
        bx = pad_l + gap // 2 + yi * (bar_width + gap)
        cx = bx + bar_width / 2

        svg.append(
            f'<text x="{cx:.1f}" y="{chart_h - pad_b + 18}" '
            f'text-anchor="middle" font-size="11" font-weight="900" '
            f'fill="#FFFFFF">{year}</text>'
        )

        total = float(pivot.loc[year].sum()) if year in pivot.index else 0.0
        if total <= 0:
            continue

        cursor = 0.0  # fraction cumulée depuis le bas
        for ci, client in enumerate(clients):
            val = float(pivot.loc[year, client]) if year in pivot.index and client in pivot.columns else 0.0
            if val <= 0:
                continue

            frac = val / total
            color = PALETTE[ci % len(PALETTE)]

            py_bot = to_py(cursor)
            py_top = to_py(cursor + frac)
            bh = max(py_bot - py_top, 1.0)
            cursor += frac

            tid = f"tip_ca_{yi}_{ci}"
            short_client = client[:28] + "…" if len(client) > 28 else client
            val_str = f"{val:,.1f} M€".replace(",", "\u00a0")
            pct_str = f"{frac:.1%}"

            svg.append(
                f'<rect x="{bx:.1f}" y="{py_top:.1f}" '
                f'width="{bar_width}" height="{bh:.1f}" '
                f'fill="{color}" opacity="0.88" '
                f'onmouseenter="showTip(\'{tid}\')" '
                f'onmouseleave="hideTip(\'{tid}\')" '
                f'style="cursor:pointer;"/>'
            )

            # Label % si segment assez grand
            if bh > 16:
                svg.append(
                    f'<text x="{cx:.1f}" y="{py_top + bh/2 + 4:.1f}" '
                    f'text-anchor="middle" font-size="9" font-weight="bold" '
                    f'fill="rgba(255,255,255,0.92)">{pct_str}</text>'
                )

            tip_x = min(bx + bar_width + 4, chart_w - 180)
            tip_y = max(py_top, pad_t)
            tooltips.append(
                f'<g id="{tid}" style="display:none;pointer-events:none;">'
                f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="172" height="52" rx="8" '
                f'fill="rgba(10,15,26,0.94)" stroke="rgba(0,160,227,0.35)" stroke-width="1"/>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+16:.1f}" font-size="10" '
                f'fill="rgba(244,250,255,0.72)">{html_lib.escape(short_client)}</text>'
                f'<text x="{tip_x+8:.1f}" y="{tip_y+32:.1f}" font-size="11" '
                f'font-weight="bold" fill="{color}">{val_str} — {pct_str}</text></g>'
            )

    svg.extend(tooltips)
    svg.append("</svg>")

    # ── Légende triée : plus grande répartition en haut ──────────
    # clients est trié ascending (petit → grand pour l'empilement SVG)
    # → inverser pour la légende : grand en haut, petit en bas
    legend = ""
    for ci, client in enumerate(reversed(clients)):
        # L'index couleur doit correspondre à celui utilisé dans le SVG
        svg_idx = len(clients) - 1 - ci
        color = PALETTE[svg_idx % len(PALETTE)]
        short = client[:30] + "…" if len(client) > 30 else client
        legend += (
            f'<div class="legend-item">'
            f'<span class="legend-dot" style="background:{color};"></span>'
            f'<span class="legend-label">{html_lib.escape(short)}</span>'
            f'<div class="legend-tooltip">{html_lib.escape(client)}</div>'
            f'</div>'
        )


    # ── Données Excel ─────────────────────────────────────────────
    excel_rows = []
    for year in years:
        if year not in pivot.index:
            continue
        total = float(pivot.loc[year].sum())
        for ci, client in enumerate(clients):
            val = float(pivot.loc[year, client]) if client in pivot.columns else 0.0
            if val > 0:
                excel_rows.append({
                    "Year": year,
                    "Client": client,
                    "AUM (M€)": round(val, 2),
                    "Share (%)": round(val / total * 100, 1) if total > 0 else 0,
                })

    svg_content = "".join(svg)
    return _wrap_chart_with_controls(
        svg_html=svg_content,
        title=f"AUM by Year & Client — {html_lib.escape(strategy)} (100% stacked — M€)",
        legend_html=legend,
        excel_rows=excel_rows,
        excel_filename=f"aum_client_{strategy[:30]}.xlsx",
    )


def _build_client_type_aum_pie(
    path: Path,
    strategy: str,
) -> str:
    """
    Pie chart SVG AUM par Client Type, via _wrap_chart_with_controls.
    Hover : AUM (M€) + Nb clients.
    """
    df = build_client_type_aum_table(path, strategy)
    if df is None or df.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No client type AUM data.</div>"

    # Exclure la ligne Total pour le pie
    data = df[~df["Client Type"].str.lower().eq("total")].copy()
    data = data[data["AUM (M€)"] > 0].reset_index(drop=True)
    if data.empty:
        return "<div style='color:rgba(244,250,255,0.6);padding:12px;'>No AUM data for pie chart.</div>"

    total_aum = float(data["AUM (M€)"].sum())

    PALETTE = [
        "#00A0E3","#004F9F","#39B2B6","#F07D00","#C19135",
        "#8A4185","#457296","#97BF0D","#E6325E","#006A82",
        "#33C481","#FF6B6B","#9BC4E8","#F59E0B","#8B5CF6",
    ]

    # ── Dimensions ───────────────────────────────────────────────
    W, H      = 620, 480
    cx, cy    = 230, 240
    r_outer   = 175
    r_inner   = 85   # donut
    label_r   = r_outer + 28

    import math

    # ── Calcul des arcs ──────────────────────────────────────────
    slices = []
    angle  = -math.pi / 2   # départ à 12h
    for i, row in data.iterrows():
        frac  = float(row["AUM (M€)"]) / total_aum if total_aum > 0 else 0
        sweep = 2 * math.pi * frac
        slices.append({
            "label":   str(row["Client Type"]),
            "aum":     float(row["AUM (M€)"]),
            "nb":      int(row.get("NbClients", 0)),
            "pct":     float(row.get("% AUM", 0)),
            "frac":    frac,
            "start":   angle,
            "end":     angle + sweep,
            "color":   PALETTE[i % len(PALETTE)],
        })
        angle += sweep

    def _polar(a: float, r: float) -> tuple[float, float]:
        return cx + r * math.cos(a), cy + r * math.sin(a)

    def _arc_path(s: dict) -> str:
        x1, y1 = _polar(s["start"], r_outer)
        x2, y2 = _polar(s["end"],   r_outer)
        xi1, yi1 = _polar(s["start"], r_inner)
        xi2, yi2 = _polar(s["end"],   r_inner)
        large = 1 if (s["end"] - s["start"]) > math.pi else 0
        return (
            f"M {x1:.2f} {y1:.2f} "
            f"A {r_outer} {r_outer} 0 {large} 1 {x2:.2f} {y2:.2f} "
            f"L {xi2:.2f} {yi2:.2f} "
            f"A {r_inner} {r_inner} 0 {large} 0 {xi1:.2f} {yi1:.2f} Z"
        )

    svg: list[str] = []
    svg.append(
        f'<svg xmlns="http://www.w3.org/2000/svg" width="{W}" height="{H}" '
        f'style="font-family:\'Segoe UI\',Inter,Arial,sans-serif;background:transparent;">'
    )

    tooltips: list[str] = []

    for i, s in enumerate(slices):
        tid = f"tip_pie_{i}"
        d   = _arc_path(s)
        mid_angle = (s["start"] + s["end"]) / 2

        # Segment
        svg.append(
            f'<path d="{d}" fill="{s["color"]}" stroke="rgba(255,255,255,0.18)" '
            f'stroke-width="1.5" opacity="0.92" '
            f'onmouseenter="showTip(\'{tid}\')" '
            f'onmouseleave="hideTip(\'{tid}\')" '
            f'style="cursor:pointer;transition:opacity 0.15s;" '
            f'onmouseover="this.style.opacity=\'1\'" '
            f'onmouseout="this.style.opacity=\'0.92\'"/>'
        )

        # Label % si segment assez grand (> 4%)
        if s["frac"] > 0.04:
            lx, ly = _polar(mid_angle, (r_outer + r_inner) / 2)
            svg.append(
                f'<text x="{lx:.1f}" y="{ly:.1f}" text-anchor="middle" '
                f'dominant-baseline="middle" font-size="11" font-weight="bold" '
                f'fill="#FFFFFF" pointer-events="none">{s["pct"]:.1f}%</text>'
            )

        # Tooltip
        aum_str = f"{s['aum']:,.1f} M€".replace(",", "\u00a0")
        tip_w, tip_h = 190, 58
        tip_x = min(cx + (r_outer + 18) * math.cos(mid_angle), W - tip_w - 4)
        tip_x = max(tip_x, 2)
        tip_y = max(cy + (r_outer + 8) * math.sin(mid_angle) - tip_h / 2, 4)
        tip_y = min(tip_y, H - tip_h - 4)

        tooltips.append(
            f'<g id="{tid}" style="display:none;pointer-events:none;">'
            f'<rect x="{tip_x:.1f}" y="{tip_y:.1f}" width="{tip_w}" height="{tip_h}" '
            f'rx="8" fill="rgba(10,15,26,0.96)" '
            f'stroke="{s["color"]}" stroke-width="1.5"/>'
            f'<text x="{tip_x+10:.1f}" y="{tip_y+18:.1f}" '
            f'font-size="11" font-weight="bold" fill="{s["color"]}">'
            f'{html_lib.escape(s["label"][:28])}</text>'
            f'<text x="{tip_x+10:.1f}" y="{tip_y+34:.1f}" '
            f'font-size="11" fill="rgba(244,250,255,0.90)">'
            f'AUM : {html_lib.escape(aum_str)}</text>'
            f'<text x="{tip_x+10:.1f}" y="{tip_y+50:.1f}" '
            f'font-size="10" fill="rgba(244,250,255,0.72)">'
            f'Clients : {s["nb"]} — {s["pct"]:.1f}%</text>'
            f'</g>'
        )

    # Trou central : AUM total
    svg.append(
        f'<circle cx="{cx}" cy="{cy}" r="{r_inner - 4}" '
        f'fill="rgba(10,15,26,0.82)"/>'
    )
    aum_total_str = f"{total_aum:,.0f}".replace(",", "\u00a0")
    svg.append(
        f'<text x="{cx}" y="{cy - 10}" text-anchor="middle" '
        f'font-size="11" fill="rgba(244,250,255,0.70)">Total AUM</text>'
    )
    svg.append(
        f'<text x="{cx}" y="{cy + 10}" text-anchor="middle" '
        f'font-size="14" font-weight="bold" fill="#DDEBFA">{aum_total_str}</text>'
    )
    svg.append(
        f'<text x="{cx}" y="{cy + 26}" text-anchor="middle" '
        f'font-size="10" fill="rgba(244,250,255,0.60)">M€</text>'
    )

    svg.extend(tooltips)
    svg.append("</svg>")

    # ── Légende ──────────────────────────────────────────────────
    legend = ""
    for i, s in enumerate(slices):
        short = s["label"][:32] + "…" if len(s["label"]) > 32 else s["label"]
        legend += (
            f'<div class="legend-item">'
            f'<span class="legend-dot" style="background:{s["color"]};"></span>'
            f'<span class="legend-label">{html_lib.escape(short)}</span>'
            f'<div class="legend-tooltip">'
            f'{html_lib.escape(s["label"])} — '
            f'{s["aum"]:,.1f} M€ — '
            f'{s["nb"]} clients'
            f'</div>'
            f'</div>'
        )

    # ── Excel ────────────────────────────────────────────────────
    excel_rows = [
        {
            "Client Type": s["label"],
            "AUM (M€)": round(s["aum"], 2),
            "% AUM": round(s["pct"], 1),
            "Nb Clients": s["nb"],
        }
        for s in slices
    ]

    return _wrap_chart_with_controls(
        svg_html="".join(svg),
        title=f"Client Type AUM — {strategy}",
        legend_html=legend,
        excel_rows=excel_rows,
        excel_filename=f"client_type_aum_{strategy[:30]}.xlsx",
    )

def build_strategy_detail_table(path: Path, block_name: str, strategy: str) -> pd.DataFrame:
    """
    Construit le tableau Funds/Client/Country pour une stratégie donnée.
    Feuilles : DETAIL_SHEETS[block_name][YTD/MTD/WTD]
    """
    cfg = DETAIL_SHEETS[block_name]
    label_col = cfg["label"]

    merged: pd.DataFrame | None = None
    for period in ["YTD", "MTD", "WTD"]:
        raw = load_strategy_detail_sheet(str(path), _mtime(path), cfg[period])

        if OV_STRATEGY_COL_PREFERRED not in raw.columns or label_col not in raw.columns:
            raise ValueError(
                f"[{cfg[period]}] Missing required columns. "
                f"Expected '{OV_STRATEGY_COL_PREFERRED}' and '{label_col}'."
            )

        flows_col = _find_col(raw, OV_FLOWS_COL_PREFERRED, ["net flows", "flows"])
        if flows_col is None:
            raise ValueError(
                f"[{cfg[period]}] Missing flows column "
                f"(expected '{OV_FLOWS_COL_PREFERRED}')."
            )

        aum_col = _find_col(raw, "AUM Euro", ["aum"])
        extra_cols = [aum_col] if aum_col and aum_col in raw.columns else []

        df = raw[[OV_STRATEGY_COL_PREFERRED, label_col, flows_col] + extra_cols].copy()
        df[OV_STRATEGY_COL_PREFERRED] = df[OV_STRATEGY_COL_PREFERRED].map(_norm_spaces)
        df[label_col] = df[label_col].map(_norm_spaces)
        df = df[df[OV_STRATEGY_COL_PREFERRED].eq(strategy)].copy()

        df[flows_col] = df[flows_col].map(_to_num) / 1_000_000
        df = df.rename(columns={flows_col: f"{period} Flows"})

        aum_col_renamed = None
        if extra_cols:
            df[extra_cols[0]] = df[extra_cols[0]].map(_to_num) / 1_000_000
            df = df.rename(columns={extra_cols[0]: f"{period} AUM"})
            aum_col_renamed = f"{period} AUM"

        agg_cols = [f"{period} Flows"] + ([aum_col_renamed] if aum_col_renamed else [])
        df = df.groupby(label_col, dropna=False, as_index=False)[agg_cols].sum()

        merged = df if merged is None else pd.merge(
            merged, df, on=label_col, how="outer"
        )

    out = merged if merged is not None else pd.DataFrame(
        columns=[label_col, "YTD Flows", "MTD Flows", "WTD Flows"]
    )
    for c in ["YTD Flows", "MTD Flows", "WTD Flows"]:
        if c not in out.columns:
            out[c] = 0.0

    out[["YTD Flows", "MTD Flows", "WTD Flows"]] = (
        out[["YTD Flows", "MTD Flows", "WTD Flows"]].fillna(0.0)
    )
    out = out[~out[label_col].astype(str).map(_norm_key).eq("total")].copy()
    out = out.sort_values("YTD Flows", ascending=False).reset_index(drop=True)
    return out


def _build_track_client_analysis_svg(
    client_analysis_df: pd.DataFrame,
    *,
    strategy: str | None = None,
    client: str,
    fund: str | None = None,
) -> str:

    """
    Graphique SVG Track Client Analysis.

    - Barres empilées par année et par fonds.
    - Filtre sur une stratégie / desk et un client.
    - Tooltip : fonds, flux et AUM.
    - Annotation annuelle : flux total et AUM total.
    - Export Excel, PNG et plein écran via _wrap_chart_with_controls().
    """
    empty_message = (
        "No Client Analysis data available for the selected "
        "strategy and client."
    )

    if (
        client_analysis_df is None
        or client_analysis_df.empty
    ):
        return (
            f"<div style='color:rgba(244,250,255,0.6);"
            f"padding:12px;'>{empty_message}</div>"
        )

    filtered = client_analysis_df[
        client_analysis_df["Client"].eq(client)
    ].copy()

    if strategy:
        filtered = filtered[
            filtered["Strategy"].eq(strategy)
        ].copy()

    if fund:
        filtered = filtered[
            filtered["Fund"].eq(fund)
        ].copy()

    if filtered.empty:
        return (
            f"<div style='color:rgba(244,250,255,0.6);"
            f"padding:12px;'>{empty_message}</div>"
        )

    filtered["Year"] = pd.to_numeric(
        filtered["Year"],
        errors="coerce",
    )

    filtered["AUM"] = pd.to_numeric(
        filtered["AUM"],
        errors="coerce",
    ).fillna(0.0)

    filtered["Net Flows"] = pd.to_numeric(
        filtered["Net Flows"],
        errors="coerce",
    ).fillna(0.0)

    filtered = filtered.dropna(
        subset=["Year", "Fund"],
    ).copy()

    if filtered.empty:
        return (
            f"<div style='color:rgba(244,250,255,0.6);"
            f"padding:12px;'>No usable data available.</div>"
        )

    filtered["Year"] = filtered["Year"].astype(int)

    grouped = (
        filtered
        .groupby(
            ["Year", "Fund"],
            as_index=False,
            dropna=False,
        )
        .agg(
            AUM=("AUM", "sum"),
            NetFlows=("Net Flows", "sum"),
        )
        .sort_values(
            ["Year", "Fund"],
            kind="stable",
        )
    )

    if grouped.empty:
        return (
            f"<div style='color:rgba(244,250,255,0.6);"
            f"padding:12px;'>No usable data available.</div>"
        )

    years = sorted(
        grouped["Year"].unique().tolist()
    )

    funds = (
        grouped["Fund"]
        .astype(str)
        .drop_duplicates()
        .tolist()
    )

    # Même palette que les autres graphiques SVG de Desk Flows.
    palette = [
        "#00A0E3",
        "#004F9F",
        "#39B2B6",
        "#F07D00",
        "#C19135",
        "#8A4185",
        "#457296",
        "#97BF0D",
        "#E6325E",
        "#006A82",
        "#33C481",
        "#8B5CF6",
    ]

    flow_by_year = (
        grouped
        .groupby("Year")["NetFlows"]
        .sum()
        .reindex(years, fill_value=0.0)
    )

    aum_by_year = (
        grouped
        .groupby("Year")["AUM"]
        .sum()
        .reindex(years, fill_value=0.0)
    )

    positive_totals = []
    negative_totals = []

    for year in years:
        year_values = grouped.loc[
            grouped["Year"].eq(year),
            "NetFlows",
        ]

        positive_totals.append(
            float(year_values[year_values > 0].sum())
        )
        negative_totals.append(
            float(year_values[year_values < 0].sum())
        )

    positive_max = max(
        positive_totals,
        default=0.0,
    )

    negative_min = min(
        negative_totals,
        default=0.0,
    )

    y_max = max(
        positive_max * 1.18,
        1.0,
    )

    y_min = min(
        negative_min * 1.18,
        -1.0,
    )

    y_span = y_max - y_min

    # Dimensions SVG.
    chart_width = max(
        900,
        150 + len(years) * 105,
    )
    chart_height = 520

    pad_left = 78
    pad_right = 34
    pad_top = 86
    pad_bottom = 72

    plot_width = (
        chart_width
        - pad_left
        - pad_right
    )

    plot_height = (
        chart_height
        - pad_top
        - pad_bottom
    )

    bar_width = min(
        72,
        max(
            36,
            int(
                plot_width
                / max(len(years) * 1.45, 1)
            ),
        ),
    )

    usable_gap = (
        plot_width
        - len(years) * bar_width
    )

    gap = max(
        18,
        int(
            usable_gap
            / max(len(years) - 1, 1)
        ),
    )

    def y_position(value: float) -> float:
        return (
            pad_top
            + plot_height
            * (
                1.0
                - (value - y_min)
                / y_span
            )
        )

    zero_y = y_position(0.0)

    def x_position(index: int) -> float:
        total_bars_width = (
            len(years) * bar_width
            + max(len(years) - 1, 0) * gap
        )

        start_x = (
            pad_left
            + (
                plot_width
                - total_bars_width
            )
            / 2
        )

        return (
            start_x
            + index * (bar_width + gap)
        )

    svg: list[str] = [
        (
            f'<svg xmlns="http://www.w3.org/2000/svg" '
            f'width="{chart_width}" '
            f'height="{chart_height}" '
            f'viewBox="0 0 {chart_width} {chart_height}" '
            f'style="background:transparent;'
            f'font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
        )
    ]

    # Grille horizontale.
    for tick_index in range(6):
        tick_value = (
            y_min
            + y_span * tick_index / 5
        )

        tick_y = y_position(tick_value)

        svg.append(
            f'<line '
            f'x1="{pad_left}" '
            f'y1="{tick_y:.1f}" '
            f'x2="{chart_width - pad_right}" '
            f'y2="{tick_y:.1f}" '
            f'stroke="rgba(255,255,255,0.10)" '
            f'stroke-width="1"/>'
        )

        tick_label = (
            f"{tick_value:,.0f}"
            .replace(",", "\u00a0")
        )

        svg.append(
            f'<text '
            f'x="{pad_left - 10}" '
            f'y="{tick_y + 4:.1f}" '
            f'text-anchor="end" '
            f'font-size="10" '
            f'fill="rgba(244,250,255,0.64)">'
            f'{html_lib.escape(tick_label)}'
            f'</text>'
        )

    # Ligne zéro.
    svg.append(
        f'<line '
        f'x1="{pad_left}" '
        f'y1="{zero_y:.1f}" '
        f'x2="{chart_width - pad_right}" '
        f'y2="{zero_y:.1f}" '
        f'stroke="rgba(255,255,255,0.42)" '
        f'stroke-width="1.6"/>'
    )

    tooltip_groups: list[str] = []

    for year_index, year in enumerate(years):
        bar_x = x_position(year_index)
        bar_center_x = bar_x + bar_width / 2

        # ------------------------------------------------------------------
        # Cartouche annuel : année + AUM uniquement
        # ------------------------------------------------------------------
        total_flow = float(
            flow_by_year.get(year, 0.0)
        )

        total_aum = float(
            aum_by_year.get(year, 0.0)
        )

        aum_label = (
            f"AUM: {total_aum:,.1f} M€"
            .replace(",", "\u00a0")
        )

        aum_label_width = max(
            92,
            min(
                150,
                len(aum_label) * 5.8,
            ),
        )

        aum_label_x = max(
            4,
            min(
                chart_width - aum_label_width - 4,
                bar_center_x - aum_label_width / 2,
            ),
        )

        svg.append(
            f'<rect '
            f'x="{aum_label_x:.1f}" '
            f'y="12" '
            f'width="{aum_label_width:.1f}" '
            f'height="38" '
            f'rx="7" '
            f'fill="rgba(18,25,40,0.94)" '
            f'stroke="rgba(0,160,227,0.34)" '
            f'stroke-width="1"/>'
        )

        svg.append(
            f'<text '
            f'x="{bar_center_x:.1f}" '
            f'y="27" '
            f'text-anchor="middle" '
            f'font-size="9" '
            f'font-weight="800" '
            f'fill="#DDEBFA">'
            f'{html_lib.escape(str(year))}'
            f'</text>'
        )

        svg.append(
            f'<text '
            f'x="{bar_center_x:.1f}" '
            f'y="42" '
            f'text-anchor="middle" '
            f'font-size="8.5" '
            f'font-weight="800" '
            f'fill="#A6F5E9">'
            f'{html_lib.escape(aum_label)}'
            f'</text>'
        )


        year_data = grouped[
            grouped["Year"].eq(year)
        ].copy()

        # Empilement positif.
        positive_cursor = 0.0

        for fund_index, fund in enumerate(funds):
            row = year_data[
                year_data["Fund"].eq(fund)
            ]

            if row.empty:
                continue

            net_flow = float(
                row["NetFlows"].iloc[0]
            )

            aum_value = float(
                row["AUM"].iloc[0]
            )

            if net_flow <= 0:
                continue

            top_value = (
                positive_cursor
                + net_flow
            )

            top_y = y_position(top_value)
            bottom_y = y_position(
                positive_cursor
            )

            rect_height = max(
                bottom_y - top_y,
                1.0,
            )

            color = palette[
                fund_index % len(palette)
            ]

            tooltip_id = (
                f"track_tip_{year_index}_"
                f"{fund_index}_positive"
            )

            svg.append(
                f'<rect '
                f'x="{bar_x:.1f}" '
                f'y="{top_y:.1f}" '
                f'width="{bar_width}" '
                f'height="{rect_height:.1f}" '
                f'fill="{color}" '
                f'opacity="0.90" '
                f'rx="2" '
                f'onmouseenter="showTip(\'{tooltip_id}\')" '
                f'onmouseleave="hideTip(\'{tooltip_id}\')" '
                f'style="cursor:pointer;"/>'
            )

            tooltip_groups.append(
                f'<g id="{tooltip_id}" '
                f'style="display:none;pointer-events:none;">'
                f'<rect '
                f'x="{min(bar_x + bar_width + 6, chart_width - 205):.1f}" '
                f'y="{max(top_y - 8, pad_top):.1f}" '
                f'width="194" '
                f'height="56" '
                f'rx="8" '
                f'fill="rgba(10,15,26,0.97)" '
                f'stroke="{color}" '
                f'stroke-width="1"/>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 8, pad_top + 16):.1f}" '
                f'font-size="10" '
                f'font-weight="800" '
                f'fill="#FFFFFF">'
                f'{html_lib.escape(fund[:30])}'
                f'</text>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 25, pad_top + 33):.1f}" '
                f'font-size="10" '
                f'fill="#9BE4FF">'
                f'Net Flows: {net_flow:+,.2f} M€'
                f'</text>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 42, pad_top + 50):.1f}" '
                f'font-size="10" '
                f'fill="#A6F5E9">'
                f'AUM: {aum_value:,.2f} M€'
                f'</text>'
                f'</g>'
            )

            positive_cursor = top_value

        # Empilement négatif.
        negative_cursor = 0.0

        for fund_index, fund in enumerate(funds):
            row = year_data[
                year_data["Fund"].eq(fund)
            ]

            if row.empty:
                continue

            net_flow = float(
                row["NetFlows"].iloc[0]
            )

            aum_value = float(
                row["AUM"].iloc[0]
            )

            if net_flow >= 0:
                continue

            top_value = negative_cursor
            bottom_value = (
                negative_cursor
                + net_flow
            )

            top_y = y_position(top_value)
            bottom_y = y_position(
                bottom_value
            )

            rect_height = max(
                bottom_y - top_y,
                1.0,
            )

            color = palette[
                fund_index % len(palette)
            ]

            tooltip_id = (
                f"track_tip_{year_index}_"
                f"{fund_index}_negative"
            )

            svg.append(
                f'<rect '
                f'x="{bar_x:.1f}" '
                f'y="{top_y:.1f}" '
                f'width="{bar_width}" '
                f'height="{rect_height:.1f}" '
                f'fill="{color}" '
                f'opacity="0.72" '
                f'rx="2" '
                f'onmouseenter="showTip(\'{tooltip_id}\')" '
                f'onmouseleave="hideTip(\'{tooltip_id}\')" '
                f'style="cursor:pointer;"/>'
            )

            tooltip_groups.append(
                f'<g id="{tooltip_id}" '
                f'style="display:none;pointer-events:none;">'
                f'<rect '
                f'x="{min(bar_x + bar_width + 6, chart_width - 205):.1f}" '
                f'y="{max(top_y - 8, pad_top):.1f}" '
                f'width="194" '
                f'height="56" '
                f'rx="8" '
                f'fill="rgba(10,15,26,0.97)" '
                f'stroke="{color}" '
                f'stroke-width="1"/>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 8, pad_top + 16):.1f}" '
                f'font-size="10" '
                f'font-weight="800" '
                f'fill="#FFFFFF">'
                f'{html_lib.escape(fund[:30])}'
                f'</text>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 25, pad_top + 33):.1f}" '
                f'font-size="10" '
                f'fill="#FFB2B2">'
                f'Net Flows: {net_flow:+,.2f} M€'
                f'</text>'
                f'<text '
                f'x="{min(bar_x + bar_width + 14, chart_width - 197):.1f}" '
                f'y="{max(top_y + 42, pad_top + 50):.1f}" '
                f'font-size="10" '
                f'fill="#A6F5E9">'
                f'AUM: {aum_value:,.2f} M€'
                f'</text>'
                f'</g>'
            )

            negative_cursor = bottom_value


        # ==============================================================
        # Flux total annuel : APRÈS la boucle négative
        # ==============================================================

        if total_flow > 0:
            flow_color = "#33C481"
            flow_sign = "+"
            flow_y = y_position(
                positive_cursor
            ) - 9

        elif total_flow < 0:
            flow_color = "#FF6B6B"
            flow_sign = ""
            flow_y = y_position(
                negative_cursor
            ) + 17

        else:
            flow_color = "rgba(244,250,255,0.72)"
            flow_sign = ""
            flow_y = zero_y - 9

        flow_label = (
            f"{flow_sign}{total_flow:,.1f} M€"
            .replace(",", "\u00a0")
        )

        flow_y = max(
            pad_top + 12,
            min(
                chart_height - pad_bottom - 8,
                flow_y,
            ),
        )

        svg.append(
            f'<text '
            f'x="{bar_center_x:.1f}" '
            f'y="{flow_y:.1f}" '
            f'text-anchor="middle" '
            f'font-size="11" '
            f'font-weight="900" '
            f'fill="{flow_color}">'
            f'{html_lib.escape(flow_label)}'
            f'</text>'
        )

        # Année affichée sous la barre.
        svg.append(
            f'<text '
            f'x="{bar_center_x:.1f}" '
            f'y="{chart_height - 44}" '
            f'text-anchor="middle" '
            f'font-size="11" '
            f'font-weight="850" '
            f'fill="rgba(244,250,255,0.84)">'
            f'{year}'
            f'</text>'
        )



        svg.append(
            f'<text '
            f'x="{bar_center_x:.1f}" '
            f'y="{chart_height - 44}" '
            f'text-anchor="middle" '
            f'font-size="11" '
            f'font-weight="850" '
            f'fill="rgba(244,250,255,0.84)">'
            f'{year}'
            f'</text>'
        )

    svg.extend(tooltip_groups)
    svg.append("</svg>")

    # Légende identique au code couleur utilisé dans les barres.
    legend_html = ""

    for fund_index, fund in enumerate(funds):
        color = palette[
            fund_index % len(palette)
        ]

        short_name = (
            fund[:32] + "…"
            if len(fund) > 32
            else fund
        )

        legend_html += (
            '<div class="legend-item">'
            f'<span class="legend-dot" '
            f'style="background:{color};"></span>'
            f'<span class="legend-label">'
            f'{html_lib.escape(short_name)}'
            f'</span>'
            f'<div class="legend-tooltip">'
            f'{html_lib.escape(fund)}'
            f'</div>'
            '</div>'
        )

    excel_rows = (
        grouped
        .rename(
            columns={
                "Year": "Year",
                "Fund": "Fund",
                "NetFlows": "Net Flows (M€)",
                "AUM": "AUM (M€)",
            }
        )[
            [
                "Year",
                "Fund",
                "Net Flows (M€)",
                "AUM (M€)",
            ]
        ]
        .to_dict(orient="records")
    )

    chart_title = (
        f"Track Client Analysis — {client}"
        + (f" — {strategy}" if strategy else "")
    )

    return _wrap_chart_with_controls(
        svg_html="".join(svg),
        title=chart_title,
        legend_html=legend_html,
        excel_rows=excel_rows,
        excel_filename=(
            "track_client_analysis_"
            f"{re.sub(r'[^a-zA-Z0-9]+', '_', client)[:35]}.xlsx"
        ),
    )


def _build_management_strategy_pie_svg(
    management_df: pd.DataFrame,
    *,
    desk: str,
) -> str:
    """
    Donut chart SVG de la composition d'un desk par Management Strategy.

    Le poids des segments est calculé sur l'AUM.
    Les tooltips affichent :
    - Management Strategy ;
    - AUM ;
    - YTD Net Flows.
    """
    if management_df is None or management_df.empty:
        return (
            "<div style='color:rgba(244,250,255,0.6);"
            "padding:12px;'>No Management Strategy data available.</div>"
        )

    filtered = management_df[
        management_df["Desk"].eq(desk)
    ].copy()

    if filtered.empty:
        return (
            "<div style='color:rgba(244,250,255,0.6);"
            "padding:12px;'>"
            f"No Management Strategy data for {html_lib.escape(desk)}."
            "</div>"
        )

    grouped = (
        filtered
        .groupby(
            "Management strategy",
            as_index=False,
        )
        .agg(
            AUM=("AUM", "sum"),
            YTD_Net_Flows=("YTD Net Flows", "sum"),
        )
    )

    grouped["AUM"] = pd.to_numeric(
        grouped["AUM"],
        errors="coerce",
    ).fillna(0.0)

    grouped["YTD_Net_Flows"] = pd.to_numeric(
        grouped["YTD_Net_Flows"],
        errors="coerce",
    ).fillna(0.0)

    grouped = grouped[
        grouped["AUM"].gt(0)
    ].copy()

    if grouped.empty:
        return (
            "<div style='color:rgba(244,250,255,0.6);"
            "padding:12px;'>No positive AUM available.</div>"
        )

    grouped = grouped.sort_values(
        "AUM",
        ascending=False,
        kind="stable",
    ).reset_index(drop=True)

    total_aum = float(grouped["AUM"].sum())

    palette = [
        "#00A0E3",
        "#004F9F",
        "#39B2B6",
        "#F07D00",
        "#C19135",
        "#8A4185",
        "#457296",
        "#97BF0D",
        "#E6325E",
        "#006A82",
        "#33C481",
        "#8B5CF6",
    ]

    # Dimensions SVG.
    width = 760
    height = 500
    center_x = 265
    center_y = 255
    outer_radius = 175
    inner_radius = 88

    def polar(angle: float, radius: float) -> tuple[float, float]:
        return (
            center_x + radius * np.cos(angle),
            center_y + radius * np.sin(angle),
        )

    def arc_path(
        start_angle: float,
        end_angle: float,
    ) -> str:
        x1, y1 = polar(start_angle, outer_radius)
        x2, y2 = polar(end_angle, outer_radius)
        xi1, yi1 = polar(start_angle, inner_radius)
        xi2, yi2 = polar(end_angle, inner_radius)

        large_arc = (
            1
            if end_angle - start_angle > np.pi
            else 0
        )

        return (
            f"M {x1:.2f} {y1:.2f} "
            f"A {outer_radius} {outer_radius} 0 "
            f"{large_arc} 1 {x2:.2f} {y2:.2f} "
            f"L {xi2:.2f} {yi2:.2f} "
            f"A {inner_radius} {inner_radius} 0 "
            f"{large_arc} 0 {xi1:.2f} {yi1:.2f} Z"
        )

    svg: list[str] = [
        (
            f'<svg xmlns="http://www.w3.org/2000/svg" '
            f'width="{width}" height="{height}" '
            f'viewBox="0 0 {width} {height}" '
            f'style="background:transparent;'
            f'font-family:\'Segoe UI\',Inter,Arial,sans-serif;">'
        )
    ]

    tooltip_groups: list[str] = []
    legend_html = ""

    def wrap_svg_words(
        text: str,
        max_chars: int,
        max_lines: int | None = None,
    ) -> list[str]:
        """
        Retourne des lignes SVG sans couper les mots.

        Lorsque max_lines vaut None, le texte complet est conservé.
        """
        words = str(text).split()

        if not words:
            return [""]

        lines: list[str] = []
        current = ""

        for word in words:
            candidate = (
                f"{current} {word}".strip()
                if current
                else word
            )

            if not current or len(candidate) <= max_chars:
                current = candidate
            else:
                lines.append(current)
                current = word

        if current:
            lines.append(current)

        if max_lines is not None:
            return lines[:max_lines]

        return lines


    current_angle = -np.pi / 2


    for index, row in grouped.iterrows():
        label = str(row["Management strategy"])
        aum = float(row["AUM"])
        flows = float(row["YTD_Net_Flows"])

        fraction = (
            aum / total_aum
            if total_aum > 0
            else 0.0
        )

        sweep = 2 * np.pi * fraction
        start_angle = current_angle
        end_angle = current_angle + sweep
        middle_angle = (
            start_angle + end_angle
        ) / 2

        color = palette[
            index % len(palette)
        ]

        tooltip_id = (
            f"management_strategy_tip_{index}"
        )

        svg.append(
            f'<path '
            f'd="{arc_path(start_angle, end_angle)}" '
            f'fill="{color}" '
            f'stroke="rgba(255,255,255,0.20)" '
            f'stroke-width="1.5" '
            f'opacity="0.92" '
            f'onmouseenter="showTip(\'{tooltip_id}\')" '
            f'onmouseleave="hideTip(\'{tooltip_id}\')" '
            f'style="cursor:pointer;"/>'
        )

        # ------------------------------------------------------------------
        # Data label : retour à la ligne entre les mots
        # ------------------------------------------------------------------
        percentage_text = f"{fraction:.1%}"

        if fraction >= 0.045:
            label_x, label_y = polar(
                middle_angle,
                (outer_radius + inner_radius) / 2,
            )

            # Les grosses parts peuvent afficher davantage de caractères
            # par ligne que les petites parts.
            if fraction >= 0.25:
                max_chars = 22
                max_lines = 3
            elif fraction >= 0.12:
                max_chars = 17
                max_lines = 3
            else:
                max_chars = 13
                max_lines = 2

            label_lines = wrap_svg_words(
                label,
                max_chars=max_chars,
                max_lines=max_lines,
            )

            line_height = 13
            total_label_height = (
                len(label_lines) * line_height
                + 13
            )

            first_line_y = (
                label_y
                - total_label_height / 2
                + 7
            )

            for line_index, line in enumerate(label_lines):
                svg.append(
                    f'<text '
                    f'x="{label_x:.1f}" '
                    f'y="{first_line_y + line_index * line_height:.1f}" '
                    f'text-anchor="middle" '
                    f'font-size="10.5" '
                    f'font-weight="850" '
                    f'fill="#FFFFFF">'
                    f'{html_lib.escape(line)}'
                    f'</text>'
                )

            svg.append(
                f'<text '
                f'x="{label_x:.1f}" '
                f'y="{first_line_y + len(label_lines) * line_height + 2:.1f}" '
                f'text-anchor="middle" '
                f'font-size="12" '
                f'font-weight="900" '
                f'fill="#FFFFFF">'
                f'{percentage_text}'
                f'</text>'
            )


        # ------------------------------------------------------------------
        # Tooltip complet pour toutes les parts
        # ------------------------------------------------------------------
        tooltip_lines = wrap_svg_words(
            label,
            max_chars=30,
            max_lines=None,
        )

        tooltip_line_height = 14
        tooltip_width = 270
        tooltip_height = (
            18
            + len(tooltip_lines) * tooltip_line_height
            + 48
        )

        tooltip_x = min(
            center_x
            + (outer_radius + 18)
            * np.cos(middle_angle),
            width - tooltip_width - 6,
        )

        tooltip_x = max(
            tooltip_x,
            4,
        )

        tooltip_y = (
            center_y
            + (outer_radius + 18)
            * np.sin(middle_angle)
            - tooltip_height / 2
        )

        tooltip_y = max(
            min(
                tooltip_y,
                height - tooltip_height - 4,
            ),
            4,
        )

        flow_color = (
            "#33C481"
            if flows > 0
            else "#FF6B6B"
            if flows < 0
            else "#DDEBFA"
        )

        flow_sign = "+" if flows > 0 else ""

        tooltip_groups.append(
            f'<g id="{tooltip_id}" '
            f'style="display:none;pointer-events:none;">'
            f'<rect '
            f'x="{tooltip_x:.1f}" '
            f'y="{tooltip_y:.1f}" '
            f'width="{tooltip_width}" '
            f'height="{tooltip_height}" '
            f'rx="8" '
            f'fill="rgba(10,15,26,0.98)" '
            f'stroke="{color}" '
            f'stroke-width="1.2"/>'
        )

        for line_index, tooltip_line in enumerate(
            tooltip_lines
        ):
            tooltip_groups.append(
                f'<text '
                f'x="{tooltip_x + 10:.1f}" '
                f'y="{tooltip_y + 18 + line_index * tooltip_line_height:.1f}" '
                f'font-size="10" '
                f'font-weight="850" '
                f'fill="#FFFFFF">'
                f'{html_lib.escape(tooltip_line)}'
                f'</text>'
            )

        first_flow_y = (
            tooltip_y
            + 18
            + len(tooltip_lines) * tooltip_line_height
            + 14
        )

        tooltip_groups.append(
            f'<text '
            f'x="{tooltip_x + 10:.1f}" '
            f'y="{first_flow_y:.1f}" '
            f'font-size="10" '
            f'fill="#A6F5E9">'
            f'AUM: {aum:,.2f} M€'
            f'</text>'
        )

        tooltip_groups.append(
            f'<text '
            f'x="{tooltip_x + 10:.1f}" '
            f'y="{first_flow_y + 19:.1f}" '
            f'font-size="10" '
            f'fill="{flow_color}">'
            f'YTD Net Flows: '
            f'{flow_sign}{flows:,.2f} M€'
            f'</text>'
            f'</g>'
        )

 
        short_legend_label = (
            label[:30] + "…"
            if len(label) > 30
            else label
        )

        legend_html += (
            '<div class="legend-item">'
            f'<span class="legend-dot" '
            f'style="background:{color};"></span>'
            f'<span class="legend-label">'
            f'{html_lib.escape(short_legend_label)}'
            f'</span>'
            f'<div class="legend-tooltip">'
            f'{html_lib.escape(label)}'
            f' — AUM: {aum:,.2f} M€'
            f' — YTD Net Flows: {flows:+,.2f} M€'
            f'</div>'
            '</div>'
        )

        # Indispensable : doit être exécuté pour chaque part.
        current_angle = end_angle


    # Centre du donut.
    svg.append(
        f'<circle '
        f'cx="{center_x}" '
        f'cy="{center_y}" '
        f'r="{inner_radius - 4}" '
        f'fill="rgba(10,15,26,0.88)"/>'
    )

    svg.append(
        f'<text '
        f'x="{center_x}" '
        f'y="{center_y - 12}" '
        f'text-anchor="middle" '
        f'font-size="11" '
        f'font-weight="700" '
        f'fill="rgba(244,250,255,0.68)">'
        f'Total AUM'
        f'</text>'
    )

    svg.append(
        f'<text '
        f'x="{center_x}" '
        f'y="{center_y + 12}" '
        f'text-anchor="middle" '
        f'font-size="16" '
        f'font-weight="900" '
        f'fill="#DDEBFA">'
        f'{total_aum:,.1f} M€'
        f'</text>'
    )

    svg.extend(tooltip_groups)
    svg.append("</svg>")

    excel_rows = (
        grouped
        .rename(
            columns={
                "Management strategy": "Management strategy",
                "AUM": "AUM (M€)",
                "YTD_Net_Flows": "YTD Net Flows (M€)",
            }
        )[
            [
                "Management strategy",
                "AUM (M€)",
                "YTD Net Flows (M€)",
            ]
        ]
        .assign(
            **{
                "% AUM": lambda frame: (
                    frame["AUM (M€)"]
                    / total_aum
                )
            }
        )
        .to_dict(orient="records")
    )

    return _wrap_chart_with_controls(
        svg_html="".join(svg),
        title=f"Desk Composition — {desk}",
        legend_html=legend_html,
        excel_rows=excel_rows,
        excel_filename=(
            "desk_composition_"
            f"{re.sub(r'[^a-zA-Z0-9]+', '_', desk)[:40]}.xlsx"
        ),
    )



def render_strategy_flows_analysis_tab_no_sidebar() -> None:
    """Version sans widgets sidebar — ceux-ci sont rendus dans main()."""
    if not OVERVIEW_FILE.exists():
        st.error(f"Fichier introuvable : {OVERVIEW_FILE}")
        return

    strategy  = st.session_state.get("sfa_strategy", STRATEGIES_ALL[0])
    # Green Bond Strategy : rendu dédié
    if strategy == GBS_STRATEGY_NAME:
        render_green_bond_strategy_tab()
        return

    period_sel = st.session_state.get("sfa_period", "YTD")
    show_tables = st.session_state.get("sfa_show_tables", False)

    # ── KPI cards ────────────────────────────────────────────────
    try:
        ov_all = build_overview_table_from_tabular(OVERVIEW_FILE, STRATEGIES_ALL)
        strat_row = ov_all[ov_all["Strategy"].eq(strategy)]
        if not strat_row.empty:
            aum_val = pd.to_numeric(strat_row["AUM (M€)"],       errors="coerce").sum()
            ytd_val = pd.to_numeric(strat_row["Flows YTD (M€)"], errors="coerce").sum()
            mtd_val = pd.to_numeric(strat_row["Flows MTD (M€)"], errors="coerce").sum()
            wtd_val = pd.to_numeric(strat_row["Flows WTD (M€)"], errors="coerce").sum()
        else:
            aum_val = ytd_val = mtd_val = wtd_val = 0.0
        st.markdown(f"""
<div class="flows-hero" style="margin: 0.20rem 0 0.95rem 0;">
  <div style="font-size:0.78rem;color:rgba(244,250,255,0.66);">{strategy}</div>
  <div style="display:grid;grid-template-columns:repeat(4,minmax(0,1fr));gap:0.8rem;margin-top:0.75rem;">
    <div class="kpi-card"><div class="kpi-label">AUM</div><div class="kpi-value">{aum_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">YTD</div><div class="kpi-value">{ytd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">MTD</div><div class="kpi-value">{mtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
    <div class="kpi-card"><div class="kpi-label">WTD</div><div class="kpi-value">{wtd_val:,.1f}</div><div class="kpi-sub">M€</div></div>
  </div>
</div>""", unsafe_allow_html=True)
    except Exception:
        pass

    # ── Quarter chart ─────────────────────────────────────────────
    try:
        quarter_df = load_quarter_desk(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        quarter_df = pd.DataFrame(columns=["Strategy", "Year", "Quarter", "AUM", "Net Flows"])
    components.html(_build_quarter_combo_chart(quarter_df, strategy), height=480, scrolling=False)

    # ── MTD Flows comparison N vs N-1 ────────────────────────────
    try:
        mtd_details_df = load_mtd_flows_details(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
        if not mtd_details_df.empty:
            mtd_html = _build_mtd_comparison_chart(mtd_details_df, strategy)
            components.html(mtd_html, height=560, scrolling=False)
        else:
            st.info("Aucune donnée MTD Flows details disponible (feuille 'MTD FLOWS details').")
    except Exception as e_mtd:
        st.warning(f"Graphique MTD comparison indisponible : {e_mtd}")


    # ── Desk Composition ─────────────────────────────────────────
    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='section-title'>Desk Composition</div>",
        unsafe_allow_html=True,
    )

    try:
        management_strategy_df = load_management_strategy(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
    except Exception as exc:
        management_strategy_df = pd.DataFrame(
            columns=[
                "Desk",
                "Management strategy",
                "AUM",
                "YTD Net Flows",
            ]
        )

        st.warning(
            "Impossible de charger la feuille "
            f"'Management strategy' : {exc}"
        )

    desk_composition_df = management_strategy_df[
        management_strategy_df["Desk"].eq(strategy)
    ].copy()

    if desk_composition_df.empty:
        st.info(
            "Aucune donnée de composition disponible "
            f"pour le desk '{strategy}'."
        )
    else:
        desk_composition_html = (
            _build_management_strategy_pie_svg(
                management_strategy_df,
                desk=strategy,
            )
        )

        components.html(
            desk_composition_html,
            height=620,
            scrolling=False,
        )

        # Tableau affiché uniquement si Show tables est activé.
        if show_tables:
            table_df = (
                desk_composition_df
                .groupby(
                    "Management strategy",
                    as_index=False,
                )
                .agg(
                    **{
                        "AUM (M€)": ("AUM", "sum"),
                        "YTD Net Flows (M€)": (
                            "YTD Net Flows",
                            "sum",
                        ),
                    }
                )
            )

            total_aum = table_df["AUM (M€)"].sum()

            table_df["% AUM"] = (
                table_df["AUM (M€)"]
                / total_aum
                if total_aum > 0
                else 0.0
            )

            table_df = table_df.sort_values(
                "AUM (M€)",
                ascending=False,
                kind="stable",
            ).reset_index(drop=True)

            render_html_table(
                table_df,
                title=f"Desk Composition — {strategy}",
                label_col="Management strategy",
                numeric_cols=[
                    "AUM (M€)",
                    "YTD Net Flows (M€)",
                    "% AUM",
                ],
                subtitle=(
                    "AUM and YTD Net Flows by Management Strategy"
                ),
                show_total=True,
                table_height=min(
                    700,
                    120 + (len(table_df) + 1) * 48,
                ),
            )



    # ── Blocs Funds / Client / Country ────────────────────────────
    for block in ["Funds", "Client", "Country"]:
        try:
            df = build_strategy_detail_table(OVERVIEW_FILE, block, strategy)
        except Exception as e:
            st.error(f"Erreur {block}")
            st.exception(e)
            df = pd.DataFrame()
        render_block_with_charts(block, df, period_sel=period_sel, show_tables=show_tables)
        st.divider()

    # ── Client type AUM ───────────────────────────────────────────
    st.markdown("### Client Type AUM")

    # Tableau AUM + Nb Clients
    try:
        df_type_aum = build_client_type_aum_table(OVERVIEW_FILE, strategy)
    except Exception:
        df_type_aum = pd.DataFrame()

    if df_type_aum is not None and not df_type_aum.empty:
        if show_tables:
            n_rows_type = len(df_type_aum) + 1
            render_html_table(
                df_type_aum,
                title=f"Client Type AUM — {strategy}",
                label_col="Client Type",
                numeric_cols=["AUM (M€)", "% AUM", "NbClients"],
                subtitle="AUM et nombre de clients par type — période YTD",
                show_total=False,
                table_height=min(700, 120 + n_rows_type * 48),
            )


    # Pie chart SVG AUM
    try:
        pie_html = _build_client_type_aum_pie(OVERVIEW_FILE, strategy)
        h_pie = 560
        components.html(pie_html, height=h_pie, scrolling=False)
    except Exception as e:
        st.warning(f"Pie chart indisponible : {e}")


    # ── Year Flows + AUM ──────────────────────────────────────────
    try:
        yf = load_year_flows(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
        ya = load_year_aum(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
    except Exception:
        yf = pd.DataFrame(columns=["Strategy", "Year", "Net Flows"])
        ya = pd.DataFrame(columns=["Strategy", "Year", "AUM"])
    components.html(_build_year_flows_aum_combo_chart(yf, ya, strategy), height=480, scrolling=False)


    try:
        yca = load_year_client_aum(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )

        stacked_html = _build_client_aum_stacked_chart(
            yca,
            strategy,
        )

        components.html(
            stacked_html,
            height=480,
            scrolling=False,
        )
    except Exception as e:
        st.warning(
            f"Graphique AUM client indisponible : {e}"
        )


    # -------------------------------------------------------------------------
    # Track Client Analysis
    # -------------------------------------------------------------------------
    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='section-title'>Track Client Analysis</div>",
        unsafe_allow_html=True,
    )

    try:
        client_analysis_df = load_client_analysis(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
    except Exception as exc:
        client_analysis_df = pd.DataFrame(
            columns=[
                "Client",
                "Fund",
                "Strategy",
                "Year",
                "AUM",
                "Net Flows",
            ]
        )

        st.warning(
            "Impossible de charger la feuille "
            f"'Client Analysis' : {exc}"
        )

    if client_analysis_df.empty:
        st.info(
            "Aucune donnée disponible dans la feuille "
            "'Client Analysis' pour ce desk."
        )
    else:
        strategy_client_data = client_analysis_df[
            client_analysis_df["Strategy"].eq(strategy)
        ].copy()

        clients = (
            strategy_client_data["Client"]
            .dropna()
            .astype(str)
            .str.strip()
            .drop_duplicates()
            .sort_values(
                key=lambda values: values.str.casefold()
            )
            .tolist()
        )

        if not clients:
            st.info(
                "Aucun client trouvé pour le desk sélectionné."
            )
        else:
            track_client_key = (
                "track_client_"
                + re.sub(
                    r"[^a-zA-Z0-9]+",
                    "_",
                    strategy,
                ).strip("_").lower()
            )

            selected_client = st.selectbox(
                "Select a client",
                options=clients,
                index=0,
                key=track_client_key,
            )

            track_chart_html = _build_track_client_analysis_svg(
                client_analysis_df,
                strategy=strategy,
                client=selected_client,
            )

            components.html(
                track_chart_html,
                height=720,
                scrolling=False,
            )


def _build_track_client_hierarchy_table(
    client_analysis_df: pd.DataFrame,
    *,
    client: str,
    metric: str,
) -> str:
    """Tableau hiérarchique Business Line / Fund par année."""
    import base64
    import io

    years = [2026, 2025, 2024, 2023, 2022, 2021, 2020, 2019]
    value_column = "Net Flows" if metric == "Flows" else "AUM"

    filtered = client_analysis_df[
        client_analysis_df["Client"].eq(client)
    ].copy()

    if filtered.empty:
        return (
            "<div style='color:rgba(244,250,255,0.6);padding:12px;'>"
            "No data available for the selected client.</div>"
        )

    filtered["Year"] = pd.to_numeric(filtered["Year"], errors="coerce")
    filtered[value_column] = pd.to_numeric(
        filtered[value_column], errors="coerce"
    ).fillna(0.0)
    filtered["Net Flows"] = pd.to_numeric(
        filtered["Net Flows"], errors="coerce"
    ).fillna(0.0)
    filtered = filtered[
        filtered["Year"].isin(years)
        & filtered["Strategy"].astype(str).str.strip().ne("")
        & filtered["Fund"].astype(str).str.strip().ne("")
    ].copy()

    grouped = (
        filtered
        .groupby(["Strategy", "Fund", "Year"], as_index=False)[value_column]
        .sum()
    )

    if grouped.empty:
        return (
            "<div style='color:rgba(244,250,255,0.6);padding:12px;'>"
            "No data available for 2019–2026.</div>"
        )

    strategy_flows_2026 = (
        filtered[filtered["Year"].eq(2026)]
        .groupby("Strategy")["Net Flows"]
        .sum()
    )
    strategies = sorted(
        grouped["Strategy"].drop_duplicates().tolist(),
        key=lambda strategy_name: (
            -float(strategy_flows_2026.get(strategy_name, 0.0)),
            strategy_name.casefold(),
        ),
    )
    table_token = abs(hash((client, metric, len(grouped)))) % 10_000_000
    table_id = f"track-client-table-{table_token}"
    shell_id = f"track-client-shell-{table_token}"

    def _values(frame: pd.DataFrame) -> dict[int, float]:
        series = frame.groupby("Year")[value_column].sum()
        return {year: float(series.get(year, 0.0)) for year in years}

    def _numeric_cell(value: float) -> str:
        css_class = (
            "track-positive" if value > 0
            else "track-negative" if value < 0
            else "track-neutral"
        )
        display = f"{value:,.2f}".replace(",", " ")
        return (
            f'<td class="track-number {css_class}" data-value="{value:.10f}">'
            f'{html_lib.escape(display)}</td>'
        )

    body_rows: list[str] = []
    excel_rows: list[dict[str, Any]] = []

    for strategy_index, strategy in enumerate(strategies):
        strategy_data = grouped[grouped["Strategy"].eq(strategy)].copy()
        strategy_values = _values(strategy_data)
        group_id = f"track-group-{table_token}-{strategy_index}"

        body_rows.append(
            f'<tr class="track-business-line" data-group="{group_id}">'
            f'<td class="track-label">'
            f'<button class="track-expand" type="button" aria-expanded="false">▶</button>'
            f'<span>{html_lib.escape(strategy)}</span>'
            f'<span class="track-total-tag">Total</span></td>'
            + "".join(_numeric_cell(strategy_values[year]) for year in years)
            + "</tr>"
        )

        excel_rows.append({
            "Row Type": "Business Line Total",
            "Business Line": strategy,
            "Fund": "",
            **{str(year): strategy_values[year] for year in years},
        })

        fund_flows_2026 = (
            filtered[
                filtered["Strategy"].eq(strategy)
                & filtered["Year"].eq(2026)
            ]
            .groupby("Fund")["Net Flows"]
            .sum()
        )
        funds = sorted(
            strategy_data["Fund"].drop_duplicates().tolist(),
            key=lambda fund_name: (
                -float(fund_flows_2026.get(fund_name, 0.0)),
                fund_name.casefold(),
            ),
        )
        for fund in funds:
            fund_values = _values(strategy_data[strategy_data["Fund"].eq(fund)])
            body_rows.append(
                f'<tr class="track-fund-row" data-parent="{group_id}" style="display:none;">'
                f'<td class="track-label track-fund-label">'
                f'<span class="track-branch">└</span>{html_lib.escape(fund)}</td>'
                + "".join(_numeric_cell(fund_values[year]) for year in years)
                + "</tr>"
            )
            excel_rows.append({
                "Row Type": "Fund",
                "Business Line": strategy,
                "Fund": fund,
                **{str(year): fund_values[year] for year in years},
            })

    client_values = _values(grouped)
    body_rows.append(
        '<tr class="track-client-total">'
        f'<td class="track-label">Total Client — {html_lib.escape(client)}</td>'
        + "".join(_numeric_cell(client_values[year]) for year in years)
        + "</tr>"
    )
    excel_rows.append({
        "Row Type": "Client Total",
        "Business Line": "Total Client",
        "Fund": client,
        **{str(year): client_values[year] for year in years},
    })

    excel_b64 = ""
    try:
        buffer = io.BytesIO()
        with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
            pd.DataFrame(excel_rows).to_excel(
                writer,
                index=False,
                sheet_name=metric,
            )
        buffer.seek(0)
        excel_b64 = base64.b64encode(buffer.read()).decode("utf-8")
    except Exception:
        excel_b64 = ""

    safe_client = re.sub(r"[^a-zA-Z0-9]+", "_", client).strip("_")[:35]
    filename = f"track_client_{metric.lower()}_{safe_client}.xlsx"
    subtitle = f"{metric} by Business Line and Fund (M€) — click a Business Line to expand"

    return f"""
<style>
.track-shell {{
  width:100%; position:relative; overflow:hidden;
  background:linear-gradient(180deg,rgba(11,17,30,0.80),rgba(8,13,24,0.72));
  border:1px solid rgba(0,160,227,0.22); border-radius:18px;
  box-shadow:0 18px 46px rgba(0,0,0,0.32),inset 0 1px 0 rgba(255,255,255,0.04);
  color:#F4FAFF; font-family:Inter,"Segoe UI",Arial,sans-serif;
}}
.track-headbar {{
  display:flex; align-items:flex-start; justify-content:space-between;
  gap:12px; padding:12px 14px 8px;
}}
.track-title {{ color:#DDEBFA; font-size:1rem; font-weight:800; }}
.track-subtitle {{ color:rgba(244,250,255,0.58); font-size:0.78rem; margin-top:4px; }}
.track-actions {{ display:flex; gap:6px; }}
.track-action {{
  width:30px; height:30px; border-radius:8px; cursor:pointer;
  border:1px solid rgba(0,160,227,0.34); background:rgba(14,20,34,0.95);
  color:#F4FAFF; font-size:13px; display:inline-flex; align-items:center; justify-content:center;
}}
.track-action:hover {{ background:rgba(0,160,227,0.18); border-color:rgba(0,160,227,0.65); }}
.track-scroll {{ max-height:620px; overflow:auto; scrollbar-width:thin; scrollbar-color:rgba(0,160,227,0.40) transparent; }}
.track-table {{ width:100%; min-width:920px; border-collapse:collapse; table-layout:fixed; }}
.track-table th {{
  position:sticky; top:0; z-index:3; padding:12px 14px;
  background:linear-gradient(180deg,rgba(0,79,159,0.62),rgba(0,50,110,0.56));
  color:#DDEBFA; border-bottom:2px solid rgba(0,160,227,0.45);
  font-size:0.78rem; font-weight:850; text-align:center;
}}
.track-table th:first-child {{ text-align:left; width:40%; z-index:4; left:0; }}
.track-table td {{ padding:11px 14px; border-bottom:1px solid rgba(255,255,255,0.05); font-size:0.86rem; }}
.track-table td:first-child {{ position:sticky; left:0; z-index:1; background:rgba(11,17,30,0.97); }}
.track-label {{ text-align:left; font-weight:700; }}
.track-number {{ text-align:right; font-variant-numeric:tabular-nums; }}
.track-positive {{ color:#33C481; font-weight:800; }}
.track-negative {{ color:#FF6B6B; font-weight:800; }}
.track-neutral {{ color:rgba(244,250,255,0.68); }}
.track-business-line td {{ background:rgba(0,160,227,0.10); font-weight:850; }}
.track-business-line td:first-child {{ background:rgba(0,79,159,0.30); }}
.track-business-line:hover td {{ background:rgba(0,160,227,0.17); }}
.track-business-line {{ cursor:pointer; }}
.track-expand {{
  width:24px; height:24px; margin-right:8px; padding:0; border:0; background:transparent;
  color:#61D5F8; cursor:pointer; font-size:11px; font-weight:900;
}}
.track-total-tag {{
  margin-left:8px; padding:2px 7px; border-radius:999px;
  color:#9BE4FF; background:rgba(0,160,227,0.13); font-size:0.68rem;
}}
.track-fund-row td {{ background:rgba(255,255,255,0.025); }}
.track-fund-row td:first-child {{ background:rgba(20,28,46,0.97); }}
.track-fund-row:hover td {{ background:rgba(0,140,220,0.10); }}
.track-fund-label {{ padding-left:42px !important; font-weight:600; color:#EEF5FF; }}
.track-branch {{ color:rgba(97,213,248,0.58); margin-right:9px; }}
.track-client-total td {{
  background:linear-gradient(90deg,rgba(0,160,227,0.20),rgba(0,79,159,0.13));
  border-top:2px solid rgba(0,160,227,0.42); font-weight:900;
}}
.track-client-total td:first-child {{ background:rgba(0,79,159,0.42); }}
</style>
<div id="{shell_id}" class="track-shell">
  <div class="track-headbar">
    <div>
      <div class="track-title">{html_lib.escape(metric)} Analysis — {html_lib.escape(client)}</div>
      <div class="track-subtitle">{html_lib.escape(subtitle)}</div>
    </div>
    <div class="track-actions">
      <button id="track-xl-{table_token}" class="track-action" title="Download Excel">📥</button>
      <button id="track-fs-{table_token}" class="track-action" title="Fullscreen">⛶</button>
    </div>
  </div>
  <div class="track-scroll">
    <table id="{table_id}" class="track-table">
      <thead><tr><th>Business Line / Fund</th>{''.join(f'<th>{year}</th>' for year in years)}</tr></thead>
      <tbody>{''.join(body_rows)}</tbody>
    </table>
  </div>
</div>
<script>
(function() {{
  var shell = document.getElementById('{shell_id}');
  if (!shell) return;

  function bindExpand(root) {{
    root.querySelectorAll('.track-business-line').forEach(function(row) {{
      row.addEventListener('click', function() {{
        var group = row.getAttribute('data-group');
        var button = row.querySelector('.track-expand');
        var opening = button.getAttribute('aria-expanded') !== 'true';
        button.setAttribute('aria-expanded', opening ? 'true' : 'false');
        button.textContent = opening ? '▼' : '▶';
        root.querySelectorAll('.track-fund-row[data-parent="' + group + '"]').forEach(function(fundRow) {{
          fundRow.style.display = opening ? 'table-row' : 'none';
        }});
      }});
    }});
  }}
  bindExpand(shell);

  var xlButton = document.getElementById('track-xl-{table_token}');
  if (xlButton) xlButton.addEventListener('click', function() {{
    var binary = atob('{excel_b64}');
    var bytes = new Uint8Array(binary.length);
    for (var i=0; i<binary.length; i++) bytes[i] = binary.charCodeAt(i);
    var blob = new Blob([bytes], {{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}});
    var url = URL.createObjectURL(blob);
    var link = document.createElement('a');
    link.href = url; link.download = '{html_lib.escape(filename, quote=True)}';
    document.body.appendChild(link); link.click(); link.remove(); URL.revokeObjectURL(url);
  }});

  var fsButton = document.getElementById('track-fs-{table_token}');
  if (fsButton) fsButton.addEventListener('click', function() {{
    try {{
      var parentDocument = window.parent.document;
      var overlayId = 'track-fs-overlay-{table_token}';
      var existing = parentDocument.getElementById(overlayId);
      if (existing) {{ existing.remove(); parentDocument.body.style.overflow=''; return; }}

      var overlay = parentDocument.createElement('div');
      overlay.id = overlayId;
      overlay.style.cssText = 'position:fixed;inset:0;z-index:999999;background:rgba(3,7,18,0.88);padding:12px;box-sizing:border-box;';

      var copiedStyle = parentDocument.createElement('style');
      var sourceStyle = document.querySelector('style');
      copiedStyle.textContent = sourceStyle ? sourceStyle.textContent : '';
      overlay.appendChild(copiedStyle);

      var clonedShell = parentDocument.importNode(shell, true);
      clonedShell.removeAttribute('id');
      clonedShell.style.width = '100%';
      clonedShell.style.height = '100%';
      clonedShell.style.display = 'flex';
      clonedShell.style.flexDirection = 'column';
      clonedShell.style.background = 'linear-gradient(180deg,rgba(11,17,30,0.98),rgba(8,13,24,0.96))';

      var clonedScroll = clonedShell.querySelector('.track-scroll');
      if (clonedScroll) {{
        clonedScroll.style.maxHeight = 'none';
        clonedScroll.style.flex = '1 1 auto';
        clonedScroll.style.minHeight = '0';
      }}

      var clonedFullscreenButton = clonedShell.querySelector('#track-fs-{table_token}');
      function closeOverlay() {{
        overlay.remove();
        parentDocument.body.style.overflow = '';
      }}
      if (clonedFullscreenButton) {{
        clonedFullscreenButton.removeAttribute('id');
        clonedFullscreenButton.title = 'Close fullscreen';
        clonedFullscreenButton.textContent = '×';
        clonedFullscreenButton.addEventListener('click', closeOverlay);
      }}

      var clonedExcelButton = clonedShell.querySelector('#track-xl-{table_token}');
      if (clonedExcelButton) {{
        clonedExcelButton.removeAttribute('id');
        clonedExcelButton.addEventListener('click', function() {{
          var binary = atob('{excel_b64}');
          var bytes = new Uint8Array(binary.length);
          for (var i=0; i<binary.length; i++) bytes[i] = binary.charCodeAt(i);
          var blob = new Blob([bytes], {{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}});
          var url = URL.createObjectURL(blob);
          var link = parentDocument.createElement('a');
          link.href = url; link.download = '{html_lib.escape(filename, quote=True)}';
          parentDocument.body.appendChild(link); link.click(); link.remove(); URL.revokeObjectURL(url);
        }});
      }}

      overlay.appendChild(clonedShell);
      parentDocument.body.appendChild(overlay);
      parentDocument.body.style.overflow = 'hidden';
      bindExpand(clonedShell);
      overlay.addEventListener('click', function(event) {{ if (event.target === overlay) closeOverlay(); }});
    }} catch(error) {{ console.warn('Track Client fullscreen error:', error); }}
  }});
}})();
</script>
"""


def render_track_clients_tab() -> None:
    """Affiche l'analyse consolidée d'un client pour les administrateurs."""
    if not OVERVIEW_FILE.exists():
        st.error(f"Fichier introuvable : {OVERVIEW_FILE}")
        return

    st.markdown(
        "<div class='section-title'>Track Client Analysis</div>",
        unsafe_allow_html=True,
    )

    try:
        client_analysis_df = load_client_analysis(
            str(OVERVIEW_FILE),
            _mtime(OVERVIEW_FILE),
        )
    except Exception as exc:
        st.warning(
            "Impossible de charger la feuille "
            f"'Client Analysis' : {exc}"
        )
        return

    if client_analysis_df.empty:
        st.info(
            "Aucune donnée disponible dans la feuille "
            "'Client Analysis'."
        )
        return

    available_clients = sorted(
        client_analysis_df["Client"]
        .dropna()
        .astype(str)
        .str.strip()
        .loc[lambda values: values.ne("")]
        .drop_duplicates()
        .tolist(),
        key=str.casefold,
    )

    if not available_clients:
        st.info("Aucun client disponible pour Track Client Analysis.")
        return

    current_client = st.session_state.get(
        "track_clients_client_sel",
        available_clients[0],
    )
    if current_client not in available_clients:
        current_client = available_clients[0]

    selected_client = st.selectbox(
        "Search and select a client",
        options=available_clients,
        index=available_clients.index(current_client),
        key="track_clients_client_sel",
    )

    chart_breakdown = st.radio(
        "Chart breakdown",
        options=["Flows by Fund", "Flows by Strategy"],
        index=0,
        horizontal=True,
        key="track_clients_chart_breakdown",
    )

    chart_source_df = client_analysis_df.copy()
    if chart_breakdown == "Flows by Strategy":
        chart_source_df["Fund"] = chart_source_df["Strategy"]

    track_chart_html = _build_track_client_analysis_svg(
        chart_source_df,
        client=selected_client,
    )

    components.html(
        track_chart_html,
        height=720,
        scrolling=False,
    )

    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    metric = st.radio(
        "Table metric",
        options=["Flows", "AUM"],
        index=0,
        horizontal=True,
        key="track_clients_table_metric",
    )

    hierarchy_html = _build_track_client_hierarchy_table(
        client_analysis_df,
        client=selected_client,
        metric=metric,
    )

    components.html(
        hierarchy_html,
        height=760,
        scrolling=False,
    )


def _return_to_dashboard_home() -> None:
    """
    Retourne vers la page Home du dashboard principal.
    """
    st.session_state["_current_tab"] = "Home"
    st.session_state["_nav_transition"] = False

    try:
        st.query_params["tab"] = "Home"
    except Exception:
        try:
            st.experimental_set_query_params(tab="Home")
        except Exception:
            pass

def render_login_page() -> None:
    with st.container(
        key="cube_login_home_container"
    ):
        st.button(
            "← Back to Home",
            key="cube_login_home_button",
            use_container_width=True,
            on_click=_return_to_dashboard_home,
        )
    st.markdown(
        f"""
<style>
/* Cacher sidebar sur la page de login */
section[data-testid="stSidebar"] {{ display: none !important; }}

/* Centrer verticalement tout le contenu */
.block-container {{
    display: flex !important;
    align-items: center !important;
    justify-content: center !important;
    min-height: 100vh !important;
    padding-top: 0 !important;
    padding-bottom: 0 !important;
}}

/* Style du champ mot de passe */
div[data-testid="stTextInput"] input {{
    background: rgba(14,20,34,0.96) !important;
    color: #F4FAFF !important;
    border: 1px solid rgba(0,160,227,0.35) !important;
    border-radius: 12px !important;
    font-size: 1rem !important;
    padding: 0.75rem 1rem !important;
}}
div[data-testid="stTextInput"] input::placeholder {{
    color: rgba(244,250,255,0.40) !important;
}}
div[data-testid="stTextInput"] label {{
    color: rgba(244,250,255,0.72) !important;
    font-size: 0.85rem !important;
    font-weight: 700 !important;
}}
/* Icône œil */
div[data-testid="stTextInput"] button {{
    color: rgba(244,250,255,0.60) !important;
    background: transparent !important;
    border: none !important;
}}

/* Bouton connexion */
/* Bouton Connexion — sélecteurs maximaux pour forcer l'override */
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button,
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button:focus,
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button:active {{
    background: linear-gradient(135deg, #00A0E3, #004F9F) !important;
    background-color: #00A0E3 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
    border: 1px solid rgba(0,160,227,0.55) !important;
    border-radius: 12px !important;
    font-weight: 800 !important;
    font-size: 1rem !important;
    padding: 0.7rem 1rem !important;
    width: 100% !important;
    margin-top: 0.5rem !important;
    box-shadow: 0 12px 28px rgba(0,160,227,0.25) !important;
    transition: all 0.18s ease !important;
    cursor: pointer !important;
}}
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button:hover {{
    background: linear-gradient(135deg, #38C2FF, #00A0E3) !important;
    background-color: #38C2FF !important;
    box-shadow: 0 14px 34px rgba(0,160,227,0.35) !important;
    transform: translateY(-1px);
}}
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button p,
div[data-testid="stForm"] div[data-testid="stFormSubmitButton"] button span {{
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}}


/* Masquer le label "Mot de passe" natif Streamlit si on utilise le nôtre */
div[data-testid="stForm"] {{
    background: transparent !important;
    border: none !important;
    padding: 0 !important;
}}

/* Cadenas de connexion — compact, bleu néon, style dashboard */
.cube-login-lock-icon {{
  position: relative;
  width: 48px;
  height: 48px;
  margin: 0 auto 0.75rem;
  display: flex;
  align-items: center;
  justify-content: center;
  color: #61D5F8;
  border: 1px solid rgba(56,194,255,0.62);
  border-radius: 14px;
  background:
    radial-gradient(
      circle at 50% 18%,
      rgba(56,194,255,0.22),
      transparent 52%
    ),
    linear-gradient(
      180deg,
      rgba(0,160,227,0.16),
      rgba(0,79,159,0.08)
    );
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 0 12px rgba(0,160,227,0.24),
    0 0 26px rgba(0,160,227,0.12),
    inset 0 1px 0 rgba(255,255,255,0.09);
  isolation: isolate;
}}

.cube-login-lock-icon::before {{
  content: "";
  position: absolute;
  inset: -5px;
  z-index: -1;
  border-radius: 18px;
  background:
    radial-gradient(
      circle,
      rgba(0,182,237,0.16) 0%,
      rgba(0,160,227,0.06) 42%,
      transparent 72%
    );
  filter: blur(5px);
  pointer-events: none;
}}

.cube-login-lock-icon::after {{
  content: "";
  position: absolute;
  inset: 3px;
  border-radius: 10px;
  border: 1px solid rgba(255,255,255,0.035);
  pointer-events: none;
}}

.cube-login-lock-svg {{
  position: relative;
  z-index: 1;
  width: 23px;
  height: 23px;
  color: #61D5F8;
  filter:
    drop-shadow(0 0 3px rgba(97,213,248,0.82))
    drop-shadow(0 0 7px rgba(0,160,227,0.44));
}}

/* ============================================================
   BACK TO HOME — bouton fixe, style Suggest an improvement
   ============================================================ */

.st-key-cube_login_home_container {{
  position: fixed !important;
  top: 1rem !important;
  left: 1rem !important;
  z-index: 2147483646 !important;
  width: auto !important;
  min-width: 150px !important;
}}

.st-key-cube_login_home_container
[data-testid="stVerticalBlock"] {{
  gap: 0 !important;
}}

.st-key-cube_login_home_container
div[data-testid="stButton"] {{
  width: auto !important;
}}

.st-key-cube_login_home_container
div[data-testid="stButton"] > button,
.st-key-cube_login_home_container
.stButton > button {{
  width: auto !important;
  min-width: 150px !important;
  min-height: 38px !important;
  padding: 0.42rem 0.88rem !important;

  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;

  border: 1px solid rgba(56,194,255,0.68) !important;
  border-radius: 999px !important;

  background:
    linear-gradient(
      180deg,
      rgba(0,160,227,0.15),
      rgba(0,79,159,0.10)
    ) !important;

  box-shadow:
    0 0 0 1px rgba(0,160,227,0.07),
    0 0 18px rgba(0,160,227,0.13),
    inset 0 1px 0 rgba(255,255,255,0.08) !important;

  font-size: 0.76rem !important;
  font-weight: 800 !important;

  transition:
    transform 0.18s ease,
    border-color 0.18s ease,
    background 0.18s ease,
    box-shadow 0.18s ease !important;
}}

.st-key-cube_login_home_container
div[data-testid="stButton"] > button *,
.st-key-cube_login_home_container
.stButton > button * {{
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}}

.st-key-cube_login_home_container
div[data-testid="stButton"] > button:hover,
.st-key-cube_login_home_container
.stButton > button:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  border-color: #38C2FF !important;

  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,0.28),
      rgba(0,79,159,0.20)
    ) !important;

  box-shadow:
    0 0 0 1px rgba(56,194,255,0.13),
    0 0 24px rgba(0,160,227,0.22),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;

  transform: translateY(-1px);
}}

.st-key-cube_login_home_container
div[data-testid="stButton"] > button:hover *,
.st-key-cube_login_home_container
.stButton > button:hover * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

/* ============================================================
   PASSWORD INPUT — contour blanc + œil visible
   ============================================================ */

/* Conteneur complet : champ + bouton œil */
div[data-testid="stTextInput"]
div[data-baseweb="input"],
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] {{
  width: 100% !important;
  min-height: 48px !important;
  overflow: hidden !important;

  border: 1.5px solid rgba(255,255,255,0.92) !important;
  border-radius: 12px !important;

  background: rgba(14,20,34,0.98) !important;
  background-color: rgba(14,20,34,0.98) !important;

  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 10px 26px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}}

/* Supprime le fond blanc des wrappers internes */
div[data-testid="stTextInput"]
div[data-baseweb="input"] > div,
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] > div,
div[data-testid="stTextInput"]
div[data-baseweb="input"] [data-baseweb="base-input"],
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] [data-baseweb="base-input"] {{
  background: transparent !important;
  background-color: transparent !important;
}}

/* Champ texte */
div[data-testid="stTextInput"] input {{
  min-height: 46px !important;
  padding: 0 0.95rem !important;

  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #61D5F8 !important;

  border: 0 !important;
  outline: 0 !important;

  background: transparent !important;
  background-color: transparent !important;

  box-shadow: none !important;

  font-size: 0.94rem !important;
  font-weight: 650 !important;
}}

div[data-testid="stTextInput"] input::placeholder {{
  color: rgba(244,250,255,0.48) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.48) !important;
  opacity: 1 !important;
}}

/* Wrapper situé à droite autour de l'œil */
div[data-testid="stTextInput"]
div[data-baseweb="input"] > div:last-child,
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] > div:last-child {{
  min-width: 48px !important;
  background: rgba(255,255,255,0.035) !important;
  background-color: rgba(255,255,255,0.035) !important;
  border-left: 1px solid rgba(255,255,255,0.10) !important;
}}

/* Bouton œil */
div[data-testid="stTextInput"] button {{
  width: 46px !important;
  height: 46px !important;
  min-width: 46px !important;
  min-height: 46px !important;
  padding: 0 !important;

  display: inline-flex !important;
  align-items: center !important;
  justify-content: center !important;

  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  border: 0 !important;
  outline: 0 !important;

  background: transparent !important;
  background-color: transparent !important;

  box-shadow: none !important;

  opacity: 1 !important;
  visibility: visible !important;
  cursor: pointer !important;
}}

/* Icône œil Streamlit */
div[data-testid="stTextInput"] button svg,
div[data-testid="stTextInput"] button svg *,
div[data-testid="stTextInput"] button [data-testid="stIconMaterial"],
div[data-testid="stTextInput"] button span {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  fill: none !important;
  stroke: #FFFFFF !important;

  opacity: 1 !important;
  visibility: visible !important;
}}

/*
Certaines versions de Streamlit utilisent une icône Material sous forme
de texte plutôt qu'un SVG.
*/
div[data-testid="stTextInput"] button [data-testid="stIconMaterial"] {{
  font-size: 1.15rem !important;
  line-height: 1 !important;
  font-variation-settings:
    "FILL" 0,
    "wght" 500,
    "GRAD" 0,
    "opsz" 24 !important;
}}

/* Survol du bouton œil */
div[data-testid="stTextInput"] button:hover {{
  color: #61D5F8 !important;
  -webkit-text-fill-color: #61D5F8 !important;
  background: rgba(0,160,227,0.13) !important;
  background-color: rgba(0,160,227,0.13) !important;
}}

div[data-testid="stTextInput"] button:hover svg,
div[data-testid="stTextInput"] button:hover svg * {{
  stroke: #61D5F8 !important;
}}

/* Focus du champ complet */
div[data-testid="stTextInput"]
div[data-baseweb="input"]:focus-within,
div[data-testid="stTextInput"]
div[data-baseweb="base-input"]:focus-within {{
  border-color: #FFFFFF !important;

  box-shadow:
    0 0 0 3px rgba(0,160,227,0.14),
    0 0 22px rgba(0,160,227,0.13),
    0 12px 30px rgba(0,0,0,0.28) !important;
}}

/* Fallback : recrée un œil si l'icône Streamlit n'est pas visible */
div[data-testid="stTextInput"] button::before {{
  content: "";
  width: 17px;
  height: 11px;
  display: block;

  border: 1.8px solid #FFFFFF;
  border-radius: 50% / 60%;

  transform: rotate(0deg);
}}

div[data-testid="stTextInput"] button::after {{
  content: "";
  position: absolute;

  width: 4px;
  height: 4px;

  border-radius: 50%;
  background: #FFFFFF;
}}

div[data-testid="stTextInput"] button svg,
div[data-testid="stTextInput"] button [data-testid="stIconMaterial"] {{
  display: none !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )

    # Colonnes pour centrer horizontalement
    _, col, _ = st.columns([1, 1.4, 1])

    with col:
        st.markdown(
            f"""
<style>
div[data-testid="stTextInput"] input {{
    background: rgba(14,20,34,0.96) !important;
    color: #F4FAFF !important;
    -webkit-text-fill-color: #F4FAFF !important;
    border: 1px solid rgba(0,160,227,0.35) !important;
    border-radius: 12px !important;
    font-size: 1rem !important;
}}
div[data-testid="stTextInput"] input::placeholder {{
    color: rgba(244,250,255,0.40) !important;
}}
div[data-testid="stTextInput"] button {{
    color: rgba(244,250,255,0.60) !important;
    background: transparent !important;
    border: none !important;
}}
div[data-testid="stTextInput"] label {{
    color: rgba(244,250,255,0.72) !important;
    font-size: 0.85rem !important;
    font-weight: 700 !important;
}}

/* ── Bouton Connexion ── */
div[data-testid="stButton"] > button {{
    background: linear-gradient(135deg, #00A0E3 0%, #004F9F 100%) !important;
    background-color: #00A0E3 !important;
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
    border: 1px solid rgba(0,160,227,0.55) !important;
    border-radius: 12px !important;
    font-weight: 800 !important;
    font-size: 1rem !important;
    height: 3rem !important;
    width: 100% !important;
    margin-top: 0.4rem !important;
    box-shadow: 0 12px 28px rgba(0,160,227,0.25) !important;
    transition: all 0.18s ease !important;
    cursor: pointer !important;
}}
div[data-testid="stButton"] > button:hover {{
    background: linear-gradient(135deg, #38C2FF 0%, #00A0E3 100%) !important;
    background-color: #38C2FF !important;
    box-shadow: 0 14px 34px rgba(0,160,227,0.35) !important;
    transform: translateY(-1px);
}}
div[data-testid="stButton"] > button p,
div[data-testid="stButton"] > button span {{
    color: #FFFFFF !important;
    -webkit-text-fill-color: #FFFFFF !important;
}}
</style>
""",
            unsafe_allow_html=True,
        )

        st.markdown(
            f"""
<div style="
  background: linear-gradient(180deg, rgba(18,25,40,0.96), rgba(10,15,26,0.92));
  border: 1px solid rgba(0,160,227,0.28);
  border-radius: 24px;
  padding: 2.5rem 2rem 2rem 2rem;
  box-shadow: 0 24px 70px rgba(0,0,0,0.50), inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
  text-align: center;
  margin-bottom: 1.5rem;
">
  {_login_lock_icon_html()}
  <div style="
    font-size: 1.9rem;
    font-weight: 900;
    color: #F4FAFF;
    letter-spacing: -0.04em;
    margin-bottom: 0.4rem;
  ">Dashboard Access</div>
  <div style="
    font-size: 0.92rem;
    color: rgba(244,250,255,0.58);
  ">Alpha Fixed Income Platform</div>
</div>
""",
            unsafe_allow_html=True,
        )



        pwd = st.text_input(
            "Mot de passe",
            type="password",
            placeholder="Enter your password",
            label_visibility="collapsed",
            key="login_pwd_input",
        )

        clicked = st.button(
            "Connect",
            use_container_width=True,
            key="login_btn",
        )

        if clicked:
            if not OVERVIEW_FILE.exists():
                st.error("Fichier source introuvable.")
            else:
                access_matrix = load_access_matrix(str(OVERVIEW_FILE), _mtime(OVERVIEW_FILE))
                password_map  = _build_password_map()
                info          = _check_password(pwd, password_map, access_matrix)

                if info is None:
                    st.error("Mot de passe incorrect.")
                else:
                    st.session_state["_auth_info"]  = info
                    st.session_state["_auth_ok"]    = True
                    st.session_state["_auth_level"] = info["level"]
                    st.rerun()





def main() -> None:
    _apply_dark_glass_css()

    # ── Auth ──────────────────────────────────────────────────────
    if not st.session_state.get("_auth_ok", False):
        render_login_page()
        return

    auth = st.session_state.get("_auth_info", {})
    auth_level      = auth.get("level",      "admin")
    auth_groups     = auth.get("groups",     list(GROUPS_MAP.keys()))
    auth_strategies = auth.get("strategies", STRATEGIES_ALL)
    auth_funds      = auth.get("funds",      [])   # [] = tous

    # Bouton déconnexion
    st.sidebar.markdown(
        '<div class="cube-logout-anchor"></div>',
        unsafe_allow_html=True,
    )
    if st.sidebar.button(
        "Disconnect",
        key="logout_btn",
        use_container_width=True,
    ):
        for k in ["_auth_ok","_auth_info","_auth_level"]:
            st.session_state.pop(k, None)
        st.rerun()


    # ── Sélecteur d'onglet dans la sidebar ────────────────────────
    tab_options = ["Overview"]
    if auth_level == "admin":
        tab_options.append("Track Clients")
    tab_options.extend(["Desk Flows", "Strategy Flows"])

    if (
        "_cube_tab_sel" not in st.session_state
        or st.session_state["_cube_tab_sel"] not in tab_options
    ):
        st.session_state["_cube_tab_sel"] = "Overview"

    active = st.sidebar.radio(
        "Section",
        options=tab_options,
        key="_cube_tab_sel",
        label_visibility="visible",
    )

    st.sidebar.divider()

    # ── Widgets sidebar conditionnels ─────────────────────────────
    if active == "Overview":
        if auth_level == "admin":
            allowed_groups = list(GROUPS_MAP.keys())
        elif auth_level == "strategy" and not auth.get("groups"):
            # Green Bond Strategy : pas de groupe parent → seulement "All"
            allowed_groups = []
        else:
            allowed_groups = auth_groups
        group_options = ["All"] + allowed_groups

        st.sidebar.selectbox(
            "Strategy group",
            options=group_options,
            index=0,
            key="overview_group_sel",
        )

        st.sidebar.divider()
        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-bottom:6px;'>Period</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.radio(
            "",
            options=["YTD", "MTD", "WTD"],
            index=0,
            horizontal=False,
            key="overview_period",
            label_visibility="collapsed",
        )
        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-top:14px;margin-bottom:6px;'>Tables</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.toggle("Show tables", value=False, key="overview_show_tables")
        st.sidebar.button(
            "Export graphs report (Excel)",
            use_container_width=True,
            key="overview_export_excel",
            on_click=_request_cube_excel_export,
        )



    elif active == "Track Clients" and auth_level == "admin":
        pass

    elif active == "Strategy Flows":
        # Charger la liste des fonds disponibles
        try:
            _data_sf = load_flows_data(FLOWS_FILE)
            _base_sf = SHEETS_CLIENT.get("YTD", "YTD1")
            _all_funds_sf_raw = sorted(set(
                _data_sf[_base_sf]["Compartment Name"].dropna().unique()
            )) if _base_sf in _data_sf else []

            # Filtrer selon l'accès
            if auth_level != "admin" and auth_funds:
                _all_funds_sf = [f for f in _all_funds_sf_raw if f in auth_funds]
            else:
                _all_funds_sf = _all_funds_sf_raw

        except Exception:
            _all_funds_sf = []

        if _all_funds_sf:
            _default_fund = "AMUNDI FUNDS EURO AGGREGATE BOND"
            _default_idx = _all_funds_sf.index(_default_fund) if _default_fund in _all_funds_sf else 0
            st.sidebar.selectbox(
                "Select fund",
                options=_all_funds_sf,
                index=_default_idx,
                key="flows_fund_sel",
            )

        st.sidebar.divider()
        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-bottom:6px;'>Period</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.radio(
            "",
            options=["YTD", "MTD", "WTD"],
            index=0,
            horizontal=True,
            key="flows_period_sel",
            label_visibility="collapsed",
        )
        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-top:14px;margin-bottom:6px;'>Tables</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.toggle("Show tables", value=False, key="flows_show_tables")
        st.sidebar.button(
            "Export graphs report (Excel)",
            use_container_width=True,
            key="flows_export_excel",
            on_click=_request_cube_excel_export,
        )

    elif active == "Desk Flows":

        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-bottom:6px;'>Strategy</div>",
            unsafe_allow_html=True,
        )
        allowed_strats = auth_strategies if auth_level != "admin" else STRATEGIES_ALL
        st.sidebar.selectbox(
            "",
            options=allowed_strats,
            index=0,
            key="sfa_strategy",
            label_visibility="collapsed",
        )

        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-top:10px;margin-bottom:6px;'>Period</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.radio(
            "",
            options=["YTD", "MTD", "WTD"],
            index=0,
            horizontal=True,
            key="sfa_period",
            label_visibility="collapsed",
        )
        st.sidebar.markdown(
            "<div style='font-size:0.85rem;font-weight:800;color:#DDF7FF;"
            "margin-top:14px;margin-bottom:6px;'>Tables</div>",
            unsafe_allow_html=True,
        )
        st.sidebar.toggle("Show tables", value=False, key="sfa_show_tables")
        st.sidebar.button(
            "Export graphs report (Excel)",
            use_container_width=True,
            key="sfa_export_excel",
            on_click=_request_cube_excel_export,
        )

    # ── Contenu principal ─────────────────────────────────────────
    if st.session_state.pop(
        "_cube_excel_export_requested",
        False,
    ):
        try:
            report_bytes = _build_cube_report_excel(
                active,
                auth,
            )
            st.download_button(
                "Download Excel report",
                data=report_bytes,
                file_name=(
                    "cube_report_"
                    f"{datetime.date.today():%Y%m%d}.xlsx"
                ),
                mime=(
                    "application/vnd.openxmlformats-officedocument."
                    "spreadsheetml.sheet"
                ),
                key="cube_excel_report_download",
                type="primary",
                use_container_width=True,
            )
        except Exception as exc:
            st.error("Unable to build the Excel graphs report.")
            st.exception(exc)

    if active == "Overview":
        render_overview_tab(auth=auth)

    elif active == "Track Clients" and auth_level == "admin":
        render_track_clients_tab()
    elif active == "Desk Flows":
        render_strategy_flows_analysis_tab_no_sidebar()
    elif active == "Strategy Flows":
        render_flows_tab()


main()

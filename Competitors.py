# file: Competitors.py
from __future__ import annotations

from datetime import datetime
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import html as html_lib
import json
import os
import re
import zipfile

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components


# =============================================================================
# CONFIGURATION
# =============================================================================

SHEET_NAME = "Amundi Alpha FI vs Key Peer"

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

DEFAULT_DIR = (
    PROJECT_DIR
    / "Business Intelligence"
    / "2026"
)

try:
    _secrets_comp_dir = st.secrets.get("COMPETITORS_DIR")  # type: ignore[attr-defined]
except Exception:
    _secrets_comp_dir = None

DATA_DIR = Path(
    os.environ.get(
        "COMPETITORS_DIR",
        _secrets_comp_dir or DEFAULT_DIR,
    )
)

DEFAULT_FOCUS_ISIN = "LU0616240585"

OUR_ISINS = [
    "LU0319687637",
    "LU0616240585",
    "FR0010032573",
    "LU0518422273",
    "LU0119131489",
    "LU0119099496",
    "LU0319688445",
    "LU1883334515",
    "LU1328848970",
    "LU0119109980",
    "LU1706854400",
    "LU1190418134",
    "FR0013188737",
    "FR0013531241",
    "FR001400SFM5",
    "LU0945150927",
    "FR0010035162",
    "FR0013053451",
    "FR0010319996",
    "LU1894678348",
    "LU0442406616",
    "LU0907912736",
    "LU1882453662",
    "IE00BGMHJD69",
    "LU1882464511",
    "LU2138388066",
    "LU1882461251",
    "LU1161085698",
    "LU0755947636",
]

OUR_ISINS_SET = set(OUR_ISINS)

XLSB_USECOLS_IDX = [
    0,
    2,
    6,
    7,
    9,
    11,
    15,
    16,
    17,
    18,
    20,
    21,
    22,
    23,
    25,
    26,
    27,
    28,
    29,
    30,
    31,
    32,
]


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
}


# =============================================================================
# COLUMNS
# =============================================================================

@dataclass(frozen=True)
class CompetitorsColumns:
    isin: str = "ISIN"
    name: str = "Fund Name"
    ccy: str = "Currency"
    aum_meur: str = "AuM (M€)"
    rating_ms: str = "Morningstar Rating"
    sus_rating: str = "Sustainability Rating"
    mgmt_fees: str = "Management Fees"
    nf_3m: str = "Net Flows 3M"
    nf_ytd: str = "Net Flows YTD"
    nf_1y: str = "Net Flows 1Y"
    perf_ytd: str = "Perf YTD"
    perf_1y: str = "Perf 1Y"
    perf_3y: str = "Perf 3Y"
    perf_5y: str = "Perf 5Y"
    rank_ytd: str = "MS %Rank YTD"
    qtl_ytd: str = "MS Qtl YTD"
    rank_1y: str = "MS %Rank 1Y"
    qtl_1y: str = "MS Qtl 1Y"
    rank_3y: str = "MS %Rank 3Y"
    qtl_3y: str = "MS Qtl 3Y"
    rank_5y: str = "MS %Rank 5Y"
    qtl_5y: str = "MS Qtl 5Y"


C = CompetitorsColumns()


# =============================================================================
# GENERIC HELPERS
# =============================================================================

def _normalize_code(value: Any) -> str:
    return (
        str(value)
        .replace("\xa0", " ")
        .strip()
        .upper()
    )


def _clean_text(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    text = (
        str(value)
        .replace("\xa0", " ")
        .strip()
    )

    if text.casefold() in {"", "nan", "none", "nat"}:
        return ""

    return re.sub(r"\s+", " ", text)


def _to_num(value: Any) -> float:
    if value is None:
        return np.nan

    try:
        if pd.isna(value):
            return np.nan
    except (TypeError, ValueError):
        pass

    if isinstance(value, (int, float, np.integer, np.floating)):
        return float(value)

    text = _clean_text(value)
    text = re.sub(r"[^\d\-\.,]", "", text)
    text = text.replace(",", "")

    return float(
        pd.to_numeric(
            text,
            errors="coerce",
        )
    )


def _scale_pct_series_if_needed(series: pd.Series) -> pd.Series:
    values = pd.to_numeric(series, errors="coerce")
    maximum = values.dropna().abs().max()

    if pd.notna(maximum) and 1.5 < maximum <= 1000:
        return values / 100.0

    return values


def _format_number(value: Any, decimals: int = 2) -> str:
    try:
        if value is None or pd.isna(value):
            return "—"
        return f"{float(value):,.{decimals}f}".replace(",", " ")
    except Exception:
        return _clean_text(value) or "—"


def _format_percent(value: Any) -> str:
    try:
        if value is None or pd.isna(value):
            return "—"
        return f"{float(value):.2%}"
    except Exception:
        return _clean_text(value) or "—"


def _format_rank(value: Any) -> str:
    try:
        if value is None or pd.isna(value):
            return "—"
        return f"{float(value):.0f}"
    except Exception:
        return _clean_text(value) or "—"


def _rank_color(value: Any) -> str:
    """
    Morningstar %Rank:
    - Q1: 0-25  -> vert
    - Q2: 25-50 -> vert clair / jaune
    - Q3: 50-75 -> orange
    - Q4: 75-100 -> rouge
    """
    try:
        rank = float(value)
    except (TypeError, ValueError):
        return "#F4FAFF"

    if not np.isfinite(rank):
        return "#F4FAFF"

    if rank <= 25:
        return "#33C481"

    if rank <= 50:
        return "#97BF0D"

    if rank <= 75:
        return "#F59E0B"

    return "#FF6B6B"


def _safe_filename(value: str) -> str:
    filename = re.sub(
        r"[^a-zA-Z0-9_-]+",
        "_",
        str(value or "competitors"),
    ).strip("_")

    return filename[:80] or "competitors"


# =============================================================================
# FILE DISCOVERY
# =============================================================================

def _parse_yyyymm_from_filename(
    path: Path,
) -> tuple[int, int] | None:
    match = re.search(
        r"(?:$|\b)(\d{4})\s+(\d{2})(?:$|\b)\s*$",
        path.stem,
    )

    if not match:
        return None

    year = int(match.group(1))
    month = int(match.group(2))

    if 1900 <= year <= 2100 and 1 <= month <= 12:
        return year, month

    return None


def _data_period_label(path: Path) -> str:
    parsed = _parse_yyyymm_from_filename(path)

    if parsed is None:
        return "Data period unavailable"

    year, month = parsed
    period_end = pd.Timestamp(year=year, month=month, day=1) + pd.offsets.MonthEnd(1)
    following_month_end = period_end + pd.offsets.MonthEnd(1)

    return f"Performance data as of {following_month_end:%B %Y}"


def _is_valid_xlsb_zip(path: Path) -> bool:
    try:
        if not path.exists() or not path.is_file():
            return False

        if path.name.startswith("~$"):
            return False

        if path.stat().st_size < 50_000:
            return False

        with zipfile.ZipFile(path, "r") as archive:
            archive.namelist()

        return True

    except Exception:
        return False


def find_latest_xlsb(data_dir: Path) -> Path:
    if not data_dir.exists():
        raise FileNotFoundError(
            f"Folder not found: {data_dir}"
        )

    files = [
        path
        for path in data_dir.glob("*.xlsb")
        if path.is_file()
        and not path.name.startswith("~$")
    ]

    if not files:
        raise FileNotFoundError(
            f"No .xlsb files found in: {data_dir}"
        )

    scored: list[
        tuple[tuple[int, int] | None, float, Path]
    ] = []

    for path in files:
        try:
            if path.stat().st_size < 50_000:
                continue
            modified_time = path.stat().st_mtime
        except OSError:
            modified_time = 0.0

        scored.append(
            (
                _parse_yyyymm_from_filename(path),
                modified_time,
                path,
            )
        )

    if not scored:
        raise FileNotFoundError(
            f"No usable .xlsb files found in: {data_dir}"
        )

    def sort_key(
        item: tuple[
            tuple[int, int] | None,
            float,
            Path,
        ],
    ) -> tuple[int, int, float]:
        file_date, modified_time, _ = item

        if file_date is None:
            return -1, -1, modified_time

        return (
            file_date[0],
            file_date[1],
            modified_time,
        )

    scored.sort(
        key=sort_key,
        reverse=True,
    )

    for _, _, path in scored:
        if _is_valid_xlsb_zip(path):
            return path

    raise FileNotFoundError(
        f"No valid .xlsb file found in: {data_dir}. "
        "Possible causes: temporary files, corrupted files "
        "or incomplete network copies."
    )


# =============================================================================
# DATA LOADING
# =============================================================================

@st.cache_data(
    show_spinner=False,
)
def load_competitors_xlsb(
    path: str,
) -> pd.DataFrame:
    source_path = Path(path)

    if not source_path.exists():
        raise FileNotFoundError(str(source_path))

    try:
        raw = pd.read_excel(
            source_path,
            sheet_name=SHEET_NAME,
            engine="pyxlsb",
            usecols=XLSB_USECOLS_IDX,
        )
    except ImportError as exc:
        raise ImportError(
            "Missing dependency: pip install pyxlsb"
        ) from exc
    except zipfile.BadZipFile as exc:
        raise zipfile.BadZipFile(
            f"Invalid .xlsb file: {source_path}"
        ) from exc

    if raw.shape[1] < len(XLSB_USECOLS_IDX):
        raise ValueError(
            "Unexpected number of columns: "
            f"{raw.shape[1]} instead of "
            f"{len(XLSB_USECOLS_IDX)}."
        )

    data = pd.DataFrame(
        {
            C.isin: raw.iloc[:, 0],
            C.name: raw.iloc[:, 1],
            C.ccy: raw.iloc[:, 2],
            C.aum_meur: raw.iloc[:, 3],
            C.rating_ms: raw.iloc[:, 4],
            C.sus_rating: raw.iloc[:, 5],
            C.mgmt_fees: raw.iloc[:, 6],
            C.nf_3m: raw.iloc[:, 7],
            C.nf_ytd: raw.iloc[:, 8],
            C.nf_1y: raw.iloc[:, 9],
            C.perf_ytd: raw.iloc[:, 10],
            C.perf_1y: raw.iloc[:, 11],
            C.perf_3y: raw.iloc[:, 12],
            C.perf_5y: raw.iloc[:, 13],
            C.rank_ytd: raw.iloc[:, 14],
            C.qtl_ytd: raw.iloc[:, 15],
            C.rank_1y: raw.iloc[:, 16],
            C.qtl_1y: raw.iloc[:, 17],
            C.rank_3y: raw.iloc[:, 18],
            C.qtl_3y: raw.iloc[:, 19],
            C.rank_5y: raw.iloc[:, 20],
            C.qtl_5y: raw.iloc[:, 21],
        }
    )

    for column in [C.isin, C.name, C.ccy]:
        data[column] = (
            data[column]
            .map(_clean_text)
        )

    data[C.isin] = data[C.isin].str.upper()

    data[C.rating_ms] = (
        data[C.rating_ms]
        .map(_clean_text)
        .str.replace("«", "✮", regex=False)
    )

    data[C.sus_rating] = (
        data[C.sus_rating]
        .map(_clean_text)
        .str.replace("ü", "🌍", regex=False)
    )

    numeric_columns = [
        C.aum_meur,
        C.nf_3m,
        C.nf_ytd,
        C.nf_1y,
        C.rank_ytd,
        C.qtl_ytd,
        C.rank_1y,
        C.qtl_1y,
        C.rank_3y,
        C.qtl_3y,
        C.rank_5y,
        C.qtl_5y,
    ]

    for column in numeric_columns:
        data[column] = data[column].map(_to_num)

    data[C.mgmt_fees] = (
        pd.to_numeric(
            data[C.mgmt_fees],
            errors="coerce",
        )
        / 100.0
    )

    for column in [
        C.perf_ytd,
        C.perf_1y,
        C.perf_3y,
        C.perf_5y,
    ]:
        data[column] = _scale_pct_series_if_needed(
            data[column]
        )

    data = data[
        data[C.name].str.len().gt(0)
        | data[C.isin].str.len().gt(0)
    ].copy()

    return data.reset_index(drop=True)


def _empty_isin_mask(
    isin_series: pd.Series,
) -> np.ndarray:
    values = (
        isin_series
        .astype(str)
        .str.strip()
    )

    return (
        values.eq("")
        | values.str.lower().eq("nan")
    ).to_numpy()


def peers_below_fund(
    data: pd.DataFrame,
    fund_isin: str,
) -> pd.DataFrame:
    indexes = data.index[
        data[C.isin].eq(fund_isin)
    ]

    if len(indexes) == 0:
        return data.iloc[0:0].copy()

    start = int(indexes[0]) + 1

    if start >= len(data):
        return data.iloc[0:0].copy()

    empty_mask = _empty_isin_mask(data[C.isin])
    relative_indexes = np.where(empty_mask[start:])[0]

    end = (
        start + int(relative_indexes[0])
        if relative_indexes.size
        else len(data)
    )

    peers = data.iloc[start:end].copy()
    peers = peers[
        ~_empty_isin_mask(peers[C.isin])
    ].copy()

    return peers.reset_index(drop=True)


# =============================================================================
# CSS
# =============================================================================

def apply_competitors_css() -> None:
    st.markdown(
        f"""
<style>
html,
body,
[data-testid="stAppViewContainer"],
.stApp {{
  background:
    radial-gradient(
      circle at 12% 10%,
      rgba(0,160,227,0.18),
      transparent 18%
    ),
    radial-gradient(
      circle at 78% 16%,
      rgba(57,178,182,0.10),
      transparent 20%
    ),
    radial-gradient(
      circle at 50% 90%,
      rgba(0,160,227,0.06),
      transparent 24%
    ),
    linear-gradient(
      180deg,
      {HOME_THEME["bg"]} 0%,
      {HOME_THEME["bg2"]} 100%
    ) !important;
  color: {HOME_THEME["text"]} !important;
  font-family: Inter, "Segoe UI", Aptos, Arial, sans-serif !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1440px;
  padding-top: 1rem;
  padding-bottom: 2rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  width: 340px !important;
  min-width: 340px !important;
  max-width: 340px !important;
  background:
    linear-gradient(
      180deg,
      rgba(10,16,28,0.96),
      rgba(8,12,22,0.94)
    ) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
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
  color: #DDEBFA !important;
}}

section[data-testid="stSidebar"]
div[data-baseweb="select"] > div {{
  min-height: 46px !important;
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
}}

section[data-testid="stSidebar"]
div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

.comp-hero-wrap {{
  display: flex;
  justify-content: center;
  margin: 0.2rem auto 1rem;
}}

.comp-hero-shell {{
  width: min(100%, 1160px);
  padding: 1.35rem;
  text-align: center;
  border-radius: 30px;
  border: 1px solid rgba(0,160,227,0.22);
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.82),
      rgba(7,13,25,0.66)
    );
  box-shadow:
    0 24px 80px rgba(0,0,0,0.46),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}}

.comp-hero-title {{
  color: #F4FBFF;
  font-size: clamp(2rem, 5.8vw, 4.25rem);
  font-weight: 850;
  line-height: 0.98;
  letter-spacing: -0.05em;
  text-shadow: 0 0 40px rgba(0,160,227,0.18);
}}

.section-title {{
  margin: 0.25rem 0 0.6rem;
  color: #DDEBFA;
  font-size: 1.05rem;
  font-weight: 850;
}}

.comp-panel {{
  padding: 14px 16px;
  border: 1px solid {HOME_THEME["card_border_strong"]};
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(22,31,48,0.84),
      rgba(12,18,31,0.82)
    );
  box-shadow: 0 22px 60px rgba(0,0,0,0.36);
}}

.comp-grid {{
  display: grid;
  grid-template-columns: repeat(2, minmax(0, 1fr));
  gap: 0.7rem;
}}

.comp-row {{
  padding: 0.85rem 0.95rem;
  border: 1px solid rgba(0,160,227,0.14);
  border-radius: 16px;
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.72),
      rgba(10,15,26,0.66)
    );
}}

.comp-label {{
  color: #DDEBFA;
  font-size: 0.76rem;
  font-weight: 700;
}}

.comp-value {{
  margin-top: 0.25rem;
  color: #F4FAFF;
  font-size: 0.95rem;
  font-weight: 700;
  line-height: 1.35;
  word-break: break-word;
}}

.comp-muted {{
  color: rgba(238,245,255,0.58);
}}

.stButton > button {{
  width: 100%;
  min-height: 44px;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.46) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.95),
      rgba(0,79,159,0.90)
    ) !important;
  font-weight: 750 !important;
}}

.stButton > button:hover {{
  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,1),
      rgba(0,79,159,1)
    ) !important;
}}

button[data-baseweb="tab"],
button[data-baseweb="tab"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

div[data-testid="stSelectbox"] label {{
  color: #FFFFFF !important;
  font-weight: 800 !important;
}}

div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {{
  min-height: 48px !important;
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
}}

div[data-testid="stSelectbox"]
div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}
</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# HERO / KPI
# =============================================================================

def render_hero() -> None:
    st.markdown(
        """
<div class="comp-hero-wrap">
  <div class="comp-hero-shell">
    <div class="comp-hero-title">Competitors</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def render_key_metrics_grid(
    rows: list[tuple[str, str]],
    title: str,
) -> None:
    items: list[str] = []

    for label, value in rows:
        safe_value = html_lib.escape(
            str(value)
        )

        items.append(
            f"""
<div class="comp-row">
  <div class="comp-label">
    {html_lib.escape(label)}
  </div>
  <div class="comp-value">
    {safe_value}
  </div>
</div>
"""
        )

    st.markdown(
        f"""
<div class="comp-panel">
  <div class="section-title">
    {html_lib.escape(title)}
  </div>
  <div class="comp-grid">
    {''.join(items)}
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# SVG TABLE
# =============================================================================

def _svg_cell_value(
    value: Any,
    kind: str,
) -> tuple[str, Any, str]:
    """
    Retourne :
    - texte affiché ;
    - valeur de tri ;
    - couleur SVG.
    """
    try:
        if value is None or pd.isna(value):
            return "—", None, "#F4FAFF"
    except (TypeError, ValueError):
        pass

    if kind == "number":
        try:
            numeric = float(value)
            return (
                _format_number(numeric),
                numeric,
                "#F4FAFF",
            )
        except Exception:
            text = _clean_text(value)
            return text or "—", text.casefold(), "#F4FAFF"

    if kind == "pct":
        try:
            numeric = float(value)
            color = (
                "#33C481"
                if numeric > 0
                else "#FF6B6B"
                if numeric < 0
                else "#F4FAFF"
            )

            return (
                _format_percent(numeric),
                numeric,
                color,
            )
        except Exception:
            text = _clean_text(value)
            return text or "—", text.casefold(), "#F4FAFF"

    if kind == "signed":
        try:
            numeric = float(value)
            color = (
                "#33C481"
                if numeric > 0
                else "#FF6B6B"
                if numeric < 0
                else "#F4FAFF"
            )

            return (
                f"{numeric:+,.0f}".replace(",", " "),
                numeric,
                color,
            )
        except Exception:
            text = _clean_text(value)
            return text or "—", text.casefold(), "#F4FAFF"

    if kind in {"rank", "quartile"}:
        try:
            numeric = float(value)

            return (
                _format_rank(numeric),
                numeric,
                _rank_color(numeric),
            )
        except Exception:
            text = _clean_text(value)
            return text or "—", text.casefold(), "#F4FAFF"

    text = _clean_text(value)

    return (
        text or "—",
        text.casefold() if text else None,
        "#F4FAFF",
    )


def _svg_table_html(
    df: pd.DataFrame,
    columns_spec: list[dict[str, Any]],
    *,
    table_id: str,
    title: str,
    subtitle: str = "",
    highlight_col: str | None = None,
    highlight_value: str | None = None,
    empty_message: str = "No data available.",
) -> str:
    safe_table_id = re.sub(
        r"[^a-zA-Z0-9_-]+",
        "_",
        table_id,
    )

    columns: list[dict[str, Any]] = []

    for spec in columns_spec:
        kind = str(spec.get("kind", "text"))
        header_group = str(
            spec.get(
                "header_group",
                "morningstar"
                if kind == "rank"
                or str(spec.get("key", "")) in {
                    C.rating_ms,
                    C.sus_rating,
                }
                else "flows"
                if kind == "signed"
                else "performance"
                if kind == "pct"
                else "other",
            )
        )

        columns.append(
            {
                "key": str(spec["key"]),
                "label": re.sub(
                    r"<br\s*/?>",
                    "\n",
                    str(spec.get("label", spec["key"])),
                    flags=re.IGNORECASE,
                ),
                "kind": kind,
                "header_group": header_group,
                "width": int(spec.get("width_px", 180)),
                "align": str(spec.get("align", "left")),
            }
        )

    rows: list[dict[str, Any]] = []

    for _, source_row in df.reset_index(
        drop=True
    ).iterrows():
        cells: list[dict[str, Any]] = []

        row_key = (
            str(source_row.get(highlight_col, "")).strip()
            if highlight_col
            else ""
        )

        is_highlighted = (
            highlight_value is not None
            and row_key == str(highlight_value).strip()
        )

        for column in columns:
            display, sort_value, color = _svg_cell_value(
                source_row.get(column["key"]),
                column["kind"],
            )

            cells.append(
                {
                    "text": display,
                    "sort": sort_value,
                    "color": color,
                }
            )

        rows.append(
            {
                "cells": cells,
                "highlight": is_highlighted,
            }
        )

    payload = {
        "columns": columns,
        "rows": rows,
        "emptyMessage": empty_message,
    }

    payload_json = json.dumps(
        payload,
        ensure_ascii=False,
        default=str,
    ).replace("</", "<\\/")

    total_width = sum(
        column["width"]
        for column in columns
    )

    header_height = 58
    row_height = 48
    body_height = max(
        len(rows),
        1,
    ) * row_height
    total_height = header_height + body_height

    title_safe = html_lib.escape(
        title,
        quote=True,
    )
    subtitle_safe = html_lib.escape(
        subtitle,
        quote=True,
    )

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{
  box-sizing: border-box;
}}

html,
body {{
  width: 100%;
  min-height: 100%;
  margin: 0;
  padding: 0;
  overflow: hidden;
  background: transparent;
  color: #F4FAFF;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.svg-table-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.98),
      rgba(8,13,24,0.96)
    );
  box-shadow:
    0 18px 46px rgba(0,0,0,0.32),
    inset 0 1px 0 rgba(255,255,255,0.04);
}}

.svg-table-toolbar {{
  min-height: 70px;
  padding: 12px 14px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}

.svg-table-title {{
  color: #DDEBFA;
  font-size: 0.98rem;
  font-weight: 850;
}}

.svg-table-subtitle {{
  margin-top: 4px;
  color: rgba(244,250,255,0.62);
  font-size: 0.76rem;
}}

.svg-table-actions {{
  display: flex;
  gap: 6px;
  flex: 0 0 auto;
}}

.svg-table-action {{
  width: 31px;
  height: 31px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 8px;
  background: rgba(14,20,34,0.95);
  color: #F4FAFF;
  cursor: pointer;
  font-size: 14px;
}}

.svg-table-action:hover {{
  background: rgba(0,160,227,0.18);
  border-color: rgba(0,160,227,0.65);
}}

.svg-table-scroll {{
  width: 100%;
  max-height: {total_height}px;
  overflow: auto;
  scrollbar-width: thin;
  scrollbar-color: rgba(0,160,227,0.40) transparent;
}}

.svg-table-scroll::-webkit-scrollbar {{
  width: 7px;
  height: 7px;
}}

.svg-table-scroll::-webkit-scrollbar-thumb {{
  border-radius: 999px;
  background: rgba(0,160,227,0.40);
}}

.svg-table-shell:fullscreen {{
  width: 100vw;
  height: 100vh;
  border-radius: 0;
  background:
    linear-gradient(
      180deg,
      #0B1220,
      #111B2D
    );
}}

.svg-table-shell:fullscreen .svg-table-scroll {{
  max-height: calc(100vh - 82px);
}}

svg {{
  display: block;
}}
</style>
</head>
<body>
<div class="svg-table-shell" id="{safe_table_id}_shell">
  <div class="svg-table-toolbar">
    <div>
      <div class="svg-table-title">{title_safe}</div>
      <div class="svg-table-subtitle">{subtitle_safe}</div>
    </div>

    <div class="svg-table-actions">
      <button
        type="button"
        class="svg-table-action"
        id="{safe_table_id}_png"
        title="Download PNG"
      >🖼</button>

      <button
        type="button"
        class="svg-table-action"
        id="{safe_table_id}_fullscreen"
        title="Fullscreen"
      >⛶</button>
    </div>
  </div>

  <div class="svg-table-scroll">
    <svg
      id="{safe_table_id}_svg"
      xmlns="http://www.w3.org/2000/svg"
      role="table"
    ></svg>
  </div>
</div>

<script>
(function () {{
  "use strict";

  const payload = {payload_json};
  const shell = document.getElementById(
    "{safe_table_id}_shell"
  );
  const svg = document.getElementById(
    "{safe_table_id}_svg"
  );
  const pngButton = document.getElementById(
    "{safe_table_id}_png"
  );
  const fullscreenButton = document.getElementById(
    "{safe_table_id}_fullscreen"
  );

  const NS = "http://www.w3.org/2000/svg";
  const HEADER_HEIGHT = {header_height};
  const ROW_HEIGHT = {row_height};
  const TOTAL_WIDTH = {total_width};

  let rows = payload.rows.slice();
  let sortColumn = -1;
  let sortDirection = "none";

  function createElement(tag, attributes) {{
    const element = document.createElementNS(NS, tag);

    Object.entries(attributes || {{}}).forEach(
      ([key, value]) => {{
        element.setAttribute(key, String(value));
      }}
    );

    return element;
  }}

  function addText(parent, options) {{
    const text = createElement("text", {{
      x: options.x,
      y: options.y,
      fill: options.fill || "#F4FAFF",
      "font-size": options.fontSize || 11,
      "font-weight": options.fontWeight || 600,
      "text-anchor": options.anchor || "start",
      "dominant-baseline": "middle",
    }});

    const lines = String(
      options.text || "—"
    ).split("\\n");

    lines.forEach((line, index) => {{
      const tspan = createElement("tspan", {{
        x: options.x,
        dy: index === 0 ? 0 : 13,
      }});

      tspan.textContent = line;
      text.appendChild(tspan);
    }});

    const title = createElement("title", {{}});
    title.textContent = String(
      options.text || "—"
    );
    text.appendChild(title);

    parent.appendChild(text);
  }}

  function compareValues(a, b, kind, direction) {{
    const blankA =
      a === null ||
      a === undefined ||
      a === "";

    const blankB =
      b === null ||
      b === undefined ||
      b === "";

    if (blankA && blankB) return 0;
    if (blankA) return 1;
    if (blankB) return -1;

    let result;

    if (
      ["number", "pct", "signed", "rank"].includes(kind)
    ) {{
      result = Number(a) - Number(b);
    }} else {{
      result = String(a).localeCompare(
        String(b),
        undefined,
        {{
          numeric: true,
          sensitivity: "base",
        }}
      );
    }}

    return direction === "asc"
      ? result
      : -result;
  }}

  function sortRows(columnIndex) {{
    const column = payload.columns[columnIndex];

    const direction =
      sortColumn === columnIndex
      && sortDirection === "asc"
        ? "desc"
        : "asc";

    rows.sort((rowA, rowB) =>
      compareValues(
        rowA.cells[columnIndex].sort,
        rowB.cells[columnIndex].sort,
        column.kind,
        direction
      )
    );

    sortColumn = columnIndex;
    sortDirection = direction;
    render();
  }}

  function renderHeader() {{
    let x = 0;

    payload.columns.forEach(
      (column, columnIndex) => {{
        const group = createElement(
          "g",
          {{
            role: "columnheader",
            style: "cursor:pointer;",
          }}
        );

        group.appendChild(
          createElement(
            "rect",
            {{
              x: x,
              y: 0,
              width: column.width,
              height: HEADER_HEIGHT,
              fill:
                column.header_group === "morningstar"
                  ? "rgba(106,22,62,0.78)"
                  : column.header_group === "flows"
                    ? "rgba(15,91,115,0.82)"
                    : column.header_group === "performance"
                      ? "rgba(0,79,159,0.82)"
                      : "rgba(0,79,159,0.62)",
              stroke:
                column.header_group === "morningstar"
                  ? "rgba(230,50,94,0.52)"
                  : column.header_group === "flows"
                    ? "rgba(57,178,182,0.52)"
                    : "rgba(56,194,255,0.32)",
              "stroke-width": 1,
            }}
          )
        );

        const isRight =
          column.align === "right";

        const isCenter =
          column.align === "center";

        addText(group, {{
          x: isRight
            ? x + column.width - 14
            : isCenter
              ? x + column.width / 2
              : x + 14,
          y: HEADER_HEIGHT / 2,
          text: column.label,
          anchor: isRight
            ? "end"
            : isCenter
              ? "middle"
              : "start",
          fill: "#FFFFFF",
          fontSize: 10.5,
          fontWeight: 850,
        }});

        addText(group, {{
          x: x + column.width - 7,
          y: 12,
          text:
            sortColumn === columnIndex
              ? sortDirection === "asc"
                ? "▲"
                : "▼"
              : "↕",
          anchor: "end",
          fill: "rgba(255,255,255,0.72)",
          fontSize: 9,
          fontWeight: 800,
        }});

        group.addEventListener(
          "click",
          () => sortRows(columnIndex)
        );

        svg.appendChild(group);
        x += column.width;
      }}
    );
  }}

  function renderRows() {{
    if (!rows.length) {{
      svg.appendChild(
        createElement(
          "rect",
          {{
            x: 0,
            y: HEADER_HEIGHT,
            width: TOTAL_WIDTH,
            height: ROW_HEIGHT,
            fill: "rgba(255,255,255,0.02)",
          }}
        )
      );

      addText(svg, {{
        x: TOTAL_WIDTH / 2,
        y: HEADER_HEIGHT + ROW_HEIGHT / 2,
        text: payload.emptyMessage,
        anchor: "middle",
        fill: "rgba(244,250,255,0.66)",
        fontSize: 12,
      }});

      return;
    }}

    rows.forEach((row, rowIndex) => {{
      const y =
        HEADER_HEIGHT + rowIndex * ROW_HEIGHT;

      const group = createElement(
        "g",
        {{
          role: "row",
        }}
      );

      const background = row.highlight
        ? "rgba(0,160,227,0.15)"
        : rowIndex % 2 === 0
          ? "rgba(255,255,255,0.018)"
          : "rgba(255,255,255,0.045)";

      group.appendChild(
        createElement(
          "rect",
          {{
            x: 0,
            y: y,
            width: TOTAL_WIDTH,
            height: ROW_HEIGHT,
            fill: background,
          }}
        )
      );

      let x = 0;

      payload.columns.forEach(
        (column, columnIndex) => {{
          const cell =
            row.cells[columnIndex];

          const isRight =
            column.align === "right";

          const isCenter =
            column.align === "center";

          addText(group, {{
            x: isRight
              ? x + column.width - 14
              : isCenter
                ? x + column.width / 2
                : x + 14,
            y: y + ROW_HEIGHT / 2,
            text: cell.text,
            anchor: isRight
              ? "end"
              : isCenter
                ? "middle"
                : "start",
            fill: cell.color,
            fontSize: 11,
            fontWeight:
              column.kind === "rank"
                ? 850
                : 650,
          }});

          group.appendChild(
            createElement(
              "line",
              {{
                x1: x + column.width,
                y1: y,
                x2: x + column.width,
                y2: y + ROW_HEIGHT,
                stroke:
                  "rgba(255,255,255,0.055)",
                "stroke-width": 1,
              }}
            )
          );

          x += column.width;
        }}
      );

      group.appendChild(
        createElement(
          "line",
          {{
            x1: 0,
            y1: y + ROW_HEIGHT,
            x2: TOTAL_WIDTH,
            y2: y + ROW_HEIGHT,
            stroke:
              "rgba(255,255,255,0.055)",
            "stroke-width": 1,
          }}
        )
      );

      svg.appendChild(group);
    }});
  }}

  function render() {{
    while (svg.firstChild) {{
      svg.removeChild(svg.firstChild);
    }}

    const totalHeight =
      HEADER_HEIGHT
      + Math.max(rows.length, 1) * ROW_HEIGHT;

    svg.setAttribute(
      "width",
      String(TOTAL_WIDTH)
    );

    svg.setAttribute(
      "height",
      String(totalHeight)
    );

    svg.setAttribute(
      "viewBox",
      `0 0 ${{TOTAL_WIDTH}} ${{totalHeight}}`
    );

    svg.style.minWidth =
      TOTAL_WIDTH + "px";

    svg.style.display = "block";

    renderHeader();
    renderRows();
  }}

  fullscreenButton.addEventListener(
    "click",
    async () => {{
      try {{
        if (!document.fullscreenElement) {{
          await shell.requestFullscreen();
        }} else {{
          await document.exitFullscreen();
        }}
      }} catch (error) {{
        console.warn(
          "Fullscreen unavailable:",
          error
        );
      }}
    }}
  );

  pngButton.addEventListener(
    "click",
    () => {{
      const clone = svg.cloneNode(true);
      clone.setAttribute("xmlns", NS);

      const serialized =
        new XMLSerializer()
          .serializeToString(clone);

      const blob = new Blob(
        [serialized],
        {{
          type:
            "image/svg+xml;charset=utf-8",
        }}
      );

      const url =
        URL.createObjectURL(blob);

      const image = new Image();

      image.onload = function () {{
        const scale = 2;
        const height = Number(
          svg.getAttribute("height")
        );

        const canvas =
          document.createElement("canvas");

        canvas.width =
          TOTAL_WIDTH * scale;

        canvas.height =
          height * scale;

        const context =
          canvas.getContext("2d");

        context.scale(scale, scale);
        context.fillStyle = "#0B1220";
        context.fillRect(
          0,
          0,
          TOTAL_WIDTH,
          height
        );

        context.drawImage(
          image,
          0,
          0
        );

        URL.revokeObjectURL(url);

        const link =
          document.createElement("a");

        link.href =
          canvas.toDataURL("image/png");

        link.download =
          "{_safe_filename(title)}.png";

        document.body.appendChild(link);
        link.click();
        link.remove();
      }};

      image.src = url;
    }}
  );

  render();
}})();
</script>
</body>
</html>"""


def render_svg_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str,
    columns_spec: list[dict[str, Any]],
    table_id: str,
    highlight_col: str | None = None,
    highlight_value: str | None = None,
    empty_message: str = "No data available.",
    height: int = 620,
) -> None:
    html = _svg_table_html(
        df,
        columns_spec,
        table_id=table_id,
        title=title,
        subtitle=subtitle,
        highlight_col=highlight_col,
        highlight_value=highlight_value,
        empty_message=empty_message,
    )

    components.html(
        html,
        height=height,
        scrolling=False,
    )


# =============================================================================
# TABLE SPECIFICATIONS
# =============================================================================

def _summary_columns_spec() -> list[dict[str, Any]]:
    return [
        {
            "key": C.name,
            "label": "Fund name",
            "kind": "text",
            "width_px": 340,
            "align": "left",
        },
        {
            "key": C.aum_meur,
            "label": "AuM\n(M€)",
            "kind": "number",
            "width_px": 120,
            "align": "right",
        },
        {
            "key": C.rating_ms,
            "label": "Morningstar\nrating",
            "kind": "text",
            "width_px": 150,
            "align": "center",
        },
        {
            "key": C.nf_ytd,
            "label": "Net Flows\nYTD",
            "kind": "signed",
            "width_px": 135,
            "align": "right",
        },
        {
            "key": C.nf_1y,
            "label": "Net Flows\n1Y",
            "kind": "signed",
            "width_px": 135,
            "align": "right",
        },
        {
            "key": C.perf_ytd,
            "label": "Perf\nYTD",
            "kind": "pct",
            "width_px": 110,
            "align": "right",
        },
        {
            "key": C.perf_1y,
            "label": "Perf\n1Y",
            "kind": "pct",
            "width_px": 110,
            "align": "right",
        },
        {
            "key": C.rank_ytd,
            "label": "MS %Rank\nYTD",
            "kind": "rank",
            "header_group": "morningstar",
            "width_px": 125,
            "align": "center",
        },
        {
            "key": C.qtl_ytd,
            "label": "MS Qtl\nYTD",
            "kind": "quartile",
            "header_group": "morningstar",
            "width_px": 110,
            "align": "center",
        },
        {
            "key": C.rank_1y,
            "label": "MS %Rank\n1Y",
            "kind": "rank",
            "header_group": "morningstar",
            "width_px": 125,
            "align": "center",
        },
        {
            "key": C.qtl_1y,
            "label": "MS Qtl\n1Y",
            "kind": "quartile",
            "header_group": "morningstar",
            "width_px": 110,
            "align": "center",
        },
    ]


def _focus_columns_spec() -> list[dict[str, Any]]:
    return [
        {
            "key": C.name,
            "label": "Fund name",
            "kind": "text",
            "width_px": 360,
            "align": "left",
        },
        {
            "key": C.aum_meur,
            "label": "AuM\n(M€)",
            "kind": "number",
            "width_px": 115,
            "align": "right",
        },
        {
            "key": C.rating_ms,
            "label": "MS rating",
            "kind": "text",
            "width_px": 120,
            "align": "center",
        },
        {
            "key": C.sus_rating,
            "label": "Sustainability\nrating",
            "kind": "text",
            "width_px": 150,
            "align": "center",
        },
        {
            "key": C.mgmt_fees,
            "label": "Mgmt fees",
            "kind": "pct",
            "width_px": 110,
            "align": "right",
        },
        {
            "key": C.nf_3m,
            "label": "Net Flows\n3M",
            "kind": "signed",
            "width_px": 120,
            "align": "right",
        },
        {
            "key": C.nf_ytd,
            "label": "Net Flows\nYTD",
            "kind": "signed",
            "width_px": 120,
            "align": "right",
        },
        {
            "key": C.nf_1y,
            "label": "Net Flows\n1Y",
            "kind": "signed",
            "width_px": 120,
            "align": "right",
        },
        {
            "key": C.perf_ytd,
            "label": "Perf\nYTD",
            "kind": "pct",
            "width_px": 100,
            "align": "right",
        },
        {
            "key": C.perf_1y,
            "label": "Perf\n1Y",
            "kind": "pct",
            "width_px": 100,
            "align": "right",
        },
        {
            "key": C.perf_3y,
            "label": "Perf\n3Y",
            "kind": "pct",
            "width_px": 100,
            "align": "right",
        },
        {
            "key": C.perf_5y,
            "label": "Perf\n5Y",
            "kind": "pct",
            "width_px": 100,
            "align": "right",
        },
        {
            "key": C.rank_ytd,
            "label": "MS %Rank\nYTD",
            "kind": "rank",
            "width_px": 115,
            "align": "center",
        },
        {
            "key": C.rank_1y,
            "label": "MS %Rank\n1Y",
            "kind": "rank",
            "width_px": 115,
            "align": "center",
        },
        {
            "key": C.rank_3y,
            "label": "MS %Rank\n3Y",
            "kind": "rank",
            "header_group": "morningstar",
            "width_px": 115,
            "align": "center",
        },
        {
            "key": C.qtl_3y,
            "label": "MS Qtl\n3Y",
            "kind": "quartile",
            "header_group": "morningstar",
            "width_px": 105,
            "align": "center",
        },
        {
            "key": C.rank_5y,
            "label": "MS %Rank\n5Y",
            "kind": "rank",
            "header_group": "morningstar",
            "width_px": 115,
            "align": "center",
        },
        {
            "key": C.qtl_5y,
            "label": "MS Qtl\n5Y",
            "kind": "quartile",
            "header_group": "morningstar",
            "width_px": 105,
            "align": "center",
        },
    ]


# =============================================================================
# MAIN
# =============================================================================

def main() -> None:
    apply_competitors_css()
    render_hero()

    with st.sidebar:
        st.divider()
        st.subheader("Competitors")
        st.caption(
            "Source: Amundi Alpha FI vs Key Peer (.xlsb)"
        )

    try:
        latest_file = find_latest_xlsb(DATA_DIR)
    except Exception as exc:
        st.error("Unable to find a valid .xlsb file.")
        st.exception(exc)
        return

    try:
        data = load_competitors_xlsb(
            str(latest_file)
        )
    except Exception as exc:
        st.error(
            "Unable to load the competitors file (.xlsb)."
        )
        st.exception(exc)
        return

    ours = data[
        data[C.isin].isin(OUR_ISINS_SET)
    ].copy()

    if ours.empty:
        st.warning(
            "None of our ISINs were found in the sheet."
        )

        fallback_columns = [
            column
            for column in [
                C.isin,
                C.name,
                C.ccy,
                C.aum_meur,
            ]
            if column in data.columns
        ]

        if fallback_columns:
            render_svg_table(
                data.head(50)[fallback_columns],
                title="Available funds",
                subtitle="No Amundi ISIN was found in the configured universe.",
                columns_spec=[
                    {
                        "key": C.isin,
                        "label": "ISIN",
                        "kind": "text",
                        "width_px": 180,
                        "align": "left",
                    },
                    {
                        "key": C.name,
                        "label": "Fund name",
                        "kind": "text",
                        "width_px": 420,
                        "align": "left",
                    },
                    {
                        "key": C.ccy,
                        "label": "Currency",
                        "kind": "text",
                        "width_px": 120,
                        "align": "center",
                    },
                    {
                        "key": C.aum_meur,
                        "label": "AuM\n(M€)",
                        "kind": "number",
                        "width_px": 140,
                        "align": "right",
                    },
                ],
                table_id="competitors_fallback",
                height=620,
            )

        return

    # -------------------------------------------------------------------------
    # Our funds summary
    # -------------------------------------------------------------------------

    st.markdown(
        "<div class='section-title'>Our funds — summary</div>",
        unsafe_allow_html=True,
    )

    summary_columns = [
        C.name,
        C.aum_meur,
        C.rating_ms,
        C.nf_ytd,
        C.nf_1y,
        C.perf_ytd,
        C.perf_1y,
        C.rank_ytd,
        C.rank_1y,
    ]

    summary = (
        ours[summary_columns]
        .sort_values(
            C.aum_meur,
            ascending=False,
            na_position="last",
        )
        .reset_index(drop=True)
    )

    render_svg_table(
        summary,
        title="Our funds — summary",
        subtitle=(
            "Click a column header to sort. "
            "MS %Rank: Q1 green · Q2 green/yellow · "
            "Q3 orange · Q4 red."
        ),
        columns_spec=[
            {**column, "header_group": "other"}
            if column["key"] not in {
                C.rating_ms,
                C.nf_ytd,
                C.nf_1y,
                C.perf_ytd,
                C.perf_1y,
            }
            else {
                **column,
                "header_group": (
                    "morningstar"
                    if column["key"] == C.rating_ms
                    else "flows"
                    if column["key"] in {C.nf_ytd, C.nf_1y}
                    else "performance"
                ),
            }
            for column in _summary_columns_spec()
        ],
        table_id="competitors_summary",
        empty_message="No summary data available.",
        height=650,
    )

    # -------------------------------------------------------------------------
    # Strategy focus - no selection by default
    # -------------------------------------------------------------------------

    st.markdown(
        "<div class='section-title'>Strategy focus</div>",
        unsafe_allow_html=True,
    )
    st.caption(_data_period_label(latest_file))

    options_df = (
        ours[[C.isin, C.name]]
        .drop_duplicates()
        .sort_values(
            C.name,
            kind="stable",
        )
        .reset_index(drop=True)
    )

    fund_options = [
        f"{row[C.name]}  —  {row[C.isin]}"
        for _, row in options_df.iterrows()
    ]

    selector_options = [""] + fund_options

    current_selection = st.session_state.get(
        "comp_sel_fund",
        "",
    )

    if current_selection not in selector_options:
        st.session_state["comp_sel_fund"] = ""

    selected_option = st.selectbox(
        "Select a fund (our ISINs)",
        options=selector_options,
        index=0,
        key="comp_sel_fund",
        format_func=lambda option: (
            "— Select a fund —"
            if option == ""
            else option
        ),
    )

    if not selected_option:
        st.info(
            "Select a fund to display its strategy focus "
            "and the corresponding peers."
        )
        return

    selected_isin = selected_option.rsplit(
        "—",
        1,
    )[-1].strip().upper()

    fund_row = data[
        data[C.isin].eq(selected_isin)
    ].head(1).copy()

    if fund_row.empty:
        st.warning(
            "Selected fund not found in the source file."
        )
        return

    peers = peers_below_fund(
        data,
        selected_isin,
    )

    detail_columns = [
        C.isin,
        C.name,
        C.ccy,
        C.aum_meur,
        C.rating_ms,
        C.sus_rating,
        C.mgmt_fees,
        C.nf_3m,
        C.nf_ytd,
        C.nf_1y,
        C.perf_ytd,
        C.perf_1y,
        C.perf_3y,
        C.perf_5y,
        C.rank_ytd,
        C.rank_1y,
        C.rank_3y,
        C.rank_5y,
    ]

    focus_table = pd.concat(
        [fund_row, peers],
        ignore_index=True,
    )

    fund_metadata = fund_row.iloc[0]

    render_key_metrics_grid(
        [
            (
                "Selected fund",
                _clean_text(
                    fund_metadata.get(C.name)
                ) or "—",
            ),
            (
                "ISIN",
                _clean_text(
                    fund_metadata.get(C.isin)
                ) or "—",
            ),
            (
                "Currency",
                _clean_text(
                    fund_metadata.get(C.ccy)
                ) or "—",
            ),
            (
                "Peers shown",
                str(
                    max(
                        0,
                        len(focus_table) - 1,
                    )
                ),
            ),
        ],
        title="Selection summary",
    )

    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True,
    )

    focus_title = (
        f"Strategy focus — "
        f"{_clean_text(fund_row[C.name].iloc[0])}"
    )

    render_svg_table(
        focus_table[detail_columns],
        title=focus_title,
        subtitle=(
            "Click a column header to sort. "
            "Selected fund highlighted in blue. "
            "MS %Rank: Q1 green · Q2 green/yellow · "
            "Q3 orange · Q4 red."
        ),
        columns_spec=[
            {**column, "header_group": "other"}
            if column["key"] not in {
                C.rating_ms,
                C.sus_rating,
                C.nf_3m,
                C.nf_ytd,
                C.nf_1y,
                C.perf_ytd,
                C.perf_1y,
                C.perf_3y,
                C.perf_5y,
                C.rank_ytd,
                C.rank_1y,
                C.rank_3y,
                C.rank_5y,
            }
            else {
                **column,
                "header_group": (
                    "morningstar"
                    if column["key"] in {
                        C.rating_ms,
                        C.sus_rating,
                        C.rank_ytd,
                        C.rank_1y,
                        C.rank_3y,
                        C.rank_5y,
                    }
                    else "flows"
                    if column["key"] in {C.nf_3m, C.nf_ytd, C.nf_1y}
                    else "performance"
                ),
            }
            for column in _focus_columns_spec()
        ],
        table_id="competitors_strategy_focus",
        highlight_col=C.isin,
        highlight_value=selected_isin,
        empty_message=(
            "No peer data available for the selected fund."
        ),
        height=850,
    )


if __name__ == "__main__":
    main()

from __future__ import annotations

import base64
import html
import json
import os
import re
from datetime import date, datetime, time
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components


# =============================================================================
# CONFIG
# =============================================================================
PROJECT_DIR = Path(__file__).resolve().parent

ECONOMIC_CALENDAR_PATH = Path(
    os.environ.get(
        "ECONOMIC_CALENDAR_FILE",
        str(
            PROJECT_DIR
            / "Economic Calendar"
            / "Economic Calendar.xlsm"
        ),
    )
)

FLAGS_DIR = Path(
    os.environ.get(
        "ECONOMIC_CALENDAR_FLAGS_DIR",
        str(PROJECT_DIR / "data" / "Flag"),
    )
)

CALENDAR_SHEET_NAME = os.environ.get(
    "ECONOMIC_CALENDAR_SHEET",
    "Calendar_Without_Formula",
)

EXPECTED_COLUMNS = [
    "Country",
    "Date",
    "Time",
    "Event",
    "Period",
    "Forecast",
    "Actual",
    "Prior",
    "Revision",
    "Scaling Factor",
]

FILTER_QUERY_KEYS = {
    "start": "ec_start",
    "end": "ec_end",
    "countries": "ec_countries",
    "search": "ec_search",
}

COUNTRY_FLAG_ALIASES: dict[str, str] = {
    # Eurozone
    "eurozone aggregate": "EZ",
    "eurozone": "EZ",
    "euro area": "EZ",
    "european monetary union": "EZ",
    "emu": "EZ",
    "uem": "EZ",
    "ez": "EZ",

    # Germany
    "germany": "GER",
    "german": "GER",
    "allemagne": "GER",
    "all.": "GER",
    
    # United States
    "united states": "US",
    "united states of america": "US",
    "usa": "US",
    "us": "US",

    # United Kingdom
    "united kingdom": "UK",
    "great britain": "UK",
    "britain": "UK",
    "uk": "UK",

    # France
    "france": "FR",
    "fr": "FR",

    # Japan requires JP.png if this file is added later.
    "japan": "JP",
    "japon": "JP",
    "jp": "JP",
}

COUNTRY_DISPLAY_ALIASES: dict[str, str] = {
    "eurozone aggregate": "Eurozone Aggregate",
    "eurozone": "Eurozone Aggregate",
    "euro area": "Eurozone Aggregate",
    "european monetary union": "Eurozone Aggregate",
    "emu": "Eurozone Aggregate",
    "uem": "Eurozone Aggregate",
    "ez": "Eurozone Aggregate",

    "united states": "United States",
    "united states of america": "United States",
    "usa": "United States",
    "us": "United States",

    "united kingdom": "United Kingdom",
    "great britain": "United Kingdom",
    "britain": "United Kingdom",
    "uk": "United Kingdom",

    "france": "France",
    "fr": "France",

    "japan": "Japan",
    "japon": "Japan",
    "jp": "Japan",
}

WEEKDAY_NAMES = {
    0: "Monday",
    1: "Tuesday",
    2: "Wednesday",
    3: "Thursday",
    4: "Friday",
    5: "Saturday",
    6: "Sunday",
}

MONTH_NAMES = {
    1: "January",
    2: "February",
    3: "March",
    4: "April",
    5: "May",
    6: "June",
    7: "July",
    8: "August",
    9: "September",
    10: "October",
    11: "November",
    12: "December",
}

SVG_COLUMNS: list[dict[str, Any]] = [
    {
        "key": "Time display",
        "label": "TIME",
        "width": 86,
        "align": "left",
    },
    {
        "key": "Country",
        "label": "COUNTRY / ZONE",
        "width": 210,
        "align": "left",
    },
    {
        "key": "Event",
        "label": "EVENT",
        "width": 410,
        "align": "left",
    },
    {
        "key": "Period",
        "label": "PERIOD",
        "width": 108,
        "align": "left",
    },
    {
        "key": "Forecast",
        "label": "FORECAST",
        "width": 116,
        "align": "right",
    },
    {
        "key": "Actual",
        "label": "ACTUAL",
        "width": 116,
        "align": "right",
    },
    {
        "key": "Prior",
        "label": "PRIOR",
        "width": 116,
        "align": "right",
    },
    {
        "key": "Revision",
        "label": "REVISION",
        "width": 116,
        "align": "right",
    },
]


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

    if text.lower() in {"", "nan", "none", "nat", "<na>"}:
        return ""

    return text


def _normalize_key(value: Any) -> str:
    return _clean_text(value).casefold()


def _display_country(value: Any) -> str:
    country = _clean_text(value)

    if not country:
        return "Unknown"

    return COUNTRY_DISPLAY_ALIASES.get(
        _normalize_key(country),
        country,
    )


def _parse_excel_date_value(value: Any) -> pd.Timestamp:
    if value is None:
        return pd.NaT

    if isinstance(value, pd.Timestamp):
        return value.normalize()

    if isinstance(value, datetime):
        return pd.Timestamp(value).normalize()

    if isinstance(value, date):
        return pd.Timestamp(value).normalize()

    if isinstance(value, (int, float, np.integer, np.floating)):
        if pd.isna(value):
            return pd.NaT

        try:
            return (
                pd.Timestamp("1899-12-30")
                + pd.to_timedelta(float(value), unit="D")
            ).normalize()
        except Exception:
            return pd.NaT

    text = _clean_text(value)
    if not text:
        return pd.NaT

    parsed = pd.to_datetime(
        text,
        errors="coerce",
        dayfirst=True,
    )

    if pd.isna(parsed):
        return pd.NaT

    return pd.Timestamp(parsed).normalize()


def _parse_excel_dates(series: pd.Series) -> pd.Series:
    return series.map(_parse_excel_date_value)


def _format_time_value(value: Any) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime)):
        return value.strftime("%H:%M")

    if isinstance(value, time):
        return value.strftime("%H:%M")

    if isinstance(value, (int, float, np.integer, np.floating)):
        try:
            fraction = float(value) % 1
            total_minutes = int(
                round(fraction * 24 * 60)
            ) % (24 * 60)

            hours, minutes = divmod(total_minutes, 60)
            return f"{hours:02d}:{minutes:02d}"
        except Exception:
            return _clean_text(value) or "—"

    text = _clean_text(value)
    if not text:
        return "—"

    parsed = pd.to_datetime(text, errors="coerce")

    if pd.notna(parsed):
        return pd.Timestamp(parsed).strftime("%H:%M")

    return text


def _time_sort_value(value: Any) -> int:
    formatted = _format_time_value(value)
    match = re.match(r"^(\d{1,2}):(\d{2})$", formatted)

    if not match:
        return 24 * 60 + 1

    return int(match.group(1)) * 60 + int(match.group(2))


def _format_calendar_value(value: Any) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    if isinstance(value, (pd.Timestamp, datetime, date)):
        parsed = pd.Timestamp(value)

        if parsed.time() == time(0, 0):
            return parsed.strftime("%d/%m/%Y")

        return parsed.strftime("%d/%m/%Y %H:%M")

    if isinstance(value, (np.integer, int)):
        return f"{int(value):,}".replace(",", " ")

    if isinstance(value, (np.floating, float)):
        number = float(value)

        if not np.isfinite(number):
            return "—"

        if number.is_integer():
            return f"{int(number):,}".replace(",", " ")

        return (
            f"{number:,.4f}"
            .rstrip("0")
            .rstrip(".")
            .replace(",", " ")
        )

    text = _clean_text(value)
    return text or "—"

def _format_scaled_value(
    value: Any,
    scaling_factor: Any,
) -> str:
    """
    Ajoute le Scaling Factor à la valeur affichée.

    Exemples :
    - value=54.5, scaling="%"  -> "54.5%"
    - value=65, scaling="k"    -> "65 k"
    - value=2.3, scaling="M"   -> "2.3 M"
    - scaling vide             -> "54.5"
    """
    formatted_value = _format_calendar_value(value)

    if formatted_value == "—":
        return "—"

    scaling = _clean_text(scaling_factor)

    if not scaling or scaling == "—":
        return formatted_value

    # Évite de répéter une unité déjà présente dans la valeur.
    if formatted_value.casefold().endswith(scaling.casefold()):
        return formatted_value

    # Les symboles sont collés à la valeur.
    if scaling in {"%", "‰", "bp", "bps"}:
        return f"{formatted_value}{scaling}"

    # Les multiplicateurs et unités sont séparés par une espace.
    return f"{formatted_value} {scaling}"

def _format_full_date(value: pd.Timestamp) -> str:
    timestamp = pd.Timestamp(value)

    return (
        f"{WEEKDAY_NAMES[timestamp.weekday()]} "
        f"{timestamp.day} "
        f"{MONTH_NAMES[timestamp.month]} "
        f"{timestamp.year}"
    )


def _format_short_date(value: pd.Timestamp) -> str:
    return pd.Timestamp(value).strftime("%d/%m/%Y")


def _week_range_label(value: pd.Timestamp) -> str:
    timestamp = pd.Timestamp(value).normalize()
    monday = timestamp - pd.Timedelta(days=timestamp.weekday())
    sunday = monday + pd.Timedelta(days=6)

    if monday.month == sunday.month:
        return (
            f"Week {monday.isocalendar().week} · "
            f"{monday.day}–{sunday.day} "
            f"{MONTH_NAMES[monday.month]} {monday.year}"
        )

    return (
        f"Week {monday.isocalendar().week} · "
        f"{monday.day} {MONTH_NAMES[monday.month]} – "
        f"{sunday.day} {MONTH_NAMES[sunday.month]} "
        f"{sunday.year}"
    )


def _query_param_value(
    key: str,
    default: str = "",
) -> str:
    try:
        value = st.query_params.get(key, default)

        if isinstance(value, list):
            return str(value[0]) if value else default

        return str(value)
    except Exception:
        return default


def _parse_query_date(
    key: str,
    default: pd.Timestamp,
) -> pd.Timestamp:
    raw = _query_param_value(key)

    if not raw:
        return default.normalize()

    parsed = pd.to_datetime(raw, errors="coerce")

    if pd.isna(parsed):
        return default.normalize()

    return pd.Timestamp(parsed).normalize()


def _parse_country_query(
    options: list[str],
) -> list[str]:
    raw = _query_param_value(
        FILTER_QUERY_KEYS["countries"],
        "",
    )

    if not raw:
        return options

    selected = [
        item
        for item in raw.split("|||")
        if item in options
    ]

    return selected if selected else options


# =============================================================================
# DATA LOADING
# =============================================================================
@st.cache_data(show_spinner=False)
def load_economic_calendar(
    path_str: str,
    sheet_name: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Read Excel columns A:J.

    Excel row 1 contains headers. Data therefore starts automatically on
    Excel row 2 with header=0.
    """
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Economic Calendar file not found: {path}"
        )

    raw = pd.read_excel(
        path,
        sheet_name=sheet_name,
        engine="openpyxl",
        header=0,
        usecols="A:J",
        dtype=object,
    )

    raw = raw.dropna(axis=0, how="all").copy()
    raw.columns = [
        _clean_text(column)
        for column in raw.columns
    ]

    missing_columns = [
        column
        for column in EXPECTED_COLUMNS
        if column not in raw.columns
    ]

    if missing_columns:
        raise ValueError(
            f"Missing columns in worksheet '{sheet_name}': "
            + ", ".join(missing_columns)
        )

    calendar = raw[EXPECTED_COLUMNS].copy()

    calendar["Date"] = _parse_excel_dates(
        calendar["Date"]
    )
    calendar["Country"] = calendar["Country"].map(
        _display_country
    )
    calendar["Time display"] = calendar["Time"].map(
        _format_time_value
    )
    calendar["Time sort"] = calendar["Time"].map(
        _time_sort_value
    )
    calendar["Event"] = calendar["Event"].map(
        _clean_text
    )
    calendar["Period"] = calendar["Period"].map(
        _clean_text
    )

    calendar = calendar[
        calendar["Date"].notna()
        & calendar["Event"].str.len().gt(0)
    ].copy()

    calendar = (
        calendar.sort_values(
            ["Date", "Time sort", "Country", "Event"],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    return calendar


# =============================================================================
# FLAGS
# =============================================================================
@st.cache_data(show_spinner=False)
def _flag_data_uri(
    path_str: str,
    mtime: float,
) -> str:
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        return ""

    try:
        encoded = base64.b64encode(
            path.read_bytes()
        ).decode("ascii")
    except OSError:
        return ""

    return f"data:image/png;base64,{encoded}"


def _country_flag_code(country: str) -> str | None:
    normalized = _normalize_key(country)

    if normalized in COUNTRY_FLAG_ALIASES:
        return COUNTRY_FLAG_ALIASES[normalized]

    compact_name = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        country,
    ).strip("_")

    return compact_name or None


def _country_flag_uri(
    country: str,
    flags_dir: Path,
) -> str:
    flag_code = _country_flag_code(country)

    if not flag_code:
        return ""

    candidates = [
        flags_dir / f"{flag_code}.png",
        flags_dir / f"{flag_code.upper()}.png",
        flags_dir / f"{flag_code.lower()}.png",
    ]

    for candidate in candidates:
        if candidate.exists():
            return _flag_data_uri(
                str(candidate),
                _file_mtime(candidate),
            )

    return ""


# =============================================================================
# PAGE CSS
# =============================================================================
def apply_economic_calendar_css() -> None:
    st.markdown(
        """
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {
  background:
    radial-gradient(circle at 12% 10%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 78% 16%, rgba(57,178,182,0.10), transparent 20%),
    radial-gradient(circle at 50% 90%, rgba(0,160,227,0.06), transparent 24%),
    linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
  color: #F4FAFF !important;
}

[data-testid="stHeader"] {
  background: transparent !important;
}

.block-container {
  max-width: 1560px;
  padding-top: 1rem;
  padding-bottom: 2rem;
}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(
      180deg,
      rgba(10,16,28,0.96),
      rgba(8,12,22,0.94)
    ) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div {
  color: rgba(244,250,255,0.92) !important;
}

.ec-hero {
  width: min(100%, 1120px);
  margin: 0.2rem auto 1rem;
  padding: 1.35rem 1.5rem 1.15rem;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 28px;
  background:
    radial-gradient(
      circle at 20% 20%,
      rgba(0,160,227,0.18),
      transparent 18%
    ),
    radial-gradient(
      circle at 80% 20%,
      rgba(57,178,182,0.10),
      transparent 16%
    ),
    linear-gradient(
      180deg,
      rgba(11,17,30,0.82),
      rgba(7,13,25,0.64)
    );
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}

.ec-hero-title {
  margin: 0;
  color: #F4FAFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 0.98;
  letter-spacing: -0.05em;
}

.ec-hero-subtitle {
  margin-top: 0.55rem;
  color: rgba(244,250,255,0.68);
  font-size: 0.95rem;
  line-height: 1.5;
}

.ec-summary-grid {
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 0.75rem;
  margin-bottom: 0.85rem;
}

.ec-summary-card {
  padding: 0.9rem 1rem;
  border: 1px solid rgba(0,160,227,0.20);
  border-radius: 16px;
  background:
    linear-gradient(
      180deg,
      rgba(22,31,48,0.86),
      rgba(12,18,31,0.82)
    );
  box-shadow: 0 10px 28px rgba(0,0,0,0.24);
}

.ec-summary-label {
  color: rgba(244,250,255,0.64);
  font-size: 0.78rem;
}

.ec-summary-value {
  margin-top: 0.3rem;
  color: #F4FAFF;
  font-size: 1.22rem;
  font-weight: 850;
}

.ec-caption {
  margin-bottom: 0.7rem;
  color: rgba(244,250,255,0.62);
  font-size: 0.78rem;
}

@media (max-width: 900px) {
  .ec-summary-grid {
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }
}
</style>
""",
        unsafe_allow_html=True,
    )


def _render_hero() -> None:
    st.markdown(
        """
<div class="ec-hero">
  <div class="ec-hero-title">Economic Calendar</div>
  <div class="ec-hero-subtitle">
    Macroeconomic events grouped by publication date and sorted by time.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _render_summary(calendar: pd.DataFrame) -> None:
    if calendar.empty:
        return

    first_date = pd.Timestamp(calendar["Date"].min())
    last_date = pd.Timestamp(calendar["Date"].max())

    st.markdown(
        f"""
<div class="ec-summary-grid">
  <div class="ec-summary-card">
    <div class="ec-summary-label">Events</div>
    <div class="ec-summary-value">{len(calendar):,}</div>
  </div>

  <div class="ec-summary-card">
    <div class="ec-summary-label">Countries / zones</div>
    <div class="ec-summary-value">{calendar["Country"].nunique():,}</div>
  </div>

  <div class="ec-summary-card">
    <div class="ec-summary-label">Publication days</div>
    <div class="ec-summary-value">{calendar["Date"].nunique():,}</div>
  </div>

  <div class="ec-summary-card">
    <div class="ec-summary-label">Selected period</div>
    <div class="ec-summary-value">
      {_format_short_date(first_date)}
      →
      {_format_short_date(last_date)}
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# HTML FILTERS
# =============================================================================
def _build_filters_html(
    *,
    minimum_date: pd.Timestamp,
    maximum_date: pd.Timestamp,
    selected_start: pd.Timestamp,
    selected_end: pd.Timestamp,
    country_options: list[str],
    selected_countries: list[str],
    selected_search: str,
) -> str:
    countries_html: list[str] = []

    for country in country_options:
        checked = (
            "checked"
            if country in selected_countries
            else ""
        )

        countries_html.append(
            f"""
<label class="ecf-country-row">
  <span class="ecf-checkbox-wrap">
    <input
      type="checkbox"
      value="{html.escape(country, quote=True)}"
      {checked}
    >
    <span class="ecf-checkbox"></span>
  </span>
  <span class="ecf-country-label">
    {html.escape(country)}
  </span>
</label>
"""
        )

    selected_count = len(selected_countries)
    total_count = len(country_options)

    if selected_count == total_count:
        countries_summary = "All countries / zones"
    elif selected_count == 0:
        countries_summary = "No country selected"
    else:
        countries_summary = (
            f"{selected_count} countries / zones"
        )

    state_json = json.dumps(
        {
            "start": selected_start.strftime("%Y-%m-%d"),
            "end": selected_end.strftime("%Y-%m-%d"),
            "countries": selected_countries,
            "search": selected_search,
        },
        ensure_ascii=False,
    ).replace("</", "<\\/")

    query_keys_json = json.dumps(
        FILTER_QUERY_KEYS,
        ensure_ascii=False,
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
  margin: 0;
  padding: 0;
  overflow-x: hidden;
  background: transparent;
  color: #F4FAFF;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.ecf-shell {{
  width: 100%;
  padding: 2px 4px 10px;
}}

.ecf-toolbar {{
  display: flex;
  gap: 7px;
  margin-bottom: 12px;
}}

.ecf-button {{
  min-height: 34px;
  padding: 0 12px;
  border: 1px solid rgba(0,160,227,0.38);
  border-radius: 10px;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.92),
      rgba(0,79,159,0.90)
    );
  color: #FFFFFF;
  font-size: 12px;
  font-weight: 800;
  cursor: pointer;
}}

.ecf-button:hover {{
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,1),
      rgba(0,79,159,1)
    );
}}

.ecf-button-secondary {{
  background: rgba(255,255,255,0.04);
  border-color: rgba(255,255,255,0.13);
  color: rgba(244,250,255,0.78);
}}

.ecf-button-secondary:hover {{
  background: rgba(0,160,227,0.12);
  border-color: rgba(0,160,227,0.32);
}}

.ecf-field {{
  margin-bottom: 12px;
}}

.ecf-label {{
  display: block;
  margin-bottom: 6px;
  color: rgba(244,250,255,0.76);
  font-size: 12px;
  font-weight: 800;
}}

.ecf-date-grid {{
  display: grid;
  grid-template-columns: 1fr 1fr;
  gap: 7px;
}}

.ecf-input {{
  width: 100%;
  min-height: 43px;
  padding: 0 11px;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 11px;
  outline: none;
  background: rgba(14,20,34,0.96);
  color: #F4FAFF;
  font-family: inherit;
  font-size: 12px;
}}

.ecf-input:focus {{
  border-color: rgba(0,160,227,0.72);
  box-shadow: 0 0 0 2px rgba(0,160,227,0.10);
}}

.ecf-input::placeholder {{
  color: rgba(244,250,255,0.36);
}}

.ecf-input[type="date"] {{
  color-scheme: dark;
}}

.ecf-dropdown {{
  position: relative;
}}

.ecf-trigger {{
  width: 100%;
  min-height: 44px;
  padding: 0 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 8px;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 11px;
  outline: none;
  background: rgba(14,20,34,0.96);
  color: #F4FAFF;
  cursor: pointer;
}}

.ecf-trigger-text {{
  overflow: hidden;
  font-size: 12px;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.ecf-chevron {{
  flex: 0 0 auto;
  width: 14px;
  height: 14px;
  transition: transform 0.18s ease;
}}

.ecf-dropdown.open .ecf-chevron {{
  transform: rotate(180deg);
}}

.ecf-panel {{
  display: none;
  margin-top: 5px;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.28);
  border-radius: 11px;
  background: rgba(8,13,24,0.98);
  box-shadow: 0 16px 40px rgba(0,0,0,0.42);
}}

.ecf-dropdown.open .ecf-panel {{
  display: block;
}}

.ecf-panel-actions {{
  display: flex;
  gap: 6px;
  padding: 7px;
  border-bottom: 1px solid rgba(255,255,255,0.07);
}}

.ecf-panel-button {{
  flex: 1;
  padding: 5px 7px;
  border: 1px solid rgba(0,160,227,0.25);
  border-radius: 8px;
  background: rgba(0,160,227,0.08);
  color: rgba(244,250,255,0.82);
  font-size: 10px;
  font-weight: 750;
  cursor: pointer;
}}

.ecf-country-list {{
  max-height: 250px;
  padding: 5px 0;
  overflow-y: auto;
}}

.ecf-country-row {{
  display: flex;
  align-items: center;
  gap: 9px;
  padding: 7px 11px;
  cursor: pointer;
}}

.ecf-country-row:hover {{
  background: rgba(0,160,227,0.09);
}}

.ecf-checkbox-wrap {{
  position: relative;
  flex: 0 0 auto;
  width: 16px;
  height: 16px;
}}

.ecf-checkbox-wrap input {{
  position: absolute;
  opacity: 0;
  width: 0;
  height: 0;
}}

.ecf-checkbox {{
  position: absolute;
  inset: 0;
  border: 1.5px solid rgba(0,160,227,0.60);
  border-radius: 4px;
  background: transparent;
}}

.ecf-checkbox-wrap input:checked + .ecf-checkbox {{
  border-color: #00A0E3;
  background: #00A0E3;
}}

.ecf-checkbox-wrap input:checked + .ecf-checkbox::after {{
  content: "";
  position: absolute;
  left: 4px;
  top: 1px;
  width: 5px;
  height: 9px;
  border: 2px solid #FFFFFF;
  border-top: none;
  border-left: none;
  transform: rotate(45deg);
}}

.ecf-country-label {{
  color: rgba(244,250,255,0.86);
  font-size: 12px;
}}

.ecf-hint {{
  color: rgba(244,250,255,0.48);
  font-size: 10px;
  line-height: 1.4;
}}
</style>
</head>

<body>
<div class="ecf-shell">
  <div class="ecf-toolbar">
    <button
      type="button"
      class="ecf-button"
      id="ecf-apply"
    >
      Apply
    </button>

    <button
      type="button"
      class="ecf-button ecf-button-secondary"
      id="ecf-reset"
    >
      Today
    </button>

    <button
      type="button"
      class="ecf-button ecf-button-secondary"
      id="ecf-clear"
    >
      Clear
    </button>
  </div>

  <div class="ecf-field">
    <label class="ecf-label">Publication period</label>

    <div class="ecf-date-grid">
      <input
        id="ecf-start"
        class="ecf-input"
        type="date"
        value="{selected_start:%Y-%m-%d}"
        min="{minimum_date:%Y-%m-%d}"
        max="{maximum_date:%Y-%m-%d}"
      >

      <input
        id="ecf-end"
        class="ecf-input"
        type="date"
        value="{selected_end:%Y-%m-%d}"
        min="{minimum_date:%Y-%m-%d}"
        max="{maximum_date:%Y-%m-%d}"
      >
    </div>
  </div>

  <div class="ecf-field">
    <label class="ecf-label">Countries / zones</label>

    <div class="ecf-dropdown" id="ecf-dropdown">
      <button
        type="button"
        class="ecf-trigger"
        id="ecf-trigger"
      >
        <span
          class="ecf-trigger-text"
          id="ecf-country-summary"
        >
          {html.escape(countries_summary)}
        </span>

        <svg
          class="ecf-chevron"
          viewBox="0 0 20 20"
          fill="none"
        >
          <path
            d="M5 7.5L10 12.5L15 7.5"
            stroke="currentColor"
            stroke-width="1.8"
            stroke-linecap="round"
            stroke-linejoin="round"
          />
        </svg>
      </button>

      <div class="ecf-panel">
        <div class="ecf-panel-actions">
          <button
            type="button"
            class="ecf-panel-button"
            id="ecf-select-all"
          >
            Select all
          </button>

          <button
            type="button"
            class="ecf-panel-button"
            id="ecf-select-none"
          >
            Select none
          </button>
        </div>

        <div
          class="ecf-country-list"
          id="ecf-country-list"
        >
          {''.join(countries_html)}
        </div>
      </div>
    </div>
  </div>

  <div class="ecf-field">
    <label class="ecf-label">Search event</label>

    <input
      id="ecf-search"
      class="ecf-input"
      type="text"
      value="{html.escape(selected_search, quote=True)}"
      placeholder="PMI, inflation, employment…"
    >
  </div>

  <div class="ecf-hint">
    Filters are applied when you click Apply. The calendar opens automatically
    on today's events, or on the nearest upcoming publication day.
  </div>
</div>

<script>
(function () {{
  "use strict";

  const STATE = {state_json};
  const QUERY_KEYS = {query_keys_json};
  const ALL_COUNTRIES = {json.dumps(country_options, ensure_ascii=False)};

  const dropdown = document.getElementById("ecf-dropdown");
  const trigger = document.getElementById("ecf-trigger");
  const summary = document.getElementById("ecf-country-summary");
  const startInput = document.getElementById("ecf-start");
  const endInput = document.getElementById("ecf-end");
  const searchInput = document.getElementById("ecf-search");

  function getCheckboxes() {{
    return Array.from(
      document.querySelectorAll(
        '#ecf-country-list input[type="checkbox"]'
      )
    );
  }}

  function getSelectedCountries() {{
    return getCheckboxes()
      .filter(function (checkbox) {{
        return checkbox.checked;
      }})
      .map(function (checkbox) {{
        return checkbox.value;
      }});
  }}

  function refreshCountrySummary() {{
    const selected = getSelectedCountries();

    if (selected.length === ALL_COUNTRIES.length) {{
      summary.textContent = "All countries / zones";
    }} else if (selected.length === 0) {{
      summary.textContent = "No country selected";
    }} else {{
      summary.textContent =
        selected.length + " countries / zones";
    }}
  }}

  function updateParentUrl(values) {{
    try {{
      const parentWindow = window.parent;
      const parentDocument = parentWindow.document;
      const url = new URL(parentWindow.location.href);

      url.searchParams.set(
        QUERY_KEYS.start,
        values.start
      );
      url.searchParams.set(
        QUERY_KEYS.end,
        values.end
      );
      url.searchParams.set(
        QUERY_KEYS.countries,
        values.countries.join("|||")
      );

      if (values.search) {{
        url.searchParams.set(
          QUERY_KEYS.search,
          values.search
        );
      }} else {{
        url.searchParams.delete(
          QUERY_KEYS.search
        );
      }}

      parentWindow.history.replaceState(
        null,
        "",
        url.toString()
      );

      const link = parentDocument.createElement("a");
      link.href = url.toString();
      link.style.display = "none";

      parentDocument.body.appendChild(link);
      link.click();
      link.remove();
    }} catch (error) {{
      console.warn(
        "Economic Calendar filter navigation error:",
        error
      );
    }}
  }}

  trigger.addEventListener("click", function () {{
    dropdown.classList.toggle("open");
  }});

  document.addEventListener("click", function (event) {{
    if (!event.target.closest("#ecf-dropdown")) {{
      dropdown.classList.remove("open");
    }}
  }});

  getCheckboxes().forEach(function (checkbox) {{
    checkbox.addEventListener(
      "change",
      refreshCountrySummary
    );
  }});

  document
    .getElementById("ecf-select-all")
    .addEventListener("click", function () {{
      getCheckboxes().forEach(function (checkbox) {{
        checkbox.checked = true;
      }});

      refreshCountrySummary();
    }});

  document
    .getElementById("ecf-select-none")
    .addEventListener("click", function () {{
      getCheckboxes().forEach(function (checkbox) {{
        checkbox.checked = false;
      }});

      refreshCountrySummary();
    }});

  document
    .getElementById("ecf-apply")
    .addEventListener("click", function () {{
      let start = startInput.value;
      let end = endInput.value;

      if (start && end && start > end) {{
        const temporary = start;
        start = end;
        end = temporary;
      }}

      updateParentUrl({{
        start: start,
        end: end,
        countries: getSelectedCountries(),
        search: searchInput.value.trim(),
      }});
    }});

  document
    .getElementById("ecf-reset")
    .addEventListener("click", function () {{
      const today = new Date();
      const todayIso = [
        today.getFullYear(),
        String(today.getMonth() + 1).padStart(2, "0"),
        String(today.getDate()).padStart(2, "0"),
      ].join("-");

      const endDate = new Date(today);
      endDate.setDate(endDate.getDate() + 30);

      const endIso = [
        endDate.getFullYear(),
        String(endDate.getMonth() + 1).padStart(2, "0"),
        String(endDate.getDate()).padStart(2, "0"),
      ].join("-");

      updateParentUrl({{
        start: todayIso,
        end: endIso,
        countries: ALL_COUNTRIES.slice(),
        search: "",
      }});
    }});

  document
    .getElementById("ecf-clear")
    .addEventListener("click", function () {{
      try {{
        const parentWindow = window.parent;
        const parentDocument = parentWindow.document;
        const url = new URL(parentWindow.location.href);

        Object.keys(QUERY_KEYS).forEach(function (name) {{
          url.searchParams.delete(QUERY_KEYS[name]);
        }});

        parentWindow.history.replaceState(
          null,
          "",
          url.toString()
        );

        const link = parentDocument.createElement("a");
        link.href = url.toString();
        link.style.display = "none";

        parentDocument.body.appendChild(link);
        link.click();
        link.remove();
      }} catch (error) {{
        console.warn(
          "Economic Calendar clear error:",
          error
        );
      }}
    }});

  searchInput.addEventListener(
    "keydown",
    function (event) {{
      if (event.key === "Enter") {{
        event.preventDefault();
        document
          .getElementById("ecf-apply")
          .click();
      }}
    }}
  );

  refreshCountrySummary();
}})();
</script>
</body>
</html>"""


def _render_html_filters(
    *,
    minimum_date: pd.Timestamp,
    maximum_date: pd.Timestamp,
    selected_start: pd.Timestamp,
    selected_end: pd.Timestamp,
    country_options: list[str],
    selected_countries: list[str],
    selected_search: str,
) -> None:
    html_content = _build_filters_html(
        minimum_date=minimum_date,
        maximum_date=maximum_date,
        selected_start=selected_start,
        selected_end=selected_end,
        country_options=country_options,
        selected_countries=selected_countries,
        selected_search=selected_search,
    )

    estimated_height = min(
        760,
        330 + len(country_options) * 28,
    )

    with st.sidebar:
        st.divider()
        st.subheader("Economic Calendar")
        st.caption(f"Sheet: {CALENDAR_SHEET_NAME}")

        components.html(
            html_content,
            height=estimated_height,
            scrolling=True,
        )


# =============================================================================
# SVG TABLE
# =============================================================================
def _svg_escape(value: Any) -> str:
    return html.escape(
        _format_calendar_value(value),
        quote=True,
    )


def _svg_text_lines(
    value: Any,
    max_chars: int,
    max_lines: int,
) -> list[str]:
    text = _format_calendar_value(value)

    if not text:
        return ["—"]

    words = text.split()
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
            continue

        if current:
            lines.append(current)

        current = word

        if len(lines) >= max_lines:
            break

    if current and len(lines) < max_lines:
        lines.append(current)

    if not lines:
        lines = [text[:max_chars]]

    if len(" ".join(lines)) < len(text):
        last = lines[-1]

        if len(last) >= max_chars:
            last = last[: max_chars - 1]

        lines[-1] = f"{last.rstrip()}…"

    return lines[:max_lines]


def _svg_multiline_text(
    *,
    x: float,
    y: float,
    text: Any,
    max_chars: int,
    max_lines: int,
    anchor: str,
    fill: str,
    font_size: int,
    font_weight: int,
    line_height: int = 15,
) -> str:
    lines = _svg_text_lines(
        text,
        max_chars=max_chars,
        max_lines=max_lines,
    )

    start_y = y - ((len(lines) - 1) * line_height / 2)

    tspans = "".join(
        (
            f'<tspan x="{x:.1f}" '
            f'y="{start_y + index * line_height:.1f}">'
            f"{html.escape(line)}"
            "</tspan>"
        )
        for index, line in enumerate(lines)
    )

    return (
        f'<text x="{x:.1f}" y="{y:.1f}" '
        f'text-anchor="{anchor}" '
        f'dominant-baseline="middle" '
        f'font-size="{font_size}" '
        f'font-weight="{font_weight}" '
        f'fill="{fill}">'
        f"{tspans}"
        "</text>"
    )


def _build_day_svg(
    day_data: pd.DataFrame,
    flags_dir: Path,
    day_key: str,
) -> tuple[str, int, int]:
    table_width = sum(
        int(column["width"])
        for column in SVG_COLUMNS
    )

    header_height = 48
    row_height = 58
    body_height = max(1, len(day_data)) * row_height
    total_height = header_height + body_height

    x_positions: list[int] = []
    current_x = 0

    for column in SVG_COLUMNS:
        x_positions.append(current_x)
        current_x += int(column["width"])

    svg_parts: list[str] = [
        (
            f'<svg id="svg-{day_key}" '
            f'xmlns="http://www.w3.org/2000/svg" '
            f'width="{table_width}" '
            f'height="{total_height}" '
            f'viewBox="0 0 {table_width} {total_height}" '
            f'role="table">'
        ),
        """
<defs>
  <linearGradient id="headerGradient" x1="0" y1="0" x2="0" y2="1">
    <stop offset="0%" stop-color="#101A2B"/>
    <stop offset="100%" stop-color="#0A1120"/>
  </linearGradient>

  <filter id="rowGlow" x="-10%" y="-30%" width="120%" height="160%">
    <feGaussianBlur stdDeviation="3" result="blur"/>
    <feMerge>
      <feMergeNode in="blur"/>
      <feMergeNode in="SourceGraphic"/>
    </feMerge>
  </filter>
</defs>
""",
        (
            f'<rect x="0" y="0" '
            f'width="{table_width}" '
            f'height="{header_height}" '
            f'fill="url(#headerGradient)"/>'
        ),
    ]

    for index, column in enumerate(SVG_COLUMNS):
        x_start = x_positions[index]
        width = int(column["width"])
        align = column["align"]

        if align == "right":
            text_x = x_start + width - 12
            anchor = "end"
        else:
            text_x = x_start + 12
            anchor = "start"

        svg_parts.append(
            f'<text x="{text_x}" '
            f'y="{header_height / 2 + 1}" '
            f'text-anchor="{anchor}" '
            f'dominant-baseline="middle" '
            f'font-size="10" '
            f'font-weight="850" '
            f'letter-spacing="0.6" '
            f'fill="rgba(244,250,255,0.66)">'
            f'{html.escape(str(column["label"]))}'
            f"</text>"
        )

        if index > 0:
            svg_parts.append(
                f'<line x1="{x_start}" y1="0" '
                f'x2="{x_start}" y2="{total_height}" '
                f'stroke="rgba(255,255,255,0.045)" '
                f'stroke-width="1"/>'
            )

    svg_parts.append(
        f'<line x1="0" y1="{header_height}" '
        f'x2="{table_width}" y2="{header_height}" '
        f'stroke="rgba(0,160,227,0.28)" '
        f'stroke-width="1"/>'
    )

    for row_index, (_, row) in enumerate(
        day_data.reset_index(drop=True).iterrows()
    ):
        y_start = header_height + row_index * row_height
        y_center = y_start + row_height / 2

        background = (
            "rgba(255,255,255,0.028)"
            if row_index % 2
            else "rgba(255,255,255,0.012)"
        )

        svg_parts.append(
            f'<g class="ec-svg-row" '
            f'data-row="{row_index}">'
            f'<rect class="ec-svg-row-bg" '
            f'x="0" y="{y_start}" '
            f'width="{table_width}" '
            f'height="{row_height}" '
            f'fill="{background}"/>'
        )

        time_x = x_positions[0] + 12
        svg_parts.append(
            _svg_multiline_text(
                x=time_x,
                y=y_center,
                text=row.get("Time display", "—"),
                max_chars=8,
                max_lines=1,
                anchor="start",
                fill="#DDF7FF",
                font_size=12,
                font_weight=850,
            )
        )

        country = _clean_text(
            row.get("Country")
        ) or "Unknown"

        country_x = x_positions[1] + 12
        flag_uri = _country_flag_uri(
            country,
            flags_dir,
        )

        if flag_uri:
            svg_parts.append(
                f'<image href="{flag_uri}" '
                f'x="{country_x}" '
                f'y="{y_center - 7}" '
                f'width="20" height="14" '
                f'preserveAspectRatio="xMidYMid meet"/>'
            )
        else:
            svg_parts.append(
                f'<rect x="{country_x}" '
                f'y="{y_center - 7}" '
                f'width="20" height="14" '
                f'rx="2" '
                f'fill="rgba(255,255,255,0.05)" '
                f'stroke="rgba(0,160,227,0.20)" '
                f'stroke-width="1"/>'
            )

        svg_parts.append(
            _svg_multiline_text(
                x=country_x + 29,
                y=y_center,
                text=country,
                max_chars=22,
                max_lines=2,
                anchor="start",
                fill="#F4FAFF",
                font_size=12,
                font_weight=750,
            )
        )

        svg_parts.append(
            _svg_multiline_text(
                x=x_positions[2] + 12,
                y=y_center,
                text=row.get("Event"),
                max_chars=51,
                max_lines=2,
                anchor="start",
                fill="#FFFFFF",
                font_size=12,
                font_weight=700,
            )
        )

        svg_parts.append(
            _svg_multiline_text(
                x=x_positions[3] + 12,
                y=y_center,
                text=row.get("Period"),
                max_chars=13,
                max_lines=2,
                anchor="start",
                fill="rgba(244,250,255,0.70)",
                font_size=11,
                font_weight=650,
            )
        )

        scaling_factor = row.get("Scaling Factor")

        value_columns = [
            # Scaling Factor intégré directement à ces trois valeurs.
            (
                "Forecast",
                4,
                "rgba(244,250,255,0.88)",
                True,
            ),
            (
                "Actual",
                5,
                "#9BE4FF",
                True,
            ),
            (
                "Prior",
                6,
                "rgba(244,250,255,0.88)",
                True,
            ),
            # Revision reste inchangée.
            (
                "Revision",
                7,
                "#F59E0B",
                False,
            ),
        ]

        for (
            key,
            column_index,
            color,
            apply_scaling,
        ) in value_columns:
            column = SVG_COLUMNS[column_index]

            text_x = (
                x_positions[column_index]
                + int(column["width"])
                - 12
            )

            display_value = (
                _format_scaled_value(
                    row.get(key),
                    scaling_factor,
                )
                if apply_scaling
                else _format_calendar_value(row.get(key))
            )

            svg_parts.append(
                _svg_multiline_text(
                    x=text_x,
                    y=y_center,
                    text=display_value,
                    max_chars=16,
                    max_lines=2,
                    anchor="end",
                    fill=color,
                    font_size=11,
                    font_weight=800,
                )
            )


        svg_parts.append(
            f'<line x1="0" '
            f'y1="{y_start + row_height}" '
            f'x2="{table_width}" '
            f'y2="{y_start + row_height}" '
            f'stroke="rgba(255,255,255,0.055)" '
            f'stroke-width="1"/>'
            "</g>"
        )

    svg_parts.append("</svg>")

    return "".join(svg_parts), table_width, total_height


def _determine_scroll_target(
    filtered_calendar: pd.DataFrame,
) -> str | None:
    if filtered_calendar.empty:
        return None

    today = pd.Timestamp.today().normalize()
    available_dates = pd.DatetimeIndex(
        sorted(
            pd.to_datetime(
                filtered_calendar["Date"],
                errors="coerce",
            )
            .dropna()
            .dt.normalize()
            .unique()
        )
    )

    if available_dates.empty:
        return None

    if today in available_dates:
        target = today
    else:
        upcoming = available_dates[
            available_dates >= today
        ]

        if len(upcoming):
            target = pd.Timestamp(upcoming.min())
        else:
            target = pd.Timestamp(available_dates.max())

    return target.strftime("%Y-%m-%d")


def _build_calendar_svg_component(
    calendar: pd.DataFrame,
    flags_dir: Path,
) -> str:
    if calendar.empty:
        return """<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
body {
  margin: 0;
  padding: 20px;
  background: transparent;
  color: rgba(244,250,255,0.68);
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}
.empty {
  padding: 24px;
  border: 1px solid rgba(0,160,227,0.18);
  border-radius: 16px;
  background: rgba(11,17,30,0.82);
  text-align: center;
}
</style>
</head>
<body>
  <div class="empty">
    No economic events match the selected filters.
  </div>
</body>
</html>"""

    day_cards: list[str] = []

    for event_date, day_data in calendar.groupby(
        "Date",
        sort=True,
    ):
        event_timestamp = pd.Timestamp(event_date)
        day_key = event_timestamp.strftime("%Y-%m-%d")

        svg_table, table_width, svg_height = _build_day_svg(
            day_data,
            flags_dir,
            day_key,
        )

        count = len(day_data)

        day_cards.append(
            f"""
<section
  class="ec-day-card"
  id="day-{day_key}"
  data-date="{day_key}"
>
  <div class="ec-day-header">
    <div>
      <div class="ec-day-title">
        {html.escape(_format_full_date(event_timestamp))}
      </div>

      <div class="ec-week-title">
        {html.escape(_week_range_label(event_timestamp))}
      </div>
    </div>

    <div class="ec-day-actions">
      <span class="ec-event-count">
        {count} event{"s" if count != 1 else ""}
      </span>

      <button
        type="button"
        class="ec-action-button"
        data-download-svg="svg-{day_key}"
        data-file="economic_calendar_{day_key}.svg"
        title="Download SVG"
      >
        SVG
      </button>
    </div>
  </div>

  <div class="ec-svg-scroll">
    <div
      class="ec-svg-inner"
      style="min-width:{table_width}px;height:{svg_height}px;"
    >
      {svg_table}
    </div>
  </div>
</section>
"""
        )

    target_date = _determine_scroll_target(calendar)
    target_json = json.dumps(target_date)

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
  height: 100%;
  margin: 0;
  overflow: hidden;
  background: transparent;
  color: #F4FAFF;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.ec-calendar-shell {{
  position: relative;
  width: 100%;
  height: 100vh;
  min-height: 760px;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.16);
  border-radius: 20px;
  background:
    radial-gradient(
      circle at 10% 0%,
      rgba(0,160,227,0.08),
      transparent 18%
    ),
    linear-gradient(
      180deg,
      rgba(11,17,30,0.82),
      rgba(7,12,22,0.72)
    );
  box-shadow:
    0 20px 60px rgba(0,0,0,0.30),
    inset 0 1px 0 rgba(255,255,255,0.03);
}}

.ec-sticky-toolbar {{
  position: sticky;
  top: 0;
  z-index: 30;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  padding: 9px 12px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
  background: rgba(8,13,24,0.94);
  backdrop-filter: blur(16px);
}}

.ec-toolbar-title {{
  color: rgba(244,250,255,0.68);
  font-size: 11px;
  font-weight: 700;
}}

.ec-toolbar-actions {{
  display: flex;
  align-items: center;
  gap: 7px;
}}

.ec-toolbar-button,
.ec-action-button {{
  min-height: 29px;
  padding: 0 10px;
  border: 1px solid rgba(0,160,227,0.30);
  border-radius: 8px;
  background: rgba(0,160,227,0.08);
  color: rgba(244,250,255,0.86);
  font-size: 10px;
  font-weight: 800;
  cursor: pointer;
}}

.ec-toolbar-button:hover,
.ec-action-button:hover {{
  background: rgba(0,160,227,0.18);
  border-color: rgba(0,160,227,0.55);
}}

.ec-calendar-scroll {{
  height: calc(100vh - 49px);
  min-height: 710px;
  padding: 12px;
  overflow: auto;
  scroll-behavior: smooth;
  scrollbar-width: thin;
  scrollbar-color:
    rgba(0,160,227,0.38)
    transparent;
}}

.ec-calendar-scroll::-webkit-scrollbar {{
  width: 7px;
  height: 7px;
}}

.ec-calendar-scroll::-webkit-scrollbar-track {{
  background: transparent;
}}

.ec-calendar-scroll::-webkit-scrollbar-thumb {{
  border-radius: 999px;
  background: rgba(0,160,227,0.38);
}}

.ec-day-card {{
  margin-bottom: 16px;
  overflow: hidden;
  scroll-margin-top: 12px;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(13,20,34,0.96),
      rgba(8,13,24,0.94)
    );
  box-shadow:
    0 18px 46px rgba(0,0,0,0.28),
    inset 0 1px 0 rgba(255,255,255,0.04);
}}

.ec-day-card.is-target-day {{
  border-color: rgba(57,178,182,0.58);
  box-shadow:
    0 20px 54px rgba(0,0,0,0.32),
    0 0 0 1px rgba(57,178,182,0.16),
    0 0 26px rgba(57,178,182,0.08);
}}

.ec-day-header {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 1rem;
  min-height: 76px;
  padding: 12px 16px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
  background:
    linear-gradient(
      90deg,
      rgba(0,79,159,0.50),
      rgba(0,160,227,0.18),
      rgba(57,178,182,0.08)
    );
}}

.ec-day-title {{
  color: #FFFFFF;
  font-size: 15px;
  font-weight: 900;
  letter-spacing: -0.01em;
}}

.ec-week-title {{
  margin-top: 5px;
  color: rgba(244,250,255,0.64);
  font-size: 10px;
}}

.ec-day-actions {{
  display: flex;
  align-items: center;
  gap: 7px;
}}

.ec-event-count {{
  padding: 5px 9px;
  border: 1px solid rgba(0,160,227,0.30);
  border-radius: 999px;
  background: rgba(0,160,227,0.12);
  color: #DDF7FF;
  font-size: 10px;
  font-weight: 850;
}}

.ec-svg-scroll {{
  width: 100%;
  overflow-x: auto;
  scrollbar-width: thin;
  scrollbar-color:
    rgba(0,160,227,0.30)
    transparent;
}}

.ec-svg-inner {{
  display: block;
}}

.ec-svg-inner svg {{
  display: block;
}}

.ec-svg-row {{
  cursor: default;
}}

.ec-svg-row-bg {{
  transition: fill 0.12s ease;
}}

.ec-svg-row:hover .ec-svg-row-bg {{
  fill: rgba(0,160,227,0.10);
}}

.ec-current-marker {{
  color: #8AF0B8;
  font-size: 10px;
  font-weight: 850;
}}
</style>
</head>

<body>
<div class="ec-calendar-shell">
  <div class="ec-sticky-toolbar">
    <div class="ec-toolbar-title">
      Scrollable SVG calendar · automatically positioned on the current day
    </div>

    <div class="ec-toolbar-actions">
      <span
        class="ec-current-marker"
        id="ec-current-marker"
      ></span>

      <button
        type="button"
        class="ec-toolbar-button"
        id="ec-go-today"
      >
        Go to today
      </button>

      <button
        type="button"
        class="ec-toolbar-button"
        id="ec-go-top"
      >
        Top
      </button>
    </div>
  </div>

  <div
    class="ec-calendar-scroll"
    id="ec-calendar-scroll"
  >
    {''.join(day_cards)}
  </div>
</div>

<script>
(function () {{
  "use strict";

  const targetDate = {target_json};
  const scrollContainer = document.getElementById(
    "ec-calendar-scroll"
  );
  const marker = document.getElementById(
    "ec-current-marker"
  );

  function dateToIso(date) {{
    return [
      date.getFullYear(),
      String(date.getMonth() + 1).padStart(2, "0"),
      String(date.getDate()).padStart(2, "0"),
    ].join("-");
  }}

  function findTargetElement(preferredDate) {{
    if (preferredDate) {{
      const preferred = document.getElementById(
        "day-" + preferredDate
      );

      if (preferred) {{
        return preferred;
      }}
    }}

    const todayIso = dateToIso(new Date());
    const todayElement = document.getElementById(
      "day-" + todayIso
    );

    if (todayElement) {{
      return todayElement;
    }}

    const allDays = Array.from(
      document.querySelectorAll(".ec-day-card")
    );

    const upcoming = allDays.find(function (element) {{
      return element.dataset.date >= todayIso;
    }});

    return upcoming || allDays[allDays.length - 1] || null;
  }}

  function scrollToElement(element, behavior) {{
    if (!element || !scrollContainer) {{
      return;
    }}

    document
      .querySelectorAll(".ec-day-card.is-target-day")
      .forEach(function (item) {{
        item.classList.remove("is-target-day");
      }});

    element.classList.add("is-target-day");

    const top =
      element.offsetTop
      - scrollContainer.offsetTop
      - 6;

    scrollContainer.scrollTo({{
      top: Math.max(0, top),
      behavior: behavior || "smooth",
    }});

    if (marker) {{
      marker.textContent =
        element.dataset.date === dateToIso(new Date())
          ? "TODAY"
          : "NEAREST DATE";
    }}
  }}

  document
    .getElementById("ec-go-today")
    .addEventListener("click", function () {{
      scrollToElement(
        findTargetElement(null),
        "smooth"
      );
    }});

  document
    .getElementById("ec-go-top")
    .addEventListener("click", function () {{
      scrollContainer.scrollTo({{
        top: 0,
        behavior: "smooth",
      }});
    }});

  document
    .querySelectorAll("[data-download-svg]")
    .forEach(function (button) {{
      button.addEventListener("click", function () {{
        const svgId = button.dataset.downloadSvg;
        const svg = document.getElementById(svgId);

        if (!svg) {{
          return;
        }}

        const clone = svg.cloneNode(true);
        clone.setAttribute(
          "xmlns",
          "http://www.w3.org/2000/svg"
        );

        const serialized =
          new XMLSerializer().serializeToString(clone);

        const blob = new Blob(
          [serialized],
          {{
            type: "image/svg+xml;charset=utf-8",
          }}
        );

        const url = URL.createObjectURL(blob);
        const link = document.createElement("a");

        link.href = url;
        link.download =
          button.dataset.file || "economic_calendar.svg";

        document.body.appendChild(link);
        link.click();
        link.remove();

        URL.revokeObjectURL(url);
      }});
    }});

  window.addEventListener("load", function () {{
    window.setTimeout(function () {{
      scrollToElement(
        findTargetElement(targetDate),
        "auto"
      );
    }}, 120);
  }});
}})();
</script>
</body>
</html>"""


# =============================================================================
# FILTERING
# =============================================================================
def _default_date_range(
    calendar: pd.DataFrame,
) -> tuple[pd.Timestamp, pd.Timestamp]:
    minimum = pd.Timestamp(
        calendar["Date"].min()
    ).normalize()

    maximum = pd.Timestamp(
        calendar["Date"].max()
    ).normalize()

    today = pd.Timestamp.today().normalize()

    if minimum <= today <= maximum:
        start = max(
            minimum,
            today - pd.Timedelta(days=7),
        )
        end = min(
            maximum,
            today + pd.Timedelta(days=30),
        )
    elif today < minimum:
        start = minimum
        end = min(
            maximum,
            minimum + pd.Timedelta(days=37),
        )
    else:
        start = max(
            minimum,
            maximum - pd.Timedelta(days=37),
        )
        end = maximum

    return start, end


def _read_filter_state(
    calendar: pd.DataFrame,
) -> tuple[
    pd.Timestamp,
    pd.Timestamp,
    list[str],
    str,
]:
    minimum = pd.Timestamp(
        calendar["Date"].min()
    ).normalize()

    maximum = pd.Timestamp(
        calendar["Date"].max()
    ).normalize()

    default_start, default_end = _default_date_range(
        calendar
    )

    selected_start = _parse_query_date(
        FILTER_QUERY_KEYS["start"],
        default_start,
    )
    selected_end = _parse_query_date(
        FILTER_QUERY_KEYS["end"],
        default_end,
    )

    selected_start = max(
        minimum,
        min(selected_start, maximum),
    )
    selected_end = max(
        minimum,
        min(selected_end, maximum),
    )

    if selected_start > selected_end:
        selected_start, selected_end = (
            selected_end,
            selected_start,
        )

    country_options = sorted(
        calendar["Country"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    selected_countries = _parse_country_query(
        country_options
    )

    selected_search = _query_param_value(
        FILTER_QUERY_KEYS["search"],
        "",
    ).strip()

    return (
        selected_start,
        selected_end,
        selected_countries,
        selected_search,
    )


def _apply_filters(
    calendar: pd.DataFrame,
    *,
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
    countries: list[str],
    search_text: str,
) -> pd.DataFrame:
    filtered = calendar[
        calendar["Date"].between(
            start_date,
            end_date,
            inclusive="both",
        )
    ].copy()

    if countries:
        filtered = filtered[
            filtered["Country"].isin(countries)
        ].copy()
    else:
        filtered = filtered.iloc[0:0].copy()

    if search_text:
        pattern = re.escape(search_text)

        mask = (
            filtered["Event"]
            .astype(str)
            .str.contains(
                pattern,
                case=False,
                na=False,
                regex=True,
            )
            | filtered["Country"]
            .astype(str)
            .str.contains(
                pattern,
                case=False,
                na=False,
                regex=True,
            )
            | filtered["Period"]
            .astype(str)
            .str.contains(
                pattern,
                case=False,
                na=False,
                regex=True,
            )
        )

        filtered = filtered[mask].copy()

    return (
        filtered.sort_values(
            ["Date", "Time sort", "Country", "Event"],
            kind="stable",
        )
        .reset_index(drop=True)
    )


# =============================================================================
# PUBLIC RENDERER
# =============================================================================
def render_economic_calendar_tab(
    *,
    calendar_path: Path | None = None,
    flags_dir: Path | None = None,
) -> None:
    apply_economic_calendar_css()
    _render_hero()

    source_path = Path(
        calendar_path or ECONOMIC_CALENDAR_PATH
    )
    source_flags_dir = Path(
        flags_dir or FLAGS_DIR
    )

    if not source_path.exists():
        st.error("Economic Calendar file not found.")
        st.code(str(source_path))
        st.info(
            "The path can be overridden with the "
            "ECONOMIC_CALENDAR_FILE environment variable."
        )
        return

    try:
        calendar = load_economic_calendar(
            str(source_path),
            CALENDAR_SHEET_NAME,
            _file_mtime(source_path),
        )
    except Exception as exc:
        st.error(
            "Unable to load the Economic Calendar worksheet."
        )
        st.exception(exc)
        return

    if calendar.empty:
        st.warning(
            "The worksheet was loaded successfully, "
            "but no usable economic events were found."
        )
        return

    (
        selected_start,
        selected_end,
        selected_countries,
        selected_search,
    ) = _read_filter_state(calendar)

    country_options = sorted(
        calendar["Country"]
        .dropna()
        .astype(str)
        .unique()
        .tolist()
    )

    _render_html_filters(
        minimum_date=pd.Timestamp(calendar["Date"].min()),
        maximum_date=pd.Timestamp(calendar["Date"].max()),
        selected_start=selected_start,
        selected_end=selected_end,
        country_options=country_options,
        selected_countries=selected_countries,
        selected_search=selected_search,
    )

    filtered_calendar = _apply_filters(
        calendar,
        start_date=selected_start,
        end_date=selected_end,
        countries=selected_countries,
        search_text=selected_search,
    )

    if not filtered_calendar.empty:
        _render_summary(filtered_calendar)

    try:
        last_update = datetime.fromtimestamp(
            source_path.stat().st_mtime
        ).strftime("%d/%m/%Y %H:%M")
    except OSError:
        last_update = "—"

    st.markdown(
        f"""
<div class="ec-caption">
  Source: {html.escape(source_path.name)}
  · Sheet: {html.escape(CALENDAR_SHEET_NAME)}
  · Last file update: {html.escape(last_update)}
</div>
""",
        unsafe_allow_html=True,
    )

    calendar_component = _build_calendar_svg_component(
        filtered_calendar,
        source_flags_dir,
    )

    # Fixed internal viewport: the component scrolls directly to today's card.
    components.html(
        calendar_component,
        height=1050,
        scrolling=False,
    )

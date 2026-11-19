# file: performance_tab.py
from __future__ import annotations

import base64
import html as html_lib
import io
import json
import os
import re
import time
import urllib.parse
import zipfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
import openpyxl
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import streamlit.components.v1 as components
from pandas.tseries.offsets import BDay
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

try:
    import plotly.express as px  # optional
    px.defaults.template = "plotly_dark"
except Exception:
    px = None  # type: ignore


# =============================================================================
# THEME / PATHS / CONFIG
# =============================================================================
THEME: dict[str, str] = {
    "primary": os.environ.get("PF_PRIMARY", "#00A0E3"),
    "primary_dark": os.environ.get("PF_PRIMARY_DARK", "#004F9F"),
    "primary_soft": os.environ.get("PF_PRIMARY_SOFT", "#38C2FF"),
    "accent": os.environ.get("PF_ACCENT", "#39B2B6"),
    "chart_secondary": os.environ.get("PF_CHART_SECONDARY", "#9BC4E8"),
    "chart_tertiary": os.environ.get("PF_CHART_TERTIARY", "#8B5CF6"),
    "chart_quaternary": os.environ.get("PF_CHART_QUATERNARY", "#F59E0B"),
    "bg": "#0B1220",
    "bg2": "#111B2D",
    "panel": "rgba(11, 17, 30, 0.72)",
    "panel2": "rgba(9, 14, 24, 0.80)",
    "panel3": "rgba(15, 22, 36, 0.86)",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.74)",
    "muted2": "rgba(244,250,255,0.58)",
    "danger": "#FF6B6B",
    "success": "#33C481",
    "warning": "#F59E0B",
    "card_border": "rgba(0, 160, 227, 0.18)",
    "card_border_strong": "rgba(0, 160, 227, 0.38)",
    "grid": "rgba(255,255,255,0.12)",
    "grid2": "rgba(0,160,227,0.14)",
    "shadow": "0 24px 70px rgba(0,0,0,0.42)",
    "shadow2": "0 10px 28px rgba(0,0,0,0.24)",
}

FONT_FAMILY = "Noto Sans, Segoe UI, Inter, Calibri, Arial, sans-serif"
TITLE_COLOR = "#DDEBFA"
TEXT_COLOR = "#F4FAFF"
GRID_COLOR = "rgba(255,255,255,0.10)"
PLOT_HEIGHT_DEFAULT = 380
RIGHT_MARGIN = 110

PROJECT_DIR = Path(__file__).resolve().parent

PERFORMANCE_FILES_DIR = Path(
    os.environ.get(
        "PERFORMANCE_FILES_DIR",
        str(PROJECT_DIR / "data" / "All Funds"),
    )
)

SUPPORTED_CATALOG_EXTENSIONS = {
    ".xlsx",
    ".xlsm",
}

PERFORMANCE_XLSX_SHEET = os.environ.get(
    "PERFORMANCE_XLSX_SHEET",
    "Sheet1",
)

PERFORMANCE_CODIFICATION_API_URL = os.environ.get(
    "PERFORMANCE_CODIFICATION_API_URL",
    (
        "https://perfo-api.intramundi.com/performance/api/v1/"
        "data/codifications/portfolio/REFPRO"
    ),
)

PERFORMANCE_REPORTING_API_URL = os.environ.get(
    "PERFORMANCE_REPORTING_API_URL",
    (
        "https://perfo-api.intramundi.com/performance/api/v1/"
        "reporting/performance/performances"
    ),
)

BENCHMARK_API_URL = os.environ.get(
    "BENCHMARK_API_URL",
    "https://refer-api.intramundi.com/indic-ws/rest/benchmarks",
)

PERFORMANCE_API_VERIFY_SSL = (
    os.environ.get("PERFORMANCE_API_VERIFY_SSL", "0") == "1"
)

DEFAULT_PERFORMANCE_API_CURRENCY = os.environ.get(
    "PERFORMANCE_API_CURRENCY",
    "EUR",
).strip().upper()

NET_BASE100_CODE = "VL_BASE100_DTD"
GROSS_BASE100_CODE = "VL_BASE100_B_DTD"

MAX_COMPARE_FUNDS = int(
    os.environ.get("PERFORMANCE_MAX_COMPARE_FUNDS", "8")
)



# =============================================================================
# DATA MODEL
# =============================================================================
OPTION_SEPARATOR = "|||"
EMPTY_FUND_LABEL = "— Select fund —"

@dataclass(frozen=True)
class FundOption:
    fund: str
    isin: str
    decalog: str
    share_code: str
    currency: str

    @property
    def label(self) -> str:
        """
        Libellé visible dans la liste.
        L'ISIN et le Share Code ne sont pas affichés.
        """
        return (
            f"{self.fund}  —  "
            f"{self.decalog or 'N/A'}"
        )

    @property
    def value(self) -> str:
        """
        Valeur interne contenant tous les champs recherchables.
        """
        return OPTION_SEPARATOR.join(
            [
                self.fund,
                self.decalog,
                self.isin,
                self.share_code,
                self.currency,
            ]
        )



# =============================================================================
# SMALL HELPERS
# =============================================================================
def _norm(s: Any) -> str:
    return re.sub(r"\s+", " ", str(s or "").replace("\xa0", " ")).strip().lower()

def _normalize_excel_code(value: Any) -> str:
    """
    Normalise un code provenant d'Excel.

    Exemples :
    - 12409       -> "12409"
    - 12409.0     -> "12409"
    - "E190C3"    -> "E190C3"
    """
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except (TypeError, ValueError):
        pass

    if isinstance(value, (int, np.integer)):
        return str(int(value))

    if isinstance(value, (float, np.floating)):
        if not np.isfinite(value):
            return ""

        if float(value).is_integer():
            return str(int(value))

        return str(value).strip().upper()

    text = (
        str(value)
        .replace("\xa0", " ")
        .strip()
        .upper()
    )

    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]

    if text.casefold() in {
        "",
        "nan",
        "none",
        "nat",
        "<na>",
    }:
        return ""

    return text

def _normalize_currency(value: Any) -> str:
    """
    Normalise une devise provenant du catalogue Excel.

    Exemples :
    - "eur" -> "EUR"
    - " USD " -> "USD"
    - cellule vide -> devise par défaut
    """
    currency = _normalize_excel_code(value)

    if not currency:
        return DEFAULT_PERFORMANCE_API_CURRENCY

    if not re.fullmatch(r"[A-Z]{3}", currency):
        raise ValueError(
            f"Invalid reference class currency: {value!r}"
        )

    return currency

def _sanitize_key_piece(s: str) -> str:
    return re.sub(r"[^a-zA-Z0-9_]+", "_", s)[:80]


def _fmt_num(v: Any, decimals: int = 2) -> str:
    if v is None or pd.isna(v):
        return "—"
    try:
        return f"{float(v):,.{decimals}f}".replace(",", " ")
    except Exception:
        return str(v)


def _fmt_pct(v: Any) -> str:
    if v is None or pd.isna(v):
        return "—"
    try:
        return f"{float(v):+.2%}"
    except Exception:
        return str(v)


def _safe_ts(value: Any) -> pd.Timestamp:
    return pd.Timestamp(value).normalize()

def _last_business_day() -> pd.Timestamp:
    today = pd.Timestamp.today().normalize()
    return (today - BDay(1)).normalize()

def _as_date_yyyy_mm_dd(value: Any) -> pd.Timestamp:
    if value is None or pd.isna(value):
        return pd.NaT
    txt = str(value).strip()[:10]
    return pd.to_datetime(txt, format="%Y-%m-%d", errors="coerce").normalize()


def _available_business_dates(df: pd.DataFrame) -> pd.DatetimeIndex:
    if df is None or df.empty or "clientDate" not in df.columns:
        return pd.DatetimeIndex([])
    dates = pd.to_datetime(df["clientDate"], errors="coerce").dropna().dt.normalize()
    return pd.DatetimeIndex(sorted(dates.unique()))


def _snap_date_to_available(
    available_dates: pd.DatetimeIndex,
    target: pd.Timestamp,
    *,
    direction: str,
) -> pd.Timestamp | None:
    if available_dates.empty or target is None or pd.isna(target):
        return None

    target = pd.Timestamp(target).normalize()

    if direction == "forward":
        candidates = available_dates[available_dates >= target]
        if len(candidates):
            return pd.Timestamp(candidates.min())
        candidates = available_dates[available_dates < target]
        return pd.Timestamp(candidates.max()) if len(candidates) else None

    if direction == "backward":
        candidates = available_dates[available_dates <= target]
        if len(candidates):
            return pd.Timestamp(candidates.max())
        candidates = available_dates[available_dates > target]
        return pd.Timestamp(candidates.min()) if len(candidates) else None

    raise ValueError("direction must be 'forward' or 'backward'")


def _last_non_empty(series: pd.Series) -> str:
    s = series.dropna().astype(str)
    s = s[s.str.strip().ne("") & ~s.str.lower().isin(["nan", "none"])]
    return s.iloc[-1] if not s.empty else "—"


def _parse_option(
    option: str,
) -> FundOption | None:
    if not option:
        return None

    parts = option.split(
        OPTION_SEPARATOR
    )

    if len(parts) != 5:
        return None

    (
        fund,
        decalog,
        isin,
        share_code,
        currency,
    ) = [
        part.strip()
        for part in parts
    ]

    if not fund or not share_code:
        return None

    return FundOption(
        fund=fund,
        isin=isin.upper(),
        decalog=decalog.upper(),
        share_code=share_code.upper(),
        currency=_normalize_currency(currency),
    )

def _build_performance_options(
    catalog: pd.DataFrame,
) -> tuple[
    list[str],
    list[str],
    dict[str, str],
    dict[str, str],
]:
    """
    Construit les options techniques et les libellés courts des widgets.

    Les widgets Streamlit reçoivent directement les libellés visibles.
    Aucun format_func n'est nécessaire.

    Retour :
    - options techniques ;
    - labels visibles ;
    - mapping label -> option technique ;
    - mapping option technique -> label.
    """
    technical_options = (
        catalog["Fund"].astype(str)
        + OPTION_SEPARATOR
        + catalog["Decalog"].astype(str)
        + OPTION_SEPARATOR
        + catalog["ISIN"].astype(str)
        + OPTION_SEPARATOR
        + catalog["Share Code"].astype(str)
        + OPTION_SEPARATOR
        + catalog["Currency"].astype(str)
    ).tolist()

    base_labels = (
        catalog["Fund"].astype(str)
        + "  —  "
        + catalog["Decalog"]
        .astype(str)
        .replace("", "N/A")
    )

    # Rend les libellés uniques lorsque plusieurs parts ont le même
    # nom et le même Decalog.
    duplicated_labels = base_labels.duplicated(
        keep=False,
    )

    visible_labels = base_labels.copy()

    visible_labels.loc[duplicated_labels] = (
        base_labels.loc[duplicated_labels]
        + "  —  "
        + catalog.loc[
            duplicated_labels,
            "ISIN",
        ].astype(str)
    )

    # Dernier niveau de désambiguïsation avec le Share Code.
    duplicated_visible_labels = visible_labels.duplicated(
        keep=False,
    )

    visible_labels.loc[duplicated_visible_labels] = (
        visible_labels.loc[duplicated_visible_labels]
        + "  —  "
        + catalog.loc[
            duplicated_visible_labels,
            "Share Code",
        ].astype(str)
    )

    visible_labels_list = visible_labels.tolist()

    label_to_option = dict(
        zip(
            visible_labels_list,
            technical_options,
        )
    )

    option_to_label = dict(
        zip(
            technical_options,
            visible_labels_list,
        )
    )

    return (
        technical_options,
        visible_labels_list,
        label_to_option,
        option_to_label,
    )


def _technical_option_from_label(
    label: str | None,
) -> str:
    """
    Convertit le libellé sélectionné dans le widget natif
    en option technique utilisée par les appels API.
    """
    if not label or label == EMPTY_FUND_LABEL:
        return ""

    label_to_option = st.session_state.get(
        "_performance_label_to_option",
        {},
    )

    return str(
        label_to_option.get(
            label,
            "",
        )
    )


def _labels_from_technical_options(
    options: list[str],
) -> list[str]:
    """
    Convertit une liste d'options techniques en libellés visibles.
    Utilisé notamment par Compare Funds et les presets de desks.
    """
    option_to_label = st.session_state.get(
        "_performance_option_labels",
        {},
    )

    return [
        option_to_label[option]
        for option in options
        if option in option_to_label
    ]

def _normalize_match_text(value: Any) -> str:
    """
    Normalise une valeur pour les comparaisons de fonds.
    Supprime espaces, tirets, parenthèses et caractères spéciaux.
    """
    return re.sub(
        r"[^a-z0-9]+",
        "",
        str(value or "").casefold(),
    )


def _desk_option_matches(
    option: str,
    desk_item: tuple[str, str, str | None],
) -> bool:
    """
    Compare strictement une option catalogue avec un fonds du desk.

    Règle :
    - si le preset contient un ISIN, seul cet ISIN est accepté ;
    - sinon, matching strict sur le Decalog ;
    - le nom est uniquement un dernier fallback si aucun code n'est fourni.
    """
    parsed = _parse_option(option)

    if parsed is None:
        return False

    desk_fund_name, desk_decalog, desk_isin = desk_item

    expected_isin = _normalize_excel_code(desk_isin)
    expected_decalog = _normalize_excel_code(desk_decalog)

    # Un ISIN configuré est prioritaire et exclusif.
    if expected_isin:
        return parsed.isin == expected_isin

    if expected_decalog:
        return parsed.decalog == expected_decalog

    return (
        parsed.fund.strip().casefold()
        == desk_fund_name.strip().casefold()
    )


def _get_desk_fund_options(
    all_options: list[str],
    selected_desk: str,
) -> list[str]:
    """
    Retourne les fonds correspondant exactement au desk sélectionné.
    """
    preset_funds = DESK_PRESETS.get(
        selected_desk,
        [],
    )

    if not preset_funds:
        return []

    return [
        option
        for option in all_options
        if any(
            _desk_option_matches(
                option,
                desk_item,
            )
            for desk_item in preset_funds
        )
    ][:MAX_COMPARE_FUNDS]

def _apply_compare_desk_selection(
    all_options: list[str],
) -> None:
    """
    Callback exécuté avant le rerun du fragment Compare Funds.

    Les fonds du desk sont injectés dans le multiselect avant
    sa nouvelle instanciation. Aucun appel API n'est effectué ici.
    """
    selected_desk = st.session_state.get(
        "compare_desk_selector",
        "— Select a desk —",
    )

    selected_options = _get_desk_fund_options(
        all_options=all_options,
        selected_desk=selected_desk,
    )

    st.session_state[
        "compare_selected_widget"
    ] = selected_options

    st.session_state[
        "compare_selected_labels"
    ] = _labels_from_technical_options(
        selected_options
    )

    st.session_state[
        "compare_last_desk"
    ] = selected_desk

    if (
        selected_desk != "— Select a desk —"
        and not selected_options
    ):
        st.session_state[
            "compare_desk_warning"
        ] = (
            f"No exact fund match found for desk "
            f"'{selected_desk}'. Check DESK_PRESETS "
            "Decalog / ISIN values."
        )
    else:
        st.session_state.pop(
            "compare_desk_warning",
            None,
        )

def _rebased_100(series: pd.Series) -> pd.Series:
    x = pd.to_numeric(series, errors="coerce").astype(float)
    valid_mask = x.notna() & np.isfinite(x) & (x > 0)
    if not valid_mask.any():
        return pd.Series(np.nan, index=x.index)

    first_position = int(np.flatnonzero(valid_mask.to_numpy())[0])
    first_val = float(x.iloc[first_position])

    if first_val <= 0 or not np.isfinite(first_val):
        return pd.Series(np.nan, index=x.index)

    return x / first_val * 100.0

def _direct_perf_from_col(df: pd.DataFrame, col: str) -> float | None:
    if df is None or df.empty or col not in df.columns:
        return None
    s = pd.to_numeric(df[col], errors="coerce")
    s = s[s.notna() & np.isfinite(s) & (s > 0)]
    if len(s) < 2:
        return None
    first = float(s.iloc[0])
    last = float(s.iloc[-1])
    if first == 0:
        return None
    return last / first - 1.0

def _safe_excess_return(net: Any, bench: Any) -> float:
    try:
        if net is None or bench is None or pd.isna(net) or pd.isna(bench):
            return np.nan
        return float(net) - float(bench)
    except Exception:
        return np.nan


def _pct_change_series(series: pd.Series, log: bool = False) -> pd.Series:
    x = pd.to_numeric(series, errors="coerce").astype(float)
    if log:
        return np.log(x).diff().replace([np.inf, -np.inf], np.nan)
    return x.pct_change().replace([np.inf, -np.inf], np.nan)


def _methodology_returns(
    values: pd.Series,
    dates: pd.Series | None = None,
    *,
    periods_per_year: int = 52,
) -> pd.Series:
    """
    Calcule les rendements normalisés selon la méthodologie Performance.

    Les observations sont agrégées à la fréquence hebdomadaire. Pour chaque
    intervalle, le rendement est annualisé à la fréquence de référence :
        r_t = (v_t / v_0) ** (D / d_0,t) - 1
    avec D=7 jours et N=52 périodes par an.
    """
    if dates is None:
        dates = values.index.to_series()

    frame = pd.DataFrame(
        {
            "Date": pd.to_datetime(dates, errors="coerce"),
            "Value": pd.to_numeric(values, errors="coerce"),
        }
    ).dropna(subset=["Date", "Value"])

    frame = frame[frame["Value"] > 0].sort_values("Date")
    if frame.empty:
        return pd.Series(dtype="float64")

    weekly = (
        frame.set_index("Date")["Value"]
        .resample("W-FRI")
        .last()
        .dropna()
    )

    if len(weekly) < 2:
        return pd.Series(dtype="float64")

    elapsed_days = weekly.index.to_series().diff().dt.days
    returns = (
        weekly
        / weekly.shift(1)
    ).pow(7.0 / elapsed_days) - 1.0

    return returns.replace([np.inf, -np.inf], np.nan).dropna()


def _month_return_summary(
    series: pd.Series,
    dates: pd.Series,
) -> tuple[tuple[float | None, pd.Timestamp | None], tuple[float | None, pd.Timestamp | None]]:
    x = pd.DataFrame(
        {
            "Date": pd.to_datetime(dates, errors="coerce"),
            "Value": pd.to_numeric(series, errors="coerce"),
        }
    )
    x = x.dropna(subset=["Date"]).sort_values("Date").drop_duplicates(subset=["Date"], keep="last").reset_index(drop=True)
    if x.empty:
        return (None, None), (None, None)
    monthly = (
        x.set_index("Date")["Value"]
        .resample("ME")
        .last()
        .pct_change(fill_method=None)
        .dropna()
    )
    if monthly.empty:
        return (None, None), (None, None)
    best_dt = monthly.idxmax()
    worst_dt = monthly.idxmin()
    return (float(monthly.loc[best_dt]), pd.Timestamp(best_dt)), (float(monthly.loc[worst_dt]), pd.Timestamp(worst_dt))


def _drawdown_stats(
    dates: pd.Series,
    series: pd.Series,
) -> dict[str, Any]:
    """
    Computes the maximum drawdown and its recovery.

    Recovery days are the number of calendar days between the drawdown
    trough and the first subsequent date on which the fund regains or
    exceeds its previous peak NAV / total return level.
    """
    empty_result = {
        "max_dd": np.nan,
        "max_dd_period": "—",
        "drawdown_days": np.nan,
        "peak_date": pd.NaT,
        "trough_date": pd.NaT,
        "recovery_date": pd.NaT,
        "recovery_pct": np.nan,
        "recovery_days": np.nan,
        "recovered": False,
    }

    data = pd.DataFrame(
        {
            "Date": pd.to_datetime(
                dates,
                errors="coerce",
            ),
            "Value": pd.to_numeric(
                series,
                errors="coerce",
            ),
        }
    )

    data = (
        data.dropna(subset=["Date", "Value"])
        .loc[lambda frame: frame["Value"].gt(0)]
        .sort_values("Date")
        .drop_duplicates(
            subset=["Date"],
            keep="last",
        )
        .reset_index(drop=True)
    )

    if len(data) < 2:
        return empty_result

    values = data["Value"].to_numpy(dtype=float)
    date_values = data["Date"].to_numpy()

    running_peak = np.maximum.accumulate(values)

    with np.errstate(
        invalid="ignore",
        divide="ignore",
    ):
        drawdown = np.where(
            running_peak > 0,
            values / running_peak - 1.0,
            np.nan,
        )

    valid_positions = np.flatnonzero(
        np.isfinite(drawdown)
    )

    if valid_positions.size == 0:
        return empty_result

    # Position of the lowest drawdown in the analysed series.
    trough_position = int(
        valid_positions[
            np.argmin(drawdown[valid_positions])
        ]
    )

    # Position of the previous peak responsible for that drawdown.
    peak_position = int(
        np.argmax(values[: trough_position + 1])
    )

    peak_date = pd.Timestamp(
        date_values[peak_position]
    ).normalize()
    trough_date = pd.Timestamp(
        date_values[trough_position]
    ).normalize()

    peak_value = float(values[peak_position])
    trough_value = float(values[trough_position])
    max_drawdown = float(drawdown[trough_position])

    drawdown_days = int(
        (trough_date - peak_date).days
    )

    recovery_date = pd.NaT
    recovery_days: int | float = np.nan
    recovered = False

    # Recovery starts after the trough. The first value greater than or
    # equal to the previous peak closes the recovery period.
    values_after_trough = values[
        trough_position + 1 :
    ]
    dates_after_trough = date_values[
        trough_position + 1 :
    ]

    recovery_candidates = np.flatnonzero(
        values_after_trough >= peak_value
    )

    if recovery_candidates.size > 0:
        first_recovery_position = int(
            recovery_candidates[0]
        )

        recovery_date = pd.Timestamp(
            dates_after_trough[
                first_recovery_position
            ]
        ).normalize()

        recovery_days = int(
            (recovery_date - trough_date).days
        )
        recovered = True

    recovery_pct = (
        float(peak_value / trough_value - 1.0)
        if trough_value > 0
        else np.nan
    )

    max_dd_period = (
        f"{peak_date:%d/%m/%Y} → "
        f"{trough_date:%d/%m/%Y}"
    )

    return {
        "max_dd": max_drawdown,
        "max_dd_period": max_dd_period,
        "drawdown_days": drawdown_days,
        "peak_date": peak_date,
        "trough_date": trough_date,
        "recovery_date": recovery_date,
        "recovery_pct": recovery_pct,
        "recovery_days": recovery_days,
        "recovered": recovered,
    }

def _calc_return_metrics(df: pd.DataFrame, col: str, end_date: pd.Timestamp) -> dict[str, Any]:
    x = df[["clientDate", col]].copy()
    x["clientDate"] = pd.to_datetime(x["clientDate"], errors="coerce")
    x[col] = pd.to_numeric(x[col], errors="coerce")
    x = (
        x.dropna(subset=["clientDate"])
        .sort_values("clientDate")
        .drop_duplicates(subset=["clientDate"], keep="last")
        .reset_index(drop=True)
    )
    if x.empty or col not in x.columns:
        return {k: np.nan for k in ["since_prev", "1m", "ytd", "1y", "annualized", "total"]}

    available = pd.DatetimeIndex(x["clientDate"].dt.normalize().unique())
    end = pd.Timestamp(end_date).normalize()

    def roll_ret(start: pd.Timestamp, end_: pd.Timestamp) -> float | None:
        s = _snap_date_to_available(available, start, direction="forward")
        e = _snap_date_to_available(available, end_, direction="backward")
        if s is None or e is None or s > e:
            return None
        seg = x[(x["clientDate"] >= s) & (x["clientDate"] <= e)][col].dropna()
        if len(seg) < 2:
            return None
        first = float(seg.iloc[0])
        last = float(seg.iloc[-1])
        if first == 0:
            return None
        return last / first - 1.0

    vals = x[col].dropna()
    if len(vals) < 2:
        return {k: np.nan for k in ["since_prev", "1m", "ytd", "1y", "annualized", "total"]}

    since_prev = float(vals.iloc[-1] / vals.iloc[-2] - 1.0)
    total = float(vals.iloc[-1] / vals.iloc[0] - 1.0)

    start_1m = end - pd.DateOffset(months=1)
    start_1y = end - pd.DateOffset(years=1)
    start_ytd = pd.Timestamp(year=end.year - 1, month=12, day=31)

    n_days = (pd.Timestamp(x["clientDate"].iloc[-1]) - pd.Timestamp(x["clientDate"].iloc[0])).days
    annualized = np.nan
    if n_days >= 30 and float(vals.iloc[0]) > 0:
        annualized = (float(vals.iloc[-1]) / float(vals.iloc[0])) ** (365.0 / n_days) - 1.0

    return {
        "since_prev": since_prev,
        "1m": roll_ret(start_1m, end),
        "ytd": roll_ret(start_ytd, end),
        "1y": roll_ret(start_1y, end),
        "annualized": annualized,
        "total": total,
    }


# =============================================================================
# CSS / UX
# =============================================================================
def apply_performance_css() -> None:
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
  padding-top: 1.0rem;
  padding-bottom: 2rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.95), rgba(8,12,22,0.93)) !important;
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

section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] {{
  color: #F4FAFF !important;
  font-weight: 650 !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.98) !important;
  border: 1px solid rgba(0, 160, 227, 0.30) !important;
  box-shadow: 0 10px 26px rgba(0,0,0,0.20) !important;
  border-radius: 12px !important;
  min-height: 46px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

section[data-testid="stSidebar"] input,
section[data-testid="stSidebar"] textarea,
section[data-testid="stSidebar"] [contenteditable="true"] {{
  color: #F4FAFF !important;
}}

section[data-testid="stSidebar"] [data-testid="stDateInput"] input {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
  background: transparent !important;
  background-color: transparent !important;
  color-scheme: dark !important;
}}

.md-section-title {{
  font-size: 2rem;
  font-weight: 900;
  margin: 0.15rem 0 0.55rem 0;
  color: #F4FAFF;
  letter-spacing: -0.04em;
  text-shadow: 0 0 34px rgba(0,160,227,0.16);
}}

.md-subtitle {{
  font-size: 1.02rem;
  font-weight: 850;
  margin: 0.55rem 0 0.35rem 0;
  color: {TITLE_COLOR};
  letter-spacing: -0.01em;
}}

.glass-hero {{
  width: min(100%, 1040px);
  margin: 0.2rem auto 1.15rem auto;
  padding: 1.2rem 1.35rem 1.05rem;
  border-radius: 28px;
  border: 1px solid rgba(0,160,227,0.18);
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57,178,182,0.08), transparent 16%),
    linear-gradient(180deg, rgba(11,17,30,0.80), rgba(7,12,22,0.62));
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
  position: relative;
  overflow: hidden;
  text-align: center;
}}

.glass-hero::before {{
  content: "";
  position: absolute;
  inset: -2px;
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.12), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57,178,182,0.10), transparent 14%),
    radial-gradient(circle at 50% 100%, rgba(0,160,227,0.08), transparent 20%);
  pointer-events: none;
}}

.glass-hero-title {{
  font-size: clamp(2rem, 5vw, 4rem);
  line-height: 0.96;
  font-weight: 900;
  margin: 0;
  color: #F4FAFF;
  letter-spacing: -0.05em;
}}

.glass-hero-subtitle {{
  margin-top: 0.35rem;
  color: rgba(244,250,255,0.70);
  font-size: 0.98rem;
  line-height: 1.5;
}}

.glass-kpi {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.84), rgba(12, 18, 31, 0.82));
  border: 1px solid {THEME["card_border"]};
  border-radius: 18px;
  padding: 14px 16px;
  box-shadow: {THEME["shadow2"]};
  position: relative;
  overflow: hidden;
}}

.glass-kpi::before {{
  content: "";
  position: absolute;
  inset: 0;
  background: linear-gradient(145deg, rgba(0,160,227,0.08), transparent 38%);
  pointer-events: none;
}}

.kpi-label {{
  color: rgba(244,250,255,0.70);
  font-size: 0.82rem;
  margin-bottom: 6px;
  letter-spacing: 0.01em;
}}

.kpi-value {{
  color: #F4FAFF;
  font-size: 1.35rem;
  font-weight: 850;
  line-height: 1.08;
  word-break: break-word;
}}

.kpi-sub {{
  color: rgba(244,250,255,0.62);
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

div[data-testid="stTabs"] button[data-baseweb="tab"] {{
  color: rgba(244,250,255,0.72) !important;
}}
div[data-testid="stTabs"] button[data-baseweb="tab"][aria-selected="true"] {{
  color: #F4FAFF !important;
}}

div[data-testid="stRadio"] {{
  background: linear-gradient(180deg, rgba(18, 25, 40, 0.86), rgba(12, 18, 31, 0.82)) !important;
  border: 1px solid rgba(0,160,227,0.22) !important;
  border-radius: 16px !important;
  padding: 0.18rem 0.24rem !important;
  box-shadow:
    0 14px 32px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
  overflow-x: auto;
}}
div[data-testid="stRadio"] *,
div[data-testid="stRadio"] label,
div[data-testid="stRadio"] span,
div[data-testid="stRadio"] p {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  white-space: nowrap !important;
}}
div[data-testid="stRadio"] div[role="radiogroup"] {{
  display: flex !important;
  flex-wrap: nowrap !important;
  gap: 0.18rem !important;
}}
div[data-testid="stRadio"] div[role="radiogroup"] > label {{
  padding: 0.25rem 0.65rem !important;
  border-radius: 12px !important;
  margin: 0 !important;
}}
div[data-testid="stRadio"] div[role="radiogroup"] > label:hover {{
  background: rgba(255,255,255,0.06) !important;
}}

div[data-testid="stTextInput"] label,
div[data-testid="stDateInput"] label,
div[data-testid="stSelectbox"] label,
div[data-testid="stMultiSelect"] label,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 800 !important;
}}

div[data-testid="stTextInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stDateInput"] input,
section[data-testid="stSidebar"] textarea,
section[data-testid="stSidebar"] input {{
  background: rgba(14, 20, 34, 0.96) !important;
  color: #F4FAFF !important;
  border: 1px solid rgba(0,160,227,0.28) !important;
}}
div[data-testid="stTextInput"] input::placeholder {{
  color: rgba(244,250,255,0.42) !important;
}}

div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.98) !important;
  border: 1px solid rgba(0, 160, 227, 0.30) !important;
  border-radius: 14px !important;
  min-height: 48px !important;
  box-shadow: 0 12px 28px rgba(0,0,0,0.20) !important;
}}

div[data-testid="stSelectbox"] div[data-baseweb="select"] *,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

div[data-testid="stMultiSelect"] [data-baseweb="tag"] {{
  background: rgba(0,160,227,0.18) !important;
  color: #F4FAFF !important;
  border-radius: 999px !important;
}}
div[data-testid="stMultiSelect"] [data-baseweb="tag"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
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

.perf-data-range-label {{
  margin-top: 0.35rem;
  color: #FFFFFF;
  font-size: 0.80rem;
  font-weight: 900;
  text-transform: uppercase;
  letter-spacing: 0.08em;
  display: inline-flex;
  align-items: center;
  gap: 0.45rem;
  padding: 0.28rem 0.60rem;
  border-radius: 999px;
  background: rgba(0,160,227,0.14);
  border: 1px solid rgba(0,160,227,0.18);
}}
.perf-data-range-label::before {{
  content: "◉";
  color: {THEME["primary_soft"]};
  font-size: 0.9rem;
}}

.perf-shortcuts-title {{
  margin: 0.35rem 0 0.18rem 0;
  color: rgba(244,250,255,0.64);
  font-size: 0.76rem;
  font-weight: 800;
  letter-spacing: 0.05em;
  text-transform: uppercase;
}}

.perf-table-shell {{
  width: 100%;
  background: linear-gradient(180deg, rgba(11,17,30,0.96), rgba(8,13,24,0.92));
  border: 1px solid rgba(0,160,227,0.20);
  border-radius: 18px;
  overflow: hidden;
  box-shadow: 0 18px 46px rgba(0,0,0,0.32);
}}
.perf-table-head {{
  padding: 0.9rem 1rem 0.55rem 1rem;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}
.perf-table-title {{
  font-size: 0.98rem;
  font-weight: 850;
  color: #DDEBFA !important;
}}
.perf-table-scroll {{
  width: 100%;
  overflow: auto;
  max-height: 300px;
}}
table.perf-table {{
  width: 100%;
  border-collapse: collapse;
  table-layout: auto;
  color: #F4FAFF !important;
  font-size: 0.88rem;
}}
.perf-table thead th {{
  position: sticky;
  top: 0;
  z-index: 2;
  background: linear-gradient(180deg, rgba(16,24,40,0.98), rgba(10,15,26,0.98));
  color: #FFFFFF !important;
  padding: 0.75rem 0.8rem;
  text-align: left;
  font-weight: 850;
  border-bottom: 1px solid rgba(255,255,255,0.12);
  white-space: nowrap;
}}
.perf-table tbody td {{
  padding: 0.72rem 0.8rem;
  border-bottom: 1px solid rgba(255,255,255,0.06);
  vertical-align: top;
  color: #F4FAFF !important;
}}
.perf-table tbody tr:nth-child(even) {{
  background: rgba(255,255,255,0.03);
}}
.perf-table tbody tr:hover {{
  background: rgba(0,160,227,0.10);
}}
.perf-row-highlight {{
  background: rgba(0,160,227,0.08);
}}
.perf-row-muted {{
  opacity: 0.92;
}}

.perf-pos {{
  color: #33C481 !important;
  font-weight: 850;
}}
.perf-neg {{
  color: #FF6B6B !important;
  font-weight: 850;
}}
.perf-neutral {{
  color: rgba(244,250,255,0.88) !important;
  font-weight: 750;
}}
.perf-num {{
  color: rgba(244,250,255,0.92) !important;
  font-weight: 750;
}}
.perf-muted {{
  color: rgba(244,250,255,0.60) !important;
}}

.perf-empty {{
  margin-top: 0.65rem;
  color: rgba(244,250,255,0.66);
  font-size: 0.80rem;
  font-style: italic;
}}

.export-box {{
  background: linear-gradient(180deg, rgba(11,17,30,0.84), rgba(8,13,24,0.78));
  border: 1px solid rgba(0,160,227,0.18);
  border-radius: 18px;
  box-shadow: 0 18px 46px rgba(0,0,0,0.32);
  padding: 0.9rem 1rem 1rem;
}}
.export-title {{
  font-size: 0.98rem;
  font-weight: 850;
  color: #DDEBFA;
  margin-bottom: 0.25rem;
}}
.export-note {{
  color: rgba(244,250,255,0.68);
  font-size: 0.8rem;
  line-height: 1.35;
}}
div[data-testid="stToggle"],
div[data-testid="stToggle"] *,
div[data-testid="stToggle"] label,
div[data-testid="stToggle"] label *,
div[data-testid="stToggle"] span,
div[data-testid="stToggle"] p,
div[data-testid="stToggle"] > div > label > div > span,
div[data-testid="stWidgetLabel"],
div[data-testid="stWidgetLabel"] *,
div[data-testid="stWidgetLabel"] p,
[data-testid="stWidgetLabel"] p,
[data-testid="stWidgetLabel"] span,
p.st-emotion-cache-1inwz65,
.st-emotion-cache-1inwz65,
div[class*="stToggle"] p,
div[class*="stToggle"] span,
div[class*="stToggle"] label {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  fill: #FFFFFF !important;
  opacity: 1 !important;
  filter: none !important;
}}

/* Forcer via attribut data sur tous les paragraphes dans les widgets */
div[data-testid^="st"] p {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}
/* Plein écran Plotly — conserver le fond sombre */
.js-plotly-plot .bg,
.modebar-container,
.modebar,
div[data-testid="stPlotlyChart"] [class*="fullscreen"],
div[data-testid="stFullScreenFrame"],
div[data-testid="stFullScreenFrame"] > div,
div[data-testid="stFullScreenFrame"] [data-testid="stPlotlyChart"],
div[data-testid="stFullScreenFrame"] .js-plotly-plot,
div[data-testid="stFullScreenFrame"] .plot-container,
div[data-testid="stFullScreenFrame"] .svg-container,
div[data-testid="stFullScreenFrame"] .main-svg {{
  background: #0B1220 !important;
  background-color: #0B1220 !important;
}}

div[data-testid="stFullScreenFrame"] {{
  background: linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
}}

div[data-testid="stFullScreenFrame"] > div {{
  background: transparent !important;
}}
/* Tableau plein écran */
.tbl-fullscreen {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 9999 !important;
  border-radius: 0 !important;
  max-height: 100vh !important;
  overflow: auto !important;
  background: linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
}}
.tbl-fullscreen .perf-table-scroll {{
  max-height: calc(100vh - 80px) !important;
}}
/* Plein écran natif Streamlit — fond sombre */
div[data-testid="stFullScreenFrame"] {{
  background: linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
}}
div[data-testid="stFullScreenFrame"] > div,
div[data-testid="stFullScreenFrame"] > div > div {{
  background: transparent !important;
}}
div[data-testid="stFullScreenFrame"] .js-plotly-plot .main-svg,
div[data-testid="stFullScreenFrame"] .plot-container,
div[data-testid="stFullScreenFrame"] .svg-container {{
  background: transparent !important;
}}

/* =========================================================================
   Permanent blue outlines — Performance controls
   ========================================================================= */

div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"]
div[data-baseweb="select"] > div,
div[data-testid="stDateInput"]
div[data-baseweb="input"],
div[data-testid="stDateInput"]
div[data-baseweb="base-input"] {{
  border: 1px solid rgba(56, 194, 255, 0.72) !important;
  box-shadow:
    0 0 0 1px rgba(0, 160, 227, 0.12),
    0 10px 26px rgba(0, 0, 0, 0.22),
    inset 0 1px 0 rgba(255, 255, 255, 0.05) !important;
}}

div[data-testid="stSelectbox"]
div[data-baseweb="select"]:hover > div,
div[data-testid="stMultiSelect"]
div[data-baseweb="select"]:hover > div,
div[data-testid="stDateInput"]
div[data-baseweb="input"]:hover,
div[data-testid="stDateInput"]
div[data-baseweb="base-input"]:hover {{
  border-color: #61D5F8 !important;
  box-shadow:
    0 0 0 3px rgba(0, 160, 227, 0.14),
    0 12px 30px rgba(0, 0, 0, 0.28),
    0 0 18px rgba(0, 160, 227, 0.12) !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # PERFORMANCE NATIVE WIDGETS — STREAMLIT 1.61+
    # =========================================================================
    st.markdown(
        """
<style>
/* =========================================================================
   Selectbox — Select fund
   ========================================================================= */

div[data-testid="stSelectbox"]
div[data-baseweb="select"],
div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {
  min-height: 48px !important;

  background: #0E1422 !important;
  background-color: #0E1422 !important;

  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;

  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Texte du Select fund */
div[data-testid="stSelectbox"]
div[data-baseweb="select"] *,
div[data-testid="stSelectbox"]
div[data-baseweb="select"] input {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Wrapper interne du Select fund */
div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* =========================================================================
   Date inputs — Analysis start / Analysis end
   ========================================================================= */

div[data-testid="stDateInput"]
div[data-baseweb="input"],
div[data-testid="stDateInput"]
div[data-baseweb="base-input"] {
  min-height: 48px !important;

  background: #0E1422 !important;
  background-color: #0E1422 !important;

  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;

  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Wrapper interne des dates */
div[data-testid="stDateInput"]
div[data-baseweb="input"] > div,
div[data-testid="stDateInput"]
div[data-baseweb="base-input"] > div,
div[data-testid="stDateInput"]
div[data-baseweb="input"] > div > div,
div[data-testid="stDateInput"]
div[data-baseweb="base-input"] > div > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Texte des dates */
div[data-testid="stDateInput"] input {
  min-height: 46px !important;

  background: transparent !important;
  background-color: transparent !important;

  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;

  border: 0 !important;
  outline: 0 !important;
  box-shadow: none !important;
}

/* Icône calendrier */
div[data-testid="stDateInput"] svg {
  color: #DDEBFA !important;
  fill: #DDEBFA !important;
  stroke: #DDEBFA !important;
}

/* Labels */
div[data-testid="stSelectbox"] label,
div[data-testid="stDateInput"] label {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  font-weight: 800 !important;
}

/* Focus */
div[data-testid="stSelectbox"]:focus-within,
div[data-testid="stDateInput"]:focus-within {
  border-color: rgba(56,194,255,0.78) !important;
}

/* Menus ouverts : fond blanc lisible */
div[data-baseweb="menu"],
div[data-baseweb="popover"] {
  background: #FFFFFF !important;
}

div[data-baseweb="menu"] [role="option"],
div[data-baseweb="popover"] [role="option"] {
  background: #FFFFFF !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}

div[data-baseweb="menu"] [role="option"]:hover,
div[data-baseweb="popover"] [role="option"]:hover,
div[data-baseweb="menu"] [role="option"][aria-selected="true"],
div[data-baseweb="popover"] [role="option"][aria-selected="true"] {
  background: rgba(0,160,227,0.12) !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # PERFORMANCE CONTROLS — STREAMLIT 1.61+
    # =========================================================================
    st.markdown(
        """
<style>
/* =========================================================================
   Conteneur global des contrôles
   ========================================================================= */

div[data-testid="stSelectbox"],
div[data-testid="stMultiSelect"],
div[data-testid="stDateInput"] {
  width: 100% !important;
}

/* =========================================================================
   Select fund / desk / multiselect
   ========================================================================= */

div[data-testid="stSelectbox"] [data-baseweb="select"],
div[data-testid="stSelectbox"] [data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] [data-baseweb="select"],
div[data-testid="stMultiSelect"] [data-baseweb="select"] > div {
  min-height: 50px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(56,194,255,0.58) !important;
  border-radius: 13px !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 10px 26px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

/* Select fund : texte visible */
div[data-testid="stSelectbox"] [data-baseweb="select"] *,
div[data-testid="stMultiSelect"] [data-baseweb="select"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  opacity: 1 !important;
}

/* Wrappers internes */
div[data-testid="stSelectbox"] [data-baseweb="select"] > div > div,
div[data-testid="stMultiSelect"] [data-baseweb="select"] > div > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Multiselect tags */
div[data-testid="stMultiSelect"] [data-baseweb="tag"] {
  min-height: 28px !important;
  background: rgba(0,160,227,0.20) !important;
  border: 1px solid rgba(56,194,255,0.36) !important;
  border-radius: 999px !important;
  color: #DDF7FF !important;
}

div[data-testid="stMultiSelect"] [data-baseweb="tag"] * {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}

/* =========================================================================
   Analysis start / Analysis end
   ========================================================================= */

div[data-testid="stDateInput"] [data-baseweb="input"],
div[data-testid="stDateInput"] [data-baseweb="base-input"],
div[data-testid="stDateInput"] [data-baseweb="input"] > div,
div[data-testid="stDateInput"] [data-baseweb="base-input"] > div {
  min-height: 50px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(56,194,255,0.58) !important;
  border-radius: 13px !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 10px 26px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

/* Champ date HTML */
div[data-testid="stDateInput"] input {
  min-height: 48px !important;
  width: 100% !important;
  background: transparent !important;
  background-color: transparent !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
  color-scheme: dark !important;
  border: 0 !important;
  outline: 0 !important;
  box-shadow: none !important;
}

/* Icône calendrier */
div[data-testid="stDateInput"] button,
div[data-testid="stDateInput"] svg {
  color: #9BE4FF !important;
  fill: #9BE4FF !important;
  stroke: #9BE4FF !important;
}

/* =========================================================================
   Labels
   ========================================================================= */

div[data-testid="stSelectbox"] label,
div[data-testid="stMultiSelect"] label,
div[data-testid="stDateInput"] label {
  color: #DDEBFA !important;
  -webkit-text-fill-color: #DDEBFA !important;
  font-weight: 850 !important;
}

/* =========================================================================
   Focus / hover
   ========================================================================= */

div[data-testid="stSelectbox"] [data-baseweb="select"]:hover,
div[data-testid="stMultiSelect"] [data-baseweb="select"]:hover,
div[data-testid="stDateInput"] [data-baseweb="input"]:hover,
div[data-testid="stDateInput"] [data-baseweb="base-input"]:hover {
  border-color: #38C2FF !important;
  box-shadow:
    0 0 0 3px rgba(0,160,227,0.12),
    0 12px 30px rgba(0,0,0,0.28) !important;
}

/* =========================================================================
   Menus déroulants
   ========================================================================= */

div[data-baseweb="popover"],
div[data-baseweb="menu"] {
  background: #101A2B !important;
  background-color: #101A2B !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 12px !important;
}

div[data-baseweb="popover"] [role="option"],
div[data-baseweb="menu"] [role="option"] {
  background: #101A2B !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

div[data-baseweb="popover"] [role="option"]:hover,
div[data-baseweb="menu"] [role="option"]:hover,
div[data-baseweb="popover"] [role="option"][aria-selected="true"],
div[data-baseweb="menu"] [role="option"][aria-selected="true"] {
  background: rgba(0,160,227,0.22) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}
</style>
""",
        unsafe_allow_html=True,
    )
    # =========================================================================
    # PERFORMANCE CONTROLS — ELECTRIC BLUE OUTLINES
    # =========================================================================
    st.markdown(
        """
<style>
/* -------------------------------------------------------------------------
   Tous les boutons de contrôle Performance
   ------------------------------------------------------------------------- */

div[data-testid="stButton"] > button {
  min-height: 44px !important;
  border: 1px solid rgba(56,194,255,0.72) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.94),
      rgba(0,79,159,0.92)
    ) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.12),
    0 8px 22px rgba(0,0,0,0.22),
    0 0 14px rgba(0,160,227,0.10),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;
  font-weight: 850 !important;
  transition:
    transform 0.16s ease,
    border-color 0.16s ease,
    background 0.16s ease,
    box-shadow 0.16s ease !important;
}

div[data-testid="stButton"] > button:hover {
  transform: translateY(-1px) !important;
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #006AB8
    ) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.18),
    0 12px 28px rgba(0,160,227,0.28),
    0 0 22px rgba(0,160,227,0.18),
    inset 0 1px 0 rgba(255,255,255,0.14) !important;
}

div[data-testid="stButton"] > button:active {
  transform: translateY(0) !important;
}

/* -------------------------------------------------------------------------
   Boutons de périodes : YTD / 1Y / 3Y / 5Y
   ------------------------------------------------------------------------- */

.st-key-analysis_preset_ytd button,
.st-key-analysis_preset_1y button,
.st-key-analysis_preset_3y button,
.st-key-analysis_preset_5y button,
.st-key-compare_preset_ytd button,
.st-key-compare_preset_1y button,
.st-key-compare_preset_3y button,
.st-key-compare_preset_5y button {
  min-height: 46px !important;
  border: 1px solid rgba(56,194,255,0.82) !important;
  border-radius: 13px !important;
  background:
    linear-gradient(
      180deg,
      rgba(0,160,227,0.24),
      rgba(0,79,159,0.22)
    ) !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.14),
    0 0 16px rgba(0,160,227,0.12),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}

.st-key-analysis_preset_ytd button:hover,
.st-key-analysis_preset_1y button:hover,
.st-key-analysis_preset_3y button:hover,
.st-key-analysis_preset_5y button:hover,
.st-key-compare_preset_ytd button:hover,
.st-key-compare_preset_1y button:hover,
.st-key-compare_preset_3y button:hover,
.st-key-compare_preset_5y button:hover {
  border-color: #8AE8FF !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,0.84),
      rgba(0,79,159,0.94)
    ) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

/* -------------------------------------------------------------------------
   Boutons Apply
   ------------------------------------------------------------------------- */

.st-key-analysis_apply button,
.st-key-compare_apply button {
  min-height: 48px !important;
  border: 1px solid #61D5F8 !important;
  border-radius: 13px !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #004F9F
    ) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.12),
    0 12px 28px rgba(0,160,227,0.26),
    0 0 22px rgba(0,160,227,0.14),
    inset 0 1px 0 rgba(255,255,255,0.14) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
}

/* -------------------------------------------------------------------------
   Panneau autour des contrôles
   ------------------------------------------------------------------------- */

.st-key-analysis_controls_panel,
.st-key-compare_controls_panel {
  margin: 0.65rem 0 1rem !important;
  padding: 1rem 1rem 0.85rem !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 18px !important;
  background:
    radial-gradient(
      circle at 8% 0%,
      rgba(0,160,227,0.12),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      rgba(13,22,38,0.86),
      rgba(8,14,26,0.78)
    ) !important;
  box-shadow:
    0 16px 38px rgba(0,0,0,0.24),
    0 0 18px rgba(0,160,227,0.06),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

.performance-controls-title {
  margin: 0.8rem 0 0.35rem;
  color: #DDF7FF;
  font-size: 1rem;
  font-weight: 900;
  letter-spacing: -0.01em;
}

.performance-controls-caption {
  margin: 0 0 0.7rem;
  color: rgba(244,250,255,0.60);
  font-size: 0.76rem;
}
</style>
""",
        unsafe_allow_html=True,
    )
    st.markdown(
        """
<style>
/* =========================================================================
   Performance modules navigation
   ========================================================================= */

div[data-testid="stTabs"] {
  margin-top: 0.85rem !important;
}

div[data-testid="stTabs"] [data-baseweb="tab-list"] {
  display: flex !important;
  gap: 0.55rem !important;
  width: 100% !important;
  padding: 0.38rem !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 17px !important;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.94),
      rgba(8,13,24,0.88)
    ) !important;
  box-shadow:
    0 14px 34px rgba(0,0,0,0.24),
    0 0 18px rgba(0,160,227,0.07),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

div[data-testid="stTabs"] button[role="tab"],
div[data-testid="stTabs"] button[data-baseweb="tab"] {
  flex: 1 1 0 !important;
  min-height: 46px !important;
  padding: 0.65rem 1rem !important;
  border: 1px solid rgba(56,194,255,0.34) !important;
  border-radius: 12px !important;
  background:
    rgba(14,20,34,0.72) !important;
  color: rgba(244,250,255,0.68) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.68) !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
  text-align: center !important;
  transition:
    transform 0.16s ease,
    color 0.16s ease,
    border-color 0.16s ease,
    background 0.16s ease,
    box-shadow 0.16s ease !important;
}

div[data-testid="stTabs"] button[role="tab"]:hover,
div[data-testid="stTabs"] button[data-baseweb="tab"]:hover {
  transform: translateY(-1px) !important;
  border-color: #61D5F8 !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background:
    rgba(0,160,227,0.18) !important;
}

div[data-testid="stTabs"]
button[role="tab"][aria-selected="true"],
div[data-testid="stTabs"]
button[data-baseweb="tab"][aria-selected="true"] {
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.14),
    0 10px 24px rgba(0,160,227,0.24),
    inset 0 1px 0 rgba(255,255,255,0.12) !important;
}

div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {
  display: none !important;
}

/* Titre interne de chaque module */
.performance-module-heading {
  margin: 1.1rem 0 0.85rem;
  padding: 0.8rem 1rem;
  border-left: 4px solid #00B6ED;
  border-top: 1px solid rgba(56,194,255,0.26);
  border-right: 1px solid rgba(56,194,255,0.16);
  border-bottom: 1px solid rgba(56,194,255,0.16);
  border-radius: 0 14px 14px 0;
  background:
    linear-gradient(
      90deg,
      rgba(0,160,227,0.16),
      rgba(0,160,227,0.035)
    );
  box-shadow:
    0 8px 22px rgba(0,0,0,0.16),
    inset 0 1px 0 rgba(255,255,255,0.04);
}

.performance-module-heading-compare {
  border-left-color: #39B2B6;
  background:
    linear-gradient(
      90deg,
      rgba(57,178,182,0.16),
      rgba(57,178,182,0.035)
    );
}

.performance-module-title {
  color: #F4FAFF;
  font-size: 1.08rem;
  font-weight: 900;
  line-height: 1.2;
}

.performance-module-subtitle {
  margin-top: 0.25rem;
  color: rgba(244,250,255,0.62);
  font-size: 0.76rem;
  line-height: 1.4;
}
</style>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<style>
/* =========================================================================
   Performance forms and navigation
   ========================================================================= */

/* Panneaux de contrôle */
.st-key-analysis_controls_panel,
.st-key-compare_controls_panel {
  margin: 0.55rem 0 1rem !important;
  padding: 1rem 1rem 0.9rem !important;
  border: 1px solid rgba(56,194,255,0.62) !important;
  border-radius: 18px !important;
  background:
    radial-gradient(
      circle at 8% 0%,
      rgba(0,160,227,0.14),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      rgba(13,22,38,0.90),
      rgba(8,14,26,0.84)
    ) !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.10),
    0 16px 38px rgba(0,0,0,0.26),
    0 0 22px rgba(0,160,227,0.10),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
}

/* Tous les boutons de formulaire */
div[data-testid="stFormSubmitButton"] button {
  min-height: 44px !important;
  width: 100% !important;
  border: 1px solid rgba(56,194,255,0.78) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.92),
      rgba(0,79,159,0.94)
    ) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.14),
    0 8px 22px rgba(0,0,0,0.22),
    0 0 16px rgba(0,160,227,0.12),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;
  font-weight: 850 !important;
}

/* Hover */
div[data-testid="stFormSubmitButton"] button:hover {
  transform: translateY(-1px) !important;
  border-color: #8AE8FF !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #006AB8
    ) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.18),
    0 12px 28px rgba(0,160,227,0.30),
    0 0 22px rgba(0,160,227,0.18) !important;
}

/* Bouton Apply dans le formulaire */
.st-key-analysis_controls_form
div[data-testid="stFormSubmitButton"]:last-child button,
.st-key-compare_controls_form
div[data-testid="stFormSubmitButton"]:last-child button {
  min-height: 48px !important;
  margin-top: 0.55rem !important;
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #004F9F
    ) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.14),
    0 12px 28px rgba(0,160,227,0.28),
    inset 0 1px 0 rgba(255,255,255,0.12) !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
}

/* Onglets Analysis / Compare Funds */
div[data-testid="stTabs"] [data-baseweb="tab-list"] {
  display: flex !important;
  gap: 0.55rem !important;
  padding: 0.38rem !important;
  border: 1px solid rgba(56,194,255,0.48) !important;
  border-radius: 17px !important;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.94),
      rgba(8,13,24,0.88)
    ) !important;
  box-shadow:
    0 14px 34px rgba(0,0,0,0.24),
    0 0 18px rgba(0,160,227,0.08) !important;
}

div[data-testid="stTabs"] button[role="tab"] {
  flex: 1 1 0 !important;
  min-height: 46px !important;
  border: 1px solid rgba(56,194,255,0.38) !important;
  border-radius: 12px !important;
  background: rgba(14,20,34,0.72) !important;
  color: rgba(244,250,255,0.70) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.70) !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
}

div[data-testid="stTabs"] button[role="tab"]:hover {
  border-color: #61D5F8 !important;
  background: rgba(0,160,227,0.18) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

div[data-testid="stTabs"]
button[role="tab"][aria-selected="true"] {
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.16),
    0 10px 24px rgba(0,160,227,0.24) !important;
}

div[data-testid="stTabs"] [data-baseweb="tab-highlight"] {
  display: none !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

@st.cache_data(
    show_spinner=False,
    ttl=60,
)
def find_latest_performance_catalog_file(
    folder_str: str,
) -> str:
    """
    Retourne le fichier Excel le plus récemment modifié dans le répertoire.

    Les fichiers temporaires Excel (~$...) sont ignorés.
    """
    folder = Path(folder_str)

    if not folder.exists():
        raise FileNotFoundError(
            f"Performance catalog folder not found: {folder}"
        )

    candidates: list[Path] = []

    for path in folder.iterdir():
        if not path.is_file():
            continue

        if path.name.startswith("~$"):
            continue

        if path.suffix.lower() not in SUPPORTED_CATALOG_EXTENSIONS:
            continue

        candidates.append(path)

    if not candidates:
        raise FileNotFoundError(
            "No usable Excel file was found in: "
            f"{folder}"
        )

    return str(
        max(
            candidates,
            key=lambda path: (
                path.stat().st_mtime,
                path.name.casefold(),
            ),
        )
    )

# =============================================================================
# CATALOG LOADING
# =============================================================================
@st.cache_data(show_spinner=False)
def load_performance_catalog(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge le catalogue depuis le dernier fichier du dossier All Funds.

    Structure attendue :
    - A : Name (share class), conservé à titre informatif ;
    - B : ISIN Code/Pseudo ISIN Code ;
    - C : Decalog shareclass code ;
    - D : Share Code, utilisé par l'API ;
    - E : Name (Share), utilisé comme nom affiché.
    """
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Performance catalog file not found: {path}"
        )

    raw = pd.read_excel(
        path,
        sheet_name=PERFORMANCE_XLSX_SHEET,
        engine="openpyxl",
        header=0,
        usecols="A:F",
        dtype=object,
    )

    raw = raw.dropna(
        axis=0,
        how="all",
    ).copy()

    raw.columns = [
        str(column)
        .replace("\xa0", " ")
        .strip()
        for column in raw.columns
    ]

    required_columns = {
        "Name (Share)",
        "ISIN Code/Pseudo ISIN Code",
        "Decalog shareclass code",
        "Share Code",
        "Reference class currency",
    }

    missing_columns = (
        required_columns
        - set(raw.columns)
    )

    if missing_columns:
        available_columns = ", ".join(
            repr(column)
            for column in raw.columns
        )

        raise ValueError(
            "Missing required column(s) in "
            f"'{PERFORMANCE_XLSX_SHEET}': "
            f"{', '.join(sorted(missing_columns))}. "
            f"Available columns: {available_columns}"
        )

    catalog = pd.DataFrame(
        {
            # Nom affiché dans les sélecteurs et les résultats.
            "Fund": raw["Name (Share)"],

            # Nom du compartiment conservé à titre informatif.
            "Fund Base Name": (
                raw["Name (share class)"]
                if "Name (share class)" in raw.columns
                else ""
            ),

            "ISIN": raw[
                "ISIN Code/Pseudo ISIN Code"
            ],
            "Decalog": raw[
                "Decalog shareclass code"
            ],
            "Share Code": raw[
                "Share Code"
            ],
            "Currency": raw[
            "Reference class currency"
            ],
        }
    )

    catalog["Fund"] = (
        catalog["Fund"]
        .astype("string")
        .fillna("")
        .str.replace(
            "\xa0",
            " ",
            regex=False,
        )
        .str.replace(
            r"\s+",
            " ",
            regex=True,
        )
        .str.strip()
    )

    catalog["ISIN"] = (
        catalog["ISIN"]
        .map(_normalize_excel_code)
    )

    catalog["Decalog"] = (
        catalog["Decalog"]
        .map(_normalize_excel_code)
    )

    catalog["Share Code"] = (
        catalog["Share Code"]
        .map(_normalize_excel_code)
    )

    catalog["Fund Base Name"] = (
        catalog["Fund Base Name"]
        .astype("string")
        .fillna("")
        .str.replace(
            "\xa0",
            " ",
            regex=False,
        )
        .str.replace(
            r"\s+",
            " ",
            regex=True,
        )
        .str.strip()
    )

    catalog = catalog[
        catalog["Fund"].str.len().gt(0)
        & catalog["Share Code"].str.len().gt(0)
        & catalog["Currency"].str.len().eq(3)
    ].copy()

    catalog["Source file"] = path.name
    catalog["Source sheet"] = PERFORMANCE_XLSX_SHEET

    return (
        catalog.drop_duplicates(
            subset=[
                "Fund",
                "ISIN",
                "Decalog",
                "Share Code",
                "Currency",
            ],
            keep="first",
        )
        .sort_values(
            [
                "Fund",
                "Decalog",
                "ISIN",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

# =============================================================================
# API / DATA PARSING
# =============================================================================
@st.cache_resource(show_spinner=False)
def _performance_http_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=2,
        connect=2,
        read=2,
        backoff_factor=0.25,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset({"GET"}),
        raise_on_status=False,
    )

    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=max(8, MAX_COMPARE_FUNDS * 2),
        pool_maxsize=max(8, MAX_COMPARE_FUNDS * 2),
    )

    session.mount("https://", adapter)
    session.mount("http://", adapter)
    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (Alpha-Fixed-Income-Dashboard)",
            "Accept": "application/json",
            "Connection": "keep-alive",
        }
    )

    return session


def _parse_api_date(
    value: Any,
) -> pd.Timestamp:
    """
    Parse une date API sans conversion UTC.

    On conserve les dix premiers caractères afin d'éviter qu'une date
    à minuit +0200 ne soit déplacée au jour précédent.
    """
    text = str(value or "").strip()

    if not text:
        return pd.NaT

    return pd.to_datetime(
        text[:10],
        format="%Y-%m-%d",
        errors="coerce",
    )


def _extract_json_records(
    payload: Any,
) -> list[dict[str, Any]]:
    if isinstance(payload, list):
        return [
            item
            for item in payload
            if isinstance(item, dict)
        ]

    if isinstance(payload, dict):
        data = payload.get("data")

        if isinstance(data, list):
            return [
                item
                for item in data
                if isinstance(item, dict)
            ]

        return [payload]

    return []


def _request_json(
    url: str,
    *,
    timeout: tuple[int, int] = (8, 60),
) -> Any:
    response = _performance_http_session().get(
        url,
        timeout=timeout,
        verify=PERFORMANCE_API_VERIFY_SSL,
    )

    if response.status_code >= 400:
        preview = response.text[:500].strip()

        raise RuntimeError(
            f"API error {response.status_code}: "
            f"{preview or 'empty response'}"
        )

    try:
        return response.json()
    except requests.exceptions.JSONDecodeError as exc:
        preview = response.text[:500].strip()

        raise RuntimeError(
            "The API returned invalid JSON. "
            f"Response: {preview or 'empty response'}"
        ) from exc


def _build_codification_url(
    share_code: str,
) -> str:
    normalized_share_code = (
        str(share_code).strip().upper()
    )

    if not normalized_share_code:
        raise ValueError(
            "Share Code is required."
        )

    return (
        f"{PERFORMANCE_CODIFICATION_API_URL.rstrip('/')}/"
        f"{urllib.parse.quote(normalized_share_code, safe='')}"
    )


@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def resolve_portfolio_codification(
    share_code: str,
) -> tuple[str, str]:
    """
    Résout un Share Code en :
    - codePort, utilisé comme assetcode ;
    - codeTypePart, utilisé comme assetsharecode.
    """
    normalized_share_code = (
        str(share_code).strip().upper()
    )

    payload = _request_json(
        _build_codification_url(
            normalized_share_code
        ),
        timeout=(8, 30),
    )

    if not isinstance(payload, dict):
        raise RuntimeError(
            "Invalid codification API response."
        )

    candidates: list[dict[str, Any]] = []

    front_codification = payload.get(
        "frontCodification"
    )

    if isinstance(
        front_codification,
        dict,
    ):
        candidates.append(
            front_codification
        )

    codifications = payload.get(
        "codifications"
    )

    if isinstance(
        codifications,
        dict,
    ):
        # REFPRO est prioritaire.
        refpro_entries = codifications.get(
            "REFPRO",
            [],
        )

        if isinstance(
            refpro_entries,
            list,
        ):
            candidates.extend(
                item
                for item in refpro_entries
                if isinstance(item, dict)
            )

        # Fallback sur les autres codifications.
        for entries in codifications.values():
            if not isinstance(entries, list):
                continue

            candidates.extend(
                item
                for item in entries
                if isinstance(item, dict)
            )

    for candidate in candidates:
        code_port = str(
            candidate.get("codePort") or ""
        ).strip().upper()

        share_type = str(
            candidate.get("codeTypePart") or ""
        ).strip().upper()

        if code_port:
            return (
                code_port,
                share_type or "C",
            )

    raise RuntimeError(
        "No codePort was found for Share Code "
        f"'{normalized_share_code}'."
    )


def _build_reporting_performance_url(
    *,
    portfolio_code: str,
    share_type: str,
    currency: str,
    date_from: Any,
    date_to: Any,
) -> str:
    normalized_currency = _normalize_currency(
        currency
)
    start_date = pd.Timestamp(
        date_from
    ).normalize()

    end_date = pd.Timestamp(
        date_to
    ).normalize()

    if start_date > end_date:
        raise ValueError(
            "dateFrom must be earlier than or equal to dateTo."
        )

    # Liste de tuples nécessaire pour répéter codereqperf.
    params = [
        ("dateCalculPerf", "false"),
        (
            "dateFrom",
            start_date.strftime("%Y%m%d"),
        ),
        (
            "dateTo",
            end_date.strftime("%Y%m%d"),
        ),
        (
            "currency",
            normalized_currency,
        ),
        (
            "indiceType",
            "('BENCHMARK')",
        ),
        (
            "assetcode",
            str(portfolio_code).strip().upper(),
        ),
        (
            "assetsharecode",
            str(share_type).strip().upper() or "C",
        ),
        (
            "codereqperf",
            NET_BASE100_CODE,
        ),
        (
            "codereqperf",
            GROSS_BASE100_CODE,
        ),
    ]

    query_string = urllib.parse.urlencode(
        params,
        doseq=True,
        safe="()",
    )

    return (
        f"{PERFORMANCE_REPORTING_API_URL}?"
        f"{query_string}"
    )


@st.cache_data(
    show_spinner=False,
    ttl=4 * 3600,
    max_entries=256,
)
def fetch_reporting_performance(
    portfolio_code: str,
    share_type: str,
    currency: str,
    date_from_iso: str,
    date_to_iso: str,
) -> list[dict[str, Any]]:
    url = _build_reporting_performance_url(
        portfolio_code=portfolio_code,
        share_type=share_type,
        currency=currency,
        date_from=date_from_iso,
        date_to=date_to_iso,
    )

    payload = _request_json(
        url,
        timeout=(8, 90),
    )

    return _extract_json_records(payload)


def _series_from_reporting_records(
    records: list[dict[str, Any]],
    *,
    request_code: str,
    date_field: str,
    value_field: str,
    output_column: str,
) -> pd.DataFrame:
    selected_records = [
        record
        for record in records
        if str(
            record.get("codereqPerf") or ""
        ).strip().upper()
        == request_code.upper()
    ]

    if not selected_records:
        return pd.DataFrame(
            columns=[
                "clientDate",
                output_column,
            ]
        )

    output = pd.DataFrame(
        {
            "clientDate": [
                _parse_api_date(
                    record.get(date_field)
                )
                for record in selected_records
            ],
            output_column: [
                pd.to_numeric(
                    record.get(value_field),
                    errors="coerce",
                )
                for record in selected_records
            ],
        }
    )

    output = (
        output.dropna(
            subset=["clientDate"]
        )
        .sort_values("clientDate")
        .drop_duplicates(
            subset=["clientDate"],
            keep="last",
        )
        .reset_index(drop=True)
    )

    return output

def _extract_benchmark_base100(
    records: list[dict[str, Any]],
) -> pd.DataFrame:
    """
    Extrait la série Base 100 du benchmark.

    Priorité :
    1. benchmarkPerformance du bloc Gross VL_BASE100_B_DTD ;
    2. benchmarkPerformance du bloc Net VL_BASE100_DTD.

    Si les deux blocs contiennent une série exploitable, la série ayant
    le plus de points est retenue. En cas d'égalité, le bloc Gross est
    prioritaire.
    """
    candidates: list[
        tuple[int, int, pd.DataFrame]
    ] = []

    request_codes = [
        GROSS_BASE100_CODE,
        NET_BASE100_CODE,
    ]

    for priority, request_code in enumerate(
        request_codes
    ):
        benchmark_series = (
            _series_from_reporting_records(
                records,
                request_code=request_code,
                date_field="benchmarkPerformanceEndDate",
                value_field="benchmarkPerformance",
                output_column="benchmarkValue",
            )
        )

        if benchmark_series.empty:
            continue

        benchmark_series[
            "benchmarkValue"
        ] = _to_base100(
            benchmark_series[
                "benchmarkValue"
            ]
        )

        valid_points = int(
            pd.to_numeric(
                benchmark_series["benchmarkValue"],
                errors="coerce",
            )
            .replace([np.inf, -np.inf], np.nan)
            .notna()
            .sum()
        )

        if valid_points < 2:
            continue

        # Le premier élément favorise le nombre de points.
        # Le second favorise Gross en cas d'égalité.
        gross_priority = (
            1
            if request_code == GROSS_BASE100_CODE
            else 0
        )

        candidates.append(
            (
                valid_points,
                gross_priority,
                benchmark_series,
            )
        )

    if not candidates:
        return pd.DataFrame(
            columns=[
                "clientDate",
                "benchmarkValue",
            ]
        )

    candidates.sort(
        key=lambda item: (
            item[0],
            item[1],
        ),
        reverse=True,
    )

    return candidates[0][2]

def _to_base100(
    values: pd.Series,
) -> pd.Series:
    """
    Normalise une série en Base 100.

    - Si les valeurs sont déjà des niveaux proches de 100, elles sont
      conservées puis rebasées.
    - Si elles ressemblent à des rendements DTD, elles sont composées.
    """
    numeric_values = pd.to_numeric(
        values,
        errors="coerce",
    ).astype(float)

    valid_values = numeric_values.dropna()

    if valid_values.empty:
        return numeric_values

    looks_like_returns = (
        valid_values.abs().quantile(0.95) <= 2.0
        and valid_values.abs().median() < 0.20
    )

    if looks_like_returns:
        return (
            1.0
            + numeric_values.fillna(0.0)
        ).cumprod() * 100.0

    first_value = float(
        valid_values.iloc[0]
    )

    if first_value <= 0:
        return numeric_values

    return (
        numeric_values
        / first_value
        * 100.0
    )


def _extract_benchmark_code(
    records: list[dict[str, Any]],
) -> str:
    for record in records:
        benchmark_code = str(
            record.get("benchmarkCode") or ""
        ).strip()

        if benchmark_code:
            return benchmark_code

    return ""


def _extract_performance_benchmark_name(
    records: list[dict[str, Any]],
) -> str:
    for record in records:
        benchmark_name = str(
            record.get("benchmarkName") or ""
        ).strip()

        if benchmark_name:
            return benchmark_name

    return "—"


@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def fetch_benchmark_reporting_label(
    benchmark_code: str,
) -> str:
    normalized_code = str(
        benchmark_code or ""
    ).strip()

    if not normalized_code:
        return "—"

    params = {
        "benchId": normalized_code,
    }

    url = (
        f"{BENCHMARK_API_URL}?"
        f"{urllib.parse.urlencode(params)}"
    )

    payload = _request_json(
        url,
        timeout=(8, 30),
    )

    benchmark_records = (
        payload
        if isinstance(payload, list)
        else [payload]
        if isinstance(payload, dict)
        else []
    )

    for benchmark in benchmark_records:
        if not isinstance(benchmark, dict):
            continue

        local_names = benchmark.get(
            "localNames",
            [],
        )

        if isinstance(local_names, list):
            for local_name in local_names:
                if not isinstance(
                    local_name,
                    dict,
                ):
                    continue

                if (
                    str(
                        local_name.get("type")
                        or ""
                    )
                    .strip()
                    .upper()
                    == "REPORTING_LABEL"
                ):
                    name = str(
                        local_name.get("name")
                        or ""
                    ).strip()

                    if name:
                        return name

        root_name = str(
            benchmark.get("name") or ""
        ).strip()

        if root_name:
            return root_name

    return "—"


def _reporting_records_to_legacy_rows(
    records: list[dict[str, Any]],
    *,
    currency: str,
) -> list[dict[str, Any]]:
    """
    Convertit la nouvelle API vers le schéma historique du dashboard.

    Mapping :
    - VL_BASE100_DTD / portfolioPerformance
        -> netBase100
    - VL_BASE100_B_DTD / portfolioPerformance
        -> grossBase100
    - benchmarkPerformance du bloc Gross, sinon du bloc Net
        -> benchmarkValue
    """
    normalized_currency = _normalize_currency(
        currency
    )

    if not records:
        return []
    """
    Convertit la nouvelle API vers le schéma historique du dashboard.

    Mapping :
    - VL_BASE100_DTD / portfolioPerformance
        -> netBase100
    - VL_BASE100_B_DTD / portfolioPerformance
        -> grossBase100
    - benchmarkPerformance du bloc Gross, sinon du bloc Net
        -> benchmarkValue
    """
    if not records:
        return []

    # -------------------------------------------------------------------------
    # Performance nette
    # -------------------------------------------------------------------------
    net_series = _series_from_reporting_records(
        records,
        request_code=NET_BASE100_CODE,
        date_field="portfolioPerformanceEndDate",
        value_field="portfolioPerformance",
        output_column="netBase100",
    )

    if not net_series.empty:
        net_series["netBase100"] = _to_base100(
            net_series["netBase100"]
        )

    # -------------------------------------------------------------------------
    # Performance brute
    # -------------------------------------------------------------------------
    gross_series = _series_from_reporting_records(
        records,
        request_code=GROSS_BASE100_CODE,
        date_field="portfolioPerformanceEndDate",
        value_field="portfolioPerformance",
        output_column="grossBase100",
    )

    if not gross_series.empty:
        gross_series["grossBase100"] = _to_base100(
            gross_series["grossBase100"]
        )

    # -------------------------------------------------------------------------
    # Benchmark
    # -------------------------------------------------------------------------
    benchmark_series = _extract_benchmark_base100(
        records
    )

    if net_series.empty and gross_series.empty:
        return []

    # -------------------------------------------------------------------------
    # Fusion des séries
    # -------------------------------------------------------------------------
    if not net_series.empty:
        output = net_series.copy()
    else:
        output = pd.DataFrame(
            columns=["clientDate"]
        )

    if not gross_series.empty:
        if output.empty:
            output = gross_series.copy()
        else:
            output = output.merge(
                gross_series,
                on="clientDate",
                how="outer",
            )

    if not benchmark_series.empty:
        output = output.merge(
            benchmark_series,
            on="clientDate",
            how="outer",
        )

    # Garantit la présence des colonnes attendues.
    if "netBase100" not in output.columns:
        output["netBase100"] = np.nan

    if "grossBase100" not in output.columns:
        output["grossBase100"] = np.nan

    if "benchmarkValue" not in output.columns:
        output["benchmarkValue"] = np.nan

    output = (
        output.sort_values("clientDate")
        .drop_duplicates(
            subset=["clientDate"],
            keep="last",
        )
        .reset_index(drop=True)
    )

    # -------------------------------------------------------------------------
    # Métadonnées benchmark
    # -------------------------------------------------------------------------
    benchmark_code = _extract_benchmark_code(
        records
    )

    performance_benchmark_name = (
        _extract_performance_benchmark_name(
            records
        )
    )

    try:
        reporting_label = (
            fetch_benchmark_reporting_label(
                benchmark_code
            )
        )
    except Exception:
        reporting_label = "—"

    benchmark_name = (
        reporting_label
        if reporting_label != "—"
        else performance_benchmark_name
    )

    output["benchmarkName"] = benchmark_name
    output["benchmarkCode"] = benchmark_code
    output["currency"] = normalized_currency
    output["navCurrency"] = normalized_currency

    return output.to_dict(
        orient="records"
    )


@st.cache_data(
    show_spinner=False,
    ttl=4 * 3600,
    max_entries=256,
)
def fetch_performance_json(
    share_code: str,
    currency: str,
    date_from_iso: str,
    date_to_iso: str,
) -> list[dict[str, Any]]:
    """
    Pipeline complet :

    1. Share Code -> codePort/codeTypePart ;
    2. appel de la nouvelle API Performance avec la devise de référence ;
    3. conversion vers le schéma interne historique.
    """
    normalized_currency = _normalize_currency(
        currency
    )

    portfolio_code, share_type = (
        resolve_portfolio_codification(
            share_code
        )
    )

    records = fetch_reporting_performance(
        portfolio_code=portfolio_code,
        share_type=share_type,
        currency=normalized_currency,
        date_from_iso=date_from_iso,
        date_to_iso=date_to_iso,
    )

    return _reporting_records_to_legacy_rows(
        records,
        currency=normalized_currency,
    )

def _sort_and_deduplicate_records(
    df: pd.DataFrame,
) -> pd.DataFrame:
    if df is None or df.empty:
        return df

    sort_columns = ["clientDate"]
    ascending = [True]

    for column in [
        "grossBase100",
        "netBase100",
    ]:
        if column in df.columns:
            df[column] = pd.to_numeric(
                df[column],
                errors="coerce",
            )
            sort_columns.append(column)
            ascending.append(False)

    return (
        df.sort_values(
            sort_columns,
            ascending=ascending,
            na_position="last",
        )
        .drop_duplicates(
            subset=["clientDate"],
            keep="first",
        )
        .sort_values("clientDate")
        .reset_index(drop=True)
    )

def _records_to_df(
    records: list[dict[str, Any]],
    user_start: pd.Timestamp,
    user_end: pd.Timestamp,
) -> tuple[pd.DataFrame, pd.Timestamp | None, pd.Timestamp | None]:
    if not records:
        return pd.DataFrame(), None, None

    df = pd.DataFrame(records).copy()
    if "clientDate" not in df.columns:
        return pd.DataFrame(), None, None

    df["clientDate"] = df["clientDate"].map(_as_date_yyyy_mm_dd)
    df = df.dropna(subset=["clientDate"]).copy()
    if df.empty:
        return pd.DataFrame(), None, None

    # Trier par date puis par valeur décroissante : garde la vraie VL (la plus haute),
    # pas un zéro de remplissage
    df = _sort_and_deduplicate_records(df)

    # L'API a déjà ajusté les bornes non ouvrées :
    # - dateFrom vers le jour ouvré suivant ;
    # - dateTo vers le jour ouvré précédent.
    #
    # Les dates réellement utilisées sont donc directement la première
    # et la dernière date retournées par l'API.
    window = df[
        df["clientDate"].between(
            pd.Timestamp(user_start).normalize(),
            pd.Timestamp(user_end).normalize(),
            inclusive="both",
        )
    ].copy()

    if window.empty:
        return pd.DataFrame(), None, None

    snapped_start = pd.Timestamp(
        window["clientDate"].min()
    ).normalize()

    snapped_end = pd.Timestamp(
        window["clientDate"].max()
    ).normalize()

    numeric_cols = [
        "netBase100",
        "grossBase100",
        "benchmarkValue",
        "nav",
        "netPerf",
        "grossPerf",
        "benchPerf",
        "feesRate",
        "numberOfShares",
        "navShareLevel",
        "navClassLevel",
        "navPortfolioLevel",
    ]
    for c in numeric_cols:
        if c in window.columns:
            window[c] = pd.to_numeric(window[c], errors="coerce")

    for c in ["benchmarkName", "codeDecalog", "codeHisto", "codeIsin", "codePtf", "currency", "navCurrency"]:
        if c in window.columns:
            window[c] = window[c].astype(str).replace({"nan": "", "None": ""}).str.strip()

    window = _sort_and_deduplicate_records(window)

    # Remplacer les zéros par NaN sur les colonnes price (zéro = valeur invalide)
    for _col in ["netBase100", "grossBase100", "benchmarkValue"]:
        if _col in window.columns:
            window[_col] = window[_col].where(window[_col] > 0, np.nan)
    return window, snapped_start, snapped_end


@st.cache_data(show_spinner=False, ttl=4 * 3600, max_entries=256)
def _build_display_frame(df: pd.DataFrame, show_gross: bool) -> tuple[pd.DataFrame, str]:
    x = df.copy()
    x["clientDate"] = pd.to_datetime(x["clientDate"], errors="coerce")
    x = (
        x.dropna(subset=["clientDate"])
        .sort_values("clientDate")
        .drop_duplicates(subset=["clientDate"], keep="last")
        .reset_index(drop=True)
    )

    def _safe_rebase(col: str) -> pd.Series:
        if col not in x.columns:
            return pd.Series(np.nan, index=x.index)
        s = pd.to_numeric(x[col], errors="coerce").astype(float)
        # Zéros = valeurs invalides → NaN
        s = s.where(s > 0, np.nan)
        valid_mask = s.notna() & np.isfinite(s)
        if not valid_mask.any():
            return pd.Series(np.nan, index=x.index)
        # Base = première valeur VALIDE de la période sélectionnée (position chronologique)
        first_idx = int(valid_mask.idxmax())
        first_val = float(s.iloc[first_idx])
        if first_val <= 0:
            return pd.Series(np.nan, index=x.index)
        return s / first_val * 100.0

    x["netBase100_rebased"] = _safe_rebase("netBase100")
    x["grossBase100_rebased"] = _safe_rebase("grossBase100") if show_gross else pd.Series(np.nan, index=x.index)
    x["benchmarkValue_rebased"] = _safe_rebase("benchmarkValue")

    benchmark_name = "—"
    if "benchmarkName" in x.columns:
        benchmark_name = _last_non_empty(x["benchmarkName"])

    return x, benchmark_name


@st.cache_data(show_spinner=False, ttl=4 * 3600, max_entries=256)
def _fund_payload(
    records: list[dict[str, Any]],
    user_start: pd.Timestamp,
    user_end: pd.Timestamp,
    show_gross: bool,
) -> dict[str, Any]:
    df, snapped_start, snapped_end = _records_to_df(records, user_start, user_end)
    if df.empty:
        return {
            "df": pd.DataFrame(),
            "display_df": pd.DataFrame(),
            "benchmark_name": "—",
            "snapped_start": snapped_start,
            "snapped_end": snapped_end,
            "net_perf": None,
            "gross_perf": None,
            "bench_perf": None,
            "net_last": None,
            "gross_last": None,
            "bench_last": None,
            "nav_currency": "—",
        }

    display_df, benchmark_name = _build_display_frame(df, show_gross=show_gross)

    def _last_num(col: str) -> float | None:
        if col not in display_df.columns:
            return None
        s = pd.to_numeric(display_df[col], errors="coerce").dropna()
        return float(s.iloc[-1]) if not s.empty else None

    nav_currency = "—"
    for col in ["navCurrency", "currency", "ccy", "Currency"]:
        if col in display_df.columns:
            nav_currency = _last_non_empty(display_df[col])
            if nav_currency != "—":
                break

    return {
        "df": df,
        "display_df": display_df,
        "benchmark_name": benchmark_name,
        "snapped_start": snapped_start,
        "snapped_end": snapped_end,
        "net_perf": _direct_perf_from_col(display_df, "netBase100"),
        "gross_perf": _direct_perf_from_col(display_df, "grossBase100") if show_gross else None,
        "bench_perf": _direct_perf_from_col(display_df, "benchmarkValue"),
        "net_last": _last_num("netBase100"),
        "gross_last": _last_num("grossBase100"),
        "bench_last": _last_num("benchmarkValue"),
        "nav_currency": nav_currency,
    }


# =============================================================================
# ANALYTICS
# =============================================================================
@st.cache_data(show_spinner=False, ttl=4 * 3600, max_entries=256)
def _calc_risk_metrics(df: pd.DataFrame, fund_col: str, bench_col: str | None = None) -> dict[str, Any]:
    out: dict[str, Any] = {}

    cols = ["clientDate", fund_col] + ([bench_col] if bench_col and bench_col in df.columns else [])
    x = df[cols].copy()
    x["clientDate"] = pd.to_datetime(x["clientDate"], errors="coerce")
    x[fund_col] = pd.to_numeric(x[fund_col], errors="coerce")
    if bench_col and bench_col in x.columns:
        x[bench_col] = pd.to_numeric(x[bench_col], errors="coerce")

    x = x.dropna(subset=["clientDate"]).sort_values("clientDate").drop_duplicates("clientDate", keep="last").reset_index(drop=True)
    if x.empty or fund_col not in x.columns:
        return out

    fund = x.set_index("clientDate")[fund_col].astype(float)
    fund_ret = _methodology_returns(
        fund,
        fund.index.to_series(),
    )
    rf_daily = 0.0
    # Séries propres pour drawdown et monthly (index entier, sans NaN de tête)
    # Séries propres pour drawdown et monthly — on purge les NaN de Value
    _dd_raw = x[["clientDate", fund_col]].copy()
    _dd_raw[fund_col] = pd.to_numeric(_dd_raw[fund_col], errors="coerce")
    _dd_raw = _dd_raw.dropna(subset=[fund_col]).reset_index(drop=True)
    _dd_dates = _dd_raw["clientDate"].reset_index(drop=True)
    _dd_values = _dd_raw[fund_col].reset_index(drop=True)


    def vol_ann(s: pd.Series) -> float | None:
        s = s.dropna()
        if len(s) < 2:
            return None
        return float(s.std(ddof=1) * np.sqrt(52))

    def sharpe_ratio(s: pd.Series) -> float | None:
        s = s.dropna()
        if len(s) < 2:
            return None
        sd = s.std(ddof=1)
        if sd == 0 or pd.isna(sd):
            return None
        return float((s.mean() - rf_daily) / sd * np.sqrt(252))

    def sortino_ratio(s: pd.Series) -> float | None:
        s = s.dropna()
        if len(s) < 2:
            return None
        dn = s[s < rf_daily] - rf_daily
        if len(dn) < 2:
            return None
        sd = dn.std(ddof=1)
        if sd == 0 or pd.isna(sd):
            return None
        return float((s.mean() - rf_daily) / sd * np.sqrt(252))

    out["vol_ann"] = vol_ann(fund_ret)
    out["benchmark_vol_ann"] = np.nan
    out["sharpe"] = sharpe_ratio(fund_ret)
    out["sortino"] = sortino_ratio(fund_ret)

    dd_stats = _drawdown_stats(_dd_dates, _dd_values)
    out["max_dd"] = dd_stats["max_dd"]
    out["max_dd_period"] = dd_stats["max_dd_period"]
    out["drawdown_days"] = dd_stats["drawdown_days"]
    out["peak_date"] = dd_stats["peak_date"]
    out["trough_date"] = dd_stats["trough_date"]
    out["recovery_date"] = dd_stats["recovery_date"]
    out["recovery_pct"] = dd_stats["recovery_pct"]
    out["recovery_days"] = dd_stats["recovery_days"]
    out["recovered"] = dd_stats["recovered"]

    best, worst = _month_return_summary(_dd_values, _dd_dates)
    out["best_month_value"] = best[0]
    out["best_month_date"] = best[1]
    out["worst_month_value"] = worst[0]
    out["worst_month_date"] = worst[1]

    if bench_col and bench_col in x.columns:
        bench = x.set_index("clientDate")[bench_col].astype(float)
        bench_ret = _methodology_returns(
            bench,
            bench.index.to_series(),
        )
        out["benchmark_vol_ann"] = vol_ann(bench_ret)
        active = fund_ret.align(
            bench_ret,
            join="inner",
        )[0] - fund_ret.align(
            bench_ret,
            join="inner",
        )[1]

        active_clean = active.dropna()
        out["tracking_error"] = float(active_clean.std(ddof=1) * np.sqrt(52)) if len(active_clean) >= 2 else np.nan
        active_std = active_clean.std(ddof=1) if len(active_clean) >= 2 else np.nan
        out["info_ratio"] = float(active_clean.mean() / active_std * np.sqrt(52)) if pd.notna(active_std) and active_std != 0 else np.nan

        aligned = pd.concat([fund_ret.rename("fund"), bench_ret.rename("bench")], axis=1).dropna()
        if len(aligned) >= 3:
            cov = np.cov(aligned["fund"], aligned["bench"], ddof=1)
            var_b = cov[1, 1]
            beta = float(cov[0, 1] / var_b) if var_b not in (0, np.nan) else np.nan
            corr = float(aligned["fund"].corr(aligned["bench"]))
            r2 = float(corr**2) if pd.notna(corr) else np.nan
            # Alpha de Jensen annualisé (CAPM) : Rp_ann - [Rf_ann + beta*(Rb_ann - Rf_ann)]
            rf_ann = rf_daily * 52
            rp_ann = float(aligned["fund"].mean() * 52)
            rb_ann = float(aligned["bench"].mean() * 52)
            alpha = float(rp_ann - (rf_ann + beta * (rb_ann - rf_ann))) if pd.notna(beta) else np.nan
            # Treynor : (Rp_ann - Rf_ann) / beta
            treynor = float((rp_ann - rf_ann) / beta) if pd.notna(beta) and beta != 0 else np.nan
            out["beta"] = beta
            out["corr"] = corr
            out["r2"] = r2
            out["alpha_ann"] = alpha
            out["treynor"] = treynor
        else:
            out["beta"] = np.nan
            out["corr"] = np.nan
            out["r2"] = np.nan
            out["alpha_ann"] = np.nan
            out["treynor"] = np.nan
    else:
        out["tracking_error"] = np.nan
        out["info_ratio"] = np.nan
        out["beta"] = np.nan
        out["corr"] = np.nan
        out["r2"] = np.nan
        out["alpha_ann"] = np.nan
        out["treynor"] = np.nan

    return out

def _calc_monthly_perf(df: pd.DataFrame, col: str) -> tuple[str, str]:
    if df is None or df.empty or "clientDate" not in df.columns or col not in df.columns:
        return "—", "—"

    x = df[["clientDate", col]].copy()
    x["clientDate"] = pd.to_datetime(x["clientDate"], errors="coerce")
    x[col] = pd.to_numeric(x[col], errors="coerce")
    x = x.dropna(subset=["clientDate"]).sort_values("clientDate")
    if x.empty:
        return "—", "—"

    monthly = (
        x.set_index("clientDate")[col]
        .resample("ME")
        .last()
        .pct_change(fill_method=None)
        .dropna()
    )
    if monthly.empty:
        return "—", "—"

    best_dt = monthly.idxmax()
    worst_dt = monthly.idxmin()

    best_txt = f"{float(monthly.loc[best_dt]):+.2%} ({pd.Timestamp(best_dt):%b-%Y})"
    worst_txt = f"{float(monthly.loc[worst_dt]):+.2%} ({pd.Timestamp(worst_dt):%b-%Y})"
    return best_txt, worst_txt

@st.cache_data(show_spinner=False, ttl=4 * 3600, max_entries=256)
def _analysis_tables(
    df: pd.DataFrame,
    show_gross: bool,
    show_benchmark: bool,
    show_net: bool = True,
) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    if df is None or df.empty:
        return (
            pd.DataFrame(),
            pd.DataFrame(),
            pd.DataFrame(),
        )

    data = (
        df.copy()
        .sort_values("clientDate")
        .reset_index(drop=True)
    )

    last_date = pd.Timestamp(
        data["clientDate"].iloc[-1]
    ).normalize()

    net_returns = _calc_return_metrics(
        data,
        "netBase100",
        last_date,
    )

    gross_returns = (
        _calc_return_metrics(
            data,
            "grossBase100",
            last_date,
        )
        if show_gross
        and "grossBase100" in data.columns
        else None
    )

    benchmark_returns = (
        _calc_return_metrics(
            data,
            "benchmarkValue",
            last_date,
        )
        if show_benchmark
        and "benchmarkValue" in data.columns
        else None
    )

    def _relative_return(
        portfolio_metrics: dict[str, Any] | None,
        benchmark_metrics: dict[str, Any] | None,
        period: str,
    ) -> float:
        if not portfolio_metrics or not benchmark_metrics:
            return np.nan

        portfolio_value = portfolio_metrics.get(period)
        benchmark_value = benchmark_metrics.get(period)

        if (
            portfolio_value is None
            or benchmark_value is None
            or pd.isna(portfolio_value)
            or pd.isna(benchmark_value)
        ):
            return np.nan

        return (
            float(portfolio_value)
            - float(benchmark_value)
        )

    available_days = (
        data["clientDate"].max()
        - data["clientDate"].min()
    ).days

    performance_periods = [
        ("Since previous NAV", "since_prev"),
    ]

    if available_days >= 1:
        performance_periods.append(("YTD", "ytd"))

    if available_days >= 30:
        performance_periods.append(("1-month rolling", "1m"))

    if available_days >= 365:
        performance_periods.extend(
            [
                ("1-year rolling", "1y"),
                ("Annualized period", "annualized"),
                ("Non-annualized period", "total"),
            ]
        )

    performance_rows: list[dict[str, Any]] = []

    for display_name, period_key in performance_periods:
        performance_rows.append(
            {
                "Performance period": display_name,
                "Net portfolio": (
                    net_returns.get(period_key)
                    if show_net
                    else np.nan
                ),
                "Gross portfolio": (
                    gross_returns.get(period_key)
                    if gross_returns
                    else np.nan
                ),
                "Benchmark": (
                    benchmark_returns.get(period_key)
                    if benchmark_returns
                    else np.nan
                ),
                "Net excess return": (
                    _relative_return(
                        net_returns,
                        benchmark_returns,
                        period_key,
                    )
                    if show_net
                    else np.nan
                ),
                "Gross excess return": (
                    _relative_return(
                        gross_returns,
                        benchmark_returns,
                        period_key,
                    )
                    if gross_returns
                    else np.nan
                ),
            }
        )

    performance_df = pd.DataFrame(
        performance_rows
    )

    benchmark_column = (
        "benchmarkValue"
        if show_benchmark
        and "benchmarkValue" in data.columns
        else None
    )

    net_risk = _calc_risk_metrics(
        data,
        "netBase100",
        bench_col=benchmark_column,
    )

    gross_risk = (
        _calc_risk_metrics(
            data,
            "grossBase100",
            bench_col=benchmark_column,
        )
        if show_gross
        and "grossBase100" in data.columns
        else {}
    )

    risk_rows = [
        {
            "Risk indicator": "Annualized volatility (date-to-date)",
            "Net": (
                net_risk.get("vol_ann")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "vol_ann",
                np.nan,
            ),
            "Benchmark": (
                net_risk.get("benchmark_vol_ann")
                if show_benchmark
                else np.nan
            ),
        },
        {
            "Risk indicator": "Sharpe ratio",
            "Net": (
                net_risk.get("sharpe")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "sharpe",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Sortino ratio",
            "Net": (
                net_risk.get("sortino")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "sortino",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Tracking Error (date-to-date)",
            "Net": (
                net_risk.get("tracking_error")
                if show_net and show_benchmark
                else np.nan
            ),
            "Gross": (
                gross_risk.get("tracking_error", np.nan)
                if show_gross and show_benchmark
                else np.nan
            ),
            "Benchmark": np.nan,
        },
        {
            "Risk indicator": "Information ratio",
            "Net": (
                net_risk.get("info_ratio")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "info_ratio",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Beta",
            "Net": (
                net_risk.get("beta")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "beta",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Correlation",
            "Net": (
                net_risk.get("corr")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "corr",
                np.nan,
            ),
        },
        {
            "Risk indicator": "R²",
            "Net": (
                net_risk.get("r2")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "r2",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Annualized alpha",
            "Net": (
                net_risk.get("alpha_ann")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "alpha_ann",
                np.nan,
            ),
        },
        {
            "Risk indicator": "Treynor ratio",
            "Net": (
                net_risk.get("treynor")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "treynor",
                np.nan,
            ),
        },
    ]

    risk_df = pd.DataFrame(risk_rows)

    net_best_month, net_worst_month = (
        _calc_monthly_perf(
            data,
            "netBase100",
        )
    )

    gross_best_month = "—"
    gross_worst_month = "—"

    if (
        show_gross
        and "grossBase100" in data.columns
    ):
        (
            gross_best_month,
            gross_worst_month,
        ) = _calc_monthly_perf(
            data,
            "grossBase100",
        )

    def _maximum_drawdown_text(
        metrics: dict[str, Any],
    ) -> str:
        max_drawdown = metrics.get("max_dd")

        if (
            max_drawdown is None
            or pd.isna(max_drawdown)
        ):
            return "—"

        drawdown_days = metrics.get(
            "drawdown_days"
        )
        drawdown_days_text = (
            f"{int(drawdown_days)} days"
            if drawdown_days is not None
            and pd.notna(drawdown_days)
            else "—"
        )

        return (
            f"{float(max_drawdown):+.2%} "
            f"({metrics.get('max_dd_period', '—')}) "
            f"({drawdown_days_text})"
        )

    def _recovery_days_text(
        metrics: dict[str, Any],
    ) -> str:
        if not metrics.get("recovered", False):
            return "Not recovered"

        recovery_days = metrics.get(
            "recovery_days"
        )
        recovery_date = metrics.get(
            "recovery_date"
        )

        if (
            recovery_days is None
            or pd.isna(recovery_days)
        ):
            return "Not recovered"

        if (
            recovery_date is not None
            and pd.notna(recovery_date)
        ):
            return (
                f"{int(recovery_days)} days "
                f"(recovered on "
                f"{pd.Timestamp(recovery_date):%d/%m/%Y})"
            )

        return f"{int(recovery_days)} days"

    performance_indicator_rows = [
        {
            "Performance indicator": "Maximum drawdown",
            "Net": (
                _maximum_drawdown_text(net_risk)
                if show_net
                else "—"
            ),
            "Gross": (
                _maximum_drawdown_text(gross_risk)
                if gross_risk
                else "—"
            ),
        },
        {
            "Performance indicator": "Recovery required",
            "Net": (
                net_risk.get("recovery_pct")
                if show_net
                else np.nan
            ),
            "Gross": gross_risk.get(
                "recovery_pct",
                np.nan,
            ),
        },
        {
            "Performance indicator": "Recovery days",
            "Net": (
                _recovery_days_text(net_risk)
                if show_net
                else "—"
            ),
            "Gross": (
                _recovery_days_text(gross_risk)
                if gross_risk
                else "—"
            ),
        },
        {
            "Performance indicator": "Best month",
            "Net": (
                net_best_month
                if show_net
                else "—"
            ),
            "Gross": (
                gross_best_month
                if show_gross
                else "—"
            ),
        },
        {
            "Performance indicator": "Worst month",
            "Net": (
                net_worst_month
                if show_net
                else "—"
            ),
            "Gross": (
                gross_worst_month
                if show_gross
                else "—"
            ),
        },
    ]

    def _selected_capture_ratio_value(
        portfolio_column: str,
        mode: str,
    ) -> float:
        if not show_benchmark or "benchmarkValue" not in data.columns:
            return np.nan

        ratio, _ = _capture_ratio_series(
            data,
            portfolio_column,
            mode=mode,
        )

        valid_values = ratio.dropna()
        if valid_values.empty:
            return np.nan

        return float(valid_values.iloc[-1]) / 100.0

    performance_indicator_rows.extend(
        [
            {
                "Performance indicator": "Tracking Error (selected period)",
                "Net": (
                    net_risk.get("tracking_error")
                    if show_net and show_benchmark
                    else np.nan
                ),
                "Gross": (
                    gross_risk.get("tracking_error", np.nan)
                    if show_gross and show_benchmark
                    else np.nan
                ),
                "Benchmark": np.nan,
            },
            {
                "Performance indicator": "Annualized volatility (selected period)",
                "Net": (
                    net_risk.get("vol_ann")
                    if show_net
                    else np.nan
                ),
                "Gross": gross_risk.get(
                    "vol_ann",
                    np.nan,
                ),
                "Benchmark": (
                    net_risk.get("benchmark_vol_ann")
                    if show_benchmark
                    else np.nan
                ),
            },
            {
                "Performance indicator": "Capture Up (selected period)",
                "Net": (
                    _selected_capture_ratio_value(
                        "netBase100",
                        "upside",
                    )
                    if show_net
                    else np.nan
                ),
                "Gross": (
                    _selected_capture_ratio_value(
                        "grossBase100",
                        "upside",
                    )
                    if show_gross
                    else np.nan
                ),
                "Benchmark": np.nan,
            },
            {
                "Performance indicator": "Downside Capture (selected period)",
                "Net": (
                    _selected_capture_ratio_value(
                        "netBase100",
                        "downside",
                    )
                    if show_net
                    else np.nan
                ),
                "Gross": (
                    _selected_capture_ratio_value(
                        "grossBase100",
                        "downside",
                    )
                    if show_gross
                    else np.nan
                ),
                "Benchmark": np.nan,
            },
        ]
    )

    performance_indicator_df = pd.DataFrame(
        performance_indicator_rows
    )

    if "Benchmark" not in performance_indicator_df.columns:
        performance_indicator_df["Benchmark"] = np.nan

    return (
        performance_df,
        risk_df,
        performance_indicator_df,
    )

# =============================================================================
# TABLE RENDERING
# =============================================================================
def _svg_safe_json(value: Any) -> str:
    import json

    return json.dumps(
        value,
        ensure_ascii=False,
        default=str,
    ).replace("</", "<\\/")


def _svg_display_value(value: Any, kind: str) -> tuple[str, Any, str]:
    if value is None:
        return "—", None, "neutral"

    try:
        if pd.isna(value):
            return "—", None, "neutral"
    except Exception:
        pass

    if kind == "pct":
        try:
            number = float(value)
            if not np.isfinite(number):
                return "—", None, "neutral"

            color_class = (
                "positive"
                if number > 0
                else "negative"
                if number < 0
                else "neutral"
            )
            return f"{number:+.2%}", number, color_class
        except Exception:
            return str(value), str(value).lower(), "neutral"

    if kind == "int":
        try:
            number = int(round(float(value)))
            return str(number), number, "neutral"
        except Exception:
            return str(value), str(value).lower(), "neutral"

    if kind == "num":
        try:
            number = float(value)
            if not np.isfinite(number):
                return "—", None, "neutral"

            color_class = (
                "positive"
                if number > 0
                else "negative"
                if number < 0
                else "neutral"
            )
            return _format_num_html(number), number, color_class
        except Exception:
            return str(value), str(value).lower(), "neutral"

    text = str(value).strip()
    return text or "—", text.lower(), "neutral"


def _render_svg_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    column_kinds: dict[str, str] | None = None,
    note: str = "",
    key: str | None = None,
) -> None:
    if df is None or df.empty:
        st.info("No data available.")
        return

    column_kinds = column_kinds or {}
    safe_key = _sanitize_key_piece(key or title).lower()

    columns: list[dict[str, Any]] = []
    for column in df.columns:
        kind = column_kinds.get(column, "text")

        if column == "Fund":
            fund_values = (
                df[column]
                .fillna("")
                .astype(str)
                .tolist()
            )

            longest_fund_name = max(
                (
                    len(value)
                    for value in fund_values
                ),
                default=30,
            )

            # Largeur dynamique permettant d'afficher en entier la majorité
            # des noms de fonds et benchmarks.
            width = min(
                max(
                    440,
                    longest_fund_name * 7 + 40,
                ),
                950,
            )
            align = "left"

        elif column in {
            "Performances",
            "Indicateurs de performance",
        }:
            width = 320
            align = "left"

        elif column == "Metric":
            width = 150
            align = "left"

        elif kind == "text":
            width = 250
            align = "left"

        else:
            width = 180
            align = "right"


        columns.append(
            {
                "key": str(column),
                "label": str(column),
                "kind": kind,
                "width": width,
                "align": align,
            }
        )

    rows: list[dict[str, Any]] = []

    for _, source_row in df.reset_index(drop=True).iterrows():
        metric = str(
            source_row.get(
                "Metric",
                source_row.get(
                    "Performances",
                    source_row.get(
                        "Indicateurs de performance",
                        "",
                    ),
                ),
            )
        ).strip()

        cells: list[dict[str, Any]] = []

        for column in df.columns:
            kind = column_kinds.get(column, "text")
            display, sort_value, color_class = _svg_display_value(
                source_row.get(column),
                kind,
            )

            # Pas d'Excess Return sur une ligne Benchmark.
            if (
                metric.upper() == "BENCHMARK"
                and column == "Excess Return"
            ):
                display = "—"
                sort_value = None
                color_class = "neutral"

            is_benchmark_row = (
                metric.upper() == "BENCHMARK"
            )

            cells.append(
                {
                    "text": display,
                    "sort": sort_value,
                    "colorClass": color_class,
                    "italic": (
                        is_benchmark_row
                        and column == "Fund"
                    ),
                    "indent": (
                        22
                        if is_benchmark_row
                        and column == "Fund"
                        else 0
                    ),
                }
            )

        rows.append(
            {
                "cells": cells,
                "isBenchmark": metric.upper() == "BENCHMARK",
            }
        )

    payload = {
        "title": title,
        "subtitle": subtitle,
        "note": note,
        "columns": columns,
        "rows": rows,
    }

    payload_json = _svg_safe_json(payload)

    header_height = 58
    row_height = 48
    visible_rows = min(max(len(rows), 1), 14)
    table_height = header_height + visible_rows * row_height
    component_height = 86 + table_height + (35 if note else 0)

    html_component = f"""<!DOCTYPE html>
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

.svg-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.20);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.98),
      rgba(8,13,24,0.96)
    );
  box-shadow: 0 18px 46px rgba(0,0,0,0.32);
}}

.svg-toolbar {{
  min-height: 68px;
  padding: 12px 14px 10px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}

.svg-title {{
  color: #DDEBFA;
  font-size: 0.96rem;
  font-weight: 850;
}}

.svg-subtitle {{
  margin-top: 3px;
  color: rgba(244,250,255,0.62);
  font-size: 0.76rem;
}}

.svg-actions {{
  display: flex;
  gap: 6px;
}}

.svg-action {{
  width: 30px;
  height: 30px;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 8px;
  background: rgba(14,20,34,0.95);
  color: #F4FAFF;
  cursor: pointer;
}}

.svg-scroll {{
  width: 100%;
  max-height: {table_height}px;
  overflow: auto;
}}

.svg-note {{
  padding: 8px 14px 12px;
  color: rgba(244,250,255,0.58);
  font-size: 0.74rem;
}}

.svg-shell:fullscreen {{
  width: 100vw;
  height: 100vh;
  border-radius: 0;
  background: linear-gradient(180deg, #0B1220, #111B2D);
}}

.svg-shell:fullscreen .svg-scroll {{
  max-height: calc(100vh - 90px);
}}
</style>
</head>
<body>
<div class="svg-shell" id="{safe_key}_shell">
  <div class="svg-toolbar">
    <div>
      <div class="svg-title">{html_lib.escape(title)}</div>
      <div class="svg-subtitle">{html_lib.escape(subtitle)}</div>
    </div>
    <div class="svg-actions">
      <button class="svg-action" id="{safe_key}_excel" title="Download Excel">📥</button>
      <button class="svg-action" id="{safe_key}_png" title="Download PNG">🖼</button>
      <button class="svg-action" id="{safe_key}_fs" title="Fullscreen">⛶</button>
    </div>
  </div>

  <div class="svg-scroll">
    <svg
      id="{safe_key}_svg"
      xmlns="http://www.w3.org/2000/svg"
      role="table"
    ></svg>
  </div>

  <div class="svg-note">{html_lib.escape(note)}</div>
</div>

<script>
(function () {{
  "use strict";

  const payload = {payload_json};
  const shell = document.getElementById("{safe_key}_shell");
  const svg = document.getElementById("{safe_key}_svg");
  const excelButton = document.getElementById("{safe_key}_excel");
  const fsButton = document.getElementById("{safe_key}_fs");
  const pngButton = document.getElementById("{safe_key}_png");

  const NS = "http://www.w3.org/2000/svg";
  const HEADER_HEIGHT = {header_height};
  const ROW_HEIGHT = {row_height};

  let currentRows = payload.rows.slice();
  let activeSortColumn = -1;
  let activeSortDirection = "none";

  const totalWidth = payload.columns.reduce(
    (total, column) => total + column.width,
    0
  );

  function svgElement(tag, attributes) {{
    const element = document.createElementNS(NS, tag);

    Object.entries(attributes || {{}}).forEach(([key, value]) => {{
      element.setAttribute(key, String(value));
    }});

    return element;
  }}

  function addText(parent, options) {{
    const text = svgElement("text", {{
      x: options.x,
      y: options.y,
      fill: options.fill || "#F4FAFF",
      "font-size": options.fontSize || 12,
        "font-weight": options.fontWeight || 600,
        "font-style": options.fontStyle || "normal",
        "text-anchor": options.anchor || "start",
      "dominant-baseline": "middle",
    }});

    text.textContent = options.text || "—";

    const tooltip = svgElement("title", {{}});
    tooltip.textContent = options.text || "—";
    text.appendChild(tooltip);

    parent.appendChild(text);
  }}

  function compareValues(a, b, kind, direction) {{
    const blankA = a === null || a === undefined || a === "";
    const blankB = b === null || b === undefined || b === "";

    if (blankA && blankB) return 0;
    if (blankA) return 1;
    if (blankB) return -1;

    let result;

    if (["pct", "num", "int"].includes(kind)) {{
      result = Number(a) - Number(b);
    }} else {{
      result = String(a).localeCompare(String(b), undefined, {{
        numeric: true,
        sensitivity: "base",
      }});
    }}

    return direction === "asc" ? result : -result;
  }}

  function sortColumn(columnIndex) {{
    const direction =
      activeSortColumn === columnIndex &&
      activeSortDirection === "asc"
        ? "desc"
        : "asc";

    const kind = payload.columns[columnIndex].kind;

    currentRows.sort((rowA, rowB) =>
      compareValues(
        rowA.cells[columnIndex].sort,
        rowB.cells[columnIndex].sort,
        kind,
        direction
      )
    );

    activeSortColumn = columnIndex;
    activeSortDirection = direction;
    render();
  }}

  function renderHeader() {{
    let x = 0;

    payload.columns.forEach((column, index) => {{
      const group = svgElement("g", {{
        role: "columnheader",
        style: "cursor:pointer;",
      }});

      group.appendChild(
        svgElement("rect", {{
          x: x,
          y: 0,
          width: column.width,
          height: HEADER_HEIGHT,
          fill: "rgba(0,79,159,0.56)",
          stroke: "rgba(255,255,255,0.08)",
          "stroke-width": 1,
        }})
      );

      addText(group, {{
        x: column.align === "right"
          ? x + column.width - 14
          : x + 14,
        y: HEADER_HEIGHT / 2,
        text: column.label,
        anchor: column.align === "right" ? "end" : "start",
        fill: "#FFFFFF",
        fontSize: 11,
        fontWeight: 850,
      }});

      const indicator =
        activeSortColumn === index
          ? activeSortDirection === "asc"
            ? "▲"
            : "▼"
          : "↕";

      addText(group, {{
        x: x + column.width - 7,
        y: 12,
        text: indicator,
        anchor: "end",
        fill: "rgba(255,255,255,0.72)",
        fontSize: 9,
        fontWeight: 800,
      }});

      group.addEventListener("click", () => sortColumn(index));
      svg.appendChild(group);
      x += column.width;
    }});
  }}

  function renderRows() {{
    currentRows.forEach((row, rowIndex) => {{
      const y = HEADER_HEIGHT + rowIndex * ROW_HEIGHT;
      let x = 0;

      const rowGroup = svgElement("g", {{ role: "row" }});

      rowGroup.appendChild(
        svgElement("rect", {{
          x: 0,
          y: y,
          width: totalWidth,
          height: ROW_HEIGHT,
          fill: row.isBenchmark
            ? "rgba(0,160,227,0.08)"
            : rowIndex % 2 === 0
              ? "rgba(255,255,255,0.02)"
              : "rgba(255,255,255,0.045)",
        }})
      );

      payload.columns.forEach((column, columnIndex) => {{
        const cell = row.cells[columnIndex];

        let fill = "rgba(244,250,255,0.90)";
        if (cell.colorClass === "positive") fill = "#33C481";
        if (cell.colorClass === "negative") fill = "#FF6B6B";

        addText(rowGroup, {{
        x: column.align === "right"
            ? x + column.width - 14
            : x + 14 + (cell.indent || 0),
        y: y + ROW_HEIGHT / 2,
        text: cell.text,
        anchor: column.align === "right" ? "end" : "start",
        fill: cell.italic
            ? "rgba(244,250,255,0.72)"
            : fill,
        fontSize: cell.italic ? 10.5 : 11,
        fontWeight: cell.italic
            ? 600
            : cell.colorClass === "neutral"
            ? 600
            : 800,
        fontStyle: cell.italic ? "italic" : "normal",
        }});

        rowGroup.appendChild(
          svgElement("line", {{
            x1: x + column.width,
            y1: y,
            x2: x + column.width,
            y2: y + ROW_HEIGHT,
            stroke: "rgba(255,255,255,0.055)",
            "stroke-width": 1,
          }})
        );

        x += column.width;
      }});

      rowGroup.appendChild(
        svgElement("line", {{
          x1: 0,
          y1: y + ROW_HEIGHT,
          x2: totalWidth,
          y2: y + ROW_HEIGHT,
          stroke: "rgba(255,255,255,0.055)",
          "stroke-width": 1,
        }})
      );

      svg.appendChild(rowGroup);
    }});
  }}

  function render() {{
    while (svg.firstChild) {{
      svg.removeChild(svg.firstChild);
    }}

    const bodyHeight = Math.max(currentRows.length, 1) * ROW_HEIGHT;
    const totalHeight = HEADER_HEIGHT + bodyHeight;

    svg.setAttribute("width", String(totalWidth));
    svg.setAttribute("height", String(totalHeight));
    svg.setAttribute(
      "viewBox",
      `0 0 ${{totalWidth}} ${{totalHeight}}`
    );
    svg.style.minWidth = totalWidth + "px";
    svg.style.display = "block";

    renderHeader();
    renderRows();
  }}

  excelButton.addEventListener("click", () => {{
    const headers = payload.columns.map((column) => column.label);
    const lines = [headers.join("\\t")];

    currentRows.forEach((row) => {{
      lines.push(
        row.cells
          .map((cell) => String(cell.text || "—").replace(/[\\t\\r\\n]+/g, " "))
          .join("\\t")
      );
    }});

    const blob = new Blob(
      [lines.join("\\r\\n")],
      {{ type: "application/vnd.ms-excel;charset=utf-8" }}
    );
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");

    link.href = url;
    link.download = "{safe_key}.xls";
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
  }});

  fsButton.addEventListener("click", async () => {{
    try {{
      if (!document.fullscreenElement) {{
        await shell.requestFullscreen();
      }} else {{
        await document.exitFullscreen();
      }}
    }} catch (error) {{
      console.warn("Fullscreen unavailable:", error);
    }}
  }});

  pngButton.addEventListener("click", () => {{
    const clone = svg.cloneNode(true);
    clone.setAttribute("xmlns", NS);

    const serialized = new XMLSerializer().serializeToString(clone);
    const blob = new Blob([serialized], {{
      type: "image/svg+xml;charset=utf-8",
    }});

    const url = URL.createObjectURL(blob);
    const image = new Image();

    image.onload = function () {{
      const scale = 2;
      const height = Number(svg.getAttribute("height"));
      const canvas = document.createElement("canvas");

      canvas.width = totalWidth * scale;
      canvas.height = height * scale;

      const context = canvas.getContext("2d");
      context.scale(scale, scale);
      context.fillStyle = "#0B1220";
      context.fillRect(0, 0, totalWidth, height);
      context.drawImage(image, 0, 0);

      URL.revokeObjectURL(url);

      const link = document.createElement("a");
      link.download = "{safe_key}.png";
      link.href = canvas.toDataURL("image/png");
      document.body.appendChild(link);
      link.click();
      link.remove();
    }};

    image.src = url;
  }});

  render();
}})();
</script>
</body>
</html>"""

    components.html(
        html_component,
        height=min(component_height, 900),
        scrolling=False,
    )

def _format_num_html(x: float) -> str:
    return f"{x:,.2f}".replace(",", " ")


def _format_pct_html(x: float) -> str:
    return f"{x:+.2%}"


def _render_metric_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    metric_col: str,
    value_cols: list[str],
    row_format: dict[str, dict[str, str]] | None = None,
    note: str = "",
) -> None:
    if df is None or df.empty:
        st.info("No data available.")
        return

    row_format = row_format or {}
    output = df[[metric_col] + value_cols].copy()

    # Le renderer SVG applique un type par colonne. Les tableaux de cette page
    # ont un format homogène par colonne, sauf le tableau d'indicateurs.
    column_kinds: dict[str, str] = {
        metric_col: "text",
    }

    for column in value_cols:
        kinds = {
            formats.get(column, "num")
            for formats in row_format.values()
        }

        if len(kinds) == 1:
            kind = next(iter(kinds))
            column_kinds[column] = {
                "pct_plain": "pct",
                "pct": "pct",
                "int": "int",
                "num": "num",
                "text": "text",
            }.get(kind, "text")
        else:
            # Colonnes avec plusieurs formats : préparation sous forme texte.
            formatted_values: list[str] = []

            for _, row in output.iterrows():
                metric = str(row.get(metric_col, "")).strip()
                value = row.get(column)
                kind = row_format.get(metric, {}).get(column, "text")

                if value is None or pd.isna(value):
                    formatted_values.append("—")
                elif kind == "pct":
                    formatted_values.append(f"{float(value):+.2%}")
                elif kind == "pct_plain":
                    formatted_values.append(f"{float(value):.2%}")
                elif kind == "int":
                    formatted_values.append(str(int(round(float(value)))))
                elif kind == "num":
                    formatted_values.append(_format_num_html(float(value)))
                else:
                    formatted_values.append(str(value))

            output[column] = formatted_values
            column_kinds[column] = "text"

    _render_svg_table(
        output,
        title=title,
        subtitle=subtitle,
        column_kinds=column_kinds,
        note=note,
        key=title,
    )


# =============================================================================
# CHARTS
# =============================================================================
def _clean_plot_layout(
    fig: go.Figure,
    *,
    title: str,
    y_title: str | None = None,
    height: int = PLOT_HEIGHT_DEFAULT,
    right_margin: int = RIGHT_MARGIN,
    categorical_x: bool = False,
    legend_items: int = 0,
    **layout_options: Any,
) -> go.Figure:
    categorical_x = bool(
        layout_options.pop(
            "categorical_x",
            categorical_x,
        )
    )
    legend_items = int(
        layout_options.pop(
            "legend_items",
            legend_items,
        )
    )

    legend_rows = max(
        1,
        int(np.ceil(max(legend_items, 1) / 4)),
    )

    fig.update_layout(
        template="plotly_dark",
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(family=FONT_FAMILY, size=12, color=TEXT_COLOR),
        title=dict(
            text=title,
            x=0,
            xanchor="left",
            y=0.96,
            yanchor="top",
            font=dict(size=16, color=TITLE_COLOR, family=FONT_FAMILY),
        ),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            groupclick="togglegroup",
            font=dict(size=11, family=FONT_FAMILY, color=TEXT_COLOR),
        ),
        margin=dict(
            l=20,
            r=right_margin,
            t=78,
            b=60 + legend_rows * 18,
        ),
        hoverlabel=dict(bgcolor="#101828", font_size=12, font_family=FONT_FAMILY, font_color="#F4FAFF"),
        hovermode="x unified",
    )
    fig.update_xaxes(
        showgrid=not categorical_x,
        gridcolor=GRID_COLOR,
        zeroline=False,
        linecolor="rgba(255,255,255,0.22)",
        ticks="outside",
        tickfont=dict(size=11, family=FONT_FAMILY, color=TEXT_COLOR),
    )
    fig.update_yaxes(
        showgrid=True,
        gridcolor=GRID_COLOR,
        zeroline=False,
        linecolor="rgba(255,255,255,0.22)",
        ticks="outside",
        tickfont=dict(size=11, family=FONT_FAMILY, color=TEXT_COLOR),
    )
    if y_title is not None:
        fig.update_yaxes(title_text=y_title)
    return fig


def _plot_single_performance(
    df: pd.DataFrame,
    benchmark_name: str,
    *,
    show_benchmark: bool = True,
    show_gross: bool = True,
    show_net: bool = False,
) -> go.Figure:
    fig = go.Figure()
    if df is None or df.empty:
        return _clean_plot_layout(fig, title="Performance", y_title="Base 100", height=540)

    x = df["clientDate"]

    if show_net and "netBase100_rebased" in df.columns and df["netBase100_rebased"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=x,
                y=df["netBase100_rebased"],
                name="Net",
                mode="lines",
                line=dict(color=THEME["primary"], width=3.2),
                hovertemplate="%{x|%d/%m/%Y}<br>Net: %{y:.2f}<extra></extra>",
            )
        )

    if show_gross and "grossBase100_rebased" in df.columns and df["grossBase100_rebased"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=x,
                y=df["grossBase100_rebased"],
                name="Gross",
                mode="lines",
                line=dict(color=THEME["accent"], width=2.6),
                hovertemplate="%{x|%d/%m/%Y}<br>Gross: %{y:.2f}<extra></extra>",
            )
        )

    if show_benchmark and "benchmarkValue_rebased" in df.columns and df["benchmarkValue_rebased"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=x,
                y=df["benchmarkValue_rebased"],
                name=f"Benchmark — {benchmark_name}" if benchmark_name != "—" else "Benchmark",
                mode="lines",
                line=dict(color=THEME["chart_secondary"], width=2.6, dash="dash"),
                hovertemplate="%{x|%d/%m/%Y}<br>Benchmark: %{y:.2f}<extra></extra>",
            )
        )

    fig.add_hline(y=100, line_width=1, line_dash="dot", line_color="rgba(255,255,255,0.35)")
    fig.update_layout(
        template="plotly_dark",
        height=540,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        margin=dict(l=10, r=10, t=34, b=10),
        legend=dict(
            orientation="h",
            yanchor="bottom",
            y=1.08,
            xanchor="left",
            x=0,
            font=dict(color="#FFFFFF", size=11),
        ),
        hovermode="x unified",
        font=dict(color="#FFFFFF"),
    )
    fig.update_xaxes(gridcolor=GRID_COLOR, zeroline=False, tickfont=dict(color="#FFFFFF"), title="")
    fig.update_yaxes(gridcolor=GRID_COLOR, zeroline=False, tickfont=dict(color="#FFFFFF"), title="Base 100")
    return fig


def _plot_compare_performance(
    payloads: list[dict[str, Any]],
    *,
    show_benchmark: bool = True,
    show_gross: bool = True,
    show_net: bool = False,
) -> go.Figure:
    fig = go.Figure()
    if not payloads:
        return _clean_plot_layout(fig, title="Performance comparison", y_title="Base 100", height=560)

    palette = [
        THEME["primary"],
        THEME["accent"],
        THEME["chart_secondary"],
        THEME["chart_tertiary"],
        THEME["chart_quaternary"],
        "#22C55E",
        "#F97316",
        "#E6325E",
    ]

    for idx, p in enumerate(payloads):
        df = p["display_df"]
        fund_name = p["fund_name"]
        if df is None or df.empty:
            continue
        color = palette[idx % len(palette)]

        if show_net and "netBase100_rebased" in df.columns and df["netBase100_rebased"].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=df["clientDate"],
                    y=df["netBase100_rebased"],
                    name=f"{fund_name} — Net",
                    mode="lines",
                    line=dict(color=color, width=3),
                    hovertemplate=f"%{{x|%d/%m/%Y}}<br>{html_lib.escape(fund_name)} Net: %{{y:.2f}}<extra></extra>",
                )
            )

        if show_gross and "grossBase100_rebased" in df.columns and df["grossBase100_rebased"].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=df["clientDate"],
                    y=df["grossBase100_rebased"],
                    name=f"{fund_name} — Gross",
                    mode="lines",
                    line=dict(color=color, width=2.6),
                    hovertemplate=f"%{{x|%d/%m/%Y}}<br>{html_lib.escape(fund_name)} Gross: %{{y:.2f}}<extra></extra>",
                )
            )

        if show_benchmark and "benchmarkValue_rebased" in df.columns and df["benchmarkValue_rebased"].notna().any():
            fig.add_trace(
                go.Scatter(
                    x=df["clientDate"],
                    y=df["benchmarkValue_rebased"],
                    name=f"{fund_name} — Benchmark",
                    mode="lines",
                    line=dict(color=color, width=2.2, dash="dash"),
                    showlegend=False,
                    hovertemplate=f"%{{x|%d/%m/%Y}}<br>{html_lib.escape(fund_name)} Benchmark: %{{y:.2f}}<extra></extra>",
                )
            )

    fig.add_hline(y=100, line_width=1, line_dash="dot", line_color="rgba(255,255,255,0.35)")
    _clean_plot_layout(fig, title="Performance comparison", y_title="Base 100", height=max(560, 320 + 24 * len(payloads)))
    return fig

def _plot_drawdown_chart(df: pd.DataFrame) -> go.Figure:
    fig = go.Figure()

    if df is None or df.empty:
        return _clean_plot_layout(
            fig,
            title="Drawdown",
            y_title="%",
            height=320,
        )

    if "netBase100" not in df.columns:
        return _clean_plot_layout(
            fig,
            title="Drawdown",
            y_title="%",
            height=320,
        )

    values = pd.to_numeric(df["netBase100"], errors="coerce")
    values = values.where(values > 0)

    if values.notna().sum() < 2:
        return _clean_plot_layout(
            fig,
            title="Drawdown",
            y_title="%",
            height=320,
        )

    running_max = values.cummax()
    drawdown = values / running_max - 1.0

    fig.add_trace(
        go.Scatter(
            x=df["clientDate"],
            y=drawdown * 100.0,
            mode="lines",
            name="Net drawdown",
            line=dict(
                color=THEME["danger"],
                width=2.6,
            ),
            fill="tozeroy",
            fillcolor="rgba(255,107,107,0.12)",
            hovertemplate=(
                "%{x|%d/%m/%Y}<br>"
                "Net drawdown: %{y:.2f}%"
                "<extra></extra>"
            ),
        )
    )

    fig.add_hline(
        y=0,
        line_width=1,
        line_dash="dot",
        line_color="rgba(255,255,255,0.35)",
    )

    _clean_plot_layout(
        fig,
        title="Net drawdown",
        y_title="%",
        height=320,
    )

    return fig


def _capture_ratio_series(
    df: pd.DataFrame,
    portfolio_column: str,
    *,
    mode: str,
) -> tuple[pd.Series, pd.Series]:
    """Calculate the capture ratio over the selected analysis period."""
    if (
        df is None
        or df.empty
        or portfolio_column not in df.columns
        or "benchmarkValue" not in df.columns
    ):
        return pd.Series(dtype="float64"), pd.Series(dtype="float64")

    source = df[
        ["clientDate", portfolio_column, "benchmarkValue"]
    ].copy()
    source["clientDate"] = pd.to_datetime(
        source["clientDate"],
        errors="coerce",
    )
    source[portfolio_column] = pd.to_numeric(
        source[portfolio_column],
        errors="coerce",
    )
    source["benchmarkValue"] = pd.to_numeric(
        source["benchmarkValue"],
        errors="coerce",
    )
    source = (
        source.dropna(subset=["clientDate"])
        .sort_values("clientDate")
        .drop_duplicates("clientDate", keep="last")
    )

    weekly = source.set_index("clientDate").resample("W-FRI").last()
    weekly["portfolio_return"] = weekly[portfolio_column].pct_change()
    weekly["benchmark_return"] = weekly["benchmarkValue"].pct_change()
    weekly = weekly.dropna(
        subset=["portfolio_return", "benchmark_return"]
    )

    if mode == "upside":
        selected = weekly[
            weekly["benchmark_return"] > 0
        ].copy()
    else:
        selected = weekly[
            weekly["benchmark_return"] < 0
        ].copy()

    if selected.empty:
        return pd.Series(dtype="float64"), pd.Series(dtype="float64")

    portfolio_growth = (
        (1.0 + selected["portfolio_return"]).prod()
        - 1.0
    )
    benchmark_growth = (
        (1.0 + selected["benchmark_return"]).prod()
        - 1.0
    )

    if abs(float(benchmark_growth)) <= 1e-12:
        return pd.Series(dtype="float64"), selected["benchmark_return"]

    ratio = float(
        portfolio_growth
        / benchmark_growth
        * 100.0
    )

    return (
        pd.Series(
            [ratio],
            index=pd.DatetimeIndex(
                [selected.index[-1]]
            ),
            dtype="float64",
        ),
        selected["benchmark_return"].copy(),
    )


def _rolling_capture_ratio_series(
    df: pd.DataFrame,
    portfolio_column: str,
    *,
    mode: str,
) -> pd.Series:
    """Calculate a rolling one-year capture ratio from weekly returns."""
    if (
        df is None
        or df.empty
        or portfolio_column not in df.columns
        or "benchmarkValue" not in df.columns
    ):
        return pd.Series(dtype="float64")

    source = df[
        ["clientDate", portfolio_column, "benchmarkValue"]
    ].copy()
    source["clientDate"] = pd.to_datetime(
        source["clientDate"],
        errors="coerce",
    )
    source[portfolio_column] = pd.to_numeric(
        source[portfolio_column],
        errors="coerce",
    )
    source["benchmarkValue"] = pd.to_numeric(
        source["benchmarkValue"],
        errors="coerce",
    )
    source = (
        source.dropna(subset=["clientDate"])
        .sort_values("clientDate")
        .drop_duplicates("clientDate", keep="last")
    )

    weekly = source.set_index("clientDate").resample("W-FRI").last()
    weekly["portfolio_return"] = weekly[portfolio_column].pct_change()
    weekly["benchmark_return"] = weekly["benchmarkValue"].pct_change()
    weekly = weekly.dropna(
        subset=["portfolio_return", "benchmark_return"]
    )

    if len(weekly) < 52:
        return pd.Series(dtype="float64")

    results: list[float] = []
    result_dates: list[pd.Timestamp] = []

    for end_position in range(51, len(weekly)):
        window = weekly.iloc[end_position - 51 : end_position + 1]

        if mode == "upside":
            selected = window[
                window["benchmark_return"] > 0
            ]
        else:
            selected = window[
                window["benchmark_return"] < 0
            ]

        if selected.empty:
            continue

        portfolio_growth = (
            (1.0 + selected["portfolio_return"])
            .prod()
            - 1.0
        )
        benchmark_growth = (
            (1.0 + selected["benchmark_return"])
            .prod()
            - 1.0
        )

        if abs(float(benchmark_growth)) <= 1e-12:
            continue

        ratio = (
            float(portfolio_growth)
            / float(benchmark_growth)
            * 100.0
        )

        results.append(ratio)
        result_dates.append(pd.Timestamp(weekly.index[end_position]))

    return pd.Series(
        results,
        index=pd.DatetimeIndex(result_dates),
        dtype="float64",
    )


def _plot_capture_ratio_chart(
    df: pd.DataFrame,
    *,
    title: str,
    mode: str,
    start_date: pd.Timestamp | None = None,
    end_date: pd.Timestamp | None = None,
    show_net: bool = True,
    show_gross: bool = True,
) -> go.Figure | None:
    if (
        df is None
        or df.empty
        or "benchmarkValue" not in df.columns
    ):
        return None

    figure = go.Figure()
    series_config = []

    if show_net and "netBase100" in df.columns:
        series_config.append(("netBase100", "Net", THEME["primary"]))

    if show_gross and "grossBase100" in df.columns:
        series_config.append(("grossBase100", "Gross", THEME["accent"]))

    available_series = 0

    for portfolio_column, label, color in series_config:
        values = _rolling_capture_ratio_series(
            df,
            portfolio_column,
            mode=mode,
        )

        if start_date is not None:
            values = values[
                values.index >= pd.Timestamp(start_date).normalize()
            ]

        if end_date is not None:
            values = values[
                values.index <= pd.Timestamp(end_date).normalize()
            ]

        values = values.dropna()

        if values.empty:
            continue

        available_series += 1
        figure.add_trace(
            go.Scatter(
                x=values.index,
                y=values,
                mode="lines",
                name=label,
                line=dict(color=color, width=2.6),
                connectgaps=False,
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>"
                    f"{label}: %{{y:.1f}}%<extra></extra>"
                ),
            )
        )

    if available_series == 0:
        return None

    figure.add_hline(
        y=100,
        line_width=1.4,
        line_dash="dot",
        line_color="rgba(255,255,255,0.62)",
        annotation_text="100%",
        annotation_position="top left",
        annotation_font=dict(color="#DDEBFA", size=10),
    )

    _clean_plot_layout(
        figure,
        title=title,
        y_title="Capture ratio (%)",
        height=340,
        legend_items=available_series,
    )
    figure.update_yaxes(tickformat=".0f")
    return figure


def _plot_rolling_risk_chart(
    df: pd.DataFrame,
    *,
    metric: str,
    title: str,
    height: int = 320,
    show_net: bool = True,
    show_gross: bool = True,
    show_benchmark: bool = False,
) -> go.Figure:
    """
    Calcule les indicateurs rolling 1Y sur la même base que les données
    Amundi : rendements hebdomadaires, fenêtre de 52 observations et
    annualisation par sqrt(52).

    Volatilité : écart-type des rendements hebdomadaires.
    Tracking error : écart-type des rendements actifs portefeuille - benchmark.
    Les séries Net, Gross et Benchmark peuvent être affichées indépendamment.
    """
    figure = go.Figure()

    if (
        df is None
        or df.empty
        or "clientDate" not in df.columns
        or "benchmarkValue" not in df.columns
    ):
        return _clean_plot_layout(
            figure,
            title=title,
            y_title="%",
            height=height,
        )

    source = df.copy()
    source["clientDate"] = pd.to_datetime(
        source["clientDate"],
        errors="coerce",
    )
    source = source.dropna(
        subset=["clientDate"]
    ).sort_values("clientDate")

    series_config: list[tuple[str, str, str]] = []

    if show_net and "netBase100" in source.columns:
        series_config.append(
            ("netBase100", "Net", THEME["primary"])
        )

    if show_gross and "grossBase100" in source.columns:
        series_config.append(
            ("grossBase100", "Gross", THEME["accent"])
        )

    if show_benchmark and metric == "volatility":
        series_config.append(
            (
                "benchmarkValue",
                "Benchmark",
                THEME["chart_secondary"],
            )
        )

    for portfolio_column, label, color in series_config:
        portfolio = source[
            ["clientDate", portfolio_column]
        ].copy()
        portfolio[portfolio_column] = pd.to_numeric(
            portfolio[portfolio_column],
            errors="coerce",
        )

        if metric == "tracking_error":
            benchmark = source[
                ["clientDate", "benchmarkValue"]
            ].copy()
            benchmark["benchmarkValue"] = pd.to_numeric(
                benchmark["benchmarkValue"],
                errors="coerce",
            )

            portfolio_returns = _methodology_returns(
                portfolio[portfolio_column],
                portfolio["clientDate"],
            )
            benchmark_returns = _methodology_returns(
                benchmark["benchmarkValue"],
                benchmark["clientDate"],
            )

            aligned_returns = pd.concat(
                [
                    portfolio_returns.rename("portfolio"),
                    benchmark_returns.rename("benchmark"),
                ],
                axis=1,
                join="inner",
            ).dropna()

            if aligned_returns.empty:
                continue

            values = (
                aligned_returns["portfolio"]
                - aligned_returns["benchmark"]
            ).rolling(
                window=52,
                min_periods=52,
            ).std(ddof=1) * np.sqrt(52)

            name = f"{label} tracking error"

        else:
            portfolio_returns = _methodology_returns(
                portfolio[portfolio_column],
                portfolio["clientDate"],
            )

            if portfolio_returns.empty:
                continue

            values = portfolio_returns.rolling(
                window=52,
                min_periods=52,
            ).std(ddof=1) * np.sqrt(52)

            name = f"{label} volatility"

        figure.add_trace(
            go.Scatter(
                x=values.index,
                y=values,
                mode="lines",
                name=name,
                line=dict(
                    color=color,
                    width=2.6,
                    dash=(
                        "dash"
                        if label == "Benchmark"
                        else "dot"
                        if label == "Gross"
                        else "solid"
                    ),
                ),
                connectgaps=False,
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>"
                    + name
                    + ": %{y:.2%}<extra></extra>"
                ),
            )
        )

    _clean_plot_layout(
        figure,
        title=title,
        y_title="%",
        height=height,
        legend_items=len(figure.data),
    )
    figure.update_yaxes(tickformat=".2%")
    return figure


# =============================================================================
# SUMMARY TABLES
# =============================================================================
def _compare_summary_table(payloads: list[dict[str, Any]], *, show_gross: bool, show_benchmark: bool) -> pd.DataFrame:
    rows = []
    for p in payloads:
        net = p.get("net_perf", np.nan)
        gross = p.get("gross_perf", np.nan)
        bench = p.get("bench_perf", np.nan)
        bench_name = p.get("benchmark_name", "—")
        # Ligne benchmark : affiche le nom du benchmark, pas le nom du fonds
        bench_label = bench_name if bench_name and bench_name != "—" else f"{p.get('fund_name', '—')} — Benchmark"

        rows.extend(
            [
                {
                    "Fund": p.get("fund_name", "—"),
                    "Metric": "Net",
                    "Performance": net,
                    "Excess Return": _safe_excess_return(net, bench) if show_benchmark else np.nan,
                },
                {
                    "Fund": p.get("fund_name", "—"),
                    "Metric": "Gross",
                    "Performance": gross if show_gross else np.nan,
                    "Excess Return": _safe_excess_return(gross, bench) if (show_gross and show_benchmark) else np.nan,
                },
                {
                    "Fund": bench_label,           # ← nom du benchmark ici
                    "Metric": "Benchmark",
                    "Performance": bench if show_benchmark else np.nan,
                    "Excess Return": np.nan,
                },
            ]
        )
    return pd.DataFrame(rows)


# =============================================================================
# UI HELPERS
# =============================================================================
def _error_card(title: str, message: str) -> None:
    st.markdown(
        f"""
<div class="glass-kpi" style="border-color: rgba(255,107,107,0.28); background: linear-gradient(180deg, rgba(40,18,25,0.92), rgba(25,10,16,0.88));">
  <div style="font-weight:850; font-size:1rem; margin-bottom:6px;">{html_lib.escape(title)}</div>
  <div style="color: rgba(244,250,255,0.86); line-height:1.45;">{html_lib.escape(message)}</div>
</div>
""",
        unsafe_allow_html=True,
    )


def _hero_html() -> str:
    return """
<div class="glass-hero">
  <div class="glass-hero-title">Performance</div>
  <div class="glass-hero-subtitle">
    Analyse one fund or compare several funds. Data is loaded only after clicking Apply.
  </div>
</div>
"""


def _loader_html(text: str = "Loading performance data…") -> str:
    return f"""
<div style="
    position: relative;
    padding: 22px 20px;
    border-radius: 24px;
    background: linear-gradient(180deg, rgba(11,17,30,0.82), rgba(7,13,25,0.62));
    border: 1px solid rgba(0,160,227,0.22);
    box-shadow: 0 24px 70px rgba(0,0,0,0.36);
    text-align: center;
    color: #EEF5FF;
">
  <div style="
      width: 52px; height: 52px; margin: 0 auto 12px;
      border-radius: 50%;
      border: 4px solid rgba(255,255,255,0.10);
      border-top-color: #00A0E3;
      border-right-color: #39B2B6;
      animation: perfspin 0.9s linear infinite;
  "></div>
  <div style="font-weight: 850; font-size: 1.08rem;">{html_lib.escape(text)}</div>
  <div style="color: rgba(238,245,255,0.72); font-size: 0.9rem; margin-top: 6px;">
    Retrieving API data and filtering the selected time window.
  </div>
</div>
<style>
@keyframes perfspin {{
  0% {{ transform: rotate(0deg); }}
  100% {{ transform: rotate(360deg); }}
}}
</style>
"""


def _card_html(title: str, value: str, sub: str = "") -> str:
    return f"""
<div class="glass-kpi">
  <div class="kpi-label">{html_lib.escape(title)}</div>
  <div class="kpi-value">{value}</div>
  <div class="kpi-sub">{html_lib.escape(sub)}</div>
</div>
"""


def _set_date_preset_from_form(
    prefix: str,
    period: str,
) -> None:
    """
    Modifie uniquement les dates visibles dans le formulaire.

    La date de fin est lue depuis le widget du formulaire et non depuis
    _last_business_day(). Aucun appel API n'est effectué ici.
    """
    end_key = f"{prefix}_end_form"
    start_key = f"{prefix}_start_form"

    end_value = st.session_state.get(end_key)

    try:
        end_date = pd.Timestamp(end_value).normalize()

        if pd.isna(end_date):
            raise ValueError

    except (TypeError, ValueError):
        end_date = _last_business_day()

    if period == "YTD":
        start_date = pd.Timestamp(
            year=end_date.year - 1,
            month=12,
            day=31,
        )

    elif period == "1Y":
        start_date = (
            end_date - pd.DateOffset(years=1)
        )

    elif period == "3Y":
        start_date = (
            end_date - pd.DateOffset(years=3)
        )

    elif period == "5Y":
        start_date = (
            end_date - pd.DateOffset(years=5)
        )

    else:
        return

    # Mise à jour des valeurs du formulaire.
    st.session_state[start_key] = start_date.date()
    st.session_state[end_key] = end_date.date()

    # Le clic sur un preset soumet techniquement le formulaire Streamlit,
    # mais ne doit jamais lancer d'appel API.
    st.session_state[
        f"{prefix}_preset_clicked"
    ] = True

def _render_date_controls(
    prefix: str,
    *,
    presets: tuple[str, ...] = (
        "YTD",
        "1Y",
        "3Y",
        "5Y",
    ),
) -> None:
    """
    Les boutons modifient uniquement les dates du formulaire.
    Aucun appel API n'est effectué.
    """
    st.markdown(
        "<div class='perf-data-range-label'>Data range</div>",
        unsafe_allow_html=True,
    )

    columns = st.columns(
        len(presets),
        gap="small",
    )

    for column, period in zip(columns, presets):
        with column:
            st.form_submit_button(
                period,
                key=(
                    f"{prefix}_preset_"
                    f"{period.lower()}"
                ),
                use_container_width=True,
                on_click=_set_date_preset_from_form,
                args=(prefix, period),
            )


def _render_toggle_row(
    prefix: str,
    *,
    show_gross_default: bool = True,
    show_benchmark_default: bool = True,
) -> tuple[bool, bool, bool]:
    benchmark_column, gross_column, net_column = (
        st.columns(3)
    )

    with benchmark_column:
        show_benchmark = st.toggle(
            "Show benchmark (REF)",
            value=st.session_state.get(
                f"{prefix}_show_benchmark",
                show_benchmark_default,
            ),
            key=f"{prefix}_show_benchmark_toggle",
        )

    with gross_column:
        show_gross = st.toggle(
            "Show gross line",
            value=st.session_state.get(
                f"{prefix}_show_gross",
                show_gross_default,
            ),
            key=f"{prefix}_show_gross_toggle",
        )

    with net_column:
        show_net = st.toggle(
            "Show net line",
            value=st.session_state.get(
                f"{prefix}_show_net",
                True,
            ),
            key=f"{prefix}_show_net_toggle",
        )

    st.session_state[
        f"{prefix}_show_benchmark"
    ] = show_benchmark

    st.session_state[
        f"{prefix}_show_gross"
    ] = show_gross

    st.session_state[
        f"{prefix}_show_net"
    ] = show_net

    return (
        show_benchmark,
        show_gross,
        show_net,
    )


def _load_fund_payload_for_selection(
    share_code: str,
    currency: str,
    fund_name: str,
    start_date: Any,
    end_date: Any,
    *,
    show_gross: bool = False,
) -> dict[str, Any]:
    """
    Charge les Base 100 via le nouveau pipeline API.

    L'API ajuste les bornes non ouvrées :
    - dateFrom vers le jour ouvré suivant ;
    - dateTo vers le jour ouvré précédent.
    """
    user_start = pd.Timestamp(
        start_date
    ).normalize()

    user_end = pd.Timestamp(
        end_date
    ).normalize()

    if user_start > user_end:
        raise ValueError(
            "The start date must be earlier than or equal to the end date."
        )
    normalized_currency = _normalize_currency(
        currency
    )
    # Request a short look-back window so a non-business start date can be
    # resolved to the last available business day before it.
    api_start_date = (
        user_start - pd.Timedelta(days=14)
    ).normalize()

    raw_records = fetch_performance_json(
        share_code=share_code,
        currency=normalized_currency,
        date_from_iso=api_start_date.strftime("%Y-%m-%d"),
        date_to_iso=user_end.strftime("%Y-%m-%d"),
    )

    payload = _fund_payload(
        raw_records,
        user_start,
        user_end,
        show_gross=show_gross,
    )


    payload["fund_name"] = fund_name
    payload["share_code"] = share_code
    payload["currency"] = normalized_currency

    # Alias temporaire pour ne pas casser les zones qui affichent encore code_ptf.
    payload["code_ptf"] = share_code

    payload["requested_start_txt"] = (
        user_start.strftime("%d/%m/%Y")
    )

    payload["requested_end_txt"] = (
        user_end.strftime("%d/%m/%Y")
    )

    payload["snapped_start_txt"] = (
        pd.Timestamp(
            payload["snapped_start"]
        ).strftime("%d/%m/%Y")
        if payload["snapped_start"] is not None
        else "—"
    )

    payload["snapped_end_txt"] = (
        pd.Timestamp(
            payload["snapped_end"]
        ).strftime("%d/%m/%Y")
        if payload["snapped_end"] is not None
        else "—"
    )

    return payload

def _summary_pct_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    show_net: bool = True,
    show_gross: bool = True,
) -> None:
    if df is None or df.empty:
        return

    display_df = df.copy()

    metric_series = display_df.get(
        "Metric",
        display_df.iloc[:, 0],
    ).astype(str).str.upper()

    if not show_net:
        display_df = display_df[metric_series.ne("NET")].copy()
        metric_series = display_df.get(
            "Metric",
            display_df.iloc[:, 0],
        ).astype(str).str.upper()

    if not show_gross:
        display_df = display_df[metric_series.ne("GROSS")].copy()

    if display_df.empty:
        st.info("No rows to display.")
        return

    _render_svg_table(
        display_df,
        title=title,
        subtitle=subtitle,
        column_kinds={
            "Performance": "pct",
            "Excess Return": "pct",
        },
        note="Green = positive, red = negative.",
        key=title,
    )


# =============================================================================
# SINGLE FUND / COMPARE FUND
# =============================================================================
# Desk presets — fonds prédéfinis par desk
DESK_PRESETS: dict[str, list[tuple[str, str, str | None]]] = {
    "Desk-GB": [
        (
            "AMUNDI FUNDS IMPACT EURO CORPORATE SHORT TERM GREEN BOND - I EUR (C)",
            "PF35749",
            "LU0945150927",
        ),
        (
            "AMUNDI RESPONSIBLE INVESTING - IMPACT GREEN BOND - I (C)",
            "PF72114",
            None,
        ),
        (
            "AMUNDI IMPACT ULTRA SHORT TERM GREEN BOND - I (C)",
            "PF102379C2",
            None,
        ),
        (
            "AMUNDI RESPONSIBLE INVESTING - IMPACT EURO CORPORATE GREEN BOND - I (C)",
            "PF115038",
            None,
        ),
    ],
    "Desk Euro Aggregate": [
        (
            "AMUNDI FUNDS EURO AGGREGATE BOND - I EUR (C)",
            "X20605",
            "LU0616240585",
        ),
        (
            "AMUNDI FUNDS EURO GOVERNMENT BOND RESPONSIBLE - I EUR (C)",
            "L13544I",
            "LU0518422273",
        ),
        (
            "AMUNDI OBLIG EURO DURABLE (C)",
            "OB",
            "FR0010093724",
        ),
        (
            "AMUNDI IMPACT SOCIAL BOND - I EUR (C)",
            "PF84051IEUR",
            None,
        ),
    ],
}


def _comparison_windows_html(
    payloads: list[dict[str, Any]],
) -> str:
    """
    Construit le contenu de la carte Comparison window à partir
    des dates réellement retenues dans chaque payload API.

    Les dates affichées sont les dates snapped_start/snapped_end,
    donc exactement celles utilisées pour les performances.
    """
    rows: list[str] = []

    for payload in payloads:
        fund_name = html_lib.escape(
            str(payload.get("fund_name", "—"))
        )
        start_text = html_lib.escape(
            str(payload.get("snapped_start_txt", "—"))
        )
        end_text = html_lib.escape(
            str(payload.get("snapped_end_txt", "—"))
        )

        rows.append(
            f"""
<div style="
  padding:0.38rem 0;
  border-bottom:1px solid rgba(255,255,255,0.07);
">
  <div style="
    color:rgba(244,250,255,0.70);
    font-size:0.72rem;
    font-weight:650;
    line-height:1.25;
  ">
    {fund_name}
  </div>
  <div style="
    margin-top:0.15rem;
    color:#F4FAFF;
    font-size:0.86rem;
    font-weight:850;
    white-space:nowrap;
  ">
    {start_text} → {end_text}
  </div>
</div>
"""
        )

    if not rows:
        return "—"

    return (
        "<div style='max-height:220px;overflow:auto;'>"
        + "".join(rows)
        + "</div>"
    )

# file: performance_tab.py

def _render_compare_funds_tab(
    all_options: list[str],
    visible_labels: list[str],
) -> None:
    """
    Compare plusieurs fonds.

    Les contrôles sont regroupés dans un formulaire :
    - sélectionner un desk ne lance pas d'appel API ;
    - sélectionner des fonds ne lance pas d'appel API ;
    - modifier les dates ne lance pas d'appel API ;
    - cliquer sur un preset modifie uniquement les dates ;
    - cliquer sur Apply lance la comparaison.
    """

    # =========================================================================
    # INITIALISATION DES VALEURS DU FORMULAIRE
    # =========================================================================
    default_end = st.session_state.get(
        "compare_end_form",
        st.session_state.get(
            "compare_end",
            _last_business_day().date(),
        ),
    )

    default_start = st.session_state.get(
        "compare_start_form",
        st.session_state.get(
            "compare_start",
            (
                pd.Timestamp(default_end)
                - pd.DateOffset(years=1)
            ).date(),
        ),
    )

    st.session_state.setdefault(
        "compare_start_form",
        default_start,
    )

    st.session_state.setdefault(
        "compare_end_form",
        default_end,
    )

    st.session_state.setdefault(
        "compare_selected_widget",
        [],
    )

    # Nettoyage des anciennes sélections qui ne sont plus dans le catalogue.
    current_selection = st.session_state.get(
        "compare_selected_widget",
        [],
    )

    cleaned_selection = [
        option
        for option in current_selection
        if option in all_options
    ]

    if cleaned_selection != current_selection:
        st.session_state[
            "compare_selected_widget"
        ] = cleaned_selection

    # =========================================================================
    # TITRE DU MODULE
    # =========================================================================
    st.markdown(
        """

""",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # BLOC UNIQUE : DESK, FONDS, PÉRIODE ET OPTIONS
    # =========================================================================
    with st.container(
        key="compare_controls_panel",
    ):
        # Le callback est exécuté avant le rerun du fragment.
        # Les fonds sont donc déjà présents dans compare_selected_widget
        # lorsque le multiselect est recréé.
        st.selectbox(
            "Desk",
            options=[
                "— Select a desk —",
                *DESK_PRESETS.keys(),
            ],
            key="compare_desk_selector",
            on_change=_apply_compare_desk_selection,
            args=(all_options,),
        )

        desk_warning = st.session_state.pop(
            "compare_desk_warning",
            None,
        )

        if desk_warning:
            st.warning(desk_warning)

        # Initialise les labels depuis les options techniques uniquement
        # si aucun état de sélection visible n'existe encore.
        if "compare_selected_labels" not in st.session_state:
            selected_options = st.session_state.get(
                "compare_selected_widget",
                [],
            )

            st.session_state[
                "compare_selected_labels"
            ] = _labels_from_technical_options(
                selected_options
            )

        # Supprime les anciens labels qui ne sont plus présents
        # dans le catalogue courant.
        st.session_state[
            "compare_selected_labels"
        ] = [
            label
            for label in st.session_state.get(
                "compare_selected_labels",
                [],
            )
            if label in visible_labels
        ][:MAX_COMPARE_FUNDS]

        # Le multiselect est volontairement placé hors du formulaire :
        # - le changement de desk affiche immédiatement ses fonds ;
        # - l'utilisateur peut ensuite ajouter ou supprimer des fonds ;
        # - aucun appel API n'est lancé avant le clic sur Apply.
        st.multiselect(
            "Select one or several funds to compare",
            options=visible_labels,
            key="compare_selected_labels",
            max_selections=MAX_COMPARE_FUNDS,
            placeholder="Search and select funds…",
        )

        # Les dates et le bouton Apply restent dans un formulaire :
        # l'API ne sera appelée qu'au clic sur Apply.
        with st.form(
            "compare_controls_form",
            clear_on_submit=False,
            border=False,
        ):
            st.markdown(
                "<div class='perf-shortcuts-title'>Analysis period</div>",
                unsafe_allow_html=True,
            )

            start_column, end_column = st.columns(
                2,
                vertical_alignment="bottom",
            )

            with start_column:
                compare_start_form = st.date_input(
                    "Analysis start",
                    min_value=pd.Timestamp("1990-01-01").date(),
                    key="compare_start_form",
                )

            with end_column:
                compare_end_form = st.date_input(
                    "Analysis end",
                    min_value=pd.Timestamp("1990-01-01").date(),
                    key="compare_end_form",
                )

            _render_date_controls(
                "compare",
                presets=(
                    "YTD",
                    "1Y",
                    "3Y",
                    "5Y",
                ),
            )

            st.markdown(
                "<div class='perf-shortcuts-title'>Display options</div>",
                unsafe_allow_html=True,
            )

            (
                show_benchmark_form,
                show_gross_form,
                show_net_form,
            ) = _render_toggle_row(
                "compare",
                show_gross_default=False,
                show_benchmark_default=True,
            )

            st.markdown(
                "<div style='height:8px;'></div>",
                unsafe_allow_html=True,
            )

            compare_apply_clicked = st.form_submit_button(
                "Apply",
                type="primary",
                use_container_width=True,
            )

    # =========================================================================
    # PRESET CLIQUÉ
    # =========================================================================
    preset_clicked = st.session_state.pop(
        "compare_preset_clicked",
        False,
    )

    if preset_clicked:
        # Le callback du preset a uniquement modifié les dates du formulaire.
        # Aucun appel API n'est effectué.
        return

    # =========================================================================
    # AUCUN APPLY
    # =========================================================================
    if not compare_apply_clicked:
        stored_payloads = st.session_state.get(
            "compare_payloads",
            [],
        )

        if not stored_payloads:
            st.info(
                "Select funds and configure the period, "
                "then click Apply to launch the comparison."
            )
            return

        # On réaffiche les derniers résultats sans relancer l'API.
        payloads = stored_payloads

        show_benchmark = st.session_state.get(
            "compare_active_show_benchmark",
            True,
        )
        show_gross = st.session_state.get(
            "compare_active_show_gross",
            True,
        )
        show_net = st.session_state.get(
            "compare_active_show_net",
            True,
        )

    else:
        # =====================================================================
        # APPLY : VALIDATION ET GEL DES VALEURS
        # =====================================================================
        selected_labels = st.session_state.get(
            "compare_selected_labels",
            [],
        )

        label_to_option = st.session_state.get(
            "_performance_label_to_option",
            {},
        )

        # Conversion des labels visibles vers les options techniques
        # nécessaires aux appels API.
        selected_funds = list(
            dict.fromkeys(
                label_to_option[label]
                for label in selected_labels
                if label in label_to_option
            )
        )[:MAX_COMPARE_FUNDS]

        st.session_state[
            "compare_selected_widget"
        ] = selected_funds


        if not selected_funds:
            st.session_state[
                "compare_active"
            ] = []

            st.session_state[
                "compare_applied"
            ] = False

            st.warning(
                "Please select at least one fund before loading data."
            )
            return

        compare_start_form = pd.Timestamp(
            compare_start_form
        ).date()

        compare_end_form = pd.Timestamp(
            compare_end_form
        ).date()

        if compare_start_form > compare_end_form:
            st.error(
                "Analysis start must be earlier than or equal "
                "to Analysis end."
            )
            return

        # Les widgets compare_start_form et compare_end_form ont déjà mis
        # leurs valeurs dans st.session_state via le formulaire.
        #
        # On met uniquement à jour les clés non liées aux widgets visibles.
        st.session_state[
            "compare_start"
        ] = compare_start_form

        st.session_state[
            "compare_end"
        ] = compare_end_form

        _apply_selection(
            "compare"
        )


        st.session_state[
            "compare_active_show_benchmark"
        ] = show_benchmark_form

        st.session_state[
            "compare_active_show_gross"
        ] = show_gross_form

        st.session_state[
            "compare_active_show_net"
        ] = show_net_form

        show_benchmark = show_benchmark_form
        show_gross = show_gross_form
        show_net = show_net_form

        # =====================================================================
        # CONVERSION DES OPTIONS EN FundOption
        # =====================================================================
        compare_options = st.session_state.get(
            "compare_active",
            [],
        )

        selected_compare: list[FundOption] = []
        seen_share_codes: set[str] = set()

        for option in compare_options[
            :MAX_COMPARE_FUNDS
        ]:
            parsed = _parse_option(
                option
            )

            if parsed is None:
                continue

            if parsed.share_code in seen_share_codes:
                continue

            selected_compare.append(
                parsed
            )

            seen_share_codes.add(
                parsed.share_code
            )

        if not selected_compare:
            _error_card(
                "No funds selected",
                (
                    "Please select one or several funds "
                    "and click Apply again."
                ),
            )
            return

        start_date = st.session_state.get(
            "compare_active_start"
        )

        end_date = st.session_state.get(
            "compare_active_end"
        )

        if start_date is None or end_date is None:
            st.session_state[
                "compare_applied"
            ] = False

            st.info(
                "Select funds, configure the period "
                "and click Apply."
            )
            return

        start_date = pd.Timestamp(
            start_date
        ).date()

        end_date = pd.Timestamp(
            end_date
        ).date()

        if start_date > end_date:
            _error_card(
                "Invalid date range",
                (
                    "The start date must be earlier than "
                    "or equal to the end date."
                ),
            )
            return

        # =====================================================================
        # APPEL API : UNIQUEMENT APRÈS APPLY
        # =====================================================================
        loader = st.empty()

        loader.markdown(
            _loader_html(
                "Loading comparison data…"
            ),
            unsafe_allow_html=True,
        )

        def _fetch_one(
            item: FundOption,
        ) -> dict[str, Any]:
            return _load_fund_payload_for_selection(
                share_code=item.share_code,
                currency=item.currency,
                fund_name=item.fund,
                start_date=start_date,
                end_date=end_date,
                show_gross=show_gross,
            )

        try:
            fetched_payloads: list[
                dict[str, Any] | None
            ] = [None] * len(selected_compare)

            with ThreadPoolExecutor(
                max_workers=min(
                    len(selected_compare),
                    MAX_COMPARE_FUNDS,
                    8,
                )
            ) as executor:
                future_to_index = {
                    executor.submit(
                        _fetch_one,
                        item,
                    ): index
                    for index, item in enumerate(
                        selected_compare
                    )
                }

                for future in as_completed(
                    future_to_index
                ):
                    index = future_to_index[
                        future
                    ]

                    fetched_payloads[index] = (
                        future.result()
                    )

        except Exception as exc:
            loader.empty()

            _error_card(
                "Performance data unavailable",
                (
                    "The API could not be reached or returned "
                    "an invalid payload."
                ),
            )

            with st.expander(
                "Technical details",
                expanded=False,
            ):
                st.exception(exc)

            return

        loader.empty()

        payloads = [
            payload
            for payload in fetched_payloads
            if (
                payload is not None
                and payload.get("display_df") is not None
                and not payload[
                    "display_df"
                ].empty
            )
        ]

        if not payloads:
            _error_card(
                "No data for selected period",
                (
                    "The API returned data, but nothing matched "
                    "your selected clientDate window."
                ),
            )
            return

        # Sauvegarde des résultats pour éviter de relancer l'API lors d'un
        # simple rerun causé par une autre interaction utilisateur.
        st.session_state[
            "compare_payloads"
        ] = payloads

        st.session_state[
            "_scroll_to_compare_chart"
        ] = True

    # =========================================================================
    # CARTES DE SYNTHÈSE
    # =========================================================================
    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True,
    )

    comparison_windows = _comparison_windows_html(
        payloads
    )

    window_column, funds_column, view_column = st.columns(
        [2.2, 1, 1]
    )

    with window_column:
        st.markdown(
            _card_html(
                "Comparison window",
                comparison_windows,
                "Exact dates requested from the Performance API",
            ),
            unsafe_allow_html=True,
        )

    with funds_column:
        st.markdown(
            _card_html(
                "Funds selected",
                str(len(payloads)),
                "Compare mode",
            ),
            unsafe_allow_html=True,
        )

    with view_column:
        visible_series = [
            label
            for label, enabled in [
                ("Net", show_net),
                ("Gross", show_gross),
                ("Benchmark", show_benchmark),
            ]
            if enabled
        ]

        st.markdown(
            _card_html(
                "View",
                " / ".join(visible_series) or "None",
                "Table includes Excess Return",
            ),
            unsafe_allow_html=True,
        )

    # =========================================================================
    # GRAPHIQUE
    # =========================================================================
    st.markdown(
        "<div style='height:12px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<div
  id="compare-performance-chart-anchor"
  style="
    scroll-margin-top: 1.2rem;
    height: 1px;
  "
></div>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='md-subtitle'>Performance chart</div>",
        unsafe_allow_html=True,
    )

    comparison_figure = _plot_compare_performance(
        payloads,
        show_benchmark=show_benchmark,
        show_gross=show_gross,
        show_net=show_net,
    )

    _plotly_fullscreen(
        comparison_figure,
        key="compare_perf_evolution",
        height=560,
    )

    if st.session_state.pop(
        "_scroll_to_compare_chart",
        False,
    ):
        _render_scroll_to_element(
            "compare-performance-chart-anchor"
        )


    # =========================================================================
    # TABLEAU DE SYNTHÈSE
    # =========================================================================
    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='md-subtitle'>Performance summary</div>",
        unsafe_allow_html=True,
    )

    summary_df = _compare_summary_table(
        payloads,
        show_gross=show_gross,
        show_benchmark=show_benchmark,
    )

    _summary_pct_table(
        summary_df,
        title="Compare funds — performance summary",
        subtitle=(
            "Net / Gross / Benchmark / Excess Return"
        ),
        show_net=show_net,
        show_gross=show_gross,
    )

# =============================================================================
# ANALYSIS TAB
# =============================================================================
def _figure_export_dataframe(
    figure: go.Figure,
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []

    for trace_index, trace in enumerate(figure.data):
        if str(getattr(trace, "mode", "") or "").lower() == "text":
            continue

        trace_name = str(
            getattr(trace, "name", None)
            or f"Series {trace_index + 1}"
        )

        raw_x = getattr(trace, "x", None)
        raw_y = getattr(trace, "y", None)

        x_values = list(raw_x) if raw_x is not None else []
        y_values = list(raw_y) if raw_y is not None else []

        for index in range(max(len(x_values), len(y_values))):
            x_value = x_values[index] if index < len(x_values) else None
            y_value = y_values[index] if index < len(y_values) else None

            if isinstance(x_value, (pd.Timestamp, np.datetime64)):
                x_value = pd.Timestamp(x_value).to_pydatetime()

            if isinstance(y_value, (np.integer, np.floating)):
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
        columns=["Series", "X", "Y"],
    )


def _plotly_fullscreen(fig: go.Figure, key: str, height: int = 540) -> None:
    fig_copy = go.Figure(fig)
    fig_copy.update_layout(height=height)
    st.plotly_chart(
        fig_copy,
        use_container_width=True,
        config={
            "displayModeBar": True,
            "displaylogo": False,
            "responsive": True,
            "modeBarButtonsToRemove": [
                "lasso2d",
                "select2d",
            ],
        },
        key=key,
    )

    export_data = _figure_export_dataframe(fig_copy)

    if export_data.empty:
        return

    buffer = io.BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        export_data.to_excel(
            writer,
            sheet_name="Chart Data",
            index=False,
        )

    st.download_button(
        "Download chart data (Excel)",
        data=buffer.getvalue(),
        file_name=f"{_sanitize_key_piece(key)}.xlsx",
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        key=f"{key}_excel_export",
    )

def _render_scroll_to_element(
    element_id: str,
) -> None:
    """
    Scroll fluide vers un élément du document parent Streamlit.

    Le composant est rendu après le graphique afin que l'ancre existe déjà
    dans le DOM avant l'exécution du JavaScript.
    """
    safe_element_id = html_lib.escape(
        element_id,
        quote=True,
    )

    components.html(
        f"""
<script>
(function () {{
  "use strict";

  function scrollToTarget() {{
    try {{
      const parentDocument = window.parent.document;
      const target = parentDocument.getElementById(
        "{safe_element_id}"
      );

      if (!target) {{
        return;
      }}

      target.scrollIntoView({{
        behavior: "smooth",
        block: "start",
        inline: "nearest",
      }});
    }} catch (error) {{
      console.warn(
        "Unable to scroll to performance chart:",
        error,
      );
    }}
  }}

  window.setTimeout(
    scrollToTarget,
    180,
  );
}})();
</script>
""",
        height=0,
        scrolling=False,
    )

def _render_analysis_tables_and_charts(
    df: pd.DataFrame,
    *,
    risk_df: pd.DataFrame | None = None,
    show_benchmark: bool,
    show_gross: bool,
    show_net: bool = False,
    benchmark_name: str,
) -> None:
    risk_data = (
        risk_df
        if risk_df is not None
        else df
    )

    (
        performance_df,
        _risk_df,
        performance_indicator_df,
    ) = _analysis_tables(
        df,
        show_gross=show_gross,
        show_benchmark=show_benchmark,
        show_net=show_net,
    )

    st.markdown(
        """
<div
  id="analysis-performance-chart-anchor"
  style="
    scroll-margin-top: 1.2rem;
    height: 1px;
  "
></div>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True,
    )

    st.markdown(
        "<div class='md-subtitle'>Performance evolution</div>",
        unsafe_allow_html=True,
    )


    performance_figure = _plot_single_performance(
        df,
        benchmark_name=benchmark_name,
        show_benchmark=show_benchmark,
        show_gross=show_gross,
        show_net=show_net,
    )

    _plotly_fullscreen(
        performance_figure,
        key="analysis_perf_evolution",
        height=540,
    )

    if st.session_state.pop(
        "_scroll_to_analysis_chart",
        False,
    ):
        _render_scroll_to_element(
            "analysis-performance-chart-anchor"
        )

    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )
    st.markdown(
        "<div class='md-subtitle'>Net drawdown</div>",
        unsafe_allow_html=True,
    )

    _plotly_fullscreen(
        _plot_drawdown_chart(df),
        key="analysis_drawdown",
        height=320,
    )

    if show_benchmark:
        tracking_error_net = st.toggle(
            "Show net tracking error",
            value=True,
            key="analysis_tracking_error_net",
        )
        tracking_error_gross = st.toggle(
            "Show gross tracking error",
            value=True,
            key="analysis_tracking_error_gross",
        )

        _plotly_fullscreen(
            _plot_rolling_risk_chart(
                risk_data,
                metric="tracking_error",
                title="1Y tracking error — Net / Gross",
                show_net=tracking_error_net,
                show_gross=tracking_error_gross,
            ),
            key="analysis_tracking_error",
            height=320,
        )

    volatility_net = st.toggle(
        "Show net volatility",
        value=True,
        key="analysis_volatility_net",
    )
    volatility_gross = st.toggle(
        "Show gross volatility",
        value=True,
        key="analysis_volatility_gross",
    )
    volatility_benchmark = st.toggle(
        "Show benchmark volatility",
        value=True,
        key="analysis_volatility_benchmark",
        disabled=not show_benchmark,
    )

    _plotly_fullscreen(
        _plot_rolling_risk_chart(
            risk_data,
            metric="volatility",
            title="1Y volatility — Net / Gross / Benchmark",
            show_net=volatility_net,
            show_gross=volatility_gross,
            show_benchmark=show_benchmark and volatility_benchmark,
        ),
        key="analysis_volatility",
        height=320,
    )

    if not show_benchmark or "benchmarkValue" not in risk_data.columns:
        st.info(
            "Upside and downside capture ratios require benchmark data."
        )
    else:
        upside_figure = _plot_capture_ratio_chart(
            risk_data,
            title="1Y rolling upside capture ratio",
            mode="upside",
            start_date=pd.Timestamp(df["clientDate"].min()),
            end_date=pd.Timestamp(df["clientDate"].max()),
            show_net=volatility_net,
            show_gross=volatility_gross,
        )
        if upside_figure is None:
            st.info(
                "No positive benchmark period is available for the upside capture ratio."
            )
        else:
            _plotly_fullscreen(
                upside_figure,
                key="analysis_upside_capture_ratio",
                height=340,
            )

        downside_figure = _plot_capture_ratio_chart(
            risk_data,
            title="1Y rolling downside capture ratio",
            mode="downside",
            start_date=pd.Timestamp(df["clientDate"].min()),
            end_date=pd.Timestamp(df["clientDate"].max()),
            show_net=volatility_net,
            show_gross=volatility_gross,
        )
        if downside_figure is None:
            st.info(
                "No negative benchmark period is available for the downside capture ratio."
            )
        else:
            _plotly_fullscreen(
                downside_figure,
                key="analysis_downside_capture_ratio",
                height=340,
            )

    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    performance_columns = [
        "Net portfolio",
        "Gross portfolio",
        "Benchmark",
        "Net excess return",
        "Gross excess return",
    ]

    performance_formats = {
        metric: {
            column: "pct"
            for column in performance_columns
        }
        for metric in (
            performance_df["Performance period"].tolist()
            if not performance_df.empty
            else []
        )
    }

    _render_metric_table(
        performance_df,
        title="Performance",
        subtitle=(
            "Portfolio, benchmark and excess returns "
            "over several horizons"
        ),
        metric_col="Performance period",
        value_cols=performance_columns,
        row_format=performance_formats,
        note=(
            "Values are computed from the selected API window, "
            "using the available business dates."
        ),
    )

    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True,
    )

    if "Benchmark" not in performance_indicator_df.columns:
        performance_indicator_df["Benchmark"] = np.nan

    _render_metric_table(
        performance_indicator_df,
        title="Performance indicators",
        subtitle=(
            "Drawdown and recovery periods are expressed "
            "in calendar days"
        ),
        metric_col="Performance indicator",
        value_cols=["Net", "Gross", "Benchmark"],
        row_format={
            "Maximum drawdown": {
                "Net": "text",
                "Gross": "text",
            },
            "Tracking Error (selected period)": {
                "Net": "pct",
                "Gross": "pct",
                "Benchmark": "pct",
            },
            "Annualized volatility (selected period)": {
                "Net": "pct",
                "Gross": "pct",
                "Benchmark": "pct",
            },
            "Capture Up (selected period)": {
                "Net": "pct",
                "Gross": "pct",
                "Benchmark": "pct",
            },
            "Downside Capture (selected period)": {
                "Net": "pct",
                "Gross": "pct",
                "Benchmark": "pct",
            },
            "Recovery required": {
                "Net": "pct",
                "Gross": "pct",
                "Benchmark": "pct",
            },
            "Recovery days": {
                "Net": "text",
                "Gross": "text",
            },
            "Best month": {
                "Net": "text",
                "Gross": "text",
            },
            "Worst month": {
                "Net": "text",
                "Gross": "text",
            },
        },
    )


def _render_analysis_tab(
    all_options: list[str],
    visible_labels: list[str],
) -> None:

    available_labels = [
        EMPTY_FUND_LABEL,
        *visible_labels,
    ]

    current_label = st.session_state.get(
        "analysis_selected_label",
        EMPTY_FUND_LABEL,
    )

    if current_label not in available_labels:
        st.session_state[
            "analysis_selected_label"
        ] = EMPTY_FUND_LABEL

    # Ces clés doivent être initialisées avant la création des widgets.
    default_end = st.session_state.get(
        "analysis_end_form",
        st.session_state.get(
            "analysis_end",
            _last_business_day().date(),
        ),
    )

    default_start = st.session_state.get(
        "analysis_start_form",
        st.session_state.get(
            "analysis_start",
            (
                pd.Timestamp(default_end)
                - pd.DateOffset(years=1)
            ).date(),
        ),
    )

    st.session_state.setdefault(
        "analysis_start_form",
        default_start,
    )

    st.session_state.setdefault(
        "analysis_end_form",
        default_end,
    )

    # -------------------------------------------------------------------------
    # Titre du module
    # -------------------------------------------------------------------------
    st.markdown(
        """

""",
        unsafe_allow_html=True,
    )

    # -------------------------------------------------------------------------
    # Formulaire de contrôle
    # -------------------------------------------------------------------------
    with st.form(
        "analysis_controls_form",
        clear_on_submit=False,
        border=False,
    ):
        with st.container(
            key="analysis_controls_panel",
        ):
            st.selectbox(
                "Select fund",
                options=available_labels,
                key="analysis_selected_label",
            )

            st.markdown(
                "<div class='perf-shortcuts-title'>Analysis period</div>",
                unsafe_allow_html=True,
            )

            start_column, end_column = st.columns(
                2,
                vertical_alignment="bottom",
            )

            with start_column:
                analysis_start_form = st.date_input(
                    "Analysis start",
                    min_value=pd.Timestamp("1990-01-01").date(),
                    key="analysis_start_form",
                )

            with end_column:
                analysis_end_form = st.date_input(
                    "Analysis end",
                    min_value=pd.Timestamp("1990-01-01").date(),
                    key="analysis_end_form",
                )

            # Cette fonction doit utiliser st.form_submit_button()
            # et appeler _set_date_preset_from_form().
            #
            # Le callback doit uniquement modifier :
            # analysis_start_form / analysis_end_form.
            _render_date_controls(
                "analysis",
                presets=(
                    "YTD",
                    "1Y",
                    "3Y",
                    "5Y",
                ),
            )

            st.markdown(
                "<div class='perf-shortcuts-title'>Display options</div>",
                unsafe_allow_html=True,
            )

            show_benchmark, show_gross, show_net = (
                _render_toggle_row(
                    "analysis",
                    show_gross_default=False,
                    show_benchmark_default=True,
                )
            )

            st.markdown(
                "<div style='height:8px;'></div>",
                unsafe_allow_html=True,
            )

            analysis_apply_clicked = (
                st.form_submit_button(
                    "Apply",
                    type="primary",
                    use_container_width=True,
                )
            )

    # -------------------------------------------------------------------------
    # Un preset a été cliqué.
    #
    # Le callback a modifié les dates du formulaire.
    # On quitte immédiatement la fonction pour ne pas relancer l'analyse
    # précédente. Le prochain affichage montrera les nouvelles dates.
    # -------------------------------------------------------------------------
    preset_clicked = st.session_state.pop(
        "analysis_preset_clicked",
        False,
    )

    if preset_clicked:
        return

    # -------------------------------------------------------------------------
    # Aucun Apply : conserver l'analyse déjà affichée sans la recalculer
    # -------------------------------------------------------------------------
    if not analysis_apply_clicked:
        if not st.session_state.get(
            "analysis_applied",
            False,
        ):
            st.info(
                "Select a fund and configure the period, "
                "then click Apply to launch the analysis."
            )

        return

    # -------------------------------------------------------------------------
    # Apply : figer les valeurs du formulaire
    # -------------------------------------------------------------------------
    selected_label = st.session_state.get(
        "analysis_selected_label",
        EMPTY_FUND_LABEL,
    )

    selected_fund = _technical_option_from_label(
        selected_label
    )

    st.session_state[
        "analysis_selected_widget"
    ] = selected_fund

    if not selected_fund:
        st.session_state[
            "analysis_active"
        ] = ""

        st.session_state[
            "analysis_applied"
        ] = False

        st.warning(
            "Please select a fund before loading data."
        )
        return

    analysis_start_form = pd.Timestamp(
        analysis_start_form
    ).date()

    analysis_end_form = pd.Timestamp(
        analysis_end_form
    ).date()

    if analysis_start_form > analysis_end_form:
        st.error(
            "Analysis start must be earlier than or equal "
            "to Analysis end."
        )
        return

    # Les widgets analysis_start_form et analysis_end_form ont déjà mis
    # leurs valeurs dans st.session_state via le formulaire.
    #
    # On met uniquement à jour les clés non liées à un widget visible.
    st.session_state[
        "analysis_start"
    ] = analysis_start_form

    st.session_state[
        "analysis_end"
    ] = analysis_end_form

    _apply_selection(
        "analysis"
    )

    # -------------------------------------------------------------------------
    # Sélection active
    # -------------------------------------------------------------------------
    selected_option = st.session_state.get(
        "analysis_active",
        "",
    )

    parsed = _parse_option(
        selected_option
    )

    if parsed is None:
        _error_card(
            "No fund selected",
            "Please select a fund and click Apply again.",
        )
        return

    start_date = st.session_state.get(
        "analysis_active_start"
    )

    end_date = st.session_state.get(
        "analysis_active_end"
    )

    if start_date is None or end_date is None:
        st.session_state[
            "analysis_applied"
        ] = False

        st.info(
            "Select a fund, configure the period "
            "and click Apply."
        )
        return

    start_date = pd.Timestamp(
        start_date
    ).date()

    end_date = pd.Timestamp(
        end_date
    ).date()

    if start_date > end_date:
        _error_card(
            "Invalid date range",
            (
                "The start date must be earlier than "
                "or equal to the end date."
            ),
        )
        return

    # -------------------------------------------------------------------------
    # Chargement API uniquement après Apply
    # -------------------------------------------------------------------------
    loader = st.empty()

    loader.markdown(
        _loader_html(
            "Loading fund analysis…"
        ),
        unsafe_allow_html=True,
    )

    try:
        risk_start_date = (
            pd.Timestamp(start_date)
            - pd.DateOffset(years=1)
        ).date()

        payload = _load_fund_payload_for_selection(
            share_code=parsed.share_code,
            currency=parsed.currency,
            fund_name=parsed.fund,
            start_date=risk_start_date,
            end_date=end_date,
            show_gross=show_gross,
        )

    except Exception as exc:
        loader.empty()

        _error_card(
            "Performance data unavailable",
            (
                "The API could not be reached or returned "
                "an invalid payload."
            ),
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    loader.empty()

    if (
        payload.get("display_df") is None
        or payload["display_df"].empty
    ):
        _error_card(
            "No data for selected period",
            (
                "The API returned data, but nothing matched "
                "your selected clientDate window."
            ),
        )
        return

    st.session_state[
        "_scroll_to_analysis_chart"
    ] = True

    risk_df = payload["display_df"].copy()
    df = risk_df[
        risk_df["clientDate"].between(
            pd.Timestamp(start_date),
            pd.Timestamp(end_date),
            inclusive="both",
        )
    ].copy()

    if df.empty:
        df = risk_df.copy()

    # -------------------------------------------------------------------------
    # Résumé
    # -------------------------------------------------------------------------
    st.markdown(
        "<div style='height:8px;'></div>",
        unsafe_allow_html=True,
    )

    column_1, column_2, column_3, column_4 = st.columns(
        4
    )

    with column_1:
        st.markdown(
            _card_html(
                "Selected fund",
                html_lib.escape(
                    payload["fund_name"]
                ),
                (
                    f"Share Code: "
                    f"{payload['share_code']}"
                ),
            ),
            unsafe_allow_html=True,
        )

    with column_2:
        st.markdown(
            _card_html(
                "Selected window",
                (
                    f"{payload['snapped_start_txt']} "
                    f"→ "
                    f"{payload['snapped_end_txt']}"
                ),
                "Exact API request range",
            ),
            unsafe_allow_html=True,
        )

    with column_3:
        st.markdown(
            _card_html(
                "Portfolio performance",
                _fmt_pct(
                    payload["net_perf"]
                ),
                (
                    f"Last level: "
                    f"{_fmt_num(payload['net_last'])}"
                    if payload["net_last"] is not None
                    else "Last level: —"
                ),
            ),
            unsafe_allow_html=True,
        )

    with column_4:
        gross_value = (
            _fmt_pct(
                payload["gross_perf"]
            )
            if show_gross
            else "Hidden"
        )

        gross_subtitle = (
            (
                f"Last level: "
                f"{_fmt_num(payload['gross_last'])}"
            )
            if (
                show_gross
                and payload["gross_last"] is not None
            )
            else (
                "Toggle to display gross performance"
                if not show_gross
                else "Last level: —"
            )
        )

        st.markdown(
            _card_html(
                "Gross performance",
                gross_value,
                gross_subtitle,
            ),
            unsafe_allow_html=True,
        )

    # -------------------------------------------------------------------------
    # Graphiques et tableaux
    # -------------------------------------------------------------------------
    st.markdown(
        "<div style='height:10px;'></div>",
        unsafe_allow_html=True,
    )

    _render_analysis_tables_and_charts(
        df,
        risk_df=risk_df,
        show_benchmark=show_benchmark,
        show_gross=show_gross,
        show_net=show_net,
        benchmark_name=payload["benchmark_name"],
    )


# =============================================================================
# PPT PERFORMANCE EXPORT
# =============================================================================
PPT_PERIOD_OPTIONS = [
    "1 Week",
    "MTD",
    "4 Weeks",
    "1M",
    "3 Months",
    "6 Months",
    "Q1",
    "Q2",
    "Q3",
    "Q4",
    "YTD",
    "1Y",
    "3Y",
    "3Y annualized",
    "5Y",
    "5Y annualized",
    "10Y",
    "MAX",
    "Since",
]


def _ppt_calendar_year_options(
    reference_date: Any | None = None,
) -> list[str]:
    """Return the three complete calendar years preceding the current year."""
    current_year = pd.Timestamp(
        reference_date
        if reference_date is not None
        else pd.Timestamp.today()
    ).year

    return [
        str(current_year - offset)
        for offset in range(1, 4)
    ]


MONEY_MARKET_PERIODS = [
    "1 Week",
    "MTD",
    "4 Weeks",
    "3 Months",
    "6 Months",
    "1Y",
    "YTD",
]

MONEY_MARKET_PERIOD_LABELS = {
    "1 Week": "1 Week",
    "MTD": "MTD",
    "4 Weeks": "4 Weeks",
    "3 Months": "3M",
    "6 Months": "6M",
    "1Y": "12M",
    "YTD": "YTD",
}


def _last_business_day_of_month(
    year: int,
    month: int,
) -> pd.Timestamp:
    month_end = (
        pd.Timestamp(year=year, month=month, day=1)
        + pd.offsets.MonthEnd(0)
    ).normalize()

    while month_end.weekday() >= 5:
        month_end -= pd.Timedelta(days=1)

    return month_end


def _quarter_boundaries(
    end_date: pd.Timestamp,
    quarter: str,
) -> tuple[pd.Timestamp, pd.Timestamp]:
    end_date = pd.Timestamp(end_date).normalize()

    quarter_months = {
        "Q1": (1, 3),
        "Q2": (4, 6),
        "Q3": (7, 9),
        "Q4": (10, 12),
    }

    start_month, end_month = quarter_months[quarter]
    quarter_end = _last_business_day_of_month(
        end_date.year,
        end_month,
    )

    previous_quarter_year = (
        end_date.year - 1
        if quarter == "Q1"
        else end_date.year
    )
    previous_quarter = {
        "Q1": "Q4",
        "Q2": "Q1",
        "Q3": "Q2",
        "Q4": "Q3",
    }[quarter]
    previous_end_month = quarter_months[previous_quarter][1]
    previous_quarter_end = _last_business_day_of_month(
        previous_quarter_year,
        previous_end_month,
    )

    return previous_quarter_end, quarter_end


def _ppt_period_start(
    end_date: pd.Timestamp,
    period: str,
    since_date: pd.Timestamp | None = None,
) -> pd.Timestamp:
    end_date = pd.Timestamp(end_date).normalize()

    if period == "1 Week":
        return end_date - pd.Timedelta(weeks=1)
    if period == "MTD":
        return pd.Timestamp(year=end_date.year, month=end_date.month, day=1)
    if period == "4 Weeks":
        return end_date - pd.Timedelta(weeks=4)
    if period in {"Q1", "Q2", "Q3", "Q4"}:
        return _quarter_boundaries(
            end_date,
            period,
        )[0]
    if period == "1M":
        return end_date - pd.DateOffset(months=1)
    if period == "3 Months":
        return end_date - pd.DateOffset(months=3)
    if period == "6 Months":
        return end_date - pd.DateOffset(months=6)
    if period == "YTD":
        return pd.Timestamp(year=end_date.year, month=1, day=1)
    if period == "1Y":
        return end_date - pd.DateOffset(years=1)
    if period in {"3Y", "3Y annualized"}:
        return end_date - pd.DateOffset(years=3)
    if period in {"5Y", "5Y annualized"}:
        return end_date - pd.DateOffset(years=5)
    if period == "10Y":
        return end_date - pd.DateOffset(years=10)
    if re.fullmatch(r"\d{4}", str(period)):
        return pd.Timestamp(
            year=int(period),
            month=1,
            day=1,
        )
    if period == "MAX":
        return pd.Timestamp("1990-01-01")
    if period == "Since" and since_date is not None:
        return pd.Timestamp(since_date).normalize()

    return end_date


MONEY_MARKET_BASE_365_SHARE_CODES = {
    "25290", "25291", "25248", "25288", "25289", "27513",
    "27508", "27509", "27514", "27515", "27510", "27714",
    "27511", "27715", "27512", "30768", "30769", "34254",
    "34261", "34313", "34255", "34250", "34256", "34171",
    "34251", "34257", "34258", "34310", "34252", "34259",
    "34311", "34253", "34260", "34312", "35890", "58194",
    "201364", "201366", "201368", "201370", "221700", "221703",
    "225229", "225231", "225233", "226224",
}


def _money_market_annualization_basis(share_code: str) -> int:
    return (
        365
        if _normalize_excel_code(share_code)
        in MONEY_MARKET_BASE_365_SHARE_CODES
        else 360
    )


def _ppt_period_return(
    data: pd.DataFrame,
    column: str,
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
    annualized: bool = False,
    annualization_basis: float = 365.25,
    require_full_period: bool = False,
) -> float | None:
    if data is None or data.empty or column not in data.columns:
        return None

    frame = data[["clientDate", column]].copy()
    frame["clientDate"] = pd.to_datetime(
        frame["clientDate"],
        errors="coerce",
    )
    frame[column] = pd.to_numeric(
        frame[column],
        errors="coerce",
    )
    frame = (
        frame
        .dropna(subset=["clientDate", column])
        .loc[lambda values: values[column].gt(0)]
        .sort_values("clientDate")
        .drop_duplicates("clientDate", keep="last")
        .reset_index(drop=True)
    )

    if frame.empty:
        return None

    requested_start = pd.Timestamp(start_date).normalize()
    requested_end = pd.Timestamp(end_date).normalize()

    if requested_start >= requested_end:
        return None

    first_available_date = pd.Timestamp(
        frame["clientDate"].iloc[0]
    ).normalize()

    if require_full_period and first_available_date > requested_start:
        return None

    # Start boundary:
    # - use the last available NAV on or before the requested date;
    # - if the requested date is before the first available observation
    #   (for example 1 January), use the first observation after it.
    start_rows = frame[
        frame["clientDate"] <= requested_start
    ]

    if start_rows.empty:
        start_rows = frame[
            frame["clientDate"] >= requested_start
        ].head(1)

    # End boundary always uses the last available NAV on or before the
    # requested end date, never a later observation.
    end_rows = frame[
        frame["clientDate"] <= requested_end
    ].tail(1)

    if start_rows.empty or end_rows.empty:
        return None

    start_row = start_rows.iloc[-1]
    end_row = end_rows.iloc[-1]

    start_value = float(start_row[column])
    end_value = float(end_row[column])
    start_nav_date = pd.Timestamp(
        start_row["clientDate"]
    ).normalize()
    end_nav_date = pd.Timestamp(
        end_row["clientDate"]
    ).normalize()

    if start_value <= 0 or start_nav_date >= end_nav_date:
        return None

    result = end_value / start_value - 1.0

    if annualized:
        days = (end_nav_date - start_nav_date).days
        if days <= 0 or result <= -1:
            return None

        if annualization_basis == 365.25:
            years = days / 365.25
            if years <= 0:
                return None
            result = (1.0 + result) ** (1.0 / years) - 1.0
        else:
            result = result * float(annualization_basis) / days

    return float(result)


def _ppt_performance_table(
    data: pd.DataFrame,
    end_date: pd.Timestamp,
    selected_periods: list[str],
    since_date: pd.Timestamp | None,
    since_annualized: bool,
    *,
    money_market: bool = False,
    share_code: str = "",
) -> pd.DataFrame:
    rows: list[dict[str, Any]] = []

    # Ordre d'affichage : horizons courts vers horizons longs.
    # Since reste toujours en dernière position.
    period_order = {
        "1 Week": 0,
        "MTD": 1,
        "4 Weeks": 2,
        "1M": 3,
        "3 Months": 4,
        "6 Months": 5,
        "Q4": 6,
        "Q3": 7,
        "Q2": 8,
        "Q1": 9,
        "YTD": 10,
        "1Y": 11,
        "3Y": 12,
        "3Y annualized": 13,
        "5Y": 14,
        "5Y annualized": 15,
        "10Y": 16,
        "MAX": 17,
        "Since": 99,
    }

    selected_periods = sorted(
        dict.fromkeys(selected_periods),
        key=lambda period: period_order.get(period, 98),
    )

    since_label = (
        f"Since {pd.Timestamp(since_date):%d/%m/%Y}"
        if since_date is not None
        else "Since"
    )

    if since_annualized:
        since_label += " (annualized)"

    period_labels = {
        "3Y": "3Y",
        "3Y annualized": "3Y annualized",
        "5Y": "5Y",
        "5Y annualized": "5Y annualized",
        "Since": since_label,
    }

    metric_labels = {
        "Net": "Portfolio (net)",
        "Gross": "Portfolio (gross)",
        "Benchmark": "Benchmark",
        "Excess Net": "Excess return (net)",
        "Excess Gross": "Excess return (gross)",
    }

    for period in selected_periods:
        start_date = _ppt_period_start(end_date, period, since_date)
        period_end_date = end_date

        if period in {"Q1", "Q2", "Q3", "Q4"}:
            _, quarter_end_date = _quarter_boundaries(
                end_date,
                period,
            )
            period_end_date = min(
                end_date,
                quarter_end_date,
            )
        elif re.fullmatch(r"\d{4}", str(period)):
            period_end_date = min(
                end_date,
                pd.Timestamp(
                    year=int(period),
                    month=12,
                    day=31,
                ),
            )

        annualized = money_market or period in {"3Y annualized", "5Y annualized"} or (
            period == "Since" and since_annualized
        )
        annualization_basis = (
            _money_market_annualization_basis(share_code)
            if money_market
            else 365.25
        )

        gross_return = _ppt_period_return(
            data,
            "grossBase100",
            start_date,
            period_end_date,
            annualized=annualized,
            annualization_basis=annualization_basis,
        )
        net_return = _ppt_period_return(
            data,
            "netBase100",
            start_date,
            period_end_date,
            annualized=annualized,
            annualization_basis=annualization_basis,
        )
        benchmark_return = _ppt_period_return(
            data,
            "benchmarkValue",
            start_date,
            period_end_date,
            annualized=annualized,
            annualization_basis=annualization_basis,
            require_full_period=(period != "MAX"),
        )

        rows.extend(
            [
                {
                    "Metric": metric_labels["Net"],
                    "Period": period_labels.get(period, period),
                    "Value": net_return,
                },
                {
                    "Metric": metric_labels["Gross"],
                    "Period": period_labels.get(period, period),
                    "Value": gross_return,
                },
                {
                    "Metric": metric_labels["Benchmark"],
                    "Period": period_labels.get(period, period),
                    "Value": benchmark_return,
                },
                {
                    "Metric": metric_labels["Excess Net"],
                    "Period": period_labels.get(period, period),
                    "Value": (
                        net_return - benchmark_return
                        if net_return is not None
                        and benchmark_return is not None
                        else np.nan
                    ),
                },
                {
                    "Metric": metric_labels["Excess Gross"],
                    "Period": period_labels.get(period, period),
                    "Value": (
                        gross_return - benchmark_return
                        if gross_return is not None
                        and benchmark_return is not None
                        else np.nan
                    ),
                },
            ]
        )

    output_columns = [
        period_labels.get(period, period)
        for period in selected_periods
    ]

    if not rows:
        return pd.DataFrame(columns=["Metric", *output_columns])

    table = (
        pd.DataFrame(rows)
        .pivot(index="Metric", columns="Period", values="Value")
        .reset_index()
    )

    metric_order = {
        metric_labels["Net"]: 0,
        metric_labels["Gross"]: 1,
        metric_labels["Benchmark"]: 2,
        metric_labels["Excess Net"]: 3,
        metric_labels["Excess Gross"]: 4,
    }

    table["__metric_order"] = table["Metric"].map(metric_order)

    period_columns = [
        period
        for period in output_columns
        if period in table.columns
    ]

    return (
        table.sort_values("__metric_order")
        .drop(columns="__metric_order")
        [["Metric", *period_columns]]
        .reset_index(drop=True)
    )


def _ppt_money_market_chart(
    data: pd.DataFrame,
    *,
    end_date: pd.Timestamp,
    fund_name: str,
    benchmark_name: str,
    share_code: str = "",
) -> go.Figure:
    rows: list[dict[str, Any]] = []

    for period in MONEY_MARKET_PERIODS:
        start_date = _ppt_period_start(
            pd.Timestamp(end_date),
            period,
        )
        rows.append(
            {
                "Period": MONEY_MARKET_PERIOD_LABELS[period],
                "Portfolio (net)": _ppt_period_return(
                    data,
                    "netBase100",
                    start_date,
                    pd.Timestamp(end_date),
                    annualized=True,
                    annualization_basis=_money_market_annualization_basis(share_code),
                ),
                "Benchmark": _ppt_period_return(
                    data,
                    "benchmarkValue",
                    start_date,
                    pd.Timestamp(end_date),
                    annualized=True,
                    annualization_basis=_money_market_annualization_basis(share_code),
                    require_full_period=True,
                ),
            }
        )

    frame = pd.DataFrame(rows)
    figure = go.Figure()

    figure.add_trace(
        go.Bar(
            x=frame["Period"],
            y=frame["Portfolio (net)"],
            name="Portfolio (net)",
            marker_color="#003C64",
            text=[
                f"{value:+.2%}" if pd.notna(value) else ""
                for value in frame["Portfolio (net)"]
            ],
            texttemplate="%{text}",
            textposition="outside",
            textfont=dict(color="#003C64", size=11),
            cliponaxis=False,
        )
    )
    figure.add_trace(
        go.Bar(
            x=frame["Period"],
            y=frame["Benchmark"],
            name="Benchmark",
            marker_color="#00A0E3",
            text=[
                f"{value:+.2%}" if pd.notna(value) else ""
                for value in frame["Benchmark"]
            ],
            texttemplate="%{text}",
            textposition="outside",
            textfont=dict(color="#0073A3", size=11),
            cliponaxis=False,
        )
    )

    figure.update_layout(
        template="plotly_white",
        barmode="group",
        bargap=0.28,
        bargroupgap=0.08,
        autosize=True,
        height=430,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color="#002060",
            family="Aptos, Segoe UI, Arial, sans-serif",
        ),
        title=dict(text=""),
        margin=dict(l=48, r=18, t=42, b=92),
        legend=dict(
            font=dict(color="#002060", size=10),
            orientation="h",
            y=-0.20,
            yanchor="top",
            x=0.5,
            xanchor="center",
            traceorder="normal",
            itemsizing="constant",
            bgcolor="rgba(255,255,255,0.96)",
        ),
        hovermode="x unified",
    )
    figure.update_yaxes(
        title_text="Performance",
        tickformat=".1%",
        tickfont=dict(color="#002060", size=10),
        title_font=dict(color="#002060", size=11),
        gridcolor="rgba(0,32,96,0.12)",
        zeroline=True,
        zerolinecolor="#98A2B3",
        linecolor="#002060",
        automargin=True,
    )
    figure.update_xaxes(
        type="category",
        categoryorder="array",
        categoryarray=[
            MONEY_MARKET_PERIOD_LABELS[period]
            for period in MONEY_MARKET_PERIODS
        ],
        tickfont=dict(color="#002060", size=10),
        linecolor="#002060",
        showgrid=False,
    )
    return figure


def _ppt_annual_chart(
    data: pd.DataFrame,
    *,
    fund_name: str,
    benchmark_name: str,
    money_market: bool = False,
    share_code: str = "",
) -> go.Figure:
    rows: list[dict[str, Any]] = []
    dates = pd.to_datetime(data["clientDate"], errors="coerce")

    latest_year = int(dates.max().year)

    for year in sorted(dates.dt.year.dropna().unique()):
        year_end = min(
            pd.Timestamp(year=int(year), month=12, day=31),
            dates.max(),
        )
        # Le millésime en cours doit reprendre exactement la même borne
        # de départ que la ligne YTD du tableau : 1er janvier.
        # Les années closes conservent la base au 31 décembre précédent.
        start = (
            pd.Timestamp(year=int(year), month=1, day=1)
            if int(year) == latest_year
            else pd.Timestamp(year=int(year) - 1, month=12, day=31)
        )
        annualization_basis = (
            _money_market_annualization_basis(share_code)
            if money_market
            else 365.25
        )
        net = _ppt_period_return(
            data,
            "netBase100",
            start,
            year_end,
            annualized=money_market,
            annualization_basis=annualization_basis,
        )
        benchmark = _ppt_period_return(
            data,
            "benchmarkValue",
            start,
            year_end,
            annualized=money_market,
            annualization_basis=annualization_basis,
            require_full_period=False,
        )

        if net is not None or benchmark is not None:
            rows.append(
                {
                    "Year": str(int(year)),
                    "Net": net,
                    "Benchmark": benchmark,
                }
            )

    frame = pd.DataFrame(rows)
    figure = go.Figure()

    if not frame.empty:
        figure.add_trace(
            go.Bar(
                x=frame["Year"],
                y=frame["Net"],
                name="Portfolio (net)",
                marker_color="#003C64",
                text=[
                    f"{value:+.1%}"
                    if pd.notna(value)
                    else ""
                    for value in frame["Net"]
                ],
                texttemplate="%{text}",
                textposition="outside",
                textangle=0,
                textfont=dict(color="#003C64", size=11),
                constraintext="none",
                cliponaxis=False,
                hovertemplate=(
                    "%{x}<br>Portfolio (net): %{y:+.2%}"
                    "<extra></extra>"
                ),
            )
        )
        figure.add_trace(
            go.Bar(
                x=frame["Year"],
                y=frame["Benchmark"],
                name="Benchmark",
                marker_color="#38B2B6",
                text=[
                    f"{value:+.1%}"
                    if pd.notna(value)
                    else ""
                    for value in frame["Benchmark"]
                ],
                texttemplate="%{text}",
                textposition="outside",
                textangle=0,
                textfont=dict(color="#23888C", size=11),
                constraintext="none",
                cliponaxis=False,
                hovertemplate=(
                    "%{x}<br>Benchmark: %{y:+.2%}"
                    "<extra></extra>"
                ),
            )
        )

    figure.update_layout(
        template="plotly_white",
        barmode="group",
        bargap=0.28,
        bargroupgap=0.08,
        autosize=True,
        height=430,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color="#002060",
            family="Aptos, Segoe UI, Arial, sans-serif",
        ),
        title=dict(
            text="",
        ),
        margin=dict(l=48, r=18, t=42, b=92),
        legend=dict(
            font=dict(
                color="#002060",
                size=10,
                family="Aptos, Segoe UI, Arial, sans-serif",
            ),
            orientation="h",
            y=-0.20,
            yanchor="top",
            x=0.5,
            xanchor="center",
            traceorder="normal",
            itemsizing="constant",
            bgcolor="rgba(255,255,255,0.96)",
        ),
        uniformtext=dict(
            minsize=9,
            mode="show",
        ),
        hovermode="x unified",
    )
    figure.update_yaxes(
        title_text="Performance",
        tickformat=".1%",
        tickfont=dict(color="#002060", size=10),
        title_font=dict(color="#002060", size=11),
        gridcolor="rgba(0,32,96,0.12)",
        zeroline=True,
        zerolinecolor="#98A2B3",
        linecolor="#002060",
        automargin=True,
    )
    figure.update_xaxes(
        type="category",
        tickfont=dict(color="#002060", size=10),
        linecolor="#002060",
        showgrid=False,
    )
    return figure


def _ppt_evolution_chart(
    data: pd.DataFrame,
    *,
    fund_name: str,
    benchmark_name: str,
) -> go.Figure:
    figure = go.Figure()
    source = data.copy()
    source["clientDate"] = pd.to_datetime(source["clientDate"], errors="coerce")
    source = source.sort_values("clientDate").reset_index(drop=True)
    dates = source["clientDate"]
    net = _rebased_100(source["netBase100"])
    benchmark_source = pd.to_numeric(
        source.get("benchmarkValue", pd.Series(np.nan, index=source.index)),
        errors="coerce",
    ).where(lambda values: values > 0)

    benchmark = pd.Series(np.nan, index=source.index, dtype=float)
    benchmark_valid = benchmark_source.notna()

    if benchmark_valid.any():
        benchmark_start_position = int(np.flatnonzero(benchmark_valid.to_numpy())[0])
        benchmark_start_value = float(benchmark_source.iloc[benchmark_start_position])
        fund_at_benchmark_start = net.iloc[benchmark_start_position]

        if pd.notna(fund_at_benchmark_start) and benchmark_start_value > 0:
            benchmark.loc[benchmark_valid] = (
                benchmark_source.loc[benchmark_valid]
                / benchmark_start_value
                * float(fund_at_benchmark_start)
            )

    excess = pd.Series(np.nan, index=source.index, dtype=float)
    excess_valid = net.notna() & benchmark.notna()
    excess.loc[excess_valid] = (
        net.loc[excess_valid]
        / benchmark.loc[excess_valid]
        - 1.0
    )

    if benchmark.notna().any():
        figure.add_trace(
            go.Scatter(
                x=dates,
                y=excess,
                name="Excess return",
                mode="lines",
                line=dict(color="#D6EFFF", width=1.8),
                fill="tozeroy",
                fillcolor="rgba(214,239,255,0.30)",
                opacity=0.62,
                yaxis="y2",
                zorder=0,
            )
        )
        figure.add_trace(
            go.Scatter(
                x=dates,
                y=benchmark,
                name="Benchmark",
                mode="lines",
                line=dict(color="#38B2B6", width=3.0),
                zorder=5,
            )
        )

    figure.add_trace(
        go.Scatter(
            x=dates,
            y=net,
            name="Portfolio (net)",
            mode="lines",
            line=dict(color="#003C64", width=3.4),
            zorder=6,
        )
    )

    figure.update_layout(
        template="plotly_white",
        autosize=True,
        height=430,
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color="#002060",
            family="Aptos, Segoe UI, Arial, sans-serif",
        ),
        title=dict(
            text="",
        ),
        margin=dict(l=48, r=64, t=28, b=108),
        yaxis2=dict(
            title="Excess Return (%)",
            tickformat=".1%",
            overlaying="y",
            side="right",
            showgrid=False,
            tickfont=dict(color="#002060", size=10),
            title_font=dict(color="#002060", size=11),
        ),
        legend=dict(
            font=dict(
                color="#002060",
                size=9,
                family="Aptos, Segoe UI, Arial, sans-serif",
            ),
            orientation="h",
            y=-0.20,
            yanchor="top",
            x=0.5,
            xanchor="center",
            traceorder="normal",
            itemsizing="constant",
            bgcolor="rgba(255,255,255,0.96)",
        ),
        hovermode="x unified",
    )
    figure.update_yaxes(
        title_text="Base 100",
        tickfont=dict(color="#002060", size=10),
        title_font=dict(color="#002060", size=11),
        gridcolor="rgba(0,32,96,0.12)",
        zeroline=False,
        linecolor="#002060",
    )
    figure.update_xaxes(
        tickfont=dict(color="#002060", size=10),
        linecolor="#002060",
        showgrid=False,
    )
    return figure


def _ppt_export_bytes(
    data: pd.DataFrame,
    annual: pd.DataFrame,
    periods: pd.DataFrame,
    *,
    fund_name: str = "",
    benchmark_name: str = "",
    as_of_date: pd.Timestamp | None = None,
    since_date: pd.Timestamp | None = None,
    currency: str = "",
    money_market: bool = False,
) -> bytes:
    template_path = Path(
        os.environ.get(
            "PPT_EXPORT_TEMPLATE_PATH",
            r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\data\\Performance\\Performance_Export_Template.xlsx",
        )
    )

    required_sheets = {
        "Template Config",
        "Annual Chart Data",
        "Evolution Data",
        "Performance Table",
    }

    if template_path.is_file():
        workbook = openpyxl.load_workbook(
            template_path,
            data_only=False,
        )
    else:
        workbook = openpyxl.Workbook()
        workbook.active.title = "Overview"
        for sheet_name in [
            "Template Config",
            "Annual Chart Data",
            "Evolution Data",
            "Performance Table",
        ]:
            workbook.create_sheet(sheet_name)

    missing_sheets = required_sheets - set(workbook.sheetnames)
    if missing_sheets:
        raise ValueError(
            "Required worksheet(s) missing from performance export template: "
            + ", ".join(sorted(missing_sheets))
            + f". Template: {template_path}"
        )

    config_sheet = workbook["Template Config"]
    config_sheet["B2"] = fund_name
    config_sheet["B3"] = benchmark_name or "—"
    config_sheet["B4"] = (
        pd.Timestamp(as_of_date).strftime("%d/%m/%Y")
        if as_of_date is not None
        else None
    )
    config_sheet["B5"] = (
        pd.Timestamp(since_date).strftime("%d/%m/%Y")
        if since_date is not None
        else None
    )
    config_sheet["B6"] = currency

    datasets = {
        "Annual Chart Data": annual,
        "Evolution Data": data,
        "Performance Table": periods,
    }

    for sheet_name, dataframe in datasets.items():
        worksheet = workbook[sheet_name]
        dataframe = dataframe.copy()

        for row in worksheet.iter_rows(
            min_row=2,
            max_row=worksheet.max_row,
        ):
            for cell in row:
                cell.value = None

        for column_index, column_name in enumerate(
            dataframe.columns,
            start=1,
        ):
            worksheet.cell(1, column_index, column_name)

        for row_index, values in enumerate(
            dataframe.itertuples(index=False, name=None),
            start=2,
        ):
            for column_index, value in enumerate(values, start=1):
                if isinstance(value, pd.Timestamp):
                    value = value.to_pydatetime()
                elif isinstance(value, np.generic):
                    value = value.item()
                elif pd.isna(value):
                    value = None
                worksheet.cell(row_index, column_index, value)

        # Redimensionne la table Excel sur la plage réellement écrite.
        # La référence de la table et celle de son filtre doivent rester
        # identiques, sinon Excel répare automatiquement la partie OOXML.
        table_end_row = max(len(dataframe) + 1, 2)
        table_end_column = max(len(dataframe.columns), 1)
        table_end_letter = openpyxl.utils.get_column_letter(
            table_end_column
        )
        table_reference = (
            f"A1:{table_end_letter}{table_end_row}"
        )

        for excel_table in worksheet.tables.values():
            excel_table.ref = table_reference

            if excel_table.autoFilter is not None:
                excel_table.autoFilter.ref = table_reference

        # L'export ne doit appliquer aucune couleur conditionnelle aux
        # performances positives ou négatives.
        worksheet.conditional_formatting._cf_rules.clear()

        if sheet_name == "Performance Table":
            blue_font = openpyxl.styles.Font(
                name="Aptos",
                size=10,
                color="002060",
            )
            for row_index in range(2, len(dataframe) + 2):
                for column_index in range(2, len(dataframe.columns) + 1):
                    cell = worksheet.cell(row_index, column_index)
                    cell.font = blue_font
                    cell.number_format = "0.00%;-0.00%;-"

    overview_sheet = workbook["Overview"]
    annual_sheet = workbook["Annual Chart Data"]
    evolution_sheet = workbook["Evolution Data"]

    if money_market:
        # En mode Money Market, conserver uniquement l'histogramme dans
        # l'overview Excel et supprimer le graphique Base 100.
        overview_sheet._charts = [
            chart
            for chart in overview_sheet._charts
            if "bar" in type(chart).__name__.casefold()
        ]

    annual_end_row = max(len(annual) + 1, 2)
    evolution_end_row = max(len(data) + 1, 2)

    # Format d'affichage demandé pour la feuille Evolution Data :
    # A = date courte, B/C = niveaux Base 100 à 2 décimales,
    # D = rendement excédentaire cumulé à 1 décimale.
    for row_index in range(2, evolution_end_row + 1):
        evolution_sheet.cell(
            row=row_index,
            column=1,
        ).number_format = "dd/mm/yyyy"

        for column_index in (2, 3):
            evolution_sheet.cell(
                row=row_index,
                column=column_index,
            ).number_format = "0.00"

        evolution_sheet.cell(
            row=row_index,
            column=4,
        ).number_format = "0.0%"

    annual_categories = (
        "'Annual Chart Data'!$A$2:"
        f"$A${annual_end_row}"
    )
    annual_portfolio = (
        "'Annual Chart Data'!$B$2:"
        f"$B${annual_end_row}"
    )
    annual_benchmark = (
        "'Annual Chart Data'!$C$2:"
        f"$C${annual_end_row}"
    )

    evolution_categories = (
        "'Evolution Data'!$A$2:"
        f"$A${evolution_end_row}"
    )
    evolution_portfolio = (
        "'Evolution Data'!$B$2:"
        f"$B${evolution_end_row}"
    )
    evolution_benchmark = (
        "'Evolution Data'!$C$2:"
        f"$C${evolution_end_row}"
    )
    evolution_excess = (
        "'Evolution Data'!$D$2:"
        f"$D${evolution_end_row}"
    )

    def _chart_tree(chart: Any) -> list[Any]:
        """Retourne les composants d'un graphique combiné sans récursion."""
        charts: list[Any] = []
        pending = [chart]
        seen_chart_ids: set[int] = set()

        while pending:
            current_chart = pending.pop()
            current_chart_id = id(current_chart)

            if current_chart_id in seen_chart_ids:
                continue

            seen_chart_ids.add(current_chart_id)
            charts.append(current_chart)

            for child_chart in list(
                getattr(current_chart, "_charts", [])
                or []
            ):
                if id(child_chart) not in seen_chart_ids:
                    pending.append(child_chart)

        return charts

    def _series_value_reference(chart_series: Any) -> Any:
        y_values = getattr(chart_series, "yVal", None)
        values = getattr(chart_series, "val", None)

        if (
            y_values is not None
            and getattr(y_values, "numRef", None) is not None
        ):
            return y_values.numRef

        if (
            values is not None
            and getattr(values, "numRef", None) is not None
        ):
            return values.numRef

        return None

    def _series_category_reference(chart_series: Any) -> Any:
        x_values = getattr(chart_series, "xVal", None)
        categories = getattr(chart_series, "cat", None)

        if (
            x_values is not None
            and getattr(x_values, "numRef", None) is not None
        ):
            return x_values.numRef

        if (
            categories is not None
            and getattr(categories, "numRef", None) is not None
        ):
            return categories.numRef

        return None

    def _set_series_title(
        chart_series: Any,
        sheet_name: str,
        column_letter: str,
    ) -> None:
        title = getattr(chart_series, "tx", None)
        string_reference = getattr(
            title,
            "strRef",
            None,
        )

        if string_reference is not None:
            string_reference.f = (
                f"'{sheet_name}'!${column_letter}$1"
            )

    # Les graphiques du modèle ne sont jamais modifiés par openpyxl.
    # Leurs séries, types et axes, notamment l'axe secondaire de l'Excess
    # Return dans Chart 1, sont conservés tels qu'ils ont été définis dans
    # le modèle. Seules les valeurs des feuilles sources sont remplacées.
    for root_chart in []:
        chart_components = _chart_tree(root_chart)

        all_series = [
            chart_series
            for chart_component in chart_components
            for chart_series in list(
                getattr(chart_component, "series", [])
            )
        ]

        formulas = [
            str(getattr(reference, "f", "") or "")
            for reference in (
                _series_value_reference(chart_series)
                for chart_series in all_series
            )
            if reference is not None
        ]

        is_annual_chart = any(
            "Annual Chart Data" in formula
            for formula in formulas
        ) or "bar" in type(root_chart).__name__.casefold()

        if is_annual_chart:
            annual_series_index = 0

            for chart_component in chart_components:
                component_series = list(
                    getattr(chart_component, "series", [])
                )

                for chart_series in component_series:
                    reference = _series_value_reference(chart_series)

                    if reference is None:
                        continue

                    if annual_series_index == 0:
                        reference.f = annual_portfolio
                        _set_series_title(
                            chart_series,
                            "Annual Chart Data",
                            "B",
                        )
                    else:
                        reference.f = annual_benchmark
                        _set_series_title(
                            chart_series,
                            "Annual Chart Data",
                            "C",
                        )

                    category_reference = _series_category_reference(
                        chart_series
                    )

                    if category_reference is not None:
                        category_reference.f = annual_categories

                    annual_series_index += 1

            continue

        # Le graphique Evolution (Chart 1) est volontairement conservé
        # exactement comme dans le modèle Excel. Les valeurs sont uniquement
        # remplacées dans la table de la feuille Evolution Data ; les séries,
        # axes, couleurs, types et plages du graphique ne sont jamais modifiés.

    # Demande à Excel de recalculer les formules et les caches de graphiques
    # dès l'ouverture, sans validation manuelle des cellules.
    workbook.calculation.calcMode = "auto"
    workbook.calculation.fullCalcOnLoad = True
    workbook.calculation.forceFullCalc = True

    generated_buffer = io.BytesIO()
    workbook.save(generated_buffer)
    generated_buffer.seek(0)

    if not template_path.is_file() or money_market:
        return generated_buffer.getvalue()

    # Le package final repart du modèle original complet. Cela conserve comme
    # un ensemble cohérent les drawings, graphiques, relations et Content Types.
    # Seuls les XML des feuilles, tables et styles produits par openpyxl sont
    # injectés ; aucun drawing n'est mélangé entre deux packages OOXML.
    generated_parts: dict[str, bytes] = {}
    template_parts: dict[str, bytes] = {}

    with zipfile.ZipFile(
        generated_buffer,
        mode="r",
    ) as generated_archive:
        for archive_name in generated_archive.namelist():
            generated_parts[archive_name] = generated_archive.read(
                archive_name
            )

    with zipfile.ZipFile(
        template_path,
        mode="r",
    ) as template_archive:
        for archive_name in template_archive.namelist():
            template_parts[archive_name] = template_archive.read(
                archive_name
            )

    updated_sheet_parts = {
        workbook[sheet_name].path.lstrip("/")
        for sheet_name in required_sheets
    }

    parts_to_replace = {
        *updated_sheet_parts,
        "xl/styles.xml",
    }

    # Les tables sauvegardées par openpyxl contiennent désormais exactement
    # les plages de données écrites et des autoFilter cohérents.
    for sheet_name in required_sheets:
        worksheet = workbook[sheet_name]

        for excel_table in worksheet.tables.values():
            table_path = excel_table.path.lstrip("/")
            parts_to_replace.add(table_path)

    for archive_name in parts_to_replace:
        if archive_name in generated_parts:
            template_parts[archive_name] = generated_parts[archive_name]

    # Actualise uniquement les formules de séries dans les graphiques du
    # modèle. Les drawings, ancres, types de graphiques et axes restent intacts.
    for archive_name, archive_data in list(template_parts.items()):
        if not archive_name.startswith("xl/charts/"):
            continue

        try:
            chart_xml = archive_data.decode("utf-8")
        except UnicodeDecodeError:
            continue

        chart_xml = re.sub(
            r"((?:'Annual Chart Data'|Annual Chart Data)!\$[A-Z]+\$2:\$[A-Z]+\$)\d+",
            rf"\g<1>{annual_end_row}",
            chart_xml,
        )
        chart_xml = re.sub(
            r"((?:'Evolution Data'|Evolution Data)!\$[A-Z]+\$2:\$[A-Z]+\$)\d+",
            rf"\g<1>{evolution_end_row}",
            chart_xml,
        )

        template_parts[archive_name] = chart_xml.encode("utf-8")

    # Conserve workbook.xml du modèle et active seulement le recalcul complet.
    workbook_xml_name = "xl/workbook.xml"

    if workbook_xml_name in template_parts:
        workbook_xml = template_parts[workbook_xml_name].decode("utf-8")

        if re.search(r"<calcPr\b", workbook_xml):
            workbook_xml = re.sub(
                r"<calcPr\b[^>]*/>",
                (
                    '<calcPr calcMode="auto" '
                    'fullCalcOnLoad="1" forceFullCalc="1"/>'
                ),
                workbook_xml,
                count=1,
            )
        else:
            workbook_xml = workbook_xml.replace(
                "</workbook>",
                (
                    '<calcPr calcMode="auto" '
                    'fullCalcOnLoad="1" forceFullCalc="1"/>'
                    "</workbook>"
                ),
            )

        template_parts[workbook_xml_name] = workbook_xml.encode("utf-8")

    output_buffer = io.BytesIO()

    with zipfile.ZipFile(
        output_buffer,
        mode="w",
        compression=zipfile.ZIP_DEFLATED,
    ) as output_archive:
        for archive_name, archive_data in template_parts.items():
            output_archive.writestr(
                archive_name,
                archive_data,
            )

    output_buffer.seek(0)
    return output_buffer.getvalue()

    """
    buffer = io.BytesIO()

    overview = pd.DataFrame({
        "Section": [
            "Performance slide",
            "Annual chart",
            "Base 100 evolution",
            "Performance table",
        ],
        "Description": [
            "Presentation-ready overview generated from the Performance API.",
            "Annual gross, net and benchmark performance.",
            "Portfolio Base 100, benchmark and light-blue excess-return area.",
            "Portfolio net, Portfolio gross, Benchmark and excess returns.",
        ],
    })

    with pd.ExcelWriter(buffer, engine="openpyxl") as writer:
        overview.to_excel(writer, sheet_name="Overview", index=False, startrow=1)
        annual.to_excel(writer, sheet_name="Annual Chart Data", index=False)
        data.to_excel(writer, sheet_name="Evolution Data", index=False)
        periods.to_excel(writer, sheet_name="Performance Table", index=False)

        workbook = writer.book
        overview_sheet = workbook["Overview"]
        overview_sheet["A1"] = "Performance export overview"
        overview_sheet["A1"].font = openpyxl.styles.Font(
            name="Aptos Display",
            size=16,
            bold=True,
            color="FFFFFF",
        )
        overview_sheet["A1"].fill = openpyxl.styles.PatternFill(
            fill_type="solid",
            fgColor="004F9F",
        )
        overview_sheet.merge_cells("A1:B1")
        overview_sheet.freeze_panes = "A3"
        overview_sheet.column_dimensions["A"].width = 28
        overview_sheet.column_dimensions["B"].width = 82

        for sheet_name in [
            "Annual Chart Data",
            "Evolution Data",
            "Performance Table",
        ]:
            worksheet = workbook[sheet_name]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = worksheet.dimensions
            worksheet.sheet_view.showGridLines = False

        table_start_row = 9
        overview_sheet.cell(
            table_start_row,
            1,
            "Performance summary",
        )
        overview_sheet.cell(
            table_start_row,
            1,
        ).font = openpyxl.styles.Font(
            name="Aptos Display",
            size=13,
            bold=True,
            color="003B69",
        )

        overview_table = periods.copy()
        if not overview_table.empty:
            for column_index, column_name in enumerate(
                overview_table.columns,
                start=1,
            ):
                overview_sheet.cell(
                    table_start_row + 1,
                    column_index,
                    column_name,
                )

            for row_index, values in enumerate(
                overview_table.itertuples(index=False, name=None),
                start=table_start_row + 2,
            ):
                for column_index, value in enumerate(values, start=1):
                    cell = overview_sheet.cell(
                        row_index,
                        column_index,
                        value,
                    )
                    if isinstance(value, (float, np.floating)) and pd.notna(value):
                        cell.number_format = "0.00%;[Red]-0.00%;-"

            header_fill = openpyxl.styles.PatternFill(
                fill_type="solid",
                fgColor="007FAE",
            )
            thin_border = openpyxl.styles.Border(
                left=openpyxl.styles.Side(style="thin", color="D9EAF4"),
                right=openpyxl.styles.Side(style="thin", color="D9EAF4"),
                top=openpyxl.styles.Side(style="thin", color="D9EAF4"),
                bottom=openpyxl.styles.Side(style="thin", color="D9EAF4"),
            )

            for cell in overview_sheet[table_start_row + 1]:
                if cell.column <= len(overview_table.columns):
                    cell.font = openpyxl.styles.Font(
                        name="Aptos",
                        size=10,
                        bold=True,
                        color="FFFFFF",
                    )
                    cell.fill = header_fill
                    cell.border = thin_border
                    cell.alignment = openpyxl.styles.Alignment(
                        horizontal="center",
                        vertical="center",
                    )

            for row_index in range(
                table_start_row + 2,
                table_start_row + 2 + len(overview_table),
            ):
                for column_index in range(
                    1,
                    len(overview_table.columns) + 1,
                ):
                    cell = overview_sheet.cell(
                        row_index,
                        column_index,
                    )
                    cell.fill = openpyxl.styles.PatternFill(
                        fill_type="solid",
                        fgColor=("F5FAFD" if row_index % 2 == 0 else "FFFFFF"),
                    )
                    cell.font = openpyxl.styles.Font(
                        name="Aptos",
                        size=10,
                        color="002060",
                    )
                    cell.border = thin_border
                    cell.alignment = openpyxl.styles.Alignment(
                        horizontal="left" if column_index == 1 else "center",
                        vertical="center",
                    )

            overview_sheet.auto_filter.ref = (
                f"A{table_start_row + 1}:"
                f"{openpyxl.utils.get_column_letter(len(overview_table.columns))}"
                f"{table_start_row + 1 + len(overview_table)}"
            )

        # Excel-native annual chart with the same white background, colors,
        # grouped bars, scale and compact dimensions as the displayed chart.
        if not annual.empty and "Year" in annual.columns:
            annual_sheet = workbook["Annual Chart Data"]
            chart = openpyxl.chart.BarChart()
            chart.type = "col"
            chart.grouping = "clustered"
            chart.overlap = 0
            chart.style = 10
            chart.title = "Annual performance"
            chart.y_axis.title = "Performance"
            chart.x_axis.title = "Year"
            chart.height = 7.0
            chart.width = 11.0
            chart.legend.position = "b"
            chart.gapWidth = 55
            chart.varyColors = False

            series_columns = [
                index
                for index, column in enumerate(annual.columns, start=1)
                if column != "Year"
            ]

            if series_columns:
                data_ref = openpyxl.chart.Reference(
                    annual_sheet,
                    min_col=min(series_columns),
                    max_col=max(series_columns),
                    min_row=1,
                    max_row=annual_sheet.max_row,
                )
                categories = openpyxl.chart.Reference(
                    annual_sheet,
                    min_col=1,
                    min_row=2,
                    max_row=annual_sheet.max_row,
                )
                chart.add_data(data_ref, titles_from_data=True)
                chart.set_categories(categories)

                for series, color in zip(
                    chart.series,
                    ["003C64", "38B2B6"],
                ):
                    series.graphicalProperties.solidFill = color
                    series.graphicalProperties.line.solidFill = color

                overview_sheet.add_chart(chart, "D2")

        # Excel-native line chart using exactly the displayed series and colors.
        if not data.empty and "clientDate" in data.columns:
            evolution_sheet = workbook["Evolution Data"]
            line_chart = openpyxl.chart.LineChart()
            line_chart.style = 13
            line_chart.title = "Performance evolution — Base 100"
            line_chart.y_axis.title = "Base 100"
            line_chart.x_axis.title = "Date"
            line_chart.height = 7.0
            line_chart.width = 11.0
            line_chart.legend.position = "b"

            chart_columns = [
                column
                for column in [
                    "netBase100",
                    "grossBase100",
                    "benchmarkValue",
                ]
                if column in data.columns
            ]

            if chart_columns:
                column_indexes = [
                    list(data.columns).index(column) + 1
                    for column in chart_columns
                ]
                for column_index in column_indexes:
                    line_chart.add_data(
                        openpyxl.chart.Reference(
                            evolution_sheet,
                            min_col=column_index,
                            max_col=column_index,
                            min_row=1,
                            max_row=evolution_sheet.max_row,
                        ),
                        titles_from_data=True,
                    )
                line_chart.set_categories(
                    openpyxl.chart.Reference(
                        evolution_sheet,
                        min_col=1,
                        min_row=2,
                        max_row=evolution_sheet.max_row,
                    )
                )

                for series, color in zip(
                    line_chart.series,
                    ["003C64", "38B2B6", "9BC4E8"],
                ):
                    series.graphicalProperties.line.solidFill = color
                    series.graphicalProperties.line.width = 28575

                overview_sheet.add_chart(line_chart, "D20")

        for worksheet in workbook.worksheets:
            worksheet.sheet_view.showGridLines = False
            if worksheet.title != "Overview":
                worksheet.freeze_panes = "A2"
                worksheet.auto_filter.ref = worksheet.dimensions

            for column_index, column_cells in enumerate(
                worksheet.iter_cols(),
                start=1,
            ):
                width = max(
                    len(str(cell.value)) if cell.value is not None else 0
                    for cell in column_cells
                )
                column_letter = openpyxl.utils.get_column_letter(
                    column_index
                )
                worksheet.column_dimensions[column_letter].width = min(
                    max(width + 2, 12),
                    48,
                )

            for cell in worksheet[1]:
                cell.font = openpyxl.styles.Font(
                    name="Aptos",
                    size=10,
                    bold=True,
                    color="FFFFFF",
                )
                cell.fill = openpyxl.styles.PatternFill(
                    fill_type="solid",
                    fgColor="004F9F",
                )
                cell.alignment = openpyxl.styles.Alignment(
                    horizontal="center",
                )

    """


def _reset_ppt_periods_when_money_market_disabled() -> None:
    if not st.session_state.get(
        "ppt_export_money_market_native",
        False,
    ):
        st.session_state[
            "ppt_export_periods_native"
        ] = [
            "YTD",
            "1Y",
            "3Y",
            "3Y annualized",
            "5Y",
            "5Y annualized",
            "Since",
        ]


def _request_ppt_performance_generation() -> None:
    """Déclenche la génération après synchronisation du payload HTML."""
    st.session_state["ppt_export_generation_requested"] = True


@st.fragment
def _render_ppt_performance_export(
    all_options: list[str],
    visible_labels: list[str],
) -> None:
    st.markdown(
        """
<style>
.ppt-export-hero {
  margin: 0.3rem 0 1rem;
  padding: 1.2rem 1.35rem;
  border: 1px solid rgba(56,194,255,0.40);
  border-radius: 22px;
  background:
    radial-gradient(circle at 8% 0%, rgba(0,160,227,0.20), transparent 30%),
    linear-gradient(145deg, rgba(18,31,52,0.96), rgba(7,14,28,0.96));
  box-shadow: 0 18px 48px rgba(0,0,0,0.28), inset 0 1px 0 rgba(255,255,255,0.06);
}
.ppt-export-hero-title {
  color: #F4FAFF;
  font-size: 1.32rem;
  font-weight: 900;
  letter-spacing: -0.025em;
}
.ppt-export-hero-subtitle {
  margin-top: 0.28rem;
  color: rgba(244,250,255,0.62);
  font-size: 0.78rem;
}
.ppt-export-panel {
  margin-bottom: 0.9rem;
  padding: 1.15rem 1.2rem 1.2rem;
  border: 1px solid rgba(56,194,255,0.62);
  border-radius: 22px;
  background:
    radial-gradient(circle at 8% 0%, rgba(0,160,227,0.16), transparent 32%),
    radial-gradient(circle at 92% 100%, rgba(57,178,182,0.10), transparent 28%),
    linear-gradient(180deg, rgba(13,22,38,0.96), rgba(8,14,26,0.92));
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.10),
    0 18px 44px rgba(0,0,0,0.28),
    inset 0 1px 0 rgba(255,255,255,0.06);
  font-family: Aptos, "Segoe UI", Inter, Arial, sans-serif;
}
.ppt-export-section-title {
  color: #DDF7FF;
  font-size: 0.92rem;
  font-weight: 900;
}
.ppt-export-section-note {
  margin-top: 0.22rem;
  color: rgba(244,250,255,0.58);
  font-size: 0.74rem;
}
.ppt-export-status {
  height: 100%;
  padding: 0.8rem 0.9rem;
  border: 1px solid rgba(57,178,182,0.34);
  border-radius: 14px;
  background: rgba(57,178,182,0.08);
}
.ppt-export-status-label {
  color: rgba(244,250,255,0.54);
  font-size: 0.68rem;
  font-weight: 800;
  text-transform: uppercase;
  letter-spacing: 0.08em;
}
.ppt-export-status-value {
  margin-top: 0.26rem;
  color: #A6F5E9;
  font-size: 0.98rem;
  font-weight: 900;
}
.ppt-export-status-note {
  margin-top: 0.28rem;
  color: rgba(244,250,255,0.60);
  font-size: 0.72rem;
  line-height: 1.35;
}
.st-key-ppt_export_controls_panel label,
.st-key-ppt_export_controls_panel [data-testid="stWidgetLabel"],
.st-key-ppt_export_controls_panel p {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  font-weight: 800 !important;
}
.st-key-ppt_export_controls_panel [data-baseweb="select"] > div,
.st-key-ppt_export_controls_panel [data-testid="stDateInput"] [data-baseweb="input"],
.st-key-ppt_export_controls_panel [data-testid="stDateInput"] [data-baseweb="base-input"] {
  min-height: 48px !important;
  border: 1px solid rgba(56,194,255,0.70) !important;
  border-radius: 12px !important;
  background: #0E1422 !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.10),
    0 10px 26px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}
.st-key-ppt_export_controls_panel [data-baseweb="select"] *,
.st-key-ppt_export_controls_panel [data-testid="stDateInput"] input {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}
.st-key-ppt_export_controls_panel [data-testid="stMultiSelect"] [data-baseweb="select"] > div {
  min-height: 52px !important;
}
.st-key-ppt_export_controls_panel [data-testid="stMultiSelect"] [data-baseweb="tag"] {
  background: rgba(0,160,227,0.20) !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 999px !important;
}
.st-key-ppt_export_controls_panel [data-testid="stCheckbox"] {
  padding: 0.55rem 0.75rem !important;
  border: 1px solid rgba(56,194,255,0.30) !important;
  border-radius: 12px !important;
  background: rgba(0,160,227,0.08) !important;
}
.st-key-ppt_export_controls_panel [data-testid="stFormSubmitButton"] button {
  min-height: 50px !important;
  border: 1px solid #61D5F8 !important;
  border-radius: 13px !important;
  background: linear-gradient(135deg,#00B6ED,#004F9F) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.14),
    0 12px 28px rgba(0,160,227,0.28),
    inset 0 1px 0 rgba(255,255,255,0.14) !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
}
.st-key-ppt_export_controls_panel [data-testid="stFormSubmitButton"] button:hover {
  background: linear-gradient(135deg,#00D0FF,#006AB8) !important;
  transform: translateY(-1px) !important;
}
</style>
<div class="ppt-export-hero">
  <div class="ppt-export-hero-title">Performance slide studio</div>
  <div class="ppt-export-hero-subtitle">Build a presentation-ready one-page performance slide with the same visual language as the One Pager module.</div>
</div>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<style>
.st-key-ppt_export_fund_control label,
.st-key-ppt_export_fund_control [data-testid="stWidgetLabel"] {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  font-weight: 850 !important;
}
.st-key-ppt_export_fund_control,
.st-key-ppt_export_fund_control > div {
  width: 100% !important;
}
.st-key-ppt_export_fund_control {
  margin-bottom: -1px !important;
  padding: 1.1rem 1.2rem 0.95rem !important;
  border: 1px solid rgba(56,194,255,0.58) !important;
  border-bottom-color: rgba(56,194,255,0.24) !important;
  border-radius: 20px 20px 0 0 !important;
  background:
    radial-gradient(circle at 8% 0%, rgba(0,160,227,0.18), transparent 34%),
    linear-gradient(145deg, rgba(13,28,53,0.98), rgba(7,20,38,0.98)) !important;
  box-shadow:
    0 14px 34px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}
.st-key-ppt_export_fund_control div[data-testid="stSelectbox"] {
  padding: 0 !important;
}
.st-key-ppt_export_generate_trigger,
.st-key-ppt_export_generation_payload {
  display: none !important;
}
.st-key-ppt_export_fund_control div[data-testid="stSelectbox"] div[data-baseweb="select"],
.st-key-ppt_export_fund_control div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
.st-key-ppt_export_fund_control div[data-baseweb="select"],
.st-key-ppt_export_fund_control div[data-baseweb="select"] > div {
  min-height: 50px !important;
  width: 100% !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(56,194,255,0.72) !important;
  border-radius: 13px !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.12),
    0 10px 26px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}
.st-key-ppt_export_fund_control div[data-baseweb="select"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}
.st-key-ppt_export_fund_control div[data-baseweb="select"]:hover > div {
  border-color: #61D5F8 !important;
  box-shadow:
    0 0 0 3px rgba(0,160,227,0.14),
    0 12px 30px rgba(0,0,0,0.28),
    0 0 18px rgba(0,160,227,0.12) !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    with st.container(key="ppt_export_fund_control"):
        st.markdown(
            """
<div class="ppt-export-section-title">Configuration &amp; fund search</div>
<div class="ppt-export-section-note">Search for a fund by name or Decalog code, then configure all slide parameters in the connected panel below.</div>
""",
            unsafe_allow_html=True,
        )
        ppt_fund_options = [
            EMPTY_FUND_LABEL,
            *visible_labels,
        ]

        try:
            requested_fund_label = st.query_params.get(
                "ppt_export_fund",
                "",
            )
            if isinstance(requested_fund_label, list):
                requested_fund_label = (
                    requested_fund_label[0]
                    if requested_fund_label
                    else ""
                )
            requested_fund_label = str(requested_fund_label)
        except Exception:
            requested_fund_label = ""

        if (
            requested_fund_label in visible_labels
            and st.query_params.get("ppt_export_action") == "generate"
        ):
            st.session_state[
                "ppt_export_fund_label"
            ] = requested_fund_label

        current_ppt_fund = st.session_state.get(
            "ppt_export_fund_label",
            EMPTY_FUND_LABEL,
        )

        if current_ppt_fund not in ppt_fund_options:
            st.session_state[
                "ppt_export_fund_label"
            ] = EMPTY_FUND_LABEL

        selected_label = st.selectbox(
            "Fund",
            options=ppt_fund_options,
            key="ppt_export_fund_label",
            help="Search by fund name or Decalog code.",
        )

    selected_option = _technical_option_from_label(selected_label)
    parsed = _parse_option(selected_option)

    if parsed is None:
        st.info("Select a fund to configure the export.")
        return

    default_end = pd.Timestamp(
        st.session_state.get(
            "ppt_export_end_preview",
            _last_business_day().date(),
        )
    ).date()
    end_date = default_end

    default_since = (
        pd.Timestamp(default_end) - pd.DateOffset(years=5)
    ).date()

    def _ppt_query_value(key: str, default: str = "") -> str:
        try:
            value = st.query_params.get(key, default)
            if isinstance(value, list):
                return str(value[0]) if value else default
            return str(value)
        except Exception:
            return default

    query_end = _ppt_query_value(
        "ppt_export_end",
        str(default_end),
    )
    query_since = _ppt_query_value(
        "ppt_export_since",
        str(default_since),
    )
    query_annual = _ppt_query_value(
        "ppt_export_annual",
        "5Y",
    )
    query_base100 = _ppt_query_value(
        "ppt_export_base100",
        "5Y",
    )
    try:
        periods_parameter_present = (
            "ppt_export_periods" in st.query_params
        )
    except Exception:
        periods_parameter_present = False

    query_periods = _ppt_query_value(
        "ppt_export_periods",
        "YTD|||1Y|||3Y|||3Y annualized|||5Y|||5Y annualized|||Since",
    )
    query_since_annualized = _ppt_query_value(
        "ppt_export_since_annualized",
        "0",
    )

    ppt_calendar_year_options = _ppt_calendar_year_options()
    ppt_period_options = [
        *PPT_PERIOD_OPTIONS,
        *ppt_calendar_year_options,
    ]

    try:
        end_date_preview = pd.Timestamp(query_end).date()
    except Exception:
        end_date_preview = default_end

    end_date = end_date_preview

    try:
        since_date = pd.Timestamp(query_since).date()
    except Exception:
        since_date = default_since

    annual_period = query_annual if query_annual in {"1Y", "3Y", "5Y", "10Y", "MAX"} else "5Y"
    base100_period = query_base100 if query_base100 in {"1Y", "3Y", "5Y", "10Y", "MAX", "Custom"} else "5Y"
    selected_periods = [
        period
        for period in query_periods.split("|||")
        if period in ppt_period_options
    ]
    if not selected_periods and not periods_parameter_present:
        selected_periods = [
            "YTD",
            "1Y",
            "3Y",
            "3Y annualized",
            "5Y",
            "5Y annualized",
            "Since",
        ]
    since_annualized = query_since_annualized == "1"

    period_choices = ["1Y", "3Y", "5Y", "10Y", "MAX", "Custom"]

    money_market_mode = st.checkbox(
        "Money Market",
        value=False,
        key="ppt_export_money_market_native",
        help=(
            "Preselect 1 Week, MTD, 4 Weeks, 3M, 6M, 12M and YTD; "
            "generate a period histogram and omit the Base 100 chart."
        ),
        on_change=_reset_ppt_periods_when_money_market_disabled,
    )

    default_ppt_periods = [
        "YTD",
        "1Y",
        "3Y",
        "3Y annualized",
        "5Y",
        "5Y annualized",
        "Since",
    ]

    previous_money_market_mode = st.session_state.get(
        "ppt_export_previous_money_market_mode",
        False,
    )

    if money_market_mode:
        selected_periods = list(MONEY_MARKET_PERIODS)
        st.session_state["ppt_export_periods_native"] = list(
            MONEY_MARKET_PERIODS
        )
    elif previous_money_market_mode:
        selected_periods = list(default_ppt_periods)
        st.session_state["ppt_export_periods_native"] = list(
            default_ppt_periods
        )

    st.session_state["ppt_export_previous_money_market_mode"] = (
        money_market_mode
    )

    with st.form(
        "ppt_export_parameters_form",
        clear_on_submit=False,
        border=True,
    ):
        st.markdown(
            "<div class='ppt-export-section-title'>Slide parameters</div>",
            unsafe_allow_html=True,
        )

        date_column, annual_column, base100_column = st.columns(3)

        with date_column:
            selected_end_date = st.date_input(
                "As-of date",
                value=end_date_preview,
                min_value=pd.Timestamp("1990-01-01").date(),
                max_value=default_end,
                key="ppt_export_end_native",
            )

        with annual_column:
            selected_annual_period = st.selectbox(
                "Annual performance",
                options=period_choices,
                index=period_choices.index(annual_period),
                key="ppt_export_annual_native",
            )

        with base100_column:
            selected_base100_period = st.selectbox(
                "Base 100",
                options=period_choices,
                index=period_choices.index(base100_period),
                key="ppt_export_base100_native",
            )

        custom_base100_start_date = st.session_state.get(
            "ppt_export_base100_custom_start",
            (pd.Timestamp(end_date_preview) - pd.DateOffset(years=5)).date(),
        )
        custom_base100_end_date = st.session_state.get(
            "ppt_export_base100_custom_end",
            end_date_preview,
        )

        if selected_base100_period == "Custom":
            custom_start_column, custom_end_column = st.columns(2)

            with custom_start_column:
                custom_base100_start_date = st.date_input(
                    "Base 100 start date",
                    value=custom_base100_start_date,
                    min_value=pd.Timestamp("1990-01-01").date(),
                    max_value=end_date_preview,
                    key="ppt_export_base100_custom_start",
                )

            with custom_end_column:
                custom_base100_end_date = st.date_input(
                    "Base 100 end date",
                    value=custom_base100_end_date,
                    min_value=pd.Timestamp("1990-01-01").date(),
                    max_value=end_date_preview,
                    key="ppt_export_base100_custom_end",
                )

        selected_table_periods = st.multiselect(
            "Performance table periods",
            options=ppt_period_options,
            default=selected_periods,
            key="ppt_export_periods_native",
        )

        since_column, annualized_column = st.columns(2)

        with since_column:
            selected_since_date = st.date_input(
                "Since date",
                value=since_date,
                min_value=pd.Timestamp("1990-01-01").date(),
                key="ppt_export_since_native",
            )

        with annualized_column:
            selected_since_annualized = st.checkbox(
                "Annualize Since",
                value=since_annualized,
                key="ppt_export_since_annualized_native",
            )

        submitted = st.form_submit_button(
            "Generate slide",
            type="primary",
            use_container_width=True,
        )

    end_date_preview = pd.Timestamp(selected_end_date).date()
    end_date = end_date_preview
    since_date = pd.Timestamp(selected_since_date).date()
    annual_period = selected_annual_period
    base100_period = selected_base100_period
    selected_periods = (
        list(MONEY_MARKET_PERIODS)
        if money_market_mode
        else (
            list(default_ppt_periods)
            if st.session_state.get(
                "ppt_export_previous_money_market_mode",
                False,
            ) is False
            and selected_table_periods == list(MONEY_MARKET_PERIODS)
            and not money_market_mode
            else list(selected_table_periods)
        )
    )
    since_annualized = bool(selected_since_annualized)

    if submitted and since_date > end_date:
        st.error("Since date must be earlier than or equal to As-of date.")
        return

    period_options_json = json.dumps(PPT_PERIOD_OPTIONS)
    selected_periods_json = json.dumps(selected_periods)
    selected_fund_label_json = json.dumps(selected_label)
    min_date_text = "1990-01-01"
    end_date_text = end_date_preview.isoformat()
    since_date_text = since_date.isoformat()

    # Legacy HTML controls are retained in source for compatibility but are
    # no longer rendered. Native Streamlit form controls above provide a
    # reliable fragment rerun, parameter binding and loader lifecycle.
    if False:
        components.html(
            f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; }}
html, body {{ margin:0; padding:0; background:transparent; font-family:Inter,Segoe UI,Arial,sans-serif; color:#F4FAFF; }}
.ppt-html-panel {{ padding:18px; border:1px solid rgba(56,194,255,.58); border-top-color:rgba(56,194,255,.24); border-radius:0 0 20px 20px; background:radial-gradient(circle at 92% 100%,rgba(57,178,182,.11),transparent 30%),linear-gradient(145deg,#0D1C35,#071426); box-shadow:0 18px 42px rgba(0,0,0,.28), inset 0 1px 0 rgba(255,255,255,.05); }}
.ppt-html-title {{ display:flex; align-items:center; gap:10px; margin-bottom:16px; color:#F4FAFF; font-size:17px; font-weight:900; }}
.ppt-html-title-icon {{ color:#38C2FF; font-size:22px; }}
.ppt-html-label {{ display:block; margin:0 0 7px; color:#F4FAFF; font-size:13px; font-weight:800; }}
.ppt-html-input {{ width:100%; min-height:40px; padding:0 11px; border:1px solid rgba(56,194,255,.62); border-radius:8px; background:#0B1A31; color:#F4FAFF; font:600 13px Inter,Segoe UI,Arial,sans-serif; outline:none; }}
.ppt-html-input:focus {{ border-color:#61D5F8; box-shadow:0 0 0 2px rgba(56,194,255,.15); }}
.ppt-html-date-field {{ position:relative; }}
.ppt-html-date-display {{ padding-right:42px; color-scheme:dark; cursor:text; }}
.ppt-html-date-picker {{ position:absolute; inset:0; width:100%; height:100%; opacity:0; pointer-events:none; color-scheme:dark; }}
.ppt-html-date-field::after {{ content:"▣"; position:absolute; top:50%; right:12px; z-index:1; color:#38C2FF; font-size:13px; pointer-events:none; transform:translateY(-50%); }}
.ppt-html-date-field:focus-within .ppt-html-date-display {{ border-color:#8AE8FF; box-shadow:0 0 0 3px rgba(56,194,255,.18); }}
.ppt-html-grid {{ display:grid; grid-template-columns:1fr 1fr; gap:16px; }}
.ppt-html-divider {{ height:1px; margin:17px 0; background:rgba(255,255,255,.13); }}
.ppt-html-periods {{ display:flex; flex-wrap:wrap; gap:7px; }}
.ppt-html-period {{ position:relative; }}
.ppt-html-period input {{ position:absolute; opacity:0; pointer-events:none; }}
.ppt-html-period span {{ display:inline-flex; align-items:center; min-height:34px; padding:0 11px; border:1px solid rgba(56,194,255,.48); border-radius:8px; background:rgba(8,24,46,.68); color:#F4FAFF; font-size:12px; font-weight:800; cursor:pointer; }}
.ppt-html-period input:checked + span {{ border-color:#38C2FF; background:linear-gradient(135deg,#00A0E3,#004F9F); color:#FFFFFF; box-shadow:0 0 0 1px rgba(56,194,255,.16); }}
.ppt-html-bottom {{ display:grid; grid-template-columns:1fr 1fr; gap:16px; align-items:end; }}
.ppt-html-switch-row {{ display:flex; align-items:center; gap:10px; min-height:40px; color:#F4FAFF; font-size:13px; font-weight:800; }}
.ppt-html-switch {{ position:relative; width:42px; height:24px; }}
.ppt-html-switch input {{ opacity:0; width:0; height:0; }}
.ppt-html-slider {{ position:absolute; inset:0; border-radius:99px; background:#334155; cursor:pointer; transition:.18s; }}
.ppt-html-slider:before {{ content:""; position:absolute; width:18px; height:18px; left:3px; top:3px; border-radius:50%; background:#FFFFFF; transition:.18s; }}
.ppt-html-switch input:checked + .ppt-html-slider {{ background:#18B8E8; }}
.ppt-html-switch input:checked + .ppt-html-slider:before {{ transform:translateX(18px); }}
.ppt-html-apply {{ width:100%; min-height:43px; border:1px solid #61D5F8; border-radius:9px; background:linear-gradient(135deg,#00B6ED,#004F9F); color:#FFFFFF; font:900 14px Inter,Segoe UI,Arial,sans-serif; cursor:pointer; box-shadow:0 8px 22px rgba(0,160,227,.25); }}
.ppt-html-apply:hover {{ background:linear-gradient(135deg,#00D0FF,#006AB8); }}
.ppt-html-apply:disabled {{ cursor:wait; opacity:.76; }}
@media(max-width:700px) {{ .ppt-html-grid,.ppt-html-bottom {{ grid-template-columns:1fr; }} }}
</style>
</head>
<body>
<form class="ppt-html-panel" id="ppt-html-form">
  <div class="ppt-html-title"><span class="ppt-html-title-icon">☷</span>Slide parameters</div>
  <div class="ppt-html-grid">
    <div>
      <label class="ppt-html-label" for="ppt-end-display">As-of date</label>
      <div class="ppt-html-date-field" id="ppt-end-field">
        <input class="ppt-html-input ppt-html-date-display" id="ppt-end-display" type="text" inputmode="numeric" autocomplete="off" aria-label="As-of date, format jj/mm/aaaa" value="{pd.Timestamp(end_date_preview):%d/%m/%Y}">
        <input class="ppt-html-date-picker" id="ppt-end" type="date" lang="fr-FR" value="{end_date_text}" min="{min_date_text}" max="{end_date_text}" aria-label="Select as-of date">
      </div>
    </div>
    <div>
      <label class="ppt-html-label" for="ppt-annual">Annual performance</label>
      <select class="ppt-html-input" id="ppt-annual"><option>1Y</option><option>3Y</option><option selected>5Y</option><option>10Y</option><option>MAX</option></select>
    </div>
  </div>
  <div style="margin-top:13px;">
    <label class="ppt-html-label" for="ppt-base100">Base 100</label>
    <select class="ppt-html-input" id="ppt-base100"><option>1Y</option><option>3Y</option><option selected>5Y</option><option>10Y</option><option>MAX</option></select>
  </div>
  <div class="ppt-html-divider"></div>
  <label class="ppt-html-label">Performance table periods</label>
  <div class="ppt-html-periods" id="ppt-periods"></div>
  <div class="ppt-html-divider"></div>
  <div class="ppt-html-bottom">
    <div>
      <label class="ppt-html-label" for="ppt-since-display">Since date</label>
      <div class="ppt-html-date-field" id="ppt-since-field">
        <input class="ppt-html-input ppt-html-date-display" id="ppt-since-display" type="text" inputmode="numeric" autocomplete="off" aria-label="Since date, format jj/mm/aaaa" value="{pd.Timestamp(since_date):%d/%m/%Y}">
        <input class="ppt-html-date-picker" id="ppt-since" type="date" lang="fr-FR" value="{since_date_text}" min="{min_date_text}" max="{end_date_text}" aria-label="Select since date">
      </div>
    </div>
    <div>
      <label class="ppt-html-label">Annualise since</label>
      <label class="ppt-html-switch-row"><span class="ppt-html-switch"><input id="ppt-since-annualized" type="checkbox"><span class="ppt-html-slider"></span></span>Annualize Since</label>
    </div>
  </div>
  <div style="margin-top:17px;"><button class="ppt-html-apply" id="ppt-generate-button" type="submit">▣&nbsp;&nbsp;Generate slide</button></div>
</form>
<script>
(function() {{
  const periods = {period_options_json};
  const selected = {selected_periods_json};
  const holder = document.getElementById("ppt-periods");
  periods.forEach(function(period) {{
    const label = document.createElement("label");
    label.className = "ppt-html-period";
    label.innerHTML = '<input type="checkbox" value="' + period + '"' + (selected.indexOf(period) >= 0 ? ' checked' : '') + '><span>✓&nbsp; ' + period + '</span>';
    holder.appendChild(label);
  }});
  document.getElementById("ppt-annual").value = "{annual_period}";
  document.getElementById("ppt-base100").value = "{base100_period}";
  document.getElementById("ppt-since-annualized").checked = {str(since_annualized).lower()};

  function syncDateDisplay(dateId, displayId, fieldId) {{
    const picker = document.getElementById(dateId);
    const display = document.getElementById(displayId);
    const field = document.getElementById(fieldId);

    function refresh() {{
      if (!picker.value) {{
        display.value = "";
        return;
      }}

      const parts = picker.value.split("-");
      display.value = parts.length === 3
        ? parts[2] + "/" + parts[1] + "/" + parts[0]
        : picker.value;
    }}

    function openPicker() {{
      if (typeof picker.showPicker === "function") {{
        picker.showPicker();
      }} else {{
        picker.focus();
        picker.click();
      }}
    }}

    function syncTypedDate() {{
      const match = display.value.trim().match(
        /^(\\d{{1,2}})\\/(\\d{{1,2}})\\/(\\d{{4}})$/
      );

      if (!match) {{
        return;
      }}

      const day = match[1].padStart(2, "0");
      const month = match[2].padStart(2, "0");
      const year = match[3];
      const candidate = `${{year}}-${{month}}-${{day}}`;
      const parsedDate = new Date(`${{candidate}}T00:00:00`);

      if (
        !Number.isNaN(parsedDate.getTime())
        && parsedDate.getFullYear() === Number(year)
        && parsedDate.getMonth() + 1 === Number(month)
        && parsedDate.getDate() === Number(day)
      ) {{
        picker.value = candidate;
        refresh();
      }}
    }}

    picker.addEventListener("change", refresh);
    display.addEventListener("blur", syncTypedDate);
    display.addEventListener("keydown", function(event) {{
      if (event.key === "Enter") {{
        event.preventDefault();
        syncTypedDate();
        display.blur();
      }}
    }});
    display.addEventListener("click", openPicker);
    field.addEventListener("click", function(event) {{
      if (event.target !== display) {{
        openPicker();
      }}
    }});
    refresh();
  }}

  syncDateDisplay("ppt-end", "ppt-end-display", "ppt-end-field");
  syncDateDisplay("ppt-since", "ppt-since-display", "ppt-since-field");

  document.getElementById("ppt-html-form").addEventListener("submit", function(event) {{
    event.preventDefault();
    const parentWindow = window.parent;
    const url = new URL(parentWindow.location.href);
    const selectedPeriods = Array.from(holder.querySelectorAll("input:checked")).map(function(item) {{ return item.value; }});
    const generationPayload = JSON.stringify({{
      end_date: document.getElementById("ppt-end").value,
      since_date: document.getElementById("ppt-since").value,
      annual_period: document.getElementById("ppt-annual").value,
      base100_period: document.getElementById("ppt-base100").value,
      selected_periods: selectedPeriods,
      since_annualized: document.getElementById("ppt-since-annualized").checked,
      request_id: Date.now()
    }});

    const generateButton = document.getElementById("ppt-generate-button");
    generateButton.disabled = true;
    generateButton.textContent = "Starting…";

    const payloadInput = parentWindow.document.querySelector(
      ".st-key-ppt_export_generation_payload input"
    );

    if (!payloadInput) {{
      generateButton.disabled = false;
      generateButton.innerHTML = "▣&nbsp;&nbsp;Generate slide";
      return;
    }}

    const nativeValueSetter = Object.getOwnPropertyDescriptor(
      parentWindow.HTMLInputElement.prototype,
      "value"
    ).set;

    nativeValueSetter.call(payloadInput, generationPayload);
    payloadInput.dispatchEvent(
      new parentWindow.Event("input", {{ bubbles: true }})
    );
    payloadInput.dispatchEvent(
      new parentWindow.Event("change", {{ bubbles: true }})
    );
    payloadInput.dispatchEvent(
      new parentWindow.Event("blur", {{ bubbles: true }})
    );
  }});
}})();
</script>
</body>
</html>""",
        height=520,
        scrolling=False,
    )

    try:
        st.query_params.pop("ppt_export_action", None)
    except Exception:
        pass

    chart_period = annual_period
    evolution_period = base100_period

    if selected_base100_period == "Custom":
        custom_base100_start_date = pd.Timestamp(
            custom_base100_start_date
        ).date()
        custom_base100_end_date = pd.Timestamp(
            custom_base100_end_date
        ).date()

        if custom_base100_start_date > custom_base100_end_date:
            st.error(
                "Base 100 start date must be earlier than or equal "
                "to Base 100 end date."
            )
            return

    if not submitted:
        return

    st.markdown(
        '<div id="ppt-export-loader-anchor" style="height:1px;scroll-margin-top:1rem;"></div>',
        unsafe_allow_html=True,
    )
    loader = st.empty()
    loader.markdown(
        _loader_html(
            "Creating PPT performance export…"
        ),
        unsafe_allow_html=True,
    )
    _render_scroll_to_element(
        "ppt-export-loader-anchor"
    )

    try:
        selected_period_starts = [
            _ppt_period_start(
                pd.Timestamp(end_date),
                period,
                pd.Timestamp(since_date),
            )
            for period in selected_periods
        ]

        evolution_start = (
            pd.Timestamp(custom_base100_start_date)
            if selected_base100_period == "Custom"
            else _ppt_period_start(
                pd.Timestamp(end_date),
                evolution_period,
            )
        )
        evolution_end = (
            pd.Timestamp(custom_base100_end_date)
            if selected_base100_period == "Custom"
            else pd.Timestamp(end_date)
        )

        api_start = min(
            evolution_start,
            _ppt_period_start(
                pd.Timestamp(end_date),
                chart_period,
            ),
            *selected_period_starts,
        )
        raw_records = fetch_performance_json(
            parsed.share_code,
            parsed.currency,
            pd.Timestamp(api_start).strftime("%Y-%m-%d"),
            pd.Timestamp(end_date).strftime("%Y-%m-%d"),
        )
        payload = _fund_payload(raw_records, pd.Timestamp(api_start), pd.Timestamp(end_date), show_gross=True)
        data = payload["df"].copy()
        if data.empty:
            raise ValueError("No performance data was returned for the selected fund and period.")

        available_dates = pd.to_datetime(
            data["clientDate"],
            errors="coerce",
        ).dropna()

        if available_dates.empty:
            raise ValueError(
                "No valid performance dates were returned for the selected period."
            )

        available_start = pd.Timestamp(
            available_dates.min()
        ).normalize()
        effective_since_date = max(
            pd.Timestamp(since_date).normalize(),
            available_start,
        )

        table = _ppt_performance_table(
            data,
            pd.Timestamp(end_date),
            selected_periods,
            effective_since_date,
            since_annualized,
            money_market=money_market_mode,
            share_code=parsed.share_code,
        )
        data_dates = pd.to_datetime(
            data["clientDate"],
            errors="coerce",
        )
        annual_start = _ppt_period_start(
            pd.Timestamp(end_date),
            chart_period,
        )
        annual_chart_source = data.loc[
            data_dates.between(
                annual_start,
                pd.Timestamp(end_date),
                inclusive="both",
            )
        ].copy()
        evolution_chart_source = data.loc[
            data_dates.between(
                evolution_start,
                evolution_end,
                inclusive="both",
            )
        ].copy()

        # If the API does not return observations inside a requested long
        # horizon, use the available data instead of building an empty chart.
        if annual_chart_source.empty:
            annual_chart_source = data.copy()

        if evolution_chart_source.empty:
            evolution_chart_source = data.copy()

        if money_market_mode:
            annual_figure = _ppt_money_market_chart(
                data,
                end_date=pd.Timestamp(end_date),
                fund_name=parsed.fund,
                benchmark_name=payload.get(
                    "benchmark_name",
                    "Benchmark",
                ),
                share_code=parsed.share_code,
            )
            evolution_figure = None
        else:
            annual_figure = _ppt_annual_chart(
                annual_chart_source,
                fund_name=parsed.fund,
                benchmark_name=payload.get(
                    "benchmark_name",
                    "Benchmark",
                ),
                money_market=money_market_mode,
                share_code=parsed.share_code,
            )
            evolution_figure = _ppt_evolution_chart(
                evolution_chart_source,
                fund_name=parsed.fund,
                benchmark_name=payload.get(
                    "benchmark_name",
                    "Benchmark",
                ),
            )
        annual_data = _figure_export_dataframe(annual_figure)
        if not annual_data.empty:
            annual_data = (
                annual_data
                .pivot(
                    index="X",
                    columns="Series",
                    values="Y",
                )
                .reset_index()
                .rename(columns={"X": "Year"})
            )
        portfolio_export_name = f"{parsed.fund} (net)"
        benchmark_export_name = str(
            payload.get("benchmark_name")
            or "Benchmark"
        )

        if benchmark_export_name == "—":
            benchmark_export_name = "Benchmark"

        if money_market_mode:
            evolution_data = pd.DataFrame(
                columns=[
                    "Date",
                    portfolio_export_name,
                    benchmark_export_name,
                    "Cumulative excess return",
                ]
            )
        else:
            evolution_data = evolution_chart_source[
                ["clientDate", "netBase100", "benchmarkValue"]
            ].copy()
            evolution_data[portfolio_export_name] = _rebased_100(
                evolution_data["netBase100"]
            )

            benchmark_source = pd.to_numeric(
                evolution_data["benchmarkValue"],
                errors="coerce",
            ).where(lambda values: values > 0)
            benchmark_valid = benchmark_source.notna()
            benchmark_rebased = pd.Series(
                np.nan,
                index=evolution_data.index,
                dtype=float,
            )

            if benchmark_valid.any():
                benchmark_start_position = int(
                    np.flatnonzero(benchmark_valid.to_numpy())[0]
                )
                benchmark_start_value = float(
                    benchmark_source.iloc[benchmark_start_position]
                )
                fund_at_benchmark_start = evolution_data[
                    portfolio_export_name
                ].iloc[benchmark_start_position]

                if (
                    pd.notna(fund_at_benchmark_start)
                    and benchmark_start_value > 0
                ):
                    benchmark_rebased.loc[benchmark_valid] = (
                        benchmark_source.loc[benchmark_valid]
                        / benchmark_start_value
                        * float(fund_at_benchmark_start)
                    )

            evolution_data[benchmark_export_name] = benchmark_rebased
            evolution_data["Cumulative excess return"] = (
                evolution_data[portfolio_export_name]
                / evolution_data[benchmark_export_name]
                - 1.0
            ).where(
                evolution_data[benchmark_export_name].gt(0)
                & evolution_data[portfolio_export_name].notna()
            )
            evolution_data = evolution_data[
                [
                    "clientDate",
                    portfolio_export_name,
                    benchmark_export_name,
                    "Cumulative excess return",
                ]
            ].rename(columns={"clientDate": "Date"})

        annual_data = annual_data.rename(
            columns={
                parsed.fund: portfolio_export_name,
                f"{parsed.fund} (net)": portfolio_export_name,
                "Portfolio (net)": portfolio_export_name,
                "Benchmark": benchmark_export_name,
                payload.get(
                    "benchmark_name",
                    "Benchmark",
                ): benchmark_export_name,
            }
        )
        annual_data = annual_data[
            [
                column
                for column in [
                    "Year",
                    portfolio_export_name,
                    benchmark_export_name,
                ]
                if column in annual_data.columns
            ]
        ]

        table_export = table.rename(
            columns={"Metric": "Metric"}
        )

        excel_export_bytes = _ppt_export_bytes(
            evolution_data,
            annual_data,
            table_export,
            fund_name=parsed.fund,
            benchmark_name=payload.get(
                "benchmark_name",
                "Benchmark",
            ),
            as_of_date=pd.Timestamp(end_date),
            since_date=effective_since_date,
            currency=parsed.currency,
            money_market=money_market_mode,
        )
    except Exception as exc:
        loader.empty()
        _error_card("PPT performance export failed", str(exc))
        return

    loader.empty()

    st.download_button(
        "Download PPT performance data (Excel)",
        data=excel_export_bytes,
        file_name=(
            "ppt_performance_export_"
            f"{_sanitize_key_piece(parsed.decalog)}_"
            f"{pd.Timestamp(end_date):%Y%m%d}.xlsx"
        ),
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        type="primary",
        use_container_width=True,
        key="ppt_performance_export_download",
        on_click="ignore",
    )

    table_rows = []
    for _, row in table.iterrows():
        cells = []
        for column in table.columns:
            value = row.get(column)
            if column != "Metric":
                display = _fmt_pct(value)
            else:
                display = "—" if value is None or pd.isna(value) else str(value)
            cells.append(f"<td>{html_lib.escape(display)}</td>")
        table_rows.append(f"<tr>{''.join(cells)}</tr>")

    table_headers = "".join(
        f"<th>{html_lib.escape(str(column))}</th>"
        for column in table.columns
    )

    annual_chart_html = annual_figure.to_html(
        full_html=False,
        include_plotlyjs=True,
        config={"displayModeBar": False, "displaylogo": False, "responsive": True},
        div_id="ppt-annual-chart",
    )
    evolution_chart_card_html = ""
    if evolution_figure is not None:
        evolution_chart_html = evolution_figure.to_html(
            full_html=False,
            include_plotlyjs=False,
            config={
                "displayModeBar": False,
                "displaylogo": False,
                "responsive": True,
            },
            div_id="ppt-evolution-chart",
        )
        evolution_chart_card_html = f"""
      <div class="chart-card evolution-chart-card">
        <div class="chart-card-title">Performance evolution — Base 100</div>
        {evolution_chart_html}
      </div>"""

    slide_html = f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; }}
html, body {{ margin:0; padding:0; background:transparent; font-family:Segoe UI, Inter, Arial, sans-serif; }}
.slide-shell {{ width:100%; padding:12px; background:#0B1220; }}
.slide {{ width:100%; max-width:1500px; margin:0 auto; padding:18px 22px 12px; background:#FFFFFF; color:#002060; border:2px solid #1294D1; box-shadow:0 18px 48px rgba(0,0,0,0.30); }}
.slide-title {{ padding:7px 10px; margin-bottom:14px; background:#D6EFFB; color:#003B69; font-size:26px; font-weight:900; text-align:center; text-transform:uppercase; }}
.slide-grid {{ display:grid; grid-template-columns:minmax(420px,0.92fr) minmax(620px,1.08fr); gap:18px; align-items:start; }}
.chart-card {{ min-width:0; overflow:hidden; border-top:3px solid #002060; padding-top:4px; background:#FFFFFF; }}
.annual-chart-card .plotly-graph-div {{ min-width:0 !important; }}
.evolution-chart-card .plotly-graph-div {{ min-width:0 !important; }}
.chart-card-title {{ margin-bottom:3px; color:#002060; font-size:12px; font-weight:900; text-align:left; }}
.chart-card .plotly-graph-div {{ width:100% !important; max-width:100% !important; }}
.table-title {{ margin-top:12px; padding:5px 8px; background:#D6EFFB; color:#003B69; font-size:13px; font-weight:900; text-align:center; }}
.table-wrap {{ overflow-x:auto; border-top:3px solid #002060; }}
table {{ width:100%; border-collapse:collapse; color:#002060; font-size:10px; }}
th {{ padding:5px 4px; background:#007FAE; color:#FFFFFF; border-bottom:1px solid #002060; font-weight:900; text-align:center; }}
td {{ padding:4px; border-bottom:1px solid #9BC4E8; text-align:center; white-space:nowrap; }}
tr:nth-child(even) td {{ background:#F5FAFD; }}
.slide-footnote {{ margin-top:10px; color:#475467; font-size:9px; }}
.slide-shell:fullscreen {{ padding:18px; overflow:auto; background:linear-gradient(180deg,#0B1220,#111B2D); }}
.slide-shell:fullscreen .slide {{ max-width:1700px; }}
</style>
</head>
<body>
<div class="slide-shell" id="ppt-slide-shell">
  <div class="slide" id="ppt-slide">
    <div class="slide-title">{html_lib.escape(parsed.fund)}</div>
    <div class="slide-grid" style="grid-template-columns:{'1fr' if money_market_mode else 'minmax(420px,0.92fr) minmax(620px,1.08fr)'};">
      <div class="chart-card annual-chart-card">
        <div class="chart-card-title">{'Money Market performance by period' if money_market_mode else 'Annual performance'}</div>
        {annual_chart_html}
      </div>
      {evolution_chart_card_html}
    </div>
    <div class="table-title">Performance summary as of {pd.Timestamp(end_date):%d/%m/%Y}</div>
    <div class="table-wrap">
      <table><thead><tr>{table_headers}</tr></thead><tbody>{''.join(table_rows)}</tbody></table>
    </div>
    <div class="slide-footnote">Source: Performance API · Currency: {html_lib.escape(parsed.currency)} · Share Code: {html_lib.escape(parsed.share_code)}</div>
  </div>
</div>
<script>
(function() {{
  const shell = document.getElementById("ppt-slide-shell");
  const button = document.createElement("button");
  button.textContent = "⛶";
  button.title = "Full screen";
  button.style = "position:fixed;top:10px;right:12px;z-index:20;border:1px solid #1294D1;border-radius:8px;background:#002060;color:#fff;padding:7px 11px;cursor:pointer;font-weight:800;";
  document.body.appendChild(button);
  button.addEventListener("click", async function() {{
    if (!document.fullscreenElement) await shell.requestFullscreen();
    else await document.exitFullscreen();
  }});
}})();
</script>
</body>
</html>"""

    st.markdown(
        '<div id="ppt-performance-slide-anchor" style="height:1px;scroll-margin-top:1rem;"></div>',
        unsafe_allow_html=True,
    )
    components.html(
        slide_html,
        height=900,
        scrolling=False,
    )
    _render_scroll_to_element("ppt-performance-slide-anchor")


# =============================================================================
# MAIN
# =============================================================================
def _init_session_defaults() -> None:
    default_end_ts = _last_business_day()
    default_end = default_end_ts.date()
    default_start = (
        default_end_ts - pd.DateOffset(months=12)
    ).date()

    # Cette version réinitialise une seule fois les sélections par défaut,
    # notamment le fonds du module PPT performance export.
    if st.session_state.get("_performance_ui_version") != 10:
        st.session_state["_performance_ui_version"] = 10
        st.session_state["analysis_selected_widget"] = ""
        st.session_state["analysis_selected_label"] = EMPTY_FUND_LABEL
        st.session_state["analysis_active"] = ""
        st.session_state["analysis_start"] = default_start
        st.session_state["analysis_end"] = default_end
        st.session_state["analysis_active_start"] = None
        st.session_state["analysis_active_end"] = None
        st.session_state["analysis_applied"] = False
        st.session_state["analysis_start_form"] = default_start
        st.session_state["analysis_end_form"] = default_end

        st.session_state["compare_start_form"] = default_start
        st.session_state["compare_end_form"] = default_end
        st.session_state["compare_selected_widget"] = []
        st.session_state["compare_selected_labels"] = []
        st.session_state["compare_active"] = []
        st.session_state["compare_start"] = default_start
        st.session_state["compare_end"] = default_end
        st.session_state["compare_active_start"] = None
        st.session_state["compare_active_end"] = None
        st.session_state["compare_applied"] = False
        st.session_state["compare_last_desk"] = (
            "— Select a desk —"
        )
        st.session_state["compare_desk_selector"] = (
            "— Select a desk —"
        )
        st.session_state["compare_selected_widget"] = []
        st.session_state["ppt_export_fund_label"] = EMPTY_FUND_LABEL

    st.session_state.setdefault(
        "ppt_export_fund_label",
        EMPTY_FUND_LABEL,
    )

    # Compare Funds
    st.session_state.setdefault("compare_selected_widget", [])
    st.session_state.setdefault("compare_selected_labels",[],)
    st.session_state.setdefault("compare_active", [])
    st.session_state.setdefault("compare_start", default_start)
    st.session_state.setdefault("compare_end", default_end)
    st.session_state.setdefault("compare_active_start", None)
    st.session_state.setdefault("compare_active_end", None)
    st.session_state.setdefault("compare_show_benchmark", True)
    st.session_state.setdefault(
        "compare_show_gross",
        True,
    )
    st.session_state.setdefault("compare_show_net", True)
    st.session_state.setdefault("compare_applied", False)
    st.session_state.setdefault("compare_last_desk", None)

    # Analysis
    st.session_state.setdefault("analysis_selected_widget", "")
    st.session_state.setdefault("analysis_active", "")
    st.session_state.setdefault("analysis_start", default_start)
    st.session_state.setdefault("analysis_end", default_end)
    st.session_state.setdefault("analysis_active_start", None)
    st.session_state.setdefault("analysis_active_end", None)
    st.session_state.setdefault("analysis_show_benchmark", True)
    st.session_state.setdefault("analysis_show_gross", True)
    st.session_state.setdefault("analysis_show_net", True)
    st.session_state.setdefault("analysis_applied", False)
    st.session_state.setdefault(
        "analysis_start_form",
        default_start,
    )
    st.session_state.setdefault(
        "analysis_end_form",
        default_end,
    )

    st.session_state.setdefault(
        "compare_start_form",
        default_start,
    )
    st.session_state.setdefault(
        "compare_end_form",
        default_end,
    )

def _apply_selection(prefix: str) -> None:
    """
    Fige les widgets du formulaire au moment du clic sur Apply.

    Les appels API utilisent uniquement ces valeurs actives.
    """
    if prefix == "compare":
        selected_funds = st.session_state.get(
            "compare_selected_widget",
            [],
        )

        st.session_state[
            "compare_active"
        ] = list(selected_funds)

    else:
        st.session_state[
            f"{prefix}_active"
        ] = st.session_state.get(
            f"{prefix}_selected_widget",
            "",
        )

    st.session_state[
        f"{prefix}_active_start"
    ] = st.session_state.get(
        f"{prefix}_start_form"
    )

    st.session_state[
        f"{prefix}_active_end"
    ] = st.session_state.get(
        f"{prefix}_end_form"
    )

    st.session_state[
        f"{prefix}_applied"
    ] = True

def _get_performance_catalog_and_options() -> tuple[
    pd.DataFrame,
    list[str],
    list[str],
]:
    """
    Charge le catalogue une seule fois par session Streamlit.

    Les widgets reçoivent des libellés courts au lieu des options
    techniques contenant cinq champs concaténés.
    """
    session_catalog = st.session_state.get(
        "_performance_session_catalog"
    )

    session_options = st.session_state.get(
        "_performance_session_options"
    )

    session_visible_labels = st.session_state.get(
        "_performance_visible_labels"
    )

    session_label_to_option = st.session_state.get(
        "_performance_label_to_option"
    )

    session_option_to_label = st.session_state.get(
        "_performance_option_labels"
    )

    if (
        isinstance(session_catalog, pd.DataFrame)
        and isinstance(session_options, list)
        and isinstance(session_visible_labels, list)
        and isinstance(session_label_to_option, dict)
        and isinstance(session_option_to_label, dict)
    ):
        return (
            session_catalog.copy(),
            list(session_options),
            list(session_visible_labels),
        )

    performance_catalog_path = Path(
        find_latest_performance_catalog_file(
            str(PERFORMANCE_FILES_DIR)
        )
    )

    catalog = load_performance_catalog(
        str(performance_catalog_path),
        performance_catalog_path.stat().st_mtime,
    )

    catalog_sorted = (
        catalog.sort_values(
            [
                "Fund",
                "Decalog",
                "ISIN",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    (
        technical_options,
        visible_labels,
        label_to_option,
        option_to_label,
    ) = _build_performance_options(
        catalog_sorted
    )

    st.session_state[
        "_performance_session_catalog"
    ] = catalog_sorted.copy()

    st.session_state[
        "_performance_session_options"
    ] = list(technical_options)

    st.session_state[
        "_performance_visible_labels"
    ] = list(visible_labels)

    st.session_state[
        "_performance_label_to_option"
    ] = label_to_option

    st.session_state[
        "_performance_option_labels"
    ] = option_to_label

    return (
        catalog_sorted,
        technical_options,
        visible_labels,
    )

@st.fragment
def _render_analysis_fragment(
    all_options: list[str],
    visible_labels: list[str],
) -> None:
    _render_analysis_tab(
        all_options,
        visible_labels,
    )


@st.fragment
def _render_compare_fragment(
    all_options: list[str],
    visible_labels: list[str],
) -> None:
    _render_compare_funds_tab(
        all_options,
        visible_labels,
    )

def render_performance_tab(
    *,
    theme: dict[str, str] | None = None,
    amundi_colors: dict[str, str] | None = None,
) -> None:
    _ = theme
    _ = amundi_colors

    apply_performance_css()
    _init_session_defaults()

    st.markdown(
        _hero_html(),
        unsafe_allow_html=True,
    )

    try:
        (
            catalog,
            all_options,
            visible_labels,
        ) = _get_performance_catalog_and_options()
    except Exception as exc:
        _error_card(
            "Unable to load performance catalog",
            str(exc),
        )
        return

    if catalog.empty or not all_options:
        _error_card(
            "No funds detected",
            (
                "The Excel file was loaded, but no usable "
                "fund/code columns were found."
            ),
        )
        return


    tab_analysis, tab_compare, tab_ppt_export = st.tabs(
        [
            "Analysis",
            "Compare Funds",
            "PPT performance export",
        ]
    )

    with tab_analysis:
        st.markdown(
            """
<div class="performance-module-heading">
  <div class="performance-module-title">
    Fund Analysis
  </div>
  <div class="performance-module-subtitle">
    Analyse detailed performance, risk and drawdown for one selected fund.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )

        _render_analysis_fragment(
            all_options,
            visible_labels,
        )

    with tab_compare:
        st.markdown(
            """
<div class="performance-module-heading performance-module-heading-compare">
  <div class="performance-module-title">
    Compare Funds
  </div>
  <div class="performance-module-subtitle">
    Compare several funds over the same selected period.
  </div>
</div>
""",
            unsafe_allow_html=True,
        )

        _render_compare_fragment(
            all_options,
            visible_labels,
        )

    with tab_ppt_export:
        _render_ppt_performance_export(
            all_options,
            visible_labels,
        )


if __name__ == "__main__":
    render_performance_tab()

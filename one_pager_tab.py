# file: one_pager_tab.py
from __future__ import annotations

import html
import os
import re
import urllib.parse
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.graph_objects as go
import requests
import streamlit as st
import urllib3
import streamlit.components.v1 as components
from pandas.tseries.offsets import BDay
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry


urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)


# =============================================================================
# CONFIG
# =============================================================================
PROJECT_DIR = Path(__file__).resolve().parent

DEFAULT_ONE_PAGER_XLSX = (
    PROJECT_DIR
    / "data"
    / "1 Pager"
    / "All_funds.xlsx"
)

DEFAULT_ONE_PAGER_TEMPLATE = (
    PROJECT_DIR
    / "data"
    / "1 Pager"
    / "Template.pptx"
)

ONE_PAGER_TEMPLATE_PATH = Path(
    os.environ.get(
        "ONE_PAGER_TEMPLATE_PATH",
        str(DEFAULT_ONE_PAGER_TEMPLATE),
    )
)

ONE_PAGER_XLSX_PATH = Path(
    os.environ.get(
        "ONE_PAGER_XLSX_PATH",
        str(DEFAULT_ONE_PAGER_XLSX),
    )
)

ONE_PAGER_SHEET_NAME = os.environ.get(
    "ONE_PAGER_SHEET_NAME",
    "ALL_DATA",
)

ALL_FUNDS_DIR = Path(
    os.environ.get(
        "ALL_FUNDS_DIR",
        str(PROJECT_DIR / "data" / "All Funds"),
    )
)

ALL_FUNDS_SHEET_NAME = os.environ.get(
    "ALL_FUNDS_SHEET_NAME",
    "Sheet1",
)

SUPPORTED_CATALOG_EXTENSIONS = {
    ".xlsx",
    ".xlsm",
}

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

AUM_API_URL = os.environ.get(
    "AUM_API_URL",
    (
        "https://perfo-api.intramundi.com/performance/api/v1/"
        "valuationData/flatten"
    ),
)

AUM_API_TYPE_CODE = os.environ.get(
    "AUM_API_TYPE_CODE",
    "DecalogCodePtf",
)

BENCHMARK_API_URL = os.environ.get(
    "BENCHMARK_API_URL",
    "https://refer-api.intramundi.com/indic-ws/rest/benchmarks",
)

DEFAULT_PERFORMANCE_API_CURRENCY = os.environ.get(
    "PERFORMANCE_API_CURRENCY",
    "EUR",
).strip().upper()

NET_BASE100_CODE = "VL_BASE100_DTD"
GROSS_BASE100_CODE = "VL_BASE100_B_DTD"


PERFORMANCE_API_VERIFY_SSL = (
    os.environ.get("PERFORMANCE_API_VERIFY_SSL", "0") == "1"
)

ONE_PAGER_HISTORY_YEARS = int(
    os.environ.get("ONE_PAGER_HISTORY_YEARS", "6")
)

ONE_PAGER_API_CONNECT_TIMEOUT = int(
    os.environ.get("ONE_PAGER_API_CONNECT_TIMEOUT", "10")
)

ONE_PAGER_API_READ_TIMEOUT = int(
    os.environ.get("ONE_PAGER_API_READ_TIMEOUT", "90")
)



# =============================================================================
# THEME
# =============================================================================
THEME: dict[str, str] = {
    "primary": "#00A0E3",
    "primary_dark": "#002060",
    "primary_soft": "#D6EFFB",
    "benchmark": "#00A0E3",
    "text": "#002060",
    "page_text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.68)",
    "success": "#00B050",
    "warning": "#FFC000",
    "danger": "#FF4D4D",
    "panel": "rgba(11,17,30,0.84)",
    "border": "rgba(0,160,227,0.30)",
    "grid": "rgba(255,255,255,0.10)",
}


# =============================================================================
# GENERIC HELPERS
# =============================================================================
def _clean_text(value: Any) -> str:
    if value is None:
        return ""

    try:
        if pd.isna(value):
            return ""
    except Exception:
        pass

    text = str(value).replace("\xa0", " ").strip()
    text = re.sub(r"\s+", " ", text)

    if text.lower() in {"nan", "none", "nat"}:
        return ""

    return text


def _normalize_code(value: Any) -> str:
    return _clean_text(value).upper()

def _normalize_excel_code(value: Any) -> str:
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

    text = _clean_text(value).upper()

    if re.fullmatch(r"\d+\.0", text):
        return text[:-2]

    return text


def _normalize_currency(value: Any) -> str:
    currency = _normalize_excel_code(value)

    if not currency:
        return DEFAULT_PERFORMANCE_API_CURRENCY

    if not re.fullmatch(r"[A-Z]{3}", currency):
        raise ValueError(
            f"Invalid reference class currency: {value!r}"
        )

    return currency

def _safe_int(value: Any) -> int | None:
    if value is None:
        return None

    try:
        if pd.isna(value):
            return None
    except Exception:
        pass

    try:
        number = int(float(value))
        return number
    except Exception:
        match = re.search(r"\d+", _clean_text(value))
        return int(match.group(0)) if match else None


def _normalize_morningstar_rating(value: Any) -> int:
    """
    Convertit les formats Morningstar en nombre d'étoiles.

    Formats acceptés :
    - ««««
    - ★★★★
    - ✮✮✮✮
    - 4
    - 4.0
    """
    text = _clean_text(value)

    if not text:
        return 0

    # Certains exports Excel peuvent contenir un caractère parasite "Â".
    text = (
        text.replace("Â", "")
        .replace("\u00ab", "«")
        .strip()
    )

    for symbol in ("«", "★", "✮", "⭐"):
        count = text.count(symbol)
        if count > 0:
            return min(count, 5)

    numeric_value = _safe_int(text)
    if numeric_value is None:
        return 0

    return max(0, min(numeric_value, 5))



def _fmt_pct(value: Any) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except Exception:
        pass

    try:
        return f"{float(value):.2%}"
    except Exception:
        return "—"

def _performance_value_html(value: Any) -> str:
    """
    Formate une performance et applique sa couleur dans le One Pager :
    - vert si positive ;
    - rouge si négative ;
    - bleu foncé si nulle ;
    - gris si indisponible.
    """
    if value is None:
        return (
            '<span class="op-performance-empty">—</span>'
        )

    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return (
            '<span class="op-performance-empty">—</span>'
        )

    if not np.isfinite(numeric_value):
        return (
            '<span class="op-performance-empty">—</span>'
        )

    if numeric_value > 0:
        css_class = "op-performance-positive"
    elif numeric_value < 0:
        css_class = "op-performance-negative"
    else:
        css_class = "op-performance-neutral"

    return (
        f'<span class="{css_class}">'
        f"{numeric_value:.2%}"
        "</span>"
    )

def _fmt_date(value: Any) -> str:
    date_value = pd.to_datetime(value, errors="coerce")

    if pd.isna(date_value):
        return "—"

    return f"{date_value:%d/%m/%Y}"


def _safe_html(value: Any) -> str:
    return html.escape(_clean_text(value), quote=True)


def _last_non_empty(series: pd.Series) -> str:
    if series is None or series.empty:
        return ""

    values = (
        series.astype(str)
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
    )

    values = values[
        values.ne("")
        & ~values.str.lower().isin({"nan", "none", "nat"})
    ]

    return values.iloc[-1] if not values.empty else ""


# =============================================================================
# CATALOG
# =============================================================================
@st.cache_data(
    show_spinner=False,
    ttl=60,
)
def find_latest_all_funds_file(
    folder_str: str,
) -> str:
    folder = Path(folder_str)

    if not folder.exists():
        raise FileNotFoundError(
            f"All Funds folder not found: {folder}"
        )

    candidates = [
        path
        for path in folder.iterdir()
        if (
            path.is_file()
            and not path.name.startswith("~$")
            and path.suffix.lower()
            in SUPPORTED_CATALOG_EXTENSIONS
        )
    ]

    if not candidates:
        raise FileNotFoundError(
            f"No usable Excel file found in: {folder}"
        )

    latest_file = max(
        candidates,
        key=lambda path: (
            path.stat().st_mtime,
            path.name.casefold(),
        ),
    )

    return str(latest_file)

@st.cache_data(show_spinner=False)
def load_one_pager_catalog(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge les colonnes B:J de la feuille ALL_DATA.

    Mapping :
    B : ISIN
    C : Decalog
    D : Name
    E : Morningstar rating
    F : Morningstar ranking YTD quartile
    G : Morningstar ranking 1Y quartile
    H : Morningstar ranking 3Y quartile
    I : Morningstar ranking 5Y quartile
    J : Morningstar ranking 10Y quartile
    """
    del mtime  # utilisé uniquement pour invalider le cache

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(f"Fichier introuvable : {path}")

    raw = pd.read_excel(
        path,
        sheet_name=ONE_PAGER_SHEET_NAME,
        engine="openpyxl",
        header=0,
        usecols="B:J",
    )

    if raw.shape[1] < 9:
        raise ValueError(
            f"La feuille '{ONE_PAGER_SHEET_NAME}' doit contenir "
            "les colonnes B à J."
        )

    catalog = pd.DataFrame(
        {
            "ISIN": raw.iloc[:, 0],
            "Decalog": raw.iloc[:, 1],
            "Name": raw.iloc[:, 2],
            "Morningstar Rating": raw.iloc[:, 3],
            "Morningstar Quartile YTD": raw.iloc[:, 4],
            "Morningstar Quartile 1Y": raw.iloc[:, 5],
            "Morningstar Quartile 3Y": raw.iloc[:, 6],
            "Morningstar Quartile 5Y": raw.iloc[:, 7],
            "Morningstar Quartile 10Y": raw.iloc[:, 8],
        }
    )

    for column in ["ISIN", "Decalog", "Name"]:
        catalog[column] = catalog[column].map(_clean_text)

    catalog["ISIN"] = catalog["ISIN"].str.upper()
    catalog["Decalog"] = catalog["Decalog"].str.upper()

    catalog["Morningstar Rating Value"] = (
        catalog["Morningstar Rating"]
        .map(_normalize_morningstar_rating)
    )

    for column in [
        "Morningstar Quartile YTD",
        "Morningstar Quartile 1Y",
        "Morningstar Quartile 3Y",
        "Morningstar Quartile 5Y",
        "Morningstar Quartile 10Y",
    ]:
        catalog[column] = catalog[column].map(_safe_int)

    catalog = catalog[
        catalog["ISIN"].str.len().gt(0)
        & catalog["Name"].str.len().gt(0)
    ].copy()

    catalog = catalog.drop_duplicates(
        subset=["ISIN"],
        keep="first",
    ).reset_index(drop=True)

    catalog["Display"] = (
        catalog["Name"]
        + "  —  "
        + catalog["Decalog"].replace("", "N/A")
        + "  —  "
        + catalog["ISIN"]
    )


    return catalog.sort_values(
        ["Name", "Decalog"],
        kind="stable",
    ).reset_index(drop=True)

@st.cache_data(show_spinner=False)
def load_all_funds_api_catalog(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Colonnes attendues :
    A : Name (share class)
    B : ISIN Code/Pseudo ISIN Code
    C : Decalog shareclass code
    D : Share Code
    E : Reference class currency
    F : Name (Share)
    """
    _ = mtime

    path = Path(path_str)

    raw = pd.read_excel(
        path,
        sheet_name=ALL_FUNDS_SHEET_NAME,
        engine="openpyxl",
        header=0,
        usecols="A:F",
        dtype=object,
    )

    raw = raw.dropna(axis=0, how="all").copy()

    raw.columns = [
        str(column).replace("\xa0", " ").strip()
        for column in raw.columns
    ]

    required_columns = {
        "ISIN Code/Pseudo ISIN Code",
        "Decalog shareclass code",
        "Share Code",
        "Reference class currency",
        "Name (Share)",
    }

    missing = required_columns - set(raw.columns)

    if missing:
        raise ValueError(
            "Missing All Funds columns: "
            + ", ".join(sorted(missing))
        )

    catalog = pd.DataFrame(
        {
            "ISIN": raw[
                "ISIN Code/Pseudo ISIN Code"
            ],
            "Decalog": raw[
                "Decalog shareclass code"
            ],
            "Name API": raw["Name (Share)"],
            "Share Code": raw["Share Code"],
            "Currency": raw[
                "Reference class currency"
            ],
        }
    )

    catalog["ISIN"] = catalog["ISIN"].map(
        _normalize_excel_code
    )
    catalog["Decalog"] = catalog["Decalog"].map(
        _normalize_excel_code
    )
    catalog["Share Code"] = catalog[
        "Share Code"
    ].map(_normalize_excel_code)
    catalog["Currency"] = catalog[
        "Currency"
    ].map(_normalize_currency)
    catalog["Name API"] = catalog[
        "Name API"
    ].map(_clean_text)

    catalog = catalog[
        catalog["Share Code"].str.len().gt(0)
        & catalog["Currency"].str.len().eq(3)
    ].copy()

    return (
        catalog.drop_duplicates(
            subset=[
                "ISIN",
                "Decalog",
                "Share Code",
            ],
            keep="first",
        )
        .reset_index(drop=True)
    )

# =============================================================================
# PERFORMANCE API
# =============================================================================
@st.cache_resource
def _performance_http_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=1,
        connect=1,
        read=0,
        backoff_factor=0.5,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=frozenset(["GET"]),
        raise_on_status=False,
    )


    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=16,
        pool_maxsize=16,
    )

    session.mount("https://", adapter)
    session.mount("http://", adapter)

    session.headers.update(
        {
            "User-Agent": "Mozilla/5.0 (Alpha Fixed Income Dashboard)",
            "Accept": "application/json",
        }
    )

    return session

def _parse_api_date(
    value: Any,
) -> pd.Timestamp:
    """
    Parse une date API sans conversion UTC afin d'éviter
    un décalage au jour précédent.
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
    timeout: tuple[int, int],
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
    except (requests.exceptions.JSONDecodeError, ValueError) as exc:
        preview = response.text[:500].strip()

        raise RuntimeError(
            "The API returned invalid JSON. "
            f"Response: {preview or 'empty response'}"
        ) from exc

@st.cache_data(
    show_spinner=False,
    ttl=4 * 3600,
    max_entries=256,
)
def fetch_aum_nav(
    decalog_code: str,
    as_of_date: Any,
) -> tuple[float | None, str]:
    """
    Récupère navPortfolioLevel autour de la date As-of.

    L'API reçoit :
    - dateFrom : le business day précédent ;
    - dateTo   : la date As-of sélectionnée.

    Exemple :
    As-of     = 31/12/2022
    dateFrom  = 30/12/2022
    dateTo    = 31/12/2022
    """
    asset_code = _normalize_code(
        decalog_code
    )

    if not asset_code:
        return None, ""

    as_of = pd.Timestamp(
        as_of_date
    ).normalize()

    previous_business_day = (
        as_of - BDay(1)
    ).normalize()

    params = {
        "typeCode": AUM_API_TYPE_CODE,
        "assetcode": asset_code,
        "dateFrom": previous_business_day.strftime(
            "%Y%m%d"
        ),
        "dateTo": as_of.strftime(
            "%Y%m%d"
        ),
    }

    url = (
        f"{AUM_API_URL}?"
        f"{urllib.parse.urlencode(params)}"
    )

    payload = _request_json(
        url,
        timeout=(
            ONE_PAGER_API_CONNECT_TIMEOUT,
            ONE_PAGER_API_READ_TIMEOUT,
        ),
    )

    records = _extract_json_records(
        payload
    )

    if not records:
        return None, ""

    rows: list[dict[str, Any]] = []

    for record in records:
        client_date = _parse_api_date(
            record.get("clientDate")
        )

        nav_value = pd.to_numeric(
            record.get("navPortfolioLevel"),
            errors="coerce",
        )

        if (
            pd.notna(client_date)
            and pd.notna(nav_value)
        ):
            rows.append(
                {
                    "clientDate": client_date,
                    "navPortfolioLevel": float(
                        nav_value
                    ),
                    "currency": _clean_text(
                        record.get(
                            "cptcurrency"
                        )
                        or record.get(
                            "currency"
                        )
                        or record.get(
                            "navCurrency"
                        )
                    ).upper(),
                }
            )

    if not rows:
        return None, ""

    nav_data = (
        pd.DataFrame(rows)
        .sort_values("clientDate")
        .drop_duplicates(
            subset=["clientDate"],
            keep="last",
        )
        .reset_index(drop=True)
    )

    # Priorité stricte à la date As-of.
    exact = nav_data[
        nav_data["clientDate"].eq(as_of)
    ]

    if not exact.empty:
        selected = exact.iloc[-1]
    else:
        # Fallback de sécurité : dernière date retournée avant As-of.
        before_as_of = nav_data[
            nav_data["clientDate"].le(as_of)
        ]

        if before_as_of.empty:
            return None, ""

        selected = before_as_of.iloc[-1]

    currency = _clean_text(
        selected.get("currency")
    ).upper()

    return (
        float(selected["navPortfolioLevel"]),
        currency,
    )

@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def resolve_portfolio_codification(
    share_code: str,
) -> tuple[str, str]:
    normalized_share_code = _normalize_excel_code(
        share_code
    )

    if not normalized_share_code:
        raise ValueError(
            "Share Code is required."
        )

    url = (
        f"{PERFORMANCE_CODIFICATION_API_URL.rstrip('/')}/"
        f"{urllib.parse.quote(normalized_share_code, safe='')}"
    )

    payload = _request_json(
        url,
        timeout=(
            ONE_PAGER_API_CONNECT_TIMEOUT,
            30,
        ),
    )

    if not isinstance(payload, dict):
        raise RuntimeError(
            "Invalid codification API response."
        )

    candidates: list[dict[str, Any]] = []

    codifications = payload.get(
        "codifications"
    )

    # REFPRO prioritaire.
    if isinstance(codifications, dict):
        refpro_entries = codifications.get(
            "REFPRO",
            [],
        )

        if isinstance(refpro_entries, list):
            candidates.extend(
                item
                for item in refpro_entries
                if isinstance(item, dict)
            )

    front_codification = payload.get(
        "frontCodification"
    )

    if isinstance(front_codification, dict):
        candidates.append(
            front_codification
        )

    # Fallback sur toutes les autres codifications.
    if isinstance(codifications, dict):
        for entries in codifications.values():
            if not isinstance(entries, list):
                continue

            candidates.extend(
                item
                for item in entries
                if isinstance(item, dict)
            )

    for candidate in candidates:
        code_port = _normalize_code(
            candidate.get("codePort")
        )

        share_type = _normalize_code(
            candidate.get("codeTypePart")
        )

        if code_port:
            return (
                code_port,
                share_type or "C",
            )

    raise RuntimeError(
        "No codePort found for Share Code "
        f"'{normalized_share_code}'."
    )

def _build_reporting_url(
    *,
    portfolio_code: str,
    share_type: str,
    currency: str,
    date_from: pd.Timestamp,
    date_to: pd.Timestamp,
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
            _normalize_code(portfolio_code),
        ),
        (
            "assetsharecode",
            _normalize_code(share_type) or "C",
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
def fetch_reporting_records(
    share_code: str,
    currency: str,
    date_from_iso: str,
    date_to_iso: str,
) -> list[dict[str, Any]]:
    normalized_currency = _normalize_currency(
        currency
    )

    portfolio_code, share_type = (
        resolve_portfolio_codification(
            share_code
        )
    )

    date_from = pd.Timestamp(
        date_from_iso
    ).normalize()

    date_to = pd.Timestamp(
        date_to_iso
    ).normalize()

    url = _build_reporting_url(
        portfolio_code=portfolio_code,
        share_type=share_type,
        currency=normalized_currency,
        date_from=date_from,
        date_to=date_to,
    )

    payload = _request_json(
        url,
        timeout=(
            ONE_PAGER_API_CONNECT_TIMEOUT,
            ONE_PAGER_API_READ_TIMEOUT,
        ),
    )

    return _extract_json_records(
        payload
    )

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
        if (
            _normalize_code(
                record.get("codereqPerf")
            )
            == request_code
        )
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

    return (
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


def _to_base100(
    values: pd.Series,
) -> pd.Series:
    """
    Accepte :
    - des niveaux Base 100 ;
    - des rendements journaliers DTD.
    """
    numeric = pd.to_numeric(
        values,
        errors="coerce",
    ).astype(float)

    valid = numeric.dropna()

    if valid.empty:
        return numeric

    looks_like_returns = (
        valid.abs().quantile(0.95) <= 2.0
        and valid.abs().median() < 0.20
    )

    if looks_like_returns:
        compounded = (
            1.0 + numeric.fillna(0.0)
        ).cumprod() * 100.0

        return compounded.where(
            numeric.notna()
        )

    first_value = float(
        valid.iloc[0]
    )

    if first_value <= 0:
        return numeric

    return numeric / first_value * 100.0


def _extract_benchmark_base100(
    records: list[dict[str, Any]],
) -> pd.DataFrame:
    """
    Priorité :
    1. benchmarkPerformance du bloc Gross ;
    2. benchmarkPerformance du bloc Net.
    """
    for request_code in [
        GROSS_BASE100_CODE,
        NET_BASE100_CODE,
    ]:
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

        if (
            benchmark_series[
                "benchmarkValue"
            ]
            .notna()
            .sum()
            >= 2
        ):
            return benchmark_series

    return pd.DataFrame(
        columns=[
            "clientDate",
            "benchmarkValue",
        ]
    )


def _first_record_value(
    records: list[dict[str, Any]],
    field: str,
) -> str:
    for record in records:
        value = _clean_text(
            record.get(field)
        )

        if value:
            return value

    return ""

@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def fetch_benchmark_reporting_label(
    benchmark_code: str,
) -> str:
    normalized_benchmark_code = _normalize_code(
        benchmark_code
    )

    if not normalized_benchmark_code:
        return "—"

    url = (
        f"{BENCHMARK_API_URL}?"
        f"{urllib.parse.urlencode({'benchId': normalized_benchmark_code})}"
    )

    payload = _request_json(
        url,
        timeout=(
            ONE_PAGER_API_CONNECT_TIMEOUT,
            30,
        ),
    )

    benchmarks = (
        payload
        if isinstance(payload, list)
        else [payload]
        if isinstance(payload, dict)
        else []
    )

    for benchmark in benchmarks:
        if not isinstance(benchmark, dict):
            continue

        local_names = benchmark.get(
            "localNames",
            [],
        )

        if isinstance(local_names, list):
            for local_name in local_names:
                if not isinstance(local_name, dict):
                    continue

                if (
                    _normalize_code(
                        local_name.get("type")
                    )
                    == "REPORTING_LABEL"
                ):
                    reporting_name = _clean_text(
                        local_name.get("name")
                    )

                    if reporting_name:
                        return reporting_name

        fallback_name = _clean_text(
            benchmark.get("name")
        )

        if fallback_name:
            return fallback_name

    return "—"

def build_performance_dataframe(
    records: list[dict[str, Any]],
    *,
    currency: str,
) -> pd.DataFrame:
    if not records:
        return pd.DataFrame()

    normalized_currency = _normalize_currency(
        currency
    )

    # Net : bloc VL_BASE100_DTD.
    net_series = _series_from_reporting_records(
        records,
        request_code=NET_BASE100_CODE,
        date_field="portfolioPerformanceEndDate",
        value_field="portfolioPerformance",
        output_column="netBase100",
    )

    # Gross : bloc VL_BASE100_B_DTD.
    gross_series = _series_from_reporting_records(
        records,
        request_code=GROSS_BASE100_CODE,
        date_field="portfolioPerformanceEndDate",
        value_field="portfolioPerformance",
        output_column="grossBase100",
    )

    if not net_series.empty:
        net_series["netBase100"] = _to_base100(
            net_series["netBase100"]
        )

    if not gross_series.empty:
        gross_series["grossBase100"] = _to_base100(
            gross_series["grossBase100"]
        )

    benchmark_series = _extract_benchmark_base100(
        records
    )

    available_frames = [
        frame
        for frame in [
            net_series,
            gross_series,
            benchmark_series,
        ]
        if not frame.empty
    ]

    if not available_frames:
        return pd.DataFrame()

    performance_data = (
        available_frames[0].copy()
    )

    for frame in available_frames[1:]:
        performance_data = (
            performance_data.merge(
                frame,
                on="clientDate",
                how="outer",
            )
        )

    for column in [
        "netBase100",
        "grossBase100",
        "benchmarkValue",
    ]:
        if column not in performance_data.columns:
            performance_data[column] = np.nan

    benchmark_code = _first_record_value(
        records,
        "benchmarkCode",
    )

    performance_benchmark_name = (
        _first_record_value(
            records,
            "benchmarkName",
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

    performance_data["benchmarkName"] = (
        benchmark_name or "—"
    )
    performance_data["benchmarkCode"] = (
        benchmark_code
    )
    performance_data["cptcurrency"] = (
        normalized_currency
    )

    return (
        performance_data
        .sort_values("clientDate")
        .drop_duplicates(
            subset=["clientDate"],
            keep="last",
        )
        .reset_index(drop=True)
    )

# =============================================================================
# PERFORMANCE CALCULATIONS
# =============================================================================
def _value_on_or_before(
    df: pd.DataFrame,
    column: str,
    target_date: pd.Timestamp,
) -> tuple[pd.Timestamp | None, float | None]:
    if (
        df is None
        or df.empty
        or column not in df.columns
        or "clientDate" not in df.columns
    ):
        return None, None

    values = df[
        (df["clientDate"] <= target_date)
        & pd.to_numeric(df[column], errors="coerce").notna()
    ][["clientDate", column]].copy()

    if values.empty:
        return None, None

    row = values.iloc[-1]

    return (
        pd.Timestamp(row["clientDate"]),
        float(row[column]),
    )


def _value_on_or_after(
    df: pd.DataFrame,
    column: str,
    target_date: pd.Timestamp,
) -> tuple[pd.Timestamp | None, float | None]:
    if (
        df is None
        or df.empty
        or column not in df.columns
        or "clientDate" not in df.columns
    ):
        return None, None

    values = df[
        (df["clientDate"] >= target_date)
        & pd.to_numeric(df[column], errors="coerce").notna()
    ][["clientDate", column]].copy()

    if values.empty:
        return None, None

    row = values.iloc[0]

    return (
        pd.Timestamp(row["clientDate"]),
        float(row[column]),
    )


def _period_return(
    df: pd.DataFrame,
    column: str,
    target_start: pd.Timestamp,
    target_end: pd.Timestamp,
    *,
    annualized: bool,
) -> float | None:
    start_date, start_value = _value_on_or_after(
        df,
        column,
        target_start,
    )

    end_date, end_value = _value_on_or_before(
        df,
        column,
        target_end,
    )

    if (
        start_date is None
        or end_date is None
        or start_value is None
        or end_value is None
        or start_date >= end_date
        or start_value <= 0
    ):
        return None

    cumulative_return = end_value / start_value - 1.0

    if not annualized:
        return cumulative_return

    number_of_days = (end_date - start_date).days

    if number_of_days <= 0 or cumulative_return <= -1:
        return None

    years = number_of_days / 365.25

    if years <= 0:
        return None

    return (
        (1.0 + cumulative_return) ** (1.0 / years)
        - 1.0
    )


def _valid_series_start_date(
    data: pd.DataFrame,
    column: str,
) -> pd.Timestamp | None:
    """Retourne la première date réellement exploitable d'une série."""
    if (
        data is None
        or data.empty
        or "clientDate" not in data.columns
        or column not in data.columns
    ):
        return None

    values = data[["clientDate", column]].copy()
    values["clientDate"] = pd.to_datetime(
        values["clientDate"],
        errors="coerce",
    )
    values[column] = pd.to_numeric(
        values[column],
        errors="coerce",
    )

    values = values[
        values["clientDate"].notna()
        & values[column].notna()
        & values[column].gt(0)
    ].sort_values("clientDate")

    if values.empty:
        return None

    return pd.Timestamp(values["clientDate"].iloc[0]).normalize()


def _has_full_track(
    start_date: pd.Timestamp,
    end_date: pd.Timestamp,
    years: int,
    *,
    tolerance_days: int = 7,
) -> bool:
    """
    Vérifie que le fonds possède réellement l'historique demandé.

    Une tolérance de sept jours couvre les week-ends et jours fériés.
    """
    required_start = (
        pd.Timestamp(end_date).normalize()
        - pd.DateOffset(years=years)
    )

    return (
        pd.Timestamp(start_date).normalize()
        <= required_start + pd.Timedelta(days=tolerance_days)
    )


def _ytd_return(
    data: pd.DataFrame,
    column: str,
    end_date: pd.Timestamp,
) -> float | None:
    """
    Calcule la performance YTD.

    Priorité :
    - dernière valeur disponible au 31 décembre précédent ;
    - sinon première valeur disponible de l'année courante.
    """
    end_date = pd.Timestamp(end_date).normalize()
    previous_year_end = pd.Timestamp(
        year=end_date.year - 1,
        month=12,
        day=31,
    )

    start_date, start_value = _value_on_or_before(
        data,
        column,
        previous_year_end,
    )

    # Fonds lancé pendant l'année courante : performance depuis
    # sa première observation disponible.
    if start_value is None:
        start_date, start_value = _value_on_or_after(
            data,
            column,
            pd.Timestamp(
                year=end_date.year,
                month=1,
                day=1,
            ),
        )

    final_date, final_value = _value_on_or_before(
        data,
        column,
        end_date,
    )

    if (
        start_date is None
        or final_date is None
        or start_value is None
        or final_value is None
        or start_value <= 0
        or start_date >= final_date
    ):
        return None

    return final_value / start_value - 1.0


def _available_performance_periods(
    data: pd.DataFrame,
    fund_column: str,
    end_date: pd.Timestamp,
) -> list[dict[str, Any]]:
    """
    Périodes affichées selon l'historique réellement disponible :

    - moins de 1 an : YTD ;
    - de 1 à moins de 3 ans : YTD et 1Y ;
    - de 3 à moins de 5 ans : YTD, 1Y et 3Y annualisé ;
    - au moins 5 ans : 1Y, 3Y annualisé et 5Y annualisé.
    """
    start_date = _valid_series_start_date(
        data,
        fund_column,
    )

    if start_date is None:
        return []

    has_1y = _has_full_track(
        start_date,
        end_date,
        1,
    )
    has_3y = _has_full_track(
        start_date,
        end_date,
        3,
    )
    has_5y = _has_full_track(
        start_date,
        end_date,
        5,
    )

    if has_5y:
        return [
            {
                "key": "1Y",
                "label": "1Y",
                "years": 1,
                "annualized": False,
            },
            {
                "key": "3Y ann.",
                "label": "3Y ann.",
                "years": 3,
                "annualized": True,
            },
            {
                "key": "5Y ann.",
                "label": "5Y ann.",
                "years": 5,
                "annualized": True,
            },
        ]

    periods: list[dict[str, Any]] = [
        {
            "key": "YTD",
            "label": "YTD",
            "years": None,
            "annualized": False,
        }
    ]

    if has_1y:
        periods.append(
            {
                "key": "1Y",
                "label": "1Y",
                "years": 1,
                "annualized": False,
            }
        )

    if has_3y:
        periods.append(
            {
                "key": "3Y ann.",
                "label": "3Y ann.",
                "years": 3,
                "annualized": True,
            }
        )

    return periods


def _horizon_metrics(
    data: pd.DataFrame,
    fund_column: str,
    benchmark_column: str | None,
    end_date: pd.Timestamp,
) -> tuple[pd.DataFrame, list[dict[str, Any]]]:
    """
    Calcule uniquement les périodes pour lesquelles le fonds possède
    réellement suffisamment d'historique.
    """
    periods = _available_performance_periods(
        data,
        fund_column,
        end_date,
    )

    rows: list[dict[str, Any]] = []

    for period in periods:
        key = str(period["key"])

        if key == "YTD":
            fund_return = _ytd_return(
                data,
                fund_column,
                end_date,
            )

            benchmark_return = (
                _ytd_return(
                    data,
                    benchmark_column,
                    end_date,
                )
                if benchmark_column
                else None
            )
        else:
            years = int(period["years"])
            start_target = (
                pd.Timestamp(end_date).normalize()
                - pd.DateOffset(years=years)
            )

            fund_return = _period_return(
                data,
                fund_column,
                start_target,
                end_date,
                annualized=bool(period["annualized"]),
            )

            benchmark_return = (
                _period_return(
                    data,
                    benchmark_column,
                    start_target,
                    end_date,
                    annualized=bool(period["annualized"]),
                )
                if benchmark_column
                else None
            )

        # Si le benchmark n'a pas suffisamment d'historique sur cette
        # période, on ne présente pas un faux excess return.
        if benchmark_column:
            displayed_return = (
                fund_return - benchmark_return
                if (
                    fund_return is not None
                    and benchmark_return is not None
                )
                else None
            )
        else:
            displayed_return = fund_return

        rows.append(
            {
                "Period": key,
                "Fund": fund_return,
                "Benchmark": benchmark_return,
                "Displayed": displayed_return,
            }
        )

    return pd.DataFrame(rows), periods



def _calendar_return(
    data: pd.DataFrame,
    column: str,
    year: int,
    selected_end_date: pd.Timestamp,
) -> float | None:
    year_start = pd.Timestamp(
        year=year - 1,
        month=12,
        day=31,
    )

    year_end = min(
        pd.Timestamp(
            year=year,
            month=12,
            day=31,
        ),
        selected_end_date,
    )

    start_date, start_value = _value_on_or_before(
        data,
        column,
        year_start,
    )

    if start_value is None:
        start_date, start_value = _value_on_or_after(
            data,
            column,
            pd.Timestamp(
                year=year,
                month=1,
                day=1,
            ),
        )

    end_date, end_value = _value_on_or_before(
        data,
        column,
        year_end,
    )

    if (
        start_date is None
        or end_date is None
        or start_value is None
        or end_value is None
        or start_date >= end_date
        or start_value <= 0
    ):
        return None

    return end_value / start_value - 1.0


def build_calendar_performance(
    data: pd.DataFrame,
    fund_column: str,
    benchmark_column: str | None,
    selected_end_date: pd.Timestamp,
) -> pd.DataFrame:
    if data is None or data.empty:
        return pd.DataFrame(
            columns=["Year", "Fund", "Benchmark"]
        )

    available_dates = pd.to_datetime(
        data["clientDate"],
        errors="coerce",
    ).dropna()

    if available_dates.empty:
        return pd.DataFrame(
            columns=["Year", "Fund", "Benchmark"]
        )

    minimum_year = int(available_dates.min().year)
    maximum_year = int(selected_end_date.year)

    first_year = max(
        minimum_year,
        maximum_year - ONE_PAGER_HISTORY_YEARS + 1,
    )

    rows: list[dict[str, Any]] = []

    for year in range(first_year, maximum_year + 1):
        fund_return = _calendar_return(
            data,
            fund_column,
            year,
            selected_end_date,
        )

        benchmark_return = (
            _calendar_return(
                data,
                benchmark_column,
                year,
                selected_end_date,
            )
            if benchmark_column
            else None
        )

        if fund_return is None and benchmark_return is None:
            continue

        rows.append(
            {
                "Year": str(year),
                "Fund": fund_return,
                "Benchmark": benchmark_return,
            }
        )

    return pd.DataFrame(rows)


def _detect_benchmark(
    data: pd.DataFrame,
) -> tuple[bool, str]:
    if (
        data is None
        or data.empty
        or "benchmarkValue" not in data.columns
    ):
        return False, ""

    benchmark_values = pd.to_numeric(
        data["benchmarkValue"],
        errors="coerce",
    )

    has_benchmark = (
        benchmark_values.notna().sum() >= 2
        and benchmark_values.gt(0).sum() >= 2
    )

    benchmark_name = ""

    if has_benchmark and "benchmarkName" in data.columns:
        benchmark_name = _last_non_empty(
            data["benchmarkName"]
        )

    return has_benchmark, benchmark_name


# =============================================================================
# UI HELPERS
# =============================================================================
def _quartile_color(quartile: int | None) -> str:
    return {
        1: "#00B050",
        2: "#92D050",
        3: "#FFC000",
        4: "#FF4D4D",
    }.get(quartile, "#767A7E")


def _rating_html(rating: int) -> str:
    if rating <= 0:
        return "<span class='op-empty'>—</span>"

    filled = "★" * rating
    empty = "☆" * max(0, 5 - rating)

    return (
        f"<span class='op-stars'>{filled}</span>"
        f"<span class='op-stars-empty'>{empty}</span>"
    )


def _quartile_html(
    label: str,
    quartile: int | None,
) -> str:
    display_value = (
        str(quartile)
        if quartile is not None
        else "—"
    )

    color = _quartile_color(quartile)

    return f"""
<div class="op-ranking-cell">
  <div class="op-ranking-period">{html.escape(label)}</div>
  <div
    class="op-ranking-value"
    style="background:{color};"
  >
    {display_value}
  </div>
</div>
"""


def apply_one_pager_css() -> None:
    st.markdown(
        f"""
<style>
/* =========================================================================
   Local loader displayed below the One Pager parameter box
   ========================================================================= */

.op-generation-loader {{
  width: 100%;
  max-width: 720px;
  margin: 0.85rem auto 1rem;
  padding: 0.85rem 1rem;

  display: flex;
  align-items: center;
  gap: 0.85rem;

  border: 1px solid rgba(56,194,255,0.42);
  border-radius: 14px;

  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.92),
      rgba(10,15,26,0.88)
    );

  box-shadow:
    0 12px 28px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.05);
}}

.op-generation-loader-spinner {{
  width: 27px;
  height: 27px;
  flex: 0 0 auto;

  border: 3px solid rgba(255,255,255,0.12);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;

  animation: opGenerationSpin 0.82s linear infinite;
}}

.op-generation-loader-content {{
  min-width: 0;
}}

.op-generation-loader-title {{
  color: #F4FAFF;
  font-size: 0.86rem;
  font-weight: 850;
  line-height: 1.25;
}}

.op-generation-loader-text {{
  margin-top: 0.18rem;
  color: rgba(244,250,255,0.62);
  font-size: 0.74rem;
  line-height: 1.35;
}}

@keyframes opGenerationSpin {{
  from {{
    transform: rotate(0deg);
  }}

  to {{
    transform: rotate(360deg);
  }}
}}


html, body, [data-testid="stAppViewContainer"], .stApp {{
  background:
    radial-gradient(circle at 12% 10%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 78% 16%, rgba(57,178,182,0.10), transparent 20%),
    linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
  color: #F4FAFF !important;
}}

.block-container {{
  max-width: 1440px;
  padding-top: 1rem;
  padding-bottom: 2rem;
}}

.op-hero {{
  width: min(100%, 1080px);
  margin: 0.2rem auto 1rem auto;
  padding: 1.15rem 1.3rem;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 28px;
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.18), transparent 20%),
    linear-gradient(180deg, rgba(11,17,30,0.84), rgba(7,12,22,0.68));
  box-shadow: 0 24px 70px rgba(0,0,0,0.42);
}}

.op-hero-title {{
  color: #F4FAFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 1;
  letter-spacing: -0.05em;
}}

.op-hero-subtitle {{
  margin-top: 0.5rem;
  color: rgba(244,250,255,0.68);
  font-size: 0.95rem;
}}

.op-sheet {{
  margin-top: 0.85rem;
  padding: 18px;
  border: 2px solid #1294D1;
  border-radius: 4px;
  background: #FFFFFF;
  color: #002060;
  box-shadow: 0 22px 60px rgba(0,0,0,0.34);
}}

.op-fund-title {{
  margin-bottom: 18px;
  padding: 4px 10px;
  background: #D6EFFB;
  color: #003B69;
  font-size: clamp(1.2rem, 2.4vw, 2rem);
  font-weight: 900;
  text-align: center;
  text-transform: uppercase;
}}

.op-summary-grid {{
  display: grid;
  grid-template-columns: 0.85fr 3.2fr 0.85fr 2.2fr;
  gap: 14px;
  align-items: stretch;
}}

.op-block {{
  min-width: 0;
}}

.op-block-title {{
  min-height: 34px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 5px 8px;
  background: #007FAE;
  color: #FFFFFF;
  font-size: 0.98rem;
  font-weight: 900;
  text-align: center;
}}

.op-subheader-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  background: #D9D9D9;
}}

.op-subheader {{
  padding: 3px 5px;
  color: #002060;
  font-size: 0.78rem;
  font-weight: 700;
  text-align: center;
}}

.op-values-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  margin-top: 18px;
  border: 2px solid #111827;
}}

.op-performance-value {{
  padding: 4px;
  border-right: 1px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 850;
  text-align: center;
}}

.op-performance-value:last-child {{
  border-right: 0;
}}

.op-performance-positive {{
  color: #00B050 !important;
  -webkit-text-fill-color: #00B050 !important;
}}

.op-performance-negative {{
  color: #FF4D4D !important;
  -webkit-text-fill-color: #FF4D4D !important;
}}

.op-performance-neutral {{
  color: #002060 !important;
  -webkit-text-fill-color: #002060 !important;
}}

.op-performance-empty {{
  color: #767A7E !important;
  -webkit-text-fill-color: #767A7E !important;
}}

.op-aum-unit {{
  padding: 3px;
  background: #D9D9D9;
  color: #002060;
  font-size: 0.78rem;
  text-align: center;
}}

.op-aum-value {{
  margin-top: 18px;
  padding: 4px;
  border: 2px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 850;
  text-align: center;
}}

.op-rating-value {{
  min-height: 30px;
  margin-top: 18px;
  padding: 4px;
  border: 2px solid #111827;
  text-align: center;
  white-space: nowrap;
}}

.op-stars {{
  color: #E6325E;
  font-size: 1.08rem;
  letter-spacing: 0.08em;
}}

.op-stars-empty {{
  color: #D9D9D9;
  font-size: 1.08rem;
  letter-spacing: 0.08em;
}}

.op-ranking-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
}}

.op-ranking-period {{
  padding: 3px;
  background: #D9D9D9;
  color: #002060;
  font-size: 0.78rem;
  font-weight: 700;
  text-align: center;
}}

.op-ranking-value {{
  margin-top: 18px;
  padding: 4px;
  border: 2px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 900;
  text-align: center;
}}

.op-empty {{
  color: #767A7E;
}}

.op-chart-title {{
  width: min(100%, 720px);
  margin-top: 18px;
  padding: 6px 10px;
  background: #D6EFFB;
  color: #003B69;
  font-size: 1rem;
  font-weight: 900;
  text-align: center;
}}

.op-footnote {{
  margin-top: 8px;
  color: #475467;
  font-size: 0.75rem;
}}

html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"] {{
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(
      180deg,
      rgba(10,16,28,0.95),
      rgba(8,12,22,0.93)
    ) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
}}


section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {{
  color: #F4FAFF !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  min-height: 46px !important;
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

.stButton > button {{
  width: 100%;
  background: linear-gradient(135deg, #00A0E3, #004F9F) !important;
  color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.50) !important;
  border-radius: 12px !important;
  font-weight: 800 !important;
}}

@media (max-width: 900px) {{
  .op-summary-grid {{
    grid-template-columns: 1fr;
  }}
}}




/* ============================================================
   FUND SELECTBOX
   ============================================================ */

/* Selected fund: cyan text, readable on dark background */
div[data-testid="stForm"] div[data-baseweb="select"] > div {{
  min-height: 58px !important;
  height: auto !important;
  background: rgba(14, 20, 34, 0.98) !important;
  border: 1px solid rgba(0, 160, 227, 0.48) !important;
  border-radius: 12px !important;
}}

/* The selected value is generally inside div elements, not spans */
div[data-testid="stForm"] div[data-baseweb="select"] > div *,
div[data-testid="stForm"] div[data-baseweb="select"] input {{
  color: #38C2FF !important;
  -webkit-text-fill-color: #38C2FF !important;
  opacity: 1 !important;
}}

/* Allow selected fund name to use several lines */
div[data-testid="stForm"] div[data-baseweb="select"] > div > div {{
  min-width: 0 !important;
  overflow: visible !important;
  white-space: normal !important;
  text-overflow: unset !important;
  line-height: 1.30 !important;
}}

/*
 * Important: only enlarge popovers containing a listbox.
 * This prevents the date picker calendar from becoming 1,250 px wide.
 */
html body div[data-baseweb="popover"]:has([role="listbox"]) {{
  width: min(1250px, calc(100vw - 48px)) !important;
  min-width: min(1250px, calc(100vw - 48px)) !important;
  max-width: min(1250px, calc(100vw - 48px)) !important;
  margin-left: -170px !important;
}}

html body div[data-baseweb="popover"]:has([role="listbox"]) > div,
html body div[data-baseweb="popover"]:has([role="listbox"])
div[data-baseweb="menu"] {{
  width: 100% !important;
  min-width: 100% !important;
  max-width: 100% !important;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="listbox"] {{
  width: 100% !important;
  min-width: 100% !important;
  max-width: 100% !important;
  max-height: min(620px, 65vh) !important;
  overflow-x: hidden !important;
  overflow-y: auto !important;
  scrollbar-width: thin;
  scrollbar-color: rgba(0, 160, 227, 0.45) transparent;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="listbox"]::-webkit-scrollbar {{
  width: 7px;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="listbox"]::-webkit-scrollbar-track {{
  background: transparent;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="listbox"]::-webkit-scrollbar-thumb {{
  background: rgba(0, 160, 227, 0.45);
  border-radius: 999px;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="option"] {{
  width: 100% !important;
  min-height: 50px !important;
  height: auto !important;
  padding: 0.75rem 1rem !important;
  overflow: visible !important;
  white-space: normal !important;
  word-break: normal !important;
  line-height: 1.35 !important;
}}

html body div[data-baseweb="popover"]:has([role="listbox"])
[role="option"] > div,
html body div[data-baseweb="popover"]:has([role="listbox"])
[role="option"] * {{
  width: 100% !important;
  min-width: 0 !important;
  overflow: visible !important;
  white-space: normal !important;
  word-break: normal !important;
  text-overflow: unset !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}}


/* ============================================================
   DATE INPUT — SAME DARK STYLE AS PERFORMANCE TAB
   ============================================================ */

div[data-testid="stForm"] div[data-testid="stDateInput"] input {{
  min-height: 48px !important;
  background: rgba(14, 20, 34, 0.98) !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #F4FAFF !important;
  border: 1px solid rgba(0, 160, 227, 0.34) !important;
  border-radius: 12px !important;
  box-shadow: 0 10px 26px rgba(0, 0, 0, 0.18) !important;
}}

div[data-testid="stForm"] div[data-testid="stDateInput"] input:focus {{
  border-color: rgba(0, 160, 227, 0.72) !important;
  box-shadow:
    0 0 0 1px rgba(0, 160, 227, 0.28),
    0 10px 26px rgba(0, 0, 0, 0.18) !important;
}}

/* Calendar keeps its normal width */
html body div[data-baseweb="popover"]:has(
  [data-baseweb="calendar"]
) {{
  width: auto !important;
  min-width: unset !important;
  max-width: min(420px, calc(100vw - 32px)) !important;
  margin-left: 0 !important;
}}

/* Compatibility with Streamlit versions without calendar attribute */
html body div[data-baseweb="popover"]:has(
  [role="grid"]
):not(:has([role="listbox"])) {{
  width: auto !important;
  min-width: unset !important;
  max-width: min(420px, calc(100vw - 32px)) !important;
  margin-left: 0 !important;
}}



/* Main 1 Pager filters */
.op-filter-caption {{
  margin: 0.15rem 0 0.7rem 0;
  color: rgba(244,250,255,0.62);
  font-size: 0.80rem;
}}

div[data-testid="stForm"] {{
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.88),
      rgba(10,15,26,0.82)
    ) !important;
  border: 1px solid rgba(0,160,227,0.22) !important;
  border-radius: 18px !important;
  padding: 1rem !important;
  box-shadow: 0 18px 46px rgba(0,0,0,0.28) !important;
}}

div[data-testid="stForm"] label,
div[data-testid="stForm"] [data-testid="stWidgetLabel"],
div[data-testid="stForm"] p {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 750 !important;
}}

/* Large selected fund field in the main page */
div[data-testid="stForm"] div[data-baseweb="select"] > div {{
  min-height: 58px !important;
  height: auto !important;
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
}}

div[data-testid="stForm"] div[data-baseweb="select"] span {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  white-space: normal !important;
  line-height: 1.25 !important;
  overflow: visible !important;
  text-overflow: unset !important;
}}

/* Date field */
div[data-testid="stForm"] div[data-testid="stDateInput"] input {{
  min-height: 46px !important;
  background: #FFFFFF !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
  border-radius: 10px !important;
}}

/* Gross / Net */
div[data-testid="stForm"] div[data-testid="stRadio"] label,
div[data-testid="stForm"] div[data-testid="stRadio"] span,
div[data-testid="stForm"] div[data-testid="stRadio"] p {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

/* Select fund — même apparence que Performance */
div[data-testid="stForm"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {{
  min-height: 48px !important;
  height: auto !important;
  overflow: hidden !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      180deg,
      rgba(14,20,34,0.98),
      rgba(9,15,27,0.96)
    ) !important;
  background-color: #0E1422 !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}}

div[data-testid="stForm"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] *,
div[data-testid="stForm"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] input {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  font-weight: 650 !important;
}}

div[data-testid="stForm"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"]:hover > div {{
  border-color: rgba(56,194,255,0.68) !important;
  box-shadow:
    0 15px 34px rgba(0,0,0,0.26),
    0 0 0 3px rgba(0,160,227,0.08) !important;
}}

div[data-testid="stForm"]
div[data-testid="stSelectbox"]
label,
div[data-testid="stForm"]
div[data-testid="stSelectbox"]
[data-testid="stWidgetLabel"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 800 !important;
}}

/* Generate 1 Pager — même style que Apply dans Performance */
div[data-testid="stForm"]
button[kind="primaryFormSubmit"],
div[data-testid="stForm"]
button[data-testid="baseButton-primaryFormSubmit"] {{
  width: 100% !important;
  min-height: 46px !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.46) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  box-shadow:
    0 12px 26px rgba(0,0,0,0.20) !important;
  font-weight: 750 !important;
}}

div[data-testid="stForm"]
button[kind="primaryFormSubmit"]:hover,
div[data-testid="stForm"]
button[data-testid="baseButton-primaryFormSubmit"]:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #004F9F
    ) !important;
  border-color: #38C2FF !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )


def _calendar_chart(
    calendar_data: pd.DataFrame,
    *,
    fund_label: str,
    benchmark_label: str,
    has_benchmark: bool,
    mode: str,
) -> go.Figure:
    figure = go.Figure()

    if calendar_data is None or calendar_data.empty:
        return figure

    fund_legend_label = (
        f"{fund_label} - {mode}"
    )

    figure.add_trace(
        go.Bar(
            x=calendar_data["Year"],
            y=calendar_data["Fund"],
            name=fund_legend_label,
            marker_color=THEME["primary_dark"],
            text=[
                _fmt_pct(value)
                if pd.notna(value)
                else ""
                for value in calendar_data["Fund"]
            ],
            textposition="outside",
            cliponaxis=False,
            hovertemplate=(
                "%{x}<br>"
                + html.escape(fund_label)
                + ": %{y:.2%}<extra></extra>"
            ),
        )
    )

    if (
        has_benchmark
        and "Benchmark" in calendar_data.columns
        and calendar_data["Benchmark"].notna().any()
    ):
        figure.add_trace(
            go.Bar(
                x=calendar_data["Year"],
                y=calendar_data["Benchmark"],
                name=(
                    benchmark_label
                    if benchmark_label
                    else "Benchmark"
                ),
                marker_color=THEME["benchmark"],
                text=[
                    _fmt_pct(value)
                    if pd.notna(value)
                    else ""
                    for value in calendar_data["Benchmark"]
                ],
                textposition="outside",
                cliponaxis=False,
                hovertemplate=(
                    "%{x}<br>"
                    + html.escape(
                        benchmark_label or "Benchmark"
                    )
                    + ": %{y:.2%}<extra></extra>"
                ),
            )
        )

    all_values = pd.concat(
        [
            pd.to_numeric(
                calendar_data["Fund"],
                errors="coerce",
            ),
            pd.to_numeric(
                calendar_data.get(
                    "Benchmark",
                    pd.Series(dtype=float),
                ),
                errors="coerce",
            ),
        ],
        ignore_index=True,
    ).dropna()

    minimum_value = float(all_values.min()) if not all_values.empty else -0.05
    maximum_value = float(all_values.max()) if not all_values.empty else 0.10
    value_span = max(maximum_value - minimum_value, 0.05)

    figure.update_layout(
        template="plotly_white",
        barmode="group",
        bargap=0.32,
        bargroupgap=0.08,
        height=470,
        margin=dict(
            l=45,
            r=20,
            t=30,
            b=65,
        ),
        paper_bgcolor="#FFFFFF",
        plot_bgcolor="#FFFFFF",
        font=dict(
            color="#002060",
            family="Segoe UI, Arial, sans-serif",
        ),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            font=dict(
                color="#002060",
                size=11,
            ),
        ),
        hovermode="x unified",
    )

    figure.update_xaxes(
        title="",
        showgrid=False,
        linecolor="#98A2B3",
        tickfont=dict(
            color="#002060",
            size=11,
        ),
    )

    figure.update_yaxes(
        title="",
        tickformat=".1%",
        range=[
            min(0.0, minimum_value - value_span * 0.20),
            max(0.0, maximum_value + value_span * 0.25),
        ],
        gridcolor="rgba(0,32,96,0.08)",
        zeroline=True,
        zerolinecolor="#98A2B3",
        tickfont=dict(
            color="#002060",
            size=10,
        ),
    )

    return figure


def _build_one_pager_export_component(
    *,
    header_html: str,
    chart: go.Figure,
    export_filename: str,
) -> str:
    """
    Regroupe l'en-tête et le graphique dans un composant HTML unique.

    Fonctions disponibles :
    - plein écran natif ;
    - export PNG de l'intégralité du One Pager.
    """
    safe_filename = re.sub(
        r"[^a-zA-Z0-9_-]+",
        "_",
        export_filename,
    ).strip("_") or "one_pager"

    chart_html = chart.to_html(
        full_html=False,
        include_plotlyjs=True,
        config={
            "displayModeBar": False,
            "displaylogo": False,
            "responsive": True,
        },
        div_id="one-pager-plotly-chart",
    )

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">

<style id="one-pager-component-style">
* {{
  box-sizing: border-box;
}}

html,
body {{
  margin: 0;
  padding: 0;
  width: 100%;
  background: transparent;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.op-component-shell {{
  width: 100%;
  position: relative;
  padding-top: 46px;
}}

.op-actions {{
  position: absolute;
  top: 4px;
  right: 8px;
  z-index: 20;
  display: flex;
  align-items: center;
  gap: 7px;
}}

.op-action-button {{
  width: 34px;
  height: 34px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  background: rgba(14,20,34,0.96);
  color: #F4FAFF;
  border: 1px solid rgba(0,160,227,0.42);
  border-radius: 9px;
  font-size: 15px;
  cursor: pointer;
  box-shadow: 0 8px 18px rgba(0,0,0,0.20);
  transition:
    background 0.15s ease,
    border-color 0.15s ease,
    transform 0.15s ease;
}}

.op-action-button:hover {{
  background: rgba(0,160,227,0.20);
  border-color: rgba(0,160,227,0.75);
  transform: translateY(-1px);
}}

.op-export-content {{
  width: 100%;
  background: #FFFFFF;
  border: 2px solid #1294D1;
  color: #002060;
  overflow: hidden;
}}

.op-sheet {{
  padding: 18px 18px 0;
  background: #FFFFFF;
  color: #002060;
}}

.op-fund-title {{
  margin-bottom: 18px;
  padding: 7px 10px;
  background: #D6EFFB;
  color: #003B69;
  font-size: clamp(1.2rem, 2.4vw, 2rem);
  font-weight: 900;
  text-align: center;
  text-transform: uppercase;
}}

.op-summary-grid {{
  display: grid;
  grid-template-columns: 0.85fr 3.2fr 0.85fr 2.2fr;
  gap: 14px;
  align-items: stretch;
}}

.op-block {{
  min-width: 0;
}}

.op-block-title {{
  min-height: 34px;
  display: flex;
  align-items: center;
  justify-content: center;
  padding: 5px 8px;
  background: #007FAE;
  color: #FFFFFF;
  font-size: 0.98rem;
  font-weight: 900;
  text-align: center;
}}

.op-subheader-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  background: #D9D9D9;
}}

.op-subheader {{
  padding: 4px 5px;
  color: #002060;
  font-size: 0.78rem;
  font-weight: 700;
  text-align: center;
}}

.op-values-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
  margin-top: 18px;
  border: 2px solid #111827;
}}

.op-performance-value {{
  padding: 5px 4px;
  border-right: 1px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 850;
  text-align: center;
}}

.op-performance-value:last-child {{
  border-right: 0;
}}

.op-performance-positive {{
  color: #00B050 !important;
  -webkit-text-fill-color: #00B050 !important;
}}

.op-performance-negative {{
  color: #FF4D4D !important;
  -webkit-text-fill-color: #FF4D4D !important;
}}

.op-performance-neutral {{
  color: #002060 !important;
  -webkit-text-fill-color: #002060 !important;
}}

.op-performance-empty {{
  color: #767A7E !important;
  -webkit-text-fill-color: #767A7E !important;
}}

.op-aum-unit {{
  padding: 4px;
  background: #D9D9D9;
  color: #002060;
  font-size: 0.78rem;
  text-align: center;
}}

.op-aum-value {{
  margin-top: 18px;
  padding: 5px;
  border: 2px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 850;
  text-align: center;
}}

.op-rating-value {{
  min-height: 32px;
  margin-top: 18px;
  padding: 5px;
  border: 2px solid #111827;
  text-align: center;
  white-space: nowrap;
}}

.op-stars {{
  color: #E6325E;
  font-size: 1.08rem;
  letter-spacing: 0.08em;
}}

.op-stars-empty {{
  color: #D9D9D9;
  font-size: 1.08rem;
  letter-spacing: 0.08em;
}}

.op-ranking-grid {{
  display: grid;
  grid-template-columns: repeat(3, minmax(0, 1fr));
}}

.op-ranking-period {{
  padding: 4px;
  background: #D9D9D9;
  color: #002060;
  font-size: 0.78rem;
  font-weight: 700;
  text-align: center;
}}

.op-ranking-value {{
  margin-top: 18px;
  padding: 5px;
  border: 2px solid #111827;
  color: #002060;
  font-size: 0.95rem;
  font-weight: 900;
  text-align: center;
}}

.op-empty {{
  color: #767A7E;
}}

.op-chart-title {{
  width: min(100%, 720px);
  margin-top: 18px;
  padding: 7px 10px;
  background: #D6EFFB;
  color: #003B69;
  font-size: 1rem;
  font-weight: 900;
  text-align: center;
}}

.op-chart-container {{
  width: 100%;
  min-height: 470px;
  padding: 6px 10px 0;
  background: #FFFFFF;
}}

.op-chart-container .plotly-graph-div {{
  width: 100% !important;
}}

.op-export-footnote {{
  padding: 2px 18px 12px;
  background: #FFFFFF;
  color: #475467;
  font-size: 0.72rem;
}}

/* Native full screen */
.op-component-shell:fullscreen {{
  width: 100vw;
  height: 100vh;
  overflow: auto;
  padding: 54px 14px 14px;
  background:
    radial-gradient(
      circle at 12% 10%,
      rgba(0,160,227,0.18),
      transparent 18%
    ),
    linear-gradient(180deg, #0B1220, #111B2D);
}}

.op-component-shell:fullscreen .op-actions {{
  position: fixed;
  top: 12px;
  right: 18px;
}}

.op-component-shell:fullscreen .op-export-content {{
  width: min(1700px, calc(100vw - 28px));
  min-height: calc(100vh - 70px);
  margin: 0 auto;
}}

.op-component-shell:fullscreen .op-chart-container {{
  min-height: 600px;
}}

@media (max-width: 1000px) {{
  .op-summary-grid {{
    grid-template-columns: 1fr 2fr;
  }}
}}
</style>
</head>

<body>
<div class="op-component-shell" id="one-pager-shell">
  <div class="op-actions">
    <button
      type="button"
      class="op-action-button"
      id="one-pager-png"
      title="Export the One Pager as PNG"
    >🖼</button>

    <button
      type="button"
      class="op-action-button"
      id="one-pager-fullscreen"
      title="Full screen"
    >⛶</button>
  </div>

  <div class="op-export-content" id="one-pager-export-content">
    {header_html}

    <div class="op-chart-container">
      {chart_html}
    </div>
  </div>
</div>

<script>
(function () {{
  "use strict";

  const shell = document.getElementById("one-pager-shell");
  const exportContent = document.getElementById(
    "one-pager-export-content"
  );
  const fullscreenButton = document.getElementById(
    "one-pager-fullscreen"
  );
  const pngButton = document.getElementById(
    "one-pager-png"
  );

  function resizePlotly() {{
    const chart = document.getElementById(
      "one-pager-plotly-chart"
    );

    if (
      chart
      && window.Plotly
      && typeof window.Plotly.Plots?.resize === "function"
    ) {{
      window.Plotly.Plots.resize(chart);
    }}
  }}

  fullscreenButton.addEventListener("click", async function () {{
    try {{
      if (!document.fullscreenElement) {{
        await shell.requestFullscreen();
      }} else {{
        await document.exitFullscreen();
      }}
    }} catch (error) {{
      console.warn("Fullscreen unavailable:", error);
    }}

    window.setTimeout(resizePlotly, 150);
  }});

  document.addEventListener("fullscreenchange", function () {{
    fullscreenButton.textContent = document.fullscreenElement
      ? "×"
      : "⛶";

    fullscreenButton.title = document.fullscreenElement
      ? "Exit full screen"
      : "Full screen";

    window.setTimeout(resizePlotly, 150);
  }});

  pngButton.addEventListener("click", async function () {{
    pngButton.disabled = true;
    pngButton.textContent = "…";

    try {{
      const chart = document.getElementById(
        "one-pager-plotly-chart"
      );

      if (!chart || !window.Plotly) {{
        throw new Error("Plotly chart unavailable.");
      }}

      /*
       * Plotly is first converted into a PNG. This avoids SVG
       * foreignObject compatibility issues when the full component
       * is exported.
       */
      const chartDataUrl = await window.Plotly.toImage(
        chart,
        {{
          format: "png",
          width: Math.max(
            1400,
            Math.round(chart.getBoundingClientRect().width)
          ),
          height: 560,
          scale: 2
        }}
      );

      const clone = exportContent.cloneNode(true);

      clone.style.width = "1600px";
      clone.style.minWidth = "1600px";
      clone.style.maxWidth = "1600px";
      clone.style.margin = "0";
      clone.style.background = "#FFFFFF";

      clone.querySelectorAll("script").forEach(function (node) {{
        node.remove();
      }});

      const clonedChart = clone.querySelector(
        ".op-chart-container"
      );

      if (clonedChart) {{
        clonedChart.innerHTML = "";

        const image = document.createElement("img");
        image.src = chartDataUrl;
        image.style.width = "100%";
        image.style.height = "auto";
        image.style.display = "block";

        clonedChart.appendChild(image);
      }}

      const styleText = document.getElementById(
        "one-pager-component-style"
      ).textContent;

      const serializedContent = new XMLSerializer()
        .serializeToString(clone);

      const exportWidth = 1600;
      const exportHeight = 980;

      const svgText = `
        <svg
          xmlns="http://www.w3.org/2000/svg"
          width="${{exportWidth}}"
          height="${{exportHeight}}"
          viewBox="0 0 ${{exportWidth}} ${{exportHeight}}"
        >
          <foreignObject
            x="0"
            y="0"
            width="100%"
            height="100%"
          >
            <div xmlns="http://www.w3.org/1999/xhtml">
              <style>${{styleText}}</style>
              ${{serializedContent}}
            </div>
          </foreignObject>
        </svg>
      `;

      const svgBlob = new Blob(
        [svgText],
        {{ type: "image/svg+xml;charset=utf-8" }}
      );

      const svgUrl = URL.createObjectURL(svgBlob);
      const image = new Image();

      image.onload = function () {{
        const scale = 2;
        const canvas = document.createElement("canvas");

        canvas.width = exportWidth * scale;
        canvas.height = exportHeight * scale;

        const context = canvas.getContext("2d");

        context.scale(scale, scale);
        context.fillStyle = "#FFFFFF";
        context.fillRect(
          0,
          0,
          exportWidth,
          exportHeight
        );
        context.drawImage(
          image,
          0,
          0,
          exportWidth,
          exportHeight
        );

        URL.revokeObjectURL(svgUrl);

        const link = document.createElement("a");
        link.href = canvas.toDataURL("image/png");
        link.download = "{safe_filename}.png";

        document.body.appendChild(link);
        link.click();
        link.remove();

        pngButton.disabled = false;
        pngButton.textContent = "🖼";
      }};

      image.onerror = function () {{
        URL.revokeObjectURL(svgUrl);
        pngButton.disabled = false;
        pngButton.textContent = "🖼";
        console.error("Unable to render One Pager PNG.");
      }};

      image.src = svgUrl;
    }} catch (error) {{
      pngButton.disabled = false;
      pngButton.textContent = "🖼";
      console.error("PNG export error:", error);
    }}
  }});

  window.addEventListener("resize", resizePlotly);
  window.setTimeout(resizePlotly, 300);
}})();
</script>
</body>
</html>"""



# =============================================================================
# RENDERING
# =============================================================================
def _render_one_pager_content(
    *,
    theme: dict[str, str] | None = None,
    amundi_colors: dict[str, str] | None = None,
) -> None:
    del theme
    del amundi_colors

    st.markdown(
        """
<div class="op-hero">
  <div class="op-hero-title">1 Pager</div>
  <div class="op-hero-subtitle">
    Search a fund by name or Decalog code and generate its performance one-pager.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    if not ONE_PAGER_XLSX_PATH.exists():
        st.error(
            f"Fichier introuvable : {ONE_PAGER_XLSX_PATH}"
        )
        return

    try:
        catalog = load_one_pager_catalog(
            str(ONE_PAGER_XLSX_PATH),
            ONE_PAGER_XLSX_PATH.stat().st_mtime,
        )
    except Exception as exc:
        st.error(
            "Impossible de charger le catalogue 1 Pager."
        )
        st.exception(exc)
        return

    if catalog.empty:
        st.warning(
            f"Aucun fonds exploitable dans la feuille "
            f"'{ONE_PAGER_SHEET_NAME}'."
        )
        return

    # -------------------------------------------------------------------------
    # Enrichissement du catalogue Morningstar avec le catalogue All Funds
    # -------------------------------------------------------------------------
    try:
        latest_all_funds_path = Path(
            find_latest_all_funds_file(
                str(ALL_FUNDS_DIR)
            )
        )

        api_catalog = load_all_funds_api_catalog(
            str(latest_all_funds_path),
            latest_all_funds_path.stat().st_mtime,
        )

    except Exception as exc:
        st.error(
            "Impossible de charger le catalogue technique All Funds."
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    if api_catalog.empty:
        st.warning(
            "Le catalogue All Funds ne contient aucun fonds exploitable."
        )
        return

    # Rapprochement principal par ISIN.
    api_by_isin = (
        api_catalog[
            [
                "ISIN",
                "Decalog",
                "Share Code",
                "Currency",
                "Name API",
            ]
        ]
        .drop_duplicates(
            subset=["ISIN"],
            keep="first",
        )
    )

    catalog = catalog.merge(
        api_by_isin[
            [
                "ISIN",
                "Share Code",
                "Currency",
                "Name API",
            ]
        ],
        on="ISIN",
        how="left",
    )

    # Fallback par Decalog lorsque l'ISIN n'a pas permis le rapprochement.
    api_by_decalog = (
        api_catalog[
            [
                "Decalog",
                "Share Code",
                "Currency",
                "Name API",
            ]
        ]
        .loc[
            lambda frame:
            frame["Decalog"].astype(str).str.len().gt(0)
        ]
        .drop_duplicates(
            subset=["Decalog"],
            keep="first",
        )
        .set_index("Decalog")
    )

    missing_share_code = (
        catalog["Share Code"].isna()
        | catalog["Share Code"]
        .astype(str)
        .str.strip()
        .eq("")
    )

    if missing_share_code.any():
        for column in [
            "Share Code",
            "Currency",
            "Name API",
        ]:
            fallback_values = (
                catalog.loc[
                    missing_share_code,
                    "Decalog",
                ]
                .map(api_by_decalog[column])
            )

            catalog.loc[
                missing_share_code,
                column,
            ] = fallback_values

    catalog["Share Code"] = (
        catalog["Share Code"]
        .map(_normalize_excel_code)
    )

    catalog["Currency"] = (
        catalog["Currency"]
        .map(_normalize_currency)
    )

    catalog["Name API"] = (
        catalog["Name API"]
        .map(_clean_text)
    )

    # Name (Share) du fichier All Funds devient le nom affiché.
    catalog["Name"] = catalog["Name API"].where(
        catalog["Name API"].str.len().gt(0),
        catalog["Name"],
    )

    # Écarte les fonds impossibles à appeler avec la nouvelle API.
    catalog = catalog[
        catalog["Share Code"].str.len().gt(0)
        & catalog["Currency"].str.len().eq(3)
    ].copy()

    if catalog.empty:
        st.warning(
            "Aucun fonds du catalogue 1 Pager n'a pu être rapproché "
            "avec un Share Code dans le catalogue All Funds."
        )
        return

    # Reconstruction du libellé après enrichissement.
    catalog["Display"] = (
        catalog["Name"]
        + "  —  "
        + catalog["Decalog"].replace("", "N/A")
        + "  —  "
        + catalog["ISIN"]
    )

    catalog = catalog.sort_values(
        [
            "Name",
            "Decalog",
            "ISIN",
        ],
        kind="stable",
    ).reset_index(drop=True)

    options = catalog["Display"].tolist()
    default_end_date = (
        pd.Timestamp.today().normalize() - BDay(1)
    ).date()

    st.session_state.setdefault(
        "one_pager_active_selection",
        "",
    )
    st.session_state.setdefault(
        "one_pager_active_end_date",
        default_end_date,
    )
    st.session_state.setdefault(
        "one_pager_active_mode",
        "Gross",
    )
    st.session_state.setdefault(
        "one_pager_generated",
        False,
    )

    st.markdown(
        (
            "<div class='op-filter-caption'>"
            f"Source: {_safe_html(ONE_PAGER_XLSX_PATH.name)}"
            f" &nbsp;•&nbsp; Sheet: {_safe_html(ONE_PAGER_SHEET_NAME)}"
            "</div>"
        ),
        unsafe_allow_html=True,
    )

    with st.form(
        "one_pager_filters",
        clear_on_submit=False,
    ):
        selected_display = st.selectbox(
            "Fund name or Decalog",
            options=options,
            index=0,
            key="one_pager_selection_widget",
        )

        mode_col, date_col = st.columns([1, 1])

        with mode_col:
            selected_mode = st.radio(
                "Performance",
                options=["Gross", "Net"],
                horizontal=True,
                key="one_pager_mode_widget",
            )

        with date_col:
            selected_end_date = st.date_input(
                "As-of date",
                value=default_end_date,
                max_value=pd.Timestamp.today().date(),
                key="one_pager_end_date_widget",
            )

        submitted = st.form_submit_button(
            "Generate 1 Pager",
            type="primary",
            use_container_width=True,
        )

    # Doit être exactement à ce niveau d'indentation.
    generation_loader = st.empty()
    if submitted:
        generation_loader.markdown(
            _one_pager_generation_loader_html(),
            unsafe_allow_html=True,
        )
        st.session_state[
            "one_pager_active_selection"
        ] = selected_display
        st.session_state[
            "one_pager_active_end_date"
        ] = selected_end_date
        st.session_state[
            "one_pager_active_mode"
        ] = selected_mode
        st.session_state[
            "one_pager_generated"
        ] = True

    if not st.session_state.get(
        "one_pager_generated",
        False,
    ):
        st.info(
            "Sélectionnez un fonds, une date et le mode "
            "Gross/Net, puis cliquez sur Generate 1 Pager."
        )
        return

    active_selection = st.session_state.get(
        "one_pager_active_selection",
        options[0],
    )

    selected_rows = catalog[
        catalog["Display"].eq(active_selection)
    ]

    if selected_rows.empty:
        st.error(
            "Le fonds sélectionné n’existe plus dans le catalogue."
        )
        return

    fund = selected_rows.iloc[0]

    isin = _normalize_code(
        fund["ISIN"]
    )
    decalog = _normalize_code(
        fund["Decalog"]
    )
    fund_name = _clean_text(
        fund["Name"]
    )
    share_code = _normalize_excel_code(
        fund["Share Code"]
    )
    reference_currency = _normalize_currency(
        fund["Currency"]
    )
    selected_mode = st.session_state.get(
        "one_pager_active_mode",
        "Gross",
    )
    selected_end_date = pd.Timestamp(
        st.session_state.get(
            "one_pager_active_end_date",
            default_end_date,
        )
    ).normalize()

    first_calendar_year = (
        selected_end_date.year
        - ONE_PAGER_HISTORY_YEARS
        + 1
    )

    api_start_date = pd.Timestamp(
        year=first_calendar_year - 1,
        month=12,
        day=31,
    )
    api_request_end_date = selected_end_date

    if not share_code:
        generation_loader.empty()

        st.error(
            f"Aucun Share Code n’est disponible pour le fonds {fund_name}. "
            "L’appel à l’API Performance est impossible."
        )
        return

    try:
        reporting_records = fetch_reporting_records(
            share_code=share_code,
            currency=reference_currency,
            date_from_iso=api_start_date.strftime(
                "%Y-%m-%d"
            ),
            date_to_iso=api_request_end_date.strftime(
                "%Y-%m-%d"
            ),
        )

        performance_data = build_performance_dataframe(
            reporting_records,
            currency=reference_currency,
        )

    except Exception as exc:
        generation_loader.empty()

        st.error(
            "Impossible de récupérer les performances "
            f"depuis l’API pour le Decalog {decalog}."
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    # Suppression du loader local après les appels API Performance/Benchmark.
    generation_loader.empty()


    if performance_data.empty:
        st.warning(
            "L’API n’a retourné aucune performance pour "
            f"le Decalog {decalog}."
        )
        return


    performance_data["clientDate"] = pd.to_datetime(
        performance_data["clientDate"],
        errors="coerce",
    ).dt.normalize()

    performance_data = performance_data[
        performance_data["clientDate"].between(
            api_start_date,
            selected_end_date,
            inclusive="both",
        )
    ].copy()

    if performance_data.empty:
        st.warning(
            "Aucune performance disponible avant la date sélectionnée."
        )
        return

    actual_start_date = pd.Timestamp(
        performance_data["clientDate"].min()
    ).normalize()

    actual_end_date = pd.Timestamp(
        performance_data["clientDate"].max()
    ).normalize()

    aum_value: float | None = None
    aum_currency = reference_currency

    try:
        aum_value, api_aum_currency = fetch_aum_nav(
            decalog_code=decalog,
            as_of_date=selected_end_date,
        )

        if api_aum_currency:
            aum_currency = api_aum_currency

    except Exception as exc:
        if os.environ.get(
            "ONE_PAGER_DEBUG",
            "0",
        ) == "1":
            st.sidebar.warning(
                f"AUM API unavailable: {exc}"
            )

    # navPortfolioLevel est supposé être une valeur absolue.
    # Conversion en millions pour l'affichage.
    aum_meur = (
        aum_value / 1_000_000
        if aum_value is not None
        else None
    )

    aum_display = (
        f"{aum_meur:,.1f}".replace(",", " ")
        if aum_meur is not None
        else "—"
    )

    aum_unit_display = (
        f"M {aum_currency}"
        if aum_currency
        else "M"
    )


    date_gap_days = (
        selected_end_date
        - actual_end_date
    ).days

    # Un décalage normal de un à trois jours peut correspondre à un week-end
    # ou à un jour férié. On avertit uniquement en cas de décalage important.
    if date_gap_days > 5:
        st.warning(
            "La date demandée est le "
            f"{selected_end_date:%d/%m/%Y}, mais la dernière date ouvrée "
            f"retournée par l’API est le {actual_end_date:%d/%m/%Y}. "
            "Les calculs du 1 Pager utilisent cette dernière date disponible."
        )

    fund_column = (
        "grossBase100"
        if selected_mode == "Gross"
        else "netBase100"
    )

    if (
        fund_column not in performance_data.columns
        or performance_data[fund_column].notna().sum() < 2
    ):
        st.warning(
            f"La série {selected_mode} n’est pas disponible "
            "pour ce fonds."
        )
        return

    has_benchmark, benchmark_name = (
        _detect_benchmark(performance_data)
    )

    benchmark_column = (
        "benchmarkValue"
        if has_benchmark
        else None
    )

    horizon_data, visible_periods = _horizon_metrics(
        performance_data,
        fund_column=fund_column,
        benchmark_column=benchmark_column,
        end_date=actual_end_date,
    )

    if not visible_periods:
        st.warning(
            "L’historique disponible ne permet pas de calculer "
            "les performances du One Pager."
        )
        return


    calendar_data = build_calendar_performance(
        performance_data,
        fund_column=fund_column,
        benchmark_column=benchmark_column,
        selected_end_date=actual_end_date,
    )

    metric_type = (
        "Excess Return"
        if has_benchmark
        else "Absolute Return"
    )

    performance_title = (
        f"{selected_mode} {metric_type} "
        f"{_fmt_date(actual_end_date)}"
    )

    rating = int(
        fund.get(
            "Morningstar Rating Value",
            0,
        )
        or 0
    )

    if os.environ.get("ONE_PAGER_DEBUG", "0") == "1":
        st.sidebar.caption(
            "Morningstar raw: "
            f"{fund.get('Morningstar Rating')!r}"
        )
        st.sidebar.caption(
            f"Morningstar normalized: {rating}"
        )


    quartile_1y = _safe_int(
        fund.get("Morningstar Quartile 1Y")
    )
    quartile_3y = _safe_int(
        fund.get("Morningstar Quartile 3Y")
    )
    quartile_5y = _safe_int(
        fund.get("Morningstar Quartile 5Y")
    )

    displayed_values = {
        str(row["Period"]): row["Displayed"]
        for _, row in horizon_data.iterrows()
    }


    period_headers_html = "".join(
        (
            f'<div class="op-subheader">'
            f'{html.escape(str(period["label"]))}'
            f'</div>'
        )
        for period in visible_periods
    )

    period_value_parts: list[str] = []

    for period in visible_periods:
        period_key = str(
            period["key"]
        )

        performance_value = (
            displayed_values.get(
                period_key
            )
        )

        period_value_parts.append(
            '<div class="op-performance-value">'
            f"{_performance_value_html(performance_value)}"
            "</div>"
        )

    period_values_html = "".join(
        period_value_parts
    )

    period_count = max(len(visible_periods), 1)


    quartile_candidates = [
        ("1Y", quartile_1y),
        ("3Y", quartile_3y),
        ("5Y", quartile_5y),
    ]

    # Les données Morningstar ne sont affichées que si un rating existe.
    visible_quartiles = (
        [
            (label, quartile)
            for label, quartile in quartile_candidates
            if quartile is not None
        ]
        if rating > 0
        else []
    )

    rating_block_html = ""

    if rating > 0:
        rating_block_html = (
            f'<div class="op-block">'
            f'<div class="op-block-title">Rating</div>'
            f'<div class="op-aum-unit">&nbsp;</div>'
            f'<div class="op-rating-value">'
            f'{_rating_html(rating)}'
            f'</div>'
            f'</div>'
        )

    ranking_block_html = ""

    if visible_quartiles:
        quartiles_html = "".join(
            _quartile_html(label, quartile)
            for label, quartile in visible_quartiles
        )

        ranking_block_html = (
            f'<div class="op-block">'
            f'<div class="op-block-title">'
            f'Ranking Qtl Morningstar'
            f'</div>'
            f'<div class="op-ranking-grid" '
            f'style="grid-template-columns:repeat('
            f'{len(visible_quartiles)}, minmax(0, 1fr));">'
            f'{quartiles_html}'
            f'</div>'
            f'</div>'
        )




    summary_columns = ["0.85fr", "3.2fr"]

    if rating > 0:
        summary_columns.append("0.85fr")

    if visible_quartiles:
        summary_columns.append("2.2fr")

    summary_grid_style = " ".join(summary_columns)

    one_pager_header_html = (
        f'<div class="op-sheet">'
        f'<div class="op-fund-title">{_safe_html(fund_name)}</div>'

        f'<div class="op-summary-grid" '
        f'style="grid-template-columns:{summary_grid_style};">'

        f'<div class="op-block">'
        f'<div class="op-block-title">AUM</div>'
        f'<div class="op-aum-unit">{html.escape(aum_unit_display)}</div>'
        f'<div class="op-aum-value">{html.escape(aum_display)}</div>'
        f'</div>'


        f'<div class="op-block">'
        f'<div class="op-block-title">'
        f'{html.escape(performance_title)}'
        f'</div>'

        f'<div class="op-subheader-grid" '
        f'style="grid-template-columns:repeat('
        f'{period_count}, minmax(0, 1fr));">'
        f'{period_headers_html}'
        f'</div>'

        f'<div class="op-values-grid" '
        f'style="grid-template-columns:repeat('
        f'{period_count}, minmax(0, 1fr));">'
        f'{period_values_html}'
        f'</div>'
        f'</div>'

        f'{rating_block_html}'
        f'{ranking_block_html}'

        f'</div>'

        f'<div class="op-chart-title">'
        f'{html.escape(selected_mode)} Calendar Performance'
        f'</div>'
        f'</div>'
    )




    chart = _calendar_chart(
        calendar_data,
        fund_label=fund_name,
        benchmark_label=benchmark_name,
        has_benchmark=has_benchmark,
        mode=selected_mode,
    )

    # Le loader disparaît uniquement lorsque la slide et le PPTX
    # sont entièrement prêts à être affichés.
    generation_loader.empty()

    one_pager_component = _build_one_pager_export_component(
        header_html=one_pager_header_html,
        chart=chart,
        export_filename=(
            f"1_pager_{decalog or isin}_{actual_end_date:%Y%m%d}"
        ),
    )

    components.html(
        one_pager_component,
        height=850,
        scrolling=False,
    )

    benchmark_caption = (
        benchmark_name
        if has_benchmark and benchmark_name
        else (
            "Benchmark detected"
            if has_benchmark
            else "No benchmark — absolute return"
        )
    )

    st.markdown(
        f"""
    <div class="op-footnote">
    ISIN: {_safe_html(isin)}
    &nbsp;•&nbsp;
    Decalog: {_safe_html(decalog or "—")}
    &nbsp;•&nbsp;
    Share Code: {_safe_html(share_code)}
    &nbsp;•&nbsp;
    Currency: {_safe_html(reference_currency)}
    &nbsp;•&nbsp;
    API date used: {_fmt_date(actual_end_date)}
    &nbsp;•&nbsp;
    {_safe_html(benchmark_caption)}
    </div>
    """,
        unsafe_allow_html=True,
    )

def _one_pager_generation_loader_html() -> str:
    return """
<div class="op-generation-loader">
  <div class="op-generation-loader-spinner"></div>
  <div class="op-generation-loader-content">
    <div class="op-generation-loader-title">
      Generating 1 Pager
    </div>
    <div class="op-generation-loader-text">
      Loading performance, benchmark and AUM data...
    </div>
  </div>
</div>
"""

def render_one_pager_tab(
    *,
    theme: dict[str, str] | None = None,
    amundi_colors: dict[str, str] | None = None,
) -> None:
    """
    Point d'entrée public appelé par Dashboard.py.

    Le loader de génération est affiché uniquement sous le formulaire
    lorsque l'utilisateur clique sur Generate 1 Pager.
    """
    apply_one_pager_css()

    _render_one_pager_content(
        theme=theme,
        amundi_colors=amundi_colors,
    )

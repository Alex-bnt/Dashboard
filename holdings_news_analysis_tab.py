# file: holdings_news_analysis_tab.py
from __future__ import annotations

import html
import io
import json
import os
import re
import urllib.parse
from collections import Counter
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import requests
import streamlit as st
import streamlit.components.v1 as components
from pandas.tseries.offsets import BDay
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

from performance_tab import (
    PERFORMANCE_XLSX_PATH,
    load_performance_catalog,
)


# =============================================================================
# CONFIGURATION
# =============================================================================

PROJECT_DIR = Path(__file__).resolve().parent

ALTO_HOLDINGS_URL = os.environ.get(
    "HOLDINGS_NEWS_ALTO_URL",
    (
        "http://webalto.sits.credit-agricole.fr/reporting/"
        "nodecorate/transfo.action"
    ),
)

ALTO_REPORT_NAME = os.environ.get(
    "HOLDINGS_NEWS_ALTO_REPORT",
    "PFI_Reporting_Manuelle",
)

ALTO_SCENARIO = os.environ.get(
    "HOLDINGS_NEWS_ALTO_SCENARIO",
    "Vues_Globales",
)

ALTO_VIEW = os.environ.get(
    "HOLDINGS_NEWS_ALTO_VIEW",
    "Ligne a Ligne",
)

ALPHAVANTAGE_NEWS_URL = os.environ.get(
    "ALPHAVANTAGE_NEWS_URL",
    "https://www.alphavantage.co/query",
)

# Il est préférable de définir ALPHAVANTAGE_API_KEY dans les variables
# d'environnement. La valeur fournie est conservée ici comme fallback.
ALPHAVANTAGE_API_KEY = os.environ.get(
    "ALPHAVANTAGE_API_KEY",
    "MZI81MK0JBV037XV",
)

ALTO_CONNECT_TIMEOUT = int(
    os.environ.get(
        "HOLDINGS_NEWS_ALTO_CONNECT_TIMEOUT",
        "10",
    )
)

ALTO_READ_TIMEOUT = int(
    os.environ.get(
        "HOLDINGS_NEWS_ALTO_READ_TIMEOUT",
        "120",
    )
)

ALPHAVANTAGE_CONNECT_TIMEOUT = int(
    os.environ.get(
        "ALPHAVANTAGE_CONNECT_TIMEOUT",
        "10",
    )
)

ALPHAVANTAGE_READ_TIMEOUT = int(
    os.environ.get(
        "ALPHAVANTAGE_READ_TIMEOUT",
        "60",
    )
)

NEWS_LIMIT_PER_ISSUER = min(
    int(
        os.environ.get(
            "HOLDINGS_NEWS_LIMIT_PER_ISSUER",
            "200",
        )
    ),
    1000,
)

TOP_ISSUERS_COUNT = 10

LEGAL_SUFFIXES_PATTERN = re.compile(
    r"\b("
    r"plc|inc|incorporated|corp|corporation|company|co|"
    r"ltd|limited|llc|sa|sas|spa|ag|nv|bv|se|group|"
    r"holdings|holding|international|the"
    r")\b",
    flags=re.IGNORECASE,
)

THEME = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "accent": "#39B2B6",
    "success": "#33C481",
    "danger": "#FF6B6B",
    "warning": "#F59E0B",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.70)",
    "muted2": "rgba(244,250,255,0.54)",
    "bg": "#0B1220",
    "bg2": "#111B2D",
    "panel": "rgba(11,17,30,0.94)",
    "border": "rgba(0,160,227,0.22)",
}


# =============================================================================
# DATA MODELS
# =============================================================================

@dataclass(frozen=True)
class FundOption:
    fund_name: str
    portfolio_code: str

    @property
    def label(self) -> str:
        return (
            f"{self.fund_name}  —  "
            f"{self.portfolio_code}"
        )


@dataclass(frozen=True)
class HoldingsColumns:
    ticker: str
    issuer: str
    weight: str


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


def _normalized_column(value: Any) -> str:
    text = _clean_text(value).casefold()

    return re.sub(
        r"[^a-z0-9]+",
        "",
        text,
    )


def _flatten_column_name(column: Any) -> str:
    if isinstance(column, tuple):
        values = [
            _clean_text(value)
            for value in column
            if _clean_text(value)
            and not _clean_text(value).lower().startswith(
                "unnamed"
            )
        ]

        return " | ".join(
            dict.fromkeys(values)
        )

    return _clean_text(column)


def _safe_filename(value: str) -> str:
    output = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        str(value),
    ).strip("_")

    return output[:80] or "holdings_news"


def _default_analysis_date() -> pd.Timestamp:
    return (
        pd.Timestamp.today().normalize()
        - BDay(1)
    ).normalize()


def _format_percent(value: Any) -> str:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return "—"

    if not np.isfinite(numeric):
        return "—"

    return f"{numeric:.2%}"


def _parse_numeric_weight(value: Any) -> float:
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

    text = (
        str(value)
        .replace("\xa0", "")
        .replace(" ", "")
        .strip()
    )

    if not text:
        return np.nan

    is_percentage = "%" in text

    text = re.sub(
        r"[^0-9,\.\-]",
        "",
        text,
    )

    if not text:
        return np.nan

    if "," in text and "." not in text:
        text = text.replace(",", ".")
    else:
        text = text.replace(",", "")

    try:
        numeric = float(text)
    except ValueError:
        return np.nan

    if is_percentage:
        numeric /= 100.0

    return numeric


def _normalize_weight_series(
    source: pd.Series,
) -> pd.Series:
    parsed = source.map(
        _parse_numeric_weight
    )

    original_text = source.astype(
        "string"
    ).fillna("")

    percentage_ratio = (
        original_text.str.contains(
            "%",
            regex=False,
        ).mean()
        if len(original_text)
        else 0.0
    )

    # Si les valeurs n'incluent pas le symbole %, certains exports ALTO
    # renvoient des points de pourcentage : 0.35 signifie alors 0.35 %.
    # La somme de toutes les positions permet de détecter ce format.
    total_absolute = parsed.abs().sum(
        min_count=1
    )

    if (
        percentage_ratio < 0.5
        and pd.notna(total_absolute)
        and total_absolute > 2.0
    ):
        parsed = parsed / 100.0

    return pd.to_numeric(
        parsed,
        errors="coerce",
    )


def _format_news_date(value: Any) -> str:
    parsed = pd.to_datetime(
        value,
        errors="coerce",
        utc=True,
    )

    if pd.isna(parsed):
        return "—"

    return pd.Timestamp(parsed).strftime(
        "%d/%m/%Y %H:%M"
    )


# =============================================================================
# HTTP
# =============================================================================

@st.cache_resource
def _http_session() -> requests.Session:
    session = requests.Session()

    retry = Retry(
        total=2,
        connect=2,
        read=1,
        backoff_factor=0.35,
        status_forcelist=(
            429,
            500,
            502,
            503,
            504,
        ),
        allowed_methods=frozenset({"GET"}),
        raise_on_status=False,
    )

    adapter = HTTPAdapter(
        max_retries=retry,
        pool_connections=16,
        pool_maxsize=16,
    )

    session.mount(
        "http://",
        adapter,
    )
    session.mount(
        "https://",
        adapter,
    )

    session.headers.update(
        {
            "User-Agent": (
                "Mozilla/5.0 "
                "(Alpha Fixed Income Dashboard)"
            ),
            "Accept": (
                "text/html,application/xhtml+xml,"
                "application/json"
            ),
        }
    )

    return session


# =============================================================================
# FUND CATALOG
# =============================================================================

@st.cache_data(show_spinner=False)
def load_holdings_news_fund_options(
    path_str: str,
    mtime: float,
) -> list[FundOption]:
    catalog = load_performance_catalog(
        path_str,
        mtime,
    )

    if catalog is None or catalog.empty:
        return []

    required_columns = {
        "Fund",
        "Decalog shareclass code",
    }

    if not required_columns.issubset(
        catalog.columns
    ):
        return []

    options: list[FundOption] = []
    seen_codes: set[str] = set()

    for _, row in catalog.iterrows():
        fund_name = _clean_text(
            row.get("Fund")
        )
        portfolio_code = _clean_text(
            row.get(
                "Decalog shareclass code"
            )
        ).upper()

        if (
            not fund_name
            or not portfolio_code
            or portfolio_code in seen_codes
        ):
            continue

        seen_codes.add(portfolio_code)

        options.append(
            FundOption(
                fund_name=fund_name,
                portfolio_code=portfolio_code,
            )
        )

    return sorted(
        options,
        key=lambda item: (
            item.fund_name.casefold(),
            item.portfolio_code,
        ),
    )


# =============================================================================
# ALTO HOLDINGS
# =============================================================================

def build_alto_holdings_url(
    portfolio_code: str,
    analysis_date: pd.Timestamp,
) -> str:
    params = {
        "report": ALTO_REPORT_NAME,
        "date": pd.Timestamp(
            analysis_date
        ).strftime("%Y%m%d"),
        "scenario": ALTO_SCENARIO,
        "occurrence": portfolio_code,
        "view": ALTO_VIEW,
        "format": "html",
        "expand": "-2",
    }

    return (
        f"{ALTO_HOLDINGS_URL}?"
        f"{urllib.parse.urlencode(params)}"
    )


def _find_holdings_columns(
    frame: pd.DataFrame,
) -> HoldingsColumns | None:
    normalized = {
        str(column): _normalized_column(
            column
        )
        for column in frame.columns
    }

    ticker_column: str | None = None
    issuer_column: str | None = None
    weight_column: str | None = None

    for column, normalized_name in normalized.items():
        if (
            ticker_column is None
            and "tickercorp" in normalized_name
        ):
            ticker_column = column

        if (
            issuer_column is None
            and normalized_name == "issuer"
        ):
            issuer_column = column

        if (
            weight_column is None
            and "wghtptf" in normalized_name
        ):
            weight_column = column

    if issuer_column is None:
        for column, normalized_name in normalized.items():
            if "issuer" in normalized_name:
                issuer_column = column
                break

    if weight_column is None:
        for column, normalized_name in normalized.items():
            if (
                "weightptf" in normalized_name
                or "weightportfolio" in normalized_name
            ):
                weight_column = column
                break

    if (
        ticker_column is None
        or issuer_column is None
        or weight_column is None
    ):
        return None

    return HoldingsColumns(
        ticker=ticker_column,
        issuer=issuer_column,
        weight=weight_column,
    )


def _prepare_html_table(
    table: pd.DataFrame,
) -> pd.DataFrame:
    """
    Prépare un tableau HTML ALTO.

    Structure ALTO attendue :
    - ligne 1 : titre du rapport ;
    - ligne 2 : groupes de colonnes ;
    - ligne 3 : noms réels des colonnes ;
    - ligne 4 : total ;
    - ligne 5 et suivantes : holdings.

    La fonction détecte dynamiquement la ligne contenant :
    - Ticker corp ;
    - Wght% (PTF) ;
    - Issuer.

    Elle reste compatible avec un tableau dont les en-têtes auraient déjà
    été correctement détectés par pandas.
    """
    if table is None or table.empty:
        return pd.DataFrame()

    frame = table.copy()

    frame = (
        frame.dropna(axis=0, how="all")
        .dropna(axis=1, how="all")
        .reset_index(drop=True)
    )

    if frame.empty:
        return frame

    def make_unique_columns(
        raw_columns: list[Any],
    ) -> list[str]:
        output: list[str] = []
        counts: dict[str, int] = {}

        for column_index, raw_column in enumerate(raw_columns):
            column_name = _flatten_column_name(
                raw_column
            )

            if not column_name:
                column_name = (
                    f"Column {column_index + 1}"
                )

            count = counts.get(
                column_name,
                0,
            )

            counts[column_name] = count + 1

            output.append(
                column_name
                if count == 0
                else f"{column_name} ({count + 1})"
            )

        return output

    # Vérifie d'abord si pandas a déjà correctement identifié les en-têtes.
    existing_columns = make_unique_columns(
        list(frame.columns)
    )

    existing_normalized = {
        _normalized_column(column)
        for column in existing_columns
    }

    already_has_ticker = any(
        "tickercorp" in column
        for column in existing_normalized
    )

    already_has_issuer = any(
        column == "issuer"
        or "issuer" in column
        for column in existing_normalized
    )

    already_has_weight = any(
        "wghtptf" in column
        or "weightptf" in column
        for column in existing_normalized
    )

    if (
        already_has_ticker
        and already_has_issuer
        and already_has_weight
    ):
        frame.columns = existing_columns

        return (
            frame.dropna(axis=0, how="all")
            .reset_index(drop=True)
        )

    # Recherche de la vraie ligne d'en-tête dans les premières lignes.
    header_row_index: int | None = None

    maximum_rows_to_scan = min(
        len(frame),
        12,
    )

    for row_index in range(
        maximum_rows_to_scan
    ):
        normalized_values = [
            _normalized_column(value)
            for value in frame.iloc[
                row_index
            ].tolist()
        ]

        has_ticker = any(
            "tickercorp" in value
            for value in normalized_values
        )

        has_issuer = any(
            value == "issuer"
            or "issuer" in value
            for value in normalized_values
        )

        has_weight = any(
            "wghtptf" in value
            or "weightptf" in value
            for value in normalized_values
        )

        if (
            has_ticker
            and has_issuer
            and has_weight
        ):
            header_row_index = row_index
            break

    # Fallback correspondant à la structure précisée :
    # ligne 3 du tableau HTML = index pandas 2.
    if header_row_index is None:
        if len(frame) <= 2 or frame.shape[1] < 28:
            return frame

        header_row_index = 2

    raw_headers = frame.iloc[
        header_row_index
    ].tolist()

    headers = make_unique_columns(
        raw_headers
    )

    # Toutes les lignes après l'en-tête sont conservées.
    # La ligne Total sera supprimée lors du nettoyage.
    data = frame.iloc[
        header_row_index + 1:
    ].copy()

    data.columns = headers

    data = (
        data.dropna(axis=0, how="all")
        .reset_index(drop=True)
    )

    return data

def _select_holdings_table(
    tables: list[pd.DataFrame],
) -> tuple[pd.DataFrame, HoldingsColumns]:
    """
    Sélectionne le tableau ALTO contenant les holdings.

    La préparation détecte automatiquement la troisième ligne comme ligne
    d'en-tête lorsqu'elle contient Ticker corp, Wght% (PTF) et Issuer.
    """
    best_frame: pd.DataFrame | None = None
    best_columns: HoldingsColumns | None = None
    best_score = -1

    detected_columns: list[str] = []

    for table in tables:
        if table is None or table.empty:
            continue

        frame = _prepare_html_table(
            table
        )

        if frame.empty:
            continue

        detected_columns.extend(
            str(column)
            for column in frame.columns
        )

        columns = _find_holdings_columns(
            frame
        )

        if columns is None:
            continue

        # Favorise les tableaux contenant beaucoup de lignes exploitables.
        issuer_values = (
            frame[columns.issuer]
            .map(_clean_text)
        )

        usable_rows = int(
            issuer_values.str.len().gt(0).sum()
        )

        score = (
            usable_rows * 100
            + len(frame)
        )

        if score > best_score:
            best_frame = frame
            best_columns = columns
            best_score = score

    if (
        best_frame is None
        or best_columns is None
    ):
        unique_columns = list(
            dict.fromkeys(
                detected_columns
            )
        )

        raise ValueError(
            "Unable to identify the ALTO holdings table. "
            "Expected columns: Ticker corp, Issuer and Wght% (PTF). "
            f"Detected columns after header analysis: "
            f"{unique_columns[:60]}"
        )

    return (
        best_frame,
        best_columns,
    )


@st.cache_data(
    show_spinner=False,
    ttl=12 * 3600,
    max_entries=128,
)
def fetch_alto_holdings(
    portfolio_code: str,
    date_yyyymmdd: str,
) -> tuple[pd.DataFrame, str]:
    analysis_date = pd.to_datetime(
        date_yyyymmdd,
        format="%Y%m%d",
        errors="raise",
    )

    url = build_alto_holdings_url(
        portfolio_code=portfolio_code,
        analysis_date=analysis_date,
    )

    response = _http_session().get(
        url,
        timeout=(
            ALTO_CONNECT_TIMEOUT,
            ALTO_READ_TIMEOUT,
        ),
    )

    if response.status_code >= 400:
        raise RuntimeError(
            f"ALTO returned HTTP "
            f"{response.status_code}."
        )

    response_text = response.text or ""

    if not response_text.strip():
        raise RuntimeError(
            "ALTO returned an empty response."
        )

    lower_response = response_text.casefold()

    if (
        "<form" in lower_response
        and (
            "login" in lower_response
            or "password" in lower_response
        )
    ):
        raise PermissionError(
            "ALTO returned an authentication page. "
            "Check your network access and ALTO session."
        )

    try:
        tables = pd.read_html(
            io.StringIO(response_text),
            header=None,
            displayed_only=False,
        )
    except ValueError as exc:
        raise ValueError(
            "No HTML table was found in the ALTO response."
        ) from exc

    holdings, columns = _select_holdings_table(
        tables
    )

    output = holdings[
        [
            columns.ticker,
            columns.issuer,
            columns.weight,
        ]
    ].copy()

    output.columns = [
        "Ticker Corp",
        "Issuer",
        "Weight",
    ]

    output["Ticker Corp"] = (
        output["Ticker Corp"]
        .map(_clean_text)
        .str.upper()
    )

    output["Issuer"] = output[
        "Issuer"
    ].map(_clean_text)

    output["Weight"] = (
        _normalize_weight_series(
            output["Weight"]
        )
    )

    # Suppression de la ligne Total située immédiatement après les en-têtes,
    # ainsi que des éventuelles lignes techniques ALTO.
    normalized_issuer = (
        output["Issuer"]
        .map(_clean_text)
        .str.casefold()
    )

    normalized_ticker = (
        output["Ticker Corp"]
        .map(_clean_text)
        .str.casefold()
    )

    total_labels = {
        "total",
        "grand total",
        "portfolio",
        "total portfolio",
    }

    output = output[
        output["Issuer"].str.len().gt(0)
        & output["Weight"].notna()
        & ~normalized_issuer.isin(total_labels)
        & ~normalized_ticker.isin(total_labels)
    ].copy()

    # Une ligne holding doit avoir au minimum un émetteur et un poids.
    output = output[
        output["Issuer"].ne("Issuer")
    ].copy()

    return (
        output.reset_index(drop=True),
        url,
    )


def build_top_issuers(
    holdings: pd.DataFrame,
) -> pd.DataFrame:
    """
    Agrège Wght% (PTF) uniquement pour les lignes possédant un Ticker Corp.

    Le regroupement principal est effectué par Ticker Corp. Le nom d'émetteur
    retenu est le nom le plus fréquent pour ce ticker.
    """
    empty_result = pd.DataFrame(
        columns=[
            "Rank",
            "Ticker Corp",
            "Issuer",
            "Weight",
            "Lines",
        ]
    )

    if holdings is None or holdings.empty:
        return empty_result

    prepared = holdings.copy()

    prepared["Ticker Corp"] = (
        prepared["Ticker Corp"]
        .map(_clean_text)
        .str.upper()
    )

    prepared["Issuer"] = (
        prepared["Issuer"]
        .map(_clean_text)
    )

    prepared["Weight"] = pd.to_numeric(
        prepared["Weight"],
        errors="coerce",
    )

    invalid_tickers = {
        "",
        "N/A",
        "NA",
        "NAN",
        "NONE",
        "-",
        "—",
        "TOTAL",
        "GRAND TOTAL",
        "PORTFOLIO",
    }

    # Ne conserver que les lignes possédant réellement un ticker.
    prepared = prepared[
        prepared["Ticker Corp"].notna()
        & ~prepared["Ticker Corp"].isin(invalid_tickers)
        & prepared["Issuer"].str.len().gt(0)
        & prepared["Weight"].notna()
    ].copy()

    if prepared.empty:
        return empty_result

    def representative_issuer(
        values: pd.Series,
    ) -> str:
        cleaned_values = [
            _clean_text(value)
            for value in values
            if _clean_text(value)
        ]

        if not cleaned_values:
            return "—"

        return Counter(
            cleaned_values
        ).most_common(1)[0][0]

    aggregated = (
        prepared.groupby(
            "Ticker Corp",
            as_index=False,
            dropna=False,
        )
        .agg(
            Issuer=(
                "Issuer",
                representative_issuer,
            ),
            Weight=(
                "Weight",
                "sum",
            ),
            Lines=(
                "Issuer",
                "size",
            ),
        )
        .sort_values(
            "Weight",
            ascending=False,
            na_position="last",
        )
        .head(TOP_ISSUERS_COUNT)
        .reset_index(drop=True)
    )

    aggregated.insert(
        0,
        "Rank",
        range(1, len(aggregated) + 1),
    )

    return aggregated

# =============================================================================
# ALPHA VANTAGE NEWS
# =============================================================================

def _alpha_vantage_ticker(
    ticker_corp: str,
) -> str:
    ticker = _clean_text(
        ticker_corp
    ).upper()

    if not ticker or ticker == "N/A":
        return ""

    # Les tickers ALTO peuvent parfois contenir un suffixe Bloomberg.
    ticker = ticker.split()[0]

    return re.sub(
        r"[^A-Z0-9.\-:]",
        "",
        ticker,
    )


def _issuer_search_terms(
    issuer: str,
) -> list[str]:
    """
    Produit plusieurs variantes raisonnablement strictes du nom.

    Exemple :
      BNP PARIBAS SA
      -> BNP PARIBAS SA
      -> BNP PARIBAS
    """
    issuer_name = _clean_text(issuer)

    if not issuer_name:
        return []

    terms: list[str] = [
        issuer_name,
    ]

    simplified = LEGAL_SUFFIXES_PATTERN.sub(
        " ",
        issuer_name,
    )

    simplified = re.sub(
        r"[^A-Za-z0-9]+",
        " ",
        simplified,
    )

    simplified = re.sub(
        r"\s+",
        " ",
        simplified,
    ).strip()

    if (
        len(simplified) >= 4
        and simplified.casefold()
        != issuer_name.casefold()
    ):
        terms.append(simplified)

    # Pour les noms composés, ajoute les deux premiers mots significatifs.
    significant_tokens = [
        token
        for token in simplified.split()
        if len(token) >= 3
    ]

    if len(significant_tokens) >= 2:
        short_name = " ".join(
            significant_tokens[:2]
        )

        if len(short_name) >= 5:
            terms.append(short_name)

    return list(
        dict.fromkeys(
            term
            for term in terms
            if term
        )
    )


def _news_contains_issuer(
    news_item: dict[str, Any],
    issuer: str,
) -> bool:
    haystack = " ".join(
        [
            _clean_text(
                news_item.get("title")
            ),
            _clean_text(
                news_item.get("summary")
            ),
        ]
    ).casefold()

    if not haystack:
        return False

    for term in _issuer_search_terms(
        issuer
    ):
        normalized_term = term.casefold()

        if normalized_term in haystack:
            return True

    return False


def _parse_alpha_vantage_time(
    value: Any,
) -> pd.Timestamp:
    text = _clean_text(value)

    if not text:
        return pd.NaT

    parsed = pd.to_datetime(
        text,
        format="%Y%m%dT%H%M%S",
        errors="coerce",
        utc=True,
    )

    if pd.isna(parsed):
        parsed = pd.to_datetime(
            text,
            errors="coerce",
            utc=True,
        )

    return parsed


def _ticker_relevance_score(
    item: dict[str, Any],
    ticker: str,
) -> float:
    ticker_sentiment = item.get(
        "ticker_sentiment",
        [],
    )

    if not isinstance(
        ticker_sentiment,
        list,
    ):
        return np.nan

    normalized_ticker = ticker.casefold()

    for ticker_item in ticker_sentiment:
        if not isinstance(
            ticker_item,
            dict,
        ):
            continue

        item_ticker = _clean_text(
            ticker_item.get("ticker")
        ).casefold()

        if item_ticker != normalized_ticker:
            continue

        try:
            return float(
                ticker_item.get(
                    "relevance_score",
                    np.nan,
                )
            )
        except (TypeError, ValueError):
            return np.nan

    return np.nan

def _issuer_tokens(value: str) -> set[str]:
    """
    Produit les mots significatifs d'un nom d'émetteur pour comparer
    le nom ALTO aux résultats SYMBOL_SEARCH d'Alpha Vantage.
    """
    text = _clean_text(value).casefold()

    text = LEGAL_SUFFIXES_PATTERN.sub(
        " ",
        text,
    )

    text = re.sub(
        r"[^a-z0-9]+",
        " ",
        text,
    )

    ignored_words = {
        "bank",
        "banco",
        "banque",
        "finance",
        "financial",
        "holding",
        "holdings",
        "international",
        "group",
        "company",
        "corporation",
    }

    return {
        token
        for token in text.split()
        if len(token) >= 3
        and token not in ignored_words
    }


def _symbol_candidate_score(
    issuer: str,
    candidate: dict[str, Any],
) -> float:
    """
    Classe les résultats SYMBOL_SEARCH selon :
    - la proximité entre le nom ALTO et le nom Alpha Vantage ;
    - le matchScore fourni par Alpha Vantage ;
    - le type d'actif.
    """
    candidate_name = _clean_text(
        candidate.get("2. name")
    )

    issuer_tokens = _issuer_tokens(issuer)
    candidate_tokens = _issuer_tokens(candidate_name)

    if issuer_tokens:
        overlap_score = (
            len(issuer_tokens & candidate_tokens)
            / len(issuer_tokens)
        )
    else:
        overlap_score = 0.0

    try:
        alpha_match_score = float(
            candidate.get("9. matchScore", 0.0)
        )
    except (TypeError, ValueError):
        alpha_match_score = 0.0

    asset_type = _clean_text(
        candidate.get("3. type")
    ).casefold()

    type_bonus = (
        0.10
        if asset_type in {
            "equity",
            "stock",
        }
        else 0.0
    )

    return (
        overlap_score * 0.70
        + alpha_match_score * 0.20
        + type_bonus
    )


@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def resolve_alpha_vantage_symbol(
    issuer: str,
    ticker_corp: str,
    api_key: str,
) -> tuple[str, str | None]:
    """
    Convertit un Ticker Corp ALTO/Bloomberg en symbole Alpha Vantage.

    Alpha Vantage SYMBOL_SEARCH est interrogé avec le nom de l'émetteur.
    """
    issuer = _clean_text(issuer)
    ticker_corp = _clean_text(ticker_corp).upper()

    if not issuer:
        return "", "Issuer name is empty."

    params = {
        "function": "SYMBOL_SEARCH",
        "keywords": issuer,
        "apikey": api_key,
    }

    response = _http_session().get(
        ALPHAVANTAGE_NEWS_URL,
        params=params,
        timeout=(
            ALPHAVANTAGE_CONNECT_TIMEOUT,
            ALPHAVANTAGE_READ_TIMEOUT,
        ),
    )

    if response.status_code >= 400:
        return (
            "",
            f"SYMBOL_SEARCH HTTP {response.status_code}.",
        )

    try:
        payload = response.json()
    except ValueError:
        return (
            "",
            "SYMBOL_SEARCH returned invalid JSON.",
        )

    if not isinstance(payload, dict):
        return (
            "",
            "Unexpected SYMBOL_SEARCH response.",
        )

    api_message = (
        payload.get("Information")
        or payload.get("Note")
        or payload.get("Error Message")
    )

    matches = payload.get(
        "bestMatches",
        [],
    )

    if not isinstance(matches, list):
        matches = []

    valid_matches: list[
        tuple[float, str, str]
    ] = []

    for candidate in matches:
        if not isinstance(candidate, dict):
            continue

        symbol = _clean_text(
            candidate.get("1. symbol")
        ).upper()

        candidate_name = _clean_text(
            candidate.get("2. name")
        )

        if not symbol:
            continue

        score = _symbol_candidate_score(
            issuer,
            candidate,
        )

        valid_matches.append(
            (
                score,
                symbol,
                candidate_name,
            )
        )

    if not valid_matches:
        return (
            "",
            _clean_text(api_message)
            or (
                "No Alpha Vantage symbol found for "
                f"{issuer} ({ticker_corp})."
            ),
        )

    valid_matches.sort(
        key=lambda item: item[0],
        reverse=True,
    )

    best_score, best_symbol, best_name = (
        valid_matches[0]
    )

    if best_score < 0.25:
        return (
            "",
            (
                "No sufficiently reliable Alpha Vantage symbol "
                f"for {issuer}. Best candidate: "
                f"{best_symbol} / {best_name} "
                f"(score {best_score:.2f})."
            ),
        )

    return best_symbol, None

@st.cache_data(
    show_spinner=False,
    ttl=24 * 3600,
    max_entries=512,
)
def fetch_issuer_news(
    ticker_corp: str,
    issuer: str,
    api_key: str,
    limit: int = NEWS_LIMIT_PER_ISSUER,
) -> tuple[pd.DataFrame, str | None]:
    """
    Recherche les news Alpha Vantage d'un émetteur.

    Étapes :
    1. résolution du ticker ALTO via SYMBOL_SEARCH ;
    2. appel NEWS_SENTIMENT avec le symbole Alpha Vantage ;
    3. conservation stricte des articles dont le titre ou le résumé
       mentionne le nom de l'émetteur.
    """
    issuer = _clean_text(issuer)
    ticker_corp = _clean_text(
        ticker_corp
    ).upper()

    alpha_symbol, symbol_error = (
        resolve_alpha_vantage_symbol(
            issuer=issuer,
            ticker_corp=ticker_corp,
            api_key=api_key,
        )
    )

    if not alpha_symbol:
        return pd.DataFrame(), symbol_error

    params = {
        "function": "NEWS_SENTIMENT",
        "tickers": alpha_symbol,
        "sort": "LATEST",
        "limit": max(
            1,
            min(int(limit), 1000),
        ),
        "apikey": api_key,
    }

    response = _http_session().get(
        ALPHAVANTAGE_NEWS_URL,
        params=params,
        timeout=(
            ALPHAVANTAGE_CONNECT_TIMEOUT,
            ALPHAVANTAGE_READ_TIMEOUT,
        ),
    )

    if response.status_code >= 400:
        return (
            pd.DataFrame(),
            (
                f"NEWS_SENTIMENT HTTP "
                f"{response.status_code} for "
                f"symbol {alpha_symbol}."
            ),
        )

    try:
        payload = response.json()
    except ValueError:
        return (
            pd.DataFrame(),
            "NEWS_SENTIMENT returned invalid JSON.",
        )

    if not isinstance(payload, dict):
        return (
            pd.DataFrame(),
            "Unexpected NEWS_SENTIMENT response.",
        )

    api_message = (
        payload.get("Information")
        or payload.get("Note")
        or payload.get("Error Message")
    )

    feed = payload.get("feed", [])

    if not isinstance(feed, list):
        feed = []

    rows: list[dict[str, Any]] = []

    for item in feed:
        if not isinstance(item, dict):
            continue

        # Exigence métier : le nom de l'émetteur doit être présent
        # dans le titre ou dans le résumé.
        if not _news_contains_issuer(
            item,
            issuer,
        ):
            continue

        try:
            sentiment_score = float(
                item.get(
                    "overall_sentiment_score",
                    np.nan,
                )
            )
        except (TypeError, ValueError):
            sentiment_score = np.nan

        rows.append(
            {
                "Published": _parse_alpha_vantage_time(
                    item.get("time_published")
                ),
                "Title": _clean_text(
                    item.get("title")
                ),
                "Summary": _clean_text(
                    item.get("summary")
                ),
                "Source": _clean_text(
                    item.get("source")
                ),
                "URL": _clean_text(
                    item.get("url")
                ),
                "Sentiment": sentiment_score,
                "Sentiment label": _clean_text(
                    item.get(
                        "overall_sentiment_label"
                    )
                ),
                "Relevance": _ticker_relevance_score(
                    item,
                    alpha_symbol,
                ),
                "Topics": item.get(
                    "topics",
                    [],
                ),
                "Alpha Vantage symbol": alpha_symbol,
            }
        )

    output = pd.DataFrame(rows)

    if not output.empty:
        output = (
            output.sort_values(
                [
                    "Published",
                    "Relevance",
                ],
                ascending=[
                    False,
                    False,
                ],
                na_position="last",
            )
            .drop_duplicates(
                subset=[
                    "Title",
                    "URL",
                ],
                keep="first",
            )
            .reset_index(drop=True)
        )

    if output.empty:
        message = (
            _clean_text(api_message)
            or (
                f"Alpha Vantage returned news for {alpha_symbol}, "
                f"but none explicitly mentioned {issuer} "
                "in the title or summary."
            )
        )
    else:
        message = (
            f"Resolved Alpha Vantage symbol: {alpha_symbol}."
        )

    return output, message


# =============================================================================
# NEWS ANALYSIS
# =============================================================================

def _extract_topic_names(
    news: pd.DataFrame,
) -> list[str]:
    topics: list[str] = []

    if news is None or news.empty:
        return topics

    for value in news.get(
        "Topics",
        pd.Series(dtype=object),
    ):
        if not isinstance(value, list):
            continue

        for topic in value:
            if not isinstance(topic, dict):
                continue

            topic_name = _clean_text(
                topic.get("topic")
            )

            if topic_name:
                topics.append(topic_name)

    counts = Counter(topics)

    return [
        topic
        for topic, _ in counts.most_common(3)
    ]


def _sentiment_label(
    score: float | None,
) -> tuple[str, str]:
    if (
        score is None
        or pd.isna(score)
    ):
        return "Neutral / insufficient data", "neutral"

    if score >= 0.15:
        return "Positive", "positive"

    if score <= -0.15:
        return "Negative", "negative"

    return "Neutral", "neutral"


def build_issuer_commentary(
    issuer: str,
    news: pd.DataFrame,
    api_message: str | None = None,
) -> dict[str, Any]:
    if news is None or news.empty:
        return {
            "sentiment": "No relevant news",
            "sentiment_class": "neutral",
            "commentary": (
                "No recent Alpha Vantage article explicitly mentioning "
                f"{issuer} was identified."
            ),
            "news_count": 0,
            "recent_7d": 0,
            "recent_30d": 0,
            "topics": [],
        }

    now = pd.Timestamp.now(tz="UTC")

    published = pd.to_datetime(
        news["Published"],
        errors="coerce",
        utc=True,
    )

    recent_7d = int(
        (
            published
            >= now - pd.Timedelta(days=7)
        ).sum()
    )

    recent_30d = int(
        (
            published
            >= now - pd.Timedelta(days=30)
        ).sum()
    )

    scores = pd.to_numeric(
        news["Sentiment"],
        errors="coerce",
    ).dropna()

    weighted_news = news[
        news["Sentiment"].notna()
    ].copy()

    if not weighted_news.empty:
        weights = pd.to_numeric(
            weighted_news["Relevance"],
            errors="coerce",
        ).fillna(1.0)

        weights = weights.clip(
            lower=0.05,
        )

        weighted_score = float(
            np.average(
                pd.to_numeric(
                    weighted_news["Sentiment"],
                    errors="coerce",
                ),
                weights=weights,
            )
        )
    elif not scores.empty:
        weighted_score = float(
            scores.mean()
        )
    else:
        weighted_score = np.nan

    sentiment, sentiment_class = (
        _sentiment_label(
            weighted_score
        )
    )

    positive_count = int(
        (scores >= 0.15).sum()
    )
    negative_count = int(
        (scores <= -0.15).sum()
    )

    topics = _extract_topic_names(
        news
    )

    if sentiment_class == "positive":
        portfolio_message = (
            "The recent news flow is broadly supportive. "
            "The portfolio manager should nevertheless verify whether "
            "the positive catalysts are already reflected in valuation."
        )
    elif sentiment_class == "negative":
        portfolio_message = (
            "The recent news flow is cautious to negative. "
            "Priority should be given to earnings, leverage, liquidity, "
            "rating and refinancing developments."
        )
    else:
        portfolio_message = (
            "The news flow is mixed or insufficiently directional. "
            "No strong sentiment signal emerges at this stage."
        )

    activity_message = (
        f"{recent_7d} relevant article(s) over 7 days and "
        f"{recent_30d} over 30 days. "
        f"Among scored articles: {positive_count} positive and "
        f"{negative_count} negative."
    )

    topic_message = (
        " Main themes: "
        + ", ".join(topics)
        + "."
        if topics
        else ""
    )

    if api_message:
        portfolio_message += (
            f" API information: {api_message}"
        )

    return {
        "sentiment": sentiment,
        "sentiment_class": sentiment_class,
        "commentary": (
            f"{activity_message}{topic_message} "
            f"{portfolio_message}"
        ),
        "news_count": len(news),
        "recent_7d": recent_7d,
        "recent_30d": recent_30d,
        "topics": topics,
        "score": weighted_score,
    }


# =============================================================================
# SVG TOP-10 TABLE
# =============================================================================

def _excel_bytes(
    frame: pd.DataFrame,
) -> bytes:
    buffer = io.BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        frame.to_excel(
            writer,
            index=False,
            sheet_name="Top Issuers",
        )

        worksheet = writer.book[
            "Top Issuers"
        ]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = (
            worksheet.dimensions
        )

        widths = {
            "A": 10,
            "B": 18,
            "C": 52,
            "D": 16,
            "E": 12,
        }

        for column, width in widths.items():
            worksheet.column_dimensions[
                column
            ].width = width

    buffer.seek(0)

    return buffer.getvalue()


def _render_top_issuers_svg(
    top_issuers: pd.DataFrame,
    *,
    fund_name: str,
    analysis_date: pd.Timestamp,
) -> None:
    if top_issuers is None or top_issuers.empty:
        st.info(
            "No issuer exposure was detected."
        )
        return

    payload_rows: list[dict[str, Any]] = []

    for _, row in top_issuers.iterrows():
        payload_rows.append(
            {
                "rank": int(row["Rank"]),
                "ticker": _clean_text(
                    row["Ticker Corp"]
                ),
                "issuer": _clean_text(
                    row["Issuer"]
                ),
                "weight": float(
                    row["Weight"]
                ),
                "weightDisplay": _format_percent(
                    row["Weight"]
                ),
                "lines": int(
                    row["Lines"]
                ),
            }
        )

    payload_json = json.dumps(
        payload_rows,
        ensure_ascii=False,
    ).replace("</", "<\\/")

    excel_base64 = ""

    try:
        import base64

        excel_base64 = base64.b64encode(
            _excel_bytes(
                top_issuers
            )
        ).decode("ascii")
    except Exception:
        excel_base64 = ""

    safe_filename = _safe_filename(
        f"top_issuers_"
        f"{analysis_date:%Y%m%d}"
    )

    component_height = (
        130
        + len(top_issuers) * 54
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

.top-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.98),
      rgba(8,13,24,0.96)
    );
  box-shadow: 0 18px 46px rgba(0,0,0,0.32);
}}

.top-toolbar {{
  min-height: 76px;
  padding: 12px 14px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 12px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}

.top-title {{
  color: #DDF7FF;
  font-size: 1rem;
  font-weight: 900;
}}

.top-subtitle {{
  margin-top: 4px;
  color: rgba(244,250,255,0.62);
  font-size: 0.76rem;
}}

.top-actions {{
  display: flex;
  gap: 6px;
}}

.top-action {{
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
}}

.top-action:hover {{
  background: rgba(0,160,227,0.18);
}}

.top-scroll {{
  width: 100%;
  overflow: auto;
}}

.top-scroll svg {{
  width: 100%;
  height: auto;
  display: block;
}}

.top-shell:fullscreen {{
  width: 100vw;
  height: 100vh;
  border-radius: 0;
  background: linear-gradient(180deg, #0B1220, #111B2D);
}}

.top-shell:fullscreen .top-scroll {{
  max-height: calc(100vh - 76px);
}}
</style>
</head>
<body>

<div class="top-shell" id="top-shell">
  <div class="top-toolbar">
    <div>
      <div class="top-title">
        Top 10 corporate issuers
      </div>
      <div class="top-subtitle">
        {html.escape(fund_name)}
        · {analysis_date:%d/%m/%Y}
        · aggregated Wght% (PTF)
      </div>
    </div>

    <div class="top-actions">
      <button
        class="top-action"
        id="top-excel"
        title="Download Excel"
      >📥</button>

      <button
        class="top-action"
        id="top-png"
        title="Download PNG"
      >🖼</button>

      <button
        class="top-action"
        id="top-fullscreen"
        title="Fullscreen"
      >⛶</button>
    </div>
  </div>

  <div class="top-scroll">
    <svg
      id="top-svg"
      xmlns="http://www.w3.org/2000/svg"
    ></svg>
  </div>
</div>

<script>
(function () {{
  "use strict";

  const rows = {payload_json};
  const excelBase64 = "{excel_base64}";

  const svg = document.getElementById("top-svg");
  const shell = document.getElementById("top-shell");
  const NS = "http://www.w3.org/2000/svg";

  /*
   * Largeur totale de 1 000 unités SVG.
   * Le SVG utilise ensuite width:100% et son viewBox pour s'adapter
   * automatiquement à l'espace disponible.
   */
  const columns = [
    {{ label: "#", width: 58, align: "center" }},
    {{ label: "TICKER CORP", width: 150, align: "left" }},
    {{ label: "ISSUER", width: 484, align: "left" }},
    {{ label: "WGHT% (PTF)", width: 190, align: "right" }},
    {{ label: "LINES", width: 118, align: "right" }},
  ];

  const width = columns.reduce(
    (total, column) => total + column.width,
    0
  );

  const headerHeight = 56;
  const rowHeight = 54;
  const height = headerHeight + Math.max(rows.length, 1) * rowHeight;

  function element(tag, attributes) {{
    const node = document.createElementNS(NS, tag);

    Object.entries(attributes || {{}}).forEach(([key, value]) => {{
      node.setAttribute(key, String(value));
    }});

    return node;
  }}

  function addText(
    parent,
    x,
    y,
    text,
    anchor,
    fill,
    weight,
    size
  ) {{
    const node = element("text", {{
      x: x,
      y: y,
      "text-anchor": anchor,
      "dominant-baseline": "middle",
      fill: fill,
      "font-size": size,
      "font-weight": weight,
    }});

    node.textContent = text;

    const title = element("title", {{}});
    title.textContent = text;
    node.appendChild(title);

    parent.appendChild(node);
  }}

  function render() {{
    svg.setAttribute("width", "100%");
    svg.setAttribute("height", height);
    svg.setAttribute(
      "viewBox",
      `0 0 ${{width}} ${{height}}`
    );
    svg.setAttribute(
      "preserveAspectRatio",
      "xMidYMin meet"
    );

    svg.style.width = "100%";
    svg.style.minWidth = "0";
    svg.style.height = "auto";
    svg.style.display = "block";

    let x = 0;

    columns.forEach((column) => {{
      svg.appendChild(
        element("rect", {{
          x: x,
          y: 0,
          width: column.width,
          height: headerHeight,
          fill: "rgba(0,79,159,0.66)",
          stroke: "rgba(255,255,255,0.08)",
        }})
      );

      const right = column.align === "right";
      const center = column.align === "center";

      addText(
        svg,
        center
          ? x + column.width / 2
          : right
            ? x + column.width - 14
            : x + 14,
        headerHeight / 2,
        column.label,
        center ? "middle" : right ? "end" : "start",
        "#FFFFFF",
        850,
        11
      );

      x += column.width;
    }});

    rows.forEach((row, index) => {{
      const y = headerHeight + index * rowHeight;
      const yCenter = y + rowHeight / 2;

      svg.appendChild(
        element("rect", {{
          x: 0,
          y: y,
          width: width,
          height: rowHeight,
          fill: index % 2
            ? "rgba(255,255,255,0.045)"
            : "rgba(255,255,255,0.018)",
        }})
      );

      const values = [
        String(row.rank),
        row.ticker || "—",
        row.issuer || "—",
        row.weightDisplay,
        String(row.lines),
      ];

      let cellX = 0;

      columns.forEach((column, columnIndex) => {{
        const right = column.align === "right";
        const center = column.align === "center";

        addText(
          svg,
          center
            ? cellX + column.width / 2
            : right
              ? cellX + column.width - 14
              : cellX + 14,
          yCenter,
          values[columnIndex],
          center ? "middle" : right ? "end" : "start",
          columnIndex === 3 ? "#9BE4FF" : "#F4FAFF",
          columnIndex === 2 || columnIndex === 3 ? 800 : 650,
          12
        );

        svg.appendChild(
          element("line", {{
            x1: cellX + column.width,
            y1: y,
            x2: cellX + column.width,
            y2: y + rowHeight,
            stroke: "rgba(255,255,255,0.055)",
          }})
        );

        cellX += column.width;
      }});

      svg.appendChild(
        element("line", {{
          x1: 0,
          y1: y + rowHeight,
          x2: width,
          y2: y + rowHeight,
          stroke: "rgba(255,255,255,0.055)",
        }})
      );
    }});
  }}

  document
    .getElementById("top-fullscreen")
    .addEventListener("click", async function () {{
      try {{
        if (!document.fullscreenElement) {{
          await shell.requestFullscreen();
        }} else {{
          await document.exitFullscreen();
        }}
      }} catch (error) {{
        console.warn(error);
      }}
    }});

  document
    .getElementById("top-excel")
    .addEventListener("click", function () {{
      if (!excelBase64) return;

      const binary = atob(excelBase64);
      const bytes = new Uint8Array(binary.length);

      for (let index = 0; index < binary.length; index += 1) {{
        bytes[index] = binary.charCodeAt(index);
      }}

      const blob = new Blob(
        [bytes],
        {{
          type:
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        }}
      );

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");

      link.href = url;
      link.download = "{safe_filename}.xlsx";

      document.body.appendChild(link);
      link.click();
      link.remove();
      URL.revokeObjectURL(url);
    }});

  document
    .getElementById("top-png")
    .addEventListener("click", function () {{
      const clone = svg.cloneNode(true);
      clone.setAttribute("xmlns", NS);

      const serialized = new XMLSerializer().serializeToString(clone);
      const blob = new Blob(
        [serialized],
        {{ type: "image/svg+xml;charset=utf-8" }}
      );

      const url = URL.createObjectURL(blob);
      const image = new Image();

      image.onload = function () {{
        const scale = 2;
        const canvas = document.createElement("canvas");

        canvas.width = width * scale;
        canvas.height = height * scale;

        const context = canvas.getContext("2d");
        context.scale(scale, scale);
        context.fillStyle = "#0B1220";
        context.fillRect(0, 0, width, height);
        context.drawImage(image, 0, 0);

        URL.revokeObjectURL(url);

        const link = document.createElement("a");
        link.download = "{safe_filename}.png";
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
        component,
        height=min(
            component_height,
            850,
        ),
        scrolling=False,
    )


# =============================================================================
# CSS / UI
# =============================================================================

def apply_holdings_news_css() -> None:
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
    linear-gradient(
      180deg,
      {THEME["bg"]} 0%,
      {THEME["bg2"]} 100%
    ) !important;
  color: {THEME["text"]} !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1500px;
  padding-top: 1rem;
  padding-bottom: 2rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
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

.hna-hero {{
  width: min(100%, 1160px);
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
      rgba(11,17,30,0.84),
      rgba(7,13,25,0.68)
    );
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    inset 0 1px 0 rgba(255,255,255,0.05);
}}

.hna-hero-title {{
  margin: 0;
  color: #F4FAFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 0.98;
  letter-spacing: -0.05em;
}}

.hna-hero-subtitle {{
  margin-top: 0.55rem;
  color: rgba(244,250,255,0.68);
  font-size: 0.94rem;
  line-height: 1.5;
}}

.hna-section-title {{
  margin: 1rem 0 0.65rem;
  color: #DDF7FF;
  font-size: 1.08rem;
  font-weight: 900;
}}

.hna-filter-card {{
  padding: 1rem;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.90),
      rgba(10,15,26,0.84)
    );
  box-shadow: 0 18px 46px rgba(0,0,0,0.28);
}}

div[data-testid="stSelectbox"] label,
div[data-testid="stDateInput"] label {{
  color: #FFFFFF !important;
  font-weight: 800 !important;
}}

div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {{
  min-height: 52px !important;
  color: #F4FAFF !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 14px !important;
  background: rgba(14,20,34,0.98) !important;
}}

div[data-testid="stSelectbox"]
div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

div[data-testid="stDateInput"] input {{
  min-height: 48px !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
  border-radius: 12px !important;
  background: #FFFFFF !important;
}}

.stButton > button {{
  width: 100%;
  min-height: 46px;
  color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.48) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  font-weight: 800 !important;
}}

details[data-testid="stExpander"] {{
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.20) !important;
  border-radius: 16px !important;
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.88),
      rgba(10,15,26,0.82)
    ) !important;
  box-shadow: 0 12px 30px rgba(0,0,0,0.22);
}}

details[data-testid="stExpander"] summary,
details[data-testid="stExpander"][open] summary {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  font-weight: 800 !important;
  background:
    linear-gradient(
      90deg,
      rgba(0,79,159,0.28),
      rgba(0,160,227,0.10)
    ) !important;
  border-radius: 14px !important;
}}

details[data-testid="stExpander"] summary:hover,
details[data-testid="stExpander"][open] summary:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background:
    linear-gradient(
      90deg,
      rgba(0,79,159,0.40),
      rgba(0,160,227,0.16)
    ) !important;
}}

details[data-testid="stExpander"] summary *,
details[data-testid="stExpander"][open] summary * {{
  color: inherit !important;
  -webkit-text-fill-color: inherit !important;
  background: transparent !important;
}}

details[data-testid="stExpander"][open] {{
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.92),
      rgba(10,15,26,0.88)
    ) !important;
}}

.hna-issuer-header {{
  display: grid;
  grid-template-columns:
    minmax(0, 1fr) auto auto;
  gap: 0.75rem;
  align-items: center;
  margin-bottom: 0.7rem;
}}

.hna-issuer-name {{
  color: #F4FAFF;
  font-size: 1rem;
  font-weight: 900;
}}

.hna-issuer-meta {{
  margin-top: 0.18rem;
  color: rgba(244,250,255,0.55);
  font-size: 0.74rem;
}}

.hna-sentiment {{
  padding: 0.28rem 0.65rem;
  border-radius: 999px;
  font-size: 0.75rem;
  font-weight: 900;
}}

.hna-sentiment-positive {{
  color: #8AF0B8;
  border: 1px solid rgba(51,196,129,0.32);
  background: rgba(51,196,129,0.14);
}}

.hna-sentiment-negative {{
  color: #FFB2B2;
  border: 1px solid rgba(255,107,107,0.32);
  background: rgba(255,107,107,0.14);
}}

.hna-sentiment-neutral {{
  color: #DDEBFA;
  border: 1px solid rgba(155,196,232,0.24);
  background: rgba(155,196,232,0.09);
}}

.hna-commentary {{
  margin-bottom: 0.85rem;
  padding: 0.8rem 0.9rem;
  color: rgba(244,250,255,0.86);
  border-left: 4px solid #00A0E3;
  border-radius: 0 10px 10px 0;
  background: rgba(0,160,227,0.08);
  font-size: 0.86rem;
  line-height: 1.55;
}}

.hna-news-item {{
  margin-bottom: 0.55rem;
  padding: 0.72rem 0.82rem;
  border: 1px solid rgba(255,255,255,0.07);
  border-radius: 12px;
  background: rgba(255,255,255,0.025);
}}

.hna-news-title {{
  color: #DDF7FF;
  font-size: 0.85rem;
  font-weight: 850;
  line-height: 1.4;
}}

.hna-news-title a {{
  color: #DDF7FF;
  text-decoration: none;
}}

.hna-news-title a:hover {{
  color: #38C2FF;
  text-decoration: underline;
}}

.hna-news-meta {{
  margin-top: 0.28rem;
  color: rgba(244,250,255,0.50);
  font-size: 0.70rem;
}}

.hna-news-summary {{
  margin-top: 0.38rem;
  color: rgba(244,250,255,0.72);
  font-size: 0.78rem;
  line-height: 1.48;
}}

.hna-warning {{
  color: #FFD38A;
  font-size: 0.78rem;
}}

@media (max-width: 800px) {{
  .hna-issuer-header {{
    grid-template-columns: 1fr;
  }}
}}
</style>
""",
        unsafe_allow_html=True,
    )


def _render_hero() -> None:
    st.markdown(
        """
<div class="hna-hero">
  <div class="hna-hero-title">
    Holdings News Analysis
  </div>
  <div class="hna-hero-subtitle">
    Top corporate exposures and issuer-specific news sentiment.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _render_news_items(
    news: pd.DataFrame,
    maximum_items: int = 5,
) -> None:
    if news is None or news.empty:
        st.markdown(
            (
                '<div class="hna-warning">'
                "No issuer-specific article available."
                "</div>"
            ),
            unsafe_allow_html=True,
        )
        return

    for _, item in news.head(
        maximum_items
    ).iterrows():
        title = html.escape(
            _clean_text(
                item.get("Title")
            )
            or "Untitled article"
        )

        source = html.escape(
            _clean_text(
                item.get("Source")
            )
            or "Unknown source"
        )

        url = _clean_text(
            item.get("URL")
        )

        safe_url = html.escape(
            url,
            quote=True,
        )

        summary = _clean_text(
            item.get("Summary")
        )

        if len(summary) > 420:
            summary = (
                summary[:417].rstrip()
                + "…"
            )

        safe_summary = html.escape(
            summary
        )

        published = html.escape(
            _format_news_date(
                item.get("Published")
            )
        )

        score = pd.to_numeric(
            pd.Series(
                [item.get("Sentiment")]
            ),
            errors="coerce",
        ).iloc[0]

        score_text = (
            f"{float(score):+.2f}"
            if pd.notna(score)
            else "—"
        )

        title_html = (
            f'<a href="{safe_url}" '
            f'target="_blank" '
            f'rel="noopener noreferrer">'
            f"{title}</a>"
            if url
            else title
        )

        st.markdown(
            f"""
<div class="hna-news-item">
  <div class="hna-news-title">
    {title_html}
  </div>
  <div class="hna-news-meta">
    {source} · {published} · Sentiment {score_text}
  </div>
  <div class="hna-news-summary">
    {safe_summary or "No summary available."}
  </div>
</div>
""",
            unsafe_allow_html=True,
        )


def _render_issuer_news_section(
    issuer_row: pd.Series,
    news: pd.DataFrame,
    api_message: str | None,
) -> None:
    issuer = _clean_text(
        issuer_row["Issuer"]
    )
    ticker = _clean_text(
        issuer_row["Ticker Corp"]
    )
    weight = float(
        issuer_row["Weight"]
    )

    analysis = build_issuer_commentary(
        issuer=issuer,
        news=news,
        api_message=api_message,
    )
    alpha_symbol = "—"

    if (
        news is not None
        and not news.empty
        and "Alpha Vantage symbol" in news.columns
    ):
        symbol_values = (
            news["Alpha Vantage symbol"]
            .dropna()
            .astype(str)
            .str.strip()
        )

        if not symbol_values.empty:
            alpha_symbol = symbol_values.iloc[0]

    sentiment_class = analysis[
        "sentiment_class"
    ]

    expander_label = (
        f"#{int(issuer_row['Rank'])} · "
        f"{issuer} · "
        f"{_format_percent(weight)} · "
        f"{analysis['sentiment']}"
    )

    with st.expander(
        expander_label,
        expanded=False,
    ):
        st.markdown(
            f"""
<div class="hna-issuer-header">
  <div>
    <div class="hna-issuer-name">
      {html.escape(issuer)}
    </div>
    <div class="hna-issuer-meta">
        Ticker ALTO: {html.escape(ticker or "—")}
        · Alpha Vantage: {html.escape(alpha_symbol)}
        · Portfolio weight: {_format_percent(weight)}
        · Relevant articles: {analysis["news_count"]}
    </div>
  </div>

  <div class="hna-sentiment hna-sentiment-{sentiment_class}">
    {html.escape(analysis["sentiment"])}
  </div>
</div>

<div class="hna-commentary">
  {html.escape(analysis["commentary"])}
</div>
""",
            unsafe_allow_html=True,
        )

        _render_news_items(
            news,
            maximum_items=5,
        )


# =============================================================================
# PUBLIC RENDERER
# =============================================================================

def render_holdings_news_analysis_tab() -> None:
    apply_holdings_news_css()
    _render_hero()

    if not PERFORMANCE_XLSX_PATH.exists():
        st.error(
            "Performance catalog not found."
        )
        st.code(
            str(PERFORMANCE_XLSX_PATH)
        )
        return

    try:
        fund_options = (
            load_holdings_news_fund_options(
                str(PERFORMANCE_XLSX_PATH),
                _file_mtime(
                    PERFORMANCE_XLSX_PATH
                ),
            )
        )
    except Exception as exc:
        st.error(
            "Unable to load the fund catalog."
        )
        st.exception(exc)
        return

    if not fund_options:
        st.warning(
            "No fund with a usable portfolio code was found."
        )
        return

    default_date = _default_analysis_date()

    st.session_state.setdefault(
        "hna_generated",
        False,
    )
    st.session_state.setdefault(
        "hna_active_fund",
        None,
    )
    st.session_state.setdefault(
        "hna_active_date",
        default_date.date(),
    )

    with st.container(
        key="holdings_news_filters",
    ):
        selected_fund = st.selectbox(
            "Fund name or portfolio code",
            options=fund_options,
            index=None,
            placeholder="Search a fund or portfolio code…",
            format_func=lambda option: option.label,
            key="hna_fund_widget",
        )

        date_column, button_column = st.columns(
            [1, 1],
            vertical_alignment="bottom",
        )

        with date_column:
            selected_date = st.date_input(
                "Holdings date",
                value=default_date.date(),
                max_value=pd.Timestamp.today().date(),
                key="hna_date_widget",
            )

        with button_column:
            submitted = st.button(
                "Load holdings and news",
                type="primary",
                use_container_width=True,
                key="hna_submit",
            )

    if submitted:
        if selected_fund is None:
            st.warning(
                "Please select a fund."
            )
            return

        st.session_state[
            "hna_active_fund"
        ] = selected_fund

        st.session_state[
            "hna_active_date"
        ] = selected_date

        st.session_state[
            "hna_generated"
        ] = True

    if not st.session_state.get(
        "hna_generated",
        False,
    ):
        st.info(
            "Select a fund and a holdings date, "
            "then click Load holdings and news."
        )
        return

    active_fund = st.session_state.get(
        "hna_active_fund"
    )

    if not isinstance(
        active_fund,
        FundOption,
    ):
        st.warning(
            "Please select the fund again."
        )
        return

    active_date = pd.Timestamp(
        st.session_state.get(
            "hna_active_date",
            default_date.date(),
        )
    ).normalize()

    date_yyyymmdd = active_date.strftime(
        "%Y%m%d"
    )

    status = st.status(
        "Loading holdings…",
        expanded=True,
    )

    try:
        status.write(
            "Connecting to ALTO and identifying "
            "the line-by-line holdings table."
        )

        holdings, alto_url = fetch_alto_holdings(
            portfolio_code=active_fund.portfolio_code,
            date_yyyymmdd=date_yyyymmdd,
        )

        status.write(
            f"{len(holdings):,} holding line(s) loaded."
        )

        top_issuers = build_top_issuers(
            holdings
        )

        if top_issuers.empty:
            status.update(
                label="No issuer exposure found.",
                state="error",
                expanded=True,
            )
            return

        status.write(
            "Portfolio weights aggregated by "
            "Ticker corp and Issuer."
        )

        status.update(
            label="Holdings loaded successfully.",
            state="complete",
            expanded=False,
        )

    except Exception as exc:
        status.update(
            label="Unable to load ALTO holdings.",
            state="error",
            expanded=True,
        )
        st.exception(exc)

        with st.expander(
            "ALTO URL",
            expanded=False,
        ):
            st.code(
                build_alto_holdings_url(
                    active_fund.portfolio_code,
                    active_date,
                )
            )

        return

    st.markdown(
        '<div class="hna-section-title">'
        "Top corporate issuer exposures"
        "</div>",
        unsafe_allow_html=True,
    )

    _render_top_issuers_svg(
        top_issuers,
        fund_name=active_fund.fund_name,
        analysis_date=active_date,
    )

    with st.expander(
        "ALTO source URL",
        expanded=False,
    ):
        st.code(alto_url)

    st.markdown(
        '<div class="hna-section-title">'
        "Issuer news analysis"
        "</div>",
        unsafe_allow_html=True,
    )

    if not ALPHAVANTAGE_API_KEY:
        st.error(
            "ALPHAVANTAGE_API_KEY is not configured."
        )
        return

    news_status = st.status(
        "Loading issuer news…",
        expanded=True,
    )

    issuer_news_results: dict[
        int,
        tuple[pd.DataFrame, str | None],
    ] = {}

    total_issuers = len(top_issuers)

    for position, issuer_row in (
        top_issuers.iterrows()
    ):
        issuer_name = _clean_text(
            issuer_row["Issuer"]
        )

        news_status.update(
            label=(
                f"Loading news "
                f"{position + 1}/{total_issuers}"
            ),
            state="running",
            expanded=True,
        )

        news_status.write(
            f"Searching Alpha Vantage for {issuer_name}."
        )

        try:
            issuer_news_results[position] = (
                fetch_issuer_news(
                    ticker_corp=_clean_text(
                        issuer_row[
                            "Ticker Corp"
                        ]
                    ),
                    issuer=issuer_name,
                    api_key=ALPHAVANTAGE_API_KEY,
                    limit=NEWS_LIMIT_PER_ISSUER,
                )
            )
        except Exception as exc:
            issuer_news_results[position] = (
                pd.DataFrame(),
                str(exc),
            )

    news_status.update(
        label="Issuer news analysis ready.",
        state="complete",
        expanded=False,
    )

    for position, issuer_row in (
        top_issuers.iterrows()
    ):
        news, api_message = (
            issuer_news_results.get(
                position,
                (
                    pd.DataFrame(),
                    "News request unavailable.",
                ),
            )
        )

        _render_issuer_news_section(
            issuer_row=issuer_row,
            news=news,
            api_message=api_message,
        )


# =============================================================================
# STANDALONE EXECUTION
# =============================================================================

if __name__ == "__main__":
    st.set_page_config(
        page_title="Holdings News Analysis",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    render_holdings_news_analysis_tab()

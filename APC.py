# file: APC.py
# ChangeLog:
# - Added a full-screen loading overlay and lazy tab rendering to prevent visual placeholders.
# - ID Cards is now the default tab; tab state is preserved and tab content uses Streamlit fragments.
# - ISIN columns moved next to share-class names and a multi-fund "Extract Fees" Excel export was added.

from __future__ import annotations

import html as html_lib
import io
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path
from typing import Any, Callable

import numpy as np
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# =============================================================================
# CONFIG
# =============================================================================

PROJECT_DIR = Path(__file__).resolve().parent

DEFAULT_DIR = (
    PROJECT_DIR
    / "APC"
)

DATA_DIR = Path(
    os.environ.get(
        "ID_CARDS_DIR",
        str(DEFAULT_DIR),
    )
)

MORNINGSTAR_DIR = Path(
    os.environ.get(
        "ID_CARDS_MORNINGSTAR_DIR",
        r"P:\IDT\FIXED INCOME PLATFORM\ECHANGES\DASHBOARD\APC\Morningstar",
    )
)

FILE_PREFIX = "ID_Card_Dashboard_Report"

# Colonnes A:AK requises pour lire les Business Lines.
USECOLS = os.environ.get(
    "ID_CARDS_USECOLS",
    "A:BB",
)

MM_FILE_PATH = Path(
    os.environ.get(
        "ID_CARDS_MM_FILE",
        str(
            DEFAULT_DIR
            / "Pricing - VF - Money-Market.xlsx"
        ),
    )
)

MM_SHEET_NAME = "MONEY MARKET"

MM_USECOLS = os.environ.get(
    "ID_CARDS_MM_USECOLS",
    "A:AH",
)

# Ligne Excel 5.
MM_HEADER_ROW = 4

COL_FUND_NAME = "__Fund Name"
COL_FUND_CODE = "__Fund Code PTF"

COL_BUSINESS_LINE_LEVEL_3 = (
    "__Business Line Level 3"
)
COL_BUSINESS_LINE_LEVEL_2 = (
    "__Business Line Level 2"
)

# Positions Excel converties en index Python.
EXCEL_COL_FUND_NAME_INDEX = 0
EXCEL_COL_FUND_CODE_INDEX = 2
EXCEL_COL_BUSINESS_LINE_LEVEL_3_INDEX = 53
EXCEL_COL_BUSINESS_LINE_LEVEL_2_INDEX = 34
EXCEL_COL_REGISTRATION_STATUS_INDEX = 40  # AO
EXCEL_COL_COUNTRY_OF_REGISTRATION_INDEX = 42  # AQ

COL_REGISTRATION_STATUS = "__Registration country status"
COL_COUNTRY_OF_REGISTRATION = "__Country of registration"
COL_REGISTRATION_COUNTRIES = "Registration countries"

ID_CARDS_TABS = [
    "ID Cards",
    "ID Cards Overview",
    "Extract Fees",
]

DEFAULT_ID_CARDS_TAB = "ID Cards"

EXCEL_MIME_TYPE = (
    "application/vnd.openxmlformats-officedocument."
    "spreadsheetml.sheet"
)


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
# STREAMLIT FRAGMENT COMPATIBILITY
# =============================================================================

_streamlit_fragment = getattr(
    st,
    "fragment",
    None,
)


def isolated_fragment(
    function: Callable[..., Any],
) -> Callable[..., Any]:
    """
    Utilise st.fragment lorsque disponible.

    Les interactions dans un onglet ne relancent alors que la zone concernée
    au lieu de reconstruire toute la page ID Cards.
    """
    if callable(_streamlit_fragment):
        return _streamlit_fragment(function)

    return function


# =============================================================================
# GENERIC HELPERS
# =============================================================================

def _file_mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except OSError:
        return 0.0


def _normalize_code(value: Any) -> str:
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


def _country_code(value: Any) -> str:
    """Return an ISO-like two-letter country code for display."""
    text = _clean_dimension_series(
        pd.Series([value])
    ).iloc[0]

    if not text:
        return ""

    normalized = re.sub(
        r"[^A-Z]",
        "",
        str(text).upper(),
    )

    if len(normalized) == 2:
        return normalized

    aliases = {
        "FRANCE": "FR",
        "GERMANY": "DE",
        "DEUTSCHLAND": "DE",
        "ITALY": "IT",
        "SPAIN": "ES",
        "PORTUGAL": "PT",
        "BELGIUM": "BE",
        "NETHERLANDS": "NL",
        "LUXEMBOURG": "LU",
        "IRELAND": "IE",
        "UNITEDKINGDOM": "GB",
        "GREATBRITAIN": "GB",
        "SWITZERLAND": "CH",
        "AUSTRIA": "AT",
        "DENMARK": "DK",
        "SWEDEN": "SE",
        "NORWAY": "NO",
        "FINLAND": "FI",
        "UNITEDSTATES": "US",
        "USA": "US",
        "JAPAN": "JP",
        "CANADA": "CA",
        "AUSTRALIA": "AU",
    }

    return aliases.get(normalized, str(text).upper())


def _clean_dimension_series(
    series: pd.Series,
) -> pd.Series:
    """
    Nettoie une dimension provenant d'Excel.

    Les cellules vides, nan et None deviennent des chaînes vides.
    """
    return (
        series.astype("string")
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
        .replace(
            {
                "nan": "",
                "NaN": "",
                "None": "",
                "<NA>": "",
            }
        )
    )


def _normalize_colname(value: Any) -> str:
    text = (
        str(value)
        .replace("\xa0", " ")
        .strip()
    )

    return re.sub(
        r"\s{2,}",
        " ",
        text,
    )


def _try_parse_file_date(
    name: str,
) -> datetime | None:
    match = re.search(
        r"ID_Card_Dashboard_Report\s*(\d{2})(\d{2})(\d{4})",
        name,
    )

    if not match:
        return None

    day = int(match.group(1))
    month = int(match.group(2))
    year = int(match.group(3))

    try:
        return datetime(
            year,
            month,
            day,
        )
    except ValueError:
        return None


def _fmt_raw_text(value: Any) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    if (
        isinstance(value, float)
        and value.is_integer()
    ):
        return str(int(value))

    text = str(value).strip()
    return text or "—"


def _fmt_date_yyyy_mm_dd(
    value: Any,
) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    if isinstance(value, str) and not value.strip():
        return "—"

    parsed = pd.to_datetime(
        value,
        errors="coerce",
    )

    if pd.isna(parsed):
        try:
            parsed = (
                pd.Timestamp("1899-12-30")
                + pd.to_timedelta(
                    float(value),
                    unit="D",
                )
            )
        except Exception:
            return _fmt_raw_text(value)

    return f"{parsed:%Y-%m-%d}"


def _fmt_date_display(
    value: Any,
) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    if isinstance(value, str) and not value.strip():
        return "—"

    parsed = pd.to_datetime(
        value,
        errors="coerce",
        dayfirst=True,
    )

    if pd.isna(parsed):
        try:
            parsed = (
                pd.Timestamp("1899-12-30")
                + pd.to_timedelta(
                    float(value),
                    unit="D",
                )
            )
        except Exception:
            return _fmt_raw_text(value)

    return f"{parsed:%d/%m/%Y}"


def _fmt_int_no_decimals(
    value: Any,
) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    try:
        return str(
            int(
                round(
                    float(value)
                )
            )
        )
    except Exception:
        text = str(value)
        return (
            text[:-2]
            if text.endswith(".0")
            else text
        )


def _strip_parentheses(
    text: str,
) -> str:
    output = re.sub(
        r"\s*$[^)]*$",
        "",
        str(text),
    ).strip()

    return re.sub(
        r"\s{2,}",
        " ",
        output,
    )


def _is_blank(value: Any) -> bool:
    if value is None:
        return True

    if (
        isinstance(value, float)
        and np.isnan(value)
    ):
        return True

    text = (
        str(value)
        .replace("\xa0", " ")
        .strip()
    )

    return (
        not text
        or text.casefold()
        in {
            "nan",
            "none",
            "na",
            "nat",
        }
    )


def _escape(value: Any) -> str:
    if value is None:
        return "—"

    try:
        if pd.isna(value):
            return "—"
    except (TypeError, ValueError):
        pass

    return html_lib.escape(
        str(value),
        quote=True,
    )


def _safe_filename(
    value: str,
) -> str:
    filename = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        str(value or ""),
    ).strip("_")

    return filename[:90] or "fees"


def _safe_sheet_name(
    value: str,
    existing_names: set[str],
) -> str:
    """
    Produit un nom de feuille Excel valide et unique.
    """
    forbidden_characters = set(r"[]:*?/\\")

    base_name = "".join(
        "_"
        if character in forbidden_characters
        else character
        for character in str(value)
    )

    base_name = (
        base_name.strip()
        .strip("'")
        or "Fees"
    )

    base_name = base_name[:31]

    candidate = base_name
    suffix = 2

    while candidate.casefold() in existing_names:
        suffix_text = f"_{suffix}"
        candidate = (
            base_name[
                : 31 - len(suffix_text)
            ]
            + suffix_text
        )
        suffix += 1

    existing_names.add(
        candidate.casefold()
    )

    return candidate


# =============================================================================
# LOADING OVERLAY
# =============================================================================

def _render_loading_overlay() -> Any:
    """
    Affiche immédiatement un écran de chargement opaque.

    Le markup HTML est volontairement compact, sans lignes vides entre les
    balises, afin d'éviter que Streamlit l'affiche comme du texte Markdown.
    """
    placeholder = st.empty()

    loader_markup = "".join(
        [
            (
                '<div class="idc-loading-overlay" '
                'role="status" aria-live="polite" aria-busy="true">'
            ),
            '<div class="idc-loading-card">',
            '<div class="idc-loading-spinner" aria-hidden="true"></div>',
            '<div class="idc-loading-title">Loading ID Cards</div>',
            (
                '<div class="idc-loading-subtitle">'
                "Reading the latest report and preparing the selected module."
                "</div>"
            ),
            '<div class="idc-loading-track"><span></span></div>',
            "</div>",
            "</div>",
        ]
    )

    placeholder.markdown(
        f"""
<style>
[data-testid="stStatusWidget"],
[data-testid="stStatusWidget"] *,
[data-testid="stRunningMan"],
[data-testid="stSkeleton"],
[data-testid="stSkeleton"] *,
div[class*="stSkeleton"],
div[class*="skeleton"] {{
  visibility: hidden !important;
  opacity: 0 !important;
  pointer-events: none !important;
}}

.idc-loading-overlay {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  padding: 1rem;
  background:
    radial-gradient(
      circle at 50% 38%,
      rgba(0,160,227,0.11),
      transparent 31%
    ),
    linear-gradient(
      180deg,
      #0B1220 0%,
      #111B2D 100%
    ) !important;
}}

.idc-loading-card {{
  width: min(92vw, 520px);
  padding: 1.5rem 1.45rem 1.35rem;
  text-align: center;
  border: 1px solid rgba(56,194,255,0.38);
  border-radius: 22px;
  background:
    linear-gradient(
      180deg,
      rgba(13,21,35,0.99),
      rgba(8,14,26,0.99)
    );
  box-shadow:
    0 28px 90px rgba(0,0,0,0.55),
    0 0 34px rgba(0,160,227,0.10),
    inset 0 1px 0 rgba(255,255,255,0.06);
}}

.idc-loading-spinner {{
  width: 52px;
  height: 52px;
  margin: 0 auto 1rem;
  border: 4px solid rgba(255,255,255,0.11);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;
  animation: idcLoadingSpin 0.82s linear infinite;
}}

.idc-loading-title {{
  color: #F4FAFF;
  font-size: 1.08rem;
  font-weight: 900;
}}

.idc-loading-subtitle {{
  margin-top: 0.38rem;
  color: rgba(244,250,255,0.64);
  font-size: 0.80rem;
  line-height: 1.45;
}}

.idc-loading-track {{
  height: 6px;
  margin-top: 1rem;
  overflow: hidden;
  border-radius: 999px;
  background: rgba(255,255,255,0.08);
}}

.idc-loading-track span {{
  display: block;
  width: 34%;
  height: 100%;
  border-radius: 999px;
  background:
    linear-gradient(
      90deg,
      #004F9F,
      #00A0E3,
      #39B2B6
    );
  animation: idcLoadingBar 1.05s ease-in-out infinite;
}}

@keyframes idcLoadingSpin {{
  from {{
    transform: rotate(0deg);
  }}

  to {{
    transform: rotate(360deg);
  }}
}}

@keyframes idcLoadingBar {{
  0% {{
    transform: translateX(-120%);
  }}

  100% {{
    transform: translateX(300%);
  }}
}}
</style>
{loader_markup}
""",
        unsafe_allow_html=True,
    )

    return placeholder


# =============================================================================
# FILE DISCOVERY AND DATA LOADING
# =============================================================================

def find_latest_report_file(
    folder: Path,
) -> Path:
    if not folder.exists():
        raise FileNotFoundError(
            f"Folder not found: {folder}"
        )

    if not folder.is_dir():
        raise NotADirectoryError(
            f"ID Cards path is not a folder: {folder}"
        )

    files = [
        path
        for path in folder.glob("*.xlsx")
        if (
            path.is_file()
            and path.name.startswith(FILE_PREFIX)
            and not path.name.startswith("~$")
        )
    ]

    if not files:
        raise FileNotFoundError(
            f"No files matching "
            f"'{FILE_PREFIX}*.xlsx' found in: {folder}"
        )

    scored: list[
        tuple[
            tuple[int, int, int] | None,
            float,
            Path,
        ]
    ] = []

    for path in files:
        parsed_date = _try_parse_file_date(
            path.name
        )

        date_key = (
            (
                parsed_date.year,
                parsed_date.month,
                parsed_date.day,
            )
            if parsed_date
            else None
        )

        scored.append(
            (
                date_key,
                _file_mtime(path),
                path,
            )
        )

    def sort_key(
        item: tuple[
            tuple[int, int, int] | None,
            float,
            Path,
        ],
    ) -> tuple[int, int, int, float]:
        date_key, modified_time, _ = item

        if date_key is None:
            return (
                -1,
                -1,
                -1,
                modified_time,
            )

        return (
            date_key[0],
            date_key[1],
            date_key[2],
            modified_time,
        )

    scored.sort(
        key=sort_key,
        reverse=True,
    )

    return scored[0][2]


@st.cache_data(show_spinner=False)
def load_id_cards_file(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge le rapport ID Cards.

    Le mtime invalide automatiquement le cache lorsque le fichier change.
    """
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"ID Cards report not found: {path}"
        )

    # Lecture complète nécessaire : certains anciens rapports ne possèdent
    # pas encore les colonnes AI/BB et pandas rejette alors usecols="A:BB".
    raw = pd.read_excel(
        path,
        engine="openpyxl",
        dtype=object,
    )

    if raw.shape[1] < 3:
        raise ValueError(
            "Le fichier ID Cards doit contenir au minimum trois colonnes : "
            "colonne A = nom du fonds et colonne C = code PTF."
        )

    required_position_indexes = [
        EXCEL_COL_FUND_NAME_INDEX,
        EXCEL_COL_FUND_CODE_INDEX,
    ]

    if raw.shape[1] <= max(required_position_indexes):
        raise ValueError(
            "Le fichier ID Cards doit contenir au minimum les colonnes A et C "
            "pour identifier les fonds."
        )

    if raw.shape[1] < 38:
        raise ValueError(
            "Le fichier ID Cards doit contenir la colonne AL "
            "pour les frais complémentaires S/R."
        )

    fund_names = raw.iloc[
        :,
        EXCEL_COL_FUND_NAME_INDEX,
    ].copy()

    fund_codes = raw.iloc[
        :,
        EXCEL_COL_FUND_CODE_INDEX,
    ].copy()

    # Les colonnes métier sont déjà disponibles dans le DataFrame chargé.
    # Éviter une seconde ouverture du classeur et une lecture cellule par
    # cellule, particulièrement coûteuses sur les rapports volumineux.
    def raw_column_or_empty(column_index: int) -> pd.Series:
        if raw.shape[1] > column_index:
            return raw.iloc[:, column_index].copy()

        return pd.Series(
            [np.nan] * len(raw),
            index=raw.index,
        )

    normalized_raw_columns = {
        _normalize_colname(column).casefold(): index
        for index, column in enumerate(raw.columns)
    }

    def business_line_column(
        aliases: set[str],
        fallback_index: int,
    ) -> pd.Series:
        matched_index = next(
            (
                index
                for normalized_name, index
                in normalized_raw_columns.items()
                if normalized_name in aliases
                or any(
                    alias in normalized_name
                    for alias in aliases
                )
            ),
            fallback_index,
        )

        return raw_column_or_empty(matched_index)

    business_line_level_3 = business_line_column(
        {
            "investment business line 3",
            "investment business line level 3",
            "business line level 3",
        },
        EXCEL_COL_BUSINESS_LINE_LEVEL_3_INDEX,
    )

    business_line_level_2 = business_line_column(
        {
            "investment business line 2",
            "investment business line level 2",
            "business line level 2",
        },
        EXCEL_COL_BUSINESS_LINE_LEVEL_2_INDEX,
    )

    registration_status = raw_column_or_empty(
        EXCEL_COL_REGISTRATION_STATUS_INDEX
    )

    country_of_registration = raw_column_or_empty(
        EXCEL_COL_COUNTRY_OF_REGISTRATION_INDEX
    )

    source_rows = raw.dropna(
        axis=0,
        how="all",
    ).copy()

    dataframe = (
        source_rows
        .dropna(
            axis=1,
            how="all",
        )
        .copy()
    )

    dataframe.columns = [
        _normalize_colname(column)
        for column in dataframe.columns
    ]

    # Colonnes métier utilisées par les tableaux ID Cards et Fees.
    # Les positions sont basées sur les colonnes Excel A:AL.
    positional_columns = {
        "Name (Share)": 1,
        "Legal form": 6,
        "Legislation Country": 7,
        "Launch Date (sub-fund)": 8,
        "ISIN Code/Pseudo ISIN Code": 9,
        "Commercial text of benchmark (BIP)": 10,
        "SFDR classification": 11,
        "AMF ESG - Communication Category": 12,
        "Min. sustainable investment taxonomy aligned (%)": 13,
        "Min. sustainable investment taxonomy aligned": 14,
        "Management fees (%)": 17,
        "Administrative Fees (%)": 18,
        "Current Performance fees (EA_PF from Amira) (%)": 19,
        "Current Ongoing charges (EA_OGC from Amira) (%)": 20,
        "Current Transaction fees (EA_TRX from Amira) (%)": 21,
        "Swing Pricing": 22,
        "Investors Nature": 26,
        "Surname (Manager)": 29,
        "Name (Manager)": 30,
        "Cut-off": 35,
        "Recommended Holding Period (years)": 36,
        "S/R": 37,
    }

    for column_name, column_index in positional_columns.items():
        if source_rows.shape[1] > column_index:
            source_values = source_rows.iloc[
                :,
                column_index,
            ].reset_index(drop=True)

            dataframe[column_name] = _clean_dimension_series(
                source_values
            ).to_numpy()

    dataframe[COL_FUND_NAME] = (
        _clean_dimension_series(
            fund_names.reindex(
                dataframe.index
            )
        )
    )

    dataframe[COL_FUND_CODE] = (
        _clean_dimension_series(
            fund_codes.reindex(
                dataframe.index
            )
        )
        .map(_normalize_code)
    )

    dataframe[
        COL_BUSINESS_LINE_LEVEL_3
    ] = _clean_dimension_series(
        business_line_level_3.reindex(
            dataframe.index
        )
    )

    dataframe[
        COL_BUSINESS_LINE_LEVEL_2
    ] = _clean_dimension_series(
        business_line_level_2.reindex(
            dataframe.index
        )
    )

    dataframe[COL_REGISTRATION_STATUS] = (
        _clean_dimension_series(
            registration_status.reindex(
                dataframe.index
            )
        )
    )

    dataframe[COL_COUNTRY_OF_REGISTRATION] = (
        _clean_dimension_series(
            country_of_registration.reindex(
                dataframe.index
            )
        )
    )

    dataframe[COL_REGISTRATION_COUNTRIES] = (
        dataframe[COL_COUNTRY_OF_REGISTRATION]
    )

    dataframe = dataframe[
        dataframe[COL_FUND_NAME].str.len().gt(0)
        & dataframe[COL_FUND_CODE].str.len().gt(0)
        & ~dataframe[
            COL_FUND_CODE
        ].str.casefold().isin(
            {
                "nan",
                "none",
                "nat",
            }
        )
    ].copy()

    dataframe.reset_index(
        drop=True,
        inplace=True,
    )

    for dimension_column in [
        COL_BUSINESS_LINE_LEVEL_2,
        COL_BUSINESS_LINE_LEVEL_3,
    ]:
        dataframe[dimension_column] = (
            dataframe.groupby(
                COL_FUND_CODE,
                sort=False,
            )[dimension_column]
            .transform(
                lambda values: (
                    values.replace("", pd.NA)
                    .ffill()
                    .bfill()
                    .fillna("")
                )
            )
        )

    morningstar_mtime = (
        MORNINGSTAR_DIR.stat().st_mtime
        if MORNINGSTAR_DIR.exists()
        else 0.0
    )

    morningstar_ratings = load_morningstar_ratings(
        str(MORNINGSTAR_DIR),
        morningstar_mtime,
    )

    dataframe["__MS ratings"] = ""

    if not morningstar_ratings.empty:
        ratings_by_isin = dict(
            zip(
                morningstar_ratings["ISIN"].astype(str),
                morningstar_ratings["MS ratings"].astype(str),
            )
        )

        dataframe["__MS ratings"] = dataframe[
            "ISIN Code/Pseudo ISIN Code"
        ].map(
            lambda value: ratings_by_isin.get(
                _normalize_code(value),
                "",
            )
        )

    return dataframe


@st.cache_data(show_spinner=False)
def load_money_market_file(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge le fichier Money Market.

    L'ISIN est conservé afin d'être affiché immédiatement après
    le nom de la share class.
    """
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(str(path))

    raw = pd.read_excel(
        path,
        sheet_name=MM_SHEET_NAME,
        engine="openpyxl",
        header=MM_HEADER_ROW,
        usecols=MM_USECOLS,
        dtype=object,
    )

    raw = raw.dropna(
        axis=0,
        how="all",
    ).copy()

    def cell(index: int) -> pd.Series:
        if raw.shape[1] > index:
            return raw.iloc[:, index]

        return pd.Series(
            [np.nan] * len(raw),
            index=raw.index,
        )

    dataframe = pd.DataFrame(
        {
            "Umbrella": cell(3),
            "Share class": cell(4),
            "ISIN": cell(7),
            "Min. First Investment": cell(8),
            "Unit type": cell(9),
            "NAV": cell(12),
            "OGC": cell(14),
            "Management Fees": cell(15),
            "Admin Fees": cell(16),
            "Transaction Fees": cell(18),
            "Cut-off": cell(26),
            "Settlement Date": cell(28),
        }
    )

    for column in [
        "Umbrella",
        "Share class",
        "ISIN",
        "Unit type",
        "Cut-off",
    ]:
        dataframe[column] = (
            dataframe[column]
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
            .replace(
                {
                    "nan": "",
                    "None": "",
                    "<NA>": "",
                }
            )
        )

    for column in [
        "Min. First Investment",
        "NAV",
        "OGC",
        "Management Fees",
        "Admin Fees",
        "Transaction Fees",
    ]:
        dataframe[column] = pd.to_numeric(
            dataframe[column],
            errors="coerce",
        )

    dataframe[
        "Estimate Min. First Investment"
    ] = [
        _estimate_min_first_investment(
            minimum_investment,
            unit_type,
            nav,
        )
        for (
            minimum_investment,
            unit_type,
            nav,
        ) in zip(
            dataframe["Min. First Investment"],
            dataframe["Unit type"],
            dataframe["NAV"],
        )
    ]

    dataframe["Settlement Date"] = (
        dataframe["Settlement Date"]
        .map(_fmt_date_display)
    )

    dataframe = dataframe[
        dataframe["Umbrella"].str.len().gt(0)
        & dataframe["Share class"].str.len().gt(0)
    ].copy()

    return dataframe.reset_index(drop=True)


# =============================================================================
# FUND OPTIONS
# =============================================================================

@st.cache_data(show_spinner=False)
def build_fund_options(
    dataframe: pd.DataFrame,
) -> pd.DataFrame:
    """
    Retourne les couples uniques Fund / Code PTF disponibles.

    Le résultat est mis en cache afin d'éviter de reconstruire et de trier
    toute la liste des fonds lors de chaque changement d'onglet ou interaction.
    """
    if (
        dataframe is None
        or dataframe.empty
        or COL_FUND_NAME not in dataframe.columns
        or COL_FUND_CODE not in dataframe.columns
    ):
        return pd.DataFrame(
            columns=[
                "Fund",
                "Code PTF",
                "Display",
            ]
        )

    options = (
        dataframe[
            [
                COL_FUND_NAME,
                COL_FUND_CODE,
            ]
        ]
        .rename(
            columns={
                COL_FUND_NAME: "Fund",
                COL_FUND_CODE: "Code PTF",
            }
        )
        .copy()
    )

    options["Fund"] = (
        options["Fund"]
        .astype(str)
        .str.replace(
            r"\s+",
            " ",
            regex=True,
        )
        .str.strip()
    )

    options["Code PTF"] = (
        options["Code PTF"]
        .map(_normalize_code)
    )

    options = options[
        options["Fund"].str.len().gt(0)
        & options["Code PTF"].str.len().gt(0)
    ].copy()

    options = (
        options.drop_duplicates(
            subset=[
                "Fund",
                "Code PTF",
            ]
        )
        .sort_values(
            [
                "Fund",
                "Code PTF",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    options["Display"] = (
        options["Fund"]
        + "  —  "
        + options["Code PTF"]
    )

    return options


# =============================================================================
# MORNINGSTAR DATA
# =============================================================================

@st.cache_data(show_spinner=False, ttl=3600)
def load_morningstar_ratings(
    directory_str: str,
    directory_mtime: float,
) -> pd.DataFrame:
    """Charge les ratings Morningstar du dernier fichier Excel disponible."""
    del directory_mtime

    directory = Path(directory_str)

    try:
        files = [
            path
            for path in directory.iterdir()
            if path.is_file()
            and not path.name.startswith("~$")
            and path.suffix.casefold() in {
                ".xls",
                ".xlsx",
                ".xlsm",
                ".xlsb",
            }
        ]

        if not files:
            return pd.DataFrame(columns=["ISIN", "MS ratings"])

        latest_file = max(
            files,
            key=lambda path: (
                path.stat().st_mtime,
                path.name.casefold(),
            ),
        )

        engine = {
            ".xls": "xlrd",
            ".xlsx": "openpyxl",
            ".xlsm": "openpyxl",
            ".xlsb": "pyxlsb",
        }[latest_file.suffix.casefold()]

        raw = pd.read_excel(
            latest_file,
            sheet_name="Amundi Group",
            engine=engine,
            header=None,
            usecols="A:N",
            dtype=object,
        )

        if raw.shape[1] < 14:
            return pd.DataFrame(columns=["ISIN", "MS ratings"])

        ratings = pd.DataFrame(
            {
                "ISIN": raw.iloc[:, 0].map(_normalize_code),
                "MS ratings": (
                    _clean_dimension_series(raw.iloc[:, 13])
                    .str.replace(
                        "«",
                        "★",
                        regex=False,
                    )
                ),
            }
        )

        ratings = ratings[
            ratings["ISIN"].str.len().gt(0)
        ].drop_duplicates(
            subset=["ISIN"],
            keep="last",
        )

        return ratings.reset_index(drop=True)

    except Exception as exc:
        print(
            f"[id-cards] Morningstar ratings unavailable: {exc}",
            file=sys.stderr,
        )
        return pd.DataFrame(columns=["ISIN", "MS ratings"])


# =============================================================================
# FEES DATA
# =============================================================================

@st.cache_data(show_spinner=False)
def fees_table(
    dataframe: pd.DataFrame,
    code: str,
) -> pd.DataFrame:
    """
    Construit le tableau des frais pour un fonds.

    Le calcul est mis en cache par rapport au rapport chargé et au code PTF.
    Cela évite de rescanner et de retraiter tout le DataFrame lors des
    changements d'onglet, des sélections de fonds et des reruns Streamlit.

    Ordre des colonnes :
    - Name (Share)
    - ISIN
    - TER
    - Client
    - Min. Subscription
    - Ongoing charges
    - Transaction fees
    - Performance fees

    Le tableau reste trié par TER croissant.
    Les TER nuls ou absents sont placés en fin de tableau.
    """
    subset = dataframe[
        dataframe[COL_FUND_CODE].eq(
            _normalize_code(code)
        )
    ].copy()

    if subset.empty:
        return pd.DataFrame()

    col_name_share = "Name (Share)"
    col_isin = "ISIN Code/Pseudo ISIN Code"
    col_investors = "Investors Nature"
    col_min_investment = (
        "Min. invest. 1st subscription"
    )
    col_unit = "1st subscribed unit"
    col_initial_nav = "Initial Net Asset Value"

    col_ongoing = (
        "Current Ongoing charges "
        "(EA_OGC from Amira) (%)"
    )
    col_transaction = (
        "Current Transaction fees "
        "(EA_TRX from Amira) (%)"
    )
    col_performance = (
        "Current Performance fees "
        "(EA_PF from Amira) (%)"
    )
    col_admin = "Administrative Fees (%)"
    col_management = "Management fees (%)"
    col_sr = "S/R"
    col_registration_countries = COL_REGISTRATION_COUNTRIES

    required_columns = [
        col_name_share,
        col_isin,
        col_registration_countries,
        col_investors,
        col_min_investment,
        col_unit,
        col_initial_nav,
        col_ongoing,
        col_transaction,
        col_performance,
        col_admin,
        col_management,
        col_sr,
    ]

    for column in required_columns:
        if column not in subset.columns:
            subset[column] = np.nan

    subset[col_name_share] = (
        subset[col_name_share]
        .astype("string")
        .fillna("")
        .str.replace(
            "\xa0",
            " ",
            regex=False,
        )
        .str.strip()
    )

    subset[col_isin] = (
        subset[col_isin]
        .astype("string")
        .fillna("")
        .str.replace(
            "\xa0",
            "",
            regex=False,
        )
        .str.replace(
            r"\s+",
            "",
            regex=True,
        )
        .str.upper()
        .replace(
            {
                "NAN": "",
                "NONE": "",
                "<NA>": "",
            }
        )
    )

    ter_columns = [
        col_ongoing,
        col_transaction,
        col_performance,
    ]

    numeric_fee_columns = [
        *ter_columns,
        col_admin,
        col_management,
    ]

    for column in numeric_fee_columns:
        subset[column] = (
            subset[column]
            .astype("string")
            .str.replace("\xa0", " ", regex=False)
            .str.strip()
            .str.replace("%", "", regex=False)
            .str.replace(" ", "", regex=False)
            .str.replace(",", ".", regex=False)
        )
        subset[column] = pd.to_numeric(
            subset[column],
            errors="coerce",
        )

    subset[col_sr] = (
        subset[col_sr]
        .astype("string")
        .fillna("")
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
        .replace({
            "nan": "",
            "None": "",
            "<NA>": "",
        })
    )

    subset["TER"] = subset[
        ter_columns
    ].sum(
        axis=1,
        numeric_only=True,
        min_count=1,
    )

    subset["Client"] = (
        subset[col_investors]
        .astype("string")
        .fillna("")
        .str.replace(
            "\xa0",
            " ",
            regex=False,
        )
        .str.strip()
    )

    minimum_investment = pd.to_numeric(
        subset[col_min_investment],
        errors="coerce",
    )

    initial_nav = pd.to_numeric(
        subset[col_initial_nav],
        errors="coerce",
    )

    unit = (
        subset[col_unit]
        .astype("string")
        .fillna("")
        .str.strip()
        .str.casefold()
    )

    minimum_subscription = pd.Series(
        np.nan,
        index=subset.index,
        dtype="float64",
    )

    is_currency_amount = unit.isin(
        {
            "euros",
            "eur",
            "usd",
            "equivalent in usd of eur",
        }
    )

    minimum_subscription.loc[
        is_currency_amount
    ] = minimum_investment.loc[
        is_currency_amount
    ]

    minimum_subscription.loc[
        ~is_currency_amount
    ] = (
        minimum_investment.loc[
            ~is_currency_amount
        ]
        * initial_nav.loc[
            ~is_currency_amount
        ]
    )

    minimum_subscription_column = (
        "Min. Subscription (€)"
    )

    subset[
        minimum_subscription_column
    ] = minimum_subscription

    ongoing_label = (
        _strip_parentheses(col_ongoing)
        or "Current Ongoing charges"
    )

    transaction_label = (
        _strip_parentheses(col_transaction)
        or "Current Transaction fees"
    )

    performance_label = (
        _strip_parentheses(col_performance)
        or "Current Performance fees"
    )

    output = subset[
        [
            col_name_share,
            col_isin,
            col_registration_countries,
            "TER",
            "Client",
            minimum_subscription_column,
            col_ongoing,
            col_transaction,
            col_performance,
            col_admin,
            col_management,
            col_sr,
        ]
    ].copy()

    output = output.rename(
        columns={
            col_ongoing: "Current Ongoing charges",
            col_transaction: "Current Transaction fees",
            col_performance: "Current Performance fees",
        }
    )

    registration_status = subset.get(
        COL_REGISTRATION_STATUS,
        pd.Series("", index=subset.index),
    ).astype("string").fillna("").str.strip().str.casefold()

    registration_countries = subset.get(
        COL_COUNTRY_OF_REGISTRATION,
        pd.Series("", index=subset.index),
    ).astype("string").fillna("").str.strip()

    registered_countries = (
        pd.DataFrame(
            {
                "__share_name": subset[col_name_share],
                "__share_isin": subset[col_isin],
                "__status": registration_status,
                "__country": registration_countries,
            },
            index=subset.index,
        )
        .loc[lambda frame: (
            frame["__status"].eq("registered")
            & frame["__country"].ne("")
        )]
        .groupby(
            ["__share_name", "__share_isin"],
            dropna=False,
        )["__country"]
        .agg(
            lambda values: ", ".join(
                dict.fromkeys(
                    str(value).strip()
                    for value in values
                    if str(value).strip()
                )
            )
        )
    )

    output["Registration countries"] = [
        registered_countries.get(
            (name, isin),
            "",
        )
        for name, isin in zip(
            subset[col_name_share],
            subset[col_isin],
        )
    ]

    output["MS ratings"] = subset.loc[
        output.index,
        "__MS ratings",
    ].fillna("") if "__MS ratings" in subset.columns else ""

    output = output.drop_duplicates(
        subset=[
            col_name_share,
            col_isin,
        ],
        keep="first",
    ).reset_index(drop=True)

    ter_values = pd.to_numeric(
        output["TER"],
        errors="coerce",
    )

    output["__ter_zero__"] = (
        ter_values.eq(0)
        | ter_values.isna()
    )

    output["__ter_sort__"] = np.where(
        output["__ter_zero__"].to_numpy(),
        np.inf,
        ter_values.astype(float).to_numpy(),
    )

    output = (
        output.sort_values(
            [
                "__ter_zero__",
                "__ter_sort__",
                col_name_share,
                col_isin,
            ],
            ascending=[
                True,
                True,
                True,
                True,
            ],
            kind="stable",
            na_position="last",
        )
        .drop(
            columns=[
                "__ter_zero__",
                "__ter_sort__",
            ]
        )
        .reset_index(drop=True)
    )

    return output


def build_overview_fees_table(
    dataframe: pd.DataFrame,
    *,
    selected_level_2: str,
    selected_level_3: str,
) -> pd.DataFrame:
    """
    Construit le tableau consolidé des share classes correspondant
    aux Business Lines sélectionnées.
    """
    if dataframe is None or dataframe.empty:
        return pd.DataFrame()

    filtered = dataframe.copy()

    if selected_level_2 != "All":
        filtered = filtered[
            filtered[
                COL_BUSINESS_LINE_LEVEL_2
            ].eq(selected_level_2)
        ].copy()

    if selected_level_3 != "All":
        filtered = filtered[
            filtered[
                COL_BUSINESS_LINE_LEVEL_3
            ].eq(selected_level_3)
        ].copy()

    if filtered.empty:
        return pd.DataFrame()

    fund_rows = build_fund_options(
        filtered
    )

    result_frames: list[pd.DataFrame] = []

    for _, fund_row in fund_rows.iterrows():
        fund_name = str(
            fund_row["Fund"]
        )

        fund_code = str(
            fund_row["Code PTF"]
        )

        fund_fees = fees_table(
            filtered,
            fund_code,
        )

        if fund_fees.empty:
            continue

        fund_fees.insert(
            0,
            "Fund",
            fund_name,
        )

        result_frames.append(
            fund_fees
        )

    if not result_frames:
        return pd.DataFrame()

    output = pd.concat(
        result_frames,
        ignore_index=True,
    )

    # Overview conserve le même tableau de fees que l'onglet ID Cards,
    # sans afficher la colonne Client.
    output = output.drop(
        columns=["Client"],
        errors="ignore",
    )

    return (
        output.sort_values(
            [
                "Fund",
                "TER",
                "Name (Share)",
                "ISIN Code/Pseudo ISIN Code",
            ],
            ascending=[
                True,
                True,
                True,
                True,
            ],
            kind="stable",
            na_position="last",
        )
        .reset_index(drop=True)
    )


# =============================================================================
# EXCEL EXPORT
# =============================================================================

def _format_fee_worksheet(
    worksheet: Any,
    dataframe: pd.DataFrame,
    title: str,
) -> None:
    """
    Applique le design Excel du tableau de fees.
    """
    column_count = max(
        len(dataframe.columns),
        1,
    )

    worksheet.merge_cells(
        start_row=1,
        start_column=1,
        end_row=1,
        end_column=column_count,
    )

    title_cell = worksheet.cell(
        row=1,
        column=1,
        value=title,
    )

    title_cell.font = Font(
        name="Aptos Display",
        size=16,
        bold=True,
        color="FFFFFF",
    )

    title_cell.fill = PatternFill(
        fill_type="solid",
        fgColor="004F9F",
    )

    title_cell.alignment = Alignment(
        horizontal="left",
        vertical="center",
    )

    worksheet.row_dimensions[1].height = 28

    header_fill = PatternFill(
        fill_type="solid",
        fgColor="00A0E3",
    )

    identity_fill = PatternFill(
        fill_type="solid",
        fgColor="004F9F",
    )

    fee_fill = PatternFill(
        fill_type="solid",
        fgColor="0F5B73",
    )

    border_side = Side(
        style="thin",
        color="D0D5DD",
    )

    header_border = Border(
        left=border_side,
        right=border_side,
        top=border_side,
        bottom=border_side,
    )

    identity_columns = {
        "Name (Share)",
        "ISIN Code/Pseudo ISIN Code",
        "Registration countries",
        "Fund",
    }

    fee_columns = {
        "TER",
        "Current Ongoing charges",
        "Current Transaction fees",
        "Current Performance fees",
        "Administrative Fees (%)",
        "Management fees (%)",
        "S/R",
    }

    for column_index, column_name in enumerate(
        dataframe.columns,
        start=1,
    ):
        cell = worksheet.cell(
            row=2,
            column=column_index,
        )

        cell.font = Font(
            name="Aptos",
            size=10,
            bold=True,
            color="FFFFFF",
        )

        cell.fill = (
            identity_fill
            if column_name in identity_columns
            else fee_fill
            if column_name in fee_columns
            else header_fill
        )

        cell.alignment = Alignment(
            horizontal="center",
            vertical="center",
            wrap_text=True,
        )

        cell.border = header_border

    row_fill_even = PatternFill(
        fill_type="solid",
        fgColor="F4F7FB",
    )

    row_fill_odd = PatternFill(
        fill_type="solid",
        fgColor="FFFFFF",
    )

    for row_index in range(
        3,
        worksheet.max_row + 1,
    ):
        row_fill = (
            row_fill_even
            if row_index % 2 == 0
            else row_fill_odd
        )

        for column_index in range(
            1,
            worksheet.max_column + 1,
        ):
            cell = worksheet.cell(
                row=row_index,
                column=column_index,
            )

            cell.fill = row_fill
            cell.border = header_border
            cell.alignment = Alignment(
                vertical="top",
                wrap_text=True,
            )

            column_name = dataframe.columns[
                column_index - 1
            ]

            if column_name in fee_columns:
                cell.number_format = "0.000"

            elif column_name == "Min. Subscription (€)":
                cell.number_format = '#,##0 "€"'

    preferred_widths = {
        "Fund": 42,
        "Name (Share)": 44,
        "ISIN Code/Pseudo ISIN Code": 24,
        "Registration countries": 24,
        "TER": 12,
        "Client": 28,
        "Min. Subscription (€)": 22,
        "Current Ongoing charges": 18,
        "Current Transaction fees": 18,
        "Current Performance fees": 18,
        "Administrative Fees (%)": 18,
        "Management fees (%)": 18,
        "S/R": 12,
        "MS ratings": 12,
    }

    for column_index, column_name in enumerate(
        dataframe.columns,
        start=1,
    ):
        worksheet.column_dimensions[
            get_column_letter(column_index)
        ].width = preferred_widths.get(
            column_name,
            20,
        )

    worksheet.freeze_panes = "A3"

    if worksheet.max_row >= 2:
        worksheet.auto_filter.ref = (
            f"A2:"
            f"{get_column_letter(worksheet.max_column)}"
            f"{worksheet.max_row}"
        )

    worksheet.sheet_view.showGridLines = False


@st.cache_data(show_spinner=False)
def _fees_to_excel_bytes(
    dataframe: pd.DataFrame,
    *,
    title: str = "Share classes and fees",
) -> bytes:
    buffer = io.BytesIO()

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        dataframe.to_excel(
            writer,
            index=False,
            sheet_name="Fees",
            startrow=1,
        )

        worksheet = writer.book["Fees"]

        _format_fee_worksheet(
            worksheet,
            dataframe,
            title,
        )

    buffer.seek(0)
    return buffer.getvalue()


@st.cache_data(show_spinner=False)
def _build_multi_fund_fees_workbook(
    dataframe: pd.DataFrame,
    selected_funds: pd.DataFrame,
) -> bytes:
    """
    Construit un classeur avec un onglet Excel par fonds.

    Chaque feuille :
    - contient uniquement le fonds correspondant ;
    - conserve l'ISIN immédiatement après le nom de la share class ;
    - est triée par TER comme les tableaux du dashboard ;
    - utilise le design Amundi.
    """
    buffer = io.BytesIO()
    existing_sheet_names: set[str] = set()
    written_sheets = 0

    with pd.ExcelWriter(
        buffer,
        engine="openpyxl",
    ) as writer:
        for _, fund_row in selected_funds.iterrows():
            fund_name = str(
                fund_row["Fund"]
            )

            fund_code = str(
                fund_row["Code PTF"]
            )

            fund_fees = fees_table(
                dataframe,
                fund_code,
            )

            if fund_fees.empty:
                continue

            sheet_name = _safe_sheet_name(
                fund_code or fund_name,
                existing_sheet_names,
            )

            fund_fees.to_excel(
                writer,
                sheet_name=sheet_name,
                index=False,
                startrow=1,
            )

            worksheet = writer.book[
                sheet_name
            ]

            _format_fee_worksheet(
                worksheet,
                fund_fees,
                (
                    f"{fund_name} — "
                    f"{fund_code} — Fees"
                ),
            )

            written_sheets += 1

        if written_sheets == 0:
            empty_dataframe = pd.DataFrame(
                {
                    "Message": [
                        "No fee data available for the selected funds."
                    ]
                }
            )

            empty_dataframe.to_excel(
                writer,
                sheet_name="No Data",
                index=False,
            )

    buffer.seek(0)
    return buffer.getvalue()


# =============================================================================
# MONEY MARKET HELPERS
# =============================================================================

def _estimate_min_first_investment(
    minimum_investment: Any,
    unit_type: Any,
    nav: Any,
) -> float | None:
    if minimum_investment is None:
        return None

    try:
        if pd.isna(minimum_investment):
            return None
    except (TypeError, ValueError):
        pass

    try:
        investment_value = float(
            minimum_investment
        )
    except (TypeError, ValueError):
        return None

    normalized_unit = (
        ""
        if unit_type is None
        else str(unit_type).strip().casefold()
    )

    try:
        nav_value = (
            float(nav)
            if nav is not None
            and not pd.isna(nav)
            else None
        )
    except (TypeError, ValueError):
        nav_value = None

    if normalized_unit == "unit(s)":
        return (
            investment_value * nav_value
            if nav_value is not None
            else None
        )

    if (
        normalized_unit
        == "thousandth unit(s)/share(s)"
    ):
        return (
            investment_value
            / 1000.0
            * nav_value
            if nav_value is not None
            else None
        )

    if normalized_unit in {
        "euros",
        "eur",
        "usd",
        "equivalent in usd of eur",
    }:
        return investment_value

    return investment_value


# =============================================================================
# PAGE CSS
# =============================================================================

def apply_idcards_css() -> None:
    st.markdown(
        f"""
<style>
/* =========================================================================
   Hide Streamlit execution placeholders
   ========================================================================= */

[data-testid="stStatusWidget"],
[data-testid="stStatusWidget"] *,
[data-testid="stRunningMan"],
[data-testid="stSkeleton"],
[data-testid="stSkeleton"] *,
div[class*="stSkeleton"],
div[class*="skeleton"] {{
  visibility: hidden !important;
  opacity: 0 !important;
  pointer-events: none !important;
}}

/* =========================================================================
   Page
   ========================================================================= */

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
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1360px;
  padding-top: 1.2rem;
  padding-bottom: 2rem;
}}

footer,
#MainMenu {{
  visibility: hidden;
}}

/* =========================================================================
   Sidebar
   ========================================================================= */

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 340px !important;
  max-width: 340px !important;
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
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div,
section[data-testid="stSidebar"]
[data-testid="stWidgetLabel"] {{
  color: rgba(244,250,255,0.92) !important;
}}

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: #DDF7FF !important;
}}

/* =========================================================================
   Hero
   ========================================================================= */

.hero-wrap {{
  display: flex;
  justify-content: center;
  align-items: center;
  margin-top: 1.05rem;
  margin-bottom: 1rem;
}}

.hero-shell {{
  position: relative;
  width: min(100%, 1160px);
  padding: 1.3rem 1.35rem 1.1rem;
  overflow: hidden;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 30px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.76),
      rgba(7,13,25,0.58)
    );
  box-shadow:
    0 24px 80px rgba(0,0,0,0.46),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}}

.hero-shell::before {{
  content: "";
  position: absolute;
  inset: -2px;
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
    radial-gradient(
      circle at 50% 100%,
      rgba(0,160,227,0.08),
      transparent 20%
    );
  pointer-events: none;
}}

.hero-title {{
  position: relative;
  z-index: 1;
  margin: 0;
  color: #F4FBFF;
  font-size: clamp(2rem, 5.6vw, 4.15rem);
  font-weight: 850;
  line-height: 0.98;
  letter-spacing: -0.05em;
  text-shadow: 0 0 40px rgba(0,160,227,0.18);
}}

/* =========================================================================
   Module navigation
   ========================================================================= */

.idc-navigation-caption {{
  margin: 0 auto 0.35rem;
  color: rgba(244,250,255,0.56);
  font-size: 0.74rem;
  text-align: center;
}}

div[data-testid="stSegmentedControl"] {{
  width: 100% !important;
  margin-bottom: 0.85rem !important;
  padding: 0.32rem !important;
  border: 1px solid rgba(0,160,227,0.24) !important;
  border-radius: 15px !important;
  background: rgba(10,15,25,0.42) !important;
}}

div[data-testid="stSegmentedControl"] button,
div[data-testid="stSegmentedControl"] [role="radio"] {{
  min-height: 42px !important;
  color: rgba(244,250,255,0.74) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.74) !important;
  border: 1px solid transparent !important;
  border-radius: 11px !important;
  background: transparent !important;
  font-weight: 800 !important;
}}

div[data-testid="stSegmentedControl"] button:hover,
div[data-testid="stSegmentedControl"] [role="radio"]:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-color: rgba(56,194,255,0.34) !important;
  background: rgba(0,160,227,0.10) !important;
}}

div[data-testid="stSegmentedControl"]
button[aria-selected="true"],
div[data-testid="stSegmentedControl"]
button[aria-pressed="true"],
div[data-testid="stSegmentedControl"]
[role="radio"][aria-checked="true"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-color: rgba(56,194,255,0.66) !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.92),
      rgba(0,79,159,0.88)
    ) !important;
  box-shadow:
    0 9px 22px rgba(0,160,227,0.18),
    inset 0 1px 0 rgba(255,255,255,0.09) !important;
}}

/* Radio fallback */
div[data-testid="stRadio"] div[role="radiogroup"] {{
  display: flex !important;
  flex-wrap: wrap !important;
  gap: 0.45rem !important;
  margin-bottom: 0.85rem;
  padding: 0.32rem;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 15px;
  background: rgba(10,15,25,0.42);
}}

div[data-testid="stRadio"] div[role="radiogroup"] > label {{
  padding: 0.55rem 0.8rem !important;
  border: 1px solid rgba(56,194,255,0.28);
  border-radius: 10px;
  color: #F4FAFF !important;
}}

/* =========================================================================
   Titles and cards
   ========================================================================= */

.section-title {{
  margin: 0.15rem 0 0.65rem;
  color: #DDF7FF;
  font-size: 1.03rem;
  font-weight: 850;
  letter-spacing: -0.01em;
}}

.kv-card {{
  padding: 1rem;
  border: 1px solid rgba(0,160,227,0.18);
  border-radius: 20px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.80),
      rgba(8,13,24,0.72)
    );
  box-shadow:
    0 18px 46px rgba(0,0,0,0.32),
    inset 0 1px 0 rgba(255,255,255,0.04);
  backdrop-filter: blur(16px) saturate(150%);
  -webkit-backdrop-filter: blur(16px) saturate(150%);
}}

.kv-grid {{
  display: grid;
  grid-template-columns: repeat(2, minmax(0,1fr));
  gap: 0.72rem;
}}

.kv-row {{
  padding: 0.9rem 0.95rem;
  border: 1px solid rgba(0,160,227,0.14);
  border-radius: 16px;
  background:
    linear-gradient(
      180deg,
      rgba(18,25,40,0.72),
      rgba(10,15,26,0.66)
    );
  box-shadow: 0 10px 24px rgba(0,0,0,0.18);
}}

.kv-label {{
  margin-bottom: 0.32rem;
  color: #DDF7FF;
  font-size: 0.75rem;
  font-weight: 700;
  letter-spacing: 0.01em;
}}

.kv-value {{
  color: #F4FAFF;
  font-size: 0.95rem;
  font-weight: 700;
  line-height: 1.35;
  word-break: break-word;
}}

.idc-muted {{
  color: rgba(238,245,255,0.58);
  font-weight: 600;
}}

/* =========================================================================
   Widgets
   ========================================================================= */

div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"]
div[data-baseweb="select"] > div {{
  min-height: 48px !important;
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

div[data-testid="stSelectbox"]
div[data-baseweb="select"] *,
div[data-testid="stSelectbox"]
div[data-baseweb="select"] input,
div[data-testid="stMultiSelect"]
div[data-baseweb="select"] *,
div[data-testid="stMultiSelect"]
div[data-baseweb="select"] input {{
  color: #38C2FF !important;
  -webkit-text-fill-color: #38C2FF !important;
  font-weight: 650 !important;
}}

div[data-testid="stSelectbox"] label,
div[data-testid="stMultiSelect"] label,
div[data-testid="stSelectbox"]
[data-testid="stWidgetLabel"],
div[data-testid="stMultiSelect"]
[data-testid="stWidgetLabel"] {{
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  font-weight: 750 !important;
}}

div[data-testid="stMultiSelect"]
[data-baseweb="tag"] {{
  color: #DDF7FF !important;
  border: 1px solid rgba(56,194,255,0.28) !important;
  border-radius: 999px !important;
  background: rgba(0,160,227,0.18) !important;
}}

div[data-baseweb="popover"],
div[data-baseweb="menu"] {{
  color: #F4FAFF !important;
  border: 1px solid rgba(0,160,227,0.26) !important;
  border-radius: 12px !important;
  background: #0E1626 !important;
  box-shadow: 0 18px 46px rgba(0,0,0,0.40) !important;
}}

div[data-baseweb="popover"] [role="option"],
div[data-baseweb="menu"] [role="option"] {{
  color: rgba(244,250,255,0.90) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.90) !important;
  background: #0E1626 !important;
}}

div[data-baseweb="popover"] [role="option"]:hover,
div[data-baseweb="menu"] [role="option"]:hover,
div[data-baseweb="popover"]
[role="option"][aria-selected="true"],
div[data-baseweb="menu"]
[role="option"][aria-selected="true"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background: rgba(0,160,227,0.16) !important;
}}

/* =========================================================================
   Buttons
   ========================================================================= */

.stButton > button,
div[data-testid="stDownloadButton"] button {{
  width: 100%;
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
  box-shadow: 0 12px 26px rgba(0,0,0,0.20) !important;
  font-weight: 750 !important;
}}

.stButton > button:hover,
div[data-testid="stDownloadButton"] button:hover {{
  background:
    linear-gradient(
      135deg,
      rgba(0,79,159,0.95),
      rgba(0,160,227,0.90)
    ) !important;
}}

div[data-testid="stDownloadButton"] svg {{
  display: none !important;
}}

/* =========================================================================
   Main selector
   ========================================================================= */

.idc-fund-selector-anchor {{
  display: block;
  width: 100%;
  height: 0;
  overflow: hidden;
}}

div[data-testid="stElementContainer"]
:has(.idc-fund-selector-anchor)
+ div[data-testid="stElementContainer"] {{
  width: 100% !important;
  margin: 0 0 1rem !important;
}}

div[data-testid="stElementContainer"]
:has(.idc-fund-selector-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="select"] > div {{
  min-height: 52px !important;
  border-radius: 14px !important;
}}

@media (max-width: 800px) {{
  .kv-grid {{
    grid-template-columns: 1fr;
  }}
}}
</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# GENERIC RENDERING
# =============================================================================

def render_hero(
    title: str,
) -> None:
    st.markdown(
        f"""
<div class="hero-wrap">
  <div class="hero-shell">
    <div class="hero-title">
      {_escape(title)}
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def render_section_title(
    title: str,
) -> None:
    st.markdown(
        (
            "<div class='section-title'>"
            f"{_escape(title)}"
            "</div>"
        ),
        unsafe_allow_html=True,
    )


def render_key_value_section(
    rows: list[tuple[str, str]],
) -> None:
    items: list[str] = []

    for label, value in rows:
        display_value = (
            _escape(value)
            if value != "—"
            else (
                "<span class='idc-muted'>"
                "—"
                "</span>"
            )
        )

        items.append(
            f"""
<div class="kv-row">
  <div class="kv-label">
    {_escape(label)}
  </div>
  <div class="kv-value">
    {display_value}
  </div>
</div>
"""
        )

    st.markdown(
        (
            "<div class='kv-card'>"
            "<div class='kv-grid'>"
            f"{''.join(items)}"
            "</div>"
            "</div>"
        ),
        unsafe_allow_html=True,
    )


def _format_kv_field(
    row: pd.Series,
    field: str,
) -> str:
    value: Any = row.get(
        field,
        "",
    )

    if field == "Launch Date (sub-fund)":
        return _fmt_date_yyyy_mm_dd(
            value
        )

    if field == "Commercial text of benchmark (BIP)":
        return _fmt_raw_text(value)

    if field == "Recommended Holding Period (years)":
        return _fmt_int_no_decimals(value)

    if field == "SRI note":
        return _fmt_int_no_decimals(
            value
        )

    if field == "Name (Manager)":
        first_name = (
            ""
            if _is_blank(value)
            else str(value).strip()
        )

        surname_value = row.get(
            "Surname (Manager)",
            "",
        )

        surname = (
            ""
            if _is_blank(surname_value)
            else str(surname_value).strip()
        )

        return (
            f"{surname} {first_name}"
            .strip()
        )

    return (
        ""
        if _is_blank(value)
        else str(value).strip()
    )


def kv_table(
    row: pd.Series,
    fields: list[str],
) -> None:
    rows: list[tuple[str, str]] = []

    for field in fields:
        value = _format_kv_field(
            row,
            field,
        )

        rows.append(
            (
                field,
                value or "—",
            )
        )

    render_key_value_section(rows)


# =============================================================================
# MODULE NAVIGATION
# =============================================================================

def _render_module_navigation() -> str:
    """
    Navigation contrôlée par session_state.

    Contrairement à st.tabs :
    - l'onglet actif est explicitement conservé ;
    - ID Cards est sélectionné au premier affichage ;
    - seul le module actif est exécuté ;
    - les gros tableaux des autres onglets ne sont pas construits.
    """
    active_tab = st.session_state.get(
        "idc_active_tab",
        DEFAULT_ID_CARDS_TAB,
    )

    if active_tab not in ID_CARDS_TABS:
        active_tab = DEFAULT_ID_CARDS_TAB
        st.session_state[
            "idc_active_tab"
        ] = active_tab

    st.markdown(
        (
            '<div class="idc-navigation-caption">'
            "Select an ID Cards module"
            "</div>"
        ),
        unsafe_allow_html=True,
    )

    segmented_control = getattr(
        st,
        "segmented_control",
        None,
    )

    if callable(segmented_control):
        try:
            selected = segmented_control(
                "ID Cards module",
                options=ID_CARDS_TABS,
                default=active_tab,
                key="idc_active_tab",
                label_visibility="collapsed",
            )

            return str(
                selected or active_tab
            )

        except TypeError:
            pass

    return st.radio(
        "ID Cards module",
        options=ID_CARDS_TABS,
        index=ID_CARDS_TABS.index(
            active_tab
        ),
        horizontal=True,
        key="idc_active_tab",
        label_visibility="collapsed",
    )


# =============================================================================
# SVG TABLE
# =============================================================================

def _svg_safe_json(
    data: Any,
) -> str:
    return (
        json.dumps(
            data,
            ensure_ascii=False,
            default=str,
        )
        .replace(
            "</",
            "<\\/",
        )
    )


def _svg_cell_value(
    value: Any,
    kind: str,
    decimals: int = 2,
) -> tuple[str, Any]:
    if value is None:
        return "—", None

    try:
        if pd.isna(value):
            return "—", None
    except (TypeError, ValueError):
        pass

    if value == "":
        return "", ""

    if kind in {
        "number",
        "amount",
        "fee",
    }:
        try:
            number = float(value)
        except (TypeError, ValueError):
            text = str(value).strip()
            return (
                text or "—",
                text.casefold(),
            )

        if kind == "amount":
            return (
                f"{number:,.0f}".replace(",", " "),
                number,
            )

        if kind == "fee":
            return f"{number:.3f}", number

        return (
            f"{number:,.{decimals}f}".replace(",", " "),
            number,
        )

    if kind == "date":
        formatted = _fmt_date_display(
            value
        )

        parsed = pd.to_datetime(
            value,
            errors="coerce",
            dayfirst=True,
        )

        sort_value = (
            parsed.isoformat()
            if pd.notna(parsed)
            else formatted.casefold()
        )

        return formatted, sort_value

    text = str(value).strip()

    return (
        text or "—",
        text.casefold(),
    )


def _build_svg_table(
    dataframe: pd.DataFrame,
    columns_spec: list[dict[str, Any]],
    *,
    table_id: str,
    title: str,
    subtitle: str = "Click a column header to sort",
    empty_message: str = "No data available.",
    max_visible_rows: int = 14,
) -> str:
    """
    Tableau SVG triable avec export CSV, PNG et plein écran.
    """
    safe_table_id = re.sub(
        r"[^A-Za-z0-9_-]+",
        "_",
        table_id,
    )

    source_dataframe = (
        dataframe.reset_index(
            drop=True
        ).copy()
        if dataframe is not None
        else pd.DataFrame()
    )

    rows: list[dict[str, Any]] = []

    previous_fund: str | None = None
    fund_group_index = -1

    for _, source_row in source_dataframe.iterrows():
        current_fund = str(
            source_row.get(
                "Fund",
                "",
            )
        ).strip()

        if "Fund" in source_dataframe.columns:
            if current_fund != previous_fund:
                fund_group_index += 1
                first_fund_row = True
                previous_fund = current_fund
            else:
                first_fund_row = False
        else:
            fund_group_index += 1
            first_fund_row = True

        cells: list[dict[str, Any]] = []

        for spec in columns_spec:
            key = str(spec["key"])
            kind = str(
                spec.get(
                    "kind",
                    "text",
                )
            )

            decimals = int(
                spec.get(
                    "decimals",
                    2,
                )
            )

            display_value = source_row.get(
                key,
                np.nan,
            )

            if (
                key == "Fund"
                and "Fund" in source_dataframe.columns
                and not first_fund_row
            ):
                display_value = ""

            display, sort_value = _svg_cell_value(
                display_value,
                kind,
                decimals,
            )

            if (
                key == "Fund"
                and "Fund" in source_dataframe.columns
            ):
                sort_value = current_fund

            cells.append(
                {
                    "text": display,
                    "sort": sort_value,
                }
            )

        rows.append(
            {
                "cells": cells,
                "fundGroup": fund_group_index,
                "firstFundRow": first_fund_row,
            }
        )

    columns = [
        {
            "key": str(spec["key"]),
            "label": re.sub(
                r"<br\s*/?>",
                "\n",
                str(
                    spec.get(
                        "label",
                        spec["key"],
                    )
                ),
                flags=re.IGNORECASE,
            ),
            "kind": str(
                spec.get(
                    "kind",
                    "text",
                )
            ),
            "width": int(
                spec.get(
                    "width_px",
                    150,
                )
            ),
            "align": str(
                spec.get(
                    "align",
                    "left",
                )
            ),
            "maxLines": int(
                spec.get(
                    "max_lines",
                    3,
                )
            ),
            "headerGroup": str(
                spec.get(
                    "header_group",
                    "other",
                )
            ),
        }
        for spec in columns_spec
    ]

    payload = {
        "columns": columns,
        "rows": rows,
        "emptyMessage": empty_message,
    }

    payload_json = _svg_safe_json(
        payload
    )

    table_width = sum(
        column["width"]
        for column in columns
    )

    header_height = 92
    row_height = 58

    visible_rows = min(
        max(len(rows), 1),
        max_visible_rows,
    )

    # Réserve explicitement la hauteur de la barre horizontale afin qu'elle
    # reste toujours visible dans le composant hors plein écran.
    horizontal_scrollbar_height = 18

    viewport_height = (
        header_height
        + visible_rows * row_height
        + horizontal_scrollbar_height
    )

    body_height = (
        max(len(rows), 1)
        * row_height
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
  background: transparent;
  color: #F4FAFF;
  font-family: Inter, "Segoe UI", Aptos, Arial, sans-serif;
}}

.svg-table-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.96),
      rgba(8,13,24,0.92)
    );
  box-shadow:
    0 18px 46px rgba(0,0,0,0.32),
    inset 0 1px 0 rgba(255,255,255,0.04);
}}

.svg-table-toolbar {{
  padding: 0.78rem 0.9rem 0.7rem 1rem;
  border-bottom: 1px solid rgba(255,255,255,0.08);
}}

.svg-table-toolbar-top {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.8rem;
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
}}

.svg-table-action {{
  width: 30px;
  height: 30px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 8px;
  background: rgba(14,20,34,0.95);
  color: #F4FAFF;
  cursor: pointer;
}}

.svg-table-action:hover {{
  border-color: rgba(0,160,227,0.65);
  background: rgba(0,160,227,0.18);
}}

.svg-table-header {{
  position: relative;
  width: 100%;
  height: {header_height}px;
  overflow: hidden;
  border-bottom: 1px solid rgba(0,160,227,0.32);
  background: rgba(8,13,24,0.98);
}}

.svg-table-header svg {{
  position: absolute;
  inset: 0 auto auto 0;
  display: block;
  width: {table_width}px;
  min-width: {table_width}px;
  height: {header_height}px;
  transform: translate3d(0,0,0);
  will-change: transform;
}}

.svg-table-scroll {{
  width: 100%;
  min-width: 0;
  height: {viewport_height - header_height}px;
  max-height: {viewport_height - header_height}px;
  overflow-x: scroll !important;
  overflow-y: scroll !important;
  scrollbar-width: auto;
  scrollbar-color: #38C2FF rgba(255,255,255,0.18);
  scrollbar-gutter: stable;
}}

.svg-table-shell:not(:fullscreen) .svg-table-scroll {{
  scrollbar-color: #38C2FF rgba(255,255,255,0.22);
}}

.svg-table-shell:not(:fullscreen) .svg-table-scroll::-webkit-scrollbar-thumb {{
  background: linear-gradient(90deg, #004F9F, #00A0E3, #39B2B6);
  box-shadow: 0 0 8px rgba(56,194,255,0.72);
}}

.svg-table-scroll::after {{
  content: "";
  display: block;
  width: 1px;
  min-width: 1px;
  height: 1px;
}}

.svg-table-scroll::-webkit-scrollbar {{
  width: 7px;
  height: 7px;
}}

.svg-table-scroll::-webkit-scrollbar-track {{
  background: transparent;
}}

.svg-table-scroll::-webkit-scrollbar-thumb {{
  border-radius: 999px;
  background: rgba(0,160,227,0.42);
}}

.svg-table-scroll svg {{
  display: block;
  width: {table_width}px;
  min-width: {table_width}px;
  height: {body_height}px;
}}

.svg-table-scroll::-webkit-scrollbar {{
  width: 12px;
  height: 14px;
}}

.svg-table-scroll::-webkit-scrollbar-track {{
  border-radius: 999px;
  background: rgba(255,255,255,0.12);
}}

.svg-table-scroll::-webkit-scrollbar-thumb {{
  min-width: 64px;
  border: 2px solid rgba(8,13,24,0.70);
  border-radius: 999px;
  background: linear-gradient(90deg, #004F9F, #00A0E3, #39B2B6);
  box-shadow: 0 0 8px rgba(56,194,255,0.62);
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

.svg-table-shell:fullscreen
.svg-table-scroll {{
  height: calc(100vh - 160px);
  max-height: calc(100vh - 160px);
}}
</style>
</head>

<body>
<div
  class="svg-table-shell"
  id="{safe_table_id}_shell"
>
  <div class="svg-table-toolbar">
    <div class="svg-table-toolbar-top">
      <div class="svg-table-title">
        {html_lib.escape(title)}
      </div>

      <div class="svg-table-actions">
        <button
          type="button"
          class="svg-table-action"
          id="{safe_table_id}_excel"
          title="Download CSV for Excel"
        >📥</button>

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

    <div class="svg-table-subtitle">
      {html_lib.escape(subtitle)}
    </div>
  </div>

  <div class="svg-table-header">
    <svg
      id="{safe_table_id}_header_svg"
      xmlns="http://www.w3.org/2000/svg"
    ></svg>
  </div>

  <div
    class="svg-table-scroll"
    id="{safe_table_id}_scroll"
  >
    <svg
      id="{safe_table_id}_body_svg"
      xmlns="http://www.w3.org/2000/svg"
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

  const headerSvg = document.getElementById(
    "{safe_table_id}_header_svg"
  );

  const bodySvg = document.getElementById(
    "{safe_table_id}_body_svg"
  );

  const bodyScroll = document.getElementById(
    "{safe_table_id}_scroll"
  );

  const excelButton = document.getElementById(
    "{safe_table_id}_excel"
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
  const TOTAL_WIDTH = {table_width};

  let currentRows = payload.rows.slice();
  let sortColumn = -1;
  let sortDirection = "none";

  function svgElement(tag, attributes) {{
    const element = document.createElementNS(NS, tag);

    Object.entries(attributes || {{}}).forEach(
      function (entry) {{
        element.setAttribute(
          entry[0],
          String(entry[1])
        );
      }}
    );

    return element;
  }}

  function wrapText(value, width, maxLines) {{
    const text = String(
      value === null || value === undefined
        ? "—"
        : value
    );

    if (!text) return [""];

    const explicitLines = text.split("\\n");
    const maxCharacters = Math.max(
      4,
      Math.floor((width - 20) / 7.1)
    );

    const output = [];

    explicitLines.forEach(function (explicitLine) {{
      const words = explicitLine
        .split(/\\s+/)
        .filter(Boolean);

      if (!words.length) {{
        output.push("");
        return;
      }}

      let current = "";

      words.forEach(function (word) {{
        const candidate = current
          ? current + " " + word
          : word;

        if (candidate.length <= maxCharacters) {{
          current = candidate;
        }} else {{
          if (current) output.push(current);
          current = word;
        }}
      }});

      if (current) output.push(current);
    }});

    if (output.length <= maxLines) {{
      return output;
    }}

    const truncated = output.slice(0, maxLines);
    truncated[truncated.length - 1] += "…";

    return truncated;
  }}

  function addText(parent, options) {{
    const text = svgElement("text", {{
      x: options.x,
      y: options.y,
      fill: options.fill || "#F4FAFF",
      "font-size": options.fontSize || 12,
      "font-weight": options.fontWeight || 600,
      "text-anchor": options.anchor || "start",
      "dominant-baseline": "middle"
    }});

    const lines = wrapText(
      options.text,
      options.width || 120,
      options.maxLines || 1
    );

    const lineHeight = options.lineHeight || 15;
    const firstOffset =
      -((lines.length - 1) * lineHeight) / 2;

    lines.forEach(function (line, index) {{
      const tspan = svgElement("tspan", {{
        x: options.x,
        dy: index === 0
          ? firstOffset
          : lineHeight
      }});

      tspan.textContent = line;
      text.appendChild(tspan);
    }});

    const title = svgElement("title", {{}});
    title.textContent = String(options.text || "—");
    text.appendChild(title);

    parent.appendChild(text);
  }}

  function compareValues(a, b, kind, direction) {{
    const blankA =
      a === null || a === undefined || a === "";

    const blankB =
      b === null || b === undefined || b === "";

    if (blankA && blankB) return 0;
    if (blankA) return 1;
    if (blankB) return -1;

    let result = 0;

    if (["number", "amount", "fee"].includes(kind)) {{
      result = Number(a) - Number(b);
    }} else {{
      result = String(a).localeCompare(
        String(b),
        undefined,
        {{
          numeric: true,
          sensitivity: "base"
        }}
      );
    }}

    return direction === "asc"
      ? result
      : -result;
  }}

  function sortRows(columnIndex) {{
    const direction =
      sortColumn === columnIndex
      && sortDirection === "asc"
        ? "desc"
        : "asc";

    const kind = payload.columns[columnIndex].kind;

    currentRows.sort(function (rowA, rowB) {{
      return compareValues(
        rowA.cells[columnIndex].sort,
        rowB.cells[columnIndex].sort,
        kind,
        direction
      );
    }});

    sortColumn = columnIndex;
    sortDirection = direction;

    render();
  }}

  function syncHeader() {{
    headerSvg.style.transform =
      "translate3d(-"
      + Number(bodyScroll.scrollLeft || 0)
      + "px,0,0)";
  }}

  bodyScroll.addEventListener(
    "scroll",
    function () {{
      window.requestAnimationFrame(syncHeader);
    }},
    {{ passive: true }}
  );

  function renderHeader() {{
    let x = 0;

    const headerColors = {{
      identity: {{
        fill: "rgba(0,79,159,0.78)",
        stroke: "rgba(56,194,255,0.48)"
      }},
      fees: {{
        fill: "rgba(15,91,115,0.82)",
        stroke: "rgba(57,178,182,0.52)"
      }},
      other: {{
        fill: "rgba(74,48,143,0.78)",
        stroke: "rgba(196,167,255,0.42)"
      }}
    }};

    headerSvg.setAttribute("width", TOTAL_WIDTH);
    headerSvg.setAttribute("height", HEADER_HEIGHT);
    headerSvg.setAttribute(
      "viewBox",
      "0 0 " + TOTAL_WIDTH + " " + HEADER_HEIGHT
    );

    payload.columns.forEach(function (column, index) {{
      const group = svgElement("g", {{
        style: "cursor:pointer;"
      }});

      const colors =
        headerColors[column.headerGroup]
        || headerColors.other;

      group.appendChild(
        svgElement("rect", {{
          x: x,
          y: 0,
          width: column.width,
          height: HEADER_HEIGHT,
          fill: colors.fill,
          stroke: colors.stroke,
          "stroke-width": 1
        }})
      );

      let textX = x + 14;
      let anchor = "start";

      if (column.align === "right") {{
        textX = x + column.width - 14;
        anchor = "end";
      }} else if (column.align === "center") {{
        textX = x + column.width / 2;
        anchor = "middle";
      }}

      addText(group, {{
        x: textX,
        y: HEADER_HEIGHT / 2,
        text: column.label,
        width: column.width - 34,
        maxLines: 3,
        fill: "#FFFFFF",
        fontSize: 12,
        fontWeight: 900,
        anchor: anchor,
        lineHeight: 18
      }});

      const indicator =
        sortColumn === index
          ? sortDirection === "asc"
            ? "▲"
            : "▼"
          : "↕";

      addText(group, {{
        x: x + column.width - 8,
        y: 13,
        text: indicator,
        width: 16,
        maxLines: 1,
        fill: "rgba(255,255,255,0.88)",
        fontSize: 10,
        fontWeight: 900,
        anchor: "end"
      }});

      group.addEventListener(
        "click",
        function () {{
          sortRows(index);
        }}
      );

      headerSvg.appendChild(group);
      x += column.width;
    }});
  }}

  function renderRows() {{
    const bodyHeight =
      Math.max(currentRows.length, 1) * ROW_HEIGHT;

    bodySvg.setAttribute("width", TOTAL_WIDTH);
    bodySvg.setAttribute("height", bodyHeight);
    bodySvg.setAttribute(
      "viewBox",
      "0 0 " + TOTAL_WIDTH + " " + bodyHeight
    );

    if (!currentRows.length) {{
      addText(bodySvg, {{
        x: TOTAL_WIDTH / 2,
        y: ROW_HEIGHT / 2,
        text: payload.emptyMessage,
        width: TOTAL_WIDTH - 40,
        maxLines: 1,
        fill: "rgba(244,250,255,0.66)",
        fontSize: 12,
        anchor: "middle"
      }});

      return;
    }}

    const fundColumnIndex = payload.columns.findIndex(
      function (column) {{
        return column.key === "Fund";
      }}
    );

    currentRows.forEach(function (row, rowIndex) {{
      const y = rowIndex * ROW_HEIGHT;
      let x = 0;

      const rowGroup = svgElement("g", {{}});

      const background =
        row.fundGroup % 2 === 0
          ? "rgba(0,160,227,0.095)"
          : "rgba(57,178,182,0.095)";

      const rowBackground = svgElement("rect", {{
        x: 0,
        y: y,
        width: TOTAL_WIDTH,
        height: ROW_HEIGHT,
        fill: background
      }});

      rowGroup.appendChild(rowBackground);

      rowGroup.addEventListener(
        "mouseenter",
        function () {{
          rowBackground.setAttribute(
            "fill",
            "rgba(0,160,227,0.20)"
          );
        }}
      );

      rowGroup.addEventListener(
        "mouseleave",
        function () {{
          rowBackground.setAttribute(
            "fill",
            background
          );
        }}
      );

      payload.columns.forEach(function (column, columnIndex) {{
        const cell = row.cells[columnIndex];

        if (column.key !== "Fund") {{
          let textX = x + 12;
          let anchor = "start";

          if (column.align === "right") {{
            textX = x + column.width - 12;
            anchor = "end";
          }} else if (column.align === "center") {{
            textX = x + column.width / 2;
            anchor = "middle";
          }}

          addText(rowGroup, {{
            x: textX,
            y: y + ROW_HEIGHT / 2,
            text: cell.text,
            width: column.width - 22,
            maxLines: column.maxLines,
            fill: "rgba(244,250,255,0.90)",
            fontSize: 10,
            fontWeight: 650,
            anchor: anchor,
            lineHeight: 14
          }});
        }}

        rowGroup.appendChild(
          svgElement("line", {{
            x1: x + column.width,
            y1: y,
            x2: x + column.width,
            y2: y + ROW_HEIGHT,
            stroke: "rgba(255,255,255,0.055)",
            "stroke-width": 1
          }})
        );

        x += column.width;
      }});

      rowGroup.appendChild(
        svgElement("line", {{
          x1: 0,
          y1: y + ROW_HEIGHT,
          x2: TOTAL_WIDTH,
          y2: y + ROW_HEIGHT,
          stroke: "rgba(255,255,255,0.055)",
          "stroke-width": 1
        }})
      );

      bodySvg.appendChild(rowGroup);
    }});

    if (fundColumnIndex >= 0) {{
      let groupStart = 0;

      const fundStartX = payload.columns
        .slice(0, fundColumnIndex)
        .reduce(function (total, column) {{
          return total + column.width;
        }}, 0);

      const fundWidth =
        payload.columns[fundColumnIndex].width;

      while (groupStart < currentRows.length) {{
        const groupIndex =
          currentRows[groupStart].fundGroup;

        let groupEnd = groupStart;

        while (
          groupEnd + 1 < currentRows.length
          && currentRows[groupEnd + 1].fundGroup === groupIndex
        ) {{
          groupEnd += 1;
        }}

        const fundName =
          currentRows[groupStart]
          .cells[fundColumnIndex]
          .sort;

        const groupHeight =
          (groupEnd - groupStart + 1) * ROW_HEIGHT;

        addText(bodySvg, {{
          x: fundStartX + 12,
          y: groupStart * ROW_HEIGHT + groupHeight / 2,
          text: fundName || "",
          width: fundWidth - 24,
          maxLines: 4,
          fill: "#F4FAFF",
          fontSize: 10.5,
          fontWeight: 850,
          anchor: "start",
          lineHeight: 15
        }});

        groupStart = groupEnd + 1;
      }}
    }}
  }}

  function render() {{
    headerSvg.innerHTML = "";
    bodySvg.innerHTML = "";

    renderHeader();
    renderRows();

    window.requestAnimationFrame(syncHeader);
  }}

  excelButton.addEventListener(
    "click",
    function () {{
      const separator = ";";
      const bom = "\\uFEFF";

      const headers = payload.columns.map(
        function (column) {{
          return column.label.replace(/\\n/g, " ");
        }}
      );

      const csvRows = currentRows.map(
        function (row) {{
          return row.cells.map(function (cell) {{
            const value =
              cell.text === "—"
                ? ""
                : String(cell.text);

            return '"'
              + value.replace(/"/g, '""')
              + '"';
          }}).join(separator);
        }}
      );

      const content =
        bom
        + [headers.join(separator)]
          .concat(csvRows)
          .join("\\r\\n");

      const blob = new Blob(
        [content],
        {{
          type: "text/csv;charset=utf-8;"
        }}
      );

      const url = URL.createObjectURL(blob);
      const link = document.createElement("a");

      link.href = url;
      link.download = "{safe_table_id}.csv";

      document.body.appendChild(link);
      link.click();
      link.remove();

      URL.revokeObjectURL(url);
    }}
  );

  fullscreenButton.addEventListener(
    "click",
    async function () {{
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

      window.setTimeout(syncHeader, 120);
    }}
  );

  pngButton.addEventListener(
    "click",
    function () {{
      const exportSvg = document.createElementNS(
        NS,
        "svg"
      );

      exportSvg.setAttribute("xmlns", NS);
      exportSvg.setAttribute("width", TOTAL_WIDTH);
      exportSvg.setAttribute(
        "height",
        HEADER_HEIGHT
        + Number(bodySvg.getAttribute("height"))
      );
      exportSvg.setAttribute(
        "viewBox",
        "0 0 "
        + TOTAL_WIDTH
        + " "
        + (
          HEADER_HEIGHT
          + Number(bodySvg.getAttribute("height"))
        )
      );

      exportSvg.appendChild(
        headerSvg.cloneNode(true)
      );

      const bodyClone = bodySvg.cloneNode(true);
      bodyClone.setAttribute("y", HEADER_HEIGHT);
      exportSvg.appendChild(bodyClone);

      const serialized =
        new XMLSerializer().serializeToString(exportSvg);

      const blob = new Blob(
        [serialized],
        {{
          type: "image/svg+xml;charset=utf-8"
        }}
      );

      const url = URL.createObjectURL(blob);
      const image = new Image();

      image.onload = function () {{
        const scale = 2;
        const exportHeight =
          HEADER_HEIGHT
          + Number(bodySvg.getAttribute("height"));

        const canvas = document.createElement("canvas");

        canvas.width = TOTAL_WIDTH * scale;
        canvas.height = exportHeight * scale;

        const context = canvas.getContext("2d");

        context.scale(scale, scale);
        context.fillStyle = "#0B1220";
        context.fillRect(
          0,
          0,
          TOTAL_WIDTH,
          exportHeight
        );
        context.drawImage(image, 0, 0);

        URL.revokeObjectURL(url);

        const link = document.createElement("a");

        link.download = "{safe_table_id}.png";
        link.href = canvas.toDataURL("image/png");

        document.body.appendChild(link);
        link.click();
        link.remove();
      }};

      image.src = url;
    }}
  );

  document.addEventListener(
    "fullscreenchange",
    function () {{
      window.requestAnimationFrame(syncHeader);
    }}
  );

  window.addEventListener(
    "resize",
    function () {{
      window.requestAnimationFrame(syncHeader);
    }}
  );

  render();
}})();
</script>
</body>
</html>"""


def _fees_columns_spec(
    dataframe: pd.DataFrame,
) -> list[dict[str, Any]]:
    """
    ISIN est volontairement placé immédiatement après le nom de la share class.
    """
    columns_spec: list[dict[str, Any]] = []

    if "Fund" in dataframe.columns:
        columns_spec.append(
            {
                "key": "Fund",
                "label": "Fund",
                "kind": "text",
                "width_px": 330,
                "align": "left",
                "max_lines": 4,
                "header_group": "identity",
            }
        )

    columns_spec.extend(
        [
            {
                "key": "Name (Share)",
                "label": "Name\n(Share)",
                "kind": "text",
                "width_px": 330,
                "align": "left",
                "max_lines": 3,
                "header_group": "identity",
            },
            {
                "key": "ISIN Code/Pseudo ISIN Code",
                "label": "ISIN",
                "kind": "text",
                "width_px": 150,
                "align": "left",
                "max_lines": 2,
                "header_group": "identity",
            },
            {
                "key": "Registration countries",
                "label": "Country of\nregistration",
                "kind": "text",
                "width_px": 180,
                "align": "left",
                "max_lines": 2,
                "header_group": "identity",
            },
            {
                "key": "TER",
                "label": "TER\n(%)",
                "kind": "fee",
                "width_px": 110,
                "align": "center",
                "max_lines": 2,
                "header_group": "fees",
            },
            {
                "key": "Client",
                "label": "Client",
                "kind": "text",
                "width_px": 220,
                "align": "left",
                "max_lines": 3,
                "header_group": "other",
            },
            {
                "key": "Min. Subscription (€)",
                "label": "Min. Subscription\n(€)",
                "kind": "amount",
                "width_px": 190,
                "align": "right",
                "max_lines": 3,
                "header_group": "other",
            },
            {
                "key": "Current Ongoing charges",
                "label": "Current Ongoing\ncharges (%)",
                "kind": "fee",
                "width_px": 150,
                "align": "right",
                "max_lines": 3,
                "header_group": "fees",
            },
            {
                "key": "Current Transaction fees",
                "label": "Current Transaction\nfees (%)",
                "kind": "fee",
                "width_px": 150,
                "align": "right",
                "max_lines": 3,
                "header_group": "fees",
            },
            {
                "key": "Current Performance fees",
                "label": "Current Performance\nfees (%)",
                "kind": "fee",
                "width_px": 150,
                "align": "right",
                "max_lines": 3,
                "header_group": "fees",
            },
            {
                "key": "Administrative Fees (%)",
                "label": "Administrative\nFees (%)",
                "kind": "fee",
                "width_px": 150,
                "align": "right",
                "max_lines": 3,
                "header_group": "fees",
            },
            {
                "key": "Management fees (%)",
                "label": "Management\nFees (%)",
                "kind": "fee",
                "width_px": 150,
                "align": "right",
                "max_lines": 3,
                "header_group": "fees",
            },
            {
                "key": "S/R",
                "label": "S/R",
                "kind": "text",
                "width_px": 90,
                "align": "center",
                "max_lines": 1,
                "header_group": "other",
            },
            {
                "key": "MS ratings",
                "label": "MS ratings",
                "kind": "text",
                "width_px": 120,
                "align": "center",
                "max_lines": 2,
                "header_group": "other",
            },
        ]
    )

    return columns_spec


def render_fees_table(
    fees: pd.DataFrame,
    *,
    title: str = "Share classes and fees",
    table_id: str = "idc_fees_svg",
) -> None:
    if fees is None or fees.empty:
        st.info("No share classes found.")
        return

    svg_table = _build_svg_table(
        fees,
        _fees_columns_spec(fees),
        table_id=table_id,
        title=title,
        subtitle=(
            "Click a column header to sort. "
            "ISIN is displayed next to the share-class name."
        ),
        empty_message="No share classes found.",
        max_visible_rows=14,
    )

    visible_rows = min(
        max(len(fees), 1),
        14,
    )

    component_height = (
        78
        + 92
        + visible_rows * 58
        + 20
    )

    components.html(
        svg_table,
        height=component_height,
        scrolling=False,
    )


def _build_money_market_html_table(
    dataframe: pd.DataFrame,
) -> str:
    """
    L'ISIN est affiché immédiatement après la share class.
    """
    columns_spec = [
        {
            "key": "Share class",
            "label": "Share class",
            "kind": "text",
            "width_px": 310,
            "align": "left",
            "max_lines": 3,
            "header_group": "identity",
        },
        {
            "key": "ISIN",
            "label": "ISIN",
            "kind": "text",
            "width_px": 210,
            "align": "left",
            "max_lines": 2,
            "header_group": "identity",
        },
        {
            "key": "Estimate Min. First Investment",
            "label": "Estimate Min.\nFirst Investment",
            "kind": "amount",
            "width_px": 185,
            "align": "right",
            "max_lines": 2,
            "header_group": "other",
        },
        {
            "key": "OGC",
            "label": "OGC",
            "kind": "fee",
            "width_px": 100,
            "align": "right",
            "max_lines": 1,
            "header_group": "fees",
        },
        {
            "key": "Management Fees",
            "label": "Management\nFees",
            "kind": "fee",
            "width_px": 140,
            "align": "right",
            "max_lines": 2,
            "header_group": "fees",
        },
        {
            "key": "Admin Fees",
            "label": "Admin\nFees",
            "kind": "fee",
            "width_px": 120,
            "align": "right",
            "max_lines": 2,
            "header_group": "fees",
        },
        {
            "key": "Transaction Fees",
            "label": "Transaction\nFees",
            "kind": "fee",
            "width_px": 140,
            "align": "right",
            "max_lines": 2,
            "header_group": "fees",
        },
        {
            "key": "Settlement Date",
            "label": "Settlement\nDate",
            "kind": "date",
            "width_px": 140,
            "align": "center",
            "max_lines": 2,
            "header_group": "other",
        },
        {
            "key": "Cut-off",
            "label": "Cut-off",
            "kind": "text",
            "width_px": 120,
            "align": "center",
            "max_lines": 2,
            "header_group": "other",
        },
    ]

    return _build_svg_table(
        dataframe,
        columns_spec,
        table_id="idc_money_market_svg",
        title="Money Market share classes",
        subtitle=(
            "Click a column header to sort. "
            "ISIN is displayed next to the share-class name."
        ),
        empty_message="No share classes found.",
        max_visible_rows=14,
    )


# =============================================================================
# OVERVIEW HELPERS
# =============================================================================

@st.cache_data(show_spinner=False)
def _overview_options(
    dataframe: pd.DataFrame,
    *,
    level_2: str | None = None,
) -> tuple[list[str], list[str]]:
    if dataframe is None or dataframe.empty:
        return [], []

    working = dataframe.copy()

    level_2_options = sorted(
        value
        for value in (
            working[
                COL_BUSINESS_LINE_LEVEL_2
            ]
            .dropna()
            .astype(str)
            .str.strip()
            .unique()
        )
        if value
    )

    if level_2 and level_2 != "All":
        working = working[
            working[
                COL_BUSINESS_LINE_LEVEL_2
            ].eq(level_2)
        ].copy()

    level_3_options = sorted(
        value
        for value in (
            working[
                COL_BUSINESS_LINE_LEVEL_3
            ]
            .dropna()
            .astype(str)
            .str.strip()
            .unique()
        )
        if value
    )

    return (
        level_2_options,
        level_3_options,
    )


# =============================================================================
# TAB RENDERERS
# =============================================================================

@isolated_fragment
def render_id_cards_tab(
    dataframe: pd.DataFrame,
    fund_options: pd.DataFrame,
) -> None:
    render_section_title("Fund")

    if fund_options.empty:
        st.warning(
            "No funds are available from columns A and C "
            "of the ID Cards report."
        )
        return

    selector_options = [
        "",
        *fund_options["Display"].tolist(),
    ]

    current_selection = st.session_state.get(
        "idc_strategy",
        "",
    )

    if current_selection not in selector_options:
        st.session_state[
            "idc_strategy"
        ] = ""

    st.markdown(
        '<div class="idc-fund-selector-anchor"></div>',
        unsafe_allow_html=True,
    )

    selected_display = st.selectbox(
        "Select fund",
        options=selector_options,
        key="idc_strategy",
        format_func=lambda option: (
            "— Select a fund —"
            if not option
            else option
        ),
    )

    if not selected_display:
        st.info(
            "Select a fund to display its ID Card, ESG information and fees."
        )
        return

    selected_rows = fund_options[
        fund_options["Display"].eq(
            selected_display
        )
    ]

    if selected_rows.empty:
        st.warning(
            "The selected fund is no longer available."
        )
        return

    selected_row = selected_rows.iloc[0]

    code = _normalize_code(
        selected_row["Code PTF"]
    )

    fund_name = str(
        selected_row["Fund"]
    )

    subfund = dataframe[
        dataframe[COL_FUND_CODE].eq(code)
    ].copy()

    if subfund.empty:
        st.warning(
            f"Portfolio code '{code}' was not found "
            "in column C of the report."
        )
        return

    row0 = subfund.iloc[0]

    render_section_title("ID Cards")

    id_fields = [
        "Legal form",
        "Launch Date (sub-fund)",
        "Legislation Country",
        "Commercial text of benchmark (BIP)",
        "SRI note",
        "Swing Pricing",
        "Investment Business Line 3",
        "Name (Manager)",
        "Recommended Holding Period (years)",
        "Cut-off",
    ]

    kv_table(
        row0,
        id_fields,
    )

    render_section_title("ESG")

    esg_fields = [
        "SFDR classification",
        "AMF ESG - Communication Category",
        "Min. sustainable investment taxonomy aligned (%)",
        "Min. sustainable investment taxonomy aligned",
    ]

    kv_table(
        row0,
        esg_fields,
    )

    render_section_title("Fees")

    fees = fees_table(
        dataframe,
        code,
    )

    render_fees_table(
        fees,
        title=(
            f"Share classes and fees — {fund_name}"
        ),
        table_id=(
            "idc_fees_"
            + _safe_filename(code).lower()
        ),
    )

    if not fees.empty:
        st.download_button(
            label="Download fees (Excel)",
            data=_fees_to_excel_bytes(
                fees,
                title=(
                    f"{fund_name} — {code} — Fees"
                ),
            ),
            file_name=f"fees_{_safe_filename(code)}.xlsx",
            mime=EXCEL_MIME_TYPE,
            key=f"dl_fees_{code}",
            use_container_width=True,
        )


@isolated_fragment
def render_id_cards_overview_tab(
    dataframe: pd.DataFrame,
) -> None:
    render_section_title(
        "ID Cards Overview"
    )

    if dataframe is None or dataframe.empty:
        st.info(
            "No ID Cards data available."
        )
        return

    if (
        COL_BUSINESS_LINE_LEVEL_2
        not in dataframe.columns
        or COL_BUSINESS_LINE_LEVEL_3
        not in dataframe.columns
    ):
        st.error(
            "Business Line columns are missing "
            "from the loaded ID Cards file."
        )
        return

    level_2_options, _ = _overview_options(
        dataframe
    )

    if not level_2_options:
        st.warning(
            "No Business Line Level 2 found "
            "in the ID Cards file."
        )
        return

    selected_level_2 = st.selectbox(
        "Investment Business Line Level 2",
        options=[
            "All",
            *level_2_options,
        ],
        key="idc_overview_level_2",
    )

    _, level_3_options = _overview_options(
        dataframe,
        level_2=selected_level_2,
    )

    allowed_level_3_values = [
        "All",
        *level_3_options,
    ]

    current_level_3 = st.session_state.get(
        "idc_overview_level_3",
        "All",
    )

    if current_level_3 not in allowed_level_3_values:
        st.session_state[
            "idc_overview_level_3"
        ] = "All"

    selected_level_3 = st.selectbox(
        "Investment Business Line Level 3",
        options=allowed_level_3_values,
        key="idc_overview_level_3",
        disabled=not bool(level_3_options),
    )

    overview_fees = build_overview_fees_table(
        dataframe,
        selected_level_2=selected_level_2,
        selected_level_3=selected_level_3,
    )

    # L'Overview conserve le même tableau de fees, sans la colonne Client.
    overview_fees = overview_fees.drop(
        columns=["Client"],
        errors="ignore",
    )

    if overview_fees.empty:
        st.info(
            "No share class matches "
            "the selected Business Lines."
        )
        return

    fund_count = overview_fees[
        "Fund"
    ].nunique()

    share_count = len(
        overview_fees
    )

    st.caption(
        f"{fund_count:,} fund(s) · "
        f"{share_count:,} share class(es)"
    )

    render_fees_table(
        overview_fees,
        title=(
            "Share classes and fees — Overview"
        ),
        table_id="idc_overview_fees_svg",
    )

    st.download_button(
        label="Download overview (Excel)",
        data=_fees_to_excel_bytes(
            overview_fees,
            title="ID Cards Overview — Share classes and fees",
        ),
        file_name=(
            "ID_Cards_Overview_"
            f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        ),
        mime=EXCEL_MIME_TYPE,
        key="idc_overview_download",
        type="primary",
        use_container_width=True,
    )


@isolated_fragment
def render_money_market_tab() -> None:
    render_section_title("Fund")

    try:
        money_market_dataframe = load_money_market_file(
            str(MM_FILE_PATH),
            _file_mtime(MM_FILE_PATH),
        )
    except Exception as exc:
        st.error(
            "Unable to load the Money Market file."
        )
        st.exception(exc)
        return

    umbrellas = sorted(
        money_market_dataframe[
            "Umbrella"
        ]
        .dropna()
        .astype(str)
        .str.strip()
        .unique()
        .tolist()
    )

    if not umbrellas:
        st.info(
            "No umbrella found in the Money Market file."
        )
        return

    money_market_options = [
        "",
        *umbrellas,
    ]

    current_umbrella = st.session_state.get(
        "mm_umbrella",
        "",
    )

    if current_umbrella not in money_market_options:
        st.session_state[
            "mm_umbrella"
        ] = ""

    st.markdown(
        '<div class="idc-fund-selector-anchor"></div>',
        unsafe_allow_html=True,
    )

    selected_umbrella = st.selectbox(
        "Select an umbrella",
        options=money_market_options,
        key="mm_umbrella",
        format_func=lambda option: (
            "— Select an umbrella —"
            if not option
            else option
        ),
    )

    if not selected_umbrella:
        st.info(
            "Select an umbrella to display its share classes and fees."
        )
        return

    subset = money_market_dataframe[
        money_market_dataframe[
            "Umbrella"
        ].eq(selected_umbrella)
    ].copy()

    if subset.empty:
        st.warning(
            "No share classes found for the selected umbrella."
        )
        return

    subset = (
        subset.sort_values(
            [
                "ISIN",
                "Share class",
            ],
            kind="stable",
        )
        .reset_index(drop=True)
    )

    render_section_title(
        "ID Cards Money Market"
    )

    st.markdown(
        f"""
<div class="kv-card" style="margin-bottom:0.9rem;">
  <div class="kv-grid">
    <div class="kv-row">
      <div class="kv-label">Umbrella</div>
      <div class="kv-value">
        {_escape(selected_umbrella)}
      </div>
    </div>

    <div class="kv-row">
      <div class="kv-label">Share classes</div>
      <div class="kv-value">
        {len(subset):,}
      </div>
    </div>

    <div class="kv-row">
      <div class="kv-label">File</div>
      <div class="kv-value">
        {_escape(MM_FILE_PATH.name)}
      </div>
    </div>

    <div class="kv-row">
      <div class="kv-label">Sheet</div>
      <div class="kv-value">
        {_escape(MM_SHEET_NAME)}
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    render_section_title(
        "Share class details"
    )

    money_market_display = subset[
        [
            "Share class",
            "ISIN",
            "Estimate Min. First Investment",
            "OGC",
            "Management Fees",
            "Admin Fees",
            "Transaction Fees",
            "Settlement Date",
            "Cut-off",
        ]
    ].copy()

    visible_rows = min(
        max(
            len(money_market_display),
            1,
        ),
        14,
    )

    component_height = (
        78
        + 92
        + visible_rows * 58
        + 20
    )

    components.html(
        _build_money_market_html_table(
            money_market_display
        ),
        height=component_height,
        scrolling=False,
    )


@isolated_fragment
def render_extract_fees_tab(
    dataframe: pd.DataFrame,
    fund_options: pd.DataFrame,
) -> None:
    """
    Extrait les frais de plusieurs fonds dans un seul classeur.

    Chaque fonds est placé dans un onglet Excel distinct.
    """
    render_section_title(
        "Extract Fees"
    )

    if fund_options.empty:
        st.warning(
            "No fund is available for extraction."
        )
        return

    display_options = (
        fund_options["Display"]
        .tolist()
    )

    current_selection = st.session_state.get(
        "idc_extract_funds",
        [],
    )

    cleaned_selection = [
        option
        for option in current_selection
        if option in display_options
    ]

    if cleaned_selection != current_selection:
        st.session_state[
            "idc_extract_funds"
        ] = cleaned_selection

    selected_displays = st.multiselect(
        "Select funds to extract",
        options=display_options,
        key="idc_extract_funds",
        placeholder=(
            "Search and select one or several funds..."
        ),
    )

    if not selected_displays:
        st.info(
            "Select at least one fund to prepare the Excel extraction."
        )
        return

    selected_funds = fund_options[
        fund_options[
            "Display"
        ].isin(selected_displays)
    ].copy()

    # Respecte l'ordre de sélection dans le multiselect.
    selection_order = {
        display: index
        for index, display in enumerate(
            selected_displays
        )
    }

    selected_funds["__selection_order"] = (
        selected_funds["Display"]
        .map(selection_order)
    )

    selected_funds = (
        selected_funds.sort_values(
            "__selection_order",
            kind="stable",
        )
        .drop(columns="__selection_order")
        .reset_index(drop=True)
    )

    available_fund_count = 0
    available_share_count = 0

    for _, fund_row in selected_funds.iterrows():
        fund_fees = fees_table(
            dataframe,
            str(fund_row["Code PTF"]),
        )

        if not fund_fees.empty:
            available_fund_count += 1
            available_share_count += len(
                fund_fees
            )

    if available_fund_count == 0:
        st.warning(
            "No fee data is available for the selected funds."
        )
        return

    summary_column_1, summary_column_2 = st.columns(
        2
    )

    with summary_column_1:
        st.markdown(
            f"""
<div class="kv-card">
  <div class="kv-label">Funds exported</div>
  <div class="kv-value">{available_fund_count:,}</div>
</div>
""",
            unsafe_allow_html=True,
        )

    with summary_column_2:
        st.markdown(
            f"""
<div class="kv-card">
  <div class="kv-label">Share classes exported</div>
  <div class="kv-value">{available_share_count:,}</div>
</div>
""",
            unsafe_allow_html=True,
        )

    workbook_bytes = (
        _build_multi_fund_fees_workbook(
            dataframe,
            selected_funds,
        )
    )

    st.download_button(
        label=(
            "Download selected fees "
            f"({available_fund_count} fund(s))"
        ),
        data=workbook_bytes,
        file_name=(
            "ID_Cards_Extract_Fees_"
            f"{datetime.now():%Y%m%d_%H%M%S}.xlsx"
        ),
        mime=EXCEL_MIME_TYPE,
        key="idc_extract_fees_download",
        type="primary",
        use_container_width=True,
    )

    with st.expander(
        "Selected funds",
        expanded=False,
    ):
        st.dataframe(
            selected_funds[
                [
                    "Fund",
                    "Code PTF",
                ]
            ],
            use_container_width=True,
            hide_index=True,
        )


# =============================================================================
# MAIN
# =============================================================================

def main() -> None:
    apply_idcards_css()

    loading_placeholder = (
        _render_loading_overlay()
    )

    try:
        latest_file = find_latest_report_file(
            DATA_DIR
        )

        dataframe = load_id_cards_file(
            str(latest_file),
            _file_mtime(latest_file),
        )

        if dataframe.empty:
            loading_placeholder.empty()

            st.warning(
                "The ID Cards report is empty."
            )
            return

        fund_options = build_fund_options(
            dataframe
        )

        render_hero("ID Cards")

        active_tab = (
            _render_module_navigation()
        )

        if active_tab == "ID Cards":
            render_id_cards_tab(
                dataframe,
                fund_options,
            )

        elif active_tab == "ID Cards Overview":
            render_id_cards_overview_tab(
                dataframe
            )

        elif active_tab == "Extract Fees":
            render_extract_fees_tab(
                dataframe,
                fund_options,
            )

    except Exception as exc:
        loading_placeholder.empty()

        st.error(
            "Unable to load the latest ID Cards report."
        )
        st.code(str(DATA_DIR))

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    loading_placeholder.empty()


if __name__ == "__main__":
    main()

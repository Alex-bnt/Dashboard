# file: fixed_income_monitoring_tab.py
from __future__ import annotations

import sys
import gzip
import hashlib
import pickle
import sqlite3
import html
import io
import json
import os
import re
import shutil
import time
from dataclasses import dataclass
from datetime import date, datetime
from pathlib import Path
from typing import Any, Sequence

import numpy as np
import openpyxl
import pandas as pd
import streamlit as st
import streamlit.components.v1 as components



# =============================================================================
# CONFIGURATION
# =============================================================================

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

DATA_DIR = Path(
    os.environ.get(
        "DASHBOARD_DATA_DIR",
        str(PROJECT_DIR / "data"),
    )
).resolve()

FIXED_INCOME_MONITORING_DIR = Path(
    os.environ.get(
        "FIXED_INCOME_MONITORING_DIR",
        str(DATA_DIR / "Fixed Income Monitoring"),
    )
).resolve()

DEFAULT_MONITORING_FILE = (
    FIXED_INCOME_MONITORING_DIR
    / "Weekly Dashboard FI.xlsm"
)

MONITORING_FILE = Path(
    os.environ.get(
        "FIXED_INCOME_MONITORING_FILE",
        str(DEFAULT_MONITORING_FILE),
    )
).resolve()

LOCAL_CACHE_ROOT = Path(
    os.environ.get(
        "LOCALAPPDATA",
        str(DATA_DIR),
    )
) / "AlphaFixedIncomeDashboard"

FIXED_INCOME_CACHE_DB = Path(
    os.environ.get(
        "FIXED_INCOME_CACHE_DB",
        str(
            LOCAL_CACHE_ROOT
            / "fixed_income_monitoring_cache.sqlite3"
        ),
    )
).resolve()

FIXED_INCOME_CACHE_TTL_SECONDS = int(
    os.environ.get(
        "FIXED_INCOME_CACHE_TTL_SECONDS",
        str(24 * 60 * 60),
    )
)

FIXED_INCOME_CACHE_SCHEMA_VERSION = (
    "2026-10-06-v3"
)

FIXED_INCOME_SNAPSHOT_NAMESPACE = (
    "last_display_snapshot"
)

FIXED_INCOME_SNAPSHOT_PREFIX = (
    "fixed_income_display_snapshot"
)

FIXED_INCOME_SNAPSHOT_MAX_AGE_SECONDS = (
    FIXED_INCOME_CACHE_TTL_SECONDS
)

FIXED_INCOME_VIEWS = (
    "Absolute Return",
    "Excess Return",
)

def _snapshot_file_for_view(selected_view: str) -> Path:
    safe_view = re.sub(
        r"[^a-z0-9]+",
        "_",
        str(selected_view).casefold(),
    ).strip("_")

    return (
        LOCAL_CACHE_ROOT
        / f"{FIXED_INCOME_SNAPSHOT_PREFIX}_{safe_view}.pkl.gz"
    )

ABSOLUTE_RETURN_SHEET = os.environ.get(
    "FIXED_INCOME_ABSOLUTE_RETURN_SHEET",
    "Dashboard - Absolute Return",
)

EXCESS_RETURN_SHEET = os.environ.get(
    "FIXED_INCOME_EXCESS_RETURN_SHEET",
    "Dashboard - Excess Return",
)

DATA_START_ROW_INDEX = 8

COL_ISIN = 0
COL_FUND_NAME = 1
COL_WEEK_CHANGE = 2
COL_NET_START = 4
COL_NET_END = 7
COL_GROSS_START = 9
COL_GROSS_END = 12
COL_MORNINGSTAR_START = 14
COL_MORNINGSTAR_END = 28

DEFAULT_PERIOD_LABELS = [
    "YTD",
    "1Y",
    "3Y ann.",
    "5Y ann.",
]

PERIOD_KEYS = [
    "YTD",
    "1Y",
    "3Y",
    "5Y",
]

PERIOD_YEARS = {
    "1Y": 1,
    "3Y": 3,
    "5Y": 5,
}

ISIN_PATTERN = re.compile(
    r"^[A-Z]{2}[A-Z0-9]{9}[0-9]$",
    flags=re.IGNORECASE,
)

FIXED_INCOME_DATA_DIR = Path(
    os.environ.get(
        "FIXED_INCOME_DATA_DIR",
        r"\\appsef\WPF\Reporting_Modulaire\benoita",
    )
)

FIXED_INCOME_LOCAL_DATA_DIR = Path(
    os.environ.get(
        "FIXED_INCOME_LOCAL_DATA_DIR",
        str(
            DATA_DIR
            / "Fixed Income Monitoring"
        ),
    )
).resolve()


FIXED_INCOME_DATA_SHEET = os.environ.get(
    "FIXED_INCOME_DATA_SHEET",
    "Sheet1",
)


FIXED_INCOME_FILE_PATTERN = re.compile(
    r"^FixedIncome[_\s-]*(\d{2}-\d{2}-\d{4})(?:[_\s-].*)?$",
    flags=re.IGNORECASE,
)

SUPPORTED_PERFORMANCE_EXTENSIONS = {
    ".xls",
    ".xlsx",
    ".xlsm",
    ".xlsb",
}

STRATEGY_ORDER = [
    "CORE BONDS",
    "CORPORATE BONDS",
    "EMERGING MARKET DEBT",
    "SHORT TERM BONDS",
    "IMPACT STRATEGIES",
    "RESPONSIBLE INVESTING",
    "BANKING SOLUTIONS",
    "SECURED ASSETS",
    "INCOME BONDS",
    "Money Market",
    "Active ETF",
]

STRATEGY_ALIASES = {
    "core bonds": "CORE BONDS",
    "corporate bonds": "CORPORATE BONDS",
    "emerging market debt": "EMERGING MARKET DEBT",
    "short term bonds": "SHORT TERM BONDS",
    "impact strategies": "IMPACT STRATEGIES",
    "responsible investing": "RESPONSIBLE INVESTING",
    "banking solutions": "BANKING SOLUTIONS",
    "secured assets": "SECURED ASSETS",
    "income bonds": "INCOME BONDS",
    "money market": "Money Market",
    "active etf": "Active ETF",
}

STRATEGY_COLORS = {
    "CORE BONDS": ("#004F9F", "#00A0E3"),
    "CORPORATE BONDS": ("#005B7F", "#39B2B6"),
    "EMERGING MARKET DEBT": ("#A91546", "#E6325E"),
    "SHORT TERM BONDS": ("#0077A8", "#00B6ED"),
    "IMPACT STRATEGIES": ("#2F6F3E", "#97BF0D"),
    "RESPONSIBLE INVESTING": ("#0D6B5B", "#39B2B6"),
    "BANKING SOLUTIONS": ("#695100", "#C19135"),
    "SECURED ASSETS": ("#68406A", "#8A4185"),
    "INCOME BONDS": ("#A34C00", "#F07D00"),
    "Money Market": ("#305F82", "#457296"),
    "Active ETF": ("#4C3A91", "#8B5CF6"),
}

SUB_STRATEGY_ORDER = {
    "Global": 0,
    "Euro": 1,
}

# Colonnes Morningstar conservées dans le Weekly Dashboard.
# Les positions sont en base zéro : A=0, B=1, ..., O=14.
MORNINGSTAR_COLUMNS: list[tuple[int, str]] = [
    (14, "Morningstar Rating"),   # O
    (16, "Rank% YTD"),            # Q
    (17, "Qtl YTD"),              # R
    (19, "Rank% 1Y"),             # T
    (20, "Qtl 1Y"),               # U
    (22, "Rank% 3Y"),             # W
    (23, "Qtl 3Y"),               # X
    (25, "Rank% 5Y"),             # Z
    (26, "Qtl 5Y"),               # AA
    (28, "Sustainable Rating"),   # AC
]

MORNINGSTAR_EXCEL_COLUMNS = [
    column_index
    for column_index, _ in MORNINGSTAR_COLUMNS
]

MORNINGSTAR_HEADERS = [
    column_name
    for _, column_name in MORNINGSTAR_COLUMNS
]

PERFORMANCE_COLUMN_NAMES = [
    "Deb perf YTD - Net - sliding (P)",
    "perf YTD - Net - sliding (P)",
    "perf YTD - Net - sliding (B)",
    "Deb perf 1 Y - Net - sliding (P)",
    "perf 1 Y - Net - sliding (P)",
    "perf 1 Y - Net - sliding (B)",
    "Deb Annualised Perf - 3 Y - Net - sliding (P)",
    "Annualised Perf - 3 Y - Net - sliding (P)",
    "Annualised Perf - 3 Y - Net - sliding (B)",
    "Deb Annualised Perf - 5 Y - Net - sliding (P)",
    "Annualised Perf - 5 Y - Net - sliding (P)",
    "Annualised Perf - 5 Y - Net - sliding (B)",
    "Deb perf YTD - Gross - sliding (P)",
    "perf YTD - Gross - sliding (P)",
    "perf YTD - Gross - sliding (B)",
    "Deb perf 1 Y - Gross - sliding (P)",
    "perf 1 Y - Gross - sliding (P)",
    "perf 1 Y - Gross - sliding (B)",
    "Deb Annualised Perf. - 3 Y - Gross - sliding (P)",
    "Annualised Perf. - 3 Y - Gross - sliding (P)",
    "Annualised Perf. - 3 Y - Gross - sliding (B)",
    "Deb Annualised Perf. - 5 Y - Gross - sliding (P)",
    "Annualised Perf. - 5 Y - Gross - sliding (P)",
    "Annualised Perf. - 5 Y - Gross - sliding (B)",
    "Deb perf ITD - Net - sliding (P)",
    "perf ITD - Net - sliding (P)",
    "perf ITD - Net - sliding (B)",
    "Deb perf ITD - Gross - sliding (P)",
    "perf ITD - Gross - sliding (P)",
    "perf ITD - Gross - sliding (B)",
]

PERFORMANCE_OUTPUT_MAP = {
    "Net | YTD": (
        "perf YTD - Net - sliding (P)",
        "perf YTD - Net - sliding (B)",
    ),
    "Net | 1Y": (
        "perf 1 Y - Net - sliding (P)",
        "perf 1 Y - Net - sliding (B)",
    ),
    "Net | 3Y ann.": (
        "Annualised Perf - 3 Y - Net - sliding (P)",
        "Annualised Perf - 3 Y - Net - sliding (B)",
    ),
    "Net | 5Y ann.": (
        "Annualised Perf - 5 Y - Net - sliding (P)",
        "Annualised Perf - 5 Y - Net - sliding (B)",
    ),
    "Gross | YTD": (
        "perf YTD - Gross - sliding (P)",
        "perf YTD - Gross - sliding (B)",
    ),
    "Gross | 1Y": (
        "perf 1 Y - Gross - sliding (P)",
        "perf 1 Y - Gross - sliding (B)",
    ),
    "Gross | 3Y ann.": (
        "Annualised Perf. - 3 Y - Gross - sliding (P)",
        "Annualised Perf. - 3 Y - Gross - sliding (B)",
    ),
    "Gross | 5Y ann.": (
        "Annualised Perf. - 5 Y - Gross - sliding (P)",
        "Annualised Perf. - 5 Y - Gross - sliding (B)",
    ),
}

THEME = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "primary_soft": "#38C2FF",
    "accent": "#39B2B6",
    "success": "#33C481",
    "danger": "#FF6B6B",
    "warning": "#F59E0B",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.70)",
    "muted2": "rgba(244,250,255,0.55)",
    "bg": "#0B1220",
    "bg2": "#111B2D",
    "panel": "rgba(11,17,30,0.92)",
    "panel2": "rgba(8,13,24,0.92)",
    "border": "rgba(0,160,227,0.20)",
    "border_strong": "rgba(0,160,227,0.38)",
}


# =============================================================================
# DATA MODELS
# =============================================================================
@dataclass(frozen=True)
class PeriodDefinition:
    key: str
    label: str
    annualized: bool


@dataclass
class FundPerformanceResult:
    isin: str
    status: str
    actual_end_date: pd.Timestamp | None
    week_change: float | None
    net_values: dict[str, float | None]
    gross_values: dict[str, float | None]
    benchmark_values: dict[str, float | None]
    benchmark_name: str = "—"


# =============================================================================
# GENERIC HELPERS
# =============================================================================
def _file_mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except OSError:
        return 0.0

# =============================================================================
# PERSISTENT CACHE HELPERS
# =============================================================================

def _persistent_cache_connection() -> sqlite3.Connection:
    FIXED_INCOME_CACHE_DB.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    connection = sqlite3.connect(
        str(FIXED_INCOME_CACHE_DB),
        timeout=30,
    )

    connection.execute(
        "PRAGMA busy_timeout = 30000"
    )

    connection.execute(
        "PRAGMA journal_mode = WAL"
    )

    connection.execute(
        """
        CREATE TABLE IF NOT EXISTS fim_cache (
            namespace TEXT NOT NULL,
            cache_key TEXT NOT NULL,
            cache_day TEXT NOT NULL,
            created_at_utc TEXT NOT NULL,
            payload BLOB NOT NULL,
            PRIMARY KEY (namespace, cache_key, cache_day)
        )
        """
    )

    connection.execute(
        """
        CREATE INDEX IF NOT EXISTS idx_fim_cache_created_at
        ON fim_cache(created_at_utc)
        """
    )

    connection.commit()

    return connection


def _persistent_cache_key(*parts: Any) -> str:
    raw = repr(parts).encode(
        "utf-8",
        errors="replace",
    )

    return hashlib.sha256(raw).hexdigest()


def _persistent_cache_get(
    namespace: str,
    *key_parts: Any,
) -> Any | None:
    cache_key = _persistent_cache_key(
        *key_parts,
    )

    cache_day = date.today().isoformat()

    try:
        with _persistent_cache_connection() as connection:
            row = connection.execute(
                """
                SELECT created_at_utc, payload
                FROM fim_cache
                WHERE namespace = ?
                  AND cache_key = ?
                  AND cache_day = ?
                """,
                (
                    namespace,
                    cache_key,
                    cache_day,
                ),
            ).fetchone()

        if row is None:
            return None

        created_at = pd.Timestamp(
            row[0],
        )

        age_seconds = (
            pd.Timestamp.utcnow()
            - created_at
        ).total_seconds()

        if age_seconds > FIXED_INCOME_CACHE_TTL_SECONDS:
            _persistent_cache_delete(
                namespace,
                *key_parts,
            )
            return None

        return pickle.loads(
            gzip.decompress(row[1]),
        )

    except Exception as exc:
        # Le cache persistant ne doit jamais bloquer le dashboard.
        print(
            f"[fim-cache] Read error in {namespace}: {exc}",
            file=sys.stderr,
        )
        return None

def _persistent_cache_is_available(
    namespace: str,
    *key_parts: Any,
) -> bool:
    """
    Vérifie rapidement si une entrée SQLite valide existe pour aujourd'hui.

    Aucun payload n'est désérialisé ici : on vérifie uniquement la présence,
    la date et la durée de validité du cache.
    """
    cache_key = _persistent_cache_key(
        *key_parts,
    )

    cache_day = date.today().isoformat()

    try:
        with _persistent_cache_connection() as connection:
            row = connection.execute(
                """
                SELECT created_at_utc
                FROM fim_cache
                WHERE namespace = ?
                  AND cache_key = ?
                  AND cache_day = ?
                """,
                (
                    namespace,
                    cache_key,
                    cache_day,
                ),
            ).fetchone()

        if row is None:
            return False

        created_at = pd.Timestamp(
            row[0],
        )

        age_seconds = (
            pd.Timestamp.utcnow()
            - created_at
        ).total_seconds()

        return age_seconds <= FIXED_INCOME_CACHE_TTL_SECONDS

    except Exception as exc:
        print(
            f"[fim-cache] Availability check error: {exc}",
            file=sys.stderr,
        )
        return False

def _persistent_cache_set(
    namespace: str,
    value: Any,
    *key_parts: Any,
) -> None:
    cache_key = _persistent_cache_key(
        *key_parts,
    )

    cache_day = date.today().isoformat()

    payload = gzip.compress(
        pickle.dumps(
            value,
            protocol=pickle.HIGHEST_PROTOCOL,
        ),
        compresslevel=3,
    )

    try:
        with _persistent_cache_connection() as connection:
            connection.execute(
                """
                INSERT INTO fim_cache (
                    namespace,
                    cache_key,
                    cache_day,
                    created_at_utc,
                    payload
                )
                VALUES (?, ?, ?, ?, ?)
                ON CONFLICT(namespace, cache_key, cache_day)
                DO UPDATE SET
                    created_at_utc = excluded.created_at_utc,
                    payload = excluded.payload
                """,
                (
                    namespace,
                    cache_key,
                    cache_day,
                    pd.Timestamp.utcnow().isoformat(),
                    payload,
                ),
            )

            connection.commit()

    except Exception as exc:
        print(
            f"[fim-cache] Write error in {namespace}: {exc}",
            file=sys.stderr,
        )


def _persistent_cache_delete(
    namespace: str,
    *key_parts: Any,
) -> None:
    cache_key = _persistent_cache_key(
        *key_parts,
    )

    cache_day = date.today().isoformat()

    try:
        with _persistent_cache_connection() as connection:
            connection.execute(
                """
                DELETE FROM fim_cache
                WHERE namespace = ?
                  AND cache_key = ?
                  AND cache_day = ?
                """,
                (
                    namespace,
                    cache_key,
                    cache_day,
                ),
            )

            connection.commit()

    except Exception as exc:
        print(
            f"[fim-cache] Delete error in {namespace}: {exc}",
            file=sys.stderr,
        )

def _fixed_income_snapshot_key(
    workbook_path: Path,
    selected_view: str,
) -> tuple[str, str, str]:
    """
    Clé stable du dernier snapshot.

    Le mtime du Weekly Dashboard n'est volontairement pas inclus ici :
    l'objectif est de pouvoir charger le dernier affichage sans accéder
    immédiatement au fichier réseau.
    """
    return (
        FIXED_INCOME_CACHE_SCHEMA_VERSION,
        str(workbook_path),
        selected_view,
    )


def _save_fixed_income_display_snapshot(
    *,
    workbook_path: Path,
    selected_view: str,
    display_data: pd.DataFrame,
    funds: pd.DataFrame,
    period_labels: Sequence[str],
    morningstar_columns: Sequence[str],
    available_files: list[tuple[str, str]],
    selected_file: Path,
    selected_strategies: Sequence[str],
    search_text: str,
) -> None:
    """
    Sauvegarde le dernier affichage complet dans un fichier local.

    Le snapshot ne dépend pas du lecteur réseau au moment de sa lecture.
    """
    snapshot = {
        "created_at_utc": pd.Timestamp.utcnow().isoformat(),
        "workbook_path": str(workbook_path),
        "selected_view": str(selected_view),
        "display_data": display_data.copy(),
        "funds": funds.copy(),
        "period_labels": list(period_labels),
        "morningstar_columns": list(morningstar_columns),
        "available_files": [
            (str(label), str(path))
            for label, path in available_files
        ],
        "selected_file": str(selected_file),
        "selected_strategies": list(selected_strategies),
        "search_text": str(search_text or ""),
    }

    _write_local_snapshot(
        snapshot,
        selected_view=selected_view,
    )

    print(
        "[fim-cache] Local snapshot saved: "
        f"view={selected_view}, "
        f"rows={len(display_data)}, "
        f"path={_snapshot_file_for_view(selected_view)}",
        file=sys.stderr,
    )


def _load_fixed_income_display_snapshot(
    *,
    workbook_path: Path,
    selected_view: str | None = None,
) -> dict[str, Any] | None:
    """
    Compatibilité avec l'ancien mécanisme de snapshot.

    Le workbook_path n'est volontairement pas testé sur le réseau.
    """
    if selected_view is None:
        return _find_latest_local_snapshot()

    return _read_local_snapshot(
        selected_view
    )


def _clear_persistent_fixed_income_cache() -> None:
    """
    Supprime uniquement le cache Fixed Income créé aujourd'hui.

    Les snapshots locaux sont également supprimés afin que le prochain
    chargement reconstruise Absolute Return et Excess Return.
    """
    cache_day = date.today().isoformat()

    try:
        with _persistent_cache_connection() as connection:
            connection.execute(
                """
                DELETE FROM fim_cache
                WHERE cache_day = ?
                """,
                (cache_day,),
            )
            connection.commit()

    except Exception as exc:
        print(
            f"[fim-cache] Clear error: {exc}",
            file=sys.stderr,
        )

    _delete_local_snapshot()


def _snapshot_is_fresh(
    snapshot_path: Path,
) -> bool:
    """
    Snapshot valide uniquement s'il a été créé aujourd'hui.

    Aucun accès réseau n'est effectué ici.
    """
    try:
        snapshot_mtime = snapshot_path.stat().st_mtime
    except OSError:
        return False

    snapshot_datetime = datetime.fromtimestamp(
        snapshot_mtime
    )

    if snapshot_datetime.date() != date.today():
        return False

    age_seconds = time.time() - snapshot_mtime

    return (
        0 <= age_seconds
        <= FIXED_INCOME_SNAPSHOT_MAX_AGE_SECONDS
    )


def _write_local_snapshot(
    snapshot: dict[str, Any],
    *,
    selected_view: str,
) -> None:
    """
    Écrit le snapshot de manière atomique sur le disque local.

    Aucun fichier réseau n'est utilisé.
    """
    snapshot_path = _snapshot_file_for_view(
        selected_view
    )

    snapshot_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    temporary_path = snapshot_path.with_name(
        f".{snapshot_path.stem}.{os.getpid()}.tmp"
    )

    payload = gzip.compress(
        pickle.dumps(
            snapshot,
            protocol=pickle.HIGHEST_PROTOCOL,
        ),
        compresslevel=3,
    )

    try:
        temporary_path.write_bytes(payload)

        os.replace(
            temporary_path,
            snapshot_path,
        )

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass


def _read_local_snapshot(
    selected_view: str,
) -> dict[str, Any] | None:
    """
    Lit le snapshot local correspondant à la vue demandée.

    Important :
    - pas d'accès à \\appsef ;
    - pas de lecture Excel ;
    - pas de SQLite ;
    - pas de test du fichier Weekly Dashboard.
    """
    snapshot_path = _snapshot_file_for_view(
        selected_view
    )

    if not _snapshot_is_fresh(snapshot_path):
        return None

    try:
        compressed_payload = snapshot_path.read_bytes()

        snapshot = pickle.loads(
            gzip.decompress(compressed_payload)
        )

    except Exception as exc:
        print(
            f"[fim-cache] Snapshot read error: {exc}",
            file=sys.stderr,
        )
        return None

    if not isinstance(snapshot, dict):
        return None

    required_keys = {
        "display_data",
        "funds",
        "period_labels",
        "morningstar_columns",
        "available_files",
        "selected_file",
        "selected_strategies",
        "search_text",
        "selected_view",
        "created_at_utc",
    }

    if not required_keys.issubset(snapshot):
        print(
            "[fim-cache] Snapshot is incomplete.",
            file=sys.stderr,
        )
        return None

    if str(snapshot.get("selected_view")) != selected_view:
        return None

    if not isinstance(
        snapshot.get("display_data"),
        pd.DataFrame,
    ):
        return None

    if not isinstance(
        snapshot.get("funds"),
        pd.DataFrame,
    ):
        return None

    print(
        "[fim-cache] Snapshot found: "
        f"view={selected_view}, "
        f"rows={len(snapshot['display_data'])}, "
        f"path={snapshot_path}",
        file=sys.stderr,
    )

    return snapshot

def _find_latest_local_snapshot() -> dict[str, Any] | None:
    """
    Recherche un snapshot valide aujourd'hui pour Absolute ou Excess Return.

    Cette fonction lit seulement deux petits fichiers locaux.
    """
    candidates: list[
        tuple[float, dict[str, Any]]
    ] = []

    for selected_view in FIXED_INCOME_VIEWS:
        snapshot_path = _snapshot_file_for_view(
            selected_view
        )

        snapshot = _read_local_snapshot(
            selected_view
        )

        if snapshot is None:
            continue

        try:
            snapshot_mtime = snapshot_path.stat().st_mtime
        except OSError:
            snapshot_mtime = 0.0

        candidates.append(
            (
                snapshot_mtime,
                snapshot,
            )
        )

    if not candidates:
        return None

    candidates.sort(
        key=lambda item: item[0],
        reverse=True,
    )

    return candidates[0][1]

def _delete_local_snapshot() -> None:
    """
    Supprime tous les snapshots Fixed Income locaux.
    """
    for selected_view in FIXED_INCOME_VIEWS:
        snapshot_path = _snapshot_file_for_view(
            selected_view
        )

        try:
            snapshot_path.unlink(
                missing_ok=True,
            )
        except OSError as exc:
            print(
                f"[fim-cache] Snapshot delete error: {exc}",
                file=sys.stderr,
            )

    # Nettoyage de l'ancien format à snapshot unique.
    legacy_path = (
        LOCAL_CACHE_ROOT
        / "fixed_income_display_snapshot.pkl.gz"
    )

    try:
        legacy_path.unlink(
            missing_ok=True,
        )
    except OSError:
        pass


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
    return _clean_text(value).casefold()


def _is_valid_isin(value: Any) -> bool:
    return bool(
        ISIN_PATTERN.fullmatch(
            _clean_text(value).upper()
        )
    )


def _is_upper_section_label(value: str) -> bool:
    text = _clean_text(value)

    if not text:
        return False

    letters = re.sub(
        r"[^A-Za-zÀ-ÖØ-öø-ÿ]",
        "",
        text,
    )

    return len(letters) >= 4 and letters.isupper()

def _canonical_strategy(value: Any) -> str | None:
    """
    Retourne le nom canonique d'une catégorie du Weekly Dashboard.
    """
    return STRATEGY_ALIASES.get(
        _normalize_key(value)
    )


def _canonical_sub_strategy(value: Any) -> str:
    """
    Normalise les deux principaux sous-groupes.
    """
    normalized = _normalize_key(value)

    if normalized == "global":
        return "Global"

    if normalized in {
        "euro",
        "eur",
        "europe",
        "european",
    }:
        return "Euro"

    return _clean_text(value) or "Global"

def _normalize_morningstar_value(value: Any) -> str:
    text = _clean_text(value)

    if not text:
        return "—"

    if text in {"0", "0.0"}:
        return "—"

    star_count = text.count("«")

    if star_count:
        return "★" * star_count

    globe_count = text.count("ü")

    if globe_count:
        return "●" * globe_count

    return text


def _deduplicate_labels(
    labels: Sequence[str],
    prefix: str,
) -> list[str]:
    output: list[str] = []
    counts: dict[str, int] = {}

    for index, raw_label in enumerate(labels):
        label = _clean_text(raw_label)

        if not label:
            label = f"{prefix} {index + 1}"

        count = counts.get(label, 0) + 1
        counts[label] = count

        if count > 1:
            output.append(f"{label} ({count})")
        else:
            output.append(label)

    return output


def _extract_row_label(row: pd.Series) -> str:
    candidates = [
        row.iloc[index]
        for index in range(
            min(4, len(row))
        )
    ]

    for value in candidates:
        text = _clean_text(value)

        if text:
            return text

    return ""


def _safe_timestamp(value: Any) -> pd.Timestamp:
    parsed = pd.to_datetime(
        value,
        errors="coerce",
    )

    if pd.isna(parsed):
        return pd.NaT

    return pd.Timestamp(parsed).normalize()


def _last_non_empty(series: pd.Series) -> str:
    if series is None or series.empty:
        return "—"

    values = (
        series.astype("string")
        .str.strip()
        .replace(
            {
                "": pd.NA,
                "nan": pd.NA,
                "None": pd.NA,
                "<NA>": pd.NA,
            }
        )
        .dropna()
    )

    return str(values.iloc[-1]) if not values.empty else "—"


def _period_definitions(
    labels: Sequence[str],
) -> list[PeriodDefinition]:
    safe_labels = list(labels)

    while len(safe_labels) < 4:
        safe_labels.append(
            DEFAULT_PERIOD_LABELS[len(safe_labels)]
        )

    return [
        PeriodDefinition(
            key="YTD",
            label=safe_labels[0] or "YTD",
            annualized=False,
        ),
        PeriodDefinition(
            key="1Y",
            label=safe_labels[1] or "1Y",
            annualized=False,
        ),
        PeriodDefinition(
            key="3Y",
            label=safe_labels[2] or "3Y ann.",
            annualized=True,
        ),
        PeriodDefinition(
            key="5Y",
            label=safe_labels[3] or "5Y ann.",
            annualized=True,
        ),
    ]

# =============================================================================
# FIXED INCOME FILE DISCOVERY
# =============================================================================
def _parse_fixed_income_file_date(
    path: Path,
) -> pd.Timestamp | None:
    match = FIXED_INCOME_FILE_PATTERN.match(
        path.stem
    )

    if not match:
        return None

    parsed = pd.to_datetime(
        match.group(1),
        format="%d-%m-%Y",
        errors="coerce",
    )

    if pd.isna(parsed):
        return None

    return pd.Timestamp(parsed).normalize()

def _is_directory_accessible(path: Path) -> bool:
    """
    Vérifie que le dossier existe et qu'il est réellement lisible.

    Path.exists() seul n'est pas suffisant sur un lecteur réseau :
    un accès refusé peut être interprété comme un chemin inexistant.
    """
    try:
        if not path.exists() or not path.is_dir():
            return False

        # Test réel de lecture du dossier.
        next(path.iterdir(), None)
        return True

    except (OSError, PermissionError):
        return False


def _performance_files_in_directory(
    directory: Path,
) -> list[Path]:
    """
    Retourne les fichiers FixedIncome exploitables du dossier.
    """
    if not _is_directory_accessible(directory):
        return []

    files: list[Path] = []

    try:
        for path in directory.iterdir():
            if not path.is_file():
                continue

            if path.name.startswith("~$"):
                continue

            if path.suffix.lower() not in SUPPORTED_PERFORMANCE_EXTENSIONS:
                continue

            if _parse_fixed_income_file_date(path) is None:
                continue

            files.append(path)

    except (OSError, PermissionError):
        return []

    return sorted(
        files,
        key=lambda path: (
            _parse_fixed_income_file_date(path)
            or pd.Timestamp.min,
            _file_mtime(path),
            path.name.lower(),
        ),
        reverse=True,
    )


def _copy_missing_fixed_income_files(
    source_directory: Path,
    target_directory: Path,
    progress_callback: Any | None = None,
) -> list[Path]:
    """
    Copie dans le dossier local les fichiers FixedIncome absents.

    Les fichiers déjà présents dans le dossier local ne sont pas écrasés.
    """
    if progress_callback is not None:
        progress_callback(
            20,
            "Checking source files",
            f"Scanning {source_directory}",
        )

    if not _is_directory_accessible(source_directory):
        return []

    try:
        target_directory.mkdir(
            parents=True,
            exist_ok=True,
        )
    except (OSError, PermissionError) as exc:
        print(
            (
                "[fim-files] Impossible de créer le dossier local "
                f"{target_directory}: {exc}"
            ),
            file=sys.stderr,
        )
        return []

    source_files = _performance_files_in_directory(
        source_directory
    )

    copied_files: list[Path] = []

    total_files = max(len(source_files), 1)

    for file_index, source_file in enumerate(source_files, start=1):
        target_file = target_directory / source_file.name

        if target_file.exists():
            continue

        if progress_callback is not None:
            progress_callback(
                20 + int(25 * file_index / total_files),
                "Synchronizing Fixed Income files",
                f"Copying {source_file.name}",
            )

        temporary_file = target_directory / (
            f".{source_file.name}.{os.getpid()}.tmp"
        )

        try:
            shutil.copy2(
                source_file,
                temporary_file,
            )

            os.replace(
                temporary_file,
                target_file,
            )

            copied_files.append(target_file)

        except (OSError, PermissionError) as exc:
            print(
                (
                    "[fim-files] Échec de copie "
                    f"{source_file} -> {target_file}: {exc}"
                ),
                file=sys.stderr,
            )

            try:
                temporary_file.unlink(
                    missing_ok=True,
                )
            except OSError:
                pass

    if progress_callback is not None:
        progress_callback(
            48,
            "Synchronization completed",
            f"{len(copied_files)} new file(s) copied",
        )

    return copied_files



def _resolve_fixed_income_data_directory(
    progress_callback: Any | None = None,
) -> tuple[Path, list[Path]]:
    """
    Détermine le dossier utilisé par Fixed Income Monitoring.

    Cas 1 :
        Le dossier réseau est accessible.
        Les fichiers absents sont copiés dans le dossier local.
        Le dossier réseau reste utilisé comme source principale.

    Cas 2 :
        Le dossier réseau est inaccessible.
        Le dossier local est utilisé.

    Retourne :
        - le dossier de données à utiliser ;
        - la liste des fichiers copiés localement.
    """
    source_directory = Path(
        FIXED_INCOME_DATA_DIR
    )
    local_directory = Path(
        FIXED_INCOME_LOCAL_DATA_DIR
    )

    if progress_callback is not None:
        progress_callback(
            5,
            "Checking Fixed Income data access",
            f"Testing network folder: {source_directory}",
        )

    if _is_directory_accessible(source_directory):
        if progress_callback is not None:
            progress_callback(
                12,
                "Network folder available",
                "Looking for new Fixed Income files",
            )

        copied_files = _copy_missing_fixed_income_files(
            source_directory=source_directory,
            target_directory=local_directory,
            progress_callback=progress_callback,
        )

        return source_directory, copied_files

    if progress_callback is not None:
        progress_callback(
            50,
            "Network folder unavailable",
            "Using the local Fixed Income folder",
        )

    if _is_directory_accessible(local_directory):
        return local_directory, []

    try:
        local_directory.mkdir(
            parents=True,
            exist_ok=True,
        )
    except (OSError, PermissionError):
        pass

    if _is_directory_accessible(local_directory):
        return local_directory, []

    raise FileNotFoundError(
        "Aucun dossier de données Fixed Income Monitoring "
        "n'est accessible.\n"
        f"Dossier réseau testé : {source_directory}\n"
        f"Dossier local testé : {local_directory}"
    )


def _excel_engine(path: Path) -> str:
    suffix = path.suffix.lower()

    if suffix == ".xls":
        return "xlrd"

    if suffix == ".xlsb":
        return "pyxlsb"

    if suffix in {".xlsx", ".xlsm"}:
        return "openpyxl"

    raise ValueError(
        f"Format Excel non pris en charge : {path.suffix}"
    )


@st.cache_data(
    show_spinner=False,
    ttl=60,
)
def find_fixed_income_files(
    folder_str: str,
) -> list[tuple[str, str]]:
    """
    Retourne les fichiers FixedIncome classés du plus récent au plus ancien.

    La liste du dossier réseau est conservée dans SQLite pendant la journée.
    Le bouton Refresh data permet de forcer une nouvelle exploration.
    """
    cached_files = _persistent_cache_get(
        "available_files",
        folder_str,
    )

    if isinstance(cached_files, list):
        usable_cached_files = [
            (
                str(label),
                str(path),
            )
            for label, path in cached_files
            if Path(path).exists()
        ]

        if usable_cached_files:
            return usable_cached_files

    folder = Path(folder_str)

    if not folder.exists():
        raise FileNotFoundError(
            f"Répertoire FixedIncome introuvable : {folder}"
        )

    detected_files: list[
        tuple[pd.Timestamp, Path]
    ] = []

    for path in folder.iterdir():
        if not path.is_file():
            continue

        if path.name.startswith("~$"):
            continue

        if (
            path.suffix.lower()
            not in SUPPORTED_PERFORMANCE_EXTENSIONS
        ):
            continue

        file_date = _parse_fixed_income_file_date(
            path
        )

        if file_date is None:
            continue

        detected_files.append(
            (
                file_date,
                path,
            )
        )

    detected_files.sort(
        key=lambda item: item[0],
        reverse=True,
    )

    result = [
        (
            file_date.strftime("%d/%m/%Y"),
            str(path),
        )
        for file_date, path in detected_files
    ]

    _persistent_cache_set(
        "available_files",
        result,
        folder_str,
    )

    return result

def _find_week_reference_file(
    available_files: list[tuple[str, str]],
    selected_date: pd.Timestamp,
    selected_file: Path,
) -> Path | None:
    """
    Recherche le fichier correspondant à cinq jours ouvrés avant la date
    sélectionnée.

    Priorité :
    1. fichier exactement à J-5 business days ;
    2. sinon fichier le plus récent antérieur ou égal à cette date.
    """
    target_date = (
        pd.Timestamp(selected_date).normalize()
        - pd.offsets.BDay(5)
    ).normalize()

    dated_files: list[tuple[pd.Timestamp, Path]] = []

    for _, path_str in available_files:
        path = Path(path_str)

        try:
            if path.resolve() == selected_file.resolve():
                continue
        except OSError:
            if path == selected_file:
                continue

        file_date = _parse_fixed_income_file_date(path)

        if file_date is not None:
            dated_files.append((file_date, path))

    exact_match = [
        path
        for file_date, path in dated_files
        if file_date == target_date
    ]

    if exact_match:
        return exact_match[0]

    older_candidates = [
        (file_date, path)
        for file_date, path in dated_files
        if file_date <= target_date
    ]

    if not older_candidates:
        return None

    older_candidates.sort(
        key=lambda item: item[0],
        reverse=True,
    )

    return older_candidates[0][1]

# =============================================================================
# EXCEL LOADING
# =============================================================================
@st.cache_data(show_spinner=False)
def load_monitoring_sheet(
    path_str: str,
    sheet_name: str,
    mtime: float,
) -> tuple[
    pd.DataFrame,
    list[str],
    list[str],
]:
    """
    Charge la liste des fonds et la segmentation depuis le Weekly Dashboard.

    Les performances ne sont pas lues dans ce fichier. Seules les colonnes
    Morningstar O, Q, R, T, U, W, X, Z, AA et AC sont conservées.
    """
    _ = mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Fichier introuvable : {path}"
        )

    raw = pd.read_excel(
        path,
        sheet_name=sheet_name,
        engine="openpyxl",
        header=None,
        usecols="A:AC",
        dtype=object,
    )

    raw = raw.dropna(
        axis=0,
        how="all",
    ).copy()

    if raw.empty:
        return (
            pd.DataFrame(),
            DEFAULT_PERIOD_LABELS.copy(),
            [],
        )

    if len(raw) <= DATA_START_ROW_INDEX:
        raise ValueError(
            f"La feuille '{sheet_name}' ne contient pas "
            "de lignes de fonds à partir de la ligne Excel 9."
        )

    # Titres fixes des quatre périodes de performance.
    period_labels = DEFAULT_PERIOD_LABELS.copy()

    # Les titres Morningstar sont définis explicitement.
    # Les valeurs restent lues sur la même ligne que l'ISIN du fonds.
    morningstar_headers = MORNINGSTAR_HEADERS.copy()

    records: list[dict[str, Any]] = []

    # Première catégorie du fichier.
    current_strategy = "CORE BONDS"

    # Le premier groupe est Global et non Other/General.
    current_sub_strategy = "Global"

    for row_index in range(
        DATA_START_ROW_INDEX,
        len(raw),
    ):
        row = raw.iloc[row_index]

        isin = _clean_text(
            row.iloc[COL_ISIN]
        ).upper()

        fund_name = _clean_text(
            row.iloc[COL_FUND_NAME]
        )

        if _is_valid_isin(isin) and fund_name:
            record: dict[str, Any] = {
                "Strategy": current_strategy,
                "SubStrategy": current_sub_strategy,
                "ISIN": isin,
                "FundName": fund_name,
                "ExcelRow": row_index + 1,
            }

            # Les données Morningstar se trouvent sur la même ligne Excel
            # que l'ISIN et le nom du fonds.
            for source_index, header in MORNINGSTAR_COLUMNS:
                record[header] = _normalize_morningstar_value(
                    row.iloc[source_index]
                )

            records.append(record)
            continue

        # Les lignes sans ISIN définissent les catégories/sous-groupes.
        section_label = _extract_row_label(row)

        if not section_label:
            continue

        detected_strategy = _canonical_strategy(
            section_label
        )

        if detected_strategy is not None:
            current_strategy = detected_strategy
            current_sub_strategy = "Global"
            continue

        current_sub_strategy = (
            _canonical_sub_strategy(
                section_label
            )
        )

    funds = pd.DataFrame(records)

    if funds.empty:
        return (
            funds,
            period_labels,
            morningstar_headers,
        )

    strategy_rank = {
        strategy: index
        for index, strategy
        in enumerate(STRATEGY_ORDER)
    }

    funds["_strategy_order"] = (
        funds["Strategy"]
        .map(strategy_rank)
        .fillna(999)
    )

    funds["_sub_strategy_order"] = (
        funds["SubStrategy"]
        .map(SUB_STRATEGY_ORDER)
        .fillna(99)
    )

    funds = (
        funds.drop_duplicates(
            subset=[
                "Strategy",
                "SubStrategy",
                "ISIN",
            ],
            keep="first",
        )
        .sort_values(
            [
                "_strategy_order",
                "_sub_strategy_order",
                "ExcelRow",
            ],
            kind="stable",
        )
        .drop(
            columns=[
                "_strategy_order",
                "_sub_strategy_order",
            ]
        )
        .reset_index(drop=True)
    )

    return (
        funds,
        period_labels,
        morningstar_headers,
    )

@st.cache_data(show_spinner=False)
def load_all_monitoring_views(
    path_str: str,
    mtime: float,
    absolute_sheet: str,
    excess_sheet: str,
) -> dict[str, tuple[pd.DataFrame, list[str], list[str]]]:
    """
    Charge les deux vues Absolute Return et Excess Return.

    Priorité :
    1. cache SQLite persistant du jour ;
    2. lecture Excel ;
    3. sauvegarde dans SQLite.
    """
    cache_key_parts = (
        FIXED_INCOME_CACHE_SCHEMA_VERSION,
        path_str,
        float(mtime),
        absolute_sheet,
        excess_sheet,
    )

    cached = _persistent_cache_get(
        "monitoring_views",
        *cache_key_parts,
    )

    if isinstance(cached, dict):
        return cached

    absolute_data = load_monitoring_sheet(
        path_str,
        absolute_sheet,
        mtime,
    )

    excess_data = load_monitoring_sheet(
        path_str,
        excess_sheet,
        mtime,
    )

    result = {
        "Absolute Return": absolute_data,
        "Excess Return": excess_data,
    }

    _persistent_cache_set(
        "monitoring_views",
        result,
        *cache_key_parts,
    )

    return result

def _header_key(value: Any) -> str:
    """
    Normalise fortement un nom de colonne afin de tolérer les différences
    de points, tirets, espaces et majuscules.
    """
    return re.sub(
        r"[^a-z0-9]+",
        "",
        _clean_text(value).casefold(),
    )

def _resolve_performance_columns(
    columns: Sequence[str],
) -> dict[str, str]:
    """
    Associe chaque colonne de performance attendue à sa colonne Excel réelle.

    La normalisation via _header_key tolère notamment :
    - la casse ;
    - les espaces ;
    - les points ;
    - les tirets ;
    - les parenthèses.

    Toutes les colonnes YTD, 1Y, 3Y, 5Y et ITD sont résolues.
    """
    actual_columns_by_key: dict[str, str] = {}

    for column in columns:
        normalized_key = _header_key(column)

        # En cas de doublon de titre, conserver la première colonne.
        actual_columns_by_key.setdefault(
            normalized_key,
            str(column),
        )

    aliases: dict[str, list[str]] = {
        "Deb Annualised Perf - 3 Y - Net - sliding (P)": [
            "Deb Annualised Perf - 3 Y - Net - sliding (P)",
            "Deb Annualised Perf. - 3 Y - Net - sliding (P)",
            "Deb Annualized Perf - 3 Y - Net - sliding (P)",
        ],
        "Annualised Perf - 3 Y - Net - sliding (P)": [
            "Annualised Perf - 3 Y - Net - sliding (P)",
            "Annualised Perf. - 3 Y - Net - sliding (P)",
            "Annualized Perf - 3 Y - Net - sliding (P)",
        ],
        "Annualised Perf - 3 Y - Net - sliding (B)": [
            "Annualised Perf - 3 Y - Net - sliding (B)",
            "Annualised Perf. - 3 Y - Net - sliding (B)",
            "Annualized Perf - 3 Y - Net - sliding (B)",
        ],
        "Deb Annualised Perf - 5 Y - Net - sliding (P)": [
            "Deb Annualised Perf - 5 Y - Net - sliding (P)",
            "Deb Annualised Perf. - 5 Y - Net - sliding (P)",
            "Deb Annualized Perf - 5 Y - Net - sliding (P)",
        ],
        "Annualised Perf - 5 Y - Net - sliding (P)": [
            "Annualised Perf - 5 Y - Net - sliding (P)",
            "Annualised Perf. - 5 Y - Net - sliding (P)",
            "Annualized Perf - 5 Y - Net - sliding (P)",
        ],
        "Annualised Perf - 5 Y - Net - sliding (B)": [
            "Annualised Perf - 5 Y - Net - sliding (B)",
            "Annualised Perf. - 5 Y - Net - sliding (B)",
            "Annualized Perf - 5 Y - Net - sliding (B)",
        ],
        "Deb Annualised Perf. - 3 Y - Gross - sliding (P)": [
            "Deb Annualised Perf. - 3 Y - Gross - sliding (P)",
            "Deb Annualised Perf - 3 Y - Gross - sliding (P)",
            "Deb Annualized Perf - 3 Y - Gross - sliding (P)",
        ],
        "Annualised Perf. - 3 Y - Gross - sliding (P)": [
            "Annualised Perf. - 3 Y - Gross - sliding (P)",
            "Annualised Perf - 3 Y - Gross - sliding (P)",
            "Annualized Perf - 3 Y - Gross - sliding (P)",
        ],
        "Annualised Perf. - 3 Y - Gross - sliding (B)": [
            "Annualised Perf. - 3 Y - Gross - sliding (B)",
            "Annualised Perf - 3 Y - Gross - sliding (B)",
            "Annualized Perf - 3 Y - Gross - sliding (B)",
        ],
        "Deb Annualised Perf. - 5 Y - Gross - sliding (P)": [
            "Deb Annualised Perf. - 5 Y - Gross - sliding (P)",
            "Deb Annualised Perf - 5 Y - Gross - sliding (P)",
            "Deb Annualized Perf - 5 Y - Gross - sliding (P)",
        ],
        "Annualised Perf. - 5 Y - Gross - sliding (P)": [
            "Annualised Perf. - 5 Y - Gross - sliding (P)",
            "Annualised Perf - 5 Y - Gross - sliding (P)",
            "Annualized Perf - 5 Y - Gross - sliding (P)",
        ],
        "Annualised Perf. - 5 Y - Gross - sliding (B)": [
            "Annualised Perf. - 5 Y - Gross - sliding (B)",
            "Annualised Perf - 5 Y - Gross - sliding (B)",
            "Annualized Perf - 5 Y - Gross - sliding (B)",
        ],
        "perf ITD - Net - sliding (P)": [
            "perf ITD - Net - sliding (P)",
            "perf ITD Net sliding P",
            "performance ITD Net sliding P",
        ],
        "perf ITD - Net - sliding (B)": [
            "perf ITD - Net - sliding (B)",
            "perf ITD Net sliding B",
            "performance ITD Net sliding B",
        ],
        "perf ITD - Gross - sliding (P)": [
            "perf ITD - Gross - sliding (P)",
            "perf ITD Gross sliding P",
            "performance ITD Gross sliding P",
        ],
        "perf ITD - Gross - sliding (B)": [
            "perf ITD - Gross - sliding (B)",
            "perf ITD Gross sliding B",
            "performance ITD Gross sliding B",
        ],
    }

    resolved: dict[str, str] = {}

    for expected_column in PERFORMANCE_COLUMN_NAMES:
        candidates = [
            expected_column,
            *aliases.get(expected_column, []),
        ]

        for candidate in candidates:
            actual_column = actual_columns_by_key.get(
                _header_key(candidate)
            )

            if actual_column is not None:
                resolved[expected_column] = actual_column
                break

    return resolved


def _find_performance_header_row(
    raw: pd.DataFrame,
) -> int:
    max_rows_to_scan = min(
        len(raw),
        40,
    )

    for row_index in range(
        max_rows_to_scan
    ):
        row_values = [
            _header_key(value)
            for value in raw.iloc[
                row_index
            ].tolist()
            if _clean_text(value)
        ]

        has_isin = any(
            "isin" in value
            for value in row_values
        )

        has_net_ytd = any(
            "perfytdnetslidingp" in value
            for value in row_values
        )

        if has_isin and has_net_ytd:
            return row_index

    raise ValueError(
        "Impossible de détecter la ligne d'en-tête dans Sheet1."
    )


@st.cache_data(
    show_spinner=False,
)
def load_fixed_income_performance_file(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """
    Charge les performances d'un fichier FixedIncome.

    Priorité :
    1. cache SQLite persistant du jour ;
    2. lecture du fichier Excel ;
    3. sauvegarde du résultat dans SQLite.

    L'ISIN est lu en colonne C.
    """
    path = Path(path_str)

    cache_key_parts = (
        FIXED_INCOME_CACHE_SCHEMA_VERSION,
        str(path),
        float(mtime),
        FIXED_INCOME_DATA_SHEET,
    )

    cached = _persistent_cache_get(
        "performance_file",
        *cache_key_parts,
    )

    if isinstance(cached, pd.DataFrame):
        return cached

    if not path.exists():
        raise FileNotFoundError(
            f"Fichier FixedIncome introuvable : {path}"
        )

    raw = pd.read_excel(
        path,
        sheet_name=FIXED_INCOME_DATA_SHEET,
        engine=_excel_engine(path),
        header=None,
        dtype=object,
    )

    raw = raw.dropna(
        axis=0,
        how="all",
    ).copy()

    if raw.empty:
        result = pd.DataFrame()
        _persistent_cache_set(
            "performance_file",
            result,
            *cache_key_parts,
        )

        return result

    header_row_index = _find_performance_header_row(
        raw
    )

    raw_headers = [
        _clean_text(value)
        or f"Column {column_index + 1}"
        for column_index, value in enumerate(
            raw.iloc[header_row_index].tolist()
        )
    ]

    headers = _deduplicate_labels(
        raw_headers,
        prefix="Column",
    )

    source = raw.iloc[
        header_row_index + 1:
    ].copy()

    source.columns = headers

    source = source.dropna(
        axis=0,
        how="all",
    ).copy()

    if source.shape[1] < 3:
        raise ValueError(
            f"La colonne C est absente du fichier : {path.name}"
        )

    isin_source_column = source.columns[2]

    source["ISIN"] = (
        source[isin_source_column]
        .map(_clean_text)
        .astype("string")
        .fillna("")
        .str.replace(
            r"\s+",
            "",
            regex=True,
        )
        .str.upper()
    )

    source = source[
        source["ISIN"].map(_is_valid_isin)
    ].copy()

    resolved_columns = _resolve_performance_columns(
        list(source.columns)
    )

    missing_performance_columns = [
        column
        for column in PERFORMANCE_COLUMN_NAMES
        if column not in resolved_columns
    ]

    if missing_performance_columns:
        print(
            (
                f"[fim] {path.name}: unresolved performance columns: "
                + ", ".join(missing_performance_columns)
            ),
            file=sys.stderr,
        )

    output = pd.DataFrame(
        {
            "ISIN": source["ISIN"],
        },
        index=source.index,
    )

    for expected_column in PERFORMANCE_COLUMN_NAMES:
        source_column = resolved_columns.get(
            expected_column
        )

        if source_column is None:
            output[expected_column] = np.nan
            continue

        output[expected_column] = pd.to_numeric(
            source[source_column],
            errors="coerce",
        )

    performance_value_columns = [
        column
        for column in PERFORMANCE_COLUMN_NAMES
        if column in output.columns
    ]

    # Certains exports peuvent contenir plusieurs lignes pour un même ISIN.
    # On conserve la ligne possédant le plus grand nombre de performances.
    output["__data_coverage"] = (
        output[performance_value_columns]
        .notna()
        .sum(axis=1)
    )

    result = (
        output.sort_values(
            ["ISIN", "__data_coverage"],
            ascending=[True, False],
            kind="stable",
        )
        .drop_duplicates(
            subset=["ISIN"],
            keep="first",
        )
        .drop(columns=["__data_coverage"])
        .reset_index(drop=True)
    )

    _persistent_cache_set(
        "performance_file",
        result,
        FIXED_INCOME_CACHE_SCHEMA_VERSION,
        str(path),
        float(mtime),
        FIXED_INCOME_DATA_SHEET,
    )

    return result

# =============================================================================
# FILE-BASED PERFORMANCE
# =============================================================================
def _safe_float(value: Any) -> float | None:
    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return None

    if not np.isfinite(numeric_value):
        return None

    return numeric_value

def _first_available_float(
    row: pd.Series,
    *column_names: str,
) -> float | None:
    """
    Retourne la première valeur numérique disponible parmi les colonnes.
    """
    for column_name in column_names:
        value = _safe_float(
            row.get(column_name)
        )

        if value is not None:
            return value

    return None


def _subtract_returns(
    fund_return: float | None,
    benchmark_return: float | None,
) -> float | None:
    if (
        fund_return is None
        or benchmark_return is None
    ):
        return None

    return float(fund_return) - float(
        benchmark_return
    )


def _weekly_excess_return_from_ytd(
    current_row: pd.Series,
    previous_row: pd.Series | None,
    *,
    excess_view: bool,
) -> float | None:
    """
    Calcule la variation hebdomadaire.

    Absolute Return :
        Net P YTD courant - Net P YTD précédent.

    Excess Return :
        (Net P YTD courant - Net B YTD courant)
        -
        (Net P YTD précédent - Net B YTD précédent).
    """
    if previous_row is None:
        return None

    current_portfolio = _safe_float(
        current_row.get("perf YTD - Net - sliding (P)")
    )
    previous_portfolio = _safe_float(
        previous_row.get("perf YTD - Net - sliding (P)")
    )

    if current_portfolio is None or previous_portfolio is None:
        return None

    if not excess_view:
        return float(
            current_portfolio - previous_portfolio
        )

    current_benchmark = _safe_float(
        current_row.get("perf YTD - Net - sliding (B)")
    )
    previous_benchmark = _safe_float(
        previous_row.get("perf YTD - Net - sliding (B)")
    )

    if current_benchmark is None or previous_benchmark is None:
        return None

    current_excess_ytd = (
        current_portfolio - current_benchmark
    )
    previous_excess_ytd = (
        previous_portfolio - previous_benchmark
    )

    return float(
        current_excess_ytd - previous_excess_ytd
    )

@st.cache_data(
    show_spinner=False,
)
def build_file_performance_results(
    funds: pd.DataFrame,
    current_performance: pd.DataFrame,
    previous_performance: pd.DataFrame | None,
    selected_date: pd.Timestamp,
    *,
    excess_view: bool,
) -> dict[str, FundPerformanceResult]:
    if current_performance.empty:
        return {}

    current_by_isin = (
        current_performance
        .set_index("ISIN", drop=False)
    )

    previous_by_isin = (
        previous_performance.set_index(
            "ISIN",
            drop=False,
        )
        if previous_performance is not None
        and not previous_performance.empty
        else None
    )

    results: dict[
        str,
        FundPerformanceResult,
    ] = {}

    period_labels_by_key = {
        "YTD": "YTD",
        "1Y": "1Y",
        "3Y": "3Y ann.",
        "5Y": "5Y ann.",
    }

    for isin in (
        funds["ISIN"]
        .dropna()
        .astype(str)
        .drop_duplicates()
    ):
        if isin not in current_by_isin.index:
            results[isin] = FundPerformanceResult(
                isin=isin,
                status="No data",
                actual_end_date=selected_date,
                week_change=None,
                net_values={
                    key: None
                    for key in PERIOD_KEYS
                },
                gross_values={
                    key: None
                    for key in PERIOD_KEYS
                },
                benchmark_values={
                    key: None
                    for key in PERIOD_KEYS
                },
                benchmark_name="—",
            )
            continue

        current_row = current_by_isin.loc[isin]

        if isinstance(
            current_row,
            pd.DataFrame,
        ):
            current_row = current_row.iloc[0]

        previous_row: pd.Series | None = None

        if (
            previous_by_isin is not None
            and isin in previous_by_isin.index
        ):
            previous_row = previous_by_isin.loc[
                isin
            ]

            if isinstance(
                previous_row,
                pd.DataFrame,
            ):
                previous_row = previous_row.iloc[0]

        net_values: dict[
            str,
            float | None,
        ] = {}

        gross_values: dict[
            str,
            float | None,
        ] = {}

        benchmark_values: dict[
            str,
            float | None,
        ] = {}

        for period_key in PERIOD_KEYS:
            period_label = (
                period_labels_by_key[
                    period_key
                ]
            )

            (
                net_portfolio_column,
                net_benchmark_column,
            ) = PERFORMANCE_OUTPUT_MAP[
                f"Net | {period_label}"
            ]

            (
                gross_portfolio_column,
                gross_benchmark_column,
            ) = PERFORMANCE_OUTPUT_MAP[
                f"Gross | {period_label}"
            ]

            net_portfolio = _safe_float(
                current_row.get(
                    net_portfolio_column
                )
            )

            net_benchmark = _first_available_float(
                current_row,
                net_benchmark_column,
                gross_benchmark_column,
            )

            gross_portfolio = _safe_float(
                current_row.get(
                    gross_portfolio_column
                )
            )

            # Le benchmark est normalement commun aux vues Net et Gross.
            # Certaines extractions ne renseignent cependant que la colonne Net (B).
            gross_benchmark = _first_available_float(
                current_row,
                gross_benchmark_column,
                net_benchmark_column,
            )

            if excess_view:
                net_values[period_key] = (
                    _subtract_returns(
                        net_portfolio,
                        net_benchmark,
                    )
                )

                gross_values[period_key] = (
                    _subtract_returns(
                        gross_portfolio,
                        gross_benchmark,
                    )
                )
            else:
                net_values[period_key] = (
                    net_portfolio
                )

                gross_values[period_key] = (
                    gross_portfolio
                )

            benchmark_values[period_key] = (
                net_benchmark
            )
        available_values = [
            *net_values.values(),
            *gross_values.values(),
        ]

        has_any_value = any(
            value is not None
            for value in available_values
        )

        has_all_values = all(
            value is not None
            for value in available_values
        )

        status = (
            "OK"
            if has_all_values
            else "Partial data"
            if has_any_value
            else "No performance data"
        )
        results[isin] = FundPerformanceResult(
            isin=isin,
            status=status,
            actual_end_date=selected_date,
            week_change=_weekly_excess_return_from_ytd(
                current_row,
                previous_row,
                excess_view=excess_view,
            ),
            net_values=net_values,
            gross_values=gross_values,
            benchmark_values=benchmark_values,
            benchmark_name="—",
        )

    return results

# =============================================================================
# DISPLAY DATA
# =============================================================================
@st.cache_data(
    show_spinner=False,
)
def build_display_dataframe(
    funds: pd.DataFrame,
    performances: dict[str, FundPerformanceResult],
    period_definitions: Sequence[PeriodDefinition],
    *,
    excess_view: bool,
    morningstar_columns: Sequence[str],
) -> pd.DataFrame:
    output_rows: list[dict[str, Any]] = []

    for _, fund in funds.iterrows():
        isin = str(fund["ISIN"]).strip().upper()
        performance = performances.get(isin)

        output: dict[str, Any] = {
            "Strategy": fund.get("Strategy", "CORE BONDS"),
            "SubStrategy": fund.get("SubStrategy", "Global"),
            "ISIN": isin,
            "Fund": fund.get("FundName", "—"),
            "Status": (
                performance.status
                if performance is not None
                else "Not loaded"
            ),
            "Actual date": (
                performance.actual_end_date
                if performance is not None
                else pd.NaT
            ),
            "Δ 1W": (
                performance.week_change
                if performance is not None
                else None
            ),
            "Benchmark": (
                performance.benchmark_name
                if performance is not None
                else "—"
            ),
        }

        for period in period_definitions:
            if performance is None:
                net_value = None
                gross_value = None
            elif excess_view:
                # L'excess return a déjà été calculé lors du rapprochement
                # avec le fichier FixedIncome.
                net_value = performance.net_values.get(
                    period.key
                )
                gross_value = performance.gross_values.get(
                    period.key
                )
            else:
                net_value = performance.net_values.get(
                    period.key
                )
                gross_value = performance.gross_values.get(
                    period.key
                )

            output[f"Net | {period.label}"] = net_value
            output[f"Gross | {period.label}"] = gross_value

        for column in morningstar_columns:
            output[column] = fund.get(column, "—")

        output_rows.append(output)

    return pd.DataFrame(output_rows)

def _load_or_build_display_data(
    *,
    filtered_funds: pd.DataFrame,
    current_performance: pd.DataFrame,
    previous_performance: pd.DataFrame,
    selected_date: pd.Timestamp,
    selected_view: str,
    period_definitions: Sequence[PeriodDefinition],
    morningstar_columns: Sequence[str],
    current_performance_file: Path,
    previous_performance_file: Path | None,
) -> pd.DataFrame:
    """
    Retourne directement le tableau final depuis SQLite lorsqu'il a déjà
    été calculé aujourd'hui.

    Absolute Return et Excess Return utilisent deux clés distinctes.
    """
    current_performance_file = Path(
        current_performance_file
    )

    normalized_previous_file = (
        Path(previous_performance_file)
        if previous_performance_file is not None
        else None
    )

    current_file_mtime = _file_mtime(
        current_performance_file
    )

    previous_file_mtime = (
        _file_mtime(normalized_previous_file)
        if normalized_previous_file is not None
        else 0.0
    )

    fund_signature = tuple(
        zip(
            filtered_funds["ISIN"].astype(str),
            filtered_funds["Strategy"].astype(str),
            filtered_funds["SubStrategy"].astype(str),
        )
    )

    period_signature = tuple(
        (
            period.key,
            period.label,
            period.annualized,
        )
        for period in period_definitions
    )

    cache_key_parts = (
        FIXED_INCOME_CACHE_SCHEMA_VERSION,
        str(current_performance_file),
        current_file_mtime,
        (
            str(normalized_previous_file)
            if normalized_previous_file is not None
            else ""
        ),
        previous_file_mtime,
        selected_view,
        pd.Timestamp(selected_date).isoformat(),
        fund_signature,
        period_signature,
        tuple(morningstar_columns),
    )

    cached_display_data = _persistent_cache_get(
        "display_data",
        *cache_key_parts,
    )

    if isinstance(
        cached_display_data,
        pd.DataFrame,
    ):
        return cached_display_data

    performance_results = build_file_performance_results(
        funds=filtered_funds,
        current_performance=current_performance,
        previous_performance=previous_performance,
        selected_date=selected_date,
        excess_view=(
            selected_view == "Excess Return"
        ),
    )

    display_data = build_display_dataframe(
        filtered_funds,
        performance_results,
        period_definitions,
        excess_view=(
            selected_view == "Excess Return"
        ),
        morningstar_columns=morningstar_columns,
    )

    _persistent_cache_set(
        "display_data",
        display_data,
        *cache_key_parts,
    )

    return display_data

# =============================================================================
# FORMATTING
# =============================================================================
def _format_percent(value: Any) -> tuple[str, str]:
    if value is None:
        return "—", "fim-value-empty"

    try:
        numeric_value = float(value)
    except (TypeError, ValueError):
        return "—", "fim-value-empty"

    if not np.isfinite(numeric_value):
        return "—", "fim-value-empty"

    css_class = (
        "fim-value-positive"
        if numeric_value > 0
        else (
            "fim-value-negative"
            if numeric_value < 0
            else "fim-value-neutral"
        )
    )

    return f"{numeric_value:+.2%}", css_class


def _week_indicator(value: Any) -> str:
    formatted, css_class = _format_percent(value)

    if formatted == "—":
        return (
            "<span class='fim-week fim-week-empty'>"
            "—"
            "</span>"
        )

    numeric_value = float(value)

    if numeric_value > 0:
        icon = "▲"
    elif numeric_value < 0:
        icon = "▼"
    else:
        icon = "▶"

    return (
        f"<span class='fim-week {css_class}'>"
        f"{icon} {html.escape(formatted)}"
        "</span>"
    )


def _format_date(value: Any) -> str:
    parsed = pd.to_datetime(
        value,
        errors="coerce",
    )

    if pd.isna(parsed):
        return "—"

    return pd.Timestamp(parsed).strftime("%d/%m/%Y")


def _morningstar_cell_class(
    column: str,
    value: str,
) -> str:
    column_key = _normalize_key(column)
    value_text = _clean_text(value)

    if column == "Morningstar Rating":
        return "fim-ms-rating"

    if column == "Sustainable Rating":
        return "fim-sustainable"

    if column.startswith("Rank%"):
        numeric_match = re.search(
            r"-?\d+(?:[.,]\d+)?",
            value_text,
        )

        if numeric_match:
            numeric_value = float(
                numeric_match.group(0).replace(",", ".")
            )

            if numeric_value <= 25:
                return "fim-rank-good"

            if numeric_value <= 50:
                return "fim-rank-medium"

            if numeric_value <= 75:
                return "fim-rank-warning"

            return "fim-rank-bad"

    if column.startswith("Qtl"):
        quartile_match = re.search(
            r"[1-4]",
            value_text,
        )

        if quartile_match:
            return (
                f"fim-quartile-"
                f"{quartile_match.group(0)}"
            )

    return ""


# =============================================================================
# CSS
# =============================================================================
def apply_fixed_income_monitoring_css() -> None:
    st.markdown(
        f"""
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {{
  background:
    radial-gradient(circle at 12% 10%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 78% 16%, rgba(57,178,182,0.10), transparent 20%),
    radial-gradient(circle at 50% 90%, rgba(0,160,227,0.06), transparent 24%),
    linear-gradient(180deg, {THEME["bg"]} 0%, {THEME["bg2"]} 100%) !important;
  color: {THEME["text"]} !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.block-container {{
  max-width: 1800px;
  padding-top: 1rem;
  padding-bottom: 2rem;
  padding-left: 1rem;
  padding-right: 1rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.96), rgba(8,12,22,0.94)) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
}}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {{
  color: rgba(244,250,255,0.92) !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.30) !important;
  border-radius: 12px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] *,
section[data-testid="stSidebar"] input {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

.fim-hero {{
  width: min(100%, 1160px);
  margin: 0.2rem auto 1rem;
  padding: 1.35rem 1.5rem 1.15rem;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 28px;
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57,178,182,0.10), transparent 16%),
    linear-gradient(180deg, rgba(11,17,30,0.82), rgba(7,13,25,0.64));
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}}

.fim-hero-title {{
  margin: 0;
  color: #F4FAFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 0.98;
  letter-spacing: -0.05em;
}}

.fim-hero-subtitle {{
  margin-top: 0.55rem;
  color: rgba(244,250,255,0.68);
  font-size: 0.94rem;
  line-height: 1.5;
}}

.fim-strategy-card {{
  margin-bottom: 1.1rem;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(180deg, rgba(11,17,30,0.94), rgba(8,13,24,0.92));
  box-shadow:
    0 18px 46px rgba(0,0,0,0.30),
    inset 0 1px 0 rgba(255,255,255,0.04);
}}

.fim-strategy-header {{
  padding: 0.72rem 1rem;
  background:
    linear-gradient(
      90deg,
      var(--fim-category-start, #004F9F),
      var(--fim-category-end, #00A0E3)
    ) !important;
  color: #FFFFFF;
  -webkit-text-fill-color: #FFFFFF;
  font-size: 0.92rem;
  font-weight: 900;
  text-transform: uppercase;
  letter-spacing: 0.035em;
  box-shadow:
    inset 0 -1px 0 rgba(255,255,255,0.12),
    0 8px 22px rgba(0,0,0,0.16);
}}

.fim-substrategy-header {{
  padding: 0.48rem 1rem;
  border-top: 1px solid rgba(255,255,255,0.07);
  border-bottom: 1px solid rgba(255,255,255,0.07);
  background: rgba(255,255,255,0.055);
  color: #DDEBFA;
  font-size: 0.80rem;
  font-weight: 850;
}}

.fim-region-global {{
  color: #9BE4FF !important;
  border-left: 4px solid #00A0E3;
  background:
    linear-gradient(
      90deg,
      rgba(0,160,227,0.20),
      rgba(0,160,227,0.035)
    ) !important;
}}

.fim-region-euro {{
  color: #9CF2C6 !important;
  border-left: 4px solid #39B2B6;
  background:
    linear-gradient(
      90deg,
      rgba(57,178,182,0.20),
      rgba(57,178,182,0.035)
    ) !important;
}}

.fim-table-scroll {{
  width: 100%;
  overflow: auto;
  scrollbar-width: thin;
  scrollbar-color: rgba(0,160,227,0.35) transparent;
}}

.fim-table {{
  min-width: 2500px;
  width: max-content;
  border-collapse: separate;
  border-spacing: 0;
  color: #F4FAFF;
  font-size: 0.78rem;
}}

.fim-table thead th {{
  position: sticky;
  top: 0;
  z-index: 4;
  padding: 0.62rem 0.65rem;
  border-right: 1px solid rgba(255,255,255,0.06);
  border-bottom: 1px solid rgba(0,160,227,0.25);
  background: rgba(9,15,27,0.98);
  color: rgba(244,250,255,0.72);
  font-size: 0.67rem;
  font-weight: 850;
  text-align: center;
  text-transform: uppercase;
  letter-spacing: 0.035em;
  white-space: nowrap;
}}

.fim-table thead th.fim-group-net {{
  background: rgba(0,79,159,0.72);
}}

.fim-table thead th.fim-group-gross {{
  background: rgba(15,91,115,0.72);
}}

.fim-table thead th.fim-group-ms {{
  background: rgba(106,22,62,0.65);
}}

.fim-table tbody td {{
  padding: 0.61rem 0.65rem;
  border-right: 1px solid rgba(255,255,255,0.045);
  border-bottom: 1px solid rgba(255,255,255,0.055);
  background: rgba(255,255,255,0.012);
  color: rgba(244,250,255,0.88);
  text-align: center;
  vertical-align: middle;
  white-space: nowrap;
}}

.fim-table tbody tr:nth-child(even) td {{
  background: rgba(255,255,255,0.026);
}}

.fim-table tbody tr:hover td {{
  background: rgba(0,160,227,0.09);
}}

.fim-table .fim-fund-column {{
  position: sticky;
  left: 0;
  z-index: 3;
  width: 460px;
  min-width: 460px;
  max-width: 460px;
  background: rgba(10,16,28,0.99) !important;
  color: #F4FAFF;
  text-align: left;
  white-space: nowrap;
}}

.fim-table thead .fim-fund-column {{
  z-index: 6;
}}

.fim-fund-name {{
  display: block;
  overflow: hidden;
  color: #F4FAFF;
  font-weight: 750;
  line-height: 1.3;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.fim-fund-isin {{
  margin-top: 0.18rem;
  color: rgba(244,250,255,0.44);
  font-size: 0.66rem;
}}

.fim-value-positive {{
  color: #33C481 !important;
  font-weight: 850;
}}

.fim-value-negative {{
  color: #FF6B6B !important;
  font-weight: 850;
}}

.fim-value-neutral {{
  color: rgba(244,250,255,0.86) !important;
  font-weight: 750;
}}

.fim-value-empty {{
  color: rgba(244,250,255,0.38) !important;
}}

.fim-week {{
  display: inline-flex;
  align-items: center;
  justify-content: center;
  min-width: 76px;
  padding: 3px 7px;
  border-radius: 999px;
  background: rgba(255,255,255,0.055);
}}

.fim-week-empty {{
  color: rgba(244,250,255,0.38);
}}

.fim-table td.fim-ms-rating,
.fim-ms-rating {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 900 !important;
  letter-spacing: 0.10em;
  text-shadow:
    0 0 8px rgba(255,255,255,0.20),
    0 0 14px rgba(0,160,227,0.14);
}}


.fim-sustainable {{
  color: #38C2FF !important;
  font-weight: 900;
}}

.fim-rank-good,
.fim-quartile-1 {{
  background: rgba(51,196,129,0.18) !important;
  color: #8AF0B8 !important;
  font-weight: 850;
}}

.fim-rank-medium,
.fim-quartile-2 {{
  background: rgba(151,191,13,0.16) !important;
  color: #C8E875 !important;
  font-weight: 850;
}}

.fim-rank-warning,
.fim-quartile-3 {{
  background: rgba(245,158,11,0.18) !important;
  color: #FFD38A !important;
  font-weight: 850;
}}

.fim-rank-bad,
.fim-quartile-4 {{
  background: rgba(255,107,107,0.18) !important;
  color: #FFB2B2 !important;
  font-weight: 850;
}}

.fim-error {{
  padding: 0.9rem 1rem;
  border: 1px solid rgba(255,107,107,0.28);
  border-radius: 14px;
  background: rgba(55,18,25,0.42);
  color: #FFC0C0;
}}

@media (max-width: 900px) {{
  .fim-summary-grid {{
    grid-template-columns: repeat(2, minmax(0, 1fr));
  }}
}}

/* Search fund / ISIN — même style sombre que les autres contrôles */
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] {{
  min-height: 46px !important;
  overflow: hidden !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
  background: rgba(14,20,34,0.98) !important;
  background-color: rgba(14,20,34,0.98) !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}}

section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="input"] > div,
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] > div {{
  background: transparent !important;
  background-color: transparent !important;
}}

section[data-testid="stSidebar"]
div[data-testid="stTextInput"] input {{
  min-height: 44px !important;
  padding: 0 0.8rem !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
  border: 0 !important;
  outline: 0 !important;
  background: transparent !important;
  background-color: transparent !important;
  box-shadow: none !important;
  font-weight: 650 !important;
}}

section[data-testid="stSidebar"]
div[data-testid="stTextInput"] input::placeholder {{
  color: rgba(244,250,255,0.42) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.42) !important;
  opacity: 1 !important;
}}

section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="input"]:focus-within,
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="base-input"]:focus-within {{
  border-color: rgba(56,194,255,0.78) !important;
  box-shadow:
    0 0 0 3px rgba(0,160,227,0.11),
    0 12px 28px rgba(0,0,0,0.24) !important;
}}

.fim-fullscreen-overlay .fim-strategy-card {{
  width: max-content;
  min-width: calc(100vw - 2rem);
  margin-bottom: 1rem;
}}

.fim-fullscreen-overlay .fim-table-scroll {{
  width: max-content;
  min-width: 100%;
  overflow: visible !important;
}}

.fim-fullscreen-overlay .fim-table {{
  width: max-content;
  min-width: 2500px;
}}

.fim-fullscreen-overlay .fim-fund-column {{
  width: 620px;
  min-width: 620px;
  max-width: 620px;
}}

/* ============================================================
   ABSOLUTE / EXCESS — ANCIEN DESIGN, CALLBACK STREAMLIT NATIF
   ============================================================ */

/* Carte principale contenant les deux boutons */
div.st-key-fim_view_switch,
.st-key-fim_view_switch {{
  width: min(100%, 760px) !important;
  margin: 0 auto 1rem !important;
  padding: 7px !important;
  overflow: hidden !important;
  border: 1px solid rgba(56,194,255,0.42) !important;
  border-radius: 18px !important;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.98),
      rgba(7,13,25,0.96)
    ) !important;
  box-shadow:
    0 16px 38px rgba(0,0,0,0.28),
    0 0 24px rgba(0,160,227,0.08),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}}

/* Neutraliser les espacements générés par Streamlit */
div.st-key-fim_view_switch
[data-testid="stVerticalBlock"],
.st-key-fim_view_switch
[data-testid="stVerticalBlock"] {{
  gap: 0 !important;
}}

div.st-key-fim_view_switch
[data-testid="stHorizontalBlock"],
.st-key-fim_view_switch
[data-testid="stHorizontalBlock"] {{
  gap: 8px !important;
  align-items: stretch !important;
}}

div.st-key-fim_view_switch
[data-testid="stColumn"],
.st-key-fim_view_switch
[data-testid="stColumn"] {{
  min-width: 0 !important;
}}

/* Neutraliser les deux conteneurs internes */
div.st-key-fim_view_absolute_box,
div.st-key-fim_view_excess_box,
.st-key-fim_view_absolute_box,
.st-key-fim_view_excess_box {{
  width: 100% !important;
  height: 100% !important;
  padding: 0 !important;
  border: 0 !important;
  background: transparent !important;
}}

/* Le wrapper Streamlit et le bouton prennent toute la largeur */
.st-key-fim_view_switch div[data-testid="stButton"],
.st-key-fim_view_switch .stButton,
.st-key-fim_view_switch div[data-testid="stButton"] > button,
.st-key-fim_view_switch .stButton > button {{
  width: 100% !important;
  height: 100% !important;
}}

/* Style commun aux deux boutons */
.st-key-fim_view_switch div[data-testid="stButton"] > button,
.st-key-fim_view_switch .stButton > button {{
  position: relative !important;
  min-height: 68px !important;
  padding: 0.55rem 1rem 1.55rem !important;

  display: flex !important;
  align-items: center !important;
  justify-content: center !important;

  overflow: hidden !important;

  border: 1px solid rgba(0,160,227,0.22) !important;
  border-radius: 13px !important;

  background: rgba(255,255,255,0.045) !important;
  background-color: rgba(255,255,255,0.045) !important;

  color: rgba(221,247,255,0.82) !important;
  -webkit-text-fill-color: rgba(221,247,255,0.82) !important;

  box-shadow: none !important;

  font-size: 14px !important;
  font-weight: 900 !important;
  letter-spacing: 0.01em !important;

  transition:
    transform 0.16s ease,
    border-color 0.16s ease,
    background 0.16s ease,
    box-shadow 0.16s ease !important;
}}

/* Texte principal */
.st-key-fim_view_switch
div[data-testid="stButton"] > button p,
.st-key-fim_view_switch
div[data-testid="stButton"] > button span,
.st-key-fim_view_switch
.stButton > button p,
.st-key-fim_view_switch
.stButton > button span {{
  margin: 0 !important;
  color: inherit !important;
  -webkit-text-fill-color: inherit !important;
  font-size: 14px !important;
  font-weight: 900 !important;
  line-height: 1.2 !important;
}}

/* Sous-titre commun */
.st-key-fim_view_switch
div[data-testid="stButton"] > button::after,
.st-key-fim_view_switch
.stButton > button::after {{
  position: absolute;
  right: 0.45rem;
  bottom: 0.48rem;
  left: 0.45rem;

  overflow: hidden;

  color: rgba(244,250,255,0.52) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.52) !important;

  font-size: 10px !important;
  font-weight: 650 !important;
  line-height: 1.15 !important;
  text-align: center;

  text-overflow: ellipsis;
  white-space: nowrap;
  pointer-events: none;
}}

/* Sous-titre du bouton Absolute */
.st-key-fim_view_absolute_box
div[data-testid="stButton"] > button::after,
.st-key-fim_view_absolute_box
.stButton > button::after {{
  content: "Portfolio net and gross performance";
}}

/* Sous-titre du bouton Excess */
.st-key-fim_view_excess_box
div[data-testid="stButton"] > button::after,
.st-key-fim_view_excess_box
.stButton > button::after {{
  content: "Portfolio minus benchmark";
}}

/* Survol du bouton inactif */
.st-key-fim_view_switch
div[data-testid="stButton"] > button:hover,
.st-key-fim_view_switch
.stButton > button:hover {{
  transform: translateY(-1px) !important;

  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  border-color: rgba(56,194,255,0.68) !important;

  background: rgba(0,160,227,0.13) !important;
  background-color: rgba(0,160,227,0.13) !important;

  box-shadow:
    0 8px 22px rgba(0,160,227,0.10) !important;
}}

/* Bouton actif : sélecteurs compatibles avec plusieurs versions Streamlit */
.st-key-fim_view_switch
button[kind="primary"],
.st-key-fim_view_switch
button[data-testid="baseButton-primary"],
.st-key-fim_view_switch
button[data-testid="stBaseButton-primary"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  border-color: #38C2FF !important;

  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  background-color: #00A0E3 !important;

  box-shadow:
    0 10px 26px rgba(0,160,227,0.26),
    inset 0 1px 0 rgba(255,255,255,0.13) !important;
}}

/* Texte du bouton actif */
.st-key-fim_view_switch
button[kind="primary"] *,
.st-key-fim_view_switch
button[data-testid="baseButton-primary"] *,
.st-key-fim_view_switch
button[data-testid="stBaseButton-primary"] * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

/* Sous-titre du bouton actif */
.st-key-fim_view_switch
button[kind="primary"]::after,
.st-key-fim_view_switch
button[data-testid="baseButton-primary"]::after,
.st-key-fim_view_switch
button[data-testid="stBaseButton-primary"]::after {{
  color: rgba(255,255,255,0.76) !important;
  -webkit-text-fill-color: rgba(255,255,255,0.76) !important;
}}

/* Conserver le gradient actif au survol */
.st-key-fim_view_switch
button[kind="primary"]:hover,
.st-key-fim_view_switch
button[data-testid="baseButton-primary"]:hover,
.st-key-fim_view_switch
button[data-testid="stBaseButton-primary"]:hover {{
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #004F9F
    ) !important;
  background-color: #00A0E3 !important;

  box-shadow:
    0 12px 30px rgba(0,160,227,0.32),
    inset 0 1px 0 rgba(255,255,255,0.15) !important;
}}

/* Clic */
.st-key-fim_view_switch
div[data-testid="stButton"] > button:active,
.st-key-fim_view_switch
.stButton > button:active {{
  transform: translateY(1px) !important;
}}

/* Mobile */
@media (max-width: 700px) {{
  .st-key-fim_view_switch
  [data-testid="stHorizontalBlock"] {{
    flex-direction: column !important;
  }}

  .st-key-fim_view_switch
  [data-testid="stColumn"] {{
    width: 100% !important;
    flex: 1 1 100% !important;
  }}
}}


</style>
""",
        unsafe_allow_html=True,
    )
    # =========================================================================
    # FIX ROBUSTE DES WIDGETS SIDEBAR STREAMLIT
    # =========================================================================
    st.markdown(
        """
<style>
/* =========================================================================
   Robust Streamlit / BaseWeb widget theme
   ========================================================================= */

/* Conteneurs externes des widgets */
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,

section[data-testid="stSidebar"]
div[data-testid="stDateInput"] div[data-baseweb="input"],

section[data-testid="stSidebar"]
div[data-testid="stDateInput"] div[data-baseweb="base-input"],

section[data-testid="stSidebar"]
div[data-testid="stTextInput"] div[data-baseweb="input"],

section[data-testid="stSidebar"]
div[data-testid="stTextInput"] div[data-baseweb="base-input"] {
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Selectbox */
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] {
  background: transparent !important;
  background-color: transparent !important;
}

section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
}

/* Inputs HTML natifs */
section[data-testid="stSidebar"]
input[type="text"],
section[data-testid="stSidebar"]
input[type="date"],
section[data-testid="stSidebar"]
input[type="search"] {
  width: 100% !important;
  min-height: 44px !important;
  box-sizing: border-box !important;

  background: transparent !important;
  background-color: transparent !important;

  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;

  border: 0 !important;
  outline: 0 !important;
  box-shadow: none !important;
}

/* Wrappers internes BaseWeb */
section[data-testid="stSidebar"]
div[data-baseweb="input"] > div,

section[data-testid="stSidebar"]
div[data-baseweb="base-input"] > div,

section[data-testid="stSidebar"]
div[data-baseweb="input"] > div > div,

section[data-testid="stSidebar"]
div[data-baseweb="base-input"] > div > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Texte des widgets */
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"] *,

section[data-testid="stSidebar"]
div[data-testid="stDateInput"] *,

section[data-testid="stSidebar"]
div[data-testid="stTextInput"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Placeholders */
section[data-testid="stSidebar"]
input::placeholder {
  color: rgba(244,250,255,0.46) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.46) !important;
  opacity: 1 !important;
}

/* Date input */
section[data-testid="stSidebar"]
div[data-testid="stDateInput"] input {
  min-height: 44px !important;
  background: transparent !important;
  background-color: transparent !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
}

/* Icône calendrier */
section[data-testid="stSidebar"]
div[data-testid="stDateInput"] svg {
  color: #DDEBFA !important;
  fill: #DDEBFA !important;
  stroke: #DDEBFA !important;
}

/* Recherche fund / ISIN */
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="input"],

section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] {
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
}

/* État focus */
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]:focus-within,

section[data-testid="stSidebar"]
div[data-testid="stDateInput"]:focus-within,

section[data-testid="stSidebar"]
div[data-testid="stTextInput"]:focus-within {
  border-color: rgba(56,194,255,0.78) !important;
  box-shadow:
    0 0 0 3px rgba(0,160,227,0.11),
    0 12px 28px rgba(0,0,0,0.24) !important;
}

/* Menus ouverts : fond blanc volontairement conservé */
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


# =============================================================================
# HTML RENDERING
# =============================================================================
def _render_hero() -> None:
    st.markdown(
        """
<div class="fim-hero">
  <div class="fim-hero-title">Fixed Income Monitoring</div>
  <div class="fim-hero-subtitle">
    Net, gross and benchmark-relative performance monitoring,
    combined with the Morningstar indicators from the Weekly Dashboard.
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

def _build_table_header(
    period_definitions: Sequence[PeriodDefinition],
    morningstar_columns: Sequence[str],
    *,
    excess_view: bool,
) -> str:
    net_title = (
        "Net Excess Return"
        if excess_view
        else "Net Performance"
    )

    gross_title = (
        "Gross Excess Return"
        if excess_view
        else "Gross Performance"
    )

    week_title = (
        "Δ 1W Excess"
        if excess_view
        else "Δ 1W"
    )

    top_header = f"""
<tr>
  <th class="fim-fund-column" rowspan="2">Fund</th>
  <th rowspan="2">{html.escape(week_title)}</th>
  <th class="fim-group-net" colspan="{len(period_definitions)}">
    {html.escape(net_title)}
  </th>
  <th class="fim-group-gross" colspan="{len(period_definitions)}">
    {html.escape(gross_title)}
  </th>
  <th class="fim-group-ms" colspan="{len(morningstar_columns)}">
    Morningstar
  </th>
</tr>
"""

    second_header_parts = ["<tr>"]

    for period in period_definitions:
        second_header_parts.append(
            f"<th>{html.escape(period.label)}</th>"
        )

    for period in period_definitions:
        second_header_parts.append(
            f"<th>{html.escape(period.label)}</th>"
        )

    for column in morningstar_columns:
        second_header_parts.append(
            f"<th>{html.escape(column)}</th>"
        )

    second_header_parts.append("</tr>")

    return top_header + "".join(second_header_parts)


def _build_fund_row(
    row: pd.Series,
    period_definitions: Sequence[PeriodDefinition],
    morningstar_columns: Sequence[str],
) -> str:
    fund_name = _clean_text(row.get("Fund")) or "—"
    isin = _clean_text(row.get("ISIN")) or "—"

    cells = [
        f"""
<td class="fim-fund-column">
  <div class="fim-fund-name">{html.escape(fund_name)}</div>
  <div class="fim-fund-isin">{html.escape(isin)}</div>
</td>
""",
        f"<td>{_week_indicator(row.get('Δ 1W'))}</td>",
    ]

    for period in period_definitions:
        column = f"Net | {period.label}"
        formatted, css_class = _format_percent(
            row.get(column)
        )

        cells.append(
            f"<td class='{css_class}'>"
            f"{html.escape(formatted)}"
            "</td>"
        )

    for period in period_definitions:
        column = f"Gross | {period.label}"
        formatted, css_class = _format_percent(
            row.get(column)
        )

        cells.append(
            f"<td class='{css_class}'>"
            f"{html.escape(formatted)}"
            "</td>"
        )

    for column in morningstar_columns:
        value = _clean_text(
            row.get(column)
        ) or "—"

        css_class = _morningstar_cell_class(
            column,
            value,
        )

        cells.append(
            f"<td class='{css_class}'>"
            f"{html.escape(value)}"
            "</td>"
        )

    return f"<tr>{''.join(cells)}</tr>"

def _build_fullscreen_strategy_component(
    *,
    strategy: str,
    body_html: str,
    color_start: str,
    color_end: str,
) -> str:
    safe_id = re.sub(
        r"[^a-zA-Z0-9_-]+",
        "_",
        strategy,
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
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.fim-component-shell {{
  width: 100%;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 18px;
  background:
    linear-gradient(
      180deg,
      rgba(11,17,30,0.98),
      rgba(8,13,24,0.97)
    );
}}

.fim-component-header {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  min-height: 44px;
  padding: 7px 12px;
  background:
    linear-gradient(
      90deg,
      {color_start},
      {color_end}
    );
}}

.fim-component-title {{
  color: #FFFFFF;
  font-size: 13px;
  font-weight: 900;
  text-transform: uppercase;
  letter-spacing: 0.04em;
}}

.fim-fullscreen-button {{
  width: 31px;
  height: 31px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  border: 1px solid rgba(255,255,255,0.38);
  border-radius: 8px;
  background: rgba(0,0,0,0.18);
  color: #FFFFFF;
  font-size: 14px;
  cursor: pointer;
}}

.fim-fullscreen-button:hover {{
  background: rgba(0,0,0,0.30);
}}

.fim-component-content {{
  width: 100%;
  height: auto;
  max-height: none;
  overflow-x: auto;
  overflow-y: visible;
}}

.fim-component-shell:fullscreen {{
  width: 100vw;
  height: 100vh;
  border: 0;
  border-radius: 0;
  background:
    linear-gradient(
      180deg,
      #0B1220,
      #111B2D
    );
}}

.fim-component-shell:fullscreen
.fim-component-content {{
  width: 100vw;
  height: calc(100vh - 44px);
  max-height: none;
  overflow: auto;
}}

.fim-component-shell:fullscreen
.fim-strategy-scroll {{
  width: 100%;
  overflow-x: auto;
  overflow-y: auto;
}}

.fim-component-shell:fullscreen
.fim-table-scroll {{
  width: 100%;
  min-width: 0;
  overflow: visible;
}}

.fim-component-shell:fullscreen
.fim-substrategy-header {{
  width: 100%;
  min-width: 0;
}}

.fim-component-shell:fullscreen
.fim-table {{
  width: 100%;
  min-width: 0;
  table-layout: fixed;
  font-size: clamp(7px, 0.58vw, 11px);
}}

.fim-component-shell:fullscreen
.fim-table .fim-fund-column {{
  width: 24%;
  min-width: 24%;
  max-width: 24%;
}}

.fim-component-shell:fullscreen
.fim-table th,
.fim-component-shell:fullscreen
.fim-table td {{
  padding: 7px 4px;
  overflow: hidden;
  text-overflow: ellipsis;
}}

.fim-substrategy-header {{
  width: 2500px;
  min-width: 2500px;
  padding: 9px 14px;
  border-bottom: 1px solid rgba(255,255,255,0.08);
  color: #DDEBFA;
  font-size: 12px;
  font-weight: 850;
}}

.fim-region-global {{
  color: #9BE4FF;
  border-left: 4px solid #00A0E3;
  background: rgba(0,160,227,0.14);
}}

.fim-region-euro {{
  color: #9CF2C6;
  border-left: 4px solid #39B2B6;
  background: rgba(57,178,182,0.14);
}}

/*
Un seul défilement horizontal pour toute la stratégie :
Global, Euro et les autres sous-groupes utilisent la même barre.
*/
.fim-strategy-scroll {{
  width: 100%;
  overflow-x: auto;
  overflow-y: visible;
  scrollbar-width: thin;
  scrollbar-color: rgba(0,160,227,0.42) transparent;
}}

.fim-strategy-scroll::-webkit-scrollbar {{
  height: 7px;
}}

.fim-strategy-scroll::-webkit-scrollbar-track {{
  background: rgba(255,255,255,0.025);
}}

.fim-strategy-scroll::-webkit-scrollbar-thumb {{
  border-radius: 999px;
  background: rgba(0,160,227,0.42);
}}

.fim-strategy-scroll::-webkit-scrollbar-thumb:hover {{
  background: rgba(56,194,255,0.68);
}}

/*
Les tableaux internes ne créent plus leur propre scrollbar.
*/
.fim-table-scroll {{
  width: max-content;
  min-width: 2500px;
  overflow: visible;
}}

.fim-table {{
  width: max-content;
  min-width: 2500px;
  border-collapse: separate;
  border-spacing: 0;
  color: #F4FAFF;
  font-size: 12px;
}}

.fim-table thead th {{
  position: sticky;
  top: 0;
  z-index: 3;
  padding: 9px 10px;
  border-right: 1px solid rgba(255,255,255,0.06);
  border-bottom: 1px solid rgba(0,160,227,0.25);
  background: #0A1120;
  color: rgba(244,250,255,0.72);
  text-align: center;
  white-space: nowrap;
}}

.fim-table thead th.fim-group-net {{
  background: rgba(0,79,159,0.76);
}}

.fim-table thead th.fim-group-gross {{
  background: rgba(15,91,115,0.76);
}}

.fim-table thead th.fim-group-ms {{
  background: rgba(106,22,62,0.68);
}}

.fim-table tbody td {{
  padding: 9px 10px;
  border-right: 1px solid rgba(255,255,255,0.045);
  border-bottom: 1px solid rgba(255,255,255,0.055);
  background: rgba(255,255,255,0.012);
  text-align: center;
  white-space: nowrap;
}}

.fim-table tbody tr:nth-child(even) td {{
  background: rgba(255,255,255,0.026);
}}

.fim-table tbody tr:hover td {{
  background: rgba(0,160,227,0.09);
}}

.fim-fund-column {{
  width: 460px;
  min-width: 460px;
  max-width: 460px;
  background: rgba(10,16,28,0.99) !important;
  text-align: left !important;
}}

.fim-fund-name {{
  overflow: hidden;
  color: #F4FAFF;
  font-weight: 750;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.fim-fund-isin {{
  margin-top: 2px;
  color: rgba(244,250,255,0.44);
  font-size: 10px;
}}

.fim-week {{
  display: inline-flex;
  min-width: 76px;
  justify-content: center;
  padding: 3px 7px;
  border-radius: 999px;
  background: rgba(255,255,255,0.055);
}}

.fim-value-positive {{
  color: #33C481 !important;
  font-weight: 850;
}}

.fim-value-negative {{
  color: #FF6B6B !important;
  font-weight: 850;
}}

.fim-value-neutral {{
  color: #F4FAFF !important;
  font-weight: 750;
}}

.fim-value-empty,
.fim-week-empty {{
  color: rgba(244,250,255,0.38) !important;
}}

.fim-ms-rating {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 900;
  letter-spacing: 0.10em;
  text-shadow:
    0 0 8px rgba(255,255,255,0.18),
    0 0 14px rgba(0,160,227,0.12);
}}

.fim-sustainable {{
  color: #38C2FF !important;
  font-weight: 900;
}}

.fim-rank-good,
.fim-quartile-1 {{
  background: rgba(51,196,129,0.18) !important;
  color: #8AF0B8 !important;
}}

.fim-rank-medium,
.fim-quartile-2 {{
  background: rgba(151,191,13,0.16) !important;
  color: #C8E875 !important;
}}

.fim-rank-warning,
.fim-quartile-3 {{
  background: rgba(245,158,11,0.18) !important;
  color: #FFD38A !important;
}}

.fim-rank-bad,
.fim-quartile-4 {{
  background: rgba(255,107,107,0.18) !important;
  color: #FFB2B2 !important;
}}
</style>
</head>

<body>
<div
  class="fim-component-shell"
  id="fim-shell-{safe_id}"
>
  <div class="fim-component-header">
    <div class="fim-component-title">
      {html.escape(strategy)}
    </div>

    <button
      type="button"
      class="fim-fullscreen-button"
      id="fim-fullscreen-{safe_id}"
      title="Full screen"
    >
      ⛶
    </button>
  </div>

  <div class="fim-component-content">
    {body_html}
  </div>
</div>

<script>
(function () {{
  const shell = document.getElementById(
    "fim-shell-{safe_id}"
  );

  const button = document.getElementById(
    "fim-fullscreen-{safe_id}"
  );

  button.addEventListener(
    "click",
    async function () {{
      try {{
        if (!document.fullscreenElement) {{
          await shell.requestFullscreen();
          button.textContent = "×";
        }} else {{
          await document.exitFullscreen();
          button.textContent = "⛶";
        }}
      }} catch (error) {{
        console.warn(
          "Fullscreen unavailable:",
          error
        );
      }}
    }}
  );

  document.addEventListener(
    "fullscreenchange",
    function () {{
      button.textContent =
        document.fullscreenElement
          ? "×"
          : "⛶";
    }}
  );
}})();
</script>
</body>
</html>"""

def _render_all_tables_fullscreen_button(
    all_tables_html: str,
    *,
    table_count: int,
) -> None:
    """
    Affiche tous les tableaux de catégories dans un overlay plein écran.

    Le HTML est transmis directement au composant afin de ne pas dépendre
    de la structure interne du DOM Streamlit.

    Le zoom est calculé automatiquement pour que le tableau le plus large
    tienne entièrement dans la largeur de l'écran. Le contenu reste
    verticalement scrollable.
    """
    if not all_tables_html.strip():
        return

    tables_payload = json.dumps(
        all_tables_html,
        ensure_ascii=False,
    ).replace("</", "<\\/")

    component_html = f"""<!DOCTYPE html>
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
  padding: 0;
  overflow: hidden;
  background: transparent;
  font-family: "Segoe UI", Inter, Arial, sans-serif;
}}

.fim-open-fullscreen {{
  width: 100%;
  min-height: 44px;
  padding: 0.58rem 0.95rem;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  gap: 0.55rem;
  border: 1px solid rgba(0,160,227,0.46);
  border-radius: 12px;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.95),
      rgba(0,79,159,0.90)
    );
  color: #FFFFFF;
  -webkit-text-fill-color: #FFFFFF;
  font-size: 0.82rem;
  font-weight: 850;
  cursor: pointer;
  box-shadow: 0 12px 26px rgba(0,0,0,0.20);
  transition:
    transform 0.16s ease,
    background 0.16s ease,
    box-shadow 0.16s ease;
}}

.fim-open-fullscreen:hover {{
  transform: translateY(-1px);
  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,1),
      rgba(0,79,159,0.98)
    );
  box-shadow: 0 14px 30px rgba(0,160,227,0.18);
}}
</style>
</head>

<body>
<button
  type="button"
  class="fim-open-fullscreen"
  id="fim-open-all-tables"
>
  <span aria-hidden="true">⛶</span>
  <span>Full screen — all category tables</span>
</button>

<script>
(function () {{
  "use strict";

  const TABLES_HTML = {tables_payload};
  const TABLE_COUNT = {int(table_count)};

  const openButton = document.getElementById(
    "fim-open-all-tables"
  );

  function getParentDocument() {{
    try {{
      return window.parent.document;
    }} catch (error) {{
      return document;
    }}
  }}

  function getParentWindow() {{
    try {{
      return window.parent;
    }} catch (error) {{
      return window;
    }}
  }}

  function installOverlayStyles(parentDocument) {{
    if (
      parentDocument.getElementById(
        "fim-fullscreen-global-styles"
      )
    ) {{
      return;
    }}

    const style = parentDocument.createElement("style");
    style.id = "fim-fullscreen-global-styles";

    style.textContent = `
      body.fim-fullscreen-open {{
        overflow: hidden !important;
      }}

      #fim-all-tables-fullscreen {{
        position: fixed !important;
        inset: 0 !important;
        z-index: 2147483647 !important;
        width: 100vw !important;
        height: 100vh !important;
        display: flex !important;
        flex-direction: column !important;
        overflow: hidden !important;
        background:
          radial-gradient(
            circle at 12% 8%,
            rgba(0,160,227,0.16),
            transparent 20%
          ),
          radial-gradient(
            circle at 82% 12%,
            rgba(57,178,182,0.09),
            transparent 22%
          ),
          linear-gradient(
            180deg,
            #0B1220 0%,
            #111B2D 100%
          ) !important;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-toolbar {{
        min-height: 64px;
        padding: 0.72rem 1rem;
        display: flex;
        align-items: center;
        justify-content: space-between;
        gap: 1rem;
        flex: 0 0 auto;
        border-bottom:
          1px solid rgba(0,160,227,0.22);
        background: rgba(8,13,24,0.98);
        box-shadow:
          0 10px 30px rgba(0,0,0,0.24);
      }}

      #fim-all-tables-fullscreen
      .fim-fs-toolbar-copy {{
        min-width: 0;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-title {{
        color: #F4FAFF;
        font-size: 1.05rem;
        font-weight: 900;
        letter-spacing: -0.01em;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-subtitle {{
        margin-top: 0.2rem;
        color: rgba(244,250,255,0.58);
        font-size: 0.76rem;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-actions {{
        display: flex;
        align-items: center;
        gap: 7px;
        flex: 0 0 auto;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-action {{
        min-height: 36px;
        padding: 0 0.75rem;
        display: inline-flex;
        align-items: center;
        justify-content: center;
        border:
          1px solid rgba(0,160,227,0.42);
        border-radius: 10px;
        background: rgba(14,20,34,0.96);
        color: #FFFFFF;
        -webkit-text-fill-color: #FFFFFF;
        font-size: 0.76rem;
        font-weight: 850;
        cursor: pointer;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-action:hover {{
        border-color:
          rgba(56,194,255,0.78);
        background:
          rgba(0,160,227,0.18);
      }}

      #fim-all-tables-fullscreen
      .fim-fs-close {{
        width: 38px;
        min-width: 38px;
        padding: 0;
        font-size: 1.25rem;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-scroll {{
        width: 100%;
        min-height: 0;
        padding: 12px;
        flex: 1 1 auto;
        overflow: auto;
        scrollbar-width: thin;
        scrollbar-color:
          rgba(0,160,227,0.48)
          transparent;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-scroll::-webkit-scrollbar {{
        width: 8px;
        height: 8px;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-scroll::-webkit-scrollbar-track {{
        background: transparent;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-scroll::-webkit-scrollbar-thumb {{
        border-radius: 999px;
        background: rgba(0,160,227,0.48);
      }}

      #fim-all-tables-fullscreen
      .fim-fs-stage {{
        position: relative;
        transform-origin: top left;
      }}

      #fim-all-tables-fullscreen
      .fim-fs-tables {{
        width: max-content;
        min-width: 100%;
        padding-bottom: 20px;
      }}

      #fim-all-tables-fullscreen
      .fim-strategy-card {{
        width: max-content !important;
        min-width: 100% !important;
        margin: 0 0 14px 0 !important;
        overflow: hidden !important;
        border:
          1px solid rgba(0,160,227,0.22);
        border-radius: 18px;
        background:
          linear-gradient(
            180deg,
            rgba(11,17,30,0.98),
            rgba(8,13,24,0.96)
          );
        box-shadow:
          0 18px 46px rgba(0,0,0,0.30);
      }}

      #fim-all-tables-fullscreen
      .fim-strategy-header {{
        padding: 0.72rem 1rem;
        background:
          linear-gradient(
            90deg,
            var(
              --fim-category-start,
              #004F9F
            ),
            var(
              --fim-category-end,
              #00A0E3
            )
          );
        color: #FFFFFF;
        font-size: 0.92rem;
        font-weight: 900;
        text-transform: uppercase;
        letter-spacing: 0.035em;
      }}

      #fim-all-tables-fullscreen
      .fim-substrategy-header {{
        padding: 0.52rem 1rem;
        display: flex;
        align-items: center;
        gap: 0.55rem;
        border-top:
          1px solid rgba(255,255,255,0.07);
        border-bottom:
          1px solid rgba(255,255,255,0.07);
        color: #DDEBFA;
        font-size: 0.80rem;
        font-weight: 900;
        text-transform: uppercase;
      }}

      #fim-all-tables-fullscreen
      .fim-region-dot {{
        width: 9px;
        height: 9px;
        flex: 0 0 auto;
        border-radius: 50%;
      }}

      #fim-all-tables-fullscreen
      .fim-region-global {{
        border-left: 4px solid #00A0E3;
        background:
          linear-gradient(
            90deg,
            rgba(0,160,227,0.22),
            rgba(0,79,159,0.08)
          );
        color: #9BE4FF;
      }}

      #fim-all-tables-fullscreen
      .fim-region-global .fim-region-dot {{
        background: #00A0E3;
      }}

      #fim-all-tables-fullscreen
      .fim-region-euro {{
        border-left: 4px solid #39B2B6;
        background:
          linear-gradient(
            90deg,
            rgba(57,178,182,0.22),
            rgba(15,91,115,0.08)
          );
        color: #A6F5E9;
      }}

      #fim-all-tables-fullscreen
      .fim-region-euro .fim-region-dot {{
        background: #39B2B6;
      }}

      #fim-all-tables-fullscreen
      .fim-table-scroll {{
        width: max-content !important;
        min-width: 100% !important;
        overflow: visible !important;
      }}

      #fim-all-tables-fullscreen
      .fim-table {{
        width: max-content !important;
        min-width: 2500px !important;
        border-collapse: separate;
        border-spacing: 0;
        color: #F4FAFF;
        font-size: 0.78rem;
      }}

      #fim-all-tables-fullscreen
      .fim-table thead th {{
        position: static !important;
        padding: 0.62rem 0.65rem;
        border-right:
          1px solid rgba(255,255,255,0.06);
        border-bottom:
          1px solid rgba(0,160,227,0.25);
        background: rgba(9,15,27,0.99);
        color: rgba(244,250,255,0.76);
        font-size: 0.67rem;
        font-weight: 850;
        text-align: center;
        text-transform: uppercase;
        letter-spacing: 0.035em;
        white-space: nowrap;
      }}

      #fim-all-tables-fullscreen
      .fim-table thead
      .fim-group-net {{
        background:
          rgba(0,79,159,0.82);
      }}

      #fim-all-tables-fullscreen
      .fim-table thead
      .fim-group-gross {{
        background:
          rgba(15,91,115,0.82);
      }}

      #fim-all-tables-fullscreen
      .fim-table thead
      .fim-group-ms {{
        background:
          rgba(106,22,62,0.78);
      }}

      #fim-all-tables-fullscreen
      .fim-table tbody td {{
        padding: 0.61rem 0.65rem;
        border-right:
          1px solid rgba(255,255,255,0.045);
        border-bottom:
          1px solid rgba(255,255,255,0.055);
        background:
          rgba(255,255,255,0.012);
        color: rgba(244,250,255,0.88);
        text-align: center;
        vertical-align: middle;
        white-space: nowrap;
      }}

      #fim-all-tables-fullscreen
      .fim-table tbody tr:nth-child(even) td {{
        background:
          rgba(255,255,255,0.026);
      }}

      #fim-all-tables-fullscreen
      .fim-fund-column {{
        position: static !important;
        width: 620px !important;
        min-width: 620px !important;
        max-width: 620px !important;
        background:
          rgba(10,16,28,0.99) !important;
        color: #F4FAFF;
        text-align: left !important;
        white-space: nowrap !important;
      }}

      #fim-all-tables-fullscreen
      .fim-fund-name {{
        display: block;
        max-width: 590px;
        overflow: hidden;
        color: #F4FAFF;
        font-weight: 750;
        line-height: 1.3;
        text-overflow: ellipsis;
        white-space: nowrap;
      }}

      #fim-all-tables-fullscreen
      .fim-fund-isin {{
        margin-top: 0.18rem;
        color: rgba(244,250,255,0.44);
        font-size: 0.66rem;
      }}

      #fim-all-tables-fullscreen
      .fim-value-positive {{
        color: #33C481 !important;
        font-weight: 850;
      }}

      #fim-all-tables-fullscreen
      .fim-value-negative {{
        color: #FF6B6B !important;
        font-weight: 850;
      }}

      #fim-all-tables-fullscreen
      .fim-value-neutral {{
        color:
          rgba(244,250,255,0.86) !important;
        font-weight: 750;
      }}

      #fim-all-tables-fullscreen
      .fim-value-empty {{
        color:
          rgba(244,250,255,0.38) !important;
      }}

      #fim-all-tables-fullscreen
      .fim-week {{
        display: inline-flex;
        align-items: center;
        justify-content: center;
        min-width: 76px;
        padding: 3px 7px;
        border-radius: 999px;
        background:
          rgba(255,255,255,0.055);
      }}

      #fim-all-tables-fullscreen
      .fim-ms-rating {{
        color: #FFFFFF !important;
        -webkit-text-fill-color:
          #FFFFFF !important;
        font-weight: 900;
        letter-spacing: 0.10em;
      }}

      #fim-all-tables-fullscreen
      .fim-rank-good,
      #fim-all-tables-fullscreen
      .fim-quartile-1 {{
        background:
          rgba(51,196,129,0.18) !important;
        color: #8AF0B8 !important;
        font-weight: 850;
      }}

      #fim-all-tables-fullscreen
      .fim-rank-medium,
      #fim-all-tables-fullscreen
      .fim-quartile-2 {{
        background:
          rgba(151,191,13,0.16) !important;
        color: #C8E875 !important;
        font-weight: 850;
      }}

      #fim-all-tables-fullscreen
      .fim-rank-warning,
      #fim-all-tables-fullscreen
      .fim-quartile-3 {{
        background:
          rgba(245,158,11,0.18) !important;
        color: #FFD38A !important;
        font-weight: 850;
      }}

      #fim-all-tables-fullscreen
      .fim-rank-bad,
      #fim-all-tables-fullscreen
      .fim-quartile-4 {{
        background:
          rgba(255,107,107,0.18) !important;
        color: #FFB2B2 !important;
        font-weight: 850;
      }}
    `;

    parentDocument.head.appendChild(style);
  }}

  function closeOverlay() {{
    const parentDocument = getParentDocument();

    const overlay = parentDocument.getElementById(
      "fim-all-tables-fullscreen"
    );

    if (overlay) {{
      overlay.remove();
    }}

    parentDocument.body.classList.remove(
      "fim-fullscreen-open"
    );

    parentDocument.removeEventListener(
      "keydown",
      escapeHandler
    );
  }}

  function escapeHandler(event) {{
    if (event.key === "Escape") {{
      closeOverlay();
    }}
  }}

  function calculateZoom(
    parentDocument,
    overlay
  ) {{
    const scrollArea = overlay.querySelector(
      ".fim-fs-scroll"
    );
    const stage = overlay.querySelector(
      ".fim-fs-stage"
    );
    const tablesContainer = overlay.querySelector(
      ".fim-fs-tables"
    );

    const tables = Array.from(
      overlay.querySelectorAll(
        ".fim-table"
      )
    );

    if (
      !scrollArea
      || !stage
      || !tablesContainer
      || !tables.length
    ) {{
      return;
    }}

    // Réinitialisation avant mesure.
    stage.style.zoom = "1";
    stage.style.width = "auto";

    const largestTableWidth = Math.max.apply(
      null,
      tables.map(function (table) {{
        return Math.max(
          table.scrollWidth,
          table.getBoundingClientRect().width
        );
      }})
    );

    const availableWidth = Math.max(
      scrollArea.clientWidth - 24,
      320
    );

    let scale = availableWidth / largestTableWidth;

    // Ne jamais agrandir au-delà de 100 %.
    scale = Math.min(scale, 1);

    // Limite basse pour conserver un minimum de lisibilité.
    scale = Math.max(scale, 0.38);

    /*
     * Chromium, utilisé par Streamlit, gère CSS zoom.
     * Contrairement à transform: scale(), zoom recalcule également
     * la hauteur du contenu et permet un scroll vertical correct.
     */
    stage.style.zoom = String(scale);

    /*
     * La largeur logique est compensée afin que la largeur visuelle
     * reste égale à celle du viewport après dézoom.
     */
    stage.style.width = (
      100 / scale
    ).toFixed(3) + "%";

    const zoomLabel = overlay.querySelector(
      "#fim-fs-zoom-label"
    );

    if (zoomLabel) {{
      zoomLabel.textContent =
        Math.round(scale * 100) + "%";
    }}
  }}

  openButton.addEventListener(
    "click",
    function () {{
      const parentDocument = getParentDocument();
      const parentWindow = getParentWindow();

      installOverlayStyles(
        parentDocument
      );

      const previousOverlay =
        parentDocument.getElementById(
          "fim-all-tables-fullscreen"
        );

      if (previousOverlay) {{
        previousOverlay.remove();
      }}

      const overlay =
        parentDocument.createElement("div");

      overlay.id =
        "fim-all-tables-fullscreen";

      overlay.innerHTML = `
        <div class="fim-fs-toolbar">
          <div class="fim-fs-toolbar-copy">
            <div class="fim-fs-title">
              Fixed Income Monitoring
            </div>

            <div class="fim-fs-subtitle">
              ${{TABLE_COUNT}} category table(s)
              · automatic fit:
              <span id="fim-fs-zoom-label">—</span>
              · vertical scrolling enabled
            </div>
          </div>

          <div class="fim-fs-actions">
            <button
              type="button"
              class="fim-fs-action"
              id="fim-fs-fit"
              title="Recalculate automatic zoom"
            >
              Fit width
            </button>

            <button
              type="button"
              class="fim-fs-action fim-fs-close"
              id="fim-fs-close"
              title="Exit full screen"
              aria-label="Exit full screen"
            >
              ×
            </button>
          </div>
        </div>

        <div class="fim-fs-scroll">
          <div class="fim-fs-stage">
            <div class="fim-fs-tables">
              ${{TABLES_HTML}}
            </div>
          </div>
        </div>
      `;

      parentDocument.body.appendChild(
        overlay
      );

      parentDocument.body.classList.add(
        "fim-fullscreen-open"
      );

      const closeButton =
        overlay.querySelector(
          "#fim-fs-close"
        );

      const fitButton =
        overlay.querySelector(
          "#fim-fs-fit"
        );

      const scrollArea =
        overlay.querySelector(
          ".fim-fs-scroll"
        );

      closeButton.addEventListener(
        "click",
        closeOverlay
      );

      fitButton.addEventListener(
        "click",
        function () {{
          calculateZoom(
            parentDocument,
            overlay
          );
        }}
      );

      parentDocument.addEventListener(
        "keydown",
        escapeHandler
      );

      /*
       * Deux requestAnimationFrame sont utilisés pour laisser le navigateur
       * calculer les largeurs réelles des tableaux avant le dézoom.
       */
      parentWindow.requestAnimationFrame(
        function () {{
          parentWindow.requestAnimationFrame(
            function () {{
              calculateZoom(
                parentDocument,
                overlay
              );

              if (scrollArea) {{
                scrollArea.scrollTo({{
                  top: 0,
                  left: 0,
                  behavior: "auto",
                }});
              }}
            }}
          );
        }}
      );

      const resizeHandler = function () {{
        if (
          !parentDocument.getElementById(
            "fim-all-tables-fullscreen"
          )
        ) {{
          parentWindow.removeEventListener(
            "resize",
            resizeHandler
          );
          return;
        }}

        calculateZoom(
          parentDocument,
          overlay
        );
      }};

      parentWindow.addEventListener(
        "resize",
        resizeHandler
      );
    }}
  );
}})();
</script>
</body>
</html>"""

    components.html(
        component_html,
        height=54,
        scrolling=False,
    )

def _render_cached_snapshot_if_available(
    *,
    selected_view: str,
    snapshot: dict[str, Any] | None = None,
) -> bool:
    """
    Affiche le snapshot local de la vue demandée.

    Aucun scan réseau ou Excel ne doit être fait avant cet appel.
    """
    if st.session_state.get(
        "_fim_force_full_load",
        False,
    ):
        return False

    if snapshot is None:
        snapshot = _read_local_snapshot(
            selected_view
        )

    if snapshot is None:
        return False

    funds = snapshot["funds"]

    available_files = [
        (
            str(label),
            str(path),
        )
        for label, path in snapshot[
            "available_files"
        ]
    ]

    if not available_files:
        return False

    snapshot_file = Path(
        snapshot["selected_file"]
    )

    selected_file_label = next(
        (
            label
            for label, path in available_files
            if str(path) == str(snapshot_file)
        ),
        None,
    )

    # Initialiser les widgets depuis le snapshot uniquement lors du premier
    # affichage. Une sélection déjà présente dans la session doit être conservée.
    if (
        "fim_selected_file_label" not in st.session_state
        and selected_file_label is not None
    ):
        st.session_state[
            "fim_selected_file_label"
        ] = selected_file_label

    if "fim_search" not in st.session_state:
        st.session_state["fim_search"] = str(
            snapshot.get(
                "search_text",
                "",
            )
        )

    _render_sidebar_controls(
        funds=funds,
        available_files=available_files,
        data_directory=Path(
            available_files[0][1]
        ).parent,
    )

    created_at = snapshot.get(
        "created_at_utc",
        "",
    )

    try:
        created_text = pd.Timestamp(
            created_at
        ).strftime("%d/%m/%Y %H:%M:%S")
    except Exception:
        created_text = "—"

    st.caption(
        "Local cache used — "
        f"created on {created_text}. "
        "Click Apply or Refresh data to check network sources."
    )

    period_definitions = _period_definitions(
        snapshot["period_labels"]
    )

    _render_strategy_tables(
        display_data=snapshot["display_data"],
        period_definitions=period_definitions,
        morningstar_columns=list(
            snapshot["morningstar_columns"]
        ),
        excess_view=(
            selected_view == "Excess Return"
        ),
    )

    return True


def _fixed_income_excel_bytes(
    absolute_data: pd.DataFrame,
    excess_data: pd.DataFrame,
    *,
    performance_date: pd.Timestamp | date | None = None,
    morningstar_date: pd.Timestamp | date | None = None,
) -> bytes:
    """Populate the dedicated export template without rebuilding its layout."""
    template_path = Path(
        os.environ.get(
            "FIXED_INCOME_EXPORT_TEMPLATE_FILE",
            r"P:\IDT\FIXED INCOME PLATFORM\ECHANGES\DASHBOARD\data\Fixed Income Monitoring\ExportExcel.xlsx",
        )
    ).resolve()

    if not template_path.is_file():
        raise FileNotFoundError(
            f"Fixed Income export template not found: {template_path}"
        )

    workbook = openpyxl.load_workbook(
        template_path,
        keep_vba=False,
    )

    export_columns = {
        "Fund": 2,
        "ISIN": 1,
        "Δ 1W": 3,
        "Net | YTD": 5,
        "Net | 1Y": 6,
        "Net | 3Y ann.": 7,
        "Net | 5Y ann.": 8,
        "Gross | YTD": 10,
        "Gross | 1Y": 11,
        "Gross | 3Y ann.": 12,
        "Gross | 5Y ann.": 13,
        "Morningstar Rating": 15,
        "Rank% YTD": 17,
        "Qtl YTD": 18,
        "Rank% 1Y": 20,
        "Qtl 1Y": 21,
        "Rank% 3Y": 23,
        "Qtl 3Y": 24,
        "Rank% 5Y": 26,
        "Qtl 5Y": 27,
        "Sustainable Rating": 29,
    }

    for sheet_name, dataframe in (
        ("Dashboard - Absolute Return", absolute_data),
        ("Dashboard - Excess Return", excess_data),
    ):
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Missing worksheet in export template: {sheet_name}"
            )

        worksheet = workbook[sheet_name]
        export_data = (
            dataframe.copy()
            if isinstance(dataframe, pd.DataFrame)
            else pd.DataFrame()
        )

        worksheet["C1"] = (
            pd.Timestamp(performance_date).to_pydatetime()
            if performance_date is not None
            else None
        )
        worksheet["C2"] = (
            pd.Timestamp(morningstar_date).to_pydatetime()
            if morningstar_date is not None
            else None
        )

        # Clear format des cellules C1 et C2, puis conserver uniquement
        # la valeur de date et une police blanche afin de rendre le contenu
        # invisible dans l'export Excel.
        for date_cell in (worksheet["C1"], worksheet["C2"]):
            date_value = date_cell.value
            date_cell._style = openpyxl.styles.cell_style.StyleArray()
            date_cell.value = date_value
            date_cell.font = openpyxl.styles.Font(
                name="Calibri",
                size=11,
                color="FFFFFFFF",
                bold=False,
                italic=False,
                underline=None,
                strike=False,
            )

        data_start_row = 10

        # Les lignes d'export sont déterminées exclusivement par les lignes
        # du template qui contiennent une donnée en colonne A. Les cellules
        # sont ensuite alimentées directement avec les valeurs brutes afin
        # de laisser le template appliquer ses propres mises en forme.
        template_data_rows = [
            row_index
            for row_index in range(
                data_start_row,
                worksheet.max_row + 1,
            )
            if _clean_text(
                worksheet.cell(
                    row=row_index,
                    column=1,
                ).value
            )
        ]

        for row_index in template_data_rows:
            for column_index in export_columns.values():
                cell = worksheet.cell(
                    row=row_index,
                    column=column_index,
                )
                if isinstance(
                    cell,
                    openpyxl.cell.cell.MergedCell,
                ):
                    continue
                cell.value = None

        for row_index, (_, source_row) in zip(
            template_data_rows,
            export_data.iterrows(),
        ):
            for source_column, target_column in export_columns.items():
                if source_column not in export_data.columns:
                    continue

                cell = worksheet.cell(
                    row=row_index,
                    column=target_column,
                )
                if isinstance(
                    cell,
                    openpyxl.cell.cell.MergedCell,
                ):
                    continue

                value = source_row[source_column]
                try:
                    is_missing = bool(pd.isna(value))
                except (TypeError, ValueError):
                    is_missing = False

                if (
                    not is_missing
                    and (
                        source_column.startswith("Rank%")
                        or source_column.startswith("Qtl")
                    )
                ):
                    try:
                        value = float(
                            re.sub(
                                r"[^0-9+\-.]",
                                "",
                                str(value).strip().replace(",", "."),
                            )
                        )
                    except (TypeError, ValueError):
                        value = None

                # Les rangs et quartiles Morningstar sont écrits comme des
                # nombres Excel. Les autres valeurs restent collées brutes
                # afin de préserver la mise en forme du template.
                cell.value = None if is_missing else value

    buffer = io.BytesIO()
    workbook.save(buffer)
    buffer.seek(0)
    return buffer.getvalue()


def _render_strategy_tables(
    display_data: pd.DataFrame,
    period_definitions: Sequence[PeriodDefinition],
    morningstar_columns: Sequence[str],
    *,
    excess_view: bool,
) -> None:
    if display_data.empty:
        st.info("No fund matches the selected filters.")
        return

    other_view = (
        "Absolute Return"
        if excess_view
        else "Excess Return"
    )
    other_snapshot = _read_local_snapshot(other_view)
    other_data = (
        other_snapshot.get("display_data")
        if isinstance(other_snapshot, dict)
        else pd.DataFrame()
    )

    if not isinstance(other_data, pd.DataFrame):
        other_data = pd.DataFrame()

    absolute_data = (
        other_data
        if excess_view
        else display_data
    )
    excess_data = (
        display_data
        if excess_view
        else other_data
    )

    st.markdown(
        """
<style>
.st-key-fim_export_excel_action {
  display: flex !important;
  justify-content: flex-end !important;
  margin: 0.15rem 0 0.55rem !important;
}
.st-key-fim_export_excel_action .stDownloadButton > button {
  width: auto !important;
  min-height: 36px !important;
  padding: 0.42rem 0.78rem !important;
  border: 1px solid rgba(56,194,255,0.48) !important;
  border-radius: 10px !important;
  background: rgba(0,160,227,0.10) !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  box-shadow: 0 6px 16px rgba(0,0,0,0.18) !important;
  font-size: 0.72rem !important;
  font-weight: 800 !important;
}
.st-key-fim_export_excel_action .stDownloadButton > button:hover {
  border-color: #61D5F8 !important;
  background: rgba(0,160,227,0.20) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  transform: translateY(-1px);
}
</style>
""",
        unsafe_allow_html=True,
    )

    with st.container(key="fim_export_excel_action"):
        st.download_button(
            "⇩ Excel",
            data=_fixed_income_excel_bytes(
                absolute_data,
                excess_data,
                performance_date=(
                    display_data["Actual date"].iloc[0]
                    if (
                        "Actual date" in display_data.columns
                        and not display_data.empty
                    )
                    else None
                ),
                morningstar_date=(
                    datetime.fromtimestamp(
                        _file_mtime(MONITORING_FILE)
                    ).date()
                    if _file_mtime(MONITORING_FILE) > 0
                    else None
                ),
            ),
            file_name=(
                "fixed_income_monitoring_"
                f"{_clean_text(display_data['Actual date'].iloc[0]) if 'Actual date' in display_data.columns and not display_data.empty else 'latest'}"
                ".xlsx"
            ),
            mime=(
                "application/vnd.openxmlformats-officedocument."
                "spreadsheetml.sheet"
            ),
            key="fim_download_excel",
            use_container_width=False,
        )

    table_header = _build_table_header(
        period_definitions,
        morningstar_columns,
        excess_view=excess_view,
    )

    rendered_strategy_cards: list[str] = []

    for strategy, strategy_data in display_data.groupby(
        "Strategy",
        sort=False,
    ):
        strategy_name = _clean_text(strategy) or "Global"

        color_start, color_end = STRATEGY_COLORS.get(
            strategy_name,
            ("#334155", "#475569"),
        )

        strategy_style = (
            f"border-color:{color_end}88;"
            f"--fim-category-start:{color_start};"
            f"--fim-category-end:{color_end};"
        )

        strategy_header_style = (
            "background:"
            f"linear-gradient(90deg,{color_start},{color_end})"
            " !important;"
        )

        strategy_parts = [
            (
                f'<div class="fim-strategy-card" '
                f'style="{strategy_style}">'
            ),
            (
                '<div class="fim-strategy-header" '
                f'style="{strategy_header_style}">'
                f"{html.escape(strategy_name)}"
                "</div>"
            ),
        ]

        for sub_strategy, subgroup in strategy_data.groupby(
            "SubStrategy",
            sort=False,
        ):
            region_name = (
                _clean_text(sub_strategy)
                or "Global"
            )

            region_key = _normalize_key(region_name)

            if region_key == "global":
                region_class = "fim-region-global"
            elif region_key == "euro":
                region_class = "fim-region-euro"
            else:
                region_class = "fim-region-other"

            strategy_parts.append(
                f'<div class="fim-substrategy-header '
                f'{region_class}">'
                '<span class="fim-region-dot"></span>'
                f"{html.escape(region_name)}"
                "</div>"
            )

            rows_html = "".join(
                _build_fund_row(
                    row,
                    period_definitions,
                    morningstar_columns,
                )
                for _, row in subgroup.iterrows()
            )

            strategy_parts.append(
                f"""
<div class="fim-table-scroll">
  <table class="fim-table">
    <thead>
      {table_header}
    </thead>
    <tbody>
      {rows_html}
    </tbody>
  </table>
</div>
"""
            )

        strategy_parts.append("</div>")

        rendered_strategy_cards.append(
            "".join(strategy_parts)
        )

    all_tables_html = "".join(
        rendered_strategy_cards
    )

    # Le composant reçoit directement tout le HTML des tableaux.
    _render_all_tables_fullscreen_button(
        all_tables_html,
        table_count=len(rendered_strategy_cards),
    )

    st.markdown(
        "<div style='height:0.35rem;'></div>",
        unsafe_allow_html=True,
    )

    # Affichage normal des tableaux dans la page.
    for strategy_card_html in rendered_strategy_cards:
        st.markdown(
            strategy_card_html,
            unsafe_allow_html=True,
        )

# =============================================================================
# UI HELPERS
# =============================================================================

def _set_fixed_income_view(view_name: str) -> None:
    """
    Callback exécuté avant le rerun Streamlit.

    Il change uniquement la vue active, sans navigation dans l'URL
    ni rechargement complet du navigateur.
    """
    st.session_state["fim_view"] = view_name

def _view_selector() -> str:
    """
    Sélecteur Absolute / Excess utilisant des boutons Streamlit natifs,
    avec le design de l'ancien composant HTML.
    """
    options = [
        "Absolute Return",
        "Excess Return",
    ]

    current_view = st.session_state.get(
        "fim_view",
        "Absolute Return",
    )

    if current_view not in options:
        current_view = "Absolute Return"
        st.session_state["fim_view"] = current_view

    # La clé du conteneur produit la classe CSS :
    # .st-key-fim_view_switch
    with st.container(key="fim_view_switch"):
        absolute_column, excess_column = st.columns(
            2,
            gap="small",
        )

        with absolute_column:
            with st.container(
                key="fim_view_absolute_box"
            ):
                st.button(
                    "Absolute Return",
                    key="fim_view_absolute_button",
                    type=(
                        "primary"
                        if current_view == "Absolute Return"
                        else "secondary"
                    ),
                    use_container_width=True,
                    on_click=_set_fixed_income_view,
                    args=("Absolute Return",),
                )

        with excess_column:
            with st.container(
                key="fim_view_excess_box"
            ):
                st.button(
                    "Excess Return",
                    key="fim_view_excess_button",
                    type=(
                        "primary"
                        if current_view == "Excess Return"
                        else "secondary"
                    ),
                    use_container_width=True,
                    on_click=_set_fixed_income_view,
                    args=("Excess Return",),
                )

    return current_view

def _get_query_param(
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


def _selected_strategies_from_query(
    strategy_options: list[str],
) -> list[str]:
    raw_value = _get_query_param(
        "fim_strategies",
        "",
    )

    if not raw_value:
        return strategy_options

    selected = [
        value
        for value in raw_value.split("|||")
        if value in strategy_options
    ]

    return selected if selected else strategy_options


def _build_strategy_filter_html(
    strategy_options: list[str],
    selected_strategies: list[str],
) -> str:
    options_html = ""

    for strategy in strategy_options:
        checked = (
            "checked"
            if strategy in selected_strategies
            else ""
        )

        options_html += f"""
<label class="fim-filter-item">
  <span class="fim-filter-check-wrap">
    <input
      type="checkbox"
      value="{html.escape(strategy, quote=True)}"
      {checked}
    >
    <span class="fim-filter-check"></span>
  </span>
  <span class="fim-filter-label">{html.escape(strategy)}</span>
</label>
"""

    selected_count = len(selected_strategies)
    total_count = len(strategy_options)

    summary = (
        "All strategies"
        if selected_count == total_count
        else f"{selected_count} strategies"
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

.fim-filter-shell {{
  width: 100%;
  padding: 2px 3px 8px;
}}

.fim-filter-actions {{
  display: flex;
  gap: 7px;
  margin-bottom: 8px;
}}

.fim-filter-button {{
  flex: 1;
  min-height: 34px;
  border: 1px solid rgba(0,160,227,0.42);
  border-radius: 9px;
  background: rgba(0,160,227,0.12);
  color: #F4FAFF;
  font-size: 11px;
  font-weight: 800;
  cursor: pointer;
}}

.fim-filter-button-primary {{
  background: linear-gradient(135deg, #00A0E3, #004F9F);
}}

.fim-filter-dropdown {{
  position: relative;
}}

.fim-filter-trigger {{
  width: 100%;
  min-height: 44px;
  padding: 0 12px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  border: 1px solid rgba(0,160,227,0.38);
  border-radius: 11px;
  background: rgba(14,20,34,0.97);
  color: #F4FAFF;
  cursor: pointer;
}}

.fim-filter-panel {{
  display: none;
  margin-top: 5px;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.28);
  border-radius: 11px;
  background: rgba(8,13,24,0.99);
}}

.fim-filter-dropdown.open .fim-filter-panel {{
  display: block;
}}

.fim-filter-list {{
  max-height: 310px;
  padding: 5px 0;
  overflow-y: auto;
}}

.fim-filter-item {{
  display: flex;
  align-items: center;
  gap: 9px;
  padding: 7px 11px;
  cursor: pointer;
}}

.fim-filter-item:hover {{
  background: rgba(0,160,227,0.10);
}}

.fim-filter-check-wrap {{
  position: relative;
  width: 16px;
  height: 16px;
  flex: 0 0 auto;
}}

.fim-filter-check-wrap input {{
  position: absolute;
  opacity: 0;
}}

.fim-filter-check {{
  position: absolute;
  inset: 0;
  border: 1.5px solid rgba(0,160,227,0.62);
  border-radius: 4px;
}}

.fim-filter-check-wrap input:checked + .fim-filter-check {{
  background: #00A0E3;
  border-color: #00A0E3;
}}

.fim-filter-check-wrap input:checked + .fim-filter-check::after {{
  content: "";
  position: absolute;
  left: 4px;
  top: 1px;
  width: 5px;
  height: 9px;
  border: 2px solid #FFFFFF;
  border-top: 0;
  border-left: 0;
  transform: rotate(45deg);
}}

.fim-filter-label {{
  color: rgba(244,250,255,0.88);
  font-size: 11px;
}}
</style>
</head>
<body>
<div class="fim-filter-shell">
  <div class="fim-filter-actions">
    <button
      id="apply-button"
      class="fim-filter-button fim-filter-button-primary"
      type="button"
    >
      Apply strategies
    </button>

    <button
      id="all-button"
      class="fim-filter-button"
      type="button"
    >
      Select all
    </button>
  </div>

  <div
    class="fim-filter-dropdown"
    id="strategy-dropdown"
  >
    <button
      class="fim-filter-trigger"
      id="strategy-trigger"
      type="button"
    >
      <span id="strategy-summary">{html.escape(summary)}</span>
      <span>⌄</span>
    </button>

    <div class="fim-filter-panel">
      <div class="fim-filter-list">
        {options_html}
      </div>
    </div>
  </div>
</div>

<script>
(function () {{
  const dropdown = document.getElementById("strategy-dropdown");
  const trigger = document.getElementById("strategy-trigger");
  const summary = document.getElementById("strategy-summary");
  const checkboxes = Array.from(
    document.querySelectorAll('input[type="checkbox"]')
  );

  function selectedValues() {{
    return checkboxes
      .filter(function (item) {{
        return item.checked;
      }})
      .map(function (item) {{
        return item.value;
      }});
  }}

  function refreshSummary() {{
    const selected = selectedValues();

    summary.textContent =
      selected.length === checkboxes.length
        ? "All strategies"
        : selected.length + " strategies";
  }}

  function applyFilter() {{
    try {{
      const url = new URL(window.parent.location.href);
      url.searchParams.set(
        "fim_strategies",
        selectedValues().join("|||")
      );

      window.parent.history.replaceState(
        null,
        "",
        url.toString()
      );

      const link = window.parent.document.createElement("a");
      link.href = url.toString();
      link.style.display = "none";

      window.parent.document.body.appendChild(link);
      link.click();
      link.remove();
    }} catch (error) {{
      console.warn(error);
    }}
  }}

  trigger.addEventListener("click", function () {{
    dropdown.classList.toggle("open");
  }});

  checkboxes.forEach(function (item) {{
    item.addEventListener("change", refreshSummary);
  }});

  document
    .getElementById("all-button")
    .addEventListener("click", function () {{
      checkboxes.forEach(function (item) {{
        item.checked = true;
      }});

      refreshSummary();
    }});

  document
    .getElementById("apply-button")
    .addEventListener("click", applyFilter);

  refreshSummary();
}})();
</script>
</body>
</html>"""


def _render_html_strategy_filter(
    strategy_options: list[str],
    selected_strategies: list[str],
) -> None:
    components.html(
        _build_strategy_filter_html(
            strategy_options,
            selected_strategies,
        ),
        height=min(
            560,
            130 + 31 * len(strategy_options),
        ),
        scrolling=True,
    )

def _clear_fixed_income_monitoring_cache() -> None:
    """
    Vide le cache mémoire Streamlit et le cache SQLite persistant.
    """
    cached_functions = [
        find_fixed_income_files,
        load_monitoring_sheet,
        load_all_monitoring_views,
        load_fixed_income_performance_file,
        build_file_performance_results,
        build_display_dataframe,
    ]

    for function in cached_functions:
        clear_method = getattr(
            function,
            "clear",
            None,
        )

        if callable(clear_method):
            clear_method()

    _clear_persistent_fixed_income_cache()

def _request_fixed_income_full_reload() -> None:
    """
    Force le prochain run à ignorer le snapshot local.
    """
    st.session_state["_fim_force_full_load"] = True

def _request_fixed_income_refresh() -> None:
    """
    Vide immédiatement le cache du jour avant le rerun Streamlit.

    Le callback est exécuté avant le nouveau run. Le chargement suivant
    repart donc réellement comme le premier chargement de la journée.

    La date sélectionnée dans fim_selected_file_label est volontairement
    conservée.
    """
    _clear_fixed_income_monitoring_cache()

    st.session_state["_fim_force_full_load"] = True
    st.session_state["_fim_refresh_requested"] = True

    st.session_state.pop(
        "fim_last_performance_file",
        None,
    )
    st.session_state.pop(
        "fim_last_rendered_view",
        None,
    )

def _render_sidebar_controls(
    funds: pd.DataFrame,
    available_files: list[tuple[str, str]],
    data_directory: Path,
) -> tuple[Path, list[str], str, bool, bool]:
    strategy_values = (
        funds["Strategy"]
        .dropna()
        .astype(str)
        .drop_duplicates()
        .tolist()
    )

    strategy_options = [
        strategy
        for strategy in STRATEGY_ORDER
        if strategy in strategy_values
    ]

    strategy_options.extend(
        strategy
        for strategy in strategy_values
        if strategy not in strategy_options
    )

    if not available_files:
        raise ValueError(
            "No FixedIncome file is available."
        )

    file_labels = [
        label
        for label, _ in available_files
    ]

    file_path_by_label = {
        label: Path(path)
        for label, path in available_files
    }

    current_file_label = st.session_state.get(
        "fim_selected_file_label",
        file_labels[0],
    )

    if current_file_label not in file_path_by_label:
        current_file_label = file_labels[0]

        # La valeur d'un widget existant doit aussi être corrigée
        # directement dans session_state.
        st.session_state[
            "fim_selected_file_label"
        ] = current_file_label

    selected_strategies = (
        _selected_strategies_from_query(
            strategy_options
        )
    )

    with st.sidebar:
        st.divider()
        st.subheader("Fixed Income Monitoring")
        st.caption(
            f"Data folder: {data_directory}"
        )

        selected_file_label = st.selectbox(
            "Performance date",
            options=file_labels,
            index=file_labels.index(
                current_file_label
            ),
            key="fim_selected_file_label",
        )

        search_text = st.text_input(
            "Search fund / ISIN",
            placeholder="Fund name or ISIN",
            key="fim_search",
        )

        st.markdown("**Strategies**")

        _render_html_strategy_filter(
            strategy_options,
            selected_strategies,
        )

        calculate = st.button(
            "Apply",
            type="primary",
            use_container_width=True,
            key="fim_calculate",
            on_click=_request_fixed_income_full_reload,
        )

        refresh_data = st.button(
            "Refresh data",
            type="secondary",
            use_container_width=True,
            key="fim_refresh_data",
            help=(
                "Supprime le cache Fixed Income du jour, "
                "vérifie le réseau et reconstruit "
                "Absolute Return et Excess Return."
            ),
            on_click=_request_fixed_income_refresh,
        )

    # Important : ce return est dans la fonction, mais hors du with st.sidebar.
    return (
        file_path_by_label[selected_file_label],
        selected_strategies,
        search_text.strip(),
        calculate,
        refresh_data,
    )


def _loader_markup(
    progress: int,
    title: str,
    detail: str,
    *,
    state: str = "running",
) -> str:
    """
    Génère un loader HTML compact.

    Le HTML n'est volontairement pas indenté pour empêcher Markdown
    de l'interpréter comme un bloc de code.
    """
    safe_progress = max(
        0,
        min(int(progress), 100),
    )

    safe_title = html.escape(
        str(title),
        quote=True,
    )
    safe_detail = html.escape(
        str(detail),
        quote=True,
    )

    if state == "success":
        state_class = "fim-loader-success"
        symbol = "✓"
    elif state == "error":
        state_class = "fim-loader-error"
        symbol = "!"
    else:
        state_class = "fim-loader-running"
        symbol = ""

    loader_css = f"""
<style>
.fim-loader-overlay {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  padding: 1rem !important;
  background:
    radial-gradient(
      circle at 50% 36%,
      rgba(0,160,227,0.10),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      #0B1220 0%,
      #111B2D 100%
    ) !important;
}}

.fim-loader-shell {{
  position: relative;
  width: min(92vw, 560px);
  margin: 0;
  padding: 1.05rem 1.15rem;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.28);
  border-radius: 20px;
  background:
    radial-gradient(
      circle at 12% 0%,
      rgba(0,160,227,0.14),
      transparent 28%
    ),
    linear-gradient(
      180deg,
      rgba(13,21,35,0.98),
      rgba(8,14,26,0.96)
    );
  box-shadow:
    0 18px 48px rgba(0,0,0,0.30),
    0 0 22px rgba(0,160,227,0.06),
    inset 0 1px 0 rgba(255,255,255,0.05);
}}

.fim-loader-header {{
  display: flex;
  align-items: center;
  gap: 0.85rem;
}}

.fim-loader-icon {{
  width: 36px;
  height: 36px;
  display: flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 auto;
  color: transparent;
  border: 3px solid rgba(255,255,255,0.10);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;
  font-size: 18px;
  font-weight: 900;
  animation: fimLoaderSpin 0.82s linear infinite;
}}

.fim-loader-success .fim-loader-icon {{
  color: #8AF0B8;
  border: 1px solid rgba(51,196,129,0.38);
  background: rgba(51,196,129,0.14);
  animation: none;
}}

.fim-loader-error {{
  border-color: rgba(255,107,107,0.38);
}}

.fim-loader-error .fim-loader-icon {{
  color: #FFB2B2;
  border: 1px solid rgba(255,107,107,0.38);
  background: rgba(255,107,107,0.14);
  animation: none;
}}

.fim-loader-copy {{
  min-width: 0;
  flex: 1;
}}

.fim-loader-title {{
  color: #F4FAFF;
  font-size: 0.94rem;
  font-weight: 850;
  line-height: 1.25;
}}

.fim-loader-detail {{
  margin-top: 0.2rem;
  overflow: hidden;
  color: rgba(244,250,255,0.58);
  font-size: 0.75rem;
  line-height: 1.35;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.fim-loader-percent {{
  flex: 0 0 auto;
  color: #9BE4FF;
  font-size: 0.83rem;
  font-weight: 900;
}}

.fim-loader-track {{
  height: 6px;
  margin-top: 0.9rem;
  overflow: hidden;
  border-radius: 999px;
  background: rgba(255,255,255,0.08);
}}

.fim-loader-value {{
  width: {safe_progress}%;
  height: 100%;
  border-radius: 999px;
  background:
    linear-gradient(
      90deg,
      #004F9F,
      #00A0E3,
      #39B2B6
    );
  box-shadow: 0 0 14px rgba(0,160,227,0.28);
  transition: width 0.24s ease;
}}

.fim-loader-success .fim-loader-value {{
  background:
    linear-gradient(
      90deg,
      #34710C,
      #33C481,
      #97BF0D
    );
}}

.fim-loader-error .fim-loader-value {{
  background:
    linear-gradient(
      90deg,
      #8B273A,
      #FF6B6B
    );
}}

@keyframes fimLoaderSpin {{
  from {{
    transform: rotate(0deg);
  }}
  to {{
    transform: rotate(360deg);
  }}
}}
</style>
"""

    # Une seule chaîne compacte, sans indentation ni ligne vide.
    loader_html = "".join(
        [
            '<div class="fim-loader-overlay">',
            f'<div class="fim-loader-shell {state_class}">',
            '<div class="fim-loader-header">',
            f'<div class="fim-loader-icon">{symbol}</div>',
            '<div class="fim-loader-copy">',
            f'<div class="fim-loader-title">{safe_title}</div>',
            f'<div class="fim-loader-detail">{safe_detail}</div>',
            "</div>",
            f'<div class="fim-loader-percent">{safe_progress}%</div>',
            "</div>",
            '<div class="fim-loader-track">',
            '<div class="fim-loader-value"></div>',
            "</div>",
            "</div>",
            "</div>",
        ]
    )

    return loader_css.strip() + loader_html


def _update_loader(
    placeholder: Any | None,
    progress: int,
    title: str,
    detail: str,
    *,
    state: str = "running",
) -> None:
    if placeholder is None:
        return

    placeholder.markdown(
        _loader_markup(
            progress,
            title,
            detail,
            state=state,
        ),
        unsafe_allow_html=True,
    )

def _update_loader_if_enabled(
    placeholder: Any | None,
    enabled: bool,
    progress: int,
    title: str,
    detail: str,
    *,
    state: str = "running",
) -> None:
    if not enabled or placeholder is None:
        return

    _update_loader(
        placeholder,
        progress,
        title,
        detail,
        state=state,
    )

# =============================================================================
# PUBLIC RENDERER
# =============================================================================
def _replace_blank_values_with_na(
    series: pd.Series,
) -> pd.Series:
    """
    Convertit les chaînes vides et marqueurs visuels en valeurs manquantes.
    """
    if series.dtype != object and not pd.api.types.is_string_dtype(series):
        return series

    normalized = series.astype("string").str.strip()

    return series.mask(
        normalized.isin(
            {
                "",
                "—",
                "nan",
                "None",
                "<NA>",
            }
        )
    )

def _merge_fund_universes(
    absolute_funds: pd.DataFrame,
    excess_funds: pd.DataFrame,
) -> pd.DataFrame:
    """
    Construit un univers de fonds correspondant à l'union des deux feuilles.

    Priorité :
    1. données de la feuille Excess Return ;
    2. fallback vers Absolute Return pour la stratégie,
       la région et les données Morningstar manquantes.
    """
    if absolute_funds is None or absolute_funds.empty:
        return excess_funds.copy()

    if excess_funds is None or excess_funds.empty:
        return absolute_funds.copy()

    absolute = absolute_funds.copy()
    excess = excess_funds.copy()

    for frame in (absolute, excess):
        frame["ISIN"] = (
            frame["ISIN"]
            .astype(str)
            .str.strip()
            .str.upper()
        )

    absolute_by_isin = (
        absolute
        .drop_duplicates(subset=["ISIN"], keep="first")
        .set_index("ISIN")
    )

    excess_by_isin = (
        excess
        .drop_duplicates(subset=["ISIN"], keep="first")
        .set_index("ISIN")
    )

    merged = excess_by_isin.combine_first(
        absolute_by_isin
    )

    for column in set(excess.columns).intersection(
        absolute.columns
    ):
        if column == "ISIN":
            continue

        excess_values = _replace_blank_values_with_na(
            excess_by_isin[column]
        )

        absolute_values = _replace_blank_values_with_na(
            absolute_by_isin[column]
        )

        merged[column] = excess_values.combine_first(
            absolute_values
        )

    merged = merged.reset_index()

    strategy_rank = {
        strategy: index
        for index, strategy in enumerate(STRATEGY_ORDER)
    }

    merged["_strategy_order"] = (
        merged["Strategy"]
        .map(strategy_rank)
        .fillna(999)
    )

    merged = (
        merged
        .sort_values(
            [
                "_strategy_order",
                "Strategy",
                "SubStrategy",
                "FundName",
            ],
            kind="stable",
        )
        .drop(columns="_strategy_order")
        .reset_index(drop=True)
    )

    return merged

def _apply_view_metadata_without_reordering(
    master_funds: pd.DataFrame,
    view_funds: pd.DataFrame,
    columns: Sequence[str],
) -> pd.DataFrame:
    """
    Conserve strictement l'ordre, les catégories et les sous-catégories
    de l'univers maître Absolute Return.

    Seules les colonnes demandées sont enrichies depuis la feuille de la vue,
    avec fallback sur les données Absolute Return.
    """
    result = master_funds.copy().reset_index(drop=True)

    if result.empty:
        return result

    result["ISIN"] = (
        result["ISIN"]
        .astype("string")
        .fillna("")
        .str.replace(r"\s+", "", regex=True)
        .str.upper()
    )

    if view_funds is None or view_funds.empty:
        for column in columns:
            if column not in result.columns:
                result[column] = "—"
        return result

    view = view_funds.copy()

    view["ISIN"] = (
        view["ISIN"]
        .astype("string")
        .fillna("")
        .str.replace(r"\s+", "", regex=True)
        .str.upper()
    )

    view = (
        view.drop_duplicates(
            subset=["ISIN"],
            keep="first",
        )
        .set_index("ISIN")
    )

    for column in columns:
        fallback = (
            _replace_blank_values_with_na(result[column])
            if column in result.columns
            else pd.Series(
                pd.NA,
                index=result.index,
                dtype="object",
            )
        )

        if column in view.columns:
            mapped = result["ISIN"].map(view[column])
            mapped = _replace_blank_values_with_na(mapped)
            result[column] = mapped.combine_first(fallback)
        else:
            result[column] = fallback

        result[column] = result[column].fillna("—")

    # Aucun tri ici : l'ordre de master_funds est conservé.
    return result

def _filter_funds(
    funds: pd.DataFrame,
    *,
    selected_strategies: Sequence[str],
    search_text: str,
) -> pd.DataFrame:
    """
    Filtre l'univers de fonds sans modifier son ordre initial.
    """
    if funds is None or funds.empty:
        return pd.DataFrame(
            columns=(
                list(funds.columns)
                if isinstance(funds, pd.DataFrame)
                else []
            )
        )

    filtered = funds.copy().reset_index(drop=True)
    filtered["__master_order"] = np.arange(
        len(filtered)
    )

    if selected_strategies:
        filtered = filtered[
            filtered["Strategy"].isin(
                list(selected_strategies)
            )
        ].copy()
    else:
        filtered = filtered.iloc[0:0].copy()

    normalized_search = str(
        search_text or ""
    ).strip()

    if normalized_search:
        pattern = re.escape(
            normalized_search
        )

        fund_name_column = (
            "FundName"
            if "FundName" in filtered.columns
            else "Fund"
            if "Fund" in filtered.columns
            else None
        )

        masks: list[pd.Series] = []

        if fund_name_column is not None:
            masks.append(
                filtered[fund_name_column]
                .astype(str)
                .str.contains(
                    pattern,
                    case=False,
                    na=False,
                    regex=True,
                )
            )

        if "ISIN" in filtered.columns:
            masks.append(
                filtered["ISIN"]
                .astype(str)
                .str.contains(
                    pattern,
                    case=False,
                    na=False,
                    regex=True,
                )
            )

        if masks:
            combined_mask = masks[0]

            for mask in masks[1:]:
                combined_mask = (
                    combined_mask | mask
                )

            filtered = filtered[
                combined_mask
            ].copy()
        else:
            filtered = filtered.iloc[0:0].copy()

    return (
        filtered.sort_values(
            "__master_order",
            kind="stable",
        )
        .drop(
            columns=["__master_order"],
            errors="ignore",
        )
        .reset_index(drop=True)
    )


def _funds_for_monitoring_view(
    monitoring_views: dict[
        str,
        tuple[
            pd.DataFrame,
            list[str],
            list[str],
        ],
    ],
    selected_view: str,
) -> tuple[
    pd.DataFrame,
    list[str],
    list[str],
]:
    """
    Prépare l'univers de fonds d'une vue.

    Absolute Return conserve l'ordre maître des fonds.
    Excess Return reprend cet ordre et enrichit ses métadonnées.
    """
    absolute_funds, _, _ = monitoring_views[
        "Absolute Return"
    ]

    (
        view_funds,
        period_labels,
        morningstar_columns,
    ) = monitoring_views[selected_view]

    if selected_view == "Absolute Return":
        funds = (
            absolute_funds.copy()
            .reset_index(drop=True)
        )
    else:
        funds = (
            _apply_view_metadata_without_reordering(
                master_funds=absolute_funds,
                view_funds=view_funds,
                columns=morningstar_columns,
            )
        )

    return (
        funds,
        list(period_labels),
        list(morningstar_columns),
    )


def _build_and_save_all_view_snapshots(
    *,
    workbook_path: Path,
    monitoring_views: dict[
        str,
        tuple[
            pd.DataFrame,
            list[str],
            list[str],
        ],
    ],
    current_performance: pd.DataFrame,
    previous_performance: pd.DataFrame,
    selected_date: pd.Timestamp,
    current_performance_file: Path,
    previous_performance_file: Path | None,
    available_files: list[tuple[str, str]],
    selected_strategies: Sequence[str],
    search_text: str,
) -> dict[str, dict[str, Any]]:
    """
    Construit et sauvegarde simultanément les vues Absolute et Excess.
    """
    prepared_views: dict[
        str,
        dict[str, Any],
    ] = {}

    for view_name in FIXED_INCOME_VIEWS:
        (
            view_funds,
            period_labels,
            morningstar_columns,
        ) = _funds_for_monitoring_view(
            monitoring_views,
            view_name,
        )

        filtered_funds = _filter_funds(
            view_funds,
            selected_strategies=selected_strategies,
            search_text=search_text,
        )

        period_definitions = (
            _period_definitions(
                period_labels
            )
        )

        display_data = (
            _load_or_build_display_data(
                filtered_funds=filtered_funds,
                current_performance=current_performance,
                previous_performance=previous_performance,
                selected_date=selected_date,
                selected_view=view_name,
                period_definitions=period_definitions,
                morningstar_columns=morningstar_columns,
                current_performance_file=(
                    current_performance_file
                ),
                previous_performance_file=(
                    previous_performance_file
                ),
            )
        )

        _save_fixed_income_display_snapshot(
            workbook_path=workbook_path,
            selected_view=view_name,
            display_data=display_data,
            funds=view_funds,
            period_labels=period_labels,
            morningstar_columns=morningstar_columns,
            available_files=available_files,
            selected_file=current_performance_file,
            selected_strategies=selected_strategies,
            search_text=search_text,
        )

        prepared_views[view_name] = {
            "funds": view_funds,
            "display_data": display_data,
            "period_labels": period_labels,
            "period_definitions": (
                period_definitions
            ),
            "morningstar_columns": (
                morningstar_columns
            ),
        }

    return prepared_views


def render_fixed_income_monitoring_tab(
    *,
    source_path: Path | None = None,
) -> None:
    apply_fixed_income_monitoring_css()

    workbook_path = Path(
        source_path or MONITORING_FILE
    )

    force_full_load = bool(
        st.session_state.get(
            "_fim_force_full_load",
            False,
        )
    )

    # À l'ouverture du module, la vue par défaut est toujours
    # « Absolute Return », indépendamment du dernier snapshot affiché.
    if "fim_view" not in st.session_state:
        st.session_state["fim_view"] = "Absolute Return"

    selected_view = _view_selector()

    st.session_state[
        "fim_last_rendered_view"
    ] = selected_view

    _render_hero()

    # -------------------------------------------------------------------------
    # Switch instantané : lecture du snapshot local de la vue.
    # Aucun loader, réseau ou Excel.
    # -------------------------------------------------------------------------
    if not force_full_load:
        cached_snapshot = _read_local_snapshot(
            selected_view
        )

        if _render_cached_snapshot_if_available(
            selected_view=selected_view,
            snapshot=cached_snapshot,
        ):
            return

    # -------------------------------------------------------------------------
    # Chargement complet.
    # -------------------------------------------------------------------------
    startup_loader = st.empty()

    _update_loader(
        startup_loader,
        8,
        "Loading Fixed Income Monitoring",
        (
            "Checking network data, local files "
            "and monitoring sources…"
        ),
    )

    # Les flags sont consommés pour ce run.
    st.session_state.pop(
        "_fim_force_full_load",
        None,
    )
    st.session_state.pop(
        "_fim_refresh_requested",
        None,
    )

    if not workbook_path.exists():
        startup_loader.empty()
        st.error(
            "Fixed Income Monitoring file not found."
        )
        st.code(str(workbook_path))
        st.info(
            "The path can be overridden with the "
            "FIXED_INCOME_MONITORING_FILE environment variable."
        )
        return

    workbook_mtime = _file_mtime(
        workbook_path
    )

    # -------------------------------------------------------------------------
    # Résolution du dossier de données et synchronisation locale.
    # -------------------------------------------------------------------------
    try:
        (
            fixed_income_data_directory,
            copied_files,
        ) = _resolve_fixed_income_data_directory(
            progress_callback=(
                lambda progress, title, detail: _update_loader(
                    startup_loader,
                    progress,
                    title,
                    detail,
                )
            ),
        )

        if copied_files:
            clear_files_cache = getattr(
                find_fixed_income_files,
                "clear",
                None,
            )

            if callable(clear_files_cache):
                clear_files_cache()

        _update_loader(
            startup_loader,
            55,
            "Loading available performance files",
            f"Reading files from {fixed_income_data_directory}",
        )

        available_files = find_fixed_income_files(
            str(fixed_income_data_directory)
        )

    except Exception as exc:
        startup_loader.empty()
        st.error(
            "Unable to list the FixedIncome performance files."
        )
        st.exception(exc)
        return

    if not available_files:
        startup_loader.empty()
        st.warning(
            "No FixedIncome file with a date in format "
            f"DD-MM-YYYY was found in: {fixed_income_data_directory}"
        )
        return

    _update_loader(
        startup_loader,
        65,
        "Performance files ready",
        f"{len(available_files)} dated file(s) available",
    )

    if copied_files:
        st.info(
            f"{len(copied_files)} nouveau(x) fichier(s) "
            "Fixed Income copié(s) dans le dossier local."
        )

    if (
        fixed_income_data_directory
        == FIXED_INCOME_LOCAL_DATA_DIR
    ):
        st.warning(
            "Le dossier réseau Fixed Income Monitoring "
            "n'est pas accessible. "
            "Les fichiers locaux sont utilisés."
        )

    # -------------------------------------------------------------------------
    # Chargement des deux feuilles Weekly Dashboard.
    # -------------------------------------------------------------------------
    monitoring_cache_available = (
        _persistent_cache_is_available(
            "monitoring_views",
            FIXED_INCOME_CACHE_SCHEMA_VERSION,
            str(workbook_path),
            workbook_mtime,
            ABSOLUTE_RETURN_SHEET,
            EXCESS_RETURN_SHEET,
        )
    )

    _update_loader(
        startup_loader,
        72,
        (
            "Using cached monitoring data"
            if monitoring_cache_available
            else "Loading monitoring data"
        ),
        (
            "Preparing Absolute Return and Excess Return "
            "from the Weekly Dashboard…"
        ),
    )

    try:
        monitoring_views = load_all_monitoring_views(
            path_str=str(workbook_path),
            mtime=workbook_mtime,
            absolute_sheet=ABSOLUTE_RETURN_SHEET,
            excess_sheet=EXCESS_RETURN_SHEET,
        )

    except Exception as exc:
        startup_loader.empty()
        st.error(
            "Unable to load the Fixed Income Monitoring sheets."
        )
        st.exception(exc)
        return

    initial_funds, _, _ = monitoring_views[
        "Absolute Return"
    ]

    if initial_funds.empty:
        startup_loader.empty()
        st.warning(
            "No fund with a valid ISIN was detected in "
            f"'{ABSOLUTE_RETURN_SHEET}'."
        )
        return

    # -------------------------------------------------------------------------
    # Contrôles utilisateur.
    # -------------------------------------------------------------------------
    try:
        (
            selected_performance_file,
            selected_strategies,
            search_text,
            _calculate_clicked,
            _refresh_data_clicked,
        ) = _render_sidebar_controls(
            initial_funds,
            available_files,
            fixed_income_data_directory,
        )

    except Exception as exc:
        startup_loader.empty()
        st.error(
            "Unable to initialize Fixed Income controls."
        )
        st.exception(exc)
        return

    selected_performance_file = Path(
        selected_performance_file
    )

    selected_date = _parse_fixed_income_file_date(
        selected_performance_file
    )

    if selected_date is None:
        startup_loader.empty()
        st.error(
            "Unable to extract the date from the selected file: "
            f"{selected_performance_file.name}"
        )
        return

    selected_performance_mtime = _file_mtime(
        selected_performance_file
    )

    previous_performance_file = (
        _find_week_reference_file(
            available_files=available_files,
            selected_date=selected_date,
            selected_file=selected_performance_file,
        )
    )

    if previous_performance_file is not None:
        previous_performance_file = Path(
            previous_performance_file
        )

    previous_performance_mtime = (
        _file_mtime(previous_performance_file)
        if previous_performance_file is not None
        else 0.0
    )

    st.session_state[
        "fim_last_performance_file"
    ] = str(selected_performance_file)

    # -------------------------------------------------------------------------
    # Vérification des caches des fichiers de performance.
    # -------------------------------------------------------------------------
    current_performance_cached = (
        _persistent_cache_is_available(
            "performance_file",
            FIXED_INCOME_CACHE_SCHEMA_VERSION,
            str(selected_performance_file),
            selected_performance_mtime,
            FIXED_INCOME_DATA_SHEET,
        )
    )

    previous_performance_cached = (
        previous_performance_file is None
        or _persistent_cache_is_available(
            "performance_file",
            FIXED_INCOME_CACHE_SCHEMA_VERSION,
            str(previous_performance_file),
            previous_performance_mtime,
            FIXED_INCOME_DATA_SHEET,
        )
    )

    source_cache_complete = (
        current_performance_cached
        and previous_performance_cached
    )

    _update_loader(
        startup_loader,
        82,
        (
            "Using cached performance data"
            if source_cache_complete
            else "Loading performance data"
        ),
        (
            "No Excel performance file needs to be re-read"
            if source_cache_complete
            else "Reading the selected FixedIncome files…"
        ),
    )

    # -------------------------------------------------------------------------
    # Fichier courant.
    # -------------------------------------------------------------------------
    try:
        current_performance = (
            load_fixed_income_performance_file(
                str(selected_performance_file),
                selected_performance_mtime,
            )
        )

    except Exception as exc:
        startup_loader.empty()
        st.error(
            "Unable to load the selected FixedIncome file: "
            f"{selected_performance_file.name}"
        )
        st.exception(exc)
        return

    if current_performance.empty:
        startup_loader.empty()
        st.warning(
            "No valid ISIN/performance row was found in: "
            f"{selected_performance_file.name}"
        )
        return

    _update_loader(
        startup_loader,
        90,
        "Current performance loaded",
        selected_performance_file.name,
    )

    # -------------------------------------------------------------------------
    # Fichier de comparaison hebdomadaire.
    # -------------------------------------------------------------------------
    previous_performance = pd.DataFrame()

    if previous_performance_file is not None:
        try:
            previous_performance = (
                load_fixed_income_performance_file(
                    str(previous_performance_file),
                    previous_performance_mtime,
                )
            )

        except Exception as exc:
            st.warning(
                "The FixedIncome file from one business week earlier "
                "could not be loaded. The 1-week variation is unavailable."
            )

            with st.expander(
                "Weekly reference file details",
                expanded=False,
            ):
                st.exception(exc)

    weekly_reference_text = (
        f"Weekly reference: {previous_performance_file.name}"
        if previous_performance_file is not None
        else "No file found for the previous business week."
    )

    _update_loader(
        startup_loader,
        94,
        "Weekly comparison prepared",
        weekly_reference_text,
    )

    # -------------------------------------------------------------------------
    # Construction simultanée des deux vues.
    #
    # Important : tout ce bloc reste indenté de quatre espaces,
    # car il appartient à render_fixed_income_monitoring_tab().
    # -------------------------------------------------------------------------
    _update_loader(
        startup_loader,
        96,
        "Preparing both monitoring views",
        "Building Absolute Return and Excess Return caches…",
    )

    try:
        prepared_views = (
            _build_and_save_all_view_snapshots(
                workbook_path=workbook_path,
                monitoring_views=monitoring_views,
                current_performance=current_performance,
                previous_performance=previous_performance,
                selected_date=selected_date,
                current_performance_file=selected_performance_file,
                previous_performance_file=previous_performance_file,
                available_files=available_files,
                selected_strategies=selected_strategies,
                search_text=search_text,
            )
        )

    except Exception as exc:
        startup_loader.empty()
        st.error(
            "Unable to prepare the Absolute Return "
            "and Excess Return caches."
        )
        st.exception(exc)
        return

    selected_view_data = prepared_views.get(
        selected_view
    )

    if selected_view_data is None:
        startup_loader.empty()
        st.error(
            f"The prepared view '{selected_view}' is unavailable."
        )
        return

    display_data = selected_view_data[
        "display_data"
    ]

    period_definitions = selected_view_data[
        "period_definitions"
    ]

    morningstar_columns = selected_view_data[
        "morningstar_columns"
    ]

    _update_loader(
        startup_loader,
        100,
        "Fixed Income Monitoring ready",
        "Absolute Return and Excess Return are cached.",
        state="success",
    )

    time.sleep(0.20)
    startup_loader.empty()

    # -------------------------------------------------------------------------
    # Affichage de la vue sélectionnée.
    # -------------------------------------------------------------------------
    _render_strategy_tables(
        display_data,
        period_definitions,
        morningstar_columns,
        excess_view=(
            selected_view == "Excess Return"
        ),
    )




# =============================================================================
# STANDALONE EXECUTION
# =============================================================================
if __name__ == "__main__":
    render_fixed_income_monitoring_tab()

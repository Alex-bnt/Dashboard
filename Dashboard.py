# file: Dashboard.py
import datetime as dt
import getpass
import html as html_lib
import importlib.metadata as importlib_metadata
import importlib.util
import os
import re
import socket
import sqlite3
import subprocess
import sys
import time
import urllib.parse
import uuid
import webbrowser
from pathlib import Path
from typing import Callable

from packaging.requirements import Requirement
from packaging.version import InvalidVersion, Version

import pandas as pd
from openpyxl import load_workbook
import plotly.express as px
import streamlit as st

try:
    import win32com.client as win32  # type: ignore
except Exception:
    win32 = None


STREAMLIT_THEME_ARGS = [
    "--theme.base=dark",
    "--theme.primaryColor=#00A0E3",
    "--theme.backgroundColor=#0B1220",
    "--theme.secondaryBackgroundColor=#0E1422",
    "--theme.textColor=#F4FAFF",
    "--theme.font=sans serif",
]

# =============================================================================
# AUTO-LAUNCH STREAMLIT — VS Code "Run Python File"
# =============================================================================
if "--launched" not in sys.argv and os.environ.get("STREAMLIT_RUN") != "1":
    os.environ["STREAMLIT_RUN"] = "1"
    script_path = str(Path(__file__).resolve())

    subprocess.run(
        [
            sys.executable,
            "-m",
            "streamlit",
            "run",
            script_path,
            "--server.headless=true",
            *STREAMLIT_THEME_ARGS,
        ],
        cwd=str(Path(__file__).resolve().parent),
        check=False,
    )
    raise SystemExit

# =============================================================================
# COLORS / THEMES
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
    "bg": "#121A27",
    "bg2": "#1A2534",
    "panel": "rgba(10, 15, 25, 0.66)",
    "panel2": "rgba(9, 16, 30, 0.82)",
    "text": "#EEF5FF",
    "muted": "rgba(238,245,255,0.74)",
    "muted2": "rgba(238,245,255,0.56)",
    "danger": AMUNDI_COLORS["AmundiRed"],
    "success": AMUNDI_COLORS["AmundiGreen"],
    "card_border": "rgba(0, 160, 227, 0.18)",
    "card_border_strong": "rgba(0, 160, 227, 0.38)",
    "chart_secondary": AMUNDI_COLORS["AmundiDarkBlue"],
    "chart_accent": AMUNDI_COLORS["AmundiAquaGreen"],
}

TAB_THEME: dict[str, str] = {
    "primary": AMUNDI_COLORS["AmundiCyan100"],
    "primary_dark": AMUNDI_COLORS["AmundiBlue100"],
    "bg": "#F4F7FB",
    "bg2": "#F4F7FB",
    "panel": "#FFFFFF",
    "panel2": "#FFFFFF",
    "text": "#101828",
    "muted": "rgba(16,24,40,0.70)",
    "muted2": "rgba(16,24,40,0.55)",
    "danger": AMUNDI_COLORS["AmundiRed"],
    "success": AMUNDI_COLORS["AmundiGreen"],
    "card_border": "rgba(16, 24, 40, 0.08)",
    "card_border_strong": "rgba(0, 160, 227, 0.18)",
    "chart_secondary": AMUNDI_COLORS["AmundiDarkBlue"],
    "chart_accent": AMUNDI_COLORS["AmundiAquaGreen"],
}

px.defaults.template = "plotly_white"


# =============================================================================
# PATHS / CONFIG
# =============================================================================

PROJECT_DIR = Path(__file__).resolve().parent

ALPHIX_LOGO_PATH = Path(
    os.environ.get(
        "ALPHIX_LOGO_PATH",
        r"P:\IDT\FIXED INCOME PLATFORM\ECHANGES\DASHBOARD\logo\logo.png",
    )
)

DATA_DIR = Path(
    os.environ.get(
        "DASHBOARD_DATA_DIR",
        str(PROJECT_DIR / "data"),
    )
).resolve()

REQUIREMENTS_FILE = PROJECT_DIR / "requirements-dashboard.txt"
UPDATER_FILE = PROJECT_DIR / "Update_Dashboard.py"

FUNDS_DIR = Path(
    os.environ.get(
        "FUNDS_DIR",
        str(PROJECT_DIR / "Fonds"),
    )
).resolve()

DOWNDETECTOR_FILE = Path(
    os.environ.get(
        "DOWNDETECTOR_FILE",
        str(DATA_DIR / "Downdetector.xlsx"),
    )
).resolve()

IMPROVEMENT_REQUESTS_FILE = Path(
    os.environ.get(
        "IMPROVEMENT_REQUESTS_FILE",
        str(DATA_DIR / "improvement_requests.xlsx"),
    )
).resolve()

IMPROVEMENT_REQUESTS_LOCK = (
    IMPROVEMENT_REQUESTS_FILE.with_suffix(".lock")
)

IMPROVEMENT_REQUEST_COLUMNS = [
    "Request ID",
    "Submission date UTC",
    "Requester name",
    "Desk",
    "Request",
    "Windows user",
    "Machine",
]

DASHBOARD_VERSION = os.environ.get(
    "DASHBOARD_VERSION",
    "1.0.0",
)

USAGE_TRACKING_ENABLED = (
    os.environ.get(
        "DASHBOARD_USAGE_TRACKING_ENABLED",
        "1",
    )
    == "1"
)

USAGE_DB_PATH = Path(
    os.environ.get(
        "DASHBOARD_USAGE_DB",
        str(DATA_DIR / "dashboard_usage.sqlite3"),
    )
).resolve()

UPDATE_EMAIL_TO = os.environ.get(
    "UPDATE_EMAIL_TO",
    "alexis.benoit@amundi.com",
)

UPDATE_EMAIL_SUBJECT = os.environ.get(
    "UPDATE_EMAIL_SUBJECT",
    "Update Dashboard",
)

UPDATE_EMAIL_BODY = os.environ.get(
    "UPDATE_EMAIL_BODY",
    "Hello,\n\nThere is an issue on the dashboard\n\nThanks Regards",
)

COMPETITORS_PY_PATH = Path(
    os.environ.get(
        "COMPETITORS_PY_PATH",
        str(PROJECT_DIR / "Competitors.py"),
    )
).resolve()

ID_CARDS_PY_PATH = Path(
    os.environ.get(
        "ID_CARDS_PY_PATH",
        str(PROJECT_DIR / "APC.py"),
    )
).resolve()

BUSINESS_INTELLIGENCE_PY_PATH = Path(
    os.environ.get(
        "BUSINESS_INTELLIGENCE_PY_PATH",
        str(PROJECT_DIR / "BusinessIntelligence.py"),
    )
).resolve()

CUBE_PY_PATH = Path(
    os.environ.get(
        "CUBE_PY_PATH",
        str(PROJECT_DIR / "Cube_overviewV2.py"),
    )
).resolve()

MARKET_DATA_V2_PY_PATH = Path(
    os.environ.get(
        "MARKET_DATA_V2_PY_PATH",
        str(PROJECT_DIR / "Market_data2.py"),
    )
).resolve()

RANGE_OVERVIEW_PY_PATH = Path(
    os.environ.get(
        "RANGE_OVERVIEW_PY_PATH",
        str(PROJECT_DIR / "range_overview.py"),
    )
).resolve()

ATTRIBUTION_PY_PATH = Path(
    os.environ.get(
        "ATTRIBUTION_PY_PATH",
        str(PROJECT_DIR / "attribution_tab.py"),
    )
).resolve()

ECONOMIC_CALENDAR_FILE = Path(
    os.environ.get(
        "ECONOMIC_CALENDAR_FILE",
        str(
            PROJECT_DIR
            / "Economic Calendar"
            / "Economic Calendar.xlsm"
        ),
    )
).resolve()

ECONOMIC_CALENDAR_FLAGS_DIR = Path(
    os.environ.get(
        "ECONOMIC_CALENDAR_FLAGS_DIR",
        str(DATA_DIR / "Flag"),
    )
).resolve()

FIXED_INCOME_MONITORING_FILE = Path(
    os.environ.get(
        "FIXED_INCOME_MONITORING_FILE",
        str(
            PROJECT_DIR
            / "data"
            / "Fixed Income Monitoring"
            / "Weekly Dashboard FI.xlsm"
        ),
    )
).resolve()

REMOTE_PERF_ENABLED = (
    os.environ.get(
        "REMOTE_PERF_ENABLED",
        "1",
    )
    == "1"
)

REMOTE_PERF_URL_TEMPLATE = os.environ.get(
    "REMOTE_PERF_URL_TEMPLATE",
    (
        "https://alto.intramundi.com/"
        "reporting/client-reporting/designer/render/excelView"
        "?viewKey={Type}&occurence={Nom}&date="
    ),
)

REMOTE_PERF_VERIFY_SSL = (
    os.environ.get(
        "REMOTE_PERF_VERIFY_SSL",
        "0",
    )
    == "1"
)

REMOTE_PERF_DEBUG_URLS = (
    os.environ.get(
        "REMOTE_PERF_DEBUG_URLS",
        "0",
    )
    == "1"
)

REMOTE_PERF_SHOW_RAW_TABLES = (
    os.environ.get(
        "REMOTE_PERF_SHOW_RAW_TABLES",
        "0",
    )
    == "1"
)


# =============================================================================
# HOME NAVIGATION CONFIG
# =============================================================================
HOME_TAB = "Home"
AI_ASSISTANT_TAB = "AI Assistant"
TOOLS_TAB = "Tools"

NAV_ITEMS: list[dict[str, str]] = [
    {
        "key": TOOLS_TAB,
        "title": "Tools",
        "description": "Practical utilities for the Fixed Income platform.",
        "category": "",
        "icon": "document",
        "keywords": "tools utilities footer powerpoint harmonizer pptx",
    },
    {
        "key": "Analysis",
        "title": "Analysis",
        "description": "Historical allocations, portfolio metrics and risk monitoring.",
        "category": "Portfolio Monitoring",
        "icon": "analysis",
        "keywords": "fund allocation holdings risk portfolio history exposure",
    },
    {
        "key": "Performance",
        "title": "Performance",
        "description": "Fund returns, benchmark comparison and performance analytics.",
        "category": "Portfolio Monitoring",
        "icon": "performance",
        "keywords": "performance benchmark returns analysis comparison drawdown",
    },
        {
        "key": "Fixed Income Monitoring",
        "title": "Fixed Income Monitoring",
        "description": (
            "Monitor fixed-income funds, weekly returns, "
            "excess returns and Morningstar indicators."
        ),
        "category": "Portfolio Monitoring",
        "icon": "performance",
        "keywords": (
            "fixed income monitoring weekly dashboard funds "
            "absolute return excess return morningstar isin"
        ),
    },
    {
        "key": "Flows",
        "title": "Flows",
        "description": "Subscriptions, redemptions and AUM across desks and strategies.",
        "category": "Portfolio Monitoring",
        "icon": "flows",
        "keywords": "flows aum desk strategy subscriptions redemptions",
    },
    {
        "key": "PTF Engagement",
        "title": "PTF Engagement",
        "description": (
            "Explore portfolio ESG engagement "
            "engagement themes."
        ),
        "category": "Portfolio Monitoring",
        "icon": "nature_people",
        "keywords": (
            "ptf engagement issuer master data ratings esg engagement "
            "portfolio issuer country sector"
        ),
    },
    {
        "key": "Attribution",
        "title": "Attribution",
        "description": "Analyze portfolio attribution by effect, period and fund.",
        "category": "Portfolio Monitoring",
        "icon": "analysis",
        "keywords": (
            "attribution portfolio effects contribution waterfall "
            "sector fund period benchmark"
        ),
    },
    {
        "key": "ID Cards",
        "title": "ID Cards",
        "description": "Product details, share classes, fees and key identifiers.",
        "category": "Products & Sales",
        "icon": "id-card",
        "keywords": "id card product apc share class fees isin",
    },
    {
        "key": "Range Overview",
        "title": "Range Overview",
        "description": "Explore the fixed-income range through dynamic product mapping.",
        "category": "Products & Sales",
        "icon": "compass",
        "keywords": "range products mapping esg ladder matrix",
    },
    {
        "key": "Competitors",
        "title": "Competitors",
        "description": "Compare strategy positioning and performance against peers.",
        "category": "Products & Sales",
        "icon": "users",
        "keywords": "competitors peers morningstar ranking performance",
    },
    {
        "key": "1 Pager",
        "title": "1 Pager",
        "description": "Generate a concise one-page fund overview and key indicators.",
        "category": "Products & Sales",
        "icon": "document",
        "keywords": "one pager factsheet fund report morningstar",
    },

    {
    "key": "Market Data V2 Beta",
    "title": "Market Data",
    "description": (
        "Explore sovereign rates, credit markets, FX and cross-asset "
        "indexes from the new Excel-based market data module."
    ),
    "category": "Market & Intelligence",
    "icon": "globe",
    "keywords": (
        "market data v2 beta sovereign rates credit ig credit hy "
        "fx indexes spreads yields excel"
    ),
    },
    {
        "key": "Business Intelligence",
        "title": "Business Intelligence",
        "description": "Review market trends, sales dynamics and Amundi positioning.",
        "category": "Market & Intelligence",
        "icon": "intelligence",
        "keywords": "business intelligence market share sales trends amundi",
    },
    {
        "key": "Economic Calendar",
        "title": "Economic Calendar",
        "description": "Track upcoming macroeconomic events and publications.",
        "category": "Market & Intelligence",
        "icon": "calendar",
        "keywords": "calendar macro economic events publications dates",
    },
    {
        "key": "Market Update",
        "title": "Market Update",
        "description": "Read the latest market news and morning meeting highlights.",
        "category": "Market & Intelligence",
        "icon": "document",
        "keywords": "market update news morning meeting macro credit rates investment",
    },
]

NAV_GROUPS: list[dict[str, str]] = [
    {
        "key": "Portfolio Monitoring",
        "title": "Portfolio Monitoring",
        "description": "Monitor portfolios, performance and investment flows.",
        "icon": "portfolio",
    },
    {
        "key": "Products & Sales",
        "title": "Products & Sales",
        "description": "Explore products, ranges and competitive positioning.",
        "icon": "products",
    },
    {
        "key": "Market & Intelligence",
        "title": "Market & Intelligence",
        "description": "Follow markets, economic events and industry trends.",
        "icon": "market",
    },
]

NAV_KEYS = [
    item["key"]
    for item in NAV_ITEMS
]

NAV_BY_KEY = {
    item["key"]: item
    for item in NAV_ITEMS
}


# =============================================================================
# PAGE CONFIG
# =============================================================================
st.set_page_config(
    page_title="Alphix | Dashboard",
    page_icon=(
        str(ALPHIX_LOGO_PATH)
        if ALPHIX_LOGO_PATH.is_file()
        else "✦"
    ),
    layout="wide",
    initial_sidebar_state="collapsed",
)


# =============================================================================
# GENERIC HELPERS
# =============================================================================
def _read_required_dependency_versions() -> list[Requirement]:
    """
    Lit les contraintes de versions présentes dans requirements-dashboard.txt.

    Exemple accepté :
        streamlit>=1.61.1
        pandas>=3.0.1

    Les versions installées supérieures au minimum requis sont acceptées.
    """
    if not REQUIREMENTS_FILE.exists():
        return []

    requirements: list[Requirement] = []

    for raw_line in REQUIREMENTS_FILE.read_text(
        encoding="utf-8"
    ).splitlines():
        line = raw_line.strip()

        if not line or line.startswith("#"):
            continue

        try:
            requirement = Requirement(line)
        except Exception as exc:
            print(
                f"[dependency-check] Invalid requirement '{line}': {exc}",
                file=sys.stderr,
            )
            continue

        # Ignore les lignes sans contrainte de version.
        if not requirement.specifier:
            continue

        requirements.append(requirement)

    return requirements


def check_dashboard_dependencies() -> list[dict[str, str]]:
    """
    Détecte les dépendances absentes ou inférieures à la version minimale.

    Une version supérieure à la version requise est acceptée.

    Exemples :
        requis >= 1.61.1
        installé 1.61.1 -> OK
        installé 1.62.0 -> OK
        installé 1.54.0 -> alerte
        absent -> alerte
    """
    requirements = _read_required_dependency_versions()
    mismatches: list[dict[str, str]] = []

    for requirement in requirements:
        package_name = requirement.name

        try:
            installed_version = importlib_metadata.version(
                package_name
            )
        except importlib_metadata.PackageNotFoundError:
            installed_version = "not installed"

        if installed_version == "not installed":
            mismatches.append(
                {
                    "package": package_name,
                    "expected": str(requirement.specifier),
                    "installed": installed_version,
                }
            )
            continue

        try:
            is_satisfied = requirement.specifier.contains(
                Version(installed_version),
                prereleases=True,
            )
        except InvalidVersion:
            is_satisfied = False

        if not is_satisfied:
            mismatches.append(
                {
                    "package": package_name,
                    "expected": str(requirement.specifier),
                    "installed": installed_version,
                }
            )

    return mismatches

@st.cache_data(show_spinner=False, ttl=60)
def load_downdetector_message(
    file_path: Path,
    mtime: float,
) -> str:
    """
    Lit explicitement la cellule A2 de la feuille Sheet1.

    Utilise openpyxl plutôt que pandas afin de lire directement la cellule,
    y compris lorsque le fichier contient des cellules fusionnées ou une
    cellule A2 contenant une formule.
    """
    del mtime  # utilisé pour invalider le cache Streamlit

    if not file_path.exists():
        print(
            f"[downdetector] Fichier introuvable : {file_path}",
            file=sys.stderr,
        )
        return ""

    try:
        # Première lecture : valeur calculée Excel.
        workbook = load_workbook(
            filename=file_path,
            read_only=True,
            data_only=True,
        )

        sheet_name = next(
            (
                name
                for name in workbook.sheetnames
                if str(name).strip().casefold() == "sheet1"
            ),
            None,
        )

        if sheet_name is None:
            print(
                (
                    "[downdetector] Feuille Sheet1 introuvable. "
                    f"Feuilles disponibles : {workbook.sheetnames}"
                ),
                file=sys.stderr,
            )
            workbook.close()
            return ""

        worksheet = workbook[sheet_name]
        value = worksheet["A2"].value
        workbook.close()

        # Si A2 contient une formule non recalculée, on relit la formule.
        if value is None or not str(value).strip():
            formula_workbook = load_workbook(
                filename=file_path,
                read_only=True,
                data_only=False,
            )
            formula_worksheet = formula_workbook[sheet_name]
            formula_value = formula_worksheet["A2"].value
            formula_workbook.close()

            if formula_value is not None:
                value = formula_value

        if value is None:
            print(
                "[downdetector] La cellule Sheet1!A2 est vide.",
                file=sys.stderr,
            )
            return ""

        message = str(value).strip()

        print(
            f"[downdetector] Message trouvé dans Sheet1!A2 : {message!r}",
            file=sys.stderr,
        )

        return message

    except Exception as exc:
        print(
            f"[downdetector] Erreur de lecture : {exc}",
            file=sys.stderr,
        )
        return ""


def import_dashboard_modules(tab_name: str) -> None:
    """
    Importe uniquement le module applicatif nécessaire à l'onglet demandé.

    Le chargement est volontairement paresseux afin que la Home ne charge
    aucune dépendance applicative lourde.
    """
    global render_analysis_tab
    global render_economic_calendar_tab
    global render_fixed_income_monitoring_tab
    global CATALOG
    global render_one_pager_tab
    global render_performance_tab
    global render_market_update_tab
    global render_market_data_v2_tab
    global render_tools_tab
    global render_ai_assistant_tab
    global render_issuer_analysis_tab
    global render_attribution_tab

    if tab_name == "Analysis":
        from analysis_tab import render_analysis_tab as _render_analysis_tab
        from funds_catalog import DEFAULT_CATALOG as _default_catalog

        render_analysis_tab = _render_analysis_tab
        CATALOG = _default_catalog

    elif tab_name == AI_ASSISTANT_TAB:
        from ai_assistant_tab import (
            render_ai_assistant_tab as _render_ai_assistant_tab,
        )

        render_ai_assistant_tab = _render_ai_assistant_tab

    elif tab_name == "Economic Calendar":
        from economic_calendar_tab import (
            render_economic_calendar_tab as _render_economic_calendar_tab,
        )

        render_economic_calendar_tab = _render_economic_calendar_tab

    elif tab_name == "Fixed Income Monitoring":
        from fixed_income_monitoring_tab import (
            render_fixed_income_monitoring_tab
            as _render_fixed_income_monitoring_tab,
        )

        render_fixed_income_monitoring_tab = (
            _render_fixed_income_monitoring_tab
        )

    elif tab_name == "1 Pager":
        from one_pager_tab import (
            render_one_pager_tab as _render_one_pager_tab,
        )

        render_one_pager_tab = _render_one_pager_tab

    elif tab_name == "Performance":
        from performance_tab import (
            render_performance_tab as _render_performance_tab,
        )

        render_performance_tab = _render_performance_tab

    elif tab_name == "Market Update":
        from market_update_tab import (
            render_market_update_tab as _render_market_update_tab,
        )

        render_market_update_tab = _render_market_update_tab

    elif tab_name == "Market Data V2 Beta":
        from Market_data2 import (
            render_market_data_tab as _render_market_data_tab,
        )

        render_market_data_v2_tab = _render_market_data_tab

    elif tab_name == TOOLS_TAB:
        from tools_tab import render_tools_tab as _render_tools_tab

        render_tools_tab = _render_tools_tab

    elif tab_name == "PTF Engagement":
        from issuer_analysis_tab import (
            render_issuer_analysis_tab as _render_issuer_analysis_tab,
        )

        render_issuer_analysis_tab = _render_issuer_analysis_tab

    elif tab_name == "Attribution":
        from attribution_tab import (
            render_attribution_tab as _render_attribution_tab,
        )

        render_attribution_tab = _render_attribution_tab

def _start_dashboard_update() -> None:
    """
    Lance le processus d'update dans un processus indépendant,
    puis ferme immédiatement le processus Streamlit actuel.
    """
    if not UPDATER_FILE.exists():
        st.error(
            f"Updater not found: {UPDATER_FILE}"
        )
        return

    try:
        creation_flags = 0

        if os.name == "nt":
            creation_flags = (
                subprocess.CREATE_NEW_CONSOLE
                | subprocess.CREATE_NEW_PROCESS_GROUP
            )

        subprocess.Popen(
            [
                sys.executable,
                str(UPDATER_FILE),
                "--python",
                sys.executable,
                "--project-dir",
                str(PROJECT_DIR),
                "--requirements",
                str(REQUIREMENTS_FILE),
            ],
            cwd=str(PROJECT_DIR),
            creationflags=creation_flags,
            close_fds=True,
        )

        # Le script updater attend quelques secondes avant de lancer pip.
        # Cela permet au processus Streamlit de se terminer proprement.
        time.sleep(1.0)

        # sys.exit() ne suffit pas : le serveur Streamlit resterait actif.
        # os._exit() ferme réellement le processus courant.
        os._exit(0)

    except Exception as exc:
        st.error("Unable to start the dashboard update.")
        st.exception(exc)


def render_dependency_update_banner(
    mismatches: list[dict[str, str]],
) -> None:
    """
    Affiche une page de maintenance friendly lorsque des dépendances
    sont absentes ou inférieures aux versions minimales requises.
    """
    if not mismatches:
        return

    dependency_lines = "".join(
        (
            "<li>"
            f"<strong>{html_lib.escape(item['package'])}</strong>"
            f"<span class='dependency-current'>"
            f"{html_lib.escape(item['installed'])}"
            "</span>"
            "<span class='dependency-arrow'>→</span>"
            f"<span class='dependency-required'>"
            f"{html_lib.escape(item['expected'])}"
            "</span>"
            "</li>"
        )
        for item in mismatches
    )

    # Important : le HTML est entièrement fermé dans un seul st.markdown().
    # Aucun widget Streamlit ne doit être inséré entre les balises HTML.
    st.markdown(
        f"""
<div class="dashboard-update-card">
  <div class="dashboard-update-title">
    <span class="dashboard-update-icon">✦</span>
    <span>A small dashboard update is available</span>
  </div>

  <p class="dashboard-update-text">
    Some local components are older than the recommended version.
    Updating will take a few moments and the dashboard will restart
    automatically.
  </p>

  <ul class="dashboard-update-list">
    {dependency_lines}
  </ul>
</div>
""",
        unsafe_allow_html=True,
    )

    # Le bouton est hors du HTML de la carte.
    # Il ne faut surtout pas ouvrir un <div> avant st.button()
    # puis le fermer dans un autre st.markdown().
    with st.container(key="dashboard_update_action"):
        if st.button(
            "Update & restart",
            type="primary",
            use_container_width=True,
            key="dashboard_update_dependencies",
        ):
            _start_dashboard_update()

def get_windows_username() -> str:
    """Return DOMAIN\\username on Windows when available."""
    domain = os.environ.get(
        "USERDOMAIN",
        "",
    ).strip()

    username = (
        os.environ.get("USERNAME", "").strip()
        or getpass.getuser().strip()
        or "unknown"
    )

    return (
        f"{domain}\\{username}"
        if domain
        else username
    )


def track_dashboard_launch(
    db_path: Path,
    *,
    event_id: str,
    selected_tab: str,
    max_attempts: int = 4,
) -> bool:
    """
    Register one dashboard launch without blocking the application.
    """
    if not USAGE_TRACKING_ENABLED:
        return True

    event_values = (
        event_id,
        "dashboard_launch",
        dt.datetime.now(
            dt.timezone.utc
        ).isoformat(timespec="seconds"),
        get_windows_username(),
        socket.gethostname(),
        DASHBOARD_VERSION,
        selected_tab,
    )

    for attempt in range(max_attempts):
        try:
            db_path.parent.mkdir(
                parents=True,
                exist_ok=True,
            )

            with sqlite3.connect(
                str(db_path),
                timeout=15,
            ) as connection:
                connection.execute(
                    "PRAGMA busy_timeout = 15000"
                )

                connection.execute(
                    """
                    CREATE TABLE IF NOT EXISTS dashboard_usage (
                        id INTEGER PRIMARY KEY AUTOINCREMENT,
                        event_id TEXT NOT NULL UNIQUE,
                        event_type TEXT NOT NULL,
                        event_time_utc TEXT NOT NULL,
                        user_name TEXT NOT NULL,
                        machine_name TEXT,
                        dashboard_version TEXT,
                        selected_tab TEXT
                    )
                    """
                )

                connection.execute(
                    """
                    CREATE INDEX IF NOT EXISTS idx_dashboard_usage_time
                    ON dashboard_usage(event_time_utc)
                    """
                )

                connection.execute(
                    """
                    CREATE INDEX IF NOT EXISTS idx_dashboard_usage_user
                    ON dashboard_usage(user_name)
                    """
                )

                connection.execute(
                    """
                    INSERT OR IGNORE INTO dashboard_usage (
                        event_id,
                        event_type,
                        event_time_utc,
                        user_name,
                        machine_name,
                        dashboard_version,
                        selected_tab
                    )
                    VALUES (?, ?, ?, ?, ?, ?, ?)
                    """,
                    event_values,
                )

                connection.commit()

            return True

        except sqlite3.OperationalError as exc:
            message = str(exc).lower()
            retryable = (
                "locked" in message
                or "busy" in message
            )

            if (
                not retryable
                or attempt == max_attempts - 1
            ):
                print(
                    f"[usage-tracking] SQLite error: {exc}",
                    file=sys.stderr,
                )
                return False

            time.sleep(
                0.25 * (attempt + 1)
            )

        except Exception as exc:
            print(
                f"[usage-tracking] Tracking error: {exc}",
                file=sys.stderr,
            )
            return False

    return False


def _windows_user() -> str:
    domain = os.environ.get(
        "USERDOMAIN",
        "",
    ).strip()

    username = (
        os.environ.get("USERNAME", "").strip()
        or getpass.getuser().strip()
        or "unknown"
    )

    return (
        f"{domain}\\{username}"
        if domain
        else username
    )


def _excel_safe_text(value: str) -> str:
    """
    Prevent Excel from interpreting user input as a formula.
    """
    text = str(value or "").strip()

    if text.startswith(
        ("=", "+", "-", "@")
    ):
        return f"'{text}"

    return text


def _acquire_request_file_lock(
    lock_path: Path,
    *,
    timeout_seconds: float = 15.0,
) -> int:
    deadline = (
        time.monotonic()
        + timeout_seconds
    )

    while True:
        try:
            return os.open(
                str(lock_path),
                os.O_CREAT
                | os.O_EXCL
                | os.O_WRONLY,
            )
        except FileExistsError:
            if time.monotonic() >= deadline:
                raise TimeoutError(
                    "The request file is currently used by another user. "
                    "Please retry in a few seconds."
                )

            time.sleep(0.25)


def save_improvement_request(
    *,
    requester_name: str,
    desk: str,
    request_text: str,
) -> Path:
    requester_name = _excel_safe_text(
        requester_name
    )
    desk = _excel_safe_text(desk)
    request_text = _excel_safe_text(
        request_text
    )

    if not requester_name:
        raise ValueError(
            "Requester name is required."
        )

    if not desk:
        raise ValueError(
            "Desk is required."
        )

    if not request_text:
        raise ValueError(
            "Request is required."
        )

    excel_path = IMPROVEMENT_REQUESTS_FILE
    lock_path = IMPROVEMENT_REQUESTS_LOCK

    excel_path.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    lock_fd: int | None = None
    temporary_path = excel_path.with_name(
        f".{excel_path.stem}_{uuid.uuid4().hex}.tmp.xlsx"
    )

    try:
        lock_fd = _acquire_request_file_lock(
            lock_path
        )

        if excel_path.exists():
            try:
                existing = pd.read_excel(
                    excel_path,
                    sheet_name="Requests",
                    engine="openpyxl",
                )
            except ValueError:
                existing = pd.read_excel(
                    excel_path,
                    engine="openpyxl",
                )
        else:
            existing = pd.DataFrame(
                columns=IMPROVEMENT_REQUEST_COLUMNS
            )

        for column in IMPROVEMENT_REQUEST_COLUMNS:
            if column not in existing.columns:
                existing[column] = ""

        existing = existing[
            IMPROVEMENT_REQUEST_COLUMNS
        ].copy()

        new_request = pd.DataFrame(
            [
                {
                    "Request ID": str(uuid.uuid4()),
                    "Submission date UTC": dt.datetime.now(
                        dt.timezone.utc
                    ).isoformat(timespec="seconds"),
                    "Requester name": requester_name,
                    "Desk": desk,
                    "Request": request_text,
                    "Windows user": _windows_user(),
                    "Machine": socket.gethostname(),
                }
            ]
        )

        output = pd.concat(
            [
                existing,
                new_request,
            ],
            ignore_index=True,
        )

        with pd.ExcelWriter(
            temporary_path,
            engine="openpyxl",
        ) as writer:
            output.to_excel(
                writer,
                sheet_name="Requests",
                index=False,
            )

            worksheet = writer.book[
                "Requests"
            ]
            worksheet.freeze_panes = "A2"
            worksheet.auto_filter.ref = (
                worksheet.dimensions
            )

            widths = {
                "A": 38,
                "B": 24,
                "C": 24,
                "D": 24,
                "E": 80,
                "F": 28,
                "G": 22,
            }

            for letter, width in widths.items():
                worksheet.column_dimensions[
                    letter
                ].width = width

        try:
            os.replace(
                temporary_path,
                excel_path,
            )
        except PermissionError as exc:
            raise PermissionError(
                "improvement_requests.xlsx is probably open in Excel. "
                "Close it and retry."
            ) from exc

        return excel_path

    finally:
        if temporary_path.exists():
            try:
                temporary_path.unlink()
            except OSError:
                pass

        if lock_fd is not None:
            os.close(lock_fd)

        if lock_path.exists():
            try:
                lock_path.unlink()
            except OSError:
                pass


def _improvement_request_form() -> None:
    with st.form(
        "improvement_request_form",
        clear_on_submit=True,
    ):
        requester_name = st.text_input(
            "Name",
            placeholder="Firstname Lastname",
        )

        desk = st.text_input(
            "Desk",
            placeholder="Ex. European IG Corporate",
        )

        request_text = st.text_area(
            "Request / improvement",
            placeholder=(
                "Please describe the requirement, issue or requested improvement."
            ),
            height=180,
        )

        submitted = st.form_submit_button(
            "Send request",
            type="primary",
            use_container_width=True,
        )

    if not submitted:
        return

    if not requester_name.strip():
        st.error(
            "Please enter the requester name."
        )
        return

    if not desk.strip():
        st.error(
            "Please enter the desk."
        )
        return

    if not request_text.strip():
        st.error(
            "Please describe the request."
        )
        return

    try:
        save_improvement_request(
            requester_name=requester_name,
            desk=desk,
            request_text=request_text,
        )
    except Exception as exc:
        st.error(
            "Unable to save the request."
        )
        st.exception(exc)
        return

    st.session_state[
        "_improvement_request_saved"
    ] = True
    st.rerun()


_streamlit_dialog = getattr(
    st,
    "dialog",
    None,
)

if callable(_streamlit_dialog):
    render_improvement_request_form = (
        _streamlit_dialog(
            "Suggest an improvement",
            width="large",
        )(_improvement_request_form)
    )
else:
    render_improvement_request_form = (
        _improvement_request_form
    )


def ui_pills_multiselect(
    label: str,
    options: list[str],
    default: list[str],
    key: str | None = None,
) -> list[str]:
    pills = getattr(
        st,
        "pills",
        None,
    )

    if callable(pills):
        try:
            selection = pills(
                label,
                options=options,
                default=default,
                selection_mode="multi",
                key=key,
            )

            if isinstance(selection, list):
                return selection

            if selection is None:
                return []

            return [str(selection)]

        except TypeError:
            pass

    return st.multiselect(
        label,
        options,
        default=default,
        key=key,
    )


def ui_segmented(
    label: str,
    options: list[str],
    default: str,
    key: str | None = None,
) -> str:
    segmented = getattr(
        st,
        "segmented_control",
        None,
    )

    if callable(segmented):
        try:
            return segmented(
                label,
                options=options,
                default=default,
                key=key,
            )
        except TypeError:
            pass

    return st.radio(
        label,
        options,
        index=options.index(default),
        horizontal=True,
        key=key,
    )


def get_query_param(
    key: str,
    default: str = "",
) -> str:
    try:
        return str(
            st.query_params.get(
                key,
                default,
            )
        )
    except Exception:
        try:
            params = (
                st.experimental_get_query_params()
            )
            value = params.get(
                key,
                [default],
            )

            if isinstance(value, list) and value:
                return str(value[0])

            return default
        except Exception:
            return default


def set_query_param(
    key: str,
    value: str,
) -> None:
    try:
        st.query_params[key] = value
    except Exception:
        try:
            st.experimental_set_query_params(
                **{key: value}
            )
        except Exception:
            pass


def request_tab(tab: str) -> None:
    """
    Request navigation to another dashboard module.

    AI Assistant possède son propre loader : le loader global du dashboard
    ne doit donc pas être activé pour ce module.
    """
    st.session_state["_current_tab"] = tab
    st.session_state["_nav_transition"] = (
        tab not in {
            HOME_TAB,
            AI_ASSISTANT_TAB,
        }
    )
    set_query_param("tab", tab)

def ensure_file_exists(path: Path) -> None:
    if not path.exists():
        st.error(
            f"File not found: {path}"
        )
        st.stop()


def _run_external_streamlit_script(
    path: Path,
    label: str,
) -> None:
    if not path.exists():
        st.error(
            f"{label} not found: {path}"
        )
        return

    previous_project_dir = os.environ.get(
        "DASHBOARD_PROJECT_DIR"
    )
    module_name = (
        f"_dashboard_external_{path.stem.casefold()}"
    )

    try:
        os.environ["DASHBOARD_PROJECT_DIR"] = str(
            PROJECT_DIR
        )

        module = sys.modules.get(module_name)
        module_loaded = module is not None

        if module is None:
            module_spec = importlib.util.spec_from_file_location(
                module_name,
                path,
            )

            if module_spec is None or module_spec.loader is None:
                raise ImportError(
                    f"Unable to create an import specification for {path}"
                )

            module = importlib.util.module_from_spec(
                module_spec
            )
            sys.modules[module_name] = module
            module_spec.loader.exec_module(module)

        source = path.read_text(
            encoding="utf-8",
        )

        has_guarded_main = (
            'if __name__ == "__main__":' in source
            or "if __name__ == '__main__':" in source
        )

        render_function = getattr(module, "main", None)

        if not callable(render_function):
            raise AttributeError(
                f"{label} does not expose a callable main() function."
            )

        if has_guarded_main or module_loaded:
            render_function()

    except Exception as exc:
        st.error(
            f"Unable to run {label}"
        )
        st.exception(exc)

    finally:
        if previous_project_dir is None:
            os.environ.pop(
                "DASHBOARD_PROJECT_DIR",
                None,
            )
        else:
            os.environ["DASHBOARD_PROJECT_DIR"] = (
                previous_project_dir
            )


def render_competitors_tab() -> None:
    _run_external_streamlit_script(
        COMPETITORS_PY_PATH,
        "Competitors.py",
    )


def render_id_cards_tab() -> None:
    _run_external_streamlit_script(
        ID_CARDS_PY_PATH,
        "APC.py",
    )


def render_business_intelligence_tab() -> None:
    _run_external_streamlit_script(
        BUSINESS_INTELLIGENCE_PY_PATH,
        "BusinessIntelligence.py",
    )


def render_cube_tab() -> None:
    _run_external_streamlit_script(
        CUBE_PY_PATH,
        "Cube_overviewV2.py",
    )

def render_market_data_v2_tab() -> None:
    _run_external_streamlit_script(
        MARKET_DATA_V2_PY_PATH,
        "Market_data2.py",
    )

def render_range_overview_tab() -> None:
    _run_external_streamlit_script(
        RANGE_OVERVIEW_PY_PATH,
        "range_overview.py",
    )


def open_outlook_email(
    to: str,
    subject: str,
    body: str,
) -> bool:
    try:
        if win32 is not None:
            application = win32.Dispatch(
                "Outlook.Application"
            )
            mail = application.CreateItem(0)
            mail.To = to
            mail.Subject = subject
            mail.Body = body
            mail.Display(True)
            return True
    except Exception:
        pass

    try:
        mailto = (
            f"mailto:{to}"
            f"?subject={urllib.parse.quote(subject)}"
            f"&body={urllib.parse.quote(body)}"
        )
        webbrowser.open(mailto)
        return True
    except Exception:
        return False


# =============================================================================
# PAGE LOADER
# =============================================================================
def render_page_loading_overlay(
    tab_name: str,
) -> None:
    """
    Render an opaque loading overlay in the same Streamlit run as the module.

    The overlay remains above Streamlit placeholders and embedded components,
    then disappears automatically through CSS. No additional rerun is used.
    """
    safe_tab_name = html_lib.escape(
        tab_name
    )

    # Embedded modules need more time to initialize their HTML components.
    embedded_modules = {
        "ID Cards",
        "Competitors",
        "Business Intelligence",
        "Range Overview",
        "Market Data",
        "Market Data V2 Beta",
        "Flows",
        "1 Pager",
        "Performance",
        "Fixed Income Monitoring",
        "Market Update",
    }

    dismiss_delay = (
        4.0
        if tab_name in embedded_modules
        else 2.8
    )

    loader_markup = (
        '<div class="page-loading-wrap" '
        'role="status" aria-live="polite" aria-busy="true">'
        '<div class="page-loading-card">'
        '<div class="page-loading-spinner" aria-hidden="true"></div>'
        f'<div class="page-loading-title">Loading {safe_tab_name}</div>'
        '<div class="page-loading-subtitle">'
        'Preparing the selected dashboard module.'
        '</div>'
        '<div class="page-loading-bar"><span></span></div>'
        '</div>'
        '</div>'
    )

    st.markdown(
        f"""
<style>
/*
The overlay is part of the final target-page DOM. It covers Streamlit
placeholders and embedded-component initialization, then fades out.
*/
.page-loading-wrap {{
  position: fixed !important;
  inset: 0 !important;
  z-index: 2147483647 !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  overflow: hidden !important;
  opacity: 1;
  visibility: visible;
  pointer-events: all;
  background:
    radial-gradient(
      circle at 50% 40%,
      rgba(0, 160, 227, 0.09),
      transparent 32%
    ),
    linear-gradient(
      180deg,
      #101824 0%,
      #172131 100%
    ) !important;
  animation:
    dashboardLoaderDismiss 0.35s ease
    {dismiss_delay:.2f}s forwards;
}}

.page-loading-card {{
  position: relative;
  width: min(90vw, 510px);
  padding: 1.6rem 1.55rem 1.35rem;
  overflow: hidden;
  color: #EEF5FF;
  text-align: center;
  border: 1px solid rgba(0, 160, 227, 0.34);
  border-radius: 24px;
  background:
    linear-gradient(
      180deg,
      rgba(11, 17, 30, 0.99),
      rgba(7, 13, 25, 0.99)
    );
  box-shadow:
    0 28px 90px rgba(0, 0, 0, 0.55),
    0 0 38px rgba(0, 160, 227, 0.10),
    inset 0 1px 0 rgba(255, 255, 255, 0.06);
}}

.page-loading-card::before {{
  content: "";
  position: absolute;
  inset: 0;
  background:
    radial-gradient(
      circle at 50% 0%,
      rgba(0, 160, 227, 0.11),
      transparent 36%
    );
  pointer-events: none;
}}

.page-loading-spinner {{
  position: relative;
  z-index: 1;
  width: 52px;
  height: 52px;
  margin: 0 auto 1rem;
  border: 4px solid rgba(255, 255, 255, 0.11);
  border-top-color: #00A0E3;
  border-right-color: #39B2B6;
  border-radius: 50%;
  box-shadow: 0 0 18px rgba(0, 160, 227, 0.12);
  animation: dashboardLoaderSpin 0.82s linear infinite;
}}

.page-loading-title {{
  position: relative;
  z-index: 1;
  color: #F4FAFF;
  font-size: 1.18rem;
  font-weight: 850;
  line-height: 1.25;
  letter-spacing: -0.02em;
}}

.page-loading-subtitle {{
  position: relative;
  z-index: 1;
  margin-top: 0.4rem;
  color: rgba(238, 245, 255, 0.68);
  font-size: 0.88rem;
  line-height: 1.45;
}}

.page-loading-bar {{
  position: relative;
  z-index: 1;
  height: 5px;
  margin-top: 1.15rem;
  overflow: hidden;
  border-radius: 999px;
  background: rgba(255, 255, 255, 0.08);
}}

.page-loading-bar > span {{
  display: block;
  width: 34%;
  height: 100%;
  border-radius: 999px;
  background:
    linear-gradient(
      90deg,
      #00A0E3,
      #39B2B6,
      #00A0E3
    );
  box-shadow: 0 0 12px rgba(0, 160, 227, 0.24);
  animation: dashboardLoaderBar 1.05s ease-in-out infinite;
}}

@keyframes dashboardLoaderSpin {{
  from {{
    transform: rotate(0deg);
  }}
  to {{
    transform: rotate(360deg);
  }}
}}

@keyframes dashboardLoaderBar {{
  0% {{
    transform: translateX(-120%);
  }}
  50% {{
    transform: translateX(90%);
  }}
  100% {{
    transform: translateX(270%);
  }}
}}

@keyframes dashboardLoaderDismiss {{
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
</style>
{loader_markup}
""",
        unsafe_allow_html=True,
    )

# =============================================================================
# ICONS
# =============================================================================
def _module_icon_svg(
    icon_name: str,
) -> str:
    """
    Return a consistent inline SVG icon for each dashboard module.
    """
    icon_paths: dict[str, str] = {
        "analysis": (
            '<path d="M4 19V9"/>'
            '<path d="M10 19V5"/>'
            '<path d="M16 19v-7"/>'
            '<path d="M22 19V3"/>'
            '<path d="M2 19h22"/>'
        ),
        "performance": (
            '<path d="M3 17l6-6 4 4 8-9"/>'
            '<path d="M15 6h6v6"/>'
        ),
        "flows": (
            '<path d="M4 7h13"/>'
            '<path d="M14 4l3 3-3 3"/>'
            '<path d="M20 17H7"/>'
            '<path d="M10 14l-3 3 3 3"/>'
        ),
        "id-card": (
            '<rect x="3" y="5" width="18" height="14" rx="2"/>'
            '<circle cx="8" cy="11" r="2"/>'
            '<path d="M5.5 16c.7-1.6 4.3-1.6 5 0"/>'
            '<path d="M13 9h5"/>'
            '<path d="M13 13h5"/>'
        ),
        "compass": (
            '<circle cx="12" cy="12" r="9"/>'
            '<path d="M15.5 8.5l-2 5-5 2 2-5 5-2z"/>'
        ),
        "users": (
            '<circle cx="9" cy="8" r="3"/>'
            '<path d="M3 19c0-3.3 2.7-6 6-6s6 2.7 6 6"/>'
            '<circle cx="17" cy="9" r="2"/>'
            '<path d="M16 14c2.8 0 5 2.2 5 5"/>'
        ),
        "document": (
            '<path d="M6 2h8l4 4v16H6z"/>'
            '<path d="M14 2v5h5"/>'
            '<path d="M9 12h6"/>'
            '<path d="M9 16h6"/>'
        ),
        "globe": (
            '<circle cx="12" cy="12" r="9"/>'
            '<path d="M3 12h18"/>'
            '<path d="M12 3c3 3 3 15 0 18"/>'
            '<path d="M12 3c-3 3-3 15 0 18"/>'
        ),
        "intelligence": (
            '<path d="M9 4a3 3 0 0 0-3 3v1a3 3 0 0 0-2 3 3 3 0 0 0 2 3v1a3 3 0 0 0 3 3"/>'
            '<path d="M15 4a3 3 0 0 1 3 3v1a3 3 0 0 1 2 3 3 3 0 0 1-2 3v1a3 3 0 0 1-3 3"/>'
            '<path d="M9 4v16"/>'
            '<path d="M15 4v16"/>'
            '<path d="M9 9h6"/>'
            '<path d="M9 15h6"/>'
        ),
        "calendar": (
            '<rect x="3" y="5" width="18" height="16" rx="2"/>'
            '<path d="M7 3v4"/>'
            '<path d="M17 3v4"/>'
            '<path d="M3 10h18"/>'
            '<path d="M7 14h2"/>'
            '<path d="M11 14h2"/>'
            '<path d="M15 14h2"/>'
            '<path d="M7 18h2"/>'
            '<path d="M11 18h2"/>'
        ),
    }

    paths = icon_paths.get(
        icon_name,
        icon_paths["document"],
    )

    return (
        '<svg class="home-tool-svg" '
        'viewBox="0 0 24 24" '
        'fill="none" '
        'stroke="currentColor" '
        'stroke-width="1.8" '
        'stroke-linecap="round" '
        'stroke-linejoin="round" '
        'aria-hidden="true">'
        f"{paths}"
        "</svg>"
    )


# =============================================================================
# GLOBAL CSS
# =============================================================================
def apply_global_css() -> None:
    st.markdown(
        """
<style>
[data-testid="stDeployButton"] {
  display: none !important;
}

#MainMenu,
footer {
  visibility: hidden;
}

[data-testid="stHeader"] {
  background: transparent !important;
}

button[data-testid="stSidebarCollapsedControl"],
button[data-testid="collapsedControl"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"] {
  display: flex !important;
  visibility: visible !important;
  opacity: 1 !important;
  pointer-events: auto !important;
  position: fixed !important;
  top: 0.85rem !important;
  left: 0.85rem !important;
  z-index: 999999 !important;
}

/*
Hide Streamlit execution placeholders which may otherwise briefly display
as a large folded-file icon while embedded components are initialized.
*/
[data-testid="stStatusWidget"],
[data-testid="stStatusWidget"] *,
[data-testid="stRunningMan"],
[data-testid="stSkeleton"],
[data-testid="stSkeleton"] *,
div[class*="stSkeleton"],
div[class*="skeleton"] {
  visibility: hidden !important;
  opacity: 0 !important;
  pointer-events: none !important;
}
/* =========================================================================
   AI Assistant — floating navigation button
   ========================================================================= */

.ai-assistant-floating-anchor {
  width: 0 !important;
  height: 0 !important;
  overflow: hidden !important;
  pointer-events: none !important;
}

/*
  Le bouton Streamlit est placé juste après l'ancre HTML.
  Le sélecteur adjacent permet de le positionner en fixed.
*/
div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"] {
  position: fixed !important;
  right: 1.15rem !important;
  bottom: 1.15rem !important;
  z-index: 2147483000 !important;
  width: auto !important;
  margin: 0 !important;
  padding: 0 !important;
}

/* Bouton flottant */
div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button {
  width: auto !important;
  min-width: 166px !important;
  min-height: 42px !important;
  padding: 0.50rem 0.95rem !important;

  display: inline-flex !important;
  align-items: center !important;
  justify-content: center !important;
  gap: 0.42rem !important;

  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;

  border: 1px solid rgba(56,194,255,0.76) !important;
  border-radius: 999px !important;

  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.30),
      rgba(0,79,159,0.28)
    ) !important;

  box-shadow:
    0 0 0 1px rgba(0,160,227,0.08),
    0 10px 28px rgba(0,0,0,0.34),
    0 0 22px rgba(0,160,227,0.18),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;

  font-size: 0.76rem !important;
  font-weight: 850 !important;
  letter-spacing: 0.01em !important;

  transition:
    transform 0.18s ease,
    border-color 0.18s ease,
    background 0.18s ease,
    box-shadow 0.18s ease !important;
}

/* Texte et icône */
div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button * {
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}

/* Hover */
div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;

  border-color: #61D5F8 !important;

  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,0.66),
      rgba(0,79,159,0.62)
    ) !important;

  box-shadow:
    0 0 0 2px rgba(56,194,255,0.14),
    0 14px 34px rgba(0,0,0,0.40),
    0 0 28px rgba(0,160,227,0.30),
    inset 0 1px 0 rgba(255,255,255,0.14) !important;

  transform: translateY(-2px) !important;
}

div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:hover * {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

/* Clic */
div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:active {
  transform: translateY(0) !important;
}

/* Mobile */
@media (max-width: 700px) {
  div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
  + div[data-testid="stElementContainer"] {
    right: 0.75rem !important;
    bottom: 0.75rem !important;
  }

  div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
  + div[data-testid="stElementContainer"]
  .stButton > button {
    min-width: 48px !important;
    width: 48px !important;
    height: 48px !important;
    min-height: 48px !important;
    padding: 0 !important;
    font-size: 0 !important;
  }

  div[data-testid="stElementContainer"]:has(.ai-assistant-floating-anchor)
  + div[data-testid="stElementContainer"]
  .stButton > button::before {
    content: "✦";
    color: #DDF7FF !important;
    -webkit-text-fill-color: #DDF7FF !important;
    font-size: 1.15rem !important;
  }
}

</style>
""",
        unsafe_allow_html=True,
    )

def apply_streamlit_native_widget_css() -> None:
    """
    Theme global des widgets natifs Streamlit 1.61+.

    Cette fonction cible directement les widgets publics Streamlit et leurs
    wrappers BaseWeb, sans dépendre de la structure stElementContainer.
    """
    st.markdown(
        """
<style>
/* =========================================================================
   Streamlit 1.61+ — native widgets theme
   ========================================================================= */

/* Text inputs, dates, numbers and text areas */
div[data-testid="stTextInput"],
div[data-testid="stDateInput"],
div[data-testid="stNumberInput"],
div[data-testid="stTextArea"] {
  color: #F4FAFF !important;
}

div[data-testid="stTextInput"] div[data-baseweb="input"],
div[data-testid="stTextInput"] div[data-baseweb="base-input"],
div[data-testid="stDateInput"] div[data-baseweb="input"],
div[data-testid="stDateInput"] div[data-baseweb="base-input"],
div[data-testid="stNumberInput"] div[data-baseweb="input"],
div[data-testid="stNumberInput"] div[data-baseweb="base-input"],
div[data-testid="stTextArea"] textarea {
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Internal BaseWeb wrappers */
div[data-testid="stTextInput"] div[data-baseweb="input"] > div,
div[data-testid="stTextInput"] div[data-baseweb="base-input"] > div,
div[data-testid="stDateInput"] div[data-baseweb="input"] > div,
div[data-testid="stDateInput"] div[data-baseweb="base-input"] > div,
div[data-testid="stNumberInput"] div[data-baseweb="input"] > div,
div[data-testid="stNumberInput"] div[data-baseweb="base-input"] > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Native input elements */
div[data-testid="stTextInput"] input,
div[data-testid="stDateInput"] input,
div[data-testid="stNumberInput"] input,
div[data-testid="stTextArea"] textarea {
  min-height: 44px !important;
  background: transparent !important;
  background-color: transparent !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
  border: 0 !important;
  outline: 0 !important;
  box-shadow: none !important;
}

/* Placeholders */
div[data-testid="stTextInput"] input::placeholder,
div[data-testid="stDateInput"] input::placeholder,
div[data-testid="stNumberInput"] input::placeholder,
div[data-testid="stTextArea"] textarea::placeholder {
  color: rgba(244,250,255,0.46) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.46) !important;
  opacity: 1 !important;
}

/* Selectbox and multiselect */
div[data-testid="stSelectbox"] div[data-baseweb="select"],
div[data-testid="stSelectbox"] div[data-baseweb="select"] > div,
div[data-testid="stMultiSelect"] div[data-baseweb="select"],
div[data-testid="stMultiSelect"] div[data-baseweb="select"] > div {
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Selectbox text */
div[data-testid="stSelectbox"] div[data-baseweb="select"] *,
div[data-testid="stMultiSelect"] div[data-baseweb="select"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Multiselect tags */
div[data-testid="stMultiSelect"] [data-baseweb="tag"] {
  background: rgba(0,160,227,0.18) !important;
  color: #F4FAFF !important;
  border: 1px solid rgba(0,160,227,0.24) !important;
  border-radius: 999px !important;
}

div[data-testid="stMultiSelect"] [data-baseweb="tag"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Widget labels */
div[data-testid="stTextInput"] label,
div[data-testid="stDateInput"] label,
div[data-testid="stNumberInput"] label,
div[data-testid="stTextArea"] label,
div[data-testid="stSelectbox"] label,
div[data-testid="stMultiSelect"] label {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Focus */
div[data-testid="stTextInput"]:focus-within,
div[data-testid="stDateInput"]:focus-within,
div[data-testid="stNumberInput"]:focus-within,
div[data-testid="stTextArea"]:focus-within,
div[data-testid="stSelectbox"]:focus-within,
div[data-testid="stMultiSelect"]:focus-within {
  border-color: rgba(56,194,255,0.78) !important;
}

/* Date icon */
div[data-testid="stDateInput"] svg {
  color: #DDEBFA !important;
  fill: #DDEBFA !important;
  stroke: #DDEBFA !important;
}

/*
Dropdowns ouverts :
ils restent blancs volontairement afin que les options soient lisibles.
*/
div[data-baseweb="popover"],
div[data-baseweb="menu"] {
  background: #FFFFFF !important;
}

div[data-baseweb="popover"] [role="option"],
div[data-baseweb="menu"] [role="option"] {
  background: #FFFFFF !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}

div[data-baseweb="popover"] [role="option"]:hover,
div[data-baseweb="menu"] [role="option"]:hover,
div[data-baseweb="popover"] [role="option"][aria-selected="true"],
div[data-baseweb="menu"] [role="option"][aria-selected="true"] {
  background: rgba(0,160,227,0.12) !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

def apply_dependency_update_css() -> None:
    """
    Style autonome de la page de maintenance des dépendances.

    Cette fonction doit être appelée avant st.stop(), car les CSS des pages
    Home et des onglets ne sont pas appliqués lorsque les dépendances sont
    incorrectes.
    """
    st.markdown(
        """
<style>
html,
body,
[data-testid="stAppViewContainer"],
[data-testid="stApp"],
.stApp {
  min-height: 100vh !important;
  background:
    radial-gradient(
      circle at 12% 8%,
      rgba(0,160,227,0.17),
      transparent 20%
    ),
    radial-gradient(
      circle at 82% 12%,
      rgba(57,178,182,0.09),
      transparent 22%
    ),
    linear-gradient(
      180deg,
      #121A27 0%,
      #1A2534 100%
    ) !important;
  color: #EEF5FF !important;
}

[data-testid="stHeader"] {
  background: transparent !important;
}

[data-testid="stDeployButton"] {
  display: none !important;
}

#MainMenu,
footer {
  visibility: hidden !important;
}

.block-container {
  width: min(100%, 1180px) !important;
  max-width: 1180px !important;
  min-height: 100vh !important;
  margin: 0 auto !important;
  padding: 5rem 1.2rem 2rem !important;
}

/* Carte de maintenance */
.dashboard-update-card {
  position: relative;
  width: min(100%, 920px);
  margin: 0 auto 1rem;
  padding: 1.25rem 1.4rem 1.2rem;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.34);
  border-radius: 22px;
  background:
    radial-gradient(
      circle at 8% 0%,
      rgba(0,160,227,0.16),
      transparent 30%
    ),
    radial-gradient(
      circle at 92% 100%,
      rgba(57,178,182,0.10),
      transparent 28%
    ),
    linear-gradient(
      180deg,
      rgba(13,22,38,0.96),
      rgba(8,14,26,0.94)
    );
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    0 0 28px rgba(0,160,227,0.08),
    inset 0 1px 0 rgba(255,255,255,0.06);
}

.dashboard-update-card::before {
  content: "";
  position: absolute;
  inset: 0 auto 0 0;
  width: 4px;
  background: linear-gradient(180deg, #00B6ED, #39B2B6);
  box-shadow: 0 0 18px rgba(0,160,227,0.50);
}

.dashboard-update-title {
  position: relative;
  display: flex;
  align-items: center;
  gap: 0.65rem;
  color: #F4FAFF;
  font-size: 1rem;
  font-weight: 850;
  line-height: 1.25;
}

.dashboard-update-icon {
  width: 30px;
  height: 30px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 auto;
  color: #61D5F8;
  border: 1px solid rgba(56,194,255,0.44);
  border-radius: 10px;
  background: rgba(0,160,227,0.14);
  box-shadow:
    0 0 16px rgba(0,160,227,0.14),
    inset 0 1px 0 rgba(255,255,255,0.08);
}

.dashboard-update-text {
  position: relative;
  margin: 0.55rem 0 0;
  color: rgba(238,245,255,0.70);
  font-size: 0.82rem;
  line-height: 1.5;
}

.dashboard-update-list {
  position: relative;
  display: flex;
  flex-wrap: wrap;
  gap: 0.45rem 0.65rem;
  margin: 0.85rem 0 0;
  padding: 0;
  list-style: none;
}

.dashboard-update-list li {
  display: inline-flex;
  align-items: center;
  gap: 0.3rem;
  padding: 0.3rem 0.65rem;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 999px;
  background: rgba(0,160,227,0.08);
  color: rgba(244,250,255,0.84);
  font-size: 0.72rem;
}

.dashboard-update-list strong {
  color: #DDF7FF;
}

.dependency-current {
  color: #FFD38A;
}

.dependency-arrow {
  margin: 0 0.15rem;
  color: rgba(244,250,255,0.42);
}

.dependency-required {
  color: #8AF0B8;
  font-weight: 750;
}

/* Conteneur du bouton Streamlit */
.st-key-dashboard_update_action {
  width: min(100%, 360px) !important;
  margin: 0 auto !important;
}

.st-key-dashboard_update_action .stButton > button {
  min-height: 44px !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid rgba(56,194,255,0.68) !important;
  border-radius: 12px !important;
  background: linear-gradient(135deg, #00A0E3, #004F9F) !important;
  box-shadow:
    0 12px 28px rgba(0,160,227,0.20),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;
  font-size: 0.78rem !important;
  font-weight: 850 !important;
}

.st-key-dashboard_update_action .stButton > button:hover {
  background: linear-gradient(135deg, #00B6ED, #006AB8) !important;
  box-shadow:
    0 15px 34px rgba(0,160,227,0.30),
    inset 0 1px 0 rgba(255,255,255,0.12) !important;
  transform: translateY(-1px);
}

@media (max-width: 700px) {
  .block-container {
    padding-top: 2rem !important;
  }

  .dashboard-update-card {
    padding: 1rem;
  }

  .dashboard-update-list {
    flex-direction: column;
    align-items: flex-start;
  }
}
</style>
""",
        unsafe_allow_html=True,
    )

# =============================================================================
# HOME CSS
# =============================================================================
def apply_home_css() -> None:
    st.markdown(
        f"""
<style>
:root {{
  --home-content-width: 1120px;
  --home-card-height: 132px;
  --home-card-button-height: 38px;
}}

html,
body,
[data-testid="stAppViewContainer"],
.stApp {{
  background:
    radial-gradient(
      circle at 12% 8%,
      rgba(0,160,227,0.17),
      transparent 20%
    ),
    radial-gradient(
      circle at 82% 12%,
      rgba(57,178,182,0.09),
      transparent 22%
    ),
    radial-gradient(
      circle at 48% 96%,
      rgba(0,106,130,0.08),
      transparent 28%
    ),
    linear-gradient(
      180deg,
      {HOME_THEME["bg"]} 0%,
      {HOME_THEME["bg2"]} 100%
    ) !important;
  color: {HOME_THEME["text"]} !important;
}}

[data-testid="collapsedControl"],
[data-testid="stSidebarCollapsedControl"] {{
  display: none !important;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  display: none !important;
  visibility: hidden !important;
  pointer-events: none !important;
}}

.block-container {{
  max-width: 1380px;
  padding-top: 2rem;
  padding-bottom: 2.2rem;
}}

.project-credit {{
  position: fixed;
  top: 0.82rem;
  left: 0.95rem;
  z-index: 999998;
  color: rgba(255,255,255,0.68);
  font-size: 0.70rem;
  line-height: 1.1;
  letter-spacing: 0.01em;
  text-shadow: 0 0 12px rgba(255,255,255,0.05);
  user-select: none;
  pointer-events: none;
}}

/* Hero */
.hero-wrap {{
  width: min(100%, var(--home-content-width));
  margin: 0.9rem auto 1.1rem;
}}

.hero-shell {{
  position: relative;
  width: 100%;
  padding: 1.65rem 2rem 1.45rem;
  overflow: hidden;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 28px;
  background:
    linear-gradient(
      180deg,
      rgba(10,17,30,0.82),
      rgba(6,12,23,0.68)
    );
  box-shadow:
    0 24px 72px rgba(0,0,0,0.40),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(150%);
  -webkit-backdrop-filter: blur(18px) saturate(150%);
}}

.hero-shell::before {{
  content: "";
  position: absolute;
  inset: 0;
  background:
    radial-gradient(
      circle at 18% 10%,
      rgba(0,160,227,0.16),
      transparent 24%
    ),
    radial-gradient(
      circle at 82% 20%,
      rgba(57,178,182,0.09),
      transparent 20%
    ),
    linear-gradient(
      135deg,
      rgba(0,160,227,0.04),
      transparent 42%
    );
  pointer-events: none;
}}

.hero-eyebrow {{
  position: relative;
  z-index: 1;
  margin-bottom: 0.7rem;
  color: #54CBF4;
  font-size: 0.68rem;
  font-weight: 900;
  letter-spacing: 0.20em;
}}

.hero-title {{
  position: relative;
  z-index: 1;
  margin: 0;
  color: #F4FBFF;
  font-size: clamp(2.05rem, 4.7vw, 4rem);
  font-weight: 880;
  line-height: 0.98;
  letter-spacing: -0.052em;
  text-shadow: 0 0 40px rgba(0,160,227,0.16);
}}

.hero-subtitle {{
  position: relative;
  z-index: 1;
  margin: 0.85rem auto 0;
  color: rgba(238,245,255,0.68);
  font-size: 0.91rem;
  line-height: 1.5;
  letter-spacing: 0.01em;
}}

/* ============================================================
   SEARCH
   ============================================================ */

.home-search-anchor {{
  display: block;
  width: 100%;
  height: 0;
  overflow: hidden;
}}

/* Container immediately following the search anchor */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"] {{
  width: 100% !important;
  margin: 0 auto 0.85rem !important;
}}

/* Streamlit widget */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-testid="stTextInput"] {{
  width: 100% !important;
}}

/* Force every BaseWeb wrapper to remain dark */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="input"],
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="base-input"] {{
  position: relative !important;
  width: 100% !important;
  min-height: 58px !important;
  overflow: hidden !important;
  border: 1px solid rgba(0, 160, 227, 0.34) !important;
  border-radius: 18px !important;
  background:
    linear-gradient(
      180deg,
      rgba(13, 22, 38, 0.98),
      rgba(8, 15, 28, 0.96)
    ) !important;
  background-color: #0D1626 !important;
  box-shadow:
    0 16px 38px rgba(0, 0, 0, 0.28),
    inset 0 1px 0 rgba(255, 255, 255, 0.05),
    0 0 0 1px rgba(0, 160, 227, 0.04) !important;
  transition:
    border-color 0.18s ease,
    box-shadow 0.18s ease,
    transform 0.18s ease !important;
}}

/* Also remove possible white inner wrappers */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="input"] > div,
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="base-input"] > div {{
  background: transparent !important;
  background-color: transparent !important;
}}

/* Focus state */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="input"]:focus-within,
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="base-input"]:focus-within {{
  border-color: rgba(56, 194, 255, 0.78) !important;
  box-shadow:
    0 20px 46px rgba(0, 0, 0, 0.32),
    0 0 0 3px rgba(0, 160, 227, 0.11),
    0 0 24px rgba(0, 160, 227, 0.08),
    inset 0 1px 0 rgba(255, 255, 255, 0.055) !important;
  transform: translateY(-1px);
}}

/* Input text */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
input {{
  width: 100% !important;
  min-height: 56px !important;
  padding: 0 3.7rem !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;
  border: 0 !important;
  outline: 0 !important;
  background: transparent !important;
  background-color: transparent !important;
  box-shadow: none !important;
  font-size: 0.92rem !important;
  font-weight: 650 !important;
  text-align: center !important;
}}

/* Placeholder */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
input::placeholder {{
  color: rgba(221, 247, 255, 0.48) !important;
  -webkit-text-fill-color: rgba(221, 247, 255, 0.48) !important;
  text-align: center !important;
  opacity: 1 !important;
}}

/* Magnifying glass */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="input"]::before,
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="base-input"]::before {{
  content: "";
  position: absolute;
  top: 50%;
  left: 1.25rem;
  z-index: 4;
  width: 15px;
  height: 15px;
  border: 1.8px solid rgba(84, 203, 244, 0.82);
  border-radius: 50%;
  transform: translateY(-62%);
  pointer-events: none;
}}

/* Magnifying glass handle */
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="input"]::after,
div[data-testid="stElementContainer"]:has(.home-search-anchor)
+ div[data-testid="stElementContainer"]
div[data-baseweb="base-input"]::after {{
  content: "";
  position: absolute;
  top: calc(50% + 7px);
  left: calc(1.25rem + 13px);
  z-index: 4;
  width: 7px;
  height: 1.8px;
  border-radius: 999px;
  background: rgba(84, 203, 244, 0.82);
  transform: rotate(45deg);
  transform-origin: left center;
  pointer-events: none;
}}

.home-search-summary {{
  margin: 0.25rem 0 0.8rem;
  color: rgba(244, 250, 255, 0.60);
  font-size: 0.80rem;
  text-align: center;
}}

.home-search-summary strong {{
  color: #DDF7FF;
}}


/* Section headings */
.home-nav-section-header {{
  margin: 1.35rem 0 0.68rem;
  padding-left: 0.1rem;
}}

.home-nav-section-heading {{
  display: flex;
  align-items: center;
  gap: 0.65rem;
}}

.home-nav-section-icon {{
  width: 30px;
  height: 30px;
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 auto;
  color: #5DD3F8;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 10px;
  background: rgba(0,160,227,0.08);
}}

.home-nav-section-icon svg {{
  width: 16px;
  height: 16px;
}}

.home-nav-section-title {{
  color: #E8F7FF;
  font-size: 1rem;
  font-weight: 880;
  line-height: 1.2;
  letter-spacing: -0.018em;
}}

.home-nav-section-description {{
  margin-top: 0.2rem;
  padding-left: 2.6rem;
  color: rgba(244,250,255,0.50);
  font-size: 0.76rem;
  line-height: 1.35;
}}

/* Card */
.home-tool-card {{
  position: relative;
  height: var(--home-card-height);
  min-height: var(--home-card-height);
  max-height: var(--home-card-height);
  padding: 1rem 1rem 0.9rem;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.17);
  border-radius: 18px 18px 9px 9px;
  background:
    linear-gradient(
      180deg,
      rgba(13,21,35,0.88),
      rgba(8,14,26,0.82)
    );
  box-shadow:
    0 15px 36px rgba(0,0,0,0.25),
    inset 0 1px 0 rgba(255,255,255,0.035);
  transition:
    transform 0.16s ease,
    border-color 0.16s ease,
    box-shadow 0.16s ease,
    background 0.16s ease;
}}

.home-tool-card::before {{
  content: "";
  position: absolute;
  inset: 0;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.07),
      transparent 38%
    );
  pointer-events: none;
}}

.home-tool-card:hover {{
  transform: translateY(-3px);
  border-color: rgba(56,194,255,0.46);
  background:
    linear-gradient(
      180deg,
      rgba(16,26,43,0.94),
      rgba(8,15,28,0.88)
    );
  box-shadow:
    0 20px 46px rgba(0,0,0,0.32),
    0 0 0 1px rgba(0,160,227,0.06),
    0 0 24px rgba(0,160,227,0.05);
}}

.home-tool-top {{
  position: relative;
  z-index: 1;
  display: grid;
  grid-template-columns: 44px minmax(0, 1fr);
  gap: 0.78rem;
  align-items: start;
}}

.home-tool-icon {{
  width: 44px;
  height: 44px;
  display: flex;
  align-items: center;
  justify-content: center;
  color: #61D5F8;
  border: 1px solid rgba(0,160,227,0.30);
  border-radius: 13px;
  background:
    linear-gradient(
      180deg,
      rgba(0,160,227,0.15),
      rgba(0,79,159,0.10)
    );
  box-shadow:
    inset 0 1px 0 rgba(255,255,255,0.055),
    0 8px 18px rgba(0,0,0,0.12);
}}

.home-tool-svg {{
  width: 22px;
  height: 22px;
}}

.home-tool-copy {{
  min-width: 0;
}}

.home-tool-title {{
  overflow: hidden;
  color: #F4FAFF;
  font-size: 0.94rem;
  font-weight: 880;
  line-height: 1.22;
  letter-spacing: -0.012em;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

.home-tool-description {{
  display: -webkit-box;
  margin-top: 0.38rem;
  overflow: hidden;
  color: rgba(244,250,255,0.56);
  font-size: 0.76rem;
  line-height: 1.42;
  -webkit-box-orient: vertical;
  -webkit-line-clamp: 3;
}}

/* Category color accents */
.home-tool-card.tool-portfolio .home-tool-icon {{
  color: #61D5F8;
  border-color: rgba(0,160,227,0.32);
  background:
    linear-gradient(
      180deg,
      rgba(0,160,227,0.16),
      rgba(0,79,159,0.10)
    );
}}

.home-tool-card.tool-products .home-tool-icon {{
  color: #74E1D2;
  border-color: rgba(57,178,182,0.34);
  background:
    linear-gradient(
      180deg,
      rgba(57,178,182,0.16),
      rgba(0,106,130,0.09)
    );
}}

.home-tool-card.tool-market .home-tool-icon {{
  color: #AFCBFF;
  border-color: rgba(139,92,246,0.30);
  background:
    linear-gradient(
      180deg,
      rgba(139,92,246,0.14),
      rgba(69,114,150,0.10)
    );
}}

/* Attach Streamlit button to card */
div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] {{
  margin-top: -0.22rem !important;
  margin-bottom: 0.55rem !important;
}}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  min-height: var(--home-card-button-height) !important;
  height: var(--home-card-button-height) !important;
  padding: 0.35rem 0.75rem !important;
  border: 1px solid rgba(0,160,227,0.42) !important;
  border-radius: 8px 8px 17px 17px !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background:
    linear-gradient(
      135deg,
      rgba(0,160,227,0.88),
      rgba(0,79,159,0.84)
    ) !important;
  box-shadow:
    0 9px 20px rgba(0,0,0,0.17) !important;
  font-size: 0.73rem !important;
  font-weight: 820 !important;
  transition:
    background 0.16s ease,
    box-shadow 0.16s ease,
    transform 0.16s ease !important;
}}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  background:
    linear-gradient(
      135deg,
      rgba(0,182,237,1),
      rgba(0,79,159,0.98)
    ) !important;
  box-shadow:
    0 12px 25px rgba(0,160,227,0.16) !important;
}}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"]
.stButton > button:active {{
  transform: translateY(1px);
}}

/* Generic home buttons */
.stButton > button {{
  width: 100%;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid rgba(0,160,227,0.46) !important;
  border-radius: 999px !important;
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
      rgba(0,79,159,0.98)
    ) !important;
}}

/* Downdetector alert */
.downdetector-alert {{
  width: min(100%, var(--home-content-width));
  margin: 0 auto 0.70rem;
  padding: 0.42rem 0.72rem;
  overflow: hidden;
  border: 1px solid rgba(217, 119, 6, 0.62);
  border-left: 3px solid #D97706;
  border-radius: 9px;
  background:
    linear-gradient(
      135deg,
      rgba(120, 53, 15, 0.42),
      rgba(67, 30, 8, 0.34)
    );
  box-shadow:
    0 7px 18px rgba(0, 0, 0, 0.18),
    0 0 12px rgba(217, 119, 6, 0.07),
    inset 0 1px 0 rgba(255, 255, 255, 0.045);
}}

.downdetector-alert-content {{
  display: flex;
  align-items: center;
  gap: 0.52rem;
  min-height: 24px;
}}

.downdetector-alert-icon {{
  display: inline-flex;
  align-items: center;
  justify-content: center;
  flex: 0 0 22px;
  width: 22px;
  height: 22px;
  color: #FFE8B0;
  border: 1px solid rgba(251, 191, 36, 0.62);
  border-radius: 6px;
  background: rgba(217, 119, 6, 0.22);
  font-size: 0.72rem;
  font-weight: 900;
  line-height: 1;
}}

.downdetector-alert-message {{
  min-width: 0;
  padding: 0;
  overflow: hidden;
  color: #FFE8B0;
  font-size: 0.73rem;
  font-weight: 700;
  line-height: 1.25;
  text-overflow: ellipsis;
  white-space: nowrap;
}}

@media (max-width: 700px) {{
  .downdetector-alert {{
    margin-left: 0.2rem;
    margin-right: 0.2rem;
    padding: 0.40rem 0.62rem;
  }}

  .downdetector-alert-content {{
    gap: 0.45rem;
  }}

  .downdetector-alert-message {{
    font-size: 0.70rem;
  }}
}}


/* Improvement button */
.improvement-request-anchor {{
  height: 0 !important;
  overflow: hidden !important;
}}

div[data-testid="stElementContainer"]:has(.improvement-request-anchor)
+ div[data-testid="stElementContainer"] {{
  position: fixed !important;
  top: 3.05rem !important;
  left: 0.95rem !important;
  z-index: 999998 !important;
  width: auto !important;
}}

div[data-testid="stElementContainer"]:has(.improvement-request-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  width: auto !important;
  min-height: 34px !important;
  padding: 0.38rem 0.82rem !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  border: 1px solid rgba(56, 194, 255, 0.74) !important;
  border-radius: 999px !important;
  background:
    linear-gradient(
      180deg,
      rgba(0, 160, 227, 0.14),
      rgba(0, 79, 159, 0.10)
    ) !important;
  box-shadow:
    0 0 0 1px rgba(0, 160, 227, 0.08),
    0 0 18px rgba(0, 160, 227, 0.14),
    inset 0 1px 0 rgba(255, 255, 255, 0.08) !important;
  font-size: 0.73rem !important;
  font-weight: 780 !important;
  letter-spacing: 0.01em !important;
  transition:
    background 0.18s ease,
    border-color 0.18s ease,
    box-shadow 0.18s ease,
    transform 0.18s ease !important;
}}

div[data-testid="stElementContainer"]:has(.improvement-request-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border-color: #38C2FF !important;
  background:
    linear-gradient(
      135deg,
      rgba(0, 182, 237, 0.30),
      rgba(0, 79, 159, 0.22)
    ) !important;
  box-shadow:
    0 0 0 1px rgba(56, 194, 255, 0.14),
    0 0 24px rgba(0, 160, 227, 0.24),
    inset 0 1px 0 rgba(255, 255, 255, 0.10) !important;
  transform: translateY(-1px);
}}

div[data-testid="stElementContainer"]:has(.improvement-request-anchor)
+ div[data-testid="stElementContainer"]
.stButton > button:active {{
  transform: translateY(0);
  box-shadow:
    0 0 0 1px rgba(56, 194, 255, 0.12),
    0 0 14px rgba(0, 160, 227, 0.18) !important;
}}


/* Empty search */
.home-empty-search {{
  width: min(100%, 720px);
  margin: 1.2rem auto;
  padding: 1.7rem 1.4rem;
  text-align: center;
  border: 1px dashed rgba(0,160,227,0.26);
  border-radius: 20px;
  background: rgba(255,255,255,0.025);
}}

.home-empty-search-icon {{
  color: #54CBF4;
  font-size: 1.7rem;
}}

.home-empty-search-title {{
  margin-top: 0.45rem;
  color: #DDF7FF;
  font-size: 0.98rem;
  font-weight: 850;
}}

.home-empty-search-text {{
  margin-top: 0.35rem;
  color: rgba(244,250,255,0.52);
  font-size: 0.80rem;
  line-height: 1.45;
}}

/* Responsive */
@media (max-width: 900px) {{
  :root {{
    --home-card-height: 144px;
  }}

  .hero-title {{
    font-size: clamp(2rem, 7vw, 3.25rem);
  }}

  .hero-shell {{
    padding-left: 1.2rem;
    padding-right: 1.2rem;
  }}

  .home-tool-description {{
    -webkit-line-clamp: 4;
  }}
}}

/* ============================================================
   CATEGORY COLOR SYSTEM
   This block must remain at the end of the Home CSS.
   ============================================================ */

/* ------------------------------------------------------------
   PORTFOLIO MONITORING — AMUNDI BLUE
   ------------------------------------------------------------ */

.home-nav-section-header.tool-portfolio
.home-nav-section-icon {{
  color: #61D5F8;
  border-color: rgba(0, 160, 227, 0.48);
  background:
    linear-gradient(
      180deg,
      rgba(0, 160, 227, 0.20),
      rgba(0, 79, 159, 0.12)
    );
  box-shadow:
    0 0 18px rgba(0, 160, 227, 0.10),
    inset 0 1px 0 rgba(255, 255, 255, 0.06);
}}

.home-nav-section-header.tool-portfolio
.home-nav-section-title {{
  color: #DDF7FF;
}}

.home-tool-card.tool-portfolio {{
  border-color: rgba(0, 160, 227, 0.38);
  background:
    radial-gradient(
      circle at 8% 8%,
      rgba(0, 160, 227, 0.10),
      transparent 34%
    ),
    linear-gradient(
      180deg,
      rgba(13, 22, 38, 0.92),
      rgba(8, 14, 26, 0.86)
    );
  box-shadow:
    0 15px 36px rgba(0, 0, 0, 0.25),
    inset 3px 0 0 rgba(0, 160, 227, 0.72),
    inset 0 1px 0 rgba(255, 255, 255, 0.04);
}}

.home-tool-card.tool-portfolio:hover {{
  border-color: rgba(56, 194, 255, 0.76);
  box-shadow:
    0 20px 46px rgba(0, 0, 0, 0.32),
    0 0 24px rgba(0, 160, 227, 0.12),
    inset 3px 0 0 #00A0E3;
}}

.home-tool-card.tool-portfolio .home-tool-icon {{
  color: #61D5F8;
  border-color: rgba(0, 160, 227, 0.48);
  background:
    linear-gradient(
      180deg,
      rgba(0, 160, 227, 0.22),
      rgba(0, 79, 159, 0.12)
    );
}}

/* Bouton associé à une carte Portfolio */
div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-portfolio
)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  border-color: rgba(56, 194, 255, 0.68) !important;
  background:
    linear-gradient(
      135deg,
      #00A0E3,
      #004F9F
    ) !important;
  box-shadow:
    0 9px 22px rgba(0, 160, 227, 0.18) !important;
}}

div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-portfolio
)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  border-color: #61D5F8 !important;
  background:
    linear-gradient(
      135deg,
      #00B6ED,
      #006AB8
    ) !important;
  box-shadow:
    0 12px 28px rgba(0, 160, 227, 0.28) !important;
}}


/* ------------------------------------------------------------
   PRODUCTS & SALES — AQUA GREEN
   ------------------------------------------------------------ */

.home-nav-section-header.tool-products
.home-nav-section-icon {{
  color: #8AE8DC;
  border-color: rgba(57, 178, 182, 0.52);
  background:
    linear-gradient(
      180deg,
      rgba(57, 178, 182, 0.22),
      rgba(0, 106, 130, 0.12)
    );
  box-shadow:
    0 0 18px rgba(57, 178, 182, 0.11),
    inset 0 1px 0 rgba(255, 255, 255, 0.06);
}}

.home-nav-section-header.tool-products
.home-nav-section-title {{
  color: #D8FFF8;
}}

.home-tool-card.tool-products {{
  border-color: rgba(57, 178, 182, 0.40);
  background:
    radial-gradient(
      circle at 8% 8%,
      rgba(57, 178, 182, 0.11),
      transparent 34%
    ),
    linear-gradient(
      180deg,
      rgba(12, 29, 38, 0.92),
      rgba(7, 18, 27, 0.86)
    );
  box-shadow:
    0 15px 36px rgba(0, 0, 0, 0.25),
    inset 3px 0 0 rgba(57, 178, 182, 0.75),
    inset 0 1px 0 rgba(255, 255, 255, 0.04);
}}

.home-tool-card.tool-products:hover {{
  border-color: rgba(116, 225, 210, 0.78);
  box-shadow:
    0 20px 46px rgba(0, 0, 0, 0.32),
    0 0 24px rgba(57, 178, 182, 0.13),
    inset 3px 0 0 #39B2B6;
}}

.home-tool-card.tool-products .home-tool-icon {{
  color: #8AE8DC;
  border-color: rgba(57, 178, 182, 0.52);
  background:
    linear-gradient(
      180deg,
      rgba(57, 178, 182, 0.22),
      rgba(0, 106, 130, 0.12)
    );
}}

/* Bouton associé à une carte Products & Sales */
div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-products
)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  border-color: rgba(116, 225, 210, 0.64) !important;
  background:
    linear-gradient(
      135deg,
      #39B2B6,
      #006A82
    ) !important;
  box-shadow:
    0 9px 22px rgba(57, 178, 182, 0.18) !important;
}}

div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-products
)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  border-color: #8AE8DC !important;
  background:
    linear-gradient(
      135deg,
      #4CCBC5,
      #007E91
    ) !important;
  box-shadow:
    0 12px 28px rgba(57, 178, 182, 0.28) !important;
}}


/* ------------------------------------------------------------
   MARKET & INTELLIGENCE — VIOLET
   ------------------------------------------------------------ */

.home-nav-section-header.tool-market
.home-nav-section-icon {{
  color: #C4A7FF;
  border-color: rgba(139, 92, 246, 0.52);
  background:
    linear-gradient(
      180deg,
      rgba(139, 92, 246, 0.22),
      rgba(74, 48, 143, 0.13)
    );
  box-shadow:
    0 0 18px rgba(139, 92, 246, 0.12),
    inset 0 1px 0 rgba(255, 255, 255, 0.06);
}}

.home-nav-section-header.tool-market
.home-nav-section-title {{
  color: #EEE6FF;
}}

.home-tool-card.tool-market {{
  border-color: rgba(139, 92, 246, 0.40);
  background:
    radial-gradient(
      circle at 8% 8%,
      rgba(139, 92, 246, 0.11),
      transparent 34%
    ),
    linear-gradient(
      180deg,
      rgba(24, 20, 43, 0.92),
      rgba(12, 14, 29, 0.87)
    );
  box-shadow:
    0 15px 36px rgba(0, 0, 0, 0.25),
    inset 3px 0 0 rgba(139, 92, 246, 0.74),
    inset 0 1px 0 rgba(255, 255, 255, 0.04);
}}

.home-tool-card.tool-market:hover {{
  border-color: rgba(196, 167, 255, 0.78);
  box-shadow:
    0 20px 46px rgba(0, 0, 0, 0.32),
    0 0 25px rgba(139, 92, 246, 0.14),
    inset 3px 0 0 #8B5CF6;
}}

.home-tool-card.tool-market .home-tool-icon {{
  color: #C4A7FF;
  border-color: rgba(139, 92, 246, 0.52);
  background:
    linear-gradient(
      180deg,
      rgba(139, 92, 246, 0.22),
      rgba(74, 48, 143, 0.13)
    );
}}

/* Bouton associé à une carte Market & Intelligence */
div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-market
)
+ div[data-testid="stElementContainer"]
.stButton > button {{
  border-color: rgba(196, 167, 255, 0.64) !important;
  background:
    linear-gradient(
      135deg,
      #8B5CF6,
      #5B3AA8
    ) !important;
  box-shadow:
    0 9px 22px rgba(139, 92, 246, 0.19) !important;
}}

div[data-testid="stElementContainer"]:has(
  .home-tool-card.tool-market
)
+ div[data-testid="stElementContainer"]
.stButton > button:hover {{
  border-color: #C4A7FF !important;
  background:
    linear-gradient(
      135deg,
      #A579FF,
      #6947BD
    ) !important;
  box-shadow:
    0 12px 28px rgba(139, 92, 246, 0.30) !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<style>
/* Final home controls: the card itself remains the visual navigation target. */
div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button {
  width: 32px !important;
  min-width: 32px !important;
  max-width: 32px !important;
  height: 32px !important;
  min-height: 32px !important;
  margin-left: auto !important;
  padding: 0 !important;
  overflow: hidden !important;
  border: 1px solid rgba(150,184,240,0.32) !important;
  border-radius: 50% !important;
  background: rgba(107,139,205,0.24) !important;
  box-shadow: none !important;
  font-size: 0 !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button span,
div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button p {
  display: none !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button::before {
  content: "→";
  display: block !important;
  color: #F4F7FF !important;
  -webkit-text-fill-color: #F4F7FF !important;
  font-size: 1.05rem !important;
  line-height: 29px !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button:hover {
  border-color: #79A7FF !important;
  background: #4387FF !important;
}

.alphix-home-topbar div[data-testid="stTextInput"] div[data-baseweb="input"],
.alphix-home-topbar div[data-testid="stTextInput"] div[data-baseweb="base-input"] {
  min-height: 36px !important;
  background: #101A31 !important;
  border: 1px solid rgba(104,139,207,0.32) !important;
  border-radius: 9px !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    # =========================================================================
    # HOME NATIVE WIDGETS — STREAMLIT 1.61+
    # =========================================================================
    st.markdown(
        """
<style>
/* Recherche Home : ciblage direct du widget Streamlit */
div[data-testid="stTextInput"] {
  width: 100% !important;
}

/* Conteneur BaseWeb */
div[data-testid="stTextInput"] div[data-baseweb="input"],
div[data-testid="stTextInput"] div[data-baseweb="base-input"] {
  position: relative !important;
  width: 100% !important;
  min-height: 58px !important;
  overflow: hidden !important;

  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 18px !important;

  background:
    linear-gradient(
      180deg,
      rgba(13,22,38,0.98),
      rgba(8,15,28,0.96)
    ) !important;
  background-color: #0D1626 !important;

  box-shadow:
    0 16px 38px rgba(0,0,0,0.28),
    inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

/* Wrappers internes */
div[data-testid="stTextInput"] div[data-baseweb="input"] > div,
div[data-testid="stTextInput"] div[data-baseweb="base-input"] > div,
div[data-testid="stTextInput"] div[data-baseweb="input"] > div > div,
div[data-testid="stTextInput"] div[data-baseweb="base-input"] > div > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Champ HTML input */
div[data-testid="stTextInput"] input {
  width: 100% !important;
  min-height: 56px !important;
  box-sizing: border-box !important;

  padding: 0 3.7rem !important;

  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #38C2FF !important;

  border: 0 !important;
  outline: 0 !important;
  background: transparent !important;
  background-color: transparent !important;
  box-shadow: none !important;

  font-size: 0.92rem !important;
  font-weight: 650 !important;
  text-align: center !important;
}

/* Placeholder */
div[data-testid="stTextInput"] input::placeholder {
  color: rgba(221,247,255,0.48) !important;
  -webkit-text-fill-color: rgba(221,247,255,0.48) !important;
  text-align: center !important;
  opacity: 1 !important;
}

/* Focus */
div[data-testid="stTextInput"] div[data-baseweb="input"]:focus-within,
div[data-testid="stTextInput"] div[data-baseweb="base-input"]:focus-within {
  border-color: rgba(56,194,255,0.78) !important;
  box-shadow:
    0 20px 46px rgba(0,0,0,0.32),
    0 0 0 3px rgba(0,160,227,0.11),
    0 0 24px rgba(0,160,227,0.08),
    inset 0 1px 0 rgba(255,255,255,0.055) !important;
}

/* Icône de recherche */
div[data-testid="stTextInput"] div[data-baseweb="input"]::before,
div[data-testid="stTextInput"] div[data-baseweb="base-input"]::before {
  content: "";
  position: absolute;
  top: 50%;
  left: 1.25rem;
  z-index: 4;

  width: 15px;
  height: 15px;

  border: 1.8px solid rgba(84,203,244,0.82);
  border-radius: 50%;

  transform: translateY(-62%);
  pointer-events: none;
}

/* Manche de l'icône de recherche */
div[data-testid="stTextInput"] div[data-baseweb="input"]::after,
div[data-testid="stTextInput"] div[data-baseweb="base-input"]::after {
  content: "";
  position: absolute;
  top: calc(50% + 7px);
  left: calc(1.25rem + 13px);
  z-index: 4;

  width: 7px;
  height: 1.8px;

  border-radius: 999px;
  background: rgba(84,203,244,0.82);

  transform: rotate(45deg);
  transform-origin: left center;
  pointer-events: none;
}
</style>
""",
        unsafe_allow_html=True,
    )

# =============================================================================
# TAB CSS
# =============================================================================
def apply_tab_css() -> None:
    st.markdown(
        f"""
<style>
html,
body,
[data-testid="stAppViewContainer"],
.stApp {{
  background: {TAB_THEME["bg"]} !important;
  color: {TAB_THEME["text"]} !important;
}}

.block-container {{
  max-width: 1400px;
  padding-top: 1.2rem;
  padding-bottom: 2rem;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  visibility: visible !important;
  opacity: 1 !important;
  transform: none !important;
  background: #FFFFFF !important;
  border-right: 1px solid rgba(16,24,40,0.08);
}}

section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span {{
  color: #101828 !important;
}}


section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: {TAB_THEME["primary_dark"]} !important;
}}

[data-testid="stSidebar"] hr {{
  border-color: rgba(16,24,40,0.10) !important;
}}

[data-testid="stHeader"] {{
  background: transparent !important;
}}

.stButton > button {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid {TAB_THEME["primary_dark"]} !important;
  border-radius: 12px !important;
  background: {TAB_THEME["primary"]} !important;
  font-weight: 650 !important;
}}

.stButton > button:hover {{
  background: {TAB_THEME["primary_dark"]} !important;
}}

section[data-testid="stSidebar"] .stButton > button,
section[data-testid="stSidebar"] button[kind="primary"],
section[data-testid="stSidebar"] button[kind="secondary"] {{
  width: 100% !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid #004F9F !important;
  border-radius: 12px !important;
  background: #009EE0 !important;
  box-shadow: 0 8px 20px rgba(0,160,227,0.14) !important;
}}

section[data-testid="stSidebar"] .stButton > button:hover,
section[data-testid="stSidebar"] button[kind="primary"]:hover,
section[data-testid="stSidebar"] button[kind="secondary"]:hover {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background: #004F9F !important;
}}

div[data-testid="stPills"] button {{
  border-radius: 999px !important;
}}

div[data-testid="stPills"] button[aria-pressed="true"],
div[data-testid="stPills"] button[aria-selected="true"] {{
  color: #FFFFFF !important;
  border-color: {TAB_THEME["primary_dark"]} !important;
  background: {TAB_THEME["primary"]} !important;
}}

.kpi-card {{
  padding: 16px 18px;
  border: 1px solid {TAB_THEME["card_border"]};
  border-radius: 16px;
  background: #FFFFFF;
  box-shadow: 0 6px 18px rgba(16,24,40,0.06);
}}

.kpi-label {{
  color: {TAB_THEME["muted"]};
  font-size: 0.85rem;
}}

.kpi-value {{
  color: {TAB_THEME["text"]};
  font-size: 1.55rem;
  font-weight: 750;
}}

.kpi-sub {{
  color: {TAB_THEME["muted2"]};
  font-size: 0.85rem;
}}

.section-title {{
  color: {TAB_THEME["primary_dark"]};
  font-size: 1.05rem;
  font-weight: 800;
}}

.tab-credit {{
  margin: 0.15rem 0 0.6rem;
  color: rgba(16,24,40,0.62);
  font-size: 0.72rem;
}}

section[data-testid="stSidebar"]
div[data-baseweb="select"] > div {{
  min-height: 46px !important;
  color: #101828 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  background: transparent !important;
  box-shadow: 0 8px 20px rgba(16,24,40,0.08) !important;
}}

section[data-testid="stSidebar"]
div[data-baseweb="select"] * {{
  color: #101828 !important;
}}

div[data-testid="stPlotlyChart"],
div[data-testid="stPlotlyChart"] > div,
.js-plotly-plot,
.plot-container,
.svg-container {{
  background: transparent !important;
}}

button[data-testid="stSidebarCollapsedControl"],
button[data-testid="collapsedControl"],
[data-testid="stSidebarCollapsedControl"],
[data-testid="collapsedControl"] {{
  display: flex !important;
  visibility: visible !important;
  opacity: 1 !important;
  pointer-events: auto !important;
  position: fixed !important;
  top: 0.85rem !important;
  left: 0.85rem !important;
  z-index: 999999 !important;
}}
</style>
""",
        unsafe_allow_html=True,
    )

def apply_fixed_income_sidebar_override() -> None:
    """
    Override CSS spécifique à Fixed Income Monitoring.

    apply_tab_css() utilise une sidebar claire pour les onglets génériques.
    Fixed Income Monitoring utilise cependant une sidebar sombre.
    Cette règle est appliquée après apply_tab_css() afin d'être prioritaire.
    """
    st.markdown(
        """
<style>
/* =========================================================================
   Fixed Income Monitoring — dark sidebar override
   ========================================================================= */

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  background:
    linear-gradient(
      180deg,
      rgba(10,16,28,0.96),
      rgba(8,12,22,0.94)
    ) !important;
  background-color: #0B1220 !important;
}

/* Labels et textes de la sidebar */
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] [data-testid="stWidgetLabel"] {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Selectbox */
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"],
section[data-testid="stSidebar"]
div[data-testid="stSelectbox"]
div[data-baseweb="select"] > div {
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Date input et text input */
section[data-testid="stSidebar"]
div[data-testid="stDateInput"]
div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-testid="stDateInput"]
div[data-baseweb="base-input"],
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="input"],
section[data-testid="stSidebar"]
div[data-testid="stTextInput"]
div[data-baseweb="base-input"] {
  min-height: 46px !important;
  background: #0E1422 !important;
  background-color: #0E1422 !important;
  border: 1px solid rgba(0,160,227,0.38) !important;
  border-radius: 12px !important;
  box-shadow:
    0 10px 26px rgba(0,0,0,0.20),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}

/* Inputs internes */
section[data-testid="stSidebar"]
div[data-testid="stDateInput"] input,
section[data-testid="stSidebar"]
div[data-testid="stTextInput"] input {
  min-height: 44px !important;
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
div[data-baseweb="select"] > div > div,
section[data-testid="stSidebar"]
div[data-baseweb="input"] > div,
section[data-testid="stSidebar"]
div[data-baseweb="base-input"] > div {
  background: transparent !important;
  background-color: transparent !important;
}

/* Texte affiché dans les widgets */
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
section[data-testid="stSidebar"] input::placeholder {
  color: rgba(244,250,255,0.46) !important;
  -webkit-text-fill-color: rgba(244,250,255,0.46) !important;
  opacity: 1 !important;
}

/* Icône du date picker */
section[data-testid="stSidebar"]
div[data-testid="stDateInput"] svg {
  color: #DDEBFA !important;
  fill: #DDEBFA !important;
  stroke: #DDEBFA !important;
}

/* Menus ouverts : blanc lisible volontairement */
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
div[data-baseweb="popover"] [role="option"]:hover {
  background: rgba(0,160,227,0.12) !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}
</style>
""",
        unsafe_allow_html=True,
    )


def apply_market_data_css() -> None:
    st.markdown(
        """
<style>
div[data-testid="stSegmentedControl"] {
  padding: 0.18rem !important;
  border: 1px solid rgba(255,255,255,0.14) !important;
  border-radius: 14px !important;
  background: #000000 !important;
  box-shadow: 0 10px 28px rgba(0,0,0,0.35) !important;
}

div[data-testid="stSegmentedControl"] button,
div[data-testid="stSegmentedControl"] [role="radio"] {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 0 !important;
  border-radius: 10px !important;
  background: #000000 !important;
  font-weight: 650 !important;
}

div[data-testid="stSegmentedControl"] button:hover,
div[data-testid="stSegmentedControl"] [role="radio"]:hover {
  background: #111111 !important;
}

div[data-testid="stSegmentedControl"] button[aria-selected="true"],
div[data-testid="stSegmentedControl"] button[aria-pressed="true"],
div[data-testid="stSegmentedControl"] [role="radio"][aria-checked="true"] {
  color: #FF4D4D !important;
  -webkit-text-fill-color: #FF4D4D !important;
  background: #111111 !important;
  box-shadow:
    inset 0 0 0 1px rgba(255,77,77,0.35) !important;
  font-weight: 800 !important;
}
</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# HOME NAVIGATION
# =============================================================================
def _navigation_item_matches(
    item: dict[str, str],
    search_text: str,
) -> bool:
    query = " ".join(
        str(search_text or "")
        .lower()
        .strip()
        .split()
    )

    if not query:
        return True

    searchable_text = " ".join(
        [
            item.get("title", ""),
            item.get("description", ""),
            item.get("category", ""),
            item.get("keywords", ""),
        ]
    ).lower()

    return all(
        token in searchable_text
        for token in query.split()
    )


def _category_css_class(
    category: str,
) -> str:
    mapping = {
        "Portfolio Monitoring": "tool-portfolio",
        "Products & Sales": "tool-products",
        "Market & Intelligence": "tool-market",
    }

    return mapping.get(
        category,
        "tool-portfolio",
    )


def _render_navigation_tile(
    item: dict[str, str],
    *,
    key_prefix: str,
) -> None:
    category_class = _category_css_class(
        item.get("category", "")
    )

    tile_class = (
        f"home-tool-card {category_class}"
    )

    title = html_lib.escape(
        item["title"]
    )

    description = html_lib.escape(
        item["description"]
    )

    icon_svg = _module_icon_svg(
        item.get("icon", "document")
    )

    card_html = (
        f'<div class="{tile_class}">'
        '<div class="home-tool-top">'
        f'<div class="home-tool-icon">{icon_svg}</div>'
        '<div class="home-tool-copy">'
        f'<div class="home-tool-title">{title}</div>'
        f'<div class="home-tool-description">{description}</div>'
        "</div>"
        "</div>"
        "</div>"
    )


    st.markdown(
        card_html,
        unsafe_allow_html=True,
    )

    st.button(
        f"Open {item['title']}",
        key=f"{key_prefix}_{item['key']}",
        use_container_width=True,
        on_click=request_tab,
        args=(item["key"],),
    )


def _render_navigation_section(
    *,
    title: str,
    description: str,
    icon_name: str,
    items: list[dict[str, str]],
    key_prefix: str,
    columns_per_row: int = 3,
) -> None:
    if not items:
        return

    safe_title = html_lib.escape(title)
    safe_description = html_lib.escape(description)

    # Ajoute tool-portfolio, tool-products ou tool-market
    # à l'en-tête de la section.
    category_class = _category_css_class(title)

    icon_svg = _module_icon_svg(icon_name)

    section_header_html = (
        f'<div class="home-nav-section-header {category_class}">'
        '<div class="home-nav-section-heading">'
        f'<div class="home-nav-section-icon">{icon_svg}</div>'
        f'<div class="home-nav-section-title">{safe_title}</div>'
        "</div>"
        f'<div class="home-nav-section-description">{safe_description}</div>'
        "</div>"
    )

    st.markdown(
        section_header_html,
        unsafe_allow_html=True,
    )

    # Des lignes explicites garantissent les mêmes dimensions
    # et le même alignement pour toutes les cartes.
    for row_start in range(
        0,
        len(items),
        columns_per_row,
    ):
        row_items = items[
            row_start : row_start + columns_per_row
        ]

        columns = st.columns(
            columns_per_row,
            gap="medium",
        )

        for column_index, column in enumerate(columns):
            if column_index >= len(row_items):
                with column:
                    st.empty()
                continue

            item = row_items[column_index]

            with column:
                _render_navigation_tile(
                    item,
                    key_prefix=key_prefix,
                )


def _render_home_search() -> str:
    """
    Render the dashboard search field.

    The visible label is integrated directly into the search field
    through its placeholder.
    """
    return st.text_input(
        "Find a tool",
        key="home_navigation_search_input",
        placeholder=(
            "Find a tool, feature, benchmark, flow or market indicator..."
        ),
        label_visibility="collapsed",
    )


def render_home_navigation(
    search_text: str = "",
) -> None:
    # A centred content column guarantees that titles, search and cards
    # share exactly the same left and right edges.
    content_column = st.container()

    with content_column:

        filtered_items = [
            item
            for item in NAV_ITEMS
            if _navigation_item_matches(
                item,
                search_text,
            )
        ]

        if search_text.strip():
            result_count = len(
                filtered_items
            )
            suffix = (
                "s"
                if result_count != 1
                else ""
            )

            st.markdown(
                (
                    '<div class="home-search-summary">'
                    f"{result_count} result{suffix} for "
                    f"<strong>{html_lib.escape(search_text.strip())}</strong>"
                    "</div>"
                ),
                unsafe_allow_html=True,
            )

            if not filtered_items:
                st.markdown(
                    (
                        '<div class="home-empty-search">'
                        '<div class="home-empty-search-icon">⌕</div>'
                        '<div class="home-empty-search-title">'
                        "No matching tool"
                        "</div>"
                        '<div class="home-empty-search-text">'
                        "Try performance, benchmark, flows, product, "
                        "market or calendar."
                        "</div>"
                        "</div>"
                    ),
                    unsafe_allow_html=True,
                )
                return

            _render_navigation_section(
                title="Search Results",
                description="Dashboard modules matching your search.",
                icon_name="analysis",
                items=filtered_items,
                key_prefix="home_search",
                columns_per_row=4,
            )
            return

        for group in NAV_GROUPS:
            group_items = [
                item
                for item in NAV_ITEMS
                if item.get("category")
                == group["key"]
            ]

            group_key = (
                group["key"]
                .lower()
                .replace(" ", "_")
                .replace("&", "and")
            )

            _render_navigation_section(
                title=group["title"],
                description=group["description"],
                icon_name=group["icon"],
                items=group_items,
                key_prefix=f"home_group_{group_key}",
                columns_per_row=4,
            )

def render_ai_assistant_floating_button() -> None:
    """
    Affiche le bouton flottant d'accès à l'AI Assistant.

    Le bouton est volontairement séparé de NAV_ITEMS :
    l'AI Assistant est une action persistante et non une carte de navigation
    affichée dans la Home.
    """
    st.markdown(
        '<div class="ai-assistant-floating-anchor"></div>',
        unsafe_allow_html=True,
    )

    st.button(
        "✦ AI Dashboard Studio",
        key="global_ai_assistant_button",
        use_container_width=False,
        on_click=request_tab,
        args=(AI_ASSISTANT_TAB,),
    )

def apply_alphix_home_css() -> None:
    st.markdown(
        """
<style>
:root {
  --alphix-bg: #080F1F;
  --alphix-sidebar: #0B1427;
  --alphix-card: #111C35;
  --alphix-card-hover: #172542;
  --alphix-border: rgba(104, 139, 207, 0.24);
  --alphix-text: #F4F7FF;
  --alphix-muted: #9AA9C4;
  --alphix-blue: #4387FF;
  --alphix-cyan: #22D3C5;
  --alphix-purple: #9165FF;
}

html, body, [data-testid="stAppViewContainer"], .stApp {
  background: var(--alphix-bg) !important;
  color: var(--alphix-text) !important;
}

[data-testid="stHeader"] { background: transparent !important; }
#MainMenu, footer { display: none !important; }

.block-container {
  max-width: 1480px !important;
  padding: 0.65rem 1.05rem 2rem !important;
}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  width: 215px !important;
  min-width: 215px !important;
  max-width: 215px !important;
  background: var(--alphix-sidebar) !important;
  border-right: 1px solid rgba(104,139,207,0.18) !important;
  box-shadow: 10px 0 35px rgba(0,0,0,0.18) !important;
}

section[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
  padding: 0.85rem 0.72rem 1.2rem !important;
}

section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div {
  color: var(--alphix-text) !important;
}

.alphix-sidebar-brand {
  display: flex;
  align-items: center;
  gap: 0.65rem;
  padding: 0.35rem 0.28rem 1.1rem;
  border-bottom: 1px solid rgba(104,139,207,0.16);
}

.alphix-sidebar-brand img {
  width: 42px;
  height: 42px;
  object-fit: contain;
}

.alphix-sidebar-brand-mark {
  width: 42px;
  height: 42px;
  display: flex;
  align-items: center;
  justify-content: center;
  border-radius: 12px;
  color: #FFFFFF;
  font-size: 1.15rem;
  font-weight: 900;
  background: linear-gradient(135deg,#4387FF,#22D3C5);
}

.alphix-sidebar-name {
  color: #FFFFFF !important;
  font-size: 1.34rem;
  font-weight: 900;
  line-height: 1;
}

.alphix-sidebar-caption {
  margin-top: 0.26rem;
  color: #8495B2 !important;
  font-size: 0.56rem;
  font-weight: 800;
  letter-spacing: 0.14em;
}

.alphix-sidebar-section {
  margin: 1.28rem 0 0.42rem;
  padding: 0 0.65rem;
  color: #FFFFFF !important;
  font-size: 0.90rem;
  font-weight: 850;
}

.alphix-sidebar-section span {
  color: #7789A9 !important;
  font-size: 0.67rem;
  font-weight: 500;
}

section[data-testid="stSidebar"] .stButton > button {
  min-height: 42px !important;
  margin: 0.14rem 0 !important;
  padding: 0.56rem 0.82rem !important;
  border: 1px solid transparent !important;
  border-radius: 9px !important;
  background: transparent !important;
  color: #C4D0E4 !important;
  -webkit-text-fill-color: #C4D0E4 !important;
  box-shadow: none !important;
  font-size: 0.88rem !important;
  font-weight: 650 !important;
  text-align: left !important;
}

section[data-testid="stSidebar"] .stButton > button:hover {
  border-color: rgba(67,135,255,0.28) !important;
  background: rgba(67,135,255,0.12) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
  border-color: rgba(67,135,255,0.75) !important;
  background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow: 0 7px 18px rgba(67,135,255,0.20) !important;
}

.alphix-home-topbar {
  display: flex;
  align-items: center;
  gap: 0.8rem;
  margin: 0 0 0.72rem;
}

.alphix-home-topbar div[data-testid="stTextInput"] {
  width: 100% !important;
}

.alphix-home-topbar div[data-baseweb="input"],
.alphix-home-topbar div[data-baseweb="base-input"] {
  min-height: 40px !important;
  background: #101A31 !important;
  border: 1px solid rgba(104,139,207,0.34) !important;
  border-radius: 10px !important;
}

.alphix-home-topbar div[data-testid="stTextInput"] input {
  min-height: 38px !important;
  padding: 0 0.9rem !important;
  color: #DCE7FA !important;
  -webkit-text-fill-color: #DCE7FA !important;
  background: transparent !important;
  text-align: left !important;
  font-size: 0.78rem !important;
}

.alphix-home-topbar div[data-testid="stTextInput"] input::placeholder {
  color: #8D9BB5 !important;
  -webkit-text-fill-color: #8D9BB5 !important;
  text-align: left !important;
}

.alphix-home-search {
  flex: 1;
  min-height: 36px;
  padding: 0.55rem 0.9rem;
  border: 1px solid rgba(104,139,207,0.28);
  border-radius: 9px;
  background: #101A31;
  color: #8D9BB5;
  font-size: 0.72rem;
}

.alphix-home-icon {
  width: 36px;
  height: 36px;
  display: flex;
  align-items: center;
  justify-content: center;
  border: 1px solid rgba(104,139,207,0.28);
  border-radius: 9px;
  background: #101A31;
  color: #C8D4EA;
}

.alphix-hero {
  position: relative;
  min-height: 164px;
  display: flex;
  align-items: center;
  overflow: hidden;
  padding: 1.55rem 2rem;
  border: 1px solid rgba(73,117,214,0.34);
  border-radius: 13px;
  background:
    radial-gradient(ellipse at 76% 115%, rgba(52,105,255,0.64), transparent 42%),
    radial-gradient(ellipse at 92% 5%, rgba(42,102,255,0.42), transparent 30%),
    linear-gradient(135deg,#101B39 0%,#0C1730 56%,#0A1227 100%);
  box-shadow: inset 0 1px 0 rgba(255,255,255,0.06);
}

.alphix-hero::after {
  content: "";
  position: absolute;
  width: 620px;
  height: 160px;
  right: -80px;
  bottom: -75px;
  border-top: 1px solid rgba(152,194,255,0.78);
  border-radius: 50%;
  transform: rotate(-8deg);
  box-shadow: 0 -12px 34px rgba(55,118,255,0.32);
}

.alphix-hero-copy { position: relative; z-index: 1; }
.alphix-hero-welcome { color: #A8B4D0; font-size: 0.88rem; }
.alphix-hero-title { margin-top: 0.25rem; color: #FFFFFF; font-size: clamp(2.45rem,4.2vw,3.45rem); font-weight: 900; letter-spacing: -0.05em; }
.alphix-hero-title span { color: #6194FF; }
.alphix-hero-subtitle { margin-top: 0.42rem; color: #A8B4D0; font-size: 1.02rem; }

.home-tool-card {
  height: 142px !important;
  min-height: 142px !important;
  max-height: 142px !important;
  padding: 0.78rem 0.85rem 0.72rem !important;
  border: 1px solid var(--alphix-border) !important;
  border-radius: 13px !important;
  background: var(--alphix-card) !important;
  box-shadow: 0 12px 26px rgba(0,0,0,0.20) !important;
}

.home-tool-card:hover { background: var(--alphix-card-hover) !important; border-color: rgba(104,154,255,0.55) !important; transform: translateY(-2px); }
.home-tool-top { grid-template-columns: 42px minmax(0,1fr) !important; gap: 0.68rem !important; }
.home-tool-icon { width: 42px !important; height: 42px !important; border-radius: 11px !important; }
.home-tool-svg { width: 22px !important; height: 22px !important; }
.home-tool-title { font-size: 0.92rem !important; line-height: 1.22 !important; }
.home-tool-description { margin-top: 0.35rem !important; color: #A9B6CC !important; font-size: 0.72rem !important; line-height: 1.38 !important; }

.home-tool-card.tool-products { border-color: rgba(34,211,197,0.28) !important; }
.home-tool-card.tool-market { border-color: rgba(145,101,255,0.30) !important; }

.home-nav-section-header { margin: 1.35rem 0 0.72rem !important; }
.home-nav-section-heading { gap: 0.62rem !important; }
.home-nav-section-icon { width: 28px !important; height: 28px !important; border: 1px solid rgba(104,139,207,0.28) !important; border-radius: 8px !important; background: rgba(67,135,255,0.10) !important; }
.home-nav-section-icon svg { width: 16px !important; height: 16px !important; }
.home-nav-section-title { font-size: 1.30rem !important; color: #FFFFFF !important; }
.home-nav-section-description { display: inline !important; margin-left: 0.68rem !important; padding-left: 0 !important; color: #93A2BA !important; font-size: 0.82rem !important; }

/* Module cards and actions — aligned with the target Alphix screenshot. */
div[data-testid="stElementContainer"]:has(.home-tool-card) {
  margin-bottom: 0 !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card) + div[data-testid="stElementContainer"] {
  position: relative !important;
  z-index: 4 !important;
  height: 0 !important;
  margin: 0 !important;
  padding: 0 !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card) + div[data-testid="stElementContainer"] .stButton {
  position: absolute !important;
  right: 0.55rem !important;
  bottom: 0.72rem !important;
  width: 30px !important;
  height: 30px !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card) + div[data-testid="stElementContainer"] .stButton > button {
  width: 30px !important;
  min-width: 30px !important;
  height: 30px !important;
  min-height: 30px !important;
  margin: 0 !important;
  padding: 0 !important;
  overflow: hidden !important;
  border: 1px solid rgba(157,184,237,0.34) !important;
  border-radius: 50% !important;
  background: rgba(92,126,194,0.30) !important;
  box-shadow: 0 4px 12px rgba(0,0,0,0.22) !important;
  color: transparent !important;
  -webkit-text-fill-color: transparent !important;
  font-size: 0 !important;
  transition: transform 0.16s ease, background 0.16s ease, border-color 0.16s ease !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card) + div[data-testid="stElementContainer"] .stButton > button::before {
  content: "→";
  display: block !important;
  color: #E7EEFF !important;
  -webkit-text-fill-color: #E7EEFF !important;
  font-size: 1rem !important;
  line-height: 27px !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card) + div[data-testid="stElementContainer"] .stButton > button:hover {
  border-color: #8EB5FF !important;
  background: #4387FF !important;
  transform: translateX(1px) !important;
  box-shadow: 0 5px 14px rgba(67,135,255,0.30) !important;
}

.home-tool-card {
  position: relative !important;
  height: 142px !important;
  min-height: 142px !important;
  max-height: 142px !important;
  padding: 0.82rem 0.84rem 0.72rem !important;
  overflow: hidden !important;
  border: 1px solid rgba(104,139,207,0.24) !important;
  border-radius: 12px !important;
  background:
    linear-gradient(145deg, rgba(22,37,70,0.96), rgba(13,25,51,0.98)) !important;
  box-shadow:
    0 10px 24px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.045) !important;
}

.home-tool-card::after {
  content: "";
  position: absolute;
  right: -42px;
  bottom: -56px;
  width: 210px;
  height: 112px;
  border: 1px solid rgba(76,132,255,0.18);
  border-radius: 50%;
  transform: rotate(-12deg);
  box-shadow: 0 -12px 28px rgba(45,105,255,0.08);
  pointer-events: none;
}

.home-tool-card:hover {
  border-color: rgba(104,154,255,0.62) !important;
  background: linear-gradient(145deg, rgba(27,47,87,0.98), rgba(15,31,63,0.98)) !important;
  transform: translateY(-2px) !important;
  box-shadow:
    0 14px 30px rgba(0,0,0,0.30),
    0 0 0 1px rgba(67,135,255,0.10) !important;
}

.home-tool-top {
  position: relative !important;
  z-index: 1 !important;
  grid-template-columns: 42px minmax(0,1fr) !important;
  gap: 0.68rem !important;
}

.home-tool-icon {
  width: 42px !important;
  height: 42px !important;
  border-radius: 11px !important;
  background: linear-gradient(145deg, #2E6FEA, #183C91) !important;
  border-color: rgba(97,154,255,0.58) !important;
}

.home-tool-svg { width: 22px !important; height: 22px !important; }
.home-tool-title { font-size: 1.08rem !important; line-height: 1.22 !important; }
.home-tool-description { margin-top: 0.34rem !important; color: #A9B6CC !important; font-size: 0.86rem !important; line-height: 1.42 !important; }
.home-nav-section-title { font-size: 1.48rem !important; }
.home-nav-section-description { font-size: 0.94rem !important; }
.alphix-hero-welcome { font-size: 0.98rem !important; }
.alphix-hero-subtitle { font-size: 1.10rem !important; }
.alphix-sidebar-section { font-size: 0.86rem !important; }

.home-tool-card.tool-products .home-tool-icon {
  background: linear-gradient(145deg, #20B9B0, #126E78) !important;
  border-color: rgba(93,225,211,0.58) !important;
}

.home-tool-card.tool-market .home-tool-icon {
  background: linear-gradient(145deg, #8054E8, #45258D) !important;
  border-color: rgba(178,145,255,0.58) !important;
}

@media (max-width: 700px) {
  .home-tool-card {
    height: 150px !important;
    min-height: 150px !important;
    max-height: 150px !important;
  }
}

.home-search-anchor, .project-credit, .improvement-request-anchor { display: none !important; }
.project-credit-home {
  position: fixed !important;
  top: 0.72rem !important;
  left: 1.10rem !important;
  z-index: 999999 !important;
  margin: 0 !important;
  padding: 0.34rem 0.72rem !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  border: 1px solid rgba(165,243,252,0.42) !important;
  border-radius: 999px !important;
  background: linear-gradient(135deg, rgba(37,99,235,0.34), rgba(126,34,206,0.30)) !important;
  box-shadow: 0 0 18px rgba(56,189,248,0.22), inset 0 1px 0 rgba(255,255,255,0.18) !important;
  font-size: 0.84rem !important;
  font-weight: 900 !important;
  letter-spacing: 0.02em !important;
  line-height: 1.2 !important;
  text-shadow: 0 0 10px rgba(255,255,255,0.48), 0 0 22px rgba(56,189,248,0.34) !important;
  white-space: nowrap;
}

@media (max-width: 1100px) { .home-tool-card { height: 142px !important; min-height: 142px !important; max-height: 142px !important; } }
@media (max-width: 900px) { .home-tool-title { font-size: 0.98rem !important; } .home-tool-description { font-size: 0.82rem !important; } }
@media (max-width: 700px) { .home-tool-card { height: 150px !important; min-height: 150px !important; max-height: 150px !important; } .home-nav-section-title { font-size: 1.12rem !important; } }
@media (max-width: 700px) {
  section[data-testid="stSidebar"], div[data-testid="stSidebar"] { width: min(86vw,320px) !important; min-width: min(86vw,320px) !important; max-width: min(86vw,320px) !important; }
  .block-container { padding: 0.65rem 0.7rem 1.5rem !important; }
  section[data-testid="stSidebar"], div[data-testid="stSidebar"] { width: min(86vw,260px) !important; min-width: min(86vw,260px) !important; max-width: min(86vw,260px) !important; }
  .alphix-hero { min-height: 150px; padding: 1.2rem 1rem; }
  .alphix-hero-title { font-size: 2.1rem; }
  .alphix-hero-subtitle { font-size: 0.78rem; }
  .home-nav-section-description { display: block !important; margin: 0.18rem 0 0 0 !important; }
}
</style>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<style>
/* Final Alphix home visual corrections */
.alphix-home-icon {
  display: none !important;
}

.alphix-sidebar-section {
  margin-top: 1.05rem !important;
  padding-left: 0.42rem !important;
  font-size: 0.78rem !important;
  letter-spacing: -0.01em !important;
}

section[data-testid="stSidebar"] .stButton > button {
  min-height: 36px !important;
  margin: 0.08rem 0 !important;
  padding: 0.42rem 0.56rem !important;
  border-radius: 8px !important;
  font-size: 0.74rem !important;
}

section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
  min-height: 38px !important;
  margin-bottom: 0.38rem !important;
}

.home-tool-card.tool-portfolio {
  background:
    radial-gradient(
      ellipse at 78% 112%,
      rgba(40,91,190,0.46),
      transparent 48%
    ),
    linear-gradient(145deg,#15284D 0%,#0D1B39 58%,#0A142B 100%) !important;
}

.home-tool-card.tool-products {
  background:
    radial-gradient(
      ellipse at 76% 112%,
      rgba(25,151,151,0.42),
      transparent 48%
    ),
    linear-gradient(145deg,#123A43 0%,#0E2B35 58%,#0A202B 100%) !important;
}

.home-tool-card.tool-market {
  background:
    radial-gradient(
      ellipse at 76% 112%,
      rgba(105,67,220,0.48),
      transparent 48%
    ),
    linear-gradient(145deg,#211A52 0%,#17143D 58%,#100F2B 100%) !important;
}

.home-tool-card.tool-portfolio::after,
.home-tool-card.tool-products::after,
.home-tool-card.tool-market::after {
  opacity: 0.9;
}

.home-tool-card.tool-portfolio .home-tool-icon {
  background: linear-gradient(145deg,#2E6FEA,#183C91) !important;
}

.home-tool-card.tool-products .home-tool-icon {
  background: linear-gradient(145deg,#20B9B0,#126E78) !important;
}

.home-tool-card.tool-market .home-tool-icon {
  background: linear-gradient(145deg,#8054E8,#45258D) !important;
}

/* Native module navigation buttons: centered circular arrow. */
div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button {
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  line-height: 1 !important;
}

div[data-testid="stElementContainer"]:has(.home-tool-card)
+ div[data-testid="stElementContainer"] .stButton > button::before {
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  width: 30px !important;
  height: 30px !important;
  line-height: 30px !important;
  transform: translateY(-1px) !important;
}

/* Keep the persistent AI access button visible on Home. */
.st-key-alphix_ai_assistant_button button {
  border-color: rgba(145,101,255,0.52) !important;
  background: linear-gradient(135deg,#5840B7,#30236F) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

def render_home_sidebar() -> None:
    sidebar_icons = {
        "Analysis": "▥",
        "Performance": "⌁",
        "Fixed Income Monitoring": "◷",
        "Flows": "⇄",
        "PTF Engagement": "▤",
        "Attribution": "▥",
        "ID Cards": "▣",
        "Range Overview": "◈",
        "Competitors": "♧",
        "1 Pager": "▤",
        "Market Data V2 Beta": "◎",
        "Business Intelligence": "♧",
        "Economic Calendar": "▣",
        "Market Update": "▤",
    }

    with st.sidebar:
        brand_col, brand_text_col = st.columns([0.65, 1.35], gap="small")

        with brand_col:
            if ALPHIX_LOGO_PATH.is_file():
                st.image(str(ALPHIX_LOGO_PATH), width=42)
            else:
                st.markdown(
                    '<div class="alphix-sidebar-brand-mark">A</div>',
                    unsafe_allow_html=True,
                )

        with brand_text_col:
            st.markdown(
                '<div class="alphix-sidebar-name">Alphix</div>'
                '<div class="alphix-sidebar-caption">FIXED INCOME INTELLIGENCE</div>',
                unsafe_allow_html=True,
            )

        st.button(
            "⌂  Home",
            key="alphix_home_button",
            type="primary",
            use_container_width=True,
            on_click=request_tab,
            args=(HOME_TAB,),
        )

        ai_button_column, tools_button_column = st.columns(
            [1.55, 1],
            gap="small",
        )

        with ai_button_column:
            st.button(
                "✦  AI Dashboard Studio",
                key="alphix_ai_assistant_button",
                use_container_width=True,
                on_click=request_tab,
                args=(AI_ASSISTANT_TAB,),
            )

        with tools_button_column:
            st.button(
                "⚙  Tools",
                key="alphix_tools_button",
                use_container_width=True,
                on_click=request_tab,
                args=(TOOLS_TAB,),
            )

        for group in NAV_GROUPS:
            group_items = [
                item
                for item in NAV_ITEMS
                if item.get("category") == group["key"]
            ]

            st.markdown(
                f'<div class="alphix-sidebar-section">'
                f'{html_lib.escape(group["title"])} '
                '<span>⌄</span></div>',
                unsafe_allow_html=True,
            )

            for item in group_items:
                icon = sidebar_icons.get(item["key"], "◇")
                st.button(
                    f"{icon}  {item['title']}",
                    key=f"alphix_sidebar_{item['key']}",
                    use_container_width=True,
                    on_click=request_tab,
                    args=(item["key"],),
                )


def render_home_page() -> None:
    apply_alphix_home_css()

    # La barre supérieure de recherche est supprimée afin de conserver
    # une interface plus claire et plus lisible sur écran.
    search_text = ""

    st.markdown(
        '<div class="project-credit-home">'
        'Project by: Alexis Benoit / Luca Zunino'
        '</div>',
        unsafe_allow_html=True,
    )

    st.markdown(
        '<div class="alphix-hero">'
        '<div class="alphix-hero-copy">'
        '<div class="alphix-hero-welcome">Welcome to</div>'
        '<div class="alphix-hero-title">Alphix <span>Dashboard</span></div>'
        '<div class="alphix-hero-subtitle">'
        'Portfolio analytics&nbsp;&nbsp;•&nbsp;&nbsp; '
        'Product intelligence&nbsp;&nbsp;•&nbsp;&nbsp; Market insights'
        '</div>'
        '</div>'
        '</div>',
        unsafe_allow_html=True,
    )

    downdetector_message = load_downdetector_message(
        file_path=DOWNDETECTOR_FILE,
        mtime=(
            DOWNDETECTOR_FILE.stat().st_mtime
            if DOWNDETECTOR_FILE.exists()
            else 0.0
        ),
    )

    if downdetector_message.strip():
        st.markdown(
            f'<div class="downdetector-alert" role="alert">'
            f'<div class="downdetector-alert-content">'
            f'<div class="downdetector-alert-icon">!</div>'
            f'<div class="downdetector-alert-message">'
            f'{html_lib.escape(downdetector_message)}'
            f'</div></div></div>',
            unsafe_allow_html=True,
        )

    st.markdown(
        """
<style>
.home-ai-assistant-anchor {
  height: 0 !important;
  overflow: hidden !important;
}

.st-key-home_ai_assistant_before_navigation {
  width: min(100%, 470px) !important;
  margin: 0 auto 0.72rem !important;
  padding: 0 !important;
  border: 0 !important;
  border-radius: 0 !important;
  background: transparent !important;
  box-shadow: none !important;
}

.st-key-home_ai_assistant_before_navigation .stButton > button {
  position: relative !important;
  min-height: 58px !important;
  overflow: hidden !important;
  border: 1px solid rgba(165,243,252,0.78) !important;
  border-radius: 17px !important;
  background:
    radial-gradient(circle at 18% 0%, rgba(165,243,252,0.24), transparent 34%),
    linear-gradient(135deg, #2563EB, #7E22CE) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 1px rgba(56,189,248,0.12),
    0 12px 30px rgba(30,64,175,0.30),
    0 0 26px rgba(56,189,248,0.20),
    inset 0 1px 0 rgba(255,255,255,0.20) !important;
  font-size: 0.86rem !important;
  font-weight: 900 !important;
  letter-spacing: 0.025em !important;
  transition:
    transform 0.18s ease,
    border-color 0.18s ease,
    box-shadow 0.18s ease,
    background 0.18s ease !important;
}

.st-key-home_ai_assistant_before_navigation .stButton > button::before {
  content: "✦";
  display: inline-flex !important;
  align-items: center !important;
  justify-content: center !important;
  width: 29px;
  height: 29px;
  margin-right: 0.55rem;
  color: #E0FBFF !important;
  -webkit-text-fill-color: #E0FBFF !important;
  border: 1px solid rgba(224,251,255,0.68);
  border-radius: 50%;
  background: rgba(34,211,238,0.20);
  box-shadow:
    0 0 0 3px rgba(34,211,238,0.08),
    0 0 18px rgba(34,211,238,0.48);
  font-size: 1.08rem;
}

.st-key-home_ai_assistant_before_navigation .stButton > button:hover {
  transform: translateY(-2px) !important;
  border-color: #E0FBFF !important;
  background:
    radial-gradient(circle at 18% 0%, rgba(207,250,254,0.36), transparent 38%),
    linear-gradient(135deg, #1D4ED8, #9333EA) !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.18),
    0 16px 38px rgba(30,64,175,0.38),
    0 0 34px rgba(56,189,248,0.32),
    inset 0 1px 0 rgba(255,255,255,0.24) !important;
}

.st-key-home_ai_assistant_before_navigation .stButton > button * {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

.st-key-home_navigation_tools_row {
  position: relative !important;
  width: 100% !important;
  min-height: 58px !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  margin: 0 auto 1.05rem !important;
}

.st-key-home_tools_before_navigation {
  position: absolute !important;
  top: 50% !important;
  left: calc(50% + 255px) !important;
  width: fit-content !important;
  margin: 0 !important;
  padding: 0 !important;
  transform: translateY(-50%) !important;
}

@media (max-width: 760px) {
  .st-key-home_navigation_tools_row {
    min-height: 104px !important;
    flex-direction: column !important;
    gap: 0.55rem !important;
  }

  .st-key-home_tools_before_navigation {
    position: static !important;
    transform: none !important;
    margin: 0 auto !important;
  }
}

.st-key-home_tools_before_navigation .stButton > button {
  width: auto !important;
  min-width: 104px !important;
  min-height: 34px !important;
  padding: 0.36rem 0.88rem !important;
  border: 1px solid rgba(196,167,255,0.58) !important;
  border-radius: 999px !important;
  background:
    linear-gradient(135deg, rgba(139,92,246,0.38), rgba(69,48,143,0.34)) !important;
  color: #EEE6FF !important;
  -webkit-text-fill-color: #EEE6FF !important;
  box-shadow:
    0 0 0 1px rgba(139,92,246,0.08),
    0 7px 18px rgba(0,0,0,0.24),
    0 0 18px rgba(139,92,246,0.12),
    inset 0 1px 0 rgba(255,255,255,0.10) !important;
  font-size: 0.70rem !important;
  font-weight: 850 !important;
  letter-spacing: 0.02em !important;
  transition:
    transform 0.16s ease,
    border-color 0.16s ease,
    background 0.16s ease,
    box-shadow 0.16s ease !important;
}

.st-key-home_tools_before_navigation .stButton > button:hover {
  transform: translateY(-1px) !important;
  border-color: #C4A7FF !important;
  background:
    linear-gradient(135deg, rgba(139,92,246,0.72), rgba(91,58,168,0.68)) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 2px rgba(196,167,255,0.12),
    0 10px 24px rgba(0,0,0,0.30),
    0 0 24px rgba(139,92,246,0.24),
    inset 0 1px 0 rgba(255,255,255,0.14) !important;
}

.st-key-home_tools_before_navigation .stButton > button * {
  color: inherit !important;
  -webkit-text-fill-color: inherit !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    with st.container(key="home_navigation_tools_row"):
        with st.container(key="home_ai_assistant_before_navigation"):
            st.markdown(
                '<div class="home-ai-assistant-anchor"></div>',
                unsafe_allow_html=True,
            )
            st.button(
                "AI Dashboard Studio",
                key="home_ai_assistant_button",
                type="primary",
                use_container_width=True,
                on_click=request_tab,
                args=(AI_ASSISTANT_TAB,),
            )

        with st.container(key="home_tools_before_navigation"):
            st.button(
                "⚙ Tools",
                key="home_tools_button",
                use_container_width=False,
                on_click=request_tab,
                args=(TOOLS_TAB,),
            )

    render_home_navigation(search_text)

    st.markdown(
        "<div style='height:0.6rem;'></div>",
        unsafe_allow_html=True,
    )

    _, request_column = st.columns([5, 1.35])

    with request_column:
        st.markdown(
            '<div class="improvement-request-anchor"></div>',
            unsafe_allow_html=True,
        )

        if st.button(
            "✦ Suggest an improvement",
            key="home_improvement_request",
            use_container_width=True,
        ):
            render_improvement_request_form()

    if st.session_state.pop(
        "_improvement_request_saved",
        False,
    ):
        toast = getattr(st, "toast", None)

        if callable(toast):
            toast(
                "Your request has been recorded. Thank you!",
                icon="✅",
            )
        else:
            st.success(
                "Your request has been recorded. Thank you!"
            )


# =============================================================================
# TAB SIDEBAR
# =============================================================================
def render_tab_sidebar() -> None:
    st.sidebar.markdown(
        (
            '<div class="tab-credit">'
            "Project by: Alexis Benoit / Luca Zunino"
            "</div>"
        ),
        unsafe_allow_html=True,
    )

    st.sidebar.title("Settings")
    st.sidebar.divider()

    st.sidebar.button(
        "Back to Home",
        use_container_width=True,
        key="sb_home_btn",
        type="primary",
        on_click=request_tab,
        args=(HOME_TAB,),
    )


# =============================================================================
# APP START
# =============================================================================
if "_dashboard_initialized" not in st.session_state:
    st.session_state[
        "_dashboard_initialized"
    ] = True

pending_tab = st.session_state.pop(
    "_current_tab",
    None,
)

if pending_tab:
    current_tab = pending_tab
else:
    current_tab = get_query_param(
        "tab",
        HOME_TAB,
    )

if (
    current_tab not in NAV_KEYS
    and current_tab not in {
        HOME_TAB,
        AI_ASSISTANT_TAB,
    }
):
    current_tab = HOME_TAB

if "_usage_event_id" not in st.session_state:
    st.session_state[
        "_usage_event_id"
    ] = str(uuid.uuid4())

if not st.session_state.get(
    "_usage_tracked",
    False,
):
    tracking_success = track_dashboard_launch(
        USAGE_DB_PATH,
        event_id=st.session_state[
            "_usage_event_id"
        ],
        selected_tab=current_tab,
    )

    if tracking_success:
        st.session_state[
            "_usage_tracked"
        ] = True

st.session_state[
    "_current_tab_display"
] = current_tab

set_query_param(
    "tab",
    current_tab,
)

apply_global_css()
if current_tab not in {
    HOME_TAB,
    AI_ASSISTANT_TAB,
}:
    render_ai_assistant_floating_button()
DEPENDENCY_MISMATCHES = check_dashboard_dependencies()

if DEPENDENCY_MISMATCHES:
    apply_dependency_update_css()
    render_dependency_update_banner(
        DEPENDENCY_MISMATCHES
    )
    st.stop()

if current_tab != HOME_TAB:
    try:
        import_dashboard_modules(current_tab)
    except Exception as exc:
        st.error(
            "A dashboard module could not be loaded."
        )
        st.exception(exc)
        st.stop()

if current_tab == HOME_TAB:
    apply_home_css()
    apply_streamlit_native_widget_css()
    render_home_page()

else:
    apply_tab_css()
    apply_streamlit_native_widget_css()

    nav_transition = st.session_state.pop(
        "_nav_transition",
        False,
    )

    if (
        nav_transition
        and current_tab != AI_ASSISTANT_TAB
    ):
        render_page_loading_overlay(
            current_tab
        )

    render_tab_sidebar()

    if current_tab == AI_ASSISTANT_TAB:
        render_ai_assistant_tab()

    elif current_tab == TOOLS_TAB:
        render_tools_tab()

    elif current_tab == "Analysis":
        render_analysis_tab(
            funds_dir=FUNDS_DIR,
            catalog=CATALOG,
            theme=TAB_THEME,
            amundi_colors=AMUNDI_COLORS,
            ui_pills_multiselect=ui_pills_multiselect,
            ensure_file_exists=ensure_file_exists,
            remote_perf_enabled=REMOTE_PERF_ENABLED,
            remote_perf_url_template=REMOTE_PERF_URL_TEMPLATE,
            remote_perf_verify_ssl=REMOTE_PERF_VERIFY_SSL,
            remote_perf_debug_urls=REMOTE_PERF_DEBUG_URLS,
            remote_perf_show_raw_tables=REMOTE_PERF_SHOW_RAW_TABLES,
        )

    elif current_tab == "PTF Engagement":
        render_issuer_analysis_tab()

    elif current_tab == "Attribution":
        render_attribution_tab()

    elif current_tab == "ID Cards":
        render_id_cards_tab()

    elif current_tab == "Competitors":
        render_competitors_tab()

    elif current_tab == "Business Intelligence":
        render_business_intelligence_tab()

    elif current_tab == "Range Overview":
        render_range_overview_tab()

    elif current_tab == "Economic Calendar":
        render_economic_calendar_tab(
            calendar_path=ECONOMIC_CALENDAR_FILE,
            flags_dir=ECONOMIC_CALENDAR_FLAGS_DIR,
        )
    elif current_tab == "Market Update":
        render_market_update_tab()

    elif current_tab == "Market Data V2 Beta":
        render_market_data_v2_tab()

    elif current_tab == "Flows":
        os.environ[
            "CUBE_ACTIVE_TAB"
        ] = "Flows"
        render_cube_tab()

    elif current_tab == "1 Pager":
        render_one_pager_tab(
            theme=TAB_THEME,
            amundi_colors=AMUNDI_COLORS,
        )
    elif current_tab == "Fixed Income Monitoring":
        apply_fixed_income_sidebar_override()

        render_fixed_income_monitoring_tab(
            source_path=FIXED_INCOME_MONITORING_FILE,
        )

    elif current_tab == "Performance":
        render_performance_tab(
            theme=TAB_THEME,
            amundi_colors=AMUNDI_COLORS,
        )
        

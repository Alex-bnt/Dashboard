# file: market_update_tab.py
from __future__ import annotations

import html
import os
import re
from dataclasses import dataclass
from pathlib import Path

import pandas as pd
import streamlit as st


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

DEFAULT_MARKET_UPDATE_DIR = (
    DATA_DIR / "Market Update"
)

MARKET_UPDATE_DIR = Path(
    os.environ.get(
        "MARKET_UPDATE_DIR",
        str(DEFAULT_MARKET_UPDATE_DIR),
    )
).resolve()

MARKET_UPDATE_FILENAME_PATTERN = re.compile(
    r"^(?P<year>\d{4})\.(?P<month>\d{2})\.(?P<day>\d{2})(?:.*)\.md$",
    flags=re.IGNORECASE,
)

DATE_FORMAT_DISPLAY = "%d/%m/%Y"


# =============================================================================
# DATA MODEL
# =============================================================================

@dataclass(frozen=True)
class MarketUpdateFile:
    path: Path
    update_date: pd.Timestamp

    @property
    def display_date(self) -> str:
        return self.update_date.strftime(DATE_FORMAT_DISPLAY)

    @property
    def display_label(self) -> str:
        return f"{self.display_date} — {self.path.name}"


# =============================================================================
# HELPERS
# =============================================================================

def _file_mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except OSError:
        return 0.0


def _parse_date_from_filename(filename: str) -> pd.Timestamp | None:
    """
    Extrait une date au début du nom du fichier.

    Format attendu :
        YYYY.MM.DD...
        Exemple : 2026.08.31 - Market Update.md
    """
    match = MARKET_UPDATE_FILENAME_PATTERN.match(filename)

    if not match:
        return None

    try:
        parsed = pd.Timestamp(
            year=int(match.group("year")),
            month=int(match.group("month")),
            day=int(match.group("day")),
        )
    except ValueError:
        return None

    return parsed.normalize()


def _read_markdown_file(path: Path) -> str:
    """
    Lit un fichier Markdown en UTF-8 avec fallback Windows-1252.
    """
    try:
        return path.read_text(
            encoding="utf-8-sig",
        )
    except UnicodeDecodeError:
        return path.read_text(
            encoding="cp1252",
        )


def _clean_markdown_content(content: str) -> str:
    """
    Nettoie le contenu Markdown avant affichage.

    Les éléments techniques suivants sont supprimés :
    - la ligne DATE : YYYY.MM.DD ;
    - le premier titre H1 "Morning Meeting Keynotes".

    Le titre est déjà affiché dans le bandeau supérieur avec la date.
    """
    content = str(content or "")

    # Normalisation des retours à la ligne Windows / Mac.
    content = (
        content
        .replace("\r\n", "\n")
        .replace("\r", "\n")
    )

    # Suppression de la ligne technique DATE.
    content = re.sub(
        r"^\s*DATE\s*:\s*\d{4}[.-]\d{2}[.-]\d{2}\s*\n*",
        "",
        content,
        count=1,
        flags=re.IGNORECASE,
    )

    # Suppression du titre H1 présent dans le fichier Markdown.
    # Formats pris en charge :
    # # Morning Meeting Keynotes
    # # Morning Meeting Keynotes - 2026.08.28
    content = re.sub(
        r"^\s*#\s+Morning Meeting Keynotes(?:\s*[-–—:]\s*[^\n]+)?\s*\n*",
        "",
        content,
        count=1,
        flags=re.IGNORECASE,
    )

    # Suppression des lignes vides restantes en début de fichier.
    content = re.sub(
        r"^\s*\n+",
        "",
        content,
    )

    # Évite une accumulation excessive de lignes vides.
    content = re.sub(
        r"\n{4,}",
        "\n\n\n",
        content,
    )

    return content.strip()


def _render_markdown_content(content: str) -> None:
    """
    Rend le contenu Markdown dans un conteneur aligné avec le hero.
    """
    cleaned_content = _clean_markdown_content(content)

    if not cleaned_content:
        st.info(
            "The selected Market Update file is empty."
        )
        return

    with st.container(
        key="market_update_content",
    ):
        st.markdown(
            cleaned_content,
            unsafe_allow_html=False,
        )


# =============================================================================
# FILE DISCOVERY
# =============================================================================

@st.cache_data(show_spinner=False, ttl=60)
def find_market_update_files(
    directory_str: str,
    directory_mtime: float,
) -> list[MarketUpdateFile]:
    """
    Recherche tous les fichiers Markdown dont le nom commence par YYYY.MM.DD.

    Les fichiers sont triés du plus récent au plus ancien.
    """
    del directory_mtime  # Utilisé pour invalider le cache.

    directory = Path(directory_str)

    if not directory.exists():
        raise FileNotFoundError(
            f"Market Update folder not found: {directory}"
        )

    if not directory.is_dir():
        raise NotADirectoryError(
            f"Market Update path is not a folder: {directory}"
        )

    discovered: list[MarketUpdateFile] = []

    for path in directory.iterdir():
        if not path.is_file():
            continue

        if path.name.startswith("~$"):
            continue

        if path.suffix.lower() != ".md":
            continue

        parsed_date = _parse_date_from_filename(path.name)

        if parsed_date is None:
            continue

        discovered.append(
            MarketUpdateFile(
                path=path,
                update_date=parsed_date,
            )
        )

    discovered.sort(
        key=lambda item: (
            item.update_date,
            _file_mtime(item.path),
            item.path.name.lower(),
        ),
        reverse=True,
    )

    return discovered


@st.cache_data(show_spinner=False)
def load_market_update_content(
    path_str: str,
    mtime: float,
) -> str:
    """
    Charge le contenu d'un fichier Markdown.

    Le mtime permet de recharger automatiquement le fichier lorsqu'il
    est modifié sur le lecteur réseau.
    """
    del mtime  # Utilisé pour invalider le cache.

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Market Update file not found: {path}"
        )

    if not path.is_file():
        raise FileNotFoundError(
            f"Market Update path is not a file: {path}"
        )

    return _read_markdown_file(path)


# =============================================================================
# CSS
# =============================================================================

def apply_market_update_css() -> None:
    st.markdown(
        """
<style>
/* =========================================================================
   Market Update page
   ========================================================================= */

html,
body,
[data-testid="stAppViewContainer"],
.stApp {
  background:
    radial-gradient(
      circle at 12% 8%,
      rgba(0,160,227,0.16),
      transparent 21%
    ),
    radial-gradient(
      circle at 82% 12%,
      rgba(57,178,182,0.10),
      transparent 22%
    ),
    radial-gradient(
      circle at 50% 96%,
      rgba(0,106,130,0.08),
      transparent 28%
    ),
    linear-gradient(
      180deg,
      #0B1220 0%,
      #111B2D 100%
    ) !important;
  color: #F4FAFF !important;
}

[data-testid="stHeader"] {
  background: transparent !important;
}

.block-container {
  max-width: 1440px;
  padding-top: 1rem;
  padding-bottom: 6.5rem;
}

.market-update-disclaimer {
  position: fixed !important;
  right: 1rem !important;
  bottom: 1rem !important;
  left: 1rem !important;
  z-index: 2147483000 !important;
  width: min(100% - 2rem, 1240px) !important;
  margin: 0 auto !important;
  padding: 1rem 1.35rem !important;
  color: #FFFFFF !important;
  border: 2px solid rgba(255,107,107,0.86) !important;
  border-left: 7px solid #FF4D4D !important;
  border-radius: 14px !important;
  background:
    linear-gradient(
      135deg,
      rgba(111,22,35,0.99),
      rgba(63,14,25,0.99)
    ) !important;
  box-shadow:
    0 14px 40px rgba(0,0,0,0.52),
    0 0 30px rgba(255,77,77,0.18),
    inset 0 1px 0 rgba(255,255,255,0.12) !important;
  font-size: 0.94rem !important;
  font-weight: 800 !important;
  line-height: 1.5 !important;
  text-align: center !important;
  letter-spacing: 0.01em !important;
  pointer-events: none !important;
}

.market-update-disclaimer strong {
  color: #FFFFFF !important;
  font-weight: 950 !important;
}

@media (max-width: 700px) {
  .market-update-disclaimer {
    right: 0.55rem !important;
    bottom: 0.55rem !important;
    left: 0.55rem !important;
    width: calc(100% - 1.1rem) !important;
    padding: 0.78rem 0.85rem !important;
    font-size: 0.78rem !important;
  }
}

/* Main content aligned with the hero */
div.st-key-market_update_content {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
  padding-left: 0 !important;
  padding-right: 0 !important;
}

/* Sidebar */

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

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {
  color: #DDEBFA !important;
}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {
  min-height: 46px !important;
  background: rgba(14,20,34,0.98) !important;
  border: 1px solid rgba(0,160,227,0.34) !important;
  border-radius: 12px !important;
}

section[data-testid="stSidebar"] div[data-baseweb="select"] *,
section[data-testid="stSidebar"] input {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

/* Hero */

.market-update-hero {
  width: min(100%, 1160px);
  margin: 0.2rem auto 1.1rem;
  padding: 1.55rem 1.5rem 1.35rem;
  text-align: center;
  border: 1px solid rgba(0,160,227,0.24);
  border-radius: 28px;
  background:
    radial-gradient(
      circle at 20% 20%,
      rgba(0,160,227,0.18),
      transparent 22%
    ),
    radial-gradient(
      circle at 80% 20%,
      rgba(57,178,182,0.10),
      transparent 20%
    ),
    linear-gradient(
      180deg,
      rgba(11,17,30,0.90),
      rgba(7,13,25,0.72)
    );
  box-shadow:
    0 24px 72px rgba(0,0,0,0.44),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}

.market-update-hero-title {
  margin: 0;
  color: #F4FBFF;
  font-size: clamp(2rem, 5vw, 4rem);
  font-weight: 900;
  line-height: 0.98;
  letter-spacing: -0.05em;
  text-shadow: 0 0 40px rgba(0,160,227,0.16);
}

.market-update-hero-subtitle {
  margin-top: 0.65rem;
  color: rgba(238,245,255,0.68);
  font-size: 0.94rem;
  line-height: 1.5;
}

/* Main Markdown panel */

.market-update-content {
  padding: 1.45rem 1.65rem 1.75rem;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 20px;
  background:
    linear-gradient(
      180deg,
      rgba(13,20,34,0.96),
      rgba(8,13,24,0.93)
    );
  box-shadow:
    0 20px 56px rgba(0,0,0,0.34),
    inset 0 1px 0 rgba(255,255,255,0.035);
}

/* =========================================================================
   Markdown typography
   ========================================================================= */

/* Main title: 40–48 px */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h1 {
  margin: 0 0 1.45rem;
  padding-bottom: 0.75rem;
  color: #EAF2F8;
  border-bottom: 2px solid rgba(0,160,227,0.42);
  font-size: clamp(40px, 3.2vw, 48px);
  font-weight: 900;
  line-height: 1.10;
  letter-spacing: -0.035em;
  text-align: left;
}

/* Main sections: 28–32 px */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h2 {
  margin: 2.15rem 0 0.95rem;
  padding: 0.60rem 0.85rem;
  color: #EAF2F8;
  border-left: 4px solid #00A0E3;
  border-radius: 0 10px 10px 0;
  background:
    linear-gradient(
      90deg,
      rgba(0,160,227,0.16),
      rgba(0,160,227,0.025)
    );
  font-size: clamp(28px, 2.3vw, 32px);
  font-weight: 850;
  line-height: 1.18;
  letter-spacing: -0.025em;
  text-align: left;
}

/* Subsections: 22–25 px */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h3 {
  margin: 1.55rem 0 0.70rem;
  padding-bottom: 0.32rem;
  color: #B8CBE0;
  border-bottom: 1px solid rgba(184,203,224,0.34);
  font-size: clamp(22px, 1.8vw, 25px);
  font-weight: 850;
  line-height: 1.25;
  letter-spacing: -0.015em;
  text-align: left;
}

/* Optional lower heading levels */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h4,
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h5,
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] h6 {
  margin: 1.15rem 0 0.50rem;
  color: #B8CBE0;
  font-size: 20px;
  font-weight: 800;
  line-height: 1.30;
  text-align: left;
}

/* Current text: 18–20 px and justified */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] p,
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] li {
  color: rgba(244,250,255,0.92);
  font-size: clamp(18px, 1.25vw, 20px);
  line-height: 1.68;
  text-align: justify;
  text-justify: inter-word;
}

/* Paragraph spacing */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] p {
  margin: 0.75rem 0;
}

/* Lists */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] ul,
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] ol {
  margin-top: 0.55rem;
  margin-bottom: 1rem;
  padding-left: 1.55rem;
}

div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] li {
  margin: 0.42rem 0;
}

/* Emphasis */
div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] strong {
  color: #EAF2F8;
  font-weight: 850;
}

div.st-key-market_update_content
div[data-testid="stMarkdownContainer"] em {
  color: #B8CBE0;
}

.market-update-content strong {
  color: #FFFFFF;
  font-weight: 850;
}

.market-update-content em {
  color: #A6F5E9;
}

.market-update-content a {
  color: #38C2FF;
  text-decoration: none;
  font-weight: 750;
}

.market-update-content a:hover {
  color: #9BE4FF;
  text-decoration: underline;
}

/* Markdown tables */

.market-update-content table {
  width: 100%;
  margin: 1rem 0 1.25rem;
  border-collapse: separate;
  border-spacing: 0;
  overflow: hidden;
  border: 1px solid rgba(0,160,227,0.22);
  border-radius: 12px;
  color: #F4FAFF;
  font-size: 0.84rem;
}

.market-update-content thead th {
  padding: 0.65rem 0.75rem;
  background:
    linear-gradient(
      180deg,
      rgba(0,79,159,0.72),
      rgba(0,50,110,0.62)
    );
  color: #FFFFFF;
  font-weight: 850;
  text-align: left;
}

.market-update-content tbody td {
  padding: 0.62rem 0.75rem;
  border-top: 1px solid rgba(255,255,255,0.065);
  vertical-align: top;
}

.market-update-content tbody tr:nth-child(even) td {
  background: rgba(255,255,255,0.025);
}

/* Citations */

.market-update-content blockquote {
  margin: 0.9rem 0;
  padding: 0.65rem 0.95rem;
  border-left: 4px solid #39B2B6;
  border-radius: 0 10px 10px 0;
  background: rgba(57,178,182,0.09);
  color: rgba(244,250,255,0.74);
}

/* Code */

.market-update-content pre {
  margin: 0.85rem 0;
  padding: 0.9rem 1rem;
  overflow-x: auto;
  border: 1px solid rgba(0,160,227,0.18);
  border-radius: 12px;
  background: rgba(3,8,17,0.78);
  color: #DDF7FF;
  font-size: 0.82rem;
}

.market-update-content code {
  color: #9BE4FF;
}

/* Horizontal separators */

.market-update-content hr {
  margin: 1.35rem 0;
  border: 0;
  border-top: 1px solid rgba(0,160,227,0.20);
}

/* Responsive */

@media (max-width: 800px) {
  div.st-key-market_update_content {
    width: 100% !important;
    max-width: 100% !important;
  }

  div.st-key-market_update_content
  div[data-testid="stMarkdownContainer"] h1 {
    font-size: 40px;
  }

  div.st-key-market_update_content
  div[data-testid="stMarkdownContainer"] h2 {
    font-size: 28px;
  }

  div.st-key-market_update_content
  div[data-testid="stMarkdownContainer"] h3 {
    font-size: 22px;
  }

  div.st-key-market_update_content
  div[data-testid="stMarkdownContainer"] p,
  div.st-key-market_update_content
  div[data-testid="stMarkdownContainer"] li {
    font-size: 18px;
    line-height: 1.60;
  }
}
</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# RENDERING
# =============================================================================

def _render_hero(title: str) -> None:
    safe_title = html.escape(
        title,
        quote=True,
    )

    st.markdown(
        f"""
<div class="market-update-hero">
  <div class="market-update-hero-title">
    {safe_title}
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _render_sidebar(
    files: list[MarketUpdateFile],
) -> MarketUpdateFile:
    """
    Affiche uniquement les dates disponibles dans la sidebar.
    """
    current_file_path = st.session_state.get(
        "market_update_selected_file_path",
        str(files[0].path),
    )

    available_paths = {
        str(item.path)
        for item in files
    }

    if current_file_path not in available_paths:
        current_file_path = str(files[0].path)

    selected_file = next(
        item
        for item in files
        if str(item.path) == current_file_path
    )

    with st.sidebar:
        st.divider()
        st.subheader("Market Update")

        selected_file = st.selectbox(
            "Publication date",
            options=files,
            index=files.index(selected_file),
            format_func=lambda item: (
                item.update_date.strftime("%Y.%m.%d")
            ),
            key="market_update_selected_file",
        )

    st.session_state[
        "market_update_selected_file_path"
    ] = str(selected_file.path)

    return selected_file


def render_market_update_tab() -> None:
    """
    Renderer public du nouvel onglet Market Update.

    Le fichier le plus récent est sélectionné automatiquement.
    L'utilisateur peut ensuite choisir une autre date dans la sidebar.
    """
    apply_market_update_css()

    try:
        directory_mtime = _file_mtime(
            MARKET_UPDATE_DIR
        )

        files = find_market_update_files(
            str(MARKET_UPDATE_DIR),
            directory_mtime,
        )

    except Exception as exc:
        st.error(
            "Unable to find Market Update files."
        )
        st.code(
            str(MARKET_UPDATE_DIR)
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    if not files:
        st.warning(
            "No valid Markdown file was found. "
            "Expected filename format: YYYY.MM.DD....md"
        )
        st.code(
            str(MARKET_UPDATE_DIR)
        )
        return

    # Le premier fichier est le plus récent.
    selected_file = _render_sidebar(files)

    # Titre dynamique basé sur la date du fichier sélectionné.
    _render_hero(
        f"Morning Meeting Keynotes - "
        f"{selected_file.update_date:%Y.%m.%d}"
    )

    st.markdown(
        """
<div class="market-update-disclaimer" role="note" aria-label="Confidentiality disclaimer">
  The information provided may be inaccurate, does not represent Amundi’s views, and is <strong>STRICTLY CONFIDENTIAL</strong> and for internal use only—<strong>MUST NOT BE SHARED EXTERNALLY</strong>.
</div>
""",
        unsafe_allow_html=True,
    )

    try:
        content = load_market_update_content(
            str(selected_file.path),
            _file_mtime(selected_file.path),
        )

    except Exception as exc:
        st.error(
            "Unable to read the selected Market Update file: "
            f"{selected_file.path.name}"
        )

        with st.expander(
            "Technical details",
            expanded=False,
        ):
            st.exception(exc)

        return

    # Important :
    # ne pas ouvrir puis fermer une balise HTML dans deux appels
    # st.markdown() différents. Cela créait une barre vide.
    _render_markdown_content(content)


# =============================================================================
# STANDALONE EXECUTION
# =============================================================================

if __name__ == "__main__":
    st.set_page_config(
        page_title="Market Update",
        layout="wide",
        initial_sidebar_state="expanded",
    )

    render_market_update_tab()

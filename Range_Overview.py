# file: Range_Overview.py
from __future__ import annotations

import html
import os
import re
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import streamlit as st
import json

import streamlit.components.v1 as components


# =============================================================================
# CONFIG
# =============================================================================

PROJECT_DIR = Path(
    os.environ.get(
        "DASHBOARD_PROJECT_DIR",
        str(Path(__file__).resolve().parent),
    )
).resolve()

RANGE_DATA_DIR = Path(
    os.environ.get(
        "RANGE_DATA_DIR",
        str(PROJECT_DIR / "data" / "Range Overview"),
    )
).resolve()

DEFAULT_MAPPING_FILE = Path(
    os.environ.get(
        "RANGE_OVERVIEW_FILE",
        str(RANGE_DATA_DIR / "projet mapping.xlsx"),
    )
).resolve()

DEFAULT_SHEET_NAME = os.environ.get(
    "RANGE_OVERVIEW_SHEET",
    "Sheet2",
)

DEFAULT_RANKING_SHEET_NAME = os.environ.get(
    "RANGE_OVERVIEW_RANKING_SHEET",
    "Sheet4",
)


# =============================================================================
# THEME
# =============================================================================
THEME: dict[str, str] = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "primary_soft": "#38C2FF",
    "accent": "#39B2B6",
    "accent_dark": "#0F5B73",
    "chart_secondary": "#9BC4E8",
    "success": "#33C481",
    "warning": "#F59E0B",
    "danger": "#FF6B6B",
    "bg": "#0B1220",
    "bg2": "#111B2D",
    "panel": "rgba(11, 17, 30, 0.78)",
    "panel2": "rgba(15, 22, 36, 0.86)",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.72)",
    "muted2": "rgba(244,250,255,0.58)",
    "card_border": "rgba(0, 160, 227, 0.18)",
    "card_border_strong": "rgba(0, 160, 227, 0.36)",
    "grid": "rgba(255,255,255,0.10)",
    "shadow": "0 24px 70px rgba(0,0,0,0.42)",
    "shadow2": "0 12px 28px rgba(0,0,0,0.24)",
}

GAMME_ORDER = ["Standard", "Select", "Responsible", "Climate"]
ASSET_CLASS_ORDER = [
    "Short Term",
    "Standard",
    "Smart Solutions",
    "Ultra Short-Term Bond",
    "Govies",
    "Aggregate",
    "Short Credit",
    "Investment Grade",
    "High Yield",
    "Subordinated",
    "Securitisation",
    "Securitization",
    "Income",
    "Absolute Return",
    "Low Duration",
    "Cash solutions",
]

GROUP_HEADER_MAP = {
    "Standard": "INVEST IN ALL ECONOMIC ACTIVITIES",
    "Select": "INVEST IN ALL ECONOMIC ACTIVITIES",
    "Responsible": "INVEST IN FOSSIL FREE ECONOMIC ACTIVITIES",
    "Climate": "INVEST IN FOSSIL FREE ECONOMIC ACTIVITIES",
}

GAMME_COLOR_MAP = {
    "Standard": "#2E86DE",
    "Select": "#0B5E7C",
    "Responsible": "#226A67",
    "Climate": "#14532D",
}
# file: Range_Overview.py
LADDER_MONEY_MARKET_ORDER = [
    "Short-Term",
    "Standard",
    "Smart Solutions",
    "USTB",
]

LADDER_FIXED_INCOME_ORDER = [
    "Govies",
    "Aggregate",
    "Investment Grade Short Term",
    "Investment Grade",
    "Subordinated Bond",
    "High Yield",
]


LADDER_ORDER = LADDER_MONEY_MARKET_ORDER + LADDER_FIXED_INCOME_ORDER

LADDER_GROUPS = {
    "Money Market": LADDER_MONEY_MARKET_ORDER,
    "Fixed Income Range": LADDER_FIXED_INCOME_ORDER,
}

LADDER_TOP_TARGET_MAP = {
    "Short-Term": 560,
    "Standard": 510,
    "Smart Solutions": 450,
    "USTB": 430,
    "Govies": 285,
    "Aggregate": 275,
    "Investment Grade Short Term": 170,
    "Investment Grade": 200,
    "Subordinated Bond":45,
    "High Yield": 10,
}




LADDER_AXIS_LABELS = {
    "Short-Term": "1 Month",
    "Standard": "3 Months",
    "Smart Solutions": "6 Months",
    "USTB": "1 Year",
    "Govies": "",
    "Aggregate": "",
    "Investment Grade Short Term":"",
    "Investment Grade": "",
    "Subordinated Bond":"",
    "High Yield": "",
}

LADDER_ASSET_CLASS_MAP = {
    "Cash Solutions Short-Term": "Short-Term",
    "Cash Solutions Standard": "Standard",
    "Smart Return Solutions": "Smart Solutions",
    "USTB": "USTB",
}


# =============================================================================
# HELPERS
# =============================================================================
def _clean_text(v: Any) -> str:
    if v is None:
        return ""
    if isinstance(v, float) and np.isnan(v):
        return ""
    s = str(v).replace("\xa0", " ").strip()
    s = re.sub(r"\s+", " ", s)
    if s.lower() in {"nan", "none", "nat"}:
        return ""
    return s


def _norm_key(v: Any) -> str:
    return _clean_text(v).lower()


def _safe_int(v: Any) -> int | None:
    if v is None or (isinstance(v, float) and np.isnan(v)):
        return None
    try:
        return int(float(v))
    except Exception:
        s = _clean_text(v)
        m = re.search(r"-?\d+", s)
        return int(m.group(0)) if m else None


def _normalize_morningstar(v: Any) -> str:
    s = _clean_text(v)
    if not s:
        return ""

    if s in {"0", "0.0"}:
        return ""

    # cas Excel actuel : ««««
    count = s.count("«")
    if count > 0:
        return "★" * count

    # cas déjà en étoiles
    count = s.count("★")
    if count > 0:
        return "★" * count

    # cas numérique éventuel : 4 / 5
    n = _safe_int(s)
    if n is not None and n > 0:
        return "★" * n

    return s


def _is_blank(v: Any) -> bool:
    return _clean_text(v) == ""


def _benchmark_flag(v: Any) -> str:
    return "Yes" if _clean_text(v) else "No"


def _holding_period_sort_key(v: Any) -> tuple[int, Any]:
    s = _clean_text(v)
    if not s:
        return (2, "")
    m = re.search(r"(\d+(?:[.,]\d+)?)", s)
    if m:
        try:
            return (0, float(m.group(1).replace(",", ".")))
        except Exception:
            pass
    return (1, s.lower())


def _ordered_unique(values: list[str], preferred_order: list[str]) -> list[str]:
    cleaned = [_clean_text(v) for v in values if _clean_text(v)]
    seen = set()
    cleaned_unique = []
    for v in cleaned:
        if v not in seen:
            cleaned_unique.append(v)
            seen.add(v)

    out = [v for v in preferred_order if v in seen]
    rest = sorted([v for v in cleaned_unique if v not in out], key=lambda x: x.lower())
    return out + rest


def _grouped_gamme_columns(gammes: list[str]) -> list[tuple[str, list[str]]]:
    grouped: dict[str, list[str]] = {}
    for g in gammes:
        top = GROUP_HEADER_MAP.get(g, "OTHER")
        grouped.setdefault(top, []).append(g)
    return list(grouped.items())


def _map_ladder_asset_class(value: Any) -> str:
    s = _clean_text(value)
    if not s:
        return ""

    s_norm = _norm_key(s)
    s_norm = s_norm.replace("-", " ")

    # Exact / quasi exact mapping
    mapping_norm = {
        _norm_key(k).replace("-", " "): v
        for k, v in LADDER_ASSET_CLASS_MAP.items()
    }
    if s_norm in mapping_norm:
        return mapping_norm[s_norm]

    # Keyword mapping for money market
    if "cash solutions" in s_norm and "short" in s_norm:
        return "Short-Term"

    if "cash solutions" in s_norm and "standard" in s_norm:
        return "Standard"

    if "smart" in s_norm and "return" in s_norm:
        return "Smart Solutions"

    if "ustb" in s_norm:
        return "USTB"

    if "ultra" in s_norm and "short" in s_norm and "bond" in s_norm:
        return "USTB"

    # Fixed income passthrough
    return s



# file: Range_Overview.py



def _display_fund_name(name: str, region: str) -> str:
    region_key = _norm_key(region)
    if region_key == "global":
        cls = "range-fund-name range-fund-global"
    elif region_key in {"emerging", "em"}:
        cls = "range-fund-name range-fund-emerging"
    else:
        cls = "range-fund-name"
    return f"<span class='{cls}'>{html.escape(name)}</span>"


def _badge(text: str, cls: str = "range-badge") -> str:
    t = _clean_text(text)
    if not t:
        return ""
    return f"<span class='{cls}'>{html.escape(t)}</span>"


def _sfdr_badge(sfdr: str) -> str:
    s = _clean_text(sfdr)
    if not s:
        return ""

    s_low = s.lower()
    if "8" in s_low:
        display = "Article 8"
        return f"<span class='range-badge range-badge-sfdr8'>{html.escape(display)}</span>"
    if "9" in s_low:
        display = "Article 9"
        return f"<span class='range-badge range-badge-sfdr9'>{html.escape(display)}</span>"

    return _badge(f"SFDR {s}")



def _label_badge(label: str) -> str:
    s = _clean_text(label)
    if not s:
        return ""
    return f"<span class='range-badge range-badge-label'>{html.escape(s)}</span>"


def _metric_badge(prefix: str, value: Any) -> str:
    v = _clean_text(value)
    if not v:
        return ""
    return f"<span class='range-badge range-badge-metric'>{html.escape(prefix)} {html.escape(v)}</span>"


def _bench_badge(v: Any) -> str:
    flag = _benchmark_flag(v)
    cls = "range-badge range-badge-bench-yes" if flag == "Yes" else "range-badge range-badge-bench-no"
    return f"<span class='{cls}'>Benchmark {flag}</span>"

# file: Range_Overview.py
def _build_sidebar_filters_html(filters: list[dict]) -> str:
    """
    filters = [
        {"key": "ro_type", "label": "Type", "options": [...], "selected": [...]},
        ...
    ]
    Retourne un bloc HTML complet avec tous les dropdowns.
    """

    dropdowns_html = ""
    for f in filters:
        key      = f["key"]
        label    = f["label"]
        options  = f["options"]
        selected = f["selected"]
        selectable_options = [opt for opt in options if opt != "None"]
        n_sel    = len([opt for opt in selectable_options if opt in selected])
        n_tot    = len(selectable_options)
        all_selected = bool(options) and all(opt in selected for opt in options)

        summary = label if (n_tot == 0 or n_sel == 0 or all_selected) else f"{label} · {n_sel}"

        toggle_checked = "checked" if all_selected else ""
        items_html = f"""
<label class="sf-item sf-item-toggle-all">
  <span class="sf-checkbox-wrap">
    <input type="checkbox" data-key="{key}" value="None" data-toggle-all="true" {toggle_checked}
           onchange="onCheck(event)">
    <span class="sf-checkmark"></span>
  </span>
  <span class="sf-item-label">None</span>
</label>"""
        for opt in selectable_options:
            checked_attr = "checked" if opt in selected else ""
            esc_val  = html.escape(opt, quote=True)
            esc_disp = html.escape(opt)
            items_html += f"""
<label class="sf-item">
  <span class="sf-checkbox-wrap">
    <input type="checkbox" data-key="{key}" value="{esc_val}" {checked_attr}
           onchange="onCheck(event)">
    <span class="sf-checkmark"></span>
  </span>
  <span class="sf-item-label">{esc_disp}</span>
</label>"""

        dropdowns_html += f"""
<div class="sf-group" id="grp_{key}">
  <button class="sf-trigger" onclick="toggleDrop('{key}')" type="button">
    <span class="sf-trigger-label" id="lbl_{key}">{html.escape(summary)}</span>
    <svg class="sf-chevron" id="chev_{key}" viewBox="0 0 20 20" fill="none"
         xmlns="http://www.w3.org/2000/svg">
      <path d="M5 7.5L10 12.5L15 7.5" stroke="currentColor"
            stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>
  </button>
  <div class="sf-panel" id="panel_{key}">
    <div class="sf-items">{items_html}</div>
  </div>
</div>"""

    # Sérialiser les données pour JS
    import json as _json
    filters_json = _json.dumps([
        {"key": f["key"], "label": f["label"],
         "options": f["options"], "selected": f["selected"]}
        for f in filters
    ])

    has_active_filters = any(
        len(f["selected"]) != len(f["options"])
        for f in filters
        if f["options"]
    )


    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; margin: 0; padding: 0; }}

body {{
  font-family: "Segoe UI", Inter, Arial, sans-serif;
  background: transparent;
  padding: 0 4px 8px 4px;
  overflow-x: hidden;
}}

.sf-toolbar {{
  display: flex;
  justify-content: flex-end;
  margin-bottom: 10px;
}}

.sf-apply-btn {{
  border: 1px solid rgba(51, 196, 129, 0.45);
  background: rgba(51, 196, 129, 0.12);
  color: #F4FAFF;
  font-size: 12px;
  font-weight: 800;
  padding: 7px 10px;
  border-radius: 10px;
  cursor: pointer;
  transition: background 0.16s, border-color 0.16s, opacity 0.16s;
  margin-right: 8px;
}}

.sf-apply-btn:hover {{
  background: rgba(51, 196, 129, 0.18);
  border-color: rgba(51, 196, 129, 0.75);
}}

.sf-apply-btn[disabled] {{
  opacity: 0.45;
  cursor: not-allowed;
}}


.sf-clear-btn {{
  border: 1px solid rgba(0, 160, 227, 0.45);
  background: rgba(0, 160, 227, 0.10);
  color: #F4FAFF;
  font-size: 12px;
  font-weight: 800;
  padding: 7px 10px;
  border-radius: 10px;
  cursor: pointer;
  transition: background 0.16s, border-color 0.16s, opacity 0.16s;
}}

.sf-clear-btn:hover {{
  background: rgba(0, 160, 227, 0.18);
  border-color: rgba(0, 160, 227, 0.75);
}}

.sf-clear-btn[disabled] {{
  opacity: 0.45;
  cursor: not-allowed;
}}



/* ── Trigger button — exact match screenshot ── */
.sf-group {{
  margin-bottom: 8px;
  position: relative;
}}

.sf-trigger {{
  width: 100%;
  min-height: 46px;
  background: transparent;
  border: 1px solid rgba(0, 160, 227, 0.45);
  border-radius: 12px;
  color: #F4FAFF;
  font-size: 14px;
  font-weight: 400;
  padding: 0 14px;
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 10px;
  cursor: pointer;
  transition: border-color 0.18s, background 0.18s;
  outline: none;
  text-align: left;
}}

.sf-trigger:hover {{
  border-color: rgba(0, 160, 227, 0.80);
  background: rgba(0, 160, 227, 0.04);
}}

.sf-trigger-label {{
  flex: 1;
  white-space: nowrap;
  overflow: hidden;
  text-overflow: ellipsis;
  color: #F4FAFF;
}}

.sf-chevron {{
  width: 16px;
  height: 16px;
  flex-shrink: 0;
  color: rgba(244,250,255,0.55);
  transition: transform 0.22s cubic-bezier(.4,0,.2,1);
}}

.sf-group.open .sf-chevron {{
  transform: rotate(180deg);
}}

/* ── Dropdown panel ── */
.sf-panel {{
  display: none;
  background: rgba(10, 15, 26, 0.97);
  border: 1px solid rgba(0, 160, 227, 0.30);
  border-radius: 12px;
  margin-top: 4px;
  overflow: hidden;
  box-shadow: 0 16px 40px rgba(0,0,0,0.60);
  animation: sfFadeIn 0.16s ease;
}}

.sf-group.open .sf-panel {{
  display: block;
}}

@keyframes sfFadeIn {{
  from {{ opacity: 0; transform: translateY(-6px); }}
  to   {{ opacity: 1; transform: translateY(0); }}
}}

.sf-items {{
  padding: 6px 0;
  max-height: 220px;
  overflow-y: auto;
}}

.sf-items::-webkit-scrollbar {{
  width: 4px;
}}
.sf-items::-webkit-scrollbar-track {{
  background: transparent;
}}
.sf-items::-webkit-scrollbar-thumb {{
  background: rgba(0,160,227,0.30);
  border-radius: 4px;
}}

/* ── Checkbox row ── */
.sf-item {{
  display: flex;
  align-items: center;
  gap: 10px;
  padding: 7px 14px;
  cursor: pointer;
  transition: background 0.12s;
  border-radius: 0;
}}

.sf-item:hover {{
  background: rgba(0, 160, 227, 0.10);
}}

.sf-checkbox-wrap {{
  position: relative;
  width: 16px;
  height: 16px;
  flex-shrink: 0;
}}

.sf-checkbox-wrap input {{
  position: absolute;
  opacity: 0;
  width: 0;
  height: 0;
}}

.sf-checkmark {{
  position: absolute;
  inset: 0;
  border: 1.5px solid rgba(0,160,227,0.55);
  border-radius: 4px;
  background: transparent;
  transition: background 0.14s, border-color 0.14s;
}}

.sf-checkbox-wrap input:checked + .sf-checkmark {{
  background: #00A0E3;
  border-color: #00A0E3;
}}

.sf-checkbox-wrap input:checked + .sf-checkmark::after {{
  content: "";
  position: absolute;
  left: 4px;
  top: 1px;
  width: 5px;
  height: 9px;
  border: 2px solid #fff;
  border-top: none;
  border-left: none;
  transform: rotate(45deg);
}}

.sf-item-label {{
  color: rgba(244,250,255,0.88);
  font-size: 13px;
  font-weight: 400;
  line-height: 1.3;
  user-select: none;
}}

.sf-item:hover .sf-item-label {{
  color: #F4FAFF;
}}
</style>
</head>
<body>

<div class="sf-toolbar">
  <button
    class="sf-apply-btn"
    type="button"
    id="sf-apply-btn"
    onclick="applyFilters()"
    disabled
  >
    Apply
  </button>

  <button
    class="sf-clear-btn"
    type="button"
    id="sf-clear-btn"
    onclick="clearAllFilters()"
  >
    Clear all
  </button>
</div>


{dropdowns_html}

<script>

(function() {{

  var STATE = {filters_json};
  var DIRTY = false;


  function updateApplyButton() {{
    var btn = document.getElementById('sf-apply-btn');
    if (!btn) return;
    btn.disabled = !DIRTY;
  }}

  window.applyFilters = function() {{
    try {{
      var payload = {{}};
      STATE.forEach(function(f) {{
        payload[f.key] = f.selected.slice();
      }});
      var message = {{type: 'range-overview-filters', filters: payload}};
      var parentFrames = window.parent.document.querySelectorAll('iframe');
      parentFrames.forEach(function(frame) {{
        try {{ frame.contentWindow.postMessage(message, '*'); }} catch(err) {{}}
      }});
      DIRTY = false;
      updateApplyButton();
      pushToParent();
    }} catch(err) {{
      console.warn('applyFilters error:', err);
    }}
  }}

  

  /* ── Toggle open/close ── */
  window.toggleDrop = function(key) {{
    var grp = document.getElementById('grp_' + key);
    var isOpen = grp.classList.contains('open');
    /* Close all */
    document.querySelectorAll('.sf-group.open').forEach(function(g) {{
      g.classList.remove('open');
    }});
    if (!isOpen) grp.classList.add('open');
  }};

  /* ── Close on outside click ── */
  document.addEventListener('click', function(e) {{
    if (!e.target.closest('.sf-group')) {{
      document.querySelectorAll('.sf-group.open').forEach(function(g) {{
        g.classList.remove('open');
      }});
    }}
  }});

  function refreshFilterUI(entry) {{
    var group = document.getElementById('grp_' + entry.key);
    if (!group) return;

    var allSelected = entry.options.length > 0 && entry.options.every(function(v) {{
      return entry.selected.indexOf(v) >= 0;
    }});

    group.querySelectorAll('input[data-key="' + entry.key + '"]').forEach(function(input) {{
      if (input.dataset.toggleAll === 'true') {{
        input.checked = allSelected;
      }} else {{
        input.checked = entry.selected.indexOf(input.value) >= 0;
      }}
    }});

    var selectedVisible = entry.selected.filter(function(v) {{ return v !== 'None'; }}).length;
    var totalVisible = entry.options.filter(function(v) {{ return v !== 'None'; }}).length;
    var lbl = document.getElementById('lbl_' + entry.key);
    if (lbl) {{
      lbl.textContent = (selectedVisible === 0 || allSelected)
        ? entry.label
        : entry.label + ' · ' + selectedVisible;
    }}
  }}

  /* ── Checkbox change → update local filter state ── */
  window.onCheck = function(e) {{
    var cb  = e.target;
    var key = cb.dataset.key;
    var val = cb.value;
    var entry = STATE.find(function(f) {{ return f.key === key; }});
    if (!entry) return;

    if (cb.dataset.toggleAll === 'true') {{
      var allSelected = entry.options.length > 0 && entry.options.every(function(v) {{
        return entry.selected.indexOf(v) >= 0;
      }});
      entry.selected = allSelected ? [] : entry.options.slice();
    }} else {{
      entry.selected = entry.selected.filter(function(v) {{ return v !== 'None'; }});
      if (cb.checked) {{
        if (entry.selected.indexOf(val) === -1) entry.selected.push(val);
      }} else {{
        entry.selected = entry.selected.filter(function(v) {{ return v !== val; }});
      }}
    }}

    refreshFilterUI(entry);
    DIRTY = true;
    updateApplyButton();
  }};

  function pushToParent() {{
    try {{
      var url = new URL(window.parent.location.href);
      STATE.forEach(function(f) {{
        url.searchParams.set(f.key, f.selected.join('|||'));
      }});
      window.parent.history.replaceState(null, '', url.toString());
    }} catch(err) {{
      console.warn('pushToParent error:', err);
    }}
  }}

  window.clearAllFilters = function() {{
    try {{
      /* reset local state to full selection */
      STATE.forEach(function(f) {{
        f.selected = f.options.slice();
      }});

      /* re-check all checkboxes */
      document.querySelectorAll('.sf-checkbox-wrap input[type="checkbox"]').forEach(function(cb) {{
        cb.checked = true;
      }});

      /* reset trigger labels */
      STATE.forEach(function(f) {{
        var lbl = document.getElementById('lbl_' + f.key);
        if (lbl) {{
          lbl.textContent = f.label;
        }}
      }});

      /* close all opened dropdowns */
      document.querySelectorAll('.sf-group.open').forEach(function(g) {{
        g.classList.remove('open');
      }});

      var resetPayload = {{}};
      STATE.forEach(function(f) {{ resetPayload[f.key] = f.options.slice(); }});
      var resetMessage = {{type: 'range-overview-filters', filters: resetPayload}};
      var parentFrames = window.parent.document.querySelectorAll('iframe');
      parentFrames.forEach(function(frame) {{
        try {{ frame.contentWindow.postMessage(resetMessage, '*'); }} catch(err) {{}}
      }});

      DIRTY = false;
      updateApplyButton();

      /* remove query params for all custom filters */
      var url = new URL(window.parent.location.href);
      STATE.forEach(function(f) {{
        url.searchParams.delete(f.key);
      }});

      window.parent.history.replaceState(null, '', url.toString());
    }} catch(err) {{
      console.warn('clearAllFilters error:', err);
    }}
  }}


  updateApplyButton();

  
}})();
</script>
</body>
</html>"""


def render_sidebar_filters(filters: list[dict]) -> None:
    """Rend tous les filtres en un seul components.html."""
    max_options = max((len(f["options"]) for f in filters), default=0)
    total_height = (60 * len(filters)) + (max_options * 34) + 60
    components.html(
        _build_sidebar_filters_html(filters),
        height=total_height,
        scrolling=True,
    )

def _read_filter(key: str, default: list[str], options: list[str]) -> list[str]:
    try:
        raw = st.query_params.get(key, None)
        if raw is None:
            return default
        vals = [v for v in raw.split("|||") if v in options]
        return vals if vals else default
    except Exception:
        return default

# =============================================================================
# CSS
# =============================================================================
def inject_css() -> None:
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
  padding-top: 1.2rem;
  padding-bottom: 2rem;
  padding-left: 1rem;
  padding-right: 1rem;
}}


section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.95), rgba(8,12,22,0.93)) !important;
  border-right: 1px solid rgba(0,160,227,0.12);
}}

section[data-testid="stSidebar"] *,
section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p,
section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div {{
  color: rgba(244,250,255,0.92) !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.98) !important;
  border: 1px solid rgba(0, 160, 227, 0.30) !important;
  border-radius: 12px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] * {{
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}}

.range-hero {{
  width:100%;
  margin: 0.2rem 0 1rem 0;
  padding: 1.2rem 1.35rem 1.05rem;
  border-radius: 28px;
  border: 1px solid rgba(0,160,227,0.20);
  background:
    radial-gradient(circle at 20% 20%, rgba(0,160,227,0.18), transparent 18%),
    radial-gradient(circle at 80% 20%, rgba(57,178,182,0.08), transparent 16%),
    linear-gradient(180deg, rgba(11,17,30,0.80), rgba(7,12,22,0.62));
  box-shadow:
    0 24px 70px rgba(0,0,0,0.42),
    inset 0 1px 0 rgba(255,255,255,0.05);
  backdrop-filter: blur(18px) saturate(155%);
  -webkit-backdrop-filter: blur(18px) saturate(155%);
}}

.range-hero-title {{
  font-size: clamp(2rem, 5vw, 4rem);
  line-height: 0.96;
  font-weight: 900;
  margin: 0;
  color: #F4FAFF;
  letter-spacing: -0.05em;
}}

.range-hero-subtitle {{
  margin-top: 0.35rem;
  color: {THEME["muted"]};
  font-size: 0.98rem;
  line-height: 1.5;
}}

.range-kpi-grid {{
  display: grid;
  grid-template-columns: repeat(4, minmax(0, 1fr));
  gap: 0.85rem;
  margin: 0.3rem 0 1rem 0;
}}

.range-kpi-card {{
  background:
    linear-gradient(180deg, rgba(22,31,48,0.84), rgba(12,18,31,0.82));
  border: 1px solid {THEME["card_border_strong"]};
  border-radius: 18px;
  padding: 14px 16px;
  box-shadow: {THEME["shadow2"]};
}}

.range-kpi-label {{
  color: {THEME["muted"]};
  font-size: 0.82rem;
  margin-bottom: 6px;
}}

.range-kpi-value {{
  color: #F4FAFF;
  font-size: 1.45rem;
  font-weight: 850;
  line-height: 1.08;
}}

.range-kpi-sub {{
  color: {THEME["muted2"]};
  font-size: 0.83rem;
  margin-top: 6px;
}}

.range-card {{
  background:
    linear-gradient(180deg, rgba(22,31,48,0.84), rgba(12,18,31,0.82));
  border: 1px solid {THEME["card_border_strong"]};
  border-radius: 18px;
  padding: 16px 18px;
  box-shadow: {THEME["shadow"]};
  backdrop-filter: blur(16px) saturate(140%);
  -webkit-backdrop-filter: blur(16px) saturate(140%);
}}

.range-section-title {{
  font-size: 1.03rem;
  font-weight: 850;
  color: #DDEBFA;
  margin: 0.15rem 0 0.75rem 0;
  letter-spacing: -0.01em;
}}

.range-matrix-shell {{
  width: 100%;
  overflow-x: auto;
  border-radius: 20px;
  border: 1px solid {THEME["card_border_strong"]};
  box-shadow: {THEME["shadow"]};
  background: rgba(255,255,255,0.02);
}}


.range-matrix {{
  width: 100%;
  min-width: 1450px;
  border-collapse: separate;
  border-spacing: 0;
  table-layout: fixed;
}}

.range-matrix thead th,
.range-matrix tbody td {{
  border-right: 1px solid rgba(255,255,255,0.08);
  border-bottom: 1px solid rgba(255,255,255,0.08);
  vertical-align: top;
}}

.range-matrix thead th:last-child,
.range-matrix tbody td:last-child {{
  border-right: none;
}}

.range-matrix-top-empty {{
  background: rgba(0,0,0,0.0);
}}

.range-matrix-group-header {{
  width: 58px;
}}

.range-matrix-strategy-header {{
  width: 110px;
}}

.range-matrix tbody tr.range-section-separator > td {{
  border-top: 3px solid #A7B0BA !important;
}}

.range-matrix-top-group {{
  text-align: center;
  padding: 10px 12px;
  font-size: 0.90rem;
  font-weight: 850;
  color: #F4FAFF;
}}

.range-top-all {{
  background: #087DBA;
}}

.range-top-fossil-free {{
  background: #238F96;
}}

.range-top-emerging {{
  background: #176B55;
}}

.range-top-other {{
  background: #003B63;
}}

.range-matrix-colheader {{
  text-align: center;
  padding: 9px 10px;
  font-size: 0.90rem;
  font-weight: 850;
  color: #FFFFFF;
}}

.range-row-header {{
  width: 145px;
  padding: 16px 14px;
  background: #06466F;
  color: #F4FAFF;
  font-weight: 800;
  font-size: 0.92rem;
  text-align: center;
  vertical-align: middle !important;
}}

.range-row-header.range-row-header-liquidity {{
  background: #69ADD7;
  color: #0B2239;
}}

.range-cell {{
  padding: 10px 12px;
  background: rgba(255,255,255,0.03);
  min-height: 90px;
}}

.range-cell-empty {{
  background: rgba(255,255,255,0.03);
}}

.range-fund-list {{
  display: flex;
  flex-direction: column;
  gap: 8px;
}}

.range-fund-item {{
  padding: 0;
}}

.range-fund-name {{
  color: #F4FAFF;
  font-weight: 800;
  font-size: 1.02rem;
  line-height: 1.28;
}}


.range-fund-global {{
  color: #25B7FF !important;
}}

.range-fund-emerging {{
  color: #168A70 !important;
}}

.range-fund-meta {{
  display: flex;
  flex-wrap: wrap;
  gap: 5px;
  margin-top: 4px;
}}

.range-badge {{
  display: inline-flex;
  align-items: center;
  justify-content: center;
  padding: 2px 7px;
  border-radius: 999px;
  font-size: 0.72rem;
  font-weight: 800;
  line-height: 1.1;
  background: rgba(255,255,255,0.08);
  color: #F4FAFF;
  border: 1px solid rgba(255,255,255,0.08);
}}

.range-badge-sfdr8 {{
  background: #CDEEFF;
  color: #004B78;
  border-color: #63BFE8;
}}

.range-badge-sfdr9 {{
  background: #D4F4E3;
  color: #135B3D;
  border-color: #69C999;
}}

.range-badge-label {{
  background: #E8DFFF;
  color: #4C287F;
  border-color: #A88AE0;
}}

.range-badge-metric {{
  background: rgba(255,255,255,0.08);
  color: rgba(244,250,255,0.92);
}}

.range-badge-bench-yes {{
  background: rgba(51,196,129,0.14);
  color: #A6F5CE;
  border-color: rgba(51,196,129,0.20);
}}

.range-badge-bench-no {{
  background: rgba(255,107,107,0.14);
  color: #FFC0C0;
  border-color: rgba(255,107,107,0.20);
}}

.range-legend {{
  display: flex;
  align-items: center;
  justify-content: space-between;
  gap: 0.8rem;
  flex-wrap: wrap;
  margin-bottom: 0.65rem;
}}

.range-legend-left,
.range-legend-right {{
  display: flex;
  align-items: center;
  gap: 0.5rem;
  flex-wrap: wrap;
}}

.range-legend-note {{
  color: {THEME["muted"]};
  font-size: 0.84rem;
  font-weight: 700;
}}

.range-subtle {{
  color: {THEME["muted"]};
}}


.range-ladder-shell {{
  width: 100%;
  overflow-x: auto;
  border-radius: 20px;
  border: 1px solid rgba(0,160,227,0.18);
  background: linear-gradient(180deg, rgba(180, 208, 232, 0.92), rgba(166, 196, 224, 0.92));
  box-shadow: 0 18px 46px rgba(0, 0, 0, 0.26);
  padding: 18px 18px 12px 18px;
}}

.range-ladder-inner {{
  min-width: 1500px;
}}

.range-ladder-groups {{
  display: grid;
  grid-template-columns: repeat(8, minmax(0, 1fr));
  gap: 0;
  margin-bottom: 0.75rem;
}}

.range-ladder-group-title {{
  font-size: 2.2rem;
  font-weight: 900;
  line-height: 1;
  color: #001C4B;
  text-align: center;
  padding: 0 0 0.25rem 0;
}}

.range-ladder-group-mm {{
  grid-column: 1 / span 4;
}}

.range-ladder-group-fi {{
  grid-column: 5 / span 4;
}}

.range-ladder-columns {{
  display: grid;
  grid-template-columns: repeat(8, minmax(0, 1fr));
  gap: 0.9rem;
  align-items: start;
  position: relative;
  padding-bottom: 18px;
}}

.range-ladder-divider {{
  position: absolute;
  top: 0;
  bottom: 42px;
  left: calc(50% - 1px);
  width: 2px;
  background: rgba(255,255,255,0.70);
}}

.range-ladder-col {{
  display: flex;
  flex-direction: column;
  justify-content: flex-start;
}}

.range-ladder-caption {{
  min-height: 42px;
  font-size: 0.78rem;
  line-height: 1.25;
  color: #0B5E7C;
  font-weight: 800;
  margin-bottom: 0.5rem;
}}

.range-ladder-card {{
  background: rgba(255,255,255,0.14);
  border-left: 2px solid #169AD6;
  border-right: 2px solid #169AD6;
  border-top: 2px solid #169AD6;
  border-bottom: 0;
  padding: 0 0 0.65rem 0;
  min-height: 230px;
}}

.range-ladder-card-header {{
  background: #169AD6;
  color: #FFFFFF;
  text-align: center;
  font-size: 0.9rem;
  font-weight: 900;
  padding: 5px 8px;
  margin-bottom: 0.55rem;
}}

.range-ladder-funds {{
  display: flex;
  flex-direction: column;
  gap: 0.55rem;
  padding: 0 0.7rem;
}}

.range-ladder-fund {{
  text-align: center;
}}

.range-ladder-fund-name {{
  color: #083F6B;
  font-weight: 700;
  font-size: 0.92rem;
  line-height: 1.25;
}}

.range-ladder-fund-global {{
  color: #0A84C6 !important;
}}

.range-ladder-fund-meta {{
  margin-top: 4px;
  display: flex;
  justify-content: center;
  gap: 4px;
  flex-wrap: wrap;
}}

.range-ladder-axis {{
  display: grid;
  grid-template-columns: repeat(8, minmax(0, 1fr));
  gap: 0.9rem;
  margin-top: 0.25rem;
  padding-top: 0.7rem;
  border-top: 3px solid #173E73;
}}

.range-ladder-axis-label {{
  text-align: center;
  color: #005F97;
  font-size: 0.8rem;
  font-weight: 900;
}}

/* Tabs titles in white */
button[data-baseweb="tab"] p,
button[data-baseweb="tab"] span,
button[data-baseweb="tab"] {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

</style>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# DATA
# =============================================================================
@st.cache_data(show_spinner=False)
def load_mapping_file(path_str: str, sheet_name: str, mtime: float) -> pd.DataFrame:
    path = Path(path_str)
    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()

    rename_map = {
        "Name": "FundName",
        "Asset Class": "AssetClass",
        "ESG Range": "ESGRange",
        "Label": "Label",
        "SFDR": "SFDR",
        "SRI": "SRI",
        "SRRI": "SRRI",
        "Morningstar": "Morningstar",
        "Region": "Region",
        "Type": "Type",
        "Benchmark": "Benchmark",
        "Holding Period": "HoldingPeriod",
        "S/R": "S/R",
    }
    df.columns = [str(c).strip() for c in df.columns]
    missing = [k for k in rename_map if k not in df.columns]
    if missing:
        raise ValueError(
            "Colonnes manquantes dans Sheet2 : " + ", ".join(missing)
        )

    df = df.rename(columns=rename_map)

    for c in rename_map.values():
        df[c] = df[c].map(_clean_text)
      
    df["Morningstar"] = df["Morningstar"].map(_normalize_morningstar)

    df = df[df["FundName"].str.len() > 0].copy()

    df["SRI_num"] = df["SRI"].map(_safe_int)
    df["SRRI_num"] = df["SRRI"].map(_safe_int)
    df["BenchmarkFlag"] = df["Benchmark"].map(_benchmark_flag)

    # Ordres propres
    df["ESGRange"] = df["ESGRange"].replace(
        {
            "standard": "Standard",
            "select": "Select",
            "responsible": "Responsible",
            "climate": "Climate",
        }
    )

    df["Region"] = df["Region"].replace(
        {
            "global": "Global",
            "euro": "Euro",
        }
    )

    df["Type"] = df["Type"].replace(
        {
            "bonds": "Bonds",
            "liquidity": "Liquidity",
        }
    )

    df["AssetClass"] = df["AssetClass"].map(
        lambda value: "Ultra Short-Term Bond"
        if _norm_key(value).replace("-", " ") == "ultra short term bond"
        else value
    )

    return df.reset_index(drop=True)

# file: Range_Overview.py
@st.cache_data(show_spinner=False)
def load_ranking_file(path_str: str, sheet_name: str, mtime: float) -> pd.DataFrame:
    path = Path(path_str)
    df = pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl")
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all").copy()

    rename_map = {
        "Name": "FundName",
        "Asset Class": "AssetClass",
        "Region": "Region",
        "Ranking": "Ranking",
        "SFDR": "SFDR",
        "SRI": "SRI",
        "SRRI": "SRRI",
    }

    df.columns = [str(c).strip() for c in df.columns]
    missing = [k for k in rename_map if k not in df.columns]
    if missing:
        raise ValueError("Colonnes manquantes dans Sheet4 : " + ", ".join(missing))

    df = df.rename(columns=rename_map)

    for c in rename_map.values():
        df[c] = df[c].map(_clean_text)

    df["AssetClassOriginal"] = df["AssetClass"]
    df["AssetClass"] = df["AssetClass"].map(_map_ladder_asset_class)

    df = df[df["FundName"].str.len() > 0].copy()
    df["Ranking_num"] = pd.to_numeric(df["Ranking"], errors="coerce")

    df["SRI_num"] = df["SRI"].map(_safe_int)
    df["SRRI_num"] = df["SRRI"].map(_safe_int)

    df["Region"] = df["Region"].replace(
        {
            "global": "Global",
            "euro": "Euro",
        }
    )

    return df.reset_index(drop=True)



def _file_mtime(path: Path) -> float:
    try:
        return float(path.stat().st_mtime)
    except Exception:
        return 0.0


def validate_source_file(path: Path) -> None:
    if not path.exists():
        st.error(f"Fichier introuvable : {path}")
        st.info("Définis RANGE_OVERVIEW_FILE si le chemin doit être différent.")
        st.stop()


# =============================================================================
# HTML RENDERERS
# =============================================================================
def render_hero() -> None:
    st.markdown(
        """
<div class="range-hero">
  <div class="range-hero-title">Amundi Active Fixed Income range</div>
</div>
""",
        unsafe_allow_html=True,
    )


def render_kpis(df: pd.DataFrame) -> None:
    total_funds = len(df)
    bonds_count = int(df["Type"].eq("Bonds").sum()) if "Type" in df.columns else 0
    liquidity_count = int(df["Type"].eq("Liquidity").sum()) if "Type" in df.columns else 0
    sfdr8_count = int(df["SFDR"].str.contains("8", case=False, na=False).sum()) if "SFDR" in df.columns else 0
    sfdr9_count = int(df["SFDR"].str.contains("9", case=False, na=False).sum()) if "SFDR" in df.columns else 0
    global_count = int(df["Region"].eq("Global").sum()) if "Region" in df.columns else 0
    euro_count = int(df["Region"].eq("Euro").sum()) if "Region" in df.columns else 0
    with_bench = int(df["BenchmarkFlag"].eq("Yes").sum()) if "BenchmarkFlag" in df.columns else 0

    st.markdown(
        f"""
<div class="range-kpi-grid">
  <div class="range-kpi-card">
    <div class="range-kpi-label">Funds</div>
    <div class="range-kpi-value">{total_funds}</div>
    <div class="range-kpi-sub">Total funds in current filter</div>
  </div>
  <div class="range-kpi-card">
    <div class="range-kpi-label">Type split</div>
    <div class="range-kpi-value">{bonds_count} / {liquidity_count}</div>
    <div class="range-kpi-sub">Bonds / Liquidity</div>
  </div>
  <div class="range-kpi-card">
    <div class="range-kpi-label">SFDR split</div>
    <div class="range-kpi-value">{sfdr8_count} / {sfdr9_count}</div>
    <div class="range-kpi-sub">Article 8 / Article 9</div>
  </div>
  <div class="range-kpi-card">
    <div class="range-kpi-label">Coverage</div>
    <div class="range-kpi-value">{global_count} / {euro_count}</div>
    <div class="range-kpi-sub">Global / Euro • Benchmark yes: {with_bench}</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def build_range_matrix_html(df: pd.DataFrame) -> str:
    """Build the dynamic range matrix from the mapping file.

    Rows are driven by Asset Class (column B).  EUR strategies are split by
    ESG Range (column C), while Global and Emerging strategies are grouped by
    Region (column I), independently of ESG Range.
    """
    if df is None or df.empty:
        return "<div class='range-card'><div class='range-section-title'>No data available.</div></div>"

    display_order = [
        "Short Term", "Standard", "Smart Solutions", "Ultra Short-Term Bond",
        "Govies", "Aggregate", "Short Credit", "Investment Grade",
        "High Yield", "Subordinated", "Securitisation", "Securitization",
        "Income", "Absolute Return", "Low Duration", "Cash solutions",
    ]
    group_map = {
        "Short Term": "CASH", "Standard": "CASH",
        "Smart Solutions": "", "Ultra Short-Term Bond": "",
        "Govies": "RATES", "Aggregate": "RATES",
        "Investment Grade": "CREDIT", "Short Credit": "CREDIT",
        "High Yield": "CREDIT", "Subordinated": "CREDIT",
    }

    present = [_clean_text(v) for v in df["AssetClass"].dropna().tolist() if _clean_text(v)]
    asset_classes = _ordered_unique(present, display_order)
    group_map.update({asset: "" for asset in asset_classes if asset not in group_map})

    def region_name(value: Any) -> str:
        value_norm = _norm_key(value)
        if value_norm in {"euro", "eur"}:
            return "EUR"
        if value_norm in {"global", "emerging", "em"}:
            return "Emerging" if value_norm in {"emerging", "em"} else "Global"
        return _clean_text(value)

    group_palette = {
        "CASH": "#3979A8",
        "RATES": "#287F88",
        "CREDIT": "#536FA8",
    }

    strategy_palette = {
        "Short Term": "#9FC8E3",
        "Standard": "#BAD8EB",
        "Smart Solutions": "#72B6D8",
        "Ultra Short-Term Bond": "#9AADD8",
        "Govies": "#91C9C6",
        "Aggregate": "#B0DAD5",
        "Investment Grade": "#A7B8DF",
        "Short Credit": "#BCC8E6",
        "High Yield": "#CCD5ED",
        "Subordinated": "#DCE2F2",
        "Securitisation": "#A7B8DF",
        "Securitization": "#A7B8DF",
        "Income": "#8E2F3A",
        "Absolute Return": "#B85C24",
        "Low Duration": "#7FA9CE",
        "Cash solutions": "#C4DEE9",
    }

    def funds_cell(cell_df: pd.DataFrame) -> str:
        if cell_df.empty:
            return "<td class='range-cell range-cell-empty'></td>"
        cell_df = cell_df.sort_values("FundName", key=lambda s: s.map(lambda x: _clean_text(x).lower()))
        items = []
        for _, row in cell_df.iterrows():
            badges = "".join(
                b for b in (
                    _sfdr_badge(row.get("SFDR", "")),
                    _label_badge(row.get("Label", "")),
                ) if b
            )
            item_attributes = {
                "type": _clean_text(row.get("Type", "")),
                "region": _clean_text(row.get("Region", "")),
                "gamme": _clean_text(row.get("ESGRange", "")),
                "sfdr": _clean_text(row.get("SFDR", "")),
                "asset_class": _clean_text(row.get("AssetClass", "")),
                "label": _clean_text(row.get("Label", "")),
                "sri": _clean_text(row.get("SRI", "")),
                "morningstar": _normalize_morningstar(row.get("Morningstar", "")),
                "benchmark": _clean_text(row.get("BenchmarkFlag", "")),
                "holding_period": _clean_text(row.get("HoldingPeriod", "")),
                "sr": _clean_text(row.get("S/R", "")),
            }
            data_attributes = " ".join(
                f"data-{key.replace('_', '-')}='{html.escape(value, quote=True)}'"
                for key, value in item_attributes.items()
            )
            items.append(
                f"<div class='range-fund-item' {data_attributes}>{_display_fund_name(row.get('FundName', ''), region_name(row.get('Region', '')))}"
                f"<div class='range-fund-meta'>{badges}</div></div>"
            )
        return f"<td class='range-cell'><div class='range-fund-list'>{''.join(items)}</div></td>"

    header_html = """
<tr>
  <th class='range-matrix-top-empty range-matrix-group-header' rowspan='2'>Group</th>
  <th class='range-matrix-top-empty range-matrix-strategy-header' rowspan='2'>Strategy</th>
  <th class='range-matrix-top-group range-top-all' colspan='2'>EUR</th>
  <th class='range-matrix-top-group range-top-other'>Global</th>
  <th class='range-matrix-top-group range-top-emerging'>Emerging</th>
</tr>
<tr>
  <th class='range-matrix-colheader range-top-all'>All Economics Activities</th>
  <th class='range-matrix-colheader range-top-fossil-free'>Fossil Free Activities</th>
  <th class='range-matrix-colheader range-top-other'>All Strategies</th>
  <th class='range-matrix-colheader range-top-emerging'>All Strategies</th>
</tr>
"""

    body_parts: list[str] = []
    for index, asset in enumerate(asset_classes):
        asset_df = df[df["AssetClass"].eq(asset)].copy()
        group = group_map.get(asset, "")
        group_cell = ""
        strategy_cell = ""
        group_color = group_palette.get(group, "#DCECF5")
        is_first_group_row = bool(group) and (
            index == 0 or group_map.get(asset_classes[index - 1], "") != group
        )
        strategy_color = strategy_palette.get(asset, "#C8E3EE")
        strategy_text_color = "#FFFFFF" if asset in {"Income", "Absolute Return"} else "#003B63"
        if is_first_group_row:
            span = 1
            while index + span < len(asset_classes) and group_map.get(asset_classes[index + span], "") == group:
                span += 1
            group_cell = (
                f"<td rowspan='{span}' style='width:58px;padding:10px 4px;background:{group_color};"
                f"color:#F4FAFF;font-weight:900;text-align:center;vertical-align:middle;writing-mode:vertical-rl;"
                f"transform:rotate(180deg);'>{html.escape(group)}</td>"
            )
        if group:
            strategy_cell = (
                f"<td class='range-row-header' style='width:110px;background:{strategy_color};color:{strategy_text_color};"
                f"border-right:1px solid rgba(0,79,125,0.18);'>{html.escape(asset)}</td>"
            )
        else:
            strategy_cell = (
                f"<td class='range-row-header' colspan='2' style='width:168px;background:{strategy_color};color:{strategy_text_color};"
                f"border-right:1px solid rgba(0,79,125,0.18);'>{html.escape(asset)}</td>"
            )

        eur = asset_df[asset_df["Region"].map(region_name).eq("EUR")]
        global_df = asset_df[asset_df["Region"].map(region_name).eq("Global")]
        emerging_df = asset_df[asset_df["Region"].map(region_name).eq("Emerging")]
        all_eur = eur[eur["ESGRange"].isin(["Standard", "Select"])]
        fossil_eur = eur[eur["ESGRange"].isin(["Responsible", "Climate"])]
        previous_group = group_map.get(asset_classes[index - 1], "") if index > 0 else ""
        starts_new_section = index > 0 and (not group or group != previous_group)
        row_class = " class='range-section-separator'" if starts_new_section else ""
        body_parts.append(
            f"<tr{row_class}>{group_cell}{strategy_cell}"
            f"{funds_cell(all_eur)}{funds_cell(fossil_eur)}{funds_cell(global_df)}{funds_cell(emerging_df)}</tr>"
        )

    legend_html = """
<div class='range-legend'>
  <div class='range-legend-left'>
    <span class='range-legend-note'>SFDR:</span>
    <span class='range-badge range-badge-sfdr8'>Article 8</span>
    <span class='range-badge range-badge-sfdr9'>Article 9</span>
    <span class='range-badge range-badge-label'>Label</span>
  </div>
  <div class='range-legend-right'><span class='range-legend-note'>Global strategies in blue</span></div>
</div>
"""

    return f"""
<div class='range-card'>
  <div class='range-section-title'>Range matrix</div>
  {legend_html}
  <div class='range-matrix-shell'>
    <table class='range-matrix' style='min-width:1360px;'>
      <thead>{header_html}</thead>
      <tbody>{''.join(body_parts)}</tbody>
    </table>
  </div>
</div>
"""

# file: Range_Overview.py
def _display_ladder_fund_name(name: str, region: str) -> str:
    cls = "range-ladder-fund-name range-ladder-fund-global" if _norm_key(region) == "global" else "range-ladder-fund-name"
    return f"<div class='{cls}'>{html.escape(name)}</div>"


def _ladder_meta_badges(row: pd.Series) -> str:
    badges = [
        _sfdr_badge(row.get("SFDR", "")),
    ]
    badges = [b for b in badges if b]
    if not badges:
        return ""
    return f"<div class='range-ladder-fund-meta'>{''.join(badges)}</div>"


# file: Range_Overview.py
def build_range_ladder_html(df: pd.DataFrame) -> str:
    if df is None or df.empty:
        return """
<div style="padding:16px;font-family:Arial,sans-serif;">
  No data available.
</div>
"""

    ordered_asset_classes = [x for x in LADDER_ORDER if x in df["AssetClass"].dropna().unique().tolist()]
    if not ordered_asset_classes:
        return """
<div style="padding:16px;font-family:Arial,sans-serif;">
  No asset class available.
</div>
"""

    asset_counts = (
        df.groupby("AssetClass")["FundName"]
        .count()
        .to_dict()
    )

    default_card_height = 220

    asset_card_heights = {
        asset: max(default_card_height, 95 + int(asset_counts.get(asset, 0)) * 46)
        for asset in LADDER_ORDER
    }


    ladder_canvas_height = max(
        (
            LADDER_TOP_TARGET_MAP.get(asset, 260)
            + asset_card_heights.get(asset, default_card_height)
            for asset in LADDER_ORDER
        ),
        default=540,
    ) + 45





    def _ladder_fund_name(name: str, region: str) -> str:
        color = "#0077C8" if _norm_key(region) == "global" else "#123B63"
        return f"<div style='color:{color};font-weight:800;font-size:13px;line-height:1.22;text-align:center;'>{html.escape(name)}</div>"


    def _ladder_sfdr_label(row: pd.Series) -> str:
        badges = []
        sfdr = _clean_text(row.get("SFDR", ""))
        label = _clean_text(row.get("Label", ""))

        if sfdr:
            sfdr_low = sfdr.lower()
            if "8" in sfdr_low:
                badges.append(
                    "<span style='display:inline-flex;align-items:center;justify-content:center;padding:2px 8px;border-radius:999px;"
                    "font-size:10px;font-weight:900;background:rgba(0,160,227,0.22);color:#0A4F78;'>Article 8</span>"
                )

            elif "9" in sfdr_low:
                badges.append(
                    "<span style='display:inline-flex;align-items:center;justify-content:center;padding:2px 8px;border-radius:999px;"
                    "font-size:10px;font-weight:900;background:rgba(51,196,129,0.24);color:#145C46;'>Article 9</span>"
                )


        if label:
            badges.append(
                f"<span style='display:inline-flex;align-items:center;justify-content:center;padding:2px 8px;border-radius:999px;"
                f"font-size:11px;font-weight:800;background:rgba(138,92,246,0.16);color:#5A4BA8;'>{html.escape(label)}</span>"
            )

        if not badges:
            return ""
        return f"<div style='margin-top:4px;display:flex;justify-content:center;gap:4px;flex-wrap:wrap;'>{''.join(badges)}</div>"

    slot_html_parts: list[str] = []
    axis_html_parts: list[str] = []

    for asset in LADDER_ORDER:
        sub = df[df["AssetClass"].eq(asset)].copy()

        if "Ranking_num" in sub.columns and sub["Ranking_num"].notna().any():
            sub = sub.sort_values(["Ranking_num", "FundName"], ascending=[True, True], na_position="last")
        else:
            sub = sub.sort_values("FundName", ascending=True)

        current_card_height = asset_card_heights.get(asset, default_card_height)
        target_top = LADDER_TOP_TARGET_MAP.get(asset, 300)
        elevation = max(0, ladder_canvas_height - current_card_height - target_top)
        axis_label = LADDER_AXIS_LABELS.get(asset, "")



        if sub.empty:
            slot_html_parts.append(
                f"""
            <div style="
                height:{ladder_canvas_height}px;
                display:flex;
                align-items:flex-end;
            ">
            </div>
            """
            )


            axis_html_parts.append(
                f"<div style='text-align:center;color:#005F97;font-size:13px;font-weight:900;'>{html.escape(axis_label)}</div>"
            )
            continue

        funds_html = []
        for _, row in sub.iterrows():
            funds_html.append(
                f"""
<div style="text-align:center;margin-bottom:10px;">
  {_ladder_fund_name(row.get("FundName", ""), row.get("Region", ""))}
  {_ladder_sfdr_label(row)}
</div>
"""
            )

        slot_html_parts.append(
    f"""
        <div style="
            height:{ladder_canvas_height}px;
            display:flex;
            align-items:flex-end;
        ">
        <div style="
            width:100%;
            margin-bottom:{elevation}px;
            background:rgba(232,241,250,0.88);
            border-left:2px solid #169AD6;
            border-right:2px solid #169AD6;
            border-top:2px solid #169AD6;
            padding:0 0 12px 0;
            min-height:{current_card_height}px;
            box-sizing:border-box;
        ">

            <div style="
                background:#1294D1;
                color:#FFFFFF;
                text-align:center;
                font-size:15px;
                font-weight:900;
                padding:6px 8px;
                margin-bottom:10px;
            ">
            {html.escape(asset)}
            </div>
            <div style="display:flex;flex-direction:column;gap:0;padding:0 10px;">
            {''.join(funds_html)}
            </div>
        </div>
        </div>
        """
        )
            

        axis_html_parts.append(
            f"<div style='text-align:center;color:#005F97;font-size:13px;font-weight:900;'>{html.escape(axis_label)}</div>"
        )

    return f"""
<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {{
    margin: 0;
    font-family: Segoe UI, Arial, sans-serif;
    background: transparent;
  }}
</style>
</head>
<body>
  <div style="
      width:100%;
      overflow-x:auto;
      border-radius:20px;
      border:1px solid rgba(0,160,227,0.18);
      background:linear-gradient(180deg, rgba(180,208,232,0.96), rgba(166,196,224,0.96));
      box-shadow:0 18px 46px rgba(0,0,0,0.20);
      padding:18px 18px 12px 18px;
      box-sizing:border-box;
  ">
    <div style="min-width:1500px;">

      <!-- HEADER TITLES + DESCRIPTIONS -->
      <div style="
          display:grid;
          grid-template-columns:repeat(10,minmax(0,1fr));
          gap:14px;
          margin-bottom:1rem;
          align-items:start;
      ">
        <!-- Money Market block over 2 columns -->
        <div style="grid-column:1 / span 2;">
          <div style="
              text-align:left;
              font-size:30px;
              font-weight:900;
              color:#001C4B;
              margin-bottom:14px;
          ">
            Money Market
          </div>

          <div style="
              display:grid;
              grid-template-columns:1fr 1fr;
              gap:16px;
              min-height:120px;
          ">
            <div style="
                padding-right:12px;
                border-right:2px solid rgba(22,154,214,0.55);
            ">
              <div style="
                  font-size:14px;
                  font-weight:900;
                  color:#083F6B;
                  margin-bottom:4px;
                  text-transform:uppercase;
              ">
                Daily Cash
              </div>
              <div style="
                  font-size:13px;
                  line-height:1.3;
                  color:#083F6B;
              ">
                To support daily operations<br>
                To support fund daily activities
              </div>
            </div>

            <div style="padding-left:2px;">
              <div style="
                  font-size:14px;
                  font-weight:900;
                  color:#083F6B;
                  margin-bottom:4px;
              ">
                Operational Cash
              </div>
              <div style="
                  font-size:13px;
                  line-height:1.3;
                  color:#083F6B;
              ">
                Financing short-term operations<br>
                Safety net for daily cash flow
              </div>
            </div>
          </div>
        </div>

        <!-- Smart Return Solutions -->
        <div style="grid-column:3 / span 1; padding-top:10px;">
          <div style="
              text-align:center;
              font-size:18px;
              font-weight:900;
              line-height:1.1;
              color:#0B5E7C;
              margin-bottom:10px;
          ">
            Smart Return<br>Solutions
          </div>
          <div style="
              text-align:center;
              font-size:13px;
              line-height:1.3;
              color:#083F6B;
          ">
            <span style="font-weight:900;">MEDIUM TERM &amp; STRATEGIC CASH</span><br>
            Designed to deliver enhanced, predictable returns<br>
            Without taking any market exposure
          </div>
        </div>

        <!-- USTB -->
        <div style="grid-column:4 / span 1; padding-top:10px;">
          <div style="
              text-align:center;
              font-size:18px;
              font-weight:900;
              line-height:1.1;
              color:#0B5E7C;
              margin-bottom:10px;
          ">
            Ultra Short<br>Term Bond
          </div>
          <div style="
              text-align:center;
              font-size:13px;
              line-height:1.3;
              color:#083F6B;
          ">
            <span style="font-weight:900;">STRATEGIC CASH</span><br>
            Taking advantage of short-term fixed income instruments<br>
            With controlled exposure to rate/credit movements
          </div>
        </div>

        <!-- Fixed Income -->
        <div style="
            grid-column:5 / span 6;
            text-align:center;
            font-size:30px;
            font-weight:900;
            color:#001C4B;
            padding-top:0;
        ">
          Fixed Income Range
        </div>
      </div>

      <!-- LADDER AREA -->
      <div style="
          display:grid;
          grid-template-columns:repeat(10,minmax(0,1fr));
          gap:14px;
          align-items:start;
          position:relative;
          padding-bottom:18px;
      ">
        <!-- Background zones -->


        <div style="
            position:absolute;
            inset:0 0 48px 0;
            display:grid;
            grid-template-columns:repeat(10,minmax(0,1fr));
            gap:14px;
            pointer-events:none;
            z-index:0;
        ">
        <div style="
            grid-column:1 / span 2;
            background:rgba(196, 221, 241, 0.20);
            border-radius:8px;
        "></div>
        <div style="
            grid-column:3 / span 1;
            background:rgba(176, 206, 232, 0.18);
            border-radius:8px;
        "></div>
        <div style="
            grid-column:4 / span 1;
            background:rgba(160, 194, 223, 0.16);
            border-radius:8px;
        "></div>
        <div style="
            grid-column:5 / span 6;
            background:rgba(166,196,224,0.08);
            border-radius:8px;
        "></div>
        </div>



        <!-- Vertical separators -->
        <div style="
            position:absolute;
            top:0;
            bottom:18px;
            left:20%;
            width:2px;
            background:rgba(255,255,255,0.78);
            transform:translateX(-7px);
            z-index:1;
        "></div>

        <div style="
            position:absolute;
            top:0;
            bottom:18px;
            left:30%;
            width:2px;
            background:rgba(255,255,255,0.78);
            transform:translateX(-3px);
            z-index:1;
        "></div>

        <div style="
            position:absolute;
            top:0;
            bottom:18px;
            left:40%;
            width:2px;
            background:rgba(255,255,255,0.78);
            transform:translateX(-1px);
            z-index:1;
        "></div>

        <div style="position:relative; z-index:2; display:contents;">
          {''.join(slot_html_parts)}
        </div>
      </div>

      <div style="
          display:grid;
          grid-template-columns:repeat(10,minmax(0,1fr));
          gap:14px;
          margin-top:0.05rem;
          padding-top:0.2rem;
          border-top:3px solid #173E73;
      ">
        {''.join(axis_html_parts)}
      </div>
    </div>
  </div>
</body>
</html>
"""




# =============================================================================
# CHARTS
# =============================================================================
def _transparent_fig(fig: go.Figure, height: int = 420) -> go.Figure:
    fig.update_layout(
        template="plotly_dark",
        height=height,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=THEME["text"]),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
        ),
        margin=dict(l=20, r=20, t=55, b=65),
        hoverlabel=dict(bgcolor="#101828", font_color="#F4FAFF"),
    )
    fig.update_xaxes(showgrid=True, gridcolor=THEME["grid"], zeroline=False)
    fig.update_yaxes(showgrid=True, gridcolor=THEME["grid"], zeroline=False)
    return fig


def make_range_heatmap(df: pd.DataFrame) -> go.Figure:
    pivot = (
        df.pivot_table(
            index="AssetClass",
            columns="ESGRange",
            values="FundName",
            aggfunc="count",
            fill_value=0,
        )
        .reindex(index=[x for x in ASSET_CLASS_ORDER if x in df["AssetClass"].unique()] +
                      [x for x in sorted(df["AssetClass"].unique()) if x not in ASSET_CLASS_ORDER])
    )

    gammes = _ordered_unique(df["ESGRange"].dropna().tolist(), GAMME_ORDER)
    pivot = pivot.reindex(columns=gammes, fill_value=0)

    fig = px.imshow(
        pivot,
        text_auto=True,
        aspect="auto",
        color_continuous_scale=[
            [0.0, "#0B2239"],
            [0.3, "#0B5E7C"],
            [0.6, "#1496D4"],
            [1.0, "#38C2FF"],
        ],
    )
    fig.update_layout(
        title="Funds count by Asset Class and ESG Range",
        coloraxis_colorbar_title="Count",
    )
    return _transparent_fig(fig, height=450)


def make_assetclass_stacked_bar(df: pd.DataFrame) -> go.Figure:
    x = (
        df.groupby(["AssetClass", "ESGRange"], as_index=False)
        .agg(Funds=("FundName", "count"))
    )
    x["AssetClassOrder"] = x["AssetClass"].map(
        {k: i for i, k in enumerate(ASSET_CLASS_ORDER)}
    ).fillna(999)

    x = x.sort_values(["AssetClassOrder", "AssetClass", "ESGRange"])
    fig = px.bar(
        x,
        x="AssetClass",
        y="Funds",
        color="ESGRange",
        color_discrete_map=GAMME_COLOR_MAP,
        barmode="stack",
        title="Range composition by Asset Class",
    )
    fig.update_xaxes(title="")
    fig.update_yaxes(title="Funds")
    return _transparent_fig(fig, height=420)


def make_sfdr_bar(df: pd.DataFrame) -> go.Figure:
    x = (
        df.groupby(["ESGRange", "SFDR"], as_index=False)
        .agg(Funds=("FundName", "count"))
    )
    fig = px.bar(
        x,
        x="ESGRange",
        y="Funds",
        color="SFDR",
        barmode="group",
        title="SFDR distribution by ESG Range",
        color_discrete_sequence=[THEME["primary"], THEME["success"], THEME["chart_secondary"]],
    )
    fig.update_xaxes(title="")
    fig.update_yaxes(title="Funds")
    return _transparent_fig(fig, height=400)


def make_region_donut(df: pd.DataFrame) -> go.Figure:
    x = df.groupby("Region", as_index=False).agg(Funds=("FundName", "count"))
    fig = px.pie(
        x,
        names="Region",
        values="Funds",
        hole=0.62,
        title="Region split",
        color="Region",
        color_discrete_map={"Global": "#25B7FF", "Euro": "#DDEBFA"},
    )
    fig.update_traces(
        textposition="inside",
        texttemplate="%{percent:.1%}",
        hovertemplate="%{label}<br>Funds: %{value}<extra></extra>",
    )
    fig.update_layout(
        template="plotly_dark",
        height=400,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=THEME["text"]),
        margin=dict(l=20, r=20, t=55, b=20),
        legend=dict(orientation="h", yanchor="top", y=-0.10, xanchor="center", x=0.5),
    )
    return fig


def make_type_donut(df: pd.DataFrame) -> go.Figure:
    x = df.groupby("Type", as_index=False).agg(Funds=("FundName", "count"))
    fig = px.pie(
        x,
        names="Type",
        values="Funds",
        hole=0.62,
        title="Type split",
        color="Type",
        color_discrete_map={"Bonds": THEME["primary"], "Liquidity": THEME["accent"]},
    )
    fig.update_traces(
        textposition="inside",
        texttemplate="%{percent:.1%}",
        hovertemplate="%{label}<br>Funds: %{value}<extra></extra>",
    )
    fig.update_layout(
        template="plotly_dark",
        height=400,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color=THEME["text"]),
        margin=dict(l=20, r=20, t=55, b=20),
        legend=dict(orientation="h", yanchor="top", y=-0.10, xanchor="center", x=0.5),
    )
    return fig


def make_holding_period_bar(df: pd.DataFrame) -> go.Figure:
    x = (
        df.groupby("HoldingPeriod", as_index=False)
        .agg(Funds=("FundName", "count"))
    )
    if x.empty:
        return go.Figure()
    x["sort_key"] = x["HoldingPeriod"].map(_holding_period_sort_key)
    x = x.sort_values("sort_key").drop(columns="sort_key")
    fig = px.bar(
        x,
        x="HoldingPeriod",
        y="Funds",
        title="Holding Period distribution",
        color_discrete_sequence=[THEME["chart_secondary"]],
    )
    fig.update_xaxes(title="")
    fig.update_yaxes(title="Funds")
    return _transparent_fig(fig, height=400)




# =============================================================================
# FULLSCREEN HTML HELPERS
# =============================================================================
def _matrix_standalone_css() -> str:
    return f"""
    body {{
      margin: 0;
      padding: 8px;
      font-family: "Segoe UI", Inter, Arial, sans-serif;
      background: #E8F2F7;
      color: #003B63;
      box-sizing: border-box;
    }}

    .range-card {{
      background: #FFFFFF;
      border: 1px solid #B7D8E8;
      border-radius: 14px;
      padding: 9px 10px;
      box-shadow: 0 14px 34px rgba(0,79,125,0.20);
    }}

    .range-section-title {{
      font-size: 0.88rem;
      font-weight: 850;
      color: #003B63;
      margin: 0.1rem 0 0.4rem 0;
      letter-spacing: -0.01em;
    }}

    .range-matrix-shell {{
      width: 100%;
      overflow-x: auto;
      border-radius: 16px;
      border: 1px solid #9EC9DE;
      box-shadow: 0 10px 24px rgba(0,79,125,0.16);
      background: #EAF4F9;
    }}

    .range-matrix {{
      width: 100%;
      min-width: 1360px;
      border-collapse: separate;
      border-spacing: 0;
      table-layout: fixed;
    }}

    .range-matrix thead th,
    .range-matrix tbody td {{
      border-right: 1px solid rgba(0,59,99,0.16);
      border-bottom: 1px solid rgba(0,59,99,0.16);
      vertical-align: top;
    }}

    .range-matrix thead th:last-child,
    .range-matrix tbody td:last-child {{
      border-right: none;
    }}

    .range-matrix-top-empty {{
      background: #F5FAFC;
      color: #003B63;
    }}

    .range-matrix-group-header {{
      width: 58px;
    }}

    .range-matrix-strategy-header {{
      width: 110px;
    }}

    .range-matrix tbody tr.range-section-separator > td {{
      border-top: 3px solid #A7B0BA !important;
    }}

    .range-matrix-top-group {{
      text-align: center;
      padding: 6px 8px;
      font-size: 0.76rem;
      font-weight: 850;
      color: #F4FAFF;
    }}

    .range-top-all {{
      background: #087DBA;
    }}

    .range-top-fossil-free {{
      background: #238F96;
    }}

    .range-top-emerging {{
      background: #176B55;
    }}

    .range-top-other {{
      background: #003B63;
    }}

    .range-matrix-colheader {{
      text-align: center;
      padding: 5px 6px;
      font-size: 0.74rem;
      font-weight: 850;
      color: #FFFFFF;
    }}

    .range-row-header {{
      width: 110px;
      padding: 8px 6px;
      background: #06466F;
      color: #F4FAFF;
      font-weight: 800;
      font-size: 0.76rem;
      line-height: 1.12;
      text-align: center;
      vertical-align: middle !important;
    }}

    .range-row-header.range-row-header-liquidity {{
      background: #69ADD7;
      color: #0B2239;
    }}

    .range-cell {{
      padding: 5px 7px;
      background: #FFFFFF;
      min-height: 58px;
    }}

    .range-cell-empty {{
      background: #FFFFFF;
    }}

    .range-fund-list {{
      display: flex;
      flex-direction: column;
      gap: 4px;
    }}

    .range-fund-item {{
      padding: 0;
    }}

    .range-fund-name {{
      color: #003B63;
      font-weight: 700;
      font-size: 0.72rem;
      line-height: 1.12;
    }}

    .range-fund-global {{
      color: #0077C8 !important;
    }}

    .range-fund-emerging {{
      color: #168A70 !important;
    }}

    .range-fund-meta {{
      display: flex;
      flex-wrap: wrap;
      gap: 3px;
      margin-top: 2px;
    }}

    .range-badge {{
      display: inline-flex;
      align-items: center;
      justify-content: center;
      padding: 1px 5px;
      border-radius: 999px;
      font-size: 0.58rem;
      font-weight: 800;
      line-height: 1.05;
      background: #E8F3F8;
      color: #155A73;
      border: 1px solid #B8D8E5;
    }}

    .range-badge-sfdr8 {{
      background: #CDEEFF;
      color: #004B78;
      border-color: #63BFE8;
    }}

    .range-badge-sfdr9 {{
      background: #D4F4E3;
      color: #135B3D;
      border-color: #69C999;
    }}

    .range-badge-label {{
      background: #E8DFFF;
      color: #4C287F;
      border-color: #A88AE0;
    }}

    .range-legend {{
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 0.4rem;
      flex-wrap: wrap;
      margin-bottom: 0.35rem;
    }}

    .range-legend-left,
    .range-legend-right {{
      display: flex;
      align-items: center;
      gap: 0.5rem;
      flex-wrap: wrap;
    }}

    .range-legend-note {{
      color: {THEME["muted"]};
      font-size: 0.84rem;
      font-weight: 700;
    }}
    """


def build_range_matrix_page_html(df: pd.DataFrame) -> str:
    body_html = build_range_matrix_html(df)
    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
{_matrix_standalone_css()}
</style>
</head>
<body>
{body_html}
<script>
(function() {{
  window.addEventListener('message', function(event) {{
    if (!event.data || event.data.type !== 'range-overview-filters') return;
    document.querySelectorAll('.range-fund-item').forEach(function(item) {{
      var filters = event.data.filters || {{}};
      var visible = true;
      var mapping = {{
        ro_type: 'type', ro_region: 'region', ro_gamme: 'gamme',
        ro_sfdr: 'sfdr', ro_asset_class: 'asset-class', ro_label: 'label',
        ro_sri: 'sri', ro_morningstar: 'morningstar',
        ro_benchmark: 'benchmark', ro_holding_period: 'holding-period', ro_sr: 'sr'
      }};
      Object.keys(mapping).forEach(function(key) {{
        var selected = filters[key];
        if (!selected) return;
        var value = item.getAttribute('data-' + mapping[key]) || '';
        if (!selected.length) {{ visible = false; return; }}
        if ((key === 'ro_label' || key === 'ro_morningstar' || key === 'ro_holding_period' || key === 'ro_sr') && selected.indexOf('None') >= 0 && value === '') return;
        if (selected.indexOf(value) < 0) visible = false;
      }});
      item.style.display = visible ? '' : 'none';
    }});
    document.querySelectorAll('.range-cell').forEach(function(cell) {{
      cell.style.display = '';
    }});
    document.querySelectorAll('.range-matrix tbody tr').forEach(function(row) {{
      row.style.display = '';
    }});
  }});
}})();
</script>
</body>
</html>
"""


def _build_fullscreen_iframe_component(
    *,
    preview_html: str,
    fullscreen_html: str,
    root_id: str,
    preview_height: int,
) -> str:
    # Escape closing script tags before embedding HTML inside this script.
    # Otherwise the embedded matrix </script> closes the wrapper script.
    preview_json = json.dumps(preview_html).replace("</", "<\\/")
    if fullscreen_html == preview_html:
        fullscreen_assignment = f"const FULLSCREEN_HTML_{root_id} = PREVIEW_HTML_{root_id};"
    else:
        fullscreen_json = json.dumps(fullscreen_html).replace("</", "<\\/")
        fullscreen_assignment = f"const FULLSCREEN_HTML_{root_id} = {fullscreen_json};"

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
  body {{
    margin: 0;
    font-family: "Segoe UI", Inter, Arial, sans-serif;
    background: transparent;
  }}

  .ro-wrap {{
    width: 100%;
  }}

  .ro-topbar {{
    display: flex;
    justify-content: flex-end;
    margin-bottom: 8px;
  }}

  .ro-fs-btn {{
    border: 0;
    background: #1294D1;
    color: white;
    font-size: 13px;
    font-weight: 800;
    padding: 8px 12px;
    border-radius: 10px;
    cursor: pointer;
    box-shadow: 0 8px 20px rgba(0,0,0,0.20);
  }}

  .ro-fs-btn:hover {{
    background: #0B7BB0;
  }}

  .ro-preview-frame {{
    width: 100%;
    height: {preview_height}px;
    border: 0;
    border-radius: 14px;
    background: transparent;
  }}
</style>
</head>
<body>
  <div class="ro-wrap">
    <div class="ro-topbar">
      <button class="ro-fs-btn" onclick="openFullscreen_{root_id}()">⛶ Full screen</button>
    </div>
    <iframe id="preview_{root_id}" class="ro-preview-frame"></iframe>
  </div>

<script>
const PREVIEW_HTML_{root_id} = {preview_json};
{fullscreen_assignment}
let CURRENT_FILTERS_{root_id} = null;

document.getElementById("preview_{root_id}").srcdoc = PREVIEW_HTML_{root_id};

window.addEventListener('message', function(event) {{
  if (!event.data || event.data.type !== 'range-overview-filters') return;
  CURRENT_FILTERS_{root_id} = event.data;
  var preview = document.getElementById('preview_{root_id}');
  if (preview && preview.contentWindow) preview.contentWindow.postMessage(event.data, '*');
  var fullscreenFrame = window.parent.document.getElementById('frame_{root_id}');
  if (fullscreenFrame && fullscreenFrame.contentWindow) {{
    fullscreenFrame.contentWindow.postMessage(event.data, '*');
  }}
}});

function closeFullscreenOverlay_{root_id}() {{
  const parentDoc = window.parent.document;
  const existing = parentDoc.getElementById("overlay_{root_id}");
  if (existing) existing.remove();
  parentDoc.body.style.overflow = "";
  parentDoc.removeEventListener("keydown", escHandler_{root_id});
}}

function escHandler_{root_id}(e) {{
  if (e.key === "Escape") {{
    closeFullscreenOverlay_{root_id}();
  }}
}}

function openFullscreen_{root_id}() {{
  const parentDoc = window.parent.document;
  const existing = parentDoc.getElementById("overlay_{root_id}");
  if (existing) existing.remove();

  const overlay = parentDoc.createElement("div");
  overlay.id = "overlay_{root_id}";
  overlay.style.position = "fixed";
  overlay.style.inset = "0";
  overlay.style.zIndex = "999999";
  overlay.style.background = "rgba(4,10,20,0.92)";
  overlay.style.backdropFilter = "blur(6px)";
  overlay.style.padding = "12px";
  overlay.style.boxSizing = "border-box";

  overlay.innerHTML = `
    <div style="
      position:relative;
      width:100%;
      height:100%;
      background:#0B1220;
      border-radius:18px;
      overflow:hidden;
      box-shadow:0 24px 70px rgba(0,0,0,0.45);
    ">
      <button id="close_{root_id}" style="
        position:absolute;
        top:10px;
        right:10px;
        z-index:10;
        border:0;
        background:#1294D1;
        color:#fff;
        font-size:14px;
        font-weight:800;
        padding:8px 12px;
        border-radius:10px;
        cursor:pointer;
      ">✕ Close</button>
      <iframe id="frame_{root_id}" style="
        width:100%;
        height:100%;
        border:0;
        background:#0B1220;
      "></iframe>
    </div>
  `;

  parentDoc.body.appendChild(overlay);
  parentDoc.body.style.overflow = "hidden";

  const iframe = parentDoc.getElementById("frame_{root_id}");
  iframe.addEventListener("load", function() {{
    if (CURRENT_FILTERS_{root_id} && iframe.contentWindow) {{
      iframe.contentWindow.postMessage(CURRENT_FILTERS_{root_id}, '*');
    }}
  }}, {{once: true}});
  iframe.srcdoc = FULLSCREEN_HTML_{root_id};

  parentDoc.getElementById("close_{root_id}").onclick = closeFullscreenOverlay_{root_id};

  overlay.addEventListener("click", function(e) {{
    if (e.target === overlay) {{
      closeFullscreenOverlay_{root_id}();
    }}
  }});

  parentDoc.addEventListener("keydown", escHandler_{root_id});
}}
</script>
</body>
</html>"""



# =============================================================================
# MAIN
# =============================================================================
def main() -> None:
    inject_css()
    render_hero()

    source_file = DEFAULT_MAPPING_FILE
    sheet_name = DEFAULT_SHEET_NAME
    validate_source_file(source_file)

    try:
        df = load_mapping_file(str(source_file), sheet_name, _file_mtime(source_file))
    except Exception as e:
        st.error("Impossible de charger le fichier de mapping.")
        st.exception(e)
        return
    

    try:
        df_ranking = load_ranking_file(
            str(source_file),
            DEFAULT_RANKING_SHEET_NAME,
            _file_mtime(source_file),
        )
    except Exception as e:
        st.error("Impossible de charger la feuille de ranking (Sheet4).")
        st.exception(e)
        return

    dff = df.copy()
    dff_ranking = df_ranking.copy()

    # ── Définir les options disponibles ──────────────────────────────────────
    opts_type    = sorted([x for x in df["Type"].dropna().unique().tolist() if x])
    opts_region  = sorted([x for x in df["Region"].dropna().unique().tolist() if x])
    opts_gamme   = _ordered_unique(df["ESGRange"].dropna().tolist(), GAMME_ORDER)
    opts_sfdr    = sorted([x for x in df["SFDR"].dropna().unique().tolist() if x])
    opts_asset   = _ordered_unique(df["AssetClass"].dropna().tolist(), ASSET_CLASS_ORDER)
    opts_benchmark = ["Yes", "No"]
    opts_holding_period = ["None"] + sorted(
        [x for x in df["HoldingPeriod"].dropna().unique().tolist() if _clean_text(x)],
        key=_holding_period_sort_key,
    )
    opts_sr = ["None"] + sorted(
        [x for x in df["S/R"].dropna().unique().tolist() if _clean_text(x)],
        key=lambda x: str(x).lower(),
    )
    opts_sri = sorted(
         [x for x in df["SRI"].dropna().unique().tolist() if _clean_text(x)],
        key=lambda x: (_safe_int(x) is None, _safe_int(x) if _safe_int(x) is not None else 999, str(x)),
    )

    opts_morningstar = ["None"] + sorted(
        list({
            _normalize_morningstar(v)
            for v in df["Morningstar"].dropna().tolist()
            if _normalize_morningstar(v)
        }),
        key=lambda x: (len(x), x),
    )

    opts_ladder  = [x for x in LADDER_ORDER if x in dff_ranking["AssetClass"].dropna().unique().tolist()]
    opts_label = ["None"] + sorted(list({
        _clean_text(v)
        for v in df["Label"].dropna().tolist()
        if _clean_text(v)
    } | {
        "Towards Sustainable",
        "Towards Sustainable + Greenfin label",
    }))


    # ── Lire la sélection depuis query_params ─────────────────────────────────
    selected_types                = _read_filter("ro_type",                opts_type,   opts_type)
    selected_regions              = _read_filter("ro_region",              opts_region, opts_region)
    selected_gammes               = _read_filter("ro_gamme",               opts_gamme,  opts_gamme)
    selected_sfdr                 = _read_filter("ro_sfdr",                opts_sfdr,   opts_sfdr)
    selected_asset_classes        = _read_filter("ro_asset_class",         opts_asset,  opts_asset)
    selected_ladder_asset_classes = _read_filter("ro_ladder_asset_class",  opts_ladder, opts_ladder)
    selected_labels               = _read_filter("ro_label",               opts_label,  opts_label)
    selected_sri                  = _read_filter("ro_sri",                 opts_sri,    opts_sri)
    selected_morningstar          = _read_filter("ro_morningstar",         opts_morningstar, opts_morningstar)
    selected_benchmark            = _read_filter("ro_benchmark",           opts_benchmark, opts_benchmark)
    selected_holding_period       = _read_filter("ro_holding_period",      opts_holding_period, opts_holding_period)
    selected_sr                   = _read_filter("ro_sr",                  opts_sr, opts_sr)


    # ── Sidebar : header + filtres HTML purs ─────────────────────────────────
    with st.sidebar:
        st.divider()
        st.subheader("Range Overview")
        st.caption(f"Fichier : {source_file.name}")
        st.caption(f"Sheet : {sheet_name}")

        render_sidebar_filters([
            {"key": "ro_type",               "label": "Type",               "options": opts_type,   "selected": selected_types},
            {"key": "ro_region",             "label": "Region",             "options": opts_region, "selected": selected_regions},
            {"key": "ro_gamme",              "label": "Gamme ESG",          "options": opts_gamme,  "selected": selected_gammes},
            {"key": "ro_sfdr",               "label": "SFDR",               "options": opts_sfdr,   "selected": selected_sfdr},
            {"key": "ro_morningstar",        "label": "Morningstar",        "options": opts_morningstar, "selected": selected_morningstar},
            {"key": "ro_asset_class",        "label": "Asset Class",        "options": opts_asset,  "selected": selected_asset_classes},
            {"key": "ro_ladder_asset_class", "label": "Ladder Asset Class", "options": opts_ladder, "selected": selected_ladder_asset_classes},
            {"key": "ro_label",              "label": "Label",              "options": opts_label,  "selected": selected_labels},
            {"key": "ro_sri",                "label": "SRI",                "options": opts_sri,    "selected": selected_sri},
            {"key": "ro_benchmark",          "label": "Benchmark",          "options": opts_benchmark, "selected": selected_benchmark},
            {"key": "ro_holding_period",     "label": "Holding Period",     "options": opts_holding_period, "selected": selected_holding_period},
            {"key": "ro_sr",                 "label": "S/R",                "options": opts_sr, "selected": selected_sr},

        ])



    if selected_types:
        dff = dff[dff["Type"].isin(selected_types)]
    if selected_regions:
        dff = dff[dff["Region"].isin(selected_regions)]
        dff_ranking = dff_ranking[dff_ranking["Region"].isin(selected_regions)]

    if selected_gammes:
        dff = dff[dff["ESGRange"].isin(selected_gammes)]
    if selected_sfdr:
        dff = dff[dff["SFDR"].isin(selected_sfdr)]
        dff_ranking = dff_ranking[dff_ranking["SFDR"].isin(selected_sfdr)]

    if selected_morningstar:
        active_ms = [m for m in selected_morningstar if m != "None"]
        include_none_ms = "None" in selected_morningstar

        if include_none_ms and active_ms:
            dff = dff[dff["Morningstar"].isin(active_ms) | dff["Morningstar"].eq("")]
        elif include_none_ms:
            dff = dff[dff["Morningstar"].eq("")]
        elif active_ms:
            dff = dff[dff["Morningstar"].isin(active_ms)]


    if selected_sri:
        dff = dff[dff["SRI"].isin(selected_sri)]
        dff_ranking = dff_ranking[dff_ranking["SRI"].isin(selected_sri)]


    if selected_asset_classes:
        dff = dff[dff["AssetClass"].isin(selected_asset_classes)]

    if selected_benchmark:
        dff = dff[dff["BenchmarkFlag"].isin(selected_benchmark)]

    if selected_holding_period:
        active_holding_periods = [v for v in selected_holding_period if v != "None"]
        include_none_holding = "None" in selected_holding_period
        if include_none_holding and active_holding_periods:
            dff = dff[dff["HoldingPeriod"].isin(active_holding_periods) | dff["HoldingPeriod"].eq("")]
        elif include_none_holding:
            dff = dff[dff["HoldingPeriod"].eq("")]
        elif active_holding_periods:
            dff = dff[dff["HoldingPeriod"].isin(active_holding_periods)]

    if selected_sr:
        active_sr = [v for v in selected_sr if v != "None"]
        include_none_sr = "None" in selected_sr
        if include_none_sr and active_sr:
            dff = dff[dff["S/R"].isin(active_sr) | dff["S/R"].eq("")]
        elif include_none_sr:
            dff = dff[dff["S/R"].eq("")]
        elif active_sr:
            dff = dff[dff["S/R"].isin(active_sr)]



    if selected_labels:
        active_labels = [l for l in selected_labels if l != "None"]
        include_none  = "None" in selected_labels

        if include_none and active_labels:
            dff = dff[dff["Label"].isin(active_labels) | dff["Label"].eq("")]
        elif include_none:
            dff = dff[dff["Label"].eq("")]
        elif active_labels:
            dff = dff[dff["Label"].isin(active_labels)]

    if selected_ladder_asset_classes:
        dff_ranking = dff_ranking[dff_ranking["AssetClass"].isin(selected_ladder_asset_classes)]


    if dff.empty:
        st.warning("Aucune donnée après filtres.")
        return

    st.markdown(
        "<div class='range-section-title' style='font-size:1.15rem;margin-bottom:0.4rem;'>Range Matrix</div>",
        unsafe_allow_html=True,
    )
    matrix_page_html = build_range_matrix_page_html(dff)
    components.html(
        _build_fullscreen_iframe_component(
            preview_html=matrix_page_html,
            fullscreen_html=matrix_page_html,
            root_id="ro_matrix",
            preview_height=980,
        ),
        height=1040,
        scrolling=False,
    )


main()

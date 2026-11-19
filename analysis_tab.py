# file: analysis_tab.py
from __future__ import annotations

import datetime
import html
import io
import re
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from typing import Any, Callable, List, Optional, Sequence
from comments import render_llm_comments_section


import numpy as np
import openpyxl
import pandas as pd
import plotly.express as px
import plotly.graph_objects as go
import requests
import streamlit as st
import urllib3
from dateutil.relativedelta import relativedelta


urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

# =============================================================================
# Cache compatibility
# =============================================================================
try:
    cache_data = st.cache_data
except Exception:
    cache_data = st.cache

# =============================================================================
# Fund-specific rules
# =============================================================================
FUND_NO_BENCHMARK: set[str] = {"E190"}
FUND_PTF_START_DATE: dict[str, pd.Timestamp] = {
    "E190": pd.Timestamp("2018-03-30"),
    "PF78272": pd.Timestamp("2019-11-01"),
}

# =============================================================================
# Analysis tab theme
# =============================================================================
ANALYSIS_THEME: dict[str, str] = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "bg": "#121A2A",
    "bg2": "#182437",
    "panel": "rgba(18, 26, 42, 0.72)",
    "panel2": "rgba(14, 20, 33, 0.86)",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.78)",
    "muted2": "rgba(244,250,255,0.62)",
    "danger": "#FF6B6B",
    "success": "#33C481",
    "card_border": "rgba(0, 160, 227, 0.26)",
    "card_border_strong": "rgba(0, 160, 227, 0.48)",
    "chart_secondary": "#9BC4E8",
    "chart_accent": "#39B2B6",
    "grid": "rgba(255,255,255,0.14)",
    "grid2": "rgba(255,255,255,0.20)",
    "shadow": "0 22px 60px rgba(0,0,0,0.36)",
    "shadow2": "0 10px 28px rgba(0,0,0,0.24)",
}
LEGEND_TEXT_COLOR = "#FFFFFF"
EXPOSURE_OTHER_LABEL = "Others"

px.defaults.template = "plotly_dark"


# =============================================================================
# Helpers (Data / Formatting)
# =============================================================================
def _read_excel_safe_usecols(path: Path, sheet_name: str, usecols: str | None = None, **kwargs) -> pd.DataFrame:
    try:
        return pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl", usecols=usecols, **kwargs)
    except (pd.errors.ParserError, ValueError):
        return pd.read_excel(path, sheet_name=sheet_name, engine="openpyxl", **kwargs)


def _to_num(x: Any):
    if pd.isna(x):
        return np.nan
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = str(x).replace("\xa0", "").replace(" ", "")
    s = re.sub(r"[^0-9\-\.\,]", "", s)
    s = s.replace(",", "")
    return pd.to_numeric(s, errors="coerce")


def _to_date(s: pd.Series) -> pd.Series:
    d = pd.to_datetime(s, errors="coerce", dayfirst=True)
    if d.isna().all():
        d = pd.to_datetime("1899-12-30") + pd.to_timedelta(pd.to_numeric(s, errors="coerce"), unit="D")
    return d


def _scale_pct_series_if_needed(s: pd.Series) -> pd.Series:
    x = pd.to_numeric(s, errors="coerce")
    mx = x.dropna().abs().max() if x is not None else np.nan
    if pd.notna(mx) and mx > 1.5 and mx <= 1000:
        return x / 100.0
    return x


def _scale_pct_df_if_needed(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    if df is None or df.empty or not cols:
        return df
    existing = [c for c in cols if c in df.columns]
    if not existing:
        return df
    mx = df[existing].max(numeric_only=True).max()
    if pd.notna(mx) and mx > 1.5:
        df[existing] = df[existing] / 100.0
    return df


def downsample_month_end_last(df: pd.DataFrame, date_col: str, value_cols: list[str]) -> pd.DataFrame:
    if df is None or df.empty or date_col not in df.columns:
        return df
    keep_cols = [date_col] + [c for c in value_cols if c in df.columns]
    if len(keep_cols) <= 1:
        return df[[date_col]].copy()

    x = df[keep_cols].copy()
    x[date_col] = pd.to_datetime(x[date_col], errors="coerce", dayfirst=True)
    x = x.dropna(subset=[date_col]).sort_values(date_col)
    if x.empty:
        return x

    per = x[date_col].dt.to_period("M")
    idx = x.groupby(per, sort=True)[date_col].idxmax()
    out = x.loc[idx].sort_values(date_col).reset_index(drop=True)
    return out


def last_update_caption_from_dates(df: pd.DataFrame, date_col: str = "Date") -> str:
    if df is None or df.empty or date_col not in df.columns:
        return "Last update: —"
    d = pd.to_datetime(df[date_col], errors="coerce", dayfirst=True).dropna()
    if d.empty:
        return "Last update: —"
    return f"Last update: {d.max():%d/%m/%Y}"


def _detect_date_column(df: pd.DataFrame) -> str | None:
    if df is None or df.empty:
        return None
    for c in df.columns:
        if isinstance(c, str) and c.strip().lower() == "date":
            return c
    for c in df.columns:
        if isinstance(c, str) and "date" in c.lower():
            return c
    c0 = df.columns[0]
    try:
        x = pd.to_datetime(df[c0], errors="coerce", dayfirst=True)
        if x.notna().sum() >= max(5, int(0.4 * len(df))):
            return str(c0)
    except Exception:
        pass
    return None


def _normalize_timeseries_df_numeric(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return pd.DataFrame(columns=["Date"])

    out = df.copy()
    out = out.dropna(axis=0, how="all").dropna(axis=1, how="all")

    date_col = _detect_date_column(out)
    if date_col is None:
        return out

    if date_col != "Date":
        out = out.rename(columns={date_col: "Date"})
    out["Date"] = _to_date(out["Date"])

    for c in out.columns:
        if c == "Date":
            continue
        out[c] = out[c].map(_to_num)

    out = out.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)
    return out


def _apply_min_date(df: pd.DataFrame, min_date: pd.Timestamp | None) -> pd.DataFrame:
    if df is None or df.empty or min_date is None or "Date" not in df.columns:
        return df
    out = df.copy()
    out["Date"] = pd.to_datetime(out["Date"], errors="coerce", dayfirst=True)
    out = out.dropna(subset=["Date"])
    return out[out["Date"] >= min_date].copy()


def _trim_to_first_fund_data(
    df: pd.DataFrame,
    fund_columns: Sequence[str],
    date_column: str = "Date",
) -> pd.DataFrame:
    """Keep chart dates from the first available fund observation."""
    if df is None or df.empty or date_column not in df.columns:
        return df

    available_columns = [
        column
        for column in fund_columns
        if column in df.columns
    ]
    if not available_columns:
        return df.iloc[0:0].copy()

    numeric_values = df[available_columns].apply(
        pd.to_numeric,
        errors="coerce",
    )
    fund_rows = numeric_values.notna().any(axis=1)

    if not fund_rows.any():
        return df.iloc[0:0].copy()

    first_fund_date = pd.to_datetime(
        df.loc[fund_rows, date_column],
        errors="coerce",
    ).min()

    if pd.isna(first_fund_date):
        return df.iloc[0:0].copy()

    dates = pd.to_datetime(
        df[date_column],
        errors="coerce",
    )
    return df[dates >= first_fund_date].copy()


def _safe_sheet_read(path: Path, sheet: str, *, header: int | None = 0) -> tuple[pd.DataFrame, str | None]:
    try:
        df = pd.read_excel(path, sheet_name=sheet, engine="openpyxl", header=header)
        df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
        return df, None
    except Exception as e:
        return pd.DataFrame(), f"Unable to read sheet '{sheet}': {e}"


def _format_metric(v: Any, suffix: str = "") -> str:
    if v is None or pd.isna(v):
        return "—"
    try:
        x = float(v)
        if suffix == "%":
            return f"{x:.2%}"
        return f"{x:,.2f}".replace(",", " ")
    except Exception:
        return str(v)

def _prev_year_end(year: int) -> pd.Timestamp:
    return pd.Timestamp(year=year - 1, month=12, day=31)


def _make_card(title: str, value: str, sub: str = "") -> None:
    st.markdown(
        f"""
<div class="kpi-card">
  <div class="kpi-label">{html.escape(title)}</div>
  <div class="kpi-value">{value}</div>
  <div class="kpi-sub">{html.escape(sub)}</div>
</div>
""",
        unsafe_allow_html=True,
    )


def _make_card_rich(title: str, main_value: str, right_small_html: str = "", sub: str = "") -> None:
    st.markdown(
        f"""
<div class="kpi-card">
  <div class="kpi-label">{html.escape(title)}</div>
  <div class="kpi-value" style="display:flex; align-items:baseline; gap:10px; flex-wrap:wrap;">
    <span>{main_value}</span>
    {right_small_html}
  </div>
  <div class="kpi-sub">{html.escape(sub)}</div>
</div>
""",
        unsafe_allow_html=True,
    )


def _info_missing(sheet: str, detail: str) -> None:
    st.warning(f"Missing data — {sheet}: {detail}")


def _norm_col(s: Any) -> str:
    x = "" if s is None else str(s)
    x = x.replace("\xa0", " ")
    x = re.sub(r"\s+", " ", x).strip()
    x = x.replace(" | ", "|").replace("| ", "|").replace(" |", "|")
    return x.lower().replace(" ", "")


def _find_col(df: pd.DataFrame, wanted: str) -> str | None:
    if df is None or df.empty:
        return None
    w = _norm_col(wanted)
    for c in df.columns:
        if _norm_col(c) == w:
            return str(c)
    return None


def _display_plot_label(label: Any) -> str:
    s = "" if label is None else str(label).strip()
    if not s or s.lower() in {"unknown", "nan", "none", "(blank)"}:
        return EXPOSURE_OTHER_LABEL
    return s


def _legend_layout(theme: dict[str, str]) -> dict[str, Any]:
    return dict(
        font=dict(color="#FFFFFF", size=12),
        bgcolor="rgba(0,0,0,0)",
        orientation="h",
        yanchor="bottom",
        y=1.08,
        xanchor="left",
        x=0,
    )


def _apply_white_axes_and_titles(
    fig: go.Figure,
    theme: dict[str, str],
    *,
    height: int | None = None,
    y_title: str = "",
    x_title: str = "",
    title_text: str | None = None,
    legend: bool = True,
    x_tickformat: str | None = None,
    y_tickformat: str | None = None,
    y2_title: str | None = None,
) -> go.Figure:
    fig.update_layout(
        template="plotly_dark",
        height=height,
        margin=dict(l=10, r=10, t=34, b=10),
        legend_title_text="",
        legend=_legend_layout(theme) if legend else dict(orientation="h", yanchor="bottom", y=1.08, xanchor="left", x=0),
        xaxis_title=x_title,
        yaxis_title=y_title,
        hovermode="x unified",
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(color="#FFFFFF"),
        title=dict(
            text=(title_text or ""),
            font=dict(color="#FFFFFF", size=16),
            x=0,
            xanchor="left",
        ),
    )
    fig.update_xaxes(
        gridcolor=theme.get("grid", ANALYSIS_THEME["grid"]),
        zerolinecolor=theme.get("grid2", ANALYSIS_THEME["grid2"]),
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        linecolor="rgba(255,255,255,0.35)",
        ticks="outside",
    )
    fig.update_yaxes(
        gridcolor=theme.get("grid", ANALYSIS_THEME["grid"]),
        zerolinecolor=theme.get("grid2", ANALYSIS_THEME["grid2"]),
        tickfont=dict(color="#FFFFFF"),
        title_font=dict(color="#FFFFFF"),
        linecolor="rgba(255,255,255,0.35)",
        ticks="outside",
    )
    if x_tickformat:
        fig.update_xaxes(tickformat=x_tickformat)
    if y_tickformat:
        fig.update_yaxes(tickformat=y_tickformat)
    if y2_title is not None:
        fig.update_layout(
            yaxis2=dict(
                title=dict(text=y2_title, font=dict(color="#FFFFFF")),
                tickfont=dict(color="#FFFFFF"),
            )
        )
    return fig


def _plot_line(
    df: pd.DataFrame,
    y_cols: list[str],
    names: dict[str, str],
    y_title: str,
    theme: dict[str, str],
    height: int = 320,
    pct: bool = False,
    dashed: set[str] | None = None,
) -> None:
    if df is None or df.empty or "Date" not in df.columns:
        st.info("No data available.")
        return

    dashed = dashed or set()
    y_cols = [
        c
        for c in y_cols
        if c in df.columns
        and pd.Series(df[c]).notna().any()
    ]
    if not y_cols:
        st.info("No data available.")
        return

    # Un graphique lié au fonds ne doit pas être créé à partir du seul
    # benchmark : les colonnes PTF/Fund sont prioritaires et obligatoires.
    fund_columns = [
        c for c in y_cols
        if any(token in str(c).upper() for token in ("PTF", "FUND", "NET", "GROSS"))
    ]
    if fund_columns and not any(
        pd.to_numeric(df[c], errors="coerce").notna().any()
        for c in fund_columns
    ):
        st.info("No fund data available.")
        return

    fund_columns = [
        c
        for c in y_cols
        if any(
            token in str(c).upper()
            for token in ("PTF", "FUND", "NET", "GROSS")
        )
    ]
    plot_df = _trim_to_first_fund_data(
        df,
        fund_columns or y_cols,
    )

    if plot_df.empty:
        st.info("No fund data available.")
        return

    fig = go.Figure()
    color_map = {
        "PTF": theme["primary"],
        "REF": theme.get("chart_secondary", "#9BC4E8"),
        "ALT": theme.get("chart_accent", "#39B2B6"),
    }

    for c in y_cols:
        label = names.get(c, c)
        key = "REF" if "REF" in c else ("PTF" if "PTF" in c else "ALT")
        fig.add_trace(
            go.Scatter(
                x=plot_df["Date"],
                y=plot_df[c],
                name=label,
                mode="lines",
                line=dict(width=2.8 if key == "PTF" else 2.0, color=color_map.get(key), dash="dot" if c in dashed else "solid"),
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>" + label + ": %{y:.2%}<extra></extra>"
                    if pct
                    else "%{x|%d/%m/%Y}<br>" + label + ": %{y}<extra></extra>"
                ),
            )
        )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title=y_title,
        title_text=None,
        legend=True,
        y_tickformat=".0%" if pct else None,
    )
    st.plotly_chart(fig, use_container_width=True)


def _plot_ptf_ref_with_optional_diff(
    df: pd.DataFrame,
    col_ptf: str,
    col_ref: str,
    label_ptf: str,
    label_ref: str,
    y_title: str,
    theme: dict[str, str],
    show_ref: bool,
    show_diff_y2: bool,
    pct: bool,
    height: int = 360,
) -> None:
    if df is None or df.empty or "Date" not in df.columns or col_ptf not in df.columns:
        st.info("No data available.")
        return

    y_ptf = pd.to_numeric(df[col_ptf], errors="coerce")
    if not y_ptf.notna().any():
        st.info("No fund data available.")
        return

    x = df["Date"]
    y_ref = (
        pd.to_numeric(df[col_ref], errors="coerce")
        if (col_ref in df.columns and show_ref)
        else pd.Series(np.nan, index=df.index)
    )

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=x,
            y=y_ptf,
            name=label_ptf,
            mode="lines",
            line=dict(width=2.8, color=theme["primary"]),
            hovertemplate=(
                ("%{x|%d/%m/%Y}<br>" + label_ptf + ": %{y:.2%}<extra></extra>")
                if pct
                else ("%{x|%d/%m/%Y}<br>" + label_ptf + ": %{y}<extra></extra>")
            ),
        )
    )

    if show_ref and col_ref in df.columns and pd.Series(y_ref).notna().any():
        fig.add_trace(
            go.Scatter(
                x=x,
                y=y_ref,
                name=label_ref,
                mode="lines",
                line=dict(width=2.2, color=theme.get("chart_secondary", "#9BC4E8"), dash="dot"),
                hovertemplate=(
                    ("%{x|%d/%m/%Y}<br>" + label_ref + ": %{y:.2%}<extra></extra>")
                    if pct
                    else ("%{x|%d/%m/%Y}<br>" + label_ref + ": %{y}<extra></extra>")
                ),
            )
        )

    if show_diff_y2 and show_ref and col_ref in df.columns and pd.Series(y_ref).notna().any():
        diff = (y_ptf - y_ref).astype(float)
        fig.add_trace(
            go.Bar(
                x=x,
                y=diff,
                name="PTF - REF (rhs)",
                marker=dict(color="rgba(153, 230, 153, 0.38)"),
                yaxis="y2",
                hovertemplate=(
                    ("%{x|%d/%m/%Y}<br>Diff (PTF-REF): %{y:.2%}<extra></extra>")
                    if pct
                    else ("%{x|%d/%m/%Y}<br>Diff (PTF-REF): %{y}<extra></extra>")
                ),
            )
        )
        fig.update_layout(
            barmode="overlay",
            yaxis2=dict(
                title=dict(text="PTF - REF", font=dict(color="#FFFFFF")),
                overlaying="y",
                side="right",
                showgrid=False,
                zeroline=True,
                zerolinecolor="rgba(255,255,255,0.16)",
                tickfont=dict(color="#FFFFFF"),
            ),
        )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title=y_title,
        title_text=None,
        legend=True,
        y_tickformat=".0%" if pct else None,
    )
    st.plotly_chart(fig, use_container_width=True)
    export_columns = ["Date", col_ptf]
    if col_ref in df.columns and show_ref:
        export_columns.append(col_ref)
    export_data = df[export_columns].copy()
    if show_diff_y2 and col_ref in df.columns and show_ref:
        export_data["PTF - REF"] = y_ptf - y_ref
    _download_plot_data(
        export_data,
        label="Download chart data (Excel)",
        filename="analysis_ptf_ref_chart.xlsx",
        key=f"download_ptf_ref_chart_{abs(hash((col_ptf, col_ref, y_title)))}",
    )


def _plot_stacked_area(
    df: pd.DataFrame,
    value_cols: list[str],
    theme: dict[str, str],
    pct: bool = True,
    height: int = 520,
    title_text: str | None = None,
    color_map: dict[str, str] | None = None,
) -> None:
    if df is None or df.empty or "Date" not in df.columns:
        st.info("No data available.")
        return

    value_cols = [
        c
        for c in value_cols
        if c in df.columns
        and pd.Series(df[c]).notna().any()
    ]
    if not value_cols:
        st.info("No data available.")
        return

    if not any(
        pd.to_numeric(df[c], errors="coerce").notna().any()
        for c in value_cols
    ):
        st.info("No fund data available.")
        return

    plot_df = df[["Date"] + value_cols].copy()
    if pct:
        plot_df = _scale_pct_df_if_needed(plot_df, value_cols)

    fig = go.Figure()
    palette = [
        theme.get("primary", ANALYSIS_THEME["primary"]),
        theme.get("chart_secondary", ANALYSIS_THEME["chart_secondary"]),
        theme.get("chart_accent", ANALYSIS_THEME["chart_accent"]),
        "#8B5CF6",
        "#F59E0B",
        "#F97316",
        "#22C55E",
        "#E6325E",
    ]
    for i, c in enumerate(value_cols):
        color = (color_map or {}).get(_display_plot_label(c), palette[i % len(palette)])
        fig.add_trace(
            go.Scatter(
                x=plot_df["Date"],
                y=plot_df[c],
                name=_display_plot_label(c),
                mode="lines",
                line=dict(width=0.8, color=color),
                stackgroup="one",
                groupnorm="fraction" if pct else None,
                hovertemplate=(
                    "<b>%{fullData.name}</b>: %{y:.2%}<extra></extra>"
                    if pct
                    else "<b>%{fullData.name}</b>: %{y}<extra></extra>"
                ),
            )
        )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title="",
        title_text=title_text,
        legend=True,
        y_tickformat=".0%" if pct else None,
    )
    if pct:
        fig.update_yaxes(range=[0, 1])
    st.plotly_chart(fig, use_container_width=True)
    _download_plot_data(
        plot_df,
        label="Download chart data (Excel)",
        filename="analysis_stacked_chart.xlsx",
        key=f"download_stacked_chart_{abs(hash(tuple(value_cols)))}",
    )


# =============================================================================
# Exposures columns parsing (Entity | Metric)
# =============================================================================
def _split_entity_metric(col: Any) -> tuple[str, str] | None:
    if col is None:
        return None
    s = str(col).strip()
    if " | " not in s:
        return None
    left, right = s.split(" | ", 1)
    left = left.strip()
    right = right.strip()
    if not left or not right:
        return None
    return left, right


def _pick_entity_metric_columns(df: pd.DataFrame, metric_token: str) -> list[str]:
    token = metric_token.strip().lower()
    out: list[str] = []
    for c in df.columns:
        if str(c).strip().lower() == "date":
            continue
        sp = _split_entity_metric(c)
        if not sp:
            continue
        _entity, metric = sp
        if metric.strip().lower() == token:
            out.append(str(c))
    return out


def _rename_entity_columns(df: pd.DataFrame, cols: list[str]) -> pd.DataFrame:
    ren: dict[str, str] = {}
    for c in cols:
        sp = _split_entity_metric(c)
        if not sp:
            continue
        entity, _metric = sp
        ren[c] = entity
    return df.rename(columns=ren)


def _entity_key(name: Any) -> str:
    s = "" if name is None else str(name)
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s.lower()


def _pick_canonical_entity_name(variants: list[str]) -> str:
    def is_all_caps(x: str) -> bool:
        letters = re.sub(r"[^A-Za-z]", "", x)
        if len(letters) <= 3:
            return False
        return letters.isupper()

    for v in variants:
        if v and not is_all_caps(v):
            return v
    return variants[0] if variants else ""


def _dedupe_entity_columns_case_insensitive(df: pd.DataFrame) -> pd.DataFrame:
    if df is None or df.empty:
        return df
    if "Date" not in df.columns:
        return df

    cols = [c for c in df.columns if c != "Date"]
    groups: dict[str, list[str]] = {}
    for c in cols:
        groups.setdefault(_entity_key(c), []).append(str(c))

    if all(len(v) == 1 for v in groups.values()):
        return df

    out = df[["Date"]].copy()
    for _k, variants in groups.items():
        canon = _pick_canonical_entity_name(variants)
        if len(variants) == 1:
            out[canon] = df[variants[0]]
        else:
            out[canon] = df[variants].sum(axis=1, numeric_only=True)
    return out


def _collapse_others_by_entity(
    df: pd.DataFrame,
    entity_cols: list[str],
    keep_entities: list[str],
    label_others: str = EXPOSURE_OTHER_LABEL,
) -> tuple[pd.DataFrame, list[str]]:
    if df is None or df.empty or "Date" not in df.columns:
        return df, entity_cols

    keep_norm = {k.strip().lower() for k in keep_entities}
    keep_cols = [c for c in entity_cols if str(c).strip().lower() in keep_norm]
    other_cols = [c for c in entity_cols if c not in keep_cols]

    out = df[["Date"] + keep_cols].copy()
    if other_cols:
        out[label_others] = df[other_cols].sum(axis=1, numeric_only=True)
        plot_cols = keep_cols + [label_others]
    else:
        plot_cols = keep_cols

    return out, plot_cols


def _selected_entities_default(all_entities: list[str], defaults: list[str]) -> list[str]:
    all_map = {e.strip().lower(): e for e in all_entities}
    out = []
    for d in defaults:
        k = d.strip().lower()
        if k in all_map:
            out.append(all_map[k])
    return out if out else all_entities[: min(len(all_entities), 8)]


def _plot_entity_totals_with_optional_diff(
    df_ptf: pd.DataFrame,
    df_ref: pd.DataFrame,
    entities: list[str],
    title: str,
    y_title: str,
    theme: dict[str, str],
    show_diff_y2: bool,
    height: int = 460,
) -> None:
    if df_ptf is None or df_ptf.empty or "Date" not in df_ptf.columns:
        st.info("No data available.")
        return
    if df_ref is None or df_ref.empty or "Date" not in df_ref.columns:
        st.info("No benchmark data available.")
        return

    p = df_ptf[["Date"] + [c for c in entities if c in df_ptf.columns]].copy()
    r = df_ref[["Date"] + [c for c in entities if c in df_ref.columns]].copy()

    p_sum = p.drop(columns=["Date"]).sum(axis=1, numeric_only=True)
    r_sum = r.drop(columns=["Date"]).sum(axis=1, numeric_only=True)

    if not pd.to_numeric(p_sum, errors="coerce").notna().any():
        st.info("No fund data available.")
        return

    x = p["Date"]

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=x,
            y=p_sum,
            name="Fund (PTF) — total",
            mode="lines",
            line=dict(width=2.8, color=theme["primary"]),
            hovertemplate="%{x|%d/%m/%Y}<br>Fund total: %{y}<extra></extra>",
        )
    )
    fig.add_trace(
        go.Scatter(
            x=x,
            y=r_sum,
            name="Benchmark (REF) — total",
            mode="lines",
            line=dict(width=2.2, color=theme.get("chart_secondary", "#001C4B"), dash="dot"),
            hovertemplate="%{x|%d/%m/%Y}<br>Benchmark total: %{y}<extra></extra>",
        )
    )

    if show_diff_y2:
        diff = p_sum - r_sum
        fig.add_trace(
            go.Bar(
                x=x,
                y=diff,
                name="PTF - REF (rhs)",
                marker=dict(color="rgba(153, 230, 153, 0.38)"),
                yaxis="y2",
                hovertemplate="%{x|%d/%m/%Y}<br>Diff (PTF-REF): %{y}<extra></extra>",
            )
        )
        fig.update_layout(
            barmode="overlay",
            yaxis2=dict(
                title=dict(text="PTF - REF", font=dict(color="#FFFFFF")),
                overlaying="y",
                side="right",
                showgrid=False,
                zeroline=True,
                zerolinecolor="rgba(255,255,255,0.16)",
                tickfont=dict(color="#FFFFFF"),
            ),
        )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title=y_title,
        title_text=title,
        legend=True,
    )
    st.plotly_chart(fig, use_container_width=True)
    _download_plot_data(
        pd.DataFrame({
            "Date": x,
            "Fund (PTF) — total": p_sum,
            "Benchmark (REF) — total": r_sum,
            "PTF - REF": p_sum - r_sum,
        }),
        label="Download chart data (Excel)",
        filename="analysis_entity_totals.xlsx",
        key=f"download_entity_totals_{abs(hash(title))}",
    )


def _plot_entity_totals_ptf_only(
    df_ptf: pd.DataFrame,
    entities: list[str],
    title: str,
    y_title: str,
    theme: dict[str, str],
    height: int = 460,
) -> None:
    if df_ptf is None or df_ptf.empty or "Date" not in df_ptf.columns:
        st.info("No data available.")
        return

    p = df_ptf[["Date"] + [c for c in entities if c in df_ptf.columns]].copy()
    p_sum = p.drop(columns=["Date"]).sum(axis=1, numeric_only=True)

    if not pd.to_numeric(p_sum, errors="coerce").notna().any():
        st.info("No fund data available.")
        return

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=p["Date"],
            y=p_sum,
            name="Fund (PTF) — total",
            mode="lines",
            line=dict(width=2.8, color=theme["primary"]),
            hovertemplate="%{x|%d/%m/%Y}<br>Fund total: %{y}<extra></extra>",
        )
    )
    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title=y_title,
        title_text=title,
        legend=True,
    )
    st.plotly_chart(fig, use_container_width=True)
    _download_plot_data(
        pd.DataFrame({
            "Date": p["Date"],
            "Fund (PTF) — total": p_sum,
        }),
        label="Download chart data (Excel)",
        filename="analysis_entity_totals_fund.xlsx",
        key=f"download_entity_totals_fund_{abs(hash(title))}",
    )


# =============================================================================
# KPI & Exposures "PTF-REF difference" helpers
# =============================================================================
def _month_end_last_two(df: pd.DataFrame, date_col: str, col: str) -> tuple[float | None, float | None]:
    if df is None or df.empty or date_col not in df.columns or col not in df.columns:
        return None, None
    tmp = df[[date_col, col]].copy()
    tmp[date_col] = pd.to_datetime(tmp[date_col], errors="coerce", dayfirst=True)
    tmp[col] = pd.to_numeric(tmp[col], errors="coerce")
    tmp = tmp.dropna(subset=[date_col]).sort_values(date_col)
    tmp = tmp.dropna(subset=[col])
    if tmp.empty:
        return None, None
    me = downsample_month_end_last(tmp, date_col, [col])
    if me.empty:
        return None, None
    last = float(me[col].iloc[-1]) if pd.notna(me[col].iloc[-1]) else None
    prev = float(me[col].iloc[-2]) if len(me) >= 2 and pd.notna(me[col].iloc[-2]) else None
    return last, prev


def _kpi_delta_html_amount(delta: float | None, theme: dict[str, str], unit_suffix: str = "") -> str:
    if delta is None or pd.isna(delta):
        return ""
    color = theme.get("success", "#33C481") if delta > 0 else (theme.get("danger", "#FF6B6B") if delta < 0 else "rgba(255,255,255,0.64)")
    sign = "+" if delta > 0 else ("-" if delta < 0 else "")
    val = f"{abs(delta):,.2f}".replace(",", " ")
    return f"<span style='font-size:0.95rem; font-weight:700; color:{color};'>{sign}{val}{unit_suffix}</span>"


def _kpi_spread_html_with_mom_arrow(
    spread: float | None,
    spread_change: float | None,
    theme: dict[str, str],
    fmt: Callable[[float], str] | None = None,
) -> str:
    if spread is None or pd.isna(spread):
        return ""
    fmt = fmt or (lambda x: f"{x:,.2f}".replace(",", " "))
    if spread_change is None or pd.isna(spread_change) or spread_change == 0:
        arrow = "▶"
        color = "rgba(255,255,255,0.64)"
    elif spread_change > 0:
        arrow = "▲"
        color = theme.get("success", "#33C481")
    else:
        arrow = "▼"
        color = theme.get("danger", "#FF6B6B")

    return (
        "<span style='font-size:0.95rem; font-weight:700; color:#FFFFFF;'>"
        f"{fmt(float(spread))}"
        "</span>"
        f"<span style='font-size:0.95rem; font-weight:900; color:{color}; margin-left:6px;'>{arrow}</span>"
    )


def _exposure_diff_timeseries(
    df: pd.DataFrame,
    token_ptf: str,
    token_ref: str,
) -> tuple[pd.DataFrame, list[str], str | None]:
    if df is None or df.empty or "Date" not in df.columns:
        return pd.DataFrame(columns=["Date"]), [], "No timeseries detected."

    cols_ptf = _pick_entity_metric_columns(df, token_ptf)
    cols_ref = _pick_entity_metric_columns(df, token_ref)
    if not cols_ptf or not cols_ref:
        return pd.DataFrame(columns=["Date"]), [], f"Missing columns for {token_ptf} / {token_ref}"

    ptf = _rename_entity_columns(df[["Date"] + cols_ptf].copy(), cols_ptf)
    ref = _rename_entity_columns(df[["Date"] + cols_ref].copy(), cols_ref)

    ptf = _dedupe_entity_columns_case_insensitive(ptf)
    ref = _dedupe_entity_columns_case_insensitive(ref)

    entities = sorted(list((set(ptf.columns) - {"Date"}) & (set(ref.columns) - {"Date"})))
    if not entities:
        return pd.DataFrame(columns=["Date"]), [], "Unable to detect entity names from 'Entity | Metric' columns."

    p = ptf[["Date"] + entities].copy().add_suffix("__ptf")
    p = p.rename(columns={"Date__ptf": "Date"})
    r = ref[["Date"] + entities].copy().add_suffix("__ref")
    r = r.rename(columns={"Date__ref": "Date"})
    m = p.merge(r, on="Date", how="inner").sort_values("Date")

    ptf_cols = [f"{e}__ptf" for e in entities]
    ref_cols = [f"{e}__ref" for e in entities]
    for c in ptf_cols + ref_cols:
        m[c] = pd.to_numeric(m[c], errors="coerce")

    ok_ptf = m[ptf_cols].notna().any(axis=1)
    ok_ref = m[ref_cols].notna().any(axis=1)
    m = m[ok_ptf & ok_ref].copy()
    if m.empty:
        return pd.DataFrame(columns=["Date"]), [], "No valid dates after filtering broken PTF/REF rows."

    out = pd.DataFrame({"Date": m["Date"]})
    for e in entities:
        out[e] = m[f"{e}__ptf"] - m[f"{e}__ref"]

    out = out.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)

    entities_kept = [e for e in entities if pd.to_numeric(out[e], errors="coerce").notna().any()]
    out = out[["Date"] + entities_kept].copy()

    if not entities_kept:
        return pd.DataFrame(columns=["Date"]), [], "No entities with usable data after filtering."

    return out, entities_kept, None


def _default_month_window(min_d: datetime.date, max_d: datetime.date, months: int) -> tuple[datetime.date, datetime.date]:
    end = max_d
    try:
        start_ts = pd.Timestamp(max_d) - pd.DateOffset(months=months)
        start = start_ts.date()
    except Exception:
        start = min_d
    if start < min_d:
        start = min_d
    if start > end:
        start = min_d
    return start, end

def _glass_perf_table_css(theme: dict[str, str]) -> str:
    return f"""
    <style>
    .perf-table-wrap {{
      background:
        linear-gradient(180deg, rgba(18, 25, 40, 0.84), rgba(10, 15, 26, 0.78));
      border: 1px solid {theme["card_border_strong"]};
      border-radius: 18px;
      box-shadow: {theme["shadow2"]};
      backdrop-filter: blur(18px) saturate(150%);
      -webkit-backdrop-filter: blur(18px) saturate(150%);
      overflow: hidden;
      margin-bottom: 14px;
    }}
    .perf-table-head {{
      padding: 14px 16px 10px 16px;
      border-bottom: 1px solid rgba(255,255,255,0.10);
    }}
    .perf-table-title {{
      font-size: 1rem;
      font-weight: 850;
      color: #FFFFFF;
      line-height: 1.1;
    }}
    .perf-table-scroll {{
      max-height: 420px;
      overflow: auto;
    }}
    table.perf-table {{
      width: 100%;
      border-collapse: separate;
      border-spacing: 0;
      color: #F4FAFF;
      font-size: 0.92rem;
    }}
    table.perf-table thead th {{
      position: sticky;
      top: 0;
      z-index: 2;
      background: rgba(0, 160, 227, 0.16);
      color: #FFFFFF;
      text-align: left;
      padding: 10px 12px;
      border-bottom: 1px solid rgba(255,255,255,0.14);
      font-weight: 850;
      white-space: nowrap;
    }}
    table.perf-table tbody td {{
      padding: 10px 12px;
      border-bottom: 1px solid rgba(255,255,255,0.06);
      vertical-align: middle;
    }}
    table.perf-table tbody tr:nth-child(even) td {{
      background: rgba(255,255,255,0.025);
    }}
    table.perf-table tbody tr:hover td {{
      background: rgba(0,160,227,0.10);
    }}
    .perf-num-pos {{ color: #33C481; font-weight: 800; }}
    .perf-num-neg {{ color: #FF6B6B; font-weight: 800; }}
    .perf-num-neutral {{ color: rgba(255,255,255,0.85); font-weight: 700; }}
    </style>
    """


def _glass_table_css(theme: dict[str, str]) -> str:
    return f"""
    <style>
    .glass-table-wrap {{
      background:
        linear-gradient(180deg, rgba(12, 18, 31, 0.88), rgba(8, 12, 22, 0.82));
      border: 1px solid {theme["card_border_strong"]};
      border-radius: 18px;
      box-shadow: {theme["shadow2"]};
      backdrop-filter: blur(18px) saturate(150%);
      -webkit-backdrop-filter: blur(18px) saturate(150%);
      overflow: hidden;
    }}
    .glass-table-head {{
      padding: 14px 16px 10px 16px;
      border-bottom: 1px solid rgba(255,255,255,0.10);
    }}
    .glass-table-title {{
      font-size: 1rem;
      font-weight: 850;
      color: #FFFFFF;
      line-height: 1.1;
    }}
    .glass-table-subtitle {{
      margin-top: 4px;
      font-size: 0.78rem;
      color: rgba(255,255,255,0.68);
    }}
    .glass-table-scroll {{
      max-height: 620px;
      overflow: auto;
    }}
    table.glass-table {{
      width: 100%;
      border-collapse: separate;
      border-spacing: 0;
      color: #F4FAFF;
      font-size: 0.92rem;
    }}
    table.glass-table thead th {{
      position: sticky;
      top: 0;
      z-index: 2;
      background: rgba(0, 160, 227, 0.16);
      color: #FFFFFF;
      text-align: left;
      padding: 10px 12px;
      border-bottom: 1px solid rgba(255,255,255,0.14);
      font-weight: 850;
      white-space: nowrap;
    }}
    table.glass-table tbody td {{
      padding: 10px 12px;
      border-bottom: 1px solid rgba(255,255,255,0.06);
      vertical-align: top;
    }}
    table.glass-table tbody tr:nth-child(even) td {{
      background: rgba(255,255,255,0.025);
    }}
    table.glass-table tbody tr:hover td {{
      background: rgba(0,160,227,0.10);
    }}
    .glass-num-pos {{ color: #33C481; font-weight: 800; }}
    .glass-num-neg {{ color: #FF6B6B; font-weight: 800; }}
    .glass-num-neutral {{ color: rgba(255,255,255,0.85); font-weight: 700; }}
    .glass-pill-up {{
      display:inline-flex; align-items:center; justify-content:center;
      padding: 2px 8px; border-radius: 999px;
      background: rgba(51,196,129,0.14);
      color: #8AF0B8; font-weight: 900; font-size: 0.8rem;
    }}
    .glass-pill-down {{
      display:inline-flex; align-items:center; justify-content:center;
      padding: 2px 8px; border-radius: 999px;
      background: rgba(255,107,107,0.14);
      color: #FFB2B2; font-weight: 900; font-size: 0.8rem;
    }}
    .glass-pill-flat {{
      display:inline-flex; align-items:center; justify-content:center;
      padding: 2px 8px; border-radius: 999px;
      background: rgba(255,255,255,0.08);
      color: rgba(255,255,255,0.9); font-weight: 900; font-size: 0.8rem;
    }}
    .glass-note {{
      padding: 0 16px 14px 16px;
      font-size: 0.74rem;
      color: rgba(255,255,255,0.64);
    }}
    .glass-attribution-category {{
      font-weight: 850;
      color: #FFFFFF;
    }}
    .glass-attribution-total {{
      background: rgba(0,160,227,0.10) !important;
      font-weight: 900 !important;
    }}
    .glass-attribution-parent {{
      background: rgba(0,160,227,0.16) !important;
      font-weight: 900 !important;
    }}
    </style>
    """


def _fmt_table_cell(val: Any, *, pct: bool = False) -> str:
    if val is None or (isinstance(val, float) and np.isnan(val)):
        return "—"
    if isinstance(val, (pd.Timestamp, datetime.datetime, datetime.date)):
        try:
            return pd.Timestamp(val).strftime("%d/%m/%Y")
        except Exception:
            return str(val)
    if isinstance(val, (int, np.integer)):
        return f"{int(val):,}".replace(",", " ")
    if isinstance(val, (float, np.floating)):
        x = float(val)
        if pct:
            return f"{x:.2%}"
        return f"{x:,.2f}".replace(",", " ")
    return html.escape(str(val))


def _render_html_table(
    df: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    pct_cols: set[str] | None = None,
    num_cols: set[str] | None = None,
    highlight_total_rows: bool = False,
    highlight_parent_rows: bool = False,
    highlight_col: str | None = None,
    render_trend_pill: bool = False,
    note: str = "",
) -> None:
    if df is None or df.empty:
        st.info("No data available.")
        return

    pct_cols = pct_cols or set()
    num_cols = num_cols or set()

    rows_html: list[str] = []
    for _, row in df.iterrows():
        row_classes: list[str] = []
        row_label = str(row.get(highlight_col, "")) if highlight_col else ""
        row_label_norm = row_label.strip().lower()

        if highlight_total_rows and ("total" in row_label_norm):
            row_classes.append("glass-attribution-total")
        elif highlight_parent_rows and row_label_norm in {"rates", "credit", "crédit", "currencies"}:
            row_classes.append("glass-attribution-parent")

        tds: list[str] = []
        for c in df.columns:
            v = row.get(c, "")
            if render_trend_pill and c == "Trend":
                vv = str(v)
                if vv == "▲":
                    cell = "<span class='glass-pill-up'>▲</span>"
                elif vv == "▼":
                    cell = "<span class='glass-pill-down'>▼</span>"
                else:
                    cell = "<span class='glass-pill-flat'>▶</span>"
                tds.append(f"<td>{cell}</td>")
                continue

            if c in pct_cols:
                try:
                    x = float(v)
                    if abs(x) <= 1:
                        txt = f"{x:.2%}"
                    else:
                        txt = f"{x:.2f}%"
                except Exception:
                    txt = "—" if pd.isna(v) else html.escape(str(v))
                tds.append(f"<td>{txt}</td>")
                continue

            if c in num_cols:
                try:
                    x = float(v)
                    txt = f"{x:,.2f}".replace(",", " ")
                    if x > 0:
                        cls = "glass-num-pos"
                    elif x < 0:
                        cls = "glass-num-neg"
                    else:
                        cls = "glass-num-neutral"
                    tds.append(f"<td><span class='{cls}'>{txt}</span></td>")
                except Exception:
                    tds.append(f"<td>{'—' if pd.isna(v) else html.escape(str(v))}</td>")
                continue

            if isinstance(v, (pd.Timestamp, datetime.date, datetime.datetime)):
                tds.append(f"<td>{pd.Timestamp(v).strftime('%d/%m/%Y')}</td>")
            else:
                txt = "—" if pd.isna(v) else html.escape(str(v))
                tds.append(f"<td>{txt}</td>")

        rows_html.append(f"<tr class='{' '.join(row_classes)}'>{''.join(tds)}</tr>")

    header_html = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)
    table_html = f"""
    {_glass_table_css(ANALYSIS_THEME)}
    <div class="glass-table-wrap">
      <div class="glass-table-head">
        <div class="glass-table-title">{html.escape(title)}</div>
        {f'<div class="glass-table-subtitle">{html.escape(subtitle)}</div>' if subtitle else ''}
      </div>
      <div class="glass-table-scroll">
        <table class="glass-table">
          <thead><tr>{header_html}</tr></thead>
          <tbody>
            {''.join(rows_html)}
          </tbody>
        </table>
      </div>
      {f'<div class="glass-note">{html.escape(note)}</div>' if note else ''}
    </div>
    """
    st.markdown(table_html, unsafe_allow_html=True)


def _render_exposure_diff_table(
    *,
    raw_df: pd.DataFrame,
    token_ptf: str,
    token_ref: str,
    default_entities: list[str],
    theme: dict[str, str],
    key_prefix: str,
    pct: bool,
    title: str,
    mode: str,
    default_months: int,
) -> None:
    diff_df, all_entities, err = _exposure_diff_timeseries(raw_df, token_ptf=token_ptf, token_ref=token_ref)
    if err:
        _info_missing(title, err)
        return
    if diff_df.empty:
        st.info("No diff data available.")
        return

    value_cols = [c for c in diff_df.columns if c != "Date"]
    diff_me = downsample_month_end_last(diff_df, "Date", value_cols)
    if diff_me.shape[0] < 2:
        st.info("Not enough history to compute M-1 changes.")
        return

    sel = st.multiselect(
        "Entities",
        options=all_entities,
        default=_selected_entities_default(all_entities, default_entities),
        key=f"{key_prefix}_{mode}_entities",
    )
    if not sel:
        st.info("Select at least one entity.")
        return

    if mode == "Snapshot":
        last = diff_me.iloc[-1]
        prev = diff_me.iloc[-2]

        last_dt = pd.to_datetime(last.get("Date"), errors="coerce")
        prev_dt = pd.to_datetime(prev.get("Date"), errors="coerce")

        rows: list[dict[str, Any]] = []
        for e in sel:
            if e not in diff_me.columns:
                continue
            cur = pd.to_numeric(last.get(e, np.nan), errors="coerce")
            prv = pd.to_numeric(prev.get(e, np.nan), errors="coerce")
            if pd.isna(cur):
                continue
            mom = cur - prv if (pd.notna(cur) and pd.notna(prv)) else np.nan

            if pd.notna(mom) and mom > 0:
                arrow = "▲"
            elif pd.notna(mom) and mom < 0:
                arrow = "▼"
            else:
                arrow = "▶"

            rows.append(
                {
                    "Entity": e,
                    "Diff (PTF-REF)": cur,
                    "MoM change": mom,
                    "Trend": arrow,
                }
            )

        snap = pd.DataFrame(rows)
        if snap.empty:
            st.info("No usable snapshot values.")
            return

        snap = snap.sort_values("Diff (PTF-REF)", ascending=False, na_position="last").reset_index(drop=True)

        last_s = f"{last_dt:%Y-%m-%d}" if pd.notna(last_dt) else "—"
        prev_s = f"{prev_dt:%Y-%m-%d}" if pd.notna(prev_dt) else "—"

        st.caption(f"Latest month-end: {last_s} (vs {prev_s})")
        _render_html_table(
            snap[["Entity", "Diff (PTF-REF)", "MoM change", "Trend"]],
            title=f"{title} — Exposure Snapshot",
            subtitle="PTF-REF difference on the latest month-end and month-over-month delta",
            num_cols={"Diff (PTF-REF)", "MoM change"},
            render_trend_pill=True,
        )
        return

    min_d = diff_me["Date"].min().date()
    max_d = diff_me["Date"].max().date()
    default_sd, default_ed = _default_month_window(min_d, max_d, months=default_months)

    c1, c2 = st.columns([1, 1], vertical_alignment="bottom")
    with c1:
        sd = st.date_input(
            "Start",
            value=default_sd,
            min_value=min_d,
            max_value=max_d,
            key=f"{key_prefix}_{mode}_sd",
        )
    with c2:
        ed = st.date_input(
            "End",
            value=default_ed,
            min_value=min_d,
            max_value=max_d,
            key=f"{key_prefix}_{mode}_ed",
        )

    if sd > ed:
        st.error("Start > End")
        return

    sub = diff_me[(diff_me["Date"].dt.date >= sd) & (diff_me["Date"].dt.date <= ed)].copy()
    if sub.empty:
        st.info("No data in selected range.")
        return

    sub = sub.dropna(subset=sel, how="all")
    if sub.empty:
        st.info("No usable data (all selected entities are empty over the selected period).")
        return

    sel = [e for e in sel if pd.to_numeric(sub[e], errors="coerce").notna().any()]
    if not sel:
        st.info("No selected entities with usable data in this date range.")
        return

    hist = sub[["Date"] + sel].copy()
    hist["Date"] = pd.to_datetime(hist["Date"], errors="coerce")
    hist = hist.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)
    hist["Date"] = hist["Date"].dt.strftime("%Y-%m-%d")

    cols = ["Date"] + sel
    _render_html_table(
        hist[cols],
        title=f"{title} — Exposure Historical",
        subtitle="Month-end PTF-REF series for the selected period",
        num_cols=set(sel),
        note="Glass HTML table instead of the default dataframe for a cleaner liquid-glass look.",
    )


# =============================================================================
# Rating helpers
# =============================================================================
_RATING_ORDER = [
    "AAA",
    "AA+",
    "AA",
    "AA-",
    "A+",
    "A",
    "A-",
    "BBB+",
    "BBB",
    "BBB-",
    "BB+",
    "BB",
    "BB-",
    "B+",
    "B",
    "B-",
    "CCC+",
    "CCC",
    "CCC-",
    "CC",
    "C",
    "D",
]
_RATING_TO_SCORE = {r: i for i, r in enumerate(reversed(_RATING_ORDER), start=1)}


def _rating_clean(x: Any) -> str:
    if x is None or (isinstance(x, float) and np.isnan(x)):
        return ""
    s = str(x).strip().upper()
    s = s.replace("\xa0", " ")
    s = " ".join(s.split())
    return s


def _rating_to_score(x: Any) -> float:
    s = _rating_clean(x)
    if not s:
        return np.nan
    return float(_RATING_TO_SCORE.get(s, np.nan))


def _plot_rating(
    df: pd.DataFrame,
    col_ptf: str,
    col_ref: str | None,
    theme: dict[str, str],
    show_ref: bool,
    height: int = 320,
) -> None:
    if df is None or df.empty or "Date" not in df.columns or col_ptf not in df.columns:
        st.info("No rating data available.")
        return

    tmp = df[["Date", col_ptf] + ([col_ref] if (show_ref and col_ref and col_ref in df.columns) else [])].copy()

    tmp["_ptf_rating"] = tmp[col_ptf].astype(str).map(_rating_clean)
    tmp["_ptf_score"] = tmp[col_ptf].map(_rating_to_score)

    if show_ref and col_ref and col_ref in tmp.columns:
        tmp["_ref_rating"] = tmp[col_ref].astype(str).map(_rating_clean)
        tmp["_ref_score"] = tmp[col_ref].map(_rating_to_score)
    else:
        tmp["_ref_score"] = np.nan
        tmp["_ref_rating"] = ""

    used_ratings = set(tmp["_ptf_rating"].dropna().unique().tolist()) | set(tmp["_ref_rating"].dropna().unique().tolist())
    used_ratings = {r for r in used_ratings if r in _RATING_TO_SCORE}
    if not used_ratings:
        st.info("Rating values are present but not recognized (expected e.g. BBB+, A-, ...).")
        return

    tick_ratings_sorted = [r for r in _RATING_ORDER if r in used_ratings]
    tick_vals = [float(_RATING_TO_SCORE[r]) for r in tick_ratings_sorted]
    tick_text = tick_ratings_sorted

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=tmp["Date"],
            y=tmp["_ptf_score"],
            name="Rating (Fund)",
            mode="lines+markers",
            line=dict(width=2.6, color=theme["primary"]),
            marker=dict(size=5),
            customdata=tmp["_ptf_rating"],
            hovertemplate="%{x|%d/%m/%Y}<br>Fund rating: %{customdata}<extra></extra>",
        )
    )
    if show_ref and col_ref and col_ref in df.columns and tmp["_ref_score"].notna().any():
        fig.add_trace(
            go.Scatter(
                x=tmp["Date"],
                y=tmp["_ref_score"],
                name="Rating (Benchmark)",
                mode="lines+markers",
                line=dict(width=2.0, color=theme.get("chart_secondary", "#9BC4E8"), dash="dot"),
                marker=dict(size=5),
                customdata=tmp["_ref_rating"],
                hovertemplate="%{x|%d/%m/%Y}<br>Benchmark rating: %{customdata}<extra></extra>",
            )
        )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=height,
        y_title="Rating",
        title_text=None,
        legend=True,
    )
    fig.update_yaxes(
        tickmode="array",
        tickvals=tick_vals,
        ticktext=tick_text,
        range=[min(tick_vals) - 1, max(tick_vals) + 1],
    )
    st.plotly_chart(fig, use_container_width=True)


# =============================================================================
# FUNDS: file path + loading (DATA_ALL.xlsx per fund code directory)
# =============================================================================
def fund_file_path(funds_dir: Path, code: str) -> Path:
    return funds_dir / code / "DATA_ALL.xlsx"


@cache_data

def load_fund_book(funds_dir: Path, code: str) -> dict[str, pd.DataFrame]:
    path = fund_file_path(funds_dir, code)
    data: dict[str, pd.DataFrame] = {"__path__": pd.DataFrame({"path": [str(path)]})}

    for sheet in ["Performance", "TE", "Attribution", "Comments"]:
        df, _err = _safe_sheet_read(path, sheet)
        data[sheet] = df

    for sheet in [
        "Key Metrics",
        "SECTOR",
        "Sector",
        "Countries",
        "EURUSD_DTS",
        "GSSS Type",
        "GSS Impact",
        "GSSS Impact",
        "GSS Bonds Projects GEO (Analys",
        "ICMA Projects Categories (Anal",
    ]:
        df, _err = _safe_sheet_read(path, sheet)
        data[sheet] = df

    return data


def _get_sheet(book: dict[str, pd.DataFrame], names: Sequence[str]) -> pd.DataFrame:
    for n in names:
        df = book.get(n)
        if df is not None and not df.empty:
            return df
    for n in names:
        if n in book:
            return book[n]
    return pd.DataFrame()


def _fund_title_from_selection(selection: str) -> str:
    return selection.rsplit("(", 1)[0].strip()


def _fund_decalog_from_name(catalog: Any, name: str) -> str | None:
    try:
        dec = catalog.get_url_value(name, field="decalog")
        if dec:
            return str(dec)
    except Exception:
        pass
    m = re.search(r"\(([^)]+)\)", str(name))
    return m.group(1).strip() if m else None


def _extract_key_metrics_timeseries(km_raw: pd.DataFrame) -> pd.DataFrame:
    if km_raw is None or km_raw.empty:
        return pd.DataFrame(columns=["Date"])

    out = km_raw.copy()
    out = out.dropna(axis=0, how="all").dropna(axis=1, how="all")

    date_col = _detect_date_column(out) or out.columns[0]
    if date_col != "Date":
        out = out.rename(columns={date_col: "Date"})
    out["Date"] = _to_date(out["Date"])
    out = out.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)

    for c in list(out.columns):
        if c == "Date":
            continue
        if isinstance(c, str) and "rating" in c.lower():
            out[c] = out[c].astype(str).replace({"nan": ""}).map(_rating_clean)
        else:
            out[c] = out[c].map(_to_num)

    return out


def _merge_aum_into_performance(perf_raw: pd.DataFrame, km_ts: pd.DataFrame) -> pd.DataFrame:
    if perf_raw is None or perf_raw.empty:
        return pd.DataFrame(columns=["Date", "Net", "Gross", "Benchmark", "AuM"])

    perf = perf_raw.copy().dropna(axis=0, how="all").dropna(axis=1, how="all")

    if perf.shape[1] >= 4 and "Date" not in perf.columns:
        cols = list(perf.columns)
        rename = {cols[0]: "Date"}
        if len(cols) > 1:
            rename[cols[1]] = "Net"
        if len(cols) > 2:
            rename[cols[2]] = "Gross"
        if len(cols) > 3:
            rename[cols[3]] = "Benchmark"
        if len(cols) > 4:
            rename[cols[4]] = "AuM"
        perf = perf.rename(columns=rename)

    if "Date" in perf.columns:
        perf["Date"] = _to_date(perf["Date"])
        for c in [c for c in ["Net", "Gross", "Benchmark", "AuM"] if c in perf.columns]:
            perf[c] = perf[c].map(_to_num)
        perf = perf.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)

    if km_ts is None or km_ts.empty or "Date" not in km_ts.columns:
        return perf

    aum_src = _find_col(km_ts, "AuM (M.EUR) | PTF") or "AuM (M.EUR) | PTF"
    if aum_src not in km_ts.columns:
        return perf

    aum = km_ts[["Date", aum_src]].copy().rename(columns={aum_src: "AuM"})
    aum["AuM"] = pd.to_numeric(aum["AuM"], errors="coerce")

    try:
        p = perf.sort_values("Date").copy()
        a = aum.sort_values("Date").copy()
        merged = pd.merge_asof(p, a, on="Date", direction="nearest", tolerance=pd.Timedelta(days=10))
        merged["AuM"] = merged["AuM_y"].combine_first(merged.get("AuM_x"))
        merged = merged.drop(columns=[c for c in ["AuM_x", "AuM_y"] if c in merged.columns])
        return merged
    except Exception:
        try:
            return perf.merge(aum, on="Date", how="left", suffixes=("", "_km"))
        except Exception:
            return perf


# =============================================================================
# Attribution & Comments helpers
# =============================================================================
def _is_blank_cell(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    s = str(v).replace("\xa0", " ").strip()
    return s == "" or s.lower() in {"nan", "none", "na"}


def _parse_year_value(v: Any) -> int | None:
    if _is_blank_cell(v):
        return None
    if isinstance(v, (int, np.integer)):
        y = int(v)
        return y if 1900 <= y <= 2100 else None
    if isinstance(v, float) and float(v).is_integer():
        y = int(v)
        return y if 1900 <= y <= 2100 else None
    s = str(v).strip()
    m = re.fullmatch(r"(\d{4})", s)
    if m:
        y = int(m.group(1))
        return y if 1900 <= y <= 2100 else None
    return None


def _fmt_attribution_num(v: Any) -> str:
    if _is_blank_cell(v):
        return "—"
    try:
        x = float(v)
        if abs(x - round(x)) < 1e-9:
            return f"{int(round(x))}"
        return f"{x:.2f}".rstrip("0").rstrip(".")
    except Exception:
        return str(v).strip()


def _normalize_attribution_category(v: Any) -> str:
    s = "" if v is None else str(v)
    s = s.replace("\xa0", " ").strip()
    s = re.sub(r"\s+", " ", s)
    return s


def _is_total_category(category: Any) -> bool:
    s = _normalize_attribution_category(category).lower()
    return "total" in s


def _is_parent_effect_category(category: Any) -> bool:
    s = _normalize_attribution_category(category).lower()
    s = s.replace("é", "e")
    return s in {"rates", "credit", "crédit", "currencies"}


def _highlight_attribution_row(row: pd.Series) -> list[str]:
    cat = row.get("Category", "")
    if _is_total_category(cat):
        return ["background-color: rgba(0,160,227,0.08); font-weight:900; color:#F4FAFF;"] * len(row)
    if _is_parent_effect_category(cat):
        return ["background-color: rgba(0,160,227,0.14); font-weight:900; color:#F4FAFF;"] * len(row)
    return [""] * len(row)


@cache_data

def load_attribution_table(path_str: str, mtime: float) -> pd.DataFrame:
    path = Path(path_str)
    try:
        raw = pd.read_excel(path, sheet_name="Attribution", engine="openpyxl", header=None)
    except Exception:
        return pd.DataFrame()

    raw = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if raw.empty:
        return pd.DataFrame()

    raw = raw.reset_index(drop=True)

    header_row = None
    best_score = -1
    max_scan = min(len(raw), 15)

    for i in range(max_scan):
        row = raw.iloc[i]
        year_count = sum(_parse_year_value(v) is not None for v in row.iloc[1:].tolist())
        nonempty = sum(not _is_blank_cell(v) for v in row.tolist())
        score = year_count * 10 + nonempty
        if year_count >= 2 and score > best_score:
            best_score = score
            header_row = i

    if header_row is None:
        header_row = 0

    header_vals = raw.iloc[header_row].tolist()
    year_positions: list[int] = []
    year_labels: list[str] = []

    for j in range(1, len(header_vals)):
        y = _parse_year_value(header_vals[j])
        if y is not None:
            year_positions.append(j)
            year_labels.append(str(y))

    if not year_positions:
        year_positions = [j for j in range(1, len(header_vals)) if not _is_blank_cell(header_vals[j])]
        year_labels = [str(header_vals[j]).strip() for j in year_positions]

    data = raw.iloc[header_row + 1 :, [0] + year_positions].copy()
    data.columns = ["Category"] + year_labels

    data["Category"] = (
        data["Category"]
        .astype(str)
        .replace({"nan": "", "None": ""})
        .str.replace("\xa0", " ", regex=False)
        .str.strip()
    )
    data = data[data["Category"].str.len() > 0].copy()
    data = data[~data["Category"].str.lower().isin(["nan", "none"])].copy()

    for c in year_labels:
        data[c] = pd.to_numeric(data[c], errors="coerce")

    total_mask = data["Category"].str.contains(r"\btotal\b", case=False, regex=True, na=False)
    if total_mask.any():
        totals = data[total_mask].copy()
        others = data[~total_mask].copy()
        data = pd.concat([others, totals], ignore_index=True)

    data = data.reset_index(drop=True)
    return data


def _render_attribution_section(xlsx_path: Path) -> None:
    st.markdown("<div class='section-title'>Attribution (annual)</div>", unsafe_allow_html=True)

    try:
        attrib = load_attribution_table(str(xlsx_path), xlsx_path.stat().st_mtime)
    except Exception as e:
        st.error("Unable to load Attribution sheet.")
        st.exception(e)
        return

    if attrib is None or attrib.empty:
        st.info("No attribution data available.")
        return

    _render_html_table(
        attrib,
        title="Attribution",
        num_cols={c for c in attrib.columns if c != "Category"},
        highlight_total_rows=True,
        highlight_parent_rows=True,
        highlight_col="Category",
    )


@cache_data

def load_comments_blocks(path_str: str, mtime: float) -> pd.DataFrame:
    path = Path(path_str)
    try:
        raw = pd.read_excel(path, sheet_name="Comments", engine="openpyxl", header=None)
    except Exception:
        return pd.DataFrame(columns=["Year", "Comment"])

    raw = raw.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if raw.empty:
        return pd.DataFrame(columns=["Year", "Comment"])

    raw = raw.reset_index(drop=True)

    year_col = raw.columns[0]
    text_cols = list(raw.columns[1:])

    rows: list[dict[str, Any]] = []
    current_year: int | None = None

    for _, r in raw.iterrows():
        y = _parse_year_value(r.get(year_col))
        if y is not None:
            current_year = y

        parts: list[str] = []
        for c in text_cols:
            v = r.get(c)
            if _is_blank_cell(v):
                continue
            s = str(v).replace("\r\n", "\n").replace("\r", "\n").replace("\xa0", " ").strip()
            if s:
                parts.append(s)

        comment = "\n".join(parts).strip()

        if current_year is None:
            continue
        if not comment and y is None:
            continue

        rows.append({"Year": current_year, "Comment": comment})

    if not rows:
        return pd.DataFrame(columns=["Year", "Comment"])

    out = pd.DataFrame(rows)

    merged_rows: list[dict[str, Any]] = []
    for year in sorted(out["Year"].dropna().astype(int).unique().tolist(), reverse=True):
        sub = out[out["Year"].eq(year)]
        texts = [t for t in sub["Comment"].astype(str).tolist() if t.strip() and t.strip().lower() not in {"nan", "none"}]
        merged_text = "\n\n".join(texts).strip()
        merged_rows.append({"Year": int(year), "Comment": merged_text})

    return pd.DataFrame(merged_rows)


def _render_comments_section(xlsx_path: Path) -> None:
    st.markdown("<div class='section-title'>Comments</div>", unsafe_allow_html=True)

    try:
        comm = load_comments_blocks(str(xlsx_path), xlsx_path.stat().st_mtime)
    except Exception as e:
        st.error("Unable to load Comments sheet.")
        st.exception(e)
        return

    if comm is None or comm.empty:
        st.info("No comments available.")
        return

    for _, row in comm.iterrows():
        year = int(row["Year"]) if pd.notna(row["Year"]) else None
        txt = str(row.get("Comment", "")).strip()
        with st.expander(f"{year}", expanded=False):
            st.markdown(
                f"""
<div class="analysis-comment-card">
  {txt if txt else "—"}
</div>
""",
                unsafe_allow_html=True,
            )


# =============================================================================
# Remote performance helpers (HistoBase100)
# =============================================================================
AUTO_VIEWS = [("Historique VL Base 100", "HistoBase100"), ("Indicateur risque", "IndicRisque")]


def last_day_previous_month(ref: Optional[datetime.date] = None) -> datetime.date:
    if ref is None:
        ref = datetime.date.today()
    first_of_month = ref.replace(day=1)
    return first_of_month - datetime.timedelta(days=1)


def build_url(template: str, isin_for_url: str, viewkey: str, date_iso: str) -> str:
    nom_enc = requests.utils.quote(str(isin_for_url), safe="")
    key_enc = requests.utils.quote(str(viewkey), safe="")
    url = template.replace("{Nom}", nom_enc).replace("{Type}", key_enc)

    if not date_iso:
        return url

    if url.endswith(("=", "&", "?", "date=")):
        return url + requests.utils.quote(date_iso, safe="")
    if "date=" in url:
        return url + "&date=" + requests.utils.quote(date_iso, safe="")
    sep = "&" if "?" in url else "?"
    return url + f"{sep}date=" + requests.utils.quote(date_iso, safe="")


def parse_value_to_number(x):
    if pd.isna(x):
        return None
    if isinstance(x, (int, float)):
        return float(x)
    s = str(x).strip()
    if s == "":
        return None
    neg = False
    if s.startswith("(") and s.endswith(")"):
        neg = True
        s = s[1:-1]
    s = s.replace("\u00A0", "").replace("\u2009", "").replace(" ", "")
    if s.count(",") > 0 and s.count(".") == 0:
        s = s.replace(",", ".")
    else:
        s = s.replace(",", "")
    if s.endswith("%"):
        try:
            val = float(s[:-1]) / 100.0
            return -val if neg else val
        except Exception:
            return None
    try:
        val = float(s)
        return -val if neg else val
    except Exception:
        return None


def sanitize_and_uniq_cols(df: pd.DataFrame) -> pd.DataFrame:
    cols = list(df.columns)
    new_cols = []
    counts: dict[str, int] = {}
    for c in cols:
        s = "" if c is None else str(c).strip()
        s = s.replace(":", " -").replace("/", " /").replace("\\", " ")
        s = " ".join(s.split())
        base = s if s != "" else "col"
        if base in counts:
            counts[base] += 1
            new = f"{base}__{counts[base]}"
        else:
            counts[base] = 0
            new = base
        new_cols.append(new)
    out = df.copy()
    out.columns = new_cols
    return out


def detect_date_col(df: pd.DataFrame) -> Optional[str]:
    for c in df.columns:
        try:
            if isinstance(c, str) and "date" in c.lower():
                return c
        except Exception:
            continue
    for candidate in ["Date de la perf", "Date de perf", "Date"]:
        if candidate in df.columns:
            return candidate
    return None


def extract_date_series(df: pd.DataFrame, date_col_name: str) -> pd.Series:
    matching_cols = [c for c in df.columns if str(c) == str(date_col_name)]
    if not matching_cols:
        for c in df.columns:
            if isinstance(c, str) and "date" in c.lower():
                matching_cols = [c]
                break
    if not matching_cols:
        return pd.Series([pd.NaT] * len(df), index=df.index)
    if len(matching_cols) == 1:
        s = df[matching_cols[0]]
    else:
        sub = df.loc[:, matching_cols]
        s = sub.bfill(axis=1).iloc[:, 0]
    return pd.to_datetime(s, dayfirst=True, errors="coerce")


def read_html_safe(html_text: str) -> list[pd.DataFrame]:
    try:
        return pd.read_html(io.StringIO(html_text))
    except Exception:
        try:
            return pd.read_html(io.StringIO(html_text), flavor="bs4")
        except Exception:
            return []


def _pick_best_table(tables: list[pd.DataFrame]) -> pd.DataFrame:
    if not tables:
        return pd.DataFrame()

    best = None
    best_score = -1
    for t in tables:
        if t is None or t.empty:
            continue
        cols = [str(c).strip().lower() for c in t.columns]
        has_date = any("date" in c for c in cols)
        score = (100000 if has_date else 0) + (t.shape[0] * max(1, t.shape[1]))
        if score > best_score:
            best_score = score
            best = t
    return best if best is not None else pd.DataFrame()


@cache_data

def fetch_url_content(url: str, verify_ssl: bool, timeout: int = 35) -> Optional[str]:
    try:
        headers = {"User-Agent": "Mozilla/5.0 (Dashboard/Streamlit; requests)"}
        r = requests.get(url, verify=verify_ssl, timeout=timeout, headers=headers, allow_redirects=True)
        if r.status_code >= 400:
            return None
        return r.text
    except Exception:
        return None


def _fetch_one_view(template: str, isin: str, vk: str, date_iso: str, verify_ssl: bool, debug: bool):
    diag: List[dict[str, str]] = []
    url = build_url(template, isin, vk, date_iso)
    if debug:
        diag.append({"view": vk, "url": url, "attempt": "with_date"})
    html_text = fetch_url_content(url, verify_ssl)
    best = pd.DataFrame()
    if html_text:
        best = _pick_best_table(read_html_safe(html_text))

    if best is None or best.empty:
        url2 = build_url(template, isin, vk, "")
        if debug and url2 != url:
            diag.append({"view": vk, "url": url2, "attempt": "no_date"})
        html2 = fetch_url_content(url2, verify_ssl)
        if html2:
            best = _pick_best_table(read_html_safe(html2))

    out: dict[str, pd.DataFrame] = {}
    if best is not None and not best.empty:
        out[date_iso] = best.drop_duplicates()
    return vk, out, diag


@cache_data

def fetch_auto_views(template: str, isin: str, asof: datetime.date, verify_ssl: bool, debug: bool):
    results: dict[str, dict[str, pd.DataFrame]] = {vk: {} for _, vk in AUTO_VIEWS}
    diagnostics: list[dict[str, str]] = []
    date_iso = asof.isoformat() if asof is not None else ""

    with ThreadPoolExecutor(max_workers=min(4, len(AUTO_VIEWS))) as ex:
        futs = []
        for _label, vk in AUTO_VIEWS:
            futs.append(ex.submit(_fetch_one_view, template, isin, vk, date_iso, verify_ssl, debug))
        for f in as_completed(futs):
            vk, mapping, diag = f.result()
            if mapping:
                results[vk] = mapping
            if diag:
                diagnostics.extend(diag)

    return results, diagnostics


def combine_results_by_view(results_by_view: dict[str, dict[str, pd.DataFrame]]) -> dict[str, pd.DataFrame]:
    combined: dict[str, pd.DataFrame] = {}
    for vk, mapping in results_by_view.items():
        if not mapping:
            combined[vk] = pd.DataFrame()
            continue
        frames = []
        for date_str, df in mapping.items():
            tmp = df.copy()
            tmp["__asof__"] = date_str
            frames.append(tmp)
        combined[vk] = pd.concat(frames, ignore_index=True)
    return combined


def rebase_benchmark_to_fund_first_common(perf: pd.DataFrame, fund_col: str, bench_col: str) -> pd.Series:
    if perf is None or perf.empty or fund_col not in perf.columns or bench_col not in perf.columns:
        return pd.Series(dtype="float64")

    f = pd.to_numeric(perf[fund_col], errors="coerce")
    b = pd.to_numeric(perf[bench_col], errors="coerce")

    both = f.notna() & b.notna()
    if not both.any():
        return b

    idx0 = both.idxmax()
    f0 = f.loc[idx0]
    b0 = b.loc[idx0]

    if pd.isna(f0) or pd.isna(b0):
        return b

    if b0 != 0 and b0 > 0 and f0 > 0:
        return b * (f0 / b0)
    return b + (f0 - b0)


def get_isins_for_selection(catalog: Any, fund_sel: str, fund_name: str) -> list[str]:
    try:
        if hasattr(catalog, "to_dataframe"):
            df = catalog.to_dataframe()
            name_col = None
            isin_col = None
            for c in df.columns:
                if str(c).strip().lower() in ("nom", "name", "label"):
                    name_col = c
                    break
            for c in df.columns:
                if str(c).strip().lower() == "isin":
                    isin_col = c
                    break
            if name_col and isin_col:
                isins = df.loc[df[name_col].astype(str).str.strip() == fund_name, isin_col].dropna().unique().tolist()
                if isins:
                    return [str(x) for x in isins]
    except Exception:
        pass

    for field in ("isin", "ISIN", "Isin"):
        try:
            v = catalog.get_url_value(fund_sel, field=field)
            if v:
                return [str(v)]
        except Exception:
            pass
    return []


def compute_tracking_error_from_series(
    fund_series: pd.Series,
    bench_series: pd.Series | None = None,
    window: int = 252,
    annualize: int = 252,
) -> pd.DataFrame:
    if fund_series is None or fund_series.empty or bench_series is None or bench_series.empty:
        return pd.DataFrame(columns=["Date", "TE"])

    s_f = pd.to_numeric(fund_series, errors="coerce").sort_index()
    s_b = pd.to_numeric(bench_series, errors="coerce").sort_index()

    df = pd.concat([s_f.rename("fund"), s_b.rename("bench")], axis=1).sort_index()
    df["fund"] = df["fund"].ffill().bfill()
    df["bench"] = df["bench"].ffill()

    df = df.dropna(subset=["fund", "bench"])
    if df.empty or df.shape[0] < 10:
        return pd.DataFrame(columns=["Date", "TE"])

    rf = df["fund"].pct_change().replace([np.inf, -np.inf], np.nan)
    rb = df["bench"].pct_change().replace([np.inf, -np.inf], np.nan)
    act = (rf - rb).dropna()
    if act.empty:
        return pd.DataFrame(columns=["Date", "TE"])

    roll = act.rolling(window=window, min_periods=max(5, int(window / 6)))
    te_series = roll.std() * np.sqrt(annualize)

    out = pd.DataFrame({"Date": te_series.index, "TE": te_series.values})
    out = out.dropna(subset=["TE"]).reset_index(drop=True)
    return out


def df_to_excel_bytes(
    df: pd.DataFrame,
    *,
    sheet_name: str = "Data",
    title: str = "Analysis export",
) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        df.to_excel(writer, index=False, sheet_name=sheet_name[:31])
        worksheet = writer.book[sheet_name[:31]]
        worksheet.freeze_panes = "A2"
        worksheet.auto_filter.ref = worksheet.dimensions
        worksheet.sheet_view.showGridLines = False

        header_fill = openpyxl.styles.PatternFill(
            fill_type="solid",
            fgColor="004F9F",
        )
        header_font = openpyxl.styles.Font(
            name="Aptos",
            size=10,
            bold=True,
            color="FFFFFF",
        )
        border = openpyxl.styles.Border(
            bottom=openpyxl.styles.Side(
                style="thin",
                color="D9EAF4",
            )
        )

        for cell in worksheet[1]:
            cell.fill = header_fill
            cell.font = header_font
            cell.border = border
            cell.alignment = openpyxl.styles.Alignment(
                horizontal="center",
                vertical="center",
                wrap_text=True,
            )

        for row in worksheet.iter_rows(min_row=2):
            for cell in row:
                cell.border = border
                cell.alignment = openpyxl.styles.Alignment(
                    vertical="top",
                    wrap_text=True,
                )

        for column_cells in worksheet.columns:
            width = max(
                len(str(cell.value)) if cell.value is not None else 0
                for cell in column_cells
            )
            worksheet.column_dimensions[
                column_cells[0].column_letter
            ].width = min(max(width + 2, 12), 42)

        worksheet.insert_rows(1)
        worksheet["A1"] = title
        worksheet["A1"].font = openpyxl.styles.Font(
            name="Aptos Display",
            size=14,
            bold=True,
            color="FFFFFF",
        )
        worksheet["A1"].fill = header_fill
        worksheet.merge_cells(
            start_row=1,
            start_column=1,
            end_row=1,
            end_column=max(len(df.columns), 1),
        )
        worksheet.freeze_panes = "A3"
        worksheet.auto_filter.ref = (
            f"A2:{openpyxl.utils.get_column_letter(max(len(df.columns), 1))}"
            f"{len(df) + 2}"
        )

    buf.seek(0)
    return buf.getvalue()


def _download_plot_data(
    dataframe: pd.DataFrame,
    *,
    label: str,
    filename: str,
    key: str,
) -> None:
    if dataframe is None or dataframe.empty:
        return

    st.download_button(
        "↓",
        data=df_to_excel_bytes(
            dataframe,
            sheet_name="Chart Data",
            title=label,
        ),
        file_name=filename,
        mime=(
            "application/vnd.openxmlformats-officedocument."
            "spreadsheetml.sheet"
        ),
        key=key,
        help=label,
        use_container_width=False,
    )

def compute_period_return(series: pd.Series, start: pd.Timestamp, end: pd.Timestamp) -> Optional[float]:
    if series is None or series.empty:
        return None
    try:
        a = series.asof(start)
        b = series.asof(end)
    except Exception:
        return None
    if a is None or b is None or a == 0:
        return None
    return (b / a) - 1.0


def annualize_return(cum_return: float | None, days: int) -> Optional[float]:
    if cum_return is None or pd.isna(cum_return) or days <= 0:
        return None
    years = days / 365.25
    try:
        return (1 + cum_return) ** (1 / years) - 1.0
    except Exception:
        return None

def render_performance_tables(
    selected_perf: pd.DataFrame,
    full_perf: pd.DataFrame,
    fund_name: str,
    fund_col: str,
    bench_col: str = "Benchmark",
    show_benchmark: bool = True,
) -> None:
    if selected_perf is None or selected_perf.empty or "Date" not in selected_perf.columns:
        return

    sel = selected_perf.copy()
    sel["Date"] = pd.to_datetime(sel["Date"], errors="coerce", dayfirst=True)
    sel = sel.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)
    if sel.empty or fund_col not in sel.columns:
        return

    bench_col_use = bench_col if (show_benchmark and bench_col in sel.columns) else None
    fund_series = sel.set_index("Date")[fund_col].astype(float)
    bench_series = sel.set_index("Date")[bench_col_use].astype(float) if bench_col_use else None

    last_ts = sel["Date"].max()

    # Cumulative performance periods
    cum_periods_list = [
        ("YTD", None),
        ("1M", {"months": 1}),
        ("3M", {"months": 3}),
        ("6M", {"months": 6}),
        ("1Y", {"years": 1}),
        ("3Y", {"years": 3}),
        ("5Y", {"years": 5}),
        ("7Y", {"years": 7}),
        ("10Y", {"years": 10}),
        ("Since", "since"),
    ]

    # Annualized performance: start from 1Y only
    ann_periods_list = [
        ("1Y", {"years": 1}),
        ("3Y", {"years": 3}),
        ("5Y", {"years": 5}),
        ("7Y", {"years": 7}),
        ("10Y", {"years": 10}),
        ("Since", "since"),
    ]

    def _period_start(delta):
        if delta == "since":
            return sel["Date"].min()
        if "months" in delta:
            return last_ts - relativedelta(months=delta["months"])
        return last_ts - relativedelta(years=delta["years"])

    def _build_perf_rows(periods_list, annualize_mode: bool = False):
        rows = []
        for label, delta in periods_list:
            if label == "YTD":
                s_ts = _prev_year_end(last_ts.year)
            else:
                s_ts = _period_start(delta)

            vf = compute_period_return(fund_series, s_ts, last_ts)
            vb = compute_period_return(bench_series, s_ts, last_ts) if bench_series is not None else None

            if annualize_mode:
                days = (last_ts - pd.to_datetime(s_ts)).days
                vf = annualize_return(vf, days) if vf is not None else None
                vb = annualize_return(vb, days) if vb is not None else None

            row = {
                "Period": label,
                "Net PTF": vf,
            }
            if show_benchmark:
                row["Benchmark"] = vb
                row["Relative (PTF-Bench)"] = (vf - vb) if (vf is not None and vb is not None) else None
            rows.append(row)
        return pd.DataFrame(rows)

    summary_df = _build_perf_rows(cum_periods_list, annualize_mode=False).set_index("Period")
    ann_df = _build_perf_rows(ann_periods_list, annualize_mode=True).set_index("Period")

    full = full_perf.copy() if full_perf is not None else pd.DataFrame()
    if not full.empty and "Date" in full.columns and fund_col in full.columns:
        full["Date"] = pd.to_datetime(full["Date"], errors="coerce", dayfirst=True)
        full = full.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)
        yearly = full.copy()
        yearly["Year"] = yearly["Date"].dt.year
        years_all = sorted(yearly["Year"].dropna().unique().tolist(), reverse=True)

        ann_rows_full = []
        for y in years_all:
            start_ts = pd.Timestamp(year=y - 1, month=12, day=31)
            end_ts = pd.Timestamp(year=y, month=12, day=31)

            vm_start = fund_series.asof(start_ts)
            vm_end = fund_series.asof(end_ts)

            if bench_series is not None:
                bench_start = bench_series.asof(start_ts)
                bench_end = bench_series.asof(end_ts)
            else:
                bench_start = None
                bench_end = None

            vm_ret = (
                (vm_end / vm_start - 1.0)
                if vm_start is not None and vm_end is not None and pd.notna(vm_start) and pd.notna(vm_end) and vm_start != 0
                else None
            )

            bench_ret = (
                (bench_end / bench_start - 1.0)
                if bench_start is not None and bench_end is not None and pd.notna(bench_start) and pd.notna(bench_end) and bench_start != 0
                else None
            )

            row = {"Year": y, "Net PTF": vm_ret}
            if show_benchmark:
                row["Benchmark"] = bench_ret
                row["Relative (PTF-Bench)"] = (vm_ret - bench_ret) if (vm_ret is not None and bench_ret is not None) else None
            ann_rows_full.append(row)

        ann_df_full = pd.DataFrame(ann_rows_full).set_index("Year") if ann_rows_full else pd.DataFrame()
    else:
        ann_df_full = pd.DataFrame()

    def _render_table(df: pd.DataFrame, title: str, pct_cols: set[str] | None = None, int_cols: set[str] | None = None) -> None:
        if df is None or df.empty:
            st.info("No data available.")
            return

        pct_cols = pct_cols or set()
        int_cols = int_cols or set()

        rows_html = []
        for _, row in df.iterrows():
            cells = []
            for c in df.columns:
                v = row.get(c)

                if c in int_cols:
                    if pd.isna(v):
                        cells.append("<td>—</td>")
                    else:
                        cells.append(f"<td>{int(float(v))}</td>")
                    continue

                if c in pct_cols:
                    if pd.isna(v):
                        cells.append("<td>—</td>")
                    else:
                        try:
                            x = float(v)
                            cls = "perf-num-pos" if x > 0 else ("perf-num-neg" if x < 0 else "perf-num-neutral")
                            cells.append(f"<td><span class='{cls}'>{x:.2%}</span></td>")
                        except Exception:
                            cells.append(f"<td>{html.escape(str(v))}</td>")
                    continue

                if isinstance(v, (float, np.floating)) and pd.notna(v):
                    cls = "perf-num-pos" if v > 0 else ("perf-num-neg" if v < 0 else "perf-num-neutral")
                    cells.append(f"<td><span class='{cls}'>{v:,.2f}</span></td>")
                elif isinstance(v, (int, np.integer)) and pd.notna(v):
                    cells.append(f"<td>{int(v)}</td>")
                elif pd.isna(v):
                    cells.append("<td>—</td>")
                else:
                    cells.append(f"<td>{html.escape(str(v))}</td>")

            rows_html.append(f"<tr>{''.join(cells)}</tr>")

        header_html = "".join(f"<th>{html.escape(str(c))}</th>" for c in df.columns)

        st.markdown(
            f"""
{_glass_perf_table_css(ANALYSIS_THEME)}
<div class="perf-table-wrap">
  <div class="perf-table-head">
    <div class="perf-table-title">{html.escape(title)}</div>
  </div>
  <div class="perf-table-scroll">
    <table class="perf-table">
      <thead><tr>{header_html}</tr></thead>
      <tbody>
        {''.join(rows_html)}
      </tbody>
    </table>
  </div>
</div>
""",
            unsafe_allow_html=True,
        )

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)
    st.markdown("<div class='section-title'>Performance nette</div>", unsafe_allow_html=True)

    c1, c2 = st.columns(2)

    with c1:
        _render_table(
            summary_df.reset_index(),
            "Cumulative Net Performance",
            pct_cols={"Net PTF", "Benchmark", "Relative (PTF-Bench)"},
        )
        st.download_button(
            "Download cumulative performance (Excel)",
            data=df_to_excel_bytes(summary_df.reset_index()),
            file_name=f"{fund_name}_cumulative_performance.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_cum_{fund_name}",
        )

    with c2:
        _render_table(
            ann_df.reset_index(),
            "Annualized Net Performance",
            pct_cols={"Net PTF", "Benchmark", "Relative (PTF-Bench)"},
        )
        st.download_button(
            "Download annualized performance (Excel)",
            data=df_to_excel_bytes(ann_df.reset_index()),
            file_name=f"{fund_name}_annualized_performance.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_ann_{fund_name}",
        )

    st.markdown("**Annual Net Performance**")
    if ann_df_full is not None and not ann_df_full.empty:
        _render_table(
            ann_df_full.reset_index(),
            "Annual Net Performance",
            pct_cols={c for c in ann_df_full.reset_index().columns if c != "Year"},
            int_cols={"Year"},
        )
        st.download_button(
            "Download yearly performance (Excel)",
            data=df_to_excel_bytes(ann_df_full.reset_index()),
            file_name=f"{fund_name}_annual_performance.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            key=f"dl_year_{fund_name}",
        )
    else:
        st.info("Aucune donnée annuelle disponible.")


def make_aum_area(df: pd.DataFrame, theme: dict[str, str], date_col: str = "Date", y_col: str = "AuM") -> go.Figure:
    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=df[date_col],
            y=df[y_col],
            mode="lines",
            line=dict(width=2, color=theme["primary"]),
            fill="tozeroy",
            fillcolor="rgba(0, 160, 227, 0.24)",
            name="AuM",
            hovertemplate="%{x|%d/%m/%Y}<br><b>AuM</b>: %{y:,.0f} M€<extra></extra>",
        )
    )
    _apply_white_axes_and_titles(
        fig,
        theme,
        height=280,
        y_title="AuM (M€)",
        title_text=None,
        legend=False,
    )
    return fig


def _render_aum_panel_from_key_metrics(aum_km_ts: pd.DataFrame | None, theme: dict[str, str]) -> None:
    st.markdown("<div class='section-title'>AuM (month-end)</div>", unsafe_allow_html=True)

    if aum_km_ts is None or aum_km_ts.empty or "Date" not in aum_km_ts.columns:
        st.info("No AuM data available (Key Metrics missing).")
        return

    aum_col = _find_col(aum_km_ts, "AuM (M.EUR) | PTF") or "AuM (M.EUR) | PTF"
    if aum_col not in aum_km_ts.columns or pd.to_numeric(aum_km_ts[aum_col], errors="coerce").notna().sum() == 0:
        st.info("No AuM data available (Key Metrics → AuM (M.EUR) | PTF missing).")
        return

    aum = aum_km_ts[["Date", aum_col]].copy().rename(columns={aum_col: "AuM"})
    aum["AuM"] = pd.to_numeric(aum["AuM"], errors="coerce")
    aum = aum.dropna(subset=["AuM"]).sort_values("Date")
    aum_me = downsample_month_end_last(aum, "Date", ["AuM"])
    st.caption(last_update_caption_from_dates(aum_me, "Date"))
    st.plotly_chart(make_aum_area(aum_me, theme=theme, date_col="Date", y_col="AuM"), use_container_width=True)


# =============================================================================
# Performance panels
# =============================================================================
def render_local_performance_panel(
    local_perf: pd.DataFrame,
    theme: dict[str, str],
    local_te: pd.DataFrame | None = None,
    aum_km_ts: pd.DataFrame | None = None,
    show_benchmark: bool = True,
    fund_name: str = "Fund",
) -> None:
    if local_perf is None or local_perf.empty or "Date" not in local_perf.columns:
        _render_aum_panel_from_key_metrics(aum_km_ts, theme=theme)
        return

    perf = local_perf.copy()
    perf["Date"] = pd.to_datetime(perf["Date"], errors="coerce", dayfirst=True)
    perf = perf.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)
    perf = _fund_only_timeseries(
        perf,
        date_column="Date",
        fund_columns=["Net", "Gross"],
    )
    if perf.empty:
        _render_aum_panel_from_key_metrics(aum_km_ts, theme=theme)
        return

    min_date = perf["Date"].min().date()
    max_date = perf["Date"].max().date()

    with st.form("local_perf_form", border=False):
        c1, c2, c3 = st.columns([1, 1, 2], vertical_alignment="bottom")
        with c1:
            start_date = st.date_input("Start date", value=min_date, min_value=min_date, max_value=max_date)
        with c2:
            end_date = st.date_input("End date", value=max_date, min_value=min_date, max_value=max_date)
        with c3:
            submitted = st.form_submit_button("Apply", type="primary")
    if not submitted:
        start_date, end_date = min_date, max_date
    if start_date > end_date:
        st.error("Start date > end date")
        return

    sub = perf[(perf["Date"].dt.date >= start_date) & (perf["Date"].dt.date <= end_date)].copy()
    if sub.empty:
        st.info("No data in selected range.")
        return

    st.caption(last_update_caption_from_dates(sub, "Date"))

    y_cols: list[str] = []
    for c in ["Net", "Gross"]:
        if c in sub.columns and sub[c].notna().any():
            y_cols.append(c)
    if show_benchmark and "Benchmark" in sub.columns and sub["Benchmark"].notna().any():
        y_cols.insert(1, "Benchmark")

    if not y_cols:
        y_cols = [c for c in sub.columns if c != "Date" and pd.api.types.is_numeric_dtype(sub[c])]

    fig = go.Figure()
    colors = {
        "Net": theme["primary"],
        "Benchmark": theme.get("chart_secondary", "#9BC4E8"),
        "Gross": theme.get("chart_accent", "#39B2B6"),
    }
    dashes = {"Benchmark": "dot"}
    for c in y_cols:
        fig.add_trace(
            go.Scatter(
                x=sub["Date"],
                y=sub[c],
                name=c,
                mode="lines",
                line=dict(width=2, color=colors.get(c, None), dash=dashes.get(c, None)),
                hovertemplate="%{x|%d/%m/%Y}<br>" + c + ": %{y}<extra></extra>",
            )
        )
    _apply_white_axes_and_titles(
        fig,
        theme,
        height=420,
        y_title="Performance",
        title_text=None,
        legend=True,
    )
    st.plotly_chart(fig, use_container_width=True)

    render_performance_tables(
        selected_perf=sub,
        full_perf=perf,
        fund_name=fund_name,
        fund_col="Net" if "Net" in sub.columns else ("Gross" if "Gross" in sub.columns else y_cols[0]),
        bench_col="Benchmark",
        show_benchmark=show_benchmark,
    )

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    st.markdown("<div class='section-title'>Tracking Error (1Y)</div>", unsafe_allow_html=True)

    if not show_benchmark:
        st.info("No benchmark available for this fund (Tracking Error hidden).")
    elif local_te is not None and not local_te.empty and "TE" in local_te.columns:
        te = local_te.copy()
        te["Date"] = pd.to_datetime(te["Date"], errors="coerce", dayfirst=True)
        te = te.dropna(subset=["Date"]).sort_values("Date")
        te_sub = te[(te["Date"].dt.date >= start_date) & (te["Date"].dt.date <= end_date)].copy()
        if te_sub.empty:
            st.info("No tracking error data in selected range.")
        else:
            st.caption(last_update_caption_from_dates(te_sub, "Date"))
            fig_te = go.Figure()
            fig_te.add_trace(
                go.Scatter(
                    x=te_sub["Date"],
                    y=te_sub["TE"],
                    mode="lines",
                    name="TE (1Y)",
                    line=dict(width=2.2, color=theme.get("chart_secondary", "#9BC4E8")),
                    hovertemplate="%{x|%d/%m/%Y}<br>TE: %{y:.2%}<extra></extra>",
                )
            )
            _apply_white_axes_and_titles(
                fig_te,
                theme,
                height=280,
                y_title="Tracking Error (%)",
                title_text=None,
                legend=False,
                y_tickformat=".2%",
            )
            st.plotly_chart(fig_te, use_container_width=True)
    else:
        st.info("No tracking error data available (local).")

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    _render_aum_panel_from_key_metrics(aum_km_ts, theme=theme)


def render_remote_performance_panel(
    df_histo: pd.DataFrame,
    theme: dict[str, str],
    local_te: pd.DataFrame | None = None,
    local_perf: pd.DataFrame | None = None,
    aum_km_ts: pd.DataFrame | None = None,
    show_raw: bool = False,
    show_benchmark: bool = True,
    min_date: pd.Timestamp | None = None,
    fund_name: str = "Fund",
) -> None:
    if df_histo is None or df_histo.empty:
        st.warning("Remote performance unavailable (rights/network). Showing local performance.")
        if local_perf is not None:
            render_local_performance_panel(
                local_perf,
                theme=theme,
                local_te=local_te,
                aum_km_ts=aum_km_ts,
                show_benchmark=show_benchmark,
                fund_name=fund_name,
            )
        return

    df = sanitize_and_uniq_cols(df_histo)
    date_col = detect_date_col(df)
    if date_col is None:
        st.warning("Remote performance unavailable (format). Showing local performance.")
        if local_perf is not None:
            render_local_performance_panel(
                local_perf,
                theme=theme,
                local_te=local_te,
                aum_km_ts=aum_km_ts,
                show_benchmark=show_benchmark,
                fund_name=fund_name,
            )
        return

    df["Date"] = extract_date_series(df, date_col)
    df = df.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)

    perf_col = None
    bench_col = None
    for c in df.columns:
        lc = str(c).lower()
        if perf_col is None and (("perf" in lc and "vm" in lc) or ("vm" in lc) or ("valeur" in lc) or ("vl" in lc) or ("base" in lc)):
            perf_col = c
        if bench_col is None and ("benchmark" in lc or re.search(r"\bbench\b", lc)):
            bench_col = c

    if perf_col is None:
        candidates = [c for c in df.columns if c != "Date"]
        perf_col = candidates[0] if candidates else None
    if perf_col is None:
        st.warning("Remote performance unavailable (format). Showing local performance.")
        if local_perf is not None:
            render_local_performance_panel(
                local_perf,
                theme=theme,
                local_te=local_te,
                aum_km_ts=aum_km_ts,
                show_benchmark=show_benchmark,
                fund_name=fund_name,
            )
        return

    df["_fund_val"] = df[perf_col].apply(parse_value_to_number).astype("float64")

    if show_benchmark and bench_col and bench_col in df.columns:
        df["_bench_val"] = df[bench_col].apply(parse_value_to_number).astype("float64")
    else:
        df["_bench_val"] = np.nan

    df["_fund_val"] = df["_fund_val"].ffill().bfill()
    df["_bench_val"] = df["_bench_val"].ffill()
    df = df.dropna(subset=["_fund_val"]).copy()

    perf_df = pd.DataFrame({"Date": df["Date"], "Distance": df["_fund_val"], "Benchmark": df["_bench_val"]})
    if min_date is not None:
        perf_df = _apply_min_date(perf_df, min_date)

    if perf_df.empty:
        st.info("No remote performance after applying constraints.")
        return

    min_d = perf_df["Date"].min().date()
    max_d = perf_df["Date"].max().date()

    with st.form("remote_perf_form", border=False):
        c1, c2, c3 = st.columns([1, 1, 2], vertical_alignment="bottom")
        with c1:
            start_date = st.date_input("Start date", value=min_d, min_value=min_d, max_value=max_d)
        with c2:
            end_date = st.date_input("End date", value=max_d, min_value=min_d, max_value=max_d)
        with c3:
            submitted = st.form_submit_button("Apply", type="primary")
    if not submitted:
        start_date, end_date = min_d, max_d
    if start_date > end_date:
        st.error("Start date > end date")
        return

    sub = perf_df[(perf_df["Date"].dt.date >= start_date) & (perf_df["Date"].dt.date <= end_date)].copy()
    if sub.empty:
        st.info("No HistoBase100 data in selected range.")
        return

    if show_raw:
        st.markdown("#### Raw HistoBase100")
        st.dataframe(df_histo, use_container_width=True, hide_index=True)

    st.caption(last_update_caption_from_dates(sub, "Date"))

    fig = go.Figure()
    fig.add_trace(
        go.Scatter(
            x=sub["Date"],
            y=sub["Distance"],
            name="Performance",
            mode="lines",
            line=dict(width=2, color=theme["primary"]),
            hovertemplate="%{x|%d/%m/%Y}<br>Performance: %{y}<extra></extra>",
        )
    )

    bench_rebased = None
    if show_benchmark and sub["Benchmark"].notna().any():
        bench_rebased = rebase_benchmark_to_fund_first_common(sub, fund_col="Distance", bench_col="Benchmark")
        if bench_rebased is not None and pd.Series(bench_rebased).notna().any():
            fig.add_trace(
                go.Scatter(
                    x=sub["Date"],
                    y=bench_rebased,
                    name="Benchmark (rebased)",
                    mode="lines",
                    line=dict(width=2, dash="dot", color=theme.get("chart_secondary", "#9BC4E8")),
                    hovertemplate="%{x|%d/%m/%Y}<br>Benchmark (rebased): %{y}<extra></extra>",
                )
            )

    _apply_white_axes_and_titles(
        fig,
        theme,
        height=420,
        y_title="Performance",
        title_text=None,
        legend=True,
    )
    st.plotly_chart(fig, use_container_width=True)

    render_performance_tables(
        selected_perf=sub,
        full_perf=perf_df,
        fund_name=fund_name,
        fund_col="Distance",
        bench_col="Benchmark",
        show_benchmark=show_benchmark,
    )

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    st.markdown("<div class='section-title'>Tracking Error (1Y)</div>", unsafe_allow_html=True)

    if not show_benchmark:
        st.info("No benchmark available for this fund (Tracking Error hidden).")
    else:
        te_used: Optional[pd.DataFrame] = None
        try:
            if bench_rebased is not None and pd.Series(bench_rebased).notna().any():
                fund_series = sub.set_index("Date")["Distance"].sort_index()
                bench_series = pd.Series(bench_rebased.values, index=sub["Date"]).sort_index()
                te_calc = compute_tracking_error_from_series(fund_series, bench_series, window=252, annualize=252)
                if te_calc is not None and not te_calc.empty:
                    te_used = te_calc
        except Exception:
            te_used = None

        if (te_used is None or te_used.empty) and local_te is not None and not local_te.empty:
            te_used = local_te.copy()

        if te_used is None or te_used.empty or "TE" not in te_used.columns:
            st.info("No tracking error available (computed nor local).")
        else:
            te_used["Date"] = pd.to_datetime(te_used["Date"], errors="coerce", dayfirst=True)
            te_sub = te_used[(te_used["Date"].dt.date >= start_date) & (te_used["Date"].dt.date <= end_date)].copy()
            if te_sub.empty:
                st.info("No tracking error data in selected range.")
            else:
                st.caption(last_update_caption_from_dates(te_sub, "Date"))
                fig_te = go.Figure()
                fig_te.add_trace(
                    go.Scatter(
                        x=te_sub["Date"],
                        y=te_sub["TE"],
                        mode="lines",
                        name="TE (1Y)",
                        line=dict(width=2.2, color=theme.get("chart_secondary", "#9BC4E8")),
                        hovertemplate="%{x|%d/%m/%Y}<br>TE: %{y:.2%}<extra></extra>",
                    )
                )
                _apply_white_axes_and_titles(
                    fig_te,
                    theme,
                    height=280,
                    y_title="Tracking Error (%)",
                    title_text=None,
                    legend=False,
                    y_tickformat=".2%",
                )
                st.plotly_chart(fig_te, use_container_width=True)

    st.markdown("<div style='height:6px;'></div>", unsafe_allow_html=True)
    _render_aum_panel_from_key_metrics(aum_km_ts, theme=theme)


# =============================================================================
# UI: Analysis tab
# =============================================================================
IMPACT_FUNDS_ALL = {"PF72114", "PF84051", "PF35749", "PF115038", "PF95876", "PF62165", "PF208771", "PF78089"}
GREEN_PROJECT_FUNDS = {"PF72114", "PF35749", "PF115038", "PF95876", "PF62165", "PF208771", "PF78089"}
SOCIAL_PROJECT_FUNDS = {"PF84051"}

DEFAULT_COUNTRIES = ["France", "Germany", "Spain", "Italy", "Supranational", "UNITED KINGDOM", "USA"]
DEFAULT_CCY = ["EUR", "USD", "GBP"]
def _normalize_indicrisque_table(raw: pd.DataFrame) -> pd.DataFrame:
    """
    Normalise la table IndicRisque pour affichage dans le même style que les autres tableaux.
    - détecte une colonne Date si elle existe
    - coercition numérique si la colonne est majoritairement numérique
    - nettoyage des libellés texte
    """
    if raw is None or raw.empty:
        return pd.DataFrame()

    df = sanitize_and_uniq_cols(raw.copy())
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if df.empty:
        return pd.DataFrame()

    # Détection / normalisation de la date
    date_col = detect_date_col(df)
    if date_col is not None:
        df["Date"] = extract_date_series(df, date_col)
        df = df.drop(columns=[date_col], errors="ignore")
        df = df.dropna(subset=["Date"]).sort_values("Date").reset_index(drop=True)

    # Nettoyage / typage colonnes
    for c in df.columns:
        if c == "Date":
            continue

        s_num = df[c].map(parse_value_to_number)
        numeric_ratio = s_num.notna().mean() if len(s_num) > 0 else 0.0

        if numeric_ratio >= 0.60:
            df[c] = pd.to_numeric(s_num, errors="coerce")
        else:
            df[c] = (
                df[c]
                .astype(str)
                .replace({"nan": "—", "None": "—"})
                .str.replace("\xa0", " ", regex=False)
                .str.replace("\r\n", "\n", regex=False)
                .str.replace("\r", "\n", regex=False)
                .str.strip()
            )

    return df

def _render_indicrisque_section(indic_df: pd.DataFrame, theme: dict[str, str]) -> None:
    """
    Tableau IndicRisque ultra simple:
    - Volatilité
      - PTF
      - BENCH
    - Ratio de Sharpe
      - PTF
      - BENCH
    - Maximum drawdown
      - PTF
      - BENCH

    Objectif:
    - maximum 6 lignes de données
    - pas de filtre
    - pas d'expander
    - date dans le titre
    - suppression de __asof__
    - style identique aux autres tables
    """
    import unicodedata

    st.markdown("<div class='section-title'>Indicateur risque</div>", unsafe_allow_html=True)

    if indic_df is None or indic_df.empty:
        st.info("No IndicRisque data available.")
        return

    df = sanitize_and_uniq_cols(indic_df.copy())
    df = df.dropna(axis=0, how="all").dropna(axis=1, how="all")
    if df.empty:
        st.info("No IndicRisque data available.")
        return

    # ---------------------------------------------------------------------
    # Snapshot date
    # ---------------------------------------------------------------------
    snapshot_date = None
    if "__asof__" in df.columns:
        d = pd.to_datetime(df["__asof__"], errors="coerce")
        d = d.dropna()
        if not d.empty:
            snapshot_date = d.max()

    title = (
        f"IndicRisque — {snapshot_date:%d/%m/%Y}"
        if snapshot_date is not None and pd.notna(snapshot_date)
        else "IndicRisque"
    )

    # Remove technical column
    df = df.drop(columns=["__asof__"], errors="ignore")

    if df.empty:
        st.info("No IndicRisque data available.")
        return

    # ---------------------------------------------------------------------
    # Normalize first column as label column
    # ---------------------------------------------------------------------
    first_col = df.columns[0]
    if str(first_col).strip().lower() != "indicateur":
        df = df.rename(columns={first_col: "Indicateur"})

    df["Indicateur"] = (
        df["Indicateur"]
        .astype(str)
        .replace({"nan": "", "None": "", "NaN": ""})
        .str.replace("\xa0", " ", regex=False)
        .str.replace("\r\n", "\n", regex=False)
        .str.replace("\r", "\n", regex=False)
        .str.strip()
    )

    df = df[df["Indicateur"].str.len() > 0].copy()
    if df.empty:
        st.info("No IndicRisque data available.")
        return

    period_cols = [c for c in df.columns if c != "Indicateur"]
    if not period_cols:
        st.info("No IndicRisque data available.")
        return

    # Clean values for display
    for c in period_cols:
        df[c] = (
            df[c]
            .astype(str)
            .replace({"nan": "—", "None": "—", "NaN": "—"})
            .str.replace("\xa0", " ", regex=False)
            .str.replace("\r\n", "\n", regex=False)
            .str.replace("\r", "\n", regex=False)
            .str.strip()
        )
        df.loc[df[c].isin(["", "nan", "None", "NaN"]), c] = "—"

    # ---------------------------------------------------------------------
    # Helpers
    # ---------------------------------------------------------------------
    def _strip_accents(txt: str) -> str:
        return "".join(
            ch for ch in unicodedata.normalize("NFKD", txt)
            if not unicodedata.combining(ch)
        ).lower()

    def _is_good_label(label: str, metric_key: str, role_token: str) -> bool:
        s = _strip_accents(label)

        if metric_key not in s:
            return False
        if role_token not in s:
            return False

        # Exclude noisy variants
        bad_tokens = [
            "monthly",
            "normalized",
            "normalised",
            "normalise",
            "positive",
            "negative",
            "daily step",
            "weekly",
            "month down",
            "month up",
            "week up",
            "week down",
            "semi",
            "bear",
            "bull",
        ]
        if any(tok in s for tok in bad_tokens):
            return False

        return True

    def _pick_best_row(metric_key: str, role_token: str) -> pd.Series | None:
        candidates: list[tuple[int, int]] = []

        for idx, row in df.iterrows():
            label_raw = str(row.get("Indicateur", "")).strip()
            label = _strip_accents(label_raw)

            if not _is_good_label(label_raw, metric_key, role_token):
                continue

            # Score: lower = better
            score = 0

            # Prefer labels that start with the metric
            if label.startswith(metric_key):
                score += 0
            else:
                score += 10

            # Prefer labels containing "valeur"
            if "valeur" in label:
                score += 0
            else:
                score += 3

            # Prefer shorter labels
            score += len(label) // 10

            candidates.append((score, idx))

        if not candidates:
            return None

        _, best_idx = sorted(candidates, key=lambda x: x[0])[0]
        return df.loc[best_idx]

    def _fmt_cell(v: Any) -> str:
        if v is None or _is_blank_cell(v):
            return "—"
        s = str(v).strip()
        if s.lower() in {"nan", "none", ""}:
            return "—"
        return html.escape(s)

    # ---------------------------------------------------------------------
    # Exact metrics we want, in exact order
    # ---------------------------------------------------------------------
    metric_specs = [
        ("Volatilité", "volatilit"),
        ("Ratio de Sharpe", "ratio de sharpe"),
        ("Maximum drawdown", "maximum drawdown"),
    ]

    # ---------------------------------------------------------------------
    # CSS
    # ---------------------------------------------------------------------
    st.markdown(
        f"""
<style>
.risk-table-wrap {{
  background:
    linear-gradient(180deg, rgba(12, 18, 31, 0.88), rgba(8, 12, 22, 0.82));
  border: 1px solid {theme["card_border_strong"]};
  border-radius: 18px;
  box-shadow: {theme["shadow2"]};
  backdrop-filter: blur(18px) saturate(150%);
  -webkit-backdrop-filter: blur(18px) saturate(150%);
  overflow: hidden;
  margin-bottom: 14px;
}}

.risk-table-head {{
  padding: 14px 16px 10px 16px;
  border-bottom: 1px solid rgba(255,255,255,0.10);
}}

.risk-table-title {{
  font-size: 1rem;
  font-weight: 850;
  color: #FFFFFF;
  line-height: 1.1;
}}

.risk-table-subtitle {{
  margin-top: 4px;
  font-size: 0.78rem;
  color: rgba(255,255,255,0.68);
}}

.risk-table-scroll {{
  max-height: 420px;
  overflow: auto;
}}

table.risk-table {{
  width: 100%;
  border-collapse: separate;
  border-spacing: 0;
  color: #F4FAFF;
  font-size: 0.92rem;
}}

table.risk-table thead th {{
  position: sticky;
  top: 0;
  z-index: 2;
  background: rgba(0, 160, 227, 0.16);
  color: #FFFFFF;
  text-align: left;
  padding: 10px 12px;
  border-bottom: 1px solid rgba(255,255,255,0.14);
  font-weight: 850;
  white-space: nowrap;
}}

table.risk-table tbody td {{
  padding: 10px 12px;
  border-bottom: 1px solid rgba(255,255,255,0.06);
  vertical-align: middle;
}}

table.risk-table tbody tr:nth-child(even) td {{
  background: rgba(255,255,255,0.025);
}}

table.risk-table tbody tr:hover td {{
  background: rgba(0,160,227,0.10);
}}

.risk-group-row td {{
  background: rgba(0,160,227,0.14) !important;
  font-weight: 900 !important;
  color: #FFFFFF !important;
  border-top: 1px solid rgba(255,255,255,0.10);
  border-bottom: 1px solid rgba(255,255,255,0.10);
}}

.risk-role-cell {{
  font-weight: 850;
  color: rgba(244,250,255,0.92);
  padding-left: 26px !important;
  white-space: nowrap;
}}

.risk-empty-cell {{
  color: rgba(244,250,255,0.38);
}}

.risk-note {{
  padding: 0 16px 14px 16px;
  font-size: 0.74rem;
  color: rgba(255,255,255,0.64);
}}
</style>
""",
        unsafe_allow_html=True,
    )

    # ---------------------------------------------------------------------
    # Build table
    # ---------------------------------------------------------------------
    header_html = "".join(f"<th>{html.escape(str(c))}</th>" for c in ["Indicateur"] + period_cols)
    rows_html: list[str] = []
    def _fmt_risk_value(metric_label: str, v: Any) -> str:
        if v is None or _is_blank_cell(v):
            return "—"
        try:
            x = float(str(v).replace(",", "."))
        except Exception:
            return html.escape(str(v))

        m = _strip_accents(metric_label)

        # Sharpe ratio -> 2 decimals
        if "ratio de sharpe" in m:
            return f"{x:.2f}"

        # drawdown / volatilité -> percentage
        if "drawdown" in m or "volatilit" in m:
            if abs(x) <= 1:
                return f"{x:.2%}"
            return f"{x:.2f}%"

        return f"{x:.2f}"

    def _find_recovery_delay_text() -> str | None:
        # cherche une ligne de recouvrement / recovery dans le tableau
        for _, row in df.iterrows():
            label = _strip_accents(str(row.get("Indicateur", "")))
            if "recouvrement" in label or "recovery" in label:
                for c in period_cols:
                    val = row.get(c, None)
                    if not _is_blank_cell(val):
                        return str(val).strip()
        return None

    recovery_delay = _find_recovery_delay_text()

    for metric_label, metric_key in metric_specs:
        # Group row
        rows_html.append(
            f"<tr class='risk-group-row'><td colspan='{len(period_cols) + 1}'>{html.escape(metric_label)}</td></tr>"
        )

        # PTF then BENCH
        for role_label, role_token in [("PTF", "ptf"), ("BENCH", "bench")]:
            row = _pick_best_row(metric_key, role_token)

            display_metric_label = metric_label
            if metric_label == "Maximum drawdown" and role_label == "PTF" and recovery_delay:
                display_metric_label = f"Maximum drawdown ({recovery_delay})"



            cells = [f"<td class='risk-role-cell'>{html.escape(role_label)}</td>"]
            for c in period_cols:
                if row is None:
                    cells.append("<td class='risk-empty-cell'>—</td>")
                else:
                    cells.append(f"<td>{_fmt_risk_value(display_metric_label, row.get(c, '—'))}</td>")


            rows_html.append(f"<tr>{''.join(cells)}</tr>")

    # ---------------------------------------------------------------------
    # Render
    # ---------------------------------------------------------------------
    st.markdown(
        f"""
<div class="risk-table-wrap">
  <div class="risk-table-head">
    <div class="risk-table-title">{html.escape(title)}</div>
    <div class="risk-table-subtitle">Overview</div>
  </div>
  <div class="risk-table-scroll">
    <table class="risk-table">
      <thead>
        <tr>{header_html}</tr>
      </thead>
      <tbody>
        {''.join(rows_html)}
      </tbody>
    </table>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _clean_category_name(name: str) -> str:
    s = str(name).strip().replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    s = re.sub(r"\bGSS\s*Project\b\s*[-–:]*\s*", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\bGreen\s*Project\b\s*[-–:]*\s*", "", s, flags=re.IGNORECASE).strip()
    s = re.sub(r"\bSocial\s*Project\b\s*[-–:]*\s*", "", s, flags=re.IGNORECASE).strip()
    return s


def _apply_global_date_filter(df: pd.DataFrame, start: pd.Timestamp | None, end: pd.Timestamp | None) -> pd.DataFrame:
    if df is None or df.empty or "Date" not in df.columns or start is None or end is None:
        return df
    out = df.copy()
    out["Date"] = pd.to_datetime(out["Date"], errors="coerce", dayfirst=True)
    return out[(out["Date"] >= start) & (out["Date"] <= end)].copy()


def _fund_only_timeseries(
    df: pd.DataFrame,
    date_column: str = "Date",
    fund_columns: Sequence[str] = (),
) -> pd.DataFrame:
    if df is None or df.empty or date_column not in df.columns:
        return pd.DataFrame(columns=[date_column])

    output = df.copy()
    columns = [column for column in fund_columns if column in output.columns]
    if not columns:
        return output.iloc[0:0].copy()

    fund_mask = output[columns].apply(
        pd.to_numeric,
        errors="coerce",
    ).notna().any(axis=1)
    return output[fund_mask].copy()


def _apply_analysis_liquid_glass_css(theme: dict[str, str]) -> None:
    st.markdown(
        f"""
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {{
  background:
    radial-gradient(circle at 10% 0%, rgba(0,160,227,0.20), transparent 22%),
    radial-gradient(circle at 85% 10%, rgba(57,178,182,0.10), transparent 18%),
    radial-gradient(circle at 50% 100%, rgba(0,160,227,0.08), transparent 24%),
    linear-gradient(180deg, {theme["bg"]} 0%, {theme["bg2"]} 100%) !important;
  color: {theme["text"]} !important;
}}

.block-container {{
  padding-top: 1.15rem;
  padding-bottom: 1.75rem;
  max-width: 1440px;
}}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {{
  min-width: 370px !important;
  max-width: 370px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.94), rgba(8,12,22,0.92)) !important;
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

section[data-testid="stSidebar"] h1,
section[data-testid="stSidebar"] h2,
section[data-testid="stSidebar"] h3 {{
  color: #DDEBFA !important;
}}

[data-testid="stSidebar"] hr {{
  border-color: rgba(255,255,255,0.10) !important;
}}

.section-title {{
  font-size: 1.05rem;
  font-weight: 850;
  color: #DDEBFA;
  margin: 0.2rem 0 0.65rem 0;
  letter-spacing: -0.01em;
}}

p, li, small, .stCaption, label {{
  color: rgba(244,250,255,0.84) !important;
}}

.kpi-card {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.84), rgba(12, 18, 31, 0.82));
  border: 1px solid {theme["card_border_strong"]};
  border-radius: 18px;
  padding: 16px 18px;
  box-shadow: {theme["shadow"]};
  backdrop-filter: blur(16px) saturate(140%);
  -webkit-backdrop-filter: blur(16px) saturate(140%);
  position: relative;
  overflow: hidden;
}}
.kpi-card::before {{
  content: "";
  position: absolute;
  inset: 0;
  background: linear-gradient(145deg, rgba(0,160,227,0.08), transparent 38%);
  pointer-events: none;
}}
.kpi-label {{
  color: rgba(244,250,255,0.72);
  font-size: 0.83rem;
  margin-bottom: 6px;
  letter-spacing: 0.01em;
}}
.kpi-value {{
  color: #F4FAFF;
  font-size: 1.6rem;
  font-weight: 800;
  line-height: 1.08;
}}
.kpi-sub {{
  color: rgba(244,250,255,0.64);
  font-size: 0.84rem;
  margin-top: 6px;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] > div,
div[data-baseweb="select"] > div {{
  background: rgba(14, 20, 34, 0.98) !important;
  border: 1px solid {theme["card_border_strong"]} !important;
  box-shadow: 0 10px 26px rgba(0,0,0,0.20) !important;
  border-radius: 12px !important;
  min-height: 46px !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] *,
div[data-baseweb="select"] * {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

section[data-testid="stSidebar"] div[data-baseweb="select"] input,
div[data-baseweb="select"] input {{
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}}

div[data-baseweb="menu"] [role="option"],
div[data-baseweb="popover"] [role="option"] {{
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}}
div[data-baseweb="menu"] [role="option"][aria-selected="true"],
div[data-baseweb="popover"] [role="option"][aria-selected="true"] {{
  background: rgba(0,160,227,0.12) !important;
  color: #101828 !important;
  -webkit-text-fill-color: #101828 !important;
}}
div[data-baseweb="menu"],
div[data-baseweb="popover"] {{
  background: #FFFFFF !important;
  border: 1px solid {theme["card_border_strong"]} !important;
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

div[data-testid="stMultiSelect"] [data-baseweb="tag"] {{
  background: rgba(0,160,227,0.16) !important;
  color: #F4FAFF !important;
}}

div[data-testid="stToggle"] {{
  background:
    linear-gradient(180deg, rgba(22, 31, 48, 0.90), rgba(12, 18, 31, 0.82)) !important;
  border: 1px solid rgba(0,160,227,0.30) !important;
  border-radius: 16px !important;
  padding: 0.55rem 0.75rem !important;
  margin-bottom: 0.50rem !important;
  box-shadow:
    0 14px 32px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06),
    0 0 0 1px rgba(0,160,227,0.06) !important;
  backdrop-filter: blur(14px) saturate(150%) !important;
  -webkit-backdrop-filter: blur(14px) saturate(150%) !important;
  transition: border-color 0.18s ease, box-shadow 0.18s ease, transform 0.18s ease;
}}
div[data-testid="stToggle"]:hover {{
  border-color: rgba(0,160,227,0.52) !important;
  box-shadow:
    0 16px 36px rgba(0,0,0,0.26),
    0 0 0 1px rgba(0,160,227,0.14),
    0 0 18px rgba(0,160,227,0.10) !important;
  transform: translateY(-1px);
}}
div[data-testid="stToggle"] label {{
  color: #FFFFFF !important;
  font-weight: 800 !important;
}}
div[data-testid="stToggle"] button[role="switch"] {{
  border: 1px solid rgba(255,255,255,0.95) !important;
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

button[data-baseweb="tab"] {{
  color: rgba(244,250,255,0.72) !important;
}}
button[data-baseweb="tab"][aria-selected="true"] {{
  color: #F4FAFF !important;
}}

details[data-testid="stExpander"] {{
  background:
    linear-gradient(180deg, rgba(18, 25, 40, 0.82), rgba(10, 15, 26, 0.78)) !important;
  border: 1px solid rgba(0,160,227,0.18) !important;
  border-radius: 16px !important;
  box-shadow: {theme["shadow2"]};
}}
details[data-testid="stExpander"] summary {{
  color: #FFFFFF !important;
  background: rgba(0,160,227,0.18) !important;
  border-radius: 14px !important;
}}
details[data-testid="stExpander"][open] summary {{
  color: #FFFFFF !important;
  background: rgba(0,160,227,0.18) !important;
}}
details[data-testid="stExpander"] > div {{
  color: rgba(244,250,255,0.90) !important;
}}

div[data-testid="stDataFrame"],
div[data-testid="stTable"] {{
  background: rgba(10, 15, 26, 0.78) !important;
  border: 1px solid rgba(0,160,227,0.18) !important;
  border-radius: 16px !important;
  overflow: hidden !important;
  box-shadow: {theme["shadow2"]};
}}
div[data-testid="stDataFrame"] * {{
  color: #F4FAFF !important;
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

hr {{
  border-color: rgba(255,255,255,0.10) !important;
}}
.stCaption {{
  color: rgba(244,250,255,0.68) !important;
}}

.analysis-comment-card {{
  background: rgba(14, 20, 33, 0.96);
  border: 1px solid rgba(0,160,227,0.18);
  border-radius: 14px;
  padding: 12px 14px;
  color: #F4FAFF;
  white-space: pre-wrap;
  line-height: 1.5;
  box-shadow: {theme["shadow2"]};
}}

/* Discreet Excel download buttons */
div[data-testid="stDownloadButton"] button {{
  width: 34px !important;
  min-width: 34px !important;
  max-width: 34px !important;
  height: 30px !important;
  min-height: 30px !important;
  padding: 0 !important;
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
  border: 1px solid rgba(56,194,255,0.48) !important;
  border-radius: 8px !important;
  background: rgba(0,160,227,0.14) !important;
  box-shadow: none !important;
  font-size: 0 !important;
}}
div[data-testid="stDownloadButton"] button:hover {{
  border-color: #61D5F8 !important;
  background: rgba(0,160,227,0.28) !important;
  box-shadow: 0 0 14px rgba(0,160,227,0.16) !important;
}}
div[data-testid="stDownloadButton"] button * {{
  color: #DDF7FF !important;
  -webkit-text-fill-color: #DDF7FF !important;
}}
div[data-testid="stDownloadButton"] svg {{
  display: block !important;
  width: 15px !important;
  height: 15px !important;
  margin: 0 auto !important;
}}
</style>
""",
        unsafe_allow_html=True,
    )

def render_analysis_tab(
    *,
    funds_dir: Path,
    catalog: Any,
    theme: dict[str, str],
    amundi_colors: dict[str, str],
    ui_pills_multiselect: Callable[[str, list[str], list[str], str | None], list[str]],
    ensure_file_exists: Callable[[Path], None],
    remote_perf_enabled: bool,
    remote_perf_url_template: str,
    remote_perf_verify_ssl: bool,
    remote_perf_debug_urls: bool,
    remote_perf_show_raw_tables: bool,
) -> None:
    dark_theme = dict(ANALYSIS_THEME)
    dark_theme["primary"] = theme.get("primary", ANALYSIS_THEME["primary"])
    dark_theme["primary_dark"] = theme.get("primary_dark", ANALYSIS_THEME["primary_dark"])
    _apply_analysis_liquid_glass_css(dark_theme)

    st.markdown("<div class='section-title'>Fund Analysis</div>", unsafe_allow_html=True)

    st.sidebar.divider()
    st.sidebar.subheader("Fund")

    fund_keys = catalog.names() if hasattr(catalog, "names") else []
    if not fund_keys:
        st.sidebar.error("Fund catalog is empty.")
        return

    fund_sel = st.sidebar.selectbox(
        "Select fund",
        fund_keys,
        index=0,
        key="sb_fund",
        format_func=_fund_title_from_selection,
    )
    fund_name = _fund_title_from_selection(fund_sel)
    fund_code = _fund_decalog_from_name(catalog, fund_sel)
    if not fund_code:
        st.sidebar.error("Unable to find internal fund code (decalog).")
        return

    has_benchmark = fund_code not in FUND_NO_BENCHMARK
    min_ptf_date = FUND_PTF_START_DATE.get(fund_code)

    xlsx_path = fund_file_path(funds_dir, fund_code)
    if not xlsx_path.exists():
        st.error(f"Data file not found: {xlsx_path}")
        st.info("Expected structure: <FUNDS_DIR>/<FUND_CODE>/DATA_ALL.xlsx")
        return
    ensure_file_exists(xlsx_path)

    st.sidebar.caption(f"Code: {fund_code}")
    st.sidebar.caption(f"File: {xlsx_path.name}")

    book = load_fund_book(funds_dir, fund_code)
    
    # -------------------------------------------------------------------------
    # Remote views cache: HistoBase100 + IndicRisque
    # -------------------------------------------------------------------------
    remote_views: dict[str, pd.DataFrame] = {
        "HistoBase100": pd.DataFrame(),
        "IndicRisque": pd.DataFrame(),
    }
    remote_diags: list[dict[str, str]] = []

    if remote_perf_enabled:
        isins = get_isins_for_selection(catalog, fund_sel, fund_name)
        if isins:
            asof = last_day_previous_month()

            for selected_isin in isins[:5]:
                try:
                    results, diags = fetch_auto_views(
                        remote_perf_url_template,
                        selected_isin,
                        asof,
                        remote_perf_verify_ssl,
                        remote_perf_debug_urls,
                    )
                    combined = combine_results_by_view(results)

                    has_histo = combined.get("HistoBase100", pd.DataFrame())
                    has_risk = combined.get("IndicRisque", pd.DataFrame())

                    if (
                        (has_histo is not None and not has_histo.empty)
                        or
                        (has_risk is not None and not has_risk.empty)
                    ):
                        remote_views = combined
                        remote_diags = diags
                        break
                except Exception:
                    continue


    km_ts = _extract_key_metrics_timeseries(_get_sheet(book, ["Key Metrics"]))
    km_ts = _apply_min_date(km_ts, min_ptf_date)

    st.sidebar.divider()
    st.sidebar.subheader("Global date range")
    st.sidebar.caption("Applied to Risk & Valuation, Exposures and (if enabled) Impact charts.")
    if not has_benchmark:
        st.sidebar.caption("Benchmark is disabled for this fund.")

    start_d: pd.Timestamp | None = None
    end_d: pd.Timestamp | None = None
    if km_ts is None or km_ts.empty or "Date" not in km_ts.columns:
        st.sidebar.warning("No valid dates found in Key Metrics.")
        apply_range = False
    else:
        date_min = km_ts["Date"].min()
        date_max = km_ts["Date"].max()
        apply_range = st.sidebar.checkbox("Enable date filter", value=False, key="sb_apply_range")
        if apply_range:
            sd, ed = st.sidebar.date_input(
                "Period",
                value=(date_min.date(), date_max.date()),
                min_value=date_min.date(),
                max_value=date_max.date(),
                key="sb_period",
            )
            start_d = pd.to_datetime(sd)
            end_d = pd.to_datetime(ed)

    st.markdown(
        f"""
<div class="kpi-card" style="padding:12px 14px;">
  <div class="kpi-label">Selected fund</div>
  <div class="kpi-value" style="font-size:1.25rem;">{html.escape(fund_name)}</div>
  <div class="kpi-sub">Code: {html.escape(fund_code)} • Source: {html.escape(str(xlsx_path.parent))}\\{html.escape(xlsx_path.name)}</div>
</div>
""",
        unsafe_allow_html=True,
    )

    km_f = _apply_global_date_filter(km_ts, start_d, end_d) if (start_d is not None and km_ts is not None) else km_ts

    def _last_value_num(df: pd.DataFrame, col_wanted: str) -> float | None:
        if df is None or df.empty:
            return None
        col = _find_col(df, col_wanted) or col_wanted
        if col not in df.columns:
            return None
        s = pd.to_numeric(df[col], errors="coerce").dropna()
        return float(s.iloc[-1]) if not s.empty else None

    kpi_cols = st.columns(4)

    with kpi_cols[0]:
        _make_card(
            "Last date",
            (km_f["Date"].max().strftime("%d/%m/%Y") if km_f is not None and not km_f.empty and "Date" in km_f.columns else "—"),
        )

    with kpi_cols[1]:
        aum_col = _find_col(km_ts, "AuM (M.EUR) | PTF") if km_ts is not None else None
        aum_col = aum_col or "AuM (M.EUR) | PTF"
        aum_last, aum_prev = _month_end_last_two(km_ts, "Date", aum_col) if km_ts is not None else (None, None)
        aum_delta = (aum_last - aum_prev) if (aum_last is not None and aum_prev is not None) else None

        right = _kpi_delta_html_amount(aum_delta, theme=dark_theme)
        right_html = f"<span>{right}</span>" if right else ""
        _make_card_rich("AuM (M€)", _format_metric(aum_last) if aum_last is not None else "—", right_html, sub="")

    with kpi_cols[2]:
        dts_ptf_col = _find_col(km_ts, "Duration Times Spread | PTF") if km_ts is not None else None
        dts_ref_col = _find_col(km_ts, "Duration Times Spread | REF") if km_ts is not None else None
        dts_ptf_col = dts_ptf_col or "Duration Times Spread | PTF"
        dts_ref_col = dts_ref_col or "Duration Times Spread | REF"

        dts_v = _last_value_num(km_f, dts_ptf_col)
        right_html = ""
        if has_benchmark and km_ts is not None and not km_ts.empty and dts_ptf_col in km_ts.columns and dts_ref_col in km_ts.columns:
            tmp = km_ts[["Date", dts_ptf_col, dts_ref_col]].copy()
            tmp[dts_ptf_col] = pd.to_numeric(tmp[dts_ptf_col], errors="coerce")
            tmp[dts_ref_col] = pd.to_numeric(tmp[dts_ref_col], errors="coerce")
            tmp["__spread__"] = tmp[dts_ptf_col] - tmp[dts_ref_col]
            spread_last, spread_prev = _month_end_last_two(tmp, "Date", "__spread__")
            spread_change = (spread_last - spread_prev) if (spread_last is not None and spread_prev is not None) else None
            if spread_last is not None:
                right_html = "<span style='font-size:0.95rem; font-weight:700;'>" + _kpi_spread_html_with_mom_arrow(
                    spread_last, spread_change, theme=dark_theme
                ) + "</span>"

        _make_card_rich("DTS (Fund)", _format_metric(dts_v) if dts_v is not None else "—", right_html, sub="")

    with kpi_cols[3]:
        md_ptf_col = _find_col(km_ts, "Modified Duration | PTF") if km_ts is not None else None
        md_ref_col = _find_col(km_ts, "Modified Duration | REF") if km_ts is not None else None
        md_ptf_col = md_ptf_col or "Modified Duration | PTF"
        md_ref_col = md_ref_col or "Modified Duration | REF"

        md_v = _last_value_num(km_f, md_ptf_col)
        right_html = ""
        if has_benchmark and km_ts is not None and not km_ts.empty and md_ptf_col in km_ts.columns and md_ref_col in km_ts.columns:
            tmp = km_ts[["Date", md_ptf_col, md_ref_col]].copy()
            tmp[md_ptf_col] = pd.to_numeric(tmp[md_ptf_col], errors="coerce")
            tmp[md_ref_col] = pd.to_numeric(tmp[md_ref_col], errors="coerce")
            tmp["__spread__"] = tmp[md_ptf_col] - tmp[md_ref_col]
            spread_last, spread_prev = _month_end_last_two(tmp, "Date", "__spread__")
            spread_change = (spread_last - spread_prev) if (spread_last is not None and spread_prev is not None) else None
            if spread_last is not None:
                right_html = "<span style='font-size:0.95rem; font-weight:700;'>" + _kpi_spread_html_with_mom_arrow(
                    spread_last, spread_change, theme=dark_theme
                ) + "</span>"

        _make_card_rich("Modified Duration (Fund)", _format_metric(md_v) if md_v is not None else "—", right_html, sub="")

    st.markdown("<div style='height:10px;'></div>", unsafe_allow_html=True)

    tabs: list[str] = ["Performance", "Risk & Valuation", "Exposures"]
    if fund_code in IMPACT_FUNDS_ALL:
        tabs.append("Sustainability & Impact")
    tabs += ["Attribution", "Comments"]

    main_tabs = st.tabs(tabs)

    # -------------------------------------------------------------------------
    # Performance
    # -------------------------------------------------------------------------
    with main_tabs[tabs.index("Performance")]:
        st.markdown("<div class='section-title'>Performance</div>", unsafe_allow_html=True)

        perf_raw = _get_sheet(book, ["Performance"])
        te_raw = _get_sheet(book, ["TE"])
        te = _normalize_timeseries_df_numeric(te_raw)
        te = _apply_min_date(te, min_ptf_date)
        if "TE" in te.columns:
            te = _scale_pct_df_if_needed(te, ["TE"])
        else:
            te = pd.DataFrame(columns=["Date", "TE"])

        local_perf_for_aum = _merge_aum_into_performance(perf_raw, km_ts)
        local_perf_for_aum = _apply_min_date(local_perf_for_aum, min_ptf_date)

        if not remote_perf_enabled:
            render_local_performance_panel(
                local_perf_for_aum,
                theme=dark_theme,
                local_te=te,
                aum_km_ts=km_ts,
                show_benchmark=has_benchmark,
                fund_name=fund_name,
            )
        else:
            dfh = remote_views.get("HistoBase100", pd.DataFrame())

            if remote_perf_debug_urls and remote_diags:
                st.sidebar.markdown("### DEBUG URLs")
                for d in remote_diags:
                    st.sidebar.write(d)

            if dfh is None or dfh.empty:
                st.warning("Remote performance unavailable. Showing local performance.")
                render_local_performance_panel(
                    local_perf_for_aum,
                    theme=dark_theme,
                    local_te=te,
                    aum_km_ts=km_ts,
                    show_benchmark=has_benchmark,
                    fund_name=fund_name,
                )
            else:
                render_remote_performance_panel(
                    dfh,
                    theme=dark_theme,
                    local_te=te,
                    local_perf=local_perf_for_aum,
                    aum_km_ts=km_ts,
                    show_raw=remote_perf_show_raw_tables,
                    show_benchmark=has_benchmark,
                    min_date=min_ptf_date,
                    fund_name=fund_name,
                )


    # -------------------------------------------------------------------------
    # Risk & Valuation
    # -------------------------------------------------------------------------
    with main_tabs[tabs.index("Risk & Valuation")]:
        st.markdown("<div class='section-title'>Risk & Valuation</div>", unsafe_allow_html=True)

        if km_ts is None or km_ts.empty or "Date" not in km_ts.columns:
            _info_missing("Key Metrics", "No timeseries detected (missing Date column).")
        else:
            kmv = _apply_global_date_filter(km_ts, start_d, end_d) if start_d is not None else km_ts
            st.caption(last_update_caption_from_dates(kmv, "Date"))

            st.markdown("<div class='section-title'>Spread & duration</div>", unsafe_allow_html=True)

            if has_benchmark:
                show_ref_risk = st.toggle("Show benchmark (REF) — DTS/MD", value=True, key="km_show_ref_risk")
                show_diff_risk = st.toggle(
                    "Show PTF-REF difference on secondary axis — DTS/MD",
                    value=False,
                    key="km_show_diff_risk",
                )
            else:
                show_ref_risk = False
                show_diff_risk = False
                st.caption("Benchmark disabled for this fund.")

            dts_ptf = _find_col(kmv, "Duration Times Spread | PTF") or "Duration Times Spread | PTF"
            dts_ref = _find_col(kmv, "Duration Times Spread | REF") or "Duration Times Spread | REF"
            md_ptf = _find_col(kmv, "Modified Duration | PTF") or "Modified Duration | PTF"
            md_ref = _find_col(kmv, "Modified Duration | REF") or "Modified Duration | REF"

            if has_benchmark:
                _plot_ptf_ref_with_optional_diff(
                    kmv,
                    col_ptf=dts_ptf,
                    col_ref=dts_ref,
                    label_ptf="DTS (Fund)",
                    label_ref="DTS (Benchmark)",
                    y_title="DTS",
                    theme=dark_theme,
                    show_ref=show_ref_risk,
                    show_diff_y2=show_diff_risk,
                    pct=False,
                    height=360,
                )
                _plot_ptf_ref_with_optional_diff(
                    kmv,
                    col_ptf=md_ptf,
                    col_ref=md_ref,
                    label_ptf="Modified Duration (Fund)",
                    label_ref="Modified Duration (Benchmark)",
                    y_title="Modified Duration",
                    theme=dark_theme,
                    show_ref=show_ref_risk,
                    show_diff_y2=show_diff_risk,
                    pct=False,
                    height=360,
                )
            else:
                _plot_line(
                    kmv,
                    [dts_ptf],
                    names={dts_ptf: "DTS (Fund)"},
                    y_title="DTS",
                    theme=dark_theme,
                    height=360,
                    pct=False,
                )
                _plot_line(
                    kmv,
                    [md_ptf],
                    names={md_ptf: "Modified Duration (Fund)"},
                    y_title="Modified Duration",
                    theme=dark_theme,
                    height=360,
                    pct=False,
                )

            if has_benchmark:
                beta_col = "Beta (DTS PTF / REF)"
                km_work = kmv.copy()
                try:
                    if dts_ptf in km_work.columns and dts_ref in km_work.columns:
                        km_work[beta_col] = pd.to_numeric(km_work[dts_ptf], errors="coerce") / pd.to_numeric(km_work[dts_ref], errors="coerce")
                    else:
                        km_work[beta_col] = np.nan
                except Exception:
                    km_work[beta_col] = np.nan

                _plot_line(
                    km_work,
                    [beta_col],
                    names={beta_col: "Beta (DTS PTF / REF)"},
                    y_title="Beta",
                    theme=dark_theme,
                    height=320,
                    pct=False,
                )

            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown("<div class='section-title'>Credit & valuation</div>", unsafe_allow_html=True)

            if has_benchmark:
                show_ref_hy = st.toggle("Show benchmark (REF) — HY", value=False, key="km_show_ref_hy")
            else:
                show_ref_hy = False
            hy_ptf = _find_col(kmv, "% HY | PTF") or "% HY | PTF"
            hy_ref = _find_col(kmv, "% HY | REF") or "% HY | REF"
            km_hy = kmv.copy()
            hy_cols = [hy_ptf] + ([hy_ref] if (has_benchmark and show_ref_hy) else [])
            km_hy = _scale_pct_df_if_needed(km_hy, [c for c in hy_cols if c in km_hy.columns])
            _plot_line(
                km_hy,
                hy_cols,
                names={hy_ptf: "High Yield % (Fund)", hy_ref: "High Yield % (Benchmark)"},
                y_title="High Yield (%)",
                theme=dark_theme,
                height=360,
                pct=True,
            )

            if has_benchmark:
                show_ref_yld = st.toggle("Show benchmark (REF) — Yield", value=True, key="km_show_ref_yld")
                show_diff_yld = st.toggle(
                    "Show PTF-REF difference on secondary axis — Yield",
                    value=False,
                    key="km_show_diff_yld",
                )
            else:
                show_ref_yld = False
                show_diff_yld = False

            yld_ptf = _find_col(kmv, "Yield To Maturity | PTF") or "Yield To Maturity | PTF"
            yld_ref = _find_col(kmv, "Yield To Maturity | REF") or "Yield To Maturity | REF"
            km_y = kmv.copy()
            km_y = _scale_pct_df_if_needed(km_y, [c for c in [yld_ptf, yld_ref] if c in km_y.columns])

            if has_benchmark:
                _plot_ptf_ref_with_optional_diff(
                    km_y,
                    col_ptf=yld_ptf,
                    col_ref=yld_ref,
                    label_ptf="Yield to Maturity (Fund)",
                    label_ref="Yield to Maturity (Benchmark)",
                    y_title="Yield to Maturity (%)",
                    theme=dark_theme,
                    show_ref=show_ref_yld,
                    show_diff_y2=show_diff_yld,
                    pct=True,
                    height=360,
                )
            else:
                _plot_line(
                    km_y,
                    [yld_ptf],
                    names={yld_ptf: "Yield to Maturity (Fund)"},
                    y_title="Yield to Maturity (%)",
                    theme=dark_theme,
                    height=360,
                    pct=True,
                )

            if has_benchmark:
                show_ref_rating = st.toggle("Show benchmark (REF) — Rating", value=False, key="km_show_ref_rating")
            else:
                show_ref_rating = False
            rating_ptf = _find_col(kmv, "Rating | PTF") or "Rating | PTF"
            rating_ref = _find_col(kmv, "Rating | REF") or "Rating | REF"
            _plot_rating(kmv, rating_ptf, rating_ref, theme=dark_theme, show_ref=show_ref_rating, height=360)

            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown("<div class='section-title'>Hybrid / CoCo / HY / IG decomposition (Fund)</div>", unsafe_allow_html=True)

            hybrid_col = _find_col(kmv, "Subordinated Bonds | PTF") or "Subordinated Bonds | PTF"
            coco_col = _find_col(kmv, "incl. Additional Tier 1 / CoCo | PTF") or "incl. Additional Tier 1 / CoCo | PTF"
            hy_col = _find_col(kmv, "% HY | PTF") or "% HY | PTF"

            if any(c not in kmv.columns for c in [hybrid_col, coco_col, hy_col]):
                missing = [c for c in [hybrid_col, coco_col, hy_col] if c not in kmv.columns]
                _info_missing("Key Metrics", "Missing columns for decomposition: " + ", ".join(missing))
            else:
                mix = kmv[["Date", hybrid_col, coco_col, hy_col]].copy()
                for c in [hybrid_col, coco_col, hy_col]:
                    mix[c] = pd.to_numeric(mix[c], errors="coerce")
                mix = _scale_pct_df_if_needed(mix, [hybrid_col, coco_col, hy_col])

                mix = mix.rename(columns={hybrid_col: "Hybrid", coco_col: "CoCo", hy_col: "HY"})
                mix["IG"] = 1.0 - (mix[["Hybrid", "CoCo", "HY"]].sum(axis=1, numeric_only=True))
                mix["IG"] = mix["IG"].clip(lower=0.0, upper=1.0)

                _plot_stacked_area(
                    mix,
                    value_cols=["Hybrid", "CoCo", "HY", "IG"],
                    theme=dark_theme,
                    pct=True,
                    height=520,
                )
            st.markdown("<div style='height:16px;'></div>", unsafe_allow_html=True)
            st.markdown("<div class='section-title'>IndicRisque</div>", unsafe_allow_html=True)

            if remote_perf_enabled:
                indicrisque_df = remote_views.get("IndicRisque", pd.DataFrame())
                _render_indicrisque_section(indicrisque_df, theme=dark_theme)
            else:
                st.info("Remote IndicRisque unavailable because remote performance is disabled.")

    # -------------------------------------------------------------------------
    # Exposures
    # -------------------------------------------------------------------------
    with main_tabs[tabs.index("Exposures")]:
        st.markdown("<div class='section-title'>Exposures</div>", unsafe_allow_html=True)
        exp_tabs = st.tabs(["Sectors", "Countries", "Currencies"])

        with exp_tabs[0]:
            st.markdown("<div class='section-title'>Sector breakdown</div>", unsafe_allow_html=True)

            sec_raw = _get_sheet(book, ["SECTOR", "Sector"])
            sec = _normalize_timeseries_df_numeric(sec_raw)
            sec = _apply_min_date(sec, min_ptf_date)
            sec = _apply_global_date_filter(sec, start_d, end_d) if start_d is not None else sec

            if sec is None or sec.empty or "Date" not in sec.columns:
                _info_missing("SECTOR", "No timeseries detected.")
            else:
                st.caption(last_update_caption_from_dates(sec, "Date"))

                metric = st.radio(
                    "Metric",
                    ["Weights", "MD contribution (lines)", "DTS contribution (lines)"],
                    index=0,
                    horizontal=True,
                    key="sec_metric",
                )

                if metric == "Weights":
                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Fund (PTF)", "Benchmark (REF)", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="sec_w_display",
                        )
                    else:
                        display = "Fund (PTF)"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=sec,
                                token_ptf="Wght% (PTF)",
                                token_ref="Wght% (REF)",
                                default_entities=[],
                                theme=dark_theme,
                                key_prefix="sec_w",
                                pct=True,
                                title="SECTOR",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        token = "Wght% (PTF)" if display.startswith("Fund") else "Wght% (REF)"
                        cols = _pick_entity_metric_columns(sec, token)
                        if not cols:
                            _info_missing("SECTOR", f"No columns matching: '* | {token}'")
                        else:
                            plot_df = _rename_entity_columns(sec[["Date"] + cols].copy(), cols)
                            entities = [c for c in plot_df.columns if c != "Date"]
                            _plot_stacked_area(plot_df, entities, theme=dark_theme, pct=True, height=560)

                else:
                    if metric.startswith("MD"):
                        token_ptf = "MD Adjusted c. (PTF)"
                        token_ref = "MD Adjusted c. (REF)"
                        y_title = "MD contribution"
                    else:
                        token_ptf = "DTS global Adjusted c. (PTF)"
                        token_ref = "DTS global Adjusted c. (REF)"
                        y_title = "DTS contribution"

                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Chart", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="sec_lines_display",
                        )
                    else:
                        display = "Chart"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=sec,
                                token_ptf=token_ptf,
                                token_ref=token_ref,
                                default_entities=[],
                                theme=dark_theme,
                                key_prefix="sec_lines",
                                pct=False,
                                title="SECTOR",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        cols_ptf = _pick_entity_metric_columns(sec, token_ptf)
                        if not cols_ptf:
                            _info_missing("SECTOR", f"Missing columns for {token_ptf}")
                        else:
                            df_ptf = _rename_entity_columns(sec[["Date"] + cols_ptf].copy(), cols_ptf)
                            all_entities = sorted(list(set(df_ptf.columns) - {"Date"}))
                            if not all_entities:
                                _info_missing("SECTOR", "Unable to detect sector names from 'Entity | Metric' columns.")
                            else:
                                default_sel = all_entities[: min(10, len(all_entities))]
                                sel = st.multiselect(
                                    "Sectors (selection impacts totals)",
                                    options=all_entities,
                                    default=default_sel,
                                    key="sec_lines_sel",
                                )

                                if not sel:
                                    st.info("Select at least one sector.")
                                else:
                                    if has_benchmark:
                                        cols_ref = _pick_entity_metric_columns(sec, token_ref)
                                        if not cols_ref:
                                            _plot_entity_totals_ptf_only(
                                                df_ptf=df_ptf,
                                                entities=sel,
                                                title="Selected sectors — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                height=480,
                                            )
                                        else:
                                            df_ref = _rename_entity_columns(sec[["Date"] + cols_ref].copy(), cols_ref)
                                            show_diff = st.toggle(
                                                "Show PTF-REF difference on secondary axis",
                                                value=False,
                                                key="sec_lines_diff",
                                            )
                                            _plot_entity_totals_with_optional_diff(
                                                df_ptf=df_ptf,
                                                df_ref=df_ref,
                                                entities=sel,
                                                title="Selected sectors — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                show_diff_y2=show_diff,
                                                height=480,
                                            )
                                    else:
                                        _plot_entity_totals_ptf_only(
                                            df_ptf=df_ptf,
                                            entities=sel,
                                            title="Selected sectors — totals over time",
                                            y_title=y_title,
                                            theme=dark_theme,
                                            height=480,
                                        )

        with exp_tabs[1]:
            st.markdown("<div class='section-title'>Country breakdown</div>", unsafe_allow_html=True)

            ctry_raw = _get_sheet(book, ["Countries"])
            ctry = _normalize_timeseries_df_numeric(ctry_raw)
            ctry = _apply_min_date(ctry, min_ptf_date)
            ctry = _apply_global_date_filter(ctry, start_d, end_d) if start_d is not None else ctry

            if ctry is None or ctry.empty or "Date" not in ctry.columns:
                _info_missing("Countries", "No timeseries detected.")
            else:
                st.caption(last_update_caption_from_dates(ctry, "Date"))

                metric = st.radio(
                    "Metric",
                    ["Weights", "MD contribution (lines)", "DTS contribution (lines)"],
                    index=0,
                    horizontal=True,
                    key="ctry_metric",
                )

                if metric == "Weights":
                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Fund (PTF)", "Benchmark (REF)", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="ctry_w_display",
                        )
                    else:
                        display = "Fund (PTF)"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=ctry,
                                token_ptf="Wght% (PTF)",
                                token_ref="Wght% (REF)",
                                default_entities=DEFAULT_COUNTRIES,
                                theme=dark_theme,
                                key_prefix="ctry_w",
                                pct=True,
                                title="Countries",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        token = "Wght% (PTF)" if display.startswith("Fund") else "Wght% (REF)"
                        cols = _pick_entity_metric_columns(ctry, token)
                        if not cols:
                            _info_missing("Countries", f"No columns matching: '* | {token}'")
                        else:
                            plot_df = _rename_entity_columns(ctry[["Date"] + cols].copy(), cols)
                            plot_df = _dedupe_entity_columns_case_insensitive(plot_df)

                            entities = [c for c in plot_df.columns if c != "Date"]
                            plot_df, plot_cols = _collapse_others_by_entity(
                                plot_df,
                                entities,
                                keep_entities=DEFAULT_COUNTRIES,
                                label_others=EXPOSURE_OTHER_LABEL,
                            )
                            _plot_stacked_area(plot_df, plot_cols, theme=dark_theme, pct=True, height=560)

                else:
                    if metric.startswith("MD"):
                        token_ptf = "MD c. (PTF)"
                        token_ref = "MD c. (REF)"
                        y_title = "MD contribution"
                    else:
                        token_ptf = "DTS global Adjusted c. (PTF)"
                        token_ref = "DTS global Adjusted c. (REF)"
                        y_title = "DTS contribution"

                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Chart", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="ctry_lines_display",
                        )
                    else:
                        display = "Chart"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=ctry,
                                token_ptf=token_ptf,
                                token_ref=token_ref,
                                default_entities=DEFAULT_COUNTRIES,
                                theme=dark_theme,
                                key_prefix="ctry_lines",
                                pct=False,
                                title="Countries",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        cols_ptf = _pick_entity_metric_columns(ctry, token_ptf)
                        if not cols_ptf:
                            _info_missing("Countries", f"Missing columns for {token_ptf}")
                        else:
                            df_ptf = _rename_entity_columns(ctry[["Date"] + cols_ptf].copy(), cols_ptf)
                            df_ptf = _dedupe_entity_columns_case_insensitive(df_ptf)

                            all_entities = sorted(list(set(df_ptf.columns) - {"Date"}))
                            if not all_entities:
                                _info_missing("Countries", "Unable to detect country names from 'Entity | Metric' columns.")
                            else:
                                default_sel = _selected_entities_default(all_entities, DEFAULT_COUNTRIES)
                                sel = st.multiselect(
                                    "Countries (selection impacts totals)",
                                    options=all_entities,
                                    default=default_sel,
                                    key="ctry_lines_sel",
                                )

                                if not sel:
                                    st.info("Select at least one country.")
                                else:
                                    if has_benchmark:
                                        cols_ref = _pick_entity_metric_columns(ctry, token_ref)
                                        if not cols_ref:
                                            _plot_entity_totals_ptf_only(
                                                df_ptf=df_ptf,
                                                entities=sel,
                                                title="Selected countries — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                height=480,
                                            )
                                        else:
                                            df_ref = _rename_entity_columns(ctry[["Date"] + cols_ref].copy(), cols_ref)
                                            df_ref = _dedupe_entity_columns_case_insensitive(df_ref)

                                            show_diff = st.toggle(
                                                "Show PTF-REF difference on secondary axis",
                                                value=False,
                                                key="ctry_lines_diff",
                                            )
                                            _plot_entity_totals_with_optional_diff(
                                                df_ptf=df_ptf,
                                                df_ref=df_ref,
                                                entities=sel,
                                                title="Selected countries — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                show_diff_y2=show_diff,
                                                height=480,
                                            )
                                    else:
                                        _plot_entity_totals_ptf_only(
                                            df_ptf=df_ptf,
                                            entities=sel,
                                            title="Selected countries — totals over time",
                                            y_title=y_title,
                                            theme=dark_theme,
                                            height=480,
                                        )

        with exp_tabs[2]:
            st.markdown("<div class='section-title'>Currency breakdown</div>", unsafe_allow_html=True)

            fx_raw = _get_sheet(book, ["EURUSD_DTS"])
            fx = _normalize_timeseries_df_numeric(fx_raw)
            fx = _apply_min_date(fx, min_ptf_date)
            fx = _apply_global_date_filter(fx, start_d, end_d) if start_d is not None else fx

            if fx is None or fx.empty or "Date" not in fx.columns:
                _info_missing("EURUSD_DTS", "No timeseries detected.")
            else:
                st.caption(last_update_caption_from_dates(fx, "Date"))

                metric = st.radio(
                    "Metric",
                    ["Weights", "MD contribution (lines)", "DTS contribution (lines)"],
                    index=0,
                    horizontal=True,
                    key="fx_metric",
                )

                if metric == "Weights":
                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Fund (PTF)", "Benchmark (REF)", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="fx_w_display",
                        )
                    else:
                        display = "Fund (PTF)"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=fx,
                                token_ptf="Wght% (PTF)",
                                token_ref="Wght% (REF)",
                                default_entities=DEFAULT_CCY,
                                theme=dark_theme,
                                key_prefix="fx_w",
                                pct=True,
                                title="EURUSD_DTS",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        token = "Wght% (PTF)" if display.startswith("Fund") else "Wght% (REF)"
                        cols = _pick_entity_metric_columns(fx, token)
                        if not cols:
                            _info_missing("EURUSD_DTS", f"No columns matching: '* | {token}'")
                        else:
                            plot_df = _rename_entity_columns(fx[["Date"] + cols].copy(), cols)
                            entities = [c for c in plot_df.columns if c != "Date"]
                            plot_df, plot_cols = _collapse_others_by_entity(
                                plot_df,
                                entities,
                                keep_entities=DEFAULT_CCY,
                                label_others=EXPOSURE_OTHER_LABEL,
                            )
                            _plot_stacked_area(plot_df, plot_cols, theme=dark_theme, pct=True, height=560)

                else:
                    if metric.startswith("MD"):
                        token_ptf = "MD Adjusted c. (PTF)"
                        token_ref = "MD Adjusted c. (REF)"
                        y_title = "MD contribution"
                    else:
                        token_ptf = "DTS global Adjusted c. (PTF)"
                        token_ref = "DTS global Adjusted c. (REF)"
                        y_title = "DTS contribution"

                    if has_benchmark:
                        display = st.radio(
                            "Display",
                            ["Chart", "Snapshot", "Historical"],
                            index=0,
                            horizontal=True,
                            key="fx_lines_display",
                        )
                    else:
                        display = "Chart"
                        st.caption("Benchmark disabled for this fund.")

                    if display in ("Snapshot", "Historical"):
                        if not has_benchmark:
                            st.info("No benchmark available for this fund.")
                        else:
                            _render_exposure_diff_table(
                                raw_df=fx,
                                token_ptf=token_ptf,
                                token_ref=token_ref,
                                default_entities=DEFAULT_CCY,
                                theme=dark_theme,
                                key_prefix="fx_lines",
                                pct=False,
                                title="EURUSD_DTS",
                                mode=("Snapshot" if display == "Snapshot" else "Historical"),
                                default_months=24,
                            )
                    else:
                        cols_ptf = _pick_entity_metric_columns(fx, token_ptf)
                        if not cols_ptf:
                            _info_missing("EURUSD_DTS", f"Missing columns for {token_ptf}")
                        else:
                            df_ptf = _rename_entity_columns(fx[["Date"] + cols_ptf].copy(), cols_ptf)
                            all_entities = sorted(list(set(df_ptf.columns) - {"Date"}))
                            if not all_entities:
                                _info_missing("EURUSD_DTS", "Unable to detect currency names from 'Entity | Metric' columns.")
                            else:
                                default_sel = _selected_entities_default(all_entities, DEFAULT_CCY)
                                sel = st.multiselect(
                                    "Currencies (selection impacts totals)",
                                    options=all_entities,
                                    default=default_sel,
                                    key="fx_lines_sel",
                                )

                                if not sel:
                                    st.info("Select at least one currency.")
                                else:
                                    if has_benchmark:
                                        cols_ref = _pick_entity_metric_columns(fx, token_ref)
                                        if not cols_ref:
                                            _plot_entity_totals_ptf_only(
                                                df_ptf=df_ptf,
                                                entities=sel,
                                                title="Selected currencies — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                height=480,
                                            )
                                        else:
                                            df_ref = _rename_entity_columns(fx[["Date"] + cols_ref].copy(), cols_ref)
                                            show_diff = st.toggle(
                                                "Show PTF-REF difference on secondary axis",
                                                value=False,
                                                key="fx_lines_diff",
                                            )
                                            _plot_entity_totals_with_optional_diff(
                                                df_ptf=df_ptf,
                                                df_ref=df_ref,
                                                entities=sel,
                                                title="Selected currencies — totals over time",
                                                y_title=y_title,
                                                theme=dark_theme,
                                                show_diff_y2=show_diff,
                                                height=480,
                                            )
                                    else:
                                        _plot_entity_totals_ptf_only(
                                            df_ptf=df_ptf,
                                            entities=sel,
                                            title="Selected currencies — totals over time",
                                            y_title=y_title,
                                            theme=dark_theme,
                                            height=480,
                                        )

    # -------------------------------------------------------------------------
    # Sustainability & Impact
    # -------------------------------------------------------------------------
    if "Sustainability & Impact" in tabs:
        with main_tabs[tabs.index("Sustainability & Impact")]:
            st.markdown("<div class='section-title'>Sustainability & Impact</div>", unsafe_allow_html=True)

            impact_tabs = st.tabs(["GSSS mix", "Impact metric", "Projects geography", "ICMA categories"])

            with impact_tabs[0]:
                st.markdown("<div class='section-title'>GSSS bonds share (Fund)</div>", unsafe_allow_html=True)
                gsss = _normalize_timeseries_df_numeric(_get_sheet(book, ["GSSS Type"]))
                gsss = _apply_min_date(gsss, min_ptf_date)
                gsss = _apply_global_date_filter(gsss, start_d, end_d) if start_d is not None else gsss

                if gsss is None or gsss.empty or "Date" not in gsss.columns:
                    _info_missing("GSSS Type", "No timeseries detected.")
                else:
                    cols_candidates = [
                        "% Listed as Green Bonds | PTF",
                        "% Listed as Social Bonds | PTF",
                        "% Listed as Sustainability Bonds | PTF",
                    ]
                    cols = []
                    for wanted in cols_candidates:
                        c = _find_col(gsss, wanted)
                        if c and gsss[c].notna().any():
                            cols.append(c)

                    if not cols:
                        _info_missing("GSSS Type", "None of the expected columns were found.")
                    else:
                        plot_df = gsss[["Date"] + cols].copy()
                        plot_df = _scale_pct_df_if_needed(plot_df, cols)

                        renamed = {}
                        color_map = {}
                        for c in cols:
                            base = c.split("|")[0].strip()
                            clean = _clean_category_name(base)
                            renamed[c] = clean
                            if "green" in clean.lower():
                                color_map[clean] = ANALYSIS_THEME["success"]
                            elif "social" in clean.lower():
                                color_map[clean] = ANALYSIS_THEME["primary"]
                            elif "sustainability" in clean.lower():
                                color_map[clean] = "#E66BAA"

                        plot_df = plot_df.rename(columns=renamed)
                        _plot_stacked_area(
                            plot_df,
                            [c for c in plot_df.columns if c != "Date"],
                            theme=dark_theme,
                            pct=True,
                            height=560,
                            color_map=color_map,
                        )

            with impact_tabs[1]:
                imp_raw = _get_sheet(book, ["GSSS Impact", "GSS Impact"])
                imp = _normalize_timeseries_df_numeric(imp_raw)
                imp = _apply_min_date(imp, min_ptf_date)
                imp = _apply_global_date_filter(imp, start_d, end_d) if start_d is not None else imp

                if imp is None or imp.empty or "Date" not in imp.columns:
                    _info_missing("GSSS Impact", "No timeseries detected (missing Date column / empty sheet).")
                else:
                    if fund_code == "PF84051":
                        st.markdown("<div class='section-title'>Number of beneficiaries per M€ invested</div>", unsafe_allow_html=True)
                        col = _find_col(imp, "Number of beneficiairies / M€ / Year | PTF")
                        if not col:
                            candidates = [c for c in imp.columns if isinstance(c, str) and ("beneficia" in c.lower()) and ("ptf" in c.lower())]
                            col = candidates[0] if candidates else None

                        if not col or imp[col].notna().sum() == 0:
                            _info_missing("GSSS Impact", "Column not found: 'Number of beneficiairies / M€ / Year | PTF'")
                        else:
                            st.caption(last_update_caption_from_dates(imp, "Date"))
                            _plot_line(
                                imp,
                                [col],
                                names={col: "Beneficiaries / M€ / year (Fund)"},
                                y_title="Beneficiaries / M€ / year",
                                theme=dark_theme,
                                height=440,
                                pct=False,
                            )
                    else:
                        st.markdown("<div class='section-title'>tCO₂e avoided per M€ invested</div>", unsafe_allow_html=True)

                        def _find_col_tokens(df: pd.DataFrame, required: list[str], preferred: list[str] | None = None) -> str | None:
                            if df is None or df.empty:
                                return None
                            matches: list[str] = []
                            for c in df.columns:
                                if not isinstance(c, str):
                                    continue
                                s = _norm_col(c)
                                if all(tok in s for tok in required):
                                    matches.append(str(c))
                            if not matches:
                                return None
                            if preferred:
                                for c in matches:
                                    s = _norm_col(c)
                                    if all(tok in s for tok in preferred):
                                        return c
                            return matches[0]

                        ptf_col = (
                            _find_col(imp, "TCO2e Avoided / M€ / Year | PTF")
                            or _find_col(imp, "TCO2e Avoided | M€/Year | PTF")
                            or _find_col_tokens(imp, required=["tco2eavoided", "ptf"])
                        )
                        ref_col = (
                            _find_col(imp, "TCO2e Avoided / M€ / Year | REF")
                            or _find_col(imp, "TCO2e Avoided | M€/Year | REF")
                            or _find_col_tokens(imp, required=["tco2eavoided", "ref"])
                        )
                        avail_col = (
                            _find_col(imp, "% GSSS Bonds with avoided emissions available | PTF")
                            or _find_col_tokens(imp, required=["avoidedemissionsavailable", "ptf"])
                        )

                        show_ref = st.toggle("Show benchmark (REF)", value=False, key="co2_show_ref") if has_benchmark else False
                        show_rebased = st.toggle(
                            "Show PTF rebased on data availability (PTF / % available)",
                            value=False,
                            key="co2_show_rebased",
                        )

                        if not ptf_col:
                            _info_missing("GSSS Impact", "Unable to find column for: TCO2e Avoided ... | PTF")
                        else:
                            plot_df = imp.copy()
                            plot_df[ptf_col] = pd.to_numeric(plot_df[ptf_col], errors="coerce")

                            dashed_col = "TCO2e Avoided (PTF rebased on availability)"
                            if show_rebased:
                                if not avail_col:
                                    _info_missing("GSSS Impact", "Missing column: % ... avoided emissions available | PTF")
                                    plot_df[dashed_col] = np.nan
                                else:
                                    avail = _scale_pct_series_if_needed(plot_df[avail_col])
                                    base = pd.to_numeric(plot_df[ptf_col], errors="coerce")
                                    thr = 0.20
                                    plot_df[dashed_col] = np.where(avail >= thr, base / avail.replace({0: np.nan}), np.nan)

                            cols = [ptf_col]
                            if show_ref and ref_col and ref_col in plot_df.columns:
                                plot_df[ref_col] = pd.to_numeric(plot_df[ref_col], errors="coerce")
                                if plot_df[ref_col].notna().any():
                                    cols.append(ref_col)

                            if show_rebased and plot_df.get(dashed_col, pd.Series(dtype=float)).notna().any():
                                cols.append(dashed_col)

                            st.caption(last_update_caption_from_dates(plot_df, "Date"))
                            names = {
                                ptf_col: "TCO2e avoided / M€ / year (Fund)",
                                (ref_col or "REF"): "TCO2e avoided / M€ / year (Benchmark)",
                                dashed_col: "TCO2e avoided / M€ / year (Fund, rebased on availability)",
                            }
                            _plot_line(
                                plot_df,
                                cols,
                                names=names,
                                y_title="tCO₂e avoided / M€ / year",
                                theme=dark_theme,
                                height=460,
                                pct=False,
                                dashed={dashed_col} if show_rebased else set(),
                            )

            with impact_tabs[2]:
                st.markdown("<div class='section-title'>Projects geographic allocation</div>", unsafe_allow_html=True)

                geo = _normalize_timeseries_df_numeric(_get_sheet(book, ["GSS Bonds Projects GEO (Analys"]))
                geo = _apply_min_date(geo, min_ptf_date)
                geo = _apply_global_date_filter(geo, start_d, end_d) if start_d is not None else geo
                if geo is None or geo.empty or "Date" not in geo.columns:
                    _info_missing("GSS Bonds Projects GEO (Analys", "No timeseries detected.")
                else:
                    show_ref = st.toggle("Show benchmark (REF)", value=False, key="geo_show_ref") if has_benchmark else False
                    suffix = "| REF" if show_ref else "| PTF"
                    cols = [c for c in geo.columns if c != "Date" and isinstance(c, str) and _norm_col(suffix) in _norm_col(c)]
                    if not cols:
                        _info_missing("GSS Bonds Projects GEO (Analys", f"No columns containing '{suffix}'.")
                    else:
                        plot_df = geo[["Date"] + cols].copy()
                        plot_df = _scale_pct_df_if_needed(plot_df, cols)
                        plot_df = plot_df.rename(columns={c: _clean_category_name(c.split(" | ", 1)[0]) for c in cols})
                        _plot_stacked_area(plot_df, [c for c in plot_df.columns if c != "Date"], theme=dark_theme, pct=True, height=560)

            with impact_tabs[3]:
                st.markdown("<div class='section-title'>ICMA Projects Categories</div>", unsafe_allow_html=True)

                icma = _normalize_timeseries_df_numeric(_get_sheet(book, ["ICMA Projects Categories (Anal"]))
                icma = _apply_min_date(icma, min_ptf_date)
                icma = _apply_global_date_filter(icma, start_d, end_d) if start_d is not None else icma
                if icma is None or icma.empty or "Date" not in icma.columns:
                    _info_missing("ICMA Projects Categories (Anal", "No timeseries detected.")
                else:
                    show_ref = st.toggle("Show benchmark (REF)", value=False, key="icma_show_ref") if has_benchmark else False
                    keyword = "Green Project" if fund_code in GREEN_PROJECT_FUNDS else ("Social Project" if fund_code in SOCIAL_PROJECT_FUNDS else "Green Project")
                    suffix = "| REF" if show_ref else "| PTF"

                    cols = [
                        c
                        for c in icma.columns
                        if c != "Date"
                        and isinstance(c, str)
                        and (keyword.lower() in c.lower())
                        and (_norm_col(suffix) in _norm_col(c))
                    ]
                    if not cols:
                        _info_missing("ICMA Projects Categories (Anal", f"No columns found for '{keyword}' with '{suffix}'.")
                    else:
                        plot_df = icma[["Date"] + cols].copy()
                        plot_df = _scale_pct_df_if_needed(plot_df, cols)
                        plot_df = plot_df.rename(columns={c: _clean_category_name(c.split(" | ", 1)[0]) for c in cols})
                        _plot_stacked_area(plot_df, [c for c in plot_df.columns if c != "Date"], theme=dark_theme, pct=True, height=560)

    # -------------------------------------------------------------------------
    # Attribution
    # -------------------------------------------------------------------------
    with main_tabs[tabs.index("Attribution")]:
        _render_attribution_section(xlsx_path)

    # -------------------------------------------------------------------------
    # Comments
    # -------------------------------------------------------------------------
    with main_tabs[tabs.index("Comments")]:
        render_llm_comments_section(book, fund_name=fund_name)
        #_render_comments_section(xlsx_path)

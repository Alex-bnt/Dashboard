from __future__ import annotations

import html
import json
import os
from pathlib import Path
from typing import Any

import numpy as np
import pandas as pd
import plotly.graph_objects as go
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

DEFAULT_ATTRIBUTION_FILE = (
    PROJECT_DIR
    / "data"
    / "Attribution"
    / "Pact"
    / "attribution.parquet"
)

ATTRIBUTION_FILE = Path(
    os.environ.get(
        "ATTRIBUTION_FILE",
        str(DEFAULT_ATTRIBUTION_FILE),
    )
).resolve()

DEFAULT_ATTRIBUTION_HTML_FILE = (
    PROJECT_DIR
    / "data"
    / "Attribution"
    / "Pact"
    / "Performance_Attribution_Dashboard_FI_INV_TEC_ECS_EIG.html"
)

DEFAULT_EURO_AGG_ATTRIBUTION_HTML_FILE = (
    PROJECT_DIR
    / "data"
    / "Attribution"
    / "Pact"
    / "Performance_Attribution_Dashboard_FI_INV_TEC_EAS_EAG.html"
)

ATTRIBUTION_HTML_FILE = Path(
    os.environ.get(
        "ATTRIBUTION_HTML_FILE",
        str(DEFAULT_ATTRIBUTION_HTML_FILE),
    )
).resolve()

EURO_AGG_ATTRIBUTION_HTML_FILE = Path(
    os.environ.get(
        "EURO_AGG_ATTRIBUTION_HTML_FILE",
        str(DEFAULT_EURO_AGG_ATTRIBUTION_HTML_FILE),
    )
).resolve()

EFFECT_COLUMNS = [
    "Shift",
    "Twist",
    "Shape",
    "Spread",
    "Volatility",
    "Carry",
    "Currency",
    "Mutual Fund",
    "Non-Systematic",
    "Transaction",
    "Inflation",
    "Paydown",
    "Rolldown",
]

VIEW_ORDER = [
    "FI Sector",
    "Rate Maturity",
]

THEME = {
    "primary": "#00A0E3",
    "primary_dark": "#004F9F",
    "accent": "#39B2B6",
    "text": "#F4FAFF",
    "muted": "rgba(244,250,255,0.68)",
    "positive": "#33C481",
    "negative": "#FF6B6B",
    "warning": "#F59E0B",
    "background": "#0B1220",
    "background_2": "#111B2D",
}


# =============================================================================
# DATA LOADING AND NORMALIZATION
# =============================================================================

@st.cache_data(show_spinner=False, ttl=300)
def load_attribution_data(
    path_str: str,
    mtime: float,
) -> pd.DataFrame:
    """Load and normalize the local attribution parquet file."""
    del mtime

    path = Path(path_str)

    if not path.exists():
        raise FileNotFoundError(
            f"Attribution parquet file not found: {path}"
        )

    dataframe = pd.read_parquet(path)

    if dataframe.empty:
        return dataframe

    dataframe = dataframe.copy()

    for column in ["view", "label", "fund", "fund_name", "benchmark"]:
        if column in dataframe.columns:
            dataframe[column] = (
                dataframe[column]
                .astype("string")
                .fillna("")
                .str.replace("\xa0", " ", regex=False)
                .str.replace(r"\s+", " ", regex=True)
                .str.strip()
            )

    for column in ["start", "end"]:
        if column in dataframe.columns:
            dataframe[column] = pd.to_datetime(
                dataframe[column],
                errors="coerce",
            ).dt.normalize()

    # Keep a complete fixed-income effect universe so that every view uses
    # the same columns and the same aggregation logic.
    for column in EFFECT_COLUMNS:
        if column not in dataframe.columns:
            dataframe[column] = np.nan

    numeric_columns = [
        column
        for column in [
            "order",
            *EFFECT_COLUMNS,
            "Total",
        ]
        if column in dataframe.columns
    ]

    for column in numeric_columns:
        dataframe[column] = pd.to_numeric(
            dataframe[column],
            errors="coerce",
        )

    # Attribution exports are encountered in two formats:
    # decimal returns (0.0026 = 0.26%) and percentage points (0.26 = 0.26%).
    # Normalize the effects before calculating Total, otherwise the table and
    # all charts can be inflated by a factor of 100.
    effect_values = dataframe[EFFECT_COLUMNS].abs().stack().dropna()

    if not effect_values.empty:
        upper_quantile = float(effect_values.quantile(0.95))
        median_value = float(effect_values.median())

        if upper_quantile > 0.05 and median_value > 0.0005:
            dataframe[EFFECT_COLUMNS] = (
                dataframe[EFFECT_COLUMNS] / 100.0
            )

    supplied_total = pd.to_numeric(
        dataframe.get(
            "Total",
            pd.Series(np.nan, index=dataframe.index),
        ),
        errors="coerce",
    )

    calculated_total = dataframe[EFFECT_COLUMNS].sum(
        axis=1,
        min_count=1,
    )

    # Total is rebuilt from the normalized effects. The source Total is used
    # only as a fallback when all effect columns are missing for a row.
    dataframe["Total"] = calculated_total.combine_first(
        supplied_total
    )

    dataframe["view"] = dataframe.get(
        "view",
        pd.Series("", index=dataframe.index),
    ).fillna("")

    dataframe["label"] = dataframe.get(
        "label",
        pd.Series("", index=dataframe.index),
    ).fillna("")

    dataframe["fund"] = dataframe.get(
        "fund",
        pd.Series("", index=dataframe.index),
    ).fillna("")

    dataframe["fund_name"] = dataframe.get(
        "fund_name",
        dataframe["fund"],
    ).fillna("")

    dataframe["start"] = pd.to_datetime(
        dataframe.get(
            "start",
            pd.Series(pd.NaT, index=dataframe.index),
        ),
        errors="coerce",
    )

    dataframe["end"] = pd.to_datetime(
        dataframe.get(
            "end",
            pd.Series(pd.NaT, index=dataframe.index),
        ),
        errors="coerce",
    )

    dataframe["period"] = (
        dataframe["start"].dt.strftime("%d/%m/%Y")
        + " → "
        + dataframe["end"].dt.strftime("%d/%m/%Y")
    )

    dataframe["period"] = dataframe["period"].replace(
        "NaT → NaT",
        "Unknown period",
    )

    # Attribution files may contain values either as decimal returns
    # (0.0026 = 0.26%) or as percentage points (0.26 = 0.26%).
    # Fixed-income attribution is normally expressed in decimal returns.
    # Detect the percentage-point export format before any aggregation so
    # values are not displayed one hundred times too large.
    attribution_columns = [
        column
        for column in [*EFFECT_COLUMNS, "Total"]
        if column in dataframe.columns
    ]

    if attribution_columns:
        values = dataframe[attribution_columns].apply(
            pd.to_numeric,
            errors="coerce",
        )
        non_zero_values = values.abs().stack().dropna()

        if not non_zero_values.empty:
            upper_quantile = float(
                non_zero_values.quantile(0.95)
            )
            median_value = float(
                non_zero_values.median()
            )

            # A monthly fixed-income attribution above 5% for the 95th
            # percentile is a strong signal that the parquet stores
            # percentage points rather than decimal returns. Require both
            # conditions to avoid changing legitimate volatile observations.
            if upper_quantile > 0.05 and median_value > 0.0005:
                dataframe[attribution_columns] = (
                    values / 100.0
                )

    return dataframe.reset_index(drop=True)


def _available_values(
    dataframe: pd.DataFrame,
    column: str,
) -> list[str]:
    if column not in dataframe.columns:
        return []

    return sorted(
        {
            str(value).strip()
            for value in dataframe[column].dropna()
            if str(value).strip()
        },
        key=str.casefold,
    )


def _filter_data(
    dataframe: pd.DataFrame,
    *,
    selected_view: str,
    selected_funds: list[str],
    selected_periods: list[str],
    selected_labels: list[str],
    search_text: str,
) -> pd.DataFrame:
    filtered = dataframe.copy()

    if selected_view:
        filtered = filtered[
            filtered["view"].eq(selected_view)
        ]

    # An empty fund selection means "no selection", not "all funds".
    # This prevents the dashboard from loading the whole universe on entry.
    if selected_funds is not None:
        if not selected_funds:
            return filtered.iloc[0:0].copy()
        filtered = filtered[
            filtered["fund"].isin(selected_funds)
        ]

    if selected_periods:
        filtered = filtered[
            filtered["period"].isin(selected_periods)
        ]

    if selected_labels:
        filtered = filtered[
            filtered["label"].isin(selected_labels)
        ]

    query = str(search_text or "").strip().casefold()

    if query:
        mask = (
            filtered["fund_name"].astype(str).str.casefold().str.contains(
                query,
                na=False,
            )
            | filtered["fund"].astype(str).str.casefold().str.contains(
                query,
                na=False,
            )
            | filtered["label"].astype(str).str.casefold().str.contains(
                query,
                na=False,
            )
            | filtered["benchmark"].astype(str).str.casefold().str.contains(
                query,
                na=False,
            )
        )
        filtered = filtered[mask]

    return filtered.sort_values(
        ["fund_name", "period", "view", "order"],
        kind="stable",
    ).reset_index(drop=True)


# =============================================================================
# FORMATTING
# =============================================================================

def _format_percent(value: Any, decimals: int = 2) -> str:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return "—"

    if not np.isfinite(numeric):
        return "—"

    return f"{numeric * 100:+.{decimals}f}%"


def _format_date(value: Any) -> str:
    parsed = pd.to_datetime(value, errors="coerce")
    if pd.isna(parsed):
        return "—"
    return pd.Timestamp(parsed).strftime("%d/%m/%Y")


def _safe(value: Any) -> str:
    return html.escape(str(value or ""), quote=True)


def _signed_color(value: Any) -> str:
    try:
        numeric = float(value)
    except (TypeError, ValueError):
        return THEME["muted"]

    if numeric > 0:
        return THEME["positive"]
    if numeric < 0:
        return THEME["negative"]
    return THEME["muted"]


def _period_label(row: pd.Series) -> str:
    start = _format_date(row.get("start"))
    end = _format_date(row.get("end"))
    return f"{start} → {end}"


# =============================================================================
# PLOTLY BUILDERS
# =============================================================================

def _plotly_layout(
    figure: go.Figure,
    *,
    title: str = "",
    height: int = 430,
) -> go.Figure:
    figure.update_layout(
        template="plotly_dark",
        title=dict(
            text=title,
            x=0,
            xanchor="left",
            font=dict(
                color=THEME["text"],
                size=16,
            ),
        ),
        height=height,
        autosize=True,
        paper_bgcolor="rgba(0,0,0,0)",
        plot_bgcolor="rgba(0,0,0,0)",
        font=dict(
            color=THEME["text"],
            family="Segoe UI, Inter, Arial, sans-serif",
        ),
        margin=dict(l=20, r=35, t=48, b=72),
        legend=dict(
            orientation="h",
            yanchor="top",
            y=-0.18,
            xanchor="center",
            x=0.5,
            font=dict(color=THEME["text"], size=10),
        ),
        hovermode="x unified",
    )
    figure.update_xaxes(
        gridcolor="rgba(255,255,255,0.10)",
        zeroline=False,
        tickfont=dict(color=THEME["text"]),
    )
    figure.update_yaxes(
        gridcolor="rgba(255,255,255,0.10)",
        zeroline=True,
        zerolinecolor="rgba(255,255,255,0.22)",
        tickfont=dict(color=THEME["text"]),
    )
    return figure


def _build_effect_contribution_chart(
    dataframe: pd.DataFrame,
    *,
    title: str = "Attribution contribution",
) -> go.Figure:
    totals = (
        dataframe[EFFECT_COLUMNS]
        .sum(numeric_only=True)
        .sort_values()
    )

    figure = go.Figure()

    if totals.empty:
        return _plotly_layout(
            figure,
            title=title,
        )

    colors = [
        THEME["positive"] if value >= 0 else THEME["negative"]
        for value in totals.values
    ]

    figure.add_trace(
        go.Bar(
            x=totals.values,
            y=totals.index,
            orientation="h",
            marker_color=colors,
            text=[_format_percent(value) for value in totals.values],
            textposition="outside",
            cliponaxis=False,
            hovertemplate=(
                "%{y}<br>Contribution: %{x:.3%}<extra></extra>"
            ),
        )
    )

    figure.update_xaxes(tickformat=".2%")
    figure.update_layout(showlegend=False)

    return _plotly_layout(
        figure,
        title=title,
        height=max(420, 240 + len(totals) * 18),
    )


def _build_waterfall_chart(
    dataframe: pd.DataFrame,
    *,
    title: str = "Attribution waterfall",
) -> go.Figure:
    totals = dataframe[EFFECT_COLUMNS].sum(numeric_only=True)
    totals = totals[totals.abs().gt(1e-12)]

    if totals.empty:
        return _plotly_layout(
            go.Figure(),
            title=title,
        )

    labels = ["Starting point", *totals.index.tolist(), "Total"]
    measures = ["absolute", *(["relative"] * len(totals)), "total"]
    values = [0.0, *totals.tolist(), float(totals.sum())]

    figure = go.Figure(
        go.Waterfall(
            x=labels,
            y=values,
            measure=measures,
            connector=dict(
                line=dict(
                    color="rgba(255,255,255,0.28)",
                    width=1,
                )
            ),
            increasing=dict(
                marker=dict(color=THEME["positive"])
            ),
            decreasing=dict(
                marker=dict(color=THEME["negative"])
            ),
            totals=dict(
                marker=dict(color=THEME["primary"])
            ),
            text=[_format_percent(value) for value in values],
            textposition="outside",
            hovertemplate=(
                "%{x}<br>Contribution: %{y:.3%}<extra></extra>"
            ),
        )
    )

    figure.update_xaxes(tickangle=-35)
    figure.update_yaxes(tickformat=".2%")

    return _plotly_layout(
        figure,
        title=title,
        height=470,
    )


def _build_time_series_chart(
    dataframe: pd.DataFrame,
    *,
    effect: str,
    title: str,
) -> go.Figure:
    frame = dataframe.copy()
    frame["Date"] = frame["end"].fillna(frame["start"])
    frame = frame.sort_values("Date")

    figure = go.Figure()

    for fund_name, fund_data in frame.groupby("fund_name", sort=False):
        series = (
            fund_data.groupby("Date", as_index=False)[effect]
            .sum()
            .sort_values("Date")
        )
        figure.add_trace(
            go.Scatter(
                x=series["Date"],
                y=series[effect],
                mode="lines+markers",
                name=fund_name,
                line=dict(width=2.3),
                hovertemplate=(
                    "%{x|%d/%m/%Y}<br>"
                    f"{html.escape(fund_name)}: "
                    "%{y:.3%}<extra></extra>"
                ),
            )
        )

    figure.update_yaxes(tickformat=".2%")

    return _plotly_layout(
        figure,
        title=title,
        height=430,
    )


def _build_heatmap(
    dataframe: pd.DataFrame,
    *,
    title: str,
) -> go.Figure:
    grouped = (
        dataframe.groupby("label", as_index=True)[EFFECT_COLUMNS]
        .sum(numeric_only=True)
        .reindex(columns=EFFECT_COLUMNS)
    )

    figure = go.Figure()

    if grouped.empty:
        return _plotly_layout(
            figure,
            title=title,
        )

    figure.add_trace(
        go.Heatmap(
            z=grouped.values * 100.0,
            x=grouped.columns,
            y=grouped.index,
            colorscale=[
                [0.0, "#8B2738"],
                [0.5, "#0B1220"],
                [1.0, "#238B68"],
            ],
            zmid=0,
            colorbar=dict(title="%"),
            hovertemplate=(
                "Label: %{y}<br>Effect: %{x}<br>"
                "Value: %{z:.2f}%<extra></extra>"
            ),
        )
    )

    figure.update_xaxes(tickangle=-35)

    return _plotly_layout(
        figure,
        title=title,
        height=max(390, 190 + len(grouped) * 26),
    )


# =============================================================================
# TABLES AND UI
# =============================================================================

def _apply_css() -> None:
    st.markdown(
        """
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {
  background:
    radial-gradient(circle at 12% 8%, rgba(0,160,227,0.17), transparent 21%),
    radial-gradient(circle at 82% 12%, rgba(57,178,182,0.10), transparent 22%),
    linear-gradient(180deg, #0B1220 0%, #111B2D 100%) !important;
  color: #F4FAFF !important;
}
[data-testid="stHeader"] { background: transparent !important; }
.block-container { max-width: 1600px; padding: 1rem 1.2rem 2rem; }
section[data-testid="stSidebar"], div[data-testid="stSidebar"] {
  width: 360px !important; min-width: 360px !important; max-width: 360px !important;
  background: linear-gradient(180deg, rgba(10,16,28,.96), rgba(8,12,22,.94)) !important;
  border-right: 1px solid rgba(0,160,227,.14);
}
section[data-testid="stSidebar"] *, section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p, section[data-testid="stSidebar"] span {
  color: rgba(244,250,255,.92) !important;
}
.atr-hero {
  width: min(100%, 1160px); margin: .15rem auto 1rem; padding: 1.35rem 1.45rem 1.15rem;
  text-align: center; border: 1px solid rgba(56,194,255,.30); border-radius: 26px;
  background: radial-gradient(circle at 16% 12%, rgba(0,160,227,.18), transparent 22%),
              linear-gradient(180deg, rgba(11,17,30,.90), rgba(7,13,25,.70));
  box-shadow: 0 24px 70px rgba(0,0,0,.42), inset 0 1px 0 rgba(255,255,255,.05);
}
.atr-title { color:#F4FAFF; font-size:clamp(2rem,5vw,4rem); font-weight:900; line-height:1; letter-spacing:-.05em; }
.atr-subtitle { margin-top:.45rem; color:rgba(244,250,255,.66); font-size:.92rem; }
.atr-kpis { display:grid; grid-template-columns:repeat(4,minmax(0,1fr)); gap:.75rem; margin:.4rem 0 1rem; }
.atr-kpi { padding:.9rem 1rem; border:1px solid rgba(56,194,255,.30); border-radius:15px; background:linear-gradient(180deg,rgba(22,31,48,.86),rgba(12,18,31,.82)); box-shadow:0 12px 28px rgba(0,0,0,.22); }
.atr-kpi-label { color:rgba(244,250,255,.60); font-size:.72rem; }
.atr-kpi-value { margin-top:.25rem; color:#F4FAFF; font-size:1.25rem; font-weight:900; }
.atr-card { margin:.75rem 0; padding:1rem; border:1px solid rgba(56,194,255,.24); border-radius:17px; background:linear-gradient(180deg,rgba(13,22,38,.88),rgba(8,14,26,.82)); box-shadow:0 16px 38px rgba(0,0,0,.24); }
.atr-card-title { color:#DDF7FF; font-size:.98rem; font-weight:900; }
.atr-card-subtitle { margin-top:.25rem; color:rgba(244,250,255,.58); font-size:.74rem; }
.atr-table { width:100%; border-collapse:collapse; color:#F4FAFF; font-size:.78rem; }
.atr-table th { padding:.65rem .55rem; background:rgba(0,79,159,.70); color:#FFFFFF; border-bottom:1px solid rgba(255,255,255,.14); text-align:left; white-space:nowrap; }
.atr-table td { padding:.58rem .55rem; border-bottom:1px solid rgba(255,255,255,.06); vertical-align:top; }
.atr-table tr:nth-child(even) td { background:rgba(255,255,255,.025); }
.atr-table tr:hover td { background:rgba(0,160,227,.09); }
.atr-positive { color:#33C481; font-weight:850; }
.atr-negative { color:#FF6B6B; font-weight:850; }
.atr-neutral { color:rgba(244,250,255,.76); font-weight:700; }
.atr-total td { background:rgba(0,160,227,.14) !important; font-weight:900; }
@media(max-width:800px) { .atr-kpis { grid-template-columns:repeat(2,minmax(0,1fr)); } }
</style>
""",
        unsafe_allow_html=True,
    )


def _render_table(
    dataframe: pd.DataFrame,
    *,
    title: str,
    subtitle: str = "",
    max_rows: int = 40,
) -> None:
    if dataframe is None or dataframe.empty:
        st.info("No data available.")
        return

    frame = dataframe.head(max_rows).copy()
    headers = "".join(
        f"<th>{html.escape(str(column))}</th>"
        for column in frame.columns
    )
    body_rows: list[str] = []

    for _, row in frame.iterrows():
        classes: list[str] = []
        if str(row.get("Label", "")).casefold() == "total":
            classes.append("atr-total")

        cells: list[str] = []
        for column in frame.columns:
            value = row.get(column)
            if column in EFFECT_COLUMNS or column == "Total":
                try:
                    number = float(value)
                    text = _format_percent(number)
                    css_class = (
                        "atr-positive"
                        if number > 0
                        else "atr-negative"
                        if number < 0
                        else "atr-neutral"
                    )
                    cells.append(
                        f"<td class='{css_class}'>{text}</td>"
                    )
                except (TypeError, ValueError):
                    cells.append("<td>—</td>")
            else:
                cells.append(
                    f"<td>{html.escape(str(value or '—'))}</td>"
                )

        body_rows.append(
            f"<tr class='{' '.join(classes)}'>{''.join(cells)}</tr>"
        )

    st.markdown(
        f"""
<div class="atr-card">
  <div class="atr-card-title">{html.escape(title)}</div>
  <div class="atr-card-subtitle">{html.escape(subtitle)}</div>
  <div style="overflow:auto;margin-top:.7rem;">
    <table class="atr-table">
      <thead><tr>{headers}</tr></thead>
      <tbody>{''.join(body_rows)}</tbody>
    </table>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _render_kpis(dataframe: pd.DataFrame) -> None:
    total = float(dataframe["Total"].sum())
    positive = float(
        dataframe[EFFECT_COLUMNS]
        .where(dataframe[EFFECT_COLUMNS] > 0)
        .sum()
        .sum()
    )
    negative = float(
        dataframe[EFFECT_COLUMNS]
        .where(dataframe[EFFECT_COLUMNS] < 0)
        .sum()
        .sum()
    )

    st.markdown(
        f"""
<div class="atr-kpis">
  <div class="atr-kpi"><div class="atr-kpi-label">Selected rows</div><div class="atr-kpi-value">{len(dataframe):,}</div></div>
  <div class="atr-kpi"><div class="atr-kpi-label">Net attribution</div><div class="atr-kpi-value">{_format_percent(total)}</div></div>
  <div class="atr-kpi"><div class="atr-kpi-label">Positive effects</div><div class="atr-kpi-value" style="color:#33C481">{_format_percent(positive)}</div></div>
  <div class="atr-kpi"><div class="atr-kpi-label">Negative effects</div><div class="atr-kpi-value" style="color:#FF6B6B">{_format_percent(negative)}</div></div>
</div>
""",
        unsafe_allow_html=True,
    )


# =============================================================================
# HTML ATTRIBUTION TABLE
# =============================================================================

def _attribution_period_bucket(row: pd.Series) -> str:
    start = pd.to_datetime(row.get("start"), errors="coerce")
    end = pd.to_datetime(row.get("end"), errors="coerce")

    if pd.isna(start) or pd.isna(end):
        return "Historique"

    days = max(0, (end.normalize() - start.normalize()).days)

    if start.month == end.month and start.year == end.year and days <= 35:
        return "MTD"

    if days <= 100:
        return "QTD"

    if start.month == 1 and start.day <= 2:
        return "YTD"

    return "Historique"


def _attribution_table_payload(dataframe: pd.DataFrame) -> dict[str, Any]:
    rows: list[dict[str, Any]] = []

    for _, row in dataframe.iterrows():
        effects = {
            column: float(row.get(column, 0) or 0)
            for column in EFFECT_COLUMNS
            if pd.notna(row.get(column))
        }

        rows.append(
            {
                "fund": str(row.get("fund", "")),
                "fund_name": str(row.get("fund_name", "")),
                "benchmark": str(row.get("benchmark", "")),
                "label": str(row.get("label", "")),
                "period": str(row.get("period", "")),
                "view": str(row.get("view", "")),
                "bucket": _attribution_period_bucket(row),
                "total": float(row.get("Total", 0) or 0),
                "effects": effects,
            }
        )

    return {
        "effects": EFFECT_COLUMNS,
        "rows": rows,
    }


def _build_attribution_html(dataframe: pd.DataFrame) -> str:
    payload = json.dumps(
        _attribution_table_payload(dataframe),
        ensure_ascii=False,
        default=str,
    ).replace("</", "<\\/")

    return f"""<!DOCTYPE html>
<html>
<head>
<meta charset="utf-8">
<style>
:root {{
  --bg:#f5f5f7; --card:#fff; --txt:#1d1d1f; --mut:#86868b;
  --line:rgba(0,0,0,.07); --line2:rgba(0,0,0,.14);
  --hover:rgba(0,0,0,.035); --open:rgba(0,113,227,.05);
  --grp:#eef0f5; --grp-h:#e6e9f0; --accent:#0071e3;
  --positive:#1a7f37; --negative:#b42318;
}}
@media (prefers-color-scheme: dark) {{
  :root {{
    --bg:#000; --card:#1c1c1e; --txt:#f5f5f7; --mut:#98989d;
    --line:rgba(255,255,255,.09); --line2:rgba(255,255,255,.2);
    --hover:rgba(255,255,255,.05); --open:rgba(10,132,255,.12);
    --grp:#2c2c31; --grp-h:#35353b; --accent:#0a84ff;
    --positive:#4cd964; --negative:#ff6961;
  }}
}}
* {{ box-sizing:border-box; }}
html,body {{ margin:0; padding:0; background:transparent; color:var(--txt); font:14px/1.4 -apple-system,BlinkMacSystemFont,"Segoe UI",system-ui,sans-serif; }}
.shell {{ overflow:hidden; border-radius:18px; background:var(--card); box-shadow:0 1px 2px rgba(0,0,0,.10),0 12px 32px rgba(0,0,0,.12); }}
.toolbar {{ display:flex; flex-wrap:wrap; align-items:center; gap:8px; padding:12px 14px; border-bottom:1px solid var(--line); background:var(--card); }}
.toolbar button,.toolbar input {{ height:32px; border:1px solid var(--line2); border-radius:9px; background:var(--card); color:var(--txt); padding:0 10px; font:inherit; cursor:pointer; }}
.toolbar button:hover {{ background:var(--hover); }}
.toolbar .grow {{ flex:1; }}
.toolbar input {{ min-width:210px; cursor:text; }}
.seg {{ display:flex; gap:2px; padding:2px; border-radius:10px; background:rgba(118,118,128,.16); }}
.seg button {{ border:0; background:transparent; color:var(--txt); opacity:.62; }}
.seg button.on {{ opacity:1; font-weight:700; background:var(--card); box-shadow:0 1px 3px rgba(0,0,0,.16); }}
.scroll {{ overflow:auto; max-height:760px; }}
table {{ width:100%; min-width:1320px; border-collapse:separate; border-spacing:0; table-layout:fixed; }}
th {{ position:sticky; top:0; z-index:4; padding:11px 6px; color:var(--mut); background:rgba(255,255,255,.82); backdrop-filter:blur(14px); border-bottom:1px solid var(--line); font-size:11px; text-transform:uppercase; letter-spacing:.04em; }}
@media (prefers-color-scheme: dark) {{ th {{ background:rgba(28,28,30,.88); }} }}
th:first-child {{ width:25%; text-align:left; padding-left:18px; }}
th:not(:first-child) {{ width:5.35%; }}
td {{ padding:7px 5px; text-align:center; border-bottom:1px solid var(--line); font-variant-numeric:tabular-nums; white-space:nowrap; font-size:12px; }}
td:first-child {{ text-align:left; padding-left:18px; white-space:normal; }}
tr.fund {{ cursor:pointer; }}
tr.fund:hover td {{ background:var(--hover); }}
tr.fund.open td {{ background:var(--open); }}
tr.group td {{ background:var(--grp); font-weight:700; border-bottom:1px solid var(--line2); }}
tr.group:hover td {{ background:var(--grp-h); }}
.detail {{ display:inline-block; width:16px; color:var(--mut); transition:transform .25s ease; }}
.open .detail {{ transform:rotate(90deg); color:var(--accent); }}
.fund-code {{ font-weight:800; margin-right:8px; }}
.fund-name {{ color:var(--mut); }}
.badge {{ display:inline-block; min-width:54px; padding:4px 5px; border-radius:7px; font-weight:650; }}
.positive {{ background:rgba(26,127,55,.16); color:var(--positive); }}
.negative {{ background:rgba(207,34,46,.16); color:var(--negative); }}
.neutral {{ color:var(--mut); }}
.total {{ border-left:1px solid var(--line2); font-weight:800; }}
.subrow td {{ background:var(--card); padding:10px 18px; color:var(--mut); }}
.subpanel {{ display:grid; grid-template-columns:repeat(3,minmax(0,1fr)); gap:10px; }}
.subitem {{ padding:9px 10px; border:1px solid var(--line); border-radius:9px; background:var(--hover); }}
.subitem b {{ display:block; color:var(--txt); font-size:11px; }}
.subitem span {{ display:block; margin-top:3px; color:var(--mut); font-size:11px; }}
.empty {{ padding:42px; text-align:center; color:var(--mut); }}
</style>
</head>
<body>
<div class="shell">
  <div class="toolbar">
    <div class="seg" id="periods"></div>
    <input id="search" type="search" placeholder="Funds, benchmark, label…">
    <span class="grow"></span>
    <button id="expand">Expand all</button>
    <button id="collapse">Collapse all</button>
  </div>
  <div class="scroll">
    <table id="attribution-table">
      <thead><tr id="head"></tr></thead>
      <tbody id="body"></tbody>
    </table>
  </div>
</div>
<script>
(function() {{
  const payload = {payload};
  const body = document.getElementById("body");
  const head = document.getElementById("head");
  const search = document.getElementById("search");
  const periods = ["MTD", "QTD", "YTD", "Historique"];
  let activePeriod = "Historique";
  let expanded = new Set();

  function tone(value) {{
    if (!Number.isFinite(value) || Math.abs(value) < 0.0000001) return "neutral";
    return value > 0 ? "positive" : "negative";
  }}

  function format(value) {{
    if (!Number.isFinite(value)) return "—";
    return (value >= 0 ? "+" : "") + (value * 100).toFixed(2) + "%";
  }}

  function filteredRows() {{
    const query = String(search.value || "").trim().toLowerCase();
    return payload.rows.filter(function(row) {{
      const periodOk = activePeriod === "Historique" || row.bucket === activePeriod;
      const queryOk = !query || [row.fund, row.fund_name, row.benchmark, row.label, row.period]
        .join(" ").toLowerCase().includes(query);
      return periodOk && queryOk;
    }});
  }}

  function renderHeader() {{
    head.innerHTML = "";
    const first = document.createElement("th");
    first.textContent = "Funds / attribution label";
    head.appendChild(first);
    payload.effects.forEach(function(effect) {{
      const th = document.createElement("th");
      th.textContent = effect;
      head.appendChild(th);
    }});
    const total = document.createElement("th");
    total.textContent = "Total";
    total.className = "total";
    head.appendChild(total);
  }}

  function render() {{
    renderHeader();
    body.innerHTML = "";
    const rows = filteredRows();
    if (!rows.length) {{
      const tr = document.createElement("tr");
      const td = document.createElement("td");
      td.colSpan = payload.effects.length + 2;
      td.className = "empty";
      td.textContent = "No attribution data matches the selected filters.";
      tr.appendChild(td);
      body.appendChild(tr);
      return;
    }}

    const grouped = new Map();
    rows.forEach(function(row) {{
      const key = row.fund || row.fund_name || "Unknown fund";
      if (!grouped.has(key)) grouped.set(key, []);
      grouped.get(key).push(row);
    }});

    grouped.forEach(function(groupRows, fundKey) {{
      const first = groupRows[0];
      const groupRow = document.createElement("tr");
      groupRow.className = "group";
      const groupCell = document.createElement("td");
      groupCell.colSpan = payload.effects.length + 2;
      groupCell.innerHTML = '<span class="detail">›</span>' +
        '<span class="fund-code">' + escapeHtml(first.fund || "—") + '</span>' +
        '<span class="fund-name">' + escapeHtml(first.fund_name || "") + '</span>';
      groupRow.appendChild(groupCell);
      body.appendChild(groupRow);

      groupRows.forEach(function(row, rowIndex) {{
        const key = fundKey + "::" + rowIndex + "::" + row.label;
        const tr = document.createElement("tr");
        tr.className = "fund" + (expanded.has(key) ? " open" : "");
        const labelCell = document.createElement("td");
        labelCell.innerHTML = '<span class="detail">›</span>' +
          escapeHtml(row.label || row.period || "Attribution");
        tr.appendChild(labelCell);
        payload.effects.forEach(function(effect) {{
          const td = document.createElement("td");
          const value = Number(row.effects[effect]);
          td.innerHTML = '<span class="badge ' + tone(value) + '">' + format(value) + '</span>';
          tr.appendChild(td);
        }});
        const total = document.createElement("td");
        total.className = "total";
        total.innerHTML = '<span class="badge ' + tone(row.total) + '">' + format(row.total) + '</span>';
        tr.appendChild(total);
        tr.addEventListener("click", function() {{
          if (expanded.has(key)) expanded.delete(key); else expanded.add(key);
          render();
        }});
        body.appendChild(tr);

        if (expanded.has(key)) {{
          const detail = document.createElement("tr");
          detail.className = "subrow";
          const cell = document.createElement("td");
          cell.colSpan = payload.effects.length + 2;
          cell.innerHTML = '<div class="subpanel">' +
            '<div class="subitem"><b>Period</b><span>' + escapeHtml(row.period) + '</span></div>' +
            '<div class="subitem"><b>Benchmark</b><span>' + escapeHtml(row.benchmark || "—") + '</span></div>' +
            '<div class="subitem"><b>View</b><span>' + escapeHtml(row.view || "—") + '</span></div>' +
            '</div>';
          detail.appendChild(cell);
          body.appendChild(detail);
        }}
      }});
    }});
  }}

  function escapeHtml(value) {{
    return String(value || "").replace(/[&<>'"]/g, function(char) {{
      return {{"&":"&amp;","<":"&lt;",">":"&gt;","'":"&#39;","\\\"":"&quot;"}}[char];
    }});
  }}

  periods.forEach(function(period) {{
    const button = document.createElement("button");
    button.textContent = period;
    button.className = period === activePeriod ? "on" : "";
    button.addEventListener("click", function() {{
      activePeriod = period;
      document.querySelectorAll("#periods button").forEach(function(item) {{
        item.classList.toggle("on", item === button);
      }});
      render();
    }});
    document.getElementById("periods").appendChild(button);
  }});

  search.addEventListener("input", render);
  document.getElementById("expand").addEventListener("click", function() {{
    filteredRows().forEach(function(row, index) {{
      expanded.add((row.fund || row.fund_name || "Unknown fund") + "::" + index + "::" + row.label);
    }});
    render();
  }});
  document.getElementById("collapse").addEventListener("click", function() {{
    expanded.clear();
    render();
  }});
  render();
}})();
</script>
</body>
</html>"""

# =============================================================================
# PUBLIC RENDERER
# =============================================================================

def render_attribution_tab() -> None:
    """
    Intègre le rapport HTML officiel comme source unique de données et de design.

    Le rapport est lu depuis un chemin relatif au project dir, puis chargé dans
    un iframe isolé afin de conserver son CSS, son JavaScript et ses contrôles
    sans conflit avec le DOM Streamlit principal.
    """
    _apply_css()

    st.markdown(
        """
<style>
html,
body,
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.stApp {
  background: #F5F5F7 !important;
}

section[data-testid="stSidebar"],
div[data-testid="stSidebar"] {
  display: none !important;
}

[data-testid="stHeader"],
[data-testid="stToolbar"],
#MainMenu,
footer {
  display: none !important;
}

html,
body,
[data-testid="stAppViewContainer"],
[data-testid="stMain"],
.stApp {
  width: 100% !important;
  min-width: 100% !important;
  height: 100% !important;
  min-height: 100vh !important;
  margin: 0 !important;
  padding: 0 !important;
}

.block-container {
  width: 100% !important;
  max-width: none !important;
  min-height: 100vh !important;
  margin: 0 !important;
  padding: 0 !important;
}

.st-key-attribution_back_home {
  position: fixed !important;
  top: 0.75rem !important;
  left: 0.75rem !important;
  z-index: 2147483646 !important;
  width: auto !important;
}

.st-key-attribution_back_home .stButton > button {
  width: auto !important;
  min-height: 36px !important;
  padding: 0.38rem 0.82rem !important;
  border: 1px solid rgba(0,113,227,0.28) !important;
  border-radius: 999px !important;
  background: rgba(255,255,255,0.90) !important;
  color: #1D1D1F !important;
  -webkit-text-fill-color: #1D1D1F !important;
  box-shadow: 0 4px 16px rgba(0,0,0,0.14) !important;
  font-size: 0.76rem !important;
  font-weight: 800 !important;
}

.st-key-attribution_back_home .stButton > button:hover {
  border-color: #0071E3 !important;
  background: #FFFFFF !important;
  color: #0071E3 !important;
  -webkit-text-fill-color: #0071E3 !important;
}

.attribution-report-frame {
  display: block;
  width: 100vw;
  height: 100vh;
  min-height: 100vh;
  border: 0;
  background: #F5F5F7;
}
</style>
""",
        unsafe_allow_html=True,
    )

    with st.container(key="attribution_back_home"):
        if st.button(
            "← Back to Home",
            key="attribution_back_home_button",
            use_container_width=False,
        ):
            st.session_state["_current_tab"] = "Home"
            st.session_state["_nav_transition"] = False
            try:
                st.query_params["tab"] = "Home"
            except Exception:
                try:
                    st.experimental_set_query_params(tab="Home")
                except Exception:
                    pass
            st.rerun()

    try:
        attribution_desk = str(
            st.query_params.get(
                "attribution_desk",
                "credit",
            )
        ).strip().casefold()
    except Exception:
        try:
            attribution_desk = str(
                st.experimental_get_query_params().get(
                    "attribution_desk",
                    ["credit"],
                )[0]
            ).strip().casefold()
        except Exception:
            attribution_desk = "credit"

    selected_desk = (
        "Euro AGG"
        if attribution_desk == "agg"
        else "Euro Crédit"
    )
    selected_attribution_file = (
        EURO_AGG_ATTRIBUTION_HTML_FILE
        if selected_desk == "Euro AGG"
        else ATTRIBUTION_HTML_FILE
    )

    if not selected_attribution_file.is_file():
        st.error("Official Attribution HTML report not found.")
        st.code(str(selected_attribution_file))
        st.info(
            "The path is project-relative and can be overridden with "
            "ATTRIBUTION_HTML_FILE or EURO_AGG_ATTRIBUTION_HTML_FILE."
        )
        return

    try:
        report_html = selected_attribution_file.read_text(
            encoding="utf-8-sig",
        )
    except UnicodeDecodeError:
        try:
            report_html = selected_attribution_file.read_text(
                encoding="cp1252",
            )
        except OSError as exc:
            st.error("Unable to read the Attribution HTML report.")
            st.exception(exc)
            return
    except OSError as exc:
        st.error("Unable to read the Attribution HTML report.")
        st.exception(exc)
        return

    if not report_html.strip():
        st.warning("The Attribution HTML report is empty.")
        return

    switch_label = (
        "Switch to Euro Crédit"
        if selected_desk == "Euro AGG"
        else "Switch to Euro AGG"
    )
    switch_desk = (
        "credit"
        if selected_desk == "Euro AGG"
        else "agg"
    )
    switch_file = (
        ATTRIBUTION_HTML_FILE.name
        if selected_desk == "Euro AGG"
        else EURO_AGG_ATTRIBUTION_HTML_FILE.name
    )
    # The official HTML report remains untouched. Navigation is rendered as a
    # native Streamlit widget outside the embedded report so its click event
    # is handled by Streamlit rather than by the report's JavaScript/CSS.
    def _switch_attribution_desk() -> None:
        st.query_params["tab"] = "Attribution"
        st.query_params["attribution_desk"] = switch_desk

    with st.container(key="attribution_desk_switch"):
        st.button(
            switch_label,
            key="attribution_desk_switch_button",
            use_container_width=False,
            on_click=_switch_attribution_desk,
        )

    # Render the official document directly in the Streamlit component.
    # Wrapping it in a second srcdoc iframe can prevent the report's own
    # scripts and styles from resolving correctly, which results in a blank
    # white page. The HTML report remains the only source of truth.
    st.markdown(
        """
<style>
.st-key-attribution_desk_switch {
  position: fixed !important;
  top: 0.75rem !important;
  right: 0.85rem !important;
  z-index: 2147483646 !important;
  width: auto !important;
  height: 36px !important;
  margin: 0 !important;
  padding: 0 !important;
  overflow: visible !important;
}
.st-key-attribution_desk_switch .stButton > button {
  width: auto !important;
  min-width: 178px !important;
  height: 36px !important;
  min-height: 36px !important;
  padding: 0 0.9rem !important;
  border: 1px solid #0071E3 !important;
  border-radius: 999px !important;
  background: #FFFFFF !important;
  color: #1D1D1F !important;
  -webkit-text-fill-color: #1D1D1F !important;
  font-size: 0.72rem !important;
  font-weight: 850 !important;
  box-shadow: 0 4px 16px rgba(0,0,0,0.18) !important;
}
.st-key-attribution_desk_switch .stButton > button:hover {
  border-color: #004F9F !important;
  background: #F4FAFF !important;
  color: #004F9F !important;
  -webkit-text-fill-color: #004F9F !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    st.markdown(
        """
<style>
/* Keep the official report completely untouched and make only its
   Streamlit iframe occupy the full viewport. */
[data-testid="stElementContainer"]:has(iframe) {
  position: fixed !important;
  inset: 0 !important;
  z-index: 1 !important;
  width: 100vw !important;
  height: 100vh !important;
  min-height: 100vh !important;
  margin: 0 !important;
  padding: 0 !important;
  overflow: auto !important;
  scrollbar-gutter: stable;
}
[data-testid="stElementContainer"]:has(iframe) > iframe,
[data-testid="stIFrame"] iframe {
  display: block !important;
  width: 100vw !important;
  height: 100vh !important;
  min-height: 100vh !important;
  margin: 0 !important;
  padding: 0 !important;
  border: 0 !important;
  overflow: auto !important;
}
.st-key-attribution_back_home,
.st-key-attribution_desk_switch {
  z-index: 2147483647 !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    components.html(
        report_html,
        height=1000,
        scrolling=True,
    )


if __name__ == "__main__":
    st.set_page_config(
        page_title="Performance Attribution",
        layout="wide",
    )
    render_attribution_tab()

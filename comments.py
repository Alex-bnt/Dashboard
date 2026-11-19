from __future__ import annotations

"""
comments.py

LLM commentary module for the Analysis tab, using Alto Studio chat API.

Expected environment variables
------------------------------
- STUDIO_AI_URL          default: https://studio.intramundi.com/studio/ai/api
- ALTO_STUDIO_TOKEN      required
- COMMENTS_ENABLED       default: 1
- COMMENTS_MAX_ITEMS     default: 10
- COMMENTS_MIN_ABS_DELTA default: 0
- MAX_COMMENTS_PER_SECTION default: 3
- MAX_SUMMARY_CHARS      default: 280
- MAX_COMMENT_CHARS      default: 180

Optional headers / tags
-----------------------
- STUDIO_WORKSPACE
- STUDIO_APP
- STUDIO_REQUEST_ID
"""

import json
import os
import re
import unicodedata
from dataclasses import dataclass
from typing import Any, Dict, Generator, Optional, Sequence

import numpy as np
import pandas as pd
import requests
import streamlit as st
import urllib3
from urllib3.exceptions import InsecureRequestWarning

urllib3.disable_warnings(InsecureRequestWarning)


# =============================================================================
# Config
# =============================================================================
COMMENTS_ENABLED = os.environ.get("COMMENTS_ENABLED", "1") == "1"
COMMENTS_MAX_ITEMS = int(os.environ.get("COMMENTS_MAX_ITEMS", "10"))
COMMENTS_MIN_ABS_DELTA = float(os.environ.get("COMMENTS_MIN_ABS_DELTA", "0"))

MAX_COMMENTS_PER_SECTION = int(os.environ.get("MAX_COMMENTS_PER_SECTION", "3"))
MAX_SUMMARY_CHARS = int(os.environ.get("MAX_SUMMARY_CHARS", "280"))
MAX_COMMENT_CHARS = int(os.environ.get("MAX_COMMENT_CHARS", "180"))

STUDIO_AI_URL = os.environ.get(
    "STUDIO_AI_URL",
    "https://studio.intramundi.com/studio/ai/api",
)
ALTO_STUDIO_TOKEN = os.environ.get("ALTO_STUDIO_TOKEN", "")
STUDIO_WORKSPACE = os.environ.get("STUDIO_WORKSPACE", "")
STUDIO_APP = os.environ.get("STUDIO_APP", "alpha-fixed-income-dashboard")
STUDIO_REQUEST_ID = os.environ.get("STUDIO_REQUEST_ID", "")


# =============================================================================
# Sheet aliases / priorities
# =============================================================================
SECTION_ORDER = [
    "Key Metrics",
    "EURUSD_DTS",
    "Countries",
    "SECTOR",
    "Maturity",
    "Rating",
    "GSSS Type",
    "GSSS Quality",
    "ICMA Projects Categories",
    "GSSS Impact",
]

SECTION_ALIASES: dict[str, list[str]] = {
    "Key Metrics": ["Key Metrics"],
    "EURUSD_DTS": ["EURUSD_DTS"],
    "Countries": ["Countries"],
    "SECTOR": ["SECTOR", "Sector", "Sectors"],
    "Maturity": ["Maturity"],
    "Rating": ["Rating", "rating"],
    "GSSS Type": ["GSSS Type"],
    "GSSS Quality": ["GSSS Quality", "GSSS Quality (rebased on GSSSB"],
    "ICMA Projects Categories": ["ICMA Projects Categories", "ICMA Projects Categories (Anal"],
    "GSSS Impact": ["GSSS Impact", "GSSS Impact (rebased on impact"],
}

SECTION_PURPOSE: dict[str, str] = {
    "Key Metrics": "Core portfolio metrics, risk, benchmark gap and sustainability indicators.",
    "EURUSD_DTS": "Currency breakdown by DTS / duration / weight.",
    "Countries": "Country allocation by DTS / duration / weight.",
    "SECTOR": "Sector allocation by DTS / duration / weight.",
    "Maturity": "Maturity bucket allocation by DTS / duration / weight.",
    "Rating": "Rating bucket allocation and migration.",
    "GSSS Type": "GSSS label composition and market value split.",
    "GSSS Quality": "Quality / alignment / verification metrics for the GSSS sleeve.",
    "ICMA Projects Categories": "Project allocation by ICMA category.",
    "GSSS Impact": "Impact metrics and availability indicators.",
}

KEY_METRIC_FOCUS = [
    "% Cash",
    "% GSS",
    "% HY",
    "% IG",
    "% USD (Fully Hedged)",
    "AuM (M.EUR)",
    "Duration Times Spread",
    "Duration",
    "Govies Spread",
    "incl. Additional Tier 1 / CoCo",
    "Modified Duration",
    "Nb instruments",
    "Nb issuers",
    "Rating",
    "Spread MD",
    "Subordinated Bonds",
    "Swap Spread",
    "Yield Adjusted",
    "Yield To Maturity",
]


# =============================================================================
# Generic helpers
# =============================================================================
def _is_blank(v: Any) -> bool:
    if v is None:
        return True
    if isinstance(v, float) and np.isnan(v):
        return True
    s = str(v).replace("\xa0", " ").strip()
    return s == "" or s.lower() in {"nan", "none", "na"}


def _normalize_text(text: Any) -> str:
    s = "" if text is None else str(text)
    s = s.replace("\xa0", " ")
    s = re.sub(r"\s+", " ", s).strip()
    return s


def _strip_accents(text: str) -> str:
    return "".join(
        ch for ch in unicodedata.normalize("NFKD", text)
        if not unicodedata.combining(ch)
    )


def _norm_key(text: Any) -> str:
    s = _strip_accents(_normalize_text(text)).lower()
    s = s.replace(" ", "")
    return s


def _to_float(x: Any) -> Optional[float]:
    if _is_blank(x):
        return None
    if isinstance(x, (int, float, np.integer, np.floating)):
        return float(x)
    s = _normalize_text(x)
    s = s.replace("\u00a0", "").replace(" ", "")
    if s.endswith("%"):
        s = s[:-1]
    s = s.replace("€", "").replace("$", "").replace("£", "")
    s = s.replace(",", ".")
    try:
        return float(s)
    except Exception:
        return None


_RATING_ORDER = [
    "AAA", "AA+", "AA", "AA-", "A+", "A", "A-", "BBB+", "BBB", "BBB-",
    "BB+", "BB", "BB-", "B+", "B", "B-", "CCC+", "CCC", "CCC-", "CC", "C", "D",
]
_RATING_TO_SCORE = {r: i for i, r in enumerate(reversed(_RATING_ORDER), start=1)}


def _rating_clean(x: Any) -> str:
    if _is_blank(x):
        return ""
    return _normalize_text(x).upper()


def _rating_to_score(x: Any) -> float:
    s = _rating_clean(x)
    if not s:
        return np.nan
    return float(_RATING_TO_SCORE.get(s, np.nan))


def _parse_unit(metric: str, raw_value: Any) -> str:
    s = _normalize_text(metric).lower()
    if "%" in s or (isinstance(raw_value, str) and "%" in raw_value):
        return "%"
    return ""


def _format_value_for_display(value: Any, unit: str = "") -> str:
    if value is None or (isinstance(value, float) and np.isnan(value)):
        return "—"
    try:
        x = float(value)
        if unit == "%":
            if abs(x) <= 1.0:
                return f"{x:.2%}"
            return f"{x:.2f}%"
        if abs(x - round(x)) < 1e-9:
            return f"{int(round(x))}"
        return f"{x:.2f}".rstrip("0").rstrip(".")
    except Exception:
        return _normalize_text(value)


def _metric_label_fr(sheet: str, metric: str, bucket: str = "") -> str:
    metric_n = _norm_key(metric)
    bucket_txt = _normalize_text(bucket)

    mapping = {
        "durationtimesspread": "Duration x Spread",
        "duration": "Duration",
        "modifiedduration": "Duration modifiée",
        "yieldtomaturity": "Yield to Maturity",
        "yieldadjusted": "Yield ajusté",
        "goviesspread": "Spread souverains",
        "swapspread": "Spread swap",
        "spreadmd": "Spread MD",
        "nbinstruments": "Nombre d'instruments",
        "nbissuers": "Nombre d'émetteurs",
        "aum(m.eur)": "Actifs sous gestion (M€)",
        "%cash": "Cash",
        "%hy": "High Yield",
        "%ig": "Investment Grade",
        "%gss": "GSS",
        "%usd(fullyhedged)": "USD fully hedged",
        "%listedasgreenbonds": "Obligations vertes listées",
        "%listedasgsss": "Obligations GSSS listées",
        "%listedassustainabilitybonds": "Obligations durables listées",
        "%listedassocialbonds": "Obligations sociales listées",
        "%gsss": "GSSS",
        "%slb": "SLB",
        "%greenbonds": "Obligations vertes",
        "rating": "Rating",
    }

    label = metric
    for k, v in mapping.items():
        if k in metric_n:
            label = v
            break

    if bucket_txt:
        return f"{bucket_txt} | {label}"
    return label


def _direction_from_delta(delta: Optional[float]) -> str:
    if delta is None or pd.isna(delta) or abs(float(delta)) < 1e-12:
        return "stable"
    return "up" if float(delta) > 0 else "down"


def _detect_date_col(df: pd.DataFrame) -> Optional[str]:
    if df is None or df.empty:
        return None
    for c in df.columns:
        if isinstance(c, str) and _norm_key(c) == "date":
            return str(c)
    for c in df.columns:
        if isinstance(c, str) and "date" in _norm_key(c):
            return str(c)
    return None


def _month_end_last_two(df: pd.DataFrame, date_col: str = "Date") -> pd.DataFrame:
    if df is None or df.empty or date_col not in df.columns:
        return pd.DataFrame()

    out = df.copy()
    out[date_col] = pd.to_datetime(out[date_col], errors="coerce", dayfirst=True)
    out = out.dropna(subset=[date_col]).sort_values(date_col).reset_index(drop=True)
    if out.empty:
        return out

    out["__period__"] = out[date_col].dt.to_period("M")
    idx = out.groupby("__period__", sort=True)[date_col].idxmax()
    out = out.loc[idx].sort_values(date_col).reset_index(drop=True)
    return out.tail(2).copy()


def _split_entity_metric(col: Any) -> tuple[str, str]:
    s = _normalize_text(col)
    if " | " not in s:
        return "", s
    left, right = s.split(" | ", 1)
    return left.strip(), right.strip()


def _sheet_lookup(book: Dict[str, pd.DataFrame], aliases: Sequence[str]) -> tuple[Optional[str], pd.DataFrame]:
    for alias in aliases:
        alias_norm = _norm_key(alias)
        for name, df in book.items():
            if name == "__path__" or not isinstance(df, pd.DataFrame) or df.empty:
                continue
            n = _norm_key(name)
            if n == alias_norm or n.startswith(alias_norm) or alias_norm.startswith(n):
                return str(name), df
        for name, df in book.items():
            if name == "__path__" or not isinstance(df, pd.DataFrame) or df.empty:
                continue
            if alias.lower() in str(name).lower():
                return str(name), df
    return None, pd.DataFrame()


def _selected_columns_by_focus(df: pd.DataFrame, focus_tokens: Sequence[str]) -> list[str]:
    if df is None or df.empty:
        return []

    focus = [_norm_key(tok) for tok in focus_tokens]
    cols: list[str] = []
    for c in df.columns:
        if str(c).strip().lower() == "date":
            continue
        _, metric = _split_entity_metric(c)
        metric_n = _norm_key(metric)
        if any(tok in metric_n for tok in focus):
            cols.append(str(c))
    return cols


def _extract_json_object(text: str) -> dict[str, Any]:
    if not text:
        return {}
    txt = text.strip()

    if txt.startswith("```"):
        txt = re.sub(r"^```(?:json)?\s*", "", txt, flags=re.IGNORECASE)
        txt = re.sub(r"\s*```$", "", txt)

    try:
        return json.loads(txt)
    except Exception:
        pass

    first = txt.find("{")
    last = txt.rfind("}")
    if first != -1 and last != -1 and last > first:
        candidate = txt[first:last + 1]
        try:
            return json.loads(candidate)
        except Exception:
            return {}

    return {}


# =============================================================================
# Alto Studio client
# =============================================================================
class StudioClient:
    """Thin client for Alto Studio chat API with streaming responses."""

    def __init__(
        self,
        base_url: Optional[str] = None,
        token: Optional[str] = None,
        conversation_id: Optional[str] = None,
        session: Optional[requests.Session] = None,
    ) -> None:
        self.base_url = base_url or os.getenv("STUDIO_AI_URL", STUDIO_AI_URL)
        self.token = token or os.getenv("ALTO_STUDIO_TOKEN", ALTO_STUDIO_TOKEN)

        if not self.token:
            raise ValueError("Missing ALTO_STUDIO_TOKEN environment variable.")

        self.session = session or requests.Session()
        self.session.verify = False
        self.session.headers.update(
            {
                "Authorization": f"Bearer {self.token}",
                "Accept": "application/json",
            }
        )

        if STUDIO_WORKSPACE:
            self.session.headers["X-Studio-Workspace"] = STUDIO_WORKSPACE
        if STUDIO_APP:
            self.session.headers["X-Studio-App"] = STUDIO_APP
        if STUDIO_REQUEST_ID:
            self.session.headers["X-Studio-Request-Id"] = STUDIO_REQUEST_ID

        self.model = self._fetch_default_model()
        self.model_id = self._get_model_id(self.model)
        self.conversation_id = conversation_id or self.start_conversation()

    def _get_model_id(self, model_payload: Any) -> int:
        if isinstance(model_payload, dict):
            for key in ("id", "chat_model_id", "model_id"):
                if key in model_payload and model_payload[key] is not None:
                    try:
                        return int(model_payload[key])
                    except Exception:
                        pass
        return 42

    def _fetch_default_model(self) -> dict:
        resp = self.session.get(f"{self.base_url}/conversation/models/default/")
        resp.raise_for_status()
        return resp.json()

    def start_conversation(self, name: str = "Dashboard comments", temperature: float = 0) -> str:
        resp = self.session.post(
            f"{self.base_url}/conversation/conversations/",
            json={
                "name": name,
                "chat_model_id": self.model_id,
                "config": {"temperature": temperature},
            },
        )
        resp.raise_for_status()
        data = resp.json()
        return str(data["id"])

    def stream_chat(self, message: str, temperature: float = 0, **config) -> Generator[str, None, None]:
        payload = {
            "message": message,
            "config": {"model": self.model_id, "temperature": temperature, **config},
        }

        with self.session.post(
            f"{self.base_url}/conversation/conversations/{self.conversation_id}/sse/",
            json=payload,
            stream=True,
        ) as stream:
            stream.raise_for_status()
            for line in stream.iter_lines():
                if not line or not line.startswith(b"data: "):
                    continue
                chunk = line.removeprefix(b"data: ").decode("utf-8")
                if chunk == "[DONE]":
                    break
                data = json.loads(chunk)
                yield data.get("data", "")

    def chat(self, message: str, temperature: float = 0, **config) -> str:
        return "".join(self.stream_chat(message, temperature=temperature, **config))


# =============================================================================
# Item model
# =============================================================================
@dataclass
class CommentItem:
    sheet: str
    name: str
    bucket: str
    metric: str
    role: str
    current: Any
    previous: Any
    delta: Optional[float]
    unit: str = ""
    style: str = "neutral"
    importance: float = 0.0
    note: str = ""

    def to_dict(self) -> Dict[str, Any]:
        return {
            "sheet": self.sheet,
            "name": self.name,
            "bucket": self.bucket,
            "metric": self.metric,
            "role": self.role,
            "current": self.current,
            "previous": self.previous,
            "delta": self.delta,
            "unit": self.unit,
            "style": self.style,
            "importance": self.importance,
            "note": self.note,
        }


# =============================================================================
# Heuristics
# =============================================================================
def _infer_style(sheet: str, metric: str, bucket: str = "") -> str:
    m = _norm_key(metric)
    s = _norm_key(sheet)
    b = _norm_key(bucket)

    if "rating" in m or s == _norm_key("Rating"):
        return "rating"
    if any(k in m for k in ["dts", "duration", "md", "spread", "volatil", "drawdown", "te"]):
        return "risk"
    if any(k in m for k in ["wght", "weight", "%"]):
        return "exposure"
    if any(k in s for k in ["gsss", "icma", "impact"]):
        return "sustainability"
    if any(k in b for k in ["cash", "mm"]):
        return "neutral"
    return "neutral"


def _importance_score(item: CommentItem) -> float:
    if item.delta is None or pd.isna(item.delta):
        base = 0.0
    else:
        base = abs(float(item.delta))

    if item.style == "rating":
        base *= 2.2
    elif item.style == "risk":
        base *= 1.4
    elif item.style == "sustainability":
        base *= 1.25
    elif item.style == "exposure":
        base *= 1.1

    if item.role.upper() == "PTF":
        base *= 1.05
    return base


# =============================================================================
# Extractors
# =============================================================================
def _extract_generic_wide_sheet(sheet_name: str, df: pd.DataFrame, *, max_items: int = COMMENTS_MAX_ITEMS) -> list[CommentItem]:
    if df is None or df.empty:
        return []

    date_col = _detect_date_col(df) or "Date"
    if date_col not in df.columns:
        return []

    snapshot = _month_end_last_two(df.copy(), date_col)
    if snapshot is None or snapshot.empty or len(snapshot) < 2:
        return []

    if date_col != "Date" and "Date" not in snapshot.columns:
        snapshot = snapshot.rename(columns={date_col: "Date"})

    prev = snapshot.iloc[-2]
    cur = snapshot.iloc[-1]

    items: list[CommentItem] = []
    for col in snapshot.columns:
        if str(col).strip().lower() in {"date", "__period__"}:
            continue

        bucket, metric = _split_entity_metric(col)
        role = "PTF"
        if "(REF)" in metric.upper():
            role = "REF"
        elif "(PTF-REF)" in metric.upper() or "PTF-REF" in metric.upper():
            role = "PTF-REF"

        cur_raw = cur.get(col)
        prev_raw = prev.get(col)
        cur_num = _to_float(cur_raw)
        prev_num = _to_float(prev_raw)

        if "rating" in _norm_key(metric):
            if _is_blank(cur_raw) and _is_blank(prev_raw):
                continue
            delta = None
            if not _is_blank(cur_raw) and not _is_blank(prev_raw):
                delta = _rating_to_score(cur_raw) - _rating_to_score(prev_raw)
            item = CommentItem(
                sheet=sheet_name,
                name=f"{bucket} | {metric}" if bucket else metric,
                bucket=bucket,
                metric=metric,
                role=role,
                current=_rating_clean(cur_raw),
                previous=_rating_clean(prev_raw),
                delta=delta,
                unit="",
                style="rating",
                note="Rating scale: AAA > ... > D",
            )
            item.importance = _importance_score(item)
            items.append(item)
            continue

        if cur_num is None and prev_num is None:
            continue

        delta = None
        if cur_num is not None and prev_num is not None:
            delta = cur_num - prev_num
            if COMMENTS_MIN_ABS_DELTA > 0 and abs(delta) < COMMENTS_MIN_ABS_DELTA:
                continue
            if abs(delta) < 1e-12:
                continue

        unit = _parse_unit(metric, cur_raw if cur_raw is not None else prev_raw)
        style = _infer_style(sheet_name, metric, bucket)
        item = CommentItem(
            sheet=sheet_name,
            name=f"{bucket} | {metric}" if bucket else metric,
            bucket=bucket,
            metric=metric,
            role=role,
            current=cur_num if cur_num is not None else cur_raw,
            previous=prev_num if prev_num is not None else prev_raw,
            delta=delta,
            unit=unit,
            style=style,
        )
        item.importance = _importance_score(item)
        items.append(item)

    return sorted(items, key=lambda x: x.importance, reverse=True)[:max_items]


def _extract_key_metrics(sheet_name: str, df: pd.DataFrame) -> list[CommentItem]:
    if df is None or df.empty:
        return []

    cols = _selected_columns_by_focus(df, KEY_METRIC_FOCUS)
    if not cols:
        cols = [c for c in df.columns if _norm_key(c) != "date"]

    date_col = _detect_date_col(df) or "Date"
    if date_col not in df.columns:
        return []

    snapshot = _month_end_last_two(df[[c for c in [date_col] + cols if c in df.columns]].copy(), date_col)
    if snapshot is None or snapshot.empty or len(snapshot) < 2:
        return []

    if date_col != "Date" and "Date" not in snapshot.columns:
        snapshot = snapshot.rename(columns={date_col: "Date"})

    prev = snapshot.iloc[-2]
    cur = snapshot.iloc[-1]
    items: list[CommentItem] = []

    for col in cols:
        if col not in snapshot.columns:
            continue
        bucket, metric = _split_entity_metric(col)
        role = "PTF"
        metric_upper = metric.upper()

        if "RATING" in metric_upper:
            cur_raw = cur.get(col)
            prev_raw = prev.get(col)
            if _is_blank(cur_raw) and _is_blank(prev_raw):
                continue
            delta = None
            if not _is_blank(cur_raw) and not _is_blank(prev_raw):
                delta = _rating_to_score(cur_raw) - _rating_to_score(prev_raw)
            item = CommentItem(
                sheet=sheet_name,
                name=metric,
                bucket=bucket,
                metric=metric,
                role=role,
                current=_rating_clean(cur_raw),
                previous=_rating_clean(prev_raw),
                delta=delta,
                unit="",
                style="rating",
                note="Rating scale: AAA > ... > D",
            )
            item.importance = _importance_score(item)
            items.append(item)
            continue

        cur_num = _to_float(cur.get(col))
        prev_num = _to_float(prev.get(col))

        if cur_num is None and prev_num is None:
            continue

        delta = None
        if cur_num is not None and prev_num is not None:
            delta = cur_num - prev_num
            if abs(delta) < 1e-12:
                continue

        style = _infer_style(sheet_name, metric, bucket)
        unit = _parse_unit(metric, cur.get(col) if col in cur else None)

        item = CommentItem(
            sheet=sheet_name,
            name=metric,
            bucket=bucket,
            metric=metric,
            role=role,
            current=cur_num if cur_num is not None else cur.get(col),
            previous=prev_num if prev_num is not None else prev.get(col),
            delta=delta,
            unit=unit,
            style=style,
        )
        item.importance = _importance_score(item)
        items.append(item)

    return sorted(items, key=lambda x: x.importance, reverse=True)[:18]


def _extract_gsss_type(sheet_name: str, df: pd.DataFrame) -> list[CommentItem]:
    return _extract_generic_wide_sheet(sheet_name, df, max_items=12)


def _extract_gsss_quality(sheet_name: str, df: pd.DataFrame) -> list[CommentItem]:
    return _extract_generic_wide_sheet(sheet_name, df, max_items=12)


def _extract_icma(sheet_name: str, df: pd.DataFrame) -> list[CommentItem]:
    return _extract_generic_wide_sheet(sheet_name, df, max_items=12)


def _extract_impact(sheet_name: str, df: pd.DataFrame) -> list[CommentItem]:
    return _extract_generic_wide_sheet(sheet_name, df, max_items=12)


# =============================================================================
# Orchestrator
# =============================================================================
def extract_comment_sections(book: Dict[str, pd.DataFrame], fund_name: str = "Fund") -> list[Dict[str, Any]]:
    sections: list[Dict[str, Any]] = []

    for section_name in SECTION_ORDER:
        aliases = SECTION_ALIASES.get(section_name, [section_name])
        sheet_name, df = _sheet_lookup(book, aliases)
        if df is None or df.empty:
            continue

        try:
            if section_name == "Key Metrics":
                items = _extract_key_metrics(sheet_name or section_name, df)
            elif section_name in {"EURUSD_DTS", "Countries", "SECTOR", "Maturity", "Rating"}:
                items = _extract_generic_wide_sheet(sheet_name or section_name, df, max_items=COMMENTS_MAX_ITEMS)
            elif section_name == "GSSS Type":
                items = _extract_gsss_type(sheet_name or section_name, df)
            elif section_name == "GSSS Quality":
                items = _extract_gsss_quality(sheet_name or section_name, df)
            elif section_name == "ICMA Projects Categories":
                items = _extract_icma(sheet_name or section_name, df)
            elif section_name == "GSSS Impact":
                items = _extract_impact(sheet_name or section_name, df)
            else:
                items = _extract_generic_wide_sheet(sheet_name or section_name, df, max_items=COMMENTS_MAX_ITEMS)
        except Exception:
            items = []

        if not items:
            continue

        tmp = df.copy()
        date_col = _detect_date_col(tmp)
        if date_col is not None:
            tmp[date_col] = pd.to_datetime(tmp[date_col], errors="coerce", dayfirst=True)
            dates = tmp[date_col].dropna()
            snapshot_date = dates.max() if not dates.empty else None
        else:
            snapshot_date = None

        sections.append(
            {
                "section": section_name,
                "sheet_name": sheet_name or section_name,
                "purpose": SECTION_PURPOSE.get(section_name, ""),
                "fund_name": fund_name,
                "snapshot_date": snapshot_date.isoformat() if snapshot_date is not None and pd.notna(snapshot_date) else None,
                "items": [x.to_dict() for x in items],
            }
        )

    return sections


# =============================================================================
# Prompt / chat
# =============================================================================
def _build_section_prompt(section: Dict[str, Any]) -> str:
    lines = []
    for it in section.get("items", [])[:30]:
        sheet = str(it.get("sheet", ""))
        bucket = str(it.get("bucket", ""))
        metric = str(it.get("metric", ""))
        role = str(it.get("role", "PTF"))
        cur = _format_value_for_display(it.get("current"), str(it.get("unit", "")))
        prev = _format_value_for_display(it.get("previous"), str(it.get("unit", "")))
        delta = it.get("delta")
        delta_txt = "—" if delta is None or pd.isna(delta) else f"{float(delta):+.2f}"
        label = _metric_label_fr(sheet, metric, bucket)
        lines.append(f"- {label} [{role}] current={cur} previous={prev} delta={delta_txt}")

    data_block = "\n".join(lines)

    return f"""
Tu es un analyste senior en reporting fixed income / asset management.

Tu dois produire un commentaire de dashboard très lisible.

Contexte:
- Fund: {section.get('fund_name', '')}
- Section: {section.get('section', '')}
- Sheet source: {section.get('sheet_name', '')}
- Purpose: {section.get('purpose', '')}
- Snapshot date: {section.get('snapshot_date', '')}

Règles STRICTES:
- écrire en français
- style court, métier, concret
- une phrase de synthèse max 2 phrases
- 2 à 4 commentaires maximum
- chaque commentaire doit citer au moins un indicateur et une valeur si possible
- ne pas faire de sous-commentaires séparés par PTF / REF / PTF-REF
- intégrer les comparaisons directement dans la phrase
- ne pas inventer de chiffres
- si rien de matériel, retourner:
  {{
    "section_summary": "Rien de matériel à signaler sur cette section.",
    "comments": []
  }}

Le commentaire doit être compréhensible sans le tableau.
Utilise les termes métier quand possible.

Format de sortie:
{{
  "section_summary": "...",
  "comments": [
    {{"name": "...", "comment": "..."}},
    ...
  ]
}}

Données lisibles:
{data_block}
""".strip()


def _studio_generate(prompt: str) -> str:
    client = StudioClient()
    return client.chat(prompt, temperature=0.25)


@st.cache_data(show_spinner=False)
def _llm_generate_section_comment(section_json: str) -> Dict[str, Any]:
    section = json.loads(section_json)
    content = _studio_generate(_build_section_prompt(section))
    result = _extract_json_object(content)

    summary = str(result.get("section_summary", "")).strip()
    if len(summary) > MAX_SUMMARY_CHARS:
        summary = summary[:MAX_SUMMARY_CHARS].rsplit(" ", 1)[0] + "..."
    if not summary:
        summary = "Rien de matériel à signaler sur cette section."

    comments_out = []
    for item in result.get("comments", [])[:MAX_COMMENTS_PER_SECTION]:
        name = str(item.get("name", "")).strip()
        comment = str(item.get("comment", "")).strip()
        if not comment:
            continue
        if len(comment) > MAX_COMMENT_CHARS:
            comment = comment[:MAX_COMMENT_CHARS].rsplit(" ", 1)[0] + "..."
        comments_out.append({"name": name or "Comment", "comment": comment})

    return {
        "section_summary": summary,
        "comments": comments_out,
    }


# =============================================================================
# Streamlit rendering
# =============================================================================
def _render_card(title: str, body: str) -> None:
    st.markdown(
        f"""
<div class="analysis-comment-card">
  <strong>{title}</strong><br><br>
  {body}
</div>
""",
        unsafe_allow_html=True,
    )


def render_llm_comments_section(book: Dict[str, pd.DataFrame], fund_name: str = "Fund") -> None:
    st.markdown("<div class='section-title'>Comments</div>", unsafe_allow_html=True)

    if not COMMENTS_ENABLED:
        st.info("LLM comments are disabled. Set COMMENTS_ENABLED=1 to enable them.")
        return

    if not ALTO_STUDIO_TOKEN:
        st.error("Missing ALTO_STUDIO_TOKEN environment variable.")
        return

    sections = extract_comment_sections(book, fund_name=fund_name)
    if not sections:
        st.info("No usable sections found to generate comments.")
        return

    st.caption(
        "Commentary is generated from the latest two month-end observations for each sheet."
    )

    all_items_count = sum(len(s.get("items", [])) for s in sections)
    st.caption(f"Sections detected: {len(sections)} • indicators extracted: {all_items_count}")

    for section in sections:
        with st.expander(f"{section['section']} — {section.get('sheet_name', '')}", expanded=False):
            st.caption(
                f"Purpose: {section.get('purpose', '')}"
                + (f" • Snapshot: {section.get('snapshot_date', '')}" if section.get("snapshot_date") else "")
            )

            with st.expander("Show extracted indicators", expanded=False):
                st.dataframe(pd.DataFrame(section.get("items", [])), use_container_width=True, hide_index=True)

            with st.spinner(f"Generating comments for {section['section']}..."):
                try:
                    result = _llm_generate_section_comment(json.dumps(section, ensure_ascii=False))
                except Exception as e:
                    st.error(f"Unable to generate comments for {section['section']}.")
                    st.exception(e)
                    continue

            summary = str(result.get("section_summary", "")).strip()
            comments = result.get("comments", [])

            if summary:
                _render_card("Section summary", summary)

            if not comments:
                st.info("No comments returned by the LLM for this section.")
                continue

            for item in comments:
                name = str(item.get("name", "")).strip()
                comment = str(item.get("comment", "")).strip()
                if not name and not comment:
                    continue
                _render_card(name or "Comment", comment or "—")

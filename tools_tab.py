from __future__ import annotations

import base64
import html
import json
import os
import re
import shutil
import tempfile
import threading
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import pandas as pd
import streamlit as st
import streamlit.components.v1 as components
from pptx import Presentation
from pptx.enum.text import MSO_AUTO_SIZE
from pptx.oxml.ns import qn
from lxml.etree import Element as OxmlElement

from ai_assistant_tab import (
    AI_DEFAULT_REASONING_EFFORT,
    AltoStudioClient,
    _build_run_payload,
    _preferred_model_id,
    get_local_alto_token,
)

try:
    import pythoncom
    import win32com.client
    import win32con
    import win32gui
except ImportError:
    pythoncom = None
    win32com = None
    win32con = None
    win32gui = None


FOOTER_TEXT_DEFAULT = "Marketing Communication – For Professional Clients only."
FOOTER_OUTPUT_SUFFIX = "_HARMONIZED"
FOOTER_PREFIX = "AMUNDI_HARMONIZED_FOOTER_"
FOOTER_FONT_NAME = "Arial"
FOOTER_FONT_SIZE = 7.0
FOOTER_COLOR = (0, 55, 100)
SKIP_COVER = True

PPT_LOGO_PATH = Path(
    os.environ.get(
        "TOOLS_PPT_LOGO_PATH",
        r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\logo\\PPT.png",
    )
)

MSO_FALSE = 0
MSO_AUTOSHAPE = 1
MSO_GROUP = 6
MSO_LINE = 9
MSO_PICTURE = 13
MSO_LINKED_PICTURE = 11
MSO_PLACEHOLDER = 14
MSO_TEXT_ORIENTATION_HORIZONTAL = 1
MSO_ANCHOR_MIDDLE = 3
PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2
PP_PLACEHOLDER_SLIDE_NUMBER = 13
PP_PLACEHOLDER_FOOTER = 15
PP_PLACEHOLDER_DATE = 16


def clean_pasted_path(raw_path: str) -> str:
    cleaned = str(raw_path or "").strip().replace("\r", "").replace("\n", "")
    if cleaned.startswith("&"):
        cleaned = cleaned[1:].strip()
    cleaned = cleaned.strip()
    if len(cleaned) >= 2 and cleaned[0] == cleaned[-1] and cleaned[0] in {"\"", "'", "“", "”", "‘", "’"}:
        cleaned = cleaned[1:-1].strip()
    return os.path.expanduser(os.path.expandvars(cleaned))


def build_output_path(input_file: Path) -> Path:
    suffix = f"{input_file.stem}_V2" if input_file.stem.upper().endswith(FOOTER_OUTPUT_SUFFIX) else f"{input_file.stem}{FOOTER_OUTPUT_SUFFIX}"
    return input_file.with_name(f"{suffix}{input_file.suffix}")


def _footer_inches(value: float) -> float:
    return value * 72.0


def _footer_rgb(red: int, green: int, blue: int) -> int:
    return red + green * 256 + blue * 65536


def _footer_text(shape: Any) -> str:
    try:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            return str(shape.TextFrame.TextRange.Text or "").replace("\r", " ").replace("\n", " ").strip()
    except Exception:
        pass
    return ""


def _footer_is_picture(shape: Any) -> bool:
    try:
        return int(shape.Type) in {MSO_PICTURE, MSO_LINKED_PICTURE}
    except Exception:
        return False


def _footer_is_generated(shape: Any) -> bool:
    try:
        return str(shape.Name).startswith(FOOTER_PREFIX)
    except Exception:
        return False


def _footer_placeholder_type(shape: Any) -> int | None:
    try:
        if shape.Type == MSO_PLACEHOLDER:
            return int(shape.PlaceholderFormat.Type)
    except Exception:
        pass
    return None


def _footer_should_delete(shape: Any, footer_zone_top: float) -> bool:
    if _footer_is_generated(shape):
        return True
    if _footer_is_picture(shape):
        return False
    if _footer_placeholder_type(shape) in {PP_PLACEHOLDER_SLIDE_NUMBER, PP_PLACEHOLDER_FOOTER, PP_PLACEHOLDER_DATE}:
        return True
    try:
        top = float(shape.Top)
        width = float(shape.Width)
        height = float(shape.Height)
        shape_type = int(shape.Type)
    except Exception:
        return False
    if top < footer_zone_top:
        return False
    text = _footer_text(shape)
    if text and (re.search(r"MARKETING COMMUNICATION|PROFESSIONAL CLIENT|PROFESSIONAL INVESTOR|COMMUNICATION MARKETING", text, re.I) or re.fullmatch(r"[|0-9\\s–—-]{1,8}", text)):
        return True
    return shape_type == MSO_LINE or height <= _footer_inches(0.10) or width <= _footer_inches(0.10)


def _footer_clean_shapes(shapes: Any, footer_zone_top: float) -> None:
    for index in range(shapes.Count, 0, -1):
        shape = shapes(index)
        if _footer_should_delete(shape, footer_zone_top):
            try:
                shape.Delete()
            except Exception:
                pass


def _footer_disable_headers(owner: Any) -> None:
    try:
        owner.HeadersFooters.Footer.Visible = MSO_FALSE
    except Exception:
        pass
    try:
        owner.HeadersFooters.DateAndTime.Visible = MSO_FALSE
    except Exception:
        pass
    try:
        owner.HeadersFooters.SlideNumber.Visible = MSO_FALSE
    except Exception:
        pass


def _footer_add_text_box(slide: Any, name: str, text: str, left: float, top: float, width: float, height: float, alignment: int) -> None:
    shape = slide.Shapes.AddTextbox(MSO_TEXT_ORIENTATION_HORIZONTAL, left, top, width, height)
    shape.Name = f"{FOOTER_PREFIX}{name}"
    shape.Fill.Visible = MSO_FALSE
    shape.Line.Visible = MSO_FALSE
    frame = shape.TextFrame
    frame.MarginLeft = frame.MarginRight = frame.MarginTop = frame.MarginBottom = 0
    frame.VerticalAnchor = MSO_ANCHOR_MIDDLE
    try:
        frame.WordWrap = MSO_FALSE
    except Exception:
        pass
    text_range = frame.TextRange
    text_range.Text = text
    text_range.Font.Name = FOOTER_FONT_NAME
    text_range.Font.Size = FOOTER_FONT_SIZE
    text_range.Font.Bold = MSO_FALSE
    text_range.Font.Italic = MSO_FALSE
    text_range.Font.Color.RGB = _footer_rgb(*FOOTER_COLOR)
    try:
        text_range.ParagraphFormat.Bullet.Visible = MSO_FALSE
    except Exception:
        pass
    text_range.ParagraphFormat.Alignment = alignment


def harmonize_presentation(input_file: Path, output_file: Path, footer_text: str = FOOTER_TEXT_DEFAULT) -> None:
    if pythoncom is None or win32com is None:
        raise RuntimeError("PowerPoint harmonization requires pywin32 on Windows.")
    if not input_file.is_file() or input_file.suffix.casefold() not in {".pptx", ".pptm"}:
        raise ValueError("The selected file must be an existing .pptx or .pptm presentation.")
    shutil.copy2(input_file, output_file)
    powerpoint = None
    presentation = None
    try:
        pythoncom.CoInitialize()
        try:
            powerpoint = win32com.client.DispatchEx(
                "PowerPoint.Application",
                clsctx=pythoncom.CLSCTX_LOCAL_SERVER,
            )
        except AttributeError as exc:
            if "CLSIDToPackageMap" not in str(exc):
                raise

            import win32com.client.gencache as gencache

            generated_path = Path(
                gencache.GetGeneratePath()
            )

            if generated_path.exists():
                shutil.rmtree(
                    generated_path,
                    ignore_errors=True,
                )

            gencache.is_readonly = False
            gencache.Rebuild()

            powerpoint = win32com.client.DispatchEx(
                "PowerPoint.Application",
                clsctx=pythoncom.CLSCTX_LOCAL_SERVER,
            )
        try:
            powerpoint.Visible = False
        except Exception:
            # Certaines installations PowerPoint interdisent de masquer
            # l'application lorsqu'elle est lancée par l'utilisateur.
            pass
        powerpoint.DisplayAlerts = 0
        presentation = powerpoint.Presentations.Open(str(output_file), False, False, False)
        slide_width = float(presentation.PageSetup.SlideWidth)
        slide_height = float(presentation.PageSetup.SlideHeight)
        footer_zone_top = slide_height - _footer_inches(0.62)
        _footer_disable_headers(presentation)
        for design_index in range(1, presentation.Designs.Count + 1):
            design = presentation.Designs(design_index)
            master = design.SlideMaster
            _footer_disable_headers(master)
            _footer_clean_shapes(master.Shapes, footer_zone_top)
            for layout_index in range(1, master.CustomLayouts.Count + 1):
                layout = master.CustomLayouts(layout_index)
                _footer_disable_headers(layout)
                _footer_clean_shapes(layout.Shapes, footer_zone_top)
        for slide_number in range(1, presentation.Slides.Count + 1):
            if SKIP_COVER and slide_number == 1:
                continue
            slide = presentation.Slides(slide_number)
            _footer_disable_headers(slide)
            _footer_clean_shapes(slide.Shapes, footer_zone_top)
            text_height = _footer_inches(0.18)
            text_top = slide_height - _footer_inches(0.25) - text_height
            displayed_number = slide_number
            _footer_add_text_box(slide, "PAGE_NUMBER", str(displayed_number), _footer_inches(0.35), text_top, _footer_inches(0.22), text_height, PP_ALIGN_LEFT)
            _footer_add_text_box(slide, "PIPE_SEPARATOR", "|", _footer_inches(0.61), text_top, _footer_inches(0.10), text_height, PP_ALIGN_CENTER)
            footer_left = _footer_inches(0.74)
            footer_width = max(_footer_inches(1.0), slide_width - footer_left - _footer_inches(0.40))
            _footer_add_text_box(slide, "FOOTER_TEXT", footer_text.strip(), footer_left, text_top, footer_width, text_height, PP_ALIGN_LEFT)
        presentation.Save()
    except Exception:
        if output_file.exists():
            try:
                output_file.unlink()
            except OSError:
                pass
        raise
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if powerpoint is not None:
            try:
                powerpoint.DisplayAlerts = 1
                powerpoint.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass



'''def _ppt_designer_read_settings() -> dict[str, str]:
    try:
        payload = json.loads(
            PPT_DESIGNER_SETTINGS_FILE.read_text(encoding="utf-8")
        )
        return payload if isinstance(payload, dict) else {}
    except (OSError, json.JSONDecodeError):
        return {}


def _ppt_designer_save_setting(key: str) -> None:
    settings = _ppt_designer_read_settings()
    session_key = f"ppt_designer_{key}"
    settings[key] = str(
        st.session_state.get(session_key, "")
        or ""
    ).strip()
    try:
        PPT_DESIGNER_SETTINGS_FILE.parent.mkdir(parents=True, exist_ok=True)
        PPT_DESIGNER_SETTINGS_FILE.write_text(
            json.dumps(settings, ensure_ascii=False, indent=2),
            encoding="utf-8",
        )
    except OSError:
        pass


def _ppt_designer_safe_filename(value: str) -> str:
    filename = re.sub(
        r"[^a-zA-Z0-9._ -]+",
        "_",
        str(value or "fixed_income_deck"),
    ).strip(" .")
    return filename or "fixed_income_deck"


def _ppt_designer_available_output_path(
    output_dir: Path,
    filename: str,
) -> Path:
    candidate = output_dir / filename

    if not candidate.exists():
        return candidate

    stem = candidate.stem
    suffix = candidate.suffix
    version = 2

    while True:
        versioned = output_dir / f"{stem} V{version}{suffix}"
        if not versioned.exists():
            return versioned
        version += 1


def _ppt_designer_read_input_manifest(input_path: str) -> list[str]:
    if not str(input_path or "").strip():
        return []

    source = Path(clean_pasted_path(input_path)).resolve()
    supported = {".xlsx", ".xlsm", ".xls", ".xlsb", ".pptx", ".pptm", ".docx", ".pdf", ".csv", ".txt", ".md", ".png", ".jpg", ".jpeg"}

    if source.is_file():
        if source.suffix.casefold() not in supported:
            raise ValueError(f"Unsupported input file format: {source.suffix}")
        return [source.name]

    if not source.exists() or not source.is_dir():
        raise NotADirectoryError(f"Input folder or file does not exist: {source}")

    return sorted(
        [
            str(path.relative_to(source))
            for path in source.rglob("*")
            if path.is_file() and path.suffix.casefold() in supported
        ][:200],
        key=str.casefold,
    )


def _ppt_designer_model_options() -> tuple[list[str], dict[str, int]]:
    token, _ = get_local_alto_token()
    if not token:
        return [], {}

    cached_names = st.session_state.get("_ppt_designer_model_names")
    cached_ids = st.session_state.get("_ppt_designer_model_ids")
    if isinstance(cached_names, list) and isinstance(cached_ids, dict):
        return cached_names, cached_ids

    client = AltoStudioClient(token)
    default_model = client.get_default_model()
    models = client.list_models(default_model)
    model_ids = {model.name: model.id for model in models}
    model_names = list(model_ids)

    st.session_state["_ppt_designer_model_names"] = model_names
    st.session_state["_ppt_designer_model_ids"] = model_ids
    return model_names, model_ids


def _ppt_designer_extract_json(text: str) -> dict[str, Any]:
    """Extract, normalize and validate one ALTO slide-plan JSON object."""
    cleaned = str(text or "").strip()

    if not cleaned:
        raise ValueError("ALTO returned an empty slide-plan response.")

    fenced = re.search(
        r"```(?:json)?\s*(.*?)\s*```",
        cleaned,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if fenced:
        cleaned = fenced.group(1).strip()

    decoder = json.JSONDecoder()
    payload: Any = None
    json_candidates = [cleaned]

    object_start = cleaned.find("{")
    array_start = cleaned.find("[")
    starts = [index for index in (object_start, array_start) if index >= 0]
    if starts:
        json_candidates.append(cleaned[min(starts):])

    for candidate_text in json_candidates:
        try:
            candidate, _ = decoder.raw_decode(candidate_text)
        except json.JSONDecodeError:
            continue
        if isinstance(candidate, (dict, list)):
            payload = candidate
            break

    if payload is None:
        raise ValueError(
            "ALTO returned invalid slide-plan JSON. "
            f"Response length: {len(cleaned)} characters."
        )

    if isinstance(payload, list):
        slides: Any = payload
        normalized_payload: dict[str, Any] = {"slides": slides}
    else:
        normalized_payload = payload
        slides = normalized_payload.get("slides")

        for wrapper_key in (
            "slide_plan",
            "presentation",
            "deck",
            "plan",
            "result",
            "data",
        ):
            if isinstance(slides, list) and slides:
                break

            wrapped = normalized_payload.get(wrapper_key)
            if isinstance(wrapped, dict):
                nested_slides = wrapped.get("slides")
                if isinstance(nested_slides, list) and nested_slides:
                    slides = nested_slides
                elif any(
                    key in wrapped
                    for key in (
                        "title",
                        "heading",
                        "subtitle",
                        "body",
                        "content",
                        "content_blocks",
                        "visual_elements",
                    )
                ):
                    slides = [wrapped]
            elif isinstance(wrapped, list) and wrapped:
                slides = wrapped

        if not isinstance(slides, list) or not slides:
            if any(
                key in normalized_payload
                for key in (
                    "title",
                    "heading",
                    "subtitle",
                    "body",
                    "content",
                    "message_key",
                    "key_message",
                    "content_blocks",
                    "visual_elements",
                    "visualElements",
                    "kpis",
                    "metrics",
                )
            ):
                slides = [normalized_payload]

    if not isinstance(slides, list) or not slides:
        raise ValueError(
            "ALTO slide plan must contain a non-empty 'slides' list. "
            f"Response type: {type(payload).__name__}; "
            f"keys: {list(normalized_payload)[:12] if isinstance(normalized_payload, dict) else 'n/a'}; "
            f"response length: {len(cleaned)} characters."
        )

    planning_labels = {
        "slide purpose",
        "layout",
        "fund objective",
        "three investment pillars",
        "proof-point strip",
        "visual direction",
        "presentation style",
        "design direction",
        "pillar 1",
        "pillar 2",
        "pillar 3",
    }

    allowed_layouts = {
        "hero_with_kpis",
        "two_columns",
        "three_cards",
        "timeline",
        "comparison",
        "chart_with_insight",
        "investment_pillars",
        "portfolio_dashboard",
        "source_reproduction_improved",
    }

    normalized_slides: list[dict[str, Any]] = []

    for slide_index, raw_slide in enumerate(slides, start=1):
        if not isinstance(raw_slide, dict):
            raise ValueError(
                f"Slide {slide_index} is not a JSON object."
            )

        slide = dict(raw_slide)
        slide["title"] = str(
            slide.get("title")
            or slide.get("heading")
            or ""
        ).strip()
        slide["subtitle"] = str(
            slide.get("subtitle")
            or slide.get("sub_title")
            or ""
        ).strip()
        slide["body"] = str(
            slide.get("body")
            or slide.get("content")
            or slide.get("message_key")
            or slide.get("key_message")
            or slide.get("source_content")
            or slide.get("visible_text")
            or ""
        ).strip()
        slide["visual_elements"] = slide.get(
            "visual_elements",
            slide.get("visualElements", []),
        ) or []
        slide["kpis"] = slide.get(
            "kpis",
            slide.get("metrics", []),
        ) or []
        slide["layout"] = str(
            slide.get("layout")
            or slide.get("slideLayout")
            or "source_reproduction_improved"
        ).strip().casefold()

        if slide["layout"] not in allowed_layouts:
            slide["layout"] = "source_reproduction_improved"

        raw_blocks = slide.get("content_blocks", []) or []
        if not isinstance(raw_blocks, list):
            raise ValueError(
                f"Slide {slide_index} has an invalid 'content_blocks' field."
            )

        normalized_blocks: list[dict[str, str]] = []
        for raw_block in raw_blocks:
            if not isinstance(raw_block, dict):
                continue

            block_title = str(
                raw_block.get("title")
                or raw_block.get("heading")
                or raw_block.get("label")
                or ""
            ).strip()
            block_text = str(
                raw_block.get("text")
                or raw_block.get("body")
                or raw_block.get("content")
                or ""
            ).strip()

            if block_title.casefold() in planning_labels:
                block_title = ""
            if block_text.casefold() in planning_labels:
                block_text = ""

            if block_title or block_text:
                normalized_blocks.append(
                    {
                        "title": block_title,
                        "text": block_text,
                    }
                )

        slide["content_blocks"] = normalized_blocks

        planning_text = " ".join(
            [
                slide["title"],
                slide["subtitle"],
                slide["body"],
                *[
                    f"{block.get('title', '')} {block.get('text', '')}"
                    for block in normalized_blocks
                ],
            ]
        ).casefold()
        if any(
            marker in planning_text
            for marker in (
                "slide purpose",
                "fund objective",
                "three investment pillars",
                "proof-point strip",
                "visual direction",
                "presentation style",
                "design direction",
                "pillar 1",
                "pillar 2",
                "pillar 3",
            )
        ):
            raise ValueError(
                f"Slide {slide_index} contains planning metadata as visible content."
            )

        has_client_content = bool(
            slide["title"]
            or slide["subtitle"]
            or slide["body"]
            or normalized_blocks
            or slide["kpis"]
            or slide["visual_elements"]
        )
        if not has_client_content:
            raise ValueError(
                f"Slide {slide_index} contains no client-facing content."
            )

        normalized_slides.append(slide)

    normalized_payload["slides"] = normalized_slides
    return normalized_payload


def _ppt_designer_critique_prompt(
    *,
    original_prompt: str,
    plan: dict[str, Any],
) -> str:
    """Ask ALTO for a second, content-fidelity and layout-control pass."""
    plan_json = json.dumps(
        plan,
        ensure_ascii=False,
        indent=2,
    )

    return (
        "Review the attached source screenshot and correct the proposed PowerPoint "
        "slide plan below. Return exactly one valid JSON object with the same slides "
        "schema and no Markdown. The screenshot is the factual source of truth: "
        "preserve every readable fact, number, label and meaningful message unless "
        "the user explicitly requested its removal, and never invent facts. "
        "This is a full art-direction pass, not a source reproduction pass. Redesign "
        "each slide from A to Z with a new, polished and client-ready information "
        "architecture: improve hierarchy, grid, typography, whitespace, contrast, "
        "grouping, editable shapes and content-specific visual storytelling. You are "
        "free to add appropriate non-factual design elements, dividers, cards, KPI "
        "containers, timelines, comparison structures and visual emphasis. Do not "
        "preserve the original body layout, cards or element positions merely because "
        "they appear in the screenshot. The only template anchors that must remain "
        "untouched are the title area, logo and footer, including their positions. "
        "Remove duplicated titles, planning labels, generic placeholders and stale "
        "template copy. Choose the best layout for the real content rather than "
        "forcing FUND OBJECTIVE or PILLAR 1/2/3. Keep all layout metadata separate "
        "from client-visible text. visual_elements must describe design objects only; "
        "their text must not duplicate content_blocks. Ensure every content block is "
        "concise enough for its visual zone and split content across slides when it "
        "cannot fit legibly.\n\n"
        f"ORIGINAL REQUEST:\n{original_prompt}\n\n"
        f"PROPOSED PLAN:\n{plan_json}\n\n"
        "Return corrected JSON only."
    )


def _ppt_designer_extract_pptx_artifacts(
    event: Any,
    client: AltoStudioClient,
) -> list[tuple[str, bytes]]:
    artifacts: list[tuple[str, bytes]] = []
    visited_uris: set[str] = set()

    def decode_blob(value: Any) -> bytes:
        if isinstance(value, bytes):
            return value
        if not isinstance(value, str) or not value.strip():
            return b""
        encoded = value.strip()
        if encoded.casefold().startswith("data:") and "," in encoded:
            encoded = encoded.split(",", 1)[1]
        try:
            return base64.b64decode(
                re.sub(r"\s+", "", encoded),
                validate=True,
            )
        except Exception:
            return b""

    def add_artifact(filename: str, data: bytes) -> None:
        if not data or not data.startswith(b"PK"):
            return
        clean_name = Path(str(filename or "")).name or "ppt_expert_design_fi.pptx"
        if not clean_name.casefold().endswith(".pptx"):
            clean_name += ".pptx"
        artifacts.append((clean_name, data))

    def download_uri(uri: str) -> bytes:
        clean_uri = str(uri or "").strip()
        if (
            not clean_uri
            or clean_uri in visited_uris
            or not clean_uri.casefold().startswith(("https://", "http://"))
        ):
            return b""
        visited_uris.add(clean_uri)
        try:
            response = client.session.get(clean_uri, timeout=(10, 120))
            if response.status_code < 400:
                return bytes(response.content or b"")
        except Exception:
            pass
        return b""

    def walk(value: Any) -> None:
        if isinstance(value, dict):
            uri = str(
                value.get("uri")
                or value.get("url")
                or value.get("download_url")
                or value.get("downloadUrl")
                or ""
            ).strip()
            filename = str(
                value.get("name")
                or value.get("filename")
                or value.get("file_name")
                or Path(uri).name
                or "ppt_expert_design_fi.pptx"
            ).strip()
            mime_type = str(
                value.get("mimeType")
                or value.get("mime_type")
                or value.get("content_type")
                or ""
            ).casefold()
            is_powerpoint = (
                filename.casefold().endswith(".pptx")
                or uri.casefold().split("?", 1)[0].endswith(".pptx")
                or "presentationml.presentation" in mime_type
            )

            if is_powerpoint:
                data = b""
                for key in ("blob", "data", "base64", "content", "file"):
                    data = decode_blob(value.get(key))
                    if data:
                        break
                if not data:
                    data = download_uri(uri)
                add_artifact(filename, data)

            resource = value.get("resource")
            if isinstance(resource, dict):
                walk(resource)

            for key, child in value.items():
                if key != "resource":
                    walk(child)

        elif isinstance(value, list):
            for child in value:
                walk(child)

    walk(event)
    return artifacts


def _ppt_designer_call_ai(
    *,
    prompt: str,
    model_id: int,
    screenshot_files: list[Any],
) -> dict[str, Any]:
    token, _ = get_local_alto_token()
    if not token:
        raise RuntimeError("Configure the ALTO Studio token in AI Assistant first.")

    client = AltoStudioClient(token)
    accessible_agents = client.list_agents()
    ppt_agent = next(
        (
            agent
            for agent in accessible_agents
            if agent.uid == PPT_DESIGNER_AGENT_UID
        ),
        None,
    )
    if ppt_agent is None:
        raise PermissionError(PPT_DESIGNER_AGENT_ACCESS_MESSAGE)

    effective_model_id = ppt_agent.model_id or model_id
    conversation = client.create_conversation(
        name=PPT_DESIGNER_AGENT_NAME,
        agent_uid=PPT_DESIGNER_AGENT_UID,
        selected_model_id=effective_model_id,
        temperature=0.0,
        reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
        use_memory=False,
        system_prompt="",
    )

    attachments: list[ChatAttachment] = []
    for screenshot_index, uploaded_file in enumerate(screenshot_files, start=1):
        if isinstance(uploaded_file, dict):
            data = uploaded_file.get("data")
            mime_type = str(uploaded_file.get("mime_type") or "image/png")
            filename = str(
                uploaded_file.get("name")
                or f"source_screenshot_{screenshot_index}.png"
            )
        else:
            try:
                data = uploaded_file.getvalue()
            except Exception:
                data = b""
            mime_type = str(
                getattr(uploaded_file, "type", "")
                or "image/png"
            )
            filename = str(
                getattr(uploaded_file, "name", "")
                or f"source_screenshot_{screenshot_index}.png"
            )

        if isinstance(data, bytes) and data:
            attachments.append(
                ChatAttachment(
                    name=filename,
                    mime_type=mime_type,
                    data=data,
                )
            )

    transmitted_prompt = prompt
    if attachments:
        transmitted_prompt += (
            f"\n\nIMPORTANT: {len(attachments)} source screenshot(s) are attached "
            "to this exact message. Inspect them before creating the PowerPoint."
        )

    run_payload = _build_run_payload(
        conversation_id=str(conversation["id"]),
        model_id=effective_model_id,
        user_text=transmitted_prompt,
        attachments=attachments,
        agent_uid=PPT_DESIGNER_AGENT_UID,
        temperature=0.0,
        reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
        use_memory=False,
        system_prompt="",
    )

    response_text = ""
    pptx_artifacts: list[tuple[str, bytes]] = []
    for event in client.stream_conversation(
        conversation_id=str(conversation["id"]),
        payload=run_payload,
    ):
        pptx_artifacts.extend(
            _ppt_designer_extract_pptx_artifacts(event, client)
        )
        if str(event.get("type") or "") == "TEXT_MESSAGE_CONTENT":
            response_text += str(event.get("delta") or "")

    if not pptx_artifacts:
        for url in re.findall(r"https?://[^\s<>\]\[()]+", response_text):
            clean_url = url.rstrip(".,;:'\"")
            if ".pptx" not in clean_url.casefold():
                continue
            try:
                response = client.session.get(clean_url, timeout=(10, 120))
                if response.status_code < 400 and response.content.startswith(b"PK"):
                    pptx_artifacts.append(
                        (
                            Path(clean_url.split("?", 1)[0]).name
                            or "ppt_expert_design_fi.pptx",
                            bytes(response.content),
                        )
                    )
            except Exception:
                pass

    if pptx_artifacts:
        unique_artifacts: dict[str, tuple[str, bytes]] = {}
        for filename, data in pptx_artifacts:
            unique_artifacts[filename.casefold()] = (filename, data)
        return {
            "pptx_artifacts": [
                {
                    "filename": filename,
                    "data": data,
                }
                for filename, data in unique_artifacts.values()
            ],
            "agent_response": response_text,
            "screenshot_count": len(attachments),
        }

    try:
        plan = _ppt_designer_extract_json(response_text)
        plan["screenshot_count"] = len(attachments)
        return plan
    except ValueError as exc:
        raise RuntimeError(
            "The PPT agent completed its response but no downloadable PPTX artifact "
            "was present in the ALTO stream. The response was therefore not treated "
            "as a slide-plan JSON. "
            f"Screenshot(s) transmitted: {len(attachments)}. "
            f"Agent response: {response_text[:1000]}"
        ) from exc


def _ppt_designer_shape_text(shape: Any) -> str:
    try:
        return str(shape.text or "").strip()
    except Exception:
        return ""


def _ppt_designer_find_text_shape(slide: Any, marker: str) -> Any | None:
    marker_key = marker.casefold()
    for shape in slide.shapes:
        name = str(getattr(shape, "name", "") or "").casefold()
        text = _ppt_designer_shape_text(shape).casefold()
        if marker_key in name or text == marker_key or text.startswith(marker_key + " "):
            return shape
    return None


def _ppt_designer_set_text(shape: Any, text: str) -> None:
    if shape is None or not getattr(shape, "has_text_frame", False):
        return

    text_frame = shape.text_frame
    text_frame.clear()
    text_frame.word_wrap = True
    try:
        text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass

    paragraph = text_frame.paragraphs[0]
    run = paragraph.add_run()
    run.text = str(text or "")
    run.font.name = "Arial"
    run.font.size = Pt(12)


def _ppt_designer_duplicate_slide(prs: Presentation, source_slide: Any) -> Any:
    slide = prs.slides.add_slide(source_slide.slide_layout)
    for shape in list(slide.shapes):
        slide.shapes._spTree.remove(shape._element)
    for shape in source_slide.shapes:
        new_element = deepcopy(shape._element)
        slide.shapes._spTree.insert_element_before(new_element, "p:extLst")
    return slide


def _ppt_designer_build_presentation(
    *,
    plan: dict[str, Any],
    output_path: Path,
) -> int:
    if not PPT_DESIGNER_TEMPLATE_PATH.is_file():
        raise FileNotFoundError(
            f"PPT Designer template not found: {PPT_DESIGNER_TEMPLATE_PATH}"
        )

    slides = plan.get("slides", [])
    if not isinstance(slides, list) or not slides:
        raise ValueError("The AI slide plan contains no slides.")
    slides = slides[:PPT_DESIGNER_MAX_SLIDES]

    prs = Presentation(str(PPT_DESIGNER_TEMPLATE_PATH))
    if not prs.slides:
        raise ValueError("The PPT Designer template contains no slide.")

    template_slide = prs.slides[0]
    while len(prs.slides) < len(slides):
        _ppt_designer_duplicate_slide(prs, template_slide)

    while len(prs.slides) > len(slides):
        slide_id = prs.slides._sldIdLst[-1]
        prs.part.drop_rel(slide_id.rId)
        prs.slides._sldIdLst.remove(slide_id)

    def add_text(slide: Any, text: str, left: float, top: float, width: float, height: float, *, size: int, color: tuple[int, int, int], bold: bool = False) -> Any:
        shape = slide.shapes.add_textbox(
            Inches(left), Inches(top), Inches(width), Inches(height)
        )
        shape.text_frame.clear()
        shape.text_frame.word_wrap = True
        try:
            shape.text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
        except Exception:
            pass
        paragraph = shape.text_frame.paragraphs[0]
        paragraph.space_after = Pt(0)
        run = paragraph.add_run()
        run.text = str(text or "")
        run.font.name = "Arial"
        run.font.size = Pt(size)
        run.font.bold = bold
        run.font.color.rgb = RGBColor(*color)
        return shape

    def add_card(slide: Any, title: str, text: str, left: float, top: float, width: float, height: float, color: tuple[int, int, int]) -> None:
        clean_title = str(title or "").strip()
        clean_text = str(text or "").strip()
        if not clean_title and not clean_text:
            return

        card = slide.shapes.add_shape(
            MSO_SHAPE.ROUNDED_RECTANGLE,
            Inches(left), Inches(top), Inches(width), Inches(height),
        )
        card.fill.solid()
        card.fill.fore_color.rgb = RGBColor(248, 251, 253)
        card.line.color.rgb = RGBColor(*color)
        card.line.width = Pt(1.25)

        if clean_title:
            add_text(
                slide,
                clean_title,
                left + 0.16,
                top + 0.12,
                width - 0.32,
                0.28,
                size=11,
                color=color,
                bold=True,
            )

        add_text(
            slide,
            clean_text,
            left + 0.16,
            top + (0.48 if clean_title else 0.16),
            width - 0.32,
            height - (0.58 if clean_title else 0.30),
            size=10,
            color=(0, 32, 96),
        )

    def sections_from_body(body: str) -> dict[str, str]:
        planning_headings = {
            "SLIDE PURPOSE",
            "LAYOUT",
            "FUND OBJECTIVE",
            "THREE INVESTMENT PILLARS",
            "PROOF-POINT STRIP",
            "VISUAL DIRECTION",
            "PRESENTATION STYLE",
            "DESIGN DIRECTION",
        }
        sections: dict[str, list[str]] = {"CONTENT": []}
        current = "CONTENT"
        for raw_line in str(body or "").splitlines():
            line = raw_line.strip()
            if not line:
                continue
            normalized = re.sub(r"[^A-Z0-9 ]+", "", line.upper()).strip()
            if normalized in planning_headings:
                current = normalized
                sections.setdefault(current, [])
                continue
            if any(
                normalized.startswith(heading + " ")
                for heading in planning_headings
            ):
                current = normalized.split(":", 1)[0].strip()
                sections.setdefault(current, [])
                continue
            if current not in planning_headings:
                sections.setdefault(current, []).append(line)
        return {
            key: "\n".join(value).strip()
            for key, value in sections.items()
            if value
        }

    for slide_index, slide_plan in enumerate(slides):
        slide = prs.slides[slide_index]
        if not isinstance(slide_plan, dict):
            continue

        # Preserve the official template anchors exactly where they are: the
        # title area and footer remain in place, and logo/picture shapes are
        # never removed. All other stale text placeholders are cleared so the
        # AI can rebuild the body as a genuinely new slide architecture.
        title_anchor = None
        slide_height_inches = prs.slide_height / 914400
        for existing_shape in list(slide.shapes):
            if not getattr(existing_shape, "has_text_frame", False):
                continue

            name = str(getattr(existing_shape, "name", "") or "").casefold()
            top_inches = float(getattr(existing_shape, "top", 0)) / 914400
            is_footer_anchor = (
                "footer" in name
                or top_inches >= slide_height_inches - 0.72
            )
            is_title_anchor = (
                "title" in name
                or (
                    title_anchor is None
                    and top_inches <= 1.35
                    and not is_footer_anchor
                )
            )

            if is_title_anchor:
                if title_anchor is None:
                    title_anchor = existing_shape
                continue
            if is_footer_anchor:
                continue

            slide.shapes._spTree.remove(existing_shape._element)

        if title_anchor is not None:
            _ppt_designer_set_text(
                title_anchor,
                str(slide_plan.get("title", "") or ""),
            )

        # Render final audience-facing content from content_blocks instead of
        # forcing the same generic objective and three pillar cards on every
        # request. This preserves screenshot-specific information and allows
        # the AI to choose the appropriate content density.
        body = str(
            slide_plan.get("body")
            or slide_plan.get("message_key")
            or slide_plan.get("key_message")
            or slide_plan.get("source_content")
            or slide_plan.get("visible_text")
            or ""
        )[:PPT_DESIGNER_MAX_BODY_CHARACTERS]
        raw_blocks = slide_plan.get("content_blocks", [])
        content_blocks: list[tuple[str, str]] = []

        planning_labels = {
            "slide purpose",
            "layout",
            "fund objective",
            "three investment pillars",
            "proof-point strip",
            "visual direction",
            "presentation style",
            "design direction",
        }

        if isinstance(raw_blocks, list):
            for block in raw_blocks:
                if not isinstance(block, dict):
                    continue
                block_title = str(
                    block.get("title")
                    or block.get("heading")
                    or block.get("label")
                    or ""
                ).strip()
                block_text = str(
                    block.get("text")
                    or block.get("body")
                    or block.get("content")
                    or ""
                ).strip()
                if block_title.casefold() in planning_labels:
                    block_title = ""
                if block_text.casefold() in planning_labels:
                    block_text = ""
                if block_title or block_text:
                    content_blocks.append((block_title, block_text))

        # visual_elements describe the design architecture (bands, dividers,
        # containers and decorative accents). They are not client-copy blocks
        # and must therefore never be converted into duplicate text cards.

        if not content_blocks:
            for line in body.splitlines():
                line = line.strip(" -•\\t")
                if not line or line.casefold() in planning_labels:
                    continue
                if re.match(
                    r"^(SLIDE PURPOSE|LAYOUT|FUND OBJECTIVE|"
                    r"THREE INVESTMENT PILLARS|PROOF-POINT STRIP|"
                    r"VISUAL DIRECTION|PRESENTATION STYLE|DESIGN DIRECTION)"
                    r"\\s*:?\\s*$",
                    line,
                    flags=re.IGNORECASE,
                ):
                    continue
                content_blocks.append(("", line))

        # A title-led or highly visual slide may legitimately contain no
        # additional text block. In that case the template title and any
        # non-text template/visual elements remain sufficient; do not reject
        # the complete agent output merely because it is intentionally concise.

        slide_width = prs.slide_width / 914400
        slide_height = prs.slide_height / 914400
        if title_anchor is None:
            add_text(
                slide,
                str(slide_plan.get("title", "") or ""),
                0.55,
                0.36,
                slide_width - 1.10,
                0.60,
                size=25,
                color=(0, 32, 96),
                bold=True,
            )

        subtitle = str(
            slide_plan.get("subtitle", "") or ""
        ).strip()
        if subtitle:
            add_text(
                slide,
                subtitle,
                0.58,
                1.00,
                slide_width - 1.16,
                0.32,
                size=10,
                color=(71, 84, 103),
            )

        safe_blocks = content_blocks[:6]
        block_count = len(safe_blocks)
        if block_count:
            layout = str(
                slide_plan.get("layout")
                or "source_reproduction_improved"
            ).casefold()

            if layout in {
                "hero_with_kpis",
                "two_columns",
                "comparison",
                "chart_with_insight",
                "portfolio_dashboard",
            }:
                columns = 2
            elif layout in {
                "three_cards",
                "investment_pillars",
            }:
                columns = min(3, block_count)
            elif layout == "timeline":
                columns = 1
            else:
                columns = min(
                    max(1, block_count),
                    3,
                )

            rows = (block_count + columns - 1) // columns
            left = 0.58
            top = 1.52
            gap_x = 0.16
            gap_y = 0.16
            total_width = slide_width - 1.16
            card_width = (
                total_width - (columns - 1) * gap_x
            ) / columns
            available_height = slide_height - top - 0.72
            card_height = max(
                0.72,
                (
                    available_height
                    - (rows - 1) * gap_y
                ) / rows,
            )
            accent_colors = [
                (0, 160, 227),
                (0, 79, 159),
                (57, 178, 182),
                (193, 145, 53),
                (138, 65, 133),
                (230, 50, 94),
            ]

            for block_index, (block_title, block_text) in enumerate(
                safe_blocks
            ):
                row_index, column_index = divmod(
                    block_index,
                    columns,
                )
                add_card(
                    slide,
                    block_title,
                    block_text,
                    left + column_index * (card_width + gap_x),
                    top + row_index * (card_height + gap_y),
                    card_width,
                    card_height,
                    accent_colors[
                        block_index % len(accent_colors)
                    ],
                )

        footer = str(
            slide_plan.get("footnote")
            or slide_plan.get("source")
            or ""
        ).strip()
        if footer:
            add_text(
                slide,
                footer,
                0.62,
                slide_height - 0.43,
                slide_width - 1.24,
                0.20,
                size=8,
                color=(71, 84, 103),
            )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    local_temporary_path = Path(tempfile.gettempdir()) / (
        f"{output_path.stem}_{time.time_ns()}{output_path.suffix}"
    )

    try:
        prs.save(str(local_temporary_path))
        shutil.copy2(local_temporary_path, output_path)
        if not output_path.is_file() or output_path.stat().st_size <= 0:
            raise RuntimeError("The generated PowerPoint is empty or missing.")

        validation_presentation = Presentation(str(output_path))
        if len(validation_presentation.slides) != len(slides):
            raise RuntimeError(
                "Generated PowerPoint slide count does not match the validated plan."
            )

        forbidden_markers = (
            "[data required]",
            "pillar 1",
            "pillar 2",
            "pillar 3",
            "fund objective",
            "slide purpose",
            "three investment pillars",
            "proof-point strip",
            "visual direction",
            "presentation style",
            "design direction",
        )

        for slide_number, validation_slide in enumerate(
            validation_presentation.slides,
            start=1,
        ):
            visible_text = "\n".join(
                str(shape.text or "").strip()
                for shape in validation_slide.shapes
                if getattr(shape, "has_text_frame", False)
                and str(shape.text or "").strip()
            )
            if not visible_text.strip():
                raise RuntimeError(
                    f"Generated slide {slide_number} contains no visible text."
                )
            lowered_text = visible_text.casefold()
            forbidden = next(
                (
                    marker
                    for marker in forbidden_markers
                    if marker in lowered_text
                ),
                None,
            )
            if forbidden is not None:
                raise RuntimeError(
                    f"Generated slide {slide_number} contains forbidden text: {forbidden}."
                )

    finally:
        if local_temporary_path.exists():
            try:
                local_temporary_path.unlink()
            except OSError:
                pass

    return len(slides)


def _ppt_designer_enable_automatic_request_capture() -> None:
    """
    Capture the native multimodal draft only when Generate or Refine is
    clicked, then replay the requested action after Streamlit's capture rerun.
    """
    components.html(
        """
<script>
(function () {
  const parentWindow = window.parent;
  const parentDocument = parentWindow.document;
  const storageKey = 'pptDesignerPendingAction';
  const state = parentWindow.__pptDesignerActionCapture || {};

  if (state.cleanup) {
    state.cleanup();
  }

  let replaying = false;

  function inputRoot() {
    /*
     * st.chat_input is rendered in Streamlit's fixed composer layer and is
     * not necessarily a descendant of the keyed Python container. Restricting
     * the lookup to .st-key-ppt_designer_request_input therefore returns null
     * on some Streamlit versions, so Generate/Refine runs before the pending
     * text and pasted files are submitted. The page contains one chat input,
     * so the public test id is the reliable selector here.
     */
    return parentDocument.querySelector(
      '[data-testid="stChatInput"]'
    );
  }

  function findSendButton(root) {
    if (!root) {
      return null;
    }
    return Array.from(root.querySelectorAll('button')).find(function (button) {
      const label = String(
        button.getAttribute('aria-label')
        || button.getAttribute('title')
        || ''
      ).toLowerCase();
      return label.includes('send') || label.includes('submit');
    }) || null;
  }

  function actionName(button) {
    const text = String(button.innerText || button.textContent || '').trim();
    if (text.includes('Generate PPT directly')) {
      return 'generate';
    }
    if (text.includes('Refine with AI')) {
      return 'refine';
    }
    return '';
  }

  function actionButton(name) {
    return Array.from(parentDocument.querySelectorAll('button')).find(
      function (button) {
        return actionName(button) === name;
      }
    ) || null;
  }

  function hasUnsubmittedValue(root) {
    if (!root) {
      return false;
    }
    const textarea = root.querySelector('textarea');
    const fileInput = root.querySelector('input[type="file"]');
    return Boolean(
      (textarea && String(textarea.value || '').trim())
      || (fileInput && fileInput.files && fileInput.files.length)
    );
  }

  function hideNativeSendButton() {
    const sendButton = findSendButton(inputRoot());
    if (sendButton) {
      sendButton.style.display = 'none';
      sendButton.setAttribute('aria-hidden', 'true');
      sendButton.tabIndex = -1;
    }
  }

  function replayPendingAction() {
    const pendingAction = parentWindow.sessionStorage.getItem(storageKey);
    if (!pendingAction) {
      return;
    }
    const button = actionButton(pendingAction);
    if (!button || button.disabled) {
      return;
    }
    parentWindow.sessionStorage.removeItem(storageKey);
    replaying = true;
    button.click();
    parentWindow.setTimeout(function () {
      replaying = false;
    }, 0);
  }

  function captureBeforeAction(event) {
    if (replaying) {
      return;
    }
    const button = event.target.closest('button');
    if (!button) {
      return;
    }
    const requestedAction = actionName(button);
    if (!requestedAction) {
      return;
    }
    const root = inputRoot();
    if (!hasUnsubmittedValue(root)) {
      return;
    }
    const sendButton = findSendButton(root);
    if (!sendButton || sendButton.disabled) {
      return;
    }
    event.preventDefault();
    event.stopPropagation();
    event.stopImmediatePropagation();
    parentWindow.sessionStorage.setItem(storageKey, requestedAction);
    sendButton.click();
  }

  parentDocument.addEventListener('click', captureBeforeAction, true);

  const observer = new MutationObserver(function () {
    hideNativeSendButton();
    replayPendingAction();
  });
  observer.observe(parentDocument.body, {
    childList: true,
    subtree: true,
  });

  hideNativeSendButton();
  replayPendingAction();

  state.cleanup = function () {
    observer.disconnect();
    parentDocument.removeEventListener('click', captureBeforeAction, true);
  };
  parentWindow.__pptDesignerActionCapture = state;
})();
</script>
""",
        height=0,
        scrolling=False,
    )


def _render_ppt_designer() -> None:
    logo_uri = ""
    if PPT_DESIGNER_LOGO_PATH.is_file():
        try:
            logo_uri = (
                "data:image/png;base64,"
                + base64.b64encode(PPT_DESIGNER_LOGO_PATH.read_bytes()).decode("ascii")
            )
        except OSError:
            logo_uri = ""

    logo_html = (
        f'<img class="tools-tool-logo" src="{logo_uri}" alt="PPT Designer logo">'
        if logo_uri
        else '<div class="tools-card-icon tools-card-icon-large">✦</div>'
    )

    st.markdown(
        f"""
<div class="tools-tool-header-card">
  <div class="tools-tool-header-main">
    {logo_html}
    <div class="tools-tool-header-copy">
      <div class="tools-card-title">Fixed Income PPT Designer</div>
      <div class="tools-card-text">
        Build design-driven Fixed Income presentations from the official template,
        with AI-assisted narrative, preview-oriented configuration and a maximum of
        {PPT_DESIGNER_MAX_SLIDES} slides.
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    model_names, model_ids = _ppt_designer_model_options()
    saved_settings = _ppt_designer_read_settings()
    output_default = saved_settings.get(
        "output_folder",
        os.environ.get("TOOLS_PPT_OUTPUT_FOLDER", ""),
    )
    input_default = saved_settings.get(
        "input_folder",
        os.environ.get("TOOLS_PPT_INPUT_FOLDER", ""),
    )
    preferred_model_name = next(
        (
            name
            for name in model_names
            if re.sub(r"[^a-z0-9]+", "", name.casefold())
            == re.sub(r"[^a-z0-9]+", "", PPT_DESIGNER_DEFAULT_MODEL_NAME.casefold())
        ),
        model_names[0] if model_names else "No ALTO model available",
    )

    screenshot_files = list(
        st.session_state.get(
            "ppt_designer_chat_files",
            [],
        )
    )

    with st.expander("Configuration", expanded=True):
        output_folder = st.text_input(
            "Output folder (required)",
            value=st.session_state.get("ppt_designer_output_folder", output_default),
            key="ppt_designer_output_folder",
            on_change=_ppt_designer_save_setting,
            args=("output_folder",),
        )
        input_folder = st.text_input(
            "Input folder or file (optional)",
            value=st.session_state.get("ppt_designer_input_folder", input_default),
            key="ppt_designer_input_folder",
            on_change=_ppt_designer_save_setting,
            args=("input_folder",),
        )
        selected_model_name = st.selectbox(
            "AI model",
            options=model_names or ["No ALTO model available"],
            index=(model_names.index(preferred_model_name) if model_names else 0),
            key="ppt_designer_model_name",
            disabled=not bool(model_names),
        )
        st.markdown(
            """
<style>
/* One multimodal composer: text, clipboard screenshots and uploaded images. */
html body .st-key-ppt_designer_request_input {
  width: 100% !important;
  margin: 0.35rem 0 0.65rem !important;
  padding: 0.8rem !important;
  border: 1px solid rgba(56,194,255,0.48) !important;
  border-radius: 18px !important;
  background:
    radial-gradient(circle at 8% 0%, rgba(0,160,227,0.14), transparent 34%),
    linear-gradient(145deg, rgba(18,37,70,0.96), rgba(10,20,43,0.98)) !important;
  box-shadow:
    0 16px 36px rgba(0,0,0,0.24),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
}
html body .st-key-ppt_designer_request_input::before {
  content: "Presentation brief and source screenshot";
  display: block !important;
  margin: 0 0 0.55rem 0.2rem !important;
  color: #DDF7FF !important;
  font-size: 0.88rem !important;
  font-weight: 900 !important;
}
html body .st-key-ppt_designer_request_input::after {
  content: "Type your request or paste an image with Ctrl+V. The text and image preview remain available until Generate PPT or Refine with AI.";
  display: block !important;
  margin: 0.55rem 0.2rem 0.05rem !important;
  color: rgba(244,250,255,0.58) !important;
  font-size: 0.72rem !important;
  line-height: 1.4 !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stChatInput"] {
  width: 100% !important;
  margin: 0 !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stChatInput"] > div {
  min-height: 82px !important;
  align-items: flex-end !important;
  border: 1px solid rgba(97,154,255,0.68) !important;
  border-radius: 14px !important;
  background: #101A31 !important;
  box-shadow:
    0 0 0 1px rgba(0,160,227,0.10),
    0 8px 20px rgba(0,0,0,0.18),
    inset 0 1px 0 rgba(255,255,255,0.04) !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stChatInput"]:focus-within > div {
  border-color: #61D5F8 !important;
  box-shadow:
    0 0 0 3px rgba(67,135,255,0.18),
    0 10px 24px rgba(0,0,0,0.22),
    inset 0 1px 0 rgba(255,255,255,0.06) !important;
}
html body .st-key-ppt_designer_request_input textarea {
  min-height: 48px !important;
  max-height: 150px !important;
  padding: 0.72rem 0.82rem !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  caret-color: #61D5F8 !important;
  font-size: 0.86rem !important;
  line-height: 1.42 !important;
}
html body .st-key-ppt_designer_request_input textarea::placeholder {
  color: #8D9BB5 !important;
  -webkit-text-fill-color: #8D9BB5 !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stFileUploader"] {
  margin: 0.35rem 0.55rem 0.45rem !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stFileUploaderDropzone"] {
  min-height: 36px !important;
  padding: 0.35rem 0.55rem !important;
  border: 1px dashed rgba(97,154,255,0.54) !important;
  border-radius: 10px !important;
  background: rgba(67,135,255,0.08) !important;
}
html body .st-key-ppt_designer_request_input [data-testid="stFileUploaderDropzone"] * {
  color: #C4D0E4 !important;
  -webkit-text-fill-color: #C4D0E4 !important;
  font-size: 0.70rem !important;
}
</style>
""",
            unsafe_allow_html=True,
        )
        request_input = st.chat_input(
            "Write the request or paste a screenshot here with Ctrl+V…",
            key="ppt_designer_request_input",
            accept_file="multiple",
            file_type=["png", "jpg", "jpeg", "webp"],
        )

        # One native multimodal Streamlit field owns both the request text and
        # clipboard/uploaded screenshots. The submitted payload is copied into
        # session state immediately so both remain visible after reruns and
        # are reused by Generate PPT and Refine with AI.
        if request_input is not None:
            if isinstance(request_input, str):
                submitted_text = request_input.strip()
                submitted_files = []
            elif isinstance(request_input, dict):
                submitted_text = str(
                    request_input.get("text")
                    or request_input.get("content")
                    or ""
                ).strip()
                submitted_files = list(
                    request_input.get("files")
                    or []
                )
            else:
                submitted_text = str(
                    getattr(request_input, "text", "")
                    or getattr(request_input, "content", "")
                    or ""
                ).strip()
                submitted_files = list(
                    getattr(request_input, "files", None)
                    or []
                )

            if submitted_text:
                st.session_state["ppt_designer_request"] = submitted_text
            st.session_state["ppt_designer_request_captured_at"] = time.time()

            serialized_screenshots: list[dict[str, Any]] = []
            for screenshot_index, uploaded_file in enumerate(
                submitted_files,
                start=1,
            ):
                try:
                    screenshot_data = uploaded_file.getvalue()
                except Exception:
                    screenshot_data = b""

                if isinstance(screenshot_data, bytes) and screenshot_data:
                    serialized_screenshots.append(
                        {
                            "name": str(
                                getattr(uploaded_file, "name", "")
                                or f"source_screenshot_{screenshot_index}.png"
                            ),
                            "mime_type": str(
                                getattr(uploaded_file, "type", "")
                                or "image/png"
                            ),
                            "data": screenshot_data,
                        }
                    )

            if serialized_screenshots:
                st.session_state["ppt_designer_chat_files"] = serialized_screenshots
                st.session_state["ppt_designer_screenshots_captured_at"] = time.time()

        _ppt_designer_enable_automatic_request_capture()

        request_text = str(
            st.session_state.get(
                "ppt_designer_request",
                "",
            )
            or ""
        ).strip()

        screenshot_files = list(
            st.session_state.get(
                "ppt_designer_chat_files",
                [],
            )
        )

        if not request_text and screenshot_files:
            request_text = (
                "Improve the attached slide using its visual content."
            )
            st.session_state["ppt_designer_request"] = request_text

        for screenshot_index, screenshot_file in enumerate(
            screenshot_files
        ):
            if isinstance(screenshot_file, dict):
                screenshot_data = screenshot_file.get("data")
                screenshot_name = str(
                    screenshot_file.get("name")
                    or f"Screenshot {screenshot_index + 1}"
                )
            else:
                try:
                    screenshot_data = screenshot_file.getvalue()
                except Exception:
                    screenshot_data = b""
                screenshot_name = str(
                    getattr(screenshot_file, "name", "")
                    or f"Screenshot {screenshot_index + 1}"
                )

            if isinstance(screenshot_data, bytes) and screenshot_data:
                preview_column, remove_column = st.columns([8, 2])
                with preview_column:
                    st.image(
                        screenshot_data,
                        caption=screenshot_name,
                        width=260,
                    )
                with remove_column:
                    if st.button(
                        "Remove",
                        key=f"ppt_designer_remove_screenshot_{screenshot_index}",
                        help=f"Remove {screenshot_name}",
                        use_container_width=True,
                    ):
                        remaining_screenshots = [
                            screenshot
                            for index, screenshot in enumerate(screenshot_files)
                            if index != screenshot_index
                        ]
                        st.session_state["ppt_designer_chat_files"] = remaining_screenshots
                        st.session_state["ppt_designer_screenshots_captured_at"] = time.time()
                        st.rerun()

        captured_request = str(
            st.session_state.get("ppt_designer_request", "")
            or ""
        ).strip()
        captured_screenshot_count = len(
            st.session_state.get("ppt_designer_chat_files", [])
            or []
        )
        st.caption(
            "The combined composer keeps the current request and pasted screenshot(s) visible. "
            "Generate and Refine use this exact text and these exact images in the prompt sent to "
            "PPT Expert Design Fi; no separate Send action is required. "
            f"Captured request: {'yes' if captured_request else 'no'} · "
            f"Captured screenshots: {captured_screenshot_count}."
        )

    with st.expander("Advanced Configuration", expanded=False):
        slide_count = st.slider(
            "Maximum slides",
            min_value=1,
            max_value=PPT_DESIGNER_MAX_SLIDES,
            value=min(
                max(
                    int(
                        st.session_state.get(
                            "ppt_designer_slide_count",
                            1,
                        )
                    ),
                    1,
                ),
                PPT_DESIGNER_MAX_SLIDES,
            ),
            key="ppt_designer_slide_count",
            help="Choose between 1 and 10 slides for the generated deck.",
        )
        audience_level = st.selectbox(
            "Audience technicality",
            [
                "Retail",
                "Clients",
                "Portfolio managers",
                "Investment committee",
            ],
            index=1,
            key="ppt_designer_audience_level",
            help=(
                "Controls only the technical depth of the generated slide: "
                "Retail is the least technical and Investment committee is "
                "the most technical."
            ),
        )
        screenshot_files = list(
            st.session_state.get(
                "ppt_designer_chat_files",
                [],
            )
        )

    st.markdown(
        """
<style>
.st-key-ppt_designer_generate_direct button,
.st-key-ppt_designer_refine button {
  min-height: 52px !important;
  border: 1px solid rgba(97,213,248,0.72) !important;
  border-radius: 16px !important;
  background:
    linear-gradient(135deg, rgba(0,182,237,0.78), rgba(0,79,159,0.88)) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow:
    0 0 0 1px rgba(56,194,255,0.14),
    0 12px 30px rgba(0,0,0,0.30),
    inset 0 1px 0 rgba(255,255,255,0.18) !important;
  font-size: 0.84rem !important;
  font-weight: 900 !important;
  transition: transform 0.16s ease, box-shadow 0.16s ease, border-color 0.16s ease !important;
}
.st-key-ppt_designer_generate_direct button:hover,
.st-key-ppt_designer_refine button:hover {
  transform: translateY(-2px) !important;
  border-color: #A6F5E9 !important;
  box-shadow:
    0 0 0 2px rgba(56,194,255,0.18),
    0 16px 36px rgba(0,160,227,0.28),
    inset 0 1px 0 rgba(255,255,255,0.24) !important;
}
</style>
""",
        unsafe_allow_html=True,
    )

    button_direct, button_refine = st.columns(2)
    with button_direct:
        generate_direct = st.button(
            "Generate PPT directly",
            type="primary",
            use_container_width=True,
            key="ppt_designer_generate_direct",
        )
    with button_refine:
        refine_request = st.button(
            "Refine with AI",
            use_container_width=True,
            key="ppt_designer_refine",
        )

    if refine_request:
        request_text = str(
            st.session_state.get("ppt_designer_request", "")
            or ""
        ).strip()
        screenshot_files = list(
            st.session_state.get("ppt_designer_chat_files", [])
            or []
        )
        if not request_text and screenshot_files:
            request_text = "Improve the attached slide using its visual content."
            st.session_state["ppt_designer_request"] = request_text
        if not request_text.strip():
            st.warning("Describe the presentation request or attach a screenshot before refining it.")
        elif not model_names:
            st.error("Configure an ALTO Studio token before using PPT Designer.")
        else:
            refinement_loader = st.empty()
            _render_loader(
                refinement_loader,
                "Refining the presentation request",
                "Reading the request and attached screenshot(s), then preparing an AI design exchange…",
            )
            try:
                model_id = model_ids[selected_model_name]
                manifest = _ppt_designer_read_input_manifest(input_folder)
                prompt = (
                    "REQUEST MODE: REFINE. Create a concise, request-specific refinement questionnaire "
                    "for a Fixed Income PowerPoint deck. The user is refining an existing slide or design, "
                    "not asking for an unrelated generic concept. Preserve the readable factual content, "
                    "message and meaningful visual intent of the supplied source while making the requested "
                    "output more precise, clearer and more professional.\n\n"
                    "MANDATORY TEMPLATE PATH:\n"
                    r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\data\\PPT\\Template.pptx"
                    "\nUse this PowerPoint file as the technical and branded foundation whenever accessible. "
                    "Preserve its slide size, master/theme, title area, subtitle area, Amundi logo, footer, "
                    "page-number area and professional-client notice. Do not recreate or replace these elements.\n\n"
                    "ATTACHMENT ROLES:\n"
                    "- Screenshot 1 is the PowerPoint template reference.\n"
                    "- Screenshot 2 is the Amundi colour-range reference.\n"
                    "- Later screenshots are source-slide or reference material.\n"
                    "Inspect every attached screenshot directly and use its visible content as source material.\n\n"
                    f"Maximum slides: {slide_count}. Audience technicality: {audience_level}.\n"
                    f"User request: {request_text}\n"
                    f"Input files available: {manifest}\n"
                    "Every question must directly address the user's request, the visible slide design, "
                    "the existing narrative, data placeholders, layout, typography, Arial usage, Amundi "
                    "colour selection, template preservation, audience technicality or requested redesign. "
                    "Do not ask generic questions unrelated to the request or screenshots. Keep the questionnaire "
                    "focused: at most 5 questions, with concise options and defaults. Return JSON with keys: "
                    "summary, questions, recommended_slide_plan, refinement_scope. "
                    "The recommended plan must describe only the requested refinement and must not introduce "
                    "unrelated content, invented facts or a generic card-grid layout."
                )
                refinement = _ppt_designer_call_ai(
                    prompt=prompt,
                    model_id=model_id,
                    screenshot_files=screenshot_files or [],
                )
                st.session_state["ppt_designer_refinement"] = refinement
                _render_loader(
                    refinement_loader,
                    "AI refinement ready",
                    "Review the questions below; your answers will be used by Generate PPT.",
                )
                time.sleep(0.25)
                refinement_loader.empty()
            except Exception as exc:
                refinement_loader.empty()
                st.error("The AI refinement step failed.")
                st.exception(exc)

    refinement = st.session_state.get("ppt_designer_refinement")
    answers: dict[str, Any] = {}
    if isinstance(refinement, dict):
        st.markdown("### AI refinement")
        st.info(str(refinement.get("summary", "Review the request-specific design choices.")))
        for index, question in enumerate(refinement.get("questions", [])[:5]):
            if not isinstance(question, dict):
                continue
            options = [str(option) for option in question.get("options", [])]
            if options:
                answers[str(index)] = st.radio(
                    str(question.get("question", f"Question {index + 1}")),
                    options,
                    index=(
                        min(
                            max(
                                int(question.get("default", 0))
                                if str(question.get("default", "")).strip().lstrip("-").isdigit()
                                else 0,
                                0,
                            ),
                            len(options) - 1,
                        )
                    ),
                    key=f"ppt_designer_answer_{index}",
                )

        if st.button(
            "Validate AI refinement",
            type="primary",
            use_container_width=True,
            key="ppt_designer_validate_refinement",
        ):
            st.session_state["ppt_designer_validated_answers"] = dict(answers)
            st.session_state["ppt_designer_refinement_validated"] = True
            st.success("AI refinement choices validated. They will be used for Generate PPT.")

    validated_answers = st.session_state.get(
        "ppt_designer_validated_answers",
        {},
    )
    if st.session_state.get("ppt_designer_refinement_validated"):
        answers = dict(validated_answers)
    if not generate_direct:
        return

    if not output_folder.strip():
        st.error("An output folder is required.")
        return

    # Freeze the multimodal value previously captured from the single native
    # chat input. Text and clipboard/uploaded screenshots are already stored in
    # serializable session-state fields by the same workflow as AI Assistant.
    request_text = str(
        st.session_state.get("ppt_designer_request", "")
        or ""
    ).strip()
    screenshot_files = list(
        st.session_state.get("ppt_designer_chat_files", [])
        or []
    )
    valid_screenshots = [
        screenshot
        for screenshot in screenshot_files
        if (
            isinstance(screenshot, dict)
            and isinstance(screenshot.get("data"), bytes)
            and bool(screenshot.get("data"))
        )
        or (
            not isinstance(screenshot, dict)
            and callable(getattr(screenshot, "getvalue", None))
            and bool(screenshot.getvalue())
        )
    ]

    if not request_text and not valid_screenshots:
        st.error(
            "Write a request and/or paste a screenshot with Ctrl+V in the combined "
            "input field, then click Generate PPT directly."
        )
        return

    generation_request = {
        "text": request_text,
        "screenshots": valid_screenshots,
        "captured_at": time.time(),
    }
    st.session_state["ppt_designer_generation_request"] = generation_request
    screenshot_files = list(generation_request["screenshots"])

    if not model_names:
        st.error("Configure an ALTO Studio token before using PPT Designer.")
        return

    generation_loader = st.empty()
    _render_loader(
        generation_loader,
        "Generating Fixed Income PowerPoint",
        "Sending the written request and attached screenshot(s) to AI, then creating the slide deck from the official template…",
    )

    try:
        output_dir = Path(clean_pasted_path(output_folder)).resolve()
        output_dir.mkdir(parents=True, exist_ok=True)
        model_id = model_ids[selected_model_name]
        manifest = _ppt_designer_read_input_manifest(input_folder)
        screenshot_manifest = [
            {
                "name": str(
                    screenshot.get("name")
                    or f"source_screenshot_{index}.png"
                ),
                "mime_type": str(
                    screenshot.get("mime_type")
                    or "image/png"
                ),
                "size_bytes": len(screenshot.get("data") or b""),
            }
            for index, screenshot in enumerate(screenshot_files, start=1)
            if isinstance(screenshot, dict)
        ]
        exact_user_request = request_text or (
            "Improve the attached screenshot while preserving its factual content."
        )
        request_mode = (
            "REFINE"
            if re.search(
                r"\\b(refine|refinement|tighten|polish|improve this version|make it more precise)\\b",
                exact_user_request,
                flags=re.IGNORECASE,
            )
            else "CREATE_OR_IMPROVE"
        )
        template_path = (
            r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\data\\PPT\\Template.pptx"
        )
        prompt = (
            "Create the complete final PowerPoint slide or deck requested by the user.\n\n"
            f"REQUEST MODE: {request_mode}\n"
            "If REQUEST MODE is REFINE, use the supplied existing slide as the baseline. Preserve "
            "its readable factual content, message and meaningful visual intent, then make the output "
            "more precise, clearer, better structured and more professional. Do not restart from a "
            "generic concept, do not add unrelated content and do not broaden the scope beyond the request.\n\n"
            "MANDATORY POWERPOINT TEMPLATE:\n"
            f"{template_path}\n"
            "Use this exact file as the technical and branded PowerPoint foundation whenever accessible. "
            "Preserve its slide dimensions, master/theme, title area, subtitle area, official Amundi logo, "
            "footer, page-number area and professional-client notice. Do not recreate, replace, crop, "
            "recolour, stretch or cover the logo or footer. Do not use a generic template instead.\n\n"
            "ATTACHMENT ROLES:\n"
            "- Screenshot 1, when provided, is the PowerPoint template/brand reference.\n"
            "- Screenshot 2, when provided, is the Amundi colour-range reference.\n"
            "- Any later screenshot is source-slide or reference material, according to the user request.\n"
            "Inspect every attached screenshot directly. Preserve readable source text, figures, dates, "
            "labels, charts, tables, sources and legal information. Do not summarise a source screenshot "
            "instead of using its actual content.\n\n"
            "DESIGN REQUIREMENTS:\n"
            "Prefer Arial wherever possible. Use the Amundi colour reference with a restrained palette: "
            "one dominant structural colour, one main highlight colour and no more than two additional "
            "meaningful accents. Choose a content-specific Fixed Income visual concept rather than defaulting "
            "to three cards, four cards, equal columns, KPI tiles, generic SmartArt or a large panel filled "
            "with smaller panels. Consider an editorial narrative, duration/rate curve, maturity spectrum, "
            "credit landscape, conviction ladder, benchmark-relative comparison, scenario map, allocation "
            "architecture, timeline or evidence-led hero metric according to the actual content. Use editable "
            "PowerPoint objects and keep the result suitable for professional investors.\n\n"
            "USER REQUEST — USE THIS EXACT REQUEST AS THE PRIMARY INSTRUCTION:\n"
            "<<<USER_REQUEST>>>\n"
            f"{exact_user_request}\n"
            "<<<END_USER_REQUEST>>>\n\n"
            f"Maximum slides: {slide_count}.\n"
            f"Audience technicality: {audience_level}.\n"
            f"Input files available: {manifest}.\n"
            f"Refinement answers: {answers}.\n"
            f"Attached source screenshots: {json.dumps(screenshot_manifest, ensure_ascii=False)}.\n"
            f"Screenshot count attached to this message: {len(screenshot_files)}.\n\n"
            "FINAL VALIDATION:\n"
            "Return the complete final client-facing PowerPoint, not a plan, proposed plan, outline, "
            "questionnaire, explanation or design brief. Verify that the template was used, Arial is "
            "preferred, the Amundi logo and footer remain intact, all important source facts are preserved, "
            "no text overflows, no objects overlap unintentionally, and no hyperlinks, macros, external "
            "relationships or active content are added."
        )
        _render_loader(
            generation_loader,
            "Analysing source slide",
            "Extracting visible titles, text, figures and visual structure…",
        )
        # Send the frozen request snapshot, including the exact user text and
        # serialized screenshot bytes, to PPT Expert Design Fi in one API turn.
        agent_result = _ppt_designer_call_ai(
            prompt=prompt,
            model_id=model_id,
            screenshot_files=list(
                st.session_state["ppt_designer_generation_request"]["screenshots"]
            ),
        )

        _render_loader(
            generation_loader,
            "Saving generated PowerPoint",
            "Retrieving and validating the complete presentation created by the PPT agent…",
        )
        output_path = _ppt_designer_available_output_path(
            output_dir,
            _ppt_designer_safe_filename(
                "ppt_expert_design_fi"
            ) + ".pptx",
        )

        raw_artifacts = agent_result.get("pptx_artifacts", [])
        if isinstance(raw_artifacts, list) and raw_artifacts:
            selected_artifact = raw_artifacts[-1]
            artifact_data = (
                selected_artifact.get("data")
                if isinstance(selected_artifact, dict)
                else None
            )
            if not isinstance(artifact_data, bytes) or not artifact_data:
                raise RuntimeError(
                    "The PPT agent returned an empty PowerPoint artifact."
                )

            temporary_agent_output = Path(tempfile.gettempdir()) / (
                f"ppt_expert_design_fi_{time.time_ns()}.pptx"
            )
            try:
                temporary_agent_output.write_bytes(artifact_data)
                generated_presentation = Presentation(
                    str(temporary_agent_output)
                )
                slide_count_created = len(generated_presentation.slides)
                if slide_count_created <= 0:
                    raise RuntimeError(
                        "The PPT agent returned a presentation with no slides."
                    )
                shutil.copy2(temporary_agent_output, output_path)
            finally:
                if temporary_agent_output.exists():
                    try:
                        temporary_agent_output.unlink()
                    except OSError:
                        pass
        else:
            slide_count_created = _ppt_designer_build_presentation(
                plan=agent_result,
                output_path=output_path,
            )
        _render_loader(
            generation_loader,
            "Checking overflow and consistency",
            "Validating the complete editable presentation before export…",
        )
        if not output_path.is_file() or output_path.stat().st_size <= 0:
            raise RuntimeError(
                "The PowerPoint builder did not produce a valid output file."
            )
        _render_loader(
            generation_loader,
            "PowerPoint generated successfully",
            f"Created {slide_count_created} slide(s) and saved the complete presentation.",
        )
        time.sleep(0.25)
        generation_loader.empty()
        st.success(f"PPT Designer generated {slide_count_created} slide(s).")
        st.markdown(
            f'<div class="tools-path">{html.escape(str(output_path))}</div>',
            unsafe_allow_html=True,
        )
        st.download_button(
            "Download generated PowerPoint",
            data=output_path.read_bytes(),
            file_name=output_path.name,
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation",
            key="ppt_designer_download",
        )
    except Exception as exc:
        generation_loader.empty()
        if PPT_DESIGNER_AGENT_ACCESS_MESSAGE in str(exc):
            st.error(PPT_DESIGNER_AGENT_ACCESS_MESSAGE)
        else:
            st.error("PPT Designer generation failed.")
            st.exception(exc)

'''

TOOLS: dict[str, dict[str, str]] = {
    "PPT Footer Harmonizer": {
        "description": (
            "Standardize PowerPoint footers while preserving the original "
            "presentation and creating a complete audit report."
        ),
        "icon": "▣",
    },
    "Translator": {
        "description": (
            "Translate PowerPoint through the official EXPORTER.bas and "
            "IMPORTER.bas VBA workflow with ALTO handling the exported text."
        ),
        "icon": "文",
    },
}


TRANSLATE_LOGO_PATH = Path(
    os.environ.get(
        "TOOLS_TRANSLATE_LOGO_PATH",
        r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\logo\\Translate.png",
    )
)

TRANSLATOR_PROJECT_DIR = Path(__file__).resolve().parent
TRANSLATOR_EXPORTER_BAS = Path(
    os.environ.get(
        "TRANSLATOR_EXPORTER_BAS",
        r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\data\\TRANSLATOR\\EXPORTER.bas",
    )
)
TRANSLATOR_IMPORTER_BAS = Path(
    os.environ.get(
        "TRANSLATOR_IMPORTER_BAS",
        r"P:\\IDT\\FIXED INCOME PLATFORM\\ECHANGES\\DASHBOARD\\data\\TRANSLATOR\\IMPORTER.bas",
    )
)


@dataclass
class TranslationBlock:
    block_id: str
    slide_index: int
    shape_path: tuple[int, ...]
    kind: str
    text: str
    row_index: int = 0
    column_index: int = 0
    chart_index: int = 0
    chart_part: str = ""


def _translator_logo_data_uri() -> str:
    if not TRANSLATE_LOGO_PATH.is_file():
        return ""
    try:
        encoded = base64.b64encode(
            TRANSLATE_LOGO_PATH.read_bytes()
        ).decode("ascii")
    except OSError:
        return ""
    return f"data:image/png;base64,{encoded}"


def _translator_shape_at(
    slide: Any,
    shape_path: tuple[int, ...],
) -> Any:
    shape = slide.shapes[shape_path[0] - 1]
    for child_index in shape_path[1:]:
        shape = shape.shapes[child_index - 1]
    return shape


def _translator_slide_index(slide: Any) -> int:
    presentation = slide.part.package.presentation_part.presentation
    for slide_index, candidate in enumerate(
        presentation.slides,
        start=1,
    ):
        if candidate.slide_id == slide.slide_id:
            return slide_index
    return 0


def _translator_add_block(
    blocks: list[TranslationBlock],
    slide: Any,
    shape_path: tuple[int, ...],
    kind: str,
    text: str,
    *,
    row_index: int = 0,
    column_index: int = 0,
    chart_index: int = 0,
    chart_part: str = "",
) -> None:
    clean_text = str(text or "").strip()
    if not clean_text:
        return

    suffix = ""
    if kind == "table":
        suffix = f"_R{row_index}C{column_index}"
    elif kind == "chart_title":
        suffix = "_CHART_TITLE"
    elif kind == "chart_axis":
        suffix = f"_CHART_AXIS_{chart_part}"
    elif kind == "chart_series":
        suffix = f"_CHART_SERIES_{chart_index}"

    blocks.append(
        TranslationBlock(
            block_id=(
                f"S{slide.slide_id}_P"
                f"{'_'.join(map(str, shape_path))}{suffix}"
            ),
            slide_index=_translator_slide_index(slide),
            shape_path=shape_path,
            kind=kind,
            text=clean_text,
            row_index=row_index,
            column_index=column_index,
            chart_index=chart_index,
            chart_part=chart_part,
        )
    )


def _translator_collect_shape(
    slide: Any,
    shape: Any,
    shape_path: tuple[int, ...],
    blocks: list[TranslationBlock],
) -> None:
    if getattr(shape, "shape_type", None) == 6 and hasattr(shape, "shapes"):
        for child_index, child in enumerate(shape.shapes, start=1):
            _translator_collect_shape(
                slide,
                child,
                (*shape_path, child_index),
                blocks,
            )
        return

    if getattr(shape, "has_table", False):
        for row_index, row in enumerate(shape.table.rows, start=1):
            for column_index, cell in enumerate(row.cells, start=1):
                _translator_add_block(
                    blocks,
                    slide,
                    shape_path,
                    "table",
                    cell.text,
                    row_index=row_index,
                    column_index=column_index,
                )
        return

    if getattr(shape, "has_text_frame", False):
        _translator_add_block(
            blocks,
            slide,
            shape_path,
            "shape",
            shape.text,
        )

    if getattr(shape, "has_chart", False):
        chart = shape.chart
        if getattr(chart, "has_title", False):
            _translator_add_block(
                blocks,
                slide,
                shape_path,
                "chart_title",
                chart.chart_title.text,
            )
        for axis_name, axis in (
            ("X", getattr(chart, "category_axis", None)),
            ("Y", getattr(chart, "value_axis", None)),
        ):
            if axis is not None and getattr(axis, "has_title", False):
                _translator_add_block(
                    blocks,
                    slide,
                    shape_path,
                    "chart_axis",
                    axis.axis_title.text,
                    chart_part=axis_name,
                )
        for chart_index, series in enumerate(chart.series, start=1):
            _translator_add_block(
                blocks,
                slide,
                shape_path,
                "chart_series",
                series.name,
                chart_index=chart_index,
            )


def _translator_extract_blocks(path: Path) -> list[TranslationBlock]:
    presentation = Presentation(str(path))
    blocks: list[TranslationBlock] = []
    for slide in presentation.slides:
        for shape_index, shape in enumerate(slide.shapes, start=1):
            _translator_collect_shape(
                slide,
                shape,
                (shape_index,),
                blocks,
            )
    return blocks


def _translator_parse_json_response(text: str) -> dict[str, str]:
    cleaned = str(text or "").strip()
    fenced = re.search(
        r"```(?:json)?\\s*(.*?)\\s*```",
        cleaned,
        flags=re.IGNORECASE | re.DOTALL,
    )
    if fenced:
        cleaned = fenced.group(1).strip()

    object_match = re.search(r"\\{[\\s\\S]*\\}", cleaned)
    if object_match:
        cleaned = object_match.group(0)

    payload = json.loads(cleaned, strict=False)
    if isinstance(payload, dict) and isinstance(payload.get("translations"), dict):
        payload = payload["translations"]
    if not isinstance(payload, dict):
        raise ValueError("ALTO returned an invalid translation payload.")
    return {
        str(block_id): str(value)
        for block_id, value in payload.items()
    }


def _translator_translate_batch(
    client: AltoStudioClient,
    conversation_id: str,
    model_id: int,
    source_language: str,
    target_language: str,
    batch: list[TranslationBlock],
) -> dict[str, str]:
    source_text = "\\n\\n".join(
        (
            f"BLOCK_ID={block.block_id}\\n"
            f"SOURCE_TEXT=\\n{block.text}"
        )
        for block in batch
    )

    prompt = (
        f"Translate the following PowerPoint text from {source_language} "
        f"to {target_language}. Return exactly one JSON object mapping "
        "each BLOCK_ID to its translated text. Do not add Markdown or "
        "explanations. Preserve numbers, dates, URLs, ISINs, acronyms, "
        "line breaks and placeholders. Keep wording concise enough for "
        "the original layout.\\n\\n"
        f"{source_text}"
    )

    payload = _build_run_payload(
        conversation_id=conversation_id,
        model_id=model_id,
        user_text=prompt,
        attachments=[],
        agent_uid=None,
        temperature=0.0,
        reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
        use_memory=False,
        system_prompt=(
            "You translate PowerPoint content accurately. "
            "Return valid JSON only. Preserve the original block IDs, "
            "numbers, dates, URLs, ISINs, acronyms and formatting markers."
        ),
    )

    response_text = ""
    for event in client.stream_conversation(
        conversation_id=conversation_id,
        payload=payload,
    ):
        if str(event.get("type") or "") == "TEXT_MESSAGE_CONTENT":
            response_text += str(event.get("delta") or "")

    translations = _translator_parse_json_response(response_text)
    missing = [
        block.block_id
        for block in batch
        if block.block_id not in translations
    ]
    if missing:
        raise ValueError(
            "ALTO did not return all requested blocks: "
            + ", ".join(missing[:5])
        )
    return translations


def _translator_set_chart_series_name(
    series: Any,
    translated_text: str,
) -> None:
    """Update a python-pptx chart series name through its XML element."""
    series_element = series._element
    tx_element = series_element.find(qn("c:tx"))

    if tx_element is None:
        tx_element = OxmlElement("c:tx")
        series_element.insert(0, tx_element)

    string_reference = tx_element.find(qn("c:strRef"))
    if string_reference is not None:
        string_cache = string_reference.find(qn("c:strCache"))
        if string_cache is None:
            string_cache = OxmlElement("c:strCache")
            string_reference.append(string_cache)

        values = string_cache.findall(qn("c:pt"))
        if values:
            for point in values:
                value_element = point.find(qn("c:v"))
                if value_element is None:
                    value_element = OxmlElement("c:v")
                    point.append(value_element)
                value_element.text = translated_text
        else:
            point = OxmlElement("c:pt")
            point.set("idx", "0")
            value_element = OxmlElement("c:v")
            value_element.text = translated_text
            point.append(value_element)
            string_cache.append(point)
        return

    string_reference = OxmlElement("c:strRef")
    string_cache = OxmlElement("c:strCache")
    point = OxmlElement("c:pt")
    point.set("idx", "0")
    value_element = OxmlElement("c:v")
    value_element.text = translated_text
    point.append(value_element)
    string_cache.append(point)
    string_reference.append(string_cache)
    tx_element.append(string_reference)


def _translator_copy_font_format(source_run: Any, target_run: Any) -> None:
    """Copy the source run formatting without changing the slide geometry."""
    try:
        target_run.font.name = source_run.font.name
    except Exception:
        pass
    try:
        target_run.font.size = source_run.font.size
    except Exception:
        pass
    try:
        target_run.font.bold = source_run.font.bold
    except Exception:
        pass
    try:
        target_run.font.italic = source_run.font.italic
    except Exception:
        pass
    try:
        target_run.font.underline = source_run.font.underline
    except Exception:
        pass
    try:
        target_run.font.language_id = source_run.font.language_id
    except Exception:
        pass
    try:
        if source_run.font.color.type is not None:
            if source_run.font.color.rgb is not None:
                target_run.font.color.rgb = source_run.font.color.rgb
            elif source_run.font.color.theme_color is not None:
                target_run.font.color.theme_color = source_run.font.color.theme_color
    except Exception:
        pass


def _translator_copy_paragraph_format(source_paragraph: Any, target_paragraph: Any) -> None:
    """Preserve paragraph alignment, indentation and spacing."""
    for attribute in (
        "alignment",
        "level",
        "line_spacing",
        "space_before",
        "space_after",
        "left_margin",
        "right_margin",
        "first_line_indent",
    ):
        try:
            setattr(
                target_paragraph,
                attribute,
                getattr(source_paragraph, attribute),
            )
        except Exception:
            pass


def _translator_apply_text_preserving_format(
    text_frame: Any,
    translated_text: str,
) -> None:
    """Replace text while retaining the original PowerPoint formatting."""
    if text_frame is None:
        return

    original_paragraphs = list(text_frame.paragraphs)
    source_paragraph = (
        original_paragraphs[0]
        if original_paragraphs
        else None
    )
    source_run = (
        source_paragraph.runs[0]
        if source_paragraph is not None and source_paragraph.runs
        else None
    )

    translated_lines = str(translated_text or "").split("\n") or [""]

    try:
        text_frame.word_wrap = True
    except Exception:
        pass

    try:
        from pptx.enum.text import MSO_AUTO_SIZE
        text_frame.auto_size = MSO_AUTO_SIZE.TEXT_TO_FIT_SHAPE
    except Exception:
        pass

    text_frame.clear()

    for line_index, line in enumerate(translated_lines):
        paragraph = (
            text_frame.paragraphs[0]
            if line_index == 0
            else text_frame.add_paragraph()
        )

        if source_paragraph is not None:
            _translator_copy_paragraph_format(
                source_paragraph,
                paragraph,
            )

        run = paragraph.add_run()
        run.text = line

        if source_run is not None:
            _translator_copy_font_format(
                source_run,
                run,
            )


def _translator_apply_blocks(
    presentation: Any,
    blocks: list[TranslationBlock],
    translations: dict[str, str],
) -> None:
    for block in blocks:
        translated_text = translations.get(block.block_id)
        if translated_text is None:
            continue

        slide = presentation.slides[block.slide_index - 1]
        shape = _translator_shape_at(slide, block.shape_path)

        if block.kind == "shape":
            _translator_apply_text_preserving_format(
                shape.text_frame,
                translated_text,
            )
        elif block.kind == "table":
            cell = shape.table.cell(
                block.row_index - 1,
                block.column_index - 1,
            )
            _translator_apply_text_preserving_format(
                cell.text_frame,
                translated_text,
            )
        elif block.kind == "chart_title":
            _translator_apply_text_preserving_format(
                shape.chart.chart_title.text_frame,
                translated_text,
            )
        elif block.kind == "chart_axis":
            axis = (
                shape.chart.category_axis
                if block.chart_part == "X"
                else shape.chart.value_axis
            )
            if getattr(axis, "has_title", False):
                _translator_apply_text_preserving_format(
                    axis.axis_title.text_frame,
                    translated_text,
                )
        elif block.kind == "chart_series":
            _translator_set_chart_series_name(
                shape.chart.series[block.chart_index - 1],
                translated_text,
            )


def _translator_model_options() -> tuple[list[str], dict[str, int]]:
    token, _ = get_local_alto_token()
    if not token:
        return [], {}

    cached_models = st.session_state.get(
        "_translator_models",
    )
    cached_model_ids = st.session_state.get(
        "_translator_model_ids",
    )

    if isinstance(cached_models, list) and isinstance(cached_model_ids, dict):
        return cached_models, cached_model_ids

    client = AltoStudioClient(token)
    default_model = client.get_default_model()
    models = client.list_models(default_model)
    model_ids = {
        model.name: model.id
        for model in models
    }
    model_names = list(model_ids)

    preferred_name = next(
        (
            name
            for name in model_names
            if "5.6" in name.casefold()
            and "terra" in name.casefold()
        ),
        model_names[0] if model_names else "",
    )

    st.session_state["_translator_models"] = model_names
    st.session_state["_translator_model_ids"] = model_ids
    st.session_state.setdefault(
        "translator_model_name",
        preferred_name,
    )

    return model_names, model_ids


def _translator_file_text(path: Path) -> str:
    try:
        return path.read_text(encoding="utf-8-sig")
    except UnicodeDecodeError:
        return path.read_text(encoding="cp1252")


def _translator_parse_export_blocks(export_text: str) -> list[TranslationBlock]:
    blocks: list[TranslationBlock] = []
    pattern = re.compile(
        r"BLOCK_ID=(?P<block_id>[^\r\n]+).*?"
        r"SLIDE_INDEX=(?P<slide_index>\d+).*?"
        r"<<<SOURCE_TEXT>>>\s*"
        r"(?P<text>.*?)\s*"
        r"<<<SOURCE_TEXT_END>>>",
        flags=re.IGNORECASE | re.DOTALL,
    )

    for match in pattern.finditer(export_text):
        text = match.group("text").strip()
        if not text:
            continue
        blocks.append(
            TranslationBlock(
                block_id=match.group("block_id").strip(),
                slide_index=int(match.group("slide_index")),
                shape_path=(),
                kind="exported_text",
                text=text,
            )
        )

    if not blocks:
        raise ValueError(
            "EXPORTER.bas did not produce any translatable text block."
        )

    return blocks


def _translator_handle_native_dialog(
    source_language: str,
    target_language: str,
) -> bool:
    if win32gui is None or win32con is None:
        return False

    target_titles = (
        "source language",
        "target language",
        "missing translation targets",
        "cibles de traduction manquantes",
        "translation export complete",
        "translation import complete",
        "translation import completed",
        "exportation de la traduction terminée",
        "importation de la traduction terminée",
    )
    windows: list[int] = []

    def collect(hwnd: int, _: Any) -> None:
        try:
            title = str(win32gui.GetWindowText(hwnd) or "").casefold()
            if any(target in title for target in target_titles):
                windows.append(hwnd)
        except Exception:
            pass

    try:
        win32gui.EnumWindows(collect, None)
    except Exception:
        return False

    handled = False

    for hwnd in windows:
        try:
            title = str(win32gui.GetWindowText(hwnd) or "").casefold()
            children: list[int] = []
            win32gui.EnumChildWindows(
                hwnd,
                lambda child, _: children.append(child),
                None,
            )

            if "source language" in title:
                value = source_language
            elif "target language" in title:
                value = target_language
            else:
                value = ""

            if value:
                edit = next(
                    (
                        child
                        for child in children
                        if str(win32gui.GetClassName(child)).casefold() == "edit"
                    ),
                    None,
                )
                if edit is None:
                    continue
                win32gui.SetWindowText(edit, value)

            labels = (
                ("yes", "oui")
                if "missing translation" in title
                or "cibles de traduction" in title
                else ("ok", "okay", "valider")
            )

            for child in children:
                if str(win32gui.GetClassName(child)).casefold() != "button":
                    continue
                button_text = str(win32gui.GetWindowText(child) or "").casefold()
                if any(label in button_text for label in labels):
                    win32gui.SendMessage(child, win32con.BM_CLICK, 0, 0)
                    handled = True
                    break
        except Exception:
            continue

    return handled


def _translator_vba_answer_dialogs(
    application: Any,
    source_language: str,
    target_language: str,
    stop_event: threading.Event | None = None,
) -> None:
    """Automatically close every dialog raised by EXPORTER/IMPORTER.bas."""
    del application

    if win32gui is None or win32con is None:
        return

    handled_windows: set[int] = set()
    deadline = time.time() + 900

    while (
        stop_event is None or not stop_event.is_set()
    ) and time.time() < deadline:
        windows: list[int] = []

        try:
            win32gui.EnumWindows(
                lambda hwnd, _: windows.append(hwnd),
                None,
            )
        except Exception:
            time.sleep(0.25)
            continue

        for hwnd in windows:
            try:
                if not win32gui.IsWindow(hwnd):
                    continue

                title = str(
                    win32gui.GetWindowText(hwnd) or ""
                ).strip().casefold()

                children: list[int] = []
                win32gui.EnumChildWindows(
                    hwnd,
                    lambda child, _: children.append(child),
                    None,
                )

                edit_controls = [
                    child
                    for child in children
                    if str(
                        win32gui.GetClassName(child) or ""
                    ).casefold() == "edit"
                ]

                button_controls = [
                    child
                    for child in children
                    if str(
                        win32gui.GetClassName(child) or ""
                    ).casefold() == "button"
                ]

                if "source language" in title:
                    if edit_controls and source_language:
                        win32gui.SetWindowText(
                            edit_controls[0],
                            source_language,
                        )
                    for button in button_controls:
                        button_text = str(
                            win32gui.GetWindowText(button) or ""
                        ).casefold()
                        if button_text in {"ok", "okay", "valider"}:
                            win32gui.SendMessage(
                                button,
                                win32con.BM_CLICK,
                                0,
                                0,
                            )
                            break
                    continue

                if "target language" in title:
                    if edit_controls and target_language:
                        win32gui.SetWindowText(
                            edit_controls[0],
                            target_language,
                        )
                    for button in button_controls:
                        button_text = str(
                            win32gui.GetWindowText(button) or ""
                        ).casefold()
                        if button_text in {"ok", "okay", "valider"}:
                            win32gui.SendMessage(
                                button,
                                win32con.BM_CLICK,
                                0,
                                0,
                            )
                            break
                    continue

                is_missing_target = any(
                    marker in title
                    for marker in (
                        "missing translation targets",
                        "cibles de traduction manquantes",
                    )
                )
                is_completion = any(
                    marker in title
                    for marker in (
                        "translation export complete",
                        "translation import complete",
                        "translation import completed",
                        "exportation de la traduction terminée",
                        "importation de la traduction terminée",
                    )
                )

                if not is_missing_target and not is_completion:
                    continue

                if hwnd in handled_windows:
                    continue

                preferred_labels = (
                    {"yes", "oui"}
                    if is_missing_target
                    else {"ok", "okay", "valider"}
                )

                clicked = False
                for button in button_controls:
                    button_text = str(
                        win32gui.GetWindowText(button) or ""
                    ).casefold().strip()
                    if button_text in preferred_labels:
                        win32gui.SendMessage(
                            button,
                            win32con.BM_CLICK,
                            0,
                            0,
                        )
                        clicked = True
                        break

                if not clicked and button_controls:
                    win32gui.SendMessage(
                        button_controls[0],
                        win32con.BM_CLICK,
                        0,
                        0,
                    )

                handled_windows.add(hwnd)

            except Exception:
                continue

        time.sleep(0.20)


def _translator_translate_export_batch(
    client: AltoStudioClient,
    conversation_id: str,
    model_id: int,
    source_language: str,
    target_language: str,
    batch: list[TranslationBlock],
) -> dict[str, str]:
    source_text = "\n\n".join(
        f"BLOCK_ID={block.block_id}\n"
        f"SLIDE_INDEX={block.slide_index}\n"
        "<<<SOURCE_TEXT>>>\n"
        f"{block.text}\n"
        "<<<SOURCE_TEXT_END>>>"
        for block in batch
    )

    prompt = (
        f"Translate the following PowerPoint export from {source_language} "
        f"to {target_language}. Return exactly one JSON object whose keys "
        "are the exact BLOCK_ID values and whose values are the translated "
        "texts. Do not add Markdown or explanations. Preserve numbers, "
        "dates, URLs, ISINs, acronyms, paragraph breaks and "
        "[[SOFT_LINE_BREAK]] markers. Keep official names and technical "
        "identifiers unchanged. Keep wording concise enough for the original "
        "PowerPoint layout.\n\n"
        f"{source_text}"
    )

    payload = _build_run_payload(
        conversation_id=conversation_id,
        model_id=model_id,
        user_text=prompt,
        attachments=[],
        agent_uid=None,
        temperature=0.0,
        reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
        use_memory=False,
        system_prompt=(
            "Translate PowerPoint export blocks accurately. Return valid JSON only."
        ),
    )

    response_text = ""
    for event in client.stream_conversation(
        conversation_id=conversation_id,
        payload=payload,
    ):
        if str(event.get("type") or "") == "TEXT_MESSAGE_CONTENT":
            response_text += str(event.get("delta") or "")

    translations = _translator_parse_json_response(response_text)
    missing = [
        block.block_id
        for block in batch
        if block.block_id not in translations
    ]
    if missing:
        raise ValueError(
            "ALTO did not return all requested blocks: "
            + ", ".join(missing[:5])
        )
    return translations


def _translator_write_translation_file(
    path: Path,
    blocks: list[TranslationBlock],
    translations: dict[str, str],
) -> None:
    lines: list[str] = []
    for block in blocks:
        translated = translations.get(block.block_id)
        if translated is None:
            continue
        lines.extend(
            [
                f"BLOCK_ID={block.block_id}",
                "<<<TARGET_TEXT>>>",
                translated,
                "<<<TARGET_TEXT_END>>>",
                "",
            ]
        )
    lines.append("<<<TRANSLATION_COMPLETE>>>")
    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def _translator_enable_vba_project_access() -> None:
    """
    Enables AccessVBOM for the current Windows user before PowerPoint starts.

    PowerPoint exposes VBProject through COM only when AccessVBOM is enabled.
    A policy-controlled Office value is never overwritten. The user-level
    value is written and read back so the caller receives an actionable error
    before attempting presentation.VBProject.
    """
    if os.name != "nt":
        raise RuntimeError(
            "VBA translation requires Windows PowerPoint."
        )

    if os.environ.get(
        "TOOLS_ENABLE_VBA_ACCESS",
        "1",
    ) != "1":
        return

    try:
        import winreg
    except ImportError as exc:
        raise RuntimeError(
            "Windows Registry access is unavailable."
        ) from exc

    office_versions = ("16.0", "15.0", "14.0", "12.0")
    configured_version: str | None = None

    try:
        for office_version in office_versions:
            policy_path = (
                f"Software\\Policies\\Microsoft\\Office\\"
                f"{office_version}\\PowerPoint\\Security"
            )

            try:
                with winreg.OpenKey(
                    winreg.HKEY_CURRENT_USER,
                    policy_path,
                    0,
                    winreg.KEY_READ,
                ) as policy_key:
                    policy_value, _ = winreg.QueryValueEx(
                        policy_key,
                        "AccessVBOM",
                    )

                if int(policy_value) != 1:
                    raise PermissionError(
                        "AccessVBOM is disabled by an Office policy."
                    )

                configured_version = office_version
                break

            except FileNotFoundError:
                pass

            user_path = (
                f"Software\\Microsoft\\Office\\"
                f"{office_version}\\PowerPoint\\Security"
            )

            try:
                with winreg.CreateKeyEx(
                    winreg.HKEY_CURRENT_USER,
                    user_path,
                    0,
                    winreg.KEY_SET_VALUE,
                ) as security_key:
                    winreg.SetValueEx(
                        security_key,
                        "AccessVBOM",
                        0,
                        winreg.REG_DWORD,
                        1,
                    )

                    value, _ = winreg.QueryValueEx(
                        security_key,
                        "AccessVBOM",
                    )

                if int(value) == 1:
                    configured_version = office_version
                    break

            except PermissionError:
                # AccessVBOM may be controlled by an organisation policy or
                # the registry may be read-only. In that case, do not fail
                # before PowerPoint itself checks VBProject access. The COM
                # access check below will provide the actionable error.
                return
            except OSError:
                continue

        if configured_version is None:
            # The registry could not be modified, but PowerPoint may already
            # have AccessVBOM enabled. Let the VBProject access check decide.
            return

    except PermissionError as exc:
        raise RuntimeError(
            "PowerPoint VBA access is blocked by the Office Trust Center "
            "or by an organisation policy. Enable 'Trust access to the VBA "
            "project object model' in PowerPoint, then fully close and "
            "restart PowerPoint before retrying."
        ) from exc
    except OSError as exc:
        raise RuntimeError(
            "Unable to configure PowerPoint VBA project access. Ask IT to "
            "enable 'Trust access to the VBA project object model'."
        ) from exc


def _translator_vba_translate(
    input_path: Path,
    output_path: Path,
    source_language: str,
    target_language: str,
    model_id: int,
    client: AltoStudioClient,
    loader: Any,
) -> int:
    if pythoncom is None or win32com.client is None:
        raise RuntimeError("PowerPoint translation requires pywin32 on Windows.")
    if not TRANSLATOR_EXPORTER_BAS.is_file() or not TRANSLATOR_IMPORTER_BAS.is_file():
        raise FileNotFoundError(
            "EXPORTER.bas or IMPORTER.bas was not found in data/TRANSLATOR."
        )

    temporary_dir = Path(tempfile.mkdtemp(prefix="ppt_translator_"))
    working_source = temporary_dir / input_path.name
    working_pptm = temporary_dir / f"{input_path.stem}_working.pptm"
    shutil.copy2(input_path, working_source)
    application = None
    presentation = None

    try:
        pythoncom.CoInitialize()
        _render_loader(
            loader,
            "Preparing PowerPoint VBA access",
            "Enabling the current-user Office Trust Center setting…",
        )
        _translator_enable_vba_project_access()
        _render_loader(
            loader,
            "Starting PowerPoint translation",
            "Launching PowerPoint and preparing the working copy…",
        )
        application = win32com.client.DispatchEx("PowerPoint.Application")

        # Certaines installations PowerPoint refusent toute modification de
        # Application.Visible. On ne tente donc plus de masquer la fenêtre :
        # PowerPoint conserve son état natif et le loader Streamlit continue
        # d'afficher la progression du traitement.
        application.DisplayAlerts = 0
        _render_loader(
            loader,
            "Opening PowerPoint",
            "Opening the source presentation in the background when supported…",
        )

        # Ouvrir avec l'extension réelle. Renommer directement un .pptx
        # en .pptm provoque l'erreur Presentations.Open.
        presentation = application.Presentations.Open(
            str(working_source), False, False, False
        )

        if input_path.suffix.casefold() != ".pptm":
            _render_loader(
                loader,
                "Preparing macro-enabled working copy",
                "Converting the temporary presentation to a valid .pptm file…",
            )
            presentation.SaveAs(
                str(working_pptm),
                25,
            )
            presentation.Close()
            presentation = application.Presentations.Open(
                str(working_pptm), False, False, False
            )
        else:
            working_pptm = working_source

        _render_loader(
            loader,
            "Checking PowerPoint VBA access",
            "Verifying that PowerPoint allows programmatic VBA import…",
        )

        try:
            project = presentation.VBProject
        except Exception as exc:
            raise RuntimeError(
                "PowerPoint denied access to VBProject. The Office Trust "
                "Center setting 'Trust access to the VBA project object "
                "model' must be enabled, and all PowerPoint processes must "
                "be fully closed before retrying. If the setting is reset "
                "or unavailable, it is enforced by an organisation policy "
                "and must be enabled by IT."
            ) from exc

        project.VBComponents.Import(str(TRANSLATOR_EXPORTER_BAS))
        project.VBComponents.Import(str(TRANSLATOR_IMPORTER_BAS))

        _render_loader(
            loader,
            "Exporting PowerPoint text",
            "Scanning editable text, tables, SmartArt and charts…",
        )
        dialog_thread = threading.Thread(
            target=_translator_vba_answer_dialogs,
            args=(application, source_language, target_language),
            daemon=True,
        )
        dialog_thread.start()
        application.Run("EXPORTER.ExportPresentationTextForTranslation")
        dialog_thread.join(timeout=2.0)

        export_file = temporary_dir / f"{working_pptm.stem}_TRANSLATION_EXPORT.txt"
        translated_file = temporary_dir / "TRANSLATED_VERSION.txt"
        if not export_file.is_file():
            raise FileNotFoundError("EXPORTER.bas did not create the translation export.")

        blocks = _translator_parse_export_blocks(
            _translator_file_text(export_file)
        )
        batches: list[list[TranslationBlock]] = []
        current_batch: list[TranslationBlock] = []
        current_slides: set[int] = set()
        for block in blocks:
            if block.slide_index not in current_slides and len(current_slides) >= 15:
                batches.append(current_batch)
                current_batch = []
                current_slides = set()
            current_batch.append(block)
            current_slides.add(block.slide_index)
        if current_batch:
            batches.append(current_batch)

        default_model = client.get_default_model()
        model_id = model_id or _preferred_model_id(
            client.list_models(default_model),
            default_model,
        )
        conversation = client.create_conversation(
            name="PowerPoint Translator — VBA export/import",
            agent_uid=None,
            selected_model_id=model_id,
            temperature=0.0,
            reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
            use_memory=False,
            system_prompt="Translate EXPORTER.bas blocks and return JSON only.",
        )
        conversation_id = str(conversation["id"])
        translations: dict[str, str] = {}
        for index, batch in enumerate(batches, start=1):
            _render_loader(
                loader,
                "Translating PowerPoint",
                f"Batch {index} / {len(batches)} · {len(translations)} / {len(blocks)} blocks completed",
            )
            translations.update(
                _translator_translate_export_batch(
                    client,
                    conversation_id,
                    model_id,
                    source_language,
                    target_language,
                    batch,
                )
            )

        _translator_write_translation_file(
            translated_file,
            blocks,
            translations,
        )
        _render_loader(
            loader,
            "Importing translated PowerPoint",
            "Running IMPORTER.bas and creating the translated presentation…",
        )
        application.Run("IMPORTER.ImportTranslations")
        imported_pptm = _translator_find_imported_presentation(
            working_directory=temporary_dir,
            requested_output=output_path,
            working_presentation=working_pptm,
        )
        if imported_pptm is None:
            raise FileNotFoundError(
                "IMPORTER.bas completed, but no translated .pptm was found "
                f"in {temporary_dir} and the requested output was not created: "
                f"{output_path}"
            )
        output_path.parent.mkdir(parents=True, exist_ok=True)
        if imported_pptm.resolve() != output_path.resolve():
            shutil.copy2(imported_pptm, output_path)
        return len(translations)
    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass
        if application is not None:
            try:
                application.DisplayAlerts = 1
                application.Quit()
            except Exception:
                pass
        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass
        shutil.rmtree(temporary_dir, ignore_errors=True)


def _render_translator_vba() -> None:
    logo_uri = _translator_logo_data_uri()
    logo_html = (
        f'<img class="tools-tool-logo" src="{logo_uri}" alt="Translator logo">'
        if logo_uri
        else '<div class="tools-card-icon tools-card-icon-large">文</div>'
    )

    st.markdown(
        f"""
<div class="tools-tool-header-card">
  <div class="tools-tool-header-main">
    {logo_html}
    <div class="tools-tool-header-copy">
      <div class="tools-card-title">Translator</div>
      <div class="tools-card-text">
        Translate PowerPoint content through the existing VBA exporter/importer
        workflow, with ALTO translation handled directly in the dashboard.
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    languages = [
        "English",
        "French",
        "German",
        "Spanish",
        "Italian",
        "Portuguese",
        "Dutch",
        "Japanese",
        "Chinese",
        "Korean",
    ]

    model_names, model_ids = _translator_model_options()

    with st.form("tools_translator_vba_form", clear_on_submit=False):
        input_path_text = st.text_input(
            "PowerPoint input path",
            placeholder=r"P:\\path\\presentation.pptx",
            key="translator_vba_input_path",
            help="The source presentation is copied and never modified.",
        )
        output_path_text = st.text_input(
            "Output PowerPoint path",
            placeholder="Empty = create the translated copy beside the input",
            key="translator_vba_output_path",
        )
        source_language = st.selectbox(
            "Source language",
            languages,
            index=languages.index("English"),
            key="translator_vba_source_language",
        )
        target_language = st.selectbox(
            "Target language",
            languages,
            index=languages.index("French"),
            key="translator_vba_target_language",
        )
        translator_model_name = st.selectbox(
            "AI translation model",
            options=model_names,
            index=(
                next(
                    (
                        index
                        for index, name in enumerate(model_names)
                        if name.casefold() == "gpt-5.6-terra"
                    ),
                    0,
                )
                if model_names
                else 0
            ),
            key="translator_vba_model_name",
            disabled=not bool(model_names),
        )
        submitted = st.form_submit_button(
            "Translate PowerPoint",
            type="primary",
            use_container_width=True,
        )

    if not submitted:
        return

    input_path = Path(clean_pasted_path(input_path_text))
    if not input_path.is_file() or input_path.suffix.casefold() not in {".pptx", ".pptm"}:
        st.error("Select an existing .pptx or .pptm presentation.")
        return

    token, _ = get_local_alto_token()
    if not token:
        st.error(
            "Configure the ALTO Studio token in AI Assistant before using Translator."
        )
        return

    output_path = (
        Path(clean_pasted_path(output_path_text))
        if output_path_text.strip()
        else input_path.with_name(
            f"{input_path.stem}_{target_language}_translated.pptm"
        )
    )

    loader = st.empty()
    loader.markdown(
        '<div id="tools-translation-loader" style="height:1px;scroll-margin-top:1rem;"></div>',
        unsafe_allow_html=True,
    )
    _scroll_to_tools_loader()

    try:
        client = AltoStudioClient(token)
        model_id = model_ids.get(translator_model_name)
        if model_id is None:
            default_model = client.get_default_model()
            model_id = _preferred_model_id(
                client.list_models(default_model),
                default_model,
            )

        translated_count = _translator_vba_translate(
            input_path=input_path,
            output_path=output_path,
            source_language=source_language,
            target_language=target_language,
            model_id=model_id,
            client=client,
            loader=loader,
        )
    except Exception as exc:
        loader.empty()
        st.error("PowerPoint translation failed.")
        st.exception(exc)
        return

    loader.empty()
    st.success(
        f"Translation completed: {translated_count} text blocks processed."
    )
    st.markdown(
        f'<div class="tools-path">{html.escape(str(output_path))}</div>',
        unsafe_allow_html=True,
    )


def _translator_run_vba_macro(
    *,
    input_path: Path,
    working_path: Path,
    bas_path: Path,
    macro_name: str,
    loader: Any,
    title: str,
    detail: str,
    answer_dialogs: tuple[str, str] | None = None,
    macro_arguments: tuple[Any, ...] = (),
    **_: Any,
) -> None:
    if pythoncom is None or win32com.client is None:
        raise RuntimeError(
            "PowerPoint VBA translation requires pywin32 on Windows."
        )

    if not bas_path.is_file():
        raise FileNotFoundError(
            f"VBA module not found: {bas_path}"
        )

    powerpoint = None
    presentation = None

    try:
        pythoncom.CoInitialize()
        _render_loader(loader, title, detail)
        _translator_enable_vba_project_access()

        powerpoint = win32com.client.DispatchEx(
            "PowerPoint.Application"
        )
        powerpoint.DisplayAlerts = 0
        try:
            powerpoint.Visible = False
        except Exception:
            pass

        # Open the source with its real extension. PowerPoint rejects a
        # .pptx file that was only renamed to .pptm because the OOXML content
        # type does not match the filename extension.
        presentation = powerpoint.Presentations.Open(
            str(input_path),
            False,
            False,
            False,
        )

        # Convert through PowerPoint.SaveAs. The .pptm must then be closed
        # and reopened with its matching extension before importing VBA.
        if (
            input_path.suffix.casefold() != ".pptm"
            or input_path.resolve() != working_path.resolve()
        ):
            _render_loader(
                loader,
                "Preparing macro-enabled working copy",
                "Converting the presentation to a valid .pptm file…",
            )
            presentation.SaveAs(
                str(working_path),
                25,
            )
            presentation.Close()
            presentation = powerpoint.Presentations.Open(
                str(working_path),
                False,
                False,
                True,
            )

        time.sleep(0.5)

        try:
            project = presentation.VBProject
        except Exception as exc:
            raise RuntimeError(
                "PowerPoint denied VBA project access. Enable "
                "'Trust access to the VBA project object model' in "
                "PowerPoint Trust Center, then restart PowerPoint."
            ) from exc

        project.VBComponents.Import(str(bas_path))

        dialog_stop_event = threading.Event()
        dialog_thread = threading.Thread(
            target=_translator_vba_answer_dialogs,
            args=(
                powerpoint,
                *(answer_dialogs or ("", "")),
                dialog_stop_event,
            ),
            daemon=True,
        )
        dialog_thread.start()

        _render_loader(
            loader,
            title,
            detail,
        )

        # EXPORTER.bas relies on ActivePresentation. WithWindow=True and an
        # explicit activation prevent PowerPoint from raising
        # Application.Run: Invalid request. There is no active presentation.
        try:
            # EXPORTER.bas and IMPORTER.bas use ActivePresentation. The
            # presentation must therefore be active while the macro runs.
            # Native dialogs are handled concurrently by the dialog watcher.
            try:
                powerpoint.Activate()
            except Exception:
                pass

            try:
                presentation.Activate()
            except Exception:
                pass

            try:
                if powerpoint.Windows.Count > 0:
                    powerpoint.Windows(1).Activate()
            except Exception:
                pass

            if macro_arguments:
                powerpoint.Run(macro_name, *macro_arguments)
            else:
                powerpoint.Run(macro_name)
        except Exception:
            # Retry once after reactivating the presentation. This is required
            # by macros that reference ActivePresentation.
            try:
                powerpoint.Activate()
                presentation.Activate()
                if powerpoint.Windows.Count > 0:
                    powerpoint.Windows(1).Activate()
            except Exception:
                pass
            time.sleep(0.5)
            if macro_arguments:
                powerpoint.Run(macro_name, *macro_arguments)
            else:
                powerpoint.Run(macro_name)

        dialog_stop_event.set()
        dialog_thread.join(timeout=3.0)

        presentation.Save()

    finally:
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass

        if powerpoint is not None:
            try:
                powerpoint.DisplayAlerts = 1
                powerpoint.Quit()
            except Exception:
                pass

        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


def _translator_vba_workflow() -> None:
    """Run the official EXPORTER.bas / IMPORTER.bas workflow only."""
    logo_uri = _translator_logo_data_uri()
    logo_html = (
        f'<img class="tools-tool-logo" src="{logo_uri}" alt="Translator logo">'
        if logo_uri
        else '<div class="tools-card-icon tools-card-icon-large">文</div>'
    )

    st.markdown(
        f"""
<div class="tools-tool-header-card">
  <div class="tools-tool-header-main">
    {logo_html}
    <div class="tools-tool-header-copy">
      <div class="tools-card-title">PowerPoint VBA Translator</div>
      <div class="tools-card-text">
        Uses the official EXPORTER.bas / IMPORTER.bas workflow. Python does
        not translate or rewrite slide content; PowerPoint VBA performs the
        export and final import so the original formatting remains controlled
        by the macro workflow.
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    with st.form(
        "tools_translator_vba_workflow_form",
        clear_on_submit=False,
    ):
        input_path_text = st.text_input(
            "Original PowerPoint path",
            placeholder=r"P:\\path\\presentation.pptx",
            key="translator_vba_workflow_input_path",
            help="The original presentation is never modified.",
        )
        output_path_text = st.text_input(
            "Final translated .pptm path",
            placeholder="Empty = create it beside the original presentation",
            key="translator_vba_workflow_output_path",
        )
        source_language = st.text_input(
            "Current language",
            value="English",
            key="translator_vba_workflow_source_language",
        )
        target_language = st.text_input(
            "Target language",
            value="French",
            key="translator_vba_workflow_target_language",
        )
        prepare = st.form_submit_button(
            "1. Create .pptm and run EXPORTER.bas",
            type="primary",
            use_container_width=True,
        )

    if prepare:
        input_path = Path(
            clean_pasted_path(input_path_text)
        )

        if (
            not input_path.is_file()
            or input_path.suffix.casefold() not in {".pptx", ".pptm"}
        ):
            st.error("Select an existing .pptx or .pptm presentation.")
            return

        target_language_clean = target_language.strip()
        source_language_clean = source_language.strip()

        if not source_language_clean or not target_language_clean:
            st.error("Current and target languages are required.")
            return

        output_path = (
            Path(clean_pasted_path(output_path_text))
            if output_path_text.strip()
            else input_path.with_name(
                f"{input_path.stem}_{target_language_clean}_translated.pptm"
            )
        )

        if output_path.exists() and output_path.is_dir():
            output_path = output_path / (
                f"{input_path.stem}_{target_language_clean}_translated.pptm"
            )
        elif output_path.suffix.casefold() != ".pptm":
            output_path = output_path.with_suffix(".pptm")

        # Keep the temporary source extension consistent with its real
        # PowerPoint format. A .pptx renamed to .pptm is rejected by PowerPoint.
        working_source_path = output_path.with_name(
            f"{output_path.stem}_WORKING{input_path.suffix}"
        )
        working_path = output_path.with_name(
            f"{output_path.stem}_WORKING.pptm"
        )
        output_path.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(input_path, working_source_path)

        loader = st.empty()
        loader.markdown(
            '<div id="tools-translation-loader" style="height:1px;scroll-margin-top:1rem;"></div>',
            unsafe_allow_html=True,
        )
        _scroll_to_tools_loader()

        try:
            _translator_run_vba_macro(
                input_path=working_source_path,
                working_path=working_path,
                bas_path=TRANSLATOR_EXPORTER_BAS,
                macro_name="EXPORTER.ExportPresentationTextForTranslation",
                loader=loader,
                title="Exporting PowerPoint text",
                detail="Running the official EXPORTER.bas macro…",
                answer_dialogs=(
                    source_language_clean,
                    target_language_clean,
                ),
                macro_arguments=(
                    source_language_clean,
                    target_language_clean,
                    str(export_file),
                    str(translated_file),
                    False,
                ),
            )
        except Exception as exc:
            loader.empty()
            st.error("EXPORTER.bas failed.")
            st.exception(exc)
            return

        loader.empty()

        export_file = working_path.with_name(
            f"{working_path.stem}_TRANSLATION_EXPORT.txt"
        )
        translated_file = working_path.with_name(
            "TRANSLATED_VERSION.txt"
        )

        st.session_state[
            "translator_vba_working_path"
        ] = str(working_path)
        st.session_state[
            "translator_vba_export_file"
        ] = str(export_file)
        st.session_state[
            "translator_vba_translated_file"
        ] = str(translated_file)
        st.session_state[
            "translator_vba_output_path"
        ] = str(output_path)

        st.success(
            "EXPORTER.bas completed. Open Translation_Export.txt, copy its "
            "entire content into ALTO using GPT 5.6 Sol or better, then "
            "paste ALTO's complete output into TRANSLATED_VERSION.txt."
        )
        st.code(
            "Translation export:\n"
            f"{export_file}\n\n"
            "Translated version to save:\n"
            f"{translated_file}\n\n"
            "Official VBA modules:\n"
            f"{TRANSLATOR_EXPORTER_BAS}\n"
            f"{TRANSLATOR_IMPORTER_BAS}",
        )

    working_path = Path(
        st.session_state.get(
            "translator_vba_working_path",
            "",
        )
    )
    translated_file = Path(
        st.session_state.get(
            "translator_vba_translated_file",
            "",
        )
    )
    output_path = Path(
        st.session_state.get(
            "translator_vba_output_path",
            "",
        )
    )

    if not working_path.is_file():
        return

    st.markdown(
        "**2. Paste ALTO output into TRANSLATED_VERSION.txt, save it, "
        "then run IMPORTER.bas.**",
        unsafe_allow_html=False,
    )

    if st.button(
        "2. Run IMPORTER.bas and create translated presentation",
        type="primary",
        use_container_width=True,
        key="translator_vba_import_button",
    ):
        if not translated_file.is_file():
            st.error(
                "TRANSLATED_VERSION.txt was not found. Paste ALTO's complete "
                "output into that file and save it before importing."
            )
            return

        loader = st.empty()
        _render_loader(
            loader,
            "Importing translated PowerPoint",
            "Running the official IMPORTER.bas macro…",
        )

        try:
            _translator_run_vba_macro(
                input_path=working_path,
                working_path=working_path,
                bas_path=TRANSLATOR_IMPORTER_BAS,
                macro_name="IMPORTER.ImportTranslations",
                loader=loader,
                title="Importing translations",
                detail="Applying TRANSLATED_VERSION.txt through IMPORTER.bas…",
            )

            imported_pptm = _translator_find_imported_presentation(
                working_directory=working_path.parent,
                requested_output=output_path,
                working_presentation=working_path,
            )

            if imported_pptm is None:
                raise FileNotFoundError(
                    "IMPORTER.bas completed, but no translated .pptm was found "
                    f"in {working_path.parent} and the requested output was not created: "
                    f"{output_path}"
                )

            output_path.parent.mkdir(
                parents=True,
                exist_ok=True,
            )

            if imported_pptm.resolve() != output_path.resolve():
                shutil.copy2(
                    imported_pptm,
                    output_path,
                )

        except Exception as exc:
            loader.empty()
            st.error("IMPORTER.bas failed.")
            st.exception(exc)
            return

        loader.empty()
        st.success(
            "Translation completed by PowerPoint VBA. The original file was "
            "not modified."
        )
        st.markdown(
            f'<div class="tools-path">{html.escape(str(output_path))}</div>',
            unsafe_allow_html=True,
        )


def _translator_find_imported_presentation(
    working_directory: Path,
    requested_output: Path,
    working_presentation: Path,
) -> Path | None:
    """Find the presentation created by IMPORTER.bas.

    IMPORTER.bas may save directly to the requested UNC path or may create
    its default *_TRANSLATED_IMPORTED.pptm beside the temporary working copy.
    PowerPoint can finish SaveAs slightly after Application.Run returns, so
    the requested output and the temporary directory are polled briefly.
    """
    try:
        working_presentation_resolved = working_presentation.resolve()
    except OSError:
        working_presentation_resolved = working_presentation

    deadline = time.monotonic() + 30.0

    while True:
        try:
            if (
                requested_output.is_file()
                and requested_output.resolve()
                != working_presentation_resolved
                and requested_output.stat().st_size > 0
            ):
                return requested_output
        except OSError:
            pass

        candidates: list[Path] = []

        try:
            candidates = [
                path
                for path in working_directory.rglob("*.pptm")
                if path.is_file()
                and path.resolve()
                != working_presentation_resolved
                and path.stat().st_size > 0
            ]
        except OSError:
            candidates = []

        translated_candidates = [
            path
            for path in candidates
            if "TRANSLATED_IMPORTED" in path.stem.upper()
            or "TRANSLATED" in path.stem.upper()
        ]

        candidates = translated_candidates or candidates

        if candidates:
            return max(
                candidates,
                key=lambda path: (
                    path.stat().st_mtime,
                    path.name.casefold(),
                ),
            )

        if time.monotonic() >= deadline:
            return None

        time.sleep(0.5)


def _translator_vba_workflow_full() -> None:
    """Run the complete PowerPoint VBA translation workflow in one action."""
    logo_uri = _translator_logo_data_uri()
    logo_html = (
        f'<img class="tools-tool-logo" src="{logo_uri}" alt="Translator logo">'
        if logo_uri
        else '<div class="tools-card-icon tools-card-icon-large">文</div>'
    )

    st.markdown(
        f"""
<div class="translator-page-width-lock" style="display:block !important;width:100% !important;max-width:1160px !important;margin:0 auto 0.8rem !important;padding:0 !important;box-sizing:border-box !important;">
  <div class="tools-tool-header-card translator-header-card-lock" style="display:block !important;width:100% !important;max-width:1160px !important;margin:0 !important;padding:1rem 1.15rem !important;box-sizing:border-box !important;">
    <div class="tools-tool-header-main">
      {logo_html}
      <div class="tools-tool-header-copy">
        <div class="tools-card-title">PowerPoint VBA Translator</div>
        <div class="tools-card-text">
          One-click workflow: create a valid .pptm copy, export with EXPORTER.bas,
          translate every 15-slide batch with the selected ALTO Studio model,
          then import the result with IMPORTER.bas.
        </div>
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    languages = [
        "English",
        "French",
        "German",
        "Spanish",
        "Italian",
        "Portuguese",
        "Dutch",
        "Japanese",
        "Chinese",
        "Korean",
    ]

    model_names, model_ids = _translator_model_options()
    normalized_model_names = {
        re.sub(r"[^a-z0-9]+", "", name.casefold()): name
        for name in model_names
    }
    preferred_model_name = next(
        (
            name
            for normalized, name in normalized_model_names.items()
            if "gpt56terra" in normalized
        ),
        model_names[0] if model_names else "",
    )

    with st.form(
        "tools_translator_vba_full_workflow_form",
        clear_on_submit=False,
    ):
        input_path_text = st.text_input(
            "Original PowerPoint path",
            placeholder=r"P:\\path\\presentation.pptx",
            key="translator_full_input_path",
            help="The original presentation is never modified.",
        )
        output_path_text = st.text_input(
            "Translated PowerPoint output path",
            placeholder="Empty = create the translated .pptm beside the original",
            key="translator_full_output_path",
        )
        source_language = st.selectbox(
            "Current language",
            options=languages,
            index=languages.index("English"),
            key="translator_full_source_language",
        )
        target_language = st.selectbox(
            "Target language",
            options=languages,
            index=languages.index("French"),
            key="translator_full_target_language",
        )

        if not model_names:
            st.error(
                "No ALTO Studio model is available. Configure the user's "
                "ALTO Studio token in AI Assistant and retry."
            )
            selected_model_name = ""
        else:
            selected_model_name = st.selectbox(
                "AI translation model",
                options=model_names,
                index=model_names.index(preferred_model_name),
                key="translator_full_model_name",
                help="GPT 5.6 Terra is selected by default when available.",
            )

        submitted = st.form_submit_button(
            "Translate PowerPoint — complete workflow",
            type="primary",
            use_container_width=True,
        )

    if not submitted:
        return

    input_path = Path(clean_pasted_path(input_path_text))

    if (
        not input_path.is_file()
        or input_path.suffix.casefold() not in {".pptx", ".pptm"}
    ):
        st.error("Select an existing .pptx or .pptm presentation.")
        return

    if not model_names or selected_model_name not in model_ids:
        st.error("Select an available ALTO Studio model before starting.")
        return

    token, _ = get_local_alto_token()
    if not token:
        st.error(
            "Configure the user's ALTO Studio token in AI Assistant before "
            "using Translator."
        )
        return

    source_language_clean = source_language.strip()
    target_language_clean = target_language.strip()

    if not source_language_clean or not target_language_clean:
        st.error("Current and target languages are required.")
        return

    if output_path_text.strip():
        output_path = Path(clean_pasted_path(output_path_text))
        if output_path.exists() and output_path.is_dir():
            output_path = output_path / (
                f"{input_path.stem}_{target_language_clean}_translated.pptm"
            )
        elif output_path.suffix.casefold() != ".pptm":
            output_path = output_path.with_suffix(".pptm")
    else:
        output_path = input_path.with_name(
            f"{input_path.stem}_{target_language_clean}_translated.pptm"
        )

    output_path = output_path.resolve()
    output_path.parent.mkdir(parents=True, exist_ok=True)

    temporary_dir = Path(
        tempfile.mkdtemp(
            prefix="ppt_translator_",
        )
    )
    working_source_path = temporary_dir / (
        f"{input_path.stem}_WORKING{input_path.suffix}"
    )
    working_path = temporary_dir / (
        f"{input_path.stem}_WORKING.pptm"
    )
    export_file = temporary_dir / (
        f"{working_path.stem}_TRANSLATION_EXPORT.txt"
    )
    translated_file = temporary_dir / "TRANSLATED_VERSION.txt"

    loader = st.empty()
    loader.markdown(
        '<div id="tools-translation-loader" style="height:1px;scroll-margin-top:1rem;"></div>',
        unsafe_allow_html=True,
    )
    _scroll_to_tools_loader()

    try:
        shutil.copy2(input_path, working_source_path)

        _render_loader(
            loader,
            "Step 1 / 5 — Preparing PowerPoint",
            "Creating a copy and converting it to a valid macro-enabled .pptm…",
        )

        client = AltoStudioClient(token)
        model_id = model_ids.get(selected_model_name)
        if model_id is None:
            default_model = client.get_default_model()
            available_models = client.list_models(default_model)
            model_id = _preferred_model_id(
                available_models,
                default_model,
            )

        _translator_run_vba_macro(
            input_path=working_source_path,
            working_path=working_path,
            bas_path=TRANSLATOR_EXPORTER_BAS,
            macro_name="EXPORTER.ExportPresentationTextForTranslation",
            loader=loader,
            title="Step 2 / 5 — Exporting PowerPoint text",
            detail="Running the official EXPORTER.bas macro…",
            answer_dialogs=(
                source_language_clean,
                target_language_clean,
            ),
            macro_arguments=(
                source_language_clean,
                target_language_clean,
                str(export_file),
                str(translated_file),
                False,
            ),
        )

        if not export_file.is_file():
            raise FileNotFoundError(
                "EXPORTER.bas did not create the requested translation export file. "
                f"Expected: {export_file}"
            )

        export_text = _translator_file_text(export_file)
        blocks = _translator_parse_export_blocks(export_text)

        if not blocks:
            raise ValueError(
                "EXPORTER.bas created an empty translation export."
            )

        conversation = client.create_conversation(
            name="PowerPoint Translator — EXPORTER.bas workflow",
            agent_uid=None,
            selected_model_id=model_id,
            temperature=0.0,
            reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
            use_memory=False,
            system_prompt=(
                "Translate PowerPoint EXPORTER.bas blocks accurately. "
                "Return valid JSON only. Preserve official names, fund names, "
                "ISINs, codes, numbers, dates and formatting markers."
            ),
        )
        conversation_id = str(conversation["id"])

        translations: dict[str, str] = {}
        batches: list[list[TranslationBlock]] = []
        current_batch: list[TranslationBlock] = []
        current_slides: set[int] = set()

        for block in blocks:
            if (
                block.slide_index not in current_slides
                and len(current_slides) >= 15
            ):
                batches.append(current_batch)
                current_batch = []
                current_slides = set()
            current_batch.append(block)
            current_slides.add(block.slide_index)

        if current_batch:
            batches.append(current_batch)

        for batch_index, batch in enumerate(batches, start=1):
            _render_loader(
                loader,
                "Step 3 / 5 — Translating with ALTO Studio",
                (
                    f"Model: {selected_model_name} · batch "
                    f"{batch_index} / {len(batches)} · "
                    f"{len(batch)} blocks / slides grouped by 15"
                ),
            )
            translations.update(
                _translator_translate_export_batch(
                    client,
                    conversation_id,
                    model_id,
                    source_language_clean,
                    target_language_clean,
                    batch,
                )
            )

        _translator_write_translation_file(
            translated_file,
            blocks,
            translations,
        )

        _render_loader(
            loader,
            "Step 4 / 5 — Saving translated text",
            f"Writing {len(translations)} translations to TRANSLATED_VERSION.txt…",
        )

        if not translated_file.is_file():
            raise FileNotFoundError(
                "TRANSLATED_VERSION.txt could not be created."
            )

        _translator_run_vba_macro(
            input_path=working_path,
            working_path=working_path,
            bas_path=TRANSLATOR_IMPORTER_BAS,
            macro_name="IMPORTER.ImportTranslations",
            loader=loader,
            title="Step 5 / 5 — Importing translated PowerPoint",
            detail="Running the official IMPORTER.bas macro…",
            macro_arguments=(
                str(export_file),
                str(translated_file),
                str(output_path),
                False,
            ),
        )

        imported_pptm = _translator_find_imported_presentation(
            working_directory=temporary_dir,
            requested_output=output_path,
            working_presentation=working_path,
        )

        if imported_pptm is None:
            raise FileNotFoundError(
                "IMPORTER.bas completed, but no translated .pptm was found "
                f"in {temporary_dir} and the requested output was not created: "
                f"{output_path}"
            )

        output_path.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        if imported_pptm.resolve() != output_path.resolve():
            shutil.copy2(
                imported_pptm,
                output_path,
            )

    except Exception as exc:
        loader.empty()
        st.error("PowerPoint translation workflow failed.")
        st.exception(exc)
        return
    finally:
        shutil.rmtree(
            temporary_dir,
            ignore_errors=True,
        )

    loader.empty()
    st.success(
        "PowerPoint translation completed from A to Z with EXPORTER.bas "
        "and IMPORTER.bas."
    )
    st.markdown(
        f'<div class="tools-path">{html.escape(str(output_path))}</div>',
        unsafe_allow_html=True,
    )


def _render_translator() -> None:
    logo_uri = _translator_logo_data_uri()
    logo_html = '<div class="tools-card-icon tools-card-icon-large">文</div>'
    if logo_uri:
        try:
            encoded = base64.b64encode(
                TRANSLATE_LOGO_PATH.read_bytes()
            ).decode("ascii")
            logo_html = (
                '<img class="tools-tool-logo" '
                f'src="data:image/png;base64,{encoded}" '
                'alt="Translator logo">'
            )
        except OSError:
            pass

    st.markdown(
        f"""
<div class="tools-tool-header-card">
  <div class="tools-tool-header-main">
    {logo_html}
    <div class="tools-tool-header-copy">
      <div class="tools-card-title">Translator</div>
      <div class="tools-card-text">
        Translate editable PowerPoint content directly with Python and ALTO.
        No VBA, temporary text files or manual copy/paste workflow is required.
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    with st.form(
        "tools_translator_form",
        clear_on_submit=False,
    ):
        input_path_text = st.text_input(
            "PowerPoint input path",
            placeholder=r"P:\\path\\presentation.pptx",
            key="translator_input_path",
            help="Existing .pptx or .pptm file. The source is never modified.",
        )
        output_path_text = st.text_input(
            "Output PowerPoint path",
            placeholder="Empty = create a translated copy beside the input",
            key="translator_output_path",
            help="The output file is written as a new presentation.",
        )
        languages = [
            "English",
            "French",
            "German",
            "Spanish",
            "Italian",
            "Portuguese",
            "Dutch",
            "Japanese",
            "Chinese",
            "Korean",
        ]
        source_language = st.selectbox(
            "Source language",
            options=languages,
            index=languages.index("English"),
            key="translator_source_language",
        )
        target_language = st.selectbox(
            "Target language",
            options=languages,
            index=languages.index("French"),
            key="translator_target_language",
        )
        model_names, model_ids = _translator_model_options()
        if not model_names:
            st.error(
                "No AI model is available. Configure the ALTO Studio token "
                "in AI Assistant and retry."
            )
            translator_model_name = ""
        else:
            current_model = st.session_state.get(
                "translator_model_name",
                model_names[0],
            )
            if current_model not in model_names:
                current_model = model_names[0]
            translator_model_name = st.selectbox(
                "AI translation model",
                options=model_names,
                index=model_names.index(current_model),
                key="translator_model_name",
                help="GPT 5.6 Terra is selected by default when available.",
            )
        submitted = st.form_submit_button(
            "Translate PowerPoint",
            type="primary",
            use_container_width=True,
        )

    if not submitted:
        return

    input_path = Path(clean_pasted_path(input_path_text))
    if not input_path.is_file() or input_path.suffix.casefold() not in {".pptx", ".pptm"}:
        st.error("Select an existing .pptx or .pptm presentation.")
        return

    if not source_language.strip() or not target_language.strip():
        st.error("Source and target languages are required.")
        return

    if output_path_text.strip():
        output_path = Path(clean_pasted_path(output_path_text))
        if output_path.exists() and output_path.is_dir():
            output_path = output_path / (
                f"{input_path.stem}_"
                f"{target_language.strip()}_translated"
                f"{input_path.suffix}"
            )
        elif output_path.suffix.casefold() not in {".pptx", ".pptm"}:
            output_path = output_path.with_suffix(input_path.suffix)
    else:
        output_path = input_path.with_name(
            f"{input_path.stem}_{target_language.strip()}_translated.pptx"
        )

    token, _ = get_local_alto_token()
    if not token:
        st.error(
            "Configure the ALTO Studio token in AI Assistant before using Translator."
        )
        return

    loader = st.empty()
    loader.markdown(
        '<div id="tools-translation-loader" style="height:1px;scroll-margin-top:1rem;"></div>',
        unsafe_allow_html=True,
    )
    _scroll_to_tools_loader()
    try:
        _render_loader(
            loader,
            "Preparing Translator",
            "Reading editable PowerPoint content…",
        )
        blocks = _translator_extract_blocks(input_path)
        if not blocks:
            raise ValueError(
                "No editable text was found in the presentation."
            )

        client = AltoStudioClient(token)
        model_ids = st.session_state.get(
            "_translator_model_ids",
            {},
        )
        model_id = model_ids.get(translator_model_name)
        if model_id is None:
            default_model = client.get_default_model()
            models = client.list_models(default_model)
            model_id = _preferred_model_id(models, default_model)
        conversation = client.create_conversation(
            name="PowerPoint Translator",
            agent_uid=None,
            selected_model_id=model_id,
            temperature=0.0,
            reasoning_effort=AI_DEFAULT_REASONING_EFFORT,
            use_memory=False,
            system_prompt=(
                "Translate PowerPoint text accurately and return JSON only."
            ),
        )
        conversation_id = str(conversation["id"])
        translations: dict[str, str] = {}
        batch_size = 15
        total_batches = max(
            1,
            (len(blocks) + batch_size - 1) // batch_size,
        )

        for batch_index in range(total_batches):
            batch = blocks[
                batch_index * batch_size:
                (batch_index + 1) * batch_size
            ]
            _render_loader(
                loader,
                "Translating PowerPoint",
                (
                    f"Batch {batch_index + 1} / {total_batches} · "
                    f"{len(translations)} / {len(blocks)} blocks completed"
                ),
            )
            translations.update(
                _translator_translate_batch(
                    client=client,
                    conversation_id=conversation_id,
                    model_id=model_id,
                    source_language=source_language.strip(),
                    target_language=target_language.strip(),
                    batch=batch,
                )
            )

        _render_loader(
            loader,
            "Writing translated PowerPoint",
            "Applying translations while preserving the source file…",
        )
        presentation = Presentation(str(input_path))
        _translator_apply_blocks(
            presentation,
            blocks,
            translations,
        )
        output_path.parent.mkdir(parents=True, exist_ok=True)
        temporary_output_path = output_path.with_name(
            f".{output_path.stem}_{time.time_ns()}{output_path.suffix}"
        )
        try:
            presentation.save(str(temporary_output_path))
            os.replace(temporary_output_path, output_path)
        finally:
            if temporary_output_path.exists():
                try:
                    temporary_output_path.unlink()
                except OSError:
                    pass

    except Exception as exc:
        loader.empty()
        st.error("PowerPoint translation failed.")
        st.exception(exc)
        return

    loader.empty()
    st.success(
        f"Translation completed: {len(translations)} text blocks processed."
    )
    st.markdown(
        f'<div class="tools-path">{html.escape(str(output_path))}</div>',
        unsafe_allow_html=True,
    )


def _apply_tools_css() -> None:
    st.markdown(
        """
<style>
html, body, [data-testid="stAppViewContainer"], .stApp {
  background:
    radial-gradient(circle at 82% 0%, rgba(0,160,227,.13), transparent 28%),
    radial-gradient(circle at 18% 16%, rgba(57,178,182,.08), transparent 22%),
    linear-gradient(180deg, #080F1F 0%, #0D1A2D 100%) !important;
  color: #F4FAFF !important;
}
.block-container { max-width: 1480px !important; padding: .8rem 1.25rem 2.4rem !important; }
section[data-testid="stSidebar"], div[data-testid="stSidebar"] {
  width: 215px !important; min-width: 215px !important; max-width: 215px !important;
  background: #0B1427 !important; border-right: 1px solid rgba(104,139,207,.18) !important;
  box-shadow: 10px 0 35px rgba(0,0,0,.18) !important;
}
section[data-testid="stSidebar"] *, section[data-testid="stSidebar"] label,
section[data-testid="stSidebar"] p, section[data-testid="stSidebar"] span,
section[data-testid="stSidebar"] div { color: #F4F7FF !important; -webkit-text-fill-color:#F4F7FF !important; }
section[data-testid="stSidebar"] .stButton > button {
  min-height: 38px !important; margin: .1rem 0 !important; border: 1px solid transparent !important;
  border-radius: 9px !important; background: transparent !important; color: #C4D0E4 !important;
  -webkit-text-fill-color:#C4D0E4 !important; box-shadow:none !important; text-align:left !important;
}
section[data-testid="stSidebar"] .stButton > button:hover,
section[data-testid="stSidebar"] .stButton > button[kind="primary"] {
  border-color: rgba(67,135,255,.42) !important; background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  color:#FFFFFF !important; -webkit-text-fill-color:#FFFFFF !important;
}
.tools-breadcrumb { color:#91A6C5; font-size:.72rem; margin:.15rem 0 .7rem; }
.tools-breadcrumb strong { color:#61D5F8; font-weight:800; }
.tools-hero { position:relative; overflow:hidden; padding:1.25rem 1.3rem 1.05rem; border:1px solid rgba(73,117,214,.34); border-radius:13px; background:radial-gradient(ellipse at 82% 110%,rgba(52,105,255,.48),transparent 42%),linear-gradient(135deg,#101B39,#0A1227); box-shadow:inset 0 1px 0 rgba(255,255,255,.06); }
.tools-title { color:#FFFFFF; font-size:clamp(2.15rem,5vw,3.45rem); font-weight:900; letter-spacing:-.05em; }
.tools-subtitle { margin-top:.38rem; color:#A8B4D0; font-size:.92rem; }
.tools-toolbar { display:flex; align-items:center; gap:.65rem; margin:.85rem 0 .75rem; }
.tools-search { flex:1; }
.tools-panel { padding:0; margin-top:.35rem; border:0; background:transparent; box-shadow:none; }
.tools-grid { display:grid; grid-template-columns:repeat(auto-fit,minmax(280px,1fr)); gap:.85rem; }
.tools-card { min-height:182px; padding:1rem 1.05rem .9rem; border:1px solid rgba(104,139,207,.24); border-radius:13px; background:linear-gradient(145deg,rgba(22,37,70,.96),rgba(13,25,51,.98)); box-shadow:0 12px 26px rgba(0,0,0,.22),inset 0 1px 0 rgba(255,255,255,.045); }
.tools-card:hover { border-color:rgba(104,154,255,.62); box-shadow:0 16px 32px rgba(0,0,0,.30),0 0 0 1px rgba(67,135,255,.10); }
.tools-card-icon { width:42px; height:42px; display:flex; align-items:center; justify-content:center; color:#61D5F8; font-size:1.35rem; border:1px solid rgba(97,154,255,.58); border-radius:11px; background:linear-gradient(145deg,#2E6FEA,#183C91); }
.tools-card-title { margin-top:.72rem; color:#FFFFFF; font-size:.98rem; font-weight:900; }
.tools-card-text { margin-top:.36rem; color:#A9B6CC; font-size:.76rem; line-height:1.42; }
.tools-card .stButton > button { margin-top:.8rem !important; min-height:36px !important; border-radius:8px !important; }
.tools-panel-title { margin:.2rem 0 .65rem; color:#FFFFFF; font-size:1.22rem; font-weight:900; }
.tools-path { color:#A6F5E9; font-size:.75rem; word-break:break-all; }
.tools-back-button .stButton > button { width:auto !important; min-width:145px !important; }
.tools-loader { position:relative; width:min(100%,1160px); margin:0.75rem auto 0; padding:0.85rem 1rem; display:flex; align-items:center; justify-content:center; background:transparent; }
.tools-loader-card { width:100%; padding:0.85rem 1rem; display:flex; align-items:center; gap:0.8rem; border:1px solid rgba(56,194,255,.48); border-radius:14px; background:linear-gradient(145deg,rgba(18,31,52,.99),rgba(7,14,28,.99)); box-shadow:0 12px 28px rgba(0,0,0,.28),0 0 20px rgba(0,160,227,.10); }
.tools-loader-spinner { width:28px; height:28px; flex:0 0 auto; margin:0; border:3px solid rgba(255,255,255,.10); border-top-color:#00A0E3; border-right-color:#39B2B6; border-radius:50%; animation:toolsSpin .82s linear infinite; }
.tools-loader-title { color:#F4FAFF; font-size:.86rem; font-weight:900; }
.tools-loader-detail { margin-top:.18rem; color:rgba(244,250,255,.64); font-size:.74rem; line-height:1.35; }
@keyframes toolsSpin { from { transform:rotate(0deg); } to { transform:rotate(360deg); } }
@media(max-width:700px) { .tools-toolbar { flex-direction:column; align-items:stretch; } .tools-grid { grid-template-columns:1fr; } section[data-testid="stSidebar"], div[data-testid="stSidebar"] { width:min(86vw,260px) !important; min-width:min(86vw,260px) !important; max-width:min(86vw,260px) !important; } }

/* Final visual alignment with the AI Assistant module. */
html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"],
html body section[data-testid="stSidebar"] > div,
html body div[data-testid="stSidebar"] > div {
  width: 410px !important;
  min-width: 410px !important;
  max-width: 410px !important;
  background:
    radial-gradient(circle at 15% 4%, rgba(0,160,227,0.15), transparent 24%),
    linear-gradient(180deg, #07101D 0%, #0A1424 52%, #07101D 100%) !important;
  background-color: #07101D !important;
  border-right: 1px solid rgba(56,194,255,0.30) !important;
  box-shadow: 18px 0 48px rgba(0,0,0,0.28), inset -1px 0 0 rgba(255,255,255,0.035) !important;
}

html body section[data-testid="stSidebar"] [data-testid="stSidebarContent"],
html body div[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
  padding: 0.8rem 0.9rem 1.5rem !important;
}

html body section[data-testid="stSidebar"] .stButton > button,
html body div[data-testid="stSidebar"] .stButton > button {
  min-height: 40px !important;
  margin: 0.12rem 0 !important;
  border: 1px solid rgba(56,194,255,0.48) !important;
  border-radius: 11px !important;
  background: linear-gradient(135deg, rgba(0,160,227,0.84), rgba(0,79,159,0.82)) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow: 0 8px 20px rgba(0,0,0,0.20) !important;
  font-size: 0.76rem !important;
  font-weight: 850 !important;
}

html body section[data-testid="stSidebar"] .stButton > button:hover,
html body div[data-testid="stSidebar"] .stButton > button:hover {
  border-color: #61D5F8 !important;
  background: linear-gradient(135deg, #00B6ED, #006AB8) !important;
}

html body .tools-card-icon-large {
  width: 58px !important;
  height: 58px !important;
  font-size: 1.55rem !important;
}

html body .tools-tool-header {
  padding: 0 !important;
  margin: 0 !important;
}


/* =====================================================================
   HARD OVERRIDE — Tools workspace
   This block is intentionally placed last so it wins against Dashboard.py,
   Streamlit BaseWeb styles and the embedded module CSS.
   ===================================================================== */

html body,
html body [data-testid="stAppViewContainer"],
html body .stApp,
html body [data-testid="stMain"] {
  background:
    radial-gradient(circle at 88% 0%, rgba(0,160,227,0.18), transparent 28%),
    radial-gradient(circle at 8% 18%, rgba(57,178,182,0.09), transparent 24%),
    linear-gradient(180deg, #080F1F 0%, #0D1A2D 58%, #101D32 100%) !important;
  color: #F4FAFF !important;
}

html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"],
html body section[data-testid="stSidebar"] > div,
html body div[data-testid="stSidebar"] > div {
  width: 255px !important;
  min-width: 255px !important;
  max-width: 255px !important;
  background:
    radial-gradient(circle at 0% 0%, rgba(0,160,227,0.13), transparent 32%),
    linear-gradient(180deg, #07101F 0%, #0A1427 54%, #07101D 100%) !important;
  background-color: #07101F !important;
  border-right: 1px solid rgba(56,194,255,0.28) !important;
  box-shadow: 14px 0 42px rgba(0,0,0,0.28), inset -1px 0 0 rgba(255,255,255,0.035) !important;
  color: #F4FAFF !important;
}

html body section[data-testid="stSidebar"] [data-testid="stSidebarContent"],
html body div[data-testid="stSidebar"] [data-testid="stSidebarContent"] {
  padding: 0.85rem 0.72rem 1.3rem !important;
}

html body section[data-testid="stSidebar"] * ,
html body div[data-testid="stSidebar"] * {
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
}

html body section[data-testid="stSidebar"] .stButton > button,
html body div[data-testid="stSidebar"] .stButton > button {
  width: 100% !important;
  min-height: 40px !important;
  margin: 0.16rem 0 !important;
  padding: 0.52rem 0.72rem !important;
  border: 1px solid rgba(104,139,207,0.20) !important;
  border-radius: 10px !important;
  background: rgba(255,255,255,0.025) !important;
  color: #C4D0E4 !important;
  -webkit-text-fill-color: #C4D0E4 !important;
  box-shadow: none !important;
  font-size: 0.78rem !important;
  font-weight: 700 !important;
  text-align: left !important;
}

html body section[data-testid="stSidebar"] .stButton > button:hover,
html body div[data-testid="stSidebar"] .stButton > button:hover,
html body section[data-testid="stSidebar"] .stButton > button[kind="primary"],
html body div[data-testid="stSidebar"] .stButton > button[kind="primary"] {
  border-color: rgba(56,194,255,0.70) !important;
  background: linear-gradient(135deg, #00A0E3, #004F9F) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow: 0 8px 20px rgba(0,160,227,0.22) !important;
}

html body .block-container {
  max-width: 1540px !important;
  padding: 0.75rem 1.25rem 2.5rem !important;
}

html body .tools-breadcrumb {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin: 0.25rem auto 0.65rem !important;
  color: rgba(221,247,255,0.62) !important;
  font-size: 0.73rem !important;
}

html body .tools-hero {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  min-height: 172px !important;
  margin: 0 auto 1rem !important;
  padding: 2.25rem 2rem 1.9rem !important;
  border: 1px solid rgba(73,117,214,0.48) !important;
  border-radius: 18px !important;
  background:
    radial-gradient(ellipse at 86% 110%, rgba(52,105,255,0.66), transparent 42%),
    radial-gradient(ellipse at 74% 0%, rgba(0,160,227,0.20), transparent 34%),
    linear-gradient(135deg, #101B39 0%, #0C1730 58%, #081326 100%) !important;
  box-shadow: 0 24px 72px rgba(0,0,0,0.42), inset 0 1px 0 rgba(255,255,255,0.08) !important;
}

html body .tools-title {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-size: clamp(2.65rem, 5.4vw, 4.65rem) !important;
  font-weight: 950 !important;
  letter-spacing: -0.065em !important;
  line-height: 0.96 !important;
}

html body .tools-subtitle {
  margin-top: 0.78rem !important;
  color: #A8B4D0 !important;
  -webkit-text-fill-color: #A8B4D0 !important;
  font-size: 0.98rem !important;
}

html body [data-testid="stTextInput"] input,
html body [data-testid="stTextInput"] div[data-baseweb="input"],
html body [data-testid="stTextInput"] div[data-baseweb="base-input"] {
  min-height: 46px !important;
  background: #101A31 !important;
  background-color: #101A31 !important;
  border: 1px solid rgba(104,139,207,0.46) !important;
  border-radius: 11px !important;
  color: #DCE7FA !important;
  -webkit-text-fill-color: #DCE7FA !important;
}

html body [data-testid="stTextInput"] input::placeholder {
  color: #8D9BB5 !important;
  -webkit-text-fill-color: #8D9BB5 !important;
}

html body div[data-testid="stSegmentedControl"],
html body div[data-testid="stRadio"] {
  padding: 0.28rem !important;
  border: 1px solid rgba(104,139,207,0.38) !important;
  border-radius: 12px !important;
  background: #101A31 !important;
}

html body div[data-testid="stSegmentedControl"] button,
html body div[data-testid="stRadio"] label {
  color: #C4D0E4 !important;
  -webkit-text-fill-color: #C4D0E4 !important;
  background: transparent !important;
  border-radius: 9px !important;
  font-weight: 750 !important;
}

html body div[data-testid="stSegmentedControl"] button[aria-selected="true"],
html body div[data-testid="stSegmentedControl"] button[aria-pressed="true"],
html body div[data-testid="stRadio"] label:has(input:checked) {
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  border-color: rgba(97,154,255,0.78) !important;
}

html body .tools-panel {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin: 0 auto !important;
  padding: 0 !important;
  background: transparent !important;
  border: 0 !important;
  box-shadow: none !important;
}

html body .tools-panel-title {
  margin: 0.85rem 0 0.72rem !important;
  color: #FFFFFF !important;
  font-size: 1.30rem !important;
  font-weight: 900 !important;
}

html body div[data-testid="stElementContainer"]:has(.tools-grid),
html body div[data-testid="stElementContainer"]:has(.tools-card),
html body .tools-grid {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  min-width: 0 !important;
  margin-left: auto !important;
  margin-right: auto !important;
  box-sizing: border-box !important;
}

html body .tools-grid {
  display: grid !important;
  grid-template-columns: minmax(0, 1fr) !important;
  gap: 0.95rem !important;
}

html body .tools-grid > div,
html body .tools-card,
html body .tools-module-card {
  width: 100% !important;
  max-width: 100% !important;
  min-width: 0 !important;
  box-sizing: border-box !important;
}

html body .tools-card {
  position: relative !important;
  min-height: 218px !important;
  padding: 1.15rem 1.15rem 0.95rem !important;
  overflow: hidden !important;
  border: 1px solid rgba(104,139,207,0.34) !important;
  border-radius: 14px !important;
  background:
    radial-gradient(ellipse at 82% 112%, rgba(40,91,190,0.44), transparent 48%),
    linear-gradient(145deg,#15284D 0%,#0D1B39 58%,#0A142B 100%) !important;
  box-shadow: 0 14px 30px rgba(0,0,0,0.28), inset 0 1px 0 rgba(255,255,255,0.05) !important;
  transition: transform .16s ease, border-color .16s ease, box-shadow .16s ease !important;
}

html body .tools-card:hover {
  transform: translateY(-2px) !important;
  border-color: rgba(97,154,255,0.78) !important;
  box-shadow: 0 20px 38px rgba(0,0,0,0.34), 0 0 0 1px rgba(67,135,255,0.12) !important;
}

html body .tools-card::after {
  content: "" !important;
  position: absolute !important;
  right: -44px !important;
  bottom: -58px !important;
  width: 250px !important;
  height: 130px !important;
  border: 1px solid rgba(76,132,255,0.20) !important;
  border-radius: 50% !important;
  transform: rotate(-12deg) !important;
  pointer-events: none !important;
}

html body .tools-card-icon {
  position: relative !important;
  z-index: 1 !important;
  width: 48px !important;
  height: 48px !important;
  border-radius: 13px !important;
  background: linear-gradient(145deg,#2E6FEA,#183C91) !important;
  border-color: rgba(97,154,255,0.70) !important;
  color: #FFFFFF !important;
  font-size: 1.55rem !important;
  box-shadow: 0 8px 18px rgba(0,0,0,0.20) !important;
}

html body .tools-card-title,
html body .tools-card-text,
html body .tools-card .stButton {
  position: relative !important;
  z-index: 1 !important;
}

html body .tools-card-title {
  margin-top: 0.82rem !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-size: 1.02rem !important;
  font-weight: 900 !important;
}

html body .tools-card-text {
  margin-top: 0.42rem !important;
  color: #A9B6CC !important;
  -webkit-text-fill-color: #A9B6CC !important;
  font-size: 0.78rem !important;
  line-height: 1.48 !important;
}

html body .tools-card .stButton > button {
  min-height: 38px !important;
  margin-top: 0.92rem !important;
  border: 1px solid rgba(97,154,255,0.64) !important;
  border-radius: 9px !important;
  background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  box-shadow: 0 8px 18px rgba(0,0,0,0.20) !important;
}

html body .tools-card .stButton > button:hover {
  background: linear-gradient(135deg,#5A9BFF,#3D70DF) !important;
  border-color: #8EB5FF !important;
}

html body .tools-module-card {
  position: relative !important;
  width: 100% !important;
  height: 142px !important;
  min-height: 142px !important;
  max-height: 142px !important;
  margin-bottom: 0 !important;
  padding: 0.82rem 0.84rem 0.72rem !important;
}

html body .tools-module-top {
  position: relative !important;
  z-index: 1 !important;
  display: grid !important;
  grid-template-columns: 42px minmax(0, 1fr) !important;
  gap: 0.68rem !important;
  align-items: start !important;
}

html body .tools-module-logo {
  width: 42px !important;
  height: 42px !important;
  min-width: 42px !important;
  object-fit: contain !important;
  border: 1px solid rgba(97,154,255,0.58) !important;
  border-radius: 11px !important;
  background: linear-gradient(145deg,#2E6FEA,#183C91) !important;
  box-shadow: 0 8px 18px rgba(0,0,0,0.20) !important;
}

html body .tools-module-copy {
  min-width: 0 !important;
}

html body div[class*="st-key-tools_module_card_"] {
  position: relative !important;
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  min-width: 0 !important;
  height: 142px !important;
  margin: 0 auto !important;
  padding: 0 !important;
  box-sizing: border-box !important;
  z-index: 2 !important;
}

html body div[data-testid="stElementContainer"]:has(.tools-module-card) {
  position: relative !important;
  z-index: 2 !important;
  width: 100% !important;
  margin-bottom: 0 !important;
}

html body div[class*="st-key-tools_module_card_"] div[data-testid="stElementContainer"]:has(.tools-module-card) + div[data-testid="stElementContainer"] {
  position: absolute !important;
  inset: 0 !important;
  z-index: 5 !important;
  width: 100% !important;
  max-width: none !important;
  min-width: 0 !important;
  height: 142px !important;
  margin: 0 !important;
  padding: 0 !important;
  box-sizing: border-box !important;
}

html body div[class*="st-key-tools_module_card_"] div[data-testid="stElementContainer"]:has(.tools-module-card) + div[data-testid="stElementContainer"] .stButton {
  position: absolute !important;
  right: 0.62rem !important;
  bottom: 0.62rem !important;
  width: 30px !important;
  height: 30px !important;
}

html body div[class*="st-key-tools_module_card_"] div[data-testid="stElementContainer"]:has(.tools-module-card) + div[data-testid="stElementContainer"] .stButton > button {
  width: 30px !important;
  min-width: 30px !important;
  max-width: 30px !important;
  height: 30px !important;
  min-height: 30px !important;
  margin: 0 !important;
  padding: 0 !important;
  border: 1px solid rgba(157,184,237,0.42) !important;
  border-radius: 50% !important;
  background: rgba(67,135,255,0.32) !important;
  color: transparent !important;
  -webkit-text-fill-color: transparent !important;
  font-size: 0 !important;
  box-shadow: 0 5px 14px rgba(0,0,0,0.22) !important;
}

html body div[class*="st-key-tools_module_card_"] div[data-testid="stElementContainer"]:has(.tools-module-card) + div[data-testid="stElementContainer"] .stButton > button::before {
  content: "→" !important;
  display: flex !important;
  align-items: center !important;
  justify-content: center !important;
  width: 30px !important;
  height: 30px !important;
  color: #E7EEFF !important;
  -webkit-text-fill-color: #E7EEFF !important;
  font-size: 1rem !important;
  line-height: 30px !important;
}

html body div[class*="st-key-tools_module_card_"] div[data-testid="stElementContainer"]:has(.tools-module-card) + div[data-testid="stElementContainer"] .stButton > button:hover {
  border-color: #8EB5FF !important;
  background: #4387FF !important;
  transform: translateX(1px) !important;
}

html body .tools-harmonizer-header {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin: 0 auto 0.8rem !important;
  padding: 0 !important;
}

html body div[data-testid="stElementContainer"]:has(.tools-tool-header-card),
html body .translator-page-width-lock,
html body .translator-header-card-lock,
html body .tools-tool-header-card {
  display: block !important;
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  min-width: 0 !important;
  margin-left: auto !important;
  margin-right: auto !important;
  box-sizing: border-box !important;
}

html body details[data-testid="stExpander"] {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
  box-sizing: border-box !important;
}

html body .tools-tool-header-card {
  min-height: 112px !important;
  padding: 1rem 1.15rem !important;
  box-sizing: border-box !important;
  border: 1px solid rgba(104,139,207,0.36) !important;
  border-radius: 16px !important;
  background: linear-gradient(145deg,rgba(18,37,70,0.96),rgba(10,20,43,0.98)) !important;
  box-shadow: 0 18px 42px rgba(0,0,0,0.30), inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

html body .st-key-tools_harmonizer_header {
  width: min(100%,1160px) !important;
  max-width: 1160px !important;
  margin: 0 auto 0.8rem !important;
  padding: 0 !important;
  border: 0 !important;
  border-radius: 0 !important;
  background: transparent !important;
  box-shadow: none !important;
}

html body .tools-tool-header-main {
  display: grid !important;
  grid-template-columns: 58px minmax(0, 1fr) !important;
  gap: 1rem !important;
  align-items: center !important;
}

html body .tools-tool-logo,
html body .tools-card-icon-large {
  width: 58px !important;
  height: 58px !important;
  min-width: 58px !important;
  object-fit: contain !important;
  border: 1px solid rgba(97,154,255,0.70) !important;
  border-radius: 13px !important;
  background: linear-gradient(145deg,#2E6FEA,#183C91) !important;
  box-shadow: 0 8px 18px rgba(0,0,0,0.20) !important;
}

html body .tools-tool-header-copy .tools-card-title {
  margin: 0 !important;
}

html body .tools-tool-header-copy .tools-card-text {
  max-width: 900px !important;
}

html body .tools-back-button,
html body .st-key-tools_back_button {
  width: min(100%, 1240px) !important;
  margin: 0 auto 0.85rem !important;
}

html body .st-key-tools_back_button .stButton > button {
  width: auto !important;
  min-width: 160px !important;
  min-height: 38px !important;
  border: 1px solid rgba(104,154,255,0.62) !important;
  border-radius: 999px !important;
  background: rgba(67,135,255,0.14) !important;
  color: #DCE7FA !important;
  -webkit-text-fill-color: #DCE7FA !important;
}

html body .st-key-tools_back_button .stButton > button:hover {
  background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
}

html body .st-key-tools_footer_harmonizer_form,
html body .st-key-tools_translator_form,
html body div[data-testid="stForm"] {
  display: block !important;
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
  padding: 1.15rem !important;
  box-sizing: border-box !important;
  border: 1px solid rgba(104,139,207,0.36) !important;
  border-radius: 16px !important;
  background:
    linear-gradient(145deg, rgba(18,37,70,0.96), rgba(10,20,43,0.98)) !important;
  box-shadow: 0 18px 42px rgba(0,0,0,0.30), inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

html body div[data-testid="stForm"] label,
html body div[data-testid="stForm"] [data-testid="stWidgetLabel"],
html body div[data-testid="stForm"] p {
  color: #DCE7FA !important;
  -webkit-text-fill-color: #DCE7FA !important;
  font-weight: 800 !important;
}

html body div[data-testid="stForm"] input,
html body div[data-testid="stForm"] textarea,
html body div[data-testid="stForm"] div[data-baseweb="input"],
html body div[data-testid="stForm"] div[data-baseweb="base-input"] {
  background: #101A31 !important;
  background-color: #101A31 !important;
  color: #F4FAFF !important;
  -webkit-text-fill-color: #F4FAFF !important;
  border: 1px solid rgba(104,139,207,0.48) !important;
  border-radius: 10px !important;
}

html body div[data-testid="stForm"] input:focus,
html body div[data-testid="stForm"] textarea:focus,
html body div[data-testid="stForm"] div[data-baseweb="input"]:focus-within,
html body div[data-testid="stForm"] div[data-baseweb="base-input"]:focus-within {
  border-color: #61D5F8 !important;
  box-shadow: 0 0 0 3px rgba(67,135,255,0.16) !important;
}

html body div[data-testid="stFormSubmitButton"] > button {
  min-height: 46px !important;
  border: 1px solid #61D5F8 !important;
  border-radius: 10px !important;
  background: linear-gradient(135deg,#4387FF,#315DC5) !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-weight: 900 !important;
}

html body div[data-testid="stFormSubmitButton"] > button:hover {
  background: linear-gradient(135deg,#5A9BFF,#3D70DF) !important;
  transform: translateY(-1px) !important;
}

html body .tools-path {
  display: block !important;
  width: min(100%,1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
  margin-top: 0.35rem !important;
  padding: 0.65rem 0.75rem !important;
  border: 1px solid rgba(57,178,182,0.32) !important;
  border-radius: 9px !important;
  background: rgba(57,178,182,0.07) !important;
  color: #A6F5E9 !important;
  -webkit-text-fill-color: #A6F5E9 !important;
  font-size: 0.76rem !important;
}

html body [data-testid="stAlert"] {
  width: min(100%,1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
}

html body [data-testid="stAlert"] {
  width: min(100%,1160px) !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
}

/* Final dimension lock: same content width and sidebar proportions as the
   other Dashboard modules, with the harmonizer header aligned above its form. */
html body section[data-testid="stSidebar"],
html body div[data-testid="stSidebar"],
html body section[data-testid="stSidebar"] > div,
html body div[data-testid="stSidebar"] > div {
  width: 360px !important;
  min-width: 360px !important;
  max-width: 360px !important;
  background:
    linear-gradient(180deg, rgba(10,16,28,0.96), rgba(8,12,22,0.94)) !important;
  border-right: 1px solid rgba(0,160,227,0.16) !important;
  box-shadow: inset -1px 0 0 rgba(255,255,255,0.025) !important;
}

html body .block-container {
  max-width: 1440px !important;
  padding: 1rem 1.2rem 2rem !important;
}

html body .tools-breadcrumb,
html body .tools-hero,
html body .tools-panel,
html body .st-key-tools_catalog_toolbar,
html body .st-key-tools_back_button,
html body .st-key-tools_harmonizer_header,
html body .st-key-tools_translator_form,
html body div[data-testid="stForm"],
html body div[data-testid="stElementContainer"]:has(.tools-grid),
html body div[data-testid="stElementContainer"]:has(.tools-card),
html body div[data-testid="stElementContainer"]:has(.tools-tool-header-card),
html body div[data-testid="stElementContainer"]:has(.translator-page-width-lock) {
  width: min(100%, 1160px) !important;
  max-width: 1160px !important;
  min-width: 0 !important;
  margin-left: auto !important;
  margin-right: auto !important;
  box-sizing: border-box !important;
}

html body .st-key-tools_catalog_toolbar {
  margin-top: 0.85rem !important;
  margin-bottom: 0.75rem !important;
}

html body .st-key-tools_catalog_toolbar div[data-testid="stTextInput"] {
  width: 100% !important;
}

html body .st-key-tools_harmonizer_header {
  min-height: 112px !important;
  margin-top: 0.15rem !important;
  margin-bottom: 0.8rem !important;
  padding: 1rem 1.15rem !important;
  border: 1px solid rgba(104,139,207,0.36) !important;
  border-radius: 16px !important;
  background:
    radial-gradient(ellipse at 4% 0%, rgba(0,160,227,0.16), transparent 30%),
    linear-gradient(145deg, rgba(18,37,70,0.96), rgba(10,20,43,0.98)) !important;
  box-shadow: 0 18px 42px rgba(0,0,0,0.30), inset 0 1px 0 rgba(255,255,255,0.05) !important;
}

html body .st-key-tools_harmonizer_header [data-testid="stHorizontalBlock"] {
  align-items: center !important;
  gap: 1rem !important;
}

html body .st-key-tools_harmonizer_header img {
  width: 58px !important;
  height: 58px !important;
  object-fit: contain !important;
  border-radius: 11px !important;
}

html body .tools-tool-header-copy {
  min-width: 0 !important;
  max-width: 100% !important;
  overflow: hidden !important;
  padding: 0 !important;
}

html body .tools-tool-header-copy .tools-card-title {
  margin: 0 !important;
  color: #FFFFFF !important;
  -webkit-text-fill-color: #FFFFFF !important;
  font-size: 1.10rem !important;
  font-weight: 900 !important;
}

html body .tools-tool-header-copy .tools-card-text {
  max-width: 900px !important;
  margin-top: 0.35rem !important;
  color: #A9B6CC !important;
  -webkit-text-fill-color: #A9B6CC !important;
  font-size: 0.80rem !important;
  line-height: 1.45 !important;
}

html body .tools-grid > div,
html body .tools-module-card,
html body .tools-card {
  width: 100% !important;
  max-width: 100% !important;
  min-width: 0 !important;
  box-sizing: border-box !important;
  min-height: 142px !important;
  height: 142px !important;
  max-height: 142px !important;
  padding: 0.82rem 0.84rem 0.72rem !important;
  border-radius: 12px !important;
}

html body .tools-grid {
  width: 100% !important;
  max-width: 1160px !important;
  margin-left: auto !important;
  margin-right: auto !important;
}

html body .tools-card-icon {
  width: 42px !important;
  height: 42px !important;
  border-radius: 11px !important;
}

html body .tools-card-title {
  font-size: 0.92rem !important;
  line-height: 1.22 !important;
}

html body .tools-card-text {
  font-size: 0.72rem !important;
  line-height: 1.38 !important;
}

html body .tools-card .stButton > button {
  width: 30px !important;
  min-width: 30px !important;
  max-width: 30px !important;
  height: 30px !important;
  min-height: 30px !important;
  margin-top: 0.55rem !important;
  margin-left: auto !important;
  padding: 0 !important;
  border-radius: 50% !important;
  background: rgba(92,126,194,0.30) !important;
  border-color: rgba(157,184,237,0.34) !important;
  font-size: 0 !important;
}

html body .tools-card .stButton > button::before {
  content: "→" !important;
  color: #E7EEFF !important;
  -webkit-text-fill-color: #E7EEFF !important;
  font-size: 1rem !important;
  line-height: 27px !important;
}

html body .tools-card .stButton > button span,
html body .tools-card .stButton > button p {
  display: none !important;
}

html body .tools-card .stButton > button:hover {
  background: #4387FF !important;
  border-color: #8EB5FF !important;
}
</style>
""",
        unsafe_allow_html=True,
    )


def _scroll_to_tools_loader() -> None:
    components.html(
        """
<script>
(function () {
  try {
    const target = window.parent.document.getElementById(
      "tools-translation-loader"
    );
    if (target) {
      target.scrollIntoView({
        behavior: "smooth",
        block: "start",
        inline: "nearest",
      });
    }
  } catch (error) {
    console.warn("Unable to scroll to Translator loader:", error);
  }
})();
</script>
""",
        height=0,
        scrolling=False,
    )


def _render_loader(
    placeholder: Any,
    title: str,
    detail: str,
    *,
    state: str = "running",
) -> None:
    state_class = {
        "success": "tools-loader-success",
        "error": "tools-loader-error",
    }.get(state, "tools-loader-running")
    symbol = (
        "✓"
        if state == "success"
        else "!"
        if state == "error"
        else ""
    )

    placeholder.markdown(
        f"""
<style>
.tools-loader-success .tools-loader-spinner {{
  border: 1px solid rgba(51,196,129,0.48);
  background: rgba(51,196,129,0.14);
  color: #8AF0B8;
  animation: none;
}}
.tools-loader-error .tools-loader-spinner {{
  border: 1px solid rgba(255,107,107,0.48);
  background: rgba(255,107,107,0.14);
  color: #FFB2B2;
  animation: none;
}}
</style>
<div class="tools-loader {state_class}" role="status" aria-live="polite" aria-busy="true">
  <div class="tools-loader-card">
    <div class="tools-loader-spinner">{symbol}</div>
    <div class="tools-loader-title">{html.escape(title)}</div>
    <div class="tools-loader-detail">{html.escape(detail)}</div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )


def _ppt_logo_data_uri() -> str:
    if not PPT_LOGO_PATH.is_file():
        return ""

    try:
        encoded = base64.b64encode(
            PPT_LOGO_PATH.read_bytes()
        ).decode("ascii")
    except OSError:
        return ""

    return f"data:image/png;base64,{encoded}"


def _render_footer_harmonizer() -> None:
    logo_uri = _ppt_logo_data_uri()
    logo_html = (
        f'<img class="tools-tool-logo" src="{logo_uri}" alt="PPT Footer Harmonizer logo">'
        if logo_uri
        else '<div class="tools-card-icon tools-card-icon-large">▣</div>'
    )

    st.markdown(
        f"""
<div class="tools-tool-header-card">
  <div class="tools-tool-header-main">
    {logo_html}
    <div class="tools-tool-header-copy">
      <div class="tools-card-title">PPT Footer Harmonizer</div>
      <div class="tools-card-text">
        Standardize PowerPoint footers while preserving the original presentation.
        The harmonized copy and audit CSV are created beside the source file.
      </div>
    </div>
  </div>
</div>
""",
        unsafe_allow_html=True,
    )

    with st.form("tools_footer_harmonizer_form", clear_on_submit=False):
        powerpoint_path = st.text_input(
            "PowerPoint file path",
            placeholder=r"P:\path\to\presentation.pptx",
            key="tools_footer_powerpoint_path",
            help="Paste a full Windows path. Quotation marks from Copy as path are removed automatically.",
        )
        footer_text = st.text_input(
            "Footer text",
            value="Marketing Communication – For Professional Clients only.",
            key="tools_footer_text",
            help="This text is added after the slide number and separator.",
        )
        submitted = st.form_submit_button(
            "Harmonize footer",
            type="primary",
            use_container_width=True,
        )

    if not submitted:
        return

    cleaned_path = clean_pasted_path(powerpoint_path)
    input_path = Path(cleaned_path) if cleaned_path else Path()
    loader = st.empty()

    if not cleaned_path:
        st.error("Please enter a PowerPoint file path.")
        return

    if not input_path.exists():
        st.error(f"The selected file does not exist: {input_path}")
        return

    if not input_path.is_file():
        st.error(f"The selected path is not a file: {input_path}")
        return

    if input_path.suffix.casefold() not in {".pptx", ".pptm"}:
        st.error("The selected file must use the .pptx or .pptm extension.")
        return

    if not footer_text.strip():
        st.error("Please enter the footer text.")
        return

    output_path = build_output_path(input_path.resolve())

    _render_loader(
        loader,
        "Harmonizing PowerPoint footer",
        "Processing the presentation in the background and preserving slide 1…",
    )

    try:
        harmonize_presentation(
            input_file=input_path.resolve(),
            output_file=output_path,
            footer_text=footer_text.strip(),
        )
    except Exception as exc:
        loader.empty()
        st.error("Footer harmonization failed.")
        st.exception(exc)
        return

    loader.empty()
    st.success("Footer harmonization completed successfully.")
    st.markdown(
        f"""
<div class='tools-panel'>
  <div class='tools-card-title'>Completed successfully</div>
  <div class='tools-card-text'>The original PowerPoint was not modified.</div>
  <br><b>Output presentation</b><br>
  <span class='tools-path'>{html.escape(str(output_path))}</span>
</div>
""",
        unsafe_allow_html=True,
    )


def render_tools_tab() -> None:
    _apply_tools_css()

    selected_tool = st.session_state.get(
        "tools_selected_tool",
        "",
    )

    if not selected_tool:
        st.markdown(
            '<div class="tools-breadcrumb">Workspace&nbsp;&nbsp;/&nbsp;&nbsp;<strong>Tools</strong></div>',
            unsafe_allow_html=True,
        )
        st.markdown(
            '<div class="tools-hero"><div class="tools-title">Tools</div><div class="tools-subtitle">A workspace for practical fixed income utilities.</div></div>',
            unsafe_allow_html=True,
        )

    if not selected_tool:
        with st.container(key="tools_catalog_toolbar"):
            search_text = st.text_input(
                "Search tools",
                placeholder="Search tools...",
                label_visibility="collapsed",
                key="tools_search",
            )

        normalized_search = str(search_text or "").casefold().strip()
        visible_tools = []
        for tool_name, tool in TOOLS.items():
            searchable = f"{tool_name} {tool['description']}".casefold()
            if normalized_search and normalized_search not in searchable:
                continue
            visible_tools.append((tool_name, tool))

        st.markdown(
            '<div class="tools-panel"><div class="tools-panel-title">Tools</div><div class="tools-grid">',
            unsafe_allow_html=True,
        )

        for tool_index, (tool_name, tool) in enumerate(visible_tools):
            if tool_name == "PPT Footer Harmonizer":
                logo_uri = _ppt_logo_data_uri()
                logo_alt = "PPT Footer Harmonizer logo"
            elif tool_name == "Translator":
                logo_uri = _translator_logo_data_uri()
                logo_alt = "Translator logo"
            else:
                logo_uri = ""
                logo_alt = f"{tool_name} logo"
            logo_html = (
                f'<img class="tools-module-logo" src="{logo_uri}" alt="{html.escape(logo_alt)}">'
                if logo_uri
                else f'<div class="tools-card-icon">{html.escape(tool["icon"])}</div>'
            )
            with st.container(key=f"tools_module_card_{tool_index}"):
                st.markdown(
                    f'<div class="tools-card tools-module-card">'
                    f'<div class="tools-module-top">{logo_html}'
                    f'<div class="tools-module-copy">'
                    f'<div class="tools-card-title">{html.escape(tool_name)}</div>'
                    f'<div class="tools-card-text">{html.escape(tool["description"])}</div>'
                    f'</div></div></div>',
                    unsafe_allow_html=True,
                )
                if st.button(
                    f"Open tool    →",
                    key=f"tools_open_{tool_name}",
                    type="primary",
                    use_container_width=True,
                ):
                    st.session_state["tools_selected_tool"] = tool_name
                    st.rerun()

        if not visible_tools:
            st.info("No tools match the current search.")

        st.markdown(
            '</div></div>',
            unsafe_allow_html=True,
        )
        return

    with st.container(key="tools_back_button"):
        if st.button(
            "← Back to tools",
            key="tools_back",
            use_container_width=False,
        ):
            st.session_state["tools_selected_tool"] = ""
            st.rerun()

    if selected_tool == "PPT Footer Harmonizer":
        _render_footer_harmonizer()
    elif selected_tool == "Translator":
        _translator_vba_workflow_full()
    else:
        st.error("The selected tool is not available.")


if __name__ == "__main__":
    render_tools_tab()

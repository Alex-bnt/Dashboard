"""
Made by Dylan WILDING :) 

footer_harmonizer.py

Reusable PowerPoint footer harmonisation tool.

The tool:

1. Opens a pop-up asking the user to paste the path of a PowerPoint file.
2. Accepts paths copied through Windows "Copy as path", including quotes.
3. Creates a separate copy named:

       Original Name_HARMONIZED.pptx

4. Removes existing footer objects from:
       - individual slides;
       - custom layouts;
       - slide masters.

5. Adds a clean, uniform footer:

       4    |    Marketing Communication – For Professional Clients only.

Footer format:
    - Arial
    - 7 pt
    - Amundi dark blue
    - left aligned
    - no horizontal bar
    - text-based vertical separator aligned with the footer text
    - cover left unchanged by default

6. Creates an audit CSV alongside the output presentation.
7. Leaves the harmonised PowerPoint open for review.

Requirements:
    - Windows
    - Microsoft PowerPoint desktop
    - Python
    - pywin32:

        py -m pip install pywin32

Usage:
    Simply run this script.

    A pop-up will ask for the target PowerPoint path. The user can right-click
    the file in Windows File Explorer, select "Copy as path", and paste the
    resulting value directly into the pop-up.

Example pasted input:

    "P:\\IDT\\TEC\\PRODUCT SPECIALISTS\\PITCH TOOLS\\Footer Harmonizer\\Example.pptx"
"""

from __future__ import annotations

import csv
import os
import re
import shutil
import sys
import time
from pathlib import Path
from typing import Any

import pythoncom
import win32com.client

import tkinter as tk
from tkinter import messagebox, simpledialog


# =============================================================================
# USER-ADJUSTABLE SETTINGS
# =============================================================================

# Footer sentence.
FOOTER_TEXT = (
    "Marketing Communication – For Professional Clients only."
)

# Leave slide 1 unchanged.
SKIP_COVER = True

# Display physical PowerPoint slide numbers:
#
#   Cover = slide 1
#   Contents = slide 2
#
# Set to False if slide 2 should display page number 1.
USE_PHYSICAL_SLIDE_NUMBERS = True

# Height of the bottom zone inspected for existing footer objects.
#
# Existing text, numbers, separators and rules beginning in this zone may be
# identified as footer objects and deleted.
#
# Long source/legal notes generally begin above this zone and are retained.
FOOTER_ZONE_HEIGHT_INCHES = 0.62

# Output suffix.
OUTPUT_SUFFIX = "_HARMONIZED"

# Footer typography.
FONT_NAME = "Arial"
FONT_SIZE = 7.0

# Amundi dark blue.
AMUNDI_DARK_BLUE = (0, 55, 100)

# Prefix assigned to every footer object created by this tool.
#
# This allows the tool to be rerun safely on a previously harmonised deck.
GENERATED_PREFIX = "AMUNDI_HARMONIZED_FOOTER_"


# =============================================================================
# FOOTER POSITIONING
# =============================================================================
#
# All measurements are in inches.
#
# Footer structure:
#
#     page number     |     Marketing Communication...
#
# The page number, pipe and footer sentence are placed in separate text boxes,
# but all three use exactly the same:
#
#     - top position;
#     - height;
#     - font;
#     - font size;
#     - colour;
#     - vertical anchor.
#
# Because the separator is a "|" text character rather than a drawn line, it
# aligns naturally with the baseline of the adjacent footer text.
# =============================================================================

# Distance from the left edge.
PAGE_NUMBER_LEFT_INCHES = 0.35
PAGE_NUMBER_WIDTH_INCHES = 0.22

PIPE_LEFT_INCHES = 0.61
PIPE_WIDTH_INCHES = 0.10

FOOTER_TEXT_LEFT_INCHES = 0.74

# Distance between the bottom of the slide and the bottom of the footer text
# boxes.
TEXT_DISTANCE_FROM_BOTTOM_INCHES = 0.25

# Text-box height.
TEXT_BOX_HEIGHT_INCHES = 0.18

# Right-hand margin for the footer sentence.
RIGHT_MARGIN_INCHES = 0.40


# =============================================================================
# POWERPOINT / OFFICE CONSTANTS
# =============================================================================

MSO_FALSE = 0
MSO_TRUE = -1

MSO_AUTOSHAPE = 1
MSO_GROUP = 6
MSO_LINE = 9
MSO_LINKED_PICTURE = 11
MSO_PICTURE = 13
MSO_PLACEHOLDER = 14

MSO_TEXT_ORIENTATION_HORIZONTAL = 1
MSO_ANCHOR_MIDDLE = 3

PP_ALIGN_LEFT = 1
PP_ALIGN_CENTER = 2

# Native PowerPoint placeholder types.
PP_PLACEHOLDER_SLIDE_NUMBER = 13
PP_PLACEHOLDER_FOOTER = 15
PP_PLACEHOLDER_DATE = 16


# =============================================================================
# KNOWN FOOTER WORDING
# =============================================================================

FOOTER_TEXT_PATTERNS = [
    r"MARKETING COMMUNICATION",
    r"FOR PROFESSIONAL CLIENT",
    r"FOR PROFESSIONAL INVESTOR",
    r"DOCUMENT FOR PROFESSIONAL INVESTOR",
    r"RESERVE AUX INVESTISSEURS PROFESSIONNELS",
    r"RÉSERVÉ AUX INVESTISSEURS PROFESSIONNELS",
    r"COMMUNICATION MARKETING",
    r"AMUNDI TARGET MATURITY FUNDS",
    r"AMUNDI TARGET MATURITY",
    r"AMUNDI BUY\s*&\s*WATCH",
    r"AMUNDI BUY AND WATCH",
    r"AMUNDI ABS\s*[-–—|]",
    r"AMUNDI ABS\s+OCTOBER",
    r"AMUNDI ABS\s+OCTOBRE",
]

COMPILED_FOOTER_PATTERNS = [
    re.compile(pattern, flags=re.IGNORECASE)
    for pattern in FOOTER_TEXT_PATTERNS
]


# =============================================================================
# BASIC HELPERS
# =============================================================================

def log(message: str) -> None:
    """Print a timestamped progress message."""
    print(
        f"[{time.strftime('%H:%M:%S')}] {message}",
        flush=True,
    )


def inches(value: float) -> float:
    """Convert inches to PowerPoint points."""
    return value * 72.0


def rgb(red: int, green: int, blue: int) -> int:
    """Convert RGB components to the integer format used by Office COM."""
    return red + green * 256 + blue * 65536


def clean_text(value: str) -> str:
    """Collapse PowerPoint whitespace for matching and audit output."""
    if not value:
        return ""

    value = str(value)
    value = value.replace("\r", " ")
    value = value.replace("\n", " ")
    value = value.replace("\t", " ")
    value = value.replace("\xa0", " ")

    return re.sub(r"\s+", " ", value).strip()


# =============================================================================
# PATH POP-UP AND PATH CLEANING
# =============================================================================

def clean_pasted_path(raw_path: str) -> str:
    """
    Clean a path pasted from Windows "Copy as path".

    Supported examples:

        "P:\\Folder\\Presentation.pptx"
        'P:\\Folder\\Presentation.pptx'
        “P:\\Folder\\Presentation.pptx”
        P:\\Folder\\Presentation.pptx

    Surrounding quotes and whitespace are removed automatically.
    """
    if raw_path is None:
        return ""

    cleaned = raw_path.strip()

    # Remove accidental line breaks.
    cleaned = cleaned.replace("\r", "")
    cleaned = cleaned.replace("\n", "")

    # Remove a possible leading ampersand sometimes copied from a command.
    if cleaned.startswith("&"):
        cleaned = cleaned[1:].strip()

    quote_pairs = [
        ('"', '"'),
        ("'", "'"),
        ("“", "”"),
        ("‘", "’"),
    ]

    changed = True

    while changed and len(cleaned) >= 2:
        changed = False

        for opening_quote, closing_quote in quote_pairs:
            if (
                cleaned.startswith(opening_quote)
                and cleaned.endswith(closing_quote)
            ):
                cleaned = cleaned[
                    len(opening_quote):
                    len(cleaned) - len(closing_quote)
                ].strip()

                changed = True
                break

    # Expand environment variables, if present.
    cleaned = os.path.expandvars(cleaned)
    cleaned = os.path.expanduser(cleaned)

    return cleaned.strip()


def ask_for_powerpoint_path(root: tk.Tk) -> Path | None:
    """
    Display the main file-path pop-up.

    Returns None if the user cancels.
    """
    raw_path = simpledialog.askstring(
        title="Amundi Footer Harmonizer",
        prompt=(
            "Paste the full path of the PowerPoint presentation.\n\n"
            "You can right-click the file in Windows File Explorer, select "
            "\"Copy as path\", and paste it below.\n\n"
            "Quotation marks will be removed automatically."
        ),
        parent=root,
    )

    if raw_path is None:
        return None

    cleaned_path = clean_pasted_path(raw_path)

    if not cleaned_path:
        messagebox.showerror(
            title="Amundi Footer Harmonizer",
            message="No PowerPoint path was provided.",
            parent=root,
        )

        return None

    return Path(cleaned_path)


def build_output_path(input_file: Path) -> Path:
    """
    Build the output path.

    Example:

        Example.pptx
        -> Example_HARMONIZED.pptx

    If the input already ends in '_HARMONIZED', '_V2' is added instead to avoid
    targeting the input file itself.
    """
    if input_file.stem.upper().endswith(OUTPUT_SUFFIX.upper()):
        output_name = (
            f"{input_file.stem}_V2"
            f"{input_file.suffix}"
        )
    else:
        output_name = (
            f"{input_file.stem}"
            f"{OUTPUT_SUFFIX}"
            f"{input_file.suffix}"
        )

    return input_file.with_name(output_name)


def build_audit_path(output_file: Path) -> Path:
    """Build the audit CSV path."""
    return output_file.with_name(
        f"{output_file.stem}_footer_audit.csv"
    )


def validate_input_file(
    input_file: Path,
    root: tk.Tk,
) -> bool:
    """Validate the chosen PowerPoint file."""
    if not input_file.exists():
        messagebox.showerror(
            title="Amundi Footer Harmonizer",
            message=(
                "The selected file does not exist:\n\n"
                f"{input_file}"
            ),
            parent=root,
        )

        return False

    if not input_file.is_file():
        messagebox.showerror(
            title="Amundi Footer Harmonizer",
            message=(
                "The selected path is not a file:\n\n"
                f"{input_file}"
            ),
            parent=root,
        )

        return False

    if input_file.suffix.lower() != ".pptx":
        messagebox.showerror(
            title="Amundi Footer Harmonizer",
            message=(
                "The selected file must be a .pptx presentation.\n\n"
                f"Selected file:\n{input_file}"
            ),
            parent=root,
        )

        return False

    return True


# =============================================================================
# SHAPE INSPECTION
# =============================================================================

def get_shape_text(shape) -> str:
    """
    Extract text from ordinary text shapes, groups and tables.
    """
    collected: list[str] = []

    # Ordinary text frame.
    try:
        if shape.HasTextFrame and shape.TextFrame.HasText:
            text = shape.TextFrame.TextRange.Text

            if text:
                collected.append(str(text))
    except Exception:
        pass

    # Grouped objects.
    try:
        if shape.Type == MSO_GROUP:
            for group_index in range(
                1,
                shape.GroupItems.Count + 1,
            ):
                child = shape.GroupItems(group_index)
                child_text = get_shape_text(child)

                if child_text:
                    collected.append(child_text)
    except Exception:
        pass

    # Tables.
    try:
        if shape.HasTable:
            table = shape.Table

            for row in range(1, table.Rows.Count + 1):
                for column in range(1, table.Columns.Count + 1):
                    cell_shape = table.Cell(
                        row,
                        column,
                    ).Shape

                    try:
                        if (
                            cell_shape.HasTextFrame
                            and cell_shape.TextFrame.HasText
                        ):
                            cell_text = (
                                cell_shape
                                .TextFrame
                                .TextRange
                                .Text
                            )

                            if cell_text:
                                collected.append(
                                    str(cell_text)
                                )
                    except Exception:
                        pass
    except Exception:
        pass

    return clean_text(" ".join(collected))


def get_placeholder_type(shape) -> int | None:
    """Return the PowerPoint placeholder type, where applicable."""
    try:
        if shape.Type == MSO_PLACEHOLDER:
            return int(shape.PlaceholderFormat.Type)
    except Exception:
        pass

    return None


def is_native_footer_placeholder(shape) -> bool:
    """Identify native footer, date and page-number placeholders."""
    placeholder_type = get_placeholder_type(shape)

    return placeholder_type in {
        PP_PLACEHOLDER_SLIDE_NUMBER,
        PP_PLACEHOLDER_FOOTER,
        PP_PLACEHOLDER_DATE,
    }


def is_picture(shape) -> bool:
    """Identify pictures, including linked pictures."""
    try:
        return int(shape.Type) in {
            MSO_PICTURE,
            MSO_LINKED_PICTURE,
        }
    except Exception:
        return False


def is_generated_shape(shape) -> bool:
    """Identify a footer generated by this tool."""
    try:
        return str(shape.Name).startswith(
            GENERATED_PREFIX
        )
    except Exception:
        return False


def text_matches_footer_pattern(text: str) -> bool:
    """Return True if text clearly belongs to an old footer."""
    if not text:
        return False

    return any(
        pattern.search(text)
        for pattern in COMPILED_FOOTER_PATTERNS
    )


def is_page_number_text(text: str) -> bool:
    """
    Identify a short standalone page number.

    Examples:

        3
        24
        | 24
        24 |
    """
    if not text:
        return False

    simplified = text.strip()

    for character in [
        "|",
        "–",
        "—",
        "-",
    ]:
        simplified = simplified.replace(
            character,
            "",
        )

    simplified = simplified.strip()

    return bool(
        re.fullmatch(
            r"\d{1,3}",
            simplified,
        )
    )


def get_shape_geometry(
    shape,
) -> tuple[float, float, float, float]:
    """Return left, top, width and height in PowerPoint points."""
    try:
        return (
            float(shape.Left),
            float(shape.Top),
            float(shape.Width),
            float(shape.Height),
        )
    except Exception:
        return 0.0, 0.0, 0.0, 0.0


def shape_starts_in_footer_zone(
    shape,
    footer_zone_top: float,
) -> bool:
    """
    Return True when a shape begins inside the footer zone.

    Using the top position protects substantive source and legal notes that
    begin above the footer area but extend towards the bottom.
    """
    _, top, _, _ = get_shape_geometry(shape)

    return top >= footer_zone_top


def is_thin_footer_graphic(
    shape,
    slide_width: float,
    footer_zone_top: float,
) -> bool:
    """
    Identify old footer lines, separators and small rules.

    Pictures are excluded, preserving logos.
    """
    try:
        shape_type = int(shape.Type)
    except Exception:
        return False

    if is_picture(shape):
        return False

    if not shape_starts_in_footer_zone(
        shape,
        footer_zone_top,
    ):
        return False

    _, _, width, height = get_shape_geometry(shape)

    is_line = shape_type == MSO_LINE

    is_thin_horizontal = (
        width >= inches(0.15)
        and height <= inches(0.10)
    )

    is_thin_vertical = (
        width <= inches(0.10)
        and height <= inches(0.45)
    )

    is_small_footer_rectangle = (
        shape_type == MSO_AUTOSHAPE
        and height <= inches(0.18)
        and width <= slide_width * 0.25
    )

    return (
        is_line
        or is_thin_horizontal
        or is_thin_vertical
        or is_small_footer_rectangle
    )


def classify_shape(
    shape,
    slide_width: float,
    footer_zone_top: float,
) -> tuple[str, str]:
    """
    Classify a shape as DELETE or KEEP.

    Returns:

        action, reason
    """
    text = get_shape_text(shape)

    if is_generated_shape(shape):
        return (
            "DELETE",
            "Footer generated by a previous tool run",
        )

    if is_native_footer_placeholder(shape):
        return (
            "DELETE",
            "Native footer/date/page-number placeholder",
        )

    # Preserve pictures such as the Amundi logo.
    if is_picture(shape):
        return (
            "KEEP",
            "Picture preserved",
        )

    if text_matches_footer_pattern(text):
        return (
            "DELETE",
            "Text matches recognised footer wording",
        )

    if (
        shape_starts_in_footer_zone(
            shape,
            footer_zone_top,
        )
        and is_page_number_text(text)
    ):
        return (
            "DELETE",
            "Standalone page number in footer zone",
        )

    if shape_starts_in_footer_zone(
        shape,
        footer_zone_top,
    ):
        # Existing footer labels are generally short.
        #
        # Longer source/legal notes generally start above the footer zone and
        # are therefore preserved.
        if text and len(text) <= 160:
            return (
                "DELETE",
                "Short text object in footer zone",
            )

    if is_thin_footer_graphic(
        shape,
        slide_width,
        footer_zone_top,
    ):
        return (
            "DELETE",
            "Footer separator or rule",
        )

    return (
        "KEEP",
        "Not classified as footer",
    )


# =============================================================================
# AUDIT REPORT
# =============================================================================

AuditRow = dict[str, Any]


def make_audit_row(
    scope: str,
    owner: str,
    shape,
    action: str,
    reason: str,
) -> AuditRow:
    """Create one audit CSV row."""
    left, top, width, height = (
        get_shape_geometry(shape)
    )

    try:
        shape_name = str(shape.Name)
    except Exception:
        shape_name = ""

    try:
        shape_type = int(shape.Type)
    except Exception:
        shape_type = -1

    placeholder_type = get_placeholder_type(
        shape
    )

    return {
        "scope": scope,
        "owner": owner,
        "shape_name": shape_name,
        "shape_type": shape_type,
        "placeholder_type": (
            ""
            if placeholder_type is None
            else placeholder_type
        ),
        "left_pt": round(left, 2),
        "top_pt": round(top, 2),
        "width_pt": round(width, 2),
        "height_pt": round(height, 2),
        "text": get_shape_text(shape),
        "action": action,
        "reason": reason,
    }


def write_audit_report(
    audit_file: Path,
    rows: list[AuditRow],
) -> None:
    """Write the footer audit report to CSV."""
    fieldnames = [
        "scope",
        "owner",
        "shape_name",
        "shape_type",
        "placeholder_type",
        "left_pt",
        "top_pt",
        "width_pt",
        "height_pt",
        "text",
        "action",
        "reason",
    ]

    with audit_file.open(
        "w",
        newline="",
        encoding="utf-8-sig",
    ) as file_handle:
        writer = csv.DictWriter(
            file_handle,
            fieldnames=fieldnames,
        )

        writer.writeheader()
        writer.writerows(rows)


# =============================================================================
# NATIVE POWERPOINT FOOTERS
# =============================================================================

def disable_headers_footers(owner) -> None:
    """Disable PowerPoint's native footer/date/page-number visibility."""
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


# =============================================================================
# EXISTING FOOTER DELETION
# =============================================================================

def clean_shape_collection(
    shapes,
    scope: str,
    owner_name: str,
    slide_width: float,
    footer_zone_top: float,
    audit_rows: list[AuditRow],
) -> int:
    """
    Inspect and delete footer shapes from one Shapes collection.

    Shapes are processed backwards because deleting a shape changes the
    remaining shape indices.
    """
    deleted_count = 0

    for shape_index in range(
        shapes.Count,
        0,
        -1,
    ):
        shape = shapes(shape_index)

        action, reason = classify_shape(
            shape=shape,
            slide_width=slide_width,
            footer_zone_top=footer_zone_top,
        )

        starts_in_footer = (
            shape_starts_in_footer_zone(
                shape,
                footer_zone_top,
            )
        )

        # Record:
        # - everything deleted;
        # - anything retained in the footer zone.
        if (
            action == "DELETE"
            or starts_in_footer
        ):
            audit_rows.append(
                make_audit_row(
                    scope=scope,
                    owner=owner_name,
                    shape=shape,
                    action=action,
                    reason=reason,
                )
            )

        if action == "DELETE":
            try:
                shape.Delete()
                deleted_count += 1
            except Exception as error:
                try:
                    shape_name = str(shape.Name)
                except Exception:
                    shape_name = "Unknown shape"

                log(
                    f"WARNING: Could not delete "
                    f"'{shape_name}' from "
                    f"{scope} {owner_name}: {error}"
                )

    return deleted_count


def clean_masters_and_layouts(
    presentation,
    slide_width: float,
    footer_zone_top: float,
    audit_rows: list[AuditRow],
) -> int:
    """Delete footer objects from every master and custom layout."""
    total_deleted = 0

    log(
        "Cleaning slide masters and custom layouts..."
    )

    for design_index in range(
        1,
        presentation.Designs.Count + 1,
    ):
        design = presentation.Designs(
            design_index
        )

        try:
            design_name = str(design.Name)
        except Exception:
            design_name = (
                f"Design {design_index}"
            )

        master = design.SlideMaster

        master_name = (
            f"{design_name} / Slide Master"
        )

        disable_headers_footers(master)

        total_deleted += clean_shape_collection(
            shapes=master.Shapes,
            scope="MASTER",
            owner_name=master_name,
            slide_width=slide_width,
            footer_zone_top=footer_zone_top,
            audit_rows=audit_rows,
        )

        try:
            layout_count = (
                master.CustomLayouts.Count
            )
        except Exception:
            layout_count = 0

        for layout_index in range(
            1,
            layout_count + 1,
        ):
            layout = master.CustomLayouts(
                layout_index
            )

            try:
                layout_name = str(layout.Name)
            except Exception:
                layout_name = (
                    f"Layout {layout_index}"
                )

            owner_name = (
                f"{design_name} / "
                f"Layout {layout_index}: "
                f"{layout_name}"
            )

            disable_headers_footers(layout)

            total_deleted += (
                clean_shape_collection(
                    shapes=layout.Shapes,
                    scope="LAYOUT",
                    owner_name=owner_name,
                    slide_width=slide_width,
                    footer_zone_top=footer_zone_top,
                    audit_rows=audit_rows,
                )
            )

    return total_deleted


def clean_individual_slides(
    presentation,
    slide_width: float,
    footer_zone_top: float,
    audit_rows: list[AuditRow],
) -> int:
    """Delete footer objects placed directly on individual slides."""
    total_deleted = 0

    log(
        "Cleaning footer objects placed directly on slides..."
    )

    for slide_number in range(
        1,
        presentation.Slides.Count + 1,
    ):
        if (
            SKIP_COVER
            and slide_number == 1
        ):
            log(
                "  Slide 1: cover left unchanged"
            )

            continue

        slide = presentation.Slides(
            slide_number
        )

        disable_headers_footers(slide)

        deleted_on_slide = (
            clean_shape_collection(
                shapes=slide.Shapes,
                scope="SLIDE",
                owner_name=(
                    f"Slide {slide_number}"
                ),
                slide_width=slide_width,
                footer_zone_top=footer_zone_top,
                audit_rows=audit_rows,
            )
        )

        total_deleted += deleted_on_slide

        log(
            f"  Slide {slide_number}: "
            f"deleted {deleted_on_slide} "
            "footer object(s)"
        )

    return total_deleted


# =============================================================================
# NEW FOOTER CREATION
# =============================================================================

def add_footer_text_box(
    slide,
    name: str,
    text: str,
    left: float,
    top: float,
    width: float,
    height: float,
    alignment: int = PP_ALIGN_LEFT,
) -> None:
    """
    Add one transparent Arial 7 dark-blue footer text box.

    All footer components use this same function, ensuring identical font,
    baseline, margins and vertical alignment.
    """
    shape = slide.Shapes.AddTextbox(
        MSO_TEXT_ORIENTATION_HORIZONTAL,
        left,
        top,
        width,
        height,
    )

    shape.Name = (
        f"{GENERATED_PREFIX}{name}"
    )

    shape.Fill.Visible = MSO_FALSE
    shape.Line.Visible = MSO_FALSE

    text_frame = shape.TextFrame

    text_frame.MarginLeft = 0
    text_frame.MarginRight = 0
    text_frame.MarginTop = 0
    text_frame.MarginBottom = 0

    text_frame.VerticalAnchor = (
        MSO_ANCHOR_MIDDLE
    )

    try:
        text_frame.WordWrap = MSO_FALSE
    except Exception:
        pass

    text_range = text_frame.TextRange
    text_range.Text = text

    text_range.Font.Name = FONT_NAME
    text_range.Font.Size = FONT_SIZE
    text_range.Font.Bold = MSO_FALSE
    text_range.Font.Italic = MSO_FALSE
    text_range.Font.Color.RGB = rgb(
        *AMUNDI_DARK_BLUE
    )

    text_range.ParagraphFormat.Alignment = (
        alignment
    )

    try:
        text_range.ParagraphFormat.SpaceBefore = 0
        text_range.ParagraphFormat.SpaceAfter = 0
        text_range.ParagraphFormat.SpaceWithin = 1
    except Exception:
        pass


def add_uniform_footer(
    slide,
    slide_number: int,
    slide_width: float,
    slide_height: float,
) -> None:
    """
    Add the standard footer directly to one slide.

    No horizontal line is added.
    """
    text_height = inches(
        TEXT_BOX_HEIGHT_INCHES
    )

    text_top = (
        slide_height
        - inches(
            TEXT_DISTANCE_FROM_BOTTOM_INCHES
        )
        - text_height
    )

    # -------------------------------------------------------------------------
    # Displayed page number
    # -------------------------------------------------------------------------
    if USE_PHYSICAL_SLIDE_NUMBERS:
        displayed_number = slide_number
    else:
        displayed_number = slide_number - 1

    # -------------------------------------------------------------------------
    # Page number
    # -------------------------------------------------------------------------
    add_footer_text_box(
        slide=slide,
        name="PAGE_NUMBER",
        text=str(displayed_number),
        left=inches(
            PAGE_NUMBER_LEFT_INCHES
        ),
        top=text_top,
        width=inches(
            PAGE_NUMBER_WIDTH_INCHES
        ),
        height=text_height,
        alignment=PP_ALIGN_LEFT,
    )

    # -------------------------------------------------------------------------
    # Text-based vertical separator
    #
    # Using a pipe character rather than a drawn line ensures that it shares
    # the same baseline and vertical centring as the adjacent text.
    # -------------------------------------------------------------------------
    add_footer_text_box(
        slide=slide,
        name="PIPE_SEPARATOR",
        text="|",
        left=inches(
            PIPE_LEFT_INCHES
        ),
        top=text_top,
        width=inches(
            PIPE_WIDTH_INCHES
        ),
        height=text_height,
        alignment=PP_ALIGN_CENTER,
    )

    # -------------------------------------------------------------------------
    # Footer wording
    # -------------------------------------------------------------------------
    footer_left = inches(
        FOOTER_TEXT_LEFT_INCHES
    )

    footer_width = max(
        inches(1.0),
        slide_width
        - footer_left
        - inches(
            RIGHT_MARGIN_INCHES
        ),
    )

    add_footer_text_box(
        slide=slide,
        name="FOOTER_TEXT",
        text=FOOTER_TEXT,
        left=footer_left,
        top=text_top,
        width=footer_width,
        height=text_height,
        alignment=PP_ALIGN_LEFT,
    )


def add_footer_to_all_slides(
    presentation,
) -> None:
    """Add the new footer to every non-cover slide."""
    slide_width = float(
        presentation.PageSetup.SlideWidth
    )

    slide_height = float(
        presentation.PageSetup.SlideHeight
    )

    log(
        "Adding uniform Arial 7 "
        "dark-blue footers..."
    )

    for slide_number in range(
        1,
        presentation.Slides.Count + 1,
    ):
        if (
            SKIP_COVER
            and slide_number == 1
        ):
            continue

        slide = presentation.Slides(
            slide_number
        )

        add_uniform_footer(
            slide=slide,
            slide_number=slide_number,
            slide_width=slide_width,
            slide_height=slide_height,
        )

        log(
            f"  Slide {slide_number}: "
            "uniform footer added"
        )


# =============================================================================
# POWERPOINT PROCESSING
# =============================================================================

def harmonize_presentation(
    input_file: Path,
    output_file: Path,
    audit_file: Path | None = None,
    footer_text: str | None = None,
) -> tuple[int, int, int]:
    """
    Process the selected presentation.

    Returns:
        slide count,
        objects deleted from masters/layouts,
        objects deleted from slides.
    """
    log(f"Input:  {input_file}")
    log(f"Output: {output_file}")

    log(
        "Creating file-level working copy..."
    )

    shutil.copy2(
        input_file,
        output_file,
    )

    powerpoint = None
    presentation = None

    audit_rows: list[AuditRow] = []
    original_footer_text = FOOTER_TEXT

    if footer_text is not None and str(footer_text).strip():
        globals()["FOOTER_TEXT"] = str(footer_text).strip()

    try:
        pythoncom.CoInitialize()

        log(
            "Launching Microsoft PowerPoint..."
        )

        powerpoint = (
            win32com.client.gencache
            .EnsureDispatch(
                "PowerPoint.Application"
            )
        )

        powerpoint.Visible = False
        powerpoint.DisplayAlerts = 0

        log(
            "Opening output presentation..."
        )

        presentation = (
            powerpoint.Presentations.Open(
                str(output_file),
                False,  # ReadOnly
                False,  # Untitled
                False,  # WithWindow
            )
        )

        slide_width = float(
            presentation
            .PageSetup
            .SlideWidth
        )

        slide_height = float(
            presentation
            .PageSetup
            .SlideHeight
        )

        slide_count = int(
            presentation.Slides.Count
        )

        footer_zone_top = (
            slide_height
            - inches(
                FOOTER_ZONE_HEIGHT_INCHES
            )
        )

        log(
            "Presentation dimensions: "
            f"{slide_width / 72:.2f} × "
            f"{slide_height / 72:.2f} inches"
        )

        log(
            f"Slide count: {slide_count}"
        )

        # Disable native presentation-level footer settings.
        disable_headers_footers(
            presentation
        )

        # Delete old footer objects.
        deleted_from_masters = (
            clean_masters_and_layouts(
                presentation=presentation,
                slide_width=slide_width,
                footer_zone_top=footer_zone_top,
                audit_rows=audit_rows,
            )
        )

        deleted_from_slides = (
            clean_individual_slides(
                presentation=presentation,
                slide_width=slide_width,
                footer_zone_top=footer_zone_top,
                audit_rows=audit_rows,
            )
        )

        # Add new standard footer.
        add_footer_to_all_slides(
            presentation
        )

        if audit_file is not None:
            log(
                "Writing footer audit report..."
            )

            write_audit_report(
                audit_file=audit_file,
                rows=audit_rows,
            )

        log(
            "Saving harmonized presentation..."
        )

        presentation.Save()

        log("=" * 78)
        log("SUCCESS")
        log(f"Created: {output_file}")
        if audit_file is not None:
            log(f"Audit:   {audit_file}")
        log(
            "Objects deleted from "
            f"masters/layouts: "
            f"{deleted_from_masters}"
        )
        log(
            "Objects deleted directly "
            f"from slides: "
            f"{deleted_from_slides}"
        )
        log(
            f"Footer style: "
            f"{FONT_NAME}, "
            f"{FONT_SIZE:g} pt, "
            "Amundi dark blue"
        )
        log(
            "No horizontal rule was added."
        )
        log(
            "The separator is a text pipe "
            "aligned with the footer wording."
        )
        log(
            "The harmonized presentation was processed in the background."
        )
        log("=" * 78)

        return (
            slide_count,
            deleted_from_masters,
            deleted_from_slides,
        )

    except Exception:
        log(
            "ERROR: Footer harmonisation failed."
        )

        # Close a partially modified output if possible.
        if presentation is not None:
            try:
                presentation.Close()
            except Exception:
                pass

        # Remove an incomplete output file.
        if output_file.exists():
            try:
                output_file.unlink()
            except Exception:
                pass

        raise

    finally:
        globals()["FOOTER_TEXT"] = original_footer_text

        if powerpoint is not None:
            try:
                powerpoint.DisplayAlerts = 1
            except Exception:
                pass

        try:
            pythoncom.CoUninitialize()
        except Exception:
            pass


# =============================================================================
# GUI MAIN
# =============================================================================

def main() -> None:
    """
    Launch the streamlined user interface and process the selected PowerPoint.
    """
    root = tk.Tk()
    root.withdraw()

    try:
        input_file = ask_for_powerpoint_path(
            root
        )

        if input_file is None:
            return

        if not validate_input_file(
            input_file,
            root,
        ):
            return

        input_file = input_file.resolve()

        output_file = build_output_path(
            input_file
        )

        audit_file = build_audit_path(
            output_file
        )

        # ---------------------------------------------------------------------
        # Existing output confirmation
        # ---------------------------------------------------------------------
        if output_file.exists():
            overwrite = messagebox.askyesno(
                title="Amundi Footer Harmonizer",
                message=(
                    "The harmonized output already exists:\n\n"
                    f"{output_file}\n\n"
                    "Do you want to overwrite it?"
                ),
                parent=root,
            )

            if not overwrite:
                return

            try:
                output_file.unlink()
            except PermissionError:
                messagebox.showerror(
                    title="Amundi Footer Harmonizer",
                    message=(
                        "The existing output file cannot be overwritten.\n\n"
                        "Please close it in PowerPoint, Outlook, Teams and "
                        "Windows File Explorer's preview pane, then try again."
                    ),
                    parent=root,
                )

                return

        if audit_file.exists():
            try:
                audit_file.unlink()
            except PermissionError:
                messagebox.showerror(
                    title="Amundi Footer Harmonizer",
                    message=(
                        "The existing audit CSV cannot be overwritten:\n\n"
                        f"{audit_file}\n\n"
                        "Please close it and try again."
                    ),
                    parent=root,
                )

                return

        # ---------------------------------------------------------------------
        # User confirmation
        # ---------------------------------------------------------------------
        proceed = messagebox.askyesno(
            title="Amundi Footer Harmonizer",
            message=(
                "The following presentation will be processed:\n\n"
                f"{input_file}\n\n"
                "A separate copy will be created here:\n\n"
                f"{output_file}\n\n"
                "The original presentation will not be modified.\n\n"
                "Continue?"
            ),
            parent=root,
        )

        if not proceed:
            return

        # ---------------------------------------------------------------------
        # Process the presentation
        # ---------------------------------------------------------------------
        (
            slide_count,
            deleted_from_masters,
            deleted_from_slides,
        ) = harmonize_presentation(
            input_file=input_file,
            output_file=output_file,
            audit_file=audit_file,
        )

        # ---------------------------------------------------------------------
        # Success message
        # ---------------------------------------------------------------------
        messagebox.showinfo(
            title="Amundi Footer Harmonizer",
            message=(
                "Footer harmonisation completed successfully.\n\n"
                f"Slides processed: {slide_count}\n\n"
                f"Output:\n{output_file}\n\n"
                f"Audit report:\n{audit_file}\n\n"
                "The harmonized presentation has been left open in "
                "PowerPoint for review."
            ),
            parent=root,
        )

    except Exception as error:
        log(
            f"FATAL ERROR: {error}"
        )

        messagebox.showerror(
            title="Amundi Footer Harmonizer – Error",
            message=(
                "Footer harmonisation failed.\n\n"
                f"{error}\n\n"
                "Confirm that:\n"
                "• Microsoft PowerPoint is installed;\n"
                "• the source file is not locked;\n"
                "• the output file is not already open;\n"
                "• pywin32 is installed."
            ),
            parent=root,
        )

    finally:
        try:
            root.destroy()
        except Exception:
            pass


if __name__ == "__main__":
    main()

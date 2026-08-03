"""Create, inspect, validate, render, and safely text-edit Office deliverables.

New documents are generated from declarative JSON. Existing Office packages are
only edited through explicit text/page operations on a temporary copy and are
validated before an atomic replacement. The package intentionally excludes
complex OOXML objects such as SmartArt, charts, tracked changes, and grouped
vector artwork.
"""

from __future__ import annotations

import copy
import json
import os
import re
import shutil
import subprocess
import tempfile
import xml.etree.ElementTree as ET
import zipfile
from collections.abc import Iterable
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.section import WD_SECTION
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Mm, Pt
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_CONNECTOR, MSO_SHAPE
from pptx.enum.text import PP_ALIGN
from pptx.util import Inches as PptInches
from pptx.util import Pt as PptPt


class OfficeDeliverablesError(ValueError):
    """Raised when an Office operation cannot be performed safely."""


DOCX_REQUIRED = {"[Content_Types].xml", "word/document.xml", "_rels/.rels"}
PPTX_REQUIRED = {"[Content_Types].xml", "ppt/presentation.xml", "_rels/.rels"}
PLACEHOLDER_PATTERN = re.compile(
    r"(?:\[\[[^\]]+\]\]|\{\{[^}]+\}\}|\bTODO\b)", re.IGNORECASE
)
PAGE_PRESETS_MM = {
    "a4": (210.0, 297.0),
    "a3": (297.0, 420.0),
    "letter": (215.9, 279.4),
    "legal": (215.9, 355.6),
}
CANVAS_PRESETS_MM = {
    "widescreen": (338.658, 190.5),
    "a4_portrait": (210.0, 297.0),
    "a3_portrait": (297.0, 420.0),
    "story_portrait": (228.6, 406.4),
}


def _as_path(value: str | Path, suffix: str, *, must_exist: bool) -> Path:
    path = Path(value).expanduser()
    if path.suffix.lower() != suffix:
        raise OfficeDeliverablesError(f"Expected a {suffix} path: {path}")
    if must_exist and not path.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {path}")
    return path.resolve()


def _new_output(value: str | Path, suffix: str) -> Path:
    path = _as_path(value, suffix, must_exist=False)
    if path.exists():
        raise OfficeDeliverablesError(f"Refusing to overwrite existing file: {path}")
    path.parent.mkdir(parents=True, exist_ok=True)
    return path


def load_spec(spec_path: str | Path) -> dict[str, Any]:
    """Load an object-valued JSON spec from a local file."""
    path = Path(spec_path).expanduser()
    if path.suffix.lower() != ".json" or not path.is_file():
        raise OfficeDeliverablesError("spec_path must be an existing .json file")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise OfficeDeliverablesError(f"Invalid JSON spec: {error.msg}") from error
    if not isinstance(data, dict):
        raise OfficeDeliverablesError("The JSON spec root must be an object")
    return data


def load_edits(edits_path: str | Path) -> list[dict[str, Any]]:
    """Load a JSON edit plan, accepting either a list or an {edits: [...]} object."""
    path = Path(edits_path).expanduser()
    if path.suffix.lower() != ".json" or not path.is_file():
        raise OfficeDeliverablesError("edits_path must be an existing .json file")
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except json.JSONDecodeError as error:
        raise OfficeDeliverablesError(f"Invalid JSON edit plan: {error.msg}") from error
    edits = data.get("edits") if isinstance(data, dict) else data
    if not isinstance(edits, list) or not edits:
        raise OfficeDeliverablesError("The edit plan must contain a non-empty edits list")
    if not all(isinstance(edit, dict) for edit in edits):
        raise OfficeDeliverablesError("Each edit-plan entry must be an object")
    return edits


def _text(value: Any, field: str) -> str:
    if not isinstance(value, str) or not value.strip():
        raise OfficeDeliverablesError(f"{field} must be a non-empty string")
    return value.strip()


def _number(value: Any, field: str, *, minimum: float = 0.0) -> float:
    if not isinstance(value, (int, float)) or isinstance(value, bool) or value <= minimum:
        raise OfficeDeliverablesError(f"{field} must be a number greater than {minimum}")
    return float(value)


def _hex(value: Any, field: str, default: str) -> RGBColor:
    raw = default if value is None else value
    if not isinstance(raw, str) or not re.fullmatch(r"#[0-9A-Fa-f]{6}", raw):
        raise OfficeDeliverablesError(f"{field} must use #RRGGBB format")
    return RGBColor.from_string(raw[1:].upper())


def _run(command: list[str], step: str, timeout: int = 180) -> None:
    try:
        result = subprocess.run(command, capture_output=True, check=False, text=True, timeout=timeout)
    except subprocess.TimeoutExpired as error:
        raise RuntimeError(f"{step} timed out after {timeout} seconds") from error
    if result.returncode:
        detail = (result.stderr or result.stdout or "no diagnostic output").strip()
        raise RuntimeError(f"{step} failed: {detail}")


def _merge_dict(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = copy.deepcopy(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = _merge_dict(result[key], value)
        else:
            result[key] = copy.deepcopy(value)
    return result


def _template_spec(spec: dict[str, Any]) -> dict[str, Any]:
    templates = spec.get("templates", {})
    selected = spec.get("template")
    if selected is None:
        return spec
    if isinstance(selected, str):
        if not isinstance(templates, dict) or not isinstance(templates.get(selected), dict):
            raise OfficeDeliverablesError("template must name an object in templates")
        base = templates[selected]
    elif isinstance(selected, dict):
        base = selected
    else:
        raise OfficeDeliverablesError("template must be a template name or object")
    if not isinstance(base, dict):
        raise OfficeDeliverablesError("template must resolve to an object")
    override = {key: value for key, value in spec.items() if key not in {"template", "templates"}}
    return _merge_dict(base, override)


# ---------------------------------------------------------------------------
# DOCX creation and page setup


def _page_size_mm(page: dict[str, Any]) -> tuple[float, float]:
    if not isinstance(page, dict):
        raise OfficeDeliverablesError("page must be an object")
    if "width_mm" in page or "height_mm" in page:
        width = _number(page.get("width_mm"), "page.width_mm")
        height = _number(page.get("height_mm"), "page.height_mm")
    else:
        preset = str(page.get("preset", page.get("size", "a4"))).lower()
        if preset not in PAGE_PRESETS_MM:
            raise OfficeDeliverablesError(
                "page.preset must be A4, A3, Letter, Legal, or provide width_mm and height_mm"
            )
        width, height = PAGE_PRESETS_MM[preset]
    orientation = str(page.get("orientation", "portrait")).lower()
    if orientation not in {"portrait", "landscape"}:
        raise OfficeDeliverablesError("page.orientation must be portrait or landscape")
    if orientation == "landscape" and height > width:
        width, height = height, width
    if orientation == "portrait" and width > height:
        width, height = height, width
    return width, height


def _set_docx_page(section: Any, page: dict[str, Any]) -> None:
    width, height = _page_size_mm(page)
    section.page_width, section.page_height = Mm(width), Mm(height)
    margins_mm = page.get("margins_mm")
    if margins_mm is None and "margins_cm" in page:
        margins_cm = page["margins_cm"]
        if not isinstance(margins_cm, dict):
            raise OfficeDeliverablesError("page.margins_cm must be an object")
        margins_mm = {key: value * 10 for key, value in margins_cm.items()}
    margins_mm = margins_mm or {}
    if not isinstance(margins_mm, dict):
        raise OfficeDeliverablesError("page.margins_mm must be an object")
    for name, target in (("top", "top_margin"), ("right", "right_margin"), ("bottom", "bottom_margin"), ("left", "left_margin")):
        value = _number(margins_mm.get(name, 25.4), f"page.margins_mm.{name}")
        setattr(section, target, Mm(value))
    for name, target in (("header_distance_mm", "header_distance"), ("footer_distance_mm", "footer_distance")):
        if name in page:
            setattr(section, target, Mm(_number(page[name], f"page.{name}")))


def _set_header_footer(section: Any, template: dict[str, Any]) -> None:
    for part_name in ("header", "footer"):
        value = template.get(part_name)
        if value is None:
            continue
        if isinstance(value, str):
            text, alignment = value, "center"
        elif isinstance(value, dict):
            text = _text(value.get("text"), f"{part_name}.text")
            alignment = value.get("align", "center")
        else:
            raise OfficeDeliverablesError(f"{part_name} must be a string or object")
        paragraph = getattr(section, part_name).paragraphs[0]
        paragraph.text = text
        paragraph.alignment = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
        }.get(alignment, WD_ALIGN_PARAGRAPH.CENTER)


def _configure_docx(document: Document, spec: dict[str, Any]) -> None:
    page = spec.get("page", {})
    _set_docx_page(document.sections[0], page)
    template = spec.get("document_template", {})
    if template and not isinstance(template, dict):
        raise OfficeDeliverablesError("document_template must be an object")
    _set_header_footer(document.sections[0], template)
    theme = spec.get("theme", {})
    if not isinstance(theme, dict):
        raise OfficeDeliverablesError("theme must be an object")
    fonts = theme.get("fonts", {})
    if fonts and not isinstance(fonts, dict):
        raise OfficeDeliverablesError("theme.fonts must be an object")
    normal = document.styles["Normal"]
    normal.font.name = fonts.get("body", spec.get("font", "Aptos"))
    normal.font.size = Pt(spec.get("font_size_pt", theme.get("body_size_pt", 11)))


def _add_docx_block(document: Document, block: dict[str, Any]) -> None:
    kind = block.get("type")
    if kind == "heading":
        level = block.get("level", 1)
        if not isinstance(level, int) or not 0 <= level <= 9:
            raise OfficeDeliverablesError("heading.level must be an integer from 0 through 9")
        document.add_heading(_text(block.get("text"), "heading.text"), level=level)
    elif kind == "paragraph":
        paragraph = document.add_paragraph()
        paragraph.alignment = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }.get(block.get("align", "left"), WD_ALIGN_PARAGRAPH.LEFT)
        run = paragraph.add_run(_text(block.get("text"), "paragraph.text"))
        run.bold = bool(block.get("bold", False))
        run.italic = bool(block.get("italic", False))
    elif kind in {"bullets", "numbered"}:
        items = block.get("items")
        if not isinstance(items, list) or not items:
            raise OfficeDeliverablesError(f"{kind}.items must be a non-empty list")
        style = "List Bullet" if kind == "bullets" else "List Number"
        for item in items:
            document.add_paragraph(_text(item, f"{kind}.items"), style=style)
    elif kind == "table":
        headers, rows = block.get("headers"), block.get("rows")
        if not isinstance(headers, list) or not headers or not isinstance(rows, list):
            raise OfficeDeliverablesError("table requires non-empty headers and a rows list")
        table = document.add_table(rows=1, cols=len(headers))
        table.style = "Table Grid"
        for cell, value in zip(table.rows[0].cells, headers, strict=True):
            cell.text = _text(value, "table.headers")
        for row in rows:
            if not isinstance(row, list) or len(row) != len(headers):
                raise OfficeDeliverablesError("Every table row must match header length")
            for cell, value in zip(table.add_row().cells, row, strict=True):
                cell.text = str(value)
    elif kind == "image":
        image_path = Path(_text(block.get("path"), "image.path")).expanduser()
        if not image_path.is_file():
            raise OfficeDeliverablesError(f"Image does not exist: {image_path}")
        width = _number(block.get("width_inches", 5.5), "image.width_inches")
        document.add_picture(str(image_path), width=Inches(width))
        if caption := block.get("caption"):
            paragraph = document.add_paragraph(_text(caption, "image.caption"))
            paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif kind == "page_break":
        document.add_page_break()
    elif kind == "section_break":
        page = block.get("page")
        if not isinstance(page, dict):
            raise OfficeDeliverablesError("section_break.page must be an object")
        section = document.add_section(WD_SECTION.NEW_PAGE)
        _set_docx_page(section, page)
        _set_header_footer(section, block.get("document_template", {}))
    else:
        raise OfficeDeliverablesError(f"Unsupported DOCX block type: {kind!r}")


def create_docx(spec: dict[str, Any], output_path: str | Path) -> dict[str, Any]:
    """Create a new editable DOCX with custom page and template configuration."""
    output = _new_output(output_path, ".docx")
    resolved = _template_spec(spec)
    document = Document()
    _configure_docx(document, resolved)
    metadata = resolved.get("metadata", {})
    if not isinstance(metadata, dict):
        raise OfficeDeliverablesError("metadata must be an object")
    document.core_properties.title = metadata.get("title", "")
    document.core_properties.author = metadata.get("author", "")
    blocks = resolved.get("blocks", [])
    if not isinstance(blocks, list):
        raise OfficeDeliverablesError("blocks must be a list")
    for block in blocks:
        if not isinstance(block, dict):
            raise OfficeDeliverablesError("Each DOCX block must be an object")
        _add_docx_block(document, block)
    document.save(output)
    return {"success": True, "output_path": str(output), "block_count": len(blocks), "section_count": len(document.sections)}


# ---------------------------------------------------------------------------
# PPTX creation


def _canvas_mm(canvas: dict[str, Any] | None) -> tuple[float, float]:
    canvas = canvas or {}
    if not isinstance(canvas, dict):
        raise OfficeDeliverablesError("canvas must be an object")
    if "width_mm" in canvas or "height_mm" in canvas:
        return _number(canvas.get("width_mm"), "canvas.width_mm"), _number(canvas.get("height_mm"), "canvas.height_mm")
    preset = str(canvas.get("preset", "widescreen")).lower()
    if preset not in CANVAS_PRESETS_MM:
        raise OfficeDeliverablesError("canvas.preset is unknown; use width_mm and height_mm for a custom canvas")
    return CANVAS_PRESETS_MM[preset]


def _mm(value: float) -> float:
    return value / 25.4


def _theme(spec: dict[str, Any]) -> dict[str, Any]:
    theme = spec.get("theme", {})
    if not isinstance(theme, dict):
        raise OfficeDeliverablesError("theme must be an object")
    fonts = theme.get("fonts", {})
    if fonts and not isinstance(fonts, dict):
        raise OfficeDeliverablesError("theme.fonts must be an object")
    return {
        "primary": _hex(theme.get("primary"), "theme.primary", "#0F263D"),
        "accent": _hex(theme.get("accent"), "theme.accent", "#F58220"),
        "background": _hex(theme.get("background"), "theme.background", "#F6F9FC"),
        "ink": _hex(theme.get("ink"), "theme.ink", "#1C252F"),
        "muted": _hex(theme.get("muted"), "theme.muted", "#5A6978"),
        "white": RGBColor(255, 255, 255),
        "heading_font": fonts.get("heading", "Aptos Display"),
        "body_font": fonts.get("body", "Aptos"),
    }


def _ppt_text(slide: Any, value: str, x: float, y: float, w: float, h: float, *, size: int, color: RGBColor, bold: bool = False, align: Any = PP_ALIGN.LEFT, font: str = "Aptos") -> None:
    box = slide.shapes.add_textbox(PptInches(x), PptInches(y), PptInches(w), PptInches(h))
    frame = box.text_frame
    frame.clear()
    frame.word_wrap = True
    frame.margin_left = frame.margin_right = frame.margin_top = frame.margin_bottom = PptInches(0.03)
    paragraph = frame.paragraphs[0]
    paragraph.text = value
    paragraph.alignment = align
    run = paragraph.runs[0]
    run.font.name = font
    run.font.size = PptPt(size)
    run.font.bold = bold
    run.font.color.rgb = color


def _ppt_rect(slide: Any, x: float, y: float, w: float, h: float, fill: RGBColor, *, rounded: bool = False, line: RGBColor | None = None) -> None:
    shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounded else MSO_SHAPE.RECTANGLE, PptInches(x), PptInches(y), PptInches(w), PptInches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    shape.line.color.rgb = line or fill


def _ppt_bullets(slide: Any, values: list[Any], x: float, y: float, w: float, h: float, *, size: int, color: RGBColor, font: str = "Aptos") -> None:
    if not isinstance(values, list) or not values:
        raise OfficeDeliverablesError("bullets must be a non-empty list")
    _ppt_text(slide, "\n".join(f"• {_text(value, 'bullets item')}" for value in values), x, y, w, h, size=size, color=color, font=font)


def _ppt_image(slide: Any, path_value: Any, x: float, y: float, w: float, h: float) -> None:
    path = Path(_text(path_value, "image_path")).expanduser()
    if not path.is_file():
        raise OfficeDeliverablesError(f"Image does not exist: {path}")
    slide.shapes.add_picture(str(path), PptInches(x), PptInches(y), width=PptInches(w), height=PptInches(h))


def _ppt_header(slide: Any, title: str, subtitle: str | None, theme: dict[str, Any]) -> None:
    _ppt_rect(slide, 0.55, 0.42, 0.14, 0.72, theme["accent"])
    _ppt_text(slide, title, 0.82, 0.37, 11.4, 0.55, size=27, color=theme["primary"], bold=True, font=theme["heading_font"])
    if subtitle:
        _ppt_text(slide, subtitle, 0.84, 0.96, 11.2, 0.24, size=11, color=theme["muted"], font=theme["body_font"])


def _legacy_slide(presentation: Presentation, slide: Any, spec: dict[str, Any], theme: dict[str, Any], index: int) -> None:
    layout = spec.get("layout", "content")
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = theme["primary"] if layout in {"title", "closing"} else theme["background"]
    title = _text(spec.get("title"), "slide.title")
    subtitle = spec.get("subtitle")
    if subtitle is not None:
        subtitle = _text(subtitle, "slide.subtitle")
    if layout == "title":
        _ppt_rect(slide, 0.72, 0.72, 2.8, 0.34, theme["accent"], rounded=True)
        _ppt_text(slide, spec.get("eyebrow", "PRESENTATION"), 0.82, 0.78, 2.55, 0.18, size=10, color=theme["white"], bold=True, align=PP_ALIGN.CENTER, font=theme["body_font"])
        _ppt_text(slide, title, 0.72, 1.42, 9.1, 1.55, size=30, color=theme["white"], bold=True, font=theme["heading_font"])
        if subtitle:
            _ppt_text(slide, subtitle, 0.75, 3.28, 8.7, 0.6, size=16, color=theme["white"], font=theme["body_font"])
        if presenter := spec.get("presenter"):
            _ppt_text(slide, _text(presenter, "slide.presenter"), 0.75, 5.15, 5.5, 0.4, size=16, color=theme["white"], bold=True, font=theme["body_font"])
    elif layout == "content":
        _ppt_header(slide, title, subtitle, theme)
        if text_value := spec.get("text"):
            _ppt_text(slide, _text(text_value, "slide.text"), 0.85, 1.62, 11.5, 0.7, size=17, color=theme["ink"], font=theme["body_font"])
        if values := spec.get("bullets"):
            _ppt_bullets(slide, values, 0.95, 2.45, 10.8, 3.8, size=18, color=theme["ink"], font=theme["body_font"])
    elif layout == "two_column":
        _ppt_header(slide, title, subtitle, theme)
        for x, column in ((0.75, spec.get("left")), (6.85, spec.get("right"))):
            if not isinstance(column, dict):
                raise OfficeDeliverablesError("two_column slides require left and right objects")
            _ppt_rect(slide, x, 1.55, 5.7, 4.85, theme["white"], rounded=True, line=RGBColor(214, 224, 234))
            _ppt_text(slide, _text(column.get("heading"), "column.heading"), x + 0.3, 1.87, 4.95, 0.42, size=19, color=theme["primary"], bold=True, font=theme["heading_font"])
            if column.get("bullets"):
                _ppt_bullets(slide, column["bullets"], x + 0.3, 2.55, 4.92, 3.2, size=15, color=theme["ink"], font=theme["body_font"])
            elif column.get("text"):
                _ppt_text(slide, _text(column["text"], "column.text"), x + 0.3, 2.55, 4.92, 3.2, size=15, color=theme["ink"], font=theme["body_font"])
    elif layout == "cards":
        _ppt_header(slide, title, subtitle, theme)
        cards = spec.get("cards")
        if not isinstance(cards, list) or not 1 <= len(cards) <= 4:
            raise OfficeDeliverablesError("cards layout requires one through four cards")
        for card_index, card in enumerate(cards):
            if not isinstance(card, dict):
                raise OfficeDeliverablesError("Each card must be an object")
            column, row = card_index % 2, card_index // 2
            x, y = 0.78 + column * 6.05, 1.6 + row * 2.25
            _ppt_rect(slide, x, y, 5.6, 1.8, theme["white"], rounded=True, line=RGBColor(214, 224, 234))
            _ppt_rect(slide, x, y, 0.08, 1.8, theme["accent"])
            _ppt_text(slide, _text(card.get("heading"), "card.heading"), x + 0.3, y + 0.2, 5.0, 0.35, size=17, color=theme["primary"], bold=True, font=theme["heading_font"])
            _ppt_text(slide, _text(card.get("text"), "card.text"), x + 0.3, y + 0.72, 4.95, 0.75, size=13, color=theme["muted"], font=theme["body_font"])
    elif layout in {"image_right", "image_left"}:
        _ppt_header(slide, title, subtitle, theme)
        image_x, text_x = (7.0, 0.8) if layout == "image_right" else (0.8, 6.85)
        _ppt_image(slide, spec.get("image_path"), image_x, 1.55, 5.45, 4.7)
        if spec.get("bullets"):
            _ppt_bullets(slide, spec["bullets"], text_x, 1.8, 5.1, 3.9, size=17, color=theme["ink"], font=theme["body_font"])
        elif spec.get("text"):
            _ppt_text(slide, _text(spec["text"], "slide.text"), text_x, 1.8, 5.1, 3.9, size=17, color=theme["ink"], font=theme["body_font"])
    elif layout == "closing":
        _ppt_text(slide, title, 0.72, 1.2, 9.6, 0.7, size=30, color=theme["white"], bold=True, font=theme["heading_font"])
        if subtitle:
            _ppt_text(slide, subtitle, 0.75, 2.02, 8.7, 0.6, size=17, color=theme["white"], font=theme["body_font"])
        if takeaway := spec.get("takeaway"):
            _ppt_rect(slide, 0.75, 3.1, 9.8, 1.2, RGBColor(24, 57, 86), rounded=True)
            _ppt_text(slide, _text(takeaway, "slide.takeaway"), 1.05, 3.45, 9.2, 0.45, size=17, color=theme["white"], bold=True, align=PP_ALIGN.CENTER, font=theme["body_font"])
    else:
        raise OfficeDeliverablesError(f"Unsupported PPTX layout: {layout!r}")
    if layout != "title":
        _ppt_text(slide, str(index), 12.1, 7.05, 0.45, 0.2, size=9, color=theme["white"] if layout == "closing" else theme["muted"], bold=True, align=PP_ALIGN.RIGHT, font=theme["body_font"])


def _binding(value: Any, bindings: dict[str, Any]) -> Any:
    if isinstance(value, str):
        return re.sub(r"\{\{([A-Za-z_][A-Za-z0-9_]*)\}\}", lambda match: str(bindings.get(match.group(1), match.group(0))), value)
    if isinstance(value, list):
        return [_binding(item, bindings) for item in value]
    if isinstance(value, dict):
        return {key: _binding(item, bindings) for key, item in value.items()}
    return value


def _element_box(element: dict[str, Any], canvas: tuple[float, float]) -> tuple[float, float, float, float]:
    try:
        x = _number(element["x_mm"], "element.x_mm", minimum=-0.0001)
        y = _number(element["y_mm"], "element.y_mm", minimum=-0.0001)
        width = _number(element["width_mm"], "element.width_mm")
        height = _number(element["height_mm"], "element.height_mm")
    except KeyError as error:
        raise OfficeDeliverablesError(f"Custom element is missing {error.args[0]}") from error
    if x + width > canvas[0] + 0.01 or y + height > canvas[1] + 0.01:
        raise OfficeDeliverablesError("Custom element exceeds the configured canvas bounds")
    return x, y, width, height


def _element_style(element: dict[str, Any], theme: dict[str, Any]) -> dict[str, Any]:
    style = element.get("style", {})
    if style and not isinstance(style, dict):
        raise OfficeDeliverablesError("element.style must be an object")
    return {
        "fill": _hex(style.get("fill"), "element.style.fill", "#FFFFFF"),
        "line": _hex(style.get("line"), "element.style.line", "#FFFFFF"),
        "color": _hex(style.get("color"), "element.style.color", "#1C252F"),
        "font": style.get("font", theme["body_font"]),
        "font_size_pt": style.get("font_size_pt", 12),
        "bold": bool(style.get("bold", False)),
        "align": style.get("align", "left"),
        "rounded": bool(style.get("rounded", False)),
        "line_width_pt": style.get("line_width_pt", 1),
    }


def _add_custom_element(slide: Any, element: dict[str, Any], canvas: tuple[float, float], theme: dict[str, Any]) -> None:
    if not isinstance(element, dict):
        raise OfficeDeliverablesError("Each custom element must be an object")
    kind = element.get("type")
    x, y, width, height = _element_box(element, canvas)
    style = _element_style(element, theme)
    xi, yi, wi, hi = (_mm(x), _mm(y), _mm(width), _mm(height))
    if kind == "rect":
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if style["rounded"] else MSO_SHAPE.RECTANGLE, PptInches(xi), PptInches(yi), PptInches(wi), PptInches(hi))
        shape.fill.solid(); shape.fill.fore_color.rgb = style["fill"]
        shape.line.color.rgb = style["line"]; shape.line.width = PptPt(style["line_width_pt"])
    elif kind == "text":
        value = _text(element.get("text"), "text element.text")
        _ppt_text(slide, value, xi, yi, wi, hi, size=int(style["font_size_pt"]), color=style["color"], bold=style["bold"], align={"left": PP_ALIGN.LEFT, "center": PP_ALIGN.CENTER, "right": PP_ALIGN.RIGHT}.get(style["align"], PP_ALIGN.LEFT), font=style["font"])
    elif kind == "bullets":
        values = element.get("items")
        _ppt_bullets(slide, values, xi, yi, wi, hi, size=int(style["font_size_pt"]), color=style["color"], font=style["font"])
    elif kind == "image":
        _ppt_image(slide, element.get("path"), xi, yi, wi, hi)
    elif kind == "line":
        end_x = _number(element.get("end_x_mm"), "line.end_x_mm", minimum=-0.0001)
        end_y = _number(element.get("end_y_mm"), "line.end_y_mm", minimum=-0.0001)
        if end_x > canvas[0] or end_y > canvas[1]:
            raise OfficeDeliverablesError("Line endpoint exceeds canvas bounds")
        line = slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, PptInches(xi), PptInches(yi), PptInches(_mm(end_x)), PptInches(_mm(end_y)))
        line.line.color.rgb = style["line"]; line.line.width = PptPt(style["line_width_pt"])
    elif kind == "card":
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, PptInches(xi), PptInches(yi), PptInches(wi), PptInches(hi))
        shape.fill.solid(); shape.fill.fore_color.rgb = style["fill"]
        shape.line.color.rgb = style["line"]
        _ppt_text(slide, _text(element.get("title"), "card.title"), xi + 0.15, yi + 0.12, wi - 0.3, min(0.35, hi * 0.25), size=int(element.get("title_size_pt", max(12, style["font_size_pt"] + 3))), color=style["color"], bold=True, font=theme["heading_font"])
        _ppt_text(slide, _text(element.get("body"), "card.body"), xi + 0.15, yi + min(0.55, hi * 0.33), wi - 0.3, hi - min(0.7, hi * 0.4), size=int(style["font_size_pt"]), color=style["color"], font=style["font"])
    else:
        raise OfficeDeliverablesError(f"Unsupported custom element type: {kind!r}")


def _custom_slide(presentation: Presentation, slide: Any, slide_spec: dict[str, Any], templates: dict[str, Any], canvas: tuple[float, float], theme: dict[str, Any]) -> None:
    template_name = slide_spec.get("template")
    template: dict[str, Any] = {}
    if template_name is not None:
        if not isinstance(template_name, str) or not isinstance(templates.get(template_name), dict):
            raise OfficeDeliverablesError("slide.template must name an object in templates")
        template = templates[template_name]
    bindings = slide_spec.get("bindings", {})
    if not isinstance(bindings, dict):
        raise OfficeDeliverablesError("slide.bindings must be an object")
    background = slide_spec.get("background", template.get("background"))
    slide.background.fill.solid()
    slide.background.fill.fore_color.rgb = _hex(background, "slide.background", "#F6F9FC")
    elements = list(template.get("elements", [])) + list(slide_spec.get("elements", []))
    if not elements:
        raise OfficeDeliverablesError("custom slides require template elements or slide.elements")
    for element in _binding(elements, bindings):
        _add_custom_element(slide, element, canvas, theme)


def create_pptx(spec: dict[str, Any], output_path: str | Path) -> dict[str, Any]:
    """Create editable PPTX files with custom canvases and declarative templates."""
    output = _new_output(output_path, ".pptx")
    slides = spec.get("slides")
    if not isinstance(slides, list) or not slides:
        raise OfficeDeliverablesError("slides must be a non-empty list")
    canvas = _canvas_mm(spec.get("canvas"))
    theme = _theme(spec)
    templates = spec.get("templates", {})
    if templates and not isinstance(templates, dict):
        raise OfficeDeliverablesError("templates must be an object")
    presentation = Presentation()
    presentation.slide_width, presentation.slide_height = PptInches(_mm(canvas[0])), PptInches(_mm(canvas[1]))
    custom_canvas = canvas != CANVAS_PRESETS_MM["widescreen"]
    for index, slide_spec in enumerate(slides, start=1):
        if not isinstance(slide_spec, dict):
            raise OfficeDeliverablesError("Each PPTX slide must be an object")
        layout = slide_spec.get("layout", "custom" if (slide_spec.get("elements") or slide_spec.get("template")) else "content")
        slide = presentation.slides.add_slide(presentation.slide_layouts[6])
        if layout in {"custom", "infographic"} or slide_spec.get("template") or slide_spec.get("elements"):
            _custom_slide(presentation, slide, slide_spec, templates, canvas, theme)
        else:
            if custom_canvas:
                raise OfficeDeliverablesError("Preset widescreen layouts require canvas.preset widescreen; use custom elements for custom canvases")
            _legacy_slide(presentation, slide, slide_spec, theme, index)
    metadata = spec.get("metadata", {})
    if not isinstance(metadata, dict):
        raise OfficeDeliverablesError("metadata must be an object")
    presentation.core_properties.title = metadata.get("title", "")
    presentation.core_properties.author = metadata.get("author", "")
    presentation.save(output)
    return {"success": True, "output_path": str(output), "slide_count": len(slides), "canvas_mm": {"width": canvas[0], "height": canvas[1]}}


# ---------------------------------------------------------------------------
# Inspection, rendering, and transactional semantic text edits


def _package_type(path: Path) -> str:
    if path.suffix.lower() not in {".docx", ".pptx"}:
        raise OfficeDeliverablesError("Only .docx and .pptx are supported")
    return path.suffix.lower()[1:]


def _package_text(archive: zipfile.ZipFile, prefix: str) -> list[str]:
    texts: list[str] = []
    for name in archive.namelist():
        if not name.startswith(prefix) or not name.endswith(".xml"):
            continue
        try:
            root = ET.fromstring(archive.read(name))
        except ET.ParseError:
            continue
        texts.extend(node.text for node in root.iter() if node.text)
    return texts


def inspect_office(input_path: str | Path) -> dict[str, Any]:
    path = Path(input_path).expanduser().resolve()
    if not path.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {path}")
    kind = _package_type(path)
    with zipfile.ZipFile(path) as archive:
        names = set(archive.namelist())
        texts = _package_text(archive, "word/" if kind == "docx" else "ppt/slides/")
        units = len([name for name in names if name.startswith("ppt/slides/slide") and name.endswith(".xml")]) if kind == "pptx" else 1
        images = len([name for name in names if name.startswith(("word/media/", "ppt/media/"))])
    placeholder_hits = sorted({match.group(0) for match in PLACEHOLDER_PATTERN.finditer("\n".join(texts))})
    return {"success": True, "input_path": str(path), "type": kind, "unit_count": units, "image_count": images, "text_count": len(texts), "placeholder_hits": placeholder_hits}


def validate_office(input_path: str | Path) -> dict[str, Any]:
    path = Path(input_path).expanduser().resolve()
    if not path.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {path}")
    kind = _package_type(path)
    with zipfile.ZipFile(path) as archive:
        bad_part = archive.testzip()
        names = set(archive.namelist())
    required = DOCX_REQUIRED if kind == "docx" else PPTX_REQUIRED
    missing = sorted(required - names)
    inspection = inspect_office(path)
    return {"success": bad_part is None and not missing, "input_path": str(path), "type": kind, "archive_integrity": bad_part is None, "bad_part": bad_part, "missing_required_parts": missing, "placeholder_hits": inspection["placeholder_hits"], "inspection": inspection}


def render_office(input_path: str | Path, output_dir: str | Path | None = None, dpi: int = 150) -> dict[str, Any]:
    path = Path(input_path).expanduser().resolve()
    if not path.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {path}")
    if not 72 <= dpi <= 600:
        raise OfficeDeliverablesError("dpi must be between 72 and 600")
    if not shutil.which("soffice") or not shutil.which("pdftoppm"):
        raise RuntimeError("Rendering requires soffice and pdftoppm on PATH")
    destination = Path(output_dir).expanduser().resolve() if output_dir else path.parent / f"{path.stem}-rendered"
    destination.mkdir(parents=True, exist_ok=True)
    _run(["soffice", "--headless", "--convert-to", "pdf", "--outdir", str(destination), str(path)], "LibreOffice rendering")
    pdf = destination / f"{path.stem}.pdf"
    if not pdf.is_file():
        raise RuntimeError(f"LibreOffice did not create expected PDF: {pdf}")
    prefix = destination / "page"
    _run(["pdftoppm", "-jpeg", "-r", str(dpi), str(pdf), str(prefix)], "PDF page rendering")
    images = sorted(destination.glob("page-*.jpg"))
    if not images:
        raise RuntimeError("pdftoppm did not create page images")
    return {"success": True, "input_path": str(path), "output_dir": str(destination), "pdf_path": str(pdf), "images": [str(image) for image in images], "page_count": len(images), "dpi": dpi}


def contact_sheet(image_paths: Iterable[str | Path], output_path: str | Path, *, columns: int = 2) -> dict[str, Any]:
    paths = [Path(item).expanduser().resolve() for item in image_paths]
    if not paths or not all(path.is_file() for path in paths):
        raise OfficeDeliverablesError("image_paths must contain existing image files")
    if not 1 <= columns <= 4:
        raise OfficeDeliverablesError("columns must be between 1 and 4")
    output = Path(output_path).expanduser().resolve()
    if output.suffix.lower() not in {".jpg", ".jpeg", ".png"}:
        raise OfficeDeliverablesError("contact-sheet output must be .jpg, .jpeg, or .png")
    output.parent.mkdir(parents=True, exist_ok=True)
    if not shutil.which("montage"):
        raise RuntimeError("contact-sheet creation requires ImageMagick montage")
    _run(["montage", *map(str, paths), "-tile", f"{columns}x", "-geometry", "+8+8", str(output)], "Contact-sheet creation")
    return {"success": True, "output_path": str(output), "image_count": len(paths), "columns": columns}


def _docx_entries(document: Document) -> dict[str, Any]:
    entries: dict[str, Any] = {}
    def add_paragraphs(prefix: str, paragraphs: list[Any]) -> None:
        for index, paragraph in enumerate(paragraphs):
            if paragraph.text:
                entries[f"{prefix}.p.{index}"] = paragraph
    def add_tables(prefix: str, tables: list[Any]) -> None:
        for table_index, table in enumerate(tables):
            for row_index, row in enumerate(table.rows):
                for cell_index, cell in enumerate(row.cells):
                    add_paragraphs(f"{prefix}.table.{table_index}.r.{row_index}.c.{cell_index}", cell.paragraphs)
                    add_tables(f"{prefix}.table.{table_index}.r.{row_index}.c.{cell_index}", cell.tables)
    add_paragraphs("body", document.paragraphs)
    add_tables("body", document.tables)
    for section_index, section in enumerate(document.sections):
        add_paragraphs(f"section.{section_index}.header", section.header.paragraphs)
        add_paragraphs(f"section.{section_index}.footer", section.footer.paragraphs)
        add_tables(f"section.{section_index}.header", section.header.tables)
        add_tables(f"section.{section_index}.footer", section.footer.tables)
    return entries


def _pptx_entries(presentation: Presentation) -> dict[str, Any]:
    entries: dict[str, Any] = {}
    for slide_index, slide in enumerate(presentation.slides):
        for shape in slide.shapes:
            base = f"slide.{slide_index}.shape.{shape.shape_id}"
            if getattr(shape, "has_text_frame", False):
                for paragraph_index, paragraph in enumerate(shape.text_frame.paragraphs):
                    if paragraph.text:
                        entries[f"{base}.p.{paragraph_index}"] = paragraph
            if getattr(shape, "has_table", False):
                for row_index, row in enumerate(shape.table.rows):
                    for cell_index, cell in enumerate(row.cells):
                        for paragraph_index, paragraph in enumerate(cell.text_frame.paragraphs):
                            if paragraph.text:
                                entries[f"{base}.table.r.{row_index}.c.{cell_index}.p.{paragraph_index}"] = paragraph
    return entries


def extract_text(input_path: str | Path) -> dict[str, Any]:
    path = Path(input_path).expanduser().resolve()
    kind = _package_type(path)
    if not path.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {path}")
    entries = _docx_entries(Document(path)) if kind == "docx" else _pptx_entries(Presentation(path))
    return {"success": True, "input_path": str(path), "type": kind, "entries": [{"id": key, "text": value.text} for key, value in entries.items()], "entry_count": len(entries)}


def search_text(input_path: str | Path, query: str) -> dict[str, Any]:
    needle = _text(query, "query")
    extracted = extract_text(input_path)
    matches = [entry for entry in extracted["entries"] if needle in entry["text"]]
    return {"success": True, "input_path": extracted["input_path"], "type": extracted["type"], "query": needle, "matches": matches, "match_count": len(matches)}


def _replace_single_run(paragraph: Any, find: str, replacement: str, entry_id: str) -> None:
    matching = [run for run in paragraph.runs if find in run.text]
    if len(matching) == 1:
        matching[0].text = matching[0].text.replace(find, replacement, 1)
        return
    if not matching:
        raise OfficeDeliverablesError(f"{entry_id}: replacement spans multiple runs or a non-editable field; split the edit or use a supported single-run target")
    raise OfficeDeliverablesError(f"{entry_id}: find text appears in multiple styled runs; split the edit into one unambiguous operation")


def _edit_target(input_path: Path, output_path: str | Path | None, in_place: bool) -> tuple[Path, Path]:
    if in_place:
        if output_path is not None:
            raise OfficeDeliverablesError("in_place cannot be combined with output_path")
        destination = input_path
    else:
        if output_path is None:
            raise OfficeDeliverablesError("output_path is required unless in_place is true")
        destination = _new_output(output_path, input_path.suffix.lower())
    handle, temporary_name = tempfile.mkstemp(prefix=f".{input_path.stem}-edit-", suffix=input_path.suffix, dir=input_path.parent)
    os.close(handle)
    temporary = Path(temporary_name)
    shutil.copy2(input_path, temporary)
    return destination, temporary


def _commit_edit(temporary: Path, destination: Path) -> None:
    validation = validate_office(temporary)
    if not validation["success"]:
        temporary.unlink(missing_ok=True)
        raise OfficeDeliverablesError(f"Edited package failed validation: {validation}")
    os.replace(temporary, destination)


def apply_text_edits(input_path: str | Path, edits: list[dict[str, Any]], *, output_path: str | Path | None = None, in_place: bool = False) -> dict[str, Any]:
    source = Path(input_path).expanduser().resolve()
    kind = _package_type(source)
    if not source.is_file():
        raise OfficeDeliverablesError(f"File does not exist: {source}")
    destination, temporary = _edit_target(source, output_path, in_place)
    try:
        package = Document(temporary) if kind == "docx" else Presentation(temporary)
        entries = _docx_entries(package) if kind == "docx" else _pptx_entries(package)
        changed: list[str] = []
        seen: set[str] = set()
        for edit in edits:
            entry_id = _text(edit.get("id"), "edit.id")
            if entry_id in seen:
                raise OfficeDeliverablesError(f"Duplicate edit target: {entry_id}")
            seen.add(entry_id)
            target = entries.get(entry_id)
            if target is None:
                raise OfficeDeliverablesError(f"Unknown or unsupported text occurrence: {entry_id}")
            expected = _text(edit.get("expected_text"), f"{entry_id}.expected_text")
            if target.text != expected:
                raise OfficeDeliverablesError(f"{entry_id}: expected_text does not match current text; re-extract before editing")
            find = _text(edit.get("find"), f"{entry_id}.find")
            replacement = edit.get("replace")
            if not isinstance(replacement, str):
                raise OfficeDeliverablesError(f"{entry_id}.replace must be a string")
            if target.text.count(find) != 1:
                raise OfficeDeliverablesError(f"{entry_id}: find must occur exactly once in expected_text")
            _replace_single_run(target, find, replacement, entry_id)
            changed.append(entry_id)
        package.save(temporary)
        _commit_edit(temporary, destination)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    return {"success": True, "input_path": str(source), "output_path": str(destination), "in_place": in_place, "type": kind, "changed_ids": changed, "changed_count": len(changed), "render_required": True}


def apply_docx_page_setup(input_path: str | Path, page: dict[str, Any], *, output_path: str | Path | None = None, in_place: bool = False, section_index: int | None = None) -> dict[str, Any]:
    source = _as_path(input_path, ".docx", must_exist=True)
    if not isinstance(page, dict):
        raise OfficeDeliverablesError("page setup must be an object")
    destination, temporary = _edit_target(source, output_path, in_place)
    try:
        document = Document(temporary)
        sections = list(document.sections)
        if section_index is None:
            selected = list(enumerate(sections))
        else:
            if not isinstance(section_index, int) or not 0 <= section_index < len(sections):
                raise OfficeDeliverablesError("section_index is outside the document section range")
            selected = [(section_index, sections[section_index])]
        for _, section in selected:
            _set_docx_page(section, page)
        document.save(temporary)
        _commit_edit(temporary, destination)
    except Exception:
        temporary.unlink(missing_ok=True)
        raise
    return {"success": True, "input_path": str(source), "output_path": str(destination), "in_place": in_place, "changed_sections": [index for index, _ in selected], "render_required": True}

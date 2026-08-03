from __future__ import annotations

import importlib.util
import json
from pathlib import Path

import pytest
from docx import Document

from office_deliverables import (
    OfficeDeliverablesError,
    apply_docx_page_setup,
    apply_text_edits,
    contact_sheet,
    create_docx,
    create_pptx,
    extract_text,
    inspect_office,
    render_office,
    search_text,
    validate_office,
)
from office_deliverables.cli import run


@pytest.fixture
def docx_spec() -> dict:
    return {
        "metadata": {"title": "Fixture Report", "author": "Test Author"},
        "page": {"preset": "A4", "margins_mm": {"top": 20, "right": 20, "bottom": 20, "left": 25}},
        "document_template": {"header": {"text": "Fixture Header"}, "footer": {"text": "Fixture Footer"}},
        "blocks": [
            {"type": "heading", "level": 0, "text": "Fixture Report"},
            {"type": "paragraph", "text": "A verified paragraph.", "align": "justify"},
            {"type": "bullets", "items": ["First item", "Second item"]},
            {"type": "table", "headers": ["Name", "Value"], "rows": [["A", "1"], ["B", "2"]]},
            {"type": "section_break", "page": {"preset": "Letter", "orientation": "landscape"}},
            {"type": "paragraph", "text": "Second-section text."},
        ],
    }


@pytest.fixture
def pptx_spec() -> dict:
    return {
        "metadata": {"title": "Portrait Fixture", "author": "Test Author"},
        "canvas": {"preset": "a4_portrait"},
        "theme": {"primary": "#153B57", "accent": "#F58220", "fonts": {"heading": "Aptos Display", "body": "Aptos"}},
        "templates": {"poster": {"background": "#F6F9FC", "elements": [
            {"type": "rect", "x_mm": 0, "y_mm": 0, "width_mm": 210, "height_mm": 18, "style": {"fill": "#153B57", "line": "#153B57"}},
            {"type": "text", "x_mm": 16, "y_mm": 25, "width_mm": 178, "height_mm": 18, "text": "{{title}}", "style": {"font_size_pt": 26, "bold": True, "color": "#153B57", "font": "Aptos Display"}},
            {"type": "line", "x_mm": 16, "y_mm": 48, "width_mm": 1, "height_mm": 1, "end_x_mm": 194, "end_y_mm": 48, "style": {"line": "#F58220", "line_width_pt": 2}}
        ]}},
        "slides": [{"layout": "custom", "template": "poster", "bindings": {"title": "Portrait Fixture"}, "elements": [
            {"type": "card", "x_mm": 16, "y_mm": 62, "width_mm": 178, "height_mm": 50, "title": "Validated", "body": "A custom portrait canvas remains editable.", "style": {"fill": "#FFFFFF", "line": "#D6E0EA", "color": "#153B57", "font_size_pt": 14}},
            {"type": "bullets", "x_mm": 22, "y_mm": 126, "width_mm": 166, "height_mm": 42, "items": ["Custom paper-sized canvas", "Template bindings", "Rendered QA"], "style": {"font_size_pt": 15, "color": "#1C252F"}}
        ]}]
    }


def write_json(tmp_path: Path, name: str, value: object) -> Path:
    path = tmp_path / name
    path.write_text(json.dumps(value), encoding="utf-8")
    return path


def test_docx_custom_page_template_sections(tmp_path: Path, docx_spec: dict):
    output = tmp_path / "fixture.docx"
    result = create_docx(docx_spec, output)
    document = Document(output)
    assert result["section_count"] == 2
    assert round(document.sections[0].page_width.mm) == 210
    assert document.sections[0].header.paragraphs[0].text == "Fixture Header"
    assert document.sections[1].page_width.mm > document.sections[1].page_height.mm
    assert validate_office(output)["success"] is True


def test_pptx_custom_portrait_template_and_canvas_validation(tmp_path: Path, pptx_spec: dict):
    output = tmp_path / "portrait.pptx"
    result = create_pptx(pptx_spec, output)
    assert result["canvas_mm"] == {"width": 210.0, "height": 297.0}
    assert inspect_office(output)["unit_count"] == 1
    assert validate_office(output)["success"] is True
    bad = {"canvas": {"width_mm": 100, "height_mm": 100}, "slides": [{"layout": "custom", "elements": [{"type": "text", "x_mm": 90, "y_mm": 0, "width_mm": 20, "height_mm": 10, "text": "Outside"}]}]}
    with pytest.raises(OfficeDeliverablesError, match="canvas bounds"):
        create_pptx(bad, tmp_path / "bad.pptx")


def test_docx_page_setup_copy_and_in_place(tmp_path: Path, docx_spec: dict):
    source, copy_output = tmp_path / "source.docx", tmp_path / "letter.docx"
    create_docx(docx_spec, source)
    apply_docx_page_setup(source, {"preset": "Letter"}, output_path=copy_output)
    assert round(Document(source).sections[0].page_width.mm) == 210
    assert round(Document(copy_output).sections[0].page_width.mm) == 216
    result = apply_docx_page_setup(copy_output, {"preset": "A3", "orientation": "landscape"}, in_place=True, section_index=0)
    assert result["changed_sections"] == [0]
    assert Document(copy_output).sections[0].page_width.mm > Document(copy_output).sections[0].page_height.mm


def test_text_search_copy_edit_and_in_place_pptx(tmp_path: Path, docx_spec: dict, pptx_spec: dict):
    source, edited = tmp_path / "source.docx", tmp_path / "edited.docx"
    create_docx(docx_spec, source)
    target = search_text(source, "verified paragraph")["matches"][0]
    edits = [{"id": target["id"], "expected_text": target["text"], "find": "verified", "replace": "edited"}]
    assert apply_text_edits(source, edits, output_path=edited)["in_place"] is False
    assert search_text(source, "verified paragraph")["match_count"] == 1
    assert search_text(edited, "edited paragraph")["match_count"] == 1
    deck = tmp_path / "source.pptx"
    create_pptx(pptx_spec, deck)
    target = search_text(deck, "Portrait Fixture")["matches"][0]
    result = apply_text_edits(deck, [{"id": target["id"], "expected_text": target["text"], "find": "Portrait", "replace": "Editable"}], in_place=True)
    assert result["render_required"] is True
    assert search_text(deck, "Editable Fixture")["match_count"] == 1


def test_text_edit_rejects_multirun_replacement(tmp_path: Path):
    source = tmp_path / "multirun.docx"
    document = Document(); paragraph = document.add_paragraph(); paragraph.add_run("Alpha "); paragraph.add_run("Beta"); document.save(source)
    target = extract_text(source)["entries"][0]
    with pytest.raises(OfficeDeliverablesError, match="multiple runs"):
        apply_text_edits(source, [{"id": target["id"], "expected_text": "Alpha Beta", "find": "Alpha Beta", "replace": "Gamma"}], output_path=tmp_path / "rejected.docx")
    assert not (tmp_path / "rejected.docx").exists()


def test_cli_render_contact_sheet_and_wrapper(tmp_path: Path, docx_spec: dict, pptx_spec: dict, monkeypatch: pytest.MonkeyPatch):
    docx_json, pptx_json = write_json(tmp_path, "docx.json", docx_spec), write_json(tmp_path, "pptx.json", pptx_spec)
    docx, deck = tmp_path / "cli.docx", tmp_path / "cli.pptx"
    assert run(["create-docx", "--spec", str(docx_json), "--output", str(docx)])["success"]
    assert run(["create-pptx", "--spec", str(pptx_json), "--output", str(deck)])["canvas_mm"]["height"] == 297.0
    assert run(["search-text", "--input", str(deck), "--query", "Validated"])["match_count"] == 1
    rendered = render_office(deck, tmp_path / "rendered", dpi=100)
    assert rendered["page_count"] == 1
    assert contact_sheet(rendered["images"], tmp_path / "contact.jpg", columns=1)["success"] is True
    package_root = Path(__file__).parents[1]
    wrapper_path = package_root / "tools_install" / "office_deliverables.py"
    module_spec = importlib.util.spec_from_file_location("wrapper_fixture", wrapper_path)
    wrapper = importlib.util.module_from_spec(module_spec); assert module_spec and module_spec.loader; module_spec.loader.exec_module(wrapper)
    monkeypatch.setenv("OFFICE_DELIVERABLES_DIR", str(package_root))
    payload = json.loads(wrapper._handle({"action": "search_text", "input_path": str(deck), "query": "Validated"}))
    assert payload["success"] is True and payload["match_count"] == 1

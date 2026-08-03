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
        "templates": {
            "poster": {
                "background": "#F6F9FC",
                "elements": [
                    {"type": "rect", "x_mm": 0, "y_mm": 0, "width_mm": 210, "height_mm": 18, "style": {"fill": "#153B57", "line": "#153B57"}},
                    {"type": "text", "x_mm": 16, "y_mm": 25, "width_mm": 178, "height_mm": 18, "text": "{{title}}", "style": {"font_size_pt": 26, "bold": True, "color": "#153B57", "font": "Aptos Display"}},
                    {"type": "line", "x_mm": 16, "y_mm": 48, "width_mm": 1, "height_mm": 1, "end_x_mm": 194, "end_y_mm": 48, "style": {"line": "#F58220", "line_width_pt": 2}}
                ]
            }
        },
        "slides": [
            {
                "layout": "custom",
                "template": "poster",
                "bindings": {"title": "Portrait Fixture"},
                "elements": [
                    {"type": "card", "x_mm": 16, "y_mm": 62, "width_mm": 178, "height_mm": 50, "title": "Validated", "body": "A custom portrait canvas remains editable.", "style": {"fill": "#FFFFFF", "line": "#D6E0EA", "color": "#153B57", "font_size_pt": 14}},
                    {"type": "bullets", "x_mm": 22, "y_mm": 126, "width_mm": 166, "height_mm": 42, "items": ["Custom paper-sized canvas", "Template bindings", "Rendered QA"], "style": {"font_size_pt": 15, "color": "#1C252F"}}
                ]
            }
        ]
    }


def write_json(tmp_path: Path, name: str, value: object) -> Path:
    path = tmp_path / name
    path.write_text(json.dumps(value), encoding="utf-8")
    return path


def test_create_docx_custom_page_template_and_sections(tmp_path: Path, docx_spec: dict):
    output = tmp_path / "fixture.docx"
    result = create_docx(docx_spec, output)
    document = Document(output)

    assert result["section_count"] == 2
    assert round(document.sections[0].page_width.mm) == 210
    assert round(document.sections[0].page_height.mm) == 297
    assert document.sections[0].header.paragraphs[0].text == "Fixture Header"
    assert document.sections[1].page_width.mm > document.sections[1].page_height.mm
    assert validate_office(output)["success"] is True


def test_create_pptx_custom_portrait_template_and_inspect(tmp_path: Path, pptx_spec: dict):
    output = tmp_path / "portrait.pptx"
    result = create_pptx(pptx_spec, output)
    inspection = inspect_office(output)

    assert result["canvas_mm"] == {"width": 210.0, "height": 297.0}
    assert inspection["type"] == "pptx"
    assert inspection["unit_count"] == 1
    assert inspection["placeholder_hits"] == []
    assert validate_office(output)["success"] is True


def test_custom_canvas_refuses_out_of_bounds_element(tmp_path: Path):
    spec = {
        "canvas": {"width_mm": 100, "height_mm": 100},
        "slides": [{"layout": "custom", "elements": [{"type": "text", "x_mm": 90, "y_mm": 0, "width_mm": 20, "height_mm": 10, "text": "Outside"}]}],
    }
    with pytest.raises(OfficeDeliverablesError, match="canvas bounds"):
        create_pptx(spec, tmp_path / "bad.pptx")


def test_set_docx_page_setup_copy_and_in_place_are_transactional(tmp_path: Path, docx_spec: dict):
    source = tmp_path / "source.docx"
    copy_output = tmp_path / "letter.docx"
    create_docx(docx_spec, source)
    result = apply_docx_page_setup(source, {"preset": "Letter", "orientation": "portrait"}, output_path=copy_output)

    assert result["in_place"] is False
    assert round(Document(source).sections[0].page_width.mm) == 210
    assert round(Document(copy_output).sections[0].page_width.mm) == 216
    inplace = apply_docx_page_setup(copy_output, {"preset": "A3", "orientation": "landscape"}, in_place=True, section_index=0)
    assert inplace["changed_sections"] == [0]
    assert Document(copy_output).sections[0].page_width.mm > Document(copy_output).sections[0].page_height.mm


def test_extract_search_and_copy_text_edit_docx(tmp_path: Path, docx_spec: dict):
    source = tmp_path / "source.docx"
    output = tmp_path / "edited.docx"
    create_docx(docx_spec, source)
    found = search_text(source, "verified paragraph")
    assert found["match_count"] == 1
    target = found["matches"][0]
    edits = [{"id": target["id"], "expected_text": target["text"], "find": "verified", "replace": "edited"}]

    result = apply_text_edits(source, edits, output_path=output)
    assert result["in_place"] is False
    assert "verified" in extract_text(source)["entries"][1]["text"]
    assert search_text(output, "edited paragraph")["match_count"] == 1
    assert validate_office(output)["success"] is True


def test_apply_text_edit_pptx_and_explicit_in_place(tmp_path: Path, pptx_spec: dict):
    source = tmp_path / "source.pptx"
    create_pptx(pptx_spec, source)
    target = search_text(source, "Portrait Fixture")["matches"][0]
    result = apply_text_edits(source, [{"id": target["id"], "expected_text": target["text"], "find": "Portrait", "replace": "Editable"}], in_place=True)

    assert result["in_place"] is True
    assert search_text(source, "Editable Fixture")["match_count"] == 1
    assert result["render_required"] is True


def test_text_edit_rejects_multirun_replacement(tmp_path: Path):
    source = tmp_path / "multirun.docx"
    document = Document()
    paragraph = document.add_paragraph()
    paragraph.add_run("Alpha ")
    paragraph.add_run("Beta")
    document.save(source)
    target = extract_text(source)["entries"][0]
    with pytest.raises(OfficeDeliverablesError, match="multiple runs"):
        apply_text_edits(source, [{"id": target["id"], "expected_text": "Alpha Beta", "find": "Alpha Beta", "replace": "Gamma"}], output_path=tmp_path / "rejected.docx")
    assert not (tmp_path / "rejected.docx").exists()


def test_cli_actions(tmp_path: Path, docx_spec: dict, pptx_spec: dict):
    docx_spec_path = write_json(tmp_path, "docx.json", docx_spec)
    pptx_spec_path = write_json(tmp_path, "pptx.json", pptx_spec)
    docx_output = tmp_path / "cli.docx"
    pptx_output = tmp_path / "cli.pptx"
    assert run(["create-docx", "--spec", str(docx_spec_path), "--output", str(docx_output)])["success"]
    assert run(["create-pptx", "--spec", str(pptx_spec_path), "--output", str(pptx_output)])["canvas_mm"]["height"] == 297.0
    assert run(["search-text", "--input", str(pptx_output), "--query", "Validated"])["match_count"] == 1


def test_real_render_and_contact_sheet_for_portrait_pptx(tmp_path: Path, docx_spec: dict, pptx_spec: dict):
    docx_output = tmp_path / "renderable.docx"
    pptx_output = tmp_path / "renderable.pptx"
    create_docx(docx_spec, docx_output)
    create_pptx(pptx_spec, pptx_output)
    docx_render = render_office(docx_output, tmp_path / "docx-render", dpi=100)
    pptx_render = render_office(pptx_output, tmp_path / "pptx-render", dpi=100)
    contact = contact_sheet(pptx_render["images"], tmp_path / "portrait.jpg", columns=1)

    assert docx_render["page_count"] >= 1
    assert pptx_render["page_count"] == 1
    assert Path(contact["output_path"]).is_file()


def test_wrapper_invokes_source_runtime_new_actions(tmp_path: Path, monkeypatch: pytest.MonkeyPatch, pptx_spec: dict):
    output = tmp_path / "wrapper.pptx"
    create_pptx(pptx_spec, output)
    package_root = Path(__file__).parents[1]
    wrapper_path = package_root / "tools_install" / "office_deliverables.py"
    module_spec = importlib.util.spec_from_file_location("wrapper_fixture", wrapper_path)
    assert module_spec and module_spec.loader
    wrapper = importlib.util.module_from_spec(module_spec)
    module_spec.loader.exec_module(wrapper)
    monkeypatch.setenv("OFFICE_DELIVERABLES_DIR", str(package_root))

    payload = json.loads(wrapper._handle({"action": "search_text", "input_path": str(output), "query": "Validated"}))
    assert payload["success"] is True
    assert payload["match_count"] == 1

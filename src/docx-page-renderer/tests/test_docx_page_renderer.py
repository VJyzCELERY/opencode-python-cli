import json
from pathlib import Path

import pytest

from docx_page_renderer import _handle_render_docx_pages, render_docx_pages


def _result(returncode=0, stdout="", stderr=""):
    return type("Result", (), {"returncode": returncode, "stdout": stdout, "stderr": stderr})()


def test_render_docx_pages_creates_requested_page_images(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"not-a-real-docx-for-subprocess-mock")
    output = tmp_path / "rendered"

    def fake_run(command, **_kwargs):
        if command[0] == "soffice":
            (output / "report.pdf").write_bytes(b"%PDF-1.4")
        elif command[0] == "pdftoppm":
            (output / "page-1.jpg").write_bytes(b"jpeg-1")
            (output / "page-2.jpg").write_bytes(b"jpeg-2")
        return _result()

    monkeypatch.setattr("docx_page_renderer.subprocess.run", fake_run)
    result = render_docx_pages(source, output_dir=output, dpi=150)

    assert result["success"] is True
    assert result["pdf_path"] == str(output / "report.pdf")
    assert result["images"] == [str(output / "page-1.jpg"), str(output / "page-2.jpg")]


def test_render_docx_pages_passes_requested_page_range(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")
    output = tmp_path / "rendered"
    commands = []

    def fake_run(command, **_kwargs):
        commands.append(command)
        if command[0] == "soffice":
            (output / "report.pdf").write_bytes(b"%PDF-1.4")
        elif command[0] == "pdftoppm":
            (output / "page-2.jpg").write_bytes(b"jpeg")
        return _result()

    monkeypatch.setattr("docx_page_renderer.subprocess.run", fake_run)
    result = render_docx_pages(source, output_dir=output, first_page=2, last_page=2)

    assert result["page_count"] == 1
    assert ["-f", "2", "-l", "2"] == commands[1][4:8]


@pytest.mark.parametrize(
    ("dpi", "first_page", "last_page", "message"),
    [
        (71, None, None, "dpi"),
        (150, 0, None, "first_page"),
        (150, None, 0, "last_page"),
        (150, 2, 1, "cannot exceed"),
    ],
)
def test_render_docx_pages_rejects_invalid_parameters(tmp_path, dpi, first_page, last_page, message):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")

    with pytest.raises(ValueError, match=message):
        render_docx_pages(source, dpi=dpi, first_page=first_page, last_page=last_page)


def test_render_docx_pages_rejects_non_docx_source(tmp_path):
    source = tmp_path / "report.txt"
    source.write_text("not a Word document")

    with pytest.raises(ValueError, match="\\.docx"):
        render_docx_pages(source)


def test_render_docx_pages_reports_converter_failure(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")

    monkeypatch.setattr(
        "docx_page_renderer.subprocess.run",
        lambda *_args, **_kwargs: _result(returncode=1, stderr="LibreOffice error"),
    )

    with pytest.raises(RuntimeError, match="LibreOffice error"):
        render_docx_pages(source, output_dir=tmp_path / "rendered")


def test_render_docx_pages_reports_missing_pdf_output(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr("docx_page_renderer.subprocess.run", lambda *_args, **_kwargs: _result())

    with pytest.raises(RuntimeError, match="did not produce"):
        render_docx_pages(source, output_dir=tmp_path / "rendered")


def test_tool_handler_returns_structured_error(monkeypatch):
    def raise_failure(*_args, **_kwargs):
        raise RuntimeError("conversion unavailable")

    monkeypatch.setattr("docx_page_renderer.render_docx_pages", raise_failure)
    result = json.loads(_handle_render_docx_pages({"docx_path": "/missing.docx"}))

    assert result == {"success": False, "error": "conversion unavailable"}



def test_render_docx_pages_rejects_missing_docx(tmp_path):
    with pytest.raises(ValueError, match="does not exist"):
        render_docx_pages(tmp_path / "missing.docx")


def test_render_docx_pages_reports_missing_renderer_binaries(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")
    monkeypatch.setattr("docx_page_renderer.check_requirements", lambda: False)

    with pytest.raises(RuntimeError, match="soffice"):
        render_docx_pages(source)


def test_render_docx_pages_reports_converter_timeout(tmp_path, monkeypatch):
    import subprocess

    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")

    def raise_timeout(*_args, **_kwargs):
        raise subprocess.TimeoutExpired("soffice", 180)

    monkeypatch.setattr("docx_page_renderer.subprocess.run", raise_timeout)

    with pytest.raises(RuntimeError, match="timed out"):
        render_docx_pages(source, output_dir=tmp_path / "rendered")


def test_render_docx_pages_reports_missing_page_images(tmp_path, monkeypatch):
    source = tmp_path / "report.docx"
    source.write_bytes(b"docx")
    output = tmp_path / "rendered"

    def fake_run(command, **_kwargs):
        if command[0] == "soffice":
            (output / "report.pdf").write_bytes(b"%PDF-1.4")
        return _result()

    monkeypatch.setattr("docx_page_renderer.subprocess.run", fake_run)

    with pytest.raises(RuntimeError, match="page images"):
        render_docx_pages(source, output_dir=output)


def test_module_imports_outside_hermes(tmp_path, monkeypatch):
    import builtins
    import importlib.util

    source = Path(__file__).parents[1] / "docx_page_renderer.py"
    spec = importlib.util.spec_from_file_location("standalone_renderer", source)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    original_import = builtins.__import__

    def deny_hermes_registry(name, *args, **kwargs):
        if name == "tools.registry":
            raise ImportError("Hermes registry unavailable")
        return original_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", deny_hermes_registry)
    spec.loader.exec_module(module)

    assert module.registry.__class__.__name__ == "_StandaloneRegistry"

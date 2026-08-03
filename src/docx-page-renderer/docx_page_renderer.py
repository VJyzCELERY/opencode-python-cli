#!/usr/bin/env python3
"""Render local DOCX files into PDF and JPEG page images for visual review."""

import json
import shutil
import subprocess
from pathlib import Path
from typing import Any


def check_requirements() -> bool:
    """Return whether LibreOffice and Poppler page rendering are available."""
    return shutil.which("soffice") is not None and shutil.which("pdftoppm") is not None


def _natural_page_key(path: Path) -> tuple[int, str]:
    """Sort page-2.jpg before page-10.jpg."""
    suffix = path.stem.removeprefix("page-")
    return (int(suffix) if suffix.isdigit() else 0, path.name)


def _validate_input(
    docx_path: str | Path,
    dpi: int,
    first_page: int | None,
    last_page: int | None,
) -> Path:
    """Validate source document and requested page range."""
    source = Path(docx_path).expanduser()
    if source.suffix.lower() != ".docx":
        raise ValueError("docx_path must point to a .docx file")
    if not source.is_file():
        raise ValueError(f"DOCX file does not exist: {source}")
    if not 72 <= dpi <= 600:
        raise ValueError("dpi must be between 72 and 600")
    if first_page is not None and first_page < 1:
        raise ValueError("first_page must be at least 1")
    if last_page is not None and last_page < 1:
        raise ValueError("last_page must be at least 1")
    if first_page is not None and last_page is not None and first_page > last_page:
        raise ValueError("first_page cannot exceed last_page")
    return source.resolve()


def _run(command: list[str], step: str) -> None:
    """Run one conversion command and report actionable failures."""
    try:
        result = subprocess.run(
            command, capture_output=True, text=True, timeout=180, check=False
        )
    except subprocess.TimeoutExpired as error:
        raise RuntimeError(f"{step} timed out after 180 seconds") from error
    if result.returncode != 0:
        detail = (result.stderr or result.stdout or "no diagnostic output").strip()
        raise RuntimeError(f"{step} failed: {detail}")


def render_docx_pages(
    docx_path: str | Path,
    output_dir: str | Path | None = None,
    dpi: int = 150,
    first_page: int | None = None,
    last_page: int | None = None,
) -> dict[str, Any]:
    """Convert a DOCX into a PDF and JPEG image for each requested page.

    Args:
        docx_path: Existing local Word document.
        output_dir: Destination directory. Defaults beside the DOCX.
        dpi: JPEG resolution, from 72 through 600.
        first_page: Optional first 1-indexed PDF page to render.
        last_page: Optional last 1-indexed PDF page to render.

    Returns:
        Structured paths to the generated PDF and ordered JPEG page images.

    Raises:
        ValueError: If the input or requested range is invalid.
        RuntimeError: If a required binary is unavailable or conversion fails.
    """
    source = _validate_input(docx_path, dpi, first_page, last_page)
    if not check_requirements():
        raise RuntimeError("Requires both 'soffice' and 'pdftoppm' on PATH")

    destination = (
        Path(output_dir).expanduser()
        if output_dir is not None
        else source.parent / f"{source.stem}-rendered"
    ).resolve()
    destination.mkdir(parents=True, exist_ok=True)
    pdf_path = destination / f"{source.stem}.pdf"

    _run(
        [
            "soffice",
            "--headless",
            "--convert-to",
            "pdf:writer_pdf_Export",
            "--outdir",
            str(destination),
            str(source),
        ],
        "DOCX-to-PDF conversion",
    )
    if not pdf_path.is_file():
        raise RuntimeError(f"DOCX-to-PDF conversion did not produce: {pdf_path}")

    command = ["pdftoppm", "-jpeg", "-r", str(dpi)]
    if first_page is not None:
        command.extend(["-f", str(first_page)])
    if last_page is not None:
        command.extend(["-l", str(last_page)])
    command.extend([str(pdf_path), str(destination / "page")])
    _run(command, "PDF-to-image conversion")

    images = sorted(destination.glob("page-*.jpg"), key=_natural_page_key)
    if not images:
        raise RuntimeError("PDF-to-image conversion did not produce page images")
    return {
        "success": True,
        "docx_path": str(source),
        "pdf_path": str(pdf_path),
        "images": [str(image) for image in images],
        "page_count": len(images),
        "dpi": dpi,
    }


RENDER_DOCX_PAGES_SCHEMA = {
    "name": "render_docx_pages",
    "description": (
        "Render a local .docx document to a PDF and ordered JPEG page images for "
        "visual document-layout inspection. Use this before claiming a DOCX has "
        "been visually verified."
    ),
    "parameters": {
        "type": "object",
        "properties": {
            "docx_path": {
                "type": "string",
                "description": "Absolute or home-relative path to an existing .docx file.",
            },
            "output_dir": {
                "type": "string",
                "description": "Optional destination directory for the PDF and page JPEGs.",
            },
            "dpi": {
                "type": "integer",
                "description": "JPEG resolution from 72 to 600; defaults to 150.",
                "minimum": 72,
                "maximum": 600,
            },
            "first_page": {
                "type": "integer",
                "description": "Optional first 1-indexed page to render.",
                "minimum": 1,
            },
            "last_page": {
                "type": "integer",
                "description": "Optional last 1-indexed page to render.",
                "minimum": 1,
            },
        },
        "required": ["docx_path"],
    },
}


def _handle_render_docx_pages(args: dict[str, Any], **_kwargs: Any) -> str:
    """Return structured rendering output to Hermes."""
    try:
        result = render_docx_pages(
            args["docx_path"],
            output_dir=args.get("output_dir"),
            dpi=args.get("dpi", 150),
            first_page=args.get("first_page"),
            last_page=args.get("last_page"),
        )
    except (KeyError, ValueError, RuntimeError) as error:
        result = {"success": False, "error": str(error)}
    return json.dumps(result, ensure_ascii=False)


try:
    from tools.registry import registry
except ImportError:
    class _StandaloneRegistry:
        """No-op registry allowing direct local tests outside Hermes."""

        @staticmethod
        def register(**_kwargs: Any) -> None:
            """Accept the registration in a non-Hermes Python process."""

    registry = _StandaloneRegistry()


registry.register(
    name="render_docx_pages",
    toolset="file",
    schema=RENDER_DOCX_PAGES_SCHEMA,
    handler=_handle_render_docx_pages,
    check_fn=check_requirements,
    emoji="🖼️",
)

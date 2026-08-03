"""Reusable DOCX and PPTX creation, validation, rendering, and safe text editing."""

from .core import (
    OfficeDeliverablesError,
    apply_docx_page_setup,
    apply_text_edits,
    contact_sheet,
    create_docx,
    create_pptx,
    extract_text,
    inspect_office,
    load_edits,
    load_spec,
    render_office,
    search_text,
    validate_office,
)

__all__ = [
    "OfficeDeliverablesError",
    "apply_docx_page_setup",
    "apply_text_edits",
    "contact_sheet",
    "create_docx",
    "create_pptx",
    "extract_text",
    "inspect_office",
    "load_edits",
    "load_spec",
    "render_office",
    "search_text",
    "validate_office",
]

"""Thin, self-contained Hermes wrapper for the office-deliverables runtime."""

from __future__ import annotations

import json
import os
import shutil
import subprocess
from pathlib import Path
from typing import Any


def _runtime_dir() -> Path | None:
    configured = os.environ.get("OFFICE_DELIVERABLES_DIR", "").strip()
    candidates = []
    if configured:
        candidates.append(Path(configured).expanduser())
    candidates.extend([Path(__file__).resolve().parent.parent / "office-deliverables-runtime", Path.home() / ".hermes" / "hermes-agent" / "office-deliverables-runtime"])
    return next((candidate.resolve() for candidate in candidates if (candidate / "pyproject.toml").is_file()), None)


def check_requirements() -> bool:
    return _runtime_dir() is not None and shutil.which("uv") is not None


OFFICE_DELIVERABLES_SCHEMA = {
    "name": "office_deliverables",
    "description": "Create editable DOCX/PPTX from JSON specs; set DOCX page formats; extract/search text; and apply transactional, formatting-safe text edits. Create custom PPTX canvases/templates with the spec. Validate plus render before visual-QA claims. This tool excludes charts, SmartArt, grouped artwork, and arbitrary template-object edits.",
    "parameters": {
        "type": "object",
        "properties": {
            "action": {"type": "string", "enum": ["create_docx", "create_pptx", "inspect", "validate", "render", "contact_sheet", "extract_text", "search_text", "apply_text_edits", "set_docx_page_setup"], "description": "Requested Office operation."},
            "spec_path": {"type": "string", "description": "Existing JSON creation spec."},
            "input_path": {"type": "string", "description": "Existing DOCX/PPTX input."},
            "output_path": {"type": "string", "description": "New output path; required for edits unless in_place is true."},
            "output_dir": {"type": "string", "description": "Optional render-output directory."},
            "dpi": {"type": "integer", "minimum": 72, "maximum": 600, "description": "Render DPI; defaults to 150."},
            "image_paths": {"type": "array", "items": {"type": "string"}, "description": "Rendered images for contact_sheet."},
            "columns": {"type": "integer", "minimum": 1, "maximum": 4, "description": "Contact-sheet columns; defaults to 2."},
            "query": {"type": "string", "description": "Literal text query for search_text."},
            "edits_path": {"type": "string", "description": "JSON edit plan for apply_text_edits. Every edit needs id, expected_text, find, and replace."},
            "in_place": {"type": "boolean", "description": "Explicitly replace the source only after temporary-copy validation. Defaults to false."},
            "page_setup_path": {"type": "string", "description": "JSON page object/spec for set_docx_page_setup."},
            "section_index": {"type": "integer", "minimum": 0, "description": "Optional DOCX section index; default applies page setup to every section."}
        },
        "required": ["action"]
    }
}


def _handle(args: dict[str, Any], **_kwargs: Any) -> str:
    runtime = _runtime_dir()
    if runtime is None or not shutil.which("uv"):
        return json.dumps({"success": False, "error": "office-deliverables runtime is unavailable; reinstall the tool or set OFFICE_DELIVERABLES_DIR."})
    action = args.get("action")
    command_map = {"create_docx": "create-docx", "create_pptx": "create-pptx", "inspect": "inspect", "validate": "validate", "render": "render", "contact_sheet": "contact-sheet", "extract_text": "extract-text", "search_text": "search-text", "apply_text_edits": "apply-text-edits", "set_docx_page_setup": "set-docx-page-setup"}
    command_name = command_map.get(action)
    if command_name is None:
        return json.dumps({"success": False, "error": f"Unsupported action: {action!r}"})
    command = [shutil.which("uv") or "uv", "run", "--directory", str(runtime), "office-deliverables", command_name]
    try:
        if action in {"create_docx", "create_pptx"}:
            command.extend(["--spec", args["spec_path"], "--output", args["output_path"]])
        elif action in {"inspect", "validate", "extract_text"}:
            command.extend(["--input", args["input_path"]])
        elif action == "search_text":
            command.extend(["--input", args["input_path"], "--query", args["query"]])
        elif action == "apply_text_edits":
            command.extend(["--input", args["input_path"], "--edits", args["edits_path"]])
            if args.get("output_path"): command.extend(["--output", args["output_path"]])
            if args.get("in_place"): command.append("--in-place")
        elif action == "set_docx_page_setup":
            command.extend(["--input", args["input_path"], "--page", args["page_setup_path"]])
            if args.get("output_path"): command.extend(["--output", args["output_path"]])
            if args.get("in_place"): command.append("--in-place")
            if args.get("section_index") is not None: command.extend(["--section-index", str(args["section_index"])])
        elif action == "render":
            command.extend(["--input", args["input_path"]])
            if args.get("output_dir"): command.extend(["--output-dir", args["output_dir"]])
            if args.get("dpi") is not None: command.extend(["--dpi", str(args["dpi"])])
        else:
            for path in args.get("image_paths", []): command.extend(["--image", path])
            command.extend(["--output", args["output_path"]])
            if args.get("columns") is not None: command.extend(["--columns", str(args["columns"])])
    except KeyError as error:
        return json.dumps({"success": False, "error": f"Missing required argument: {error.args[0]}"})
    try:
        result = subprocess.run(command, capture_output=True, check=False, text=True, timeout=300)
    except subprocess.TimeoutExpired:
        return json.dumps({"success": False, "error": "office-deliverables timed out after 300 seconds"})
    output = result.stdout.strip()
    try:
        payload = json.loads(output)
    except json.JSONDecodeError:
        payload = {"success": False, "error": (result.stderr or output or "office-deliverables returned no JSON").strip()}
    if result.returncode and payload.get("success", True):
        payload = {"success": False, "error": (result.stderr or output).strip()}
    return json.dumps(payload, ensure_ascii=False)


try:
    from tools.registry import registry
except ImportError:
    class _StandaloneRegistry:
        @staticmethod
        def register(**_kwargs: Any) -> None: return None
    registry = _StandaloneRegistry()


registry.register(name="office_deliverables", toolset="file", schema=OFFICE_DELIVERABLES_SCHEMA, handler=_handle, check_fn=check_requirements, emoji="📄")

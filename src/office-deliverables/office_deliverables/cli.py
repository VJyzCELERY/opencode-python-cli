"""Command-line interface for the office-deliverables package."""

from __future__ import annotations

import argparse
import json
import shutil
import sys
from pathlib import Path
from typing import Any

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


def _print(payload: dict[str, Any]) -> None:
    print(json.dumps(payload, ensure_ascii=False, sort_keys=True))


def _default_tools_dir() -> Path:
    return Path.home() / ".hermes" / "hermes-agent" / "tools"


def install_hermes_tool(tools_dir: str | Path | None = None) -> dict[str, Any]:
    """Copy a validated runtime package and its thin wrapper into Hermes home."""
    source_root = Path(__file__).resolve().parents[1]
    destination_tools = Path(tools_dir).expanduser().resolve() if tools_dir else _default_tools_dir()
    destination_tools.mkdir(parents=True, exist_ok=True)
    runtime = destination_tools.parent / "office-deliverables-runtime"
    shutil.copytree(source_root, runtime, dirs_exist_ok=True, ignore=shutil.ignore_patterns(".venv", ".pytest_cache", "__pycache__", "*.pyc"))
    wrapper_source = source_root / "tools_install" / "office_deliverables.py"
    wrapper_destination = destination_tools / "office_deliverables.py"
    if not wrapper_source.is_file():
        raise OfficeDeliverablesError(f"Missing installable wrapper: {wrapper_source}")
    shutil.copy2(wrapper_source, wrapper_destination)
    return {"success": True, "runtime_dir": str(runtime), "tool_path": str(wrapper_destination), "restart_required": True, "restart_instruction": "Start a new Hermes session or use /reset to expose the new tool schema."}


def _edit_args(command: argparse.ArgumentParser) -> None:
    command.add_argument("--input", required=True)
    command.add_argument("--output")
    command.add_argument("--in-place", action="store_true")


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(prog="office-deliverables")
    sub = parser.add_subparsers(dest="command", required=True)
    for name in ("create-docx", "create-pptx"):
        command = sub.add_parser(name)
        command.add_argument("--spec", required=True)
        command.add_argument("--output", required=True)
    for name in ("inspect", "validate", "extract-text"):
        command = sub.add_parser(name)
        command.add_argument("--input", required=True)
    command = sub.add_parser("search-text")
    command.add_argument("--input", required=True)
    command.add_argument("--query", required=True)
    command = sub.add_parser("apply-text-edits")
    _edit_args(command)
    command.add_argument("--edits", required=True)
    command = sub.add_parser("set-docx-page-setup")
    _edit_args(command)
    command.add_argument("--page", required=True)
    command.add_argument("--section-index", type=int)
    command = sub.add_parser("render")
    command.add_argument("--input", required=True)
    command.add_argument("--output-dir")
    command.add_argument("--dpi", type=int, default=150)
    command = sub.add_parser("contact-sheet")
    command.add_argument("--image", action="append", required=True)
    command.add_argument("--output", required=True)
    command.add_argument("--columns", type=int, default=2)
    command = sub.add_parser("install-hermes")
    command.add_argument("--tools-dir")
    return parser


def run(arguments: list[str] | None = None) -> dict[str, Any]:
    args = build_parser().parse_args(arguments)
    if args.command == "create-docx": return create_docx(load_spec(args.spec), args.output)
    if args.command == "create-pptx": return create_pptx(load_spec(args.spec), args.output)
    if args.command == "inspect": return inspect_office(args.input)
    if args.command == "validate": return validate_office(args.input)
    if args.command == "extract-text": return extract_text(args.input)
    if args.command == "search-text": return search_text(args.input, args.query)
    if args.command == "apply-text-edits": return apply_text_edits(args.input, load_edits(args.edits), output_path=args.output, in_place=args.in_place)
    if args.command == "set-docx-page-setup": return apply_docx_page_setup(args.input, load_spec(args.page), output_path=args.output, in_place=args.in_place, section_index=args.section_index)
    if args.command == "render": return render_office(args.input, output_dir=args.output_dir, dpi=args.dpi)
    if args.command == "contact-sheet": return contact_sheet(args.image, args.output, columns=args.columns)
    if args.command == "install-hermes": return install_hermes_tool(args.tools_dir)
    raise OfficeDeliverablesError(f"Unsupported command: {args.command}")


def main(arguments: list[str] | None = None) -> None:
    try:
        _print(run(arguments))
    except (OfficeDeliverablesError, RuntimeError) as error:
        _print({"success": False, "error": str(error)})
        raise SystemExit(2) from error


if __name__ == "__main__":
    main(sys.argv[1:])

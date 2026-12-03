"""Run the SO vs CPR check for a project folder and persist the results."""
from __future__ import annotations

import dataclasses
from datetime import datetime
from pathlib import Path
from typing import Any

import docx

from . import project_context
from .check import cpr_check as cc
from .check.so_cpr_check import so_reader
from .check.so_cpr_check.cpr_reader import (
    PART_HEADER_MARKERS,
    PART_HEADER_MARKERS_ALT,
    read_cpr,
)

CPR_EXTENSIONS = (".docx",)
SO_EXTENSIONS = (".xlsx", ".xlsm")
NO_PARTS_TABLE_ERROR = (
    "This document has no CPR custom-parts table (expected 'SK Part #'/'SK Part Number' "
    "and 'Unit Price'/'Price Per Each' columns)"
)


def _now_iso() -> str:
    return datetime.now().astimezone().replace(microsecond=0).isoformat()


def _json_safe(value: Any) -> Any:
    if isinstance(value, dict):
        return {str(key): _json_safe(item) for key, item in value.items()}
    if isinstance(value, (list, tuple)):
        return [_json_safe(item) for item in value]
    if value is None or isinstance(value, (str, int, float, bool)):
        return value
    return str(value)


def _has_parts_table(document: Any) -> bool:
    for table in document.tables:
        if not table.rows:
            continue
        header = [cell.text.strip() for cell in table.rows[0].cells]
        for markers in (PART_HEADER_MARKERS, PART_HEADER_MARKERS_ALT):
            if all(any(marker in text for text in header) for marker in markers):
                return True
    return False


def validate_cpr(path: str | Path) -> list[str]:
    target = Path(path)
    if target.suffix.lower() not in CPR_EXTENSIONS:
        return [f"CPR must be a .docx file: {target.name}"]
    if not target.is_file():
        return [f"CPR file not found: {target}"]
    try:
        document = docx.Document(str(target))
    except Exception as ex:
        return [f"Cannot open CPR document {target.name}: {ex}"]
    if not _has_parts_table(document):
        return [NO_PARTS_TABLE_ERROR]
    try:
        read_cpr(str(target))
    except Exception as ex:
        return [f"Cannot read CPR document {target.name}: {ex}"]
    return []


def _read_so_lines(path: Path) -> list:
    if so_reader.is_confirmation(str(path)):
        return so_reader.read_so(str(path))
    if so_reader.is_dynamics_export(str(path)):
        return so_reader.read_dynamics_export(str(path))
    return []


def validate_so(path: str | Path) -> list[str]:
    target = Path(path)
    if target.suffix.lower() not in SO_EXTENSIONS:
        return [f"Sales order must be an .xlsx or .xlsm file: {target.name}"]
    if not target.is_file():
        return [f"Sales order file not found: {target}"]
    try:
        lines = _read_so_lines(target)
    except Exception as ex:
        return [f"Cannot read sales order {target.name}: {ex}"]
    if not lines:
        return [f"No sales order lines found in {target.name}"]
    return []


def note_sync_message(result: dict) -> str:
    result = result or {}
    if result.get("warning"):
        return f"could not update project note: {result['warning']}"
    if not result.get("note"):
        return "no project note found"
    added = int(result.get("added") or 0)
    filled = int(result.get("filled") or 0)
    pieces: list[str] = []
    if added:
        pieces.append(f"{added} custom part(s) added to the project note")
    if filled:
        pieces.append(f"{filled} field(s) filled in the project note")
    return "; ".join(pieces) or "project note already up to date"


def run_check(
    project_folder: str | Path,
    cpr_path: str | Path,
    so_path: str | Path,
    written_by: str = "PartsListHelper",
    app_version: str = "",
) -> dict:
    errors = validate_cpr(cpr_path) + validate_so(so_path)
    if errors:
        raise project_context.ContextError("; ".join(errors))
    cpr = read_cpr(str(cpr_path))
    so_lines = _read_so_lines(Path(so_path))
    check = cc.check_data(cpr, so_lines, str(cpr_path))
    so_cpr = {
        "run_at": _now_iso(),
        "tool": written_by,
        "sources": {
            "so": project_context.snapshot_source(project_folder, so_path),
            "cpr": project_context.snapshot_source(project_folder, cpr_path),
        },
        "so_lines": [_json_safe(dataclasses.asdict(line)) for line in so_lines],
        "cpr_parts": [_json_safe(dataclasses.asdict(part)) for part in cpr.parts],
        "check": {
            "rows": [_json_safe(dataclasses.asdict(row)) for row in check.rows],
            "warnings": list(check.warnings),
            "conflicts": [_json_safe(dataclasses.asdict(conflict)) for conflict in check.conflicts],
            "missing": [_json_safe(dataclasses.asdict(missing)) for missing in check.missing],
        },
        "outputs": {},
    }
    project_context.save_so_cpr(project_folder, so_cpr, written_by, app_version)
    try:
        so_cpr["note_sync"] = project_context.sync_custom_parts_to_note(
            project_folder, so_cpr, project_context.load_project(project_folder)
        )
    except OSError as ex:
        so_cpr["note_sync"] = {
            "note": "",
            "added": 0,
            "filled": 0,
            "written": False,
            "warning": str(ex),
        }
    parts_doc = project_context.load_parts(project_folder)
    merged = project_context.merge_parts(parts_doc, so_cpr)
    project_context.save_parts(project_folder, merged, written_by, app_version)
    return so_cpr

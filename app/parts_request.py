"""Parts Required for Testing request logic, free of tkinter."""
from __future__ import annotations

import dataclasses
import html
import os
import re
from datetime import date
from pathlib import Path
from typing import Any

import openpyxl
import yaml
from openpyxl.worksheet.datavalidation import DataValidation

from . import __version__
from .check.so_cpr_check import so_reader
from .project_context import atomic_write_json, data_dir, read_json, stamp
from .settings import user_dir

TEMPLATE_PATH = r"R:\APE_AE\TEMPLATES\Parts Request\PartsRequestSO-XXXXXXX.xlsx"
REQUEST_FILE = "parts_request.json"
COORDINATOR_FILE = "parts_request.yaml"
COORDINATOR_KEY = "project_coordinator"
STATUSES = ("Requested", "In Lab", "Pre-request", "In Stock")
REQUESTORS = ("AE", "ME", "PM")
DATE_NOTES = ("Upon instrument availability", "With custom parts")
LINK_PLACEHOLDER = "<Paste Sharepoint Link here>"
EMAIL_TEMPLATE = "parts_request"
SCHEMA_VERSION = 1
WRITTEN_BY = "PartsListHelper"
SHEET_NAME = "Sheet1"
FIRST_DATA_ROW = 3
REQUESTOR_FORMULA = "ValidationS!$A$1:$A$3"
STATUS_FORMULA = "ValidationS!$B$1:$B$4"
DATE_FORMAT = "yyyy-mm-dd"
SO_PATTERN = re.compile(r"SO-?\s*(\d{5,})", re.IGNORECASE)
ROW_CHOICES = ("selected", "qty", "requestor", "date_required", "status")


def _text(value: Any) -> str:
    return " ".join(str(value or "").split())


def _whole(value: Any) -> int:
    try:
        number = float(value)
    except (TypeError, ValueError):
        return 0
    return int(number)


def so_number(value: Any) -> str:
    match = SO_PATTERN.search(str(value or ""))
    return f"SO-{match.group(1)}" if match else ""


def read_so_lines(path: str | os.PathLike[str]) -> list[dict]:
    target = Path(path)
    if so_reader.is_confirmation(str(target)):
        lines = so_reader.read_so(str(target))
    elif so_reader.is_dynamics_export(str(target)):
        lines = so_reader.read_dynamics_export(str(target))
    else:
        lines = []
    return [dataclasses.asdict(line) for line in lines]


def _project_sos(project: dict) -> list[str]:
    values = (project or {}).get("so")
    if isinstance(values, str):
        values = [values]
    sos: list[str] = []
    for value in values or []:
        text = _text(value)
        if not text:
            continue
        number = so_number(text) or text
        if number not in sos:
            sos.append(number)
    return sos


def _custom_lines(so_cpr: dict) -> tuple[set[str], set[int]]:
    numbers: set[str] = set()
    rows: set[int] = set()
    for row in ((so_cpr or {}).get("check") or {}).get("rows") or []:
        if not isinstance(row, dict):
            continue
        if not _text(row.get("cpr_sk_pn")) and not _text(row.get("cpr_part_name")):
            continue
        number = _text(row.get("so_product_number")).upper()
        if number:
            numbers.add(number)
        so_row = row.get("so_row")
        if isinstance(so_row, int):
            rows.add(so_row)
    return numbers, rows


def is_020(product_number: Any) -> bool:
    return _text(product_number).startswith("020")


def test_date(project: dict) -> str:
    return _text(((project or {}).get("dates") or {}).get("test"))


def _suggest(product_number: str, product_name: str, so_qty: int, custom: bool) -> tuple[bool, str]:
    if so_qty <= 0:
        return False, "The sales order quantity is zero"
    if is_020(product_number):
        return True, "020 part, usually needed for testing"
    if custom:
        return False, "CPR custom part"
    return False, ""


def candidate_rows(
    so_cpr: dict, project: dict, extra_lines: list[dict] = (), note_parts: list[dict] = ()
) -> list[dict]:
    project = project or {}
    sos = _project_sos(project)
    default_so = sos[0] if sos else ""
    ape = project.get("ape_sheet") or {}
    requestor = "AE" if _text(ape.get("ae")) else "ME"
    required = test_date(project)
    numbers, custom_rows = _custom_lines(so_cpr)
    for entry in note_parts or []:
        if not isinstance(entry, dict):
            continue
        number = _text(entry.get("part_number")).upper()
        if number:
            numbers.add(number)
    lines = list((so_cpr or {}).get("so_lines") or []) + list(extra_lines or [])
    rows: list[dict] = []
    seen: set[str] = set()
    for line in lines:
        if not isinstance(line, dict):
            continue
        product_number = _text(line.get("product_number"))
        product_name = _text(line.get("product_name"))
        so = so_number(line.get("so_file")) or default_so
        line_number = line.get("line_number")
        row_number = line.get("row")
        key = f"{so}|{line_number or row_number}|{product_number}"
        if key in seen:
            continue
        seen.add(key)
        so_qty = _whole(line.get("quantity"))
        custom = product_number.upper() in numbers or (
            isinstance(row_number, int) and row_number in custom_rows
        )
        selected, reason = _suggest(product_number, product_name, so_qty, custom)
        rows.append(
            {
                "key": key,
                "so": so,
                "product_number": product_number,
                "product_name": product_name,
                "so_qty": so_qty,
                "qty": so_qty,
                "requestor": requestor,
                "date_required": required,
                "status": "",
                "selected": selected,
                "suggested": selected,
                "custom": custom,
                "reason": reason,
            }
        )
    return rows


def merge_saved(rows: list[dict], saved: dict) -> tuple[list[dict], list[dict]]:
    stored: dict[str, dict] = {}
    for entry in (saved or {}).get("rows") or []:
        if isinstance(entry, dict) and entry.get("key"):
            stored[str(entry["key"])] = entry
    keys: set[str] = set()
    for row in rows or []:
        key = str(row.get("key") or "")
        keys.add(key)
        entry = stored.get(key)
        if entry is None:
            continue
        for name in ROW_CHOICES:
            if name not in entry:
                continue
            if name == "date_required" and not _text(entry[name]):
                continue
            row[name] = entry[name]
        row["selected"] = bool(row.get("selected"))
    removed = [entry for key, entry in stored.items() if key not in keys]
    return rows, removed


def validate(rows: list[dict]) -> list[str]:
    problems: list[str] = []
    for row in rows or []:
        if not row.get("selected"):
            continue
        label = (
            _text(row.get("product_number"))
            or _text(row.get("product_name"))
            or str(row.get("key") or "")
        )
        try:
            number = int(row.get("qty"))
        except (TypeError, ValueError):
            number = 0
        so_qty = _whole(row.get("so_qty"))
        if number < 1:
            problems.append(f"{label}: the quantity must be a whole number of 1 or more")
        elif number > so_qty:
            problems.append(
                f"{label}: the quantity cannot exceed the sales order quantity of {so_qty}"
            )
        if str(row.get("requestor") or "") not in REQUESTORS:
            problems.append(f"{label}: choose a requestor from {', '.join(REQUESTORS)}")
        if not _text(row.get("date_required")):
            problems.append(f"{label}: a date required or a note is required")
    return problems


def output_name(sos: list[str]) -> str:
    for value in sos or []:
        digits = re.sub(r"\D", "", str(value or ""))
        if digits:
            return f"PartsRequestSO-{digits}.xlsx"
    return "PartsRequest.xlsx"


def _write_date(sheet, cell: str, value: Any) -> None:
    text = _text(value)
    if not text:
        sheet[cell] = ""
        return
    try:
        parsed = date.fromisoformat(text)
    except ValueError:
        sheet[cell] = text
        return
    sheet[cell] = parsed
    sheet[cell].number_format = DATE_FORMAT


def _add_validations(sheet, last_row: int) -> None:
    if last_row < FIRST_DATA_ROW:
        return
    requestor = DataValidation(type="list", formula1=REQUESTOR_FORMULA, allow_blank=True)
    requestor.add(f"B{FIRST_DATA_ROW}:B{last_row}")
    sheet.add_data_validation(requestor)
    status = DataValidation(type="list", formula1=STATUS_FORMULA, allow_blank=True)
    status.add(f"G{FIRST_DATA_ROW}:G{last_row}")
    sheet.add_data_validation(status)


def write_workbook(
    template: Path,
    dest: Path,
    rows: list[dict],
    header: dict,
    overwrite: bool = False,
) -> Path:
    source = Path(template)
    target = Path(dest)
    if not source.is_file():
        raise FileNotFoundError(str(source))
    if target.exists() and not overwrite:
        raise FileExistsError(str(target))
    header = header or {}
    workbook = openpyxl.load_workbook(source)
    try:
        sheet = workbook[SHEET_NAME] if SHEET_NAME in workbook.sheetnames else workbook.active
        sheet["A1"] = _text(header.get("so"))
        sheet["D1"] = _text(header.get("customer"))
        _write_date(sheet, "G1", header.get("wo_firm_date"))
        selected = [row for row in rows or [] if row.get("selected")]
        last_row = FIRST_DATA_ROW + len(selected) - 1
        for index, row in enumerate(selected):
            line = FIRST_DATA_ROW + index
            sheet.cell(line, 1, _text(row.get("so")))
            sheet.cell(line, 2, _text(row.get("requestor")))
            sheet.cell(line, 3, _text(row.get("product_number")))
            sheet.cell(line, 4, _text(row.get("product_name")))
            sheet.cell(line, 5, _whole(row.get("qty")))
            sheet.cell(line, 6, _text(row.get("date_required")))
            sheet.cell(line, 7, _text(row.get("status")))
        _add_validations(sheet, last_row)
        target.parent.mkdir(parents=True, exist_ok=True)
        tmp = target.with_name(target.name + ".tmp")
        try:
            workbook.save(tmp)
        except Exception:
            if tmp.exists():
                tmp.unlink()
            raise
        os.replace(tmp, target)
    finally:
        workbook.close()
    return target


def load_request(folder: str | os.PathLike[str]) -> dict | None:
    return read_json(data_dir(folder) / REQUEST_FILE)


def save_request(folder: str | os.PathLike[str], data: dict) -> dict:
    payload = dict(data or {})
    payload["schema_version"] = SCHEMA_VERSION
    stamp(payload, WRITTEN_BY, __version__)
    atomic_write_json(data_dir(folder, create=True) / REQUEST_FILE, payload)
    return payload


def coordinator_path() -> Path:
    return user_dir() / COORDINATOR_FILE


def load_coordinator() -> str:
    path = coordinator_path()
    if not path.is_file():
        return ""
    try:
        data = yaml.safe_load(path.read_text(encoding="utf-8"))
    except (OSError, yaml.YAMLError):
        return ""
    if not isinstance(data, dict):
        return ""
    return _text(data.get(COORDINATOR_KEY))


def save_coordinator(email: str) -> str:
    value = _text(email)
    path = coordinator_path()
    data: dict = {}
    if path.is_file():
        try:
            loaded = yaml.safe_load(path.read_text(encoding="utf-8"))
        except (OSError, yaml.YAMLError):
            loaded = {}
        if isinstance(loaded, dict):
            data = loaded
    data[COORDINATOR_KEY] = value
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(yaml.safe_dump(data, sort_keys=True), encoding="utf-8")
    return value


def dedupe_emails(values: Any) -> list[str]:
    if isinstance(values, str):
        values = re.split(r"[;,]", values)
    found: dict[str, str] = {}
    for value in values or []:
        text = _text(value)
        if text:
            found.setdefault(text.lower(), text)
    return list(found.values())


def _join_subject(segments: list[str]) -> str:
    if not segments:
        return ""
    text = segments[0]
    for index, segment in enumerate(segments[1:], start=1):
        text += ("| " if index == 1 else " | ") + segment
    return text


def _html_body(customer: str, sos: list[str]) -> str:
    title = " ".join(item for item in (customer, ", ".join(sos)) if item)
    posted = (
        f"The parts request for {html.escape(title)} is posted:"
        if title
        else "The parts request is posted:"
    )
    lines = [
        "<p>Hello,</p>",
        f"<p>{posted}</p>",
        f"<p>{html.escape(LINK_PLACEHOLDER)}</p>",
        "<p>Thank you,</p>",
        "<p>&nbsp;</p>",
    ]
    return "\n".join(lines)


def email_fields(
    project: dict, request: dict, recipients: dict, fixed: dict | None = None
) -> dict:
    project = project or {}
    request = request or {}
    header = request.get("header") or {}
    customer = _text(header.get("customer")) or _text(project.get("customer"))
    sos = [_text(item) for item in header.get("so") or [] if _text(item)] or _project_sos(project)
    segments = [
        customer,
        ", ".join(sos),
        _text(project.get("upper_level")),
        _text(project.get("description")),
        _text(project.get("level")),
    ]
    segments = [segment for segment in segments if segment]
    updated = int(request.get("revision") or 0) > 1 or bool(request.get("emailed_at"))
    prefix = "Updated Parts Request- " if updated else "Parts Request- "
    recipients = recipients or {}
    fixed = fixed or {}
    return {
        "to": dedupe_emails(
            [recipients.get("pc"), recipients.get("pm"), *(fixed.get("to") or [])]
        ),
        "cc": dedupe_emails(
            [recipients.get("me"), recipients.get("ae"), *(fixed.get("cc") or [])]
        ),
        "subject": prefix + _join_subject(segments),
        "html_body": _html_body(customer, sos),
    }

"""Wizard logic, free of tkinter so it can be unit-tested without a display."""
from __future__ import annotations

import getpass
import html
import json
import os
import re
from collections import Counter
from datetime import datetime
from pathlib import Path
from typing import Any, Callable
from urllib.parse import parse_qs, unquote, urlparse

from .. import __version__, check_runner, outlook, parts_request
from ..field_map import build_context, is_empty, load_field_map
from ..project_context import (
    ContextError,
    find_note,
    load_parts,
    load_project,
    load_so_cpr,
    merge_parts,
    normalize_pn,
    read_note_custom_parts,
    read_note_frontmatter,
    save_parts,
    slug,
    source_status,
)
from ..schema import (
    build_payload,
    default_schema_path,
    fields_from_api,
    load_schema,
    save_schema,
    validate,
)
from ..settings import email_recipients, load_settings, resource_path, user_dir
from ..suggest import suggest_device, suggest_orientation
from ..sharepoint.client import (
    FileExistsOnServer,
    PreconditionFailed,
    SharePointError,
    absolute_url,
)
from ..sharepoint.connect import call_with_reauth, get_client

WRITTEN_BY = "PartsListHelper"
SAMPLE_SCHEMA = "config/sample_schema.json"
NOTE_KEYS = ("so", "project_no", "customer")
NOTE_LINK_KEYS = ("sharepoint", "cpr", "rmt", "design_review")
SKIP_DIRS = {".projectdata"}
FILE_EXTENSIONS = {
    ".pdf", ".step", ".stp", ".dwg", ".dxf", ".sldprt", ".slddrw",
    ".x_t", ".xlsx", ".docx", ".png", ".jpg",
}
MAX_DEPTH = 4
MAX_FILES = 2000
DUPLICATE_SOURCES = ("cpr.sk_pn", "cpr.sharepoint_id")
CLOSED_STATUSES = ("stale", "submitted", "updated")
REPEAT_CUSTOM = "Repeat Custom"
LOOKUPS_FILENAME = "list_lookups.json"
LOOKUPS_MAX_AGE_SECONDS = 24 * 60 * 60
PEOPLE_TYPES = ("User", "UserMulti")
CHOICE_TYPES = ("Choice", "MultiChoice")
INITIALS_PATTERN = re.compile(r"^[A-Za-z]{2,3}$")
PARENTHETICAL_PATTERN = re.compile(r"\s*\([^)]*\)\s*$")
FILE_FIELDS = (
    "Package_x0020_File",
    "Labware_x0020_Definition",
    "Picture",
    "InstallInstructions",
    "TPSLink",
    "Test_x0020_Plan",
)
FILE_FIELD_TITLES = {
    "Package_x0020_File": "Test Package File",
    "Labware_x0020_Definition": "Labware Definition",
    "Picture": "Picture",
    "InstallInstructions": "Install Instructions",
    "TPSLink": "TPS Link",
    "Test_x0020_Plan": "Test Plan",
}
NOTE_FILE_FIELDS = ("Test_x0020_Plan",)
PACKAGE_EXTENSIONS = (".pkg",)
LABWARE_EXTENSIONS = (".rck", ".ctr", ".tml", ".lay", ".dck")
PICTURE_EXTENSIONS = (".jpg", ".jpeg", ".png", ".bmp", ".gif")
INSTALL_EXTENSIONS = (".pdf", ".docx")
INSTALL_KEYWORDS = ("install", "installation", "instructions")
TEST_PLAN_EXTENSIONS = (".docx", ".pdf")
TEST_PLAN_KEYWORDS = ("applications development plan", "adp", "apc", "compliance", "test plan")
PHOTO_FOLDER_MARKERS = ("photo", "photos", "closeout", "pictures")
CLOSEOUT_FIELD_TITLES = (
    "Test Package File",
    "Labware Definition",
    "Test Plan",
    "Picture",
    "Applications Notes",
    "Software Version",
    "Device Driver",
    "Labware",
    "Labware Source",
    "Validated",
)
SUGGESTED_SOURCE = "suggested"
SHAREPOINT_FOLDER_KEY = "sharepoint_folder"
APPLICATIONS_FOLDER = "03 - Applications and Technical Documents"
HARDWARE_FOLDER_MARKER = "hardware and design documents"
INVALID_FOLDER_CHARS = '"*:<>?/\\|#%'


def _now_iso() -> str:
    return datetime.now().astimezone().replace(microsecond=0).isoformat()


def _current_user_name() -> str:
    try:
        return getpass.getuser()
    except Exception:
        return ""


def _option_key(text: Any) -> str:
    return " ".join(str(text or "").split()).lower()


def _strip_parenthetical(text: Any) -> str:
    raw = " ".join(str(text or "").split())
    cleaned = PARENTHETICAL_PATTERN.sub("", raw).strip()
    return cleaned or raw


def _initials_of(name: Any) -> str:
    text = _strip_parenthetical(name)
    return "".join(word[0] for word in text.split() if word).upper()


def _lookups_from(data) -> dict:
    data = data or {}
    return {
        "choices": data.get("choices") or {},
        "people": data.get("people") or {},
        "people_by_field": data.get("people_by_field") or {},
    }


def _unique_names(names, target: str) -> list[str]:
    found: dict[str, str] = {}
    for name in names:
        text = " ".join(str(name or "").split())
        if not text or _initials_of(text) != target:
            continue
        found.setdefault(text.lower(), text)
    return list(found.values())


def _positive_int(value: Any) -> int:
    try:
        number = int(float(str(value).replace(",", "").strip()))
    except (TypeError, ValueError):
        return 0
    return number if number > 0 else 0


def _default_add_qty(part: dict) -> int:
    origin = part.get("origin") or {}
    so_qty = _positive_int((origin.get("so_match") or {}).get("so_qty"))
    if so_qty:
        return so_qty
    return _positive_int((origin.get("cpr") or {}).get("quantity")) or 1


def _add_quantity(quantity: Any, add_qty: int):
    try:
        total = float(quantity or 0) + add_qty
    except (TypeError, ValueError):
        total = float(add_qty)
    return int(total) if float(total).is_integer() else total


def _fmt_quantity(value: Any) -> str:
    if value is None or value == "":
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value)


class WizardController:
    """State and operations behind the wizard steps."""

    def __init__(
        self,
        project_folder: str | os.PathLike[str] | None = None,
        settings=None,
        dry_run: bool = False,
        client_holder: dict | None = None,
    ):
        self.settings = settings or load_settings()
        self.dry_run = bool(dry_run)
        self.client_holder: dict = client_holder if client_holder is not None else {}
        self.field_map = load_field_map(self.settings.field_map_path)
        self.project_folder: Path | None = None
        self.project: dict = {}
        self.so_cpr: dict | None = None
        self.parts_doc: dict | None = None
        self.note_parts: list[dict] = []
        self.fields: list = []
        self.schema_source = ""
        self.lookups: dict = {"choices": {}, "people": {}, "people_by_field": {}}
        self.pending_cpr: Path | None = None
        self.pending_so: Path | None = None
        self.confirmed = False
        self.selected: set[str] = set()
        self.duplicate_warnings: dict[str, str] = {}
        self.overwrite_files: bool = False
        self._folders_created: dict[str, str] = {}
        self.request: dict | None = None
        if project_folder is not None:
            self.open_project(project_folder)

    # -- project ----------------------------------------------------------
    def open_project(self, folder: str | os.PathLike[str]) -> dict:
        target = Path(folder)
        if not target.is_dir():
            raise ContextError(f"Project folder not found: {target}")
        self.project_folder = target
        project = load_project(target)
        self.project = project if project is not None else self._project_from_note(target)
        self._fill_links_from_note(target)
        self.so_cpr = load_so_cpr(target)
        self.parts_doc = load_parts(target)
        self.note_parts = self._note_parts(target)
        self.request = parts_request.load_request(target)
        self.pending_cpr = None
        self.pending_so = None
        self.confirmed = False
        self.selected = set()
        self.duplicate_warnings = {}
        return self.project

    def _project_from_note(self, folder: Path) -> dict:
        project: dict[str, Any] = {"project_name": folder.name}
        try:
            notes = sorted(folder.glob("*.md"))
        except OSError:
            notes = []
        for note in notes:
            data = read_note_frontmatter(note)
            if not any(key in data for key in NOTE_KEYS):
                continue
            for key in NOTE_KEYS:
                if key in data:
                    project[key] = data[key]
            break
        return project

    def _note_paths(self, folder: Path) -> list[Path]:
        paths: list[Path] = []
        recorded = str((self.project or {}).get("note_path") or "").strip()
        if recorded:
            paths.append(Path(recorded))
        try:
            paths.extend(sorted(folder.glob("*.md")))
        except OSError:
            pass
        return paths

    def _note_parts(self, folder: Path) -> list[dict]:
        note = find_note(folder, self.project)
        return read_note_custom_parts(note) if note is not None else []

    def _fill_links_from_note(self, folder: Path) -> None:
        links = self.project.get("links")
        if not isinstance(links, dict):
            links = {}
        missing = [name for name in NOTE_LINK_KEYS if not str(links.get(name) or "").strip()]
        if not missing:
            return
        for note in self._note_paths(folder):
            if not note.is_file():
                continue
            data = read_note_frontmatter(note)
            found = False
            for name in missing:
                value = str(data.get(name) or "").strip()
                if value.lower().startswith(("http://", "https://")):
                    links[name] = value
                    found = True
            if found or any(key in data for key in NOTE_KEYS):
                break
        self.project["links"] = links

    def save(self) -> None:
        if self.parts_doc is not None and self.project_folder is not None:
            self._save_parts()

    def _save_parts(self) -> None:
        if self.project_folder is None or self.parts_doc is None:
            return
        save_parts(self.project_folder, self.parts_doc, WRITTEN_BY, __version__)

    # -- gate -------------------------------------------------------------
    def _source_state(self, name: str) -> dict | None:
        entry = ((self.so_cpr or {}).get("sources") or {}).get(name)
        if not isinstance(entry, dict) or not entry:
            return None
        original = str(entry.get("original_path") or "")
        return {
            "name": Path(original).name if original else "",
            "original_path": original,
            "status": source_status(entry),
        }

    def gate_state(self) -> dict:
        cpr = self._source_state("cpr")
        so = self._source_state("so")
        can_confirm = bool(
            self.so_cpr
            and cpr is not None
            and so is not None
            and cpr["status"] == "current"
            and so["status"] == "current"
        )
        return {
            "cpr": cpr,
            "so": so,
            "run_at": (self.so_cpr or {}).get("run_at", ""),
            "tool": (self.so_cpr or {}).get("tool", ""),
            "run_by": (self.so_cpr or {}).get("written_user", ""),
            "can_confirm": can_confirm,
            "confirmed": self.confirmed,
        }

    def confirm_current(self) -> bool:
        if not self.gate_state()["can_confirm"]:
            return False
        self.confirmed = True
        run_id = (self.so_cpr or {}).get("run_id", "")
        if self.parts_doc is None or self.parts_doc.get("based_on_run_id") != run_id:
            self.parts_doc = merge_parts(
                self.parts_doc, self.so_cpr or {}, note_parts=self.note_parts
            )
            self._save_parts()
        return True

    def _recorded_current(self, name: str) -> Path | None:
        entry = ((self.so_cpr or {}).get("sources") or {}).get(name)
        if not isinstance(entry, dict) or not entry:
            return None
        if source_status(entry) != "current":
            return None
        path = Path(str(entry.get("original_path") or ""))
        return path if path.is_file() else None

    def select_files(
        self,
        cpr_path: str | os.PathLike[str] | None = None,
        so_path: str | os.PathLike[str] | None = None,
    ) -> list[str]:
        errors: list[str] = []
        if cpr_path is not None:
            problems = check_runner.validate_cpr(cpr_path)
            if problems:
                errors.extend(problems)
            else:
                self.pending_cpr = Path(cpr_path)
        if so_path is not None:
            problems = check_runner.validate_so(so_path)
            if problems:
                errors.extend(problems)
            else:
                self.pending_so = Path(so_path)
        if not errors:
            if cpr_path is not None and so_path is None and self.pending_so is None:
                self.pending_so = self._recorded_current("so")
            if so_path is not None and cpr_path is None and self.pending_cpr is None:
                self.pending_cpr = self._recorded_current("cpr")
        return errors

    def can_run_check(self) -> bool:
        cpr = self.pending_cpr or self._recorded_current("cpr")
        so = self.pending_so or self._recorded_current("so")
        return cpr is not None and so is not None

    def run_check(self) -> dict:
        if self.project_folder is None:
            raise ContextError("Choose a project folder before running the check")
        cpr = self.pending_cpr or self._recorded_current("cpr")
        so = self.pending_so or self._recorded_current("so")
        if cpr is None or so is None:
            raise ContextError("Select the current CPR and SO before running the check")
        check_runner.run_check(
            self.project_folder,
            cpr,
            so,
            written_by=WRITTEN_BY,
            app_version=__version__,
        )
        self.so_cpr = load_so_cpr(self.project_folder)
        self.note_parts = self._note_parts(self.project_folder)
        self.parts_doc = merge_parts(
            load_parts(self.project_folder), self.so_cpr or {}, note_parts=self.note_parts
        )
        self._save_parts()
        self.pending_cpr = None
        self.pending_so = None
        self.confirmed = True
        rows = ((self.so_cpr or {}).get("check") or {}).get("rows") or []
        counts = Counter(str(row.get("status") or "") for row in rows)
        return {
            "rows": dict(counts),
            "warnings": list(((self.so_cpr or {}).get("check") or {}).get("warnings") or []),
            "conflicts": list(((self.so_cpr or {}).get("check") or {}).get("conflicts") or []),
            "note": check_runner.note_sync_message((self.so_cpr or {}).get("note_sync") or {}),
        }

    def can_leave_gate(self) -> bool:
        return bool(self.confirmed and self.parts())

    def testing_gate_state(self) -> dict:
        state = self.gate_state()
        so = state.get("so")
        state["can_confirm"] = bool(
            self.so_cpr and so is not None and so["status"] == "current"
        )
        return state

    def confirm_current_so(self) -> bool:
        if not self.testing_gate_state()["can_confirm"]:
            return False
        self.confirmed = True
        return True

    def can_leave_testing_gate(self) -> bool:
        return bool(self.confirmed and (self.so_cpr or {}).get("so_lines"))

    def check_rows(self) -> list[dict]:
        rows = ((self.so_cpr or {}).get("check") or {}).get("rows") or []
        return [
            {
                "status": row.get("status", ""),
                "type": row.get("type", ""),
                "cpr_item": row.get("cpr_sk_pn") or row.get("cpr_part_name") or "",
                "cpr_qty": row.get("cpr_qty"),
                "so_item": row.get("so_product_number") or row.get("so_product_name") or "",
                "so_qty": row.get("so_qty"),
                "note": row.get("note", ""),
            }
            for row in rows
        ]

    def check_notes(self) -> list[str]:
        check = (self.so_cpr or {}).get("check") or {}
        notes = [str(item) for item in check.get("warnings") or []]
        for conflict in check.get("conflicts") or []:
            notes.append(
                f"Qty conflict {conflict.get('part_number', '')}: "
                f"CPR {conflict.get('cpr_qty')} vs SO {conflict.get('so_qty')}"
            )
        return notes

    # -- parts ------------------------------------------------------------
    def parts(self) -> list[dict]:
        return list((self.parts_doc or {}).get("parts") or [])

    def part(self, part_key: str) -> dict | None:
        for part in self.parts():
            if part.get("part_key") == part_key:
                return part
        return None

    def part_title(self, part: dict) -> str:
        entry = (part.get("fields") or {}).get("Title") or {}
        value = str(entry.get("value") or "").strip()
        if value:
            return value
        origin = (part.get("origin") or {}).get("cpr") or {}
        return str(origin.get("part_name") or part.get("part_key") or "")

    def selected_parts(self) -> list[dict]:
        return [part for part in self.parts() if part.get("part_key") in self.selected]

    def set_selected(self, part_keys) -> None:
        allowed = {
            part.get("part_key")
            for part in self.parts()
            if part.get("status") not in CLOSED_STATUSES
        }
        self.selected = {key for key in part_keys if key in allowed}

    def form_parts(self) -> list[dict]:
        return [part for part in self.selected_parts() if not part.get("existing")]

    def existing_parts(self) -> list[dict]:
        return [part for part in self.selected_parts() if part.get("existing")]

    def set_add_qty(self, part_key: str, value) -> None:
        part = self.part(part_key)
        if part is None:
            return
        try:
            number = int(value)
        except (TypeError, ValueError) as ex:
            raise ValueError("The quantity to add must be a whole number of 1 or more") from ex
        if number < 1:
            raise ValueError("The quantity to add must be a whole number of 1 or more")
        part["add_qty"] = number
        part["add_qty_by_user"] = True
        self._save_parts()

    def lookup_existing(self) -> dict:
        result: dict[str, list[str]] = {"exact": [], "possible": []}
        parts = [
            part
            for part in self.parts()
            if str(part.get("status") or "") not in CLOSED_STATUSES
        ]
        if not parts:
            return result
        client = self.client_holder.get("client")
        if client is None:
            if self.dry_run:
                return result
            client = self._client()
        candidates: dict[str, list[str]] = {}
        values: list[str] = []
        for part in parts:
            cpr = (part.get("origin") or {}).get("cpr") or {}
            found: list[str] = []
            for raw in (cpr.get("sk_pn"), cpr.get("sharepoint_id")):
                text = str(raw or "").strip()
                if text and text not in found:
                    found.append(text)
            candidates[str(part.get("part_key") or "")] = found
            values.extend(found)
        items = client.find_part_numbers(values) if values else []
        for part in parts:
            key = str(part.get("part_key") or "")
            wanted = [_option_key(value) for value in candidates.get(key, [])]
            exact: list[dict] = []
            possible: list[dict] = []
            for item in items or []:
                if not isinstance(item, dict):
                    continue
                number = _option_key(item.get("Part_x0020_Number"))
                if not number:
                    continue
                if number in wanted:
                    exact.append(item)
                elif any(value and value in number for value in wanted):
                    possible.append(item)
            if exact:
                chosen = min(exact, key=lambda item: int(item.get("Id") or 0))
                item_id = int(chosen.get("Id") or 0)
                urls = client.item_urls(item_id)
                number = _option_key(chosen.get("Part_x0020_Number"))
                matched_on = next(
                    (
                        value
                        for value in candidates.get(key, [])
                        if _option_key(value) == number
                    ),
                    "",
                )
                part["existing"] = {
                    "item_id": item_id,
                    "part_number": str(chosen.get("Part_x0020_Number") or ""),
                    "quantity": chosen.get("Quantity"),
                    "release_status": str(chosen.get("ReleaseStatus") or ""),
                    "view_url": urls.get("view_url"),
                    "edit_url": urls.get("edit_url"),
                    "matched_on": matched_on,
                }
                if len(exact) > 1:
                    part["existing"]["note"] = (
                        "Several items matched; using the lowest ID "
                        + ", ".join(str(int(item.get("Id") or 0)) for item in exact)
                    )
                result["exact"].append(key)
            else:
                part.pop("existing", None)
            part["possible_matches"] = [
                {
                    "item_id": int(item.get("Id") or 0),
                    "part_number": str(item.get("Part_x0020_Number") or ""),
                    "view_url": client.item_urls(int(item.get("Id") or 0)).get("view_url"),
                }
                for item in sorted(possible, key=lambda item: int(item.get("Id") or 0))
            ]
            if part["possible_matches"]:
                result["possible"].append(key)
            if not part.get("add_qty_by_user"):
                part["add_qty"] = _default_add_qty(part)
            if part.get("existing"):
                self.selected.add(key)
        self._save_parts()
        return result

    def skip(self, part_key: str) -> None:
        part = self.part(part_key)
        if part is None:
            return
        part["status"] = "skipped"
        self.selected.discard(part_key)
        self._save_parts()

    # -- schema -----------------------------------------------------------
    @property
    def connected(self) -> bool:
        return self.client_holder.get("client") is not None

    def _client(self):
        client = self.client_holder.get("client")
        if client is None:
            client = get_client(self.settings)
            self.client_holder["client"] = client
        return client

    def ensure_schema(self, refresh: bool = False) -> list:
        path = default_schema_path()
        if path.is_file() and not refresh and not self._schema_is_old(path):
            self.fields = load_schema(path)
            self.schema_source = "file"
            self.load_lookups()
            return self.fields
        if self.dry_run:
            self.fields = load_schema(resource_path(SAMPLE_SCHEMA))
            self.schema_source = "sample"
            self.load_lookups()
            return self.fields
        client = self._client()
        try:
            raw = client.get_fields(self.settings.content_type_id)
        except SharePointError as ex:
            if ex.status_code != 404:
                raise
            raw = client.get_fields()
        self.fields = fields_from_api(raw)
        save_schema(self.fields, path)
        self.schema_source = "file"
        self.load_lookups()
        return self.fields

    def _schema_is_old(self, path: Path) -> bool:
        if self.dry_run:
            return False
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return False
        entries = [item for item in data or [] if isinstance(item, dict)]
        return bool(entries) and not any("fill_in" in item for item in entries)

    def _choice_fields(self) -> list[str]:
        return [
            item.internal_name
            for item in self.fields
            if (item.type or "").strip() in CHOICE_TYPES and item.fill_in
        ]

    def _people_fields(self) -> list[str]:
        return [
            item.internal_name
            for item in self.fields
            if (item.type or "").strip() in PEOPLE_TYPES
        ]

    def load_lookups(self, refresh: bool = False) -> dict:
        path = user_dir() / LOOKUPS_FILENAME
        cached = self._read_lookups(path)
        if cached and not refresh and self._lookups_fresh(cached):
            self.lookups = _lookups_from(cached)
            return self.lookups
        if self.dry_run and not self.connected:
            self.lookups = _lookups_from((cached or {}))
            return self.lookups
        try:
            client = self._client()
            data = client.list_lookups(self._choice_fields(), self._people_fields())
        except Exception:
            self.lookups = _lookups_from((cached or {}))
            return self.lookups
        self.lookups = _lookups_from(data)
        payload = {
            "fetched_at": _now_iso(),
            **self.lookups,
        }
        try:
            path.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
        except OSError:
            pass
        return self.lookups

    @staticmethod
    def _read_lookups(path: Path) -> dict | None:
        if not path.is_file():
            return None
        try:
            data = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, ValueError):
            return None
        return data if isinstance(data, dict) else None

    @staticmethod
    def _lookups_fresh(cached: dict) -> bool:
        try:
            stamp = datetime.fromisoformat(str(cached.get("fetched_at") or ""))
        except ValueError:
            return False
        if stamp.tzinfo is None:
            stamp = stamp.astimezone()
        age = datetime.now().astimezone() - stamp
        return age.total_seconds() < LOOKUPS_MAX_AGE_SECONDS

    def choice_options(self, field) -> list[str]:
        defined = [str(choice).strip() for choice in field.choices if str(choice).strip()]
        defined_keys = {_option_key(choice) for choice in defined}
        counts: dict[str, int] = {}
        if field.fill_in:
            extra = (self.lookups.get("choices") or {}).get(field.internal_name) or {}
            if isinstance(extra, dict):
                counts = {str(key): int(value or 0) for key, value in extra.items()}
            elif isinstance(extra, (list, tuple)):
                counts = {str(value): 1 for value in extra}
        chosen: dict[str, str] = {}
        for choice in defined:
            chosen.setdefault(_option_key(choice), choice)
        for value, count in counts.items():
            key = _option_key(value)
            if not key:
                continue
            current = chosen.get(key)
            if current is None:
                chosen[key] = str(value).strip()
            elif key not in defined_keys and count > counts.get(current, 0):
                chosen[key] = str(value).strip()
        return sorted(chosen.values(), key=lambda text: text.lower())

    def unmatched_titles(self) -> list[str]:
        if not self.fields:
            return []
        return self.field_map.unmatched_titles(self.fields)

    # -- fields -----------------------------------------------------------
    def _user_context(self) -> dict:
        client = self.client_holder.get("client")
        if client is None:
            return {}
        try:
            data = client.current_user() or {}
        except Exception:
            return {}
        return {"email": data.get("Email", ""), "title": data.get("Title", "")}

    def prefill(self, part: dict) -> dict:
        if not self.fields:
            return part.get("fields") or {}
        ctx = build_context(self.project, part, self._user_context())
        values = self.field_map.prefill(self.fields, ctx)
        for field in self.fields:
            prefilled = values.get(field.internal_name)
            if not prefilled or (field.type or "").strip() not in PEOPLE_TYPES:
                continue
            resolved = self._resolve_people(prefilled.get("value"), ctx, field.internal_name)
            if not is_empty(resolved):
                prefilled["value"] = resolved
        fields = part.setdefault("fields", {})
        for field in self.fields:
            name = field.internal_name
            existing = fields.get(name)
            if existing and existing.get("locked_by_user"):
                continue
            prefilled = values.get(name)
            if prefilled and not is_empty(prefilled.get("value")):
                fields[name] = {
                    "value": prefilled["value"],
                    "source": prefilled.get("source", ""),
                    "locked_by_user": False,
                }
        self._apply_suggestions(part, fields)
        flags = [flag for flag in part.get("flags") or [] if flag != "cpr_changed"]
        part["flags"] = flags
        if part.get("status") == "new" and fields:
            part["status"] = "draft"
        self._save_parts()
        return fields

    def _suggestion_text(self, part: dict) -> str:
        origin = part.get("origin") or {}
        cpr = origin.get("cpr") or {}
        so_match = origin.get("so_match") or {}
        line = so_match.get("line") or {}
        if isinstance(line, dict):
            config = line.get("config_description")
        else:
            config = getattr(line, "config_description", "")
        pieces = [
            str(cpr.get("part_name") or ""),
            str(so_match.get("so_product_name") or ""),
            str(config or ""),
        ]
        return " ".join(piece for piece in pieces if piece)

    def _apply_suggestions(self, part: dict, fields: dict) -> None:
        text = self._suggestion_text(part)
        if not text:
            return
        for name, suggest in (
            ("Device", suggest_device),
            ("Orientation", suggest_orientation),
        ):
            field = next((item for item in self.fields if item.internal_name == name), None)
            if field is None:
                continue
            current = fields.get(name) or {}
            if current.get("locked_by_user") or not is_empty(current.get("value")):
                continue
            picked = suggest(text, self.choice_options(field))
            if not picked:
                continue
            fields[name] = {
                "value": picked,
                "source": SUGGESTED_SOURCE,
                "locked_by_user": False,
            }

    def _resolve_people(self, value, ctx: dict, field_name: str = "") -> str:
        if isinstance(value, (list, tuple, set)):
            text = "; ".join(str(item) for item in value)
        else:
            text = str(value or "")
        tokens = [token.strip() for token in text.replace(";", ",").split(",")]
        resolved = [self.resolve_person(token, ctx, field_name) for token in tokens if token]
        return "; ".join(item for item in resolved if item)

    def resolve_person(self, token: str, ctx: dict, field_name: str = "") -> str:
        text = " ".join(str(token or "").split())
        if not text:
            return ""
        if "@" in text:
            return text
        name = _strip_parenthetical(text)
        if INITIALS_PATTERN.match(name):
            return self._initials_email(name, ctx, field_name) or text
        return self._person_email(name, ctx) or text

    def _initials_email(self, initials: str, ctx: dict, field_name: str = "") -> str:
        target = initials.upper()
        user = ctx.get("user") or {}
        user_title = " ".join(str(user.get("title") or "").split())
        if user_title and _initials_of(user_title) == target:
            email = self._person_email(user_title, ctx)
            if email:
                return email
        project = ctx.get("project") or {}
        team = project.get("team") or []
        if isinstance(team, str):
            team = [team]
        tier_a = [str(name) for name in team]
        tier_a.append(user_title)
        matches = _unique_names(tier_a, target)
        if len(matches) == 1:
            return self._person_email(matches[0], ctx) or matches[0]
        if matches:
            return ""
        usage = ((self.lookups.get("people_by_field") or {}).get(field_name)) or {}
        ranked = sorted(
            ((int(count or 0), name) for name, count in usage.items() if _initials_of(name) == target),
            reverse=True,
        )
        if len(ranked) == 1 or (len(ranked) > 1 and ranked[0][0] >= 2 * ranked[1][0]):
            return self._person_email(ranked[0][1], ctx) or ranked[0][1]
        matches = _unique_names(list((self.lookups.get("people") or {}).keys()), target)
        if len(matches) == 1:
            return self._person_email(matches[0], ctx) or matches[0]
        return ""

    def _person_email(self, name: str, ctx: dict) -> str:
        target = _option_key(name)
        if not target:
            return ""
        for title, email in (self.lookups.get("people") or {}).items():
            if _option_key(title) == target and str(email or "").strip():
                return str(email).strip()
        user = ctx.get("user") or {}
        if _option_key(user.get("title")) == target and str(user.get("email") or "").strip():
            return str(user["email"]).strip()
        client = self.client_holder.get("client")
        if client is None:
            return ""
        try:
            claim = client.search_user(name)
        except Exception:
            return ""
        text = str(claim or "")
        if "@" not in text:
            return ""
        return text.rsplit("|", 1)[-1].strip()

    def reset_prefill(self, part_key: str) -> None:
        part = self.part(part_key)
        if part is None:
            return
        for entry in (part.get("fields") or {}).values():
            if isinstance(entry, dict):
                entry["locked_by_user"] = False
        self.prefill(part)

    def set_field(self, part_key: str, internal_name: str, value) -> None:
        part = self.part(part_key)
        if part is None:
            return
        part.setdefault("fields", {})[internal_name] = {
            "value": value,
            "source": "user",
            "locked_by_user": True,
        }
        self._save_parts()

    def field_values(self, part: dict) -> dict:
        return {
            name: (entry or {}).get("value")
            for name, entry in (part.get("fields") or {}).items()
        }

    def clear_fields(self, part_key: str) -> None:
        part = self.part(part_key)
        if part is None:
            return
        fields = part.setdefault("fields", {})
        for field in self.fields:
            kind = (field.type or "").strip()
            if kind == "MultiChoice":
                value: Any = []
            elif kind == "Boolean":
                value = False
            else:
                value = ""
            fields[field.internal_name] = {
                "value": value,
                "source": "user",
                "locked_by_user": True,
            }
        self._save_parts()

    def validate_part(self, part: dict) -> list[str]:
        if part.get("existing"):
            if _positive_int(part.get("add_qty")) < 1:
                return ["The quantity to add must be 1 or more"]
            return []
        values = self.field_values(part)
        problems = validate(self.fields, values)
        for entry in self.part_files(part):
            if not entry.get("selected"):
                continue
            name = self._file_name(entry)
            if not entry.get("field"):
                problems.append(
                    f"File {name} must be assigned to a file field (Test Package File, Labware Definition, Picture, Install Instructions, TPS Link or Test Plan)"
                )
            if entry.get("path") and not entry.get("folder"):
                problems.append(f"File {name} has no SharePoint folder")
        try:
            build_payload(self.fields, values, resolve_user=lambda value: 1)
        except ValueError as ex:
            problems.append(str(ex))
        return problems

    def _field_by_title(self, title: str):
        target = _option_key(title)
        for field in self.fields:
            if _option_key(field.title) == target:
                return field
        return None

    def _has_file_field(self, part: dict, internal_name: str) -> bool:
        for entry in self.part_files(part):
            if entry.get("selected") and str(entry.get("field") or "") == internal_name:
                return True
        entry = (part.get("fields") or {}).get(internal_name) or {}
        return not is_empty(entry.get("value"))

    def missing_closeout_fields(self, part: dict) -> list[str]:
        values = self.field_values(part)
        missing: list[str] = []
        for title in CLOSEOUT_FIELD_TITLES:
            field = self._field_by_title(title)
            if field is None:
                continue
            if title in ("Test Package File", "Labware Definition"):
                if not self._has_file_field(part, field.internal_name):
                    missing.append(title)
                continue
            value = values.get(field.internal_name)
            if (field.type or "").strip() == "Boolean":
                if not value:
                    missing.append(title)
                continue
            if is_empty(value):
                missing.append(title)
        return missing

    def completeness(self) -> list[dict]:
        rows: list[dict] = []
        for part in self.parts():
            origin = part.get("origin") or {}
            cpr = origin.get("cpr") or {}
            existing = part.get("existing") or {}
            sharepoint = part.get("sharepoint") or {}
            status = str(part.get("status") or "")
            if status in ("submitted", "updated"):
                state = status
            elif existing:
                state = "existing in SharePoint"
            elif status in ("skipped", "stale"):
                state = status
            else:
                state = "new"
            rows.append(
                {
                    "part_key": str(part.get("part_key") or ""),
                    "title": self.part_title(part),
                    "sk_pn": str(cpr.get("sk_pn") or ""),
                    "ape_id": str(cpr.get("sharepoint_id") or ""),
                    "status": state,
                    "missing": self.validate_part(part),
                    "has_package": self._has_file_field(part, FILE_FIELDS[0]),
                    "has_labware": self._has_file_field(part, FILE_FIELDS[1]),
                    "view_url": str(
                        sharepoint.get("view_url") or existing.get("view_url") or ""
                    ),
                }
            )
        return rows

    def closeout_email_fields(self) -> dict:
        project = self.project or {}
        ape = project.get("ape_sheet") or {}
        ctx = {"project": dict(project), "user": self._user_context()}
        to: list[str] = []
        pm = self.resolve_person(str(ape.get("pm") or ""), ctx)
        if pm:
            to.append(pm)
        cc: list[str] = []
        me = self.resolve_person(str(ape.get("me") or ""), ctx)
        if me:
            cc.append(me)
        ae = self.resolve_person(str(ape.get("ae") or ""), ctx)
        if not ae:
            ae = str((ctx.get("user") or {}).get("email") or "")
        if ae and ae not in cc:
            cc.append(ae)
        customer = str(project.get("customer") or "")
        so = project.get("so")
        if isinstance(so, (list, tuple)):
            so_text = ", ".join(str(item) for item in so if str(item or "").strip())
        else:
            so_text = str(so or "")
        project_no = str(project.get("project_no") or "")
        subject = f"Parts List Entry - {customer} | {so_text} | {project_no}"
        rows: list[str] = []
        for part in self.parts():
            sharepoint = part.get("sharepoint") or {}
            existing = part.get("existing") or {}
            url = str(sharepoint.get("view_url") or existing.get("view_url") or "")
            status = str(part.get("status") or "")
            if status not in ("submitted", "updated") and not existing:
                continue
            title = self.part_title(part)
            number = str(
                ((part.get("fields") or {}).get("Part_x0020_Number") or {}).get("value") or ""
            )
            if not number:
                number = str(((part.get("origin") or {}).get("cpr") or {}).get("sk_pn") or "")
            label = (
                f'<a href="{html.escape(url)}">{html.escape(title)}</a>'
                if url
                else html.escape(title)
            )
            rows.append(
                f"<tr><td>{html.escape(title)}</td>"
                f"<td>{html.escape(number)}</td><td>{label}</td></tr>"
            )
        table = (
            "<table><tr><th>Title</th><th>Part Number</th><th>Entry</th></tr>"
            + "".join(rows)
            + "</table>"
        )
        html_body = (
            f"<p>The Parts List entries for {html.escape(project_no or customer)} "
            "are complete.</p>"
            + table
            + "<p>Thanks,</p><p>&nbsp;</p>"
        )
        return {"to": to, "cc": cc, "subject": subject, "html_body": html_body}

    def open_closeout_email(self) -> str:
        fields = self.closeout_email_fields()
        result = outlook.open_draft(
            fields["to"], fields["cc"], fields["subject"], fields["html_body"]
        )
        if self.parts_doc is not None:
            self.parts_doc["closeout_email_opened_at"] = _now_iso()
            self._save_parts()
        return result

    # -- sharepoint folder ------------------------------------------------
    @staticmethod
    def _folder_from_link(text: str) -> str:
        parts = urlparse(str(text or "").strip())
        if "Forms/AllItems.aspx" in parts.path:
            values = parse_qs(parts.query).get("id") or []
            return unquote(values[0]).rstrip("/") if values else ""
        path = unquote(parts.path or "")
        if "/Project Database/" in path or "/Project%20Database/" in path:
            return path.rstrip("/")
        return ""

    def default_sharepoint_folder(self) -> str:
        links = (self.project or {}).get("links") or {}
        candidates = [links.get("sharepoint"), links.get("Project page")]
        candidates.extend(
            value
            for value in links.values()
            if isinstance(value, str) and "Project%20Database" in value
        )
        for value in candidates:
            path = self._folder_from_link(str(value or ""))
            if not path:
                continue
            if path.endswith(APPLICATIONS_FOLDER):
                return path
            return f"{path}/{APPLICATIONS_FOLDER}"
        return ""

    @staticmethod
    def parse_folder_input(text: str) -> str:
        raw = str(text or "").strip()
        if not raw:
            raise ValueError("A SharePoint folder path is required")
        if raw.lower().startswith(("http://", "https://")):
            parts = urlparse(raw)
            if "Forms/AllItems.aspx" in parts.path:
                values = parse_qs(parts.query).get("id") or []
                if not values:
                    raise ValueError("The link has no folder id")
                path = unquote(values[0])
            else:
                path = unquote(parts.path or "")
        elif raw.startswith("/"):
            path = raw
        else:
            raise ValueError(
                "Enter a server-relative path (/sites/...) or a SharePoint folder link"
            )
        path = path.rstrip("/")
        if not path.startswith("/"):
            raise ValueError(
                "Enter a server-relative path (/sites/...) or a SharePoint folder link"
            )
        return path

    def _folder_state(self) -> dict:
        if self.parts_doc is None:
            self.parts_doc = {"parts": []}
        state = self.parts_doc.get(SHAREPOINT_FOLDER_KEY)
        if not isinstance(state, dict):
            state = {}
            self.parts_doc[SHAREPOINT_FOLDER_KEY] = state
        state["base"] = str(state.get("base") or "")
        subfolders = state.get("subfolders")
        state["subfolders"] = [str(item) for item in subfolders] if isinstance(subfolders, list) else []
        created = state.get("created")
        state["created"] = [str(item) for item in created] if isinstance(created, list) else []
        return state

    def sharepoint_folder(self) -> str:
        stored = str((self._folder_state().get("base") or "")).strip()
        return stored or self.default_sharepoint_folder()

    def set_sharepoint_folder(self, text: str) -> str:
        path = self.parse_folder_input(text)
        self._folder_state()["base"] = path
        self._save_parts()
        return path

    def add_subfolder(self, name: str) -> str:
        text = " ".join(str(name or "").split())
        if not text:
            raise ValueError("A subfolder name is required")
        if any(char in text for char in INVALID_FOLDER_CHARS):
            raise ValueError('A folder name cannot contain " * : < > ? / \\ | # %')
        state = self._folder_state()
        if text not in state["subfolders"]:
            state["subfolders"].append(text)
            self._save_parts()
        return text

    def folder_choices(self) -> list[str]:
        base = self.sharepoint_folder()
        if not base:
            return []
        return [base] + [f"{base}/{sub}" for sub in self._folder_state()["subfolders"]]

    def created_folders(self) -> list[str]:
        return list(self._folder_state()["created"])

    def create_folder(self, path: str) -> str:
        target = self.parse_folder_input(path)
        if not (self.dry_run and not self.connected):
            self._client()
            call_with_reauth(
                self.settings,
                self.client_holder,
                lambda current: current.ensure_folder(target),
            )
        state = self._folder_state()
        if target not in state["created"]:
            state["created"].append(target)
            self._save_parts()
        return target

    def browse_folders(self, path: str) -> list[str]:
        target = self.parse_folder_input(path)
        self._client()
        return call_with_reauth(
            self.settings,
            self.client_holder,
            lambda current: current.list_folders(target),
        )

    # -- files ------------------------------------------------------------
    def _walk_files(self):
        root = Path(self.project_folder)
        count = 0
        for dirpath, dirnames, filenames in os.walk(root):
            current = Path(dirpath)
            depth = len(current.relative_to(root).parts)
            dirnames[:] = [name for name in dirnames if name not in SKIP_DIRS]
            if depth >= MAX_DEPTH:
                dirnames[:] = []
            for name in filenames:
                if Path(name).suffix.lower() not in FILE_EXTENSIONS:
                    continue
                count += 1
                if count > MAX_FILES:
                    return
                yield current / name

    @staticmethod
    def _file_key(path) -> str:
        text = str(path or "").strip()
        if not text:
            return ""
        if text.lower().startswith(("http://", "https://")):
            return text.lower()
        return os.path.normcase(os.path.normpath(text))

    @staticmethod
    def guess_file_field(path: str) -> str:
        suffix = Path(str(path or "")).suffix.lower()
        stem = Path(str(path or "")).stem.lower()
        if suffix in PACKAGE_EXTENSIONS:
            return FILE_FIELDS[0]
        if suffix in LABWARE_EXTENSIONS:
            return FILE_FIELDS[1]
        if suffix in PICTURE_EXTENSIONS:
            return "Picture"
        if suffix in INSTALL_EXTENSIONS and any(word in stem for word in INSTALL_KEYWORDS):
            return "InstallInstructions"
        if suffix in TEST_PLAN_EXTENSIONS and any(word in stem for word in TEST_PLAN_KEYWORDS):
            return "Test_x0020_Plan"
        return ""

    def file_field_title(self, internal_name: str) -> str:
        for field in self.fields:
            if field.internal_name == internal_name:
                return field.title
        return FILE_FIELD_TITLES.get(str(internal_name or ""), "")

    def file_field_titles(self) -> list[tuple[str, str]]:
        return [(name, self.file_field_title(name)) for name in FILE_FIELDS]

    def _normalize_file(self, entry: dict) -> dict:
        if not isinstance(entry, dict):
            entry = {}
        mode = str(entry.get("mode") or "")
        path = str(entry.get("path") or "")
        url = str(entry.get("url") or "")
        if mode == "link" and not url:
            url, path = path, ""
        entry["path"] = path
        entry["url"] = url
        folder = str(entry.get("folder") or "")
        if not folder and path:
            folder = self.sharepoint_folder()
        entry["folder"] = folder
        entry["field"] = str(entry.get("field") or "") or self.guess_file_field(path or url)
        entry["selected"] = bool(entry.get("selected", True))
        entry["uploaded_url"] = str(entry.get("uploaded_url") or "")
        entry["note"] = str(entry.get("note") or "")
        entry.pop("mode", None)
        return entry

    def part_files(self, part: dict) -> list[dict]:
        files = part.get("files")
        if not isinstance(files, list):
            files = []
        files[:] = [self._normalize_file(entry) for entry in files]
        part["files"] = files
        return files

    @staticmethod
    def _file_name(entry: dict) -> str:
        text = str(entry.get("path") or entry.get("url") or "")
        if text.lower().startswith(("http://", "https://")):
            return unquote(urlparse(text).path).rsplit("/", 1)[-1] or text
        return Path(text).name or text

    def _absolute_url(self, server_relative: str) -> str:
        client = self.client_holder.get("client")
        site_url = str(getattr(client, "site_url", "") or self.settings.site_url)
        return absolute_url(site_url, server_relative)

    @staticmethod
    def _common_folder(folders: list[str]) -> str:
        cleaned = [str(folder or "").strip("/") for folder in folders if str(folder or "").strip("/")]
        if not cleaned:
            return ""
        shared: list[str] = []
        for parts in zip(*(folder.split("/") for folder in cleaned)):
            if len(set(parts)) != 1:
                break
            shared.append(parts[0])
        return "/" + "/".join(shared) if shared else ""

    def _file_field_values(self, part: dict, urls: dict[int, str]) -> dict[str, Any]:
        grouped: dict[str, list[dict]] = {}
        for index, entry in enumerate(self.part_files(part)):
            if not entry.get("selected"):
                continue
            field = str(entry.get("field") or "")
            if field not in FILE_FIELDS:
                continue
            url = str(
                urls.get(index) or entry.get("uploaded_url") or entry.get("url") or ""
            )
            if not url:
                continue
            grouped.setdefault(field, []).append(
                {
                    "url": url,
                    "name": self._file_name(entry),
                    "folder": str(entry.get("folder") or ""),
                }
            )
        values: dict[str, Any] = {}
        for field, entries in grouped.items():
            if field in NOTE_FILE_FIELDS:
                values[field] = "\n".join(entry["url"] for entry in entries)
                continue
            if len(entries) == 1:
                values[field] = {"url": entries[0]["url"], "description": entries[0]["name"]}
                continue
            folder = self._common_folder([entry["folder"] for entry in entries])
            values[field] = {
                "url": self._absolute_url(folder),
                "description": f"{len(entries)} files",
            }
        return values

    def _planned_file_values(self, part: dict) -> dict:
        urls: dict[int, str] = {}
        for index, entry in enumerate(self.part_files(part)):
            if not entry.get("selected"):
                continue
            path = str(entry.get("path") or "")
            if not path:
                continue
            folder = str(entry.get("folder") or "").rstrip("/")
            urls[index] = self._absolute_url(f"{folder}/{self._file_name(entry)}")
        return self._file_field_values(part, urls)

    def _selected_file_names(self, part: dict) -> list[str]:
        return [
            self._file_name(entry)
            for entry in self.part_files(part)
            if entry.get("selected") and (entry.get("path") or entry.get("url"))
        ]

    def _upload_files(self, part: dict) -> tuple[dict[int, str], str]:
        urls: dict[int, str] = {}
        for index, entry in enumerate(self.part_files(part)):
            if not entry.get("selected"):
                continue
            path = str(entry.get("path") or "")
            if not path:
                continue
            folder = str(entry.get("folder") or "")
            name = self._file_name(entry)
            if not folder:
                return urls, f"File {name} has no SharePoint folder"
            try:
                if folder not in self._folders_created:
                    call_with_reauth(
                        self.settings,
                        self.client_holder,
                        lambda current, target=folder: current.ensure_folder(target),
                    )
                    self._folders_created[folder] = folder
                info = call_with_reauth(
                    self.settings,
                    self.client_holder,
                    lambda current, target=folder, source=path: current.upload_file(
                        target, source, overwrite=self.overwrite_files
                    ),
                )
            except FileExistsOnServer:
                return urls, (
                    f"{name} already exists in {folder}. "
                    "Tick 'Overwrite existing files' to replace it."
                )
            except Exception as ex:
                return urls, f"Upload {name} failed: {ex}"
            entry["uploaded_url"] = str((info or {}).get("url") or "")
            urls[index] = entry["uploaded_url"]
        return urls, ""

    def suggest_files(self, part: dict) -> list[Path]:
        if self.project_folder is None:
            return []
        origin = (part.get("origin") or {}).get("cpr") or {}
        sk_pn = normalize_pn(origin.get("sk_pn"))
        sharepoint_id = normalize_pn(origin.get("sharepoint_id"))
        tokens = [token for token in slug(origin.get("part_name")).split("-") if len(token) >= 3]
        files = self.part_files(part)
        known = {self._file_key(entry.get("path")) for entry in files if entry.get("path")}
        folder = self.sharepoint_folder()
        added: list[Path] = []
        for path in self._walk_files():
            stem = normalize_pn(path.stem)
            hit = bool(sk_pn and sk_pn in stem) or bool(sharepoint_id and sharepoint_id in stem)
            if not hit and len(tokens) >= 2:
                stem_slug = slug(path.stem)
                hit = all(token in stem_slug for token in tokens)
            field = self.guess_file_field(str(path))
            if not hit and field:
                hit = self._closeout_file_hit(path, field)
            key = self._file_key(str(path))
            if not hit or key in known:
                continue
            files.append(
                {
                    "path": str(path),
                    "url": "",
                    "folder": folder,
                    "field": field,
                    "selected": False,
                    "uploaded_url": "",
                    "note": "",
                    "suggested": True,
                }
            )
            known.add(key)
            added.append(path)
        if added:
            self._save_parts()
        return added

    @staticmethod
    def _closeout_file_hit(path: Path, field: str) -> bool:
        if field == "Picture":
            folders = [part.lower() for part in path.parts[:-1]]
            return any(marker in folder for folder in folders for marker in PHOTO_FOLDER_MARKERS)
        return field in ("InstallInstructions", "Test_x0020_Plan")

    def add_files(self, part_key: str, paths) -> None:
        part = self.part(part_key)
        if part is None:
            return
        files = self.part_files(part)
        known = {self._file_key(entry.get("path")) for entry in files if entry.get("path")}
        folder = self.sharepoint_folder()
        for path in paths:
            text = str(path)
            key = self._file_key(text)
            if not key or key in known:
                continue
            files.append(
                {
                    "path": text,
                    "url": "",
                    "folder": folder,
                    "field": self.guess_file_field(text),
                    "selected": True,
                    "uploaded_url": "",
                    "note": "",
                }
            )
            known.add(key)
        self._save_parts()

    def add_link(self, part_key: str, url: str, field: str, description: str = "") -> str:
        part = self.part(part_key)
        if part is None:
            return "No part selected"
        text = str(url or "").strip()
        if not text.lower().startswith(("http://", "https://")):
            return "A link must start with http:// or https://"
        name = str(field or "")
        if name not in FILE_FIELDS:
            return "Choose a file or link field for the link"
        self.part_files(part).append(
            {
                "path": "",
                "url": text,
                "folder": "",
                "field": name,
                "selected": True,
                "uploaded_url": "",
                "note": str(description or ""),
            }
        )
        self._save_parts()
        return ""

    def remove_files(self, part_key: str, indexes) -> None:
        part = self.part(part_key)
        if part is None:
            return
        files = self.part_files(part)
        for index in sorted({int(item) for item in indexes}, reverse=True):
            if 0 <= index < len(files):
                del files[index]
        self._save_parts()

    def set_file_selected(self, part_key: str, index: int, selected: bool) -> None:
        part = self.part(part_key)
        if part is None:
            return
        files = self.part_files(part)
        if 0 <= index < len(files):
            files[index]["selected"] = bool(selected)
            self._save_parts()

    def set_file_folder(self, part_key: str, index: int, folder: str) -> None:
        part = self.part(part_key)
        if part is None:
            return
        files = self.part_files(part)
        if 0 <= index < len(files):
            files[index]["folder"] = str(folder or "")
            self._save_parts()

    def set_file_field(self, part_key: str, index: int, field: str) -> None:
        part = self.part(part_key)
        if part is None:
            return
        name = str(field or "")
        if name and name not in FILE_FIELDS:
            raise ValueError(f"Unknown file field: {name}")
        files = self.part_files(part)
        if 0 <= index < len(files):
            files[index]["field"] = name
            self._save_parts()

    # -- duplicates -------------------------------------------------------
    def duplicates(self, part: dict) -> list[dict]:
        client = self.client_holder.get("client")
        if client is None:
            return []
        ctx = build_context(self.project, part, {})
        prefilled = self.field_map.prefill(self.fields, ctx)
        target = None
        for name, entry in prefilled.items():
            if entry.get("source") not in DUPLICATE_SOURCES:
                continue
            if is_empty(entry.get("value")):
                continue
            field = next((item for item in self.fields if item.internal_name == name), None)
            if field is not None:
                target = (field, entry["value"])
                break
        if target is None:
            return []
        field, value = target
        escaped = str(value).replace("'", "''")
        filter_expr = f"{field.entity_name} eq '{escaped}'"
        try:
            items = client.find_items(filter_expr, select=("Id", "Title"))
            results = []
            for item in items or []:
                item_id = int(item.get("Id") or 0)
                urls = client.item_urls(item_id)
                results.append(
                    {
                        "id": item_id,
                        "title": item.get("Title", ""),
                        "view_url": urls.get("view_url"),
                        "edit_url": urls.get("edit_url"),
                    }
                )
            return results
        except Exception as ex:
            self.duplicate_warnings[part.get("part_key", "")] = f"Duplicate check failed: {ex}"
            return []

    # -- submit -----------------------------------------------------------
    def _submit_update(self, part: dict, title: str) -> dict:
        key = str(part.get("part_key") or "")
        existing = part.get("existing") or {}
        item_id = int(existing.get("item_id") or 0)
        add_qty = _positive_int(part.get("add_qty")) or 1
        before = existing.get("quantity")
        after = _add_quantity(before, add_qty)
        summary = (
            f"Qty {_fmt_quantity(before)} \u2192 {_fmt_quantity(after)}, "
            f"Release Status {existing.get('release_status') or '(blank)'} \u2192 {REPEAT_CUSTOM}"
        )
        if self.dry_run:
            return {
                "part_key": key,
                "title": title,
                "ok": True,
                "action": "updated",
                "view_url": existing.get("view_url"),
                "edit_url": existing.get("edit_url"),
                "error": "",
                "payload": None,
                "summary": f"Would update: {summary}",
            }
        try:
            self._client()

            def apply(current):
                item = current.get_item(item_id, ("Id", "Quantity", "ReleaseStatus"))
                etag = str((item.get("__metadata") or {}).get("etag") or "*")
                quantity = item.get("Quantity")
                new_qty = _add_quantity(quantity, add_qty)
                current.update_item(
                    item_id,
                    {"Quantity": new_qty, "ReleaseStatus": REPEAT_CUSTOM},
                    etag,
                )
                return quantity, new_qty, str(item.get("ReleaseStatus") or "")

            try:
                quantity_before, quantity_after, status_before = call_with_reauth(
                    self.settings, self.client_holder, apply
                )
            except PreconditionFailed:
                quantity_before, quantity_after, status_before = call_with_reauth(
                    self.settings, self.client_holder, apply
                )
            urls = call_with_reauth(
                self.settings,
                self.client_holder,
                lambda current: current.item_urls(item_id),
            )
            part["sharepoint"] = {
                "item_id": item_id,
                "view_url": urls.get("view_url"),
                "edit_url": urls.get("edit_url"),
                "updated_at": _now_iso(),
                "quantity_before": quantity_before,
                "quantity_added": add_qty,
                "quantity_after": quantity_after,
                "release_status_before": status_before,
            }
            part["status"] = "updated"
            part.pop("last_error", None)
            self._save_parts()
            return {
                "part_key": key,
                "title": title,
                "ok": True,
                "action": "updated",
                "view_url": urls.get("view_url"),
                "edit_url": urls.get("edit_url"),
                "error": "",
                "payload": None,
                "summary": (
                    f"Update: Qty {_fmt_quantity(quantity_before)} \u2192 "
                    f"{_fmt_quantity(quantity_after)}, Release Status "
                    f"{status_before or '(blank)'} \u2192 {REPEAT_CUSTOM}"
                ),
            }
        except Exception as ex:
            part["last_error"] = str(ex)
            self._save_parts()
            return {
                "part_key": key,
                "title": title,
                "ok": False,
                "action": "updated",
                "view_url": existing.get("view_url"),
                "edit_url": existing.get("edit_url"),
                "error": str(ex),
                "payload": None,
                "summary": f"Update: {summary}",
            }

    def submit(self, part_keys, progress_cb: Callable | None = None) -> list[dict]:
        keys = list(part_keys)
        total = len(keys)
        results: list[dict] = []
        self._folders_created = {}
        for index, key in enumerate(keys, 1):
            part = self.part(key)
            if part is None:
                continue
            if progress_cb is not None:
                progress_cb(index, total, key)
            title = self.part_title(part)
            files = self._selected_file_names(part)
            if part.get("status") in ("submitted", "updated"):
                sharepoint = part.get("sharepoint") or {}
                results.append(
                    {
                        "part_key": key,
                        "title": title,
                        "ok": True,
                        "action": part.get("status"),
                        "view_url": sharepoint.get("view_url"),
                        "edit_url": sharepoint.get("edit_url"),
                        "error": "",
                        "payload": None,
                        "files": files,
                    }
                )
                continue
            if part.get("existing"):
                results.append(self._submit_update(part, title))
                continue
            values = self.field_values(part)
            if self.dry_run:
                values = {**values, **self._planned_file_values(part)}
                try:
                    payload = build_payload(self.fields, values, resolve_user=lambda value: 0)
                except ValueError as ex:
                    results.append(
                        {
                            "part_key": key,
                            "title": title,
                            "ok": False,
                            "view_url": None,
                            "edit_url": None,
                            "error": str(ex),
                            "payload": None,
                            "files": files,
                        }
                    )
                    continue
                results.append(
                    {
                        "part_key": key,
                        "title": title,
                        "ok": True,
                        "view_url": None,
                        "edit_url": None,
                        "error": "",
                        "payload": payload,
                        "files": files,
                    }
                )
                continue
            try:
                client = self._client()
                uploaded, upload_error = self._upload_files(part)
                if upload_error:
                    part["status"] = "draft"
                    part["last_error"] = upload_error
                    self._save_parts()
                    results.append(
                        {
                            "part_key": key,
                            "title": title,
                            "ok": False,
                            "view_url": None,
                            "edit_url": None,
                            "error": upload_error,
                            "payload": None,
                            "files": files,
                        }
                    )
                    continue
                values = {**values, **self._file_field_values(part, uploaded)}
                payload = build_payload(
                    self.fields, values, resolve_user=lambda value: client.ensure_user(value)
                )
                item = call_with_reauth(
                    self.settings,
                    self.client_holder,
                    lambda current: current.create_item(payload),
                )
                item_id = int((item or {}).get("Id") or 0)
                urls = call_with_reauth(
                    self.settings,
                    self.client_holder,
                    lambda current: current.item_urls(item_id),
                )
                part["sharepoint"] = {
                    "item_id": item_id,
                    "view_url": urls.get("view_url"),
                    "edit_url": urls.get("edit_url"),
                    "submitted_at": _now_iso(),
                    "submitted_by": _current_user_name(),
                }
                part["status"] = "submitted"
                part["flags"] = [
                    flag
                    for flag in part.get("flags") or []
                    if flag != "changed_after_submission"
                ]
                part.pop("last_error", None)
                self._save_parts()
                results.append(
                    {
                        "part_key": key,
                        "title": title,
                        "ok": True,
                        "view_url": urls.get("view_url"),
                        "edit_url": urls.get("edit_url"),
                        "error": "",
                        "payload": None,
                        "files": files,
                    }
                )
            except Exception as ex:
                part["status"] = "draft"
                part["last_error"] = str(ex)
                self._save_parts()
                results.append(
                    {
                        "part_key": key,
                        "title": title,
                        "ok": False,
                        "view_url": None,
                        "edit_url": None,
                        "error": str(ex),
                        "payload": None,
                    }
                )
        return results

    # -- parts request ----------------------------------------------------
    def _request_state(self) -> dict:
        if not isinstance(self.request, dict):
            self.request = {}
        state = self.request
        state["schema_version"] = parts_request.SCHEMA_VERSION
        if not isinstance(state.get("rows"), list):
            state["rows"] = []
        if not isinstance(state.get("header"), dict):
            state["header"] = {}
        if not isinstance(state.get("extra_so_files"), list):
            state["extra_so_files"] = []
        state["revision"] = int(state.get("revision") or 0)
        return state

    def _save_request(self) -> None:
        if self.project_folder is None:
            return
        state = self._request_state()
        if state.get("uploaded_at"):
            state["revision"] = int(state.get("revision") or 0) + 1
        self.request = parts_request.save_request(self.project_folder, state)

    def _extra_so_lines(self, state: dict) -> list[dict]:
        lines: list[dict] = []
        for entry in state.get("extra_so_files") or []:
            path = Path(str(entry))
            if not path.is_file():
                continue
            try:
                lines.extend(parts_request.read_so_lines(path))
            except Exception:
                continue
        return lines

    def request_rows(self) -> list[dict]:
        if self.project_folder is None:
            return []
        state = self._request_state()
        rows = parts_request.candidate_rows(
            self.so_cpr or {}, self.project, self._extra_so_lines(state), self.note_parts
        )
        rows, removed = parts_request.merge_saved(rows, state)
        state["rows"] = rows
        state["removed_rows"] = removed
        return rows

    def set_request_row(self, key: str, **changes) -> None:
        rows = self.request_rows()
        for row in rows:
            if row.get("key") != key:
                continue
            for name in parts_request.ROW_CHOICES:
                if name in changes:
                    row[name] = changes[name]
            break
        self._request_state()["rows"] = rows
        self._save_request()

    def add_so_file(self, path: str | os.PathLike[str]) -> list[dict]:
        target = Path(path)
        if not parts_request.read_so_lines(target):
            raise ValueError(f"No sales order lines found in {target.name}")
        state = self._request_state()
        files = [str(item) for item in state.get("extra_so_files") or []]
        if str(target) not in files:
            files.append(str(target))
        state["extra_so_files"] = files
        self._save_request()
        return self.request_rows()

    def _project_sos(self) -> list[str]:
        values = (self.project or {}).get("so")
        if isinstance(values, str):
            values = [values]
        sos: list[str] = []
        for value in values or []:
            text = " ".join(str(value or "").split())
            if not text:
                continue
            number = parts_request.so_number(text) or text
            if number not in sos:
                sos.append(number)
        for entry in self._request_state().get("extra_so_files") or []:
            number = parts_request.so_number(Path(str(entry)).name)
            if number and number not in sos:
                sos.append(number)
        return sos

    def request_header(self) -> dict:
        header = self._request_state()["header"]
        sos = header.get("so")
        if isinstance(sos, str):
            sos = [item.strip() for item in sos.split(",") if item.strip()]
        if not isinstance(sos, list) or not sos:
            sos = self._project_sos()
        header["so"] = [str(item) for item in sos]
        header["customer"] = str(
            header.get("customer") or (self.project or {}).get("customer") or ""
        )
        dates = (self.project or {}).get("dates") or {}
        header["wo_firm_date"] = str(
            header.get("wo_firm_date") or dates.get("work_order_firm") or ""
        )
        return header

    def request_test_date(self) -> str:
        return parts_request.test_date(self.project or {})

    def set_request_header(self, **changes) -> dict:
        header = self.request_header()
        if "so" in changes:
            value = changes["so"]
            if isinstance(value, str):
                value = [item.strip() for item in value.split(",") if item.strip()]
            header["so"] = [str(item) for item in value or []]
        for name in ("customer", "wo_firm_date"):
            if name in changes:
                header[name] = str(changes[name] or "")
        self._save_request()
        return header

    def save_request_workbook(self, overwrite: bool = False) -> Path:
        if self.project_folder is None:
            raise ContextError("Choose a project folder before saving the request")
        header = self.request_header()
        rows = self.request_rows()
        template = Path(self.settings.parts_request_template or parts_request.TEMPLATE_PATH)
        dest = Path(self.project_folder) / parts_request.output_name(header.get("so") or [])
        parts_request.write_workbook(template, dest, rows, header, overwrite)
        self._request_state()["local_path"] = str(dest)
        self._save_request()
        return dest

    def _list_folders(self, path: str) -> list[str]:
        if self.dry_run and not self.connected:
            return []
        self._client()
        return call_with_reauth(
            self.settings,
            self.client_holder,
            lambda current: current.list_folders(path),
        )

    def hardware_folder(self) -> str:
        state = self._request_state()
        cached = str(state.get("sharepoint_folder") or "").strip()
        if cached:
            return cached
        links = (self.project or {}).get("links") or {}
        base = self._folder_from_link(str(links.get("sharepoint") or ""))
        if not base:
            return ""
        try:
            names = self._list_folders(base)
        except Exception:
            return ""
        for name in names or []:
            if HARDWARE_FOLDER_MARKER in str(name).lower():
                path = f"{base.rstrip('/')}/{name}"
                state["sharepoint_folder"] = path
                return path
        return ""

    def upload_request(self, folder: str, overwrite: bool = False) -> str:
        state = self._request_state()
        local = Path(str(state.get("local_path") or ""))
        if not local.is_file():
            raise ContextError("Save the parts request workbook before uploading it")
        target = self.parse_folder_input(folder)
        if self.dry_run and not self.connected:
            url = self._absolute_url(f"{target.rstrip('/')}/{local.name}")
        else:
            self._client()
            call_with_reauth(
                self.settings,
                self.client_holder,
                lambda current: current.ensure_folder(target),
            )
            info = call_with_reauth(
                self.settings,
                self.client_holder,
                lambda current: current.upload_file(target, local, overwrite=overwrite),
            )
            url = str((info or {}).get("url") or "")
        state["sharepoint_folder"] = target
        state["sharepoint_url"] = url
        state["uploaded_at"] = _now_iso()
        self._save_request()
        return url

    def request_recipients(self) -> dict:
        ape = (self.project or {}).get("ape_sheet") or {}
        ctx = {"project": dict(self.project or {}), "user": self._user_context()}
        recipients: dict[str, str] = {}
        for name in ("pm", "me", "ae"):
            recipients[name] = self.resolve_person(str(ape.get(name) or ""), ctx)
        recipients["pc"] = parts_request.load_coordinator()
        return recipients

    def email_draft_fields(self, to=None, cc=None) -> dict:
        fields = parts_request.email_fields(
            self.project,
            self._request_state(),
            self.request_recipients(),
            email_recipients(parts_request.EMAIL_TEMPLATE),
        )
        if to is not None:
            fields["to"] = parts_request.dedupe_emails(to)
        if cc is not None:
            fields["cc"] = parts_request.dedupe_emails(cc)
        return fields

    def open_request_email(self, to=None, cc=None) -> str:
        fields = self.email_draft_fields(to=to, cc=cc)
        result = outlook.open_draft(
            fields["to"], fields["cc"], fields["subject"], fields["html_body"]
        )
        self._request_state()["emailed_at"] = _now_iso()
        self._save_request()
        return result

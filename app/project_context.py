"""Shared per-project context store for ProjectHub, WireDiagramBuilder and PartsListHelper.

Standard library only and self-contained: this file is copied verbatim into the other
repositories, so it must never import from the project it lives in.
"""
from __future__ import annotations

import ctypes
import getpass
import hashlib
import json
import os
import re
import shutil
from datetime import datetime
from pathlib import Path
from typing import Any

SCHEMA_VERSION = 1
DATA_DIRNAME = ".projectdata"
PROJECT_FILE = "project.json"
SO_CPR_FILE = "so_cpr.json"
PARTS_FILE = "parts_list.json"
HISTORY_DIRNAME = "so_cpr_history"
SOURCES_DIRNAME = "sources"

FILE_ATTRIBUTE_HIDDEN = 0x2
PROJECT_FOLDER_RE = re.compile(r"\b(SO|QTE)[-_ ]?\d{5,}", re.IGNORECASE)
FRONTMATTER_KEYS = ("so", "project_no", "customer")
CHUNK_SIZE = 1024 * 1024


class ContextError(Exception):
    """Raised when the project context store cannot be read or written."""


def _now_iso() -> str:
    return datetime.now().astimezone().replace(microsecond=0).isoformat()


def _timestamp_iso(value: float) -> str:
    return datetime.fromtimestamp(value).astimezone().replace(microsecond=0).isoformat()


def _sanitize(name: str) -> str:
    cleaned = re.sub(r"[^A-Za-z0-9._-]+", "_", str(name or "").strip())
    return cleaned.strip("._") or "project"


def _fallback_root() -> Path:
    base = os.environ.get("APPDATA") or str(Path.home())
    return Path(base) / "PartsListHelper" / "context"


def _fallback_dir(project_folder: Path) -> Path:
    return _fallback_root() / _sanitize(Path(project_folder).name)


def is_fallback(path: str | os.PathLike[str]) -> bool:
    """True when the given data directory lives in the %APPDATA% fallback store."""
    candidate = Path(path)
    try:
        candidate = candidate.resolve()
    except OSError:
        pass
    try:
        candidate.relative_to(_fallback_root())
    except ValueError:
        return False
    return True


def _hide(path: Path) -> None:
    if os.name != "nt":
        return
    try:
        ctypes.windll.kernel32.SetFileAttributesW(str(path), FILE_ATTRIBUTE_HIDDEN)
    except Exception:
        pass


def _assert_writable(path: Path) -> None:
    probe = path / ".write_test"
    probe.write_text("", encoding="utf-8")
    probe.unlink()


def resolve_data_dir(project_folder: str | os.PathLike[str], create: bool = False) -> tuple[Path, bool]:
    """Return ``(<folder>/.projectdata, used_fallback)`` for a project folder."""
    folder = Path(project_folder)
    target = folder / DATA_DIRNAME
    if not create:
        if target.is_dir():
            return target, False
        fallback = _fallback_dir(folder)
        if fallback.is_dir():
            return fallback, True
        return target, False
    try:
        target.mkdir(parents=True, exist_ok=True)
        _hide(target)
        _assert_writable(target)
        return target, False
    except OSError:
        fallback = _fallback_dir(folder)
        fallback.mkdir(parents=True, exist_ok=True)
        return fallback, True


def data_dir(project_folder: str | os.PathLike[str], create: bool = False) -> Path:
    return resolve_data_dir(project_folder, create=create)[0]


def atomic_write_json(path: str | os.PathLike[str], data: Any) -> None:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    tmp = target.with_suffix(target.suffix + ".tmp")
    with tmp.open("w", encoding="utf-8", newline="\n") as handle:
        json.dump(data, handle, indent=2, ensure_ascii=False, default=str)
    os.replace(tmp, target)


def read_json(path: str | os.PathLike[str]) -> dict | None:
    target = Path(path)
    if not target.is_file():
        return None
    try:
        with target.open("r", encoding="utf-8") as handle:
            data = json.load(handle)
    except (OSError, json.JSONDecodeError) as ex:
        raise ContextError(f"Cannot read JSON from {target}: {ex}") from ex
    if not isinstance(data, dict):
        raise ContextError(f"Expected a JSON object in {target}")
    return data


def stamp(data: dict, written_by: str, app_version: str = "") -> dict:
    try:
        user = getpass.getuser()
    except Exception:
        user = ""
    data["schema_version"] = SCHEMA_VERSION
    data["written_by"] = written_by
    data["written_at"] = _now_iso()
    data["written_user"] = user
    data["app_version"] = app_version
    return data


def sha256_file(path: str | os.PathLike[str]) -> str:
    digest = hashlib.sha256()
    with Path(path).open("rb") as handle:
        for chunk in iter(lambda: handle.read(CHUNK_SIZE), b""):
            digest.update(chunk)
    return digest.hexdigest()


def snapshot_source(project_folder: str | os.PathLike[str], src_path: str | os.PathLike[str]) -> dict:
    source = Path(src_path).resolve()
    digest = sha256_file(source)
    name = f"{digest[:12]}_{source.name}"
    target_dir = data_dir(project_folder, create=True) / SOURCES_DIRNAME
    target = target_dir / name
    if not target.is_file():
        target_dir.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, target)
    stat = source.stat()
    return {
        "original_path": str(source),
        "snapshot": f"{SOURCES_DIRNAME}/{name}",
        "sha256": digest,
        "mtime": _timestamp_iso(stat.st_mtime),
        "size": int(stat.st_size),
    }


def source_status(entry: dict) -> str:
    original = str((entry or {}).get("original_path") or "")
    if not original or not Path(original).is_file():
        return "missing"
    return "current" if sha256_file(original) == entry.get("sha256") else "changed"


def _run_id(data: dict) -> str:
    sources = data.get("sources") or {}
    digests = [str((sources.get(name) or {}).get("sha256", "")) for name in sorted(sources)]
    payload = json.dumps(
        {"sources": digests, "run_at": data.get("run_at", "")},
        sort_keys=True,
        separators=(",", ":"),
        ensure_ascii=False,
    )
    return hashlib.sha256(payload.encode("utf-8")).hexdigest()


def load_project(folder: str | os.PathLike[str]) -> dict | None:
    return read_json(data_dir(folder) / PROJECT_FILE)


def save_project(folder: str | os.PathLike[str], data: dict, written_by: str, app_version: str = "") -> dict:
    stamp(data, written_by, app_version)
    atomic_write_json(data_dir(folder, create=True) / PROJECT_FILE, data)
    return data


def load_so_cpr(folder: str | os.PathLike[str]) -> dict | None:
    return read_json(data_dir(folder) / SO_CPR_FILE)


def save_so_cpr(folder: str | os.PathLike[str], data: dict, written_by: str, app_version: str = "") -> dict:
    target = data_dir(folder, create=True)
    path = target / SO_CPR_FILE
    if path.is_file():
        history = target / HISTORY_DIRNAME
        history.mkdir(parents=True, exist_ok=True)
        stamp_text = datetime.now().strftime("%Y%m%d-%H%M%S")
        destination = history / f"so_cpr_{stamp_text}.json"
        counter = 1
        while destination.exists():
            destination = history / f"so_cpr_{stamp_text}_{counter}.json"
            counter += 1
        os.replace(path, destination)
    if not data.get("run_id"):
        data["run_id"] = _run_id(data)
    stamp(data, written_by, app_version)
    atomic_write_json(path, data)
    return data


def load_parts(folder: str | os.PathLike[str]) -> dict | None:
    return read_json(data_dir(folder) / PARTS_FILE)


def save_parts(folder: str | os.PathLike[str], data: dict, written_by: str, app_version: str = "") -> dict:
    stamp(data, written_by, app_version)
    atomic_write_json(data_dir(folder, create=True) / PARTS_FILE, data)
    return data


def normalize_pn(s: Any) -> str:
    text = " ".join(str(s or "").split()).upper()
    return re.sub(r"\s*-\s*", "-", text)


def slug(s: Any) -> str:
    return re.sub(r"[^a-z0-9]+", "-", str(s or "").lower()).strip("-")


def part_key(sk_pn: str = "", sharepoint_id: str = "", part_name: str = "") -> str:
    sk = normalize_pn(sk_pn)
    if sk:
        return "SK:" + sk
    ape = normalize_pn(sharepoint_id)
    if ape:
        return "APE:" + ape
    name = slug(part_name)
    if name:
        return "NAME:" + name
    return ""


def _unquote(value: str) -> str:
    text = value.strip()
    if len(text) >= 2 and text[0] == text[-1] and text[0] in ("'", '"'):
        return text[1:-1]
    return text


def read_note_frontmatter(note_path: str | os.PathLike[str]) -> dict:
    path = Path(note_path)
    try:
        text = path.read_text(encoding="utf-8", errors="replace")
    except OSError:
        return {}
    lines = text.splitlines()
    if not lines or lines[0].strip() != "---":
        return {}
    result: dict[str, Any] = {}
    current: str | None = None
    for line in lines[1:]:
        stripped = line.strip()
        if stripped in ("---", "..."):
            break
        if not stripped or stripped.startswith("#"):
            continue
        if stripped == "-" or stripped.startswith("- "):
            if current is not None:
                result[current].append(_unquote(stripped[1:].strip()))
            continue
        if ":" not in stripped:
            continue
        key, _, value = stripped.partition(":")
        key = key.strip()
        value = value.strip()
        if not key:
            continue
        if not value:
            result[key] = []
            current = key
            continue
        current = None
        if value.startswith("[") and value.endswith("]"):
            inner = value[1:-1].strip()
            result[key] = [_unquote(item.strip()) for item in inner.split(",") if item.strip()] if inner else []
        else:
            result[key] = _unquote(value)
    return result


def _has_frontmatter_keys(folder: Path) -> bool:
    try:
        notes = sorted(folder.glob("*.md"))
    except OSError:
        return False
    for note in notes:
        data = read_note_frontmatter(note)
        if any(key in data for key in FRONTMATTER_KEYS):
            return True
    return False


def _qualifies(folder: Path) -> bool:
    if PROJECT_FOLDER_RE.search(folder.name):
        return True
    if (folder / DATA_DIRNAME).is_dir():
        return True
    return _has_frontmatter_keys(folder)


def find_project_folder(start_path: str | os.PathLike[str], max_up: int = 6) -> Path | None:
    path = Path(start_path)
    if not path.is_dir():
        path = path.parent
    for _ in range(max_up + 1):
        if _qualifies(path):
            return path
        parent = path.parent
        if parent == path:
            break
        path = parent
    return None


def _prefill_fields(cpr: dict, so_match: dict) -> dict:
    fields: dict[str, dict] = {}
    for name, value in (
        ("part_name", cpr.get("part_name")),
        ("sk_pn", cpr.get("sk_pn")),
        ("sharepoint_id", cpr.get("sharepoint_id")),
        ("quantity", cpr.get("quantity")),
        ("price", cpr.get("price")),
    ):
        if value in (None, ""):
            continue
        fields[name] = {"value": value, "source": "cpr", "locked_by_user": False}
    for name, value in (
        ("so_product_number", so_match.get("so_product_number")),
        ("so_product_name", so_match.get("so_product_name")),
        ("so_qty", so_match.get("so_qty")),
        ("so_unit_price", so_match.get("so_unit_price")),
    ):
        if value in (None, ""):
            continue
        fields[name] = {"value": value, "source": "so", "locked_by_user": False}
    return fields


def _so_match(rows: list, lines_by_number: dict, sk_pn: str, part_name: str) -> dict:
    target = normalize_pn(sk_pn)
    name = " ".join(str(part_name or "").split()).upper()
    match = None
    if target:
        for row in rows:
            if normalize_pn(row.get("cpr_sk_pn", "")) == target:
                match = row
                break
    elif name:
        for row in rows:
            if " ".join(str(row.get("cpr_part_name", "")).split()).upper() == name:
                match = row
                break
    if match is None:
        return {}
    so_match = {
        "so_row": match.get("so_row"),
        "so_product_number": match.get("so_product_number", ""),
        "so_product_name": match.get("so_product_name", ""),
        "so_qty": match.get("so_qty"),
        "so_unit_price": match.get("so_unit_price"),
        "status": match.get("status", ""),
        "note": match.get("note", ""),
    }
    number = normalize_pn(so_match["so_product_number"])
    if number and number in lines_by_number:
        so_match["line"] = lines_by_number[number]
    return so_match


def merge_parts(parts_doc: dict | None, so_cpr: dict) -> dict:
    doc = parts_doc if isinstance(parts_doc, dict) else {}
    existing: dict[str, dict] = {}
    for part in doc.get("parts") or []:
        key = str(part.get("part_key") or "")
        if key:
            existing[key] = part
    rows = ((so_cpr.get("check") or {}).get("rows")) or []
    lines_by_number: dict[str, dict] = {}
    for line in so_cpr.get("so_lines") or []:
        number = normalize_pn(line.get("product_number", ""))
        if number and number not in lines_by_number:
            lines_by_number[number] = line
    parts: list[dict] = []
    seen: set[str] = set()
    for cpr in so_cpr.get("cpr_parts") or []:
        sk_pn = str(cpr.get("sk_pn") or "")
        sharepoint_id = str(cpr.get("sharepoint_id") or "")
        part_name = str(cpr.get("part_name") or "")
        key = part_key(sk_pn, sharepoint_id, part_name)
        if not key or key in seen:
            continue
        seen.add(key)
        origin_cpr = {
            "sk_pn": sk_pn,
            "sharepoint_id": sharepoint_id,
            "part_name": part_name,
            "quantity": cpr.get("quantity"),
            "price": cpr.get("price"),
        }
        so_match = _so_match(rows, lines_by_number, sk_pn, part_name)
        origin = {
            "cpr": origin_cpr,
            "so_match": so_match,
            "check_status": so_match.get("status", ""),
            "check_note": so_match.get("note", ""),
        }
        previous = existing.get(key)
        if previous is None:
            part = {
                "part_key": key,
                "origin": origin,
                "fields": _prefill_fields(origin_cpr, so_match),
                "files": [],
                "status": "new",
                "sharepoint": {},
                "flags": [],
            }
        else:
            part = previous
            status = str(part.get("status") or "new")
            previous_cpr = ((part.get("origin") or {}).get("cpr")) or {}
            flags = [flag for flag in (part.get("flags") or [])
                     if flag not in ("cpr_changed", "changed_after_submission")]
            part["origin"] = origin
            if previous_cpr != origin_cpr:
                flags.append("cpr_changed")
                if status == "submitted":
                    flags.append("changed_after_submission")
            part["flags"] = flags
            if status == "stale":
                part["status"] = "draft" if part.get("fields") else "new"
        parts.append(part)
    for key, part in existing.items():
        if key in seen:
            continue
        part["status"] = "stale"
        parts.append(part)
    return {
        "schema_version": SCHEMA_VERSION,
        "based_on_run_id": so_cpr.get("run_id", ""),
        "parts": parts,
    }

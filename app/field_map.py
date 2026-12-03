"""Map SharePoint columns to values taken from the project context."""
from __future__ import annotations

from dataclasses import dataclass, field as dataclass_field
from pathlib import Path
from typing import Any

import yaml

from .schema import Field

DEFAULT_SOURCE = "default"


def _norm(text: Any) -> str:
    return " ".join(str(text or "").split()).lower()


@dataclass
class FieldMap:
    fields: dict[str, list[str]] = dataclass_field(default_factory=dict)
    defaults: dict[str, str] = dataclass_field(default_factory=dict)
    file_link_fields: list[str] = dataclass_field(default_factory=list)

    def _by_title(self) -> dict[str, list[str]]:
        return {_norm(title): list(sources or []) for title, sources in self.fields.items()}

    def _defaults_by_title(self) -> dict[str, str]:
        return {_norm(title): value for title, value in self.defaults.items()}

    def _sources_for(self, item: Field, by_title: dict[str, list[str]]) -> list[str]:
        for key in (_norm(item.title), _norm(item.internal_name)):
            if key in by_title:
                return by_title[key]
        return []

    def prefill(self, fields: list[Field], ctx: dict) -> dict[str, dict]:
        """Return ``{internal_name: {"value", "source"}}`` for every matched field."""
        by_title = self._by_title()
        defaults = self._defaults_by_title()
        result: dict[str, dict] = {}
        for item in fields:
            for path in self._sources_for(item, by_title):
                value = _fit_choices(item, resolve_path(ctx, path))
                if is_empty(value):
                    continue
                result[item.internal_name] = {"value": value, "source": path}
                break
            else:
                for key in (_norm(item.title), _norm(item.internal_name)):
                    if key in defaults and not is_empty(defaults[key]):
                        result[item.internal_name] = {"value": defaults[key], "source": DEFAULT_SOURCE}
                        break
        return result

    def unmatched_titles(self, fields: list[Field]) -> list[str]:
        """Return the map titles that no field in ``fields`` matched."""
        known: set[str] = set()
        for item in fields:
            known.add(_norm(item.title))
            known.add(_norm(item.internal_name))
        return [title for title in self.fields if _norm(title) not in known]


def _fit_choices(item: Field, value: Any) -> Any:
    kind = (item.type or "").strip()
    if kind not in ("Choice", "MultiChoice") or not item.choices or is_empty(value):
        return value
    allowed = {_norm(choice): choice for choice in item.choices}
    raw = value if isinstance(value, (list, tuple)) else str(value).replace(";", ",").split(",")
    matched = []
    for part in raw:
        key = _norm(part)
        if key in allowed:
            matched.append(allowed[key])
        elif item.fill_in and str(part).strip():
            matched.append(str(part).strip())
    if kind == "Choice":
        return matched[0] if matched else None
    return list(dict.fromkeys(matched))


def load_field_map(path: str | Path) -> FieldMap:
    target = Path(path)
    if not target.is_file():
        return FieldMap()
    with target.open("r", encoding="utf-8") as handle:
        data = yaml.safe_load(handle) or {}
    if not isinstance(data, dict):
        return FieldMap()
    fields: dict[str, list[str]] = {}
    for title, sources in (data.get("fields") or {}).items():
        if isinstance(sources, str):
            fields[str(title)] = [sources]
        elif isinstance(sources, (list, tuple)):
            fields[str(title)] = [str(source) for source in sources]
    defaults = {str(key): str(value) for key, value in (data.get("defaults") or {}).items()}
    links = [str(title) for title in (data.get("file_link_fields") or [])]
    return FieldMap(fields=fields, defaults=defaults, file_link_fields=links)


def is_empty(value: Any) -> bool:
    if value is None:
        return True
    if isinstance(value, str):
        return not value.strip()
    if isinstance(value, (list, tuple, dict, set)):
        return len(value) == 0
    return False


def resolve_path(ctx: dict, path: str) -> Any:
    """Resolve a dotted path, joining list values with ", "."""
    return _walk(ctx, str(path or "").split("."))


def _walk(node: Any, parts: list[str]) -> Any:
    if isinstance(node, list):
        values = [_walk(item, parts) for item in node]
        return ", ".join(str(value) for value in values if not is_empty(value))
    if not parts:
        return node
    if isinstance(node, dict):
        if parts[0] not in node:
            return None
        return _walk(node[parts[0]], parts[1:])
    return None


def build_context(project: dict | None, part: dict, user: dict | None) -> dict:
    """Build the ``prefill`` context from a ``parts_list.json`` part."""
    origin = (part or {}).get("origin") or {}
    cpr = origin.get("cpr") or {}
    return {
        "derived": {"release_status": "Repeat Custom" if str(cpr.get("sharepoint_id") or "").strip() else "New Custom"},
        "cpr": dict(cpr),
        "so_match": dict(origin.get("so_match") or {}),
        "project": dict(project or {}),
        "user": dict(user or {}),
    }

"""SharePoint list schema: field metadata and payload building."""
from __future__ import annotations

import json
from dataclasses import asdict, dataclass, field as dataclass_field, fields as dataclass_fields
from datetime import date, datetime
from pathlib import Path
from typing import Any, Callable

from . import settings as app_settings

SCHEMA_FILENAME = "schema.json"
TRUE_WORDS = ("yes", "true", "1", "y", "on")
FALSE_WORDS = ("no", "false", "0", "n", "off")


@dataclass
class Field:
    internal_name: str
    entity_name: str
    title: str
    type: str
    required: bool = False
    choices: list[str] = dataclass_field(default_factory=list)
    allow_multiple: bool = False
    fill_in: bool = False
    lookup_list: str = ""
    description: str = ""
    default: str = ""
    max_length: int = 0


def fields_from_api(raw: list[dict]) -> list[Field]:
    """Convert raw ``d.results`` field dicts into :class:`Field` objects."""
    fields: list[Field] = []
    for item in raw or []:
        if not isinstance(item, dict):
            continue
        internal = str(item.get("InternalName") or item.get("EntityPropertyName") or "")
        if not internal:
            continue
        choices = ((item.get("Choices") or {}).get("results")) or []
        fields.append(
            Field(
                internal_name=internal,
                entity_name=str(item.get("EntityPropertyName") or internal),
                title=str(item.get("Title") or internal),
                type=str(item.get("TypeAsString") or "Text"),
                required=bool(item.get("Required")),
                choices=[str(choice) for choice in choices],
                allow_multiple=bool(item.get("AllowMultipleValues")),
                fill_in=bool(item.get("FillInChoice")),
                lookup_list=str(item.get("LookupList") or ""),
                description=str(item.get("Description") or ""),
                default=str(item.get("DefaultValue") or ""),
                max_length=int(item.get("MaxLength") or 0),
            )
        )
    return fields


def save_schema(fields: list[Field], path: str | Path) -> Path:
    target = Path(path)
    target.parent.mkdir(parents=True, exist_ok=True)
    payload = [asdict(item) for item in fields]
    target.write_text(json.dumps(payload, indent=2, ensure_ascii=False), encoding="utf-8")
    return target


def load_schema(path: str | Path) -> list[Field]:
    target = Path(path)
    if not target.is_file():
        return []
    data = json.loads(target.read_text(encoding="utf-8"))
    known = {item.name for item in dataclass_fields(Field)}
    return [
        Field(**{key: value for key, value in item.items() if key in known})
        for item in data or []
        if isinstance(item, dict)
    ]


def default_schema_path() -> Path:
    return app_settings.user_dir() / SCHEMA_FILENAME


def _to_float(value: Any) -> float:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        return float(value)
    text = str(value).replace("$", "").replace(",", "").strip()
    return float(text)


def _to_int(value: Any) -> int:
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, int):
        return value
    if isinstance(value, float):
        return int(value)
    return int(float(str(value).replace(",", "").strip()))


def _to_bool(value: Any) -> bool:
    if isinstance(value, bool):
        return value
    if isinstance(value, (int, float)):
        return bool(value)
    text = str(value).strip().lower()
    if text in TRUE_WORDS:
        return True
    if text in FALSE_WORDS:
        return False
    raise ValueError(f"'{value}' is not a yes/no value")


def _to_list(value: Any) -> list:
    if isinstance(value, (list, tuple, set)):
        return [item for item in value if item not in (None, "")]
    return [item.strip() for item in str(value).split(";") if item.strip()]


def _to_datetime(value: Any) -> str:
    if isinstance(value, datetime):
        return value.isoformat()
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day).isoformat()
    text = str(value).strip()
    try:
        return datetime.fromisoformat(text).isoformat()
    except ValueError:
        pass
    return datetime.strptime(text, "%m/%d/%Y").isoformat()


def _to_url(value: Any) -> dict:
    if isinstance(value, dict):
        url = str(value.get("url") or value.get("Url") or "")
        description = str(value.get("description") or value.get("Description") or "")
    else:
        url = str(value)
        description = ""
    return {"__metadata": {"type": "SP.FieldUrlValue"}, "Url": url, "Description": description}


def _user_id(value: Any, resolve_user: Callable[[Any], int] | None) -> int:
    if isinstance(value, int) and not isinstance(value, bool):
        return value
    if resolve_user is None:
        raise ValueError(f"Cannot resolve user '{value}' without a resolver")
    return _to_int(resolve_user(value))


def _convert(field: Field, value: Any, resolve_user: Callable[[Any], int] | None) -> Any:
    kind = (field.type or "").strip()
    if kind in ("Text", "Note"):
        text = str(value)
        if kind == "Text" and field.max_length and len(text) > field.max_length:
            return text[: field.max_length]
        return text
    if kind in ("Number", "Currency"):
        return _to_float(value)
    if kind == "Integer":
        return _to_int(value)
    if kind == "Boolean":
        return _to_bool(value)
    if kind == "Choice":
        text = str(value)
        if field.choices and text not in field.choices and not field.fill_in:
            raise ValueError(
                f"{field.title}: '{text}' is not one of {', '.join(field.choices)}"
            )
        return text
    if kind == "MultiChoice":
        return {
            "__metadata": {"type": "Collection(Edm.String)"},
            "results": [str(item) for item in _to_list(value)],
        }
    if kind == "DateTime":
        return _to_datetime(value)
    if kind == "URL":
        return _to_url(value)
    if kind == "User":
        return _user_id(value, resolve_user)
    if kind == "UserMulti":
        return {"results": [_user_id(item, resolve_user) for item in _to_list(value)]}
    if kind == "Lookup":
        return _to_int(value)
    if kind == "LookupMulti":
        return {"results": [_to_int(item) for item in _to_list(value)]}
    return str(value)


def _payload_key(field: Field) -> str:
    key = field.entity_name or field.internal_name
    if (field.type or "").strip() in ("User", "UserMulti", "Lookup", "LookupMulti"):
        return f"{key}Id"
    return key


def build_payload(
    fields: list[Field],
    values: dict[str, Any],
    resolve_user: Callable[[Any], int] | None = None,
) -> dict:
    """Build a SharePoint item body keyed by entity property name."""
    payload: dict[str, Any] = {}
    for item in fields:
        value = values.get(item.internal_name)
        if value is None:
            value = values.get(item.entity_name)
        if value is None or (isinstance(value, str) and not value.strip()):
            continue
        payload[_payload_key(item)] = _convert(item, value, resolve_user)
    return payload


def validate(fields: list[Field], values: dict[str, Any]) -> list[str]:
    """Return one message per required field that has no value."""
    problems: list[str] = []
    for item in fields:
        if not item.required:
            continue
        value = values.get(item.internal_name)
        if value is None:
            value = values.get(item.entity_name)
        if value is None or (isinstance(value, str) and not value.strip()) or value == []:
            problems.append(f"{item.title} is required")
    return problems

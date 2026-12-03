"""Application settings and user data locations."""
from __future__ import annotations

import os
import sys
from dataclasses import dataclass, field
from pathlib import Path

import yaml

DEFAULT_SITE_URL = "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE"
DEFAULT_LIST_ID = "2D09B75A-DDCA-4B09-9904-6E879BB6B543"
DEFAULT_CONTENT_TYPE_ID = "0x01002DC6AE561B28234C85DBA8FE685A143A"
DEFAULT_LIST_TITLE = "APE Parts List"
DEFAULT_FIELD_MAP = "config/field_map.yaml"
DEFAULT_EMAIL_CONFIG = "config/email.yaml"
CONFIG_FILENAME = "config.yaml"
USER_DIRNAME = "PartsListHelper"
FALLBACK_DIRNAME = ".partslisthelper"
OVERRIDE_KEYS = (
    "site_url",
    "list_id",
    "content_type_id",
    "list_title",
    "field_map_path",
    "parts_request_template",
)


def resource_path(relative: str | os.PathLike[str]) -> Path:
    """Resolve a bundled resource, honouring the PyInstaller extraction folder."""
    base = getattr(sys, "_MEIPASS", None)
    root = Path(base) if base else Path(__file__).resolve().parents[1]
    return root / str(relative)


def user_dir() -> Path:
    """Return ``%APPDATA%\\PartsListHelper`` (``~/.partslisthelper`` as a fallback)."""
    base = os.environ.get("APPDATA")
    root = Path(base) / USER_DIRNAME if base else Path.home() / FALLBACK_DIRNAME
    root.mkdir(parents=True, exist_ok=True)
    return root


@dataclass
class Settings:
    site_url: str = DEFAULT_SITE_URL
    list_id: str = DEFAULT_LIST_ID
    content_type_id: str = DEFAULT_CONTENT_TYPE_ID
    list_title: str = DEFAULT_LIST_TITLE
    field_map_path: Path = field(default_factory=lambda: resource_path(DEFAULT_FIELD_MAP))
    parts_request_template: str = ""


def _read_overrides(path: Path) -> dict:
    if not path.is_file():
        return {}
    try:
        with path.open("r", encoding="utf-8") as handle:
            data = yaml.safe_load(handle)
    except (OSError, yaml.YAMLError):
        return {}
    return data if isinstance(data, dict) else {}


def _email_list(value) -> list[str]:
    if isinstance(value, str):
        value = value.replace(",", ";").split(";")
    if not isinstance(value, (list, tuple)):
        return []
    return [str(item).strip() for item in value if str(item or "").strip()]


def email_recipients(name: str) -> dict[str, list[str]]:
    """Fixed To/CC addresses for an e-mail template.

    Defaults come from the bundled ``config/email.yaml``; a ``<name>_to`` or
    ``<name>_cc`` key in ``<user_dir>\\config.yaml`` replaces the default list.
    """
    bundled = _read_overrides(resource_path(DEFAULT_EMAIL_CONFIG)).get(name)
    bundled = bundled if isinstance(bundled, dict) else {}
    overrides = _read_overrides(user_dir() / CONFIG_FILENAME)
    result = {}
    for kind in ("to", "cc"):
        key = f"{name}_{kind}"
        source = overrides[key] if key in overrides else bundled.get(kind)
        result[kind] = _email_list(source)
    return result


def load_settings() -> Settings:
    """Build settings, applying optional overrides from ``<user_dir>\\config.yaml``."""
    settings = Settings()
    overrides = _read_overrides(user_dir() / CONFIG_FILENAME)
    for key in OVERRIDE_KEYS:
        value = overrides.get(key)
        if value in (None, ""):
            continue
        if key == "field_map_path":
            path = Path(str(value))
            settings.field_map_path = path if path.is_absolute() else user_dir() / path
        else:
            setattr(settings, key, str(value))
    return settings

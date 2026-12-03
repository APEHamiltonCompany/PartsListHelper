"""Persist the captured SharePoint session cookies, DPAPI-protected on Windows."""
from __future__ import annotations

import ctypes
import ctypes.wintypes
import json
import os
from datetime import datetime
from pathlib import Path

from .. import settings as app_settings

SESSION_FILENAME = "session.bin"
DESCRIPTION = "PartsListHelper SharePoint session"
CRYPTPROTECT_UI_FORBIDDEN = 0x1


class _DataBlob(ctypes.Structure):
    _fields_ = [
        ("cbData", ctypes.wintypes.DWORD),
        ("pbData", ctypes.POINTER(ctypes.c_char)),
    ]


def _blob(data: bytes) -> tuple[_DataBlob, ctypes.Array]:
    buffer = ctypes.create_string_buffer(data, len(data))
    blob = _DataBlob(len(data), ctypes.cast(buffer, ctypes.POINTER(ctypes.c_char)))
    return blob, buffer


def _protect(data: bytes) -> bytes:
    if os.name != "nt":
        return data
    in_blob, _buffer = _blob(data)
    out_blob = _DataBlob()
    ok = ctypes.windll.crypt32.CryptProtectData(
        ctypes.byref(in_blob),
        DESCRIPTION,
        None,
        None,
        None,
        CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise OSError(ctypes.GetLastError(), "CryptProtectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(out_blob.pbData)


def _unprotect(data: bytes) -> bytes:
    if os.name != "nt":
        return data
    in_blob, _buffer = _blob(data)
    out_blob = _DataBlob()
    ok = ctypes.windll.crypt32.CryptUnprotectData(
        ctypes.byref(in_blob),
        None,
        None,
        None,
        None,
        CRYPTPROTECT_UI_FORBIDDEN,
        ctypes.byref(out_blob),
    )
    if not ok:
        raise OSError(ctypes.GetLastError(), "CryptUnprotectData failed")
    try:
        return ctypes.string_at(out_blob.pbData, out_blob.cbData)
    finally:
        ctypes.windll.kernel32.LocalFree(out_blob.pbData)


def session_path() -> Path:
    return app_settings.user_dir() / SESSION_FILENAME


def _normalize_site(site_url: str) -> str:
    return str(site_url or "").strip().rstrip("/").lower()


def save_cookies(cookies: dict[str, str], site_url: str) -> Path:
    """Write the cookies for ``site_url`` to the session file."""
    payload = {
        "site_url": str(site_url or "").strip().rstrip("/"),
        "saved_at": datetime.now().astimezone().replace(microsecond=0).isoformat(),
        "cookies": {str(name): str(value) for name, value in (cookies or {}).items()},
    }
    raw = json.dumps(payload, ensure_ascii=False).encode("utf-8")
    path = session_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_bytes(_protect(raw))
    return path


def load_cookies(site_url: str) -> dict[str, str] | None:
    """Return the saved cookies for ``site_url``, or None when unusable."""
    path = session_path()
    if not path.is_file():
        return None
    try:
        raw = path.read_bytes()
    except OSError:
        return None
    data = None
    try:
        data = json.loads(_unprotect(raw).decode("utf-8"))
    except Exception:
        try:
            data = json.loads(raw.decode("utf-8"))
        except Exception:
            return None
    if not isinstance(data, dict):
        return None
    if _normalize_site(data.get("site_url")) != _normalize_site(site_url):
        return None
    cookies = data.get("cookies")
    if not isinstance(cookies, dict) or not cookies:
        return None
    return {str(name): str(value) for name, value in cookies.items()}


def clear() -> None:
    """Delete the saved session file if it exists."""
    try:
        session_path().unlink()
    except OSError:
        pass

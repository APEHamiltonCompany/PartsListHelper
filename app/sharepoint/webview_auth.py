"""Interactive SharePoint sign-in through a WebView2 window.

pywebview must own the main thread, so the window runs in its own process started by
``main.py --auth``. The UI calls :func:`acquire_cookies`, which waits for that process
and then reads the cookies it saved.
"""
from __future__ import annotations

import subprocess
import sys
import time
from http.cookies import SimpleCookie
from pathlib import Path
from urllib.parse import urlparse

from .. import settings as app_settings
from . import session_store

WINDOW_TITLE = "Sign in to SharePoint - PartsListHelper"
WINDOW_WIDTH = 520
WINDOW_HEIGHT = 720
POLL_SECONDS = 1.0
REQUIRED_COOKIES = ("FedAuth", "rtFa")
SHAREPOINT_DOMAIN = "sharepoint.com"
STORAGE_DIRNAME = "webview"
MAIN_SCRIPT = Path(__file__).resolve().parents[2] / "main.py"


class AuthError(Exception):
    """Raised when the interactive sign-in did not produce a usable session."""


def _site_root(site_url: str) -> str:
    parts = urlparse(site_url)
    return f"{parts.scheme}://{parts.netloc}".lower()


def _cookie_domain_matches(domain: str, host: str) -> bool:
    domain = str(domain or "").strip().lower().lstrip(".")
    if not domain:
        return False
    if domain == host or host.endswith("." + domain):
        return True
    return domain == SHAREPOINT_DOMAIN or domain.endswith("." + SHAREPOINT_DOMAIN)


def _collect_cookies(cookies, host: str) -> dict[str, str]:
    """Flatten pywebview's cookie list into ``{name: value}`` for the SharePoint host."""
    collected: dict[str, str] = {}
    for item in cookies or []:
        if isinstance(item, SimpleCookie):
            pairs = [(name, morsel.value, morsel["domain"]) for name, morsel in item.items()]
        elif isinstance(item, dict):
            pairs = [(item.get("name"), item.get("value"), item.get("domain"))]
        else:
            continue
        for name, value, domain in pairs:
            if not name or not _cookie_domain_matches(domain, host):
                continue
            collected[str(name)] = str(value)
    return collected


def _on_site(url: str, site_url: str) -> bool:
    return bool(url) and str(url).lower().startswith(_site_root(site_url))


def _log(message: str) -> None:
    try:
        with open(app_settings.user_dir() / "auth.log", "a", encoding="utf-8") as handle:
            handle.write(f"{time.strftime('%Y-%m-%d %H:%M:%S')} {message}\n")
    except OSError:
        pass


def _cookies_work(settings, cookies: dict[str, str]) -> bool:
    from .client import SharePointClient

    try:
        SharePointClient(settings.site_url, settings.list_id, cookies).current_user()
        return True
    except Exception as ex:
        _log(f"cookie check failed: {type(ex).__name__}: {ex}")
        return False


def run_auth_window(settings, timeout: int = 300) -> int:
    """Show the sign-in window and save the cookies. Returns 0 on success, 1 otherwise."""
    import webview

    storage_path = app_settings.user_dir() / STORAGE_DIRNAME
    storage_path.mkdir(parents=True, exist_ok=True)
    host = urlparse(settings.site_url).netloc.lower()
    result = {"code": 1}

    window = webview.create_window(
        WINDOW_TITLE,
        settings.site_url,
        width=WINDOW_WIDTH,
        height=WINDOW_HEIGHT,
    )

    def _watch(window) -> None:
        deadline = time.monotonic() + timeout
        last_observed = ""
        while time.monotonic() < deadline:
            try:
                cookies = _collect_cookies(window.get_cookies(), host)
                current_url = window.get_current_url() or ""
            except Exception as ex:
                _log(f"poll error: {ex!r}")
                break
            observed = f"url={current_url} cookies={sorted(cookies)}"
            if observed != last_observed:
                _log(observed)
                last_observed = observed
            if (
                all(name in cookies for name in REQUIRED_COOKIES)
                and _on_site(current_url, settings.site_url)
                and _cookies_work(settings, cookies)
            ):
                session_store.save_cookies(cookies, settings.site_url)
                result["code"] = 0
                window.destroy()
                return
            time.sleep(POLL_SECONDS)
        try:
            window.destroy()
        except Exception:
            pass

    try:
        webview.start(
            _watch,
            (window,),
            private_mode=False,
            storage_path=str(storage_path),
            gui="edgechromium",
        )
    except Exception:
        return 1
    return result["code"]


def auth_command() -> list[str]:
    """Build the command line that opens the sign-in window."""
    command = [sys.executable]
    if not getattr(sys, "frozen", False):
        command.append(str(MAIN_SCRIPT))
    command.append("--auth")
    return command


def acquire_cookies(settings, timeout: int = 300) -> dict[str, str]:
    """Run the sign-in window in a child process and return the captured cookies."""
    try:
        completed = subprocess.run(auth_command(), timeout=timeout + 60, check=False)
    except (OSError, subprocess.SubprocessError) as ex:
        raise AuthError(f"Cannot start the sign-in window: {ex}") from ex
    cookies = session_store.load_cookies(settings.site_url)
    if completed.returncode != 0 or not cookies:
        raise AuthError("Sign-in was cancelled or timed out")
    return cookies

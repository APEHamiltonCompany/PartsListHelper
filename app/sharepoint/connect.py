"""Build a SharePoint client, signing in again when the saved session has expired."""
from __future__ import annotations

from . import session_store
from .client import AuthExpired, SharePointClient
from .webview_auth import acquire_cookies


def _new_client(settings, cookies: dict[str, str]) -> SharePointClient:
    return SharePointClient(
        settings.site_url,
        settings.list_id,
        cookies,
        content_type_id=settings.content_type_id,
    )


def get_client(settings, interactive: bool = True) -> SharePointClient:
    """Return a client with a working session, prompting for sign-in when allowed."""
    cookies = session_store.load_cookies(settings.site_url)
    if cookies:
        client = _new_client(settings, cookies)
        try:
            client.current_user()
            return client
        except AuthExpired:
            pass
    if not interactive:
        raise AuthExpired("No valid SharePoint session; sign in first")
    client = _new_client(settings, acquire_cookies(settings))
    client.current_user()
    return client


def _holder_client(holder):
    if isinstance(holder, dict):
        return holder.get("client")
    if hasattr(holder, "client"):
        return holder.client
    return holder


def _set_holder_client(holder, client) -> None:
    if isinstance(holder, dict):
        holder["client"] = client
    elif hasattr(holder, "client"):
        holder.client = client


def call_with_reauth(settings, client_holder, fn):
    """Call ``fn(client)``, re-acquiring the session once if it has expired."""
    client = _holder_client(client_holder)
    try:
        return fn(client)
    except AuthExpired:
        refreshed = _new_client(settings, acquire_cookies(settings))
        refreshed.current_user()
        _set_holder_client(client_holder, refreshed)
        return fn(refreshed)

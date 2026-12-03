import os

from app import settings as app_settings
from app.sharepoint import session_store

SITE = "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE"
OTHER_SITE = "https://hamiltonmarketing.sharepoint.com/sites/OTHER"


def _use_tmp_user_dir(monkeypatch, tmp_path):
    monkeypatch.setattr(app_settings, "user_dir", lambda: tmp_path)


def test_roundtrip(monkeypatch, tmp_path):
    _use_tmp_user_dir(monkeypatch, tmp_path)
    cookies = {"FedAuth": "abc123", "rtFa": "def456"}
    session_store.save_cookies(cookies, SITE)
    assert session_store.load_cookies(SITE) == cookies
    raw = session_store.session_path().read_bytes()
    if os.name == "nt":
        assert b"FedAuth" not in raw


def test_site_mismatch_returns_none(monkeypatch, tmp_path):
    _use_tmp_user_dir(monkeypatch, tmp_path)
    session_store.save_cookies({"FedAuth": "abc123"}, SITE)
    assert session_store.load_cookies(OTHER_SITE) is None


def test_corrupt_file_returns_none(monkeypatch, tmp_path):
    _use_tmp_user_dir(monkeypatch, tmp_path)
    session_store.session_path().write_bytes(b"not a session")
    assert session_store.load_cookies(SITE) is None

from http.cookies import SimpleCookie

from app.sharepoint.webview_auth import _collect_cookies


def _cookie(name, value, domain):
    cookie = SimpleCookie()
    cookie[name] = value
    cookie[name]["domain"] = domain
    return cookie


def test_collects_simplecookie_objects_from_pywebview():
    cookies = [
        _cookie("FedAuth", "a", "hamiltonmarketing.sharepoint.com"),
        _cookie("rtFa", "b", ".sharepoint.com"),
        _cookie("other", "c", "example.com"),
    ]
    assert _collect_cookies(cookies, "hamiltonmarketing.sharepoint.com") == {"FedAuth": "a", "rtFa": "b"}


def test_collects_plain_dicts():
    cookies = [{"name": "FedAuth", "value": "a", "domain": "hamiltonmarketing.sharepoint.com"}]
    assert _collect_cookies(cookies, "hamiltonmarketing.sharepoint.com") == {"FedAuth": "a"}

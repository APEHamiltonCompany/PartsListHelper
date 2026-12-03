"""Open a pre-filled Outlook message without ever sending it."""
from __future__ import annotations

import html
import re
import webbrowser
from urllib.parse import quote

OUTLOOK_MAIL_ITEM = 0
BREAK_PATTERN = re.compile(r"<br\s*/?>", re.IGNORECASE)
PARAGRAPH_PATTERN = re.compile(r"</p>|</tr>", re.IGNORECASE)
CELL_PATTERN = re.compile(r"</t[dh]>", re.IGNORECASE)
TAG_PATTERN = re.compile(r"<[^>]+>")
BODY_TAG_PATTERN = re.compile(r"<body[^>]*>", re.IGNORECASE)


def _plain_text(html_body: str) -> str:
    text = BREAK_PATTERN.sub("\n", str(html_body or ""))
    text = PARAGRAPH_PATTERN.sub("\n", text)
    text = CELL_PATTERN.sub("\t", text)
    text = TAG_PATTERN.sub("", text)
    return html.unescape(text).strip()


def _mailto_url(to, cc, subject: str, html_body: str) -> str:
    recipients = "; ".join(to or [])
    params: list[str] = []
    if cc:
        params.append("cc=" + quote("; ".join(cc), safe=""))
    if subject:
        params.append("subject=" + quote(subject, safe=""))
    body = _plain_text(html_body)
    if body:
        params.append("body=" + quote(body, safe=""))
    query = "&".join(params)
    return f"mailto:{quote(recipients, safe='')}" + (f"?{query}" if query else "")


def _with_signature(html_body: str, existing: str) -> str:
    text = str(existing or "")
    match = BODY_TAG_PATTERN.search(text)
    if match is None:
        return html_body + text
    return text[: match.end()] + html_body + text[match.end():]


def open_draft(to, cc, subject: str, html_body: str) -> str:
    try:
        import win32com.client

        application = win32com.client.Dispatch("Outlook.Application")
        mail = application.CreateItem(OUTLOOK_MAIL_ITEM)
        mail.To = "; ".join(to or [])
        mail.CC = "; ".join(cc or [])
        mail.Subject = subject
    except Exception:
        webbrowser.open(_mailto_url(to, cc, subject, html_body))
        return "mailto"
    mail.Display()
    try:
        mail.HTMLBody = _with_signature(html_body, mail.HTMLBody)
    except Exception:
        mail.HTMLBody = html_body
    return "outlook"

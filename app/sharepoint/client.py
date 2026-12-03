"""Minimal SharePoint REST client driven by captured session cookies."""
from __future__ import annotations

import json
import time
from pathlib import Path
from urllib.parse import quote, urlparse

import requests

ODATA_JSON = "application/json;odata=verbose"
DIGEST_HEADER = "X-RequestDigest"
DIGEST_SAFETY_SECONDS = 60
REQUEST_TIMEOUT = 60
LOGIN_HOSTS = ("login.microsoftonline.com", "login.windows.net", "login.live.com")
LOGIN_PATHS = ("_forms", "_layouts/15/authenticate.aspx", "_layouts/15/start.aspx")
REDIRECT_CODES = (301, 302, 303, 307)
AUTH_CODES = (401, 403)
EXCLUDED_FIELDS = ("contenttype", "attachments")
FILE_EXISTS_MARKERS = ("already exists", "file exists", "exists")
EXCLUDED_FOLDER_NAMES = ("Forms",)


class AuthExpired(Exception):
    """Raised when SharePoint no longer accepts the saved session."""


class SharePointError(Exception):
    """Raised for any other SharePoint failure, carrying status and message."""

    def __init__(self, message: str, status_code: int | None = None):
        self.message = message
        self.status_code = status_code
        super().__init__(f"HTTP {status_code}: {message}" if status_code else message)


class PreconditionFailed(SharePointError):
    """Raised when an item changed after it was read (HTTP 412)."""


class FileExistsOnServer(SharePointError):
    """Raised when an upload targets a file that already exists."""


def _web_path(server_relative: str) -> str:
    """Quote a server-relative path for an OData ``decodedurl`` argument."""
    escaped = str(server_relative or "").replace("'", "''")
    return quote(escaped, safe="/")


def absolute_url(site_url: str, server_relative: str) -> str:
    """Build an absolute URL from a server-relative path without any network call."""
    parts = urlparse(str(site_url or ""))
    host = f"{parts.scheme}://{parts.netloc}"
    return f"{host}{quote(str(server_relative or ''), safe='/')}"


def _looks_like_file_exists(message: str) -> bool:
    text = str(message or "").lower()
    return any(marker in text for marker in FILE_EXISTS_MARKERS)


def _is_login_redirect(location: str) -> bool:
    target = str(location or "").lower()
    if not target:
        return False
    host = urlparse(target).netloc
    if any(host == name or host.endswith("." + name) for name in LOGIN_HOSTS):
        return True
    return any(marker in target for marker in LOGIN_PATHS)


def _error_message(response: requests.Response) -> str:
    try:
        data = response.json()
    except ValueError:
        return response.text.strip()[:500] or response.reason or "SharePoint request failed"
    error = data.get("error") if isinstance(data, dict) else None
    if isinstance(error, dict):
        message = error.get("message")
        if isinstance(message, dict) and message.get("value"):
            return str(message["value"])
        if isinstance(message, str) and message:
            return message
        if error.get("code"):
            return str(error["code"])
    return response.text.strip()[:500] or response.reason or "SharePoint request failed"


def _as_values(value) -> list:
    if isinstance(value, dict):
        results = value.get("results")
        return list(results) if isinstance(results, list) else []
    if isinstance(value, (list, tuple)):
        return list(value)
    if value in (None, ""):
        return []
    return [value]


def _as_people(value) -> list[dict]:
    if isinstance(value, dict):
        results = value.get("results")
        if isinstance(results, list):
            return [item for item in results if isinstance(item, dict)]
        return [value] if (value.get("Title") or value.get("Name")) else []
    if isinstance(value, (list, tuple)):
        return [item for item in value if isinstance(item, dict)]
    return []


def _email_from_claim(claim: str) -> str:
    text = str(claim or "").strip()
    if "@" not in text:
        return ""
    return text.rsplit("|", 1)[-1].strip()


class SharePointClient:
    def __init__(
        self,
        site_url: str,
        list_id: str,
        cookies: dict[str, str],
        session: requests.Session | None = None,
        content_type_id: str | None = None,
    ):
        self.site_url = str(site_url or "").rstrip("/")
        self.list_id = str(list_id or "")
        self.content_type_id = content_type_id
        self.session = session or requests.Session()
        self.session.headers.update(
            {"Accept": ODATA_JSON, "Content-Type": ODATA_JSON}
        )
        self.session.cookies.update({str(k): str(v) for k, v in (cookies or {}).items()})
        self._digest_value: str | None = None
        self._digest_expires = 0.0
        self._list_info: dict | None = None

    # -- plumbing ---------------------------------------------------------
    def _url(self, path: str) -> str:
        if str(path).lower().startswith(("http://", "https://")):
            return str(path)
        return f"{self.site_url}{path}"

    def _list_path(self) -> str:
        return f"/_api/web/lists(guid'{self.list_id}')"

    def _request(self, method: str, path: str, **kwargs) -> requests.Response:
        kwargs.setdefault("timeout", REQUEST_TIMEOUT)
        response = self.session.request(method, self._url(path), allow_redirects=False, **kwargs)
        if response.status_code in AUTH_CODES:
            raise AuthExpired(f"SharePoint returned {response.status_code}")
        if response.status_code in REDIRECT_CODES:
            location = response.headers.get("Location", "")
            if _is_login_redirect(location):
                raise AuthExpired("SharePoint redirected to the sign-in page")
            raise SharePointError(f"Unexpected redirect to {location}", response.status_code)
        if response.status_code == 412:
            raise PreconditionFailed(_error_message(response), response.status_code)
        if response.status_code >= 400:
            raise SharePointError(_error_message(response), response.status_code)
        return response

    def _json(self, method: str, path: str, **kwargs) -> dict:
        response = self._request(method, path, **kwargs)
        try:
            return response.json()
        except ValueError as ex:
            raise SharePointError(f"SharePoint returned invalid JSON: {ex}", response.status_code) from ex

    def _digest(self) -> str:
        now = time.monotonic()
        if self._digest_value and now < self._digest_expires:
            return self._digest_value
        data = self._json("POST", "/_api/contextinfo")
        info = (data.get("d") or {}).get("GetContextWebInformation") or {}
        value = info.get("FormDigestValue")
        if not value:
            raise SharePointError("SharePoint did not return a form digest")
        lifetime = int(info.get("FormDigestTimeoutSeconds") or 1800)
        self._digest_value = str(value)
        self._digest_expires = now + max(lifetime - DIGEST_SAFETY_SECONDS, 60)
        return self._digest_value

    def _post_json(self, path: str, payload: dict) -> dict:
        headers = {DIGEST_HEADER: self._digest()}
        return self._json("POST", path, data=json.dumps(payload, ensure_ascii=False), headers=headers)

    # -- reads ------------------------------------------------------------
    def current_user(self) -> dict:
        return self._json("GET", "/_api/web/currentuser").get("d") or {}

    def get_list_info(self) -> dict:
        if self._list_info is not None:
            return self._list_info
        select = (
            "Title,ListItemEntityTypeFullName,DefaultDisplayFormUrl,DefaultEditFormUrl,"
            "DefaultNewFormUrl,ParentWebUrl,EnableAttachments"
        )
        data = self._json("GET", f"{self._list_path()}?$select={select}")
        self._list_info = data.get("d") or {}
        return self._list_info

    def get_fields(self, content_type_id: str | None = None) -> list[dict]:
        if content_type_id:
            path = f"{self._list_path()}/contenttypes('{content_type_id}')/fields"
        else:
            path = f"{self._list_path()}/fields?$filter=Hidden eq false and ReadOnlyField eq false"
        results = (self._json("GET", path).get("d") or {}).get("results") or []
        fields: list[dict] = []
        for raw in results:
            if not isinstance(raw, dict):
                continue
            if raw.get("Hidden") or raw.get("ReadOnlyField"):
                continue
            internal = str(raw.get("InternalName") or raw.get("EntityPropertyName") or "").lower()
            if internal in EXCLUDED_FIELDS:
                continue
            fields.append({key: value for key, value in raw.items() if key != "SchemaXml"})
        return fields

    def find_items(
        self,
        filter_expr: str,
        select: tuple[str, ...] = ("Id", "Title"),
        top: int = 5000,
    ) -> list[dict]:
        params = {"$filter": filter_expr, "$select": ",".join(select), "$top": str(top)}
        path = f"{self._list_path()}/items"
        items: list[dict] = []
        while path:
            data = self._json("GET", path, params=params)
            payload = data.get("d") or {}
            items.extend(payload.get("results") or [])
            path = str(payload.get("__next") or "")
            params = None
        return items

    def get_item(self, item_id: int, select: tuple[str, ...]) -> dict:
        params = {"$select": ",".join(select)}
        data = self._json("GET", f"{self._list_path()}/items({int(item_id)})", params=params)
        return data.get("d") or {}

    def find_part_numbers(self, values: list[str]) -> list[dict]:
        select = ("Id", "Title", "Part_x0020_Number", "Quantity", "ReleaseStatus")
        found: dict[int, dict] = {}
        for value in values or []:
            text = str(value or "").strip()
            if not text:
                continue
            escaped = text.replace("'", "''")
            filter_expr = (
                f"Part_x0020_Number eq '{escaped}' or "
                f"substringof('{escaped}',Part_x0020_Number)"
            )
            try:
                items = self.find_items(filter_expr, select=select)
            except SharePointError as ex:
                if ex.status_code != 400:
                    raise
                items = self.find_items(f"Part_x0020_Number eq '{escaped}'", select=select)
            for item in items or []:
                if not isinstance(item, dict):
                    continue
                item_id = int(item.get("Id") or 0)
                if item_id:
                    found.setdefault(item_id, item)
        return list(found.values())

    def list_lookups(self, choice_fields: list[str], people_fields: list[str]) -> dict:
        select = ["Id"]
        select.extend(choice_fields)
        for name in people_fields:
            select.append(f"{name}/Title")
            select.append(f"{name}/Name")
        params = {"$select": ",".join(select), "$top": "5000"}
        if people_fields:
            params["$expand"] = ",".join(people_fields)
        choices: dict[str, dict[str, int]] = {name: {} for name in choice_fields}
        people: dict[str, str] = {}
        by_field: dict[str, dict[str, int]] = {name: {} for name in people_fields}
        path = f"{self._list_path()}/items"
        while path:
            data = self._json("GET", path, params=params)
            payload = data.get("d") or {}
            for item in payload.get("results") or []:
                if not isinstance(item, dict):
                    continue
                for name in choice_fields:
                    for value in _as_values(item.get(name)):
                        text = str(value).strip()
                        if not text:
                            continue
                        bucket = choices.setdefault(name, {})
                        bucket[text] = bucket.get(text, 0) + 1
                for name in people_fields:
                    for entry in _as_people(item.get(name)):
                        title = " ".join(str(entry.get("Title") or "").split())
                        email = _email_from_claim(str(entry.get("Name") or ""))
                        if title and email:
                            people.setdefault(title, email)
                            bucket = by_field.setdefault(name, {})
                            bucket[title] = bucket.get(title, 0) + 1
            path = str(payload.get("__next") or "")
            params = None
        return {"choices": choices, "people": people, "people_by_field": by_field}

    # -- folders and files ------------------------------------------------
    def absolute_url(self, server_relative: str) -> str:
        return absolute_url(self.site_url, server_relative)

    def folder_exists(self, server_relative: str) -> bool:
        path = (
            f"/_api/web/GetFolderByServerRelativePath(decodedurl='{_web_path(server_relative)}')"
            "?$select=Exists"
        )
        try:
            data = self._json("GET", path)
        except SharePointError as ex:
            if ex.status_code == 404:
                return False
            raise
        return bool((data.get("d") or {}).get("Exists"))

    def list_folders(self, server_relative: str) -> list[str]:
        path = (
            f"/_api/web/GetFolderByServerRelativePath(decodedurl='{_web_path(server_relative)}')"
            "/Folders?$select=Name"
        )
        data = self._json("GET", path)
        results = (data.get("d") or {}).get("results") or []
        names = [
            str(item.get("Name") or "").strip()
            for item in results
            if isinstance(item, dict)
        ]
        return sorted(
            name for name in names if name and name not in EXCLUDED_FOLDER_NAMES
        )

    def ensure_folder(self, server_relative: str) -> str:
        target = str(server_relative or "").strip().rstrip("/")
        if not target:
            raise SharePointError("A folder path is required")
        root = urlparse(self.site_url).path.rstrip("/")
        missing: list[str] = []
        current = target
        while current and current != root and not self.folder_exists(current):
            missing.append(current)
            current = current.rsplit("/", 1)[0]
        for path in reversed(missing):
            self._post_json(
                "/_api/web/folders",
                {"__metadata": {"type": "SP.Folder"}, "ServerRelativeUrl": path},
            )
        return target

    def upload_file(
        self,
        folder_server_relative: str,
        local_path: str | Path,
        overwrite: bool = False,
    ) -> dict:
        source = Path(local_path)
        name = source.name
        flag = "true" if overwrite else "false"
        path = (
            f"/_api/web/GetFolderByServerRelativePath(decodedurl='{_web_path(folder_server_relative)}')"
            f"/Files/AddUsingPath(decodedurl='{_web_path(name)}',overwrite={flag})"
        )
        headers = {DIGEST_HEADER: self._digest(), "Content-Type": "application/octet-stream"}
        try:
            data = self._json("POST", path, data=source.read_bytes(), headers=headers)
        except SharePointError as ex:
            if ex.status_code in (400, 409) and _looks_like_file_exists(ex.message):
                raise FileExistsOnServer(ex.message, ex.status_code) from ex
            raise
        info = data.get("d") or {}
        server_relative = str(
            info.get("ServerRelativeUrl")
            or f"{str(folder_server_relative or '').rstrip('/')}/{name}"
        )
        return {
            "server_relative_url": server_relative,
            "url": absolute_url(self.site_url, server_relative),
        }

    # -- writes -----------------------------------------------------------
    def ensure_user(self, login_or_email: str) -> int:
        value = str(login_or_email or "").strip()
        if not value:
            raise ValueError("A login name or e-mail address is required")
        if "|" not in value and "@" not in value:
            value = self.search_user(value)
        elif "|" not in value:
            value = f"i:0#.f|membership|{value}"
        data = self._post_json("/_api/web/ensureuser", {"logonName": value})
        return int((data.get("d") or {}).get("Id") or 0)

    def search_user(self, name: str) -> str:
        query = {
            "queryParams": {
                "__metadata": {"type": "SP.UI.ApplicationPages.ClientPeoplePickerQueryParameters"},
                "QueryString": name,
                "AllowEmailAddresses": True,
                "AllowMultipleEntities": False,
                "AllUrlZones": False,
                "MaximumEntitySuggestions": 10,
                "PrincipalSource": 15,
                "PrincipalType": 1,
            }
        }
        data = self._post_json(
            "/_api/SP.UI.ApplicationPages.ClientPeoplePickerWebServiceInterface.clientPeoplePickerSearchUser",
            query,
        )
        raw = (data.get("d") or {}).get("ClientPeoplePickerSearchUser") or "[]"
        matches = [entry for entry in json.loads(raw) if entry.get("Key")]
        target = " ".join(name.split()).lower()
        exact = [entry for entry in matches if " ".join(str(entry.get("DisplayText", "")).split()).lower() == target]
        chosen = exact if exact else matches
        if len(chosen) != 1:
            found = ", ".join(str(entry.get("DisplayText")) for entry in matches[:5]) or "no matches"
            raise ValueError(f"Cannot resolve person '{name}' ({found}). Enter their e-mail address instead.")
        return str(chosen[0]["Key"])

    def create_item(self, payload: dict, content_type_id: str | None = None) -> dict:
        info = self.get_list_info()
        entity = info.get("ListItemEntityTypeFullName")
        if not entity:
            raise SharePointError("The list did not report ListItemEntityTypeFullName")
        body: dict = {"__metadata": {"type": entity}}
        content_type = content_type_id or self.content_type_id
        if content_type:
            body["ContentTypeId"] = content_type
        body.update(payload or {})
        data = self._post_json(f"{self._list_path()}/items", body)
        return data.get("d") or {}

    def update_item(self, item_id: int, payload: dict, etag: str = "*") -> None:
        info = self.get_list_info()
        entity = info.get("ListItemEntityTypeFullName")
        if not entity:
            raise SharePointError("The list did not report ListItemEntityTypeFullName")
        body: dict = {"__metadata": {"type": entity}}
        body.update(payload or {})
        headers = {
            DIGEST_HEADER: self._digest(),
            "X-HTTP-Method": "MERGE",
            "IF-MATCH": etag or "*",
        }
        self._request(
            "POST",
            f"{self._list_path()}/items({int(item_id)})",
            data=json.dumps(body, ensure_ascii=False),
            headers=headers,
        )

    def add_attachment(self, item_id: int, file_path: str | Path) -> dict:
        source = Path(file_path)
        name = source.name
        encoded = quote(name.replace("'", "''"), safe="")
        path = f"{self._list_path()}/items({int(item_id)})/AttachmentFiles/add(FileName='{encoded}')"
        headers = {DIGEST_HEADER: self._digest(), "Content-Type": "application/octet-stream"}
        data = self._json("POST", path, data=source.read_bytes(), headers=headers)
        return data.get("d") or {}

    def download_file(self, server_relative_or_absolute_url: str, dest_path: str | Path) -> Path:
        target = str(server_relative_or_absolute_url or "").strip()
        if not target:
            raise SharePointError("A file URL is required")
        if target.lower().startswith(("http://", "https://")):
            parts = urlparse(target)
            target = parts.path or ""
        if "/:w:/r/" in target or "/:w:/" in target:
            raise SharePointError(
                "SharePoint sharing links (/:w:/r/) are not supported; use the server-relative URL"
            )
        if not target.startswith("/"):
            raise SharePointError(f"Not a server-relative URL: {server_relative_or_absolute_url}")
        escaped = target.replace("'", "''")
        path = f"/_api/web/GetFileByServerRelativeUrl('{escaped}')/$value"
        response = self._request("GET", path, headers={"Accept": "application/octet-stream"})
        destination = Path(dest_path)
        destination.parent.mkdir(parents=True, exist_ok=True)
        destination.write_bytes(response.content)
        return destination

    def item_urls(self, item_id: int) -> dict:
        info = self.get_list_info()
        parts = urlparse(self.site_url)
        host = f"{parts.scheme}://{parts.netloc}"
        title = quote(str(info.get("Title") or "APE Parts List"))
        display = quote(info.get("DefaultDisplayFormUrl") or "", safe="/%") or f"/Lists/{title}/DispForm.aspx"
        edit = quote(info.get("DefaultEditFormUrl") or "", safe="/%") or f"/Lists/{title}/EditForm.aspx"
        return {
            "view_url": f"{host}{display}?ID={int(item_id)}",
            "edit_url": f"{host}{edit}?ID={int(item_id)}",
        }

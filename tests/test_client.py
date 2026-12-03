import json
import re

import pytest
import responses

from app.sharepoint.client import (
    AuthExpired,
    FileExistsOnServer,
    PreconditionFailed,
    SharePointClient,
    SharePointError,
    absolute_url,
)

SITE = "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE"
LIST_ID = "2D09B75A-DDCA-4B09-9904-6E879BB6B543"
CONTENT_TYPE_ID = "0x01002DC6AE561B28234C85DBA8FE685A143A"
API = f"{SITE}/_api"
LIST_PATH = f"{API}/web/lists(guid'{LIST_ID}')"
LIST_INFO = {
    "Title": "APE Parts List",
    "ListItemEntityTypeFullName": "SP.Data.APE_x0020_Parts_x0020_ListListItem",
    "DefaultDisplayFormUrl": "/sites/RNOAPE/Lists/APE%20Parts%20List/DispForm.aspx",
    "DefaultEditFormUrl": "/sites/RNOAPE/Lists/APE%20Parts%20List/EditForm.aspx",
    "DefaultNewFormUrl": "/sites/RNOAPE/Lists/APE%20Parts%20List/NewForm.aspx",
    "ParentWebUrl": "/sites/RNOAPE",
    "EnableAttachments": True,
}
DIGEST_BODY = {
    "d": {
        "GetContextWebInformation": {
            "FormDigestValue": "digest-value",
            "FormDigestTimeoutSeconds": 1800,
        }
    }
}


def _client(**kwargs):
    return SharePointClient(
        SITE,
        LIST_ID,
        {"FedAuth": "session", "rtFa": "rtfa"},
        content_type_id=CONTENT_TYPE_ID,
        **kwargs,
    )


def _add_digest():
    responses.add(responses.POST, f"{API}/contextinfo", json=DIGEST_BODY, status=200)


def _add_list_info():
    responses.add(
        responses.GET,
        re.compile(re.escape(f"{LIST_PATH}?") + ".*"),
        json={"d": LIST_INFO},
        status=200,
    )


@responses.activate
def test_digest_is_cached():
    _add_digest()
    _add_list_info()
    responses.add(responses.POST, f"{LIST_PATH}/items", json={"d": {"Id": 1}}, status=201)
    client = _client()
    client.create_item({"Title": "One"})
    client.create_item({"Title": "Two"})
    digest_calls = [call for call in responses.calls if call.request.url.endswith("/contextinfo")]
    assert len(digest_calls) == 1


@responses.activate
def test_create_item_uses_entity_type_and_digest():
    _add_digest()
    _add_list_info()
    responses.add(responses.POST, f"{LIST_PATH}/items", json={"d": {"Id": 7}}, status=201)
    client = _client()
    created = client.create_item({"Title": "Bracket"})
    assert created == {"Id": 7}
    request = responses.calls[-1].request
    body = json.loads(request.body)
    assert body["__metadata"]["type"] == LIST_INFO["ListItemEntityTypeFullName"]
    assert body["ContentTypeId"] == CONTENT_TYPE_ID
    assert body["Title"] == "Bracket"
    assert request.headers["X-RequestDigest"] == "digest-value"


@responses.activate
def test_unauthorized_raises_auth_expired():
    responses.add(responses.GET, f"{API}/web/currentuser", status=401)
    with pytest.raises(AuthExpired):
        _client().current_user()


@responses.activate
def test_redirect_to_login_raises_auth_expired():
    responses.add(
        responses.GET,
        f"{API}/web/currentuser",
        status=302,
        headers={"Location": "https://login.microsoftonline.com/common/oauth2/authorize"},
    )
    with pytest.raises(AuthExpired):
        _client().current_user()


@responses.activate
def test_sharepoint_error_carries_message():
    responses.add(
        responses.GET,
        f"{API}/web/currentuser",
        status=400,
        json={"error": {"code": "-1, Microsoft.SharePoint.Client.InvalidClientQueryException",
                        "message": {"value": "The field does not exist."}}},
    )
    with pytest.raises(SharePointError) as info:
        _client().current_user()
    assert info.value.status_code == 400
    assert "The field does not exist." in str(info.value)


@responses.activate
def test_add_attachment_encodes_file_name(tmp_path):
    _add_digest()
    source = tmp_path / "Bob's part 1.txt"
    source.write_text("payload", encoding="utf-8")
    pattern = re.compile(re.escape(f"{LIST_PATH}/items(5)/AttachmentFiles/add(FileName='") + ".*")
    responses.add(responses.POST, pattern, json={"d": {"FileName": "Bob's part 1.txt"}}, status=200)
    _client().add_attachment(5, source)
    url = responses.calls[-1].request.url
    assert "FileName='Bob%27%27s%20part%201.txt'" in url
    assert responses.calls[-1].request.body == b"payload"


@responses.activate
def test_ensure_user_prefixes_membership_claim():
    _add_digest()
    responses.add(responses.POST, f"{API}/web/ensureuser", json={"d": {"Id": 12}}, status=200)
    client = _client()
    assert client.ensure_user("someone@hamiltoncompany.com") == 12
    assert json.loads(responses.calls[-1].request.body)["logonName"] == (
        "i:0#.f|membership|someone@hamiltoncompany.com"
    )
    assert client.ensure_user("i:0#.w|domain\\user") == 12
    assert json.loads(responses.calls[-1].request.body)["logonName"] == "i:0#.w|domain\\user"


@responses.activate
def test_item_urls_use_display_form():
    _add_list_info()
    urls = _client().item_urls(42)
    assert urls["view_url"] == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Lists/APE%20Parts%20List/DispForm.aspx?ID=42"
    )
    assert urls["edit_url"] == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Lists/APE%20Parts%20List/EditForm.aspx?ID=42"
    )


@responses.activate
def test_get_fields_filters_hidden_and_readonly():
    _add_list_info()
    responses.add(
        responses.GET,
        re.compile(re.escape(f"{LIST_PATH}/contenttypes('") + ".*"),
        json={
            "d": {
                "results": [
                    {"InternalName": "Title", "EntityPropertyName": "Title", "Title": "Title",
                     "TypeAsString": "Text", "Required": True, "Hidden": False,
                     "ReadOnlyField": False, "MaxLength": 255, "SchemaXml": "<Field/>"},
                    {"InternalName": "ContentType", "EntityPropertyName": "ContentType",
                     "Title": "Content Type", "TypeAsString": "Computed", "Hidden": False,
                     "ReadOnlyField": True},
                    {"InternalName": "Attachments", "EntityPropertyName": "Attachments",
                     "Title": "Attachments", "TypeAsString": "Attachments", "Hidden": False,
                     "ReadOnlyField": False},
                    {"InternalName": "Secret", "EntityPropertyName": "Secret", "Title": "Secret",
                     "TypeAsString": "Text", "Hidden": True, "ReadOnlyField": False},
                ]
            }
        },
        status=200,
    )
    fields = _client().get_fields(CONTENT_TYPE_ID)
    assert [item["InternalName"] for item in fields] == ["Title"]
    assert "SchemaXml" not in fields[0]


@responses.activate
def test_list_lookups_follows_next_and_parses_values():
    first = {
        "d": {
            "results": [
                {
                    "Id": 1,
                    "Device": {"results": ["Carrier", "Custom Rig"]},
                    "Applications_x0020_Specialist": {
                        "results": [
                            {
                                "Title": "Anthony Zunino",
                                "Name": "i:0#.f|membership|anthony.zunino@hamiltoncompany.com",
                            }
                        ]
                    },
                }
            ],
            "__next": f"{LIST_PATH}/items?$skiptoken=abc",
        }
    }
    second = {
        "d": {
            "results": [
                {
                    "Id": 2,
                    "Device": {"results": ["Carrier"]},
                    "Applications_x0020_Specialist": {
                        "Title": "Samin Chowdhury",
                        "Name": "i:0#.f|membership|samin.chowdhury@hamiltoncompany.com",
                    },
                }
            ]
        }
    }
    pattern = re.compile(re.escape(f"{LIST_PATH}/items?") + ".*")
    responses.add(responses.GET, pattern, json=first, status=200)
    responses.add(responses.GET, pattern, json=second, status=200)
    data = _client().list_lookups(["Device"], ["Applications_x0020_Specialist"])
    assert data["choices"]["Device"] == {"Carrier": 2, "Custom Rig": 1}
    assert data["people"] == {
        "Anthony Zunino": "anthony.zunino@hamiltoncompany.com",
        "Samin Chowdhury": "samin.chowdhury@hamiltoncompany.com",
    }
    assert len(responses.calls) == 2
    first_url = responses.calls[0].request.url
    assert "%24expand=Applications_x0020_Specialist" in first_url
    assert "Applications_x0020_Specialist%2FName" in first_url
    assert "%24top=5000" in first_url
    second_url = responses.calls[1].request.url
    assert "$skiptoken=abc" in second_url
    assert second_url.count("%24select") == 0


@responses.activate
def test_find_items_follows_next_and_sends_top():
    first = {
        "d": {
            "results": [{"Id": 1}],
            "__next": f"{LIST_PATH}/items?$skiptoken=page2",
        }
    }
    second = {"d": {"results": [{"Id": 2}]}}
    pattern = re.compile(re.escape(f"{LIST_PATH}/items?") + ".*")
    responses.add(responses.GET, pattern, json=first, status=200)
    responses.add(responses.GET, pattern, json=second, status=200)
    items = _client().find_items("Id gt 0", select=("Id", "Title"))
    assert [item["Id"] for item in items] == [1, 2]
    first_url = responses.calls[0].request.url
    assert "%24top=5000" in first_url
    assert "%24filter=Id+gt+0" in first_url
    second_url = responses.calls[1].request.url
    assert "$skiptoken=page2" in second_url
    assert second_url.count("%24filter") == 0


@responses.activate
def test_update_item_sends_merge_with_etag():
    _add_digest()
    _add_list_info()
    responses.add(responses.POST, f"{LIST_PATH}/items(9)", status=204)
    _client().update_item(9, {"Quantity": 14}, etag='"3"')
    request = responses.calls[-1].request
    assert request.headers["X-HTTP-Method"] == "MERGE"
    assert request.headers["IF-MATCH"] == '"3"'
    assert request.headers["X-RequestDigest"] == "digest-value"
    body = json.loads(request.body)
    assert body["__metadata"]["type"] == LIST_INFO["ListItemEntityTypeFullName"]
    assert body["Quantity"] == 14


@responses.activate
def test_update_item_raises_precondition_failed():
    _add_digest()
    _add_list_info()
    responses.add(
        responses.POST,
        f"{LIST_PATH}/items(9)",
        status=412,
        json={"error": {"message": {"value": "The item was updated by someone else."}}},
    )
    with pytest.raises(PreconditionFailed) as info:
        _client().update_item(9, {"Quantity": 14}, etag='"3"')
    assert info.value.status_code == 412
    assert "updated by someone else" in str(info.value)


@responses.activate
def test_find_part_numbers_escapes_quotes_and_falls_back():
    pattern = re.compile(re.escape(f"{LIST_PATH}/items?") + ".*")
    responses.add(
        responses.GET,
        pattern,
        status=400,
        json={"error": {"message": {"value": "The function substringof is not supported."}}},
    )
    responses.add(
        responses.GET,
        pattern,
        status=200,
        json={
            "d": {
                "results": [
                    {
                        "Id": 4,
                        "Title": "Bracket",
                        "Part_x0020_Number": "SK-1'00",
                        "Quantity": 3,
                        "ReleaseStatus": "New Custom",
                    }
                ]
            }
        },
    )
    items = _client().find_part_numbers(["SK-1'00", "  "])
    assert [item["Id"] for item in items] == [4]
    assert len(responses.calls) == 2
    first_url = responses.calls[0].request.url
    assert "SK-1%27%2700" in first_url
    assert "substringof" in first_url
    assert "substringof" not in responses.calls[1].request.url


@responses.activate
def test_find_part_numbers_dedupes_items():
    pattern = re.compile(re.escape(f"{LIST_PATH}/items?") + ".*")
    item = {
        "Id": 4,
        "Title": "Bracket",
        "Part_x0020_Number": "SK-100",
        "Quantity": 3,
        "ReleaseStatus": "New Custom",
    }
    responses.add(responses.GET, pattern, json={"d": {"results": [item]}}, status=200)
    responses.add(responses.GET, pattern, json={"d": {"results": [item]}}, status=200)
    items = _client().find_part_numbers(["SK-100", "SK-10"])
    assert [entry["Id"] for entry in items] == [4]
    assert len(responses.calls) == 2


def test_absolute_url_quotes_spaces_and_keeps_slashes():
    assert absolute_url(
        SITE, "/sites/RNOAPE/Project Database/03 - Applications/0202776-005.pkg"
    ) == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/"
        "03%20-%20Applications/0202776-005.pkg"
    )


@responses.activate
def test_list_folders_excludes_forms_and_sorts():
    responses.add(
        responses.GET,
        f"{API}/web/GetFolderByServerRelativePath(decodedurl='/sites/RNOAPE/Project%20Database/Genentech')"
        "/Folders?$select=Name",
        json={
            "d": {
                "results": [
                    {"Name": "Forms"},
                    {"Name": "03 - Applications and Technical Documents"},
                    {"Name": "01 - Kickoff"},
                ]
            }
        },
        status=200,
    )
    names = _client().list_folders("/sites/RNOAPE/Project Database/Genentech")
    assert names == ["01 - Kickoff", "03 - Applications and Technical Documents"]


@responses.activate
def test_ensure_folder_creates_only_missing_segments():
    _add_digest()
    base = "/sites/RNOAPE/Project%20Database"
    parent = f"{base}/Genentech"
    target = f"{parent}/03%20-%20Applications%20and%20Technical%20Documents"

    def add_exists(path, value):
        responses.add(
            responses.GET,
            f"{API}/web/GetFolderByServerRelativePath(decodedurl='{path}')?$select=Exists",
            json={"d": {"Exists": value}},
            status=200,
        )

    add_exists(target, False)
    add_exists(parent, False)
    add_exists(base, True)
    responses.add(responses.POST, f"{API}/web/folders", json={"d": {}}, status=201)
    responses.add(responses.POST, f"{API}/web/folders", json={"d": {}}, status=201)
    result = _client().ensure_folder(
        "/sites/RNOAPE/Project Database/Genentech/03 - Applications and Technical Documents"
    )
    assert result == (
        "/sites/RNOAPE/Project Database/Genentech/03 - Applications and Technical Documents"
    )
    created = [
        json.loads(call.request.body)["ServerRelativeUrl"]
        for call in responses.calls
        if call.request.url.endswith("/web/folders")
    ]
    assert created == [
        "/sites/RNOAPE/Project Database/Genentech",
        "/sites/RNOAPE/Project Database/Genentech/03 - Applications and Technical Documents",
    ]


@responses.activate
def test_ensure_folder_skips_an_existing_folder():
    _add_digest()
    responses.add(
        responses.GET,
        f"{API}/web/GetFolderByServerRelativePath(decodedurl='/sites/RNOAPE/Project%20Database/Genentech')"
        "?$select=Exists",
        json={"d": {"Exists": True}},
        status=200,
    )
    assert _client().ensure_folder("/sites/RNOAPE/Project Database/Genentech") == (
        "/sites/RNOAPE/Project Database/Genentech"
    )
    assert not [call for call in responses.calls if call.request.url.endswith("/web/folders")]


@responses.activate
def test_upload_file_posts_bytes_with_overwrite_flag(tmp_path):
    _add_digest()
    source = tmp_path / "0202776-005.pkg"
    source.write_bytes(b"payload")
    folder = "/sites/RNOAPE/Project Database/Genentech/03 - Applications and Technical Documents"
    pattern = re.compile(
        re.escape(f"{API}/web/GetFolderByServerRelativePath(decodedurl='") + ".*"
    )
    responses.add(
        responses.POST,
        pattern,
        json={
            "d": {
                "ServerRelativeUrl": (
                    "/sites/RNOAPE/Project Database/Genentech/"
                    "03 - Applications and Technical Documents/0202776-005.pkg"
                )
            }
        },
        status=200,
    )
    info = _client().upload_file(folder, source, overwrite=True)
    request = responses.calls[-1].request
    assert "AddUsingPath(decodedurl='0202776-005.pkg',overwrite=true)" in request.url
    assert request.headers["Content-Type"] == "application/octet-stream"
    assert request.headers["X-RequestDigest"] == "digest-value"
    assert request.body == b"payload"
    assert info["server_relative_url"].endswith("/0202776-005.pkg")
    assert info["url"] == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Genentech/"
        "03%20-%20Applications%20and%20Technical%20Documents/0202776-005.pkg"
    )


@responses.activate
def test_upload_file_raises_file_exists_on_server(tmp_path):
    _add_digest()
    source = tmp_path / "0202776-005.pkg"
    source.write_bytes(b"payload")
    pattern = re.compile(
        re.escape(f"{API}/web/GetFolderByServerRelativePath(decodedurl='") + ".*"
    )
    responses.add(
        responses.POST,
        pattern,
        status=409,
        json={
            "error": {
                "message": {"value": "The file 0202776-005.pkg already exists."}
            }
        },
    )
    with pytest.raises(FileExistsOnServer) as info:
        _client().upload_file("/sites/RNOAPE/Project Database/Genentech", source)
    assert info.value.status_code == 409
    assert "already exists" in str(info.value)

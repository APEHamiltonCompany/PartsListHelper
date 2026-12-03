import sys
import types
from pathlib import Path

import openpyxl
import pytest

import main
from app import outlook, parts_request
from app import project_context as pc
from app.ui.controller import WizardController

REAL_TEMPLATE = Path(parts_request.TEMPLATE_PATH)
HEADERS = ["SO", "Requestor", "Product number", "Product name", "Quantity", "Date Required", "Status"]


def _template(path):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.title = "Sheet1"
    sheet["A1"] = "SO-XXXXXXX "
    sheet["C1"] = "Customer:"
    sheet["D1"] = "CUSTOMERNAME"
    sheet["F1"] = "WO Firm Date:"
    sheet["G1"] = "DATE"
    for index, value in enumerate(HEADERS, start=1):
        sheet.cell(2, index, value)
    validation = workbook.create_sheet("ValidationS")
    for row, value in enumerate(parts_request.REQUESTORS, start=1):
        validation.cell(row, 1, value)
    for row, value in enumerate(parts_request.STATUSES, start=1):
        validation.cell(row, 2, value)
    workbook.save(str(path))
    return path


def _so_cpr():
    return {
        "so_lines": [
            {
                "row": 2,
                "product_number": "SK-100",
                "product_name": "Bracket",
                "quantity": 2,
                "line_number": 1,
                "so_file": "SO-100001.xlsx",
            },
            {
                "row": 3,
                "product_number": "FREIGHT",
                "product_name": "Freight charge",
                "quantity": 1,
                "line_number": 2,
                "so_file": "SO-100001.xlsx",
            },
            {
                "row": 4,
                "product_number": "SK-200",
                "product_name": "Clamp",
                "quantity": 1,
                "line_number": 3,
                "so_file": "SO-100001.xlsx",
            },
            {
                "row": 5,
                "product_number": "INST-1",
                "product_name": "Hamilton STAR instrument",
                "quantity": 1,
                "line_number": 4,
                "so_file": "SO-100002.xlsx",
            },
            {
                "row": 6,
                "product_number": "SK-300",
                "product_name": "Shim",
                "quantity": 0,
                "line_number": 5,
                "so_file": "SO-100002.xlsx",
            },
            {
                "row": 7,
                "product_number": "02012345",
                "product_name": "Tubing",
                "quantity": 3,
                "line_number": 6,
                "so_file": "SO-100002.xlsx",
            },
        ],
        "check": {
            "rows": [
                {
                    "cpr_sk_pn": "SK-100",
                    "cpr_part_name": "Bracket",
                    "so_product_number": "SK-100",
                    "so_row": 2,
                }
            ]
        },
    }


def test_candidate_rows_suggestions_and_so_detection():
    rows = parts_request.candidate_rows(_so_cpr(), {"so": ["SO-100001"], "ape_sheet": {"ae": "Ann"}})
    by_number = {row["product_number"]: row for row in rows}
    assert by_number["02012345"]["selected"] is True
    assert by_number["02012345"]["reason"] == "020 part, usually needed for testing"
    assert by_number["SK-100"]["selected"] is False
    assert by_number["SK-100"]["custom"] is True
    assert by_number["SK-100"]["reason"] == "CPR custom part"
    assert by_number["FREIGHT"]["selected"] is False
    assert by_number["SK-200"]["selected"] is False
    assert by_number["INST-1"]["selected"] is False
    assert by_number["SK-300"]["selected"] is False
    assert by_number["SK-300"]["reason"] == "The sales order quantity is zero"
    assert by_number["SK-100"]["so"] == "SO-100001"
    assert by_number["INST-1"]["so"] == "SO-100002"
    assert by_number["SK-100"]["key"] == "SO-100001|1|SK-100"
    assert by_number["SK-100"]["qty"] == 2
    assert by_number["SK-100"]["status"] == ""
    assert by_number["SK-100"]["requestor"] == "AE"


def test_candidate_rows_prefills_the_test_date():
    rows = parts_request.candidate_rows(
        _so_cpr(), {"so": ["SO-100001"], "dates": {"test": "2026-12-15"}}
    )
    assert {row["date_required"] for row in rows} == {"2026-12-15"}


def test_test_date_reads_the_project_dates():
    assert parts_request.test_date({"dates": {"test": " 2026-12-15 "}}) == "2026-12-15"
    assert parts_request.test_date({"dates": {}}) == ""
    assert parts_request.test_date({}) == ""
    assert parts_request.test_date(None) == ""


def test_is_020():
    assert parts_request.is_020("02012345") is True
    assert parts_request.is_020(" 02012345 ") is True
    assert parts_request.is_020("SK-100") is False
    assert parts_request.is_020("") is False
    assert parts_request.is_020(None) is False


def test_candidate_rows_default_requestor_without_an_ae():
    rows = parts_request.candidate_rows(_so_cpr(), {"so": ["SO-100001"], "ape_sheet": {"me": "Max"}})
    assert {row["requestor"] for row in rows} == {"ME"}


def test_candidate_rows_falls_back_to_the_project_so():
    so_cpr = {"so_lines": [{"row": 2, "product_number": "SK-100", "product_name": "Bracket", "quantity": 1}]}
    rows = parts_request.candidate_rows(so_cpr, {"so": ["SO-100009"]})
    assert rows[0]["so"] == "SO-100009"
    assert rows[0]["key"] == "SO-100009|2|SK-100"


def test_merge_saved_round_trip_and_removed_rows():
    rows = parts_request.candidate_rows(_so_cpr(), {"so": ["SO-100001"]})
    saved = {
        "rows": [
            {"key": "SO-100001|1|SK-100", "selected": False, "qty": 1, "requestor": "PM", "date_required": "2026-01-05", "status": "Requested"},
            {"key": "SO-100001|9|GONE", "selected": True, "qty": 1},
        ]
    }
    merged, removed = parts_request.merge_saved(rows, saved)
    first = next(row for row in merged if row["key"] == "SO-100001|1|SK-100")
    assert first["selected"] is False
    assert first["qty"] == 1
    assert first["requestor"] == "PM"
    assert first["date_required"] == "2026-01-05"
    assert first["status"] == "Requested"
    assert [row["key"] for row in removed] == ["SO-100001|9|GONE"]
    assert len(merged) == len(rows)


def test_merge_saved_keeps_the_test_date_when_the_saved_date_is_blank():
    rows = parts_request.candidate_rows(
        _so_cpr(), {"so": ["SO-100001"], "dates": {"test": "2026-12-15"}}
    )
    saved = {
        "rows": [
            {"key": "SO-100001|1|SK-100", "date_required": ""},
            {"key": "SO-100001|3|SK-200", "date_required": "2026-01-05"},
        ]
    }
    merged, _removed = parts_request.merge_saved(rows, saved)
    by_key = {row["key"]: row for row in merged}
    assert by_key["SO-100001|1|SK-100"]["date_required"] == "2026-12-15"
    assert by_key["SO-100001|3|SK-200"]["date_required"] == "2026-01-05"


def test_validate_rejects_bad_quantities_and_choices():
    rows = [
        {"key": "a", "selected": True, "product_number": "SK-100", "qty": 3, "so_qty": 2, "requestor": "AE", "status": "Pre-request", "date_required": "2026-01-05"},
        {"key": "b", "selected": True, "product_number": "SK-200", "qty": 0, "so_qty": 2, "requestor": "AE", "status": "Pre-request", "date_required": "2026-01-05"},
        {"key": "c", "selected": True, "product_number": "SK-300", "qty": 1, "so_qty": 2, "requestor": "AE", "status": "Bogus", "date_required": "2026-01-05"},
        {"key": "d", "selected": False, "product_number": "SK-400", "qty": 0, "so_qty": 0, "requestor": "", "status": "", "date_required": ""},
    ]
    problems = parts_request.validate(rows)
    assert any("SK-100" in item and "cannot exceed" in item for item in problems)
    assert any("SK-200" in item and "1 or more" in item for item in problems)
    assert not any("status" in item for item in problems)
    assert not any("SK-400" in item for item in problems)


def test_output_name():
    assert parts_request.output_name(["SO-122690"]) == "PartsRequestSO-122690.xlsx"
    assert parts_request.output_name(["SO-123"]) == "PartsRequestSO-123.xlsx"
    assert parts_request.output_name(["123456"]) == "PartsRequestSO-123456.xlsx"
    assert parts_request.output_name([]) == "PartsRequest.xlsx"


def test_write_workbook_fills_the_template(tmp_path):
    template = _template(tmp_path / "template.xlsx")
    dest = tmp_path / "PartsRequestSO-100001.xlsx"
    rows = [
        {"selected": True, "so": "SO-100001", "requestor": "AE", "product_number": "SK-100", "product_name": "Bracket", "qty": 2, "date_required": "2026-01-05", "status": "Pre-request"},
        {"selected": False, "so": "SO-100001", "requestor": "ME", "product_number": "SK-200", "product_name": "Clamp", "qty": 1, "date_required": "", "status": "Requested"},
        {"selected": True, "so": "SO-100001", "requestor": "PM", "product_number": "SK-300", "product_name": "Shim", "qty": 1, "date_required": "With custom parts", "status": "In Lab"},
    ]
    header = {"so": "SO-100001", "customer": "Acme", "wo_firm_date": "2026-02-01"}
    parts_request.write_workbook(template, dest, rows, header)
    workbook = openpyxl.load_workbook(dest)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A1"].value == "SO-100001"
        assert sheet["D1"].value == "Acme"
        assert sheet["G1"].value.date().isoformat() == "2026-02-01"
        assert [sheet.cell(3, column).value for column in range(1, 8)] == [
            "SO-100001", "AE", "SK-100", "Bracket", 2, "2026-01-05", "Pre-request",
        ]
        assert [sheet.cell(4, column).value for column in range(1, 8)] == [
            "SO-100001", "PM", "SK-300", "Shim", 1, "With custom parts", "In Lab",
        ]
        assert sheet.cell(5, 1).value is None
        validations = {
            item.formula1: str(item.sqref)
            for item in sheet.data_validations.dataValidation
        }
        assert validations[parts_request.REQUESTOR_FORMULA] == "B3:B4"
        assert validations[parts_request.STATUS_FORMULA] == "G3:G4"
    finally:
        workbook.close()


def test_write_workbook_leaves_a_blank_status_and_wo_date_empty(tmp_path):
    template = _template(tmp_path / "template.xlsx")
    dest = tmp_path / "PartsRequestSO-100001.xlsx"
    rows = [
        {"selected": True, "so": "SO-100001", "requestor": "AE", "product_number": "02012345", "product_name": "Tubing", "qty": 1, "date_required": "2026-12-15", "status": ""},
    ]
    parts_request.write_workbook(template, dest, rows, {"so": "SO-100001", "wo_firm_date": ""})
    workbook = openpyxl.load_workbook(dest)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["G1"].value is None
        assert sheet.cell(3, 7).value is None
    finally:
        workbook.close()


def test_write_workbook_refuses_to_overwrite(tmp_path):
    template = _template(tmp_path / "template.xlsx")
    dest = tmp_path / "PartsRequestSO-100001.xlsx"
    dest.write_bytes(b"existing")
    with pytest.raises(FileExistsError):
        parts_request.write_workbook(template, dest, [], {"so": "SO-100001"})
    parts_request.write_workbook(template, dest, [], {"so": "SO-100001"}, overwrite=True)
    assert dest.read_bytes() != b"existing"


def test_write_workbook_needs_the_template(tmp_path):
    with pytest.raises(FileNotFoundError):
        parts_request.write_workbook(
            tmp_path / "missing.xlsx", tmp_path / "out.xlsx", [], {}
        )


@pytest.mark.skipif(not REAL_TEMPLATE.is_file(), reason="real template not available")
def test_write_workbook_from_the_real_template(tmp_path):
    dest = tmp_path / "PartsRequestSO-999999.xlsx"
    rows = [
        {"selected": True, "so": "SO-999999", "requestor": "AE", "product_number": "SK-100", "product_name": "Bracket", "qty": 2, "date_required": "2026-01-05", "status": "Pre-request"},
        {"selected": True, "so": "SO-999999", "requestor": "ME", "product_number": "SK-200", "product_name": "Clamp", "qty": 1, "date_required": "Upon instrument availability", "status": "In Lab"},
    ]
    header = {"so": "SO-999999", "customer": "Acme", "wo_firm_date": "2026-02-01"}
    parts_request.write_workbook(REAL_TEMPLATE, dest, rows, header)
    workbook = openpyxl.load_workbook(dest)
    try:
        sheet = workbook["Sheet1"]
        assert sheet["A1"].value == "SO-999999"
        assert sheet["D1"].value == "Acme"
        assert sheet["G1"].value.date().isoformat() == "2026-02-01"
        assert [sheet.cell(3, column).value for column in range(1, 8)] == [
            "SO-999999", "AE", "SK-100", "Bracket", 2, "2026-01-05", "Pre-request",
        ]
        assert [sheet.cell(4, column).value for column in range(1, 8)] == [
            "SO-999999", "ME", "SK-200", "Clamp", 1, "Upon instrument availability", "In Lab",
        ]
        validations = {
            item.formula1: str(item.sqref)
            for item in sheet.data_validations.dataValidation
        }
        assert validations[parts_request.REQUESTOR_FORMULA] == "B3:B4"
        assert validations[parts_request.STATUS_FORMULA] == "G3:G4"
    finally:
        workbook.close()


def test_save_and_load_request_round_trip(tmp_path):
    folder = tmp_path / "SO-100001"
    folder.mkdir()
    data = {
        "header": {"so": ["SO-100001"], "customer": "Acme"},
        "rows": [{"key": "SO-100001|1|SK-100", "selected": True, "qty": 2}],
        "revision": 2,
    }
    saved = parts_request.save_request(folder, data)
    assert saved["written_by"] == "PartsListHelper"
    loaded = parts_request.load_request(folder)
    assert loaded["rows"] == [{"key": "SO-100001|1|SK-100", "selected": True, "qty": 2}]
    assert loaded["header"]["customer"] == "Acme"
    assert loaded["revision"] == 2
    assert loaded["schema_version"] == 1


def test_load_request_without_a_file(tmp_path):
    assert parts_request.load_request(tmp_path) is None


def _email_request():
    return {
        "header": {"so": ["SO-100001", "SO-100002"]},
        "rows": [
            {"selected": True, "product_number": "SK-100", "product_name": "Bracket", "qty": 2, "date_required": "2026-01-05", "status": "Pre-request"},
            {"selected": False, "product_number": "SK-200", "product_name": "Clamp", "qty": 1, "date_required": "", "status": "Requested"},
        ],
        "sharepoint_url": "https://sp.example.com/PartsRequestSO-100001.xlsx",
    }


def test_email_fields_subject_and_recipients():
    project = {"customer": "Acme", "upper_level": "0207000", "description": "Widget", "level": "L2"}
    recipients = {
        "pc": "pc@example.com",
        "pm": "PM@example.com",
        "me": "me@example.com",
        "ae": "ME@example.com",
    }
    fields = parts_request.email_fields(project, _email_request(), recipients)
    assert fields["subject"] == "Parts Request- Acme| SO-100001, SO-100002 | 0207000 | Widget | L2"
    assert fields["to"] == ["pc@example.com", "PM@example.com"]
    assert fields["cc"] == ["me@example.com"]
    assert "&lt;Paste Sharepoint Link here&gt;" in fields["html_body"]
    assert "<table" not in fields["html_body"]
    assert "Bracket" not in fields["html_body"]


def test_email_fields_adds_fixed_recipients():
    recipients = {"pc": "pc@example.com", "pm": "pm@example.com", "me": "me@example.com"}
    fixed = {"to": ["Aman.Aman@hamiltoncompany.com", "PC@example.com"], "cc": ["x@example.com"]}
    fields = parts_request.email_fields({"customer": "Acme"}, _email_request(), recipients, fixed)
    assert fields["to"] == ["pc@example.com", "pm@example.com", "Aman.Aman@hamiltoncompany.com"]
    assert fields["cc"] == ["me@example.com", "x@example.com"]


def test_email_fields_updated_prefix_and_missing_segments():
    project = {"customer": "Acme", "upper_level": "", "description": "Widget", "level": "L2"}
    request = _email_request()
    request["revision"] = 2
    fields = parts_request.email_fields(project, request, {})
    assert fields["subject"] == "Updated Parts Request- Acme| SO-100001, SO-100002 | Widget | L2"
    assert fields["to"] == [] and fields["cc"] == []


def test_email_body_uses_link_placeholder_not_saved_paths():
    request = _email_request()
    request["local_path"] = r"C:\projects\PartsRequestSO-100001.xlsx"
    fields = parts_request.email_fields({"customer": "Acme"}, request, {})
    assert "PartsRequestSO-100001.xlsx" not in fields["html_body"]
    assert "<a href" not in fields["html_body"]
    assert parts_request.LINK_PLACEHOLDER == "<Paste Sharepoint Link here>"


def test_email_recipients_defaults_and_user_override(tmp_path, monkeypatch):
    from app import settings

    monkeypatch.setenv("APPDATA", str(tmp_path))
    defaults = settings.email_recipients("parts_request")
    assert defaults["to"] == ["Aman.Aman@hamiltoncompany.com"]
    assert defaults["cc"] == []
    (tmp_path / "PartsListHelper" / "config.yaml").write_text(
        "parts_request_to: [new.person@hamiltoncompany.com]\n", encoding="utf-8"
    )
    changed = settings.email_recipients("parts_request")
    assert changed["to"] == ["new.person@hamiltoncompany.com"]
    assert changed["cc"] == []


class _FakeMail:
    def __init__(self):
        self.To = ""
        self.CC = ""
        self.Subject = ""
        self.HTMLBody = "<html>signature</html>"
        self.displayed = 0
        self.sent = 0

    def Display(self):
        self.displayed += 1

    def Send(self):
        self.sent += 1


class _FakeApplication:
    def __init__(self, mail):
        self.mail = mail
        self.kind = None

    def CreateItem(self, kind):
        self.kind = kind
        return self.mail


def _inject_win32com(monkeypatch, dispatch):
    client = types.ModuleType("win32com.client")
    client.Dispatch = dispatch
    module = types.ModuleType("win32com")
    module.client = client
    monkeypatch.setitem(sys.modules, "win32com", module)
    monkeypatch.setitem(sys.modules, "win32com.client", client)


def test_open_draft_uses_outlook_and_never_sends(monkeypatch):
    mail = _FakeMail()
    application = _FakeApplication(mail)
    _inject_win32com(monkeypatch, lambda name: application)
    result = outlook.open_draft(
        ["pm@example.com"], ["me@example.com"], "Subject", "<p>Body</p>"
    )
    assert result == "outlook"
    assert application.kind == 0
    assert mail.displayed == 1
    assert mail.sent == 0
    assert mail.To == "pm@example.com"
    assert mail.CC == "me@example.com"
    assert mail.Subject == "Subject"
    assert mail.HTMLBody == "<p>Body</p><html>signature</html>"


def test_open_draft_falls_back_to_mailto(monkeypatch):
    opened = []
    monkeypatch.setattr(outlook.webbrowser, "open", lambda url: opened.append(url))

    def boom(name):
        raise RuntimeError("no outlook here")

    _inject_win32com(monkeypatch, boom)
    result = outlook.open_draft(
        ["pm@example.com"], ["me@example.com"], "Subject", "<p>Body</p>"
    )
    assert result == "mailto"
    assert len(opened) == 1
    assert opened[0].startswith("mailto:")
    assert "subject=Subject" in opened[0]
    assert "cc=me%40example.com" in opened[0]
    assert "body=Body" in opened[0]


class _FolderClient:
    def __init__(self, names):
        self.names = list(names)
        self.listed = []

    def list_folders(self, path):
        self.listed.append(path)
        return list(self.names)


def test_hardware_folder_resolution(tmp_path):
    folder = tmp_path / "SO-100001"
    folder.mkdir()
    link = (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Forms/AllItems.aspx"
        "?id=%2Fsites%2FRNOAPE%2FProject%20Database%2FHamilton%20Brazil%20-%20Glass%20Slide%20Carrier"
    )
    pc.save_project(folder, {"links": {"sharepoint": link}}, "test")
    client = _FolderClient(
        [
            "01 - Sales",
            "02 - Hardware and Design Documents",
            "03 - Applications and Technical Documents",
        ]
    )
    controller = WizardController(project_folder=folder, client_holder={"client": client})
    expected = (
        "/sites/RNOAPE/Project Database/Hamilton Brazil - Glass Slide Carrier"
        "/02 - Hardware and Design Documents"
    )
    assert controller.hardware_folder() == expected
    assert controller.hardware_folder() == expected
    assert client.listed == [
        "/sites/RNOAPE/Project Database/Hamilton Brazil - Glass Slide Carrier"
    ]


def test_hardware_folder_without_a_match(tmp_path):
    folder = tmp_path / "SO-100001"
    folder.mkdir()
    link = (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Forms/AllItems.aspx"
        "?id=%2Fsites%2FRNOAPE%2FProject%20Database%2FAcme"
    )
    pc.save_project(folder, {"links": {"sharepoint": link}}, "test")
    client = _FolderClient(["01 - Sales"])
    controller = WizardController(project_folder=folder, client_holder={"client": client})
    assert controller.hardware_folder() == ""


def _saved_project(tmp_path):
    folder = tmp_path / "SO-100001"
    folder.mkdir()
    pc.save_project(folder, {"customer": "Acme", "so": ["SO-100001"]}, "test")
    parts_request.save_request(
        folder,
        {"header": {"so": ["SO-100001"], "customer": "Acme"}, "rows": []},
    )
    return folder


def test_compose_email_opens_one_draft(tmp_path, monkeypatch):
    folder = _saved_project(tmp_path)
    calls = []

    def fake_open(to, cc, subject, html_body):
        calls.append(subject)
        return "outlook"

    monkeypatch.setattr(outlook, "open_draft", fake_open)
    code = main.main(["--compose-email", "testing", "--project-folder", str(folder)])
    assert code == 0
    assert len(calls) == 1
    assert calls[0].startswith("Parts Request- Acme")


def test_compose_email_without_a_saved_request(tmp_path):
    folder = tmp_path / "SO-100002"
    folder.mkdir()
    code = main.main(["--compose-email", "testing", "--project-folder", str(folder)])
    assert code == 2


def test_compose_email_requires_a_project_folder():
    assert main.main(["--compose-email", "testing"]) == 2

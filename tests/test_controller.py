import tkinter as tk
from pathlib import Path

import docx
import pytest

from app import project_context as pc
from app.field_map import build_context
from app.schema import load_schema
from app.settings import resource_path
from app.sharepoint.client import FileExistsOnServer, PreconditionFailed
from app.ui.controller import CLOSEOUT_FIELD_TITLES, WizardController
from test_check_runner import _make_cpr, _make_so

SAMPLE_SCHEMA = resource_path("config/sample_schema.json")


class FakeClient:
    """Records every call the controller makes against SharePoint."""

    def __init__(self):
        self.created = []
        self.attachments = []
        self.filters = []
        self.fail_on = set()
        self.fail_attachment = False
        self.next_id = 100
        self.part_numbers = []
        self.items = {}
        self.reads = []
        self.updates = []
        self.precondition_failures = 0
        self.lookups = []
        self.folders = []
        self.uploads = []
        self.fail_upload = ""
        self.existing_files = set()

    def current_user(self):
        return {"Email": "eng@example.com", "Title": "Engineer"}

    def get_fields(self, content_type_id=None):
        return []

    def find_items(self, filter_expr, select=("Id", "Title")):
        self.filters.append(filter_expr)
        return []

    def ensure_user(self, value):
        return 7

    def create_item(self, payload, content_type_id=None):
        if payload.get("Title") in self.fail_on:
            raise RuntimeError("boom")
        self.next_id += 1
        self.created.append(payload)
        return {"Id": self.next_id}

    def add_attachment(self, item_id, path):
        if self.fail_attachment:
            raise RuntimeError("upload failed")
        self.attachments.append((item_id, Path(path).name))
        return {}

    def ensure_folder(self, server_relative):
        self.folders.append(server_relative)
        return server_relative

    def upload_file(self, folder, local_path, overwrite=False):
        name = Path(local_path).name
        if self.fail_upload:
            raise RuntimeError(self.fail_upload)
        if name in self.existing_files and not overwrite:
            raise FileExistsOnServer(f"{name} already exists", 409)
        self.uploads.append((folder, name, overwrite))
        return {
            "server_relative_url": f"{folder}/{name}",
            "url": f"https://sp{folder}/{name}",
        }

    def item_urls(self, item_id):
        return {
            "view_url": f"https://sp/view/{item_id}",
            "edit_url": f"https://sp/edit/{item_id}",
        }

    def find_part_numbers(self, values):
        self.lookups.append(list(values))
        wanted = [str(value).strip().lower() for value in values if str(value).strip()]
        found = []
        for item in self.part_numbers:
            number = str(item.get("Part_x0020_Number") or "").lower()
            if any(value in number for value in wanted):
                found.append(item)
        return found

    def get_item(self, item_id, select=("Id",)):
        item = self.items[int(item_id)]
        self.reads.append(int(item_id))
        return {
            "Id": int(item_id),
            "Quantity": item.get("Quantity"),
            "ReleaseStatus": item.get("ReleaseStatus"),
            "__metadata": {"etag": f'"{len(self.reads)}"'},
        }

    def update_item(self, item_id, payload, etag="*"):
        if self.precondition_failures:
            self.precondition_failures -= 1
            raise PreconditionFailed("The item was updated by someone else.", 412)
        item = self.items[int(item_id)]
        item.update(payload)
        self.updates.append((int(item_id), dict(payload), etag))


def _controller(folder, dry_run=False, client=None):
    holder = {"client": client} if client is not None else {}
    controller = WizardController(
        project_folder=folder, dry_run=dry_run, client_holder=holder
    )
    controller.fields = load_schema(SAMPLE_SCHEMA)
    controller.schema_source = "sample"
    return controller


def _checked_project(tmp_path, dry_run=False, client=None):
    folder = tmp_path / "SO-123456"
    folder.mkdir(exist_ok=True)
    cpr = _make_cpr(tmp_path / "cpr.docx")
    so = _make_so(tmp_path / "so.xlsx")
    controller = _controller(folder, dry_run=dry_run, client=client)
    assert controller.select_files(cpr_path=cpr, so_path=so) == []
    controller.run_check()
    return folder, controller


def test_sharepoint_folder_falls_back_to_note_frontmatter(tmp_path):
    folder = tmp_path / "SO-281090"
    folder.mkdir()
    link = (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Forms/AllItems.aspx"
        "?id=%2Fsites%2FRNOAPE%2FProject%20Database%2FModerna%20%2D%20Workcell&viewid=abc"
    )
    (folder / "SO-281090.md").write_text(
        f"---\nproject_no: '0207782'\nso:\n- SO-281090\nsharepoint: '{link}'\n---\nbody\n",
        encoding="utf-8",
    )
    pc.save_project(folder, {"project_no": "0207782", "links": {}}, "test")
    controller = _controller(folder)
    controller.open_project(folder)
    assert controller.project["links"]["sharepoint"] == link
    assert controller.sharepoint_folder() == (
        "/sites/RNOAPE/Project Database/Moderna - Workcell/03 - Applications and Technical Documents"
    )


def test_gate_requires_a_check(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    controller = _controller(folder)
    state = controller.gate_state()
    assert state["cpr"] is None and state["so"] is None
    assert state["can_confirm"] is False
    assert controller.can_leave_gate() is False

    empty = tmp_path / "empty.docx"
    docx.Document().save(str(empty))
    errors = controller.select_files(cpr_path=empty)
    assert errors
    assert "no CPR custom-parts table" in errors[0]
    assert controller.pending_cpr is None

    cpr = _make_cpr(tmp_path / "cpr.docx")
    so = _make_so(tmp_path / "so.xlsx")
    assert controller.select_files(cpr_path=cpr, so_path=so) == []
    summary = controller.run_check()
    assert summary["rows"]
    assert controller.confirmed is True
    assert len(controller.parts()) == 2
    assert controller.can_leave_gate() is True


def test_gate_marks_a_changed_source(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    assert controller.gate_state()["can_confirm"] is True

    _make_cpr(tmp_path / "cpr.docx", rows=[["3", "Bracket", "APE-100", "SK-100", "10.5"]])
    state = controller.gate_state()
    assert state["cpr"]["status"] == "changed"
    assert state["so"]["status"] == "current"
    assert state["can_confirm"] is False
    assert controller.confirm_current() is False


def test_prefill_locks_and_repopulates(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    controller.prefill(part)
    title = part["fields"]["Title"]
    assert title["value"] == "Bracket"
    assert title["source"] == "cpr.part_name"
    assert title["locked_by_user"] is False

    controller.set_field(part["part_key"], "Title", "My bracket")
    assert part["fields"]["Title"]["locked_by_user"] is True
    assert part["fields"]["Title"]["source"] == "user"

    controller.prefill(part)
    assert part["fields"]["Title"]["value"] == "My bracket"

    part["flags"].append("cpr_changed")
    part["origin"]["cpr"]["part_name"] = "Bracket v2"
    controller.prefill(part)
    assert "cpr_changed" not in part["flags"]
    assert part["fields"]["Title"]["value"] == "My bracket"
    assert part["fields"]["Part_x0020_Description"]["value"] == "Bracket v2"


def test_suggest_files_leaves_them_unselected(tmp_path):
    folder, controller = _checked_project(tmp_path)
    (folder / "SK-100 bracket.pdf").write_bytes(b"%PDF-1.4")
    (folder / ".projectdata" / "SK-100 hidden.pdf").write_bytes(b"%PDF-1.4")
    part = next(
        item for item in controller.parts() if item["origin"]["cpr"]["sk_pn"] == "SK-100"
    )
    added = controller.suggest_files(part)
    names = [path.name for path in added]
    assert "SK-100 bracket.pdf" in names
    assert "SK-100 hidden.pdf" not in names
    entry = next(
        item for item in part["files"] if item["path"].endswith("SK-100 bracket.pdf")
    )
    assert entry["suggested"] is True
    assert entry["selected"] is False


def test_submit_uploads_files_and_links_them(tmp_path):
    folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    controller.client_holder["client"] = client
    parts = controller.parts()
    for part in parts:
        controller.prefill(part)
    base = "/sites/RNOAPE/PD/Genentech/03 - Apps"
    package = tmp_path / "0202776-005.pkg"
    package.write_bytes(b"payload")
    parts[0]["files"] = [
        {"path": str(package), "folder": base, "field": "Package_x0020_File", "selected": True},
        {"path": str(tmp_path / "skip.pkg"), "folder": base, "field": "Package_x0020_File", "selected": False},
        {"url": "https://example.com/x", "field": "Labware_x0020_Definition", "selected": True},
    ]
    results = controller.submit([part["part_key"] for part in parts])
    assert [result["ok"] for result in results] == [True, True]
    assert len(client.created) == 2
    assert client.created[0]["Title"] == "Bracket"
    assert client.uploads == [(base, "0202776-005.pkg", False)]
    assert client.attachments == []
    assert client.created[0]["Package_x0020_File"] == {
        "__metadata": {"type": "SP.FieldUrlValue"},
        "Url": f"https://sp{base}/0202776-005.pkg",
        "Description": "0202776-005.pkg",
    }
    assert client.created[0]["Labware_x0020_Definition"]["Url"] == "https://example.com/x"
    assert parts[0]["status"] == "submitted"
    assert parts[0]["sharepoint"]["view_url"] == "https://sp/view/101"
    assert parts[0]["sharepoint"]["edit_url"] == "https://sp/edit/101"
    assert results[0]["files"] == ["0202776-005.pkg", "x"]
    stored = pc.load_parts(folder)
    assert [part["status"] for part in stored["parts"]] == ["submitted", "submitted"]


def test_submit_failure_keeps_the_part_draft(tmp_path):
    folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    client.fail_on = {"Clamp"}
    controller.client_holder["client"] = client
    parts = controller.parts()
    for part in parts:
        controller.prefill(part)
    results = controller.submit([part["part_key"] for part in parts])
    assert results[0]["ok"] is True
    assert results[1]["ok"] is False
    assert "boom" in results[1]["error"]
    assert parts[0]["status"] == "submitted"
    assert parts[1]["status"] == "draft"
    assert "boom" in parts[1]["last_error"]
    stored = pc.load_parts(folder)
    assert [part["status"] for part in stored["parts"]] == ["submitted", "draft"]


def test_upload_failure_prevents_create_item(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    client.fail_upload = "server said no"
    controller.client_holder["client"] = client
    part = controller.parts()[0]
    controller.prefill(part)
    package = tmp_path / "0202776-005.pkg"
    package.write_bytes(b"payload")
    part["files"] = [
        {"path": str(package), "folder": "/sites/RNOAPE/PD/Genentech/03 - Apps",
         "field": "Package_x0020_File", "selected": True}
    ]
    results = controller.submit([part["part_key"]])
    assert results[0]["ok"] is False
    assert results[0]["error"] == "Upload 0202776-005.pkg failed: server said no"
    assert client.created == []
    assert part["status"] == "draft"
    assert "server said no" in part["last_error"]


def test_existing_file_needs_the_overwrite_flag(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    client.existing_files = {"0202776-005.pkg"}
    controller.client_holder["client"] = client
    part = controller.parts()[0]
    controller.prefill(part)
    package = tmp_path / "0202776-005.pkg"
    package.write_bytes(b"payload")
    base = "/sites/RNOAPE/PD/Genentech/03 - Apps"
    part["files"] = [
        {"path": str(package), "folder": base, "field": "Package_x0020_File", "selected": True}
    ]
    results = controller.submit([part["part_key"]])
    assert results[0]["ok"] is False
    assert results[0]["error"] == (
        f"0202776-005.pkg already exists in {base}. "
        "Tick 'Overwrite existing files' to replace it."
    )
    assert client.created == []

    controller.overwrite_files = True
    results = controller.submit([part["part_key"]])
    assert results[0]["ok"] is True
    assert client.uploads[-1] == (base, "0202776-005.pkg", True)


def test_dry_run_returns_the_payload(tmp_path):
    client = FakeClient()
    _folder, controller = _checked_project(tmp_path, dry_run=True, client=client)
    parts = controller.parts()
    for part in parts:
        controller.prefill(part)
    results = controller.submit([part["part_key"] for part in parts])
    assert client.created == []
    assert client.attachments == []
    assert results[0]["payload"]["Title"] == "Bracket"
    assert results[0]["view_url"] is None
    assert results[0]["edit_url"] is None
    assert parts[0]["status"] != "submitted"


def test_duplicates_escapes_quotes(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    controller.client_holder["client"] = client
    part = controller.parts()[0]
    part["origin"]["cpr"]["sk_pn"] = "SK-1'00"
    controller.prefill(part)
    assert controller.duplicates(part) == []
    assert client.filters == ["Part_x0020_Number eq 'SK-1''00'"]


def test_ui_modules_import():
    pytest.importorskip("tkinter")
    try:
        root = tk.Tk()
    except tk.TclError:
        pytest.skip("no display available")
    root.destroy()
    from app.ui import widgets, wizard

    assert callable(wizard.main)
    assert hasattr(widgets, "FieldEditor")


def _plain_controller(tmp_path):
    folder = tmp_path / "SO-1"
    folder.mkdir(exist_ok=True)
    return _controller(folder)


def test_resolve_person_initials_from_team(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {
        "team": ["Samin Chowdhury", "Anthony Zunino"],
        "ape_sheet": {"ae": "SC"},
    }
    controller.lookups = {
        "choices": {},
        "people": {"Samin Chowdhury": "samin.chowdhury@x.com"},
    }
    ctx = build_context(controller.project, {"origin": {}}, {})
    assert controller.resolve_person("SC", ctx) == "samin.chowdhury@x.com"


def test_resolve_person_strips_parenthetical_suffix(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {"ape_sheet": {"sales_manager": "Jason Patterson (AUS)"}}
    controller.lookups = {
        "choices": {},
        "people": {"Jason Patterson": "jason.patterson@x.com"},
    }
    ctx = build_context(controller.project, {"origin": {}}, {})
    assert controller.resolve_person("Jason Patterson (AUS)", ctx) == "jason.patterson@x.com"


def test_resolve_person_ambiguous_initials_stay_unchanged(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {"team": ["Samin Chowdhury", "Sam Chen"], "ape_sheet": {}}
    controller.lookups = {"choices": {}, "people": {}}
    ctx = build_context(controller.project, {"origin": {}}, {})
    assert controller.resolve_person("SC", ctx) == "SC"


def test_resolve_person_initials_from_column_usage(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {"team": [], "ape_sheet": {"me": "PD", "sales_manager": "Pat Doe"}}
    controller.lookups = {
        "choices": {},
        "people": {"Patrick Durgin": "patrick.durgin@x.com", "Paul Dunn": "paul.dunn@x.com"},
        "people_by_field": {"Hardware_x0020_Engineer": {"Patrick Durgin": 40, "Paul Dunn": 2}},
    }
    ctx = build_context(controller.project, {"origin": {}}, {})
    assert controller.resolve_person("PD", ctx, "Hardware_x0020_Engineer") == "patrick.durgin@x.com"
    assert controller.resolve_person("PD", ctx) == "PD"


def test_resolve_person_passes_through_email(tmp_path):
    controller = _plain_controller(tmp_path)
    assert controller.resolve_person("someone@x.com", {}) == "someone@x.com"


def test_prefill_resolves_people_to_emails(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    controller.project = {
        "ape_sheet": {"ae": "AZ", "me": "SC", "sales_manager": "Jason Patterson (AUS)"},
        "team": ["Samin Chowdhury", "Anthony Zunino"],
    }
    controller.lookups = {
        "choices": {},
        "people": {
            "Samin Chowdhury": "samin.chowdhury@x.com",
            "Anthony Zunino": "anthony.zunino@x.com",
            "Jason Patterson": "jason.patterson@x.com",
        },
    }
    part = controller.parts()[0]
    fields = controller.prefill(part)
    assert fields["Applications_x0020_Specialist"]["value"] == "anthony.zunino@x.com"
    assert fields["Applications_x0020_Specialist"]["source"] == "project.ape_sheet.ae"
    assert fields["Hardware_x0020_Engineer"]["value"] == "samin.chowdhury@x.com"
    assert fields["Sales_x0020_Rep"]["value"] == "jason.patterson@x.com"
    assert fields["Sales_x0020_Rep"]["source"] == "project.ape_sheet.sales_manager"


def test_choice_options_merges_and_dedupes_case_insensitively(tmp_path):
    controller = _plain_controller(tmp_path)
    field = next(item for item in controller.fields if item.internal_name == "Device")
    controller.lookups = {
        "choices": {"Device": {"carrier": 5, "Custom Rig": 3, "panels": 1}},
        "people": {},
    }
    options = controller.choice_options(field)
    assert options.count("Carrier") == 1
    assert "carrier" not in options
    assert "Panels" in options
    assert "panels" not in options
    assert "Custom Rig" in options
    assert options == sorted(options, key=str.lower)


def test_choice_options_ignores_lookups_without_fill_in(tmp_path):
    controller = _plain_controller(tmp_path)
    field = next(item for item in controller.fields if item.internal_name == "Orientation")
    controller.lookups = {"choices": {"Orientation": {"Custom": 4}}, "people": {}}
    assert controller.choice_options(field) == sorted(field.choices, key=str.lower)


def _existing_client(quantity=12, number="SK-100", item_id=5):
    client = FakeClient()
    client.part_numbers = [
        {
            "Id": item_id,
            "Part_x0020_Number": number,
            "Quantity": quantity,
            "ReleaseStatus": "New Custom",
        }
    ]
    client.items[item_id] = {
        "Id": item_id,
        "Quantity": quantity,
        "ReleaseStatus": "New Custom",
    }
    return client


def test_lookup_existing_classifies_exact_and_possible(tmp_path):
    folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    client.part_numbers = [
        {"Id": 9, "Part_x0020_Number": "SK-2000", "Quantity": 1, "ReleaseStatus": "New Custom"},
        {"Id": 5, "Part_x0020_Number": "  sk-100 ", "Quantity": 12, "ReleaseStatus": "New Custom"},
    ]
    controller.client_holder["client"] = client
    summary = controller.lookup_existing()
    parts = {part["part_key"]: part for part in controller.parts()}
    bracket = parts["SK:SK-100"]
    clamp = parts["SK:SK-200"]
    assert summary["exact"] == ["SK:SK-100"]
    assert summary["possible"] == ["SK:SK-200"]
    assert bracket["existing"]["item_id"] == 5
    assert bracket["existing"]["part_number"] == "  sk-100 "
    assert bracket["existing"]["quantity"] == 12
    assert bracket["existing"]["release_status"] == "New Custom"
    assert bracket["existing"]["view_url"] == "https://sp/view/5"
    assert bracket["existing"]["edit_url"] == "https://sp/edit/5"
    assert bracket["existing"]["matched_on"] == "SK-100"
    assert "existing" not in clamp
    assert clamp["possible_matches"] == [
        {"item_id": 9, "part_number": "SK-2000", "view_url": "https://sp/view/9"}
    ]
    assert bracket["add_qty"] == 2
    assert clamp["add_qty"] == 1
    assert controller.selected == {"SK:SK-100"}
    stored = pc.load_parts(folder)
    assert stored["parts"][0]["existing"]["item_id"] == 5


def test_lookup_existing_defaults_add_qty(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    controller.client_holder["client"] = FakeClient()
    parts = controller.parts()
    parts[0]["origin"]["so_match"]["so_qty"] = 0
    parts[0]["origin"]["cpr"]["quantity"] = "4"
    parts[1]["origin"]["so_match"] = {}
    parts[1]["origin"]["cpr"]["quantity"] = None
    controller.lookup_existing()
    assert parts[0]["add_qty"] == 4
    assert parts[1]["add_qty"] == 1


def test_lookup_existing_dry_run_without_client_is_offline(tmp_path):
    _folder, controller = _checked_project(tmp_path, dry_run=True)
    assert controller.lookup_existing() == {"exact": [], "possible": []}


def test_form_parts_excludes_existing(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    controller.client_holder["client"] = _existing_client()
    controller.lookup_existing()
    controller.set_selected(["SK:SK-100", "SK:SK-200"])
    assert [part["part_key"] for part in controller.form_parts()] == ["SK:SK-200"]
    assert [part["part_key"] for part in controller.existing_parts()] == ["SK:SK-100"]


def test_set_add_qty_rejects_below_one(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    with pytest.raises(ValueError):
        controller.set_add_qty(part["part_key"], 0)
    controller.set_add_qty(part["part_key"], 3)
    assert part["add_qty"] == 3
    assert part["add_qty_by_user"] is True


def test_submit_updates_an_existing_part(tmp_path):
    folder, controller = _checked_project(tmp_path)
    client = _existing_client()
    controller.client_holder["client"] = client
    controller.lookup_existing()
    part = controller.part("SK:SK-100")
    results = controller.submit(["SK:SK-100"])
    assert results[0]["ok"] is True
    assert results[0]["action"] == "updated"
    assert results[0]["view_url"] == "https://sp/view/5"
    assert results[0]["edit_url"] == "https://sp/edit/5"
    assert client.updates == [(5, {"Quantity": 14, "ReleaseStatus": "Repeat Custom"}, '"1"')]
    assert part["status"] == "updated"
    assert part["sharepoint"]["item_id"] == 5
    assert part["sharepoint"]["quantity_before"] == 12
    assert part["sharepoint"]["quantity_added"] == 2
    assert part["sharepoint"]["quantity_after"] == 14
    assert part["sharepoint"]["release_status_before"] == "New Custom"
    stored = pc.load_parts(folder)
    assert stored["parts"][0]["status"] == "updated"


def test_submit_retries_once_on_precondition_failed(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = _existing_client()
    client.precondition_failures = 1
    controller.client_holder["client"] = client
    controller.lookup_existing()
    results = controller.submit(["SK:SK-100"])
    assert results[0]["ok"] is True
    assert client.reads == [5, 5]
    assert [update[2] for update in client.updates] == ['"2"']
    assert client.updates[0][1]["Quantity"] == 14


def test_dry_run_update_reports_what_would_happen(tmp_path):
    _folder, controller = _checked_project(tmp_path, dry_run=True)
    client = _existing_client()
    controller.client_holder["client"] = client
    controller.lookup_existing()
    results = controller.submit(["SK:SK-100"])
    assert results[0]["ok"] is True
    assert results[0]["action"] == "updated"
    assert "Would update" in results[0]["summary"]
    assert client.updates == []
    assert controller.part("SK:SK-100")["status"] != "updated"


def test_updated_part_cannot_be_reselected(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = _existing_client()
    controller.client_holder["client"] = client
    controller.lookup_existing()
    controller.submit(["SK:SK-100"])
    controller.set_selected(["SK:SK-100", "SK:SK-200"])
    assert controller.selected == {"SK:SK-200"}
    assert controller.lookup_existing()["exact"] == []


def test_clear_fields_clears_and_locks(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    controller.prefill(part)
    assert part["fields"]["Title"]["value"] == "Bracket"
    controller.clear_fields(part["part_key"])
    for field in controller.fields:
        entry = part["fields"][field.internal_name]
        assert entry["source"] == "user"
        assert entry["locked_by_user"] is True
        if field.type == "MultiChoice":
            assert entry["value"] == []
        elif field.type == "Boolean":
            assert entry["value"] is False
        else:
            assert entry["value"] == ""
    controller.prefill(part)
    assert part["fields"]["Title"]["value"] == ""


ALLITEMS = (
    "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Forms/AllItems.aspx"
    "?id=%2Fsites%2FRNOAPE%2FProject%20Database%2FGenentech%20%2D%20VANT%203x%20RHS%20ODTC%20INTG"
    "&viewid=ffe868ac"
)
APPLICATIONS = "/03 - Applications and Technical Documents"


def test_default_sharepoint_folder_from_all_items_link(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {"links": {"sharepoint": ALLITEMS}}
    assert controller.default_sharepoint_folder() == (
        "/sites/RNOAPE/Project Database/Genentech - VANT 3x RHS ODTC INTG" + APPLICATIONS
    )


def test_default_sharepoint_folder_without_a_link(tmp_path):
    controller = _plain_controller(tmp_path)
    controller.project = {"links": {}}
    assert controller.default_sharepoint_folder() == ""


def test_parse_folder_input_variants(tmp_path):
    controller = _plain_controller(tmp_path)
    assert controller.parse_folder_input("/sites/RNOAPE/Project Database/Genentech/") == (
        "/sites/RNOAPE/Project Database/Genentech"
    )
    assert controller.parse_folder_input(
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/Project%20Database/Genentech"
    ) == "/sites/RNOAPE/Project Database/Genentech"
    assert controller.parse_folder_input(ALLITEMS) == (
        "/sites/RNOAPE/Project Database/Genentech - VANT 3x RHS ODTC INTG"
    )
    with pytest.raises(ValueError):
        controller.parse_folder_input("Genentech")
    with pytest.raises(ValueError):
        controller.parse_folder_input("")


def test_guess_file_field(tmp_path):
    controller = _plain_controller(tmp_path)
    assert controller.guess_file_field("a/b/0202776-005.pkg") == "Package_x0020_File"
    for name in ("x.rck", "x.CTR", "x.tml", "x.lay", "x.dck"):
        assert controller.guess_file_field(name) == "Labware_x0020_Definition"
    assert controller.guess_file_field("drawing.pdf") == ""


def test_validate_part_requires_a_file_field(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    controller.prefill(part)
    part["files"] = [
        {"path": str(tmp_path / "drawing.pdf"), "folder": "/sites/x", "selected": True}
    ]
    errors = [item for item in controller.validate_part(part) if item.startswith("File ")]
    assert errors == [
        "File drawing.pdf must be assigned to a file field (Test Package File, Labware Definition, Picture, Install Instructions, TPS Link or Test Plan)"
    ]

    part["files"] = [
        {"path": str(tmp_path / "drawing.pdf"), "field": "Package_x0020_File", "selected": True}
    ]
    errors = [item for item in controller.validate_part(part) if item.startswith("File ")]
    assert errors == ["File drawing.pdf has no SharePoint folder"]


def test_submit_links_a_folder_for_several_labware_files(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    client = FakeClient()
    controller.client_holder["client"] = client
    part = controller.parts()[0]
    controller.prefill(part)
    base = "/sites/RNOAPE/PD/Genentech/03 - Apps"
    first = tmp_path / "lab1.rck"
    second = tmp_path / "lab2.ctr"
    first.write_bytes(b"a")
    second.write_bytes(b"b")
    part["files"] = [
        {"path": str(first), "folder": f"{base}/Labware",
         "field": "Labware_x0020_Definition", "selected": True},
        {"path": str(second), "folder": f"{base}/Labware",
         "field": "Labware_x0020_Definition", "selected": True},
    ]
    results = controller.submit([part["part_key"]])
    assert results[0]["ok"] is True
    payload = client.created[0]["Labware_x0020_Definition"]
    assert payload["Description"] == "2 files"
    assert payload["Url"] == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/PD/Genentech/03%20-%20Apps/Labware"
    )


def test_dry_run_plans_file_urls_without_network(tmp_path):
    _folder, controller = _checked_project(tmp_path, dry_run=True)
    part = controller.parts()[0]
    controller.prefill(part)
    package = tmp_path / "0202776-005.pkg"
    package.write_bytes(b"payload")
    part["files"] = [
        {"path": str(package), "folder": "/sites/RNOAPE/PD/Genentech/03 - Apps",
         "field": "Package_x0020_File", "selected": True}
    ]
    results = controller.submit([part["part_key"]])
    assert results[0]["ok"] is True
    payload = results[0]["payload"]["Package_x0020_File"]
    assert payload["Url"] == (
        "https://hamiltonmarketing.sharepoint.com/sites/RNOAPE/PD/Genentech/"
        "03%20-%20Apps/0202776-005.pkg"
    )
    assert payload["Description"] == "0202776-005.pkg"


def test_old_mode_entries_migrate(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    part["files"] = [
        {"path": str(tmp_path / "0202776-005.pkg"), "mode": "attach",
         "suggested": False, "selected": True},
        {"path": "https://example.com/x", "mode": "link",
         "suggested": False, "selected": True},
    ]
    files = controller.part_files(part)
    assert files[0]["path"].endswith("0202776-005.pkg")
    assert files[0]["url"] == ""
    assert files[0]["field"] == "Package_x0020_File"
    assert files[0]["folder"] == ""
    assert files[0]["uploaded_url"] == ""
    assert files[1]["path"] == ""
    assert files[1]["url"] == "https://example.com/x"
    assert files[1]["field"] == ""
    assert "mode" not in files[0]


def test_testing_gate_confirms_the_so_only(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    cpr = _make_cpr(tmp_path / "cpr.docx")
    so = _make_so(tmp_path / "so.xlsx")
    controller = _controller(folder)
    assert controller.select_files(cpr_path=cpr, so_path=so) == []
    controller.run_check()
    data = pc.load_so_cpr(folder)
    del data["sources"]["cpr"]
    pc.save_so_cpr(folder, data, "test")
    controller.open_project(folder)

    assert controller.gate_state()["can_confirm"] is False
    assert controller.testing_gate_state()["can_confirm"] is True
    assert controller.confirm_current() is False
    assert controller.can_leave_gate() is False
    assert controller.confirm_current_so() is True
    assert controller.can_leave_testing_gate() is True


def test_testing_gate_needs_the_so_lines(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    pc.save_so_cpr(folder, {"sources": {}}, "test")
    controller = _controller(folder)
    assert controller.testing_gate_state()["can_confirm"] is False
    assert controller.confirm_current_so() is False


def test_request_test_date_reads_the_project_dates(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    pc.save_project(folder, {"dates": {"test": "2026-12-15"}}, "test")
    controller = _controller(folder)
    assert controller.request_test_date() == "2026-12-15"


def test_prefill_suggests_device_and_orientation(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    part["origin"]["cpr"]["part_name"] = "Carrier RHS"
    controller.prefill(part)
    assert part["fields"]["Device"] == {
        "value": ["Carrier"],
        "source": "suggested",
        "locked_by_user": False,
    }
    assert part["fields"]["Orientation"] == {
        "value": ["RHS"],
        "source": "suggested",
        "locked_by_user": False,
    }
    other = controller.parts()[1]
    controller.prefill(other)
    assert "Device" not in other["fields"]
    assert "Orientation" not in other["fields"]


def test_prefill_does_not_override_device_or_orientation(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    part["origin"]["cpr"]["part_name"] = "Carrier RHS"
    controller.set_field(part["part_key"], "Device", ["Enclosure"])
    part["fields"]["Orientation"] = {
        "value": ["LHS"],
        "source": "cpr.part_name",
        "locked_by_user": False,
    }
    controller.prefill(part)
    assert part["fields"]["Device"]["value"] == ["Enclosure"]
    assert part["fields"]["Device"]["source"] == "user"
    assert part["fields"]["Orientation"]["value"] == ["LHS"]
    assert part["fields"]["Orientation"]["source"] == "cpr.part_name"


def test_guess_file_field_closeout_categories(tmp_path):
    controller = _plain_controller(tmp_path)
    assert controller.guess_file_field("closeout/photo.JPG") == "Picture"
    for name in ("x.jpeg", "x.png", "x.bmp", "x.gif"):
        assert controller.guess_file_field(name) == "Picture"
    assert controller.guess_file_field("Install Instructions.pdf") == "InstallInstructions"
    assert controller.guess_file_field("installation guide.docx") == "InstallInstructions"
    assert controller.guess_file_field("ADP.docx") == "Test_x0020_Plan"
    assert controller.guess_file_field("APC Compliance.pdf") == "Test_x0020_Plan"
    assert controller.guess_file_field("Test Plan.docx") == "Test_x0020_Plan"
    assert controller.guess_file_field("drawing.pdf") == ""


def test_file_field_values_note_and_url(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    part["files"] = [
        {"url": "https://sp/adp.docx", "field": "Test_x0020_Plan", "selected": True},
        {"url": "https://sp/apc.pdf", "field": "Test_x0020_Plan", "selected": True},
        {"url": "https://sp/photo.jpg", "field": "Picture", "selected": True},
    ]
    values = controller._file_field_values(part, {})
    assert values["Test_x0020_Plan"] == "https://sp/adp.docx\nhttps://sp/apc.pdf"
    assert values["Picture"] == {"url": "https://sp/photo.jpg", "description": "photo.jpg"}


def test_missing_closeout_fields_lists_empty_columns(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    part = controller.parts()[0]
    controller.prefill(part)
    assert controller.missing_closeout_fields(part) == list(CLOSEOUT_FIELD_TITLES)

    controller.set_field(
        part["part_key"], "Picture", {"url": "https://sp/p.jpg", "description": "p.jpg"}
    )
    controller.set_field(part["part_key"], "Validated", True)
    part["files"] = [
        {"url": "https://sp/x.pkg", "field": "Package_x0020_File", "selected": True}
    ]
    missing = controller.missing_closeout_fields(part)
    assert "Picture" not in missing
    assert "Validated" not in missing
    assert "Test Package File" not in missing
    assert "Labware Definition" in missing


def test_completeness_rows_for_mixed_parts(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    first, second = controller.parts()
    controller.prefill(first)
    first["status"] = "submitted"
    first["sharepoint"] = {"view_url": "https://sp/view/1"}
    controller.prefill(second)
    controller.skip(second["part_key"])
    controller.parts_doc["parts"].append(
        {
            "part_key": "SK:SK-300",
            "status": "draft",
            "origin": {"cpr": {"part_name": "Rig", "sk_pn": "SK-300"}},
            "fields": {},
        }
    )
    rows = controller.completeness()
    assert [row["status"] for row in rows] == ["submitted", "skipped", "new"]
    assert rows[0]["title"] == "Bracket"
    assert rows[0]["sk_pn"] == "SK-100"
    assert rows[0]["view_url"] == "https://sp/view/1"
    assert rows[0]["has_package"] is False
    assert rows[0]["has_labware"] is False
    assert any("Mechanical Engineer" in item for item in rows[2]["missing"])


def test_closeout_email_fields(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    controller.project = {
        "customer": "Genentech",
        "project_no": "0207861",
        "so": ["SO-297328"],
        "ape_sheet": {
            "pm": "Pat Manager",
            "me": "Mary Engineer",
            "ae": "Alex Engineer",
        },
    }
    part = controller.parts()[0]
    controller.prefill(part)
    part["status"] = "submitted"
    part["sharepoint"] = {"view_url": "https://sp/view/7"}
    fields = controller.closeout_email_fields()
    assert fields["subject"] == "Parts List Entry - Genentech | SO-297328 | 0207861"
    assert fields["to"] == ["Pat Manager"]
    assert fields["cc"] == ["Mary Engineer", "Alex Engineer"]
    assert "https://sp/view/7" in fields["html_body"]
    assert "Bracket" in fields["html_body"]


def test_closeout_email_uses_the_current_user_when_no_ae(tmp_path):
    _folder, controller = _checked_project(tmp_path)
    controller.client_holder["client"] = FakeClient()
    controller.project = {
        "customer": "Genentech",
        "project_no": "0207861",
        "so": ["SO-297328"],
        "ape_sheet": {"pm": "Pat Manager", "me": "Mary Engineer"},
    }
    fields = controller.closeout_email_fields()
    assert fields["cc"] == ["Mary Engineer", "eng@example.com"]


def test_open_closeout_email_opens_a_draft_once(tmp_path, monkeypatch):
    _folder, controller = _checked_project(tmp_path)
    calls = []

    def fake_open(to, cc, subject, html_body):
        calls.append((to, cc, subject, html_body))
        return "outlook"

    monkeypatch.setattr("app.ui.controller.outlook.open_draft", fake_open)
    assert controller.open_closeout_email() == "outlook"
    assert len(calls) == 1
    assert controller.parts_doc["closeout_email_opened_at"]


def test_outlook_module_never_sends():
    source = Path(__file__).resolve().parents[1] / "app" / "outlook.py"
    assert "Send(" not in source.read_text(encoding="utf-8")

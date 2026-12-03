import json
from datetime import datetime
from pathlib import Path

import pytest

from app import project_context as pc


def test_atomic_write_json_roundtrip(tmp_path):
    path = tmp_path / "nested" / "data.json"
    payload = {"a": 1, "b": "\u00fc", "c": [1, 2]}
    pc.atomic_write_json(path, payload)
    assert json.loads(path.read_text(encoding="utf-8")) == payload
    assert not path.with_suffix(path.suffix + ".tmp").exists()
    assert pc.read_json(path) == payload


def test_read_json_missing_and_invalid(tmp_path):
    assert pc.read_json(tmp_path / "missing.json") is None
    bad = tmp_path / "bad.json"
    bad.write_text("{not json", encoding="utf-8")
    with pytest.raises(pc.ContextError):
        pc.read_json(bad)


def test_stamp_fields():
    data = pc.stamp({}, "PartsListHelper", "0.1.0")
    assert data["schema_version"] == pc.SCHEMA_VERSION
    assert data["written_by"] == "PartsListHelper"
    assert data["app_version"] == "0.1.0"
    assert data["written_user"]
    written_at = datetime.fromisoformat(data["written_at"])
    assert written_at.tzinfo is not None
    assert written_at.microsecond == 0


def test_save_so_cpr_rotates_history(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    pc.save_so_cpr(folder, {"run_at": "2026-01-01T00:00:00+00:00", "sources": {}}, "test")
    pc.save_so_cpr(folder, {"run_at": "2026-01-02T00:00:00+00:00", "sources": {}}, "test")
    history = pc.data_dir(folder) / pc.HISTORY_DIRNAME
    assert len(list(history.glob("so_cpr_*.json"))) == 1
    current = pc.load_so_cpr(folder)
    assert current["run_at"] == "2026-01-02T00:00:00+00:00"
    assert current["run_id"]


def test_snapshot_source_and_status(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    source = tmp_path / "order.xlsx"
    source.write_bytes(b"abc")
    entry = pc.snapshot_source(folder, source)
    assert entry["snapshot"].startswith(pc.SOURCES_DIRNAME + "/")
    assert (pc.data_dir(folder) / entry["snapshot"]).is_file()
    assert entry["sha256"] == pc.sha256_file(source)
    assert entry["size"] == 3
    assert pc.source_status(entry) == "current"
    source.write_bytes(b"abcd")
    assert pc.source_status(entry) == "changed"
    source.unlink()
    assert pc.source_status(entry) == "missing"


def test_normalize_pn():
    assert pc.normalize_pn("  sk-1234  ab ") == "SK-1234 AB"
    assert pc.normalize_pn("SK - 1234") == "SK-1234"
    assert pc.normalize_pn(None) == ""


def test_part_key_variants():
    assert pc.part_key(sk_pn=" sk-1 ") == "SK:SK-1"
    assert pc.part_key(sharepoint_id="ape 12") == "APE:APE 12"
    assert pc.part_key(part_name="Custom Bracket, Large") == "NAME:custom-bracket-large"
    assert pc.part_key() == ""


def test_find_project_folder_by_name(tmp_path):
    folder = tmp_path / "SO-123456"
    nested = folder / "docs" / "deep"
    nested.mkdir(parents=True)
    assert pc.find_project_folder(nested / "file.txt") == folder


def test_find_project_folder_by_frontmatter(tmp_path):
    folder = tmp_path / "Quote"
    folder.mkdir()
    (folder / "note.md").write_text("---\nso: SO-998877\ncustomer: Acme\n---\nbody\n", encoding="utf-8")
    assert pc.find_project_folder(folder) == folder


def test_find_project_folder_none(tmp_path):
    folder = tmp_path / "plain"
    folder.mkdir()
    assert pc.find_project_folder(folder) is None


def test_read_note_frontmatter(tmp_path):
    note = tmp_path / "note.md"
    note.write_text(
        "---\n"
        'so: "SO-123456"\n'
        "customer: 'Acme Corp'\n"
        "tags: [alpha, beta]\n"
        "contacts:\n"
        "  - Ann\n"
        "  - Bob\n"
        "---\n"
        "# Body\n",
        encoding="utf-8",
    )
    data = pc.read_note_frontmatter(note)
    assert data["so"] == "SO-123456"
    assert data["customer"] == "Acme Corp"
    assert data["tags"] == ["alpha", "beta"]
    assert data["contacts"] == ["Ann", "Bob"]


def _cpr_part(sk_pn="SK-1", name="Bracket", qty=2, price=10.0):
    return {"sk_pn": sk_pn, "sharepoint_id": "", "part_name": name, "quantity": qty, "price": price}


def _so_cpr(run_id="run1", parts=None, rows=None, so_lines=None):
    return {
        "run_id": run_id,
        "cpr_parts": parts or [],
        "check": {"rows": rows or []},
        "so_lines": so_lines or [],
    }


def test_merge_parts_new():
    doc = pc.merge_parts(None, _so_cpr(parts=[_cpr_part()]))
    assert doc["schema_version"] == pc.SCHEMA_VERSION
    assert doc["based_on_run_id"] == "run1"
    assert len(doc["parts"]) == 1
    part = doc["parts"][0]
    assert part["part_key"] == "SK:SK-1"
    assert part["status"] == "new"
    assert part["origin"]["cpr"]["part_name"] == "Bracket"
    assert part["fields"]["part_name"] == {"value": "Bracket", "source": "cpr", "locked_by_user": False}
    assert part["files"] == []
    assert part["sharepoint"] == {}
    assert part["flags"] == []


def test_merge_parts_so_match():
    rows = [{
        "type": "Custom Part",
        "cpr_sk_pn": "SK-1",
        "cpr_part_name": "Bracket",
        "cpr_qty": 2,
        "cpr_price": 10.0,
        "so_row": 5,
        "so_product_number": "APE MISC",
        "so_product_name": "Misc",
        "so_qty": 2,
        "so_unit_price": 10.0,
        "status": "Match",
        "note": "Matched on SK part number",
        "so_file": "so.xlsx",
    }]
    so_lines = [{"row": 5, "product_number": "APE MISC", "product_name": "Misc", "quantity": 2,
                 "unit": "", "unit_price": 10.0}]
    doc = pc.merge_parts(None, _so_cpr(parts=[_cpr_part()], rows=rows, so_lines=so_lines))
    origin = doc["parts"][0]["origin"]
    assert origin["so_match"]["so_product_number"] == "APE MISC"
    assert origin["so_match"]["line"]["row"] == 5
    assert origin["check_status"] == "Match"
    assert origin["check_note"] == "Matched on SK part number"


def test_merge_parts_update_flags_cpr_changed():
    first = pc.merge_parts(None, _so_cpr(parts=[_cpr_part(qty=2)]))
    second = pc.merge_parts(first, _so_cpr(run_id="run2", parts=[_cpr_part(qty=3)]))
    part = second["parts"][0]
    assert part["status"] == "new"
    assert "cpr_changed" in part["flags"]
    assert second["based_on_run_id"] == "run2"
    third = pc.merge_parts(second, _so_cpr(run_id="run3", parts=[_cpr_part(qty=3)]))
    assert third["parts"][0]["flags"] == []


def test_merge_parts_stale():
    first = pc.merge_parts(None, _so_cpr(parts=[_cpr_part(), _cpr_part(sk_pn="SK-2", name="Other")]))
    second = pc.merge_parts(first, _so_cpr(run_id="run2", parts=[_cpr_part()]))
    statuses = {part["part_key"]: part["status"] for part in second["parts"]}
    assert statuses == {"SK:SK-1": "new", "SK:SK-2": "stale"}


def test_merge_parts_reappears():
    first = pc.merge_parts(None, _so_cpr(parts=[_cpr_part()]))
    stale = pc.merge_parts(first, _so_cpr(run_id="run2", parts=[]))
    assert stale["parts"][0]["status"] == "stale"
    back = pc.merge_parts(stale, _so_cpr(run_id="run3", parts=[_cpr_part()]))
    assert back["parts"][0]["status"] == "draft"


def test_merge_parts_submitted_changed():
    first = pc.merge_parts(None, _so_cpr(parts=[_cpr_part(qty=2)]))
    first["parts"][0]["status"] = "submitted"
    second = pc.merge_parts(first, _so_cpr(run_id="run2", parts=[_cpr_part(qty=5)]))
    part = second["parts"][0]
    assert part["status"] == "submitted"
    assert "changed_after_submission" in part["flags"]


def _custom_so_cpr():
    parts = [
        {"sk_pn": "0207852-001", "sharepoint_id": "APE-48502-001",
         "part_name": "ADAPTER, CE SPIN COLUMN, STAR23", "quantity": 2, "price": 10.0},
        {"sk_pn": "SK-100", "sharepoint_id": "APE-100", "part_name": "Bracket",
         "quantity": 1, "price": 4.25},
        {"sk_pn": " 0207852-001 ", "sharepoint_id": "APE-dup", "part_name": "Duplicate",
         "quantity": 9, "price": 0.0},
        {"sk_pn": "0207999-002", "sharepoint_id": "", "part_name": "",
         "quantity": 1.5, "price": None},
    ]
    rows = [
        {"cpr_sk_pn": "0207852-001", "status": "Match"},
        {"cpr_sk_pn": "SK-100", "status": "Match"},
    ]
    return {"cpr_parts": parts, "check": {"rows": rows}, "so_lines": []}


def test_custom_parts_from_check_filters_and_maps():
    parts = pc.custom_parts_from_check(_custom_so_cpr())
    assert [part["part_number"] for part in parts] == ["0207852-001", "0207999-002"]
    first = parts[0]
    assert first == {
        "part_number": "0207852-001",
        "ape_id": "APE-48502-001",
        "name": "ADAPTER, CE SPIN COLUMN, STAR23",
        "qty": 2,
        "so_status": "Match",
    }
    assert isinstance(first["qty"], int)
    second = parts[1]
    assert second["qty"] == 1.5
    assert "ape_id" not in second and "name" not in second and "so_status" not in second


def test_is_custom_part_number():
    assert pc.is_custom_part_number("0207852-001")
    assert pc.is_custom_part_number(" 020 7852 ")
    assert not pc.is_custom_part_number("SK-100")
    assert not pc.is_custom_part_number(None)


def test_parse_custom_parts_column_zero_and_indented():
    column_zero = [
        "custom_parts:",
        "- part_number: '0207852-001'",
        "  ape_id: 'APE-48502-001'",
        "  qty: 2",
        "  so_status: 'Match'",
        "other: value",
    ]
    indented = [
        "custom_parts:",
        "  - part_number: \"0207852-001\"",
        "    ape_id: APE-48502-001",
        "    qty: 2.5",
        "    so_status: Match",
    ]
    expected = [{
        "part_number": "0207852-001",
        "ape_id": "APE-48502-001",
        "qty": 2,
        "so_status": "Match",
    }]
    assert pc.parse_custom_parts(column_zero) == expected
    assert pc.parse_custom_parts(indented) == [{
        "part_number": "0207852-001",
        "ape_id": "APE-48502-001",
        "qty": 2.5,
        "so_status": "Match",
    }]


def test_parse_custom_parts_empty_and_absent():
    assert pc.parse_custom_parts(["custom_parts: []", "so: SO-1"]) == []
    assert pc.parse_custom_parts(["so: SO-1"]) == []
    assert pc.parse_custom_parts([]) == []


def test_parse_custom_parts_quoted_numbers_stay_strings():
    parts = pc.parse_custom_parts([
        "custom_parts:",
        "- part_number: '0207852-001'",
        "  qty: '2'",
    ])
    assert parts == [{"part_number": "0207852-001", "qty": "2"}]


def test_parse_custom_parts_round_trips_through_yaml_safe_dump():
    yaml = pytest.importorskip("yaml")
    parts = pc.custom_parts_from_check(_custom_so_cpr())
    text = yaml.safe_dump(
        {"custom_parts": parts},
        default_flow_style=False,
        sort_keys=False,
        allow_unicode=True,
        width=1000,
    )
    assert pc.parse_custom_parts(text.splitlines()) == parts


def test_read_note_frontmatter_does_not_leak_nested_keys(tmp_path):
    note = tmp_path / "note.md"
    note.write_text(
        "---\n"
        "project_no: '0207852'\n"
        "so: [SO-297893]\n"
        "custom_parts:\n"
        "- part_number: '0207852-001'\n"
        "  ape_id: 'APE-48502-001'\n"
        "  name: 'ADAPTER, CE SPIN COLUMN, STAR23'\n"
        "  qty: 2\n"
        "  so_status: 'Match'\n"
        "customer: Acme\n"
        "---\n"
        "# Body\n",
        encoding="utf-8",
    )
    data = pc.read_note_frontmatter(note)
    assert data["project_no"] == "0207852"
    assert data["so"] == ["SO-297893"]
    assert data["customer"] == "Acme"
    for leaked in ("name", "qty", "ape_id", "so_status"):
        assert leaked not in data
    assert data["custom_parts"] == [{
        "part_number": "0207852-001",
        "ape_id": "APE-48502-001",
        "name": "ADAPTER, CE SPIN COLUMN, STAR23",
        "qty": 2,
        "so_status": "Match",
    }]


def test_merge_custom_parts_note_wins_fills_and_appends():
    existing = [{
        "part_number": "0207852-001",
        "ape_id": "APE-48502-001",
        "name": "Note name",
        "qty": 7,
        "so_status": "",
        "owner": "AZ",
    }]
    incoming = [
        {"part_number": "0207852-001", "ape_id": "APE-other", "name": "Check name",
         "qty": 2, "so_status": "Match"},
        {"part_number": "0207999-002", "name": "New part", "qty": 1},
    ]
    merged, added, filled = pc.merge_custom_parts(existing, incoming)
    assert added == 1
    assert filled == 1
    assert merged[0]["name"] == "Note name"
    assert merged[0]["qty"] == 7
    assert merged[0]["ape_id"] == "APE-48502-001"
    assert merged[0]["so_status"] == "Match"
    assert merged[0]["owner"] == "AZ"
    assert merged[1] == {"part_number": "0207999-002", "name": "New part", "qty": 1}


def test_write_note_custom_parts_preserves_other_lines(tmp_path):
    note = tmp_path / "note.md"
    original = (
        "---\n"
        "project_no: '0207852'\n"
        "so:\n"
        "- SO-297893\n"
        "---\n"
        "# Body\n"
        "text\n"
    )
    note.write_text(original, encoding="utf-8")
    parts = pc.custom_parts_from_check(_custom_so_cpr())
    assert pc.write_note_custom_parts(note, parts) is True
    text = note.read_text(encoding="utf-8")
    assert text.startswith(
        "---\nproject_no: '0207852'\nso:\n- SO-297893\ncustom_parts:\n"
    )
    assert text.endswith("---\n# Body\ntext\n")
    assert pc.read_note_custom_parts(note) == parts
    assert pc.write_note_custom_parts(note, parts) is False


def test_write_note_custom_parts_replaces_existing_block(tmp_path):
    note = tmp_path / "note.md"
    note.write_text(
        "---\n"
        "project_no: '0207852'\n"
        "custom_parts:\n"
        "- part_number: '0207852-001'\n"
        "  qty: 9\n"
        "customer: Acme\n"
        "---\n",
        encoding="utf-8",
    )
    assert pc.write_note_custom_parts(note, [{"part_number": "0207852-001", "qty": 2}]) is True
    text = note.read_text(encoding="utf-8")
    assert text.count("custom_parts:") == 1
    assert "qty: 9" not in text
    assert "customer: Acme" in text
    assert pc.read_note_custom_parts(note) == [{"part_number": "0207852-001", "qty": 2}]


def test_write_note_custom_parts_keeps_crlf_and_bom(tmp_path):
    note = tmp_path / "note.md"
    note.write_bytes(
        b"\xef\xbb\xbf---\r\nproject_no: '0207852'\r\n---\r\nbody\r\n"
    )
    assert pc.write_note_custom_parts(note, [{"part_number": "0207852-001", "qty": 2}]) is True
    raw = note.read_bytes()
    assert raw.startswith(b"\xef\xbb\xbf")
    assert raw.count(b"\r\n") == raw.count(b"\n")
    assert pc.read_note_custom_parts(note) == [{"part_number": "0207852-001", "qty": 2}]


def test_write_note_custom_parts_without_frontmatter(tmp_path):
    note = tmp_path / "note.md"
    note.write_text("# Body\n", encoding="utf-8")
    assert pc.write_note_custom_parts(note, [{"part_number": "0207852-001"}]) is False
    assert note.read_text(encoding="utf-8") == "# Body\n"


def test_write_note_custom_parts_keeps_unknown_keys(tmp_path):
    note = tmp_path / "note.md"
    note.write_text("---\nproject_no: '0207852'\n---\n", encoding="utf-8")
    parts = [{"part_number": "0207852-001", "qty": 2, "owner": "AZ"}]
    assert pc.write_note_custom_parts(note, parts) is True
    assert pc.read_note_custom_parts(note) == parts


def test_sync_custom_parts_to_note_end_to_end(tmp_path):
    folder = tmp_path / "SO-297893"
    folder.mkdir()
    note = folder / "SO-297893.md"
    note.write_text("---\nproject_no: '0207852'\nso: [SO-297893]\n---\nbody\n", encoding="utf-8")
    result = pc.sync_custom_parts_to_note(folder, _custom_so_cpr())
    assert result == {"note": str(note), "added": 2, "filled": 0, "written": True}
    assert [part["part_number"] for part in pc.read_note_custom_parts(note)] == [
        "0207852-001",
        "0207999-002",
    ]
    again = pc.sync_custom_parts_to_note(folder, _custom_so_cpr())
    assert again["written"] is False
    assert again["added"] == 0


def test_sync_custom_parts_to_note_without_a_note(tmp_path):
    folder = tmp_path / "SO-297893"
    folder.mkdir()
    assert pc.sync_custom_parts_to_note(folder, _custom_so_cpr()) == {
        "note": "",
        "added": 0,
        "filled": 0,
        "written": False,
    }


def test_find_note_prefers_the_recorded_path(tmp_path):
    folder = tmp_path / "SO-297893"
    folder.mkdir()
    (folder / "a.md").write_text("---\nso: [SO-1]\n---\n", encoding="utf-8")
    other = tmp_path / "other.md"
    other.write_text("---\nso: [SO-2]\n---\n", encoding="utf-8")
    assert pc.find_note(folder) == folder / "a.md"
    assert pc.find_note(folder, {"note_path": str(other)}) == other
    assert pc.find_note(folder, {"note_path": str(tmp_path / "missing.md")}) == folder / "a.md"


def test_merge_parts_with_note_parts():
    note_parts = [{
        "part_number": "0207852-001",
        "ape_id": "APE-note",
        "name": "Note name",
        "qty": 5,
        "so_status": "Match",
    }]
    doc = pc.merge_parts(None, _custom_so_cpr(), note_parts=note_parts)
    keys = [part["part_key"] for part in doc["parts"]]
    assert keys == ["SK:0207852-001", "SK:SK-100", "SK:0207999-002"]
    first = doc["parts"][0]
    assert first["fields"]["part_name"]["value"] == "Note name"
    assert first["fields"]["part_name"]["source"] == "note"
    assert first["fields"]["quantity"] == {"value": 5, "source": "note", "locked_by_user": False}
    assert first["fields"]["sharepoint_id"]["value"] == "APE-note"
    assert doc["parts"][1]["fields"]["part_name"]["source"] == "cpr"


def test_merge_parts_without_note_parts_keeps_cpr_source():
    doc = pc.merge_parts(None, _custom_so_cpr())
    assert [part["part_key"] for part in doc["parts"]] == [
        "SK:0207852-001",
        "SK:SK-100",
        "SK:0207999-002",
    ]
    assert doc["parts"][0]["fields"]["quantity"]["source"] == "cpr"


def test_resolve_data_dir_fallback(tmp_path, monkeypatch):
    appdata = tmp_path / "appdata"
    appdata.mkdir()
    monkeypatch.setenv("APPDATA", str(appdata))
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    real_mkdir = Path.mkdir

    def fake_mkdir(self, *args, **kwargs):
        if self.name == pc.DATA_DIRNAME:
            raise PermissionError("denied")
        return real_mkdir(self, *args, **kwargs)

    monkeypatch.setattr(Path, "mkdir", fake_mkdir)
    path, used_fallback = pc.resolve_data_dir(folder, create=True)
    assert used_fallback is True
    assert path == appdata / "PartsListHelper" / "context" / "SO-123456"
    assert path.is_dir()
    assert pc.is_fallback(path)
    assert pc.data_dir(folder) == path

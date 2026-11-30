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

from pathlib import Path

import docx
import openpyxl
import pytest

from app import check_runner
from app import project_context as pc

WIRE_DIAGRAM_REPO = Path(r"C:\repos\Wiring_Diagram_Generation_App-PartsList")
REPO_ROOT = Path(__file__).resolve().parents[1]
CPR_HEADERS = ["Quantity", "Part Name", "SharePoint", "SK Part #", "Unit Price"]
CPR_ROWS = [
    ["2", "Bracket", "APE-100", "SK-100", "10.5"],
    ["1", "Clamp", "APE-200", "SK-200", "4.25"],
]
SO_HEADERS = ["Product number", "Product name", "Quantity", "Unit price"]
SO_ROWS = [
    ["SK-100", "Bracket", 2, 10.5],
    ["SK-200", "Clamp", 1, 4.25],
]


def _make_cpr(path, rows=None, headers=None):
    document = docx.Document()
    document.add_paragraph("Custom Parts")
    table = document.add_table(rows=1, cols=len(headers or CPR_HEADERS))
    for cell, text in zip(table.rows[0].cells, headers or CPR_HEADERS):
        cell.text = text
    for row in CPR_ROWS if rows is None else rows:
        cells = table.add_row().cells
        for cell, value in zip(cells, row):
            cell.text = str(value)
    document.save(str(path))
    return path


def _make_so(path, rows=None):
    workbook = openpyxl.Workbook()
    sheet = workbook.active
    sheet.append(SO_HEADERS)
    for row in SO_ROWS if rows is None else rows:
        sheet.append(list(row))
    workbook.save(str(path))
    return path


def test_validate_cpr_accepts_parts_table(tmp_path):
    assert check_runner.validate_cpr(_make_cpr(tmp_path / "cpr.docx")) == []


def test_validate_cpr_without_table(tmp_path):
    path = tmp_path / "empty.docx"
    document = docx.Document()
    document.add_paragraph("nothing here")
    document.save(str(path))
    errors = check_runner.validate_cpr(path)
    assert errors
    assert "no CPR custom-parts table" in errors[0]


def test_validate_cpr_wrong_extension(tmp_path):
    path = tmp_path / "cpr.pdf"
    path.write_bytes(b"%PDF")
    assert check_runner.validate_cpr(path)


def test_validate_so_accepts_dynamics_export(tmp_path):
    assert check_runner.validate_so(_make_so(tmp_path / "so.xlsx")) == []


def test_validate_so_empty_workbook(tmp_path):
    path = tmp_path / "empty.xlsx"
    openpyxl.Workbook().save(str(path))
    errors = check_runner.validate_so(path)
    assert errors
    assert "No sales order lines found" in errors[0]


def test_validate_so_wrong_extension(tmp_path):
    path = tmp_path / "so.csv"
    path.write_text("Product number,Product name,Quantity,Unit price\n", encoding="utf-8")
    assert check_runner.validate_so(path)


def test_run_check_end_to_end(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    cpr = _make_cpr(tmp_path / "cpr.docx")
    so = _make_so(tmp_path / "so.xlsx")
    result = check_runner.run_check(folder, cpr, so, written_by="test", app_version="0.1.0")
    assert len(result["cpr_parts"]) == 2
    assert len(result["so_lines"]) == 2
    assert result["run_id"]
    assert result["written_by"] == "test"
    data = pc.data_dir(folder)
    assert (data / pc.SO_CPR_FILE).is_file()
    assert len(list((data / pc.SOURCES_DIRNAME).iterdir())) == 2
    stored = pc.load_so_cpr(folder)
    assert stored["run_id"] == result["run_id"]
    assert len(stored["check"]["rows"]) == 2
    parts = pc.load_parts(folder)
    assert [part["status"] for part in parts["parts"]] == ["new", "new"]
    assert parts["based_on_run_id"] == result["run_id"]


def test_run_check_raises_on_invalid_cpr(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    path = tmp_path / "empty.docx"
    document = docx.Document()
    document.add_paragraph("nothing here")
    document.save(str(path))
    with pytest.raises(pc.ContextError):
        check_runner.run_check(folder, path, _make_so(tmp_path / "so.xlsx"))


def test_run_check_writes_custom_parts_to_the_note(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    note = folder / "SO-123456.md"
    note.write_text(
        "---\nproject_no: '0207852'\nso: [SO-123456]\n---\nbody\n", encoding="utf-8"
    )
    cpr = _make_cpr(
        tmp_path / "cpr.docx",
        rows=[
            ["2", "Adapter", "APE-48502-001", "0207852-001", "10.5"],
            ["1", "Clamp", "APE-200", "SK-200", "4.25"],
        ],
    )
    so = _make_so(
        tmp_path / "so.xlsx",
        rows=[["0207852-001", "Adapter", 2, 10.5], ["SK-200", "Clamp", 1, 4.25]],
    )
    result = check_runner.run_check(folder, cpr, so, written_by="test", app_version="0.1.0")
    sync = result["note_sync"]
    assert sync["note"] == str(note)
    assert sync["added"] == 1
    assert sync["written"] is True
    parts = pc.read_note_custom_parts(note)
    assert [part["part_number"] for part in parts] == ["0207852-001"]
    assert parts[0]["qty"] == 2
    assert parts[0]["so_status"] == "Match"
    assert check_runner.note_sync_message(sync) == "1 custom part(s) added to the project note"
    again = check_runner.run_check(folder, cpr, so, written_by="test", app_version="0.1.0")
    assert again["note_sync"]["written"] is False
    assert check_runner.note_sync_message(again["note_sync"]) == "project note already up to date"


def test_run_check_without_a_note_reports_none(tmp_path):
    folder = tmp_path / "SO-123456"
    folder.mkdir()
    result = check_runner.run_check(
        folder,
        _make_cpr(tmp_path / "cpr.docx"),
        _make_so(tmp_path / "so.xlsx"),
        written_by="test",
    )
    assert result["note_sync"] == {
        "note": "",
        "added": 0,
        "filled": 0,
        "written": False,
    }
    assert check_runner.note_sync_message(result["note_sync"]) == "no project note found"


@pytest.mark.skipif(
    not (WIRE_DIAGRAM_REPO / "app" / "so_cpr_check").is_dir(),
    reason="WireDiagram repo not available",
)
def test_vendored_files_are_byte_identical():
    source = WIRE_DIAGRAM_REPO / "app" / "so_cpr_check"
    target = REPO_ROOT / "app" / "check" / "so_cpr_check"
    for path in sorted(source.glob("*.py")):
        assert (target / path.name).read_bytes() == path.read_bytes(), path.name
    assert (REPO_ROOT / "app" / "check" / "cpr_check.py").read_bytes() == (
        WIRE_DIAGRAM_REPO / "app" / "cpr_check.py"
    ).read_bytes()

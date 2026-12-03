from app.field_map import build_context, load_field_map, resolve_path
from app.schema import Field
from app.settings import resource_path

MAP_YAML = """
fields:
  Title: [cpr.part_name, so_match.so_product_name]
  "Part Number": [cpr.sk_pn, so_match.so_product_number]
  "Sales Order": [project.so]
  "Project Link": [project.links.sharepoint]
  "Unknown Column": [cpr.part_name]
defaults:
  Quantity: "1"
file_link_fields: ["Project Link"]
"""


def _field(internal_name, title=None, type_="Text"):
    return Field(
        internal_name=internal_name,
        entity_name=internal_name,
        title=title or internal_name,
        type=type_,
    )


def _map(tmp_path):
    path = tmp_path / "field_map.yaml"
    path.write_text(MAP_YAML, encoding="utf-8")
    return load_field_map(path)


def test_title_matching_ignores_case_and_spacing(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("Link", title="  project   LINK ")]
    ctx = {"project": {"links": {"sharepoint": "https://x/y"}}}
    assert field_map.prefill(fields, ctx) == {
        "Link": {"value": "https://x/y", "source": "project.links.sharepoint"}
    }


def test_internal_name_fallback(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("Title", title="Something Else")]
    ctx = {"cpr": {"part_name": "Bracket"}}
    assert field_map.prefill(fields, ctx)["Title"] == {"value": "Bracket", "source": "cpr.part_name"}


def test_priority_falls_back_to_second_source(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("Part_x0020_Number", title="Part Number")]
    ctx = {"cpr": {"sk_pn": ""}, "so_match": {"so_product_number": "SK-9"}}
    assert field_map.prefill(fields, ctx) == {
        "Part_x0020_Number": {"value": "SK-9", "source": "so_match.so_product_number"}
    }


def test_list_values_are_joined(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("SO", title="Sales Order")]
    ctx = {"project": {"so": ["SO-1", "SO-2"]}}
    assert field_map.prefill(fields, ctx)["SO"]["value"] == "SO-1, SO-2"


def test_defaults_are_used_when_sources_are_empty(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("Quantity", title="Quantity")]
    assert field_map.prefill(fields, {}) == {"Quantity": {"value": "1", "source": "default"}}


def test_unmatched_titles(tmp_path):
    field_map = _map(tmp_path)
    fields = [_field("Title", title="Title"), _field("SO", title="Sales Order")]
    assert field_map.unmatched_titles(fields) == ["Part Number", "Project Link", "Unknown Column"]


def test_resolve_path_handles_missing_keys():
    assert resolve_path({"a": {"b": 1}}, "a.b") == 1
    assert resolve_path({"a": {}}, "a.b") is None
    assert resolve_path({}, "a.b.c") is None


def test_build_context_from_parts_list_part():
    part = {
        "part_key": "SK:SK-1",
        "origin": {
            "cpr": {"part_name": "Bracket", "sk_pn": "SK-1"},
            "so_match": {"so_product_number": "SK-1", "so_qty": 2},
        },
    }
    project = {"customer": "Acme", "ape_sheet": {"instrument": "Vantage"}}
    user = {"email": "a@b.com"}
    ctx = build_context(project, part, user)
    assert ctx["cpr"]["sk_pn"] == "SK-1"
    assert ctx["so_match"]["so_qty"] == 2
    assert ctx["project"]["ape_sheet"]["instrument"] == "Vantage"
    assert ctx["user"]["email"] == "a@b.com"
    assert build_context(None, part, None)["project"] == {}


def test_project_link_sources_from_the_shipped_map():
    field_map = load_field_map(resource_path("config/field_map.yaml"))
    fields = [
        _field("Test_x0020_Plan", title="Test Plan"),
        _field("TPSLink", title="TPS Link"),
        _field("InstallInstructions", title="Install Instructions"),
        _field("Third_x0020_Party_x0020_Device_x", title="Device Driver"),
    ]
    ctx = {
        "project": {
            "links": {
                "test_plan": "",
                "adp": "https://sp/adp.docx",
                "tps": "https://sp/tps",
                "install_instructions": "https://sp/install.pdf",
                "device_driver": "https://sp/driver.zip",
            }
        }
    }
    values = field_map.prefill(fields, ctx)
    assert values["Test_x0020_Plan"] == {
        "value": "https://sp/adp.docx",
        "source": "project.links.adp",
    }
    assert values["TPSLink"]["value"] == "https://sp/tps"
    assert values["InstallInstructions"]["value"] == "https://sp/install.pdf"
    assert values["Third_x0020_Party_x0020_Device_x"]["value"] == "https://sp/driver.zip"


def test_fit_choices_keeps_typed_value_for_fill_in(tmp_path):
    field_map = _map(tmp_path)
    field = Field(
        internal_name="Title",
        entity_name="Title",
        title="Title",
        type="MultiChoice",
        choices=["Carrier", "Panels"],
        fill_in=True,
    )
    values = field_map.prefill([field], {"cpr": {"part_name": "carrier, Custom Rig"}})
    assert values == {
        "Title": {"value": ["Carrier", "Custom Rig"], "source": "cpr.part_name"}
    }

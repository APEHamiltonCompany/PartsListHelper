import json
from unittest.mock import MagicMock

import pytest

from app.field_map import build_context, load_field_map
from app.schema import Field, build_payload, load_schema, validate
from app.settings import resource_path
from app.sharepoint.client import SharePointClient


@pytest.fixture
def fields():
    return load_schema(resource_path("config/sample_schema.json"))


@pytest.fixture
def fmap():
    return load_field_map(resource_path("config/field_map.yaml"))


def _part(sharepoint_id=""):
    return {"origin": {"cpr": {"sk_pn": "SK-100", "sharepoint_id": sharepoint_id, "part_name": "Bracket", "quantity": 2.0, "price": 10.0}, "so_match": {}}}


PROJECT = {
    "customer": "Medimmune",
    "so": ["SO-295546", "SO-296000"],
    "ape_sheet": {"me": "Jane Doe", "ae": "", "instrument": "STAR, Custom Rig"},
    "links": {"design_review": "https://example.com/dr"},
}


def test_field_map_matches_every_live_column(fields, fmap):
    assert fmap.unmatched_titles(fields) == []
    titles = {item.title for item in fields}
    assert set(fmap.file_link_fields) <= titles


def test_prefill_against_live_schema(fields, fmap):
    values = fmap.prefill(fields, build_context(PROJECT, _part(), {"email": "me@hamiltoncompany.com"}))
    by_title = {item.title: values.get(item.internal_name, {}).get("value") for item in fields}
    assert by_title["Title"] == "Bracket"
    assert by_title["Part Number"] == "SK-100"
    assert by_title["Sales Order #"] == "SO-295546, SO-296000"
    assert by_title["Account"] == "Medimmune"
    assert by_title["Automation Engineer"] == "me@hamiltoncompany.com"
    assert by_title["Mechanical Engineer"] == "Jane Doe"
    assert by_title["Instrument"] == ["STAR"]
    assert by_title["Release Status"] == "New Custom"
    assert by_title["Quantity"] == 2.0


def test_release_status_repeat_when_ape_id_present(fields, fmap):
    values = fmap.prefill(fields, build_context(PROJECT, _part("APE-77"), {}))
    status = next(item for item in fields if item.title == "Release Status")
    assert values[status.internal_name]["value"] == "Repeat Custom"


def test_remaining_required_fields_are_user_entry(fields, fmap):
    values = fmap.prefill(fields, build_context(PROJECT, _part(), {"email": "me@x.com"}))
    flat = {name: entry["value"] for name, entry in values.items()}
    missing = {msg.split("'")[1] if "'" in msg else msg for msg in validate(fields, flat)}
    assert len(validate(fields, flat)) == 2
    assert any("Orientation" in msg for msg in validate(fields, flat))
    assert any("Device" in msg for msg in validate(fields, flat))
    assert missing


def test_payload_resolves_people(fields, fmap):
    values = fmap.prefill(fields, build_context(PROJECT, _part(), {"email": "me@x.com"}))
    flat = {name: entry["value"] for name, entry in values.items()}
    payload = build_payload(fields, flat, resolve_user=lambda who: {"Jane Doe": 5, "me@x.com": 9}[who])
    assert payload["Hardware_x0020_EngineerId"] == {"results": [5]}
    assert payload["Applications_x0020_SpecialistId"] == {"results": [9]}


def _client(response_payload):
    client = SharePointClient.__new__(SharePointClient)
    client._post_json = MagicMock(side_effect=response_payload)
    return client


def test_search_user_picks_exact_display_name():
    entries = [{"Key": "i:0#.f|membership|jane@x.com", "DisplayText": "Jane Doe"}, {"Key": "i:0#.f|membership|janet@x.com", "DisplayText": "Janet Doe"}]
    client = _client([{"d": {"ClientPeoplePickerSearchUser": json.dumps(entries)}}])
    assert client.search_user("jane  doe") == "i:0#.f|membership|jane@x.com"


def test_search_user_ambiguous_raises():
    entries = [{"Key": "a", "DisplayText": "Jane A"}, {"Key": "b", "DisplayText": "Jane B"}]
    client = _client([{"d": {"ClientPeoplePickerSearchUser": json.dumps(entries)}}])
    with pytest.raises(ValueError, match="Cannot resolve person"):
        client.search_user("Jane")


def test_ensure_user_by_name_uses_search():
    entries = [{"Key": "i:0#.f|membership|jane@x.com", "DisplayText": "Jane Doe"}]
    client = _client([{"d": {"ClientPeoplePickerSearchUser": json.dumps(entries)}}, {"d": {"Id": 42}}])
    assert client.ensure_user("Jane Doe") == 42
    assert client._post_json.call_args_list[1].args[1] == {"logonName": "i:0#.f|membership|jane@x.com"}


def test_choice_field_drops_unknown_value():
    from app.field_map import FieldMap

    field = Field(internal_name="RS", entity_name="RS", title="Release Status", type="Choice", choices=["New Custom"])
    fmap = FieldMap(fields={"Release Status": ["cpr.x"]})
    assert fmap.prefill([field], {"cpr": {"x": "Bogus"}}) == {}

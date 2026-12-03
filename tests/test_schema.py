import json
from datetime import date, datetime

import pytest

from app.schema import Field, build_payload, fields_from_api, load_schema, save_schema, validate


def _field(**kwargs):
    base = {
        "internal_name": "Field",
        "entity_name": "Field",
        "title": "Field",
        "type": "Text",
    }
    base.update(kwargs)
    return Field(**base)


def test_text_is_truncated_to_max_length():
    field = _field(max_length=4)
    assert build_payload([field], {"Field": "abcdef"}) == {"Field": "abcd"}


def test_note_is_not_truncated():
    field = _field(type="Note", max_length=4)
    assert build_payload([field], {"Field": "abcdef"}) == {"Field": "abcdef"}


def test_number_and_currency_strip_formatting():
    number = _field(internal_name="N", entity_name="N", type="Number")
    currency = _field(internal_name="C", entity_name="C", type="Currency")
    payload = build_payload([number, currency], {"N": "1,234.5", "C": "$9.99"})
    assert payload == {"N": 1234.5, "C": 9.99}


def test_integer_conversion():
    field = _field(internal_name="I", entity_name="I", type="Integer")
    assert build_payload([field], {"I": "12"}) == {"I": 12}


def test_boolean_accepts_words_and_numbers():
    field = _field(internal_name="B", entity_name="B", type="Boolean")
    assert build_payload([field], {"B": "yes"}) == {"B": True}
    assert build_payload([field], {"B": "true"}) == {"B": True}
    assert build_payload([field], {"B": "1"}) == {"B": True}
    assert build_payload([field], {"B": "no"}) == {"B": False}


def test_choice_must_be_in_choices():
    field = _field(internal_name="Ch", entity_name="Ch", title="Colour", type="Choice",
                   choices=["Red", "Blue"])
    assert build_payload([field], {"Ch": "Red"}) == {"Ch": "Red"}
    with pytest.raises(ValueError) as info:
        build_payload([field], {"Ch": "Green"})
    assert "Colour" in str(info.value)


def test_multichoice_from_list_and_semicolons():
    field = _field(internal_name="M", entity_name="M", type="MultiChoice")
    expected = {"__metadata": {"type": "Collection(Edm.String)"}, "results": ["A", "B"]}
    assert build_payload([field], {"M": ["A", "B"]}) == {"M": expected}
    assert build_payload([field], {"M": "A; B"}) == {"M": expected}


def test_datetime_accepts_date_datetime_and_strings():
    field = _field(internal_name="D", entity_name="D", type="DateTime")
    assert build_payload([field], {"D": date(2026, 3, 4)}) == {"D": "2026-03-04T00:00:00"}
    assert build_payload([field], {"D": datetime(2026, 3, 4, 5, 6)}) == {"D": "2026-03-04T05:06:00"}
    assert build_payload([field], {"D": "2026-03-04T05:06:00"}) == {"D": "2026-03-04T05:06:00"}
    assert build_payload([field], {"D": "03/04/2026"}) == {"D": "2026-03-04T00:00:00"}


def test_url_from_string_and_mapping():
    field = _field(internal_name="U", entity_name="U", type="URL")
    expected = {"__metadata": {"type": "SP.FieldUrlValue"}, "Url": "https://x/y", "Description": ""}
    assert build_payload([field], {"U": "https://x/y"}) == {"U": expected}
    described = build_payload([field], {"U": {"url": "https://x/y", "description": "link"}})
    assert described["U"]["Description"] == "link"


def test_user_uses_resolver_and_accepts_ids():
    field = _field(internal_name="Owner", entity_name="Owner", type="User")
    assert build_payload([field], {"Owner": 9}) == {"OwnerId": 9}
    payload = build_payload([field], {"Owner": "a@b.com"}, resolve_user=lambda value: 31)
    assert payload == {"OwnerId": 31}


def test_usermulti_and_lookups():
    user_multi = _field(internal_name="Team", entity_name="Team", type="UserMulti")
    lookup = _field(internal_name="Ref", entity_name="Ref", type="Lookup")
    lookup_multi = _field(internal_name="Refs", entity_name="Refs", type="LookupMulti")
    payload = build_payload(
        [user_multi, lookup, lookup_multi],
        {"Team": "a@b.com; c@d.com", "Ref": "5", "Refs": [6, 7]},
        resolve_user=lambda value: 1 if value.startswith("a") else 2,
    )
    assert payload == {
        "TeamId": {"results": [1, 2]},
        "RefId": 5,
        "RefsId": {"results": [6, 7]},
    }


def test_unknown_type_falls_back_to_text():
    field = _field(internal_name="X", entity_name="X", type="Computed")
    assert build_payload([field], {"X": 5}) == {"X": "5"}


def test_empty_values_are_skipped():
    field = _field()
    assert build_payload([field], {"Field": ""}) == {}
    assert build_payload([field], {"Field": None}) == {}
    assert build_payload([field], {}) == {}


def test_validate_reports_missing_required_by_title():
    required = _field(internal_name="PN", entity_name="PN", title="Part Number", required=True)
    optional = _field(internal_name="Note", entity_name="Note", title="Note")
    problems = validate([required, optional], {"Note": "x"})
    assert problems == ["Part Number is required"]
    assert validate([required], {"PN": "SK-1"}) == []


def test_fields_from_api_and_schema_roundtrip(tmp_path):
    raw = [
        {
            "InternalName": "Colour",
            "EntityPropertyName": "Colour",
            "Title": "Colour",
            "TypeAsString": "Choice",
            "Required": True,
            "Choices": {"results": ["Red", "Blue"]},
            "AllowMultipleValues": False,
            "LookupList": "",
            "Description": "pick one",
            "DefaultValue": "Red",
            "MaxLength": 255,
        }
    ]
    fields = fields_from_api(raw)
    assert fields[0].choices == ["Red", "Blue"]
    assert fields[0].required is True
    path = save_schema(fields, tmp_path / "schema.json")
    assert load_schema(path) == fields
    assert load_schema(tmp_path / "missing.json") == []


def test_fields_from_api_reads_fill_in_choice():
    raw = [
        {
            "InternalName": "Device",
            "EntityPropertyName": "Device",
            "Title": "Device",
            "TypeAsString": "MultiChoice",
            "FillInChoice": True,
            "Choices": {"results": ["Carrier"]},
        },
        {
            "InternalName": "Orientation",
            "EntityPropertyName": "Orientation",
            "Title": "Orientation",
            "TypeAsString": "MultiChoice",
            "FillInChoice": False,
            "Choices": {"results": ["LHS"]},
        },
    ]
    fields = fields_from_api(raw)
    assert fields[0].fill_in is True
    assert fields[1].fill_in is False


def test_load_schema_tolerates_missing_fill_in_and_unknown_keys(tmp_path):
    path = tmp_path / "schema.json"
    path.write_text(
        json.dumps(
            [
                {
                    "internal_name": "Device",
                    "entity_name": "Device",
                    "title": "Device",
                    "type": "MultiChoice",
                    "unexpected_key": "ignored",
                }
            ]
        ),
        encoding="utf-8",
    )
    fields = load_schema(path)
    assert fields[0].fill_in is False
    assert fields[0].title == "Device"


def test_choice_fill_in_accepts_off_list_value():
    field = _field(
        internal_name="D",
        entity_name="D",
        title="Device",
        type="Choice",
        choices=["Carrier"],
        fill_in=True,
    )
    assert build_payload([field], {"D": "Custom Rig"}) == {"D": "Custom Rig"}


def test_choice_without_fill_in_rejects_off_list_value():
    field = _field(
        internal_name="D",
        entity_name="D",
        title="Device",
        type="Choice",
        choices=["Carrier"],
    )
    with pytest.raises(ValueError):
        build_payload([field], {"D": "Custom Rig"})

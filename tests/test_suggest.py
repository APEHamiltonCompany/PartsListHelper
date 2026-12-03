from app.suggest import suggest_device, suggest_orientation

DEVICES = [
    "MFX Module",
    "Carrier",
    "Enclosure",
    "Labware Adapter",
    "CORE Tools",
    "Robot Arms",
    "HHS",
    "HHC",
    "TCC",
    "Plate Sealer",
    "ID Decapper",
    "Thermo Cytomat",
    "Inheco ODTC",
    "Inheco CPAC",
    "Inheco HPAC",
    "Tables",
    "Panels",
    "Grippers",
]
ORIENTATIONS = [
    "LHS",
    "RHS",
    "Rear",
    "B Cab",
    "D Cab",
    "On-Deck",
    "Off-Deck",
    "In-Deck",
    "Panels/Doors",
]


def test_suggest_device_matches_keywords():
    assert suggest_device("VANT 3x RHS ODTC INTG", DEVICES) == ["Inheco ODTC"]
    assert suggest_device("carrier for the plate", DEVICES) == ["Carrier"]
    assert suggest_device("Enclosure panels", DEVICES) == ["Enclosure", "Panels"]
    assert suggest_device("co-re tool", DEVICES) == ["CORE Tools"]
    assert suggest_device("CORE Tools", DEVICES) == ["CORE Tools"]


def test_suggest_device_matches_exact_choice_names():
    assert suggest_device("Inheco HPAC module", DEVICES) == ["Inheco HPAC"]
    assert suggest_device("thermo cytomat", DEVICES) == ["Thermo Cytomat"]


def test_suggest_device_filters_to_available_choices():
    assert suggest_device("carrier", ["Enclosure"]) == []
    assert suggest_device("carrier", []) == []


def test_suggest_device_returns_choice_order_and_dedupes():
    choices = ["Panels", "Carrier", "Tables"]
    assert suggest_device("carrier on the table with panels", choices) == [
        "Panels",
        "Carrier",
        "Tables",
    ]
    assert suggest_device("carrier carrier", ["Carrier"]) == ["Carrier"]


def test_suggest_device_ignores_empty_text():
    assert suggest_device("", DEVICES) == []
    assert suggest_device(None, DEVICES) == []


def test_suggest_orientation_matches_keywords():
    assert suggest_orientation("VANT 3x RHS ODTC", ORIENTATIONS) == ["RHS"]
    assert suggest_orientation("left side of the deck", ORIENTATIONS) == ["LHS"]
    assert suggest_orientation("on deck", ORIENTATIONS) == ["On-Deck"]
    assert suggest_orientation("on-deck", ORIENTATIONS) == ["On-Deck"]
    assert suggest_orientation("b-cab", ORIENTATIONS) == ["B Cab"]
    assert suggest_orientation("d cab", ORIENTATIONS) == ["D Cab"]


def test_suggest_orientation_filters_to_available_choices():
    assert suggest_orientation("rhs", ["LHS"]) == []
    assert suggest_orientation("rear", ORIENTATIONS) == ["Rear"]

"""Keyword suggestions for the required Device and Orientation fields."""
from __future__ import annotations

import re

DEVICE_KEYWORDS = (
    (("carrier",), "Carrier"),
    (("enclosure",), "Enclosure"),
    (("table",), "Tables"),
    (("panel", "door"), "Panels"),
    (("gripper", "finger"), "Grippers"),
    (("adapter", "adaptor"), "Labware Adapter"),
    (("mfx",), "MFX Module"),
    (("core tool", "co-re tool", "coretool"), "CORE Tools"),
    (("robot arm", "arm"), "Robot Arms"),
    (("hhs",), "HHS"),
    (("hhc",), "HHC"),
    (("tcc",), "TCC"),
    (("sealer",), "Plate Sealer"),
    (("decapper",), "ID Decapper"),
    (("cytomat",), "Thermo Cytomat"),
    (("odtc",), "Inheco ODTC"),
    (("cpac",), "Inheco CPAC"),
    (("hpac",), "Inheco HPAC"),
)
ORIENTATION_KEYWORDS = (
    (("lhs", "left"), "LHS"),
    (("rhs", "right"), "RHS"),
    (("rear", "back"), "Rear"),
    (("b cab", "b-cab"), "B Cab"),
    (("d cab", "d-cab"), "D Cab"),
    (("on-deck", "on deck"), "On-Deck"),
    (("off-deck", "off deck"), "Off-Deck"),
    (("in-deck", "in deck"), "In-Deck"),
    (("panel", "door"), "Panels/Doors"),
)


def _pattern(keyword: str) -> re.Pattern:
    tokens = [re.escape(token) for token in re.split(r"[\s\-]+", keyword) if token]
    body = "[ -]?".join(tokens) + "s?"
    return re.compile(r"(?<![a-z0-9])" + body + r"(?![a-z0-9])")


def _suggest(text: str, choices: list[str], keywords) -> list[str]:
    haystack = " ".join(str(text or "").split()).lower()
    if not haystack:
        return []
    allowed: dict[str, str] = {}
    for choice in choices or []:
        name = str(choice or "").strip()
        if name:
            allowed.setdefault(name.lower(), name)
    hits: set[str] = set()
    for words, target in keywords:
        name = allowed.get(str(target).lower())
        if name is None:
            continue
        if any(_pattern(word).search(haystack) for word in words):
            hits.add(name)
    for key, name in allowed.items():
        if key in haystack:
            hits.add(name)
    return [name for key, name in allowed.items() if name in hits]


def suggest_device(text: str, choices: list[str]) -> list[str]:
    """Return the Device choices that the part text points at."""
    return _suggest(text, choices, DEVICE_KEYWORDS)


def suggest_orientation(text: str, choices: list[str]) -> list[str]:
    """Return the Orientation choices that the part text points at."""
    return _suggest(text, choices, ORIENTATION_KEYWORDS)

"""Separate verified postal suffixes from meaningful address text."""
import re

import pandas as pd


def _text(value):
    if value is None or pd.isna(value):
        return ""
    return " ".join(str(value).split())


def strip_address_suffix(row):
    """Retain street/locality; remove only matching, separately exported suffixes.

    Use the supplied location fields (or those already filled by PIN lookup).
    Never remove an arbitrary state name or a city embedded in a street name.
    Leave unknown or conflicting location text in place for review.
    """
    address = _text(row.get("address_line_1"))
    if not address:
        return ""

    candidates = []
    for field, labels in (
        ("pincode", r"(?:PIN(?:\s*CODE)?|POSTAL\s*CODE)"),
        ("country", r"COUNTRY"),
        ("state", r"STATE"),
        ("district", r"(?:DISTRICT|DIST\.?)"),
        ("city", r"CITY"),
    ):
        value = _text(row.get(field))
        if field == "pincode":
            match = re.fullmatch(r"(\d{6})(?:\.0+)?", value)
            value = match.group(1) if match else ""
        if not value or value == ".":
            continue
        # Full-word end matches only; punctuation may separate postal parts.
        literal = r"\s+".join(re.escape(part) for part in value.split())
        candidates.append((value, re.compile(
            r"(?<![\w])(?:" + labels + r"(?:\s*[:.\-]\s*|\s+))?"
            + literal + r"[\s,;.:/\-]*$", re.I)))

    # Prefer the longest suffix, including an explicit label, if two fields
    # have the same value (e.g. Mumbai is both city and district).
    while address:
        matches = []
        for _, pattern in candidates:
            match = pattern.search(address)
            if match:
                prefix = address[:match.start()]
                if re.search(r"\b(?:NEW|OLD|NAVI|GREATER)\s+$", prefix, re.I):
                    continue
                matches.append(match)
        if not matches:
            break
        match = min(matches, key=lambda match: match.start())
        address = address[:match.start()].rstrip(" ,;.:/-")
    return address

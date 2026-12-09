"""
msl.py
Master SKU List (MSL) lookup + the board-label mapping for the fields the
production tracker needs filled on every Troll Co order.

Source of truth is the "TC & WN Master SKU Lists" Google Sheet (TC - Master SKU
tab). The parser reads a flattened snapshot, msl.csv (one row per TC design),
built by build_msl.py. msl.csv is gitignored: copy it next to the parser on the
droplet (see README). If it is missing every lookup returns None and the item
simply gets a "could not auto-fill" note, same as before this module existed.

Nothing here guesses. A value that is ambiguous (several countries of origin) or
that the Monday board has no option for is returned as None WITH a reason, so the
caller can leave the field blank and say why. A dropdown label the board does not
have would otherwise fail the whole Monday item.
"""

import csv
import os
import re
from pathlib import Path

MSL_PATH = Path(os.environ.get("MSL_CSV") or Path(__file__).parent / "msl.csv")

_cache = None


def _load():
    global _cache
    if _cache is None:
        _cache = {}
        if MSL_PATH.exists():
            with open(MSL_PATH, newline="", encoding="utf-8") as f:
                for row in csv.DictReader(f):
                    _cache[row["design_sku"].strip().upper()] = row
    return _cache


def lookup(tc_number):
    """MSL row (dict) for a TC design number like 'TC3438', or None."""
    if not tc_number:
        return None
    m = re.search(r"\bTC\d{3,}[A-Z]?\b", str(tc_number).upper())
    return _load().get(m.group(0)) if m else None


# ---------------------------------------------------------------------------
# GARMENT ORIGIN — exact labels on the board's dropdown (read off the board
# Dec 2026). US / CAD / SPLIT on the board are destinations, not countries, so
# Canada / USA are deliberately not mapped.
# ---------------------------------------------------------------------------
BOARD_ORIGINS = {
    "china": "CHINA", "pakistan": "PAKISTAN", "nicaragua": "Nicaragua",
    "mexico": "Mexico", "india": "India", "vietnam": "Vietnam",
}


_ORIGIN_FIXES = {"guatamala": "Guatemala"}  # typos seen on the Master SKU List


def board_origins(country):
    """
    Master SKU List country text -> list of GARMENT ORIGIN labels. Multi-country
    values ("China / Pakistan") split into several labels. Countries the board
    already has use its exact spelling; any other is written as the sheet spells it
    (typos corrected) and the item is created with create_labels_if_missing.
    """
    out = []
    for part in re.split(r"\s*(?:/|,|&|;|\band\b|\bor\b)\s*", (country or "").strip(), flags=re.I):
        part = part.strip()
        if not part:
            continue
        key = part.lower()
        label = BOARD_ORIGINS.get(key) or _ORIGIN_FIXES.get(key) or (
            part if part != part.lower() and part != part.upper() else part.title())
        if label not in out:
            out.append(label)
    return out


def is_new_origin(label):
    return label not in BOARD_ORIGINS.values()


_MADE_IN_RE = re.compile(r"\b(?i:made in) ([A-Z][A-Za-z ]+?)(?:[.,;\n]|$)")


def made_in(text):
    """The one country the PDF's product copy says it is made in, or None."""
    found = {m.strip() for m in _MADE_IN_RE.findall(text or "")}
    return found.pop() if len(found) == 1 else None


# ---------------------------------------------------------------------------
# GARMENT DESCRIPTION — exact labels on the board's status column. First match
# wins, so order matters ("Crewneck Tee" is a tee; "Hooded Long Sleeve" a hoodie).
# BEANIE is the board's placeholder label, so beanies go to TOQUE.
# ---------------------------------------------------------------------------
_DESCRIPTION_RULES = [
    (r"\b(hat|cap|trucker|snapback|visor)\b", "HAT"),
    (r"\b(beanie|toque)\b", "TOQUE"),
    (r"\b(hoodie|hoody|hooded|zip[- ]?up)\b", "HOODIE"),
    (r"\blong[- ]?sleeve\b", "LONG SLEEVE T"),
    (r"\b(tee|t-shirt|tshirt)\b", "T SHIRT"),
    (r"\b(crew[- ]?neck|sweatshirt|pullover)\b", "CREW NECK"),
    (r"\btank\b", "TANK TOP"),
    (r"\b(jacket|vest)\b", "JACKET"),
    (r"\bpolo\b", "POLO"),
    (r"\bshorts\b", "SHORTS"),
    (r"\b(pants?|joggers?)\b", "PANT"),
    (r"\b(bag|tote)\b", "BAG"),
    (r"\bblanket\b", "BLANKET"),
]


def board_description(*texts):
    """First board GARMENT DESCRIPTION label any of the given texts maps to, else None."""
    for text in texts:
        if not text:
            continue
        for pattern, label in _DESCRIPTION_RULES:
            if re.search(pattern, str(text), re.IGNORECASE):
                return label
    return None

"""
transform.py
Takes a parsed CommonSku SO dict (from parse_commonsku_so.py) and returns
a Monday.com-ready dict with field names and values matching the board.

Usage:
    from parse_commonsku_so import parse
    from transform import to_monday

    order = parse("SALES_ORDER-70443.pdf")
    for product in order["products"]:
        monday_item = to_monday(order, product)
"""

import re
from datetime import datetime

import msl
import geo


# ---------------------------------------------------------------------------
# Lookup tables
# ---------------------------------------------------------------------------

IMPRINT_TYPE_MAP = {
    "screenprinting":                    "SCREEN PRINT",
    "embroidery":                        "EMBROIDERY",
    "dtf":                               "DTF",
    "direct to film":                    "DTF",
    "dtg":                               "DTF",   # Monday uses DTF for DTG
    "direct to garment":                 "DTF",
    "digital direct to garment":         "DTF",
    "digital direct to garment (dtg)":   "DTF",
    "digital transfer print":            "DTF",
    "heat transfer":                     "SCREEN PRINT",
    "patch":                             "PATCHES",
    "chenille patch":                    "CHENILLE PATCH",
    "dtf patch":                         "DTF PATCH",
    "tackle twill":                      "Tackle Twill",
    "applique":                          "APPLIQUE",
    "flocking":                          "FLOCKING",
    "pad printing":                      "PAD PRINTING",
    "custom fabric label":               None,   # drives label flags, not decoration type
    "other":                             None,   # mockups etc
}

SPECIALTY_INK_KEYWORDS = [
    "glow in the dark",
    "puff",
    "hd ink",
    "gloss",
    "foil",
    "metallic",
    "discharge",
    "neon",
    "water base",
    "suede",
]

# ---------------------------------------------------------------------------
# Client-level overrides
# Fields listed here will be forced to YES for matching clients,
# regardless of what the PDF says. Add clients as needed.
# Keys are lowercase substrings to match against the client name.
# ---------------------------------------------------------------------------

CLIENT_OVERRIDES = {
    # Format: "client name substring (lowercase)": {"FIELD": "VALUE", ...}
    # Example:
    # "troll co": {"BARCODE NEEDED": "YES", "POLY BAG": "YES"},
}


# ---------------------------------------------------------------------------
# Valid LOCATIONS dropdown options from Monday board (exact match required)
# Anything not in this set is a finishing/label field handled separately
VALID_LOCATIONS = {
    "FRONT CHEST", "LEFT CHEST", "RIGHT CHEST",
    "RIGHT SLEEVE", "LEFT SLEEVE",
    "FULL BACK", "BACK PRINT", "BACK CENTER", "BACK POCKET",
    "LEFT THIGH", "RIGHT THIGH", "LEFT CALF", "RIGHT CALF",
    "FRONT CENTER", "BOTTOM LEFT",
    "HAT - RIGHT SIDE", "HAT - LEFT SIDE", "HAT - BACK CENTER", "HAT - FRONT",
    "WRIST", "NECK LABEL",
    "ALL OVER",
    "RIGHT HIP", "LEFT HIP", "RIGHT LEG", "LEFT LEG",
    "Left Cuff", "Right Cuff", "Hat Interior label",
    "PRINTED NECK TAG", "CUSTOM CLIP LABEL",
    "BLANK",
    # Hat-specific
    "FRONT CENTRE", "BACK CENTRE", "RIGHT SIDE", "LEFT SIDE",
    "CLIP LABEL", "FRONT PATCH",
    "LEFT SIDE - EMBROIDERY", "RIGHT SIDE - EMBROIDERY",
    "BACK - EMBROIDERY", "FRONT - EMBROIDERY",
}

# These valid locations are handled by dedicated Monday fields, not LOCATIONS column
LOCATIONS_SEPARATE = {
    "interior neck label",
    "printed neck tag",
    "printed neck label",
    "custom clip label",
    "custom woven label",
    "woven label",
    "woven neck label",
    "mockup",
    "clip label",
    "interior taping",
    "satin care tear away label",
    "woven brand clip label",
    "tech pack",
    "hang tag",
    "hangtag",
    "hang tag reference",
}


def _is_body_woven_label(loc):
    """
    True for a woven label sewn onto the body as the decoration
    ("Woven Label - Left Chest", "Woven Label - Front Upper Left Side Pocket"),
    as opposed to neck labels and hem/clip labels.
    """
    l = loc.lower()
    return (
        ("woven label" in l or "sewn label" in l)
        and not any(k in l for k in ("neck", "hem", "clip", "bottom left", "interior"))
        # must name a body placement — "Custom Woven Label" alone is a finishing label
        and bool(re.search(r"\b(chest|pocket|sleeve|back|front|thigh|hip)\b", l))
    )


# ---------------------------------------------------------------------------
# Field transformers
# ---------------------------------------------------------------------------

def _client_name(client, full_text=""):
    """Strip trailing punctuation from client name. Avid's own account is billed as
    "Avid Apparel Internal"; the team names the tracker item "Avid Internal - <program>"
    (program = last word of the SO title, e.g. "... - Dad - Barstool")."""
    name = client.rstrip(".,") if client else None
    if name and re.match(r"avid apparel internal$", name, re.IGNORECASE):
        # the title can wrap onto a second line, so read up to the SHIPPING ADDRESS header
        m = re.search(r"^\d{2}\.\d{2}\.\d{4}\s*//(.+?)^SHIPPING ADDRESS", full_text or "", re.MULTILINE | re.DOTALL)
        if m and re.search(r"-\s*barstool\s*$", m.group(1).strip(), re.IGNORECASE):
            return "Avid Internal - Barstool"
    return name


# Avid category prefixes that sit between "AV" and the supplier's style code
# (AVN6210 -> 6210, AVCS1025 -> 1025, AVSWeRK250LS -> WeRK250LS). Longer codes first.
_AV_CATEGORY_RE = re.compile(r"^AV(?:CS|LS|OC|C|L|M|N|S|W|Z)(?=[A-Za-z]*\d)")
# Unknown category: the supplier code starts with its own brand letters
# (AVIND330BLV -> IND330BLV), so only "AV" is dropped.
_AV_ONLY_RE = re.compile(r"^AV(?=[A-Za-z]{2,}\d)")


def _strip_av_prefix(code):
    if _AV_CATEGORY_RE.match(code):
        return _AV_CATEGORY_RE.sub("", code)
    return _AV_ONLY_RE.sub("", code)


def _garment_style(style_code):
    """
    Strip Avid category prefix (AVN, AVL, AVOC etc.) → numeric only.
    Plain AV + digits (e.g. AV4502) kept as-is — AV alone is not a category prefix.
    Preserve brand-specific prefixes (TB, TC, HB etc.) as-is.
    Accepts a list of codes (merged SKUs) and returns comma-separated result.
    Examples: AVN6210 → 6210, AVL1605 → 1605, AVOC9505 → 9505
              AV4502 → AV4502, TB0063 → TB0063
    """
    if isinstance(style_code, list):
        return ", ".join(
            _strip_av_prefix(c) for c in style_code if c
        ) or None
    if not style_code:
        return None
    return _strip_av_prefix(style_code)


def _in_hands_date(date_str):
    """Convert 'Apr 06, 2026' → '2026-04-06'."""
    if not date_str:
        return None
    for fmt in ("%b %d, %Y", "%B %d, %Y"):
        try:
            return datetime.strptime(date_str, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return date_str  # return as-is if format unrecognised


# Normalise PDF location names to Monday dropdown values
LOCATION_NORMALISE = {
    # Centre/Center spelling variants
    "FRONT CENTRE":             "FRONT CENTER",
    "FRONT & CENTRE":           "FRONT CENTER",
    "FRONT & CENTER":           "FRONT CENTER",
    "BACK CENTRE":              "BACK CENTER",
    "FRONT CENTER":             "FRONT CENTER",
    "BACK CENTER":              "BACK CENTER",
    # "Print" suffix variants — strip the qualifier, keep the location
    "FRONT CHEST PRINT":        "FRONT CHEST",
    "LEFT CHEST PRINT":         "LEFT CHEST",
    "BACK PRINT":               "FULL BACK",
    "FULL BACK PRINT":          "FULL BACK",
    "FRONT PRINT":              "FRONT CHEST",
    "BACK CENTER PRINT":        "FULL BACK",
    "FRONT CENTRE PRINT":       "FRONT CENTER",
    "BACK CENTRE PRINT":        "FULL BACK",
    # Bare "Back" (e.g. "Back Embroidery" once the method word is dropped)
    "BACK":                     "FULL BACK",
    # Hat locations
    "HAT - FRONT":              "HAT - FRONT",
    "HAT - BACK CENTER":        "HAT - BACK CENTER",
    "HAT - BACK CENTRE":        "HAT - BACK CENTER",
    "HAT - LEFT SIDE":          "HAT - LEFT SIDE",
    "HAT - RIGHT SIDE":         "HAT - RIGHT SIDE",
    "HAT INTERIOR LABEL":       "Hat Interior label",
    # Hat embroidery descriptor style
    "LEFT SIDE - EMBROIDERY":   "HAT - LEFT SIDE",
    "RIGHT SIDE - EMBROIDERY":  "HAT - RIGHT SIDE",
    "BACK - EMBROIDERY":        "HAT - BACK CENTER",
    "FRONT PATCH":              "HAT - FRONT",
}


_HAT_TEXT_RE = re.compile(
    r"\b(hat|cap|trucker|snapback|beanie|toque|visor|brim)\b", re.IGNORECASE
)
# CommonSku names hat embroidery positions "Front Embroidery", "Left Embroidery", ...
# (optionally "Left Side Embroidery" / "Back Center Embroidery"). Only meaningful on hats.
_HAT_EMBROIDERY_LOC_RE = re.compile(
    r"^(FRONT|LEFT|RIGHT|BACK)(?:\s+(?:SIDE|CENTER|CENTRE))?\s*-?\s*EMBROIDERY$"
)
_HAT_EMBROIDERY_LOC_MAP = {
    "FRONT": "HAT - FRONT",
    "LEFT":  "HAT - LEFT SIDE",
    "RIGHT": "HAT - RIGHT SIDE",
    "BACK":  "HAT - BACK CENTER",
}


def _hat_location(loc, product_text):
    """
    Map a hat embroidery position ("Front Embroidery", "Left Embroidery", ...) to the
    Monday HAT - * dropdown value. Returns None for non-hat products or other locations,
    so e.g. "Front Embroidery" on a tee is left exactly as before.
    """
    if not product_text or not _HAT_TEXT_RE.search(product_text):
        return None
    m = _HAT_EMBROIDERY_LOC_RE.match(loc.upper().strip())
    return _HAT_EMBROIDERY_LOC_MAP[m.group(1)] if m else None


_LOC_METHOD_SUFFIX_RE = re.compile(
    r"\s+(EMBROIDERED PATCH|EMBROIDERED|PATCH|EMBROIDERY|PRINT|PRINTING|SCREENPRINT|SCREEN PRINT)$"
)
# Decoration-method words CommonSku users put in front of the placement,
# e.g. "Patch - Left Chest", "Woven Label - Left Chest".
_LOC_METHOD_PREFIX_RE = re.compile(
    r"^(EMBROIDERED PATCH|PATCH|EMBROIDERY|PRINT|SCREENPRINT|WOVEN LABEL|SEWN LABEL)\s*-\s*"
)


def _location_candidates(loc_upper):
    """
    Spellings to try for one DESIGN LOCATION, most literal first:
    the whole value, then without a leading method word ("Patch - Left Chest"),
    then the part before a trailing qualifier ("Front Chest Print - Reflective Ink").
    Each is also tried with a trailing method word dropped.
    """
    bases = [loc_upper]
    no_prefix = _LOC_METHOD_PREFIX_RE.sub("", loc_upper).strip()
    if no_prefix != loc_upper:
        bases.append(no_prefix)
    for b in list(bases):
        if " - " in b:
            bases.append(b.split(" - ", 1)[0].strip())
    out = []
    for b in bases:
        out.append(b)
        stripped = _LOC_METHOD_SUFFIX_RE.sub("", b).strip()
        if stripped != b:
            out.append(stripped)
    return out


def _normalise_location(loc, product_text=None):
    """
    Return the normalised location string for a PDF DESIGN LOCATION value.
    Order: hat embroidery positions -> explicit LOCATION_NORMALISE mapping ->
    the same lookup after dropping a trailing decoration-method word, so
    "Left Chest Embroidery" resolves to LEFT CHEST just as "Left Chest Print" does.
    """
    loc_upper = loc.upper().strip()
    hat = _hat_location(loc, product_text)
    if hat:
        return hat
    valid_upper = {v.upper() for v in VALID_LOCATIONS}
    normalised = LOCATION_NORMALISE.get(loc_upper, loc_upper)
    for cand in _location_candidates(loc_upper):
        alt = LOCATION_NORMALISE.get(cand, cand)
        if alt.upper() in valid_upper:
            return alt
    return normalised


def _locations(decoration_locations, product_text=None):
    """
    Build the LOCATIONS string from decoration locations.
    Normalises spelling variants and maps hat-specific descriptor locations
    to Monday dropdown values. Excludes label/finishing locations.

    product_text (the line item's title/name) lets hat embroidery positions such as
    "Front Embroidery" map to HAT - FRONT; it is only used to recognise hats.
    """
    locs = []
    for loc in decoration_locations:
        # Skip anything handled by a dedicated field (body woven labels are decoration)
        if (any(excl in loc.lower() for excl in LOCATIONS_SEPARATE)
                and not _is_body_woven_label(loc)):
            continue
        # Normalise to Monday's exact label if a mapping exists
        normalised = _normalise_location(loc, product_text)
        # Only include if it's a known valid dropdown option, emitting Monday's
        # exact label spelling (case matters — e.g. "Right Cuff", not "RIGHT CUFF")
        canonical = {v.upper(): v for v in VALID_LOCATIONS}.get(normalised.upper())
        if canonical and canonical not in locs:
            locs.append(canonical)
    return ", ".join(locs) if locs else None


def _location_colours(product, product_text=None):
    """Colour count per LOCATIONS entry, in the same order as _locations().
    A location printed twice keeps its largest count; unknown counts default to 1."""
    canon = {v.upper(): v for v in VALID_LOCATIONS}
    counts = {}
    for loc, n in product.get("decoration_colours", []):
        if (any(excl in loc.lower() for excl in LOCATIONS_SEPARATE)
                and not _is_body_woven_label(loc)):
            continue
        c = canon.get(_normalise_location(loc, product_text).upper())
        if c:
            counts[c] = max(counts.get(c, 0), n)
    locs = (_locations(product.get("decoration_locations", []), product_text) or "")
    names = [l.strip() for l in locs.split(",") if l.strip()]
    if not names:
        return None
    return ",".join(str(counts.get(n) or 1) for n in names)


def _garment_imprint_types(product):
    """
    Imprint types that decorate the garment itself. A neck label that happens to be
    screen printed is the neck tag (NECK TAG TYPE), not the decoration, so it is left
    out — unless nothing else is decorated, in which case the old behaviour stands.
    """
    pairs = product.get("decorations")
    if not pairs:
        return product.get("imprint_types", [])
    body = []
    for loc, imp in pairs:
        if "neck" in loc.lower() or imp.lower() == "other":
            continue
        if imp not in body:
            body.append(imp)
    return body or product.get("imprint_types", [])


def _decoration_type(imprint_types, full_text, decoration_locations=None):
    """
    Build DECORATION TYPE value(s) matching Monday's exact dropdown labels.
    Returns a comma-separated string of valid Monday decoration type labels.
    Specialty ink is detected and appended as Monday's closest matching label.
    """
    base_types = []
    for t in imprint_types:
        mapped = IMPRINT_TYPE_MAP.get(t.lower().strip())
        if mapped and mapped not in base_types:
            base_types.append(mapped)
    if any(_is_body_woven_label(l) for l in (decoration_locations or [])):
        base_types.append("SEW LABEL")

    if not base_types:
        return None

    # Detect specialty inks and pick the closest Monday label
    text_lower = full_text.lower()
    has_glow = "glow in the dark" in text_lower
    has_neon = "neon" in text_lower
    has_puff = any(kw in text_lower for kw in ["puff", "hd ink", "gloss", "foil"])

    if has_puff or has_glow or has_neon:
        base_types.append("**SPECIALTY INK (PUFF, HD, GLOSS, GLOW IN THE DARK")

    return ", ".join(base_types)


def _neck_tag_type(decoration_locations, full_text):
    """
    Returns NECK TAG TYPE value based on what's in the decoration locations.

    Printed neck tag:
      PRINT - NEW    — Printed Neck Tag location, no repeat markers
      PRINT - REPEAT — Printed Neck Tag location + RN in design name or "Repeat of PO"

    Woven neck label:
      WOVEN - NEW    — woven/neck label location, no repeat markers
      WOVEN - REPEAT — woven/neck label location + repeat markers

    Woven takes priority if both are present (unusual but possible).
    """
    is_repeat = bool(
        re.search(r"\bRN\b", full_text) or
        re.search(r"Repeat of PO", full_text, re.IGNORECASE)
    )

    has_woven_neck = any(
        any(kw in loc.lower() for kw in ["woven neck", "woven label", "neck label", "woven clip"])
        and "printed" not in loc.lower()  # "Printed Neck Label" is screenprinted, not woven
        and "hem" not in loc.lower()  # exclude woven hem labels — those are clip labels
        and not _is_body_woven_label(loc)  # chest/pocket woven labels are decoration
        for loc in decoration_locations
    )
    if has_woven_neck:
        return "WOVEN - REPEAT" if is_repeat else "WOVEN - NEW"

    has_printed_neck = any(
        "printed neck" in loc.lower() or
        ("heat transfer" in loc.lower() and "neck" in loc.lower())
        for loc in decoration_locations
    )
    if has_printed_neck:
        return "PRINT - REPEAT" if is_repeat else "PRINT - NEW"

    return None


def _neck_tag_details(full_text):
    """
    Extract the neck tag design name for both printed and woven neck tags.
    Checks for Printed Neck Tag first, then woven neck label locations.
    """
    blocks = re.split(r"(?=DESIGN NAME)", full_text)
    for block in blocks:
        loc_m = re.search(r"DESIGN LOCATION\s+(.+)", block)
        if not loc_m:
            continue
        loc = loc_m.group(1).lower()
        is_neck = (
            "printed neck" in loc or
            "heat transfer neck tag" in loc or
            ("woven" in loc and "neck" in loc and "hem" not in loc) or
            ("neck label" in loc and "hem" not in loc and "printed" not in loc) or
            ("heat transfer" in loc and "neck" in loc)
        )
        if is_neck:
            name_m = re.search(r"DESIGN NAME\s+(.+)", block)
            if name_m:
                name = name_m.group(1).strip()
                if "mockup" not in name.lower():
                    return name
    return None


def _neck_label_artwork(full_text):
    """
    Design name(s) of every neck label / neck tag artwork block (woven, heat transfer or
    printed), e.g. "TC8020P Woven Neck Label - NEW; TC5248C". Goes in the NECK LABEL ARTWORK
    column. Matches on "neck" in the location or imprint type; hem/clip labels and mockups are skipped.
    """
    names = []
    for block in re.split(r"(?=DESIGN NAME)", full_text or ""):
        loc_m = re.search(r"DESIGN LOCATION\s+(.+)", block)
        imp_m = re.search(r"IMPRINT TYPE\s+(.+)", block)
        name_m = re.search(r"DESIGN NAME\s+(.+)", block)
        if not (loc_m and name_m):
            continue
        where = (loc_m.group(1) + " " + (imp_m.group(1) if imp_m else "")).lower()
        name = name_m.group(1).strip()
        if "neck" in where and "hem" not in where and "mockup" not in name.lower() and "mock up" not in where:
            if name not in names:
                names.append(name)
    return "; ".join(names) or None


def _clip_label_details(full_text):
    """
    Extract the clip/woven label design name.
    Only matches hem/side clip labels, NOT woven neck labels
    (those go into NECK TAG DETAILS instead).
    """
    blocks = re.split(r"(?=DESIGN NAME)", full_text)
    for block in blocks:
        loc_m = re.search(r"DESIGN LOCATION\s+(.+)", block)
        if not loc_m:
            continue
        loc = loc_m.group(1).lower()
        if _is_body_woven_label(loc):
            continue
        is_clip = (
            "clip label" in loc or
            ("woven label" in loc and "neck" not in loc) or
            ("woven" in loc and "hem" in loc) or
            ("woven" in loc and "side" in loc)
        )
        if is_clip:
            name_m = re.search(r"DESIGN NAME\s+(.+)", block)
            if name_m:
                name = name_m.group(1).strip()
                if "mockup" not in name.lower():
                    return name
    return None


def _yes_no_flags(decoration_locations, services, full_text):
    """
    Derive YES/NO flags for finishing fields.
    Checks decoration locations, service names, and full text for keywords.
    """
    loc_text = " ".join(decoration_locations).lower()
    svc_text = " ".join(s["service"] for s in services).lower()
    combined = loc_text + " " + svc_text

    # Woven neck labels are NOT clip labels — split the detection
    loc_str = " ".join(decoration_locations).lower()
    svc_str = " ".join(s["service"] for s in services).lower()

    # Clip label: woven hem/side labels, explicit clip labels
    is_clip = any(
        ("clip label" in t.lower()) or
        ("woven label" in t.lower() and "neck" not in t.lower()
         and not _is_body_woven_label(t)) or
        ("woven" in t.lower() and "hem" in t.lower())
        for t in decoration_locations + [s["service"] for s in services]
        if isinstance(t, str)
    )

    # Hang tag: explicit hang tag location/service OR neck label in services
    is_hang_tag = (
        "hang tag" in loc_str or "hangtag" in loc_str or
        "hang tag reference" in loc_str or
        "hang tag" in svc_str or "hangtag" in svc_str or
        "neck label" in svc_str
    )

    return {
        "CLIP LABEL NEEDED?": "YES" if is_clip else "NO",
        "HANG TAG":           "YES" if is_hang_tag else "NO",
        "POLY BAG": "YES" if any(
            kw in loc_str + " " + svc_str for kw in ["poly bag", "bagging", "polybag"]
        ) or re.search(r"\b(bagging|polybag|poly[- ]bag|bagged)\b", (full_text or "").split("TERMS AND CONDITIONS")[0], re.IGNORECASE)
        else "NO",
        "BARCODE NEEDED": "YES" if "barcode" in loc_str + " " + svc_str else "NO",
    }


# ---------------------------------------------------------------------------
# Main transform
# ---------------------------------------------------------------------------

def _is_troll_co(client_name):
    """Returns True if the client is Troll Co. (case-insensitive, handles variants)."""
    if not client_name:
        return False
    normalised = client_name.lower().replace(" ", "").replace(".", "")
    return "trollco" in normalised


def _apply_client_overrides(flags, client_name):
    """
    Apply client-level overrides to YES/NO flags.
    Overrides are additive — they can only force YES, never force NO.
    """
    if not client_name:
        return flags
    client_lower = client_name.lower()
    for substring, overrides in CLIENT_OVERRIDES.items():
        if substring in client_lower:
            for field, value in overrides.items():
                flags[field] = value
    return flags


def _best_product_title(full_text):
    """
    Find the most complete product title line for artwork name extraction.
    PDFs sometimes render the title across two lines: a truncated /// line and a
    plain continuation line that starts with TC#### and the full artwork name.
    The line with the most content AFTER the TC number is the most complete.
    DESIGN NAME lines are excluded — they describe decoration, not the product title.
    Falls back to the longest /// line when no TC number appears anywhere.
    """
    import re as _re
    best_line = ''
    best_after_len = -1
    for line in full_text.split('\n'):
        line = line.strip()
        if line.startswith('DESIGN NAME'):
            continue
        tc_m = _re.search(r'\bTC\d{3,}\b', line)
        if not tc_m:
            continue
        after_len = len(line) - tc_m.end()
        if after_len > best_after_len:
            best_after_len = after_len
            best_line = line
    if best_line:
        return best_line
    # No TC number found — fall back to longest /// line
    triple_lines = _re.findall(r'[^\n]*///[^\n]+', full_text)
    return max((l.strip() for l in triple_lines), key=len, default='')


_TC_RUN_RE = r'\bTC\d{3,}\b(?:\s*&\s*TC\d{3,}\b)*'


def _title_tc_and_artwork(title):
    """
    Parse one product title string of the form
        ... - COLOUR - TC#### - ARTWORK NAME [- decoration]
    and return (tc_number, artwork_name); either can be None.

    Handles order-level titles that list several designs ("TC4103 & TC4102 - ARTWORK"):
    the whole "TC#### & TC####" run is skipped so the artwork name is not mistaken for
    "& TC4102". In that case the first TC in the run is returned.
    """
    import re as _re
    if not title:
        return None, None

    run = _re.search(_TC_RUN_RE, title)
    if not run:
        return None, None

    tc_number = _re.search(r'TC\d{3,}', run.group(0)).group(0)

    after_tc = title[run.end():]
    after_tc = _re.sub(r'^\s*[-\s]+', '', after_tc)

    decoration_kw = (r'Left Chest|Right Chest|Front Chest|Back Print|Full Back|'
                     r'Front Center|Left Sleeve|Right Sleeve|Hat|Replen|Replenishment')
    loc_match = _re.search(r'\s*-\s*(?:' + decoration_kw + r')', after_tc, _re.IGNORECASE)
    if loc_match:
        artwork = after_tc[:loc_match.start()].strip()
    else:
        dash_match = _re.search(r'\s*-\s*', after_tc)
        artwork = after_tc[:dash_match.start()].strip() if dash_match else after_tc.strip()
    return tc_number, (artwork or None)


def _get_tc_number(full_text, line_title=None):
    """
    Extract the TC style number (e.g. TC2320).

    Prefers the line item's own title (line_title) so multi-garment orders get the
    right TC per line. Falls back to the best title line in the whole PDF text, then to
    the first TC#### anywhere in the text.
    """
    import re as _re
    tc, _ = _title_tc_and_artwork(line_title)
    if tc:
        return tc
    title = _best_product_title(full_text)
    tc = _re.search(r'\bTC(\d{3,})\b', title)
    if tc:
        return f"TC{tc.group(1)}"
    # Final fallback: first TC#### anywhere in the text
    for line in full_text.split('\n'):
        tc = _re.search(r'\bTC(\d{3,})\b', line)
        if tc:
            return f"TC{tc.group(1)}"
    return None


def _get_artwork_name(full_text, line_title=None):
    """
    Extract the artwork/product name.
    Title structure: CLIENT_PO///STYLE DESC - COLOUR - TC#### - ARTWORK NAME - decoration

    Prefers the line item's own title (line_title) so each garment line on a
    multi-garment order gets its own artwork name. Falls back to the best title line in
    the whole PDF text (used when a wrapped title leaves the line item without a TC).
    """
    _, artwork = _title_tc_and_artwork(line_title)
    if artwork:
        return artwork
    _, artwork = _title_tc_and_artwork(_best_product_title(full_text))
    return artwork


_TITLE_DESCRIPTOR_RE = re.compile(
    r"\b(?:orders?|ordre|samples?|bulk|replen\w*|repeat|rush)\b|\sx\s",
    re.IGNORECASE,
)


def _artwork_after_colour(title, color):
    """
    Everything after the colour in a product title:
    "AVIND330BLV Boulevard Hood - Black - Core Hoodie" -> "Core Hoodie".
    Trailing BULK QTY / Replen markers and project / order-type descriptors are dropped,
    as in _primary_design_name.
    """
    if not title or not color:
        return None
    col = color.split("/")[0].strip().lower()
    parts = re.split(r"\s+-\s+", title)
    color_idx = next((j for j, p in enumerate(parts) if p.strip().lower() == col), None)
    if color_idx is None:
        color_idx = next((j for j, p in enumerate(parts) if col and col in p.lower()), None)
    if color_idx is None:
        return None
    remaining = parts[color_idx + 1:]
    suffix_re = re.compile(r'^(BULK\s*QTY|Replen\b|Replenishment)$', re.IGNORECASE)
    while remaining and suffix_re.match(remaining[-1].strip()):
        remaining.pop()
    if not remaining:
        return None
    kept = [remaining[0]]
    for seg in remaining[1:]:
        if _TITLE_DESCRIPTOR_RE.search(seg):
            break
        kept.append(seg)
    return " - ".join(p.strip() for p in kept).strip() or None


def _primary_design_name(full_text, color=None, title=None):
    """
    Extract artwork name for non-Troll Co orders.
    Prefers the // title line: splits by ' - ', takes segments after the color,
    strips trailing BULK QTY / Replen suffixes, joins with space.
    Falls back to first non-neck-tag DESIGN NAME block.
    """
    from_title = _artwork_after_colour(title, color)
    if from_title:
        return from_title
    lines = full_text.split('\n')
    for i, line in enumerate(lines):
        stripped = line.strip()
        if '//' not in stripped or '///' in stripped:
            continue
        combined = stripped
        if stripped.endswith('-') and i + 1 < len(lines):
            nxt = lines[i + 1].strip()
            if nxt and not re.match(r'^(SHIPPING|BILLING|TERMS|Page \d)', nxt):
                combined = stripped + ' ' + nxt
        if color:
            parts = combined.split(' - ')
            color_idx = next(
                (j for j, p in enumerate(parts) if color.lower() in p.lower()), None
            )
            if color_idx is not None:
                # Format A: artwork is after the color  e.g. "CODE Desc - Color - ArtworkName"
                remaining = parts[color_idx + 1:]
                suffix_re = re.compile(r'^(BULK\s*QTY|Replen\b|Replenishment)$', re.IGNORECASE)
                while remaining and suffix_re.match(remaining[-1].strip()):
                    remaining.pop()
                if remaining:
                    # Anything after the artwork name that reads like project / order-type
                    # text ("Retrokid x Big Comfy Couch Order", "DTF SAMPLE ORDER") is not
                    # part of the design name: keep the first segment, then stop at the
                    # first descriptor-looking segment.
                    kept = [remaining[0]]
                    for seg in remaining[1:]:
                        if _TITLE_DESCRIPTOR_RE.search(seg):
                            break
                        kept.append(seg)
                    return ' '.join(p.strip() for p in kept)
                # Format B: artwork is before the color  e.g. "DATE//CODE ArtworkName - Color"
                if '//' in parts[0] and color_idx > 0:
                    after_slash = parts[0].split('//')[-1]
                    artwork = re.sub(r'^[A-Z0-9][A-Z0-9-]*\s+', '', after_slash).strip()
                    if artwork:
                        return artwork
        break

    # Fallback: first non-neck-tag, non-mockup DESIGN NAME
    skip_locs = LOCATIONS_SEPARATE | {"mockup for production", "mockup"}
    blocks = re.split(r"(?=DESIGN NAME)", full_text)
    for block in blocks:
        name_m = re.search(r"DESIGN NAME\s+(.+)", block)
        if not name_m:
            continue
        name = name_m.group(1).strip()
        if "mockup" in name.lower():
            continue
        loc_m = re.search(r"DESIGN LOCATION\s+(.+)", block)
        if loc_m:
            loc = loc_m.group(1).strip().lower()
            if any(excl in loc for excl in skip_locs):
                continue
        return _strip_design_location(name)
    return None


_DESIGN_LOC_SUFFIX_RE = re.compile(
    r"\s+-\s+(?=[^-]*\b(?:chest|back|front|sleeve|cuff|thigh|calf|hip|leg|pocket|wrist|"
    r"neck|side|center|centre|hat|print|printing|embroidery|screenprint|patch|label|tag)\b)[^-]+$",
    re.IGNORECASE,
)


def _strip_design_location(name):
    """'Whiskey Rd. Outdoors Tee - Left Chest Embroidery' -> 'Whiskey Rd. Outdoors Tee'."""
    stripped = _DESIGN_LOC_SUFFIX_RE.sub("", name).strip()
    return stripped or name


def _is_repeat_order(full_text):
    """
    Returns True if any artwork description contains the word 'repeat'.
    Catches: 'Repeat of PO', 'Repeat PO', 'RN' (repeat neck), 'replenishment', etc.
    """
    import re as _re
    return bool(_re.search(r'\brepeat\b', full_text, _re.IGNORECASE))


_GARMENT_TYPE_KEYWORDS = [
    "hoodie", "hoody", "sweatshirt", "crewneck", "crew neck", "pullover",
    "t-shirt", "tshirt", "tee",
    "polo",
    "jacket", "vest",
    "long sleeve", "longsleeve",
    "shorts", "pants", "jogger",
    "hat", "cap", "beanie", "toque",
]


def _garment_type_keyword(product_name):
    """Return the first garment-type keyword found in product_name, or None."""
    if not product_name:
        return None
    name_lower = product_name.lower()
    for kw in _GARMENT_TYPE_KEYWORDS:
        if kw in name_lower:
            return kw
    return None


def _decoration_locations_key(decoration_locations):
    """
    Frozenset of normalised print decoration locations — used as the merge key.
    Applies the same filtering as _locations(): excludes label/finishing locations
    and anything not in VALID_LOCATIONS.
    """
    locs = set()
    for loc in decoration_locations:
        if any(excl in loc.lower() for excl in LOCATIONS_SEPARATE):
            continue
        if "mockup" in loc.lower():
            continue
        normalised = _normalise_location(loc)
        if normalised.upper() in {v.upper() for v in VALID_LOCATIONS}:
            locs.add(normalised.upper())
    return frozenset(locs)


def _merge_products(group):
    """Merge a list of product dicts into one. Caller guarantees len >= 2."""
    base = dict(group[0])

    # style_code becomes a list so _garment_style can comma-join after prefix-stripping
    codes = []
    for p in group:
        sc = p.get("style_code")
        if sc and sc not in codes:
            codes.append(sc)
    base["style_code"] = codes

    # Sum quantities
    base["total_units"] = sum(p.get("total_units") or 0 for p in group)

    # Concatenate size breakdowns
    combined_sizes = []
    for p in group:
        combined_sizes.extend(p.get("sizes", []))
    base["sizes"] = combined_sizes

    # Union decoration locations (preserve first-seen order)
    seen_locs, all_locs = set(), []
    for p in group:
        for loc in p.get("decoration_locations", []):
            if loc not in seen_locs:
                all_locs.append(loc)
                seen_locs.add(loc)
    base["decoration_locations"] = all_locs
    base["decoration_colours"] = [c for p in group for c in p.get("decoration_colours", [])]

    # Union imprint types
    seen_types, all_types = set(), []
    for p in group:
        for t in p.get("imprint_types", []):
            if t not in seen_types:
                all_types.append(t)
                seen_types.add(t)
    base["imprint_types"] = all_types

    # Keep the longest per-line title (used for TC#### / artwork parsing)
    base["title"] = max((p.get("title") or "" for p in group), key=len) or None

    # Keep the longest/most descriptive product name
    base["product_name"] = max(
        (p.get("product_name") or "" for p in group), key=len
    ) or None

    return base


def merge_duplicate_lines(products):
    """
    Merge product lines that are the same design on the same garment type/color
    but sourced from different SKUs (supplier substitution scenario).

    Merge conditions (all must match):
      - Same colour
      - Same garment-type keyword in product name (hoodie, tee, etc.)
      - Same non-label decoration locations (proxy for matching screenprint artwork)

    When a group merges:
      - style_code  → list of all codes; _garment_style joins them comma-separated
      - total_units → summed
      - sizes       → concatenated
      - decoration_locations / imprint_types → union, first-seen order
      - product_name → longest wins

    Products that don't match any group (no garment keyword, no print locations)
    are returned unchanged.
    """
    from collections import OrderedDict

    key_groups = OrderedDict()  # merge_key → {"index": int, "products": list}
    ungrouped = []

    for i, product in enumerate(products):
        color = (product.get("color") or "").upper()
        garment_kw = _garment_type_keyword(product.get("product_name"))
        loc_key = _decoration_locations_key(product.get("decoration_locations", []))

        if garment_kw and loc_key:
            key = (color, garment_kw, loc_key)
            if key not in key_groups:
                key_groups[key] = {"index": i, "products": []}
            key_groups[key]["products"].append(product)
        else:
            ungrouped.append((i, product))

    result_with_index = []
    for key, group_data in key_groups.items():
        merged = _merge_products(group_data["products"])
        result_with_index.append((group_data["index"], merged))
    result_with_index.extend(ungrouped)
    result_with_index.sort(key=lambda x: x[0])

    return [p for _, p in result_with_index]


# ---------------------------------------------------------------------------
# Troll Co autofill — the fields Passant used to fill by hand after each order
# landed on the board (agreed in the 9 Dec 2026 handover call). Troll Co only.
# Anything that can't be determined is left blank and named in "_warnings",
# which becomes a note on the Monday item.
# ---------------------------------------------------------------------------

_DTC_RE = re.compile(r"\b(d2c|dtc|dtoc|direct[\s-]*to[\s-]*consumer)\b", re.IGNORECASE)
_B2B_RE = re.compile(r"\b(b2b|wholesale)\b", re.IGNORECASE)
_SAMPLE_RE = re.compile(r"\bsamples?\b", re.IGNORECASE)
_RUSH_RE = re.compile(r"\brush\b", re.IGNORECASE)

# INVENTORY SECURED? default: Passant marks "inventory needed" on almost every
# Troll Co order and only changes it when the account manager says stock exists.
_INVENTORY_DEFAULT = "NO - INVENTORY IS NEEDED"


def _packaging(kind):
    """HANG TAG / POLY BAG / BARCODE by order type (Passant, 9 Dec 2026).
    Apparel: all three. Hats: no poly bag. Samples: poly bag only (her
    recollection, still to be confirmed by her)."""
    return {
        "apparel": {"HANG TAG": "YES", "POLY BAG": "YES", "BARCODE NEEDED": "YES"},
        "hat":     {"HANG TAG": "YES", "POLY BAG": "NO",  "BARCODE NEEDED": "YES"},
        "sample":  {"HANG TAG": "NO",  "POLY BAG": "YES", "BARCODE NEEDED": "NO"},
    }[kind]


def _troll_co_autofill(order, product, full_text, monday):
    warnings = []
    title_text = " ".join(filter(None, [
        product.get("title"), product.get("product_name"),
        order.get("production_notes"), order.get("customer_po"),
    ]))

    # --- Master SKU List lookup by TC design number -------------------------
    tc = monday.get("Troll Co Style #")
    row = msl.lookup(tc)
    if not tc:
        warnings.append("no TC style number found on this line, so the Master SKU List lookup was skipped")
    elif not row:
        warnings.append(f"{tc} is not on the Master SKU List (or msl.csv is missing)")

    # GARMENT DESCRIPTION
    desc = msl.board_description(row.get("product_type") if row else None,
                                 product.get("product_name"), product.get("title"))
    monday["GARMENT DESCRIPTION"] = desc
    if not desc:
        warnings.append("GARMENT DESCRIPTION: couldn't map the product type to a board option")

    # GARMENT ORIGIN — trust the Master SKU List; the PDF's "Made in" only fills a gap.
    coo = (row or {}).get("coo")
    pdf_country = msl.made_in(full_text)
    origins = msl.board_origins(coo) or msl.board_origins(pdf_country)
    monday["GARMENT ORIGIN"] = origins or None
    if not origins:
        warnings.append("GARMENT ORIGIN: no origin on the Master SKU List or the PDF")
    else:
        new = [o for o in origins if msl.is_new_origin(o)]
        if new:
            warnings.append("GARMENT ORIGIN: added new dropdown label(s) " + ", ".join(new)
                            + " straight from the Master SKU List; check the spelling")
        if coo and pdf_country and pdf_country.lower() not in coo.lower():
            warnings.append(f"GARMENT ORIGIN: Master SKU List says {coo} but the PDF says made in {pdf_country}")

    # SUPPLIER
    monday["SUPPLIER"] = (row or {}).get("supplier") or None
    if not monday["SUPPLIER"]:
        guess = (row or {}).get("supplier_guess")
        if guess:
            monday["SUPPLIER"] = guess
            warnings.append(f"SUPPLIER: {guess} is a guess (most designs on this blank use it); no history for this design")
        else:
            warnings.append("SUPPLIER: no history for this design and no consistent supplier on its blank")

    # GARMENT STYLE — the PDF often omits or truncates the blank's style (CommonSku
    # shows e.g. LS19001 but the PDF title doesn't). Fill from the Master SKU List
    # when the PDF value is empty, a Troll Co code, or a truncation of the MSL style.
    style = (monday.get("GARMENT STYLE") or "").strip()
    msl_raw = (row or {}).get("garment_style") or ""
    msl_style = re.sub(r"\s+", "", msl_raw.split("/")[0]).upper()  # "LS 19001 / TB0024A" -> LS19001
    if msl_style:
        su = style.upper().replace(" ", "")
        if (not su or re.match(r"^TC\d", su) or (su != msl_style and su in msl_style)):
            monday["GARMENT STYLE"] = msl_style
            warnings.append(f"GARMENT STYLE: filled {msl_style} from the Master SKU List (PDF had "
                            + (repr(style) if style else "nothing") + ")")
        elif su != msl_style:
            warnings.append(f"GARMENT STYLE: PDF says {style} but the Master SKU List says {msl_style}")
    elif re.match(r"^TC\d", style, re.IGNORECASE):
        warnings.append("GARMENT STYLE reads as a Troll Co code (" + style + ") and the Master SKU List has no style")

    # --- Order type: pre-sold, date column, packaging -----------------------
    is_sample = bool(_SAMPLE_RE.search(title_text))
    dtc, b2b = bool(_DTC_RE.search(title_text)), bool(_B2B_RE.search(title_text))
    presold = None
    if not is_sample and dtc != b2b:
        presold = "YES" if dtc else "NO"
    monday["PRESOLD"] = presold
    if presold is None:
        warnings.append("PRESOLD?: can't tell DTC from B2B"
                        + (" (it's a sample order)" if is_sample else " (no DTC/B2B wording in the title)")
                        + "; if it is NOT pre-sold, move the date to Requested Completion Date from Production")
    elif presold == "NO":
        # not pre-sold: the in-hands date belongs in Requested Completion Date from Production
        monday["Requested Completion Date"] = monday.get("Customer Expected Date")
        monday["Customer Expected Date"] = None

    is_hat = desc == "HAT" or bool(_HAT_TEXT_RE.search(title_text))
    kind = "sample" if is_sample else ("hat" if is_hat else "apparel")
    monday.update(_packaging(kind))

    # --- Smaller fields ------------------------------------------------------
    monday["INVENTORY SECURED?"] = _INVENTORY_DEFAULT
    if _RUSH_RE.search(title_text):
        monday["RUSH"] = "RUSH"

    n_locs = len([l for l in (monday.get("LOCATIONS") or "").split(",") if l.strip()])
    monday["# HITS"] = str(n_locs) if 1 <= n_locs <= 14 else None
    monday["# COLOUR PRINT"] = _location_colours(product, title_text) if n_locs else None

    _ship_fields(order, monday, always_notes=True)

    monday["_warnings"] = warnings


def _ship_fields(order, monday, always_notes=False):
    """SHIP LOCATION (map pin) from the ship-to block, for every client. Troll Co also gets the
    address in SHIP NOTES; others only when the pin can't be made (so the address isn't lost)."""
    warnings = monday.setdefault("_warnings", [])
    ship = [l for l in (order.get("ship_to") or []) if l.strip()]
    addr = geo.street_address(ship)
    place = geo.geocode(addr) if addr else None
    monday["SHIP LOCATION"] = place
    if ship and (always_notes or not place):
        monday["SHIP NOTES"] = "Ship to: " + ", ".join(ship)
    if ship and not place:
        warnings.append("SHIP LOCATION: couldn't geocode the ship-to address; it is in SHIP NOTES")
    if not ship:
        warnings.append("SHIP NOTES: couldn't read the shipping address from the PDF")


def _general_autofill(order, product, full_text, monday):
    """
    Fields for non-Troll clients, from the PDF and from past orders (history.py).
    Anything without a clear answer stays blank. Notes go to monday["_warnings"].
    """
    import history
    warnings = monday.setdefault("_warnings", [])
    _ship_fields(order, monday)

    # GARMENT DESCRIPTION from the product wording (the board's blank default reads BEANIE)
    desc = msl.board_description(product.get("product_name"), product.get("title"))

    h = history.lookup(monday.get("Name"), product.get("style_code"))
    tier = h["tier"]
    src = f"SO {h['from_so']}, {tier}" if tier else None

    if not desc and h["description"]:
        desc = h["description"]
    monday["GARMENT DESCRIPTION"] = desc

    # GARMENT STYLE: the PDF only carries Avid's code (AVL1900); the board wants the blank's
    if h["garment_style"]:
        if monday.get("GARMENT STYLE") != h["garment_style"]:
            warnings.append(f"GARMENT STYLE: {h['garment_style']} from past orders ({src}); PDF code was "
                            f"{product.get('style_code')}")
        monday["GARMENT STYLE"] = h["garment_style"]

    # GARMENT ORIGIN: the PDF's "Made in" line first, then past orders
    pdf_country = msl.made_in(full_text)
    origins = msl.board_origins(pdf_country) or msl.board_origins(h["origin"])
    monday["GARMENT ORIGIN"] = origins or None
    if origins and not msl.board_origins(pdf_country):
        warnings.append(f"GARMENT ORIGIN: from past orders ({src})")
    if origins and any(msl.is_new_origin(o) for o in origins):
        warnings.append("GARMENT ORIGIN: added new dropdown label(s) " + ", ".join(origins) + "; check the spelling")

    # SUPPLIER and ACCOUNT REP from past orders
    if h["supplier"]:
        monday["SUPPLIER"] = h["supplier"]
        warnings.append(f"SUPPLIER: {h['supplier']} from past orders ({src})")
    if h["account_rep"]:
        monday["ACCOUNT REP"] = h["account_rep"]
        warnings.append(f"ACCOUNT REP: {h['account_rep']} from this client's recent orders")

    # SALES NOTES: only the last notes for the same client and garment
    if h["sales_notes"] and tier == "same client":
        monday["SALES NOTES"] = h["sales_notes"]
        warnings.append(f"SALES NOTES: copied from SO {h['from_so']}; check they still apply")
        # the notes spell out the finishing: keep the flags consistent with them
        for kw, field in ((r"\bbag", "POLY BAG"), (r"hang ?tag", "HANG TAG"), (r"barcode", "BARCODE NEEDED")):
            if re.search(kw, h["sales_notes"], re.IGNORECASE):
                monday[field] = "YES"

    # other clients' orders of this garment: shown as a hint only (right about 1 time in 3)
    hints = [f"{n} {h['hint_' + k]}" for k, n in (("garment_style", "style"), ("supplier", "supplier"),
                                                 ("origin", "origin")) if h.get("hint_" + k)]
    if hints:
        warnings.append(f"HINT only, not filled (other clients' SO {h['from_so']}, unreliable): " + ", ".join(hints))

    if not monday.get("SUPPLIER"):
        warnings.append("SUPPLIER: no past order for this garment, left blank")


def _common_defaults(monday):
    """Defaults agreed with Ahmed, 10 Dec 2026: timeline Standard unless rush, inventory not secured."""
    if not monday.get("RUSH"):
        monday["RUSH"] = "STANDARD TIMELINE"
    if not monday.get("INVENTORY SECURED?"):
        monday["INVENTORY SECURED?"] = _INVENTORY_DEFAULT


def to_monday(order, product, full_text=""):
    """
    Takes an order-level dict and a single product dict from the parser,
    returns a flat dict ready for the Monday.com API.

    Pass full_text (raw extracted PDF text) for specialty ink and neck tag detection.
    If not passed, those fields will degrade gracefully.
    """
    flags = _yes_no_flags(
        product.get("decoration_locations", []),
        order.get("services", []),
        full_text
    )
    flags = _apply_client_overrides(flags, order.get("client"))

    monday = {
        # Order-level fields
        "AVID SO #":              order.get("so_number"),
        "Name":                   _client_name(order.get("client"), full_text),
        "CLIENT PO":              order.get("customer_po"),
        "TERMS $":                order.get("terms", "").upper() if order.get("terms") else None,
        "Customer Expected Date": _in_hands_date(order.get("in_hands_date")),
        "PRODUCTION NOTE":        order.get("production_notes"),
        "CURRENCY":               order.get("currency"),

        # Product-level fields
        "GARMENT STYLE":          _garment_style(product.get("style_code")),
        "GARMENT COLOUR":         product.get("color", "").lower() if product.get("color") else None,
        "TTL SO QUANTITY":        product.get("total_units"),

        # Decoration
        "LOCATIONS":              _locations(
                                      product.get("decoration_locations", []),
                                      f'{product.get("title") or ""} {product.get("product_name") or ""}',
                                  ),
        "DECORATION TYPE":        _decoration_type(
                                      _garment_imprint_types(product), full_text,
                                      product.get("decoration_locations", []),
                                  ),
        "NECK TAG TYPE":          _neck_tag_type(
                                      product.get("decoration_locations", []), full_text
                                  ),
        "NECK TAG DETAILS":       _neck_tag_details(full_text),
        "CLIP LABEL DETAILS":     _clip_label_details(full_text),
        "NECK LABEL ARTWORK":     _neck_label_artwork(full_text),

        # YES/NO finishing flags
        **flags,

        # Troll Co order flag
        "Troll Co Order?":        "YES" if _is_troll_co(order.get("client", "")) else "NO",

        # Troll Co specific fields — only populated for Troll Co orders
        "Troll Co Style #":       _get_tc_number(full_text, product.get("title")) if _is_troll_co(order.get("client", "")) else None,
        "ARTWORK":                _get_artwork_name(full_text, product.get("title")) if _is_troll_co(order.get("client", "")) else _primary_design_name(full_text, product.get("color"), product.get("title")),

        # Repeat order detection
        "REPEAT ORDER?":          "REPEAT ORDER" if _is_repeat_order(full_text) else "NEW ORDER",

        # PO value from subtotal
        "PO VALUE":               order.get("subtotal"),

        # Always blank on creation — filled manually or operationally
        "ACCOUNT REP":            None,
        "GARMENT DESCRIPTION":    None,
        "SUPPLIER":               None,
        "GARMENT ORIGIN":         None,
        "PRINTER":                None,
        "DECORATION PO":          None,
        "SUPPLIER PO#":           None,
        "PRIORITY":               None,
        "RUSH":                   None,
    }

    if _is_troll_co(order.get("client", "")):
        _troll_co_autofill(order, product, full_text, monday)
    else:
        _general_autofill(order, product, full_text, monday)
    _common_defaults(monday)

    return monday
# patch — run after file loads
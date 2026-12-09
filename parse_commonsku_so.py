"""
parse_commonsku_so.py
Parses a CommonSku Sales Order PDF and outputs structured JSON.

Usage:
    python3 parse_commonsku_so.py SALES_ORDER-70443.pdf --pretty
    python3 parse_commonsku_so.py SALES_ORDER-70443.pdf --csv
    python3 parse_commonsku_so.py SALES_ORDER-70443.pdf > order.json
"""

import sys, re, json, csv, io
import pdfplumber


def _num(s):
    """Strip thousands separators from a captured number string."""
    return s.replace(",", "")


def _is_description_line(line):
    """True if line is garment spec copy rather than a product name."""
    # Product title lines (/// or //) are never descriptions
    if "//" in line:
        return False
    # Weight/material specs are always descriptions
    if re.search(r"\b(oz\.|gsm|cotton|polyester|made in|neckline|fit\.|structure\.|finish\.|rib height|ounces|grams|ringspun)\b",
                 line, re.IGNORECASE):
        return True
    # Lines starting with a style code (e.g. AVS5250, AVC61) are product lines
    if re.match(r'^[A-Z]{1,4}\d{2,}', line):
        return False
    # Long mixed-case lines are descriptions UNLESS they look like product titles
    # (start with a style code pattern or contain //)
    if len(line) > 80 and sum(1 for c in line if c.islower()) > len(line) * 0.4:
        if re.match(r"^[A-Z0-9]", line) and ("//" in line or re.match(r"^\d+\s+\w", line)):
            return False  # looks like a product title
        return True
    return False

_SKIP_HEADER = re.compile(
    r"^(TERMS|SHIPPING|BILLING|PROJECT|CUSTOMER|CURRENCY|Page \d|"
    r"North York|Canada|St Regis|Fulfillment|The Avid|SALES ORDER|AVID APPAREL|Click to enlarge|"
    r"Archway|Guelph|Mississauga|Ontario|Ashley|James|Grant|Grace|Halifax|Sackville|Hobsons|"
    r"Unit B|\d{3,5} |Doors \d)",
    re.IGNORECASE
)


def _is_doubled_line(line):
    """True if >40% of adjacent character pairs are identical (doubled-font artifact)."""
    if len(line) < 4:
        return False
    pairs = sum(1 for i in range(len(line) - 1) if line[i] == line[i + 1])
    return pairs / (len(line) - 1) >= 0.4


def _dedouble_text(text):
    """
    Some PDFs render headers with each character doubled due to overlapping font layers.
    De-double each affected line separately; if the next line is also doubled, concatenate
    their de-doubled results (handles mid-word line wraps without over-merging).
    """
    lines = text.split('\n')
    out = []
    i = 0
    while i < len(lines):
        line = lines[i]
        if _is_doubled_line(line):
            dedoubled = re.sub(r'(.)\1', r'\1', line)
            if i + 1 < len(lines) and _is_doubled_line(lines[i + 1]):
                dedoubled += re.sub(r'(.)\1', r'\1', lines[i + 1])
                i += 1
            line = dedoubled
        out.append(line)
        i += 1
    return '\n'.join(out)


def extract_text(pdf_path):
    full_text = ""
    with pdfplumber.open(pdf_path) as pdf:
        for page in pdf.pages:
            full_text += page.extract_text() + "\n"
    return _dedouble_text(full_text)


def parse_order_header(text):
    order = {}

    m = re.search(r"SALES ORDER for (.+)", text)
    order["client"] = m.group(1).strip() if m else None

    m = re.search(r"(\d{5})\s+(\d{5})\s+(\w+ \d+, \d{4})", text)
    if m:
        order["project_number"] = m.group(1)
        order["so_number"] = m.group(2)
        order["in_hands_date"] = m.group(3)
    else:
        order["project_number"] = order["so_number"] = order["in_hands_date"] = None

    m = re.search(r"\b(Net \d+|50% Deposit[^$\n\d]*|Due on Receipt|Prepaid|Credit Card)\b",
                  text, re.IGNORECASE)
    raw_terms = m.group(1).strip() if m else None
    order["terms"] = re.sub(r"\s+(USD|CAD)\s*$", "", raw_terms).strip() if raw_terms else None
    # Long terms wrap over several lines ("50% Deposit /\nBalance Due Before\nShipment"), so
    # only the first fragment is captured and it ends in a dangling "/" — drop it.
    if order["terms"]:
        order["terms"] = re.sub(r"[\s/\-]+$", "", order["terms"]).strip() or None

    # Customer PO: everything between terms token and USD/CAD on that line, if it contains digits
    m = re.search(r"(?:Net \d+|50%[^$\n\d]+|Due[^$\n\d]+)\s+(.+?)\s+(?:USD|CAD)\s*$",
                  text, re.MULTILINE)
    if m:
        candidate = m.group(1).strip()
        # Strip known filler words that can bleed from terms (e.g. "Days" from "Net 7 Days")
        candidate = re.sub(r"^(?:Days|Due|Before|Shipment|Receipt)\s+", "", candidate, flags=re.IGNORECASE).strip()
        order["customer_po"] = candidate if re.search(r"\d", candidate) else None
    else:
        order["customer_po"] = None

    # Fallback: if PO field was blank in header, extract from "PO# NNNNNN" in title line
    if not order["customer_po"]:
        # Ignore "Repeat of PO# NNNNN" / "Repeat PO# NNNNN" - that's a prior order, not this one's PO
        m = re.search(r"(?<!Repeat of )(?<!Repeat )(?<!repeat of )(?<!repeat )PO#\s+(\d{5,})", text)
        if m:
            order["customer_po"] = m.group(1)

    m = re.search(r"\b(USD|CAD)\b", text)
    order["currency"] = m.group(1) if m else None

    # Production notes: instruction block before "Questions about this sales order?"
    # Try all-caps first, fall back to any mixed-case sentence that isn't a garment description
    m = re.search(r"\n([A-Z][A-Z0-9 ,.\-!]+[!.])\s*\n(?:Questions|SUBTOTAL)", text)
    if not m:
        m = re.search(r"\n([A-Z][^\n]{10,}[!.])\s*\n(?:Questions|SUBTOTAL)", text)
        if m and re.search(
            r"\b(oz\.|gsm|cotton|polyester|ring.spun|seamed|tape|shrinkage)\b",
            m.group(1), re.IGNORECASE
        ):
            m = None
    order["production_notes"] = m.group(1).strip() if m else None

    for pattern, key in [
        (r"SUBTOTAL\s+\$([\d,]+\.\d{2})", "subtotal"),
        (r"TOTAL\s+(?:USD|CAD)\s+\$([\d,]+\.\d{2})", "total"),
        (r"LESS DEPOSIT:\s+\(\$([\d,]+\.\d{2})\)", "deposit"),
        (r"FINAL BALANCE:\s+\$([\d,]+\.\d{2})", "balance"),
    ]:
        m = re.search(pattern, text)
        order[key] = m.group(1) if m else None

    m = re.search(r"Questions about this sales order\?\s+([\w]+ [\w]+)\s+([\w.]+@[\w.]+)", text)
    if m:
        order["account_rep_name"] = m.group(1)
        order["account_rep_email"] = m.group(2)
    else:
        order["account_rep_name"] = order["account_rep_email"] = None

    m = re.search(r"last approved by (.+?) on (\w+ \d+, \d{4})", text)
    if m:
        order["approved_by"] = m.group(1)
        order["approval_date"] = m.group(2)
    else:
        order["approved_by"] = order["approval_date"] = None

    return order


# Style code: optional letters + 2-5 digits + optional letters, plus an optional
# hyphenated suffix with no spaces (e.g. "C52-WM", "AVN6210"). The suffix is part of
# the style, so it must not be cut off at the hyphen.
_STYLE_CODE_RE = r"\b([A-Z]{0,4}\d{2,5}[A-Z]{0,2}(?:-[A-Z0-9]{1,4})?)\b"


def _extract_product_name(candidate_lines):
    """
    Given the candidate lines before an ITEM block, extract style_code and product_name.
    Handles:
      - Pure style-code headers:  AVL1605 Heavy Pigment Tee...
      - PO-prefixed titles:       CAD PO #518989-3//AVN6210 Ultimate Unisex...  (may wrap)
      - Freeform names:           Custom Edge T-Shirt
    """
    if not candidate_lines:
        return None, None

    # Look for a line containing an embedded style code (even with PO prefix).
    # Use finditer so date digits (e.g. "26" in "26.05.26//AV4502") don't shadow the real code.
    for i, line in enumerate(reversed(candidate_lines)):
        style_m = next(
            (m for m in re.finditer(_STYLE_CODE_RE, line)
             if re.search(r"[A-Z]", m.group(1))),
            None,
        )
        if style_m:  # must have at least one letter (enforced in finditer filter)
            style_code = style_m.group(1)
            after = line[style_m.end():].strip().lstrip('-').strip()
            # Check if the very next candidate line is a title continuation (not description)
            idx = len(candidate_lines) - 1 - i
            if idx + 1 < len(candidate_lines):
                nxt = candidate_lines[idx + 1]
                if not _is_description_line(nxt) and not _SKIP_HEADER.match(nxt):
                    after = after + " " + nxt
            return style_code, after.strip()

    # No style code found — use last line as freeform name
    return None, candidate_lines[-1]


def _product_title(candidate_lines):
    """
    Return this line item's own title text (the line holding the style code, plus a
    wrapped continuation when it clearly is one), for per-line TC#### / artwork parsing.

    Unlike product_name this never swallows the garment description that sits between
    the title and the ITEM header: a continuation is only joined when it is short and
    sentence-free (no commas/periods), e.g. a lone "Trucker" from a wrapped title.
    """
    for i, line in enumerate(reversed(candidate_lines)):
        style_m = next(
            (m for m in re.finditer(_STYLE_CODE_RE, line)
             if re.search(r"[A-Z]", m.group(1))),
            None,
        )
        if style_m:
            title = line.strip()
            idx = len(candidate_lines) - 1 - i
            if idx + 1 < len(candidate_lines):
                nxt = candidate_lines[idx + 1]
                if (not _is_description_line(nxt) and not _SKIP_HEADER.match(nxt)
                        and len(nxt) <= 40 and "," not in nxt and "." not in nxt):
                    title = title + " " + nxt
            return title
    return None


# A garment style token at the start of a product title: optional brand/category
# letters (any case, e.g. "AVSWeRK250LS", "AVIND330BLV"), digits, optional letter
# suffix and an optional hyphenated suffix ("C52-WM"). Must contain a letter.
_TITLE_STYLE_TOKEN_RE = re.compile(r"^(?=[^\s]*[A-Za-z])[A-Za-z]{0,8}\d{2,5}[A-Za-z]{0,4}(?:-[A-Z0-9]{1,4})?$")

_TITLE_SKIP_RE = re.compile(r"^(Size:|DESIGN |IMPRINT |ITEM|TOTAL|SUBTOTAL|Artwork|Click to)", re.IGNORECASE)


def _find_title_line(text, start, end, color):
    """
    Find this line item's own product title: the nearest line before the ITEM header
    that reads "<style> <product> - <Colour> - <artwork>".

    Searching by colour (rather than a fixed character window) copes with long garment
    descriptions that push the title far above the size table, and keeps style codes
    from being picked out of spec copy such as "breathability rating: 1000G/M2".
    Returns the title (with a short wrapped continuation joined) or None.
    """
    if not color:
        return None
    col = color.split("/")[0].strip()
    if not col:
        return None
    pat = re.compile(r"\s-\s*" + re.escape(col) + r"(?:\s|$|-)", re.IGNORECASE)
    lines = [l.strip() for l in text[start:end].split("\n")]
    for idx in range(len(lines) - 1, -1, -1):
        line = lines[idx]
        if not line or _TITLE_SKIP_RE.match(line) or not pat.search(line):
            continue
        title = line
        nxt = lines[idx + 1] if idx + 1 < len(lines) else ""
        # Join a wrapped tail only when the order title at the top of the PDF confirms
        # it continues the title (so spec copy like "100% COTTON" is never joined).
        if (nxt and len(nxt) <= 40 and "," not in nxt and "." not in nxt
                and not _SKIP_HEADER.match(nxt) and not _is_description_line(nxt)):
            header = re.sub(r"\s+", "", text[:800]).lower()
            probe = re.sub(r"\s+", "", title[-20:] + nxt.split(" ")[0]).lower()
            if probe in header:
                no_space = title.endswith("-") and not title.endswith(" -")
                title = f"{title}{'' if no_space else ' '}{nxt}"
        return title
    return None


def _style_from_title(title):
    """
    (style_code, product_name) from a product title line. Only the title is examined —
    never the description. Tries the first token after any "PO//" / "date///" prefix,
    then falls back to the legacy style-code pattern within the title.
    """
    body = title.split("//")[-1].lstrip("/").strip()
    first = body.split(" ", 1)
    if first and _TITLE_STYLE_TOKEN_RE.match(first[0]):
        return first[0], (first[1] if len(first) > 1 else "").strip().lstrip("-").strip()
    m = next((m for m in re.finditer(_STYLE_CODE_RE, body) if re.search(r"[A-Z]", m.group(1))), None)
    if m:
        return m.group(1), body[m.end():].strip().lstrip("-").strip()
    return None, body


_COLOR_CONT_STOP = re.compile(
    r"^(TOTAL|SUBTOTAL|Size:|Artwork|DESIGN|IMPRINT|ITEM|SERVICE|Product image|Click to)",
    re.IGNORECASE,
)


def _full_color(block, color_m):
    """
    Return the colour for a line item, re-joining colours that the PDF wraps onto a
    second line, e.g. "Size: OS - Color: Heather Gray / 40 $0.00 $0.00" followed by a
    lone "Black" line must give "Heather Gray / Black", not "Heather Gray /".

    A following line is only joined when the first part ends in a joiner ("/", "&", "-")
    or the line is a short alphabetic fragment, and it isn't a table/section label.
    """
    if not color_m:
        return None
    color = color_m.group(1).strip()
    rest = block[color_m.end():]
    # skip the remainder of the size row (qty / price / amount) and take the next line
    nl = rest.find("\n")
    if nl == -1:
        return color
    nxt = rest[nl + 1:].split("\n", 1)[0].strip()
    if (nxt and not _COLOR_CONT_STOP.match(nxt)
            and re.fullmatch(r"[A-Za-z][A-Za-z /&\-]{0,30}", nxt)):
        color = (color + " " + nxt).strip()
    return color


def parse_products(text):
    products = []

    # CommonSku added an "EXTERNAL SKU" column to the line-item header (~Aug 2026).
    # Match the header with or without it so both old and new PDFs parse.
    prev_item_end = 0
    for item_match in re.finditer(r"ITEM(?: EXTERNAL SKU)? QTY PRICE AMOUNT", text):
        block_start = item_match.start()
        search_start, prev_item_end = prev_item_end, item_match.end()

        before = text[max(0, block_start - 700):block_start]
        candidate_lines = [
            l.strip() for l in before.split("\n")
            if l.strip()
            and not _SKIP_HEADER.match(l.strip())
            and not _is_description_line(l.strip())
        ]

        style_code, product_name = _extract_product_name(candidate_lines)

        product = {
            "style_code": style_code,
            "product_name": product_name,
            "title": _product_title(candidate_lines),
        }

        # Bound block end
        next_item = re.search(r"ITEM(?: EXTERNAL SKU)? QTY PRICE AMOUNT", text[block_start + 1:])
        services_pos = text.find("SERVICE QTY PRICE AMOUNT", block_start)
        tc_pos = text.find("TERMS AND CONDITIONS", block_start)

        end_candidates = [len(text)]
        if next_item:
            end_candidates.append(block_start + 1 + next_item.start())
        if services_pos > block_start:
            end_candidates.append(services_pos)
        if tc_pos > block_start:
            end_candidates.append(tc_pos)

        block = text[block_start:min(end_candidates)]

        color_m = re.search(r"Size: \S+ - Color: (.+?)\s+\d", block)
        product["color"] = _full_color(block, color_m)

        # Prefer the line item's own title (found by its colour) over the fixed-window
        # guess above: it survives long descriptions and never reads spec copy.
        title_line = _find_title_line(text, search_start, block_start, product["color"])
        if title_line:
            product["style_code"], product["product_name"] = _style_from_title(title_line)
            product["title"] = title_line

        size_rows = re.findall(
            r"Size: (\S+) - Color: \S.*?\s+([\d,]+)\s+\$([\d,.]+)\s+\$([\d,.]+)", block
        )
        product["sizes"] = [
            {"size": r[0], "qty": int(_num(r[1])),
             "unit_price": float(_num(r[2])), "amount": float(_num(r[3]))}
            for r in size_rows
        ]

        m = re.search(r"TOTAL UNITS\s+([\d,]+)", block)
        product["total_units"] = int(_num(m.group(1))) if m else None

        m = re.search(r"\nTOTAL\s+\$([\d,]+\.\d{2})", block)
        product["total"] = m.group(1) if m else None

        locations = re.findall(r"DESIGN LOCATION\s+(.+)", block)
        product["decoration_locations"] = list(dict.fromkeys(
            [l for l in locations if "Mockup" not in l]
        ))

        # (location, imprint type) per artwork, so a screen-printed neck label isn't
        # mistaken for the garment's decoration
        product["decorations"] = [
            (loc.strip(), imp.strip())
            for imp, loc in re.findall(r"IMPRINT TYPE\s+(.+)\nDESIGN LOCATION\s+(.+)", block)
            if "Mockup" not in loc
        ]

        product["decoration_colours"] = artwork_colours(block)

        imprint_types = re.findall(r"IMPRINT TYPE\s+(.+)", block)
        product["imprint_types"] = list(dict.fromkeys(
            [t for t in imprint_types if t != "Other"]
        ))

        products.append(product)

    return products


_ART_STOP_RE = re.compile(r"^(print placement|placement|click to enlarge|repeat|see mockup|services$)", re.I)
_ART_BASE_RE = re.compile(r"^\+\s*base\b|\(no base\)", re.I)


def artwork_colours(block):
    """[(location, colour_count)] per print artwork in a product block.

    Counts the colour lines under DESIGN COLOR, ignoring the garment-base lines
    ("+ BASE", "(NO BASE)") and the placement/enlarge/repeat notes that follow.
    """
    out = []
    for art in re.split(r"Artwork Details", block)[1:]:
        loc = re.search(r"DESIGN LOCATION\s+(.+)", art)
        imp = re.search(r"IMPRINT TYPE\s+(.+)", art)
        if not loc or "Mockup" in loc.group(1) or (imp and imp.group(1).strip() == "Other"):
            continue
        m = re.search(r"DESIGN COLOR\s*(.*)", art)
        if not m:
            continue
        n = 0
        for ln in [m.group(1)] + art[m.end():].split("\n")[1:]:
            ln = ln.strip()
            if not ln:
                continue
            if _ART_STOP_RE.match(ln):
                break
            if _ART_BASE_RE.search(ln):
                continue
            n += 1
        out.append((loc.group(1).strip(), n))
    return out


def parse_services(text):
    services = []

    m = re.search(
        r"SERVICE QTY PRICE AMOUNT\n(.*?)(?=\nPage \d+ of|\nSUBTOTAL|\nQuestions|\nMUST BE)",
        text, re.DOTALL
    )
    if not m:
        return services

    pending_name = None
    for line in m.group(1).strip().split("\n"):
        qp = re.search(r"([\d,]+)\s+\$([\d,.]+)\s+\$([\d,.]+)", line)
        if qp:
            inline_name = line[:qp.start()].strip()
            if pending_name and (not inline_name or len(inline_name) > 40):
                name = pending_name
            elif inline_name:
                name = inline_name
            elif pending_name:
                name = pending_name
            else:
                name = "Unknown Service"
            services.append({
                "service": name,
                "qty": int(_num(qp.group(1))),
                "unit_price": float(_num(qp.group(2))),
                "amount": float(_num(qp.group(3)))
            })
            pending_name = None
        else:
            clean = line.strip()
            if clean and not re.match(r"^(overview|Page \d|Troll Co\.|Barcoding|Barcode)", clean, re.IGNORECASE):
                if pending_name is None:
                    pending_name = clean

    return services


def extract_ship_to(pdf_path):
    """
    The SHIPPING ADDRESS block as a list of lines, or [] if it can't be located.

    The PDF prints SHIPPING and BILLING side by side, so plain text extraction
    interleaves them (and the old parse mixed street/city of both). Here we use
    word positions: the shipping column is everything left of the "BILLING
    ADDRESS" header, read downward until the first big vertical gap.
    """
    try:
        with pdfplumber.open(pdf_path) as pdf:
            words = pdf.pages[0].extract_words()
    except Exception:
        return []
    ship_hdr = next((w for w in words if w["text"] == "SHIPPING"), None)
    bill_hdr = next((w for w in words if w["text"] == "BILLING"
                     and ship_hdr and abs(w["top"] - ship_hdr["top"]) < 3), None)
    if not ship_hdr or not bill_hdr:
        return []
    x_min, x_max = ship_hdr["x0"] - 2, bill_hdr["x0"] - 2
    rows = {}
    for w in words:
        if w["top"] > ship_hdr["top"] + 3 and x_min <= w["x0"] < x_max:
            rows.setdefault(round(w["top"]), []).append(w)
    lines, last_top = [], ship_hdr["top"]
    for top in sorted(rows):
        if top - last_top > 10:      # gap => we have left the address block
            break
        # a word that starts left of the column's right edge may still run past it
        # into the billing column; trim anything that begins at/after x_max
        ws = sorted((w for w in rows[top] if w["x0"] < x_max), key=lambda w: w["x0"])
        lines.append(" ".join(w["text"] for w in ws))
        last_top = top
    return [l for l in lines if l.strip()]


def parse(pdf_path):
    text = extract_text(pdf_path)
    order = parse_order_header(text)
    order["products"] = parse_products(text)
    order["services"] = parse_services(text)
    order["ship_to"] = extract_ship_to(pdf_path)
    return order


def to_csv(order):
    output = io.StringIO()
    fieldnames = [
        "so_number", "project_number", "client", "customer_po", "in_hands_date",
        "terms", "currency", "account_rep_name", "account_rep_email",
        "approved_by", "approval_date", "production_notes",
        "subtotal", "total", "deposit", "balance",
        "style_code", "product_name", "color", "total_units", "product_total",
        "decoration_locations", "imprint_types", "sizes_detail"
    ]
    writer = csv.DictWriter(output, fieldnames=fieldnames)
    writer.writeheader()
    for product in order["products"]:
        sizes_detail = "; ".join(
            f"{s['size']}x{s['qty']}@${s['unit_price']}" for s in product["sizes"]
        )
        writer.writerow({
            "so_number": order.get("so_number"),
            "project_number": order.get("project_number"),
            "client": order.get("client"),
            "customer_po": order.get("customer_po"),
            "in_hands_date": order.get("in_hands_date"),
            "terms": order.get("terms"),
            "currency": order.get("currency"),
            "account_rep_name": order.get("account_rep_name"),
            "account_rep_email": order.get("account_rep_email"),
            "approved_by": order.get("approved_by"),
            "approval_date": order.get("approval_date"),
            "production_notes": order.get("production_notes"),
            "subtotal": order.get("subtotal"),
            "total": order.get("total"),
            "deposit": order.get("deposit"),
            "balance": order.get("balance"),
            "style_code": product.get("style_code"),
            "product_name": product.get("product_name"),
            "color": product.get("color"),
            "total_units": product.get("total_units"),
            "product_total": product.get("total"),
            "decoration_locations": ", ".join(product.get("decoration_locations", [])),
            "imprint_types": ", ".join(product.get("imprint_types", [])),
            "sizes_detail": sizes_detail,
        })
    return output.getvalue()


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("Usage: python3 parse_commonsku_so.py <pdf_path> [--pretty] [--csv]")
        sys.exit(1)
    pdf_path = sys.argv[1]
    flags = sys.argv[2:]
    order = parse(pdf_path)
    if "--csv" in flags:
        print(to_csv(order))
    elif "--pretty" in flags:
        print(json.dumps(order, indent=2))
    else:
        print(json.dumps(order))
"""
Adds a new Troll Co SO to the "Troll Co x Avid Apparel - Shared Order Tracker"
Google Sheet (New Orders tab), one row per size, the same way people fill it in.

Only for Troll Co orders that are new to Monday; an SO already on the New Orders or
Sent to Production tab is skipped, so re-sent SOs never create duplicates.
Size-level SKU and UPC come from msl_skus.csv (built by build_msl.py).

Config (.env):
    TRACKER_SHEET_ID               the sheet's id (the long part of its URL)
    GOOGLE_SERVICE_ACCOUNT_EMAIL   the same service account orderAssistant uses
    GOOGLE_PRIVATE_KEY             (or GOOGLE_SERVICE_ACCOUNT_JSON = path to a key file);
                                   the sheet must be shared with that account as Editor
Without TRACKER_SHEET_ID this does nothing.
"""
import csv
import logging
import os
import re
from datetime import date, datetime
from pathlib import Path

logger = logging.getLogger(__name__)

SKUS_PATH = Path(os.environ.get("MSL_SKUS_CSV") or Path(__file__).with_name("msl_skus.csv"))
TAB = os.environ.get("TRACKER_TAB", "New Orders")
CHECK_TABS = (TAB, "Sent to Production")

# CommonSku size -> the Master SKU List's size name
_SIZES = {"XS": "X-Small", "S": "Small", "M": "Medium", "L": "Large", "XL": "XL",
          "OS": "OSFM", "OSFA": "OSFM", "ONE SIZE": "OSFM"}

_skus = None


def _load_skus():
    global _skus
    if _skus is None:
        _skus = {}
        try:
            for r in csv.DictReader(open(SKUS_PATH, newline="", encoding="utf-8")):
                _skus[(r["base_sku"], r["size"].upper())] = r
        except OSError:
            logger.warning("msl_skus.csv not found; tracker rows will have no SKU/UPC")
    return _skus


def _msl_size(size):
    s = (size or "").strip().upper()
    return _SIZES.get(s, s).upper()


def _ihd(text):
    """'Jan 07, 2027' -> 'January 7th' (year added only when it isn't this year)."""
    try:
        d = datetime.strptime((text or "").strip(), "%b %d, %Y")
    except ValueError:
        return text or ""
    n = d.day
    suffix = "th" if 11 <= n % 100 <= 13 else {1: "st", 2: "nd", 3: "rd"}.get(n % 10, "th")
    out = f"{d.strftime('%B')} {n}{suffix}"
    return out if d.year == date.today().year else f"{out} {d.year}"


def build_rows(order, products, msl_lookup):
    """[(row, warning|None)] for the whole SO: one block per product line."""
    skus = _load_skus()
    po = re.sub(r"^\s*(?:CAD)?\s*PO\s*#?\s*", "", order.get("customer_po") or "", flags=re.I)
    rows, warnings = [], []
    for product in products:
        sc = product.get("style_code")
        text = " ".join(sc) if isinstance(sc, list) else (sc or "")
        m = re.search(r"\bTC\d{3,}[A-Z]?\b", " ".join(
            [text, product.get("title") or "", product.get("product_name") or ""]).upper())
        base = m.group(0) if m else None
        design = msl_lookup(base) if base else None
        first = True
        for s in product.get("sizes", []):
            sku_row = skus.get((base, _msl_size(s["size"]))) if base else None
            if not sku_row:
                warnings.append(f"{base or 'no TC style'} size {s['size']}: no SKU/UPC on the Master SKU List")
            lead = [""] * 17
            if first:
                lead[0] = _ihd(order.get("in_hands_date"))
                lead[2] = order.get("so_number") or ""
                style = (design or {}).get("garment_style") or (sku_row or {}).get("garment_style") or ""
                lead[4] = style.split("/")[-1].strip()  # "CUSTOM OVERSEAS / TB0074A" -> "TB0074A"
                lead[5] = po
                lead[7] = product.get("color") or ""
                lead[8] = (sku_row or {}).get("color") or ""
                lead[9] = (sku_row or {}).get("product_category") or ""
                lead[10] = (sku_row or {}).get("item_name") or (design or {}).get("item_name") or ""
            lead[6] = (sku_row or {}).get("sku") or base or ""
            lead[11] = (sku_row or {}).get("size") or s["size"]
            lead[12] = s["qty"]
            lead[13] = (sku_row or {}).get("upc") or ""
            rows.append(lead)
            first = False
    return rows, warnings


def _credentials():
    """Same two variables orderAssistant uses (GOOGLE_SERVICE_ACCOUNT_EMAIL and
    GOOGLE_PRIVATE_KEY, key on one line with \\n escapes), or a key file path in
    GOOGLE_SERVICE_ACCOUNT_JSON."""
    from google.oauth2 import service_account
    scopes = ["https://www.googleapis.com/auth/spreadsheets"]
    path = os.environ.get("GOOGLE_SERVICE_ACCOUNT_JSON")
    if path:
        return service_account.Credentials.from_service_account_file(path, scopes=scopes)
    key = (os.environ.get("GOOGLE_PRIVATE_KEY") or "").strip().strip("\"'").replace("\\n", "\n")
    info = {"type": "service_account", "client_email": os.environ["GOOGLE_SERVICE_ACCOUNT_EMAIL"],
            "private_key": key, "token_uri": "https://oauth2.googleapis.com/token"}
    return service_account.Credentials.from_service_account_info(info, scopes=scopes)


def _service():
    from googleapiclient.discovery import build
    creds = _credentials()
    return build("sheets", "v4", credentials=creds, cache_discovery=False).spreadsheets()


def add_order(order, products, msl_lookup):
    """Append the SO. Returns a short status string for logging/Slack, or None when
    the tracker isn't configured. Raises on Google errors (caller decides what to do)."""
    sheet_id = os.environ.get("TRACKER_SHEET_ID")
    if not sheet_id:
        return None
    so = str(order.get("so_number") or "").strip()
    api = _service()
    for tab in CHECK_TABS:
        got = api.values().get(spreadsheetId=sheet_id, range=f"'{tab}'!C:C").execute()
        if any(str(c[0]).strip() == so for c in got.get("values", []) if c):
            return f"SO {so} is already on the tracker ({tab}); not added"
    rows, warnings = build_rows(order, products, msl_lookup)
    if not rows:
        return f"SO {so}: no size rows to add to the tracker"
    api.values().append(
        spreadsheetId=sheet_id, range=f"'{TAB}'!A1",
        valueInputOption="USER_ENTERED", insertDataOption="INSERT_ROWS",
        body={"values": rows}).execute()
    msg = f"SO {so}: added {len(rows)} row(s) to the tracker ({TAB})"
    if warnings:
        msg += "; " + "; ".join(warnings)
    return msg

"""
Reorder / history lookups from past orders (history.csv).

history.csv is built by build_history.py from the so-processed PDFs joined to the
Monday tracker (what people finally corrected on the board). One row per SO line:
so, client, code (Avid style code from the PDF title), garment_style, supplier,
origin, account_rep, description, sales_notes.

Rules (kept deliberately conservative; build_history.py measures them):
  * same client + same style code  -> copy garment style, supplier, origin,
    description and the last sales notes (flagged "same client")
  * same style code, other clients -> garment style / supplier / origin /
    description only when >=60% of past orders agree
  * account rep follows the client: the rep on most of that client's last orders
Anything with no clear answer stays blank.
"""
import csv
import re
from collections import Counter
from pathlib import Path

PATH = Path(__file__).with_name("history.csv")
FIELDS = ["garment_style", "supplier", "origin", "description"]
_cache = None


def norm_code(code):
    if isinstance(code, (list, tuple)):
        code = next((c for c in code if c), None)
    return re.sub(r"[^A-Z0-9]", "", str(code or "").upper())


def norm_client(name):
    return re.sub(r"\s+", " ", str(name or "").strip().lower())


def load(path=PATH):
    global _cache
    if _cache is None:
        rows = []
        if Path(path).exists():
            with open(path, newline="", encoding="utf-8") as f:
                rows = list(csv.DictReader(f))
            for r in rows:
                r["_so"] = int(re.sub(r"\D", "", r.get("so") or "0") or 0)
            rows.sort(key=lambda r: r["_so"], reverse=True)  # newest first
        _cache = rows
    return _cache


def _majority(values, min_share):
    vals = [v for v in values if v]
    if not vals:
        return None
    v, n = Counter(vals).most_common(1)[0]
    return v if n / len(vals) >= min_share else None


def lookup(client, code, rows=None, exclude_so=None):
    """
    {"garment_style","supplier","origin","description","sales_notes","account_rep",
     "tier": "same client" | "other clients" | None, "from_so": SO#}
    """
    rows = load() if rows is None else rows
    if exclude_so is not None:
        rows = [r for r in rows if r["_so"] != exclude_so]
    c, k = norm_client(client), norm_code(code)
    out = {f: None for f in FIELDS}
    out.update(sales_notes=None, account_rep=None, tier=None, from_so=None)
    if not rows:
        return out

    same = [r for r in rows if k and r["code"] == k and norm_client(r["client"]) == c]
    other = [r for r in rows if k and r["code"] == k]
    if same:
        latest = same[0]
        for f in FIELDS:
            out[f] = latest.get(f) or _majority([r.get(f) for r in other], 0.6)
        out["sales_notes"] = next((r["sales_notes"] for r in same if r.get("sales_notes")), None)
        out["tier"], out["from_so"] = "same client", latest["so"]
    elif other:
        for f in FIELDS:
            out[f] = _majority([r.get(f) for r in other], 0.6)
        if any(out[f] for f in FIELDS):
            out["tier"], out["from_so"] = "other clients", other[0]["so"]

    mine = [r for r in rows if norm_client(r["client"]) == c][:5]
    out["account_rep"] = _majority([r.get("account_rep") for r in mine], 0.6)
    return out

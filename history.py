"""
Reorder / history lookups from past orders (history.csv).

history.csv is built by build_history.py from the so-processed PDFs joined to the
Monday tracker (what people finally corrected on the board). One row per SO line:
so, client, code (Avid style code from the PDF title), garment_style, supplier,
origin, account_rep, description, sales_notes.

Rules (kept deliberately conservative; build_history.py measures them):
  * same client + same style code  -> copy garment style, supplier, origin,
    description and the last sales notes (flagged "same client")
  * same style code, other clients -> description only (>=60% agree); garment style, supplier
    and origin come back as hint_* (only ~1/3 right), never written to the board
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


_SUP_NOISE = {"trading", "co", "company", "ltd", "limited", "inc", "llc", "pvt", "private", "corp"}


def supplier_key(name):
    """Spelling-insensitive key: 'Lane seven apparel' == 'Lane Seven Apparel Trading'."""
    words = [w for w in re.findall(r"[a-z0-9]+", str(name or "").lower()) if w not in _SUP_NOISE]
    return "".join(words)


def _canon_supplier(name, rows):
    """The most common spelling (longest on a tie) among past orders sharing the same key."""
    k = supplier_key(name)
    if not k:
        return name
    spell = Counter(r["supplier"] for r in rows if r.get("supplier") and supplier_key(r["supplier"]) == k)
    if not spell:
        return name
    return sorted(spell.items(), key=lambda kv: (-kv[1], -len(kv[0])))[0][0]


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
    out.update({"hint_" + f: None for f in FIELDS})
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
        # Measured 10 Dec 2026: other clients' orders predict style/supplier/origin only ~1/3 of
        # the time (suppliers differ by client). Only the description is trusted; the rest is a hint.
        for f in FIELDS:
            v = _majority([r.get(f) for r in other], 0.6)
            if f == "description":
                out[f] = v
            else:
                out["hint_" + f] = v
        if any(out[f] for f in FIELDS) or any(out["hint_" + f] for f in FIELDS):
            out["tier"], out["from_so"] = "other clients", other[0]["so"]

    for key in ("supplier", "hint_supplier"):
        if out[key]:
            out[key] = _canon_supplier(out[key], rows)

    mine = [r for r in rows if norm_client(r["client"]) == c][:5]
    out["account_rep"] = _majority([r.get("account_rep") for r in mine], 0.6)
    return out

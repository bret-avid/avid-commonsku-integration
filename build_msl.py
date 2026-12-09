"""
build_msl.py — flatten the Master SKU List into msl.csv (one row per TC design).

Usage:
    python3 build_msl.py "TC & WN Master SKU Lists V.8 - TC - Master SKU.csv" [supplier_history.csv]

1st arg: the 'TC - Master SKU' tab exported as CSV (File > Download > CSV).
2nd arg (optional): a CSV with columns design_sku,supplier to fill SUPPLIER,
        which is not a column on the MSL (e.g. orderAssistant's
        docs/data/blank_master.csv works as-is).
Writes msl.csv next to this script. Re-run whenever the MSL changes.
"""
import csv
import sys
from pathlib import Path


def clean(v):
    v = (v or "").strip()
    return "" if v in ("-", "\\-") else v


def add_supplier_guesses(designs, min_n=3, min_share=0.8):
    """Designs with no supplier history get supplier_guess: the supplier most designs
    on the same blank (garment_style) use, if at least min_n designs agree at min_share."""
    import collections
    by = collections.defaultdict(collections.Counter)
    for d in designs.values():
        if d["supplier"] and d["garment_style"]:
            by[d["garment_style"].strip().upper()][d["supplier"]] += 1
    for d in designs.values():
        d["supplier_guess"] = ""
        if d["supplier"] or not d["garment_style"]:
            continue
        c = by.get(d["garment_style"].strip().upper())
        if c:
            sup, n = c.most_common(1)[0]
            if n >= min_n and n / sum(c.values()) >= min_share:
                d["supplier_guess"] = sup


def write_skus(msl_csv):
    """msl_skus.csv: one row per size-level SKU (TC3792A ...) with its UPC, for the
    shared Troll Co order tracker."""
    out = Path(__file__).parent / "msl_skus.csv"
    n = 0
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(["sku", "base_sku", "size", "upc", "color", "manufacture_color",
                    "product_category", "item_name", "garment_style"])
        for r in csv.DictReader(open(msl_csv, newline="", encoding="utf-8-sig")):
            base = (r.get("Base SKU") or "").strip().upper()
            sku = (r.get("SKU") or "").strip().upper()
            if not base.startswith("TC") or not sku or not clean(r.get("Size")):
                continue
            w.writerow([sku, base, clean(r.get("Size")), clean(r.get("UPC")),
                        clean(r.get("Color")), clean(r.get("Manufacture Color")),
                        clean(r.get("Product Category")), clean(r.get("Item Name")),
                        clean(r.get("Garment Style"))])
            n += 1
    print(f"Wrote {n} size-level SKUs to {out}")


def main(msl_csv, supplier_csv=None):
    write_skus(msl_csv)
    suppliers = {}
    if supplier_csv:
        for r in csv.DictReader(open(supplier_csv, newline="", encoding="utf-8-sig")):
            sku = (r.get("design_sku") or "").strip().upper()
            sup = clean(r.get("supplier")) or clean(r.get("supplier_from_monday"))
            if sku and sup:
                suppliers[sku] = sup

    designs = {}
    for r in csv.DictReader(open(msl_csv, newline="", encoding="utf-8-sig")):
        base = (r.get("Base SKU") or "").strip().upper()
        if not base.startswith("TC"):
            continue
        d = designs.setdefault(base, {
            "design_sku": base, "item_name": "", "product_type": "",
            "garment_style": "", "supplier": suppliers.get(base, ""),
            "coo": "", "status": "",
        })
        for key, col in (("item_name", "Item Name"), ("product_type", "Product Type"),
                         ("garment_style", "Garment Style"), ("coo", "Country of Origin"),
                         ("status", "Active Status")):
            v = clean(r.get(col))
            if v and not d[key]:
                d[key] = v

    add_supplier_guesses(designs)

    out = Path(__file__).parent / "msl.csv"
    with open(out, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=["design_sku", "item_name", "product_type",
                                          "garment_style", "supplier", "supplier_guess", "coo", "status"],
                           restval="")
        w.writeheader()
        w.writerows(designs.values())
    print(f"Wrote {len(designs)} designs to {out}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print(__doc__)
        sys.exit(1)
    main(sys.argv[1], sys.argv[2] if len(sys.argv) > 2 else None)

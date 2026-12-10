"""
Build history.csv: past SO PDFs (Gmail label so-processed) joined to what is on the
Monday tracker now (including everything people corrected by hand).

Run where the watcher runs (it needs the Gmail token and the Monday token):
    cd ~/parser && source ~/avid-env/bin/activate   # or your venv
    python build_history.py            # all processed mail; cached, safe to re-run
    python build_history.py --report   # just the leave-one-out reliability report

Writes history.csv (commit it, like msl.csv) and prints how reliable each field is,
measured by predicting every past order from all the others.
"""
import csv
import json
import re
import sys
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE))
import history  # noqa: E402

CACHE = HERE / "history_pdfs.json"      # parsed PDFs, so reruns are quick (gitignored)
OUT = HERE / "history.csv"
COLS = {"text15": "so", "text32": "garment_style", "text": "supplier",
        "dropdown_mkmtwwy1": "origin", "color7": "account_rep",
        "color75": "description", "long_text": "sales_notes", "text1": "colour"}


def parse_pdfs():
    """[{so, client, code, colour}] for every PDF under the processed label."""
    import email_watcher as ew
    from parse_commonsku_so import parse
    from transform import _client_name, _is_troll_co

    seen = json.loads(CACHE.read_text()) if CACHE.exists() else {}
    svc = ew.get_gmail_service()
    label = ew.get_label_id(svc, ew.LABEL_PROCESSED)
    token, ids = None, []
    while True:
        r = svc.users().messages().list(userId="me", labelIds=[label], maxResults=200,
                                        pageToken=token).execute()
        ids += [m["id"] for m in r.get("messages", [])]
        token = r.get("nextPageToken")
        if not token:
            break
    print(f"{len(ids)} processed messages; {len(seen)} already parsed")
    for i, mid in enumerate(ids, 1):
        if mid in seen:
            continue
        rows = []
        try:
            msg = ew.get_message_detail(svc, mid)
            for fname, data in ew.get_pdf_attachments(svc, msg):
                with tempfile.NamedTemporaryFile(suffix=".pdf") as t:
                    t.write(data); t.flush()
                    order = parse(t.name)
                client = order.get("client") or ""
                if _is_troll_co(client):
                    continue
                for p in order.get("products", []):
                    codes = p.get("style_code")
                    rows.append({"so": order.get("so_number"), "client": _client_name(client),
                                 "code": history.norm_code(codes),
                                 "colour": (p.get("color") or "").lower()})
        except Exception as e:  # one bad PDF must not stop the run
            print(f"  skip {mid}: {e}")
        seen[mid] = rows
        if i % 20 == 0:
            CACHE.write_text(json.dumps(seen)); print(f"  {i}/{len(ids)}")
    CACHE.write_text(json.dumps(seen))
    return [r for rows in seen.values() for r in rows]


def monday_items():
    """{(so, colour): {field: value}} for every item on the board."""
    import monday_api as ma
    q = """query ($b: ID!, $cur: String, $ids: [String!]) {
      boards(ids: [$b]) { items_page(limit: 500, cursor: $cur) { cursor
        items { name column_values(ids: $ids) { id text } } } } }"""
    cur, out = None, {}
    while True:
        d = ma._run_query(q, {"b": ma.BOARD_ID, "cur": cur, "ids": list(COLS)})
        page = d["boards"][0]["items_page"]
        for it in page["items"]:
            v = {COLS[c["id"]]: (c["text"] or "").strip() for c in it["column_values"]}
            v["client"] = it["name"]
            so = re.sub(r"\D", "", v.get("so", ""))
            if so:
                out[(so, v.get("colour", "").lower())] = v
        cur = page.get("cursor")
        if not cur:
            break
    print(f"{len(out)} Monday items")
    return out


def build():
    pdfs, items = parse_pdfs(), monday_items()
    rows, seen = [], set()
    for p in pdfs:
        so = re.sub(r"\D", "", str(p["so"] or ""))
        v = items.get((so, p["colour"])) or next(
            (i for (s, _), i in items.items() if s == so), None)
        if not v or not p["code"] or (so, p["code"], p["colour"]) in seen:
            continue
        seen.add((so, p["code"], p["colour"]))
        rows.append({"so": so, "client": v["client"], "code": p["code"],
                     **{k: v.get(k, "") for k in ("garment_style", "supplier", "origin",
                                                  "description", "account_rep", "sales_notes")}})
    fields = ["so", "client", "code", "garment_style", "supplier", "origin",
              "description", "account_rep", "sales_notes"]
    with open(OUT, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=fields); w.writeheader(); w.writerows(rows)
    print(f"wrote {OUT.name}: {len(rows)} rows")


def report():
    history._cache = None
    rows = history.load()
    stats = defaultdict(lambda: Counter())
    for r in rows:
        h = history.lookup(r["client"], r["code"], rows=rows, exclude_so=r["_so"])
        for f in history.FIELDS + ["account_rep"]:
            truth = (r.get(f) or "").strip()
            if not truth:
                continue
            tier = h["tier"] or "none"
            stats[f]["n"] += 1
            got = h[f] or h.get("hint_" + f)
            if got:
                stats[f]["answered"] += 1
                stats[f][f"{tier}_answered"] += 1
                same = (history.supplier_key(got) == history.supplier_key(truth)) if f == "supplier" \
                    else got.lower() == truth.lower()
                if same:
                    stats[f]["right"] += 1
                    stats[f][f"{tier}_right"] += 1
    print("\nLEAVE-ONE-OUT RELIABILITY (each past order predicted from all the others)")
    print(f"{'field':15} {'orders':>6} {'filled':>7} {'right when filled':>18} | same-client right | other-clients right")
    for f, s in stats.items():
        a = s["answered"] or 1
        sc, oc = s["same client_answered"] or 1, s["other clients_answered"] or 1
        print(f"{f:15} {s['n']:6} {s['answered']/s['n']:7.0%} {s['right']/a:18.0%} | "
              f"{s['same client_right']/sc:17.0%} | {s['other clients_right']/oc:19.0%}")


if __name__ == "__main__":
    if "--report" not in sys.argv:
        build()
    report()

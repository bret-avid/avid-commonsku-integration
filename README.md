# CommonSku → Monday.com Integration

Automatically parses CommonSku Sales Order PDFs and creates items in the Monday.com production tracker board.

## What it does

When a CommonSku SO PDF is processed, the script:
- Parses all order and product fields from the PDF
- Transforms them into Monday.com-ready values
- Creates one Monday item per product line
- Posts a Slack notification on success or failure
- Logs all activity to a local log file
- Posts a warning comment on any Monday item where fields couldn't be auto-populated

## Files

| File | Purpose |
|------|---------|
| `parse_commonsku_so.py` | Extracts fields from the CommonSku PDF |
| `transform.py` | Maps parsed fields to Monday column values |
| `monday_api.py` | Creates Monday items via the API |
| `alerts.py` | Logging, Slack notifications, Monday update comments |
| `.env.template` | Template for credentials — copy to `.env` and fill in |
| `requirements.txt` | Python dependencies |

## Setup

### 1. Install dependencies
```bash
pip install -r requirements.txt
```

### 2. Configure credentials
```bash
cp .env.template .env
nano .env
```

Fill in:
```
MONDAY_API_TOKEN=your_token_here
MONDAY_BOARD_ID=your_board_id_here
MONDAY_GROUP_ID=topics
SLACK_WEBHOOK_URL=your_webhook_url_here
LOG_FILE=/home/bretgs/avid_integration.log
```

### 3. Find your Monday column IDs (first time only)
```bash
python3 monday_api.py --list-columns
python3 monday_api.py --list-groups
```

## Usage

```bash
# Dry run — shows what would be created, no API calls
python3 monday_api.py SALES_ORDER-70443.pdf --dry-run

# Live run — creates Monday items
python3 monday_api.py SALES_ORDER-70443.pdf

# Process multiple PDFs
for f in SALES_ORDER-*.pdf; do
    python3 monday_api.py "$f"
done
```

## Monitoring

Check the log file:
```bash
tail -50 ~/avid_integration.log
```

## Field mapping

| Monday Field | Source | Notes |
|---|---|---|
| AVID SO # | SO number from PDF | Exact |
| Name | Client name | Trailing punctuation stripped |
| CLIENT PO | Customer PO | Blank if not supplied |
| GARMENT STYLE | Style code | AV prefix stripped (AVN6210 → 6210), brand prefixes kept (TB0063 → TB0063) |
| GARMENT COLOUR | Color | Lowercased |
| TTL SO QUANTITY | Total units | Exact |
| TERMS $ | Payment terms | Mapped to Monday status labels |
| Customer Expected Date | In hands date | Reformatted to YYYY-MM-DD |
| PRODUCTION NOTE | All-caps instruction block | Blank if not present in PDF |
| LOCATIONS | Decoration locations | Filtered to valid Monday dropdown options |
| DECORATION TYPE | Imprint types + specialty ink detection | Mapped to Monday dropdown labels |
| NECK TAG TYPE | Decoration locations + repeat detection | PRINT - NEW or PRINT - REPEAT |
| NECK TAG DETAILS | Neck tag design name | Blank if no printed neck tag |
| CLIP LABEL NEEDED? | Decoration locations + services | YES/NO |
| CLIP LABEL DETAILS | Clip/woven label design name | Blank if no clip label |
| HANG TAG | Services + decoration locations | YES/NO |
| POLY BAG | Services | YES/NO |
| BARCODE NEEDED | Services + decoration locations | YES/NO |

**Always filled manually after creation:**
ACCOUNT REP, PRINTER, DECORATION PO, SUPPLIER PO#, PRIORITY
(and for non-Troll Co clients: SUPPLIER, GARMENT ORIGIN, GARMENT DESCRIPTION, RUSH)

## Troll Co autofill

For Troll Co orders only, the parser also fills what used to be entered by hand
after each order reached the board (agreed with Passant, 9 Dec 2026):

| Monday Field | Source |
|---|---|
| GARMENT DESCRIPTION | Master SKU List product type, else the PDF product name |
| GARMENT ORIGIN | Master SKU List country of origin (trusted as written; "China / Pakistan" becomes two labels, known typos fixed, countries the board lacks are added as new dropdown labels and noted). The PDF's "Made in ..." line is used only if the list is blank |
| SUPPLIER | Supplier history from orderAssistant (~620 designs). Others get the supplier most designs on the same blank use, only when 3+ designs agree at 80%+; that is flagged as a guess |
| PRESOLD? | "DTC"/"D2C" in the title = YES, "B2B"/"wholesale" = NO. Anything else (incl. samples) is left blank and noted |
| Customer Expected Date / Requested Completion Date from Production | In-hands date goes to Customer Expected Date, or to Requested Completion Date from Production when PRESOLD is NO |
| HANG TAG / POLY BAG / BARCODE | Apparel: all YES. Hats: no poly bag. Samples: poly bag only (confirmed by Bret, 9 Dec; change if needed) |
| INVENTORY SECURED? | Defaults to "NO - INVENTORY IS NEEDED" |
| RUSH | "RUSH" if the word appears in the title or production note |
| # HITS | Number of print locations |
| # COLOUR PRINT | Colours per print location, in LOCATIONS order (e.g. `1,2`), counted from the PDF's Artwork Details "DESIGN COLOR" lines, ignoring "+ BASE"/"(NO BASE)" and label/mockup blocks |
| SHIP NOTES | "Ship to: ..." from the PDF's shipping block (read by position, so it no longer mixes with billing). |
| SHIP LOCATION | The same address geocoded with OpenStreetMap Nominatim (`geo.py`, results cached in `geocache.json`). Needs internet, so it works on the droplet; if it fails the item is still created and a note says so |

Create-only: PRESOLD, INVENTORY SECURED?, GARMENT DESCRIPTION, GARMENT ORIGIN,
SUPPLIER, RUSH, SHIP NOTES and SHIP LOCATION are written when an item is created but never on
an update, so re-sending a revised SO can't overwrite a hand correction.

Anything the parser could not decide is listed in a note on the new Monday item.

### Master SKU List (msl.csv)

`msl.py` reads `msl.csv`, a one-row-per-design snapshot of the MSL. It is
committed to this (private) repo, so `git pull` on the droplet delivers it.
Rebuild with `build_msl.py` (see its docstring) when the MSL changes, then commit.
Without it, Troll Co items are created as before plus a note.

## Shared Troll Co order tracker (Google Sheet)

For a Troll Co SO that is new to Monday, `tracker_sheet.py` also adds it to the
"New Orders" tab of the Troll Co x Avid Apparel shared tracker: one row per size
with IHD, SO #, supplier style, Troll Co PO #, size-level TC style, colour,
category, description, size, qty and UPC (from `msl_skus.csv`, built by
`build_msl.py`). Checked against the sheet's existing rows for SOs 79345, 79350,
79351, 80359 and 80376: SKU, UPC, size and qty match. Left for a person:
Sales Coordinator, Updates, Repeat or New, Sales Channel, Notes. An SO already on
New Orders or Sent to Production is skipped. A sheet failure only posts to Slack;
it never blocks Monday.

Setup (once): it uses the same Google service account as orderAssistant. Share
the tracker sheet with that account's email as Editor, then on the droplet run
`bash deploy/set-tracker-env.sh` (hidden prompts; the script header shows how to
copy the two values from orderAssistant's `.env.local` to your clipboard without
printing them) and restart the watcher. It writes `TRACKER_SHEET_ID`,
`GOOGLE_SERVICE_ACCOUNT_EMAIL` and `GOOGLE_PRIVATE_KEY` to `.env`, which is
gitignored. Without `TRACKER_SHEET_ID` the step is skipped.

## Adding new decoration types or locations

- **New imprint type**: add to `IMPRINT_TYPE_MAP` in `transform.py`
- **New terms value**: add to `TERMS_MAP` in `monday_api.py`
- **New decoration location**: add to `VALID_LOCATIONS` in `transform.py`
- **New location spelling variant**: add to `LOCATION_NORMALISE` in `transform.py`
## History fill for non-Troll clients (10 Dec 2026)

`history.csv` (built by `build_history.py`, committed like `msl.csv`) holds past SO lines joined to what
the Monday board finally says. `transform._general_autofill` uses it:

- same client + same Avid style code (e.g. AVL1900): copy GARMENT STYLE (LS19001), SUPPLIER, origin,
  description, and the last SALES NOTES (flagged in the item note)
- same code, other clients: only when 60%+ of past orders agree
- ACCOUNT REP follows the client's recent orders
- GARMENT DESCRIPTION comes from the product wording; GARMENT ORIGIN from the PDF's "Made in" line first
- RUSH defaults to STANDARD TIMELINE; INVENTORY SECURED? to NO
- all of these are create-only, so hand corrections survive a re-sent SO

Build / refresh on the droplet: `python -u build_history.py` (parses every so-processed PDF, joins to Monday,
prints a leave-one-out reliability report). `python build_history.py --report` re-prints the report only.

## NECK LABEL ARTWORK column (10 Dec 2026)

New long-text column `NECK LABEL ARTWORK` (`long_text_mm9xe2e`) sits right after ARTWORK on the production tracker.
`transform._neck_label_artwork` fills it with the design name of every neck label / neck tag block in the PDF
(woven, heat transfer or printed; hem/clip labels and mockups skipped). Create-only, so hand edits survive.

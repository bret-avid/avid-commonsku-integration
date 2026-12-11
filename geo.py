"""
Geocodes a ship-to address for Monday's SHIP LOCATION column (which needs lat/lng).

Uses OpenStreetMap Nominatim (free, no key; limit ~1 request/second, which a
handful of SOs a day is nowhere near). Results are cached in geocache.json beside
this file, so a repeat address (e.g. the Bulu warehouse) never hits the network
again. Never raises: on any failure it returns None and the caller falls back to
SHIP NOTES with a warning.

Nominatim asks clients to identify themselves; set GEOCODE_USER_AGENT in .env to
include a contact if you want to.
"""
import json
import os
import re
from pathlib import Path

import requests

CACHE_PATH = Path(os.environ.get("GEOCACHE_JSON") or Path(__file__).with_name("geocache.json"))
USER_AGENT = os.environ.get("GEOCODE_USER_AGENT") or "avid-commonsku-integration/1.0"
_CITY_RE = re.compile(r",\s*[A-Za-z]{2}\s+[A-Za-z0-9][A-Za-z0-9 -]{2,8}$")


def street_address(ship_to):
    """Street + city/region/postcode + country from the shipping block, dropping the
    company/attention lines above the street. None if no city line is found."""
    lines = [l.strip() for l in ship_to or [] if l and l.strip()]
    for i, ln in enumerate(lines):
        if _CITY_RE.search(ln) and i >= 1:
            parts = [lines[i - 1], ln] + lines[i + 1:i + 2]
            return ", ".join(parts)
    return None


_PROVINCES = {"AB": "alberta", "BC": "british columbia", "MB": "manitoba", "NB": "new brunswick",
              "NL": "newfoundland and labrador", "NS": "nova scotia", "NT": "northwest territories",
              "NU": "nunavut", "ON": "ontario", "PE": "prince edward island", "QC": "quebec",
              "SK": "saskatchewan", "YT": "yukon"}
_CACHE_VER = "v2|"   # v1 entries were not checked against the province (80577 landed in Delta, BC)


def _province(address):
    m = re.search(r",\s*([A-Za-z]{2})\s+[A-Za-z0-9][A-Za-z0-9 -]{2,8}(?:,|$)", address or "")
    return m.group(1).upper() if m else None


def _load():
    try:
        return json.loads(CACHE_PATH.read_text())
    except Exception:
        return {}


def geocode(address):
    """{"lat","lng","address"} for the address, or None."""
    if not address:
        return None
    key = _CACHE_VER + re.sub(r"\s+", " ", address.strip().lower())
    cache = _load()
    if key in cache:
        return cache[key]
    try:
        r = requests.get(
            "https://nominatim.openstreetmap.org/search",
            params={"q": address, "format": "json", "limit": 5, "addressdetails": 1},
            headers={"User-Agent": USER_AGENT},
            timeout=15,
        )
        r.raise_for_status()
        hits = r.json()
        # Nominatim is fuzzy ("120 St. Regis Crescent" matched "120 St", Delta BC): only accept a
        # hit in the province the address names; otherwise leave it for the caller's SHIP NOTES fallback.
        prov = _PROVINCES.get(_province(address))
        if prov:
            hits = [h for h in hits if (h.get("address", {}).get("state") or "").lower() == prov]
        if not hits:
            return None
        result = {"lat": str(hits[0]["lat"]), "lng": str(hits[0]["lon"]), "address": address}
    except Exception:
        return None
    cache[key] = result
    try:
        CACHE_PATH.write_text(json.dumps(cache, indent=2, sort_keys=True))
    except Exception:
        pass
    return result

"""
oews_client.py
--------------
BLS OEWS annual wage percentiles (10th / median / 90th) by SOC code and area,
used by onet_semantic_salaries.py as the FALLBACK when O*NET publishes no wage
for a code (O*NET shows no salary for the "All Other" catch-all occupations,
e.g. 13-1199.00; decided 2026-11-17).

Area order per row comes from location_utils.oews_area_order(): DC-metro
cities -> DC metro, then their state, then national; other US locations ->
state, then national; blank/Remote -> Virginia, then national; foreign or
unrecognized -> [] (not priced). The first area with published data wins
(BLS suppresses small-sample cells, so a metro can come back empty).

API: BLS Public Data API v2 (api.bls.gov), free. With BLS_API_KEY in .env:
50 series per request, 500 requests/day. Without it: 25 series per request,
25 requests/day. Every raw response is written to oews_raw/ BEFORE it is
parsed. Results are cached in oews_wage_cache.json (null = BLS has no data
for that code in that area), so reruns don't query again.

OEWS covers civilian jobs only -- military codes (55-xxxx) never have data.
"""

import json
import os
from datetime import datetime
from pathlib import Path

import requests

ROOT = Path(__file__).resolve().parent
CACHE_FILE = ROOT / "oews_wage_cache.json"
RAW_DIR = ROOT / "oews_raw"
URL = "https://api.bls.gov/publicAPI/v2/timeseries/data/"
DATATYPES = {"10th": "11", "median": "13", "90th": "15"}   # annual 10th / median / 90th
AREA_NAMES = {"washington_msa": "DC metro (Washington-Arlington-Alexandria)"}


class OewsError(Exception):
    pass


def soc6(onet_code):
    """'13-1199.00' -> '131199' (OEWS uses the 6-digit SOC; O*NET's .xx suffix is dropped)."""
    return onet_code.strip()[:7].replace("-", "")


def area_key(area):
    """(label, type, code) from oews_area_order -> 'S5100000' style key."""
    return f"{area[1]}{area[2]}"


def area_name(area):
    return AREA_NAMES.get(area[0], area[0])


def series_id(soc, area, datatype):
    return f"OEU{area[1]}{area[2]}000000{soc}{datatype}"


def load_cache():
    if CACHE_FILE.exists():
        return json.loads(CACHE_FILE.read_text(encoding="utf-8"))
    return {}


def save_cache(cache):
    CACHE_FILE.write_text(json.dumps(cache, indent=2), encoding="utf-8")


def _post(series_ids, key):
    year = datetime.now().year
    payload = {"seriesid": series_ids, "startyear": str(year - 3), "endyear": str(year)}
    if key:
        payload["registrationkey"] = key
    resp = requests.post(URL, json=payload, timeout=60)
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S%f")
    (RAW_DIR / f"{stamp}_oews_batch.json").write_text(resp.text, encoding="utf-8")   # log before parsing
    resp.raise_for_status()
    data = resp.json()
    if data.get("status") != "REQUEST_SUCCEEDED":
        raise OewsError(f"BLS API: {data.get('status')} {data.get('message')}")
    return data


def _number(value):
    try:
        return int(float(str(value).replace(",", "")))
    except ValueError:
        return None   # BLS uses "-" / "*" / "#" for suppressed or top-coded values


def fetch(pairs, cache):
    """pairs: iterable of (soc6, area) not yet in cache. Queries BLS in batches,
    fills cache[f"{soc}|{area_key}"] = {"10th","median","90th","year"} or None.
    Returns the number of BLS requests made."""
    key = os.environ.get("BLS_API_KEY")
    per_request = 50 if key else 25
    todo = list(dict.fromkeys((s, a) for s, a in pairs if f"{s}|{area_key(a)}" not in cache))
    ids = {}   # series id -> (cache key, percentile)
    for s, a in todo:
        for pct, dt in DATATYPES.items():
            ids[series_id(s, a, dt)] = (f"{s}|{area_key(a)}", pct)
    id_list, requests_made = list(ids), 0
    results = {k: {} for k, _ in ids.values()}
    for i in range(0, len(id_list), per_request):
        data = _post(id_list[i:i + per_request], key)
        requests_made += 1
        for s in data.get("Results", {}).get("series", []):
            entries = s.get("data") or []
            if not entries:
                continue
            latest = max(entries, key=lambda e: (e["year"], e.get("period", "")))
            k, pct = ids[s["seriesID"]]
            results[k][pct] = _number(latest["value"])
            results[k]["year"] = latest["year"]
    for k, w in results.items():
        cache[k] = w if any(w.get(p) for p in DATATYPES) else None
    save_cache(cache)
    return requests_made


def wage_for(onet_code, area_order, cache):
    """First area in area_order with published data -> (wages dict, area) or (None, None).
    Assumes fetch() already filled the cache for every area in area_order."""
    s = soc6(onet_code)
    for area in area_order:
        w = cache.get(f"{s}|{area_key(area)}")
        if w:
            return w, area
    return None, None

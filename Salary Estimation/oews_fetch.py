"""
oews_fetch.py
--------------
Pulls BLS OEWS (Occupational Employment and Wage Statistics) data from the
BLS Public Data API v2 (the same api.bls.gov/publicAPI/v2/timeseries/data/
endpoint ONET.py already uses for CPI series -- OEWS is just a different
survey prefix on the same API).

Requires BLS_API_KEY in PDL Testing/.env (a registration key raises the
daily query cap from 25 to 500 and the history window from 10 to 20 years,
and is required to query more than 25 series per request).
Register at: https://www.bls.gov/developers/

Series ID format (25 chars): OE + seasonal(U) + area_type(M/S/N) +
area_code(7) + industry_code(6) + occupation_code(6, SOC w/o dash) +
datatype_code(2)

Usage:
    python oews_fetch.py
        Runs the example series below, prints the raw JSON, and saves it
        to oews_raw/<timestamp>.json for inspection.
"""

import json
import os
import re
from datetime import datetime
from pathlib import Path

import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

SCRIPT_DIR = Path(__file__).resolve().parent
RAW_DIR = SCRIPT_DIR / "oews_raw"

BASE_URL = "https://api.bls.gov/publicAPI/v2/timeseries/data/"

# Datatype codes (last 2 digits of the series ID)
DATATYPE = {
    "employment": "01",
    "hourly_mean": "03",
    "annual_mean": "04",
    "hourly_10th": "06",
    "hourly_25th": "07",
    "hourly_median": "08",
    "hourly_75th": "09",
    "hourly_90th": "10",
    "annual_10th": "11",
    "annual_25th": "12",
    "annual_median": "13",
    "annual_75th": "14",
    "annual_90th": "15",
}

# A few area codes used elsewhere in this project (see research_bls_oews.md)
AREA = {
    "national": ("N", "0000000"),
    "virginia": ("S", "5100000"),
    "washington_msa": ("M", "0047900"),  # Washington-Arlington-Alexandria DC-VA-MD-WV
}


def build_series_id(area_type, area_code, occ_code, datatype, industry_code="000000"):
    """area_type: 'M'/'S'/'N'. area_code: 7 chars. occ_code: SOC without dash (6 digits)."""
    occ = occ_code.replace("-", "")
    return f"OEU{area_type}{area_code}{industry_code}{occ}{datatype}"


def _api_key():
    key = os.environ.get("BLS_API_KEY")
    if not key:
        raise RuntimeError(
            "BLS_API_KEY not set. Add it to PDL Testing/.env:\n"
            "  BLS_API_KEY=your-key-here"
        )
    return key


def fetch_series(series_ids, start_year, end_year):
    """POSTs to the BLS API v2 and returns the parsed JSON response."""
    payload = {
        "seriesid": series_ids,
        "startyear": str(start_year),
        "endyear": str(end_year),
        "registrationkey": _api_key(),
    }
    resp = requests.post(
        BASE_URL,
        data=json.dumps(payload),
        headers={"Content-type": "application/json"},
    )
    resp.raise_for_status()
    return resp.json()


def slugify(text):
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def build_wage_summary(data, series_labels):
    """{series_id: label} + raw API data -> {label: {"annual_wage": int, "year": str}}."""
    by_id = {s["seriesID"]: s["data"] for s in data.get("Results", {}).get("series", [])}
    summary = {}
    for series_id, label in series_labels.items():
        entries = by_id.get(series_id, [])
        if entries:
            summary[label] = {"annual_wage": int(entries[0]["value"]), "year": entries[0]["year"]}
        else:
            summary[label] = None
    return summary


def save_result(title, soc, area_used, summary, raw_data):
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    out_path = RAW_DIR / f"{slugify(title)}_{area_used}_{stamp}.json"
    out = {
        "title": title,
        "soc_code": soc,
        "area_used": area_used,
        "wages": summary,
        "raw": raw_data,
    }
    out_path.write_text(json.dumps(out, indent=2), encoding="utf-8")
    return out_path


def fetch_with_fallback(soc, percentiles, labels, area_order, start_year=2024, end_year=2025):
    """Tries each area in area_order (e.g. metro -> state -> national) until one
    returns actual data (BLS suppresses small-sample cells, so a metro area can
    come back empty). Returns (area_key_used, data, series_labels).

    Each area is either a key of AREA ("virginia") or a (label, area_type,
    area_code) tuple, e.g. from location_utils.oews_area_order()."""
    for area in area_order:
        if isinstance(area, tuple):
            area_key, area_type, area_code = area
        else:
            area_key = area
            area_type, area_code = AREA[area]
        series_labels = {
            build_series_id(area_type, area_code, soc, DATATYPE[p]): labels[p] for p in percentiles
        }
        data = fetch_series(list(series_labels), start_year=start_year, end_year=end_year)
        has_data = any(s["data"] for s in data.get("Results", {}).get("series", []))
        if has_data:
            return area_key, data, series_labels
    return area_key, data, series_labels  # exhausted fallback chain, return last (empty) attempt


def print_wage_table(data, series_labels):
    """series_labels: {series_id: display label}, e.g. {"...11": "10th"}."""
    by_id = {s["seriesID"]: s["data"] for s in data.get("Results", {}).get("series", [])}
    print(f"{'Percentile':<12}{'Annual Wage':<15}{'Year'}")
    for series_id, label in series_labels.items():
        entries = by_id.get(series_id, [])
        if entries:
            latest = entries[0]
            wage = f"${int(latest['value']):,}"
            year = latest["year"]
        else:
            wage, year = "N/A", "-"
        print(f"{label:<12}{wage:<15}{year}")


def main():
    title = "Operations Research Analysts"  # OEWS has no separate code for
    soc = "15-2031"                                   # the O*NET sub-occupation 33-3021.06
                                                        # Intelligence Analysts

    percentiles = ["annual_10th", "annual_25th", "annual_median", "annual_75th", "annual_90th"]
    labels = {"annual_10th": "10th", "annual_25th": "25th", "annual_median": "Median",
              "annual_75th": "75th", "annual_90th": "90th"}

    # DC metro not published (BLS suppression) -> fall back to VA state -> national.
    area_order = ["washington_msa", "virginia", "national"]
    area_used, data, series_labels = fetch_with_fallback(soc, percentiles, labels, area_order)

    print(json.dumps(data, indent=2))
    print()
    if area_used != area_order[0]:
        print(f"NOTE: {area_order[0]} had no data; fell back to {area_used}\n")
    print(f"Title: {title}  (SOC {soc})")
    print(f"Area used: {area_used}")
    print_wage_table(data, series_labels)

    summary = build_wage_summary(data, series_labels)
    out_path = save_result(title, soc, area_used, summary, data)
    print(f"\nSaved to: {out_path}")


if __name__ == "__main__":
    main()

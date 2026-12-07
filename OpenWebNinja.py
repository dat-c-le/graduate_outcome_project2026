#!/usr/bin/env python3
"""
OpenWeb Ninja -- Job Salary Data API client. Prints the JSON response to the
terminal.

Docs: https://www.openwebninja.com/api/job-salary-data/docs

Two endpoints (picked automatically):
  GET /job-salary           -- job_title + location (both required)
  GET /company-job-salary   -- used when --company is given; location optional

Requires OPENWEBNINJA_API_KEY in a .env file (or shell env). Sent as the
`x-api-key` header.

Examples:
  python OpenWebNinja.py "Financial Analyst" "Fairfax, VA"
  python OpenWebNinja.py "Data Analyst" "Virginia" --location-type STATE --experience LESS_THAN_ONE
  python OpenWebNinja.py "Software Engineer" --company Amazon
  python OpenWebNinja.py "Accountant" "Washington, DC" --save owm_raw/accountant_dc.json
"""

from __future__ import annotations

import argparse
import json
import os
import sys
from pathlib import Path

import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    print("Note: python-dotenv not installed (pip install python-dotenv); "
          "falling back to shell environment variables.", file=sys.stderr)

BASE_URL = "https://api.openwebninja.com/job-salary-data"

LOCATION_TYPES = ["ANY", "CITY", "STATE", "COUNTRY"]
EXPERIENCE_LEVELS = ["ALL", "LESS_THAN_ONE", "ONE_TO_THREE", "FOUR_TO_SIX",
                     "SEVEN_TO_NINE", "TEN_TO_FOURTEEN", "ABOVE_FIFTEEN"]


def build_request(job_title: str, location: str | None = None, company: str | None = None,
                  location_type: str = "ANY", years_of_experience: str = "ALL") -> tuple[str, dict]:
    """(url, params) in the same shape as OpenWeb Ninja's own Python example:

        requests.get(".../company-job-salary", headers={"x-api-key": KEY},
                     params={"company": "Amazon", "job_title": "software developer"})

    Only parameters that carry information are sent: location_type and
    years_of_experience are omitted when they're the API defaults (ANY / ALL),
    and location only when there is one."""
    params = {}
    if company:
        params["company"] = company
    params["job_title"] = job_title
    if location:
        params["location"] = location
    if location_type and location_type.upper() != "ANY":
        params["location_type"] = location_type
    if years_of_experience and years_of_experience.upper() != "ALL":
        params["years_of_experience"] = years_of_experience
    endpoint = "/company-job-salary" if company else "/job-salary"
    return f"{BASE_URL}{endpoint}", params


def get_salary(api_key: str, job_title: str, location: str | None = None,
               company: str | None = None, location_type: str = "ANY",
               years_of_experience: str = "ALL", timeout: int = 30) -> tuple[int, dict]:
    """One GET to /job-salary or /company-job-salary. Returns (status, body)."""
    url, params = build_request(job_title, location, company, location_type, years_of_experience)
    try:
        resp = requests.get(url, headers={"x-api-key": api_key}, params=params, timeout=timeout)
    except requests.RequestException as e:
        return 0, {"_error": f"Request failed: {e}"}
    try:
        body = resp.json()
    except ValueError:
        body = {"_raw": resp.text[:2000]}
    return resp.status_code, body


def main() -> None:
    ap = argparse.ArgumentParser(description="Query OpenWeb Ninja Job Salary Data and print JSON.")
    ap.add_argument("job_title", help='e.g. "Financial Analyst"')
    ap.add_argument("location", nargs="?", default=None,
                    help='e.g. "Fairfax, VA". Required unless --company is given.')
    ap.add_argument("--company", help="Use /company-job-salary for this company (e.g. Amazon).")
    ap.add_argument("--location-type", default="ANY", choices=LOCATION_TYPES, type=str.upper)
    ap.add_argument("--experience", default="ALL", choices=EXPERIENCE_LEVELS, type=str.upper,
                    help="years_of_experience bucket")
    ap.add_argument("--save", metavar="PATH", help="Also write the raw JSON response to this file.")
    args = ap.parse_args()

    if not args.company and not args.location:
        ap.error("location is required unless --company is given")

    api_key = (os.environ.get("OPENWEBNINJA_API_KEY") or "").strip()
    if not api_key:
        sys.exit("ERROR: OPENWEBNINJA_API_KEY not found. Add it to your .env file.")

    status, body = get_salary(api_key, args.job_title, args.location, args.company,
                              args.location_type, args.experience)

    output = json.dumps(body, indent=2, ensure_ascii=False)
    if args.save:
        path = Path(args.save)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(output, encoding="utf-8")
        print(f"Saved raw response to {path}", file=sys.stderr)

    print(output)
    if status != 200:
        print(f"HTTP {status}", file=sys.stderr)
        sys.exit(1)


if __name__ == "__main__":
    main()

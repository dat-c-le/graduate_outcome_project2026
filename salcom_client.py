"""
salcom_client.py
----------------
Thin wrapper around Salary.com's DaaS job-pricing API
(https://daasjobmatchapi.salary.com -- docs: /swagger/index.html, spec
"DaaS"). Salary.com is one of CLAUDE.md's approved Stage C salary sources.

Auth (per the Swagger spec):
    GET /token?ClientID=...&ClientSecret=...  -> token
    then every call sends  Authorization: Bearer <token>
Requires SALARYCOM_CLIENT_ID and SALARYCOM_CLIENT_SECRET in .env.

Endpoints wrapped:
    POST /DaaS/jobpricing   one job: JobTitle (+ optional CompanyName,
                            JobDesc) priced within a DataScope (CountryCode,
                            State, City, ZipCode, NAICSCode, FTEValue,
                            Revenue)
The spec documents the request but NOT the response ("200 Success" only).
job_pricing() returns the raw body, and every response is written to
salcom_raw/ before anything reads it, so parsers can be re-run from logs.

Observed behavior (2026-10-06, not in the spec):
  - CountryCode must be 3-letter "USA". "US" returns HTTP 200 with
    {"Code": -1, "Message": "Location request is incomplete."}.
  - Success is {"Code": 1, "Data": {...}} with Salary25/50/75 (base),
    Comp25/50/75 (total cash), MatchRating, JobFamilyName, JobLevelName and
    the DataScope_* actually used (Region, State, City, Industry, FTERange).
    No matched job title is returned -- only the family and level.

CLI test mode (one call, prints the JSON):
    python salcom_client.py "Business Analyst" --city Alexandria --state VA
    python salcom_client.py "Cloud Engineer" --company "Booz Allen Hamilton" \
        --city "McLean" --state VA
    python salcom_client.py --token-only     # check credentials, no pricing call
"""

import argparse
import hashlib
import json
import os
import sys
from datetime import datetime
from pathlib import Path

import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

BASE_URL = "https://daasjobmatchapi.salary.com"
RAW_DIR = Path("salcom_raw")
TIMEOUT = 30

_session = requests.Session()
_token = None


class SalcomError(RuntimeError):
    pass


def _credentials():
    cid = (os.environ.get("SALARYCOM_CLIENT_ID") or "").strip()
    secret = (os.environ.get("SALARYCOM_CLIENT_SECRET") or "").strip()
    if not (cid and secret):
        raise SalcomError("SALARYCOM_CLIENT_ID / SALARYCOM_CLIENT_SECRET not set in .env")
    return cid, secret


def _log_raw(kind, payload, status, body):
    """Write one raw exchange to salcom_raw/ and return the file path.
    The token itself is never logged."""
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    digest = hashlib.sha1(json.dumps(payload, sort_keys=True).encode()).hexdigest()[:10]
    path = RAW_DIR / f"{stamp}_{kind}_{digest}.json"
    path.write_text(json.dumps({"endpoint": kind, "request": payload, "status": status,
                                "body": body}, indent=2, ensure_ascii=False), encoding="utf-8")
    return path


def get_token(force=False):
    global _token
    if _token and not force:
        return _token
    cid, secret = _credentials()
    resp = _session.get(f"{BASE_URL}/token",
                        params={"ClientID": cid, "ClientSecret": secret}, timeout=TIMEOUT)
    if resp.status_code != 200:
        raise SalcomError(f"GET /token -> HTTP {resp.status_code}: {resp.text[:200]}")
    try:
        body = resp.json()
    except ValueError:
        body = resp.text.strip().strip('"')
    if isinstance(body, dict):
        # Observed shape (not in the spec): {"AccessToken": {"TokenContent": "...",
        # "Expires": "<ISO, ~1 week out>"}, "RefreshToken": {...same...}}
        access = body.get("AccessToken")
        if not isinstance(access, dict) or not access.get("TokenContent"):
            raise SalcomError(f"GET /token: unexpected response keys {list(body)}")
        body = access["TokenContent"]
    if not body:
        raise SalcomError("GET /token returned an empty token")
    _token = str(body)
    return _token


def job_pricing(job_title, company=None, city=None, state=None, zip_code=None,
                country="USA", naics=None, job_desc=None, allow_multiple=0):
    """One POST /DaaS/jobpricing. Returns (status, body, raw_path).
    Retries once with a fresh token on 401."""
    scope = {k: v for k, v in {"CountryCode": country, "State": state, "City": city,
                               "ZipCode": zip_code, "NAICSCode": naics}.items() if v}
    payload = {"JobTitle": job_title, "AllowMultipleMatches": allow_multiple,
               "DataScope": scope}
    if company:
        payload["CompanyName"] = company
    if job_desc:
        payload["JobDesc"] = job_desc

    for attempt in (1, 2):
        try:
            resp = _session.post(f"{BASE_URL}/DaaS/jobpricing", json=payload, timeout=TIMEOUT,
                                 headers={"Authorization": f"Bearer {get_token(force=attempt == 2)}",
                                          "Accept": "application/json"})
        except requests.RequestException as e:
            return 0, {"_error": str(e)[:500]}, _log_raw("jobpricing", payload, 0, {"_error": str(e)[:500]})
        if resp.status_code == 401 and attempt == 1:
            continue
        break
    try:
        body = resp.json()
    except ValueError:
        body = {"_raw": resp.text[:5000]}
    return resp.status_code, body, _log_raw("jobpricing", payload, resp.status_code, body)


def main():
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="One Salary.com DaaS job-pricing call (test mode).")
    ap.add_argument("job_title", nargs="?")
    ap.add_argument("--company")
    ap.add_argument("--city")
    ap.add_argument("--state", help="2-letter state code, e.g. VA")
    ap.add_argument("--zip")
    ap.add_argument("--country", default="USA", help="3-letter: 'US' is rejected as an incomplete location")
    ap.add_argument("--naics")
    ap.add_argument("--desc", help="JobDesc text (free-form job description)")
    ap.add_argument("--multiple", type=int, default=0, help="AllowMultipleMatches (0/1)")
    ap.add_argument("--token-only", action="store_true", help="Only fetch a token (checks credentials)")
    args = ap.parse_args()

    try:
        if args.token_only:
            tok = get_token()
            print(f"Token OK ({len(tok)} chars, starts {tok[:6]}...)")
            return
        if not args.job_title:
            ap.error("job_title is required unless --token-only")
        status, body, raw = job_pricing(args.job_title, args.company, args.city, args.state,
                                        args.zip, args.country, args.naics, job_desc=args.desc,
                                        allow_multiple=args.multiple)
    except SalcomError as e:
        sys.exit(f"ERROR: {e}")
    print(json.dumps(body, indent=2, ensure_ascii=False))
    print(f"\nHTTP {status} -- raw saved to {raw}", file=sys.stderr)
    if status != 200:
        sys.exit(1)


if __name__ == "__main__":
    main()

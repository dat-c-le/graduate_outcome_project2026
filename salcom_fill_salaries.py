"""
salcom_fill_salaries.py
-----------------------
Salary.com (DaaS job pricing) salary estimates for a cohort workbook. Kept
SEPARATE from the O*NET and OpenWeb Ninja scripts so each source can be
checked for accuracy on its own; never reads or writes their columns.

Lookup per unique Current Title + Current Company + Location:
    1. title + CompanyName + city/state   (company prioritized)
    2. title + city/state, no company     -- only if step 1 isn't priced
"SALCOM Lookup" records which one produced the number (company / general /
no-data / error / bad-location / skipped).

Location: parsed from the Location column into City + 2-letter State
("Fairfax, Virginia", "tysons, virginia", "Arlington, VA",
"washington, district of columbia"). LinkedIn metro labels in METRO_AREAS
are mapped to one city ("Washington DC-Baltimore Area" -> Washington, DC,
noted in SALCOM Message). Without a usable city (see location_scopes()):
    US state only ("New Jersey, United States")  -> that state, then national
    blank or "Remote"                            -> Virginia, then national
    foreign / unknown metro / typo               -> "bad-location", NOT sent
"SALCOM Location Basis" says which level priced the row (city / state (XX)
/ state default (VA) / national) -- don't mix levels in one comparison
without checking it.

Accuracy columns worth reading before trusting a figure:
    SALCOM Match Rating   Salary.com's own confidence (e.g. "Confident")
    SALCOM Job Family     what the title was classified as -- the API does
                          not return a matched job title, so this is the
                          only check that the right job was priced
    SALCOM Job Level      e.g. "Intermediate (II)" -- not entry level by
                          default, so likely overstates new-grad pay

COST: each non-cached call may use Salary.com quota (limits unknown).
Capped by --max-calls (default 10). Use --dry-run first. Every raw response
goes to salcom_raw/ (via salcom_client.py) before parsing; priced answers
are cached in salcom_cache.json so a re-run never repeats a call.

USAGE:
    python salcom_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_5.0.xlsx" --dry-run
    python salcom_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_5.0.xlsx" --max-calls 10
"""

import argparse
import json
import os
import sys
from pathlib import Path

import pandas as pd

from location_utils import METRO_AREAS, location_scopes, normalize
from salcom_client import SalcomError, job_pricing
from title_utils import is_internship

CACHE_FILE = "salcom_cache.json"

# API field -> output column. Order here is the column order in the output file.
SALARY_FIELDS = {
    "Salary25": "SALCOM Base Salary (25th)",
    "Salary50": "SALCOM Base Salary (50th)",
    "Salary75": "SALCOM Base Salary (75th)",
    "Comp25": "SALCOM Total Comp (25th)",
    "Comp50": "SALCOM Total Comp (50th)",
    "Comp75": "SALCOM Total Comp (75th)",
}
INFO_FIELDS = {
    "MatchRating": "SALCOM Match Rating",
    "JobFamilyName": "SALCOM Job Family",
    "JobLevelName": "SALCOM Job Level",
    "DataScope_City": "SALCOM Priced City",
    "DataScope_State": "SALCOM Priced State",
    "DataScope_IndustryName": "SALCOM Priced Industry",
    "CurrencyCode": "SALCOM Currency",
}
OUT_COLUMNS = [*SALARY_FIELDS.values(), *INFO_FIELDS.values(), "SALCOM Lookup",
               "SALCOM Location Basis", "SALCOM Message"]






def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2, ensure_ascii=False)






def lookup(title, company, city, state, cache, budget):
    """Return (status, body) from cache or one API call. (None, None) if the
    call cap is reached. Only priced answers (Code == 1) are cached."""
    key = json.dumps([title.lower(), (company or "").lower(), (city or "").lower(), state or ""])
    if key in cache:
        return 200, cache[key]
    if budget["used"] >= budget["max"]:
        return None, None
    status, body, raw = job_pricing(title, company=company or None, city=city, state=state)
    budget["used"] += 1
    if status == 200 and isinstance(body, dict) and body.get("Code") == 1:
        cache[key] = body
        save_cache(cache)
    return status, body


def resolve(title, company, location, cache, budget):
    if is_internship(title):  # not counted -- see title_utils.py
        return {"SALCOM Lookup": "skipped: internship (not counted)"}
    scopes = location_scopes(location)
    if not scopes:
        return {"SALCOM Lookup": "bad-location",
                "SALCOM Message": f"Couldn't use location {location!r} -- not sent"}

    metro = normalize(location).split(",")[0].strip()
    notes = [f"Location '{metro}' (metro area) priced as {scopes[0][1]}, {scopes[0][2]}"
             if metro.lower() in METRO_AREAS else ""]

    # Per location level: company first (prioritized), then without company.
    for basis, city, state in scopes:
        attempts = [("company", company)] if company else []
        attempts.append(("general", None))
        for label, comp in attempts:
            status, body = lookup(title, comp, city, state, cache, budget)
            if status is None:
                return {"SALCOM Lookup": "skipped (call cap reached)",
                        "SALCOM Message": "; ".join(filter(None, notes)) or None}
            if status != 200 or not isinstance(body, dict):
                return {"SALCOM Lookup": f"error (HTTP {status})",
                        "SALCOM Message": str(body)[:200]}
            data = body.get("Data")
            if body.get("Code") == 1 and isinstance(data, dict):
                out = {col: data.get(f) for f, col in {**SALARY_FIELDS, **INFO_FIELDS}.items()}
                return {**out, "SALCOM Lookup": label, "SALCOM Location Basis": basis,
                        "SALCOM Message": "; ".join(filter(None, notes)) or None}
            notes.append(f"{basis}/{label}: {body.get('Message') or body.get('Code')}")
    return {"SALCOM Lookup": "no-data", "SALCOM Message": "; ".join(filter(None, notes))}


def main():
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="Salary.com salary estimates for a cohort workbook.")
    ap.add_argument("input", help="Cohort workbook (.xlsx)")
    ap.add_argument("--sheet", default=0, help="Sheet name (default: first sheet)")
    ap.add_argument("--title-col", default="Current Title")
    ap.add_argument("--company-col", default="Current Company")
    ap.add_argument("--location-col", default="Location")
    ap.add_argument("--max-calls", type=int, default=10,
                    help="Hard cap on API calls this run (cached lookups are free). Default 10.")
    ap.add_argument("--dry-run", action="store_true", help="Show what would be sent; no API calls.")
    ap.add_argument("--out", help="Output file (default salcom_salary_results__<input>.xlsx)")
    args = ap.parse_args()

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    for col in (args.title_col, args.company_col, args.location_col):
        if col not in df.columns:
            sys.exit(f"ERROR: column {col!r} not in sheet. Columns: {list(df.columns)}")

    rows = [(normalize(r[args.title_col]), normalize(r[args.company_col]),
             normalize(r[args.location_col])) for _, r in df.iterrows()]
    unique = list({tuple(x.lower() for x in k): k for k in rows if k[0]}.values())
    cache = load_cache()
    print(f"{len(df)} rows, {sum(1 for r in rows if r[0])} with a title, "
          f"{len(unique)} unique title/company/location combos.")

    if args.dry_run:
        sendable, worst = 0, 0
        for t, c, l in unique:
            if is_internship(t):
                print(f"  - {t!r}: SKIP (internship, not counted)")
                continue
            scopes = location_scopes(l)
            where = (" -> ".join(f"{b}" + (f" [{ci}, {st}]" if ci else "") for b, ci, st in scopes)
                     if scopes else f"BAD LOCATION {l!r} -- won't send")
            sendable += bool(scopes)
            worst += len(scopes) * (2 if c else 1)
            print(f"  - {t!r} @ {c or '(no company)'!r}: {where}")
        print(f"{sendable} combos sendable. Worst case {worst} calls before caching "
              f"(company + no-company, per location level). --max-calls is {args.max_calls}.")
        return

    budget = {"used": 0, "max": args.max_calls}
    results = {}
    try:
        for t, c, l in unique:
            res = resolve(t, c, l, cache, budget)
            results[(t.lower(), c.lower(), l.lower())] = res
            print(f"  [{res['SALCOM Lookup']}] {t} @ {c or '-'} in {l or '-'} -> "
                  f"base50={res.get('SALCOM Base Salary (50th)')} "
                  f"family={res.get('SALCOM Job Family')} level={res.get('SALCOM Job Level')}")
    except SalcomError as e:
        print(f"ERROR: {e} -- writing what was collected so far.")

    for col in OUT_COLUMNS:
        df[col] = None
    for i, (t, c, l) in enumerate(rows):
        for col, val in results.get((t.lower(), c.lower(), l.lower()), {}).items():
            df.at[df.index[i], col] = val

    # Next to the input file, so results never end up in a different folder from it.
    out = args.out or str(Path(args.input).with_name(f"salcom_salary_results__{Path(args.input).stem}.xlsx"))
    try:
        df.to_excel(out, index=False)
    except PermissionError:
        sys.exit(f"\nCalls this run: {budget['used']}/{args.max_calls}.\nERROR: can't write {out} "
                 "-- is it open in Excel? Close it and re-run; every priced lookup is "
                 "cached, so the re-run makes no new calls.")
    print(f"\nCalls this run: {budget['used']}/{args.max_calls}. Wrote {out}")
    if budget["used"] >= budget["max"]:
        print("Call cap reached -- some rows may be 'skipped'. Re-run with a higher "
              "--max-calls; cached lookups won't be repeated.")


if __name__ == "__main__":
    main()

"""
zr_fill_salaries.py
-------------------
OpenWeb Ninja -- Real-Time ZipRecruiter Data -- salary estimates for a cohort
workbook. Kept SEPARATE from own_fill_salaries.py (the Glassdoor-sourced
OpenWeb Ninja endpoints) so each source can be checked for accuracy on its
own before anything is combined. Never reads or writes the OWN / O*NET /
Salary.com / BLS columns.

Endpoint: GET https://api.openwebninja.com/realtime-ziprecruiter-data/estimated-salary
    job_title  (required)
    location   (optional) US state / Canadian province / country, spelled out
               in full. Cities and two-letter codes are a 400 error --
               ZipRecruiter only publishes state and national pages.
There is NO company parameter, so unlike own_fill_salaries.py this is a
title + location lookup only; Current Company is not used.

Lookup per row (Current Title + Location), same location rules as the other
salary scripts (location_utils.location_scopes):
    city or state on the row -> that state, then national
    blank / Remote           -> Virginia, then national
    foreign / unrecognized   -> not priced
For each level, the exact title first, then up to 2 title_utils variants
(a variant's answer is accepted only at >= MIN_SIMILARITY to OUR title).
A 404 means ZipRecruiter has no page for that title (or title + state) and
the next level is tried.

Figures are ANNUAL TOTAL PAY (the API always returns salary_period YEAR;
ZipRecruiter publishes no base-vs-additional split). Percentiles:
    ZR Min Salary = 10th, ZR P25, ZR Median Salary = the real median,
    ZR P75, ZR Max Salary = 90th, ZR Average Salary = the mean.
Use the median, not the average: ZipRecruiter's own "median" label is the
mean (see the API docs), and the API corrects it.

INPUT (Excel): any workbook with Current Title / Location
OUTPUT (Excel): a NEW file next to the input, zr_salary_results__<input>.xlsx --
    the input rows plus the ZR columns. The input file is not modified.

COST: 1 OpenWeb Ninja request per non-cached call. Calls are capped by
--max-calls (default 10). Use --dry-run first to see how many lookups a
file needs without calling the API.

Every raw response is written to zr_raw/ BEFORE parsing. Answers (200 and
404 "no page") are cached in zr_salary_cache.json keyed by params, so a
re-run never pays twice for the same query. Errors (400, 429, 5xx,
network) are not cached and retry next run.

USAGE:
    python zr_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_7.0.xlsx" --dry-run
    python zr_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_7.0.xlsx" --max-calls 20

Requires OPENWEBNINJA_API_KEY in a .env file (or shell env).
"""

import argparse
import hashlib
import json
import os
import sys
from datetime import datetime
from pathlib import Path

import pandas as pd
import requests

from location_utils import STATES, location_scopes, normalize
from title_utils import MIN_SIMILARITY, is_internship, is_volunteer, title_similarity, title_variants

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    print("Note: python-dotenv not installed (pip install python-dotenv); "
          "reading OPENWEBNINJA_API_KEY from the shell environment only.")

URL = "https://api.openwebninja.com/realtime-ziprecruiter-data/estimated-salary"
CACHE_FILE = "zr_salary_cache.json"
RAW_DIR = "zr_raw"

# Full state names as ZipRecruiter spells them ("District of Columbia", not
# str.title()'s "District Of Columbia").
STATE_NAMES = {code: " ".join(w if w in ("of", "and") else w.capitalize()
                              for w in name.lower().split())
               for name, code in STATES.items()}

# API field -> output column. Order here is the column order in the output file.
SALARY_FIELDS = {
    "min_salary": "ZR Min Salary",              # 10th percentile
    "ziprecruiter_p25_salary": "ZR P25 Salary",
    "median_salary": "ZR Median Salary",
    "ziprecruiter_p75_salary": "ZR P75 Salary",
    "max_salary": "ZR Max Salary",              # 90th percentile
    "ziprecruiter_average_salary": "ZR Average Salary",
}
RESULT_FIELDS = [
    *SALARY_FIELDS.values(),
    "ZR Salary Period", "ZR Currency", "ZR Open Listings", "ZR Updated",
    "ZR Matched Title", "ZR Matched Location", "ZR Page Level", "ZR Page",
    "ZR Query Title", "ZR Title Similarity", "ZR Location Basis",
]
ZR_COLUMNS = [*RESULT_FIELDS, "ZR Row Salary", "ZR Row Salary Source", "ZR Lookup", "ZR Note"]


def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2, ensure_ascii=False)


def cache_key(params):
    return json.dumps({k: v.lower() for k, v in sorted(params.items())}, ensure_ascii=False)


class CallBudget:
    def __init__(self, max_calls):
        self.max_calls = max_calls
        self.used = 0
        self.blocked = False  # set on HTTP 429 (quota / rate limit), as in own_fill_salaries.py

    @property
    def exhausted(self):
        return self.blocked or self.used >= self.max_calls


def get_estimated_salary(api_key, job_title, location=None, timeout=30):
    """One call. Returns (status, body); status 0 = network error."""
    params = {"job_title": job_title}
    if location:
        params["location"] = location
    try:
        resp = requests.get(URL, headers={"x-api-key": api_key}, params=params, timeout=timeout)
    except requests.RequestException as e:
        return 0, {"error": str(e)}
    try:
        body = resp.json()
    except ValueError:
        body = {"raw_text": resp.text}
    return resp.status_code, body


def lookup(api_key, params, cache, budget, raw_dir):
    """Return (status, body) from cache, or from one API call if budget allows.
    Returns (None, None) if the budget is exhausted."""
    key = cache_key(params)
    if key in cache:
        return cache[key]["status"], cache[key]["body"]
    if budget.exhausted:
        return None, None

    status, body = get_estimated_salary(api_key, params["job_title"], params.get("location"))
    budget.used += 1

    # Raw log first -- if the parser below is wrong we re-parse from here.
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    digest = hashlib.sha1(key.encode("utf-8")).hexdigest()[:10]
    raw_path = raw_dir / f"{stamp}_estimated-salary_{digest}.json"
    raw_path.write_text(json.dumps({"endpoint": "estimated-salary", "params": params,
                                    "status": status, "body": body},
                                   indent=2, ensure_ascii=False), encoding="utf-8")

    # 200 = figures, 404 = ZipRecruiter has no page for this title/state: both
    # are real answers. Anything else (400, 429, 5xx, network) retries next run.
    if status in (200, 404):
        cache[key] = {"status": status, "body": body, "raw_file": raw_path.name}
        save_cache(cache)
    return status, body


def first_record(body):
    if not isinstance(body, dict):
        return None
    data = body.get("data")
    if isinstance(data, dict):
        data = [data]
    if isinstance(data, list):
        return next((d for d in data if isinstance(d, dict) and d), None)
    return None


def parse_record(rec, query_title, similarity, basis):
    return {
        **{col: rec.get(field) for field, col in SALARY_FIELDS.items()},
        "ZR Salary Period": rec.get("salary_period"),
        "ZR Currency": rec.get("salary_currency"),
        "ZR Open Listings": rec.get("ziprecruiter_total_listings"),
        "ZR Updated": rec.get("ziprecruiter_salaries_updated_at_text") or rec.get("salaries_updated_at"),
        "ZR Matched Title": rec.get("job_title"),
        "ZR Matched Location": rec.get("location"),
        "ZR Page Level": rec.get("ziprecruiter_location_granularity"),
        "ZR Page": rec.get("publisher_link"),
        "ZR Query Title": query_title,
        "ZR Title Similarity": similarity,
        "ZR Location Basis": basis,
    }


def zr_locations(location):
    """(basis, location text) levels. ZipRecruiter has no city pages, so a
    city row is searched at its STATE, then national."""
    out = []
    for basis, city, state in location_scopes(location):
        if basis == "city":
            out.append((f"state ({state}, from city {city})", STATE_NAMES.get(state, state)))
            out.append(("national", None))
        elif state:
            out.append((basis, STATE_NAMES.get(state, state)))
        else:
            out.append((basis, None))  # no location param = national figure
    return out


def resolve_row(api_key, title, location, cache, budget, raw_dir):
    if is_internship(title):
        return {"ZR Lookup": "skipped: internship (not counted)"}
    levels = zr_locations(location)
    if not levels:
        return {"ZR Lookup": "bad-location",
                "ZR Note": f"Couldn't use location {location!r} -- not sent"}

    titles = [title, *title_variants(title)]
    notes = []
    not_run = False
    errored = False  # a 503 / network error: that lookup wasn't really answered
    for basis, loc_text in levels:
        for t in titles:
            params = {"job_title": t}
            if loc_text:
                params["location"] = loc_text
            status, body = lookup(api_key, params, cache, budget, raw_dir)
            if status is None or status == 429:
                if status == 429:
                    budget.blocked = True
                not_run = True
                why = "quota refused (HTTP 429)" if budget.blocked else "call limit"
                notes.append(f"'{t}' @ {basis}: not searched ({why})")
                continue
            if status == 404:
                notes.append(f"'{t}' @ {basis}: no ZipRecruiter page")
                continue
            if status != 200:
                errored = True
                notes.append(f"'{t}' @ {basis}: HTTP {status}")
                continue
            rec = first_record(body)
            if not rec:
                notes.append(f"'{t}' @ {basis}: empty answer")
                continue
            sim = title_similarity(title, rec.get("job_title"))
            if t != title and sim < MIN_SIMILARITY:
                notes.append(f"rejected '{t}' -> matched '{rec.get('job_title')}' "
                             f"(similarity {sim:.0%} < {MIN_SIMILARITY:.0%})")
                continue
            out = parse_record(rec, t, sim, basis)
            out["ZR Row Salary"] = out["ZR Median Salary"]
            out["ZR Row Salary Source"] = f"ZipRecruiter ({basis})"
            # An earlier (more local) level that errored may still have a page:
            # the error isn't cached, so the next run tries it again first.
            out["ZR Lookup"] = "found -- earlier level errored, retry" if errored else "found"
            out["ZR Note"] = "; ".join(notes) or None
            return out

    if not_run:
        lookup_status = ("skipped -- quota refused (HTTP 429)" if budget.blocked
                         else "skipped -- call limit reached")
    elif errored:
        lookup_status = "error -- retry next run"
    else:
        lookup_status = "no-data"
    return {"ZR Lookup": lookup_status, "ZR Note": "; ".join(notes) or None}


def retry_with_clean_titles(api_key, df, rows, unique, results, args, cache, budget, raw_dir):
    """Same rule as own_fill_salaries.py (decided 2026-11-10): a no-data row gets
    ONE more try under the standard title from title_cleanup.py; still nothing
    -> blank, reason in ZR Note. Not-a-salaried-job titles aren't retried.

    Cleanup answers are keyed by title + company, and a ZR row is keyed by title +
    location, so the company/industry of the FIRST row with that title + location
    is used -- which hits the answers the Glassdoor run already cached."""
    from title_cleanup import clean_titles, lookup_key

    context = {}
    for i, (t, l) in enumerate(rows):
        r = df.iloc[i]
        context.setdefault((t.lower(), l.lower()),
                           (normalize(r.get(args.company_col)), normalize(r.get(args.industry_col))))
    no_data = [k for k in unique if results[(k[0].lower(), k[1].lower())]["ZR Lookup"] == "no-data"]
    if not no_data:
        return
    items = [(t, *context[(t.lower(), l.lower())]) for t, l in no_data]
    answers, used, notes = clean_titles(items, args.max_claude_requests)
    print(f"\nTitle cleanup: {len(no_data)} no-data combos, Claude requests this run: {used}")
    for n in notes:
        print(f"  ! {n}")

    for (t, l), (_, company, _) in zip(no_data, items):
        key = (t.lower(), l.lower())
        res = results[key]
        ans = answers.get(lookup_key(t, company))
        if not ans:
            res["ZR Lookup"] = "no-data -- title not cleaned yet"
            continue
        if not ans["salaried_job"] or not ans["standard_title"]:
            res["ZR Lookup"] = "no-data -- not a salaried role"
            res["ZR Note"] = f"Claude: {ans['reason']}"
            continue
        std = ans["standard_title"]
        why = f"title cleaned '{t}' -> '{std}' (Claude: {ans['reason']})"
        if std.lower() == t.lower():
            res["ZR Note"] = f"{res.get('ZR Note') or ''}; title already standard".lstrip("; ")
            continue
        if is_internship(std):  # e.g. "Extern" -> "Intern": internships aren't counted
            res["ZR Lookup"] = "skipped: internship (not counted)"
            res["ZR Note"] = why
            continue
        new = resolve_row(api_key, std, l, cache, budget, raw_dir)
        if new["ZR Lookup"].startswith("found"):
            new["ZR Lookup"] += " (cleaned title)"
            new["ZR Note"] = "; ".join(x for x in (why, new.get("ZR Note")) if x)
            results[key] = new
        elif new["ZR Lookup"].startswith(("skipped", "error")):
            res["ZR Lookup"] = f"no-data -- cleaned title {new['ZR Lookup']}"
            res["ZR Note"] = why
        else:
            res["ZR Note"] = f"{why}; no ZipRecruiter page for either title"
        print(f"  [{results[key]['ZR Lookup']}] {t} -> {std} in {l or '-'} -> "
              f"{results[key].get('ZR Row Salary')}")


def main():
    # Windows consoles default to cp1252 and crash on names like "Mason University – Costello".
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="OpenWeb Ninja ZipRecruiter salary estimates for a cohort workbook.")
    ap.add_argument("input", help="Cohort workbook (.xlsx)")
    ap.add_argument("--sheet", default=0, help="Sheet name (default: first sheet)")
    ap.add_argument("--title-col", default="Current Title")
    ap.add_argument("--location-col", default="Location")
    ap.add_argument("--max-calls", type=int, default=10,
                    help="Hard cap on billed API calls this run (cached lookups are free). Default 10.")
    ap.add_argument("--dry-run", action="store_true",
                    help="Report how many lookups are needed; make no API calls.")
    ap.add_argument("--clean-titles", action="store_true",
                    help="For no-data rows, retry under the Claude-standardized title (title_cleanup.py).")
    ap.add_argument("--max-claude-requests", type=int, default=15,
                    help="Cap on Claude requests for --clean-titles (40 titles each). Default 15.")
    ap.add_argument("--company-col", default="Current Company",
                    help="Context for --clean-titles only; ZipRecruiter itself has no company search.")
    ap.add_argument("--industry-col", default="Employer Industry",
                    help="Context for --clean-titles only.")
    ap.add_argument("--job-type-col", default="Job Type",
                    help="Rows whose Job Type is 'Volunteer' are skipped (not counted)")
    ap.add_argument("--out", help="Output file (default zr_salary_results__<input>.xlsx next to the input)")
    args = ap.parse_args()

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    for col in (args.title_col, args.location_col):
        if col not in df.columns:
            sys.exit(f"ERROR: column {col!r} not in sheet. Columns: {list(df.columns)}")

    rows = [(normalize(r[args.title_col]), normalize(r[args.location_col])) for _, r in df.iterrows()]
    # Volunteers (Job Type column) aren't counted, like internships -- no lookup, salary blank.
    vol = [is_volunteer(r.get(args.job_type_col)) for _, r in df.iterrows()]
    if args.job_type_col not in df.columns:
        print(f"NOTE: no {args.job_type_col!r} column -- volunteer rows can't be skipped.")
    unique = list({tuple(x.lower() for x in k): k for k, v in zip(rows, vol) if k[0] and not v}.values())
    unique.sort(key=lambda k: tuple(x.lower() for x in k))

    print(f"{len(df)} rows, {sum(1 for r in rows if r[0])} with a title, "
          f"{len(unique)} unique title/location combos.")

    if args.dry_run:
        worst = 0
        for t, l in unique:
            if is_internship(t):
                print(f"  - {t!r}: SKIP (internship, not counted)")
                continue
            levels = zr_locations(l)
            titles = [t, *title_variants(t)]
            worst += len(titles) * len(levels)
            where = (" -> ".join(f"{b} [{x or 'no location'}]" for b, x in levels)
                     if levels else f"BAD LOCATION {l!r}")
            extra = f" | retry titles: {titles[1:]}" if len(titles) > 1 else ""
            print(f"  - {t!r}: {where}{extra}")
        print(f"Worst case: {worst} calls before caching (per location level, per title tried). "
              f"--max-calls is {args.max_calls}.")
        return

    api_key = (os.environ.get("OPENWEBNINJA_API_KEY") or "").strip()
    if not api_key:
        sys.exit("ERROR: OPENWEBNINJA_API_KEY not found. Add it to your .env file.")

    raw_dir = Path(RAW_DIR)
    raw_dir.mkdir(exist_ok=True)
    budget = CallBudget(args.max_calls)
    cache = load_cache()

    results = {}
    for t, l in unique:
        res = resolve_row(api_key, t, l, cache, budget, raw_dir)
        results[(t.lower(), l.lower())] = res
        print(f"  [{res['ZR Lookup']}] {t} in {l or '-'} -> "
              f"{res.get('ZR Row Salary')} {res.get('ZR Row Salary Source') or ''}")

    if args.clean_titles:
        retry_with_clean_titles(api_key, df, rows, unique, results, args, cache, budget, raw_dir)

    for col in ZR_COLUMNS:
        df[col] = None
    for i, (t, l) in enumerate(rows):
        if not t:
            continue
        if vol[i]:
            df.at[df.index[i], "ZR Lookup"] = "skipped: volunteer (not counted)"
            continue
        for col, val in results.get((t.lower(), l.lower()), {}).items():
            df.at[df.index[i], col] = val

    out = args.out or str(Path(args.input).with_name(f"zr_salary_results__{Path(args.input).stem}.xlsx"))
    try:
        df.to_excel(out, index=False)
    except PermissionError:
        sys.exit(f"\nERROR: can't write {out} -- is it open in Excel? Close it and re-run. "
                 f"Calls this run: {budget.used}; every answered lookup is cached, so the "
                 "re-run won't pay for them again.")
    print(f"\nBilled calls this run: {budget.used}/{args.max_calls}. Wrote {out}")
    if budget.blocked:
        print("STOPPED EARLY: OpenWeb Ninja returned HTTP 429 (Too Many Requests) -- the plan's "
              "quota or rate limit. Remaining rows are 'skipped'. Re-run after it resets; "
              "answered lookups are cached.")
    elif budget.exhausted:
        print("Call cap reached -- some rows are 'skipped'. Re-run with a higher "
              "--max-calls; cached lookups won't be re-billed.")


if __name__ == "__main__":
    main()

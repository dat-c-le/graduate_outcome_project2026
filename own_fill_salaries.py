"""
own_fill_salaries.py
--------------------
OpenWeb Ninja (Glassdoor-sourced) salary estimates for a cohort workbook.
Kept deliberately SEPARATE from the O*NET scripts (onet_match_titles.py /
onet_fill_salaries.py) so each source can be checked for accuracy on its
own before anything is combined. This script never reads or writes the
O*NET columns.

Lookup per row (Current Title + Current Company + Location):
    1. /company-job-salary  -- title + company + location
    2. /job-salary          -- title + location, only if step 1 returned no
                               data (or the row has no company)
The "OWN Lookup" column records which one produced the number
(company / general / no-data / error), and "OWN Matched Title" /
"OWN Matched Location" show what Glassdoor actually resolved the query to
-- check those against the input before trusting a figure.

Salary period is reported as-is ("OWN Salary Period"). Nothing is
converted from hourly/monthly to annual -- a silent conversion would hide
exactly the kind of mismatch this script is meant to surface.

INPUT (Excel): any workbook with Current Title / Current Company / Location
OUTPUT (Excel): a NEW file (default own_salary_results__<input>.xlsx) --
    the input rows plus the OWN columns. The input file is not modified.

COST: every non-cached lookup spends OpenWeb Ninja quota. Calls are capped
by --max-calls (default 10). Use --dry-run first to see how many unique
lookups a file needs without calling the API.

Every raw response is written to own_raw/ BEFORE parsing, and results are
cached in own_salary_cache.json keyed by endpoint + params, so a re-run
never pays twice for the same query.

USAGE:
    python own_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_5.0.xlsx" --dry-run
    python own_fill_salaries.py "PDL_B1_Enriched_Results__20_Records_5.0.xlsx" --max-calls 20
    python own_fill_salaries.py "PDL Testing/Compilation of 2024 - 2026 Database.xlsx" \
        --sheet "Compiled Graduates" --experience LESS_THAN_ONE --max-calls 30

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

from location_utils import STATES, foreign_country, location_scopes, normalize
from OpenWebNinja import EXPERIENCE_LEVELS, LOCATION_TYPES, get_salary
from title_utils import MIN_SIMILARITY, is_internship, is_volunteer, title_similarity, title_variants

STATE_NAMES = {code: name.title() for name, code in STATES.items()}

CACHE_FILE = "own_salary_cache.json"
RAW_DIR = "own_raw"

# API field -> output column. Order here is the column order in the output file.
SALARY_FIELDS = {
    "min_salary": "OWN Min Salary",
    "max_salary": "OWN Max Salary",
    "median_salary": "OWN Median Salary",
    "min_base_salary": "OWN Min Base Salary",
    "max_base_salary": "OWN Max Base Salary",
    "median_base_salary": "OWN Median Base Salary",
    "min_additional_pay": "OWN Min Additional Pay",
    "max_additional_pay": "OWN Max Additional Pay",
    "median_additional_pay": "OWN Median Additional Pay",
}

# One set of result columns (decided 2026-10-07): holds whichever search was
# used -- company or general -- and "OWN Row Salary Source" says which one
# ("company (city|state|national)" or "general (...)"). An earlier version kept
# a separate Company set and General set, which left half the columns empty.
RESULT_FIELDS = [
    *SALARY_FIELDS.values(),
    "OWN Salary Period", "OWN Currency", "OWN FX Rate", "OWN Salary Count", "OWN Confidence",
    "OWN Matched Title", "OWN Matched Location",
    "OWN Query Title", "OWN Title Similarity", "OWN Location Basis",
]
OWN_COLUMNS = [
    *RESULT_FIELDS,
    # The row's salary (= OWN Median Salary of the result used) and its source.
    "OWN Row Salary", "OWN Row Salary Source",
    "OWN Lookup", "OWN Note", "OWN Experience Bucket",
]
# --compact (decided 2026-11-09): total + base pay min/median/max and the columns
# needed to check each figure. OWN has no 25th/75th percentile; median = 50th.
COMPACT_COLUMNS = [
    "OWN Min Salary", "OWN Median Salary", "OWN Max Salary",
    "OWN Min Base Salary", "OWN Median Base Salary", "OWN Max Base Salary",
    "OWN Row Salary Source", "OWN Matched Title", "OWN Matched Location",
    "OWN Lookup", "OWN Note",
    "OWN Currency", "OWN FX Rate",  # added 2026-11-10 with foreign locations
    "OWN Query Title",  # added 2026-11-10: shows the cleaned title (--clean-titles)
]


def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2, ensure_ascii=False)


def cache_key(endpoint, params):
    return endpoint + "|" + json.dumps(
        {k: v.lower() if isinstance(v, str) else v for k, v in sorted(params.items())},
        ensure_ascii=False)


class CallBudget:
    def __init__(self, max_calls):
        self.max_calls = max_calls
        self.used = 0
        # Set on the first HTTP 429. Observed 2026-10-06: after ~33 calls every
        # request got 429 "Too Many Requests", still 45 min later -- i.e. the
        # plan's quota, not a burst limit. Keep calling and every row 429s.
        self.blocked = False

    @property
    def exhausted(self):
        return self.blocked or self.used >= self.max_calls


def lookup(api_key, endpoint, params, cache, budget, raw_dir):
    """Return (status, body) from cache, or from one API call if budget allows.
    Returns (None, None) if the budget is exhausted."""
    key = cache_key(endpoint, params)
    if key in cache:
        return cache[key]["status"], cache[key]["body"]
    if budget.exhausted:
        return None, None

    status, body = get_salary(
        api_key,
        job_title=params["job_title"],
        location=params.get("location"),
        company=params.get("company"),
        location_type=params["location_type"],
        years_of_experience=params["years_of_experience"],
    )
    budget.used += 1

    # Raw log first -- if the parser below is wrong we re-parse from here.
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    digest = hashlib.sha1(key.encode("utf-8")).hexdigest()[:10]
    raw_path = raw_dir / f"{stamp}_{endpoint}_{digest}.json"
    raw_path.write_text(json.dumps({"endpoint": endpoint, "params": params,
                                    "status": status, "body": body},
                                   indent=2, ensure_ascii=False), encoding="utf-8")

    # Only cache real answers; errors (auth, rate limit, network) should retry next run.
    if status == 200:
        cache[key] = {"status": status, "body": body, "raw_file": raw_path.name}
        save_cache(cache)
    return status, body


def first_record(body):
    if not isinstance(body, dict):
        return None
    # Only a dict is a salary record. The company endpoint has been seen to
    # return e.g. {"data": ["3"]} for an unrecognized company -- treat as no data.
    data = body.get("data")
    if isinstance(data, dict):
        data = [data]
    if isinstance(data, list):
        return next((d for d in data if isinstance(d, dict) and d), None)
    return None


# Non-annual pay is converted to annual (decided 2026-10-06), replacing the
# original values; "OWN ... Salary Period" then reads e.g. "YEAR (converted
# from HOUR)". Raw responses in own_raw/ and the cache keep the originals.
ANNUAL_MULTIPLIER = {"YEAR": 1, "MONTH": 12, "WEEK": 52, "DAY": 260, "HOUR": 2080}


def to_annual(value, period):
    mult = ANNUAL_MULTIPLIER.get((period or "").upper())
    if value is None or mult is None:
        return value
    try:
        return round(float(value) * mult, 2)
    except (TypeError, ValueError):
        return value


# Non-USD figures are converted to USD (decided 2026-11-10) at ONE fixed set of
# rates, fetched on first need and kept in FX_FILE so every re-run uses the same
# rates. "OWN Currency" keeps the original currency and "OWN FX Rate" the rate
# used (local units per 1 USD). Delete FX_FILE to refresh the rates.
FX_FILE = "own_fx_rates.json"
FX_URL = "https://open.er-api.com/v6/latest/USD"
_fx = None


def fx_rates():
    global _fx
    if _fx is None:
        if os.path.exists(FX_FILE):
            with open(FX_FILE, encoding="utf-8") as f:
                _fx = json.load(f)
        else:
            resp = requests.get(FX_URL, timeout=30)
            resp.raise_for_status()
            body = resp.json()
            _fx = {"source": FX_URL, "date": body.get("time_last_update_utc"),
                   "rates": body["rates"]}
            with open(FX_FILE, "w", encoding="utf-8") as f:
                json.dump(_fx, f, indent=2)
    return _fx


def usd_rate(currency):
    """Local units per 1 USD: 1 for USD, None if there's no rate for it."""
    cur = (currency or "USD").upper()
    return 1 if cur == "USD" else fx_rates()["rates"].get(cur)


def to_usd(value, rate):
    # No rate -> blank, never a local-currency figure in the USD columns.
    if value is None or not rate:
        return None
    try:
        return round(float(value) / rate, 2)
    except (TypeError, ValueError):
        return None


def parse_record(rec, which, query_title, similarity, basis):
    """One API record -> the OWN result columns, in annual pay (USD). `which`
    (Company/General) is reported via OWN Row Salary Source, not the columns."""
    period = (rec.get("salary_period") or "").upper()
    if period in ANNUAL_MULTIPLIER and period != "YEAR":
        period_label = f"YEAR (converted from {period})"
    else:
        period_label = rec.get("salary_period")  # YEAR, or an unknown period left as-is
    currency = (rec.get("salary_currency") or "USD").upper()
    rate = usd_rate(currency)
    if currency == "USD":
        currency_label, rate_label = rec.get("salary_currency"), None
    elif rate:
        currency_label = f"USD (converted from {currency})"
        rate_label = f"{rate} {currency} per USD, {fx_rates()['date']}"
    else:
        currency_label, rate_label = f"{currency} -- no USD rate, salaries left blank", None
    out = {
        **{col: to_usd(to_annual(rec.get(field), period), rate)
           for field, col in SALARY_FIELDS.items()},
        "OWN Salary Period": period_label,
        "OWN Currency": currency_label,
        "OWN FX Rate": rate_label,
        "OWN Salary Count": rec.get("salary_count"),
        "OWN Confidence": rec.get("confidence"),
        "OWN Matched Title": rec.get("job_title"),
        "OWN Matched Location": rec.get("location"),
        "OWN Query Title": query_title,
        "OWN Title Similarity": similarity,
        "OWN Location Basis": basis,
    }
    return out


def is_foreign(location):
    """Not a US place under the shared location rules (blank/Remote count as US)."""
    loc = normalize(location)
    return bool(loc) and not location_scopes(loc) and loc.lower() not in US_NAMES


US_NAMES = ("united states", "united states of america", "usa", "us")


def own_locations(location):
    """GENERAL search levels (basis, location text), from the shared location
    rules. A row with a city keeps its ORIGINAL text so earlier cached lookups
    still hit.

    Decided 2026-11-10: a location outside the US is searched too instead of
    being skipped as bad-location -- its text as-is, then its COUNTRY
    (location_utils.foreign_country), the level Glassdoor actually answers
    abroad. A bare "United States" is the national level."""
    if normalize(location).lower() in US_NAMES:
        return [("national", "United States")]
    if is_foreign(location):
        levels = [("foreign city", normalize(location))]
        country = foreign_country(location)
        if country and country.lower() != normalize(location).lower():
            levels.append((f"foreign country ({country})", country))
        return levels
    out = []
    for basis, city, state in location_scopes(location):
        if basis == "city":
            out.append((basis, normalize(location)))
        elif state:
            out.append((basis, STATE_NAMES.get(state, state)))
        else:
            out.append((basis, "United States"))
    return out


def company_locations(location):
    """COMPANY search levels. Decided 2026-10-07: the company search sends NO
    location (same as OpenWeb Ninja's playground) -- if the company + title is
    found, location is ignored. Location only matters for the GENERAL search,
    which runs when the company isn't found.

    Why: searching the company city -> state -> US and stopping at the first
    hit picked Wegmans "Team Leader" @ Sterling, VA (1 salary, median $52,104)
    over the US-wide figure Glassdoor shows (320 salaries, median ~$48,506)."""
    return [("any location", None)] if own_locations(location) else []


def resolve_row(api_key, title, company, location, args, cache, budget, raw_dir):
    """Decided 2026-10-06:
      1. COMPANY first -- for each title version (exact, then up to 2 variants
         from title_utils): company + title, NO location (2026-10-07).
      2. GENERAL (no company) ONLY if no company search found a salary:
         for each title version, @ city/state -> @ national.
      3. If a company search could NOT run (HTTP 429 quota, or our
         --max-calls limit), the general search still runs and the row is
         flagged "company not searched yet"; a later run fills the company
         columns, and the company figure then becomes the row salary.
    OWN Row Salary = company median if found (any level, even US-wide), else
    the general median. A variant title's result is accepted only at
    >= MIN_SIMILARITY to OUR title."""
    if is_internship(title):
        return {"OWN Lookup": "skipped: internship (not counted)"}
    general_levels = own_locations(location)
    if not general_levels:
        return {"OWN Lookup": "bad-location",
                "OWN Note": f"Couldn't use location {location!r} -- not sent"}

    titles = [title, *title_variants(title)]
    notes = []

    def search(which, endpoint, levels, extra):
        """Returns (result columns or None, whether any attempt couldn't run)."""
        not_run = False
        for t in titles:
            for basis, loc_text in levels:
                params = {"job_title": t, "location_type": args.location_type,
                          "years_of_experience": args.experience, **extra}
                if loc_text:  # company search sends no location
                    params["location"] = loc_text
                status, body = lookup(api_key, endpoint, params, cache, budget, raw_dir)
                if status is None or status == 429:
                    # Can't call (call limit / quota). Keep going: a later
                    # attempt may already be cached.
                    if status == 429:
                        budget.blocked = True
                    not_run = True
                    why = "quota refused (HTTP 429)" if budget.blocked else "call limit"
                    notes.append(f"{which} '{t}' @ {basis}: not searched ({why})")
                    continue
                if status != 200:
                    notes.append(f"{which} '{t}' @ {basis}: HTTP {status}")
                    continue
                rec = first_record(body)
                if not rec:
                    continue
                if basis.startswith("foreign") and (rec.get("salary_currency") or "").upper() == "USD":
                    # Glassdoor resolved a foreign place to a same-named US place
                    # (2026-11-10: Stockholm -> Stockholm, ME; Zürich -> Lake
                    # Zurich, IL; berlin -> Berlin, CT; Lebanon -> Lebanon, TN).
                    # Fall through to the country level, or no data.
                    notes.append(f"{which}: rejected '{t}' @ {loc_text} -> matched US place "
                                 f"'{rec.get('location')}'")
                    continue
                sim = title_similarity(title, rec.get("job_title"))
                if t != title and sim < MIN_SIMILARITY:
                    notes.append(f"{which}: rejected '{t}' -> matched '{rec.get('job_title')}' "
                                 f"(similarity {sim:.0%} < {MIN_SIMILARITY:.0%})")
                    continue
                return parse_record(rec, which, t, sim, basis), not_run
        return None, not_run

    company_result, company_not_searched = None, False
    if company:
        company_result, company_not_searched = search(
            "Company", "company-job-salary", company_locations(location), {"company": company})

    general_result, general_not_searched = None, False
    if company_result is None:
        general_result, general_not_searched = search("General", "job-salary", general_levels, {})

    out = {**(company_result or {}), **(general_result or {})}
    if company_result:
        out["OWN Row Salary"] = company_result.get("OWN Median Salary")
        out["OWN Row Salary Source"] = f"company ({company_result.get('OWN Location Basis')})"
        out["OWN Lookup"] = "company"
    elif general_result:
        out["OWN Row Salary"] = general_result.get("OWN Median Salary")
        out["OWN Row Salary Source"] = f"general ({general_result.get('OWN Location Basis')})"
        if company_not_searched:
            out["OWN Lookup"] = "general -- company not searched yet"
        else:
            out["OWN Lookup"] = "general" if company else "general (no company on row)"
    elif company_not_searched or general_not_searched:
        out["OWN Lookup"] = ("skipped -- quota refused (HTTP 429)" if budget.blocked
                             else "skipped -- call limit reached")
    else:
        out["OWN Lookup"] = "no-data"
        notes.append(f"no data for {titles}, with or without company")
    if out.get("OWN Row Salary Source") and is_foreign(location):
        # Flag so foreign rows can be filtered out of US comparisons.
        out["OWN Row Salary Source"] += " [foreign location]"
    out["OWN Note"] = "; ".join(notes) or None
    return out


FOUND = ("company", "general")


def retry_with_clean_titles(api_key, df, rows, unique, results, args, cache, budget, raw_dir):
    """Decided 2026-11-10: a no-data row gets ONE more try under the standard
    title Claude gives it (title_cleanup.py), same company-first search. Still
    nothing -> left blank, with the reason in OWN Note. A title Claude says is
    not a salaried job (volunteer, own business, a region...) is not retried.
    No other fallback source is used for these rows (no BLS fill)."""
    from title_cleanup import clean_titles, lookup_key

    industry = {}
    if args.industry_col in df.columns:
        for key, ind in zip(rows, df[args.industry_col]):
            industry.setdefault(tuple(x.lower() for x in key[:2]), normalize(ind))
    no_data = [k for k in unique if results[tuple(x.lower() for x in k)]["OWN Lookup"] == "no-data"]
    if not no_data:
        return
    items = [(t, c, industry.get((t.lower(), c.lower()), "")) for t, c, _ in no_data]
    answers, used, notes = clean_titles(items, args.max_claude_requests)
    print(f"\nTitle cleanup: {len(no_data)} no-data combos, Claude requests this run: {used}")
    for n in notes:
        print(f"  ! {n}")

    for t, c, l in no_data:
        key = tuple(x.lower() for x in (t, c, l))
        ans = answers.get(lookup_key(t, c))
        res = results[key]
        if not ans:
            res["OWN Lookup"] = "no-data -- title not cleaned yet"
            continue
        if not ans["salaried_job"] or not ans["standard_title"]:
            res["OWN Lookup"] = "no-data -- not a salaried role"
            res["OWN Note"] = f"Claude: {ans['reason']}"
            continue
        std = ans["standard_title"]
        if std.lower() == t.lower():
            res["OWN Lookup"] = "no-data"
            res["OWN Note"] = (f"{res.get('OWN Note') or ''}; title already standard "
                               f"-- no Glassdoor page").lstrip("; ")
            continue
        why = f"title cleaned '{t}' -> '{std}' (Claude: {ans['reason']})"
        if is_internship(std):  # e.g. "Extern" -> "Intern": internships aren't counted
            res["OWN Lookup"] = "skipped: internship (not counted)"
            res["OWN Note"] = why
            continue
        new = resolve_row(api_key, std, c, l, args, cache, budget, raw_dir)
        if new["OWN Lookup"].startswith(FOUND):
            new["OWN Lookup"] += " (cleaned title)"
            new["OWN Note"] = "; ".join(x for x in (why, new.get("OWN Note")) if x)
            new["OWN Experience Bucket"] = args.experience
            results[key] = new
        elif new["OWN Lookup"].startswith("skipped"):
            res["OWN Lookup"] = f"no-data -- cleaned title {new['OWN Lookup']}"
            res["OWN Note"] = why
        else:
            res["OWN Lookup"] = "no-data"
            res["OWN Note"] = f"{why}; no Glassdoor data for either title"
        print(f"  [{results[key]['OWN Lookup']}] {t} -> {std} @ {c or '-'} -> "
              f"{results[key].get('OWN Row Salary')}")


def main():
    # Windows consoles default to cp1252 and crash on names like "Mason University – Costello".
    sys.stdout.reconfigure(errors="replace")
    ap =argparse.ArgumentParser(description="OpenWeb Ninja salary estimates for a cohort workbook.")
    ap.add_argument("input", help="Cohort workbook (.xlsx)")
    ap.add_argument("--sheet", default=0, help="Sheet name (default: first sheet)")
    ap.add_argument("--title-col", default="Current Title")
    ap.add_argument("--company-col", default="Current Company")
    ap.add_argument("--location-col", default="Location")
    ap.add_argument("--experience", default="ALL", choices=EXPERIENCE_LEVELS, type=str.upper,
                    help="years_of_experience bucket applied to every row (default ALL)")
    ap.add_argument("--location-type", default="ANY", choices=LOCATION_TYPES, type=str.upper)
    ap.add_argument("--max-calls", type=int, default=10,
                    help="Hard cap on billed API calls this run (cached lookups are free). Default 10.")
    ap.add_argument("--dry-run", action="store_true",
                    help="Report how many lookups are needed; make no API calls.")
    ap.add_argument("--compact", action="store_true",
                    help="Add only total + base pay min/median/max and lookup/check columns.")
    ap.add_argument("--clean-titles", action="store_true",
                    help="For no-data rows, have Claude standardize the title and retry (title_cleanup.py).")
    ap.add_argument("--max-claude-requests", type=int, default=15,
                    help="Cap on Claude requests for --clean-titles (40 titles each). Default 15.")
    ap.add_argument("--industry-col", default="Employer Industry",
                    help="Context for --clean-titles (optional column).")
    ap.add_argument("--job-type-col", default="Job Type",
                    help="Rows whose Job Type is 'Volunteer' are skipped (not counted)")
    ap.add_argument("--out", help="Output file (default own_salary_results__<input>.xlsx)")
    args = ap.parse_args()

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    for col in (args.title_col, args.company_col, args.location_col):
        if col not in df.columns:
            sys.exit(f"ERROR: column {col!r} not in sheet. Columns: {list(df.columns)}")

    rows = [(normalize(r[args.title_col]), normalize(r[args.company_col]),
             normalize(r[args.location_col])) for _, r in df.iterrows()]
    # Volunteers (Job Type column) aren't counted, like internships -- no lookup, salary blank.
    vol = [is_volunteer(r.get(args.job_type_col)) for _, r in df.iterrows()]
    if args.job_type_col not in df.columns:
        print(f"NOTE: no {args.job_type_col!r} column -- volunteer rows can't be skipped.")
    unique = sorted({k for k, v in zip(rows, vol) if k[0] and not v}, key=lambda k: tuple(x.lower() for x in k))
    unique = list({tuple(x.lower() for x in k): k for k in unique}.values())

    cache = load_cache()
    print(f"{len(df)} rows, {sum(1 for r in rows if r[0])} with a title, "
          f"{len(unique)} unique title/company/location combos.")

    if args.dry_run:
        worst = 0
        for t, c, l in unique:
            if is_internship(t):
                print(f"  - {t!r}: SKIP (internship, not counted)")
                continue
            locs = own_locations(l)
            clocs = company_locations(l) if c else []
            titles = [t, *title_variants(t)]
            worst += len(titles) * (len(clocs) + len(locs)) if locs else 0
            where = ""
            if clocs:
                where += "company: " + " -> ".join(f"{bb} [{x}]" for bb, x in clocs) + " | "
            where += ("general: " + " -> ".join(f"{bb} [{x}]" for bb, x in locs)) if locs else f"BAD LOCATION {l!r}"
            extra = f" | retry titles: {titles[1:]}" if len(titles) > 1 else ""
            print(f"  - {t!r} @ {c or '(no company)'!r}: {where}{extra}")
        print(f"Worst case: {worst} calls before caching (company + general per location "
              f"level, per title tried). --max-calls is {args.max_calls}.")
        return

    api_key = (os.environ.get("OPENWEBNINJA_API_KEY") or "").strip()
    if not api_key:
        sys.exit("ERROR: OPENWEBNINJA_API_KEY not found. Add it to your .env file.")

    raw_dir = Path(RAW_DIR)
    raw_dir.mkdir(exist_ok=True)
    budget = CallBudget(args.max_calls)

    results = {}
    for t, c, l in unique:
        res = resolve_row(api_key, t, c, l, args, cache, budget, raw_dir)
        res["OWN Experience Bucket"] = args.experience
        results[tuple(x.lower() for x in (t, c, l))] = res
        print(f"  [{res['OWN Lookup']}] {t} @ {c or '-'} in {l or '-'} -> "
              f"{res.get('OWN Row Salary')} {res.get('OWN Row Salary Source') or ''}")

    if args.clean_titles:
        retry_with_clean_titles(api_key, df, rows, unique, results, args, cache, budget, raw_dir)

    out_columns = COMPACT_COLUMNS if args.compact else OWN_COLUMNS
    for col in out_columns:
        df[col] = None
    for i, key in enumerate(rows):
        if not key[0]:
            continue
        if vol[i]:
            if "OWN Lookup" in out_columns:
                df.at[df.index[i], "OWN Lookup"] = "skipped: volunteer (not counted)"
            continue
        for col, val in results.get(tuple(x.lower() for x in key), {}).items():
            if col in out_columns:
                df.at[df.index[i], col] = val

    # Next to the input file, so results never end up in a different folder from it.
    out = args.out or str(Path(args.input).with_name(f"own_salary_results__{Path(args.input).stem}.xlsx"))
    try:
        df.to_excel(out, index=False)
    except PermissionError:
        sys.exit(f"\nERROR: can't write {out} -- is it open in Excel? Close it and re-run. "
                 f"Calls this run: {budget.used}; every answered lookup is cached, so the "
                 "re-run won't pay for them again.")
    print(f"\nBilled calls this run: {budget.used}/{args.max_calls}. Wrote {out}")
    if budget.blocked:
        print("STOPPED EARLY: OpenWeb Ninja returned HTTP 429 (Too Many Requests) -- the plan's "
              "quota or rate limit. Remaining rows are 'skipped'. Check the dashboard, then "
              "re-run after it resets; answered lookups are cached.")
    elif budget.exhausted:
        print("Call cap reached -- some rows are 'skipped'. Re-run with a higher "
              "--max-calls; cached lookups won't be re-billed.")


if __name__ == "__main__":
    main()

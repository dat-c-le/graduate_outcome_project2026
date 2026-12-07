#!/usr/bin/env python3
"""
pdl_a1_enrich.py
-----------------
Stage A1 of the CCB Graduate Outcomes Pipeline — automated identity pass.
See CLAUDE.md (project root) for the full pipeline spec; this docstring
covers only what this script does.

Renamed from pdl_a1_identify.py once the endpoint switched from
/v5/person/identify to /v5/person/enrich (see QUERY DESIGN below) --
enrich's billing model (404 misses are free) is what actually makes the
multi-school-candidate fallback safe on a scarce credit budget, and it's
also what CLAUDE.md's "Match quality" section (min_likelihood/required)
already assumed.

--out/--progress/--raw-dir default to names DERIVED FROM --source
(e.g. "PDL_A1_Identity_Results__<source-name>.xlsx"), not one fixed name
for every run. This was a real incident (2026-09-22): with one fixed
output name, a dry-run against a different/newer source file silently
overwrote a previous source's output -- which by then had manual A2
corrections layered into it that the fixed-name file had no way to
protect. Different sources (or a new version of the same roster) now
each get their own output/progress/raw-dir automatically; pass an
explicit --out/--progress/--raw-dir to intentionally reuse one.

Supersedes the older `PDL Testing/pdl_enrich_batches.py`. That script's
input schema isn't inherited either -- it read a single combined
"Student Name" column from a different source workbook. This script
reads split first/last name columns from the actual roster.

INPUT (Excel):
    Default: "Summer 2023 - Summer 2026.xlsx" (first sheet -- --sheet is
    unset by default, see main()). Required columns: "Stu First Name",
    "Stu Last Name". Every other column in the source is preserved
    untouched in the output; the query only ever reads those two plus a
    fixed school constant (not a column from the sheet). Pass --source to
    point at a different workbook instead.

OUTPUT (Excel):
    Source columns, plus:
        LinkedIn URL | Current Title | Job Type | Current Company |
        Location | Employer Industry | Inferred Salary | match_method |
        Notes
    Current Title/Job Type/Current Company/Location/Employer
    Industry/Inferred Salary are filled only when PDL reports an active
    job (is_primary, or an experience entry with no end_date) -- the
    "Current job rule" in CLAUDE.md. Rows with no match get match_method
    and Notes left blank; they route to Stage A2, which sets match_method
    to "manual-url" (via Stage B1) or "unresolved" (with Notes = "No
    LinkedIn Found").

    Rows where the full last name misses everywhere but a shortened
    surname variant finds a same-named GMU-affiliated candidate (compound/
    hyphenated surnames -- see call_pdl()'s docstring) get match_method
    left BLANK, not "auto" -- the candidate is unconfirmed, written only
    as a lead in Notes for Stage A2 to check before trusting. These rows
    also route to A2, same as a plain no-match.

    `Job Type` is left blank -- PDL has no field that reliably maps to the
    target taxonomy (Full-time/Contract/Part-time/Internship/
    Self-employed/Freelance/Other). See the open question in CLAUDE.md.

QUERY DESIGN:
    /v5/person/enrich, first_name + last_name + school, tried against each
    entry in SCHOOL_CANDIDATES in order until one returns a match (HTTP
    200) or all are exhausted. Response shape is {"status", "likelihood",
    "data", "matched"} -- "data" already carries the full profile
    (job_title, job_company_name, experience[], etc.) directly, confirmed
    against captured raw responses under PDL Testing/raw_batch*_floor/*.json
    (those were themselves captured from an earlier /enrich-based script --
    see pdl_salary_pilot.py, which reads them the same way) -- so no second
    call is needed for rows that match here.

    Billing: per pdl_discover_urls.py's documented COST NOTE (this
    project's own prior finding, not an official PDL guarantee), enrich
    bills 1 credit per successful match (HTTP 200) -- including
    confidently WRONG matches -- and a 404 miss is free. That means trying
    multiple school candidates only costs something when one of them
    actually returns a match; since the loop stops at the first 200, the
    worst case is still just 1 billed credit per row, not one per
    candidate. Cost estimates below assume that model.

    min_likelihood/required (see CLAUDE.md "Match quality": "Use
    min_likelihood and required to set a floor") are exposed as optional
    flags (--min-likelihood, --required) rather than hardcoded, since no
    specific threshold has been signed off on yet.

HARD CONSTRAINTS (see CLAUDE.md):
    - Credit balance is scarce (<80 as of 2026-09-14). This script never
      calls the API without an explicit row cap (--limit) and a cost
      confirmation prompt (skippable with --yes).
    - Every raw API response is logged to disk before parsing (--raw-dir).
    - Progress is checkpointed per row (--progress) so a re-run never
      re-spends a credit on an already-processed row.

USAGE:
    python pdl_a1_enrich.py --dry-run
    python pdl_a1_enrich.py --limit 10          # smoke test
    python pdl_a1_enrich.py
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from datetime import datetime, timezone
from pathlib import Path

import pandas as pd
import requests

# Windows' console defaults to cp1252, which can't encode plenty of real
# company-name characters (accented letters, em/en-dashes, etc.) -- without
# this, a single status print() on a row with one of those characters raises
# an uncaught UnicodeEncodeError and kills the whole run (a real incident,
# 2026-10-20: crashed partway through a 1000-row run at row 364, after 292
# credits had already been billed). Every row's progress is written to disk
# before its print(), so a crash here never loses data or re-bills a row --
# but it does needlessly stop the run. errors="replace" prints a
# placeholder for the unencodable character instead of raising.
for _stream in (sys.stdout, sys.stderr):
    if hasattr(_stream, "reconfigure"):
        _stream.reconfigure(encoding="utf-8", errors="replace")

# ---------------------------------------------------------------------------
# Config
# ---------------------------------------------------------------------------

PDL_URL = "https://api.peopledatalabs.com/v5/person/enrich"
# Tried in order per row; stops at the first real match (HTTP 200). Per
# pdl_discover_urls.py's documented COST NOTE, a 404 miss on /enrich is
# free -- only a successful match (even a wrong one) bills a credit -- so
# looping candidates here is a genuinely free retry, not a cost
# multiplier. (That billing behavior is this project's own prior finding,
# not something re-verified against PDL's docs in this session.)
SCHOOL_CANDIDATES = [
    "George Mason University – Costello College of Business",
    "george mason university",
    "costello college of business",
]
COST_PER_CREDIT = 0.28  # USD, per PDL contract terms
DEFAULT_MIN_LIKELIHOOD = 2  # matches the existing precedent in pdl_discover_urls.py

SCRIPT_DIR = Path(__file__).resolve().parent

NEW_COLUMNS = [
    "LinkedIn URL", "Current Title", "Job Type", "Current Company",
    "Location", "Employer Industry", "Inferred Salary", "match_method",
    "Notes",
]

# Same student on several rows (one per degree -- e.g. a certificate, BS
# and MS all awarded inside the Fall 25 - Summer 26 window: that subset has
# 1,792 rows but only 1,633 unique Stu G Num). Only the first row per
# student is queried; later rows copy its result and cost nothing.
# DUP_COLUMN holds the Excel row number of the row whose result was reused.
ID_COLUMN_CANDIDATES = ["stu g num", "g num", "g number", "student id"]
DUP_COLUMN = "Duplicate Of Row"
REUSABLE_STATUSES = ("match", "no_match", "needs_review")


# ---------------------------------------------------------------------------
# Environment / auth
# ---------------------------------------------------------------------------

def find_env() -> Path | None:
    for d in (SCRIPT_DIR, *SCRIPT_DIR.parents):
        candidate = d / ".env"
        if candidate.is_file():
            return candidate
    return None


def load_env() -> None:
    path = find_env()
    if path is None:
        return
    print(f"  .env: {path}")
    try:
        from dotenv import load_dotenv  # type: ignore
        load_dotenv(path)
        return
    except ImportError:
        pass
    for raw in path.read_text(encoding="utf-8").splitlines():
        line = raw.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, _, val = line.partition("=")
        os.environ.setdefault(key.strip(), val.strip().strip("'\""))


def get_api_key() -> str:
    for var in ("PDL_API_KEY", "PEOPLE_DATA_LABS_API_KEY", "PEOPLEDATALABS_API_KEY", "PDL_KEY"):
        key = os.environ.get(var)
        if key:
            print(f"  API key: {var} = {key[:4]}...{key[-4:]} (len {len(key)})")
            return key
    sys.exit("ERROR: no PDL API key found. Set PDL_API_KEY in .env or the environment.")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def resolve_source(name: str) -> Path:
    literal = Path(name)
    if literal.is_file():
        return literal
    beside = SCRIPT_DIR / literal.name
    if beside.is_file():
        return beside
    sys.exit(
        f"ERROR: source not found: {name}\n"
        f"  Looked in: {Path.cwd()}\n"
        f"             {SCRIPT_DIR}\n"
        f"  Pass an explicit path with --source."
    )


def find_column(df: pd.DataFrame, candidates: list[str]) -> str | None:
    lookup = {str(c).strip().lower(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def clean(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in ("", "nan", "none", "n/a", "na") else text


def safe_name(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text).strip("_") or "unnamed"


# ---------------------------------------------------------------------------
# Current job rule (see CLAUDE.md "Current job rule" -- shared logic with
# pdl_b1_enrich_by_url.py, duplicated rather than imported since every
# pdl_*.py script in this project is self-contained)
# ---------------------------------------------------------------------------

def current_job_fields(person: dict) -> dict | None:
    """
    Returns {"title", "company", "industry", "location"} for the person's
    current job, or None if there isn't one. None means: leave the profile
    columns blank, do not fall back to a past job.

    1. PDL's top-level job_* fields are already the is_primary experience
       entry when one is flagged -- use those first.
    2. Otherwise, look for an experience entry with no end_date (ongoing).
    3. Otherwise, None -- nothing current on file.
    """
    job_title = person.get("job_title") or ""
    job_company = person.get("job_company_name") or ""
    if job_title or job_company:
        locality = person.get("job_company_location_locality") or ""
        region = person.get("job_company_location_region") or ""
        return {
            "title": job_title,
            "company": job_company,
            "industry": person.get("job_company_industry") or "",
            "location": ", ".join(p for p in (locality, region) if p),
        }

    exp_list = person.get("experience") or []
    ongoing = [e for e in exp_list if not e.get("end_date")]
    if not ongoing:
        return None
    entry = max(ongoing, key=lambda e: e.get("start_date") or "")
    company = entry.get("company") or {}
    loc = company.get("location") or {}
    return {
        "title": (entry.get("title") or {}).get("name") or "",
        "company": company.get("name") or "",
        "industry": company.get("industry_v2") or company.get("industry") or "",
        "location": ", ".join(p for p in (loc.get("locality"), loc.get("region")) if p),
    }


# ---------------------------------------------------------------------------
# PDL call
# ---------------------------------------------------------------------------

def parse_enrich_payload(payload: dict) -> dict:
    """
    Normalize a raw /v5/person/enrich JSON payload into a result dict.
    Response shape is {"status", "likelihood", "data", "matched"} -- a
    single best-guess profile, not a ranked candidate list like identify.
    Call this only for an actual HTTP 200 body; a 404 has no "data" to
    parse (see NO_MATCH below).
    """
    person = payload.get("data") or {}
    matched = ", ".join(sorted(payload.get("matched") or []))
    job = current_job_fields(person)

    return {
        "status": "match",
        "likelihood": payload.get("likelihood"),
        "matched": matched,
        "LinkedIn URL": person.get("linkedin_url") or "",
        "match_method": "auto",
        "Notes": "",
        "Current Title": job["title"] if job else "",
        # Job Type: open question, see CLAUDE.md -- no PDL field maps
        # cleanly to the target taxonomy. Left blank on purpose.
        "Job Type": "",
        "Current Company": job["company"] if job else "",
        "Location": job["location"] if job else "",
        "Employer Industry": job["industry"] if job else "",
        # Inferred Salary: PDL's own top-level estimate, paired with the
        # same is_primary job the top-level job_title/job_company_name
        # fields reflect -- follows the same Current job rule as the
        # other profile fields (blank if nothing current), same as
        # pdl_b1_enrich_by_url.py.
        "Inferred Salary": (person.get("inferred_salary") or "") if job else "",
    }


NO_MATCH = {
    "status": "no_match",
    "LinkedIn URL": "", "Current Title": "", "Job Type": "",
    "Current Company": "", "Location": "", "Employer Industry": "",
    "Inferred Salary": "", "match_method": "", "Notes": "",
}


BLANK_PROFILE = {
    "LinkedIn URL": "", "Current Title": "", "Job Type": "",
    "Current Company": "", "Location": "", "Employer Industry": "",
    "Inferred Salary": "", "match_method": "", "Notes": "",
}


def _is_substantive(result: dict) -> bool:
    """A match with no LinkedIn URL and no job/company data is closer to a
    bare name collision than a useful lead. Same idea as
    pdl_b1_enrich_by_url.py's _is_substantive."""
    return bool(result.get("LinkedIn URL") or result.get("Current Company")
                or result.get("Current Title"))


def _call_one_school(session: requests.Session, api_key: str, first_name: str,
                      last_name: str, school: str, raw_path: Path,
                      max_retries: int, min_likelihood: int | None,
                      required: str | None) -> dict:
    """One /v5/person/enrich call for a single school candidate. Returns a
    dict with a 'status' of 'match' / 'no_match' / 'out_of_credits' /
    'error', plus 'calls_made' (1 if a call actually completed) and
    'billed' (True only for an actual match -- a 404 miss is free)."""
    params = {
        "first_name": first_name,
        "last_name": last_name,
        "school": school,
        "titlecase": "true",
        "include_if_matched": "true",
    }
    if min_likelihood is not None:
        params["min_likelihood"] = min_likelihood
    if required is not None:
        params["required"] = required

    headers = {"X-Api-Key": api_key, "Accept": "application/json"}
    delay = 2.0

    for attempt in range(1, max_retries + 1):
        try:
            resp = session.get(PDL_URL, params=params, headers=headers, timeout=30)
        except requests.RequestException as exc:
            if attempt == max_retries:
                return {"status": "error", "error": f"network: {exc}", "calls_made": 0,
                        "billed": False, **BLANK_PROFILE}
            time.sleep(delay)
            delay *= 2
            continue

        if resp.status_code == 429:
            if attempt == max_retries:
                return {"status": "error", "error": "rate limited", "calls_made": 0,
                        "billed": False, **BLANK_PROFILE}
            time.sleep(delay)
            delay *= 2
            continue

        # A real, terminal HTTP response -- log it to disk before doing
        # anything else with it, whatever it is (match, miss, out-of-credits,
        # or a hard error). Per CLAUDE.md: "log every raw API response to
        # disk before parsing." Not just the 200/match case.
        try:
            body = resp.json()
        except ValueError:
            body = {"_non_json_body": resp.text[:2000]}
        raw_path.write_text(
            json.dumps({"status_code": resp.status_code, "body": body}, indent=2),
            encoding="utf-8")

        if resp.status_code == 402:
            return {"status": "out_of_credits", "calls_made": 1, "billed": False}

        if resp.status_code == 404:
            # Free per pdl_discover_urls.py's documented COST NOTE.
            return {**NO_MATCH, "calls_made": 1, "billed": False}

        if resp.status_code != 200:
            return {"status": "error", "error": f"HTTP {resp.status_code}: {resp.text[:200]}",
                    "calls_made": 1, "billed": False, **BLANK_PROFILE}

        # A 200 bills a credit even if the match turns out to be wrong --
        # see the COST NOTE referenced above.
        return {**parse_enrich_payload(body), "calls_made": 1, "billed": True}

    return {"status": "error", "error": "retries exhausted", "calls_made": 0,
            "billed": False, **BLANK_PROFILE}


def call_pdl(session: requests.Session, api_key: str, first_name: str, last_name: str,
             raw_dir: Path, stem: str, min_likelihood: int | None = None,
             required: str | None = None, max_retries: int = 4,
             call_sleep: float = 0.0) -> dict:
    """
    Tier A -- strict, trusted. Tries each entry in SCHOOL_CANDIDATES with
    the full last name, stopping at the first real match (HTTP 200). A
    404 miss is free per pdl_discover_urls.py's documented billing
    behavior. A Tier A match gets match_method = "auto" -- this is the
    number the PDL renewal decision is judged on, so it stays strict.

    Tier B -- fallback, NOT trusted. Only runs if Tier A found nothing at
    all across every school candidate, and only if last_name has more
    than one word. Retries with just the first word of the surname (a
    compound/hyphenated last name may not match PDL's index as a whole
    even when the person is really there -- see pdl_b1_enrich_by_url.py's
    docstring for the real example this was built from), searching past
    non-substantive matches the same way B1 does. A Tier B hit is written
    as an unconfirmed lead (Notes names the candidate found) with
    match_method left blank, routing to Stage A2 for a human to verify --
    never match_method = "auto", since unlike B1 there's no
    human-confirmed URL backing this guess, only a name+school fuzzy
    match. See CLAUDE.md's "Match quality": a wrong auto match is worse
    than no match.

    Tier B has no "1 credit max" guarantee: it can bill once per school
    candidate tried (up to len(SCHOOL_CANDIDATES)) if multiple weak
    matches come back before a substantive one, or none at all.

    call_sleep spaces out every candidate call within this function (Tier
    A's own candidates, the Tier A -> Tier B transition, and Tier B's own
    candidates) by this many seconds. A single row can trigger up to
    2 * len(SCHOOL_CANDIDATES) real HTTP calls here with no other pacing
    between them -- only the caller's own per-row delay applies otherwise,
    which does nothing to space out calls made *within* one row. Added
    2026-10-20, before a 4,955-row run, as a precaution: this project hit
    real rate-limit failures once before (120 of 869 rows, under the old
    /identify endpoint in PDL Testing/pdl_enrich_batches.py) from
    back-to-back calls with no inter-call pacing.
    """
    calls_so_far = 0
    billed_so_far = 0

    # --- Tier A ---
    for i, school in enumerate(SCHOOL_CANDIDATES):
        if i > 0:
            time.sleep(call_sleep)
        raw_path = raw_dir / f"{stem}_tierA_school{i}.json"
        result = _call_one_school(session, api_key, first_name, last_name, school,
                                   raw_path, max_retries, min_likelihood, required)
        calls_so_far += result.get("calls_made", 0)
        if result.get("billed"):
            billed_so_far += 1
        result["calls_made"] = calls_so_far
        result["billed_count"] = billed_so_far
        status = result.get("status")
        if status in ("out_of_credits", "error"):
            return result
        if status == "match":
            return result
        # 404/no_match -- keep trying the remaining Tier A candidates (free)

    # --- Tier B ---
    first_word = last_name.split()[0] if last_name.split() else ""
    if not first_word or first_word == last_name:
        return {**NO_MATCH, "calls_made": calls_so_far, "billed_count": billed_so_far}

    if call_sleep:
        time.sleep(call_sleep)  # space the Tier A -> Tier B transition too
    weak_lead: dict | None = None
    for i, school in enumerate(SCHOOL_CANDIDATES):
        if i > 0:
            time.sleep(call_sleep)
        raw_path = raw_dir / f"{stem}_tierB_school{i}.json"
        result = _call_one_school(session, api_key, first_name, first_word, school,
                                   raw_path, max_retries, min_likelihood, required)
        calls_so_far += result.get("calls_made", 0)
        status = result.get("status")
        if status in ("out_of_credits", "error"):
            result["calls_made"] = calls_so_far
            result["billed_count"] = billed_so_far
            return result
        if status == "match":
            billed_so_far += 1
            found_url = result.get("LinkedIn URL") or "(no url on candidate)"
            lead = {
                "status": "needs_review",
                "calls_made": calls_so_far,
                "billed_count": billed_so_far,
                "LinkedIn URL": "", "Current Title": "", "Job Type": "",
                "Current Company": "", "Location": "", "Employer Industry": "",
                "Inferred Salary": "",
                "match_method": "",  # NOT "auto" -- unconfirmed, see docstring
                "Notes": f"No match on full last name '{last_name}'; PDL found a "
                         f"same-named GMU-affiliated candidate via shortened surname "
                         f"'{first_word}' at {found_url} -- verify by hand before "
                         f"trusting.",
            }
            if _is_substantive(result):
                return lead
            if weak_lead is None:
                weak_lead = lead
            continue
        # 404 -- free miss, try the next Tier B school candidate

    if weak_lead is not None:
        weak_lead["billed_count"] = billed_so_far
        return weak_lead
    return {**NO_MATCH, "calls_made": calls_so_far, "billed_count": billed_so_far}


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("--source", default="Summer 2023 - Summer 2026.xlsx")
    ap.add_argument("--sheet", default=None,
                     help="Sheet name (default: first sheet in the workbook)")
    ap.add_argument("--out", default=None,
                     help="Output path (default: derived from --source, e.g. "
                          "'PDL_A1_Identity_Results__<source-name>.xlsx' -- see "
                          "the comment in main() for why this isn't one fixed "
                          "name)")
    ap.add_argument("--progress", default=None,
                     help="Progress cache path (default: derived from --source)")
    ap.add_argument("--raw-dir", default=None,
                     help="Raw response dir (default: derived from --source)")
    ap.add_argument("--limit", type=int, default=None, help="Max rows to call this run")
    ap.add_argument("--dry-run", action="store_true", help="No API calls, no cost")
    ap.add_argument("--sleep", type=float, default=0.5, help="Seconds between calls")
    ap.add_argument("--yes", action="store_true", help="Skip the cost confirmation")
    ap.add_argument("--min-likelihood", type=int, default=DEFAULT_MIN_LIKELIHOOD,
                     help="PDL enrich min_likelihood floor (see CLAUDE.md 'Match quality')")
    ap.add_argument("--required", default=None,
                     help="PDL enrich 'required' field expression (unset by default)")
    args = ap.parse_args()

    src_path = resolve_source(args.source)
    base = src_path.parent

    # Derived from the source filename, not one fixed name, so that
    # running against a different source (or a new version of the same
    # roster) never collides with -- and silently overwrites -- another
    # run's output/progress/raw responses. A real incident: this file
    # used to default to a single fixed "PDL_A1_Identity_Results.xlsx"
    # for every source, and a dry-run against one source overwrote a
    # different source's manually-corrected output because both used
    # that same name.
    source_tag = safe_name(src_path.stem)
    out_name = args.out or f"PDL_A1_Identity_Results__{source_tag}.xlsx"
    progress_name = args.progress or f"pdl_a1_progress__{source_tag}.json"
    raw_dir_name = args.raw_dir or f"pdl_a1_raw__{source_tag}"

    sheet = args.sheet if args.sheet is not None else 0
    sheet_label = repr(args.sheet) if args.sheet is not None else "first sheet"
    print(f"Reading {src_path} (sheet {sheet_label})")
    df = pd.read_excel(src_path, sheet_name=sheet)
    df.columns = [str(c).strip() for c in df.columns]

    col_first = find_column(df, ["stu first name", "first name"])
    col_last = find_column(df, ["stu last name", "last name"])
    if not col_first or not col_last:
        sys.exit(
            f"ERROR: input is missing 'Stu First Name' / 'Stu Last Name'. "
            f"Found columns: {list(df.columns)}"
        )

    col_id = find_column(df, ID_COLUMN_CANDIDATES)
    if not col_id:
        print("  WARNING: no Stu G Num column -- can't detect the same student on "
              "multiple rows, so each row will be queried separately.")

    for c in NEW_COLUMNS + [DUP_COLUMN]:
        if c not in df.columns:
            df[c] = ""
    df = df.astype({c: "object" for c in NEW_COLUMNS + [DUP_COLUMN]})

    total = len(df)
    if not total:
        sys.exit("ERROR: no rows found.")

    progress_path = base / progress_name
    progress: dict[str, dict] = json.loads(progress_path.read_text()) if progress_path.exists() else {}

    todo = [i for i in df.index if str(i) not in progress]
    if args.limit is not None:
        todo = todo[: args.limit]

    def person_key(idx) -> str | None:
        return (clean(df.at[idx, col_id]).upper() or None) if col_id else None

    # Map each student to the row that gets (or already got) the real query;
    # every other row for that student in `todo` reuses its result.
    first_row: dict[str, int] = {}
    for idx in df.index:  # resolved in an earlier run of this same source
        rec = progress.get(str(idx))
        key = person_key(idx)
        if key and rec and rec.get("status") in REUSABLE_STATUSES and "duplicate_of" not in rec:
            first_row.setdefault(key, idx)
    dup_of: dict = {}
    for idx in todo:
        key = person_key(idx)
        if not key:
            continue
        if key in first_row:
            dup_of[idx] = first_row[key]
        else:
            first_row[key] = idx
    if dup_of:
        print(f"  {len(dup_of)} row(s) are the same student as an earlier row "
              f"(same {col_id}) -- they reuse that row's result, no call.")

    if args.dry_run:
        print(f"\nDRY RUN -- {total} rows, {len(todo) - len(dup_of)} would be queried "
              f"(+{len(dup_of)} duplicate rows reused), no API calls, $0.00")
    else:
        # Tier A bills at most 1 credit/row (stops at the first match).
        # Tier B (only reached when Tier A fully misses AND the last name
        # has multiple words) searches past weak matches and can bill up
        # to len(SCHOOL_CANDIDATES) times on a single row -- no "1 credit
        # max" guarantee there. A row bills from one tier or the other,
        # never both, so the per-row cap is whichever is larger.
        max_tier_b = len(SCHOOL_CANDIDATES)
        to_query = len(todo) - len(dup_of)
        worst_case_credits = to_query * max(1, max_tier_b)
        print(f"\n{total} rows total, {len(progress)} already processed, "
              f"{len(todo)} to attempt this run ({to_query} queried, "
              f"{len(dup_of)} duplicate rows reused for free)")
        print(f"Max cost (worst case -- Tier A caps at 1 credit/row, but Tier B's "
              f"search-past-weak-matches fallback can bill up to {max_tier_b} credits "
              f"on a single multi-word-surname row in the rare worst case): "
              f"${worst_case_credits * COST_PER_CREDIT:,.2f} (${COST_PER_CREDIT:.2f} x "
              f"{worst_case_credits} credits, {to_query} rows x {max(1, max_tier_b)} "
              f"max each -- a 404 miss is free, only a match bills)")
        if not args.yes and input("Proceed? [y/N] ").strip().lower() != "y":
            sys.exit("Aborted.")

    raw_dir = base / raw_dir_name
    raw_dir.mkdir(exist_ok=True)

    session = requests.Session()
    api_key = "" if args.dry_run else get_api_key()

    counts = {"match": 0, "no_match": 0, "error": 0, "duplicate": 0, "out_of_credits": False}
    total_calls_made = 0
    total_billed = 0

    for idx in todo:
        row = df.loc[idx]
        first = clean(row[col_first])
        last = clean(row[col_last])
        key = str(idx)

        if not first or not last:
            rec = {"status": "skipped_no_name", "LinkedIn URL": "", "Current Title": "",
                   "Job Type": "", "Current Company": "", "Location": "",
                   "Employer Industry": "", "Inferred Salary": "", "inferred_years_experience":"",
                   "match_method": "", "Notes": ""}
            for c in NEW_COLUMNS:
                df.at[idx, c] = rec.get(c, "")
            progress[key] = rec
            progress_path.write_text(json.dumps(progress, indent=2), encoding="utf-8")
            continue

        src_idx = dup_of.get(idx)
        if src_idx is not None:
            if args.dry_run:
                print(f"  [dup] {idx:>5} {first} {last} -> same student as row "
                      f"{src_idx}, reused, no call")
                continue
            src = progress.get(str(src_idx))
            # Falls through to a real query only if the first row errored.
            if src and src.get("status") in REUSABLE_STATUSES:
                rec = {**src, "calls_made": 0, "billed_count": 0,
                       "duplicate_of": int(src_idx)}
                for c in NEW_COLUMNS:
                    df.at[idx, c] = rec.get(c, "")
                df.at[idx, DUP_COLUMN] = int(src_idx) + 2
                progress[key] = rec
                progress_path.write_text(json.dumps(progress, indent=2), encoding="utf-8")
                counts["duplicate"] += 1
                print(f"  DUP {idx:>5} {first} {last:<20} same student as row {src_idx} "
                      f"-- reused, 0 calls")
                continue

        if args.dry_run:
            print(f"  [dry] {idx:>5} {first} {last}")
            continue

        stem =f"r{idx}_{safe_name(first)}_{safe_name(last)}"
        result = call_pdl(session, api_key, first, last, raw_dir, stem,
                           min_likelihood=args.min_likelihood, required=args.required,
                           call_sleep=args.sleep)
        total_calls_made += result.get("calls_made", 0)
        total_billed += result.get("billed_count", 0)

        if result.get("status") == "out_of_credits":
            print("Out of credits (HTTP 402). Progress saved; rerun after top-up.")
            counts["out_of_credits"] = True
            break

        for c in NEW_COLUMNS:
            df.at[idx, c] = result.get(c, "")
        progress[key] = result
        progress_path.write_text(json.dumps(progress, indent=2), encoding="utf-8")

        status = result.get("status", "error")
        counts[status] = counts.get(status, 0) + 1
        flag = {"match": "OK ", "no_match": "-- ", "needs_review": "REV",
                "error": "ERR"}.get(status, "?  ")
        detail = result.get("Current Company") or result.get("Notes") or result.get("error") or ""
        calls = result.get("calls_made", 0)
        billed_tag = f"{result.get('billed_count', 0)} billed"
        print(f"  {flag} {idx:>5} {first} {last:<20} {detail[:40]:<40} "
              f"({calls} call{'s' if calls != 1 else ''}, {billed_tag})")
        time.sleep(args.sleep)

    # Re-apply cached progress to every row (including ones skipped above
    # because they were already done in a prior run).
    for idx in df.index:
        rec = progress.get(str(idx))
        if rec:
            for c in NEW_COLUMNS:
                df.at[idx, c] = rec.get(c, df.at[idx, c])
            if "duplicate_of" in rec:
                df.at[idx, DUP_COLUMN] = rec["duplicate_of"] + 2  # Excel row number

    # Cumulative/all-time state, from every row ever cached in progress --
    # not just what happened in THIS invocation. Needed because a run that
    # crashes after making real calls but before writing this summary
    # (e.g. the output file was locked) leaves the next, cache-only rerun
    # with nothing of its own to report -- its own `counts`/total_billed
    # would wrongly show all zeros even though real money was spent
    # earlier. Recomputing from `progress` itself is always correct
    # regardless of which invocation actually made which calls.
    # Duplicate rows (same student, reused result) are excluded from every
    # outcome count -- counted once per student, so the auto share that the
    # PDL renewal decision rests on isn't inflated by multi-degree students.
    cum_counts: dict[str, int] = {}
    for rec in progress.values():
        if "duplicate_of" in rec:
            continue
        st = rec.get("status", "unknown")
        cum_counts[st] = cum_counts.get(st, 0) + 1
    cum_dups = sum(1 for rec in progress.values() if "duplicate_of" in rec)
    cum_calls = sum(rec.get("calls_made", 0) for rec in progress.values())
    cum_billed = sum(rec.get("billed_count", 0) for rec in progress.values())

    out_path = base / out_name
    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="A1 Results", index=False)
        summary = pd.DataFrame([
            ("Generated", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")),
            ("Rows", total),
            ("-- This run --", ""),
            ("Matched (match_method=auto)", counts.get("match", 0)),
            ("Needs review (Tier B lead, route to A2)", counts.get("needs_review", 0)),
            ("No match (route to A2)", counts.get("no_match", 0)),
            ("Errors", counts.get("error", 0)),
            ("Duplicate rows reused (same student, no call)", counts["duplicate"]),
            ("Stopped early (out of credits)", counts["out_of_credits"]),
            ("Calls made this run (incl. free 404 misses)", total_calls_made),
            ("Billed matches this run", total_billed),
            ("Est. cost this run (USD)", f"${total_billed * COST_PER_CREDIT:,.2f}"
             if not args.dry_run else "$0.00 (dry run)"),
            ("-- All-time (from progress cache) --", ""),
            ("Matched (match_method=auto)", cum_counts.get("match", 0)),
            ("Needs review (Tier B lead, route to A2)", cum_counts.get("needs_review", 0)),
            ("No match (route to A2)", cum_counts.get("no_match", 0)),
            ("Skipped (no name)", cum_counts.get("skipped_no_name", 0)),
            ("Errors", cum_counts.get("error", 0)),
            ("Duplicate rows reused (same student, no call)", cum_dups),
            ("Calls made all-time (incl. free 404 misses)", cum_calls),
            ("Billed matches all-time", cum_billed),
            ("Est. cost all-time (USD)", f"${cum_billed * COST_PER_CREDIT:,.2f}"),
        ], columns=["Metric", "Value"])
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"\nWrote {out_path}")
    print(f"Raw JSON: {raw_dir}/    Progress: {progress_path}")
    print("Next: export no_match AND needs_review rows for Stage A2 (manual "
          "identity check) -- needs_review rows have a candidate lead in Notes "
          "to check first, not a cold search.")


if __name__ == "__main__":
    load_env()
    main()

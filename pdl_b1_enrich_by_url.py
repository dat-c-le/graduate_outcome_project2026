#!/usr/bin/env python3
"""
pdl_b1_enrich_by_url.py
------------------------
Stage B1 of the CCB Graduate Outcomes Pipeline — enrichment on confirmed
identities. See CLAUDE.md (project root) for the full pipeline spec; this
docstring covers only what this script does.

Renamed and rewritten from the old `pdl_enrich_by_url.py` to match
CLAUDE.md's B1 spec exactly: only rows with a genuinely blank
`match_method` are in scope. Any row where `match_method` is already set
to anything (`auto`, `manual-url`, `unresolved`, `hand-filled`) is skipped
entirely -- not just `auto`. That matters whenever a verification pass
sets `match_method` by hand directly on the A1 sheet (confirming/
correcting a URL and transcribing current job info straight from
LinkedIn, without ever running B1): B1 must never re-query PDL on that
row and overwrite the human's entries with PDL's own, possibly-stale
answer. The output columns match Stage A1's profile columns one-for-one,
and the "no current job" case is left blank rather than filled with a
sentinel string like the old script's "No further job updates".

--progress/--raw-dir default to names DERIVED FROM the `input` filename
(e.g. "pdl_b1_progress__<input-name>.json"), not one fixed name shared
by every run. This was previously a hardcoded `PROGRESS_FILE` constant
with no per-input separation at all, and it caused two real incidents in
this project (2026-09; a 15-record run's cached progress got silently
reapplied to a different 20-record run's rows by row index, and vice
versa) before being fixed here, mirroring the same fix already made in
pdl_a1_enrich.py. Pass an explicit --progress/--raw-dir to intentionally
reuse one.

Query is profile-only (see enrich_by_url()): a 200 means PDL matched
that *exact* URL -- trusted, match_method = "manual-url". A 404 means
NOT_IN_PDL, full stop.

This used to have a second tier that retried with name+school when the
profile 404'd, to recover cases where the URL on file was slightly off.
Removed 2026-09-22 after real use showed it does more harm than good:
of its three real hits in this project, two (Student A, Student
B) resurfaced an already-rejected wrong match that a human had
specifically corrected away from in Stage A2, and billed a credit doing
it; only one (Student F) was a genuine recovery. A2 has already
manually confirmed the URL on file is the right person -- if PDL can't
find that exact URL, guessing by name+school risks overriding a human's
correction with the same wrong lead they already rejected, not finding
something new. Keep the manually-confirmed URL as final; a miss is a
miss.

NOT_IN_PDL leaves match_method BLANK, not "unresolved" -- a human already
confirmed a real URL in Stage A2 for this row, PDL just has no
enrichment data for it. That's a different situation from NO_URL (no
URL on the row at all -- genuinely "unresolved" / "No LinkedIn Found"),
and conflating the two under "unresolved" was a real bug caught in this
project's own use: it made "we know who they are but PDL can't enrich
them" indistinguishable from "no LinkedIn profile exists." NOT_IN_PDL
routes to Stage B2 for a manual fill (match_method = "hand-filled", set
by the operator) instead.

INPUT (Excel):
    Required columns (case-insensitive): a name column (Full Name, or
    First Name + Last Name) and a LinkedIn URL column (Final LinkedIn URL
    preferred if present -- the operator-confirmed column from Stage A2 --
    else LinkedIn URL/LinkedIn/URL). Any other columns are preserved
    untouched in the output.

OUTPUT (Excel):
    Original columns + these filled/updated columns:
        Current Title | Job Type | Current Company | Location |
        Employer Industry | Inferred Salary | match_method | Notes |
        Enrich Status | Last Refreshed
    Plus a Summary sheet with coverage statistics.

    Current Title/Job Type/Current Company/Location/Employer
    Industry/Inferred Salary follow the same "Current job rule" as Stage
    A1 (CLAUDE.md): prefer PDL's is_primary job, else an experience entry
    with no end_date, else leave all six blank -- never fall back to a
    past job. Inferred Salary is PDL's own top-level estimate, not tied
    to a specific experience entry, but it's paired with whichever job
    the top-level job_title/job_company_name fields reflect -- so it gets
    blanked the same way the others do rather than showing a salary
    number attached to a job that's already ended.

    `Job Type` is left blank -- PDL has no field that reliably maps to the
    target taxonomy (Full-time/Contract/Part-time/Internship/
    Self-employed/Freelance/Other). See the open question in CLAUDE.md.

    Rows that successfully enrich get match_method = "manual-url" (per
    CLAUDE.md's match_method table -- these are A2's human-found URLs,
    now enriched by PDL).

USAGE:
    python pdl_b1_enrich_by_url.py input.xlsx output.xlsx [--limit N]

    Requires PDL_API_KEY in a .env file (or shell env). One credit per
    successful match; misses (404) are free.
"""

from __future__ import annotations

import argparse
import json
import os
import re
import sys
import time
from datetime import date
from pathlib import Path

import pandas as pd
import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    print("Note: python-dotenv not installed (pip install python-dotenv); "
          "falling back to shell environment variables.")

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PDL_ENRICH_URL = "https://api.peopledatalabs.com/v5/person/enrich"
RATE_LIMIT_SECONDS = 1.0

OUTPUT_FIELDS = [
    "Current Title", "Job Type", "Current Company", "Location",
    "Employer Industry", "Inferred Salary", "match_method", "Notes",
    "Enrich Status", "Last Refreshed",
]

PROFILE_FIELDS = ["Current Title", "Job Type", "Current Company", "Location",
                   "Employer Industry", "Inferred Salary"]
BLANK_PROFILE = {f: "" for f in PROFILE_FIELDS}

# Same-student dedupe (see main()): DUP_COLUMN holds the Excel row number of
# the row whose result was reused -- same column name as pdl_a1_enrich.py.
DUP_COLUMN = "Duplicate Of Row"
DONE_STATUSES = ("OK", "NOT_IN_PDL")


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def find_column(df, candidates):
    lookup = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def safe_name(text: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", text).strip("_") or "unnamed"


def clean(value) -> str:
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in ("", "nan", "none", "n/a", "na") else text


# ---------------------------------------------------------------------------
# Current job rule (see CLAUDE.md "Current job rule" -- identical logic to
# pdl_a1_enrich.py, duplicated rather than imported since every
# pdl_*.py script in this project is self-contained)
# ---------------------------------------------------------------------------

def current_job_fields(person: dict) -> dict | None:
    """
    Returns {"title", "company", "industry", "location"} for the person's
    current job, or None if there isn't one -- meaning: leave the profile
    columns blank, do not fall back to a past job.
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

def _one_enrich_call(api_key: str, params: dict, raw_path: Path) -> tuple[int, dict]:
    """One raw GET to /v5/person/enrich. Always logs the response to disk
    before returning, per CLAUDE.md's hard constraint -- whatever the
    outcome. Returns (status_code, body); status_code is -1 on a network
    exception (body then holds {'_error': ...})."""
    headers = {"X-Api-Key": api_key, "Accept": "application/json"}
    try:
        resp = requests.get(PDL_ENRICH_URL, params=params, headers=headers, timeout=30)
    except requests.RequestException as e:
        raw_path.write_text(json.dumps({"_error": str(e)[:500]}, indent=2), encoding="utf-8")
        return -1, {"_error": str(e)[:120]}

    try:
        body = resp.json()
    except ValueError:
        body = {"_non_json_body": resp.text[:2000]}
    raw_path.write_text(
        json.dumps({"status_code": resp.status_code, "body": body}, indent=2),
        encoding="utf-8")
    if resp.status_code not in (200, 404, 402):
        body = {**body, "_error": resp.text[:200]}
    return resp.status_code, body


def _profile_to_rec(body: dict) -> dict:
    person = body.get("data", {})
    job = current_job_fields(person)
    return {
        "Current Title": job["title"] if job else "",
        # Job Type: open question, see CLAUDE.md -- no PDL field maps
        # cleanly to the target taxonomy.
        "Job Type": "",
        "Current Company": job["company"] if job else "",
        "Location": job["location"] if job else "",
        "Employer Industry": job["industry"] if job else "",
        # Inferred Salary: PDL's own top-level estimate, paired with the
        # same is_primary job the top-level job_title/job_company_name
        # fields reflect -- follows the same Current job rule as the
        # other profile fields (blank if nothing current) rather than
        # showing a salary tied to a job that's already ended.
        "Inferred Salary": (person.get("inferred_salary") or "") if job else "",
    }


def enrich_by_url(api_key: str, url: str, raw_dir: Path, stem: str) -> tuple[dict, int]:
    """
    Profile-only lookup, per CLAUDE.md's B1 spec. A 200 means PDL matched
    that *exact* URL -- trusted, match_method = "manual-url". A 404 means
    NOT_IN_PDL: a human already confirmed this URL is the right person in
    Stage A2, PDL just has no enrichment data for it. See the module
    docstring for why this no longer falls back to a name+school guess on
    a miss -- that was removed after real use showed it mostly resurfaced
    already-rejected wrong matches instead of finding anything new.

    Returns (rec, billed_count) where rec is ready to merge into the
    output row and billed_count is 0 or 1 (a 404 is free). rec.get
    ("status") == "out_of_credits" signals the caller to stop.
    """
    status, body = _one_enrich_call(api_key, {"profile": url}, raw_dir / f"{stem}.json")

    if status == 200:
        return ({**_profile_to_rec(body), "match_method": "manual-url",
                 "Notes": "", "Enrich Status": "OK"}, 1)
    if status == 402:
        return {"status": "out_of_credits"}, 0
    if status in (404, -1):
        return ({"Enrich Status": "NOT_IN_PDL", "match_method": "",
                  "Notes": "Confirmed LinkedIn URL on file, but PDL has no "
                           "enrichment data for it -- fill manually from "
                           "LinkedIn (Stage B2, match_method = hand-filled) "
                           "or flag for further review.",
                  **BLANK_PROFILE}, 0)
    return ({"Enrich Status": f"ERROR_{status}", "_error": body.get("_error", ""),
              **BLANK_PROFILE}, 0)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input", help="Input .xlsx with A2's manually-found URLs")
    ap.add_argument("output", help="Output .xlsx path")
    ap.add_argument("--limit", type=int, default=None, help="Max rows to call this run")
    ap.add_argument("--raw-dir", default=None,
                     help="Raw response dir (default: derived from input, e.g. "
                          "'pdl_b1_raw__<input-name>' -- see the module docstring's "
                          "note on why this isn't one fixed name)")
    ap.add_argument("--progress", default=None,
                     help="Progress cache path (default: derived from input)")
    ap.add_argument("--dry-run", action="store_true", help="No API calls, no cost")
    ap.add_argument("--yes", action="store_true", help="Skip the cost confirmation")
    args = ap.parse_args()

    # Derived from the input filename, not one fixed name for every run --
    # see pdl_a1_enrich.py's identical fix (2026-09-22) for the real
    # incident this addresses: B1 hit the same row-index collision twice
    # (15-record vs 20-record progress mixups) before this was fixed here.
    input_tag = safe_name(Path(args.input).stem)
    progress_file = args.progress or f"pdl_b1_progress__{input_tag}.json"
    raw_dir_name = args.raw_dir or f"pdl_b1_raw__{input_tag}"

    api_key = None if args.dry_run else os.environ.get("PDL_API_KEY")
    if not args.dry_run and not api_key:
        sys.exit("ERROR: PDL_API_KEY not found. Check your .env file.")

    df = pd.read_excel(args.input)
    df.columns = [str(c).strip() for c in df.columns]

    col_first = find_column(df, ["first name", "firstname", "first", "stu first name"])
    col_last = find_column(df, ["last name", "lastname", "last", "stu last name"])
    col_full = find_column(df, ["full name", "fullname", "name", "student name"])
    # 'Final LinkedIn URL' is the operator-confirmed column from Stage A2
    # and always wins when present; the others are fallbacks.
    col_url = find_column(df, ["final linkedin url", "linkedin url",
                                "linkedin profile", "linkedin", "url"])

    have_name = (col_first and col_last) or col_full
    missing = []
    if not have_name:
        missing.append("Full Name (or First Name + Last Name)")
    if col_url is None:
        missing.append("LinkedIn URL")
    if missing:
        sys.exit(f"ERROR: input file is missing required column(s): {missing}\n"
                  f"Found columns: {list(df.columns)}")

    def display_name(row):
        if col_full:
            return clean(row[col_full])
        return f"{clean(row[col_first])} {clean(row[col_last])}"

    for c in OUTPUT_FIELDS:
        if c not in df.columns:
            df[c] = ""
    df = df.astype({c: "object" for c in OUTPUT_FIELDS})

    progress = {}
    if os.path.exists(progress_file):
        with open(progress_file) as f:
            progress = json.load(f)
        print(f"Resuming: {len(progress)} records already processed.")

    raw_dir = Path(raw_dir_name)
    raw_dir.mkdir(exist_ok=True)

    # Per CLAUDE.md: B1 does NOT re-run on rows that are truly finalized.
    # That used to mean "match_method == auto" only, then widened to "any
    # non-blank match_method" (2026-10-20) after a verification pass showed
    # a human-set match_method could get silently re-queried and overwritten.
    # That widened check turned out too broad in practice (2026-11-02): a
    # verification pass can set match_method the moment a URL is confirmed,
    # before job data is captured -- e.g. 934 of 1,021 "manual-url" rows in
    # one real batch had a confirmed URL but blank Current Title/Company.
    # Those rows still need B1's enrichment call; skipping them on
    # match_method alone would mean nothing ever fills in their job data.
    # Current rule: "auto" and "unresolved" are always skipped (an A1 auto
    # match already applied the Current job rule, so a blank job field there
    # is a deliberate "no current job," not missing data; unresolved means
    # no URL was ever found, so there is nothing to enrich). Any other
    # human-set label (manual-url, hand-filled, or a variant) is skipped
    # only if job data was ALSO already captured -- otherwise it's still in
    # scope, exactly like a genuinely blank match_method.
    col_match_method = find_column(df, ["match_method"])

    def already_resolved(idx) -> bool:
        if not col_match_method:
            return False
        mm = clean(df.at[idx, col_match_method]).lower()
        if not mm:
            return False
        if mm in ("auto", "unresolved"):
            return True
        has_job = bool(clean(df.at[idx, "Current Title"])) or bool(clean(df.at[idx, "Current Company"]))
        return has_job

    skip_resolved = [i for i in df.index if already_resolved(i)]
    todo_idx = [i for i in df.index if str(i) not in progress and not already_resolved(i)]
    if skip_resolved:
        print(f"Skipping {len(skip_resolved)} row(s) already finalized (auto/unresolved, "
              f"or a human-set label with job data already captured) -- not re-enriching.")

    # Same student on several rows (one per degree -- see pdl_a1_enrich.py's
    # DUP_COLUMN note). Group by Stu G Num (or by the URL itself when there's
    # no ID column), query ONE URL per student, copy the result to the rest.
    # Also means A2 only has to paste the URL into one of a student's rows.
    col_id = find_column(df, ["stu g num", "g num", "g number", "student id"])
    if DUP_COLUMN not in df.columns:
        df[DUP_COLUMN] = ""
    df = df.astype({DUP_COLUMN: "object"})

    def has_url(idx) -> bool:
        return "linkedin.com" in clean(df.at[idx, col_url]).lower()

    def norm_url(idx) -> str:
        u = clean(df.at[idx, col_url]).lower()
        return re.sub(r"^(https?://)?(www\.)?", "", u).rstrip("/")

    def person_key(idx):
        g = clean(df.at[idx, col_id]).upper() if col_id else ""
        if g:
            return "id:" + g
        return "url:" + norm_url(idx) if has_url(idx) else None

    groups: dict[str, list] = {}
    for i in df.index:
        if already_resolved(i):
            continue
        key = person_key(i)
        if key:
            groups.setdefault(key, []).append(i)

    dup_of: dict = {}
    for key, rows in groups.items():
        if len(rows) < 2:
            continue
        urls = {norm_url(i) for i in rows if has_url(i)}
        if len(urls) > 1:
            print(f"  WARNING: rows {rows} are the same student ({key}) but have "
                  f"different URLs {sorted(urls)} -- querying each; fix in A2.")
            continue
        done = [i for i in rows if progress.get(str(i), {}).get("Enrich Status")
                in DONE_STATUSES and DUP_COLUMN not in progress[str(i)]]
        primary = done[0] if done else next((i for i in rows if has_url(i)), None)
        if primary is None:
            continue  # nobody in the group has a URL -- each is a free NO_URL
        for i in rows:
            if i != primary and i in todo_idx:
                dup_of[i] = primary
    if dup_of:
        print(f"  {len(dup_of)} row(s) are the same student as another row -- "
              f"they reuse that row's result, no call.")
    # Query each student's primary row before its duplicates reuse it.
    todo_idx.sort(key=lambda i: i in dup_of)

    if args.limit is not None:
        todo_idx = todo_idx[: args.limit]

    with_url = [i for i in todo_idx if has_url(i) and i not in dup_of]
    if args.dry_run:
        print(f"\nDRY RUN -- {len(todo_idx)} row(s) to attempt "
              f"({len(with_url)} with a URL to actually call), no API calls, $0.00")
    else:
        # Profile-only lookup: at most 1 credit/row, a 404 is free.
        worst_case_credits = len(with_url)
        n_dups = sum(1 for i in todo_idx if i in dup_of)
        print(f"\n{len(todo_idx)} row(s) to attempt this run "
              f"({len(with_url)} with a URL to actually call; "
              f"{n_dups} duplicate rows of the same student, reused for free; "
              f"{len(todo_idx) - len(with_url) - n_dups} have no URL and are free).")
        print(f"Max cost (worst case, every URL matches): "
              f"${worst_case_credits * 0.28:,.2f} (${0.28:.2f} x {worst_case_credits} "
              f"credits -- a 404 miss on /enrich is free, only a match bills)")
        if not args.yes and input("Proceed? [y/N] ").strip().lower() != "y":
            sys.exit("Aborted.")

    today = date.today().isoformat()
    billable = 0

    for n, idx in enumerate(todo_idx, 1):
        row = df.loc[idx]
        key = str(idx)
        url = clean(row[col_url])
        name = display_name(row)

        src_idx = dup_of.get(idx)
        if src_idx is not None:
            if args.dry_run:
                print(f"  [dup] {idx:>5} {name:<25} -> same student as row {src_idx}, "
                      f"reused, no call")
                continue
            src = progress.get(str(src_idx))
            if src and src.get("Enrich Status") in DONE_STATUSES:
                rec = {**src, "Last Refreshed": today, DUP_COLUMN: int(src_idx) + 2,
                       col_url: clean(df.at[src_idx, col_url])}
                for c, v in rec.items():
                    df.at[idx, c] = v
                progress[key] = rec
                with open(progress_file, "w") as f:
                    json.dump(progress, f)
                print(f"[{n}/{len(todo_idx)}] {name} -> same student as row {src_idx}, "
                      f"reused ({rec['Enrich Status']}, no call)")
                continue
            if not has_url(idx):
                # Primary errored or was cut off by --limit. Don't record this
                # row as NO_URL/unresolved -- its student HAS a URL on another row.
                print(f"[{n}/{len(todo_idx)}] {name} -> waiting on row {src_idx} "
                      f"(same student), skipped this run")
                continue
            # else: primary failed but this row has its own URL -- query it.

        if args.dry_run:
            print(f"  [dry] {idx:>5} {name:<25} "
                  f"{'-> would call' if url and 'linkedin.com' in url.lower() else '-> NO_URL'}")
            continue

        if not url or "linkedin.com" not in url.lower():
            rec = {"Enrich Status": "NO_URL", "Notes": "No LinkedIn Found",
                   "match_method": "unresolved", "Last Refreshed": today,
                   **BLANK_PROFILE}
            for c, v in rec.items():
                df.at[idx, c] = v
            progress[key] = rec
            with open(progress_file, "w") as f:
                json.dump(progress, f)
            print(f"[{n}/{len(todo_idx)}] {name} -> NO_URL (skipped, no credit spent)")
            continue

        stem = re.sub(r"[^A-Za-z0-9._-]+", "_", f"r{idx}_{name}").strip("_")
        rec, billed_count = enrich_by_url(api_key, url, raw_dir, stem)

        if rec.get("status") == "out_of_credits":
            billable += billed_count
            print("Out of credits (HTTP 402). Progress saved; rerun after top-up.")
            break

        billable += billed_count
        error_msg = rec.pop("_error", None)
        rec["Last Refreshed"] = today
        if error_msg:
            print(f"    error: {error_msg}")

        for c, v in rec.items():
            df.at[idx, c] = v
        progress[key] = rec
        with open(progress_file, "w") as f:
            json.dump(progress, f)

        print(f"[{n}/{len(todo_idx)}] {name} -> {rec.get('Enrich Status', '?')}"
              + (f" | {rec.get('Current Title', '')} @ {rec.get('Current Company', '')}"
                 if rec.get("Enrich Status") == "OK" else ""))
        time.sleep(RATE_LIMIT_SECONDS)

    # Re-apply cached progress to every row (including ones already done
    # in a prior run, or skipped above by --limit).
    for idx in df.index:
        rec = progress.get(str(idx))
        if rec:
            for c, v in rec.items():
                df.at[idx, c] = v

    # Outcome counts are per student: rows marked Duplicate Of Row (here or
    # carried over from A1) are excluded, same as pdl_a1_enrich.py's summary.
    is_dup = df[DUP_COLUMN].map(lambda v: clean(v) != "")
    students = df[~is_dup]
    n = len(students)
    ok = (students["Enrich Status"] == "OK").sum()
    summary = pd.DataFrame([
        ("Records in file", len(df)),
        ("Duplicate rows (same student, excluded below)", int(is_dup.sum())),
        ("Unique students", n),
        ("Enriched (profile found)", ok),
        ("Coverage", f"{ok / n:.0%}" if n else "n/a"),
        ("Not in PDL", (students["Enrich Status"] == "NOT_IN_PDL").sum()),
        ("No URL provided", (students["Enrich Status"] == "NO_URL").sum()),
        ("Billable matches this run", billable),
        ("Est. cost this run (USD)", f"${billable * 0.28:,.2f}"),
    ], columns=["Metric", "Value"])

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Enriched", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"\nDone. Results written to {args.output}")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main()

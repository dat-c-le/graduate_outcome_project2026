"""
pdl_discover_urls.py
--------------------
Stage 1 (automated first pass): find LinkedIn URLs from name + school
(George Mason University / Costello College of Business) + program info.

Strict by design, based on pilot results (~47% match rate, ~65% URL
accuracy on name-based matching):
    AUTO_ACCEPT -> URL written to the 'LinkedIn URL' column
                   (high likelihood + program confirmed + grad year OK)
    REVIEW      -> URL written to 'Suggested URL' only; a human confirms
    NOT_FOUND   -> listed on the 'Manual Collection' sheet

Rows that ALREADY have a LinkedIn URL are skipped (no credits spent).

INPUT (Excel):
    Name:      'Full Name' (or 'First Name' + 'Last Name')
    Required:  'Program'  (used for validation -- align PROGRAM_VALIDATION!)
    Optional:  'Grad Year' / 'Graduation Date', 'LinkedIn URL' (existing)

OUTPUT (Excel):
    Sheet 'Results':  all rows + discovery columns
    Sheet 'Manual Collection':  names/programs still needing a human
    Sheet 'Summary':  counts and rates

USAGE:
    python pdl_discover_urls.py input.xlsx discovered.xlsx

COST NOTE: PDL charges one credit per successful match (HTTP 200) --
including confidently WRONG matches. 404s are free. The strict verdict
rules protect data quality, not credits; expect roughly one credit per
~2 rows attempted, based on the ~50% hit rate.
"""

import json
import os
import re
import sys
import time
from datetime import date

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

# Tried in order; stops at the first successful match. 404s are free,
# so the fallback query costs nothing extra when the first one misses.
SCHOOL_QUERIES = [
    "george mason university",
    "costello college of business - george mason university",
]

RATE_LIMIT_SECONDS = 1.0
PROGRESS_FILE = "pdl_discover_progress.json"

# >>> EDIT THIS DICT to match the exact program names in your file. <<<
# A row whose program is not in this map can never AUTO_ACCEPT -- it will
# land in REVIEW at best. Keys are compared lowercase, after normalize()
# and after stripping a leading "graduate certificate(...), " / "masters
# certificate, " prefix (see check_program), so both the raw code a row
# might carry ("MSA") and the spelled-out name ("MS in Accounting") work.
PROGRAM_VALIDATION = {
    # Graduate program codes, as entered in the Costello master sheet
    "mba": {
        "degree_keywords": ["mba", "master of business administration"],
        "major_keywords": ["business administration"],
    },
    "msa": {
        "degree_keywords": ["ms", "master of science", "macc"],
        "major_keywords": ["accounting"],
    },
    "msba": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["business analytics", "analytics", "data analytics"],
    },
    "msf": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["finance"],
    },
    "msm": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["management"],
    },
    "msred": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["real estate"],
    },
    "mred": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["real estate"],
    },
    # Same graduate programs, spelled out (in case a source file uses this
    # form instead of the code)
    "ms in accounting": {
        "degree_keywords": ["ms", "master of science", "macc"],
        "major_keywords": ["accounting"],
    },
    "ms in finance": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["finance"],
    },
    "ms in business analytics": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["business analytics", "analytics", "data analytics"],
    },
    "ms in management": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["management"],
    },
    "ms in real estate development": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["real estate"],
    },
    "ms in technology management": {
        "degree_keywords": ["ms", "master of science"],
        "major_keywords": ["technology management", "information technology"],
    },
    # Undergraduate concentrations (already spelled out, not coded)
    "accounting": {
        "degree_keywords": ["bs", "bachelor", "b.s"],
        "major_keywords": ["accounting"],
    },
    "business analytics": {
        "degree_keywords": ["bs", "bachelor", "b.s"],
        "major_keywords": ["business analytics", "analytics"],
    },
    "business administration": {
        "degree_keywords": ["bs", "bachelor", "b.s"],
        "major_keywords": ["business administration", "business"],
    },
    "finance": {
        "degree_keywords": ["bs", "bachelor", "b.s"],
        "major_keywords": ["finance"],
    },
    "management": {
        "degree_keywords": ["bs", "bachelor", "b.s"],
        "major_keywords": ["management"],
    },
    "real estate development": {
        "degree_keywords": [],
        "major_keywords": ["real estate"],
    },
    "forensic accounting": {
        "degree_keywords": [],
        "major_keywords": ["accounting", "forensic"],
    },
    "accounting analytics": {
        "degree_keywords": [],
        "major_keywords": ["accounting", "analytics"],
    },
    "government accounting": {
        "degree_keywords": [],
        "major_keywords": ["accounting"],
    },
    "accounting for gov contracts": {
        "degree_keywords": [],
        "major_keywords": ["accounting"],
    },
    "information security mgmt": {
        "degree_keywords": [],
        "major_keywords": ["information security", "cybersecurity", "security"],
    },
    "it strategy digital transfrm": {
        "degree_keywords": [],
        "major_keywords": ["information technology", "digital transformation", "it strategy"],
    },
    "business fundamentals": {
        "degree_keywords": [],
        "major_keywords": ["business"],
    },
}

# Prefixes stripped from the normalized program string before the
# PROGRAM_VALIDATION lookup, so certificate variants of a program
# ("Graduate Certificate, Business Analytics") reuse that program's rules.
CERTIFICATE_PREFIXES = [
    "graduate certificate program ",
    "graduate certificate ",
    "masters certificate ",
]

GENERIC_MASTERS = ["ms", "m.s", "master", "mba", "macc", "mst"]

# AUTO_ACCEPT thresholds (tighten/loosen after reviewing first batch)
MIN_LIKELIHOOD_ACCEPT = 8


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def normalize(text):
    if not text:
        return ""
    text = re.sub(r"[^a-z0-9 ]+", " ", str(text).lower())
    return re.sub(r"\s+", " ", text).strip()


def find_column(df, candidates):
    lookup = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def is_gmu_entry(edu):
    name = normalize((edu.get("school") or {}).get("name"))
    return bool(name) and ("george mason" in name or name == "gmu" or "costello" in name)


def check_program(edu_entries, program):
    """Returns (status, detail): strong / weak / mismatch / no_gmu / no_edu."""
    if not edu_entries:
        return "no_edu", "profile has no education history"

    gmu_entries = [e for e in edu_entries if is_gmu_entry(e)]
    if not gmu_entries:
        return "no_gmu", "no GMU entry in education history"

    prog_key = normalize(program)
    for prefix in CERTIFICATE_PREFIXES:
        if prog_key.startswith(prefix):
            prog_key = prog_key[len(prefix):]
            break
    rules = PROGRAM_VALIDATION.get(prog_key)
    weak_result = None

    for e in gmu_entries:
        degrees = " ".join(normalize(d) for d in (e.get("degrees") or []))
        majors = " ".join(normalize(m) for m in (e.get("majors") or []))
        blob = f"{degrees} {majors}"

        if rules and (
            any(k in blob for k in rules["major_keywords"])
            or any(k in degrees for k in rules["degree_keywords"])
        ):
            return "strong", f"program confirmed (degrees='{degrees}', majors='{majors}')"
        if any(k in blob for k in GENERIC_MASTERS):
            note = "" if rules else " [program not in PROGRAM_VALIDATION map]"
            weak_result = ("weak",
                           f"master's-level GMU entry, program not confirmed"
                           f" (degrees='{degrees}', majors='{majors}'){note}")

    return weak_result or ("mismatch", "GMU entry found but degree/major inconsistent")


def check_grad_year(edu_entries, grad_year):
    """Returns (status, detail): match / off / unknown, tolerance +/- 1 year."""
    if grad_year is None or (isinstance(grad_year, float) and pd.isna(grad_year)):
        return "unknown", "no grad year provided"
    m = re.search(r"(\d{4})", str(grad_year))
    if not m:
        return "unknown", f"unparseable grad year: {grad_year}"
    target = int(m.group(1))

    years = []
    for e in edu_entries or []:
        if not is_gmu_entry(e):
            continue
        em = re.match(r"(\d{4})", str(e.get("end_date") or ""))
        if em:
            years.append(int(em.group(1)))
    if not years:
        return "unknown", "no dated GMU entry on profile"
    if any(abs(y - target) <= 1 for y in years):
        return "match", f"GMU end year(s) {years} within 1 of {target}"
    return "off", f"GMU end year(s) {years} vs expected {target}"


def decide(likelihood, program_status, year_status):
    if likelihood is None:
        return "NOT_FOUND"
    if (likelihood >= MIN_LIKELIHOOD_ACCEPT
            and program_status == "strong"
            and year_status != "off"):
        return "AUTO_ACCEPT"
    return "REVIEW"


def build_name_params(row, col_full, col_first, col_last):
    """PDL accepts either a full 'name' or first_name/last_name."""
    if col_full and pd.notna(row[col_full]) and str(row[col_full]).strip():
        return {"name": str(row[col_full]).strip()}
    return {
        "first_name": str(row[col_first]).strip(),
        "last_name": str(row[col_last]).strip(),
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

DISCOVERY_FIELDS = [
    "LinkedIn URL", "Suggested URL", "Final LinkedIn URL",
    "URL Source", "Discovery Status",
    "Likelihood", "Program Check", "Year Check", "Discovery Detail",
]


def main():
    if len(sys.argv) != 3:
        print("Usage: python pdl_discover_urls.py input.xlsx output.xlsx")
        sys.exit(1)
    in_path, out_path = sys.argv[1], sys.argv[2]

    api_key = os.environ.get("PDL_API_KEY")
    if not api_key:
        print("ERROR: PDL_API_KEY not found. Check your .env file.")
        sys.exit(1)

    df = pd.read_excel(in_path)

    col_first = find_column(df, ["first name", "firstname", "first"])
    col_last = find_column(df, ["last name", "lastname", "last"])
    col_full = find_column(df, ["full name", "fullname", "name",
                                "student name", "alumni name"])
    col_prog = find_column(df, ["program", "primary program", "degree", "major"])
    col_year = find_column(df, ["grad year", "graduation year", "year",
                                "graduation date", "grad date"])
    col_url = find_column(df, ["linkedin url", "linkedin", "url"])

    missing = []
    if not ((col_first and col_last) or col_full):
        missing.append("Full Name (or First Name + Last Name)")
    if col_prog is None:
        missing.append("Program")
    if missing:
        print(f"ERROR: input file is missing required column(s): {missing}")
        print(f"Found columns: {list(df.columns)}")
        sys.exit(1)

    if col_url is None:
        col_url = "LinkedIn URL"
        df[col_url] = ""

    for c in DISCOVERY_FIELDS:
        if c not in df.columns:
            df[c] = ""
    df = df.astype({c: "object" for c in DISCOVERY_FIELDS})

    # Which rows actually need discovery?
    def has_url(v):
        return pd.notna(v) and "linkedin.com" in str(v).lower()

    todo = [i for i in df.index if not has_url(df.at[i, col_url])]
    print(f"{len(df)} rows total; {len(df) - len(todo)} already have URLs "
          f"(skipped); {len(todo)} to attempt.")
    est_credits = int(len(todo) * 0.55) + 1
    print(f"Estimated credit consumption at ~50-60% hit rate: ~{est_credits} credits.")
    if input("Proceed? (Y/N): ").strip().lower() != "y":
        print("Cancelled. No API calls made.")
        sys.exit(0)

    progress = {}
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE) as f:
            progress = json.load(f)
        print(f"Resuming: {len(progress)} records already processed.")

    stop = False
    for n, idx in enumerate(todo, 1):
        key = str(idx)
        row = df.loc[idx]
        if key in progress:
            for c, v in progress[key].items():
                df.at[idx, c] = v
            continue

        name_params = build_name_params(row, col_full, col_first, col_last)
        display = name_params.get("name") or \
            f"{name_params.get('first_name')} {name_params.get('last_name')}"
        program = str(row[col_prog]).strip() if pd.notna(row[col_prog]) else ""
        grad_year = row[col_year] if col_year else None

        rec = {"Discovery Status": "", "Likelihood": "", "Program Check": "",
               "Year Check": "", "Discovery Detail": "", "Suggested URL": "",
               "URL Source": ""}
        matched = False

        try:
            for school in SCHOOL_QUERIES:
                params = dict(name_params)
                params.update({"school": school, "min_likelihood": 2})
                resp = requests.get(PDL_ENRICH_URL, params=params,
                                    headers={"X-Api-Key": api_key}, timeout=30)

                if resp.status_code == 200:
                    body = resp.json()
                    person = body.get("data", {})
                    likelihood = body.get("likelihood")
                    edu = person.get("education") or []
                    li = person.get("linkedin_url") or ""

                    p_status, p_detail = check_program(edu, program)
                    y_status, y_detail = check_grad_year(edu, grad_year)
                    verdict = decide(likelihood, p_status, y_status)

                    rec.update({
                        "Discovery Status": verdict,
                        "Likelihood": likelihood,
                        "Program Check": p_status,
                        "Year Check": y_status,
                        "Discovery Detail": f"{p_detail}; {y_detail}"[:250],
                    })
                    if verdict == "AUTO_ACCEPT":
                        rec["URL Source"] = "auto (PDL discovery)"
                        df.at[idx, col_url] = li
                    else:
                        rec["Suggested URL"] = li
                        rec["URL Source"] = "suggested - confirm manually"
                    # Pre-fill the editable column with whatever PDL found,
                    # whether auto-accepted or merely suggested. The operator
                    # corrects or clears wrong ones; Verdict/Discovery Status
                    # show which pre-fills came from a suggestion.
                    rec["Final LinkedIn URL"] = li
                    matched = True
                    break  # stop at first successful school query

                elif resp.status_code == 402:
                    print("Out of credits (HTTP 402). Progress saved; "
                          "rerun after top-up.")
                    stop = True
                    break
                elif resp.status_code != 404:
                    rec.update({"Discovery Status": f"ERROR_{resp.status_code}",
                                "Discovery Detail": resp.text[:200]})
                    matched = True
                    break
                # 404 -> free miss; try the next school query

            if stop:
                break
            if not matched and not rec["Discovery Status"]:
                rec["Discovery Status"] = "NOT_FOUND"
                rec["Discovery Detail"] = "no match on any school query (free)"

        except requests.RequestException as e:
            rec.update({"Discovery Status": "EXCEPTION",
                        "Discovery Detail": str(e)[:200]})

        for c, v in rec.items():
            # Never overwrite a Final LinkedIn URL the operator already set
            if c == "Final LinkedIn URL":
                existing = df.at[idx, c]
                if pd.notna(existing) and str(existing).strip():
                    continue
            df.at[idx, c] = v
        progress[key] = rec
        with open(PROGRESS_FILE, "w") as f:
            json.dump(progress, f)

        print(f"[{n}/{len(todo)}] {display} ({program}) -> "
              f"{rec['Discovery Status']}"
              f" (likelihood={rec['Likelihood']}, program={rec['Program Check']})")
        time.sleep(RATE_LIMIT_SECONDS)

    # ---- backfill Final LinkedIn URL for rows that already had a URL ----
    # (rows skipped by discovery still need a value in the column that
    #  enrichment reads, so carry their existing URL across)
    for i in df.index:
        current = df.at[i, "Final LinkedIn URL"]
        if pd.isna(current) or not str(current).strip():
            existing = df.at[i, col_url] if col_url in df.columns else ""
            if pd.notna(existing) and "linkedin.com" in str(existing).lower():
                df.at[i, "Final LinkedIn URL"] = existing

    # ---- manual collection sheet ----
    keep_cols = [c for c in [col_full, col_first, col_last, col_prog, col_year]
                 if c is not None]
    need_manual = df[df["Discovery Status"].isin(["NOT_FOUND", "EXCEPTION"])][
        keep_cols + ["Discovery Status", "Final LinkedIn URL"]]
    need_confirm = df[df["Discovery Status"] == "REVIEW"][
        keep_cols + ["Final LinkedIn URL", "Suggested URL", "Likelihood",
                     "Program Check", "Year Check", "Discovery Detail"]]

    # ---- summary ----
    attempted = len(todo)
    counts = df["Discovery Status"].value_counts()
    summary = pd.DataFrame([
        ("Rows in file", len(df)),
        ("Already had URL (skipped)", len(df) - attempted),
        ("Attempted", attempted),
        ("AUTO_ACCEPT (URL filled)", counts.get("AUTO_ACCEPT", 0)),
        ("REVIEW (suggested URL to confirm)", counts.get("REVIEW", 0)),
        ("NOT_FOUND (manual collection)", counts.get("NOT_FOUND", 0)),
        ("Errors", int(sum(v for k, v in counts.items()
                           if str(k).startswith(("ERROR", "EXCEPTION"))))),
        ("Approx credits consumed",
         int(counts.get("AUTO_ACCEPT", 0)) + int(counts.get("REVIEW", 0))),
    ], columns=["Metric", "Value"])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Results", index=False)
        need_confirm.to_excel(writer, sheet_name="Confirm Suggestions", index=False)
        need_manual.to_excel(writer, sheet_name="Manual Collection", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"\nDone. Results written to {out_path}")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main()
    
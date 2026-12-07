"""
pdl_identify_crosscheck.py
---------------------------
Accuracy check: run the PDL Person IDENTIFY API (v5/person/identify) --
not Enrich, which the rest of this pipeline uses -- against the
2024-2025 Graduates dataset, and score its top-ranked candidate against
the manually-collected columns already in that file (LinkedIn Profile,
Current Title, Current Company).

WHY IDENTIFY INSTEAD OF ENRICH:
    Enrich returns a single best-guess profile or a 404. Identify returns
    up to 20 ranked candidates with a match_score (1-99), which is what
    you need to actually characterize accuracy across confidence levels
    (e.g. "how often is the top match right when score >= 90 vs 70-89?").

QUERY DESIGN (important for reading the results honestly):
    Query uses ONLY name + school ("George Mason University") + email
    (Student Email, falling back to Secondary Email) when present.
    It deliberately does NOT send Current Title/Company/LinkedIn as query
    params -- those are the ground-truth columns being scored against,
    and sending them would let PDL "match" by echoing back what you
    already typed in. Pass --no-email to reproduce the name+school-only
    "floor" scenario used in the earlier pdl_eval_output/ subset runs.

    Rows with the same (name, email) are only queried once (14 rows in
    the current dataset are exact-duplicate students); the result is
    copied to every matching row. This doesn't change accuracy, just
    avoids paying twice for the same person.

BILLING: PDL bills Identify at ONE credit per call, regardless of how
    many candidates come back (this differs from Enrich, which is
    billed per match). So credits consumed == API calls made, which
    == number of distinct (name, email) query keys attempted.

INPUT (Excel):
    Defaults to 'PDL Testing/2024-2026 Dataset.xlsx' (sheet
    '2024-2025 Graduates'), auto-detecting the header row so the title
    row above it doesn't break column detection. Any workbook with
    Student Name (+ optional email columns, LinkedIn Profile, Current
    Title, Current Company) works too.

OUTPUT (Excel):
    Sheet 'Identify Results': original columns + PDL Identify columns
        (best match score, candidate count, LinkedIn/Title/Company from
        the top candidate, and an agree/disagree verdict per field).
    Sheet 'Accuracy Summary': overall + per-score-bucket precision/
        recall on LinkedIn URL agreement, plus title/company match rates
        -- so you can pick your own accept threshold empirically instead
        of guessing one.
    Raw API responses saved to ./identify_raw/<row>_<name>.json for audit.

USAGE:
    python pdl_identify_crosscheck.py [input.xlsx] [output.xlsx] [--limit=20] [--no-email]

    Requires PDL_API_KEY in a .env file (or shell env). Run from inside
    'PDL Testing/' so it picks up the .env there, same as the other
    pdl_*.py scripts in this repo.

STATUS: untested draft -- run with --limit=10 first and read the output
    before pointing it at the full file.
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
    from dotenv import load_dotenv, find_dotenv
    load_dotenv(find_dotenv(usecwd=True))
except ImportError:
    print("Note: python-dotenv not installed (pip install python-dotenv); "
          "falling back to shell environment variables.")

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

PDL_IDENTIFY_URL = "https://api.peopledatalabs.com/v5/person/identify"
SCHOOL = "george mason university"
RATE_LIMIT_SECONDS = 1.0
PROGRESS_FILE = "pdl_identify_progress.json"
RAW_DIR = "identify_raw"

SCORE_BUCKETS = [(0, 49), (50, 69), (70, 79), (80, 89), (90, 94), (95, 99)]


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def normalize(text):
    if not text:
        return ""
    text = re.sub(r"[^a-z0-9 ]+", " ", str(text).lower())
    return re.sub(r"\s+", " ", text).strip()


def clean(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    text = str(value).strip()
    return "" if text.lower() in ("", "nan", "none", "unidentified", "n/a") else text


def find_column(df, candidates):
    lookup = {c.lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def load_dataset(path):
    """Auto-detect the header row (this workbook has a title row above it)."""
    raw = pd.read_excel(path, sheet_name=0, header=None, nrows=5)
    header_row = 0
    for i in range(len(raw)):
        vals = [str(v).strip().lower() for v in raw.iloc[i].tolist()]
        if any(v in ("student name", "full name", "name") for v in vals):
            header_row = i
            break
    df = pd.read_excel(path, sheet_name=0, header=header_row)
    df.columns = [str(c).strip() for c in df.columns]
    df = df.loc[:, ~df.columns.astype(str).str.startswith("Unnamed")]
    return df


def linkedin_slug(url):
    """Extract the /in/<slug> portion, lowercased, no trailing slash/query."""
    url = clean(url)
    if not url or "linkedin.com" not in url.lower():
        return ""
    m = re.search(r"/in/([^/?#]+)", url, re.IGNORECASE)
    return m.group(1).strip().lower().rstrip("/") if m else ""


def is_gmu_entry(edu):
    name = normalize((edu.get("school") or {}).get("name"))
    return bool(name) and ("george mason" in name or name == "gmu" or "costello" in name)


def current_job(experience):
    current = [j for j in experience or [] if not j.get("end_date")]
    if not current:
        return None
    return max(current, key=lambda j: str(j.get("start_date") or ""))


def text_verdict(manual, pdl):
    """Compare two free-text fields (title/company). Not case-sensitive."""
    m, p = normalize(manual), normalize(pdl)
    if not m and not p:
        return "Both Blank"
    if not m:
        return "Manual Blank"
    if not p:
        return "PDL No Current Job"
    if m == p:
        return "Exact Match"
    if m in p or p in m:
        return "Partial Match"
    return "Mismatch"


def linkedin_verdict(manual_url, pdl_url):
    m_slug, p_slug = linkedin_slug(manual_url), linkedin_slug(pdl_url)
    manual_present = bool(clean(manual_url))
    if not manual_present and not p_slug:
        return "Both Missing"
    if not manual_present and p_slug:
        return "Manual NA, PDL Found"
    if manual_present and not p_slug:
        return "PDL Miss"
    return "Agree" if m_slug == p_slug else "Disagree"


def build_query(row, cols, use_email):
    params = {"school": SCHOOL}
    name = clean(row.get(cols["name"])) if cols["name"] else ""
    if name:
        params["name"] = name
    if use_email:
        email = clean(row.get(cols["email"])) if cols["email"] else ""
        if not email and cols["email2"]:
            email = clean(row.get(cols["email2"]))
        if email and "@" in email:
            params["email"] = email
    return params


def extract_top_match(matches):
    if not matches:
        return None
    return max(matches, key=lambda m: m.get("match_score", 0))


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

RESULT_FIELDS = [
    "PDL Candidates", "PDL Match Score", "PDL LinkedIn URL",
    "PDL Current Title", "PDL Current Company", "PDL GMU Education Found",
    "LinkedIn Verdict", "Title Verdict", "Company Verdict",
    "Identify Status", "Checked On",
]


def main():
    argv = sys.argv[1:]
    use_email = "--no-email" not in argv
    argv = [a for a in argv if a != "--no-email"]
    limit_args = [a for a in argv if a.startswith("--limit")]
    limit = int(limit_args[0].split("=", 1)[1]) if limit_args else None
    argv = [a for a in argv if not a.startswith("--limit")]

    in_path = argv[0] if len(argv) > 0 else os.path.join(
        "..", "PDL Testing", "2024-2026 Dataset.xlsx")
    if not os.path.exists(in_path):
        # allow running from inside PDL Testing/ where the file is local
        alt = "2024-2026 Dataset.xlsx"
        in_path = alt if os.path.exists(alt) else in_path
    out_path = argv[1] if len(argv) > 1 else "Identify_Crosscheck_Results.xlsx"

    api_key = os.environ.get("PDL_API_KEY")
    if not api_key:
        print("ERROR: PDL_API_KEY not found. Check your .env file.")
        sys.exit(1)
    if not os.path.exists(in_path):
        print(f"ERROR: input file not found: {in_path}")
        sys.exit(1)

    df = load_dataset(in_path)
    os.makedirs(RAW_DIR, exist_ok=True)

    cols = {
        "name": find_column(df, ["student name", "full name", "name"]),
        "email": find_column(df, ["student email", "email"]),
        "email2": find_column(df, ["secondary email"]),
        "linkedin": find_column(df, ["linkedin profile", "linkedin url", "linkedin"]),
        "title": find_column(df, ["current title"]),
        "company": find_column(df, ["current company"]),
    }
    if not cols["name"]:
        print(f"ERROR: no Student Name / Full Name column found. "
              f"Columns: {list(df.columns)}")
        sys.exit(1)

    for c in RESULT_FIELDS:
        df[c] = ""
    df = df.astype({c: "object" for c in RESULT_FIELDS})

    # Dedupe identical (name, email) query keys so repeated rows (this
    # dataset has 14 exact-duplicate students) cost one credit, not two.
    def query_key(row):
        p = build_query(row, cols, use_email)
        return json.dumps(p, sort_keys=True)

    df["_qkey"] = df.apply(query_key, axis=1)
    unique_keys = df["_qkey"].drop_duplicates()
    todo_keys = list(unique_keys)
    if limit:
        todo_keys = todo_keys[:limit]

    print(f"{len(df)} rows total; {len(unique_keys)} distinct query keys; "
          f"{len(todo_keys)} to attempt this run (1 credit each = "
          f"{len(todo_keys)} credits max).")
    if input("Proceed? (Y/N): ").strip().lower() != "y":
        print("Cancelled. No API calls made.")
        sys.exit(0)

    progress = {}
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE) as f:
            progress = json.load(f)
        print(f"Resuming: {len(progress)} query keys already processed.")

    today = date.today().isoformat()
    key_to_rec = {}
    stop = False

    for n, qkey in enumerate(todo_keys, 1):
        if qkey in progress:
            key_to_rec[qkey] = progress[qkey]
            continue

        sample_idx = df.index[df["_qkey"] == qkey][0]
        row = df.loc[sample_idx]
        name_display = clean(row.get(cols["name"])) or "(no name)"
        params = json.loads(qkey)

        rec = {"Identify Status": "", "Checked On": today}
        try:
            resp = requests.get(
                PDL_IDENTIFY_URL, params=params,
                headers={"X-Api-Key": api_key}, timeout=30,
            )
            if resp.status_code == 200:
                body = resp.json()
                matches = body.get("matches") or []
                safe_name = re.sub(r"[^A-Za-z0-9]+", "_", name_display)[:40]
                with open(os.path.join(RAW_DIR, f"{sample_idx}_{safe_name}.json"), "w") as f:
                    json.dump(body, f)

                top = extract_top_match(matches)
                if top:
                    data = top.get("data") or {}
                    edu = data.get("education") or []
                    exp = data.get("experience") or []
                    job = current_job(exp)
                    gmu_found = any(is_gmu_entry(e) for e in edu)

                    rec.update({
                        "PDL Candidates": len(matches),
                        "PDL Match Score": top.get("match_score"),
                        "PDL LinkedIn URL": data.get("linkedin_url") or "",
                        "PDL Current Title": ((job.get("title") or {}).get("name") or "") if job else "",
                        "PDL Current Company": ((job.get("company") or {}).get("name") or "") if job else "",
                        "PDL GMU Education Found": "YES" if gmu_found else "NO",
                        "Identify Status": "MATCHED",
                    })
                else:
                    rec.update({"PDL Candidates": 0, "Identify Status": "NO_CANDIDATES"})
            elif resp.status_code == 402:
                print("Out of credits (HTTP 402). Progress saved; rerun after top-up.")
                stop = True
            elif resp.status_code == 404:
                rec.update({"PDL Candidates": 0, "Identify Status": "NOT_FOUND"})
            else:
                rec.update({"Identify Status": f"ERROR_{resp.status_code}"})
        except requests.RequestException as e:
            rec.update({"Identify Status": "EXCEPTION"})
            print(f"    network error: {str(e)[:120]}")

        if stop:
            break

        key_to_rec[qkey] = rec
        progress[qkey] = rec
        with open(PROGRESS_FILE, "w") as f:
            json.dump(progress, f)

        print(f"[{n}/{len(todo_keys)}] {name_display} -> {rec.get('Identify Status')}"
              + (f" (score={rec.get('PDL Match Score')}, "
                 f"candidates={rec.get('PDL Candidates')})"
                 if rec.get("Identify Status") == "MATCHED" else ""))
        time.sleep(RATE_LIMIT_SECONDS)

    # ---- apply results + score verdicts to every row (incl. duplicates) ----
    for idx, row in df.iterrows():
        rec = key_to_rec.get(row["_qkey"])
        if not rec:
            continue
        for c, v in rec.items():
            df.at[idx, c] = v

        manual_li = row.get(cols["linkedin"]) if cols["linkedin"] else ""
        manual_title = row.get(cols["title"]) if cols["title"] else ""
        manual_company = row.get(cols["company"]) if cols["company"] else ""

        df.at[idx, "LinkedIn Verdict"] = linkedin_verdict(manual_li, rec.get("PDL LinkedIn URL", ""))
        df.at[idx, "Title Verdict"] = text_verdict(manual_title, rec.get("PDL Current Title", ""))
        df.at[idx, "Company Verdict"] = text_verdict(manual_company, rec.get("PDL Current Company", ""))

    df = df.drop(columns=["_qkey"])

    # ---- accuracy summary ----
    scored = df[df["Identify Status"] != ""]
    li = df["LinkedIn Verdict"]
    comparable = li.isin(["Agree", "Disagree"])
    agree = (li == "Agree").sum()
    disagree = (li == "Disagree").sum()
    precision = agree / (agree + disagree) if (agree + disagree) else None

    manual_known = li.isin(["Agree", "Disagree", "PDL Miss"])
    recall = agree / manual_known.sum() if manual_known.sum() else None

    overall_rows = [
        ("Query design", f"name+school{'+email' if use_email else ' (email excluded, floor scenario)'}"),
        ("Rows in file", len(df)),
        ("Distinct query keys attempted", len(key_to_rec)),
        ("Credits consumed (approx, 1/call)",
         sum(1 for r in key_to_rec.values() if r.get("Identify Status") not in ("",))),
        ("Rows matched (PDL returned >=1 candidate)", (df["Identify Status"] == "MATCHED").sum()),
        ("Rows no candidates / not found",
         df["Identify Status"].isin(["NO_CANDIDATES", "NOT_FOUND"]).sum()),
        ("", ""),
        ("-- LinkedIn URL accuracy --", ""),
        ("Manual URL present", (df["LinkedIn Verdict"] != "").astype(bool).sum()
         - (df["LinkedIn Verdict"].isin(["Manual NA, PDL Found", "Both Missing"])).sum()),
        ("Comparable pairs (both have a URL)", comparable.sum()),
        ("Agree", agree),
        ("Disagree", disagree),
        ("Precision on comparable pairs", f"{precision:.2%}" if precision is not None else "n/a"),
        ("Recall on manual-known rows", f"{recall:.2%}" if recall is not None else "n/a"),
        ("Manual N/A but PDL found a URL", (li == "Manual NA, PDL Found").sum()),
        ("Manual has URL but PDL missed", (li == "PDL Miss").sum()),
        ("", ""),
        ("-- Current Title accuracy --", ""),
        ("Exact Match", (df["Title Verdict"] == "Exact Match").sum()),
        ("Partial Match", (df["Title Verdict"] == "Partial Match").sum()),
        ("Mismatch", (df["Title Verdict"] == "Mismatch").sum()),
        ("", ""),
        ("-- Current Company accuracy --", ""),
        ("Exact Match", (df["Company Verdict"] == "Exact Match").sum()),
        ("Partial Match", (df["Company Verdict"] == "Partial Match").sum()),
        ("Mismatch", (df["Company Verdict"] == "Mismatch").sum()),
    ]
    summary = pd.DataFrame(overall_rows, columns=["Metric", "Value"])

    bucket_rows = []
    scores = pd.to_numeric(df["PDL Match Score"], errors="coerce")
    for lo, hi in SCORE_BUCKETS:
        in_bucket = (scores >= lo) & (scores <= hi)
        sub_li = df.loc[in_bucket, "LinkedIn Verdict"]
        sub_agree = (sub_li == "Agree").sum()
        sub_disagree = (sub_li == "Disagree").sum()
        sub_precision = (sub_agree / (sub_agree + sub_disagree)
                          if (sub_agree + sub_disagree) else None)
        bucket_rows.append((
            f"{lo}-{hi}", int(in_bucket.sum()), int(sub_agree), int(sub_disagree),
            f"{sub_precision:.2%}" if sub_precision is not None else "n/a",
        ))
    buckets = pd.DataFrame(bucket_rows, columns=[
        "Match Score Range", "Rows", "LinkedIn Agree", "LinkedIn Disagree",
        "Precision"])

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Identify Results", index=False)
        summary.to_excel(writer, sheet_name="Accuracy Summary", index=False)
        buckets.to_excel(writer, sheet_name="Accuracy Summary", index=False,
                          startrow=len(summary) + 3)

    print(f"\nDone. Results written to {out_path}")
    print(summary.to_string(index=False))
    print("\nBy match-score bucket:")
    print(buckets.to_string(index=False))


if __name__ == "__main__":
    main()

"""
pdl_web_crosscheck.py
----------------------
Stage 3 (optional): for rows Stage 2 could not resolve (Needs Review = YES,
Primary Post-Grad Status = Unknown), ask Claude to search the public web for
corroborating evidence of the person's current employer/title.

This is NOT a LinkedIn scraper. It uses Claude's server-side web_search
tool, which works the way a person Googling a name + school + company
would -- it reads public search snippets and pages (news, company "our
team" pages, press releases, conference bios). LinkedIn is excluded from
results (see BLOCKED_DOMAINS) because pdl_enrich_by_url.py is already the
sanctioned, ToS-compliant path to LinkedIn data; this script only tries to
fill the gaps PDL left as "Unknown" using other public sources.

INPUT (Excel): output of pdl_enrich_by_url.py -- needs
    Student Name | Primary Program | Current Company | Current Title |
    Needs Review
(Current Company/Title may be blank for Unknown rows -- that's fine, the
search then runs on name + program + school alone.)

OUTPUT (Excel): same rows + these new columns
    Web XCheck Status | Web XCheck Evidence | Web XCheck Source URL |
    Web XCheck Confidence | Web XCheck Checked On
Plus a Summary sheet with counts.

USAGE:
    python pdl_web_crosscheck.py input.xlsx output.xlsx

    Requires ANTHROPIC_API_KEY in a .env file (or shell env) and the
    `anthropic` package (pip install anthropic).
    Only rows with Needs Review == YES are processed, so spend stays low
    and roughly proportional to how many PDL couldn't resolve.

WHAT IT DOESN'T DO:
    - Does not scrape LinkedIn (blocked from search results below).
    - Does not touch salary fields (Salary.com / O*Net / Glassdoor). Those
      are separate estimates, not employment corroboration, and mixing
      them in here would blur what each column actually verifies. O*NET
      has a real public API if you want to automate that one later;
      Glassdoor and Salary.com don't, and scraping them would violate
      their ToS -- leave those as the manual-entry columns they already
      are in build_master.py.
    - Never overwrites PDL's own columns. It only fills the Web XCheck
      columns, and flips Needs Review to NO when confidence is High.

STATUS: untested draft. Run it on a small slice first (a few rows) and
read the output before pointing it at a full cohort file -- see the
--limit flag.
"""

import os
import sys
import re
import json
import time
from datetime import date

import pandas as pd

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    print("Note: python-dotenv not installed (pip install python-dotenv); "
          "falling back to shell environment variables.")

import anthropic

# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------

MODEL = "claude-opus-5"
RATE_LIMIT_SECONDS = 1.0
PROGRESS_FILE = "pdl_webxcheck_progress.json"

# LinkedIn is excluded on purpose -- see module docstring.
BLOCKED_DOMAINS = ["linkedin.com", "www.linkedin.com"]

OUTPUT_FIELDS = [
    "Web XCheck Status", "Web XCheck Evidence", "Web XCheck Source URL",
    "Web XCheck Confidence", "Web XCheck Checked On",
]

SYSTEM_PROMPT = """You are verifying a graduate's current employment for a \
university career-outcomes report. You will be given a name, degree \
program, and (if known) a claimed current employer/title from a prior data \
source. Use web search to find PUBLIC corroborating evidence -- company \
"our team"/"leadership" pages, press releases, news articles, conference \
bios, published research, etc. Do not guess or rely on prior knowledge; \
base your answer only on what you find in this search.

When you're done searching, reply with ONLY a JSON object (no prose, no \
markdown fences) with these keys:
  "status": "Confirmed" | "Contradicted" | "Not Found"
  "evidence": one sentence describing what you found (or "" if Not Found)
  "source_url": the single best supporting URL (or "" if Not Found)
  "confidence": "High" | "Medium" | "Low"
"""


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def find_column(df, candidates):
    lookup = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def load_progress():
    if os.path.exists(PROGRESS_FILE):
        with open(PROGRESS_FILE) as f:
            return json.load(f)
    return {}


def save_progress(progress):
    with open(PROGRESS_FILE, "w") as f:
        json.dump(progress, f)


def clean(value):
    text = str(value).strip()
    return "" if text.lower() in ("", "nan", "none") else text


def build_query(row, cols):
    name = clean(row.get(cols["name"], ""))
    program = clean(row.get(cols["program"], "")) if cols["program"] else ""
    company = clean(row.get(cols["company"], "")) if cols["company"] else ""
    title = clean(row.get(cols["title"], "")) if cols["title"] else ""

    parts = [f"Name: {name}"]
    if program:
        parts.append(f"George Mason University program: {program}")
    if company:
        parts.append(f"Claimed current employer: {company}")
    if title:
        parts.append(f"Claimed current title: {title}")
    parts.append(
        "This person graduated from George Mason University's Costello "
        "College of Business. Search for public evidence of their current "
        "job."
    )
    return "\n".join(parts)


def crosscheck(client, row, cols):
    query = build_query(row, cols)
    response = client.messages.create(
        model=MODEL,
        max_tokens=2048,
        system=SYSTEM_PROMPT,
        tools=[{
            "type": "web_search_20260209",
            "name": "web_search",
            "max_uses": 4,
            "blocked_domains": BLOCKED_DOMAINS,
        }],
        messages=[{"role": "user", "content": query}],
    )
    text = "".join(b.text for b in response.content if b.type == "text")
    match = re.search(r"\{.*\}", text, re.DOTALL)
    if not match:
        return {"status": "Not Found", "evidence": "", "source_url": "",
                "confidence": "Low"}
    try:
        data = json.loads(match.group(0))
    except json.JSONDecodeError:
        return {"status": "Not Found", "evidence": "", "source_url": "",
                "confidence": "Low"}
    return {
        "status": data.get("status", "Not Found"),
        "evidence": data.get("evidence", ""),
        "source_url": data.get("source_url", ""),
        "confidence": data.get("confidence", "Low"),
    }


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    args = [a for a in sys.argv[1:] if not a.startswith("--limit")]
    limit_args = [a for a in sys.argv[1:] if a.startswith("--limit")]
    limit = int(limit_args[0].split("=", 1)[1]) if limit_args else None

    if len(args) != 2:
        print("Usage: python pdl_web_crosscheck.py input.xlsx output.xlsx [--limit=10]")
        sys.exit(1)
    in_path, out_path = args

    if not os.environ.get("ANTHROPIC_API_KEY"):
        print("ANTHROPIC_API_KEY not set (.env or shell env). Aborting.")
        sys.exit(1)

    df = pd.read_excel(in_path)
    df.columns = [str(c).strip() for c in df.columns]

    cols = {
        "name": find_column(df, ["student name", "full name", "name"]),
        "program": find_column(df, ["primary program", "program"]),
        "company": find_column(df, ["current company"]),
        "title": find_column(df, ["current title"]),
        "review": find_column(df, ["needs review"]),
    }
    if not cols["name"] or not cols["review"]:
        print("Input is missing 'Student Name' and/or 'Needs Review' columns.")
        sys.exit(1)

    for field in OUTPUT_FIELDS:
        if field not in df.columns:
            df[field] = ""

    client = anthropic.Anthropic()
    progress = load_progress()

    todo = df[df[cols["review"]].astype(str).str.upper().eq("YES")]
    if limit:
        todo = todo.head(limit)
    print(f"{len(todo)} row(s) to check ({len(progress)} already done in a "
          f"prior run).")

    for idx, row in todo.iterrows():
        key = str(idx)
        if key in progress:
            result = progress[key]
        else:
            try:
                result = crosscheck(client, row, cols)
            except anthropic.APIStatusError as e:
                print(f"Row {idx} ({row[cols['name']]}): API error "
                      f"{e.status_code}, skipping")
                continue
            progress[key] = result
            save_progress(progress)
            time.sleep(RATE_LIMIT_SECONDS)

        df.at[idx, "Web XCheck Status"] = result["status"]
        df.at[idx, "Web XCheck Evidence"] = result["evidence"]
        df.at[idx, "Web XCheck Source URL"] = result["source_url"]
        df.at[idx, "Web XCheck Confidence"] = result["confidence"]
        df.at[idx, "Web XCheck Checked On"] = str(date.today())

        if result["status"] == "Confirmed" and result["confidence"] == "High":
            df.at[idx, cols["review"]] = "NO"

        print(f"Row {idx} ({row[cols['name']]}): {result['status']} "
              f"({result['confidence']})")

    with pd.ExcelWriter(out_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Results", index=False)
        checked = df.loc[todo.index, "Web XCheck Status"]
        summary = pd.DataFrame({
            "Metric": ["Rows checked", "Confirmed", "Contradicted", "Not Found"],
            "Count": [
                len(todo),
                (checked == "Confirmed").sum(),
                (checked == "Contradicted").sum(),
                (checked == "Not Found").sum(),
            ],
        })
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"Wrote {out_path}")


if __name__ == "__main__":
    main()

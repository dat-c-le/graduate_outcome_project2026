"""
onet_match_titles.py
---------------------
Stage 1 of the O*NET salary automation: resolves each unique "Current
Title" in the cohort file to candidate O*NET-SOC occupations via O*NET's
keyword search, WITHOUT auto-picking a match -- title search on messy
real-world job titles is not reliable enough to trust blindly (a spot
check on "Head Coach & Community Manager" put the correct occupation 3rd
out of 851 results, not 1st).

Titles already decided in soc_crosswalk.xlsx (see soc_crosswalk.py) get
their Confirmed SOC Code pre-filled from it, marked "crosswalk" in the
Source column, so a past correction isn't re-litigated on every file.
Everything else is left blank for a human.

INPUT (Excel): a cohort workbook with a "Current Title" column
    default: PDL Testing/Compilation of 2024 - 2026 Database.xlsx,
             sheet "Compiled Graduates"
    Current Company / Employer Industry are shown as context when present.

OUTPUT (Excel): onet_title_review.xlsx -- one row per unique title, with
    example companies/industries, the top 5 O*NET-SOC candidates, and
    Confirmed SOC Code / Rationale / Review Flag columns. Fill in the blank
    Confirmed SOC Codes (and ideally a Rationale for anything that isn't
    Candidate 1) before running onet_fill_salaries.py, which re-checks the
    flags.

USAGE:
    python onet_match_titles.py
    python onet_match_titles.py "path/to/input.xlsx" --sheet "Sheet1" \
        --title-col "Current Title" --out onet_title_review.xlsx

Caches every search result to onet_title_search_cache.json, keyed by the
normalized title text, so re-running after adding new graduates only
calls the API for genuinely new titles.
"""

import argparse
import json
import os
import sys

import pandas as pd
from openpyxl.utils import get_column_letter

from onet_client import search_titles, OnetError
from soc_crosswalk import load_crosswalk, normalize, review_flags, title_key

DEFAULT_INPUT = "PDL Testing/Compilation of 2024 - 2026 Database.xlsx"
DEFAULT_SHEET = "Compiled Graduates"
DEFAULT_TITLE_COL = "Current Title"
DEFAULT_COMPANY_COL = "Current Company"
DEFAULT_INDUSTRY_COL = "Employer Industry"
DEFAULT_OUTPUT = "onet_title_review.xlsx"
CACHE_FILE = "onet_title_search_cache.json"
TOP_N = 5
MAX_EXAMPLES = 3


def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE) as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w") as f:
        json.dump(cache, f, indent=2)


def examples(df, titles, col):
    """title -> '; '-joined distinct values of col (up to MAX_EXAMPLES)."""
    if col not in df.columns:
        return {}
    out = {}
    for title, value in zip(titles, df[col]):
        value = normalize(value) if pd.notna(value) else ""
        if not title or not value:
            continue
        seen = out.setdefault(title, [])
        if value not in seen and len(seen) < MAX_EXAMPLES:
            seen.append(value)
    return {t: "; ".join(v) for t, v in out.items()}


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("input", nargs="?", default=DEFAULT_INPUT)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument("--title-col", default=DEFAULT_TITLE_COL)
    parser.add_argument("--company-col", default=DEFAULT_COMPANY_COL)
    parser.add_argument("--industry-col", default=DEFAULT_INDUSTRY_COL)
    parser.add_argument("--out", default=DEFAULT_OUTPUT)
    args = parser.parse_args()

    if not os.path.exists(args.input):
        print(f"ERROR: input file not found: {args.input}")
        sys.exit(1)

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    df.columns = [str(c).strip() for c in df.columns]
    if args.title_col not in df.columns:
        print(f"ERROR: column '{args.title_col}' not found in {args.input} "
              f"[{args.sheet}]. Columns present: {list(df.columns)}")
        sys.exit(1)

    row_titles = [normalize(t) if pd.notna(t) else "" for t in df[args.title_col]]
    titles = pd.Series([t for t in row_titles if t])
    counts = titles.value_counts()
    unique_titles = sorted(counts.index, key=lambda t: (-counts[t], t.lower()))
    companies = examples(df, row_titles, args.company_col)
    industries = examples(df, row_titles, args.industry_col)

    print(f"{len(unique_titles)} unique title(s) across {len(titles)} row(s) "
          f"with a Current Title.")

    cache = load_cache()
    crosswalk = load_crosswalk()
    rows = []
    api_calls = 0
    prefilled = 0
    for title in unique_titles:
        if title in cache:
            candidates = cache[title]
        else:
            try:
                candidates = search_titles(title, top_n=TOP_N)
            except OnetError as e:
                print(f"  [error] '{title}': {e}")
                candidates = []
            cache[title] = candidates
            save_cache(cache)
            api_calls += 1

        known = crosswalk.get(title_key(title))
        soc = known["SOC Code"] if known else ""
        candidate_codes = [c["code"] for c in candidates]
        if known:
            prefilled += 1

        row = {
            "Current Title": title,
            "Occurrences": int(counts[title]),
            "Example Companies": companies.get(title, ""),
            "Example Industries": industries.get(title, ""),
            "Confirmed SOC Code": soc,
            "Source": "crosswalk" if known else "",
            "Rationale": known["Rationale"] if known else "",
            "Review Flag": "; ".join(review_flags(soc, candidate_codes)),
        }
        for i in range(TOP_N):
            if i < len(candidates):
                c = candidates[i]
                row[f"Candidate {i + 1}"] = f"{c['title']} ({c['code']})"
            else:
                row[f"Candidate {i + 1}"] = ""
        rows.append(row)

    print(f"{api_calls} new API call(s) made this run "
          f"({len(unique_titles) - api_calls} served from cache).")
    print(f"{prefilled} title(s) pre-filled from the crosswalk; "
          f"{len(unique_titles) - prefilled} need a human decision.")

    review_df = pd.DataFrame(rows)
    col_order = (["Current Title", "Occurrences", "Example Companies", "Example Industries"]
                 + [f"Candidate {i + 1}" for i in range(TOP_N)]
                 + ["Confirmed SOC Code", "Source", "Rationale", "Review Flag"])
    review_df = review_df[col_order]
    widths = [42, 12, 40, 30] + [45] * TOP_N + [18, 11, 45, 40]

    with pd.ExcelWriter(args.out, engine="openpyxl") as writer:
        review_df.to_excel(writer, sheet_name="Review", index=False)
        ws = writer.sheets["Review"]
        for i, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(i)].width = width
        ws.freeze_panes = "B2"

    print(f"\nWrote {args.out} -- {len(review_df)} title(s) to review.")
    print("Next: open it and fill in 'Confirmed SOC Code' for each blank row "
          "(paste the code from whichever Candidate column is the right "
          "occupation, or look one up yourself if none of the 5 fit). Use "
          "Example Companies to judge -- the same title can be a different "
          "occupation at a different employer. If you pick anything other "
          "than Candidate 1, say why in 'Rationale'. Then run:\n"
          f"    python onet_fill_salaries.py {args.out}")


if __name__ == "__main__":
    main()

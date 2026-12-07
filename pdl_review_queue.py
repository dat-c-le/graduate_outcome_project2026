#!/usr/bin/env python3
"""
pdl_review_queue.py
---------------------
Spot-check / audit queue generator for the CCB Graduate Outcomes Pipeline.
Not one of the pipeline's automated stages (A1/A2/B1/B2) -- a separate
human-review step, built after a real incident: Student B's A1
`auto` match was confidently wrong, and it was only caught by accident
during an unrelated review pass, because `auto`/`manual-url` rows never
get a second look by design (that's what makes them cheap). This script
makes that second look possible without reviewing everything by hand from
scratch each time.

Makes NO PDL calls and costs nothing -- it only reads an existing A1 or B1
output workbook and re-exports the rows worth a human glance.

INPUT (Excel):
    Any A1 or B1 output workbook (pdl_a1_enrich.py's or
    pdl_b1_enrich_by_url.py's --out/output file). Reads the first sheet
    by default, or --sheet if given. Filters to rows where match_method
    is "auto" or "manual-url" -- i.e. every row where PDL provided a
    confirmed identity + profile, whether or not a human ever looked at
    that specific URL. Rows still pending (blank match_method),
    unresolved, or hand-filled are out of scope here -- those already
    get a human's attention through A2/B2 by design.

OUTPUT (Excel):
    One row per auto/manual-url record, with:
        Stu G Num (stable key, if present in the source -- use this for
        any merge-back, not row position, same reasoning as A1/B1's
        derived-filename fix and the A2 queue's G-Num keying)
        Stu First Name | Stu Last Name | Awarded Degree Program
        LinkedIn URL | Current Title | Current Company | match_method
        Review Verdict  (blank; dropdown: Accurate / Wrong Person /
                          Stale Job Info / Other)
        Review Notes    (blank; your free-text explanation)
    Plus a Summary sheet with counts by match_method.

    This script does not merge verdicts back into the source file --
    it's an export only. Correcting a "Wrong Person" or "Stale Job Info"
    verdict means going back to the source workbook and applying
    CLAUDE.md's existing rules by hand (A2's wrong-match reset, or the
    stale-data rule that leaves match_method untouched).

USAGE:
    python pdl_review_queue.py PDL_B1_Enriched_Results.xlsx review_queue.xlsx
    python pdl_review_queue.py PDL_A1_Identity_Results.xlsx review_queue_a1.xlsx --sheet "A1 Results"
"""

from __future__ import annotations

import argparse
import sys

import pandas as pd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

REVIEWABLE_METHODS = {"auto", "manual-url"}

QUEUE_COLUMNS = [
    "Stu G Num", "Stu First Name", "Stu Last Name", "Awarded Degree Program",
    "LinkedIn URL", "Current Title", "Current Company", "match_method",
]

HDR_FILL = PatternFill("solid", fgColor="1F3864")
HDR_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=10)
INPUT_FILL = PatternFill("solid", fgColor="FFF2CC")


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
    return "" if text.lower() in ("", "nan", "none") else text


def main() -> None:
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input", help="A1 or B1 output .xlsx to pull rows from")
    ap.add_argument("output", help="Review queue .xlsx to write")
    ap.add_argument("--sheet", default=0, help="Sheet name (default: first sheet)")
    args = ap.parse_args()

    df = pd.read_excel(args.input, sheet_name=args.sheet)
    df.columns = [str(c).strip() for c in df.columns]

    col_method = find_column(df, ["match_method"])
    if not col_method:
        sys.exit(f"ERROR: no 'match_method' column found. Columns: {list(df.columns)}")

    col_map = {
        "Stu G Num": find_column(df, ["stu g num", "g num", "gnum"]),
        "Stu First Name": find_column(df, ["stu first name", "first name"]),
        "Stu Last Name": find_column(df, ["stu last name", "last name"]),
        "Awarded Degree Program": find_column(df, ["awarded degree program", "program"]),
        "LinkedIn URL": find_column(df, ["linkedin url", "final linkedin url", "linkedin"]),
        "Current Title": find_column(df, ["current title"]),
        "Current Company": find_column(df, ["current company"]),
    }
    missing = [k for k, v in col_map.items() if v is None and k != "Stu G Num"]
    if missing:
        print(f"Note: source is missing column(s) {missing} -- those will be blank "
              f"in the queue.")

    mask = df[col_method].astype(str).str.strip().str.lower().isin(REVIEWABLE_METHODS)
    reviewable = df[mask].copy()
    if reviewable.empty:
        sys.exit("No auto/manual-url rows found in this file -- nothing to review.")

    queue = pd.DataFrame(index=reviewable.index)
    for out_col in QUEUE_COLUMNS:
        src_col = col_map.get(out_col, out_col if out_col == "match_method" else None)
        if out_col == "match_method":
            src_col = col_method
        queue[out_col] = reviewable[src_col].map(clean) if src_col else ""
    queue["Review Verdict"] = ""
    queue["Review Notes"] = ""

    counts = df[col_method].astype(str).str.strip().str.lower().value_counts()

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        queue.to_excel(writer, sheet_name="Review Queue", index=False)
        ws = writer.sheets["Review Queue"]

        for c, header in enumerate(queue.columns, start=1):
            cell = ws.cell(row=1, column=c)
            cell.fill = HDR_FILL
            cell.font = HDR_FONT
            cell.alignment = Alignment(horizontal="center", wrap_text=True)
        for r in range(2, len(queue) + 2):
            for c in range(1, len(queue.columns) + 1):
                ws.cell(row=r, column=c).font = BODY_FONT

        verdict_col = list(queue.columns).index("Review Verdict") + 1
        notes_col = list(queue.columns).index("Review Notes") + 1
        for r in range(2, len(queue) + 2):
            ws.cell(row=r, column=verdict_col).fill = INPUT_FILL
            ws.cell(row=r, column=notes_col).fill = INPUT_FILL

        dv = DataValidation(
            type="list",
            formula1='"Accurate,Wrong Person,Stale Job Info,Other"',
            allow_blank=True,
        )
        dv.prompt = "Does this LinkedIn URL/profile data check out?"
        ws.add_data_validation(dv)
        dv.add(f"{get_column_letter(verdict_col)}2:{get_column_letter(verdict_col)}{len(queue) + 1}")

        for c, header in enumerate(queue.columns, start=1):
            width = 45 if header == "LinkedIn URL" else 22
            ws.column_dimensions[get_column_letter(c)].width = width
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = f"A1:{get_column_letter(len(queue.columns))}{len(queue) + 1}"

        summary = pd.DataFrame(
            [("Total rows in source", len(df))]
            + [(f"match_method = {k}", int(v)) for k, v in counts.items()]
            + [("Rows in this review queue", len(queue))],
            columns=["Metric", "Value"],
        )
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"Wrote {args.output} -- {len(queue)} row(s) to review "
          f"(out of {len(df)} total rows in {args.input}).")
    print("No PDL calls made -- this is a local export only.")


if __name__ == "__main__":
    main()

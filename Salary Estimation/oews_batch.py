"""
oews_batch.py
--------------
Phase 1 of the batch OEWS pipeline: reads real rows (Current Title /
Current Company / Location) out of 3_batches_test.xlsx and, for each,
saves the top 3 SOC candidates from title_match.py into a review workbook
with a blank "Chosen SOC" column.

This does NOT fetch OEWS wages. A first version auto-picked the top-1
candidate and fetched wages for it directly -- a real test run showed that
was unsafe: title matching has genuine ties (e.g. "Audit Staff" landed on
13-1071 HR Specialists instead of 13-2011 Accountants/Auditors purely by
tiebreak order) and no-employer-context failures ("Teller" top-matched to
"Fortune Teller" / Entertainers, when the employer was a bank). So this
step stops after matching and hands you the top 5 candidates to pick from
by hand; oews_fill_wages.py then fetches wages only for what you chose.

Titles you've already reviewed in a past run are recognized via
title_overrides.json (written by oews_fill_wages.py) and marked "Already
reviewed" with Chosen SOC pre-filled -- they won't show fresh candidates
to re-pick from. This is a plain saved-lookup table, not a trained model:
it only ever recalls an exact title it's seen verbatim before.

Each "Candidate N SOC" cell carries the official BLS definition for that
occupation as a hover comment (from soc_2018_definitions.xlsx) -- the score
alone can't tell you which tied candidate is actually right; reading what
the occupation covers usually can.

Never writes to 3_batches_test.xlsx -- only reads it.

Titles decided in the project-root soc_crosswalk.xlsx (shared with the
O*NET scripts -- see soc_crosswalk.py) are pre-filled too, truncated from
the O*NET-SOC code to the 6-digit BLS SOC (15-2051.01 -> 15-2051), so BLS
and O*NET use the same occupation decision for the same title. Status says
"From SOC crosswalk"; title_overrides.json still wins if both have one.

Usage:
    python oews_batch.py                 # first 10 rows of Sample Batch 1
    python oews_batch.py --limit 20
    python oews_batch.py --sheet "Sample Batch 2" --limit 5
    python oews_batch.py --source "../../PDL_B1_Enriched_Results__20_Records_5.0.xlsx"
        # any cohort file: first sheet, all rows; Student from Stu First/Last Name
"""

import argparse
import sys
from datetime import datetime
from pathlib import Path

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

from title_match import definition_for, get_override, match_title

PROJECT_ROOT = Path(__file__).resolve().parents[2]
sys.path.insert(0, str(PROJECT_ROOT))
from soc_crosswalk import load_crosswalk, title_key  # noqa: E402

SCRIPT_DIR = Path(__file__).resolve().parent
SOURCE_XLSX = SCRIPT_DIR.parent / "3_batches_test.xlsx"  # stays in PDL Testing, not moved here
RESULTS_DIR = SCRIPT_DIR / "oews_batch_results"

TOP_N = 5
STATUS_HEADER = "Status"
CHOSEN_HEADER = "Chosen SOC (fill in)"

HEADERS = (
    ["Row", "Student", "Title", "Company", "Location", STATUS_HEADER]
    + [h for i in range(1, TOP_N + 1) for h in
       (f"Candidate {i} SOC", f"Candidate {i} Title", f"Candidate {i} Score")]
    + [CHOSEN_HEADER]
)


def read_rows(sheet_name, limit, source=SOURCE_XLSX):
    wb = openpyxl.load_workbook(source, read_only=True, data_only=True)
    ws = wb[sheet_name] if sheet_name else wb.worksheets[0]
    rows = ws.iter_rows(values_only=True)
    header = next(rows)
    idx = {name: i for i, name in enumerate(header)}

    out = []
    for i, row in enumerate(rows):
        if limit is not None and len(out) >= limit:
            break
        title = row[idx["Current Title"]]
        if not title:
            continue
        out.append({
            "row": i + 2,  # 1-indexed + header row, matches the source sheet's row number
            "student": (row[idx["Student Name"]] if "Student Name" in idx else
                        " ".join(str(row[idx[c]] or "") for c in ("Stu First Name", "Stu Last Name")
                                 if c in idx).strip()),
            "title": title,
            "company": row[idx["Current Company"]],
            "location": row[idx["Location"]],
        })
    return out


def build_review_rows(entries):
    review_rows = []
    already_reviewed = 0
    crosswalk = load_crosswalk(PROJECT_ROOT / "soc_crosswalk.xlsx")
    for e in entries:
        base = [e["row"], e["student"], e["title"], e["company"], e["location"]]

        override = get_override(e["title"])
        known = crosswalk.get(title_key(e["title"]))
        if not override and known:
            bls_soc = known["SOC Code"][:7]  # O*NET-SOC 15-2051.01 -> BLS SOC 15-2051
            override = {"soc_code": bls_soc, "soc_title": known["SOC Title"],
                        "_status": f"From SOC crosswalk (O*NET {known['SOC Code']})"}
        if override:
            already_reviewed += 1
            row = base + [override.get("_status", "Already reviewed"), override["soc_code"],
                          override.get("soc_title"), "known"]
            row += [None, None, None] * (TOP_N - 1)
            row.append(override["soc_code"])  # Chosen SOC pre-filled from history
            review_rows.append(row)
            continue

        match = match_title(e["title"])
        candidates = match["matches"][:TOP_N]
        row = base + ["Needs review"]
        for i in range(TOP_N):
            if i < len(candidates):
                c = candidates[i]
                row += [c["soc_code"], c["soc_title"], c["score"]]
            else:
                row += [None, None, None]
        row.append(None)  # Chosen SOC -- blank, human fills in
        review_rows.append(row)
    return review_rows, already_reviewed


def write_workbook(review_rows, out_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Review"
    ws.append(HEADERS)
    for cell in ws[1]:
        cell.font = Font(bold=True)

    for row in review_rows:
        ws.append(row)

    chosen_col = len(HEADERS)
    fill = PatternFill(start_color="FFF9C4", end_color="FFF9C4", fill_type="solid")
    for r in range(2, len(review_rows) + 2):
        ws.cell(row=r, column=chosen_col).fill = fill

    candidate_soc_cols = [HEADERS.index(f"Candidate {i} SOC") + 1 for i in range(1, TOP_N + 1)]
    for r in range(2, len(review_rows) + 2):
        for col in candidate_soc_cols:
            cell = ws.cell(row=r, column=col)
            if not cell.value:
                continue
            definition = definition_for(cell.value)
            if definition:
                comment = Comment(definition, "BLS SOC 2018 Manual")
                comment.width, comment.height = 400, 220
                cell.comment = comment

    for i in range(1, len(HEADERS) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 20
    ws.column_dimensions["C"].width = 32  # Title
    ws.column_dimensions["D"].width = 26  # Company
    ws.freeze_panes = "A2"
    wb.save(out_path)


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--source", default=None,
                        help="Cohort workbook to read (default: PDL Testing/3_batches_test.xlsx)")
    parser.add_argument("--sheet", default=None,
                        help="Sheet (default: 'Sample Batch 1' for the default source, else first sheet)")
    parser.add_argument("--limit", type=int, default=None,
                        help="Max rows (default: 10 for the default source, else all)")
    args = parser.parse_args()

    source = Path(args.source).resolve() if args.source else SOURCE_XLSX
    if not args.source:
        args.sheet = args.sheet or "Sample Batch 1"
        args.limit = args.limit if args.limit is not None else 10

    entries = read_rows(args.sheet, args.limit, source)
    print(f"Read {len(entries)} rows from {source.name} -> {args.sheet or 'first sheet'!r}")

    review_rows, already_reviewed = build_review_rows(entries)
    if already_reviewed:
        print(f"{already_reviewed} title(s) already decided -- Chosen SOC pre-filled from title_overrides.json or soc_crosswalk.xlsx (see Status)")

    RESULTS_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    tag = (args.sheet if not args.source else source.stem).replace(" ", "_").lower()
    out_path = RESULTS_DIR / f"review_{tag}_{stamp}.xlsx"
    write_workbook(review_rows, out_path)

    print(f"\nSaved review workbook to: {out_path}")
    print(f"Fill in '{CHOSEN_HEADER}' (copy a candidate code, or type your own SOC), then run:")
    print(f'  python oews_fill_wages.py "{out_path}"')


if __name__ == "__main__":
    main()

"""
onet_fill_salaries.py
-----------------------
Stage 2 of the O*NET salary automation: takes the human-reviewed title ->
SOC mapping from onet_match_titles.py's output and writes O*NET wage data
into the cohort workbook.

O*NET's Web Services API only publishes NATIONAL annual wage percentiles
at the 10th / median / 90th percentile (no 25th/75th, no state/MSA
breakdown -- see onet_client.py). That is a different shape of data from
this workbook's existing "O*Net Estimated Salary (25th/50th/75th
Percentile)" columns, which were built from a different, more granular
process -- so this script does NOT touch those columns. It adds five NEW
columns instead:
    O*NET WS SOC Code | O*NET WS SOC Title |
    O*NET WS Estimated Salary (10th Percentile) |
    O*NET WS Estimated Salary (Median) |
    O*NET WS Estimated Salary (90th Percentile)

The target workbook is edited IN PLACE (a timestamped backup is written
first). If the sheet has an Excel Table (this project's cohort file uses
one -- "CompiledGrads"), the new columns are appended to the end of that
table and its filter range is extended to match, so Excel won't flag the
file as needing repair when it's reopened.

INPUT:
    review file: output of onet_match_titles.py, with "Confirmed SOC Code"
                 filled in for the titles you want salary data for
    target workbook: the cohort file whose "Current Title" column the
                 review titles came from

USAGE:
    python onet_fill_salaries.py onet_title_review.xlsx
    python onet_fill_salaries.py onet_title_review.xlsx \
        --target "PDL Testing/Compilation of 2024 - 2026 Database.xlsx" \
        --sheet "Compiled Graduates" --title-col "Current Title" \
        --table "CompiledGrads"

Caches every wage lookup to onet_wage_cache.json.
"""

import argparse
import json
import os
import shutil
import sys
from datetime import datetime

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter, range_boundaries
from openpyxl.worksheet.table import TableColumn

from onet_client import get_occupation_title, get_wage_outlook, OnetError
from soc_crosswalk import (load_crosswalk, normalize, review_flags, save_crosswalk,
                           title_key, upsert)

DEFAULT_TARGET = "PDL Testing/Compilation of 2024 - 2026 Database.xlsx"
DEFAULT_SHEET = "Compiled Graduates"
DEFAULT_TITLE_COL = "Current Title"
DEFAULT_TABLE = "CompiledGrads"
CACHE_FILE = "onet_wage_cache.json"

NEW_COLUMNS = [
    "O*NET WS SOC Code",
    "O*NET WS SOC Title",
    "O*NET WS Estimated Salary (10th Percentile)",
    "O*NET WS Estimated Salary (Median)",
    "O*NET WS Estimated Salary (90th Percentile)",
    "O*NET WS Review Flag",
    "O*NET WS Rationale",
]
MONEY_COLUMNS = NEW_COLUMNS[2:5]

def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE) as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w") as f:
        json.dump(cache, f, indent=2)


def _cell(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()


def load_review(review_path):
    """title -> {"soc", "candidates" (codes in rank order), "rationale"} for
    every review row with a Confirmed SOC Code."""
    review = pd.read_excel(review_path, sheet_name="Review")
    review.columns = [str(c).strip() for c in review.columns]
    candidate_cols = sorted((c for c in review.columns if c.startswith("Candidate ")),
                            key=lambda c: int(c.split()[-1]))
    out = {}
    for _, row in review.iterrows():
        title = normalize(_cell(row.get("Current Title")))
        soc = _cell(row.get("Confirmed SOC Code"))
        if not (title and soc):
            continue
        codes = []
        for col in candidate_cols:
            val = _cell(row.get(col))
            if val.endswith(")") and "(" in val:
                codes.append(val[val.rfind("(") + 1:-1])
        out[title] = {"soc": soc, "candidates": codes,
                      "rationale": _cell(row.get("Rationale"))}
    return out


def load_soc_titles(review_path):
    """Recover the human-readable title for each confirmed SOC code from
    whichever Candidate column it was copied out of."""
    review = pd.read_excel(review_path, sheet_name="Review")
    review.columns = [str(c).strip() for c in review.columns]
    candidate_cols = [c for c in review.columns if c.startswith("Candidate ")]
    soc_titles = {}
    for _, row in review.iterrows():
        soc = str(row.get("Confirmed SOC Code", "") or "").strip()
        if not soc:
            continue
        for col in candidate_cols:
            val = str(row.get(col, "") or "")
            if val.endswith(f"({soc})"):
                soc_titles[soc] = val[:val.rfind("(")].strip()
                break
    return soc_titles


def extend_table(ws, table_name, new_headers):
    """Append columns to an existing openpyxl Table + its autofilter range,
    so Excel doesn't flag the file as needing repair on open. Returns the
    column index of the last PRE-EXISTING column (new columns start after it)."""
    tbl = ws.tables[table_name]
    min_col, min_row, max_col, max_row = range_boundaries(tbl.ref)
    existing_ids = [c.id for c in tbl.tableColumns]
    next_id = max(existing_ids) + 1 if existing_ids else 1

    for i, header in enumerate(new_headers):
        col = max_col + 1 + i
        ws.cell(row=min_row, column=col, value=header)
        tbl.tableColumns.append(TableColumn(id=next_id + i, name=header))

    new_max_col = max_col + len(new_headers)
    new_ref = (f"{get_column_letter(min_col)}{min_row}:"
               f"{get_column_letter(new_max_col)}{max_row}")
    tbl.ref = new_ref
    if tbl.autoFilter is not None:
        tbl.autoFilter.ref = new_ref
    return max_col


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("review", help="Output of onet_match_titles.py with Confirmed SOC Code filled in")
    parser.add_argument("--target", default=DEFAULT_TARGET)
    parser.add_argument("--sheet", default=DEFAULT_SHEET)
    parser.add_argument("--title-col", default=DEFAULT_TITLE_COL)
    parser.add_argument("--table", default=DEFAULT_TABLE)
    args = parser.parse_args()

    if not os.path.exists(args.review):
        print(f"ERROR: review file not found: {args.review}")
        sys.exit(1)
    if not os.path.exists(args.target):
        print(f"ERROR: target workbook not found: {args.target}")
        sys.exit(1)

    review = load_review(args.review)
    title_to_soc = {t: r["soc"] for t, r in review.items()}
    print(f"{len(title_to_soc)} title(s) have a Confirmed SOC Code in {args.review}.")
    if not title_to_soc:
        print("Nothing to do -- fill in 'Confirmed SOC Code' in the review file first.")
        sys.exit(0)
    soc_titles = load_soc_titles(args.review)

    crosswalk = load_crosswalk()
    flags = {}
    for title, r in review.items():
        known = crosswalk.get(title_key(title))
        if not r["rationale"] and known and known["SOC Code"] == r["soc"]:
            r["rationale"] = known["Rationale"]
        f = review_flags(r["soc"], r["candidates"], known["SOC Code"] if known else "")
        if f and not r["rationale"]:
            f.append("no rationale given")
        flags[title] = "; ".join(f)
        if known and not soc_titles.get(r["soc"]) and known["SOC Code"] == r["soc"]:
            soc_titles[r["soc"]] = known["SOC Title"]
    flagged = {t: f for t, f in flags.items() if f}
    if flagged:
        print(f"\n{len(flagged)} title(s) flagged for a second look "
              "(written to 'O*NET WS Review Flag'):")
        for t, f in flagged.items():
            print(f"  - {t} -> {title_to_soc[t]}: {f}")
        print()

    # Hand-entered codes aren't in any Candidate column, so fetch their titles.
    for soc in sorted(set(title_to_soc.values())):
        if not soc_titles.get(soc):
            try:
                soc_titles[soc] = get_occupation_title(soc) or ""
            except OnetError as e:
                print(f"  [error] title for SOC {soc}: {e}")

    unique_socs = sorted(set(title_to_soc.values()))
    cache = load_cache()
    wages = {}
    api_calls = 0
    for soc in unique_socs:
        if soc in cache:
            wages[soc] = cache[soc]
            continue
        try:
            outlook = get_wage_outlook(soc)
        except OnetError as e:
            print(f"  [error] SOC {soc}: {e}")
            outlook = None
        cache[soc] = outlook
        wages[soc] = outlook
        save_cache(cache)
        api_calls += 1
    print(f"{api_calls} new wage lookup(s) made this run "
          f"({len(unique_socs) - api_calls} served from cache).")

    # ---- backup before touching the target workbook ----
    backup = (f"{os.path.splitext(args.target)[0]}"
              f"_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
    shutil.copy2(args.target, backup)
    print(f"Backup written: {backup}")

    # Many columns in this workbook (including Current Title) are formulas
    # -- some pulling from an external linked workbook. Loading normally
    # preserves those formulas so they survive the save below; loading a
    # SEPARATE data_only=True copy is the only way to read the cached text
    # those formulas evaluate to (data_only=True permanently flattens
    # formulas to static values on save, so that copy is read-only and is
    # never itself saved).
    wb = load_workbook(args.target)
    wb_values = load_workbook(args.target, data_only=True)
    if args.sheet not in wb.sheetnames:
        print(f"ERROR: sheet '{args.sheet}' not found in {args.target}")
        sys.exit(1)
    ws = wb[args.sheet]
    ws_values = wb_values[args.sheet]

    header_row = [str(c.value).strip() if c.value is not None else "" for c in ws[1]]
    if args.title_col not in header_row:
        print(f"ERROR: column '{args.title_col}' not found in {args.target} [{args.sheet}]")
        sys.exit(1)
    title_col_idx = header_row.index(args.title_col) + 1

    already_present = [h for h in NEW_COLUMNS if h in header_row]
    new_col_idx = {h: header_row.index(h) + 1 for h in already_present}
    headers_to_add = [h for h in NEW_COLUMNS if h not in already_present]
    if already_present:
        print(f"Columns already present, will overwrite their values: {already_present}")

    if headers_to_add:
        if args.table in ws.tables:
            old_max_col = extend_table(ws, args.table, headers_to_add)
            start_col = old_max_col + 1
        else:
            print(f"Note: table '{args.table}' not found on this sheet -- "
                  "adding columns without extending a table/filter range.")
            start_col = ws.max_column + 1
            for i, h in enumerate(headers_to_add):
                ws.cell(row=1, column=start_col + i, value=h)
        for i, h in enumerate(headers_to_add):
            new_col_idx[h] = start_col + i

    filled = 0
    skipped_no_match = 0
    for r in range(2, ws.max_row + 1):
        title = normalize(ws_values.cell(row=r, column=title_col_idx).value or "")
        if not title:
            continue
        soc = title_to_soc.get(title)
        if not soc:
            skipped_no_match += 1
            continue

        outlook = wages.get(soc)
        ws.cell(row=r, column=new_col_idx["O*NET WS SOC Code"], value=soc)
        ws.cell(row=r, column=new_col_idx["O*NET WS SOC Title"], value=soc_titles.get(soc, ""))
        ws.cell(row=r, column=new_col_idx["O*NET WS Review Flag"], value=flags.get(title) or None)
        ws.cell(row=r, column=new_col_idx["O*NET WS Rationale"],
                value=review[title]["rationale"] or None)
        if outlook:
            ws.cell(row=r, column=new_col_idx["O*NET WS Estimated Salary (10th Percentile)"],
                    value=outlook.get("10th"))
            ws.cell(row=r, column=new_col_idx["O*NET WS Estimated Salary (Median)"],
                    value=outlook.get("median"))
            ws.cell(row=r, column=new_col_idx["O*NET WS Estimated Salary (90th Percentile)"],
                    value=outlook.get("90th"))
        for col_name in MONEY_COLUMNS:
            ws.cell(row=r, column=new_col_idx[col_name]).number_format = '"$"#,##0'
        filled += 1

    for col_name in NEW_COLUMNS:
        ws.column_dimensions[get_column_letter(new_col_idx[col_name])].width = 22

    try:
        wb.save(args.target)
    except PermissionError:
        os.remove(backup)
        sys.exit(f"\nERROR: can't write {args.target} -- is it open in Excel? "
                 "Close it and re-run (wage lookups are cached, nothing is re-fetched).")
    print(f"\nWrote {args.target}")
    print(f"  Rows filled: {filled}")
    print(f"  Rows with a title but no Confirmed SOC Code (left blank): {skipped_no_match}")

    # Record every confirmed decision so the next review file pre-fills it.
    added, changed = 0, []
    for title, r in review.items():
        existed = title_key(title) in crosswalk
        prev = upsert(crosswalk, title, r["soc"], soc_titles.get(r["soc"], ""), r["rationale"])
        if prev:
            changed.append(f"{title}: {prev} -> {r['soc']}")
        elif not existed:
            added += 1
    try:
        save_crosswalk(crosswalk)
        print(f"  Crosswalk: {added} added, {len(changed)} changed ({len(crosswalk)} total)")
        for c in changed:
            print(f"    changed {c}")
    except PermissionError:
        print("  WARNING: soc_crosswalk.xlsx is open in Excel -- decisions NOT saved "
              "to the crosswalk. Close it and re-run to record them.")


if __name__ == "__main__":
    main()

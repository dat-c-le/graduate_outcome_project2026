"""
oews_fill_wages.py
--------------------
Phase 2 of the batch OEWS pipeline: takes a review workbook produced by
oews_batch.py, after you've filled in the "Chosen SOC (fill in)" column by
hand, and fetches OEWS wage percentiles for each chosen SOC. Rows left
blank are skipped. Writes a NEW workbook (never overwrites your reviewed
file) with wage columns appended.

Also records each Chosen SOC into title_overrides.json (via
title_match.save_override), so the next oews_batch.py run recognizes that
exact title and skips re-showing candidates for it.

Warns (rather than silently writing blank wages) if OEWS has no data at
ANY geography level for a Chosen SOC -- a real test run hand-typed
13-1120 (a "Broad" group code, one level up from the real occupation
codes) instead of 13-1121 (Meeting, Convention, and Event Planners), and
it came back with every wage blank, identical to what genuine BLS
suppression looks like. Note this can't just check "is it a Detailed
code": some Broad/Minor group rollups (e.g. 27-3000 Media and
Communication Workers) DO have real published OEWS data despite not
being in the Detailed reference lists -- so the actual signal for "this
code is probably wrong" is no data at all, not merely "not Detailed".

Usage:
    python oews_fill_wages.py "oews_batch_results/review_sample_batch_1_....xlsx"
"""

import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Font

from oews_fetch import fetch_with_fallback
from title_match import save_override

# Shared location rules (project root) -- same placement as Salary.com uses.
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
from location_utils import oews_area_order  # noqa: E402

PERCENTILES = ["annual_10th", "annual_25th", "annual_median", "annual_75th", "annual_90th"]
LABELS = {"annual_10th": "10th", "annual_25th": "25th", "annual_median": "Median",
          "annual_75th": "75th", "annual_90th": "90th"}
# Used only when the review sheet has no Location column (older review files).
# Otherwise each row's areas come from oews_area_order(Location): DC-metro
# cities -> DC metro -> state -> national; elsewhere -> own state -> national;
# blank/Remote -> Virginia -> national. Previously EVERY row used this fixed
# DC order, so a Dallas grad was priced on DC/VA wages.
AREA_ORDER = ["washington_msa", "virginia", "national"]

CHOSEN_HEADER = "Chosen SOC (fill in)"
WAGE_HEADERS = ["Area Used", "10th", "25th", "Median", "75th", "90th"]


def main():
    if len(sys.argv) != 2:
        print('Usage: python oews_fill_wages.py "path/to/reviewed_workbook.xlsx"')
        sys.exit(1)
    in_path = Path(sys.argv[1])

    wb = openpyxl.load_workbook(in_path, data_only=True)
    ws = wb["Review"]
    header = [c.value for c in ws[1]]
    if CHOSEN_HEADER not in header:
        print(f"Column {CHOSEN_HEADER!r} not found -- is this a review workbook from oews_batch.py?")
        sys.exit(1)
    chosen_col = header.index(CHOSEN_HEADER) + 1
    row_col = header.index("Row") + 1 if "Row" in header else None
    student_col = header.index("Student") + 1 if "Student" in header else None
    title_col = header.index("Title") + 1 if "Title" in header else None
    loc_col = header.index("Location") + 1 if "Location" in header else None

    for h in WAGE_HEADERS:
        if h not in header:
            cell = ws.cell(row=1, column=ws.max_column + 1, value=h)
            cell.font = Font(bold=True)
    header = [c.value for c in ws[1]]
    wage_cols = {h: header.index(h) + 1 for h in WAGE_HEADERS}

    fetched, skipped, invalid = 0, 0, 0
    for r in range(2, ws.max_row + 1):
        soc = ws.cell(row=r, column=chosen_col).value
        if not soc:
            skipped += 1
            continue
        soc = str(soc).strip()

        area_order = AREA_ORDER
        if loc_col:
            location = ws.cell(row=r, column=loc_col).value
            area_order = oews_area_order(location)
            if not area_order:
                ws.cell(row=r, column=wage_cols["Area Used"],
                        value=f"not priced: unusable location {location!r}")
                skipped += 1
                continue

        area_used, data, series_labels = fetch_with_fallback(soc, PERCENTILES, LABELS, area_order)
        by_id = {s["seriesID"]: s["data"] for s in data.get("Results", {}).get("series", [])}

        ws.cell(row=r, column=wage_cols["Area Used"], value=area_used)
        wages = {}
        for series_id, label in series_labels.items():
            entries = by_id.get(series_id, [])
            value = entries[0]["value"] if entries else None
            try:
                value = int(value)
            except (TypeError, ValueError):
                value = None  # BLS uses "-" for withheld/suppressed values
            wages[label] = value
            ws.cell(row=r, column=wage_cols[label], value=value)

        src_row = ws.cell(row=r, column=row_col).value if row_col else r
        student = ws.cell(row=r, column=student_col).value if student_col else ""

        if all(v is None for v in wages.values()):
            invalid += 1
            print(f"Row {src_row} ({student}): SOC {soc!r} has NO OEWS data at any geography level "
                  f"(even national) -- likely a typo (e.g. a Broad/Minor group code, not a real "
                  f"occupation code) or an occupation OEWS doesn't cover. Not saved as an override.")
            continue

        if title_col:
            title = ws.cell(row=r, column=title_col).value
            if title:
                save_override(title, soc)

        fetched += 1
        median = wages["Median"]
        median_str = f"${median:,}" if median is not None else "N/A"
        print(f"Row {src_row} ({student}): SOC {soc} -> {area_used}, median={median_str}")

    out_path = in_path.with_name(in_path.stem + "_wages.xlsx")
    wb.save(out_path)
    print(f"\nFetched wages for {fetched} row(s), skipped {skipped} row(s) (blank SOC or unusable location), "
          f"{invalid} SOC code(s) with no OEWS data at any level (likely wrong).")
    print(f"Saved to: {out_path}")


if __name__ == "__main__":
    main()

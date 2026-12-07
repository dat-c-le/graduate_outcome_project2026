"""
build_master.py
---------------
Appends an enriched cohort file into the Master Career Outcomes workbook.

The Master workbook is the single source for Power BI: all school years
stacked in one sheet, sliceable by School Year + Level of Education +
Concentration + Primary Program.

USAGE:
    python build_master.py enriched_cohort.xlsx
    python build_master.py enriched_cohort.xlsx --master Master_Career_Outcomes.xlsx

WHAT IT DOES:
    1. Reads the enriched cohort file.
    2. Derives Level of Education, Concentration, School Year and Term from
       Primary Program / Graduation Date (existing values are preserved).
    3. Creates the Master workbook if it doesn't exist, otherwise appends.
    4. De-duplicates on Student Name + Primary Program + Graduation Date,
       keeping the NEWEST record so quarterly refreshes update people in
       place rather than creating duplicates.
    5. Writes three sheets:
         Master        - all records, all years (Power BI reads this)
         History       - one snapshot row per person per refresh date,
                         appended every run, for trend reporting
         Summary       - counts by school year / level / concentration

SAFETY:
    A timestamped backup of the existing Master is written before any
    changes, so a bad run is always recoverable.
"""

import os
import shutil
import sys
from datetime import datetime

import pandas as pd

from outcomes_fields import add_derived_columns

DEFAULT_MASTER = "Master_Career_Outcomes.xlsx"

# Column order for the Master sheet. Any extra columns in the cohort file
# are appended after these, so nothing is ever silently dropped.
PREFERRED_ORDER = [
    "School Year", "Term", "Student Name", "Student Email", "Secondary Email",
    "LinkedIn Profile", "LinkedIn URL (PDL)",
    "Level of Education", "Concentration", "Primary Program", "Secondary Program",
    "Graduation Date", "Primary Post-Grad Status",
    "Current Title", "Job Type", "Current Company", "Current Industry",
    "Location", "Years of Experience", "Years Experience (Post-Grad)",
    "Salary.com Estimated Salary",
    "O*Net Estimated Salary (25th Percentile)",
    "O*Net Estimated Salary (50th Percentile)",
    "O*Net Estimated Salary (75th Percentile)",
    "Glassdoor Estimated Salary",
    "Career Services Estimated Salary",
    "Data Freshness", "PDL Job Last Updated", "Enrich Status",
    "Last Refreshed", "Needs Review", "Notes",
]

# Identity for de-duplication across refreshes
KEY_COLUMNS = ["Student Name", "Primary Program", "Graduation Date"]


def find_column(df, candidates):
    lookup = {str(c).lower().strip(): c for c in df.columns}
    for cand in candidates:
        if cand in lookup:
            return lookup[cand]
    return None


def normalize_headers(df):
    """Trim stray whitespace in column names (e.g. 'Estimated Salary ')."""
    df.columns = [str(c).strip() for c in df.columns]
    return df


def order_columns(df):
    """Preferred columns first (those present), then everything else."""
    present = [c for c in PREFERRED_ORDER if c in df.columns]
    rest = [c for c in df.columns if c not in present]
    return df[present + rest]


def build_key(df):
    """Case-insensitive dedup key across the identity columns."""
    parts = []
    for col in KEY_COLUMNS:
        if col in df.columns:
            parts.append(df[col].astype(str).str.strip().str.lower())
        else:
            parts.append(pd.Series([""] * len(df), index=df.index))
    return parts[0].str.cat(parts[1:], sep="||")


def main():
    args = [a for a in sys.argv[1:]]
    if not args:
        print("Usage: python build_master.py enriched_cohort.xlsx "
              "[--master Master_Career_Outcomes.xlsx]")
        sys.exit(1)

    cohort_path = args[0]
    master_path = DEFAULT_MASTER
    if "--master" in args:
        master_path = args[args.index("--master") + 1]

    if not os.path.exists(cohort_path):
        print(f"ERROR: cohort file not found: {cohort_path}")
        sys.exit(1)

    # ---- read cohort ----
    cohort = normalize_headers(pd.read_excel(cohort_path))
    print(f"Read {len(cohort)} rows from {cohort_path}")

    prog_col = find_column(cohort, ["primary program", "program"]) or "Primary Program"
    grad_col = find_column(cohort, ["graduation date", "grad date"]) or "Graduation Date"

    cohort = add_derived_columns(cohort, program_col=prog_col, grad_col=grad_col)
    cohort["Last Refreshed"] = cohort.get(
        "Last Refreshed", pd.Series([""] * len(cohort))
    ).replace("", datetime.now().strftime("%Y-%m-%d"))
    cohort["_source_file"] = os.path.basename(cohort_path)

    years = sorted(y for y in cohort["School Year"].dropna().unique() if str(y).strip())
    print(f"School year(s) detected: {', '.join(years) if years else '(none)'}")

    # ---- merge with existing master ----
    if os.path.exists(master_path):
        backup = (f"{os.path.splitext(master_path)[0]}"
                  f"_backup_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        shutil.copy2(master_path, backup)
        print(f"Backup written: {backup}")

        existing = normalize_headers(pd.read_excel(master_path, sheet_name="Master"))
        print(f"Existing master: {len(existing)} rows")

        combined = pd.concat([existing, cohort], ignore_index=True)
        combined["_key"] = build_key(combined)
        before = len(combined)
        # keep='last' -> the incoming cohort wins for people already present
        combined = combined.drop_duplicates(subset="_key", keep="last")
        updated = before - len(combined)
        combined = combined.drop(columns=["_key"])
        print(f"Updated {updated} existing record(s); "
              f"added {len(combined) - len(existing)} new record(s)")

        try:
            history = pd.read_excel(master_path, sheet_name="History")
        except Exception:
            history = pd.DataFrame()
    else:
        print(f"No existing master found - creating {master_path}")
        combined = cohort.copy()
        history = pd.DataFrame()

    combined = order_columns(combined)

    # ---- history snapshot ----
    snapshot = combined.copy()
    snapshot.insert(0, "Snapshot Date", datetime.now().strftime("%Y-%m-%d"))
    history = pd.concat([history, snapshot], ignore_index=True) \
        if len(history) else snapshot

    # ---- summary ----
    summary_rows = [("Total records in master", len(combined))]
    for col in ["School Year", "Level of Education", "Concentration"]:
        if col in combined.columns:
            summary_rows.append((f"--- by {col} ---", ""))
            counts = combined[col].fillna("(blank)").replace("", "(blank)").value_counts()
            summary_rows.extend((str(k), int(v)) for k, v in counts.items())
    summary = pd.DataFrame(summary_rows, columns=["Metric", "Count"])

    with pd.ExcelWriter(master_path, engine="openpyxl") as writer:
        combined.to_excel(writer, sheet_name="Master", index=False)
        history.to_excel(writer, sheet_name="History", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)

    print(f"\nDone. Master workbook written to {master_path}")
    print(f"  Master sheet:  {len(combined)} records")
    print(f"  History sheet: {len(history)} snapshot rows")
    print("\nPower BI: connect to the 'Master' sheet and slice by "
          "School Year / Level of Education / Concentration.")


if __name__ == "__main__":
    main()
    
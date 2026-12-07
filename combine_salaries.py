"""
combine_salaries.py
-------------------
Puts the three Stage C salary sources side by side for one cohort file:

    Salary.com      salcom_salary_results__<input>.xlsx      (salcom_fill_salaries.py)
    OpenWeb Ninja   own_salary_results__<input>.xlsx         (own_fill_salaries.py)
    BLS OEWS        PDL Testing/Salary Estimation/oews_batch_results/
                    review_<input>_*_wages.xlsx              (oews_batch.py -> oews_fill_wages.py)

Side by side + spread ONLY -- no blended "combined salary" (decided
2026-10-06; a blend is a methodology choice that needs sign-off).

Compared figure = each source's MEDIAN TOTAL pay (changed 2026-10-06 from
base pay, to match the headline figure Glassdoor/Salary.com show):
    Salary.com  Comp50 -- total cash compensation
    OWN         median_salary -- Glassdoor "median total pay"
    BLS         OEWS annual median wage -- includes commissions/production
                bonuses but not other bonuses, so it can sit a little below
                the other two for bonus-heavy roles
Base pay from both vendors is still in the file ("... Base ...") for reference.
An OWN figure whose salary period isn't YEAR is left out of the comparison
(never converted silently).

Stale check: each source file is a snapshot. A source row whose Current
Title / Company / Location no longer matches the input file (e.g. edited in
B2 after that source ran) is shown as "stale" and its numbers are left out --
re-run that source to refresh it.

Internships are not counted (title_utils.is_internship): shown, flagged, but
left out of the comparison columns and every Summary count.

Cohort comparability (CLAUDE.md): "Months Since Graduation" is included on
every row, and the Summary sheet reports coverage counts only -- no
cross-row medians. Duplicate rows (same student, "Duplicate Of Row" set)
are kept but excluded from the Summary counts.

USAGE:
    python combine_salaries.py "PDL_B1_Enriched_Results__20_Records_5.0.xlsx"
    python combine_salaries.py <input> --salcom X.xlsx --own Y.xlsx --oews Z_wages.xlsx
"""

import argparse
import glob
import os
import sys
from datetime import date, datetime, timedelta
from pathlib import Path

import pandas as pd

from location_utils import normalize
from own_fill_salaries import OWN_COLUMNS
from title_utils import is_internship

OEWS_DIR = Path("PDL Testing/Salary Estimation/oews_batch_results")
SPREAD_FLAG = 0.5  # flag when highest median is >50% above the lowest

ID_COLUMNS = ["Stu First Name", "Stu Last Name", "Stu G Num", "Awarded Degree Program",
              "Awarded Degree Term", "Awarded Degree Graduation Date", "LinkedIn URL", "Current Title",
              "Current Company", "Location", "match_method", "Duplicate Of Row"]

SALCOM_COLS = {"SALCOM Total Comp (25th)": "Salary.com Total Comp 25th",
               "SALCOM Total Comp (50th)": "Salary.com Total Comp Median",
               "SALCOM Total Comp (75th)": "Salary.com Total Comp 75th",
               "SALCOM Base Salary (25th)": "Salary.com Base 25th",
               "SALCOM Base Salary (50th)": "Salary.com Base Median",
               "SALCOM Base Salary (75th)": "Salary.com Base 75th",
               "SALCOM Job Level": "Salary.com Job Level",
               "SALCOM Location Basis": "Salary.com Location Basis",
               "SALCOM Lookup": "Salary.com Lookup"}
# Every column own_fill_salaries.py writes, under the same names -- taken from
# that script so the two can't drift apart. (Before 2026-10-06 only the three
# BASE-pay fields were carried, so Glassdoor's headline TOTAL pay range -- e.g.
# Operations Analyst, Chantilly: $78K-$124K -- never appeared here.)
OWN_COLS = {c: c for c in OWN_COLUMNS if c != "OWN Experience Bucket"}
BLS_COLS = {"Chosen SOC (fill in)": "BLS SOC", "10th": "BLS 10th", "25th": "BLS 25th",
            "Median": "BLS Median", "75th": "BLS 75th", "90th": "BLS 90th",
            "Area Used": "BLS Area Used"}

MEDIANS = {"Salary.com": "Salary.com Total Comp Median", "OWN": "OWN Median Salary",
           "BLS": "BLS Median"}


def key(title, company, location):
    return tuple(normalize(v).lower() for v in (title, company, location))


def num(v):
    try:
        f = float(v)
        return None if pd.isna(f) else f
    except (TypeError, ValueError):
        return None


def to_date(v):
    if isinstance(v, (datetime, pd.Timestamp)):
        return v.date()
    f = num(v)
    if f is not None and f > 20000:  # Excel serial date
        return date(1899, 12, 30) + timedelta(days=int(f))
    return None


def latest_oews(stem):
    pattern = str(OEWS_DIR / f"review_{stem.replace(' ', '_').lower()}_*_wages.xlsx")
    files = sorted(glob.glob(pattern), key=os.path.getmtime)
    return files[-1] if files else None


def attach_positional(base, path, cols, label, status_col):
    """Salary.com / OWN outputs are the input rows + extra columns, same order."""
    if not path or not os.path.exists(path):
        script = "salcom_fill_salaries.py" if label == "Salary.com" else "own_fill_salaries.py"
        print(f"  {label}: no file ({path}) -- not run yet for this input; run {script}")
        base[status_col] = f"not run yet ({script})"
        return
    src = pd.read_excel(path)
    if len(src) != len(base):
        sys.exit(f"ERROR: {path} has {len(src)} rows, input has {len(base)} -- not the same file.")
    stale = 0
    for i in range(len(base)):
        b, s = base.iloc[i], src.iloc[i]
        if not normalize(b["Current Title"]):
            continue
        if key(b["Current Title"], b["Current Company"], b["Location"]) != \
           key(s.get("Current Title"), s.get("Current Company"), s.get("Location")):
            base.at[base.index[i], status_col] = "stale"
            stale += 1
            continue
        for src_col, out_col in cols.items():
            if src_col in src.columns:
                base.at[base.index[i], out_col] = s[src_col]
        # "ok" only if the source actually priced the row; otherwise say why
        # (e.g. "not priced: skipped (quota/rate limit (HTTP 429))").
        lookup_col = next((c for c in src.columns if c.endswith(" Lookup")), None)
        lookup = normalize(s.get(lookup_col)) if lookup_col else ""
        unpriced = lookup.startswith(("skipped", "error", "no-data", "bad-location"))
        base.at[base.index[i], status_col] = f"not priced: {lookup}" if unpriced else "ok"
    print(f"  {label}: {path}" + (f" -- {stale} stale row(s) left out" if stale else ""))


def attach_bls(base, path):
    if not path or not os.path.exists(path):
        print("  BLS: no *_wages.xlsx for this input -- not run yet; run oews_batch.py --source, "
              "fill Chosen SOC, then oews_fill_wages.py")
        base["BLS Status"] = "not run yet (oews_batch.py -> oews_fill_wages.py)"
        return
    src = pd.read_excel(path, sheet_name="Review")
    stale = 0
    for _, s in src.iterrows():
        i = int(s["Row"]) - 2  # Excel row -> 0-based position
        if not 0 <= i < len(base):
            continue
        b = base.iloc[i]
        if key(b["Current Title"], b["Current Company"], b["Location"]) != \
           key(s.get("Title"), s.get("Company"), s.get("Location")):
            base.at[base.index[i], "BLS Status"] = "stale"
            stale += 1
            continue
        for src_col, out_col in BLS_COLS.items():
            if src_col in src.columns:
                base.at[base.index[i], out_col] = s[src_col]
        # Say WHY a row has no BLS figure instead of a silent "ok" with blanks.
        area = normalize(s.get("Area Used"))
        if not normalize(s.get("Chosen SOC (fill in)")):
            status = "not priced: no SOC chosen"
        elif area.startswith("not priced"):
            status = area
        elif num(s.get("Median")) is None:
            status = "no OEWS data for this SOC/area"
        else:
            status = "ok"
        base.at[base.index[i], "BLS Status"] = status
    print(f"  BLS: {path}" + (f" -- {stale} stale row(s) left out" if stale else ""))


def compare(row):
    if is_internship(row.get("Current Title")):
        return pd.Series({"Sources Compared": 0, "Review Flags": "internship -- not counted"})
    vals = {}
    flags = []
    for src, col in MEDIANS.items():
        v = num(row.get(col))
        if v is None:
            continue
        if src == "OWN" and normalize(row.get("OWN Salary Period")).upper() not in ("", "YEAR"):
            flags.append(f"OWN period {row.get('OWN Salary Period')} (left out)")
            continue
        vals[src] = v
    for src, status_col in (("Salary.com", "Salary.com Status"), ("OWN", "OWN Status"),
                            ("BLS", "BLS Status")):
        status = normalize(row.get(status_col))
        if status == "stale":
            flags.append(f"{src} stale -- re-run")
        elif status.startswith("not priced") and "internship" not in status:
            flags.append(f"{src} {status}")
        elif normalize(row.get(status_col)).startswith("not run"):
            flags.append(f"{src} not run yet")
    bls_status = normalize(row.get("BLS Status"))
    if bls_status not in ("", "ok", "stale") and not bls_status.startswith("not run"):
        flags.append(f"BLS {bls_status}")
    if num(row.get("OWN Salary Count")) == 0 and "OWN" in vals:
        flags.append("OWN based on 0 salaries")
    level = normalize(row.get("Salary.com Job Level"))
    if level and not level.lower().startswith("entry"):
        flags.append(f"Salary.com level '{level}' (not entry)")
    if any("national" in normalize(row.get(c)).lower()
           for c in ("Salary.com Location Basis", "BLS Area Used")):
        flags.append("a source priced at national level")
    out = {"Sources Compared": len(vals), "Lowest Median": None, "Highest Median": None,
           "Spread %": None}
    if vals:
        lo, hi = min(vals.values()), max(vals.values())
        out.update({"Lowest Median": lo, "Highest Median": hi,
                    "Lowest Source": min(vals, key=vals.get),
                    "Highest Source": max(vals, key=vals.get)})
        if len(vals) > 1:
            out["Spread %"] = round((hi - lo) / lo * 100, 1)
            if (hi - lo) / lo > SPREAD_FLAG:
                flags.append(f"sources disagree >{int(SPREAD_FLAG * 100)}%")
    out["Review Flags"] = "; ".join(flags) or None
    return pd.Series(out)


def main():
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="Side-by-side salary comparison across sources.")
    ap.add_argument("input", help="The cohort workbook the sources were run on")
    ap.add_argument("--salcom")
    ap.add_argument("--own")
    ap.add_argument("--oews", help="oews_fill_wages.py output (*_wages.xlsx)")
    ap.add_argument("--out")
    args = ap.parse_args()

    stem = Path(args.input).stem
    here = Path(args.input).parent  # source outputs are written next to the input
    salcom = args.salcom or str(here / f"salcom_salary_results__{stem}.xlsx")
    own = args.own or str(here / f"own_salary_results__{stem}.xlsx")
    oews = args.oews or latest_oews(stem)

    base = pd.read_excel(args.input)
    out = base[[c for c in ID_COLUMNS if c in base.columns]].copy()
    if "Awarded Degree Graduation Date" in out.columns:
        grad = out["Awarded Degree Graduation Date"].map(to_date)
        out["Awarded Degree Graduation Date"] = grad
        today = date.today()
        out["Months Since Graduation"] = grad.map(
            lambda d: round((today - d).days / 30.44, 1) if d else None)

    for c in [*SALCOM_COLS.values(), *OWN_COLS.values(), *BLS_COLS.values()]:
        out[c] = None
    out = out.astype("object")
    print("Sources:")
    attach_positional(out, salcom, SALCOM_COLS, "Salary.com", "Salary.com Status")
    attach_positional(out, own, OWN_COLS, "OWN", "OWN Status")
    attach_bls(out, oews)

    has_title = out["Current Title"].map(lambda v: bool(normalize(v)))
    cmp = out[has_title].apply(compare, axis=1)
    out = out.join(cmp)

    # Summary: coverage counts only (no cross-row medians -- cohort comparability).
    not_dup = out.get("Duplicate Of Row", pd.Series(index=out.index)).map(lambda v: not normalize(v))
    intern = out["Current Title"].map(is_internship)
    students = out[has_title & not_dup & ~intern]
    summary = [("Rows in file", len(out)),
               ("Internships (not counted)", int((has_title & not_dup & intern).sum())),
               ("Unique students with a title (excl. internships)", len(students))]
    for src, col in MEDIANS.items():
        summary.append((f"{src}: priced", int(students[col].map(num).notna().sum())))
    for src, sc in (("Salary.com", "Salary.com Status"), ("OWN", "OWN Status"),
                    ("BLS", "BLS Status")):
        summary.append((f"{src}: stale rows (re-run needed)", int((students[sc] == "stale").sum())))
    summary += [(f"Priced by {n} source(s)", int((students["Sources Compared"] == n).sum()))
                for n in (3, 2, 1, 0)]
    summary.append(("Rows with review flags", int(students["Review Flags"].notna().sum())))

    path = args.out or str(here / f"combined_salaries__{stem}.xlsx")
    try:
        with pd.ExcelWriter(path, engine="openpyxl") as w:
            out.to_excel(w, sheet_name="Combined", index=False)
            pd.DataFrame(summary, columns=["Metric", "Value"]).to_excel(w, sheet_name="Summary", index=False)
            ws = w.sheets["Combined"]
            ws.freeze_panes = "C2"
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = 16
    except PermissionError:
        sys.exit(f"ERROR: can't write {path} -- is it open in Excel? Close it and re-run.")
    print(f"\nWrote {path}")
    for m, v in summary:
        print(f"  {m}: {v}")


if __name__ == "__main__":
    main()

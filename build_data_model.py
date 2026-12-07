"""Build 'CCB Data Model.xlsx': star-schema tables for Power BI from the Master Sheet,
the ZR & GD salary workbook, and the per-degree graduation dates.

Tables (one sheet + Excel Table each):
  Dim_Graduate     PK Stu G Num          one row per student (job/identity from the student's first row)
  Fact_Degree      PK DegreeKey          one row per awarded degree (Master Sheet row)
  Dim_Program      PK ProgramKey         Level of Education + Concentration
  Dim_Term         PK TermKey            Year*10 + season (Spring=1, Summer=2, Fall=3)
  Fact_Salary      PK SalaryKey          one row per student per source (priced students only)
  Dim_Source       PK SourceKey
  Dim_MatchMethod  PK match_method
  README           relationships + suggested DAX

Usage:  python build_data_model.py [--out "CCB Data Model.xlsx"]
"""
import argparse
import re
import sys

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

MASTER = "Fall 2023 - Summer 2026 (Master Sheet).xlsx"
SALARY = "ZR & GD Estimate Salary (updated).xlsx"
DATES = "Fall 2023 - Summer 2026 (Master Sheet - Estimated Salary Excluded).xlsx"
DATES_SHEET = "Degrees Awarded per Term - CCB"
ZR_SHEET, GD_SHEET = "(Zip Recruiter) Salary Estimate", "(Glassdoor) Salary Estimate"

SEASON_RANK = {"Spring": 1, "Summer": 2, "Fall": 3}
GAP_RATIO = 3.0          # flag when one source is > 3x the other
GD_HIGH = 300_000        # flag Glassdoor salaries above this
FOUNDER_RE = re.compile(
    r"\b(co-?founder|founder|co-?owner|owner|proprietor|ceo|chief executive officer|"
    r"self[- ]employed|managing member)\b|^(?!.*\bvice\b)(?!.*assistant to).*\bpresident\b",
    re.I)

MATCH_METHODS = [
    ("auto", "PDL resolved it unaided", 1, True),
    ("manual-url", "Human found the URL, PDL enriched from it", 2, False),
    ("hand-filled", "Human entered the data", 3, False),
    ("unverified", "Job found by hand from a non-LinkedIn source; identity not confirmed", 4, False),
    ("unresolved", "No identity found, no data available", 5, False),
]


def txt(s):
    return s.fillna("").astype(str).str.strip()


def term_key(term):
    season, year = term.split()
    return int(year) * 10 + SEASON_RANK[season]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--out", default="CCB Data Model.xlsx")
    ap.add_argument("--zr-file", help="Read ZipRecruiter results from this file's first sheet instead of the salary workbook")
    ap.add_argument("--gd-file", help="Read Glassdoor results from this file's first sheet instead of the salary workbook")
    args = ap.parse_args()

    m = pd.read_excel(MASTER)
    zr = pd.read_excel(args.zr_file) if args.zr_file else pd.read_excel(SALARY, sheet_name=ZR_SHEET)
    gd = pd.read_excel(args.gd_file) if args.gd_file else pd.read_excel(SALARY, sheet_name=GD_SHEET)
    base = list(m.columns)
    for name, d in (("ZipRecruiter", zr), ("Glassdoor", gd)):
        if len(d) != len(m) or not d[base].fillna("").astype(str).equals(m.fillna("").astype(str)):
            sys.exit(f"ERROR: {name} sheet's student columns differ from the Master Sheet -- rerun salaries first")
    m["Source Row"] = m.index + 2

    # ---- graduation dates per degree. Matched on G num + term only: concentration spellings differ
    # between files ("Management Information System" vs "...Systems"), and a student has one date per term.
    dates = pd.read_excel(DATES, sheet_name=DATES_SHEET)
    k = ["Stu G Num", "Awarded Degree Term"]
    dd = dates[k + ["Awarded Degree Graduation Date"]].drop_duplicates()
    if dd.duplicated(k).any():
        sys.exit(f"ERROR: some students have 2+ graduation dates in one term: {dd[dd.duplicated(k, keep=False)].head()}")
    m = m.merge(dd, on=k, how="left")
    missing = m["Awarded Degree Graduation Date"].isna().sum()
    if missing:
        print(f"WARNING: {missing} degree rows have no graduation date")
    m["GraduationDate"] = pd.to_datetime(m["Awarded Degree Graduation Date"])

    # ---- Dim_Term
    terms = sorted(m["Awarded Degree Term"].unique(), key=term_key)
    dim_term = pd.DataFrame({"TermKey": [term_key(t) for t in terms], "TermName": terms})
    dim_term["Year"] = dim_term.TermKey // 10
    dim_term["Season"] = dim_term.TermName.str.split().str[0]
    dim_term["SortOrder"] = dim_term.TermKey
    # main commencement = the most common graduation date in the term (May for Spring, not the June conferral)
    main_date = m.groupby("Awarded Degree Term")["GraduationDate"].agg(lambda s: s.mode().iloc[0])
    dim_term["TermEndDate"] = dim_term.TermName.map(main_date)
    dim_term["Degrees Awarded"] = dim_term.TermName.map(m["Awarded Degree Term"].value_counts())

    # ---- Dim_Program
    prog = m[["Level of Education", "Concentration"]].drop_duplicates().sort_values(
        ["Level of Education", "Concentration"]).reset_index(drop=True)
    prog.insert(0, "ProgramKey", prog.index + 1)
    m = m.merge(prog, on=["Level of Education", "Concentration"], how="left")

    # ---- Fact_Degree
    m = m.sort_values("Source Row").reset_index(drop=True)
    m["TermKey"] = m["Awarded Degree Term"].map(term_key)
    m["Degree # for Student"] = m.groupby("Stu G Num").cumcount() + 1
    fact_degree = pd.DataFrame({
        "DegreeKey": range(1, len(m) + 1),
        "Stu G Num": m["Stu G Num"],
        "TermKey": m["TermKey"],
        "ProgramKey": m["ProgramKey"],
        "GraduationDate": m["GraduationDate"],
        "Degree # for Student": m["Degree # for Student"],
        "Is First Degree Row": (m["Degree # for Student"] == 1).astype(int),
        "Source Row": m["Source Row"],
    })

    # ---- Dim_Graduate (job/identity from the student's first row)
    first = m[m["Degree # for Student"] == 1].copy()
    agg = m.groupby("Stu G Num").agg(**{
        "Degree Count": ("DegreeKey" if "DegreeKey" in m else "Source Row", "count"),
        "First TermKey": ("TermKey", "min"),
        "Latest TermKey": ("TermKey", "max"),
        "Latest GraduationDate": ("GraduationDate", "max"),
    }).reset_index()
    title = txt(first["Current Title"])
    jtype = txt(first["Job Type"])
    dim_grad = first[["Stu G Num", "Stu First Name", "Stu Last Name", "Full Name", "Stu Email - Other",
                      "LinkedIn URL", "Current Title", "Job Type", "Current Company", "Location",
                      "Employer Industry", "Inferred Salary", "match_method", "Notes", "Enrich Status"]].copy()
    dim_grad["Has Job"] = ((title != "") | (txt(first["Current Company"]) != "")).astype(int).values
    dim_grad["Is Internship"] = (jtype.str.lower().eq("internship")
                                 | title.str.contains(r"\bintern\b|\binternship\b", case=False, regex=True)).astype(int).values
    dim_grad = dim_grad.merge(agg, on="Stu G Num", how="left")

    # ---- Fact_Salary: one row per student per source, from the student's first row; priced rows only
    zr = zr.assign(**{"Source Row": zr.index + 2})
    gd = gd.assign(**{"Source Row": gd.index + 2})
    firstrows = set(first["Source Row"])
    zr1 = zr[zr["Source Row"].isin(firstrows)].set_index("Stu G Num")
    gd1 = gd[gd["Source Row"].isin(firstrows)].set_index("Stu G Num")

    def rows(d, src_key, src, cols):
        out = pd.DataFrame({
            "Stu G Num": d.index,
            "SourceKey": src_key,
            "Annual Salary": d[cols["row"]].values,
            "Min Salary": d[cols["min"]].values,
            "P25 Salary": d[cols["p25"]].values if cols.get("p25") else None,
            "Median Salary": d[cols["median"]].values,
            "P75 Salary": d[cols["p75"]].values if cols.get("p75") else None,
            "Max Salary": d[cols["max"]].values,
            "Average Salary": d[cols["avg"]].values if cols.get("avg") else None,
            "Median Base Salary": d[cols["base"]].values if cols.get("base") else None,
            "Matched Title": d[cols["mtitle"]].values,
            "Matched Location": d[cols["mloc"]].values,
            "Lookup": d[cols["lookup"]].values,
            "Salary Basis": d[cols["basis"]].values,
            "Source Row": d["Source Row"].values,
        })
        out.insert(0, "SalaryKey", out["Stu G Num"] + "|" + src)
        return out

    fz = rows(zr1, 1, "ZipRecruiter", dict(row="ZR Row Salary", min="ZR Min Salary", p25="ZR P25 Salary",
              median="ZR Median Salary", p75="ZR P75 Salary", max="ZR Max Salary", avg="ZR Average Salary",
              mtitle="ZR Matched Title", mloc="ZR Matched Location", lookup="ZR Lookup",
              basis="ZR Row Salary Source"))
    fg = rows(gd1, 2, "Glassdoor", dict(row="OWN Median Salary", min="OWN Min Salary", median="OWN Median Salary",
              max="OWN Max Salary", base="OWN Median Base Salary", mtitle="OWN Matched Title",
              mloc="OWN Matched Location", lookup="OWN Lookup", basis="OWN Row Salary Source"))
    fact = pd.concat([fz, fg.astype({c: "float64" for c in ("P25 Salary", "P75 Salary", "Average Salary")})],
                     ignore_index=True)
    fact = fact[fact["Annual Salary"].notna()].copy()

    # exclusions + flags
    g = dim_grad.set_index("Stu G Num")
    intern = fact["Stu G Num"].map(g["Is Internship"]).eq(1)
    excluded_interns = fact[intern][["Stu G Num", "SourceKey", "Source Row"]]
    fact = fact[~intern].copy()

    pivot = fact.pivot(index="Stu G Num", columns="SourceKey", values="Annual Salary")
    both = pivot.dropna()
    ratio = both.max(axis=1) / both.min(axis=1)
    gap_ids = set(ratio[ratio > GAP_RATIO].index)
    t = fact["Stu G Num"].map(g["Current Title"]).fillna("").astype(str)
    jt = fact["Stu G Num"].map(g["Job Type"]).fillna("").astype(str).str.lower()
    fact["Flag Gap > 3x"] = fact["Stu G Num"].isin(gap_ids).astype(int)
    fact["Flag Glassdoor > 300K"] = ((fact.SourceKey == 2) & (fact["Annual Salary"] > GD_HIGH)).astype(int)
    founder = t.map(lambda x: bool(FOUNDER_RE.search(x)) and not re.search(r"\bassistant\b", x, re.I))
    fact["Flag Founder/Owner"] = (founder | jt.isin(["self-employed", "freelance"])).astype(int)
    fact["Flag Foreign Location"] = fact["Salary Basis"].fillna("").str.contains("foreign").astype(int) | \
        fact["Lookup"].fillna("").str.contains("bad-location").astype(int)
    fact["Any Flag"] = fact[["Flag Gap > 3x", "Flag Glassdoor > 300K", "Flag Founder/Owner"]].max(axis=1)

    dim_source = pd.DataFrame({
        "SourceKey": [1, 2],
        "Source": ["ZipRecruiter", "Glassdoor"],
        "Annual Salary Means": [
            "ZipRecruiter median annual total pay for the title, by state (national if no state page)",
            "Glassdoor median total pay for the title at the company, else for the title by location"],
        "Percentiles Available": ["Min(P10), P25, Median, P75, Max(P90), Average", "Min, Median, Max (+ base pay)"],
    })
    dim_mm = pd.DataFrame(MATCH_METHODS, columns=["match_method", "Meaning", "SortOrder", "Is PDL Auto"])
    unknown = set(txt(dim_grad["match_method"])) - set(dim_mm.match_method)
    if unknown:
        sys.exit(f"ERROR: match_method values not in Dim_MatchMethod: {unknown}")

    readme = pd.DataFrame({"Item": [
        "Relationships (all single-direction 1:* unless noted)",
        "  Dim_Term[TermKey] 1 -> * Fact_Degree[TermKey]",
        "  Dim_Program[ProgramKey] 1 -> * Fact_Degree[ProgramKey]",
        "  Dim_Graduate[Stu G Num] 1 -> * Fact_Degree[Stu G Num]   (cross-filter BOTH, so Term/Program slicers reach graduates and salaries)",
        "  Dim_Graduate[Stu G Num] 1 -> * Fact_Salary[Stu G Num]",
        "  Dim_Source[SourceKey] 1 -> * Fact_Salary[SourceKey]",
        "  Dim_MatchMethod[match_method] 1 -> * Dim_Graduate[match_method]",
        "Sort TermName by SortOrder; sort match_method by SortOrder.",
        "Grain: Dim_Graduate and Fact_Salary are per STUDENT -- multi-degree students count once. Count graduates with DISTINCTCOUNT, never COUNTROWS(Fact_Degree).",
        "Salary of a student = their job (from the student's first degree row). Internships excluded. Only priced students are in Fact_Salary.",
        "Always slice salary by Dim_Source -- ZipRecruiter and Glassdoor are not comparable (Glassdoor ~1.5x higher).",
        "Cohort comparability: show months since graduation (Dim_Graduate[Latest GraduationDate] or Dim_Term[TermEndDate]) next to any cross-term salary.",
        "Suggested DAX:",
        "  Graduates = DISTINCTCOUNT(Fact_Degree[Stu G Num])",
        "  Graduates with Job = CALCULATE([Graduates], Dim_Graduate[Has Job] = 1)",
        "  Median Salary = MEDIAN(Fact_Salary[Annual Salary])",
        "  Median Salary (clean) = CALCULATE([Median Salary], Fact_Salary[Any Flag] = 0)",
        "  Priced Graduates = DISTINCTCOUNT(Fact_Salary[Stu G Num])",
        "  PDL Auto Rate = DIVIDE(CALCULATE([Graduates], Dim_MatchMethod[Is PDL Auto] = TRUE()), [Graduates])",
        "  Months Since Grad = DATEDIFF(MAX(Dim_Term[TermEndDate]), TODAY(), MONTH)",
        f"Flags: Gap > 3x = the two sources differ by more than {GAP_RATIO:g}x for this student; "
        f"Glassdoor > 300K; Founder/Owner = title has founder/owner/CEO/president (not vice) or Job Type self-employed/freelance. "
        "Flags never remove rows -- filter them in Power BI.",
        f"Built from: {MASTER} | {SALARY} | graduation dates from {DATES}",
    ]})

    tables = {"Dim_Graduate": dim_grad, "Fact_Degree": fact_degree, "Dim_Program": prog, "Dim_Term": dim_term,
              "Fact_Salary": fact, "Dim_Source": dim_source, "Dim_MatchMethod": dim_mm}
    with pd.ExcelWriter(args.out, engine="openpyxl") as w:
        readme.to_excel(w, sheet_name="README", index=False)
        for name, df in tables.items():
            df.to_excel(w, sheet_name=name, index=False)

    # turn each table sheet into a named Excel Table (Power BI shows them by name)
    wb = load_workbook(args.out)
    for name, df in tables.items():
        ws = wb[name]
        ref = f"A1:{get_column_letter(df.shape[1])}{len(df) + 1}"
        tab = Table(displayName=name, ref=ref)
        tab.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        ws.add_table(tab)
        for i, col in enumerate(df.columns, 1):
            ws.column_dimensions[get_column_letter(i)].width = min(max(len(str(col)) + 2, 12), 40)
            if "Date" in str(col):
                for (cell,) in ws.iter_rows(min_row=2, min_col=i, max_col=i):
                    cell.number_format = "yyyy-mm-dd"
    wb["README"].column_dimensions["A"].width = 150
    wb.save(args.out)

    print(f"Wrote {args.out}")
    for name, df in tables.items():
        print(f"  {name:16} {len(df):>6} rows  {df.shape[1]} cols")
    print(f"  Internship salary rows excluded: {len(excluded_interns)} "
          f"(rows {sorted(set(excluded_interns['Source Row']))})")
    for c in ["Flag Gap > 3x", "Flag Glassdoor > 300K", "Flag Founder/Owner", "Flag Foreign Location", "Any Flag"]:
        print(f"  {c}: {int(fact[c].sum())} salary rows, {fact.loc[fact[c] == 1, 'Stu G Num'].nunique()} students")


if __name__ == "__main__":
    main()

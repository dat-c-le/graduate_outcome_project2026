"""
run_salary_stage.py
-------------------
Stage C in one command: after B2 is finished, price a cohort file from all
three salary sources and combine them side by side.

    python run_salary_stage.py "PDL_B1_Enriched_Results__20_Records_7.0.xlsx"
    python run_salary_stage.py <file> --dry-run          # free: what would be called
    python run_salary_stage.py <file> --salcom-max-calls 20 --own-max-calls 20

Steps (each is the existing standalone script, run in order):
  1. BLS SOC review    oews_batch.py --source <file>
                       Titles already decided (soc_crosswalk.xlsx or BLS
                       title_overrides.json) are pre-filled. Codes you typed
                       into the PREVIOUS review file for this input are carried
                       over, so re-running never loses your picks.
  2. Salary.com        salcom_fill_salaries.py   (quota; capped, cached)
  3. OpenWeb Ninja     own_fill_salaries.py      (quota; capped, cached)
  4. BLS wages         oews_fill_wages.py        (free BLS API)
  5. Combine           combine_salaries.py  -> combined_salaries__<file>.xlsx

The one human step -- choosing a SOC code for a title nobody has decided
yet -- does NOT block the run: those rows still get Salary.com and OpenWeb
Ninja figures, their BLS columns say "not priced: no SOC chosen", and the
script lists them at the end. Fill "Chosen SOC (fill in)" in the review file
it names, then run the same command again: everything already priced is
cached, so the re-run only does the new work.

Internships are skipped by every source and not counted (title_utils.py).
OpenWeb Ninja retries a not-found title with up to 2 simpler versions,
accepted only at >= ~80% similarity to Glassdoor's matched title.

Each source keeps its own safeguards (raw logs, caches, call caps); see
the individual scripts. --dry-run makes no paid calls (step 1 is local).
"""

import argparse
import glob
import os
import subprocess
import sys
from pathlib import Path

import openpyxl
import pandas as pd

ROOT = Path(__file__).resolve().parent
OEWS_DIR = ROOT / "PDL Testing" / "Salary Estimation"
REVIEW_DIR = OEWS_DIR / "oews_batch_results"
CHOSEN = "Chosen SOC (fill in)"


def run(step, args, cwd=ROOT):
    print(f"\n{'=' * 70}\n{step}\n{'=' * 70}", flush=True)
    result = subprocess.run([sys.executable, *args], cwd=cwd)
    if result.returncode != 0:
        print(f"  !! {step} exited with code {result.returncode} -- continuing with what exists.")
    return result.returncode == 0


def review_files(stem):
    """Review workbooks (not *_wages) for this input, oldest -> newest."""
    pattern = str(REVIEW_DIR / f"review_{stem.replace(' ', '_').lower()}_*.xlsx")
    return sorted((f for f in glob.glob(pattern) if not f.endswith("_wages.xlsx")),
                  key=os.path.getmtime)


def chosen_by_title(path):
    df = pd.read_excel(path, sheet_name="Review")
    out = {}
    for _, r in df.iterrows():
        soc = r.get(CHOSEN)
        if pd.notna(soc) and str(soc).strip():
            out[" ".join(str(r["Title"]).split()).lower()] = str(soc).strip()
    return out


def carry_over(prev, new):
    """Copy Chosen SOC picks from the previous review file into blanks of the
    new one (matched by title). Returns how many were carried."""
    picks = chosen_by_title(prev)
    if not picks:
        return 0
    wb = openpyxl.load_workbook(new)
    ws = wb["Review"]
    h = [c.value for c in ws[1]]
    tc, cc = h.index("Title") + 1, h.index(CHOSEN) + 1
    n = 0
    for r in range(2, ws.max_row + 1):
        title = " ".join(str(ws.cell(r, tc).value or "").split()).lower()
        if not ws.cell(r, cc).value and title in picks:
            ws.cell(r, cc, picks[title])
            n += 1
    wb.save(new)
    return n


def locked(path):
    if not os.path.exists(path):
        return False
    try:
        with open(path, "a+b"):
            return False
    except PermissionError:
        return True


def main():
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="Run all Stage C salary sources and combine them.")
    ap.add_argument("input", help="Cohort workbook after Stage B2 (e.g. PDL_B1_Enriched_Results__...xlsx)")
    ap.add_argument("--salcom-max-calls", type=int, default=10)
    ap.add_argument("--own-max-calls", type=int, default=10)
    ap.add_argument("--own-experience", default="ALL",
                    help="OpenWeb Ninja years_of_experience bucket (e.g. LESS_THAN_ONE)")
    ap.add_argument("--dry-run", action="store_true", help="No paid API calls")
    args = ap.parse_args()

    src = Path(args.input).resolve()
    if not src.exists():
        sys.exit(f"ERROR: {src} not found")
    stem = src.stem

    here = src.parent  # every output is written next to the input file
    outputs = [here / f"salcom_salary_results__{stem}.xlsx", here / f"own_salary_results__{stem}.xlsx",
               here / f"combined_salaries__{stem}.xlsx", ROOT / "soc_crosswalk.xlsx"]
    busy = [p.name for p in outputs if locked(p)]
    if busy and not args.dry_run:
        sys.exit("ERROR: close these in Excel first (they'd fail to save mid-run):\n  " + "\n  ".join(busy))

    # 1. BLS SOC review file (local matching, free) + carry over earlier picks.
    before = review_files(stem)
    run("1/5  BLS SOC review (oews_batch.py)", ["oews_batch.py", "--source", str(src)], cwd=OEWS_DIR)
    after = review_files(stem)
    review = after[-1] if after else None
    if review and before and before[-1] != review:
        n = carry_over(before[-1], review)
        if n:
            print(f"  Carried over {n} Chosen SOC pick(s) from {Path(before[-1]).name}")

    if args.dry_run:
        run("2/5  Salary.com (dry run)", ["salcom_fill_salaries.py", str(src), "--dry-run"])
        run("3/5  OpenWeb Ninja (dry run)", ["own_fill_salaries.py", str(src), "--dry-run"])
        print("\nDry run: BLS wages and the combine step are skipped.")
    else:
        run("2/5  Salary.com", ["salcom_fill_salaries.py", str(src),
                                "--max-calls", str(args.salcom_max_calls)])
        run("3/5  OpenWeb Ninja", ["own_fill_salaries.py", str(src),
                                   "--max-calls", str(args.own_max_calls),
                                   "--experience", args.own_experience])
        if review:
            run("4/5  BLS wages (oews_fill_wages.py)", ["oews_fill_wages.py", review], cwd=OEWS_DIR)
        run("5/5  Combine", ["combine_salaries.py", str(src)])

    # The human step: titles still without a SOC.
    if review:
        df = pd.read_excel(review, sheet_name="Review")
        todo = df[df[CHOSEN].isna()]
        if len(todo):
            print(f"\n{len(todo)} title(s) have no BLS SOC yet -- their BLS columns are blank:")
            for _, r in todo.iterrows():
                print(f"  - row {r['Row']}: {r['Title']} @ {r['Company']}")
            print(f"Fill '{CHOSEN}' in:\n  {review}\nthen run this command again "
                  f"(intentionally blank rows, e.g. internships, can stay blank).")


if __name__ == "__main__":
    main()

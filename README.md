# CCB Graduate Outcomes Pipeline: scripts

Scripts for the Costello College of Business graduate outcomes pilot at George
Mason University. The pipeline takes the registrar's list of graduates and, for
each one:

1. finds their LinkedIn profile,
2. gets their current job,
3. matches the job title to an occupation (SOC code), and
4. attaches salary estimates from three sources.

**This repo holds code only.** Student data, vendor results, raw API logs and
API keys stay on GMU storage and are kept out by `.gitignore`. That file is an
allow-list: anything not named in it is never committed.

Start with [`CLAUDE.md`](CLAUDE.md), the full spec for Stages A and B and the
project rules. [`CCB_Pipeline_Dataflow_2026-12.drawio`](CCB_Pipeline_Dataflow_2026-12.drawio)
shows the whole flow; open it with [diagrams.net](https://app.diagrams.net).
[`Handover/00_HANDOVER_PLAN.md`](Handover/00_HANDOVER_PLAN.md) lists the
decisions made and the open issues.

## Pipeline: which script runs each step

| Step | What it does | Script | Reads → writes |
|---|---|---|---|
| **A1** | Search People Data Labs (PDL) by name + George Mason | `pdl_a1_enrich.py` (or `Run A1 - Identity Resolution.bat`) | registrar export → `PDL_A1_Identity_Results__<input>.xlsx` |
| **A2** | Staff search LinkedIn by hand for the rows A1 missed | *(manual)* | "Without LinkedIn URL" sheet → `A2.xlsx` |
| **B1** | Look up PDL by the confirmed LinkedIn URL only | `pdl_b1_enrich_by_url.py` (or `Run B1 - Profile Enrichment.bat`) | `A2.xlsx` → `B1 Results (A2).xlsx` |
| **B2** | Staff fill the remaining jobs from LinkedIn | *(manual)* | → Master Sheet |
| **Combine** | Staff build the Master Sheet from A1, B1 and the hand-filled rows | *(manual, no script today)* | → `Fall 2023 - Summer 2026 (Master Sheet).xlsx` |
| **C1** | Match each title to an O*NET-SOC occupation (manual crosswalk, then saved AI pick, then new AI pick). Attach O*NET national wages; where O*NET has none, use BLS OEWS national. | `onet_semantic_salaries.py` | Master Sheet + `soc_crosswalk.xlsx` → `onet_ai_salary_results__<input>.xlsx` |
| **C2** | Glassdoor salary estimates (via OpenWeb Ninja) | `own_fill_salaries.py` | Master Sheet → `own_salary_results__<input>.xlsx` |
| **C2** | ZipRecruiter salary estimates (via OpenWeb Ninja) | `zr_fill_salaries.py` | Master Sheet → `zr_salary_results__<input>.xlsx` |
| **Compile** | Staff copy each source into the Salary Compilation, side by side with no blended figure | *(manual)* | → `Salary Compilation (ZR & Glassdoor).xlsx` → Power BI |

**Supporting modules:**
- `soc_crosswalk.py`: reads and writes `soc_crosswalk.xlsx`.
- `onet_client.py`, `oews_client.py`: call the O*NET and BLS APIs.
- `OpenWebNinja.py`: calls the OpenWeb Ninja API.
- `title_cleanup.py`: retries messy titles that found nothing (`--clean-titles`).
- `title_utils.py`, `location_utils.py`: shared title and location helpers.

**Skipped by all three salary sources:** internships (by title) and volunteers
(by `Job Type`, not title).

## Not part of the current flow

| Script | Status |
|---|---|
| `pdl_discover_urls.py`, `pdl_identify_crosscheck.py`, `pdl_web_crosscheck.py` | Earlier PDL experiments, replaced by A1/B1 |
| `pdl_review_queue.py` | Optional audit export of `auto` / `manual-url` rows for spot-checking. Never run. |
| `onet_match_titles.py`, `onet_fill_salaries.py` | Older O*NET flow with manual review, replaced by `onet_semantic_salaries.py` |
| `salcom_client.py`, `salcom_fill_salaries.py` | Salary.com, no longer a salary source |
| `run_salary_stage.py`, `combine_salaries.py` | Still target Salary.com and the old BLS flow. Update or retire (handover plan). |
| `Build master.py`, `Outcomes fields.py` | Unclear whether still used. `Build master.py` imports `outcomes_fields`, but the file is named `Outcomes fields.py`, so it won't run as is. |
| `build_data_model.py` | Builds a star-schema workbook for Power BI. Not used in the current flow. |
| `Salary Estimation/` | Older BLS OEWS title-matching flow. Its scripts expect the original `PDL Testing/` folder layout. |

## Setup

1. Install Python 3.13, then run `python -m pip install -r requirements.txt`.
   On a Mac use `python3 -m pip install -r requirements.txt`. If that says
   *externally-managed-environment*, create a project environment instead:
   `python3 -m venv .venv && .venv/bin/python -m pip install -r requirements.txt`.
   The Mac launchers use `.venv` automatically when it exists. In VS Code,
   pick it with *Python: Select Interpreter*.
2. Copy `.env.example` to `.env` in the same folder and fill in your own keys.
   Never put a key in a script.
3. Put the input workbooks in the same folder. The repo only has
   `templates/A1_input_placeholder.xlsx`, which has the A1 input's column
   headers and no students. Get the real registrar export, Master Sheet and so
   on from GMU storage.
   For practice and training, use `Demo of 20 Records/` on GMU storage. It has
   20 graduates with the output of every step. It holds real student data, so it
   is not in this repo.
4. Put the caches (`*_cache.json`) and raw-log folders (`*_raw/`,
   `pdl_*_raw__*/`) from GMU storage next to the scripts **before running
   anything**. If they're missing, the scripts don't stop: they start from
   empty and pay again for every lookup already made.

Every script that calls a paid API has a `--max-calls` cap and a `--dry-run`
mode. Run `--dry-run` first.

### Launchers (double-click)

| Step | Windows | Mac |
|---|---|---|
| A1 | `Run A1 - Identity Resolution.bat` | `Run A1 - Identity Resolution.command` |
| B1 | `Run B1 - Profile Enrichment.bat` | `Run B1 - Profile Enrichment.command` |

Each one shows what it will do, then asks `Proceed? [y/N]` before spending any
PDL credits. To run a different file, edit the `SOURCE_FILE` (A1) or
`INPUT_FILE` / `OUTPUT_FILE` (B1) line at the top.

On a Mac, the first time macOS may refuse to open a `.command` file: right-click
it, then **Open**, then **Open**. If it says it can't be executed, run
`chmod +x *.command` once in the project folder. To run a launcher from a
terminal instead: `./"Run A1 - Identity Resolution.command"`.

## Rules (full detail in CLAUDE.md)

- **PDL credits are scarce** (under 80 as of 2026-09-14). Never call PDL in a loop without a logged cap, and never make a third paid attempt on a record.
- **Save every raw API response to disk before parsing.** If a parser is wrong, re-parse from the logs; never re-query.
- **A wrong match is worse than no match.** Prefer a blank row to a plausible wrong one.
- **`match_method`** records how each identity was resolved: `auto`, `manual-url`, `hand-filled`, `unresolved` (and `unverified` on 43 Master Sheet rows). Rows with `Duplicate Of Row` filled are left out of every count.
- **No student data in this repo.** Before allowing a new file in `.gitignore`, check that it has no student names, G Numbers, emails or keys.

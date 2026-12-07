# BLS (OEWS) and O*NET Salary Scripts

Stage C of the CCB Graduate Outcomes pipeline. Both sources price a graduate's
job by **occupation (SOC code)**, not by employer — so every row first needs its
`Current Title` matched to a SOC code, then a wage is looked up for that code.

| | BLS OEWS | O*NET |
|---|---|---|
| Wage source | BLS Occupational Employment and Wage Statistics (public API v2) | O*NET Web Services v2 (`job_outlook`) |
| Percentiles | 10th, 25th, median, 75th, 90th (annual) | 10th, median, 90th (annual) only |
| Geography | DC metro → state → national | **National only** |
| Code system | 6-digit SOC 2018 (e.g. `15-2051`) | 8-digit O*NET-SOC 2019 (e.g. `15-2051.01`) |
| Title → SOC | Fuzzy match + **human picks** | Keyword search + human picks, **or** Claude (one step) |
| API key (`.env`) | `BLS_API_KEY` | `ONET_API_KEY` (+ `ANTHROPIC_API_KEY` for the Claude script) |

Run all commands from the project root with the system Python
(`& "C:\Program Files\Python313\python.exe" ...`) — the Miniforge `(base)`
Python is missing the packages.

---

## Shared pieces

### `soc_crosswalk.py` / `soc_crosswalk.xlsx`
The standing **Title → SOC decision list**, shared by BLS and O*NET so the same
title gets the same occupation everywhere. Columns:
`Title | SOC Code | SOC Title | Rationale | Confirmed On | Company | Match Source | Confidence`

- **Manual rows** (Company blank) apply to the title at every company.
  Example: Business Analyst → `15-2051.01` (corrected from Management Analysts).
- **AI rows** (`Match Source = AI (Claude)`) apply only to the same title **at
  the same company**, and are written by `onet_semantic_salaries.py`.
- Edit the file directly to change a decision. BLS truncates O*NET codes to
  6 digits (`15-2051.01` → `15-2051`).

### `location_utils.py`
Same placement rules as the Salary.com and Glassdoor scripts:

| Row's Location | BLS areas tried, in order |
|---|---|
| DC-metro city (Fairfax, Arlington, Tysons…) | Washington DC metro → its state → national |
| Other US city/state | its state → national |
| Blank or "Remote" | Virginia → national |
| Outside the US / unrecognized | not priced |

---

## BLS OEWS — `Salary Estimation/`

Two phases with a human review in between. Title matching is **not trusted
blindly**: a real run matched "Audit Staff" to HR Specialists by tie-break and
"Teller" (at a bank) to "Fortune Teller".

### Phase 1 — `oews_batch.py`: title → SOC candidates
```powershell
python "Salary Estimation/oews_batch.py" --source "path/to/cohort.xlsx"
python "Salary Estimation/oews_batch.py" --source "path/to/cohort.xlsx" --sheet "Sheet1" --limit 20
```
- Reads `Current Title / Current Company / Location` (never writes the input).
- For each row: top SOC candidates from `title_match.py`, each with the official
  BLS definition as a hover comment, and a blank **`Chosen SOC (fill in)`** column.
- Pre-fills titles already decided in `title_overrides.json` ("Already reviewed")
  or `soc_crosswalk.xlsx` ("From SOC crosswalk"); `title_overrides.json` wins if both.
- Output: `Salary Estimation/oews_batch_results/review_<tag>_<timestamp>.xlsx`.

**Then, by hand:** open the review file and fill `Chosen SOC (fill in)` for each row.

### Phase 2 — `oews_fill_wages.py`: wages for the chosen SOCs
```powershell
python "Salary Estimation/oews_fill_wages.py" "Salary Estimation/oews_batch_results/review_....xlsx"
```
- Fetches annual 10th / 25th / median / 75th / 90th for each chosen SOC, trying
  the row's areas in order (see table above) until one has data.
- Adds columns `Area Used | 10th | 25th | Median | 75th | 90th`.
- Writes a **new** file `<review>_wages.xlsx` — never overwrites your review.
- Saves every chosen SOC to `title_overrides.json`, so that exact title isn't
  shown for review again.
- **Warns** if a SOC has no data at any level — usually a mistyped or "broad
  group" code (e.g. `13-1120` instead of `13-1121`), which otherwise looks
  exactly like BLS suppressing the figure.

### Helpers
| File | What it does |
|---|---|
| `title_match.py` | Matches a title to SOC 2018 using BLS's **Direct Match Title File**: exact match first, then a word-overlap fuzzy match (cutoff 0.4). Also stores human decisions in `title_overrides.json`. Try it: `python title_match.py "Audit Staff" "Shift Manager"` |
| `oews_fetch.py` | BLS API client: builds the 25-character OEWS series IDs, fetches with area fallback, logs raw responses to `oews_raw/`. |
| `reference/soc_2018_direct_match_title_file.xlsx`, `reference/soc_2018_definitions.xlsx` | BLS reference files. **bls.gov blocks automated downloads** — save them by hand in a browser. The API itself is unaffected. |

---

## O*NET — project root

### Option A (current) — `onet_semantic_salaries.py`: one step, no human review
```powershell
python onet_semantic_salaries.py "path/to/cohort.xlsx" --dry-run
python onet_semantic_salaries.py "path/to/cohort.xlsx" --max-calls 20
```
For each graduate row (internships skipped — not counted):

1. **Manual crosswalk** decision for the title → `Match Source = manual crosswalk`
2. **Saved AI pick** for the same title at the same company → `AI (saved)`
3. Otherwise **ask Claude** (title + company + industry + location, choosing from
   all ~1,016 O*NET occupations with descriptions) → `AI (new)`.
   The pick is saved to `soc_crosswalk.xlsx` with a one-line reason and a
   confidence, so it is never asked again.

Then attaches O*NET's national wages.

- **Output:** `onet_ai_salary_results__<input>.xlsx` next to the input, adding
  `O*NET SOC Code | O*NET SOC Title | O*NET Salary (10th) | (Median) | (90th) |
  O*NET Match Source | O*NET AI Confidence | O*NET AI Reason | O*NET Flag`.
- **Flags:** low-confidence AI match; sub-occupation (code not ending `.00`,
  wage likely from the parent SOC); no O*NET wage data.
- **Safety:** Claude's answer must be a real code from the catalog; every raw
  Claude response is saved to `onet_ai_raw/` before it is read; `--max-calls`
  caps new Claude requests (default 20); `--dry-run` shows what would be sent.
- **Cost (measured):** about **$0.02 per new title + company**, plus ~$0.77 once
  per hour of running to cache the occupation list. A 4,200-record file is
  roughly **$50** (up to ~$95 if every row were unique). Reruns are near free.
- **Model:** `claude-opus-5-5`. Low-confidence picks are usually ambiguous
  titles, not an outdated SOC system (SOC 2018 is current; next revision ~2028).

### Option B (older) — two steps with human review
```powershell
python onet_match_titles.py "path/to/cohort.xlsx" --sheet "Sheet1"
#   -> onet_title_review.xlsx: one row per unique title, top 5 O*NET candidates,
#      blank "Confirmed SOC Code" + "Rationale" (fill these in)
python onet_fill_salaries.py onet_title_review.xlsx --target "path/to/cohort.xlsx" --sheet "Sheet1"
#   -> edits the target workbook IN PLACE (timestamped backup first), adding
#      O*NET WS SOC Code | SOC Title | Salary (10th) | (Median) | (90th)
```
- Titles in `soc_crosswalk.xlsx` are pre-filled (Source = "crosswalk").
- `onet_fill_salaries.py` re-checks review flags: pick differs from the
  crosswalk, pick isn't Candidate 1 (give a Rationale), sub-occupation code.
  Newly confirmed codes are added to the crosswalk.
- If the target sheet has an Excel Table, the new columns extend the table so
  Excel doesn't ask to repair the file.

### Helpers
| File | What it does |
|---|---|
| `onet_client.py` | O*NET API wrapper: keyword search, national wage outlook, occupation titles, and the cached occupation catalog (`onet_occupations.json`, 1,016 occupations with descriptions). |

---

## Caches and logs (re-runs never pay twice)

| File / folder | Holds |
|---|---|
| `onet_wage_cache.json` | O*NET wages per SOC code |
| `onet_title_search_cache.json` | O*NET keyword-search results per title |
| `onet_occupations.json` | O*NET occupation catalog sent to Claude |
| `onet_ai_raw/` | Raw Claude responses (O*NET matching) |
| `soc_crosswalk.xlsx` | Manual and AI title → SOC decisions |
| `Salary Estimation/title_overrides.json` | BLS human SOC picks per exact title |
| `Salary Estimation/oews_raw/` | Raw BLS API responses |

---

## Known gaps / gotchas

- **`BLS_API_KEY` is not in the project-root `.env`** (it has the O*NET, PDL,
  OpenWeb Ninja, Salary.com and Anthropic keys). `oews_fetch.py` stops with an
  error until it's added. Its docstring still points at the old
  `PDL Testing/.env`, which has moved to `_archive/`.
- **Old default paths:** `onet_match_titles.py` and `onet_fill_salaries.py`
  default to `PDL Testing/Compilation of 2024 - 2026 Database.xlsx`, which is
  archived. Always pass the input / `--target` explicitly.
- **Picks can differ between sources.** The Claude O*NET picks don't always
  match earlier manual BLS picks (e.g. Operations Analyst: 13-1111 vs 15-2031;
  Cafe Manager: 11-9051 vs 35-1012). Not yet decided whether to force them to agree.
- **O*NET is national-only** and has no 25th/75th percentile; use BLS for
  location-adjusted or quartile figures.
- **Cohort comparability:** these are occupation-wide wages for all experience
  levels. Any cross-term comparison must show months-since-graduation or use a
  fixed post-graduation window (NACE: six months) — see `CLAUDE.md`.
- **Duplicate degree rows:** filter to rows where `Duplicate Of Row` is blank
  before counting or averaging.

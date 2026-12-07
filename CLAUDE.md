# CCB Graduate Outcomes Pipeline

Context for Claude Code working in this repo. Read before writing pipeline code.

This file used to live at `PDL Testing/CLAUDE.md`. Moved to the project root
because the pipeline is no longer PDL-Testing-only — the production scripts
(`pdl_a1_enrich.py`, `pdl_b1_enrich_by_url.py`) live at the project root too.

## What this project does

Takes graduate records from Costello College of Business at George Mason University, resolves them to current identities, enriches with employment data, maps job titles to SOC codes, attaches salary estimates, and surfaces the result in Power BI.

Status: pilot. Vendor go/no-go on People Data Labs (PDL) has not been made.

## Hard constraints

- **PDL credit balance is under 80** (free credits only; as of 2026-09-14).
  Spend is paused pending internal approval of a proposal to purchase more
  credits. Until that's approved, treat the under-80 balance as the entire
  budget. Every call is scarce. Never write code that calls the enrichment
  API in a loop without an explicit, logged cap.
- **No third paid attempt on any record.** Two runs maximum. See flow below.
- **Log every raw API response to disk before parsing.** These records cannot be
  re-purchased. If a parser is wrong, we re-parse from logs, not from the vendor.
- **Sample IDs are frozen and committed.** Do not re-sample, do not change the
  random seed. Re-runs must hit identical rows or comparisons are meaningless.

## The pipeline

### Stage A — Identity resolution

**A1. PDL run 1 — identity pass**
Script: `pdl_a1_enrich.py` (project root; renamed from `pdl_a1_identify.py`
once the endpoint switched — see below).

Input: **`Fall 2025 - Summer 2026.xlsx`**, sheet **"Subset (Fall 25 - Summer
26)"**. Columns on that sheet: `Stu First Name`, `Stu Last Name`,
`Stu G Num`, `Awarded Degree College 1`, `Stu Email - Other`,
`Stu Email - GMU`, `Awarded Degree Program`, `Awarded Degree Conc 1 of
Major 1`, `Awarded Degree Term`, `Awarded Degree Graduation Date`,
`Awarded Degree Status`, `Stu Market Group`. The query only reads
**`Stu First Name` and `Stu Last Name`** from each row; every other column
is carried through to the output untouched. Those two are paired with a
fixed `school` constant (George Mason University — not a column from the
sheet).

**Endpoint: `/v5/person/enrich`, not `/v5/person/identify`.** Originally
built against identify (per the query design in the old
`PDL Testing/pdl_enrich_batches.py`), then switched to enrich. Reasons:
enrich's billing model (see `pdl_discover_urls.py`'s documented COST NOTE)
bills 1 credit only on an actual match (HTTP 200) — a 404 miss is free —
whereas identify was observed in a real run to bill on every call
including no-match ones (5 credits burned in a single test run, 3 of
them on a single no-match row). That also lines up with the "Match
quality" section below, which already assumed `min_likelihood`/`required`
— params that only exist on enrich, not identify.

`school` is tried against a small candidate list (`SCHOOL_CANDIDATES` in
`pdl_a1_enrich.py`: the full Costello-specific name, then "george mason
university", then "costello college of business"), stopping at the first
match. Because misses are free on enrich, this fallback list costs
nothing extra unless one of the candidates actually matches — worst case
is still 1 billed credit per row, not one per candidate.

Output columns added to the workbook:
`LinkedIn URL`, `Current Title`, `Job Type`, `Current Company`, `Location`,
`Employer Industry`, `match_method`, `Notes`.

Confirmed (closes the old open question below): `/v5/person/enrich`
returns the full profile on a match, not just the URL — `job_title`,
`job_company_name`, `job_company_industry`, `job_company_location_*`, etc.
are all present directly on the matched person record (see any file under
`PDL Testing/raw_batch*_floor/*.json` — those were themselves captured
from an earlier enrich-based script, `pdl_salary_pilot.py`). So A1 fills
the profile columns in the same call, no second lookup needed for rows
that match here.

`Current Title` / `Job Type` / `Current Company` / `Location` /
`Employer Industry` are filled only per the **Current job rule** below;
otherwise left blank. Rows that resolve get `match_method = auto`.
Rows returning no match route to A2 — leave `match_method` and `Notes`
blank; A2/B1 decide the final value.

**Multi-word last names (Tier B fallback):** the strict pass above (Tier
A) queries the full last name as-is. If that misses across every school
candidate AND the last name has more than one word (compound/hyphenated
surnames — e.g. a two-word surname such as "Garcia Lopez"), `pdl_a1_enrich.py` retries with just the
surname's first word, searching past non-substantive matches (no
LinkedIn URL, no job/company data) rather than stopping on the first
weak hit. A Tier B hit is **never** `match_method = auto` — there's no
human-confirmed URL backing it, only a looser name+school guess, so it's
written as an unconfirmed lead in `Notes` with `match_method` left
blank, routing to A2 like any other miss. Per CLAUDE.md's own "Match
quality" rule (a wrong match is worse than no
match) and because `match_method = auto` is literally the number the
PDL renewal decision is judged on, Tier B intentionally cannot promote a
row to `auto` on its own.

Cost note: Tier A still caps at 1 billed credit/row. Tier B has no such
cap — it can bill once per school candidate tried (up to 3) on a single
row if multiple weak matches come back before a substantive one. This
only applies to rows with a multi-word last name that Tier A completely
misses, not the whole batch, but is a real, uncapped-per-row cost
increase worth watching against the credit-scarce budget above. Only
covers multi-word *last* names so far — a multi-word *first* name (e.g.
a four-word full name) isn't covered by this fallback; that's a separate,
not-yet-built case.

> **Open question — `Job Type`:** target values are `Full-time`, `Contract`,
> `Part-time`, `Internship`, `Self-employed`, `Freelance`, `Other`. PDL has
> no field that maps cleanly to this taxonomy — checked a captured raw
> response and the closest signal is `job_title_levels` (e.g. `"training"`
> for interns, `"manager"` for seniority), which is not an employment-type
> field. `pdl_a1_enrich.py` and `pdl_b1_enrich_by_url.py` both leave this
> column blank for now. Needs a decision: heuristic mapping from
> `job_title_levels`/`job_title`, leave blank pending a manual fill in B2,
> or drop the column. Do not guess a mapping without sign-off.

**A2. Manual identity check** *(human step, not automated)*
Export the empty-URL rows with enough context to search on: name, program,
grad year, last known employer. A human hunts LinkedIn by hand and patches
found URLs back into the input. Rows where the human search also comes up
empty stay blank: `LinkedIn URL` empty, `Notes = "No LinkedIn Found"`,
`match_method = unresolved`.

`match_method` stays constrained to its four enum values (see below) —
`"No LinkedIn Found"` is text and belongs in `Notes`, not `match_method`.

Code's job here is the queue export and the write-back, not the searching.

### Current job rule

Shared by A1 and B1 whenever profile columns are populated from a PDL
`experience` list:

1. Prefer the entry PDL flags `is_primary: true` (this is what PDL's
   top-level `job_title` / `job_company_name` / etc. fields already
   reflect when present).
2. Otherwise, use the entry with no `end_date` (still ongoing).
3. If no entry qualifies — every experience entry on file has an
   `end_date`, i.e. nothing current — leave `Current Title`, `Job Type`,
   `Current Company`, `Location`, and `Employer Industry` blank. Do **not**
   fall back to the most recent past job.

### Same student on multiple rows

Shared by A1 and B1 (added 2026-09-29). A student who earns more than one
award in the window — e.g. a certificate, BS and MS — appears once per
degree. The "Subset (Fall 25 - Summer 26)" sheet has 1,792 rows but only
1,633 unique `Stu G Num`, so querying per row would spend up to 159 credits
on people already looked up.

- **A1** groups rows by `Stu G Num`. Only the first row per student is
  queried; later rows copy its result (including `match_method`) with no
  call. No `Stu G Num` column → warning, every row queried as before.
- **B1** groups by `Stu G Num` (by LinkedIn URL if there's no ID column)
  and queries one URL per student. A2 therefore only has to paste a URL
  into **one** of a student's rows — the others get the result *and* the
  URL copied, rather than being marked `unresolved` for having no URL. If
  a student's rows carry *different* URLs, B1 warns and queries each; fix
  it in A2.
- A reused row gets **`Duplicate Of Row`** = the Excel row number its data
  came from. Degree columns (program, term, …) stay the row's own.
- A reused row keeps the source row's `match_method` (it's still
  constrained to the four enum values, and the identity really was
  resolved that way), but **duplicate rows are excluded from every
  outcome count** — the `auto` share the PDL renewal decision rests on is
  per student, not per row, so a three-degree student counts once. The
  A1/B1 Summary sheets already exclude them; any downstream count (Power
  BI measures included) must filter to rows where `Duplicate Of Row` is
  blank.
- If the student's first row errored (or was cut off by `--limit`), A1
  queries the next row itself; B1 skips URL-less duplicates that run
  instead of recording them `unresolved`.

Scope: within one input file only. The same student in a *different*
batch file is still queried again — batch 7.0 re-paid for
three students (Students C, D and E), all already matched in earlier
batches. A cross-batch ledger of already-queried `Stu G Num` is not built
yet; until then, check a new batch's IDs against earlier outputs by hand
before running A1.

### Stage B — Profile enrichment

**B1. PDL run 2 — enrichment on confirmed identities**
Script: `pdl_b1_enrich_by_url.py` (project root; renamed and rewritten from
the old `pdl_enrich_by_url.py` to follow this spec).

Input: A2's manually-found URLs only (skips any row already
`match_method = auto` from A1). Query: `/v5/person/enrich` with `profile`
alone. A 200 is trusted: `match_method = manual-url`. A 404 means
`NOT_IN_PDL` — full stop, no fallback.

**Profile-only by design, no name+school fallback.** An earlier version
added a second tier that retried with name+school when the profile
404'd, to recover cases where the URL on file was slightly off. Removed
2026-09-22 after real use showed it does more harm than good: of its
three real hits in this project, two (Student A, Student B)
resurfaced an already-rejected wrong match that a human had specifically
corrected away from in Stage A2 — and billed a credit doing it — and
only one (Student F) was a genuine recovery. A2 has already
manually confirmed the URL on file is the right person; if PDL can't
find that exact URL, guessing by name+school risks overriding a human's
correction with the same wrong lead they already rejected, not finding
something new. Keep the manually-confirmed URL as final — a miss is a
miss. (A1's Tier B, a similar name-variant fallback used for its *own*
unconfirmed automated matches rather than a human-confirmed URL, is a
different situation and was not touched by this change — see Stage A1
above.)

Applies the same **Current job rule** above to decide whether to fill or
blank the profile columns. Output: same profile columns as A1
(`Current Title`, `Job Type`, `Current Company`, `Location`,
`Employer Industry`). Cost: at most 1 billed credit per student (see
**Same student on multiple rows** above), same as A1's Tier A — a 404 is
free.

Three outcomes for a row, each with a different `match_method` —
**do not conflate these**, a real bug in this project (fixed
2026-09-15):
- Confirmed enrichment (profile lookup matches) → `match_method =
  manual-url`.
- No URL on the row at all → `match_method = unresolved`,
  `Notes = "No LinkedIn Found"`. This is the genuine "no LinkedIn
  profile exists" case.
- A real URL *was* found and confirmed in A2, but PDL has no
  enrichment data for it → `Enrich Status = NOT_IN_PDL`, `match_method`
  left **blank** (not `unresolved` — an identity WAS found, PDL just
  couldn't enrich it). Routes to B2 for a manual fill straight from
  LinkedIn, which is where `match_method = hand-filled` actually gets
  set.

**B2. Manual completeness sweep** *(human step)*
Anything still blank gets filled by hand from LinkedIn.
These rows get `match_method = hand-filled`.
Every row must end either complete or explicitly marked unresolvable.
No blanks left ambiguous.

### Stage C — Downstream

- SOC crosswalk: normalize title → retrieve candidates → classify.
- Salary estimation: Salary.com and BLS/O*NET. Payscale is under discussion,
  not yet a source. Do not code against it.
- Load to store, publish to Power BI, write back to Salesforce.

## match_method

Provenance column, stored alongside the existing audit columns.
Must exist in the schema **before** A1 runs — do not backfill it.

| Value | Meaning |
|---|---|
| `auto` | PDL resolved it unaided |
| `manual-url` | Human found the URL, PDL enriched from it |
| `hand-filled` | Both runs failed, human entered the data |
| `unresolved` | No identity found, no data available |

Constrain to these four values at write time. Flows through to Power BI as a slicer.

This field is how we judge whether PDL is worth renewing. The split between
`auto` and everything else is the answer to that question, so it has to be
accurate on every row.

**`match_method` measures identity resolution, not data freshness.**
If A1 (or B1) correctly found the right person but the employment data
PDL returned is stale (the person has since changed jobs), correcting
Current Title/Current Company by hand does **not** change `match_method`
-- it stays whatever it already was (`auto` or `manual-url`), since the
*identity* was still resolved exactly that way. Only add a `Notes` like
"Job info updated manually -- PDL data was stale" to record that a human
touched the employment fields. Do not relabel these rows `hand-filled` --
that value is reserved for rows where the *identity/URL itself* needed a
human (Stage B2), not rows where identity was fine and only the job
snapshot was outdated. Conflating "wrong/missing identity" with "stale
job data" under one match_method value would repeat the exact mistake
already caught and fixed once in this project (NOT_IN_PDL vs unresolved,
see Stage B1 above) -- don't reintroduce it here.

## Term dimension

Power BI sorts text alphabetically, which puts Fall 2023 before Spring 2024.
Slice on a dimension table, never on a text column in the fact table.

One row per term. `SortOrder = Year * 10 + season_rank` where Spring=1,
Summer=2, Fall=3. Set `TermName` to sort by `SortOrder` in Power BI.

Terms in scope: Summer 2023 through Summer 2026 (10 terms).

Include `TermEndDate` in the dimension. It is needed for months-since-graduation
and is annoying to retrofit.

## Cohort comparability

Summer 2026 graduates are ~3 months out. Summer 2023 are ~3 years out.
Any code producing a cross-term salary comparison must either surface
months-since-graduation alongside it or restrict to a fixed post-graduation
window. NACE convention is six months.

Silent cross-term medians are a bug, not a feature.

## Current pilot run

Batch: **Spring 2026**, full term.

Before spending credits:
1. Check the term's record count. If over ~85, narrow to one program rather
   than taking a random cut across all of them.
2. Run a 10-record smoke test first. Hand-pick it — include records expected to
   fail, or stages A2 and B2 never execute and go untested.
3. Verify in the PDL dashboard whether no-match responses consume a credit.
   The budget math depends on it.
4. ~~Confirm whether run 1's response already contains title and employer~~ —
   resolved, see Stage A1: it does.

Order calls oldest-first if a run ever spans multiple terms. If credits run out,
lose the predictable terms rather than the uncertain ones.

## Match quality

Use `min_likelihood` and `required` to set a floor. Start strict.
Wired up as `--min-likelihood` (default `2`, matching the existing
precedent in `pdl_discover_urls.py`) and `--required` (unset by default)
on `pdl_a1_enrich.py` — no specific stricter threshold has been signed
off on yet, so the default is conservative rather than invented.

A wrong match is worse than no match: it silently corrupts the salary figures
downstream and nothing catches it later. Prefer an empty row to a plausible
wrong one.

## Working style

Weekly Agile, supervisor check-in every Wednesday. Iteration runs Wed–Tue.
Work tracked on a GitHub Projects board with WIP limits.

Issues are written as outcomes with acceptance criteria, not as artifacts.
"Sampling template that produces a reproducible n=200 subset stratified by
program and grad year" — not "Sampling Excel Template."

## Open questions

- PDL billing behavior on no-match responses for **enrich specifically**
  — mostly resolved by this project's own prior finding
  (`pdl_discover_urls.py`'s COST NOTE: 404 misses are free, only a 200
  bills), and consistent with what actually happened in a real
  `pdl_a1_enrich.py` test run. Still not verified against PDL's own docs
  or dashboard, so treat as reasonably-confident, not certain.
  (Historical note: an earlier version of A1 used `/v5/person/identify`
  instead, which — per `pdl_identify_crosscheck.py`'s billing note and a
  real test run — bills 1 credit per call regardless of match, including
  no-match ones. That's why A1 was switched to enrich.)
- ~~Whether run 1 returns full profile or URL only~~ — resolved: yes, full
  profile (see Stage A1 above)
- `Job Type` field — no PDL field maps to the target taxonomy; needs a
  decision (see Stage A1 above)
- Payscale pricing — in discussion
- SQL Server provisioning — pending
- PDL credit purchase proposal — awaiting approval; free-credit balance
  (<80, as of 2026-09-14) is the working budget until then
- `PDL Testing/.py` has a hardcoded live API key committed in plaintext —
  needs rotation and removal from the file. Not renamed/reused for B1;
  `pdl_b1_enrich_by_url.py` reads its key from `.env` instead.

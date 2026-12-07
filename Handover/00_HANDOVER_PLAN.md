# CCB Graduate Outcomes: handover plan

Plan for handing the project to the next person. Status as of 2026-11-30.
Tick items off as they're done. Items marked **[decide]** need the current
owner's answer before they can be written down.

## 1. Documents to write (this folder)

| # | File | What it contains | Status |
|---|------|------------------|--------|
| 01 | `01_README.md` | What the project does, who it's for, where things stand (pilot; PDL go/no-go not made), and the 5 files to open first | To do |
| 02 | `02_FILE_MAP.md` | Every file and folder in the project root, marked **Current / Stale / Archive / Cache / Raw log**, with what produces it and what reads it | To do |
| 03 | `03_RUNBOOK.md` | Step by step for each stage (A1 → A2 → B1 → B2 → Master → salaries → Compilation → data model → Power BI): exact command, inputs, outputs, cost per run, and the human steps in between | To do |
| 04 | `04_DECISIONS.md` | Decision log with dates and reasons (see section 3) | To do |
| 05 | `05_OPEN_ISSUES.md` | Business decisions pending, known data issues, methodology gaps (see section 4) | To do |
| 06 | `06_ACCOUNTS_AND_KEYS.md` | Every external service, the `.env` variable name, who owns the account, cost/quota, and how to get a new key. **Never the key values.** | To do |
| 07 | `07_POWER_BI.md` | Data model (tables, keys, relationships), how the Self-Report survey connects via Dim_Program, measures that must exclude duplicate rows | To do |

`CLAUDE.md` (project root) stays the technical spec for Stages A/B. Add a
short Stage C section that points to `04_DECISIONS.md`.

## 2. Actions before handover

### Accounts and security
- [ ] **[decide]** Who owns each account after handover: PDL, OpenWeb Ninja, O*NET, BLS, Azure OpenAI. All are currently registered to the departing owner.
- [ ] **[decide]** Azure OpenAI runs on a **personal Azure for Students** subscription (`ccb-onet-match` / `gpt-6.1-terra`). Get supervisor sign-off to move it to a GMU subscription, or switch the O*NET step back to `--provider claude`.
- [ ] Rotate the hardcoded PDL key in `PDL Testing/.py` and delete it from the file.
- [ ] After handover, rotate every key in `.env` that the departing owner registered.

### Code
- [ ] **Rebuild the edit-sync / Compilation step as a real script.** It ran on temporary scripts that no longer exist. Needed behaviour:
  - Diff edited rows by `Stu G Num` + occurrence.
  - Sync them to the Master and every sheet.
  - Re-run ZR, Glassdoor and O*NET.
  - Patch only the changed rows.
  - Keep the `ONET BLS Source` formulas (columns U/V/W).
  - Back up before every write.
- [ ] **[decide]** `run_salary_stage.py` and `combine_salaries.py` still target Salary.com and the old BLS review flow. Update them or archive them.
- [ ] Put the project under version control: private GitHub repo, `.env` and raw/cache folders in `.gitignore`.

### Files
- [ ] Move the 25 `- backup` files into `_archive/backups/`.
- [ ] **[decide]** Retire `ZR & GD Estimate Salary (updated).xlsx` and `ZR & GD Estimate Salary.xlsx`. Both are stale, and the Salary Compilation workbook replaced them.
- [ ] Rebuild `CCB Data Model.xlsx` from the current files. The last build was 2026-11-11, before the 11/16–11/18 edits.
- [ ] **[decide]** Is `Build master.py` how the current Master Sheet was built, or is it obsolete?

### Knowledge transfer
- [ ] One live walkthrough: one record through every stage, using `Demo of 20 Records/`.
- [ ] **[decide]** Resolve the match_method rule (section 3) so the next person isn't guessing.

## 3. Decisions to record in `04_DECISIONS.md`

**Stage A/B (already in CLAUDE.md, summarise and link)**
- A1 uses PDL `/v5/person/enrich`, not identify; misses are free.
- B1 is profile-only, with no name+school fallback.
- Same student on multiple rows: one call per student.
- Max 2 paid attempts per record. Every raw response is logged before parsing.

**match_method (needs a rule)**
- CLAUDE.md allows 4 values. 43 Master rows are `unverified`, kept by choice.
- When a hand-found URL + hand-typed job replaced a wrong PDL match:
  - Student G got `hand-filled`.
  - Student H kept `manual-url`.
- **[decide]** one rule.

**Salaries (Stage C)**
- Sources: ZipRecruiter + Glassdoor (OpenWeb Ninja), O*NET. Each has its own script and output.
- Internships are excluded by title. Volunteers are excluded by **Job Type**, not title (2026-11-18).
- O*NET matching uses Azure OpenAI (2026-11-17). Wording-first prompt. Manual crosswalk picks override AI picks.
- Settled SOC picks: Business Analyst → 15-2051.01; Client Relations Specialist → 41-3091.00 (all companies).
- When O*NET has no wage ("All Other" codes), fill from **BLS OEWS national**, May 2025. Metro/state was rejected because it ran ~1.8x ZipRecruiter. Foreign locations stay blank. The source is shown in `O*NET Wage Source`.
- No blended salary figure; sources shown side by side.
- BLS title matching (`Salary Estimation/title_match.py`) uses a word-overlap scorer at cutoff 0.4, which was confirmed as good enough.

**Power BI**
- Star schema: Dim_Graduate, Fact_Degree, Dim_Program, Dim_Term, Fact_Salary, Dim_Source, Dim_MatchMethod.
- Slicers on dimension tables only.
- Term sort = Year×10 + season.
- Self-Report survey links through Dim_Program (Level + Concentration). Spring 2027/2028 responses are excluded.

## 4. Open issues for `05_OPEN_ISSUES.md`

**Business decisions pending**
- PDL renewal go/no-go; credit purchase proposal.
- Payscale.
- SQL Server.
- Job Type taxonomy.
- Supervisor approval for the Azure subscription.

**Data**
- Two different students share one LinkedIn URL (Student I; G Numbers in the Master Sheet on GMU storage).
- 1,885 rows with blank Job Type.
- "Intership" typo not caught by the internship filter.
- Industry spelling variants; 15 malformed `'---` emails.
- 34 rows on 11-9199 "Managers, All Other" ($141,900) from vague titles like "Manager" and "Director".
- 322 low-confidence AI SOC picks.
- 22 rows with no O*NET/BLS wage: 18 foreign, 4 military.
- ZipRecruiter is systematically the lowest source.

**Methodology**
- Cross-term salary comparisons don't yet show months since graduation (CLAUDE.md: a bug).
- There's no cross-batch record of already-queried students, so a new batch can pay for the same student twice.

## 5. Suggested order

1. Section 2 **[decide]** items. They're quick, and everything else depends on them.
2. `06_ACCOUNTS_AND_KEYS.md` + key/account transfer.
3. File cleanup + `02_FILE_MAP.md`.
4. `04_DECISIONS.md`, `05_OPEN_ISSUES.md`.
5. Rebuild the edit-sync script, then `03_RUNBOOK.md` (so it documents real commands).
6. `01_README.md`, `07_POWER_BI.md`.
7. Walkthrough with the next person.

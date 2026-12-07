"""
soc_crosswalk.py
----------------
The standing Current Title -> O*NET-SOC decision list, shared by
onet_match_titles.py (pre-fills Confirmed SOC Code from it) and
onet_fill_salaries.py (adds newly confirmed codes to it).

Why this exists: each review file used to start with a blank Confirmed SOC
Code column, so every run re-decided every title from scratch -- and a
wrong pick (Business Analyst -> 13-1111.00 Management Analysts, corrected
to 15-2051.01 on 2026-09-28) could slip back in on the next file. Once a
title is confirmed here it stays decided until someone changes it.

File: soc_crosswalk.xlsx, sheet "Crosswalk". Columns:
    Title | SOC Code | SOC Title | Rationale | Confirmed On |
    Company | Match Source | Confidence
Titles match case-insensitively after whitespace normalization. Edit the
file directly to change a decision.

Two kinds of rows (added 2026-11-02):
  - MANUAL decisions (Match Source blank or "manual", Company blank): apply
    to the title at every company. load_crosswalk() returns ONLY these, so
    every older caller (onet_match_titles.py, onet_fill_salaries.py, the BLS
    oews_batch.py) behaves exactly as before.
  - AI picks (Match Source "AI (Claude)", written by onet_semantic_salaries.py):
    apply only to the same title AT THE SAME company (Company column), since
    Claude matched using the company/industry/location too. Read with
    load_ai_picks(), written with save_ai_pick(). save_crosswalk() keeps them.

Also holds the review-flag rules, so both scripts flag the same things.
"""

import os
from datetime import date

import pandas as pd

CROSSWALK_FILE = "soc_crosswalk.xlsx"
SHEET = "Crosswalk"
COLUMNS = ["Title", "SOC Code", "SOC Title", "Rationale", "Confirmed On",
           "Company", "Match Source", "Confidence"]
AI_SOURCE = "AI (Claude)"


def normalize(title):
    return " ".join(str(title).strip().split())


def title_key(title):
    return normalize(title).lower()


def _clean(value):
    if value is None or (isinstance(value, float) and pd.isna(value)):
        return ""
    return str(value).strip()


def _read_rows(path):
    if not os.path.exists(path):
        return []
    df = pd.read_excel(path, sheet_name=SHEET, dtype=str)
    rows = []
    for _, row in df.iterrows():
        entry = {c: _clean(row.get(c)) for c in COLUMNS}
        if entry["Title"] and entry["SOC Code"]:
            rows.append(entry)
    return rows


def _is_ai(entry):
    return entry.get("Match Source", "").startswith("AI") or bool(entry.get("Company"))


def _write_rows(rows, path):
    df = pd.DataFrame(sorted(rows, key=lambda e: (e["Title"].lower(), e.get("Company", "").lower())),
                      columns=COLUMNS)
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name=SHEET, index=False)
        ws = writer.sheets[SHEET]
        for col, width in zip("ABCDEFGH", (40, 14, 55, 60, 14, 32, 14, 12)):
            ws.column_dimensions[col].width = width
        ws.freeze_panes = "A2"


def load_crosswalk(path=CROSSWALK_FILE):
    """MANUAL decisions only -> {title_key: entry}. AI picks are excluded (see
    load_ai_picks), so callers written before AI picks existed are unaffected."""
    return {title_key(e["Title"]): e for e in _read_rows(path) if not _is_ai(e)}


def save_crosswalk(crosswalk, path=CROSSWALK_FILE):
    """Write the manual decisions in `crosswalk`, keeping any AI picks already
    in the file (older callers only know about manual rows)."""
    ai_rows = [e for e in _read_rows(path) if _is_ai(e)]
    _write_rows(list(crosswalk.values()) + ai_rows, path)


def company_key(company):
    return normalize(company).lower() if company else ""


def load_ai_picks(path=CROSSWALK_FILE):
    """AI picks -> {(title_key, company_key): entry}. Reused only for the same
    title at the same company (decided 2026-11-02)."""
    return {(title_key(e["Title"]), company_key(e["Company"])): e
            for e in _read_rows(path) if _is_ai(e)}


def save_ai_pick(title, company, soc, soc_title, reason, confidence, path=CROSSWALK_FILE,
                 source=AI_SOURCE):
    """Add or replace one AI pick, keeping every other row (manual and AI)."""
    save_ai_picks([(title, company, soc, soc_title, reason, confidence)], path=path, source=source)


def save_ai_picks(picks, path=CROSSWALK_FILE, source=AI_SOURCE):
    """Add or replace several AI picks in one write. picks = [(title, company, soc,
    soc_title, reason, confidence), ...]; source is the Match Source label,
    e.g. "AI (Claude)" or "AI (Azure gpt-6.1-terra)"."""
    new_keys = {(title_key(t), company_key(c)) for t, c, *_ in picks}
    rows = [e for e in _read_rows(path)
            if not (_is_ai(e) and (title_key(e["Title"]), company_key(e["Company"])) in new_keys)]
    for title, company, soc, soc_title, reason, confidence in picks:
        rows.append({"Title": normalize(title), "SOC Code": soc, "SOC Title": soc_title or "",
                     "Rationale": reason or "", "Confirmed On": date.today().isoformat(),
                     "Company": normalize(company) if company else "", "Match Source": source,
                     "Confidence": confidence or ""})
    _write_rows(rows, path)


def upsert(crosswalk, title, soc, soc_title="", rationale=""):
    """Add or update one decision. Returns the previous SOC code if this
    CHANGED an existing entry, else None."""
    key = title_key(title)
    prev = crosswalk.get(key)
    if prev and prev["SOC Code"] == soc:
        if soc_title and not prev["SOC Title"]:
            prev["SOC Title"] = soc_title
        if rationale and not prev["Rationale"]:
            prev["Rationale"] = rationale
        return None
    crosswalk[key] = {
        "Title": normalize(title),
        "SOC Code": soc,
        "SOC Title": soc_title or "",
        "Rationale": rationale or (prev or {}).get("Rationale", ""),
        "Confirmed On": date.today().isoformat(),
    }
    return prev["SOC Code"] if prev else None


def review_flags(soc, candidate_codes, crosswalk_soc=""):
    """Reasons a confirmed code deserves a second look. Empty list = none.

    candidate_codes: codes from Candidate 1..N, in rank order.
    crosswalk_soc:   what the crosswalk already says for this title, if anything.
    """
    flags = []
    if not soc:
        return flags
    if crosswalk_soc and crosswalk_soc != soc:
        flags.append(f"differs from crosswalk ({crosswalk_soc})")
    if soc not in candidate_codes:
        flags.append("not among O*NET candidates")
    elif candidate_codes and soc != candidate_codes[0]:
        flags.append(f"not Candidate 1 (is Candidate {candidate_codes.index(soc) + 1})")
    if not soc.endswith(".00"):
        flags.append("sub-occupation: wage likely from parent SOC")
    return flags


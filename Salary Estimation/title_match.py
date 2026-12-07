"""
title_match.py
---------------
Matches free-text job titles (e.g. from the graduate outcomes spreadsheet)
to a 2018 SOC code, using BLS's official SOC Direct Match Title File -- the
same title -> SOC crosswalk BLS itself uses to code OEWS, so a match here
is guaranteed to exist in oews_fetch.py's data (unlike O*NET-SOC codes,
which can be more granular than OEWS publishes -- see oews_fetch.py's
33-3021.06 note).

Source file: PDL Testing/reference/soc_2018_direct_match_title_file.xlsx
BLS blocks automated downloads of this file (same "Access Denied" bot
protection documented for the OEWS pages in research_bls_oews.md), so it
must be saved there manually from:
  https://www.bls.gov/soc/2018/soc_2018_direct_match_title_file.xlsx

match_title(title) does:
  1. exact match (case/punctuation-insensitive) against the ~6,500 direct
     match titles -> single answer, high confidence.
  2. fuzzy match if no exact hit -> ranked candidates, needs a human sanity
     check (same as the manual "close match" / "weak match" judgment calls
     in research_bls_oews.md). This is word-level, not difflib's raw
     character edit-distance: character-level scoring rates "Audit Staff"
     as closer to "Quilt Stuffer" than to "Auditor" (they share more raw
     letters), which is useless for job titles where word order varies
     ("Audit Staff" / "Staff Auditor") and words take different forms
     ("audit" / "auditor"). The scorer instead greedily pairs up each
     query word with the closest candidate word (exact, or a >=4-letter
     shared prefix so audit<->auditor still counts) and scores by the
     fraction of words that paired.

get_override / save_override persist human decisions from the
oews_batch.py review workflow to title_overrides.json (same folder), keyed
by normalized title, so a title someone already reviewed and picked a SOC
for isn't shown for re-review the next time it's seen. This is a plain
lookup table, not a learned/trained model -- it only ever returns exactly
what a human previously chose for that exact (normalized) title string.

Usage:
    python title_match.py "Audit Staff" "Shift Manager"
        Prints ranked SOC candidates for each title given on the command
        line (or a built-in sample list if none given).
"""

import json
import re
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import openpyxl

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_PATH = SCRIPT_DIR / "reference" / "soc_2018_direct_match_title_file.xlsx"
DEFINITIONS_PATH = SCRIPT_DIR / "reference" / "soc_2018_definitions.xlsx"
OVERRIDES_PATH = SCRIPT_DIR / "title_overrides.json"

STOPWORDS = {"and", "of", "the", "for", "in", "a", "an", "to", "or", "&"}


def _normalize(text):
    text = text.lower()
    text = re.sub(r"[^a-z0-9]+", " ", text)
    return text.strip()


def _tokens(norm_text):
    return [t for t in norm_text.split() if t not in STOPWORDS]


def _words_match(a, b):
    """True for an identical word, or a shared prefix of >=4 letters so
    common suffix variants (audit/auditor, sale/sales) still count."""
    if a == b:
        return True
    return len(a) >= 4 and len(b) >= 4 and (a.startswith(b) or b.startswith(a))


def _overlap_score(query_tokens, cand_tokens):
    """Greedily pairs each query word with an unused candidate word it
    matches, then scores by the fraction of the longer word list that
    paired up -- so extra/missing words in either title cost you, and
    word order never matters."""
    if not query_tokens or not cand_tokens:
        return 0.0
    used = set()
    paired = 0
    for qt in query_tokens:
        for i, ct in enumerate(cand_tokens):
            if i not in used and _words_match(qt, ct):
                used.add(i)
                paired += 1
                break
    return paired / max(len(query_tokens), len(cand_tokens))


@lru_cache(maxsize=1)
def _load_table(path=None):
    """Returns (exact_index, catalog):
      exact_index: {normalized direct_match_title: (soc_code, soc_title, direct_match_title)}
      catalog:     [(soc_code, soc_title, direct_match_title, tokens), ...] one per
                   unique normalized title, for scoring against a query's tokens
    """
    path = Path(path) if path else DEFAULT_PATH
    if not path.exists():
        raise FileNotFoundError(
            f"{path} not found. BLS blocks automated downloads -- get it manually from:\n"
            "  https://www.bls.gov/soc/2018/soc_2018_direct_match_title_file.xlsx\n"
            f"and save it to {path}"
        )
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]

    exact_index = {}
    catalog = []
    header_seen = False
    for row in ws.iter_rows(values_only=True):
        if not header_seen:
            if row[:3] == ("2018 SOC Code", "2018 SOC Title", "2018 SOC Direct Match Title"):
                header_seen = True
            continue
        soc_code, soc_title, direct_title = row[0], row[1], row[2]
        if not soc_code or not direct_title:
            continue
        norm = _normalize(direct_title)
        if norm in exact_index:
            continue
        exact_index[norm] = (soc_code, soc_title, direct_title)
        catalog.append((soc_code, soc_title, direct_title, tuple(_tokens(norm))))
    return exact_index, catalog


def match_title(title, top_n=5, cutoff=0.4, path=None):
    """
    Free-text job title -> ranked SOC candidates.
    Returns {"method": "exact"|"fuzzy"|"none", "matches": [
        {"soc_code", "soc_title", "matched_title", "score"}, ...
    ]}
    """
    exact_index, catalog = _load_table(path)
    norm = _normalize(title)

    if norm in exact_index:
        soc_code, soc_title, direct_title = exact_index[norm]
        return {"method": "exact", "matches": [
            {"soc_code": soc_code, "soc_title": soc_title, "matched_title": direct_title, "score": 1.0}
        ]}

    query_tokens = _tokens(norm)
    scored = []
    for soc_code, soc_title, direct_title, cand_tokens in catalog:
        score = _overlap_score(query_tokens, cand_tokens)
        if score >= cutoff:
            scored.append((score, soc_code, soc_title, direct_title))
    if not scored:
        return {"method": "none", "matches": []}

    scored.sort(key=lambda x: -x[0])
    seen_soc = set()
    matches = []
    for score, soc_code, soc_title, direct_title in scored:
        if soc_code in seen_soc:
            continue
        seen_soc.add(soc_code)
        matches.append({"soc_code": soc_code, "soc_title": soc_title,
                         "matched_title": direct_title, "score": round(score, 3)})
        if len(matches) == top_n:
            break
    return {"method": "fuzzy", "matches": matches}


def soc_title_for(soc_code, path=None):
    """6-digit SOC code -> its official SOC title, or None if not in the
    Direct Match file (e.g. a code typed by hand that BLS doesn't list)."""
    _, catalog = _load_table(path)
    for code, soc_title, _direct_title, _tokens in catalog:
        if code == soc_code:
            return soc_title
    return None


@lru_cache(maxsize=1)
def _load_definitions(path=None):
    """{soc_code: full definition text}, from soc_2018_definitions.xlsx --
    only the 'Detailed' rows (6-digit codes) carry real definition text;
    Major/Minor/Broad group rows are skipped."""
    path = Path(path) if path else DEFINITIONS_PATH
    if not path.exists():
        return {}
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    ws = wb[wb.sheetnames[0]]

    definitions = {}
    header_seen = False
    for row in ws.iter_rows(values_only=True):
        if not header_seen:
            if row[:4] == ("SOC Group", "SOC Code", "SOC Title", "SOC Definition"):
                header_seen = True
            continue
        group, soc_code, _soc_title, definition = row[0], row[1], row[2], row[3]
        if group == "Detailed" and soc_code and definition:
            definitions[soc_code] = definition
    return definitions


def definition_for(soc_code, path=None):
    """6-digit SOC code -> its official BLS definition text, or None if
    unavailable (definitions file missing, or code not in it)."""
    return _load_definitions(path).get(soc_code)


def _load_overrides():
    if OVERRIDES_PATH.exists():
        return json.loads(OVERRIDES_PATH.read_text(encoding="utf-8"))
    return {}


def get_override(title):
    """Previously-chosen SOC for this exact (normalized) title, or None.
    Returns {"soc_code", "soc_title", "original_title", "saved_at"}."""
    return _load_overrides().get(_normalize(title))


def save_override(title, soc_code, soc_title=None):
    """Records a human's SOC choice for this title so future oews_batch.py
    runs recognize it and skip re-showing candidates for review."""
    overrides = _load_overrides()
    overrides[_normalize(title)] = {
        "original_title": title,
        "soc_code": soc_code,
        "soc_title": soc_title or soc_title_for(soc_code),
        "saved_at": datetime.now().isoformat(timespec="seconds"),
    }
    OVERRIDES_PATH.write_text(json.dumps(overrides, indent=2), encoding="utf-8")


if __name__ == "__main__":
    import sys

    test_titles = sys.argv[1:] or [
        "Audit Staff",
        "Information Technology Team Lead",
        "Sales Development Representative",
        "Teller",
        "Staff Auditor",
        "Shift Manager",
        "Head Coach & Community Manager",
        "Inclusive Recreation Manager",
    ]
    for t in test_titles:
        result = match_title(t)
        print(f"\n{t!r} -> {result['method']}")
        for m in result["matches"]:
            print(f"  {m['soc_code']}  {m['soc_title']:<45} "
                  f"(matched: {m['matched_title']!r}, score={m['score']})")

"""
title_utils.py
--------------
Job-title rules shared by the Stage C salary scripts.

is_internship(title)
    Internships are NOT counted (decided 2026-10-06): annual full-time salary
    figures don't describe intern pay. Salary scripts skip them before any
    call; combine_salaries.py leaves them out of comparisons and counts.
    Matches "Intern"/"Interns"/"Internship" as a word -- not "Internal
    Auditor" or "International ...".

title_variants(title)
    Other versions of a title to retry when the exact title isn't found.
    First common equivalents ("Team Lead" -> "Team Leader", "Sr Acct Mgr" ->
    "Senior Accountant Manager"), then simpler versions,
    e.g. "GPS Audit Assurance Intern" -> "Audit Assurance Intern" (GPS is an
    EY-internal department name Glassdoor doesn't use). In order: drop
    (parentheticals); drop a leading/trailing all-caps acronym unless it's a
    meaningful one (IT, HR, QA...); drop the first word if 4+ words remain.

title_similarity(a, b)
    0..1 score between our title and the title a source says it matched.
    Word-order-insensitive, so "Assistant Project Management" vs "Project
    Management Assistant" = 1.0. A retried (non-exact) title is only
    accepted at >= MIN_SIMILARITY (~80%, decided 2026-10-06).
"""

import re
from difflib import SequenceMatcher

from location_utils import normalize

MIN_SIMILARITY = 0.8

# All-caps tokens that carry meaning and must NOT be stripped.
KEEP_ACRONYMS = {
    "IT", "HR", "QA", "UX", "UI", "AI", "ML", "PR", "VP", "SVP", "EVP", "CEO", "CFO", "COO",
    "CTO", "CIO", "CMO", "SAP", "AWS", "CPA", "RN", "LPN", "EMT", "SEO", "CRM", "ERP",
    "II", "III", "IV", "SR", "JR", "BI", "GIS", "DBA", "SQL", "ESL", "ABA", "IRS", "EHS",
}


LEVEL_WORDS = {
    "senior", "sr", "junior", "jr", "lead", "principal", "chief", "head", "staff",
    "assistant", "associate", "executive", "entry", "entry-level", "trainee", "apprentice",
    "deputy", "managing", "vice",
}


# Common equivalents, tried before the other retries. Abbreviations expand
# anywhere; "Lead" -> "Leader" only as the LAST word ("Team Lead" -> "Team
# Leader", but "Lead Software Engineer" is left alone).
ABBREVIATIONS = {
    "mgr": "Manager", "sr": "Senior", "jr": "Junior", "asst": "Assistant",
    "assoc": "Associate", "admin": "Administrative", "coord": "Coordinator",
    "rep": "Representative", "spec": "Specialist", "eng": "Engineer", "dir": "Director",
    "svc": "Service", "ops": "Operations",
}
# Ambiguous, deliberately NOT expanded: "acct" (Account vs Accountant -- "Acct
# Mgr" is usually Account Manager), "tech" ("Tech Lead" isn't a Technician).
LAST_WORD_EQUIVALENTS = {"lead": "Leader", "leader": "Lead", "admin": "Administrator"}


def is_internship(title):
    return bool(re.search(r"\bintern(s|ship|ships)?\b", normalize(title), re.I))


def is_volunteer(job_type):
    """Job Type column == "Volunteer" -> unpaid, not counted (decided 2026-11-18,
    like internships). Uses the Job Type the user set, NOT the title: a
    "Volunteer Coordinator" can be a paid job."""
    if job_type is None or (isinstance(job_type, float) and job_type != job_type):
        return False
    return normalize(str(job_type)).lower() == "volunteer"


def title_variants(title, max_variants=2):
    t = normalize(title)
    seen, out = {t.lower()}, []

    def add(v):
        v = " ".join(v.split()).strip(" -,/&|")
        if len(v.split()) >= 2 and v.lower() not in seen:
            seen.add(v.lower())
            out.append(v)

    words = t.split()
    expanded = []
    for i, w in enumerate(words):
        k = w.lower().strip(".")
        if i == len(words) - 1 and k in LAST_WORD_EQUIVALENTS:
            expanded.append(LAST_WORD_EQUIVALENTS[k])
        else:
            expanded.append(ABBREVIATIONS.get(k, w))
    add(" ".join(expanded))

    no_paren = re.sub(r"\s*\([^)]*\)", "", t)
    add(no_paren)

    words = no_paren.split()
    acronym = re.compile(r"[A-Z]{2,5}")
    while len(words) > 2 and acronym.fullmatch(words[0]) and words[0] not in KEEP_ACRONYMS:
        words.pop(0)
    while len(words) > 2 and acronym.fullmatch(words[-1]) and words[-1] not in KEEP_ACRONYMS:
        words.pop()
    add(" ".join(words))

    # Dropping one word still keeps >= 75% of the title -- but never a word
    # that sets the pay level ("Senior Business Analyst" != "Business Analyst").
    if len(words) >= 4 and words[0].lower().strip(".") not in LEVEL_WORDS:
        add(" ".join(words[1:]))
    return out[:max_variants]


def title_similarity(a, b):
    a, b = normalize(a).lower(), normalize(b).lower()
    if not a or not b:
        return 0.0
    straight = SequenceMatcher(None, a, b).ratio()
    tokens = SequenceMatcher(None, " ".join(sorted(re.findall(r"\w+", a))),
                             " ".join(sorted(re.findall(r"\w+", b)))).ratio()
    return round(max(straight, tokens), 3)

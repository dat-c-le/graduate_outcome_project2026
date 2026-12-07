"""
outcomes_fields.py
------------------
Shared field-derivation logic for the Costello Graduate Career Outcomes
pipeline. Imported by the discovery, enrichment, and consolidation scripts
so all three derive Level of Education, Concentration, and School Year
the same way.

Mirrors the Excel formulas used in the 2025-2026 Graduate sheet:

  Concentration:
    =IF(OR(G="",G="-----"),"",SWITCH(G,"ACCT","Accounting","BUSA",
      "Business Analytics",..., G))

  Level of Education:
    =IF(OR(G="",G="-----"),"",IF(OR(LEFT(G,6)="Master",LEFT(G,4)="MBA,",
      LEFT(G,3)="MS,",LEFT(G,5)="(M.S.",G="MSA",G="MSBA",G="MSF",G="MSM",
      G="MBA",G="MRED",G="MSRED"),"Master",
      IF(ISNUMBER(SEARCH("Certificate",G)),"Certificate","Bachelor")))

Note the deliberate strictness: standalone undergraduate codes such as
MIS, MGMT, ACCT, BUSA and FNAN resolve to Bachelor. Only the explicit
master's codes (MSA, MSBA, MSF, MSM, MBA, MRED, MSRED) and the
"Master"/"MBA,"/"MS,"/"(M.S." prefixes resolve to Master.
"""

import re

# ---------------------------------------------------------------------------
# Concentration
# ---------------------------------------------------------------------------

CONCENTRATION_MAP = {
    # Undergraduate program codes
    "ACCT": "Accounting",
    "BUSA": "Business Analytics",
    "FNAN": "Finance",
    "FPWM": "Financial Planning and Wealth Management",
    "MGMT": "Management",
    "MIS": "Management Information Systems",
    "MKTG": "Marketing",
    "OSCM": "Operations and Supply Chain Management",
    "GEBU": "General Business",
    "PSYCH": "Psychology",
    # Graduate program codes
    "MSA": "Accounting",
    "MSBA": "Business Analytics",
    "MSF": "Finance",
    "MSM": "Management",
    "MBA": "Business Administration",
    "MRED": "Real Estate Development",
    "MSRED": "Real Estate Development",
}

# ---------------------------------------------------------------------------
# Level of Education
# ---------------------------------------------------------------------------

MASTER_EXACT = {"MSA", "MSBA", "MSF", "MSM", "MBA", "MRED", "MSRED"}
MASTER_PREFIXES = ("master", "mba,", "ms,", "(m.s.")

EMPTY_VALUES = {"", "-----", "nan", "none", "n/a"}


def _clean(value):
    if value is None:
        return ""
    text = str(value).strip()
    return "" if text.lower() in EMPTY_VALUES else text


def extract_concentration(program):
    """Primary Program -> Concentration (falls back to the value as-is)."""
    p = _clean(program)
    if not p:
        return ""
    return CONCENTRATION_MAP.get(p.upper(), p)


def extract_level(program):
    """Primary Program -> Master / Certificate / Bachelor."""
    p = _clean(program)
    if not p:
        return ""
    if p.upper() in MASTER_EXACT:
        return "Master"
    low = p.lower()
    if any(low.startswith(prefix) for prefix in MASTER_PREFIXES):
        return "Master"
    if "certificate" in low:
        return "Certificate"
    return "Bachelor"


# ---------------------------------------------------------------------------
# School Year
# ---------------------------------------------------------------------------
# Academic year runs Fall -> Summer:
#   Fall 2024, Winter 2025, Spring 2025, Summer 2025  ->  "2024-2025"

TERM_ORDER = {"fall": 0, "winter": 1, "spring": 2, "summer": 3}


def extract_school_year(graduation_date):
    """
    Graduation Date -> academic year string, e.g. "2024-2025".

    Accepts "Fall 2024", "Winter 2025", "Spring 2025", "Summer 2025",
    "05/2025", "2025-05-15", or a datetime/Timestamp. Fall belongs to the
    year it starts; Winter/Spring/Summer belong to the prior fall's year.
    Month-based fallback: Aug-Dec -> that year starts the academic year.
    """
    value = _clean(graduation_date)
    if not value:
        return ""

    low = value.lower()

    # Term + year, e.g. "Spring 2025"
    year_match = re.search(r"(19|20)\d{2}", low)
    for term, _ in TERM_ORDER.items():
        if term in low and year_match:
            year = int(year_match.group(0))
            start = year if term == "fall" else year - 1
            return f"{start}-{start + 1}"

    # Date-like fallback: derive from month
    try:
        import pandas as pd
        ts = pd.to_datetime(value, errors="coerce")
        if ts is not None and not pd.isna(ts):
            start = ts.year if ts.month >= 8 else ts.year - 1
            return f"{start}-{start + 1}"
    except Exception:
        pass

    # Year only
    if year_match:
        year = int(year_match.group(0))
        return f"{year - 1}-{year}"

    return ""


def extract_term(graduation_date):
    """Graduation Date -> 'Fall' / 'Winter' / 'Spring' / 'Summer' (or '')."""
    value = _clean(graduation_date).lower()
    if not value:
        return ""
    for term in TERM_ORDER:
        if term in value:
            return term.title()
    try:
        import pandas as pd
        ts = pd.to_datetime(value, errors="coerce")
        if ts is not None and not pd.isna(ts):
            month = ts.month
            if month in (8, 9, 10, 11):
                return "Fall"
            if month in (12, 1, 2):
                return "Winter"
            if month in (3, 4, 5):
                return "Spring"
            return "Summer"
    except Exception:
        pass
    return ""


def add_derived_columns(df, program_col="Primary Program",
                        grad_col="Graduation Date"):
    """
    Add Level of Education, Concentration, School Year and Term columns to a
    DataFrame in place (existing non-empty values are preserved).
    Returns the DataFrame for chaining.
    """
    def fill(col, func, source_col):
        if source_col not in df.columns:
            return
        if col not in df.columns:
            df[col] = ""
        df[col] = [
            existing if str(existing).strip() not in ("", "nan") else func(src)
            for existing, src in zip(df[col], df[source_col])
        ]

    fill("Level of Education", extract_level, program_col)
    fill("Concentration", extract_concentration, program_col)
    fill("School Year", extract_school_year, grad_col)
    fill("Term", extract_term, grad_col)
    return df

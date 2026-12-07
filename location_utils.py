"""
location_utils.py
-----------------
One set of rules for turning a cohort "Location" value into a priceable
place, shared by every Stage C salary source so they price the same person
in the same place (otherwise a cross-source comparison is comparing
geographies, not estimates):

    salcom_fill_salaries.py                     -> location_scopes()
    PDL Testing/Salary Estimation/oews_fill_wages.py -> oews_area_order()

Decisions (2026-10-06):
  - "City, State" (state as name or code, optional ", United States") -> that city.
  - LinkedIn metro label "Washington DC-Baltimore Area" -> Washington, DC.
  - A US state with no city -> that state, then national.
  - Blank or "Remote" -> Virginia (most CCB grads stay in-state), then national.
  - Foreign / unrecognized metro / typo -> not priced. VA or national pay
    would be wrong for them; fix the data instead.
"""

import math
import re

STATES = {
    "alabama": "AL", "alaska": "AK", "arizona": "AZ", "arkansas": "AR", "california": "CA",
    "colorado": "CO", "connecticut": "CT", "delaware": "DE", "district of columbia": "DC",
    "florida": "FL", "georgia": "GA", "hawaii": "HI", "idaho": "ID", "illinois": "IL",
    "indiana": "IN", "iowa": "IA", "kansas": "KS", "kentucky": "KY", "louisiana": "LA",
    "maine": "ME", "maryland": "MD", "massachusetts": "MA", "michigan": "MI",
    "minnesota": "MN", "mississippi": "MS", "missouri": "MO", "montana": "MT",
    "nebraska": "NE", "nevada": "NV", "new hampshire": "NH", "new jersey": "NJ",
    "new mexico": "NM", "new york": "NY", "north carolina": "NC", "north dakota": "ND",
    "ohio": "OH", "oklahoma": "OK", "oregon": "OR", "pennsylvania": "PA",
    "rhode island": "RI", "south carolina": "SC", "south dakota": "SD", "tennessee": "TN",
    "texas": "TX", "utah": "UT", "vermont": "VT", "virginia": "VA", "washington": "WA",
    "west virginia": "WV", "wisconsin": "WI", "wyoming": "WY",
}
STATE_CODES = set(STATES.values())

# State FIPS codes -- BLS OEWS state area code is FIPS + "00000" (VA 51 -> 5100000).
STATE_FIPS = {
    "AL": "01", "AK": "02", "AZ": "04", "AR": "05", "CA": "06", "CO": "08", "CT": "09",
    "DE": "10", "DC": "11", "FL": "12", "GA": "13", "HI": "15", "ID": "16", "IL": "17",
    "IN": "18", "IA": "19", "KS": "20", "KY": "21", "LA": "22", "ME": "23", "MD": "24",
    "MA": "25", "MI": "26", "MN": "27", "MS": "28", "MO": "29", "MT": "30", "NE": "31",
    "NV": "32", "NH": "33", "NJ": "34", "NM": "35", "NY": "36", "NC": "37", "ND": "38",
    "OH": "39", "OK": "40", "OR": "41", "PA": "42", "RI": "44", "SC": "45", "SD": "46",
    "TN": "47", "TX": "48", "UT": "49", "VT": "50", "VA": "51", "WA": "53", "WV": "54",
    "WI": "55", "WY": "56",
}

# LinkedIn metro-area labels -> the city they're priced as. Add others only
# with sign-off -- "Dallas-Fort Worth Metroplex" is deliberately NOT mapped.
METRO_AREAS = {
    "washington dc-baltimore area": ("Washington", "DC"),
}

DEFAULT_STATE = "VA"  # blank or "Remote" location

# Cities priced at the BLS Washington-Arlington-Alexandria DC-VA-MD-WV metro
# (OEWS area 0047900) rather than their state. Not exhaustive -- a DC-area
# city missing here falls back to its state's OEWS figure, which is visible
# in "Area Used", not silent.
DC_METRO_CITIES = {
    ("washington", "DC"),
    *((c, "VA") for c in (
        "arlington", "alexandria", "fairfax", "falls church", "tysons", "tysons corner",
        "mclean", "vienna", "reston", "herndon", "chantilly", "centreville", "sterling",
        "ashburn", "leesburg", "dulles", "manassas", "manassas park", "springfield",
        "annandale", "burke", "lorton", "woodbridge", "dale city", "gainesville",
        "fairfax station", "oakton", "merrifield", "south riding", "haymarket",
        "bristow", "great falls", "fort belvoir", "stafford", "fredericksburg",
        "warrenton", "front royal", "quantico")),
    *((c, "MD") for c in (
        "bethesda", "rockville", "silver spring", "gaithersburg", "germantown",
        "college park", "hyattsville", "bowie", "largo", "upper marlboro", "lanham",
        "greenbelt", "laurel", "takoma park", "chevy chase", "potomac", "frederick",
        "waldorf", "clinton", "oxon hill", "national harbor", "landover", "beltsville")),
}


def normalize(value):
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return ""
    return " ".join(str(value).strip().split())


def _parts(loc):
    parts = [p.strip() for p in normalize(loc).split(",") if p.strip()]
    if parts and parts[-1].lower() in ("united states", "usa", "us"):
        parts = parts[:-1]
    return parts


def parse_location(loc):
    """'Fairfax, Virginia' / 'Arlington, VA' / 'tysons, virginia, united states'
    -> ('Fairfax', 'VA'). Returns (None, None) if it can't be parsed confidently."""
    parts = _parts(loc)
    if len(parts) == 1 and parts[0].lower() in METRO_AREAS:
        return METRO_AREAS[parts[0].lower()]
    if len(parts) != 2:
        return None, None
    city, state = parts
    code = state.upper() if state.upper() in STATE_CODES else STATES.get(state.lower())
    if not code or not re.fullmatch(r"[A-Za-z .'-]+", city):
        return None, None
    return city.title(), code


def state_only(loc):
    """'New Jersey, United States' / 'Virginia' -> 'NJ' / 'VA' (a US state with
    no city). None otherwise."""
    parts = _parts(loc)
    if len(parts) != 1:
        return None
    p = parts[0]
    return p.upper() if p.upper() in STATE_CODES else STATES.get(p.lower())


def location_scopes(loc):
    """Ordered (basis, city, state) levels to try for a city/state-priced API
    (Salary.com), or [] to not price it."""
    city, state = parse_location(loc)
    if city:
        return [("city", city, state)]
    st = state_only(loc)
    if st:
        return [(f"state ({st})", None, st), ("national", None, None)]
    if normalize(loc).lower() in ("", "remote"):
        return [("state default (VA)", None, DEFAULT_STATE), ("national", None, None)]
    return []


def oews_area_order(loc):
    """Ordered BLS OEWS areas for a Location, as (label, area_type, area_code).
    DC-metro cities -> DC metro, then their state, then national; other US
    locations -> their state, then national; blank/Remote -> Virginia, then
    national. [] = not priced (foreign/unrecognized). Same placement rules
    as location_scopes(), translated to OEWS geography (OEWS has no
    city level, and metro codes other than DC aren't mapped yet)."""
    national = ("national", "N", "0000000")

    def state_area(code, label=None):
        return (label or f"state ({code})", "S", STATE_FIPS[code] + "00000")

    city, state = parse_location(loc)
    if city:
        order = []
        if (city.lower(), state) in DC_METRO_CITIES:
            order.append(("washington_msa", "M", "0047900"))
        return order + [state_area(state), national]
    st = state_only(loc)
    if st:
        return [state_area(st), national]
    if normalize(loc).lower() in ("", "remote"):
        return [state_area(DEFAULT_STATE, "state default (VA)"), national]
    return []


# Locations outside the US -> country name (added 2026-11-10 for
# own_fill_salaries.py: Glassdoor answers foreign salaries at COUNTRY level,
# not city level -- "London, England" returned nothing, "United Kingdom" did).
# Matched on the last comma-separated part (region or country), lowercased.
FOREIGN_REGIONS = {
    "United Kingdom": ["england", "scotland", "wales", "northern ireland", "uk", "united kingdom"],
    "Ireland": ["leinster", "munster", "connacht", "ireland"],
    "Canada": ["ontario", "alberta", "british columbia", "quebec", "nova scotia", "manitoba", "canada"],
    "France": ["île-de-france", "ile-de-france", "occitanie", "hauts-de-france", "france"],
    "Germany": ["bavaria", "north rhine-westphalia", "lower saxony", "baden-württemberg",
                "berlin", "hesse", "germany"],
    "Switzerland": ["zurich", "vaud", "zug", "schwyz", "schaffhausen", "geneva", "switzerland"],
    "Austria": ["salzburg", "wien", "vienna", "austria"],
    "Netherlands": ["north holland", "south holland", "gelderland", "utrecht", "netherlands"],
    "Belgium": ["flanders", "brussels", "wallonia", "belgium"],
    "Denmark": ["hovedstaden", "denmark"],
    "Sweden": ["stockholm", "sweden"],
    "Finland": ["uusimaa", "finland"],
    "Spain": ["community of madrid", "catalonia", "spain"],
    "Italy": ["lombardy", "tuscany", "lazio", "italy"],
    "Croatia": ["šibenik-knin", "croatia"],
    "Ukraine": ["kyiv", "ukraine"],
    "Turkey": ["ankara", "istanbul", "turkey", "türkiye"],
    "Israel": ["tel aviv", "israel"],
    "Lebanon": ["mount lebanon", "lebanon"],
    "Saudi Arabia": ["riyadh", "makkah", "mecca", "asir", "saudi arabia"],
    "United Arab Emirates": ["dubai", "abu dhabi", "united arab emirates", "uae"],
    "Qatar": ["doha", "qatar"],
    "Oman": ["muscat", "oman"],
    "India": ["telangana", "tamil nadu", "haryana", "maharashtra", "andhra pradesh",
              "karnataka", "delhi", "india"],
    "Pakistan": ["sindh", "punjab", "pakistan"],
    "Nepal": ["damak", "nepal"],
    "South Korea": ["seoul", "gyeonggi", "incheon", "south korea", "seoul. korea", "korea"],
    "Japan": ["tokyo", "kanagawa", "yamaguchi", "osaka", "japan"],
    "China": ["shandong", "beijing", "shanghai", "guangdong", "china"],
    "Hong Kong": ["hong kong island", "kowloon", "hong kong"],
    "Vietnam": ["hà nội", "hồ chí minh", "vietnam"],
    "Philippines": ["metro manila", "philippines"],
    "Malaysia": ["selangor", "kuala lumpur", "malaysia"],
    "Mongolia": ["ulaanbaatar", "mongolia"],
    "Australia": ["queensland", "victoria", "new south wales", "australian capital territory",
                  "australia"],
    "Mexico": ["mexico city", "nayarit", "jalisco", "mexico"],
}
_REGION_TO_COUNTRY = {r: c for c, regions in FOREIGN_REGIONS.items() for r in regions}


def foreign_country(loc):
    """Country name for a location outside the US, or None if unknown.
    Korean-script addresses (e.g. '송파구, 서울특별시') map to South Korea."""
    text = normalize(loc)
    if re.search(r"[가-힣]", text):
        return "South Korea"
    parts = [p.strip().lower() for p in text.split(",") if p.strip()]
    for part in reversed(parts):
        if part in _REGION_TO_COUNTRY:
            return _REGION_TO_COUNTRY[part]
    return None

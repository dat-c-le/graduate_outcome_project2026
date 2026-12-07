"""
onet_client.py
--------------
Thin wrapper around the O*NET Web Services v2 API (api-v2.onetcenter.org).

Provides:
    search_titles(keyword, top_n=5)  -> keyword search, ranked candidate
                                         occupations for a free-text job title
    get_wage_outlook(soc_code)       -> national wage percentiles for an
                                         O*NET-SOC code

IMPORTANT: the O*NET API only publishes NATIONAL annual wage data at the
10th / median / 90th percentile (via My Next Move's job_outlook report).
There is no 25th/75th percentile and no state/MSA-level breakdown anywhere
in O*NET Web Services -- confirmed by testing every wage-shaped endpoint
in the reference manual (online/*/summary/wages, database tables, the
state= query param on job_outlook, etc.). If a project needs 25th/75th or
geography-adjusted wages, that has to come from BLS OEWS directly, not
this API.

Requires ONET_API_KEY in a .env file (or shell env) -- see My Account ->
API keys at https://services.onetcenter.org/. Sample code for other
languages: https://github.com/onetcenter/web-services-v2-samples/
"""

import os
import time

import requests

try:
    from dotenv import load_dotenv
    load_dotenv()
except ImportError:
    pass

BASE_URL = "https://api-v2.onetcenter.org"
RATE_LIMIT_SECONDS = 0.3

_session = requests.Session()


class OnetError(RuntimeError):
    pass


def _api_key():
    key = os.environ.get("ONET_API_KEY")
    if not key:
        raise OnetError(
            "ONET_API_KEY not set. Add it to a .env file in this folder:\n"
            "  ONET_API_KEY=your-key-here\n"
            "(found under My Account -> API keys at services.onetcenter.org)"
        )
    return key


def _get(path, params=None):
    resp = _session.get(
        f"{BASE_URL}{path}",
        params=params,
        headers={"X-API-Key": _api_key(), "Accept": "application/json"},
        timeout=20,
    )
    time.sleep(RATE_LIMIT_SECONDS)
    if resp.status_code == 404:
        return None
    if resp.status_code != 200:
        raise OnetError(f"GET {path} -> HTTP {resp.status_code}: {resp.text[:200]}")
    try:
        return resp.json()
    except ValueError:
        raise OnetError(f"GET {path} -> non-JSON response: {resp.text[:200]}")


def search_titles(keyword, top_n=5):
    """
    Free-text title -> ranked candidate occupations.
    Returns a list of up to top_n dicts: {"code", "title", "bright_outlook"}.
    Empty list if the keyword is blank or nothing matches.
    """
    keyword = (keyword or "").strip()
    if not keyword:
        return []
    data = _get("/online/search", params={"keyword": keyword})
    if not data:
        return []
    results = []
    for occ in data.get("occupation", [])[:top_n]:
        results.append({
            "code": occ.get("code", ""),
            "title": occ.get("title", ""),
            "bright_outlook": bool(occ.get("tags", {}).get("bright_outlook")),
        })
    return results


def get_wage_outlook(soc_code):
    """
    O*NET-SOC code (e.g. "15-1252.00") -> national annual wage percentiles.
    Returns {"10th": int, "median": int, "90th": int} or None if this
    occupation has no salary data published.
    """
    soc_code = (soc_code or "").strip()
    if not soc_code:
        return None
    data = _get(f"/mnm/careers/{soc_code}/job_outlook")
    if not data:
        return None
    salary = data.get("salary")
    if not salary:
        return None
    return {
        "10th": salary.get("annual_10th_percentile"),
        "median": salary.get("annual_median"),
        "90th": salary.get("annual_90th_percentile"),
    }


def get_occupation_title(soc_code):
    """O*NET-SOC code -> official occupation title, or None if unknown.
    Used when a confirmed code was looked up by hand rather than copied from
    a search candidate, so its title isn't already on hand."""
    soc_code = (soc_code or "").strip()
    if not soc_code:
        return None
    data = _get(f"/online/occupations/{soc_code}")
    return data.get("title") if data else None


def load_occupation_catalog(cache_path="onet_occupations.json", with_descriptions=True):
    """Every O*NET-SOC occupation as [{"code", "title", "zone", "description"}].
    Downloaded once (11 list pages + one request per occupation for its
    description, ~5 min, free) and saved to cache_path; later runs read the file.
    Used by onet_semantic_salaries.py so Claude can choose from ALL occupations."""
    import json
    if os.path.exists(cache_path):
        with open(cache_path, encoding="utf-8") as f:
            return json.load(f)
    catalog, start, step = [], 1, 100
    while True:
        data = _get("/online/occupations/", params={"start": start, "end": start + step - 1})
        occs = (data or {}).get("occupation", [])
        for o in occs:
            catalog.append({"code": o.get("code", ""), "title": o.get("title", ""),
                            "zone": (o.get("zone") or {}).get("code"), "description": ""})
        if not occs or not (data or {}).get("next"):
            break
        start += step
    if with_descriptions:
        for i, o in enumerate(catalog, 1):
            d = _get(f"/online/occupations/{o['code']}") or {}
            o["description"] = d.get("description", "")
            if i % 100 == 0:
                print(f"  O*NET descriptions: {i}/{len(catalog)}", flush=True)
    with open(cache_path, "w", encoding="utf-8") as f:
        json.dump(catalog, f, indent=1, ensure_ascii=False)
    return catalog

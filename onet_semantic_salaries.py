"""
onet_semantic_salaries.py
-------------------------
O*NET salaries in ONE step, with no human review (decided 2026-11-02):
graduate job titles are matched to O*NET-SOC occupations by MEANING using
Claude, then O*NET's national wage percentiles are attached.

Order for each graduate row (internships skipped -- not counted; so are rows
whose Job Type is "Volunteer", since 2026-11-18):
  1. Manual decision in soc_crosswalk.xlsx for the title      -> "manual crosswalk"
  2. Saved AI pick for the same title AT THE SAME company       -> "AI (saved)"
  3. Ask Claude (title + company + industry + location, choosing
     from ALL ~1,016 O*NET occupations with descriptions)       -> "AI (new)"
     The pick is saved to soc_crosswalk.xlsx (Match Source "AI (Claude)",
     with the company, a one-line reason and a confidence), so the same
     title at the same company is never asked again.
Low-confidence picks are still assigned, and flagged.

Output: onet_ai_salary_results__<input>.xlsx NEXT TO the input file -- the
input rows plus:
    O*NET SOC Code | O*NET SOC Title |
    O*NET Salary (10th) | O*NET Salary (Median) | O*NET Salary (90th) |
    O*NET Match Source | O*NET AI Confidence | O*NET AI Reason | O*NET Flag
    | O*NET Wage Source
Wages are NATIONAL annual 10th/median/90th (all O*NET publishes; see
onet_client.py) and cached in onet_wage_cache.json.
When O*NET publishes NO wage for the code (the "All Other" catch-alls, e.g.
13-1199.00), the row gets the BLS OEWS NATIONAL wage instead (same basis as
O*NET's); foreign locations stay blank (oews_client.py, added 2026-11-17;
metro/state was tried first and dropped the same day -- it ran ~1.8x
ZipRecruiter). "O*NET Wage Source" says which: "O*NET (national)" or
"BLS OEWS national, May <year>". Uses BLS_API_KEY from .env if present.

COST: each "AI (new)" match is one Claude request (model claude-opus-5-5).
The occupation list is sent as a cached system prompt, so repeat requests
mostly pay the cheap cache-read rate. Capped by --max-calls (default 20);
use --dry-run first to see how many titles would go to Claude. Every raw
Claude response is written to onet_ai_raw/ before it is read.

Requires ANTHROPIC_API_KEY and ONET_API_KEY in .env.

AZURE OPENAI (--provider azure, added 2026-11-17): the same matching done by a
Microsoft Azure OpenAI deployment instead of Claude. Titles are sent in
BATCHES (--batch-size, default 30) with the occupation list once per request,
because the list alone is ~96K tokens and the deployment's quota is per minute.
--max-calls then caps Azure REQUESTS (each covering up to --batch-size titles).
Picks are saved with Match Source "AI (Azure <deployment>)". Raw responses go to
onet_ai_raw/ like Claude's. Requires AZURE_OPENAI_ENDPOINT, AZURE_OPENAI_API_KEY
and AZURE_OPENAI_DEPLOYMENT in .env.

PILOT (--compare-crosswalk): ask the provider about every title already decided
in soc_crosswalk.xlsx (manual and AI picks) and write a side-by-side comparison
to onet_provider_comparison__<provider>.xlsx. Nothing is saved to the crosswalk.
Pass the cohort workbook as input to give the model each title's industry and
location; without it they're sent as unknown.

USAGE:
    python onet_semantic_salaries.py "Demo of 20 Records/PDL_B1_Enriched_Results__20_Records_7.0.xlsx" --dry-run
    python onet_semantic_salaries.py "Demo of 20 Records/PDL_B1_Enriched_Results__20_Records_7.0.xlsx" --max-calls 20
    python onet_semantic_salaries.py "cohort.xlsx" --provider azure --compare-crosswalk
    python onet_semantic_salaries.py "cohort.xlsx" --provider azure --max-calls 5
"""

import argparse
import json
import os
import re
import sys
from datetime import datetime
from pathlib import Path

import anthropic
import pandas as pd
import requests

import oews_client
from location_utils import normalize, oews_area_order
from onet_client import OnetError, get_wage_outlook, load_occupation_catalog
from soc_crosswalk import (CROSSWALK_FILE, _read_rows, company_key, load_ai_picks, load_crosswalk,
                           save_ai_pick, save_ai_picks, title_key)
from title_utils import is_internship, is_volunteer

try:
    from dotenv import load_dotenv
    load_dotenv(Path(__file__).resolve().parent / ".env")
except ImportError:
    pass

MODEL = "claude-opus-5-5"
ROOT = Path(__file__).resolve().parent
CROSSWALK = str(ROOT / CROSSWALK_FILE)
CATALOG_FILE = str(ROOT / "onet_occupations.json")
WAGE_CACHE = str(ROOT / "onet_wage_cache.json")
RAW_DIR = ROOT / "onet_ai_raw"

OUT_COLUMNS = ["O*NET SOC Code", "O*NET SOC Title", "O*NET Salary (10th)", "O*NET Salary (Median)",
               "O*NET Salary (90th)", "O*NET Match Source", "O*NET AI Confidence",
               "O*NET AI Reason", "O*NET Flag", "O*NET Wage Source"]   # Wage Source last: added
                                                                         # 2026-11-17, keeps older column positions

ANSWER_SCHEMA = {
    "type": "object",
    "properties": {
        "soc_code": {"type": "string", "description": "O*NET-SOC code from the list, e.g. 15-2051.01"},
        "confidence": {"type": "string", "enum": ["high", "medium", "low"]},
        "reason": {"type": "string", "description": "One sentence on why this occupation fits"},
    },
    "required": ["soc_code", "confidence", "reason"],
    "additionalProperties": False,
}

INSTRUCTIONS = """You classify a university graduate's current job into exactly one O*NET-SOC occupation from the list below.

How to choose:
- Prefer the occupation whose title shares the job title's wording whenever it is a reasonable fit for the work. For example, "Business Analyst" -> Business Intelligence Analysts, "Financial Analyst" -> Financial and Investment Analysts, "Project Manager" -> Project Management Specialists. Choose a differently-worded occupation only when the shared words would be misleading.
- Shared words are misleading when they mean something else in context: "Team Lead" at a grocery chain is a first-line retail supervisor, not "Team Assemblers"; "Produce Associate" at a supermarket stocks produce, not "Producers and Directors"; a "Teller" at a bank is a bank teller, not a fortune teller.
- Use the company, industry and location to settle ambiguous titles (a "Teller" at a bank is a bank teller).
- Respect the level the title implies: assistant, associate, junior and analyst roles are not manager occupations, and "Senior"/"Lead"/"Manager" titles are not entry-level ones.
- Choose a code that appears in the list, copied exactly.

Confidence:
- high: the title clearly corresponds to this occupation.
- medium: a reasonable fit, but another listed occupation is also plausible.
- low: the title is vague, unusual or self-employed, and the pick is a best guess.

Give the reason as one short sentence.

O*NET occupations (code | title | job zone | description):
"""

AZURE_BATCH_NOTE = """

You will receive several graduates' jobs, each with a numeric id. Classify each one independently and return exactly one result per id."""

BATCH_SCHEMA = {
    "type": "object",
    "properties": {
        "results": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "soc_code": {"type": "string", "description": "O*NET-SOC code from the list, e.g. 15-2051.01"},
                    "confidence": {"type": "string", "enum": ["high", "medium", "low"]},
                    "reason": {"type": "string", "description": "One sentence on why this occupation fits"},
                },
                "required": ["id", "soc_code", "confidence", "reason"],
                "additionalProperties": False,
            },
        }
    },
    "required": ["results"],
    "additionalProperties": False,
}


def load_wage_cache():
    if os.path.exists(WAGE_CACHE):
        with open(WAGE_CACHE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_wage_cache(cache):
    with open(WAGE_CACHE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2)


def catalog_prompt(catalog):
    lines = [f"{o['code']} | {o['title']} | zone {o.get('zone') or '?'} | {o.get('description', '')}"
             for o in catalog]
    return INSTRUCTIONS + "\n".join(lines)


def locked(path):
    if not os.path.exists(path):
        return False
    try:
        with open(path, "a+b"):
            return False
    except PermissionError:
        return True


def ask_claude(client, system_text, title, company, industry, location):
    """One Claude request. Returns (answer dict or None, note). Logs raw first."""
    job = (f"Title: {title}\nCompany: {company or '(unknown)'}\n"
           f"Industry: {industry or '(unknown)'}\nLocation: {location or '(unknown)'}")
    response = client.beta.messages.create(
        model=MODEL,
        max_tokens=16000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",
        output_config={"effort": "medium",
                       "format": {"type": "json_schema", "schema": ANSWER_SCHEMA}},
        system=[{"type": "text", "text": system_text,
                 "cache_control": {"type": "ephemeral", "ttl": "1h"}}],
        messages=[{"role": "user", "content": f"Graduate's job:\n{job}"}],
    )

    # Raw log BEFORE parsing (CLAUDE.md) -- re-parse from here if needed.
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    slug = re.sub(r"[^a-z0-9]+", "_", f"{title}_{company}".lower()).strip("_")[:60]
    (RAW_DIR / f"{stamp}_{slug}.json").write_text(
        json.dumps({"request": {"model": MODEL, "job": job}, "response": response.to_dict()},
                   indent=2, ensure_ascii=False, default=str), encoding="utf-8")

    if response.stop_reason == "refusal":
        return None, "Claude declined to classify this row"
    if response.stop_reason == "max_tokens":
        return None, "Claude's answer was cut off (max_tokens)"
    text = next((b.text for b in response.content if b.type == "text"), "")
    try:
        return json.loads(text), ""
    except json.JSONDecodeError:
        return None, "Claude's answer wasn't valid JSON"


def azure_client():
    """Azure OpenAI through its v1 API (no api-version needed)."""
    from openai import OpenAI
    missing = [v for v in ("AZURE_OPENAI_ENDPOINT", "AZURE_OPENAI_API_KEY", "AZURE_OPENAI_DEPLOYMENT")
               if not os.environ.get(v)]
    if missing:
        sys.exit(f"ERROR: {', '.join(missing)} not set. Add to .env.")
    endpoint = os.environ["AZURE_OPENAI_ENDPOINT"].rstrip("/") + "/openai/v1/"
    # max_retries: the SDK waits and retries 429s (per-minute token quota) on its own.
    return OpenAI(base_url=endpoint, api_key=os.environ["AZURE_OPENAI_API_KEY"], max_retries=6,
                  timeout=600), os.environ["AZURE_OPENAI_DEPLOYMENT"]


def ask_azure_batch(client, deployment, system_text, items):
    """One Azure request for several jobs. items = [(id, title, company, industry, location)].
    Returns ({id: answer dict}, note, usage dict). Logs the raw response first."""
    jobs = "\n\n".join(f"id {i}\nTitle: {t}\nCompany: {c or '(unknown)'}\n"
                       f"Industry: {ind or '(unknown)'}\nLocation: {loc or '(unknown)'}"
                       for i, t, c, ind, loc in items)
    response = client.responses.create(
        model=deployment,
        instructions=system_text + AZURE_BATCH_NOTE,
        input=f"Graduates' jobs:\n\n{jobs}",
        text={"format": {"type": "json_schema", "name": "soc_matches", "schema": BATCH_SCHEMA, "strict": True}},
        max_output_tokens=32000,
        prompt_cache_key="onet-occupation-catalog",
    )

    # Raw log BEFORE parsing (CLAUDE.md) -- re-parse from here if needed.
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S")
    (RAW_DIR / f"{stamp}_azure_batch_{items[0][0]}-{items[-1][0]}.json").write_text(
        json.dumps({"request": {"provider": "azure", "deployment": deployment, "jobs": jobs},
                    "response": response.model_dump()}, indent=2, ensure_ascii=False, default=str),
        encoding="utf-8")

    u = response.usage
    usage = {"input": u.input_tokens if u else 0,
             "cached": (u.input_tokens_details.cached_tokens or 0) if u and u.input_tokens_details else 0,
             "output": u.output_tokens if u else 0}
    if response.status != "completed":
        reason = getattr(response.incomplete_details, "reason", None) or response.status
        return {}, f"Azure answer incomplete ({reason})", usage
    try:
        results = json.loads(response.output_text)["results"]
    except (json.JSONDecodeError, KeyError, TypeError):
        return {}, "Azure answer wasn't valid JSON (possibly a refusal)", usage
    return {r["id"]: r for r in results if isinstance(r, dict) and "id" in r}, "", usage


def run_azure(to_ask, system_text, batch_size, max_requests, on_batch=None):
    """Ask Azure about [(title, company, industry, location)] in batches.
    Returns ({index: (answer or None, problem)}, requests used, usage totals, label).
    Items past the request cap are absent from the result. on_batch(answers_for_batch, label)
    is called after every request, so picks can be saved as the run goes."""
    from openai import APIConnectionError, APIStatusError, AuthenticationError, RateLimitError
    client, deployment = azure_client()
    answers, used, totals = {}, 0, {"input": 0, "cached": 0, "output": 0}
    for start in range(0, len(to_ask), batch_size):
        if used >= max_requests:
            break
        chunk = [(i, *to_ask[i]) for i in range(start, min(start + batch_size, len(to_ask)))]
        used += 1
        try:
            got, problem, usage = ask_azure_batch(client, deployment, system_text, chunk)
        except AuthenticationError:
            sys.exit("ERROR: Azure rejected the key (check AZURE_OPENAI_API_KEY / AZURE_OPENAI_ENDPOINT in .env).")
        except RateLimitError:
            print("Azure rate limit persisted after retries -- stopping new matches this run.")
            break
        except (APIStatusError, APIConnectionError) as e:
            for i, *_ in chunk:
                answers[i] = (None, f"error: {type(e).__name__}: {str(e)[:150]}")
            print(f"  [Azure error] batch {start}-{chunk[-1][0]}: {type(e).__name__}")
            continue
        for k in totals:
            totals[k] += usage[k]
        print(f"  Azure request {used}: {len(chunk)} titles, {len(got)} answers "
              f"({usage['input']:,} in / {usage['cached']:,} cached / {usage['output']:,} out tokens)")
        batch = {}
        for i, *_ in chunk:
            batch[i] = (got[i], "") if i in got else (None, problem or "Azure gave no answer for this title")
        answers.update(batch)
        if on_batch:
            on_batch(batch, f"AI (Azure {deployment})")
    return answers, used, totals, f"AI (Azure {deployment})"


def compare_crosswalk(args, df_lookup):
    """Pilot: ask the provider about every title already decided in the crosswalk; save nothing."""
    entries = _read_rows(CROSSWALK)
    if not entries:
        sys.exit("ERROR: soc_crosswalk.xlsx has no decisions to compare against.")
    catalog = load_occupation_catalog(CATALOG_FILE)
    codes = {o["code"]: o["title"] for o in catalog}
    to_ask = []
    for e in entries:
        ind, loc = df_lookup.get((title_key(e["Title"]), company_key(e["Company"])),
                                 df_lookup.get((title_key(e["Title"]), None), ("", "")))
        to_ask.append((e["Title"], e["Company"], ind, loc))
    print(f"Comparing {len(to_ask)} crosswalk decisions against {args.provider} ...")
    if args.provider != "azure":
        sys.exit("ERROR: --compare-crosswalk is only built for --provider azure.")
    answers, used, totals, label = run_azure(to_ask, catalog_prompt(catalog), args.batch_size,
                                             max(args.max_calls, 1))
    out = []
    for i, e in enumerate(entries):
        answer, problem = answers.get(i, (None, "not asked (request limit)"))
        code = (answer or {}).get("soc_code", "").strip()
        valid = code in codes
        out.append({
            "Title": e["Title"], "Company": e["Company"] or None,
            "Industry sent": to_ask[i][2] or None, "Location sent": to_ask[i][3] or None,
            "Existing Source": "manual" if not e["Match Source"] else e["Match Source"],
            "Existing SOC": e["SOC Code"], "Existing SOC Title": e["SOC Title"],
            f"{label} SOC": code or None, f"{label} SOC Title": codes.get(code) if valid else None,
            "Confidence": (answer or {}).get("confidence"), "Reason": (answer or {}).get("reason"),
            "Same code": (code == e["SOC Code"]) if valid else None,
            "Same 6-digit SOC (BLS level)": (code[:7] == e["SOC Code"][:7]) if valid else None,
            "Problem": problem or (None if valid else f"code not in O*NET: {code!r}"),
        })
    res = pd.DataFrame(out)
    path = ROOT / f"onet_provider_comparison__{args.provider}.xlsx"
    res.to_excel(path, index=False)
    for src_label, grp in res.groupby("Existing Source"):
        print(f"  vs {src_label}: same code {int(grp['Same code'].fillna(False).sum())}/{len(grp)}, "
              f"same 6-digit SOC {int(grp['Same 6-digit SOC (BLS level)'].fillna(False).sum())}/{len(grp)}")
    print(f"Azure requests: {used}; tokens: {totals['input']:,} input ({totals['cached']:,} cached), "
          f"{totals['output']:,} output. Wrote {path}")


def fill_oews_wages(df, rows):
    """Rows with a code but no O*NET wage get the BLS OEWS national wage (see
    oews_client.py). Per ROW, because foreign Locations stay blank (user's
    choice 2026-11-17)."""
    need = []   # (df index, code, area order)
    for i, (_, _, _, loc) in enumerate(rows):
        idx = df.index[i]
        code = df.at[idx, "O*NET SOC Code"]
        if pd.isna(code) or not code or pd.notna(df.at[idx, "O*NET Salary (Median)"]):
            continue
        # NATIONAL only (user's choice 2026-11-17, after DC-metro wages ran ~1.8x ZipRecruiter):
        # same basis as O*NET's own national wages. Foreign locations (no area order) stay blank.
        order = oews_area_order(loc)
        need.append((idx, code, [("national", "N", "0000000")] if order else []))
    if not need:
        return
    cache = oews_client.load_cache()
    pairs = [(oews_client.soc6(code), a) for _, code, order in need for a in order]
    try:
        n = oews_client.fetch(pairs, cache)
        print(f"BLS OEWS: {len(need)} rows without an O*NET wage; {n} BLS request(s) this run.")
    except (oews_client.OewsError, requests.RequestException) as e:
        print(f"  [BLS OEWS error] {e} -- rows without an O*NET wage stay blank this run.")
    filled = 0
    for idx, code, order in need:
        flag = df.at[idx, "O*NET Flag"]
        flags = [flag] if pd.notna(flag) and flag else []
        if not order:
            flags.append("location outside US: no BLS OEWS wage")
        else:
            w, area = oews_client.wage_for(code, order, cache)
            if w:
                df.at[idx, "O*NET Salary (10th)"] = w.get("10th")
                df.at[idx, "O*NET Salary (Median)"] = w.get("median")
                df.at[idx, "O*NET Salary (90th)"] = w.get("90th")
                df.at[idx, "O*NET Wage Source"] = f"BLS OEWS {oews_client.area_name(area)}, May {w['year']}"
                filled += 1
            elif all(f"{oews_client.soc6(code)}|{oews_client.area_key(a)}" in cache for a in order):
                flags.append("no BLS OEWS wage either")
        df.at[idx, "O*NET Flag"] = "; ".join(flags) or None
    print(f"BLS OEWS wages filled: {filled} of {len(need)} rows.")


def main():
    sys.stdout.reconfigure(errors="replace")
    ap = argparse.ArgumentParser(description="Semantic (Claude) O*NET matching + O*NET salaries, one step.")
    ap.add_argument("input", help="Cohort workbook after Stage B2")
    ap.add_argument("--sheet", default=0)
    ap.add_argument("--title-col", default="Current Title")
    ap.add_argument("--company-col", default="Current Company")
    ap.add_argument("--industry-col", default="Employer Industry")
    ap.add_argument("--location-col", default="Location")
    ap.add_argument("--max-calls", type=int, default=None,
                    help="Max new requests this run. Claude: 1 title per request, default 20. "
                         "Azure: up to --batch-size titles per request, default no limit")
    ap.add_argument("--dry-run", action="store_true", help="Show what would be sent to the AI; no calls")
    ap.add_argument("--job-type-col", default="Job Type",
                    help="Rows whose Job Type is 'Volunteer' are skipped (not counted)")
    ap.add_argument("--out", help="Output file (default onet_ai_salary_results__<input>.xlsx next to the input)")
    ap.add_argument("--provider", choices=["claude", "azure"], default="claude",
                    help="Which AI matches new titles (default claude)")
    ap.add_argument("--batch-size", type=int, default=30, help="Azure: titles per request (default 30)")
    ap.add_argument("--compare-crosswalk", action="store_true",
                    help="Pilot: ask the provider about every crosswalk decision and write a comparison; saves nothing")
    args = ap.parse_args()
    if args.max_calls is None:   # Azure: no limit unless asked (user's choice 2026-11-17)
        args.max_calls = 20 if args.provider == "claude" else 10**9

    src = Path(args.input)
    out_path = Path(args.out) if args.out else src.with_name(f"onet_ai_salary_results__{src.stem}.xlsx")
    df = pd.read_excel(src, sheet_name=args.sheet)
    for col in (args.title_col, args.company_col):
        if col not in df.columns:
            sys.exit(f"ERROR: column {col!r} not in sheet. Columns: {list(df.columns)}")

    def cell(r, col):
        return normalize(r[col]) if col in df.columns else ""

    rows = [(cell(r, args.title_col), cell(r, args.company_col), cell(r, args.industry_col),
             cell(r, args.location_col)) for _, r in df.iterrows()]
    # Volunteers (Job Type column) aren't counted, like internships -- not matched, no wage.
    vol = [is_volunteer(r.get(args.job_type_col)) for _, r in df.iterrows()]
    if args.job_type_col not in df.columns:
        print(f"NOTE: no {args.job_type_col!r} column -- volunteer rows can't be skipped.")

    if args.compare_crosswalk:
        lookup = {}
        for t, c, ind, loc in rows:   # industry/location for each title (+company), first row wins
            lookup.setdefault((title_key(t), company_key(c)), (ind, loc))
            lookup.setdefault((title_key(t), None), (ind, loc))
        compare_crosswalk(args, lookup)
        return

    manual = load_crosswalk(CROSSWALK)
    ai_saved = load_ai_picks(CROSSWALK)

    # Decide where each unique title+company's code comes from.
    plan = {}
    for (t, c, ind, loc), v in zip(rows, vol):
        k = (title_key(t), company_key(c))
        if not t or v or k in plan:
            continue
        if is_internship(t):
            plan[k] = ("internship", None)
        elif title_key(t) in manual:
            plan[k] = ("manual crosswalk", manual[title_key(t)])
        elif k in ai_saved:
            plan[k] = ("AI (saved)", ai_saved[k])
        else:
            plan[k] = ("AI (new)", (t, c, ind, loc))
    to_ask = [v[1] for v in plan.values() if v[0] == "AI (new)"]
    counts = pd.Series([v[0] for v in plan.values()]).value_counts().to_dict()
    print(f"{len(df)} rows, {len(plan)} unique title+company: {counts}")

    if args.dry_run:
        for t, c, ind, loc in to_ask:
            print(f"  -> {args.provider}: {t!r} @ {c or '-'} | {ind or '-'} | {loc or '-'}")
        if args.provider == "azure":
            n_req = -(-len(to_ask) // args.batch_size)
            print(f"{len(to_ask)} title(s) would go to Azure in {n_req} request(s) of up to "
                  f"{args.batch_size}; --max-calls is {args.max_calls if args.max_calls < 10**9 else "no limit"}.")
        else:
            print(f"{len(to_ask)} title(s) would go to Claude; --max-calls is {args.max_calls if args.max_calls < 10**9 else "no limit"}.")
        return

    if to_ask and args.max_calls > 0:
        if args.provider == "claude" and not os.environ.get("ANTHROPIC_API_KEY"):
            sys.exit("ERROR: ANTHROPIC_API_KEY not set. Add it to .env.")
        if locked(CROSSWALK):
            sys.exit(f"ERROR: close {CROSSWALK_FILE} in Excel first -- AI picks are saved to it.")
    if locked(str(out_path)):
        sys.exit(f"ERROR: close {out_path.name} in Excel first.")

    catalog = load_occupation_catalog(CATALOG_FILE)
    codes = {o["code"]: o["title"] for o in catalog}
    system_text = catalog_prompt(catalog)
    client = anthropic.Anthropic() if to_ask and args.max_calls > 0 and args.provider == "claude" else None

    # Azure: ask all new titles up front, in batches; picks saved to the crosswalk in one write.
    azure_answers, azure_label = {}, None
    if args.provider == "azure" and to_ask and args.max_calls > 0:
        new_keys = [k for k, v in plan.items() if v[0] == "AI (new)"]
        saved = [0]

        def save_batch(batch, label):   # save after every request -- a stopped run loses nothing
            picks = []
            for i, (answer, _) in batch.items():
                code = (answer or {}).get("soc_code", "").strip()
                if answer and code in codes:
                    t, c, _, _ = to_ask[i]
                    picks.append((t, c, code, codes[code], answer["reason"], answer["confidence"]))
            if picks:
                save_ai_picks(picks, path=CROSSWALK, source=label)
                saved[0] += len(picks)

        by_index, used, totals, azure_label = run_azure(to_ask, system_text, args.batch_size,
                                                        args.max_calls, on_batch=save_batch)
        for i, k in enumerate(new_keys):
            if i in by_index:
                answer, problem = by_index[i]
                azure_answers[k] = (answer, problem, (answer or {}).get("soc_code", "").strip())
        print(f"Azure requests: {used}; {saved[0]} picks saved to {CROSSWALK_FILE}; tokens: "
              f"{totals['input']:,} input ({totals['cached']:,} cached), {totals['output']:,} output.")

    # Resolve every row's code.
    result, calls = {}, 0
    for k, (source, data) in plan.items():
        if source == "internship":
            result[k] = {"O*NET Match Source": "skipped: internship (not counted)"}
        elif source in ("manual crosswalk", "AI (saved)"):
            result[k] = {"O*NET SOC Code": data["SOC Code"], "O*NET SOC Title": data["SOC Title"],
                         "O*NET Match Source": source,
                         "O*NET AI Confidence": data.get("Confidence") or None,
                         "O*NET AI Reason": data.get("Rationale") if source == "AI (saved)" else None}
        elif args.provider == "azure":
            if k not in azure_answers:
                result[k] = {"O*NET Match Source": "not matched yet (call limit)"}
                continue
            answer, problem, code = azure_answers[k]
            if not answer or code not in codes:
                result[k] = {"O*NET Match Source": azure_label,
                             "O*NET Flag": problem or f"Azure returned a code not in O*NET: {code!r}"}
                continue
            result[k] = {"O*NET SOC Code": code, "O*NET SOC Title": codes[code],
                         "O*NET Match Source": azure_label, "O*NET AI Confidence": answer["confidence"],
                         "O*NET AI Reason": answer["reason"]}
        else:
            t, c, ind, loc = data
            if calls >= args.max_calls:
                result[k] = {"O*NET Match Source": "not matched yet (call limit)"}
                continue
            calls += 1
            try:
                answer, problem = ask_claude(client, system_text, t, c, ind, loc)
            except anthropic.AuthenticationError:
                sys.exit("ERROR: Anthropic rejected the API key (check ANTHROPIC_API_KEY in .env).")
            except anthropic.RateLimitError:
                result[k] = {"O*NET Match Source": "not matched yet (rate limited)"}
                print("Rate limited by the Claude API -- stopping new matches this run.")
                args.max_calls = calls
                continue
            except (anthropic.APIStatusError, anthropic.APIConnectionError) as e:
                result[k] = {"O*NET Match Source": f"error: {type(e).__name__}"}
                continue
            code = (answer or {}).get("soc_code", "").strip()
            if not answer or code not in codes:
                result[k] = {"O*NET Match Source": "AI (new)",
                             "O*NET Flag": problem or f"Claude returned a code not in O*NET: {code!r}"}
                continue
            save_ai_pick(t, c, code, codes[code], answer["reason"], answer["confidence"], path=CROSSWALK)
            result[k] = {"O*NET SOC Code": code, "O*NET SOC Title": codes[code],
                         "O*NET Match Source": "AI (new)", "O*NET AI Confidence": answer["confidence"],
                         "O*NET AI Reason": answer["reason"]}
            print(f"  AI: {t} @ {c or '-'} -> {code} {codes[code]} ({answer['confidence']})")

    # Wages (free O*NET API, cached).
    wages = load_wage_cache()
    for k, r in result.items():
        code = r.get("O*NET SOC Code")
        if not code:
            continue
        if code not in wages:
            try:
                wages[code] = get_wage_outlook(code)
            except OnetError as e:
                print(f"  [O*NET error] {code}: {e}")
                wages[code] = None
            save_wage_cache(wages)
        w = wages.get(code) or {}
        if not w.get("median"):   # e.g. Dancers: O*NET returns a salary block with only nulls (hourly-only)
            w = {}
        r.update({"O*NET Salary (10th)": w.get("10th"), "O*NET Salary (Median)": w.get("median"),
                  "O*NET Salary (90th)": w.get("90th"),
                  "O*NET Wage Source": "O*NET (national)" if w else None})
        flags = [r.get("O*NET Flag")] if r.get("O*NET Flag") else []
        if (r.get("O*NET AI Confidence") or "").lower() == "low":
            flags.append("low confidence AI match")
        if not code.endswith(".00"):
            flags.append("sub-occupation: wage likely from parent SOC")
        if not w:
            flags.append("no O*NET wage data for this code")
        r["O*NET Flag"] = "; ".join(flags) or None

    for col in OUT_COLUMNS:
        df[col] = None
    for i, (t, c, _, _) in enumerate(rows):
        if t and vol[i]:
            df.at[df.index[i], "O*NET Match Source"] = "skipped: volunteer (not counted)"
            continue
        for col, val in result.get((title_key(t), company_key(c)), {}).items():
            df.at[df.index[i], col] = val
    fill_oews_wages(df, rows)
    try:
        df.to_excel(out_path, index=False)
    except PermissionError:
        sys.exit(f"ERROR: can't write {out_path} -- close it in Excel and re-run "
                 "(AI picks already made are saved in the crosswalk, so they won't be asked again).")
    if args.provider == "claude":
        print(f"\nClaude requests this run: {calls}. Wrote {out_path}")
    else:
        print(f"\nWrote {out_path}")


if __name__ == "__main__":
    main()

"""
title_cleanup.py
----------------
Claude rewrites messy graduate job titles into the closest STANDARD job title
a salary site would recognize, so a salary lookup that found nothing for the
raw title can be retried. Used by own_fill_salaries.py --clean-titles
(decided 2026-11-10) for its no-data rows only.

    "Lead Director | Technical Program Manager" -> "Technical Program Manager"
    "Pricing Analyst, Rates"                    -> "Pricing Analyst"
    "Translator Volunteer"                      -> not a salaried role

Titles are sent in batches (one request per BATCH_SIZE titles) with company
and industry for context. Every raw response is written to
title_cleanup_raw/ BEFORE parsing; answers are cached in
title_cleanup_cache.json keyed by title + company, so a title is only ever
sent once.

Requires ANTHROPIC_API_KEY in .env.
"""

import json
import os
import re
from datetime import datetime
from pathlib import Path

import anthropic

MODEL = "claude-opus-5-5"
BATCH_SIZE = 40
CACHE_FILE = "title_cleanup_cache.json"
RAW_DIR = Path("title_cleanup_raw")

INSTRUCTIONS = """You standardize job titles from university graduates' LinkedIn profiles so they can be \
looked up on a salary site (Glassdoor). For each item, return the single closest STANDARD job title \
that a salary site would have a page for.

Rules:
- Keep the person's actual role and seniority (Senior, Lead, Director, Junior, II...). Drop team names, \
product names, regions, program names, and text in parentheses that only describes the team.
- If two roles are combined ("Lead Director | Technical Program Manager"), pick the main paid role \
(usually the more specific job, not a generic rank).
- Expand abbreviations when clear ("It" -> "IT", "Sme" -> "Subject Matter Expert", "Dso" -> \
"Designated School Official"). Use company and industry for context.
- Military ranks/specialties: give the closest civilian-recognizable title (e.g. "Infantry Officer", \
"Power Generation Specialist").
- If the entry is not a salaried job -- volunteer, unpaid, self-employed/own business with no title, \
student, or not a job title at all (e.g. a region or topic) -- set salaried_job false, \
standard_title "", and say why in reason.
- If the title is already standard, return it unchanged.
- reason: one short sentence on what you changed and why."""

SCHEMA = {
    "type": "object",
    "properties": {
        "results": {
            "type": "array",
            "items": {
                "type": "object",
                "properties": {
                    "id": {"type": "integer"},
                    "standard_title": {"type": "string"},
                    "salaried_job": {"type": "boolean"},
                    "reason": {"type": "string"},
                },
                "required": ["id", "standard_title", "salaried_job", "reason"],
                "additionalProperties": False,
            },
        },
    },
    "required": ["results"],
    "additionalProperties": False,
}


def _key(title, company):
    norm = lambda s: " ".join(str(s or "").split()).lower()
    return f"{norm(title)}|{norm(company)}"


def load_cache():
    if os.path.exists(CACHE_FILE):
        with open(CACHE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_cache(cache):
    with open(CACHE_FILE, "w", encoding="utf-8") as f:
        json.dump(cache, f, indent=2, ensure_ascii=False)


def _ask(client, batch):
    """One request for a batch of (title, company, industry). Returns (results by id, note)."""
    lines = [f"{i}. Title: {t} | Company: {c or '(unknown)'} | Industry: {ind or '(unknown)'}"
             for i, (t, c, ind) in enumerate(batch)]
    response = client.beta.messages.create(
        model=MODEL,
        max_tokens=16000,
        betas=["server-side-fallback-2026-07-01"],
        fallbacks="default",
        output_config={"effort": "medium", "format": {"type": "json_schema", "schema": SCHEMA}},
        system=INSTRUCTIONS,
        messages=[{"role": "user", "content": "Standardize these titles (answer every id):\n"
                                              + "\n".join(lines)}],
    )

    # Raw log BEFORE parsing (CLAUDE.md) -- re-parse from here if needed.
    RAW_DIR.mkdir(exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%dT%H%M%S%f")
    slug = re.sub(r"[^a-z0-9]+", "_", batch[0][0].lower()).strip("_")[:40]
    (RAW_DIR / f"{stamp}_{slug}.json").write_text(
        json.dumps({"request": {"model": MODEL, "items": lines}, "response": response.to_dict()},
                   indent=2, ensure_ascii=False, default=str), encoding="utf-8")

    if response.stop_reason == "refusal":
        return {}, "Claude declined this batch"
    if response.stop_reason == "max_tokens":
        return {}, "Claude's answer was cut off (max_tokens)"
    text = next((b.text for b in response.content if b.type == "text"), "")
    try:
        results = json.loads(text)["results"]
    except (json.JSONDecodeError, KeyError, TypeError):
        return {}, "Claude's answer wasn't valid JSON"
    return {r["id"]: r for r in results if isinstance(r, dict) and "id" in r}, ""


def clean_titles(items, max_requests):
    """items: list of (title, company, industry). Returns ({key: answer}, requests used,
    notes). Cached items are free; uncached ones are sent BATCH_SIZE per request,
    up to max_requests requests. An answer is {standard_title, salaried_job, reason}."""
    cache = load_cache()
    todo, seen = [], set()
    for t, c, ind in items:
        k = _key(t, c)
        if k not in cache and k not in seen:
            seen.add(k)
            todo.append((t, c, ind))

    used, notes = 0, []
    client = anthropic.Anthropic() if todo and max_requests > 0 else None
    for start in range(0, len(todo), BATCH_SIZE):
        if used >= max_requests:
            notes.append(f"{len(todo) - start} titles not cleaned yet (Claude request limit)")
            break
        batch = todo[start:start + BATCH_SIZE]
        try:
            answers, note = _ask(client, batch)
        except anthropic.AuthenticationError:
            raise SystemExit("ERROR: ANTHROPIC_API_KEY rejected. Check it in .env.")
        except anthropic.RateLimitError:
            notes.append("Claude rate limit -- remaining titles not cleaned yet")
            break
        except (anthropic.APIStatusError, anthropic.APIConnectionError) as e:
            notes.append(f"Claude error on a batch: {e}")
            used += 1
            continue
        used += 1
        if note:
            notes.append(note)
        for i, (t, c, _) in enumerate(batch):
            a = answers.get(i)
            if a:
                cache[_key(t, c)] = {"title": t, "company": c,
                                     "standard_title": a["standard_title"].strip(),
                                     "salaried_job": a["salaried_job"], "reason": a["reason"],
                                     "model": MODEL, "on": datetime.now().date().isoformat()}
        save_cache(cache)

    return {_key(t, c): cache[_key(t, c)] for t, c, _ in items if _key(t, c) in cache}, used, notes


def lookup_key(title, company):
    return _key(title, company)

"""Multi-actor Apify job scraper:
- curious_coder/linkedin-jobs-scraper
- valig/indeed-jobs-scraper
- valig/glassdoor-jobs-scraper
"""

from __future__ import annotations

import argparse
import json
import os
import re
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from scoring import is_dream_company, score_job, title_matches

WORKSPACE = Path(__file__).resolve().parent.parent
DEFAULT_TRACKER = WORKSPACE / "Prashant_Job_Tracker.xlsx"
DEFAULT_CONFIG = Path(__file__).resolve().parent / "targets_config.json"

ACTORS = {
    "linkedin": "curious_coder~linkedin-jobs-scraper",
    "indeed": "valig~indeed-jobs-scraper",
    "glassdoor": "valig~glassdoor-jobs-scraper",
}


def load_apify_token() -> str:
    token = os.environ.get("APIFY_TOKEN", "").strip()
    if token:
        return token
    env_file = WORKSPACE / ".env"
    if env_file.exists():
        for line in env_file.read_text(encoding="utf-8", errors="ignore").splitlines():
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            if k.strip() == "APIFY_TOKEN":
                return v.strip().strip('"').strip("'")
    return ""


def read_tracker_inputs(tracker: Path) -> tuple[list[str], list[str], float, list[str]]:
    wb = load_workbook(tracker, data_only=True)
    pws = wb["Profile"]
    profile: dict[str, str] = {}
    for r in range(2, pws.max_row + 1):
        k = pws.cell(row=r, column=1).value
        v = pws.cell(row=r, column=2).value
        if k and str(k).strip():
            profile[str(k).strip()] = "" if v is None else str(v).strip()

    roles = [x.strip() for x in profile.get("Target roles (up to 3)", "").split(",") if x.strip()]
    locations = [x.strip() for x in profile.get("Locations", "").split(",") if x.strip()]
    try:
        yoe = float(profile.get("Years of experience", "0") or 0)
    except ValueError:
        yoe = 0.0

    dws = wb["Dream list"]
    dreams: list[str] = []
    for r in range(2, dws.max_row + 1):
        c = dws.cell(row=r, column=1).value
        if c and str(c).strip():
            dreams.append(str(c).strip())
    return roles, locations, yoe, dreams


def run_actor(actor_id: str, token: str, actor_input: dict[str, Any], timeout: int = 240) -> list[dict[str, Any]]:
    qs = urllib.parse.urlencode({"token": token, "clean": "true"})
    url = f"https://api.apify.com/v2/acts/{actor_id}/run-sync-get-dataset-items?{qs}"
    body = json.dumps(actor_input).encode("utf-8")
    req = urllib.request.Request(
        url,
        data=body,
        headers={"Content-Type": "application/json", "Accept": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        data = json.loads(resp.read().decode("utf-8", errors="replace"))
        return data if isinstance(data, list) else []


def score_item(title: str, desc: str, company: str, dream_set: set[str], cfg: dict[str, Any], yoe: float = 0.0) -> tuple[float, str, str]:
    return score_job(title, desc, company, cfg, dream_set, candidate_yoe=yoe)


def normalize_item(source_label: str, item: dict[str, Any]) -> dict[str, str]:
    title = str(
        item.get("title")
        or item.get("jobTitle")
        or item.get("positionName")
        or item.get("job_title")
        or ""
    ).strip()
    company = str(
        item.get("companyName")
        or item.get("company")
        or item.get("employerName")
        or (item.get("employer") or {}).get("name")
        or ""
    ).strip()
    raw_loc = (
        item.get("location")
        or item.get("formattedLocation")
        or item.get("locationName")
        or ""
    )
    if isinstance(raw_loc, dict):
        loc_parts = [
            raw_loc.get("city"),
            raw_loc.get("admin1Code") or raw_loc.get("state"),
            raw_loc.get("countryName") or raw_loc.get("countryCode"),
        ]
        location = ", ".join(str(p).strip() for p in loc_parts if p and str(p).strip())
    else:
        location = str(raw_loc).strip()
    raw_link = str(
        item.get("jobUrl")
        or item.get("link")
        or item.get("url")
        or item.get("applyUrl")
        or item.get("jobLink")
        or ""
    ).strip()
    posted = str(
        item.get("postedAt")
        or item.get("publishedAt")
        or item.get("datePosted")
        or item.get("age")
        or item.get("postedAgo")
        or ""
    ).strip()
    desc = str(
        item.get("descriptionText")
        or item.get("description")
        or item.get("jobDescription")
        or item.get("snippet")
        or ""
    ).strip()[:45000]
    return {
        "source": f"Apify ({source_label})",
        "title": title,
        "company": company or "Unknown",
        "location": location,
        "link": raw_link,
        "posted_at": posted,
        "description": desc,
    }


def scrape_linkedin(token: str, roles: list[str], days: int, limit_per_source: int) -> list[dict[str, str]]:
    tpr = f"r{max(1, days) * 86400}"
    urls = []
    for role in roles:
        q = urllib.parse.urlencode({"keywords": role, "location": "India", "f_TPR": tpr, "sortBy": "DD"})
        urls.append(f"https://www.linkedin.com/jobs/search/?{q}")
    payload = {"urls": urls, "limitPerSource": limit_per_source}
    items = run_actor(ACTORS["linkedin"], token, payload)
    return [normalize_item("LinkedIn", it) for it in items]


def scrape_indeed(token: str, roles: list[str], days: int, yoe: float, pages: int) -> list[dict[str, str]]:
    posted_ago = "1d" if days <= 1 else ("3d" if days <= 3 else "7d")
    out: list[dict[str, str]] = []
    for role in roles:
        payload: dict[str, Any] = {
            "query": role,
            "country": "in",
            "location": "India",
            "pages": pages,
            "sort_by": "newest",
            "posted_ago": posted_ago,
            "searchMode": "detailed",
        }
        if yoe < 3:
            payload["level"] = "entry_level"
        items = run_actor(ACTORS["indeed"], token, payload)
        out.extend(normalize_item("Indeed", it) for it in items)
    return out


def scrape_glassdoor(token: str, roles: list[str], days: int, limit: int) -> list[dict[str, str]]:
    out: list[dict[str, str]] = []
    for role in roles:
        payload = {
            "keywords": role,
            "location": "India",
            "daysOld": max(1, days),
            "sortBy": "date_desc",
            "limit": limit,
        }
        items = run_actor(ACTORS["glassdoor"], token, payload)
        out.extend(normalize_item("Glassdoor", it) for it in items)
    return out


def main() -> None:
    parser = argparse.ArgumentParser(description="Run Apify LinkedIn, Indeed, and Glassdoor job scrapers")
    parser.add_argument("--tracker", type=Path, default=DEFAULT_TRACKER)
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument("--actors", nargs="+", choices=["linkedin", "indeed", "glassdoor"], default=["linkedin", "indeed", "glassdoor"])
    parser.add_argument("--days", type=int, default=3, help="Lookback window in days (default: 3, sorted newest-first)")
    parser.add_argument("--limit", type=int, default=15, help="Max items per role/source")
    parser.add_argument("--output", type=Path, default=None)
    args = parser.parse_args()

    token = load_apify_token()
    if not token:
        print(
            json.dumps(
                {
                    "status": "skipped",
                    "reason": "APIFY_TOKEN not set. Paste your token into .env (APIFY_TOKEN=...) or Windows environment variables.",
                    "matches_found": 0,
                },
                indent=2,
            )
        )
        return

    roles, _, yoe, dreams = read_tracker_inputs(args.tracker)
    if not roles:
        raise SystemExit("Target roles missing in Profile tab.")

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    dream_low = [d.lower() for d in dreams]

    tasks = []
    if "linkedin" in args.actors:
        tasks.append(("linkedin", scrape_linkedin, (token, roles, args.days, args.limit)))
    if "indeed" in args.actors:
        tasks.append(("indeed", scrape_indeed, (token, roles, args.days, yoe, 1)))
    if "glassdoor" in args.actors:
        tasks.append(("glassdoor", scrape_glassdoor, (token, roles, args.days, args.limit)))

    normalized_items: list[dict[str, str]] = []
    errors: list[str] = []

    with ThreadPoolExecutor(max_workers=3) as pool:
        fmap = {pool.submit(fn, *fargs): name for name, fn, fargs in tasks}
        for fut in as_completed(fmap):
            name = fmap[fut]
            try:
                normalized_items.extend(fut.result())
            except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as exc:
                errors.append(f"{name} ({ACTORS[name]}): {exc}")

    seen: set[str] = set()
    jobs: list[dict[str, Any]] = []

    dream_set = {d.lower() for d in dreams}
    for item in normalized_items:
        title = item["title"]
        link = item["link"]
        if not title or not link:
            continue
        if not title_matches(title, cfg, yoe=yoe):
            continue
        norm = link.split("?", 1)[0].rstrip("/").lower() if "indeed.com" not in link.lower() else link.rstrip("/").lower()
        if norm in seen:
            continue
        seen.add(norm)

        company = item["company"]
        is_dream = is_dream_company(company, dream_set)
        score, why, gaps = score_item(title, item["description"], company, dream_set, cfg, yoe=yoe)
        tag = "Dream company" if is_dream else "Relevant match"

        jobs.append(
            {
                "company": company,
                "role": title,
                "location": item["location"],
                "posted_at": item["posted_at"],
                "link": link,
                "source": item["source"],
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{tag} | {item['location']} | Posted {item['posted_at'] or 'recent'}",
                "job_description": item["description"],
                "_is_dream": is_dream,
            }
        )

    jobs.sort(key=lambda x: (x["posted_at"] or "0000-00-00", x["_is_dream"], x["score"]), reverse=True)
    for j in jobs:
        j.pop("_is_dream", None)

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(jobs, indent=2, ensure_ascii=False), encoding="utf-8")

    summary = {
        "status": "ok",
        "scraped_at": datetime.now(timezone.utc).isoformat(),
        "actors_run": [ACTORS[a] for a in args.actors],
        "matches_found": len(jobs),
        "errors_count": len(errors),
        "errors": errors,
        "top_preview": [
            {
                "company": j["company"],
                "role": j["role"],
                "location": j["location"],
                "posted_at": j["posted_at"],
                "source": j["source"],
                "score": j["score"],
                "link": j["link"],
            }
            for j in jobs[:12]
        ],
    }
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()

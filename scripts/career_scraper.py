"""Zero-credit direct ATS scraper (Greenhouse, Lever, Ashby) with ATS keyword scoring."""

from __future__ import annotations

import argparse
import html
import json
import re
import urllib.error
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from scoring import load_dream_companies, score_job, title_matches

WORKSPACE = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = Path(__file__).resolve().parent / "targets_config.json"
USER_AGENT = "Mozilla/5.0 (compatible; PrashantJobRadar/1.0)"


def parse_age_hours(ts: Any) -> tuple[str, float | None]:
    if ts is None or ts == "":
        return "", None
    now = datetime.now(timezone.utc)
    dt: datetime | None = None
    if isinstance(ts, (int, float)):
        val = float(ts)
        if val > 1e12:
            val /= 1000.0
        dt = datetime.fromtimestamp(val, tz=timezone.utc)
    elif isinstance(ts, str):
        cleaned = ts.strip().replace("Z", "+00:00")
        try:
            dt = datetime.fromisoformat(cleaned)
            if dt.tzinfo is None:
                dt = dt.replace(tzinfo=timezone.utc)
        except ValueError:
            return ts.strip(), None
    if dt is None:
        return "", None
    age = max(0.0, (now - dt).total_seconds() / 3600.0)
    return dt.isoformat(), round(age, 2)


def is_fresh(age_hours: float | None, max_age_hours: float | None) -> bool:
    if max_age_hours is None:
        return True
    if age_hours is None:
        return False
    return age_hours <= max_age_hours


def strip_html(raw: str | None) -> str:
    if not raw:
        return ""
    text = html.unescape(raw)
    text = re.sub(r"<[^>]+>", " ", text)
    text = re.sub(r"\s+", " ", text).strip()
    return text


def fetch_json(url: str, timeout: int = 12, post_body: dict[str, Any] | None = None) -> Any:
    headers = {"User-Agent": USER_AGENT, "Accept": "application/json"}
    data_bytes = None
    if post_body is not None:
        headers["Content-Type"] = "application/json"
        data_bytes = json.dumps(post_body).encode("utf-8")
    req = urllib.request.Request(url, data=data_bytes, headers=headers, method="POST" if data_bytes else "GET")
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        return json.loads(resp.read().decode("utf-8", errors="replace"))


def matches_filters(title: str, location: str, cfg: dict[str, Any]) -> bool:
    if not title_matches(title, cfg, yoe=0.0):
        return False
    loc = location.lower()
    if loc and not any(place in loc for place in cfg["location_keywords"]):
        return False
    return True


def score_posting(title: str, desc: str, category: str, cfg: dict[str, Any], company: str = "", dreams: set[str] | None = None) -> tuple[float, str, str]:
    return score_job(title, desc, company, cfg, dreams or set(), category=category, candidate_yoe=0.0)


def scrape_greenhouse(entry: dict[str, str], cfg: dict[str, Any], max_age_hours: float | None) -> list[dict[str, Any]]:
    url = f"https://boards-api.greenhouse.io/v1/boards/{entry['slug']}/jobs?content=true"
    data = fetch_json(url)
    results: list[dict[str, Any]] = []
    for job in data.get("jobs", []):
        title = str(job.get("title") or "").strip()
        location = str((job.get("location") or {}).get("name") or "").strip()
        if not matches_filters(title, location, cfg):
            continue
        posted_iso, age_h = parse_age_hours(job.get("first_published") or job.get("updated_at"))
        if not is_fresh(age_h, max_age_hours):
            continue
        desc = strip_html(job.get("content"))
        score, why, gaps = score_posting(title, desc, entry["category"], cfg)
        age_label = f"{age_h:.1f}h ago" if age_h is not None else "unknown age"
        results.append(
            {
                "company": entry["company"],
                "role": title,
                "location": location,
                "posted_at": posted_iso,
                "age_hours": age_h,
                "link": str(job.get("absolute_url") or "").strip(),
                "source": "Direct ATS (Greenhouse)",
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{entry['category']} | {location} | Posted {age_label} | Confirmed Open",
                "job_description": desc[:45000],
            }
        )
    return results


def scrape_lever(entry: dict[str, str], cfg: dict[str, Any], max_age_hours: float | None) -> list[dict[str, Any]]:
    url = f"https://api.lever.co/v0/postings/{entry['slug']}?mode=json"
    data = fetch_json(url)
    results: list[dict[str, Any]] = []
    for job in data if isinstance(data, list) else []:
        title = str(job.get("text") or "").strip()
        cats = job.get("categories") or {}
        location = str(cats.get("location") or "").strip()
        if not matches_filters(title, location, cfg):
            continue
        posted_iso, age_h = parse_age_hours(job.get("createdAt"))
        if not is_fresh(age_h, max_age_hours):
            continue
        desc = strip_html(job.get("descriptionPlain") or job.get("description"))
        score, why, gaps = score_posting(title, desc, entry["category"], cfg)
        age_label = f"{age_h:.1f}h ago" if age_h is not None else "unknown age"
        results.append(
            {
                "company": entry["company"],
                "role": title,
                "location": location,
                "posted_at": posted_iso,
                "age_hours": age_h,
                "link": str(job.get("hostedUrl") or "").strip(),
                "source": "Direct ATS (Lever)",
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{entry['category']} | {location} | Posted {age_label} | Confirmed Open",
                "job_description": desc[:45000],
            }
        )
    return results


def scrape_ashby(entry: dict[str, str], cfg: dict[str, Any], max_age_hours: float | None) -> list[dict[str, Any]]:
    url = f"https://api.ashbyhq.com/posting-api/job-board/{entry['slug']}"
    data = fetch_json(url)
    results: list[dict[str, Any]] = []
    for job in data.get("jobs", []):
        title = str(job.get("title") or "").strip()
        location = str(job.get("location") or "").strip()
        if not matches_filters(title, location, cfg):
            continue
        posted_iso, age_h = parse_age_hours(job.get("publishedAt"))
        if not is_fresh(age_h, max_age_hours):
            continue
        desc = strip_html(job.get("descriptionPlain") or job.get("descriptionHtml"))
        score, why, gaps = score_posting(title, desc, entry["category"], cfg)
        age_label = f"{age_h:.1f}h ago" if age_h is not None else "unknown age"
        results.append(
            {
                "company": entry["company"],
                "role": title,
                "location": location,
                "posted_at": posted_iso,
                "age_hours": age_h,
                "link": str(job.get("jobUrl") or "").strip(),
                "source": "Direct ATS (Ashby)",
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{entry['category']} | {location} | Posted {age_label} | Confirmed Open",
                "job_description": desc[:45000],
            }
        )
    return results


def scrape_smartrecruiters(entry: dict[str, str], cfg: dict[str, Any], max_age_hours: float | None) -> list[dict[str, Any]]:
    url = f"https://api.smartrecruiters.com/v1/companies/{entry['slug']}/postings?limit=50&country=in"
    data = fetch_json(url)
    results: list[dict[str, Any]] = []
    for job in data.get("content", []):
        title = str(job.get("name") or "").strip()
        loc_obj = job.get("location") or {}
        location = ", ".join(x for x in (loc_obj.get("city"), loc_obj.get("region"), loc_obj.get("country")) if x)
        if not matches_filters(title, location, cfg):
            continue
        posted_iso, age_h = parse_age_hours(job.get("releasedDate"))
        if not is_fresh(age_h, max_age_hours):
            continue
        job_id = str(job.get("id") or "")
        link = f"https://jobs.smartrecruiters.com/{entry['slug']}/{job_id}" if job_id else ""
        desc = f"{title} at {entry['company']} ({location})"
        score, why, gaps = score_posting(title, desc, entry["category"], cfg)
        age_label = f"{age_h:.1f}h ago" if age_h is not None else "recent"
        results.append(
            {
                "company": entry["company"],
                "role": title,
                "location": location,
                "posted_at": posted_iso,
                "age_hours": age_h,
                "link": link,
                "source": "Direct ATS (SmartRecruiters)",
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{entry['category']} | {location} | Posted {age_label} | Confirmed Open",
                "job_description": desc,
            }
        )
    return results


def parse_workday_posted(text: str) -> float | None:
    t = text.lower()
    if "today" in t:
        return 6.0
    if "yesterday" in t:
        return 24.0
    m = re.search(r"(\d+)\+?\s*day", t)
    if m:
        return float(m.group(1)) * 24.0
    return None


def scrape_workday(entry: dict[str, str], cfg: dict[str, Any], max_age_hours: float | None) -> list[dict[str, Any]]:
    payload = {
        "appliedFacets": {},
        "limit": 20,
        "offset": 0,
        "searchText": entry.get("search_text", "Data Analyst"),
    }
    data = fetch_json(entry["url"], post_body=payload)
    results: list[dict[str, Any]] = []
    for job in data.get("jobPostings", []):
        title = str(job.get("title") or "").strip()
        location = str(job.get("locationsText") or "").strip()
        if not matches_filters(title, location, cfg):
            continue
        posted_on = str(job.get("postedOn") or "").strip()
        age_h = parse_workday_posted(posted_on)
        if not is_fresh(age_h, max_age_hours):
            continue
        ext_path = str(job.get("externalPath") or "").strip()
        link = f"{entry['site_base'].rstrip('/')}{ext_path}" if ext_path else entry["site_base"]
        desc = f"{title} at {entry['company']} ({location}) — {posted_on}"
        score, why, gaps = score_posting(title, desc, entry["category"], cfg)
        results.append(
            {
                "company": entry["company"],
                "role": title,
                "location": location,
                "posted_at": posted_on,
                "age_hours": age_h,
                "link": link,
                "source": "Direct ATS (Workday)",
                "score": score,
                "why_it_fits": why,
                "gaps": gaps,
                "status": "New",
                "notes": f"{entry['category']} | {location} | {posted_on or 'Open'} | Confirmed Open",
                "job_description": desc,
            }
        )
    return results


def run_scrape(cfg: dict[str, Any], max_age_hours: float | None) -> dict[str, Any]:
    tasks: list[tuple[Any, dict[str, str]]] = []
    for entry in cfg.get("greenhouse_boards", []):
        tasks.append((scrape_greenhouse, entry))
    for entry in cfg.get("lever_boards", []):
        tasks.append((scrape_lever, entry))
    for entry in cfg.get("ashby_boards", []):
        tasks.append((scrape_ashby, entry))
    for entry in cfg.get("smartrecruiters_boards", []):
        tasks.append((scrape_smartrecruiters, entry))
    for entry in cfg.get("workday_boards", []):
        tasks.append((scrape_workday, entry))

    all_jobs: list[dict[str, Any]] = []
    errors: list[str] = []

    with ThreadPoolExecutor(max_workers=8) as pool:
        future_map = {pool.submit(fn, entry, cfg, max_age_hours): entry for fn, entry in tasks}
        for fut in as_completed(future_map):
            entry = future_map[fut]
            try:
                all_jobs.extend(fut.result())
            except (urllib.error.URLError, TimeoutError, ValueError, KeyError) as exc:
                ident = entry.get("slug") or entry.get("url") or "unknown"
                errors.append(f"{entry['company']} ({ident}): {exc}")

    all_jobs.sort(key=lambda x: (x["age_hours"] if x["age_hours"] is not None else 9999.0, -x["score"]))
    return {
        "scraped_at": datetime.now(timezone.utc).isoformat(),
        "max_age_hours": max_age_hours,
        "boards_checked": len(tasks),
        "matches_found": len(all_jobs),
        "errors_count": len(errors),
        "errors": errors,
        "jobs": all_jobs,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Direct ATS career page scraper")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument("--output", type=Path, default=None)
    parser.add_argument("--max-age-hours", type=float, default=None, help="Optional cutoff in hours (default: no cutoff; always sorted newest-first)")
    args = parser.parse_args()

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    result = run_scrape(cfg, args.max_age_hours)

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(result["jobs"], indent=2, ensure_ascii=False), encoding="utf-8")

    summary = {k: v for k, v in result.items() if k != "jobs"}
    summary["top_preview"] = [
        {"company": j["company"], "role": j["role"], "location": j["location"], "age_hours": j["age_hours"], "score": j["score"], "link": j["link"]}
        for j in result["jobs"][:10]
    ]
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()

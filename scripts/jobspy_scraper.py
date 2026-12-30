"""Multi-board India job scraper using python-jobspy (Naukri, LinkedIn, Indeed)."""

from __future__ import annotations

import argparse
import json
import math
import re
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from jobspy import scrape_jobs
from scoring import load_dream_companies, score_job, title_matches

WORKSPACE = Path(__file__).resolve().parent.parent
DEFAULT_CONFIG = Path(__file__).resolve().parent / "targets_config.json"


def safe_str(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, float) and math.isnan(val):
        return ""
    return str(val).strip()


def score_row(title: str, desc: str, company: str, dream_names: set[str], cfg: dict[str, Any]) -> tuple[float, str, str]:
    return score_job(title, desc, company, cfg, dream_names, candidate_yoe=0.0)


def date_sort_key(date_posted: str) -> str:
    return date_posted or "0000-00-00"


def run_jobspy(
    queries: list[str],
    locations: list[str],
    sites: list[str],
    hours_old: int,
    results_wanted: int,
    cfg: dict[str, Any],
    dream_names: set[str],
) -> dict[str, Any]:
    all_jobs: list[dict[str, Any]] = []
    seen_urls: set[str] = set()
    errors: list[str] = []

    for query in queries:
        for loc in locations:
            try:
                df = scrape_jobs(
                    site_name=sites,
                    search_term=query,
                    location=loc,
                    results_wanted=results_wanted,
                    hours_old=hours_old,
                    country_indeed="India",
                    linkedin_fetch_description=False,
                )
            except Exception as exc:
                errors.append(f"{query} @ {loc}: {exc}")
                continue

            if df is None or df.empty:
                continue

            for _, row in df.iterrows():
                title = safe_str(row.get("title"))
                company = safe_str(row.get("company"))
                link = safe_str(row.get("job_url_direct") or row.get("job_url"))
                if not title or not link:
                    continue
                t_low = title.lower()
                if any(bad in t_low for bad in cfg["title_exclude_keywords"]):
                    continue
                if not any(good in t_low for good in cfg["role_include_keywords"]):
                    continue
                norm = link.split("?", 1)[0].rstrip("/").lower()
                if norm in seen_urls:
                    continue
                seen_urls.add(norm)

                site = safe_str(row.get("site")).capitalize() or "JobSpy"
                job_loc = safe_str(row.get("location")) or loc
                date_posted = safe_str(row.get("date_posted"))
                desc = safe_str(row.get("description"))
                score, why, gaps = score_row(title, desc, company, dream_names, cfg)

                all_jobs.append(
                    {
                        "company": company or "Unknown",
                        "role": title,
                        "location": job_loc,
                        "posted_at": date_posted,
                        "link": link,
                        "source": f"JobSpy ({site})",
                        "score": score,
                        "why_it_fits": why,
                        "gaps": gaps,
                        "status": "New",
                        "notes": f"{site} | {job_loc} | Posted {date_posted or 'recent'}",
                        "job_description": desc[:45000],
                    }
                )

    # Sort newest postings first, then highest score
    all_jobs.sort(key=lambda x: (date_sort_key(x["posted_at"]), x["score"]), reverse=True)
    return {
        "scraped_at": datetime.now(timezone.utc).isoformat(),
        "sites": sites,
        "hours_old": hours_old,
        "matches_found": len(all_jobs),
        "errors_count": len(errors),
        "errors": errors,
        "jobs": all_jobs,
    }


def main() -> None:
    parser = argparse.ArgumentParser(description="Scrape Naukri, LinkedIn, and Indeed via python-jobspy")
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    parser.add_argument("--output", type=Path, default=None)
    parser.add_argument("--sites", nargs="+", default=["naukri", "indeed", "linkedin"])
    parser.add_argument("--queries", nargs="+", default=["Clinical Data Analyst", "Analytics Engineer", "Junior Data Engineer"])
    parser.add_argument("--locations", nargs="+", default=["India"])
    parser.add_argument("--hours-old", type=int, default=48)
    parser.add_argument("--results-wanted", type=int, default=15)
    args = parser.parse_args()

    cfg = json.loads(args.config.read_text(encoding="utf-8"))
    dream_names = load_dream_companies()
    result = run_jobspy(
        queries=args.queries,
        locations=args.locations,
        sites=args.sites,
        hours_old=args.hours_old,
        results_wanted=args.results_wanted,
        cfg=cfg,
        dream_names=dream_names,
    )

    if args.output:
        args.output.parent.mkdir(parents=True, exist_ok=True)
        args.output.write_text(json.dumps(result["jobs"], indent=2, ensure_ascii=False), encoding="utf-8")

    summary = {k: v for k, v in result.items() if k != "jobs"}
    summary["top_preview"] = [
        {
            "company": j["company"],
            "role": j["role"],
            "location": j["location"],
            "posted_at": j["posted_at"],
            "source": j["source"],
            "score": j["score"],
            "link": j["link"],
        }
        for j in result["jobs"][:12]
    ]
    print(json.dumps(summary, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()

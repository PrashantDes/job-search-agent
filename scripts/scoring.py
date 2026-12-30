"""Shared filtering, Dream-company matching, and YoE-aware ATS scoring."""

from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

WORKSPACE = Path(__file__).resolve().parent.parent
DEFAULT_TRACKER = WORKSPACE / "Prashant_Job_Tracker.xlsx"
DEFAULT_CONFIG = Path(__file__).resolve().parent / "targets_config.json"


def load_dream_companies(tracker: Path = DEFAULT_TRACKER) -> set[str]:
    if not tracker.exists():
        return set()
    wb = load_workbook(tracker, data_only=True)
    if "Dream list" not in wb.sheetnames:
        return set()
    ws = wb["Dream list"]
    dreams: set[str] = set()
    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=1).value
        if val and str(val).strip():
            dreams.add(str(val).strip().lower())
    return dreams


def is_dream_company(company: str, dream_names: set[str]) -> bool:
    c = (company or "").strip().lower()
    if not c or c == "unknown":
        return False
    return any(d in c or c in d for d in dream_names if d)


def title_matches(title: str, cfg: dict[str, Any], yoe: float = 0.0) -> bool:
    t = (title or "").strip().lower()
    if not t:
        return False
    if yoe < 3 and any(bad in t for bad in cfg["title_exclude_keywords"]):
        return False
    role_hints = set(cfg["role_include_keywords"]) | {
        "analytics",
        "business intelligence",
        "bi engineer",
        "data ",
        "redshift",
        "power bi",
    }
    return any(h in t for h in role_hints)


def detect_required_years(text: str) -> int | None:
    matches = re.findall(r"\b(\d{1,2})\s*(?:\+|to|-|–)?\s*(?:\d{1,2})?\s*(?:years|yrs)\b", text.lower())
    nums = [int(m) for m in matches if 0 <= int(m) <= 20]
    return min(nums) if nums else None


def score_job(
    title: str,
    desc: str,
    company: str,
    cfg: dict[str, Any],
    dream_names: set[str],
    category: str = "",
    candidate_yoe: float = 0.0,
) -> tuple[float, str, str]:
    blob = f"{title} {desc}".lower()
    matched = [kw for kw in cfg["skill_keywords"] if kw in blob]
    dream = is_dream_company(company, dream_names)

    score = 5.0
    if dream:
        score += 1.0
    score += min(3.0, len(matched) * 0.38)
    if any(k in blob for k in ("clinical", "healthcare", "pharma", "rwe", "biotech", "patient", "life sciences", "medical")):
        score += 0.8

    req_yrs = detect_required_years(blob)
    entry_signals = any(k in blob for k in ("0-2", "0 - 2", "0-1", "fresher", "intern", "junior", "associate", "entry level", "entry-level", "engineer i", "analyst 1"))
    gaps_list: list[str] = []

    if candidate_yoe < 2:
        if entry_signals and (req_yrs is None or req_yrs <= 2):
            score += 0.8
        elif req_yrs is not None and req_yrs >= 5:
            score -= 2.0
            gaps_list.append(f"Asks {req_yrs}+ yrs experience (stretch)")
        elif req_yrs is not None and req_yrs >= 3:
            score -= 1.0
            gaps_list.append(f"Asks {req_yrs}+ yrs experience")

    if "snowflake" in blob and "redshift" not in blob:
        gaps_list.append("Mentions Snowflake (transferable from Redshift)")
    if "looker" in blob and "power bi" not in blob:
        gaps_list.append("Mentions Looker (transferable from Power BI)")

    final_score = round(max(1.0, min(9.8, score)), 1)
    prefix_parts = []
    if dream:
        prefix_parts.append("Dream company")
    if category and "dream" not in category.lower():
        prefix_parts.append(category)
    prefix = (". ".join(prefix_parts) + ". ") if prefix_parts else ""
    why = f"{prefix}Matched skills: {', '.join(matched[:8]) or 'general analytics'}."
    gaps = "; ".join(gaps_list) if gaps_list else "Strong fresher/junior alignment; review JD specifics."
    return final_score, why, gaps

"""Automatically track actively recruiting companies daily and auto-discover new ATS boards."""

from __future__ import annotations

import argparse
import json
import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from job_tracker import DEFAULT_TRACKER, header_map, safe_save_workbook

DEFAULT_CONFIG = Path(__file__).resolve().parent / "targets_config.json"
RECRUITING_HEADERS = [
    "Company",
    "Active Roles",
    "Latest Role",
    "Source",
    "Last Seen Recruiting",
    "Top Link",
    "Dream List?",
]

ATS_PATTERNS = [
    ("greenhouse_boards", re.compile(r"(?:boards|job-boards)\.greenhouse\.io/([a-zA-Z0-9_-]+)/jobs", re.I)),
    ("lever_boards", re.compile(r"jobs\.lever\.co/([a-zA-Z0-9_-]+)/", re.I)),
    ("ashby_boards", re.compile(r"jobs\.ashbyhq\.com/([a-zA-Z0-9_-]+)/", re.I)),
    ("smartrecruiters_boards", re.compile(r"jobs\.smartrecruiters\.com/([a-zA-Z0-9_-]+)/", re.I)),
]


def discover_ats_boards(records: list[dict[str, str]], config_path: Path) -> list[dict[str, str]]:
    cfg = json.loads(config_path.read_text(encoding="utf-8"))
    added: list[dict[str, str]] = []
    for rec in records:
        url = rec.get("link", "")
        company = rec.get("company", "").strip()
        if not url or not company:
            continue
        for key, pat in ATS_PATTERNS:
            m = pat.search(url)
            if not m:
                continue
            slug = m.group(1)
            existing_slugs = {e.get("slug", "").lower() for e in cfg.get(key, [])}
            if slug.lower() not in existing_slugs:
                entry = {"company": company, "slug": slug, "category": "Auto-discovered Recruiting"}
                cfg.setdefault(key, []).append(entry)
                added.append({"board_type": key, **entry})
    if added:
        config_path.write_text(json.dumps(cfg, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return added


def ensure_recruiting_sheet(wb):
    if "Recruiting Companies" in wb.sheetnames:
        ws = wb["Recruiting Companies"]
        if ws.max_row > 1:
            ws.delete_rows(2, ws.max_row - 1)
        return ws
    ws = wb.create_sheet(title="Recruiting Companies")
    ws.freeze_panes = "A2"
    fill = PatternFill(start_color="FF1E3A8A", end_color="FF1E3A8A", fill_type="solid")
    font = Font(color="FFFFFFFF", bold=True)
    for col_idx, h in enumerate(RECRUITING_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=h)
        cell.fill = fill
        cell.font = font
    return ws


def sync_recruiting_companies(tracker: Path, config_path: Path) -> dict[str, Any]:
    wb = load_workbook(tracker)
    today = datetime.now().strftime("%Y-%m-%d")

    dream_ws = wb["Dream list"]
    dh = header_map(dream_ws)
    dream_names: set[str] = set()
    for r in range(2, dream_ws.max_row + 1):
        c = dream_ws.cell(row=r, column=dh.get("Company", 1)).value
        if c and str(c).strip():
            dream_names.add(str(c).strip().lower())

    records: list[dict[str, str]] = []
    for sheet_name in ("Jobs", "Internships"):
        if sheet_name not in wb.sheetnames:
            continue
        ws = wb[sheet_name]
        h = header_map(ws)
        for r in range(2, ws.max_row + 1):
            comp = str(ws.cell(row=r, column=h.get("Company", 3)).value or "").strip()
            role = str(ws.cell(row=r, column=h.get("Role", 4)).value or "").strip()
            link = str(ws.cell(row=r, column=h.get("Link", 5)).value or "").strip()
            date_f = str(ws.cell(row=r, column=h.get("Date found", 2)).value or today).strip()
            src = str(ws.cell(row=r, column=h.get("Source", 6)).value or "").strip()
            if comp and role:
                records.append(
                    {
                        "company": comp,
                        "role": role,
                        "link": link,
                        "date_found": date_f,
                        "source": src,
                    }
                )

    grouped: dict[str, list[dict[str, str]]] = defaultdict(list)
    for rec in records:
        grouped[rec["company"]].append(rec)

    # Update Last Radar check on Dream list companies
    radar_col = dh.get("Last Radar check", 6)
    dream_updated = 0
    for r in range(2, dream_ws.max_row + 1):
        c = str(dream_ws.cell(row=r, column=dh.get("Company", 1)).value or "").strip()
        if not c:
            continue
        active_cnt = sum(len(v) for k, v in grouped.items() if c.lower() in k.lower() or k.lower() in c.lower())
        status_str = f"{today} ({active_cnt} active)" if active_cnt else f"{today} (checked)"
        dream_ws.cell(row=r, column=radar_col, value=status_str)
        dream_updated += 1

    # Populate Recruiting Companies sheet sorted by Dream List first, then most active roles
    rec_ws = ensure_recruiting_sheet(wb)
    rows_out: list[tuple[bool, int, str, list[Any]]] = []
    for comp, items in grouped.items():
        items.sort(key=lambda x: x["date_found"], reverse=True)
        latest = items[0]
        is_dream = any(d in comp.lower() or comp.lower() in d for d in dream_names)
        rows_out.append(
            (
                is_dream,
                len(items),
                latest["date_found"],
                [
                    comp,
                    len(items),
                    latest["role"],
                    latest["source"],
                    latest["date_found"],
                    latest["link"],
                    "Yes" if is_dream else "No",
                ],
            )
        )

    rows_out.sort(key=lambda x: (x[0], x[1], x[2]), reverse=True)
    for idx, (_, _, _, vals) in enumerate(rows_out, start=2):
        for col_idx, val in enumerate(vals, start=1):
            rec_ws.cell(row=idx, column=col_idx, value=val)

    new_boards = discover_ats_boards(records, config_path)
    fallback = safe_save_workbook(wb, tracker)

    res: dict[str, Any] = {
        "status": "ok",
        "recruiting_companies_tracked": len(rows_out),
        "dream_list_checked": dream_updated,
        "new_ats_boards_discovered": new_boards,
    }
    if fallback:
        res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
    return res


def main() -> None:
    parser = argparse.ArgumentParser(description="Update Recruiting Companies tab and auto-discover ATS boards")
    parser.add_argument("--tracker", type=Path, default=DEFAULT_TRACKER)
    parser.add_argument("--config", type=Path, default=DEFAULT_CONFIG)
    args = parser.parse_args()
    print(json.dumps(sync_recruiting_companies(args.tracker, args.config), indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()

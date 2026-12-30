"""CLI utility for reading and updating Prashant_Job_Tracker.xlsx."""

from __future__ import annotations

import argparse
import json
import sys
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill

from urllib.parse import parse_qsl, urlencode, urlparse, urlunparse

DEFAULT_TRACKER = Path(__file__).resolve().parent.parent / "Prashant_Job_Tracker.xlsx"
APPLICATIONS_DIR = Path(__file__).resolve().parent.parent / "Applications"
MAX_JD_LEN = 45000
KEEP_QUERY_KEYS = {"jk", "jobid", "job_id", "gh_jid", "career_job_req_id", "company"}


def safe_save_workbook(wb, tracker: Path) -> str | None:
    """Save workbook; if locked by Excel, write to a pending copy instead of crashing."""
    try:
        wb.save(tracker)
        return None
    except PermissionError:
        APPLICATIONS_DIR.mkdir(parents=True, exist_ok=True)
        stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
        fallback = APPLICATIONS_DIR / f"Prashant_Job_Tracker_pending_{stamp}.xlsx"
        wb.save(fallback)
        return str(fallback)


def clean_url(url: str | None) -> str:
    if not url:
        return ""
    raw = str(url).strip()
    parsed = urlparse(raw)
    if not parsed.query:
        return raw
    kept = [(k, v) for k, v in parse_qsl(parsed.query) if k.lower() in KEEP_QUERY_KEYS]
    return urlunparse(parsed._replace(query=urlencode(kept)))


def normalize_url(url: str | None) -> str:
    cleaned = clean_url(url)
    return cleaned.rstrip("/").lower()


def header_map(ws) -> dict[str, int]:
    mapping: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        val = ws.cell(row=1, column=col).value
        if val is not None and str(val).strip():
            mapping[str(val).strip()] = col
    return mapping


def ensure_column(ws, col_name: str) -> int:
    hmap = header_map(ws)
    if col_name in hmap:
        return hmap[col_name]
    next_col = max(hmap.values(), default=0) + 1
    ws.cell(row=1, column=next_col, value=col_name)
    return next_col


def next_empty_row(ws, key_cols: list[int]) -> int:
    for r in range(2, ws.max_row + 2):
        if all(ws.cell(row=r, column=c).value in (None, "") for c in key_cols):
            return r
    return ws.max_row + 1


def cmd_read_profile(tracker: Path) -> dict[str, Any]:
    wb = load_workbook(tracker, data_only=True)

    profile_ws = wb["Profile"]
    profile: dict[str, Any] = {}
    for r in range(2, profile_ws.max_row + 1):
        field = profile_ws.cell(row=r, column=1).value
        val = profile_ws.cell(row=r, column=2).value
        if field and str(field).strip():
            profile[str(field).strip()] = "" if val is None else str(val).strip()

    dream_ws = wb["Dream list"]
    dream_headers = header_map(dream_ws)
    dream_companies: list[dict[str, Any]] = []
    for r in range(2, dream_ws.max_row + 1):
        comp = dream_ws.cell(row=r, column=dream_headers.get("Company", 1)).value
        if comp and str(comp).strip():
            dream_companies.append(
                {
                    "company": str(comp).strip(),
                    "why": str(dream_ws.cell(row=r, column=dream_headers.get("Why I want it", 2)).value or "").strip(),
                    "team": str(dream_ws.cell(row=r, column=dream_headers.get("Team I'd join", 3)).value or "").strip(),
                    "priority": dream_ws.cell(row=r, column=dream_headers.get("Priority", 4)).value,
                }
            )

    jobs_ws = wb["Jobs"]
    jobs_headers = header_map(jobs_ws)
    existing_links: list[str] = []
    max_id = 0
    id_col = jobs_headers.get("ID", 1)
    link_col = jobs_headers.get("Link", 5)
    for r in range(2, jobs_ws.max_row + 1):
        jid = jobs_ws.cell(row=r, column=id_col).value
        link = jobs_ws.cell(row=r, column=link_col).value
        if jid is not None and str(jid).strip().isdigit():
            max_id = max(max_id, int(str(jid).strip()))
        if link:
            existing_links.append(normalize_url(str(link)))

    roles = [x.strip() for x in profile.get("Target roles (up to 3)", "").split(",") if x.strip()]
    locations = [x.strip() for x in profile.get("Locations", "").split(",") if x.strip()]
    skills = [x.strip() for x in profile.get("Top skills (up to 8)", "").split(",") if x.strip()]

    return {
        "tracker_path": str(tracker),
        "profile": profile,
        "target_roles": roles,
        "locations": locations,
        "skills": skills,
        "dream_companies": dream_companies,
        "existing_job_count": len(existing_links),
        "existing_links": existing_links,
        "next_job_id": max_id + 1,
    }


def cmd_add_jobs(tracker: Path, input_path: Path) -> dict[str, Any]:
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    jobs = payload if isinstance(payload, list) else payload.get("jobs", [])

    wb = load_workbook(tracker)
    ws = wb["Jobs"]
    ensure_column(ws, "Job description")
    hmap = header_map(ws)

    id_col = hmap["ID"]
    link_col = hmap["Link"]
    existing_links: set[str] = set()
    max_id = 0
    for r in range(2, ws.max_row + 1):
        jid = ws.cell(row=r, column=id_col).value
        link = ws.cell(row=r, column=link_col).value
        if jid is not None and str(jid).strip().isdigit():
            max_id = max(max_id, int(str(jid).strip()))
        if link:
            existing_links.add(normalize_url(str(link)))

    today = datetime.now().strftime("%Y-%m-%d")
    added: list[dict[str, Any]] = []
    skipped = 0

    for item in jobs:
        raw_link = str(item.get("link") or item.get("url") or "").strip()
        cleaned_link = clean_url(raw_link)
        norm = normalize_url(cleaned_link)
        if not norm or norm in existing_links:
            skipped += 1
            continue

        max_id += 1
        row_idx = next_empty_row(ws, [id_col, hmap["Company"], link_col])
        jd = str(item.get("job_description") or item.get("description") or "").strip()
        if len(jd) > MAX_JD_LEN:
            jd = jd[:MAX_JD_LEN]

        row_values = {
            "ID": max_id,
            "Date found": item.get("date_found") or today,
            "Company": str(item.get("company") or "").strip(),
            "Role": str(item.get("role") or item.get("title") or "").strip(),
            "Link": cleaned_link,
            "Source": str(item.get("source") or "Job Radar").strip(),
            "Score": item.get("score", ""),
            "Why it fits": str(item.get("why_it_fits") or "").strip(),
            "Gaps": str(item.get("gaps") or "").strip(),
            "Status": str(item.get("status") or "New").strip(),
            "Notes": str(item.get("notes") or "").strip(),
            "Job description": jd,
        }
        for col_name, value in row_values.items():
            if col_name in hmap and value != "":
                ws.cell(row=row_idx, column=hmap[col_name], value=value)

        existing_links.add(norm)
        added.append(
            {
                "id": max_id,
                "row": row_idx,
                "company": row_values["Company"],
                "role": row_values["Role"],
                "score": row_values["Score"],
                "link": cleaned_link,
            }
        )

    fallback = safe_save_workbook(wb, tracker)
    res: dict[str, Any] = {"added_count": len(added), "skipped_duplicates": skipped, "added": added}
    if fallback:
        res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
    return res


def cmd_add_people(tracker: Path, input_path: Path) -> dict[str, Any]:
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    people = payload if isinstance(payload, list) else payload.get("people", [])

    wb = load_workbook(tracker)
    ws = wb["People"]
    hmap = header_map(ws)

    existing_keys: set[str] = set()
    for r in range(2, ws.max_row + 1):
        li = normalize_url(ws.cell(row=r, column=hmap.get("LinkedIn URL", 5)).value)
        comp = str(ws.cell(row=r, column=hmap.get("Company", 1)).value or "").strip().lower()
        name = str(ws.cell(row=r, column=hmap.get("Name", 2)).value or "").strip().lower()
        if li:
            existing_keys.add(li)
        if comp and name:
            existing_keys.add(f"{comp}::{name}")

    today = datetime.now().strftime("%Y-%m-%d")
    added = 0
    skipped = 0

    for person in people:
        li = normalize_url(person.get("linkedin_url"))
        comp = str(person.get("company") or "").strip()
        name = str(person.get("name") or "").strip()
        key = f"{comp.lower()}::{name.lower()}"
        if not name or not comp or (li and li in existing_keys) or key in existing_keys:
            skipped += 1
            continue

        row_idx = next_empty_row(ws, [hmap["Company"], hmap["Name"]])
        row_values = {
            "Company": comp,
            "Name": name,
            "Role": str(person.get("role") or "").strip(),
            "Type": str(person.get("type") or "Recruiter").strip(),
            "LinkedIn URL": str(person.get("linkedin_url") or "").strip(),
            "Latest post or talk": str(person.get("latest_post") or "").strip(),
            "Post link": str(person.get("post_link") or "").strip(),
            "Found by": str(person.get("found_by") or "Network Radar").strip(),
            "Date found": person.get("date_found") or today,
            "Stage": str(person.get("stage") or "To follow").strip(),
        }
        for col_name, value in row_values.items():
            if col_name in hmap and value != "":
                ws.cell(row=row_idx, column=hmap[col_name], value=value)

        if li:
            existing_keys.add(li)
        existing_keys.add(key)
        added += 1

    fallback = safe_save_workbook(wb, tracker)
    res: dict[str, Any] = {"added_count": added, "skipped_duplicates": skipped}
    if fallback:
        res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
    return res


def cmd_add_messages(tracker: Path, input_path: Path) -> dict[str, Any]:
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    messages = payload if isinstance(payload, list) else payload.get("messages", [])

    wb = load_workbook(tracker)
    ws = wb["Messages"]
    hmap = header_map(ws)

    existing_keys: set[str] = set()
    for r in range(2, ws.max_row + 1):
        person = str(ws.cell(row=r, column=hmap.get("Person", 2)).value or "").strip().lower()
        comp = str(ws.cell(row=r, column=hmap.get("Company", 3)).value or "").strip().lower()
        for_role = str(ws.cell(row=r, column=hmap.get("For", 4)).value or "").strip().lower()
        if person and comp:
            existing_keys.add(f"{person}::{comp}::{for_role}")

    today = datetime.now().strftime("%Y-%m-%d")
    added = 0
    skipped = 0

    for msg in messages:
        person = str(msg.get("person") or "").strip()
        comp = str(msg.get("company") or "").strip()
        for_role = str(msg.get("for") or msg.get("role") or "").strip()
        body = str(msg.get("message") or "").strip()
        key = f"{person.lower()}::{comp.lower()}::{for_role.lower()}"
        if not person or not comp or not body or key in existing_keys:
            skipped += 1
            continue

        row_idx = next_empty_row(ws, [hmap["Person"], hmap["Company"]])
        row_values = {
            "Date": msg.get("date") or today,
            "Person": person,
            "Company": comp,
            "For": for_role,
            "Channel": str(msg.get("channel") or "LinkedIn DM").strip(),
            "Message": body,
            "Sent?": str(msg.get("sent") or "Draft").strip(),
            "Reply?": str(msg.get("reply") or "").strip(),
        }
        for col_name, value in row_values.items():
            if col_name in hmap and value != "":
                ws.cell(row=row_idx, column=hmap[col_name], value=value)

        existing_keys.add(key)
        added += 1

    fallback = safe_save_workbook(wb, tracker)
    res: dict[str, Any] = {"added_count": added, "skipped_duplicates": skipped}
    if fallback:
        res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
    return res


INTERNSHIP_HEADERS = [
    "ID",
    "Date found",
    "Company",
    "Role",
    "Location",
    "Stipend / Type",
    "Link",
    "Source",
    "Score",
    "Why it fits",
    "Gaps",
    "Status",
    "Applied date",
    "Notes",
    "Job description",
]


def ensure_internships_sheet(wb):
    if "Internships" in wb.sheetnames:
        return wb["Internships"]
    ws = wb.create_sheet(title="Internships")
    ws.freeze_panes = "A2"
    fill = PatternFill(start_color="FF1E3A8A", end_color="FF1E3A8A", fill_type="solid")
    font = Font(color="FFFFFFFF", bold=True)
    for col_idx, header in enumerate(INTERNSHIP_HEADERS, start=1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.fill = fill
        cell.font = font
    return ws


def cmd_add_internships(tracker: Path, input_path: Path) -> dict[str, Any]:
    payload = json.loads(input_path.read_text(encoding="utf-8"))
    items = payload if isinstance(payload, list) else payload.get("internships", payload.get("jobs", []))

    wb = load_workbook(tracker)
    ws = ensure_internships_sheet(wb)
    hmap = header_map(ws)

    id_col = hmap["ID"]
    link_col = hmap["Link"]
    existing_links: set[str] = set()
    max_id = 0
    for r in range(2, ws.max_row + 1):
        jid = ws.cell(row=r, column=id_col).value
        link = ws.cell(row=r, column=link_col).value
        if jid is not None and str(jid).strip().isdigit():
            max_id = max(max_id, int(str(jid).strip()))
        if link:
            existing_links.add(normalize_url(str(link)))

    today = datetime.now().strftime("%Y-%m-%d")
    added: list[dict[str, Any]] = []
    skipped = 0

    for item in items:
        raw_link = str(item.get("link") or item.get("url") or "").strip()
        cleaned_link = clean_url(raw_link)
        norm = normalize_url(cleaned_link)
        if not norm or norm in existing_links:
            skipped += 1
            continue

        max_id += 1
        row_idx = next_empty_row(ws, [id_col, hmap["Company"], link_col])
        jd = str(item.get("job_description") or item.get("description") or "").strip()[:MAX_JD_LEN]

        row_values = {
            "ID": max_id,
            "Date found": item.get("date_found") or today,
            "Company": str(item.get("company") or "").strip(),
            "Role": str(item.get("role") or item.get("title") or "").strip(),
            "Location": str(item.get("location") or "").strip(),
            "Stipend / Type": str(item.get("stipend") or item.get("employment_type") or "Internship").strip(),
            "Link": cleaned_link,
            "Source": str(item.get("source") or "Job Radar").strip(),
            "Score": item.get("score", ""),
            "Why it fits": str(item.get("why_it_fits") or "").strip(),
            "Gaps": str(item.get("gaps") or "").strip(),
            "Status": str(item.get("status") or "New").strip(),
            "Notes": str(item.get("notes") or "").strip(),
            "Job description": jd,
        }
        for col_name, value in row_values.items():
            if col_name in hmap and value != "":
                ws.cell(row=row_idx, column=hmap[col_name], value=value)

        existing_links.add(norm)
        added.append(
            {
                "id": max_id,
                "row": row_idx,
                "company": row_values["Company"],
                "role": row_values["Role"],
                "location": row_values["Location"],
                "score": row_values["Score"],
                "link": cleaned_link,
            }
        )

    fallback = safe_save_workbook(wb, tracker)
    res: dict[str, Any] = {"added_count": len(added), "skipped_duplicates": skipped, "added": added}
    if fallback:
        res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
    return res


def cmd_update_job_notes(tracker: Path, job_id: int, note: str) -> dict[str, Any]:
    wb = load_workbook(tracker)
    ws = wb["Jobs"]
    hmap = header_map(ws)
    id_col = hmap["ID"]
    notes_col = hmap["Notes"]

    for r in range(2, ws.max_row + 1):
        val = ws.cell(row=r, column=id_col).value
        if val is not None and str(val).strip() == str(job_id):
            existing = str(ws.cell(row=r, column=notes_col).value or "").strip()
            updated = f"{existing} | {note}".strip(" |") if existing else note
            ws.cell(row=r, column=notes_col, value=updated)
            fallback = safe_save_workbook(wb, tracker)
            res: dict[str, Any] = {"job_id": job_id, "row": r, "notes": updated}
            if fallback:
                res["warning"] = f"Tracker was open/locked in Excel; saved pending copy to {fallback}"
            return res

    raise SystemExit(f"Job ID {job_id} not found in {tracker}")


def cmd_list_jobs(tracker: Path, status: str | None, top: int) -> dict[str, Any]:
    wb = load_workbook(tracker, data_only=True)
    ws = wb["Jobs"]
    hmap = header_map(ws)
    rows: list[dict[str, Any]] = []
    for r in range(2, ws.max_row + 1):
        jid = ws.cell(row=r, column=hmap["ID"]).value
        if jid in (None, ""):
            continue
        row_status = str(ws.cell(row=r, column=hmap.get("Status", 10)).value or "").strip()
        if status and row_status.lower() != status.lower():
            continue
        score_raw = ws.cell(row=r, column=hmap.get("Score", 7)).value
        try:
            score_num = float(score_raw)
        except (TypeError, ValueError):
            score_num = -1.0
        rows.append(
            {
                "id": jid,
                "date_found": str(ws.cell(row=r, column=hmap.get("Date found", 2)).value or ""),
                "company": str(ws.cell(row=r, column=hmap.get("Company", 3)).value or ""),
                "role": str(ws.cell(row=r, column=hmap.get("Role", 4)).value or ""),
                "link": str(ws.cell(row=r, column=hmap.get("Link", 5)).value or ""),
                "score": score_raw,
                "_score_num": score_num,
                "status": row_status,
                "notes": str(ws.cell(row=r, column=hmap.get("Notes", 13)).value or ""),
            }
        )
    rows.sort(key=lambda x: x["_score_num"], reverse=True)
    for item in rows:
        item.pop("_score_num", None)
    return {"jobs": rows[:top]}


def main() -> None:
    parser = argparse.ArgumentParser(description="Manage Prashant_Job_Tracker.xlsx")
    parser.add_argument("--tracker", type=Path, default=DEFAULT_TRACKER)
    sub = parser.add_subparsers(dest="cmd", required=True)

    sub.add_parser("read-profile")

    p_add_jobs = sub.add_parser("add-jobs")
    p_add_jobs.add_argument("--input", type=Path, required=True)

    p_add_people = sub.add_parser("add-people")
    p_add_people.add_argument("--input", type=Path, required=True)

    p_add_messages = sub.add_parser("add-messages")
    p_add_messages.add_argument("--input", type=Path, required=True)

    p_add_internships = sub.add_parser("add-internships")
    p_add_internships.add_argument("--input", type=Path, required=True)

    p_notes = sub.add_parser("update-job-notes")
    p_notes.add_argument("--job-id", type=int, required=True)
    p_notes.add_argument("--note", type=str, required=True)

    p_list = sub.add_parser("list-jobs")
    p_list.add_argument("--status", type=str, default=None)
    p_list.add_argument("--top", type=int, default=10)

    args = parser.parse_args()
    if args.cmd == "read-profile":
        result = cmd_read_profile(args.tracker)
    elif args.cmd == "add-jobs":
        result = cmd_add_jobs(args.tracker, args.input)
    elif args.cmd == "add-people":
        result = cmd_add_people(args.tracker, args.input)
    elif args.cmd == "add-messages":
        result = cmd_add_messages(args.tracker, args.input)
    elif args.cmd == "add-internships":
        result = cmd_add_internships(args.tracker, args.input)
    elif args.cmd == "update-job-notes":
        result = cmd_update_job_notes(args.tracker, args.job_id, args.note)
    elif args.cmd == "list-jobs":
        result = cmd_list_jobs(args.tracker, args.status, args.top)
    else:
        raise SystemExit(f"Unknown command: {args.cmd}")

    print(json.dumps(result, indent=2, ensure_ascii=False))


if __name__ == "__main__":
    main()

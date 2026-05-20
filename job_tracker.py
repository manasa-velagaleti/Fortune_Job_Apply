"""
Job Tracker — personal job tracking dashboard.
Creates and updates tracker/job_tracker.xlsx and serves a Flask web UI.

Usage:
    python job_tracker.py --update
    python job_tracker.py --mark-applied JOB_ID
    python job_tracker.py --set-relevance JOB_ID "***"
    python job_tracker.py --set-status JOB_ID "Interview"
    python job_tracker.py --serve
"""
import argparse
import json
import os
import sqlite3
import threading
from datetime import datetime, timezone

import openpyxl
import pandas as pd
from openpyxl.styles import (Alignment, Border, Font, PatternFill, Side,
                              numbers)
from openpyxl.utils import get_column_letter
from openpyxl.utils.dataframe import dataframe_to_rows
from openpyxl.worksheet.datavalidation import DataValidation

from role_filter import (
    is_software_computing_informatics_job,
    looks_like_exact_job_url,
)
from scraper_engine import is_us_location

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TRACKER_DIR = os.path.join(BASE_DIR, "tracker")
TRACKER_FILE = os.path.join(TRACKER_DIR, "tracker_db.json")
XLSX_PATH = os.path.join(TRACKER_DIR, "job_tracker.xlsx")
FILTERED_DIR = os.path.join(BASE_DIR, "data", "filtered")
PROFILE_FILE = os.path.join(BASE_DIR, "profile.json")
REGISTRY_FILE = os.path.join(BASE_DIR, "mcps", "registry.json")

RELEVANCE_STRONG = "*** Strong"
RELEVANCE_PARTIAL = "** Partial"
RELEVANCE_LOW = "* Low"
RELEVANCE_SKIP = "- Skip"

APP_STATUSES = [
    "Not Applied", "Applied", "Phone Screen",
    "Interview", "Final Round", "Offer", "Rejected", "Withdrawn",
]

JOB_STATUSES = ["Open", "Closed", "Expired", "Unknown"]

COLUMNS = [
    "Date Found", "Company", "Rank", "Industry", "Job Title",
    "Location", "Department", "Date Posted", "Job Status",
    "Relevance", "Applied?", "Applied Date", "Application Status",
    "Notes", "Posted Today", "Apply URL", "Job ID",
]


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_profile() -> dict:
    if os.path.exists(PROFILE_FILE):
        with open(PROFILE_FILE) as f:
            return json.load(f)
    return {}


def load_registry() -> dict:
    if os.path.exists(REGISTRY_FILE):
        with open(REGISTRY_FILE) as f:
            return json.load(f)
    return {}


def load_tracker_db() -> dict:
    """In-memory store backed by a JSON file."""
    if os.path.exists(TRACKER_FILE):
        with open(TRACKER_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def save_tracker_db(db: dict):
    os.makedirs(TRACKER_DIR, exist_ok=True)
    with open(TRACKER_FILE, "w", encoding="utf-8") as f:
        json.dump(db, f, indent=2)


def score_job(job: dict, profile: dict) -> str:
    title = (job.get("title") or "").lower()
    dept = (job.get("department") or "").lower()
    location = (job.get("location") or "").lower()
    desc = (job.get("description_snippet") or "").lower()
    text = f"{title} {dept} {desc}"

    # Exclusions first
    for ex in profile.get("exclude_keywords", []):
        if ex.lower() in text:
            return RELEVANCE_SKIP

    score = 0
    for t in profile.get("target_titles", []):
        if t.lower() in title:
            score += 3
            break
    for d in profile.get("target_departments", []):
        if d.lower() in dept:
            score += 2
            break
    for loc in profile.get("target_locations", []):
        if loc.lower() in location:
            score += 2
            break
    for kw in profile.get("keywords", []):
        if kw.lower() in text:
            score += 1

    if score >= 7:
        return RELEVANCE_STRONG
    if score >= 4:
        return RELEVANCE_PARTIAL
    if score >= 1:
        return RELEVANCE_LOW
    return RELEVANCE_SKIP


def ingest_filtered(db: dict, profile: dict, date_str: str | None = None) -> int:
    date_str = date_str or today_str()
    json_path = os.path.join(FILTERED_DIR, f"{date_str}_filtered.json")
    if not os.path.exists(json_path):
        print(f"[job_tracker] No filtered file for {date_str}: {json_path}")
        return 0

    with open(json_path, encoding="utf-8") as f:
        jobs = json.load(f)

    added = 0
    for j in jobs:
        jid = j.get("job_id", "")
        if not jid or jid in db:
            if jid in db:
                db[jid]["last_seen"] = date_str
                db[jid]["job_status"] = "Open"
                db[jid]["title"] = j.get("title", db[jid].get("title", ""))
                db[jid]["location"] = j.get("location", db[jid].get("location", ""))
                db[jid]["department"] = j.get("department", db[jid].get("department", ""))
                db[jid]["date_posted"] = j.get("date_posted", db[jid].get("date_posted", ""))
                db[jid]["posted_today"] = _is_posted_today(db[jid].get("date_posted", ""), date_str)
                db[jid]["description_snippet"] = j.get("description_snippet", db[jid].get("description_snippet", ""))
                db[jid]["apply_url"] = j.get("apply_url", db[jid].get("apply_url", ""))
            continue
        relevance = score_job(j, profile)
        db[jid] = {
            "job_id": jid,
            "date_found": date_str,
            "last_seen": date_str,
            "company": j.get("_company", j.get("company", "")),
            "rank": j.get("_rank", ""),
            "industry": j.get("_industry", j.get("industry", "")),
            "title": j.get("title", ""),
            "location": j.get("location", ""),
            "department": j.get("department", ""),
            "date_posted": j.get("date_posted", ""),
            "posted_today": _is_posted_today(j.get("date_posted", ""), date_str),
            "description_snippet": j.get("description_snippet", ""),
            "job_status": "Open",
            "relevance": relevance,
            "applied": False,
            "applied_date": "",
            "application_status": "Not Applied",
            "notes": "",
            "apply_url": j.get("apply_url", ""),
        }
        added += 1
    return added


def build_xlsx(db: dict):
    """Write the master Excel tracker with all sheets and formatting."""
    os.makedirs(TRACKER_DIR, exist_ok=True)
    wb = openpyxl.Workbook()

    rows = list(db.values())
    # Sort: relevance desc (Strong first), then date_found desc
    rel_order = {RELEVANCE_STRONG: 0, RELEVANCE_PARTIAL: 1, RELEVANCE_LOW: 2, RELEVANCE_SKIP: 3}
    rows.sort(key=lambda r: (rel_order.get(r.get("relevance", ""), 9), r.get("date_found", "")), reverse=False)
    rows.sort(key=lambda r: rel_order.get(r.get("relevance", ""), 9))

    # ── Sheet 1: All Jobs ──────────────────────────────────────────────────────
    ws_all = wb.active
    ws_all.title = "All Jobs"
    _write_all_jobs_sheet(ws_all, rows)

    # ── Sheet 2: Applied Jobs ──────────────────────────────────────────────────
    ws_applied = wb.create_sheet("Applied Jobs")
    applied_rows = [r for r in rows if r.get("applied")]
    _write_all_jobs_sheet(ws_applied, applied_rows)

    # ── Sheet 3: Strong Matches ────────────────────────────────────────────────
    ws_strong = wb.create_sheet("Strong Matches")
    strong_rows = [r for r in rows if r.get("relevance") == RELEVANCE_STRONG]
    _write_all_jobs_sheet(ws_strong, strong_rows)

    # ── Sheet 4: Pipeline ─────────────────────────────────────────────────────
    ws_pipe = wb.create_sheet("Pipeline")
    _write_pipeline_sheet(ws_pipe, rows)

    # ── Sheet 5: Company Summary ───────────────────────────────────────────────
    ws_co = wb.create_sheet("Company Summary")
    _write_company_summary_sheet(ws_co, rows)

    try:
        wb.save(XLSX_PATH)
        print(f"[job_tracker] Excel saved: {XLSX_PATH}")
    except PermissionError:
        fallback = os.path.join(TRACKER_DIR, f"job_tracker_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx")
        wb.save(fallback)
        print(f"[job_tracker] Excel locked, saved copy instead: {fallback}")


def _row_to_list(r: dict) -> list:
    return [
        r.get("date_found", ""),
        r.get("company", ""),
        r.get("rank", ""),
        r.get("industry", ""),
        r.get("title", ""),
        r.get("location", ""),
        r.get("department", ""),
        r.get("date_posted", ""),
        r.get("job_status", "Open"),
        r.get("relevance", ""),
        r.get("applied", False),
        r.get("applied_date", ""),
        r.get("application_status", "Not Applied"),
        r.get("notes", ""),
        "Yes" if r.get("posted_today") else "No",
        r.get("apply_url", ""),
        r.get("job_id", ""),
    ]


# Color fills
FILL_GREEN = PatternFill("solid", fgColor="C6EFCE")
FILL_BLUE = PatternFill("solid", fgColor="BDD7EE")
FILL_RED = PatternFill("solid", fgColor="FFC7CE")
FILL_GOLD_BORDER = Side(border_style="medium", color="FFD700")
FILL_GRAY = PatternFill("solid", fgColor="D9D9D9")
FONT_STRIKE = Font(strikethrough=True, color="808080")
FONT_BOLD = Font(bold=True)


def _write_all_jobs_sheet(ws, rows: list[dict]):
    ws.append(COLUMNS)
    # Header style
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    # Data validation dropdowns
    dv_status = DataValidation(type="list", formula1='"Open,Closed,Expired,Unknown"', allow_blank=True)
    dv_relevance = DataValidation(type="list", formula1=f'"{RELEVANCE_STRONG},{RELEVANCE_PARTIAL},{RELEVANCE_LOW},{RELEVANCE_SKIP}"', allow_blank=True)
    dv_app_status = DataValidation(type="list", formula1='"Not Applied,Applied,Phone Screen,Interview,Final Round,Offer,Rejected,Withdrawn"', allow_blank=True)
    ws.add_data_validation(dv_status)
    ws.add_data_validation(dv_relevance)
    ws.add_data_validation(dv_app_status)

    for i, r in enumerate(rows, start=2):
        row_data = _row_to_list(r)
        ws.append(row_data)
        row_ref = ws[i]

        # Attach validations
        dv_status.add(row_ref[8])   # Job Status col I
        dv_relevance.add(row_ref[9])  # Relevance col J
        dv_app_status.add(row_ref[12])  # Application Status col M

        # Apply URL as hyperlink
        apply_url = r.get("apply_url", "")
        if apply_url:
            cell = row_ref[15]
            cell.hyperlink = apply_url
            cell.value = "Apply"
            cell.font = Font(color="0563C1", underline="single")

        # Conditional formatting
        relevance = r.get("relevance", "")
        job_status = r.get("job_status", "")
        app_status = r.get("application_status", "")
        applied = r.get("applied", False)

        if applied:
            for cell in row_ref:
                cell.fill = FILL_GREEN

        if job_status == "Closed":
            for cell in row_ref:
                cell.font = FONT_STRIKE

        if relevance == RELEVANCE_STRONG and not applied:
            row_ref[4].font = FONT_BOLD  # title bold
            # Gold left border on title cell
            row_ref[4].border = Border(left=FILL_GOLD_BORDER)

        if app_status == "Interview":
            for cell in row_ref:
                cell.fill = FILL_BLUE

        if app_status == "Rejected":
            for cell in row_ref:
                cell.fill = FILL_RED

    # Column widths
    widths = [12, 22, 6, 28, 35, 20, 20, 12, 10, 14, 9, 12, 18, 25, 12, 8, 30]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"


def _write_pipeline_sheet(ws, rows: list[dict]):
    statuses = APP_STATUSES
    counts = {s: 0 for s in statuses}
    for r in rows:
        s = r.get("application_status", "Not Applied")
        if s in counts:
            counts[s] += 1

    ws.append(statuses)
    ws.append([counts[s] for s in statuses])

    # Style header
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    # Style counts
    for i, cell in enumerate(ws[2], start=1):
        cell.alignment = Alignment(horizontal="center")
        cell.font = Font(bold=True, size=14)
        if statuses[i - 1] == "Interview":
            cell.fill = FILL_BLUE
        elif statuses[i - 1] == "Offer":
            cell.fill = PatternFill("solid", fgColor="C6EFCE")
        elif statuses[i - 1] == "Rejected":
            cell.fill = FILL_RED

    for i in range(1, len(statuses) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 16


def _write_company_summary_sheet(ws, rows: list[dict]):
    headers = ["Company", "Rank", "Total Jobs Found", "Open Jobs", "Applied", "Interviews", "Relevance Score"]
    ws.append(headers)
    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font

    from collections import defaultdict
    co_data: dict[str, dict] = defaultdict(lambda: {
        "rank": 0, "total": 0, "open": 0, "applied": 0, "interviews": 0, "rel_score": 0
    })
    rel_scores = {RELEVANCE_STRONG: 3, RELEVANCE_PARTIAL: 2, RELEVANCE_LOW: 1, RELEVANCE_SKIP: 0}

    for r in rows:
        co = r.get("company", "")
        d = co_data[co]
        d["rank"] = r.get("rank", 0)
        d["total"] += 1
        if r.get("job_status") == "Open":
            d["open"] += 1
        if r.get("applied"):
            d["applied"] += 1
        if r.get("application_status") == "Interview":
            d["interviews"] += 1
        d["rel_score"] += rel_scores.get(r.get("relevance", ""), 0)

    sorted_cos = sorted(co_data.items(), key=lambda x: x[1]["rel_score"], reverse=True)
    for co, d in sorted_cos:
        ws.append([co, d["rank"], d["total"], d["open"], d["applied"], d["interviews"], d["rel_score"]])

    widths = [25, 6, 16, 10, 10, 12, 16]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws.auto_filter.ref = ws.dimensions
    ws.freeze_panes = "A2"


def mark_applied(db: dict, job_id: str):
    if job_id not in db:
        print(f"[job_tracker] Job ID not found: {job_id}")
        return
    db[job_id]["applied"] = True
    db[job_id]["applied_date"] = today_str()
    if db[job_id]["application_status"] == "Not Applied":
        db[job_id]["application_status"] = "Applied"
    print(f"[job_tracker] Marked applied: {job_id}")


def set_relevance(db: dict, job_id: str, relevance: str):
    if job_id not in db:
        print(f"[job_tracker] Job ID not found: {job_id}")
        return
    db[job_id]["relevance"] = relevance
    print(f"[job_tracker] Set relevance={relevance}: {job_id}")


def set_status(db: dict, job_id: str, status: str):
    if job_id not in db:
        print(f"[job_tracker] Job ID not found: {job_id}")
        return
    db[job_id]["application_status"] = status
    print(f"[job_tracker] Set application_status={status}: {job_id}")


# ── Flask Web UI ───────────────────────────────────────────────────────────────

def _contains(value: object, needle: str) -> bool:
    return needle in str(value or "").lower()


def _truthy_query(value: str, default: bool) -> bool:
    if value == "":
        return default
    return value.lower() in ("1", "true", "yes", "on")


def _parse_job_date(value: object) -> str:
    text = str(value or "").strip()
    if not text:
        return ""
    if len(text) >= 10 and text[:10].count("-") == 2:
        return text[:10]
    for fmt in ("%B %d, %Y", "%b %d, %Y", "%B %d, %y", "%b %d, %y"):
        try:
            return datetime.strptime(text, fmt).strftime("%Y-%m-%d")
        except ValueError:
            continue
    return ""


def _is_posted_today(date_posted: object, date_str: str | None = None) -> bool:
    text = str(date_posted or "").strip().lower()
    if "today" in text:
        return True
    if "yesterday" in text:
        return False
    target = date_str or today_str()
    return _parse_job_date(date_posted) == target


def _looks_like_exact_job_url(url: str) -> bool:
    return looks_like_exact_job_url(url)


def _matches_target_role(job: dict) -> bool:
    profile = load_profile()
    configured_terms = [
        str(t).lower()
        for key in ("target_titles", "keywords")
        for t in profile.get(key, [])
        if str(t).strip()
    ]
    return is_software_computing_informatics_job(job, configured_terms)


def _job_matches_query(job: dict, query: dict) -> bool:
    if _truthy_query(query.get("registry_only", ""), True):
        registry_companies = {info.get("company", "") for info in load_registry().values()}
        if job.get("company", "") not in registry_companies:
            return False
    if _truthy_query(query.get("today_only", ""), True):
        target_date = query.get("date", "").strip() or today_str()
        if str(job.get("last_seen") or job.get("date_found", "")) != target_date:
            return False
    if _truthy_query(query.get("exact_only", ""), True) and not _looks_like_exact_job_url(job.get("apply_url", "")):
        return False
    if _truthy_query(query.get("us_only", ""), True) and not is_us_location(job.get("location", "")):
        return False
    if _truthy_query(query.get("posted_today_only", ""), False) and not _is_posted_today(job.get("date_posted", ""), query.get("date", "").strip() or today_str()):
        return False
    if _truthy_query(query.get("target_only", ""), True) and not _matches_target_role(job):
        return False

    keyword = query.get("keyword", "").strip().lower()
    if keyword:
        searchable = " ".join(str(job.get(field, "") or "") for field in (
            "title", "company", "location", "department", "industry",
            "description_snippet", "apply_url", "job_id", "relevance",
            "application_status", "job_status", "notes",
        )).lower()
        if keyword not in searchable:
            return False

    exact_filters = {
        "company": "company",
        "relevance": "relevance",
        "job_status": "job_status",
        "app_status": "application_status",
        "industry": "industry",
    }
    for param, field in exact_filters.items():
        wanted = query.get(param, "").strip()
        if wanted and wanted.lower() != "all" and str(job.get(field, "")) != wanted:
            return False

    location = query.get("location", "").strip().lower()
    if location and not _contains(job.get("location", ""), location):
        return False

    applied = query.get("applied", "").strip().lower()
    if applied == "true" and not job.get("applied"):
        return False
    if applied == "false" and job.get("applied"):
        return False

    return True


def _filter_jobs(db: dict, query: dict) -> list[dict]:
    if "job_status" not in query:
        query = {**query, "job_status": "Open"}
    filtered = []
    for job in db.values():
        if not _job_matches_query(job, query):
            continue
        row = dict(job)
        row["posted_today"] = bool(row.get("posted_today")) or _is_posted_today(row.get("date_posted", ""), query.get("date", "").strip() or today_str())
        filtered.append(row)
    rel_order = {RELEVANCE_STRONG: 0, RELEVANCE_PARTIAL: 1, RELEVANCE_LOW: 2, RELEVANCE_SKIP: 3}
    filtered.sort(key=lambda j: (
        rel_order.get(j.get("relevance", ""), 9),
        j.get("rank", 999),
        j.get("company", ""),
        j.get("title", ""),
    ))
    return filtered


def _dashboard_stats(jobs: list[dict]) -> dict:
    return {
        "total": len(jobs),
        "open": sum(1 for j in jobs if j.get("job_status") == "Open"),
        "applied": sum(1 for j in jobs if j.get("applied")),
        "interviews": sum(1 for j in jobs if j.get("application_status") == "Interview"),
        "strong": sum(1 for j in jobs if j.get("relevance") == RELEVANCE_STRONG),
    }


def _unique_options(db: dict, field: str) -> list[str]:
    values = {str(job.get(field, "") or "").strip() for job in db.values()}
    return sorted(v for v in values if v)


def build_flask_app(db_ref: dict):
    from flask import Flask, jsonify, render_template_string, request

    app = Flask(__name__)
    _db = db_ref  # mutable reference

    HTML = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<title>Fortune 100 Job Tracker</title>
<style>
  body { font-family: Arial, sans-serif; margin: 0; background: #f0f2f5; }
  .topbar { background: #1F4E79; color: white; padding: 12px 24px; display: flex; gap: 32px; align-items: center; }
  .topbar h1 { margin: 0; font-size: 1.2em; }
  .stat { text-align: center; }
  .stat .num { font-size: 1.8em; font-weight: bold; }
  .stat .lbl { font-size: 0.75em; opacity: 0.8; }
  .filters { padding: 12px 24px; background: #fff; display: flex; gap: 16px; flex-wrap: wrap; border-bottom: 1px solid #ddd; }
  .filters input, .filters select { padding: 6px 10px; border: 1px solid #ccc; border-radius: 4px; font-size: 0.9em; }
  table { width: 100%; border-collapse: collapse; background: white; font-size: 0.85em; }
  th { background: #1F4E79; color: white; padding: 8px 10px; text-align: left; position: sticky; top: 0; }
  td { padding: 6px 10px; border-bottom: 1px solid #eee; vertical-align: middle; }
  tr.applied { background: #C6EFCE; }
  tr.interview { background: #BDD7EE; }
  tr.rejected { background: #FFC7CE; }
  tr.closed td { text-decoration: line-through; color: #999; }
  tr.strong td:nth-child(5) { font-weight: bold; border-left: 4px solid #FFD700; }
  .btn { cursor: pointer; border: none; border-radius: 3px; padding: 4px 10px; font-size: 0.82em; }
  .btn-apply { background: #1F7A4A; color: white; }
  .btn-apply:hover { background: #145c37; }
  .rel-sel, .status-sel { font-size: 0.82em; border: 1px solid #ccc; border-radius: 3px; padding: 2px 4px; }
  a.apply-link { color: #0563C1; text-decoration: underline; }
  .container { overflow-x: auto; padding: 0 24px 24px; }
</style>
</head>
<body>
<div class="topbar">
  <h1>Fortune 100 Job Tracker</h1>
  <div class="stat"><div class="num" id="s-total">-</div><div class="lbl">Total</div></div>
  <div class="stat"><div class="num" id="s-open">-</div><div class="lbl">Open</div></div>
  <div class="stat"><div class="num" id="s-applied">-</div><div class="lbl">Applied</div></div>
  <div class="stat"><div class="num" id="s-interview">-</div><div class="lbl">Interviews</div></div>
  <div class="stat"><div class="num" id="s-strong">-</div><div class="lbl">Strong</div></div>
</div>
<div class="filters">
  <input id="f-search" placeholder="Search title / company / location..." style="width:280px" oninput="filterTable()">
  <select id="f-company" onchange="filterTable()"><option value="">All Companies</option></select>
  <select id="f-status" onchange="filterTable()">
    <option value="">All Statuses</option>
    <option>Open</option><option>Closed</option><option>Expired</option><option>Unknown</option>
  </select>
  <select id="f-relevance" onchange="filterTable()">
    <option value="">All Relevance</option>
    <option>*** Strong</option><option>** Partial</option><option>* Low</option><option>- Skip</option>
  </select>
  <select id="f-applied" onchange="filterTable()">
    <option value="">All</option><option value="true">Applied</option><option value="false">Not Applied</option>
  </select>
</div>
<div class="container">
<table id="job-table">
<thead><tr>
  <th>Date Found</th><th>Company</th><th>Job Title</th><th>Location</th>
  <th>Relevance</th><th>Job Status</th><th>App Status</th>
  <th>Applied?</th><th>Link</th><th>Actions</th>
</tr></thead>
<tbody id="table-body"></tbody>
</table>
</div>

<script>
let allJobs = [];
async function loadJobs() {
  const r = await fetch('/api/jobs');
  allJobs = await r.json();
  updateStats(allJobs);
  populateCompanyFilter(allJobs);
  renderTable(allJobs);
}

function updateStats(jobs) {
  document.getElementById('s-total').textContent = jobs.length;
  document.getElementById('s-open').textContent = jobs.filter(j=>j.job_status==='Open').length;
  document.getElementById('s-applied').textContent = jobs.filter(j=>j.applied).length;
  document.getElementById('s-interview').textContent = jobs.filter(j=>j.application_status==='Interview').length;
  document.getElementById('s-strong').textContent = jobs.filter(j=>j.relevance==='*** Strong').length;
}

function populateCompanyFilter(jobs) {
  const sel = document.getElementById('f-company');
  const cos = [...new Set(jobs.map(j=>j.company))].sort();
  cos.forEach(c => {
    const o = document.createElement('option'); o.textContent = c; sel.appendChild(o);
  });
}

function filterTable() {
  const q = document.getElementById('f-search').value.toLowerCase();
  const co = document.getElementById('f-company').value;
  const st = document.getElementById('f-status').value;
  const rel = document.getElementById('f-relevance').value;
  const ap = document.getElementById('f-applied').value;
  const filtered = allJobs.filter(j => {
    if (q && !((j.title+j.company+j.location).toLowerCase().includes(q))) return false;
    if (co && j.company !== co) return false;
    if (st && j.job_status !== st) return false;
    if (rel && j.relevance !== rel) return false;
    if (ap === 'true' && !j.applied) return false;
    if (ap === 'false' && j.applied) return false;
    return true;
  });
  updateStats(filtered);
  renderTable(filtered);
}

const appStatuses = ['Not Applied','Applied','Phone Screen','Interview','Final Round','Offer','Rejected','Withdrawn'];
const relOptions = ['*** Strong','** Partial','* Low','- Skip'];

function renderTable(jobs) {
  const tbody = document.getElementById('table-body');
  tbody.innerHTML = '';
  jobs.forEach(j => {
    const tr = document.createElement('tr');
    let cls = '';
    if (j.applied) cls = 'applied';
    if (j.application_status === 'Interview') cls = 'interview';
    if (j.application_status === 'Rejected') cls = 'rejected';
    if (j.job_status === 'Closed') cls += ' closed';
    if (j.relevance === '*** Strong') cls += ' strong';
    tr.className = cls.trim();

    const relSel = `<select class="rel-sel" onchange="setRelevance('${esc(j.job_id)}',this.value)">${relOptions.map(o=>`<option${j.relevance===o?' selected':''}>${o}</option>`).join('')}</select>`;
    const appSel = `<select class="status-sel" onchange="setStatus('${esc(j.job_id)}',this.value)">${appStatuses.map(o=>`<option${j.application_status===o?' selected':''}>${o}</option>`).join('')}</select>`;
    const applyBtn = j.applied ? '<span style="color:#1F7A4A;font-weight:bold">Applied</span>' : `<button class="btn btn-apply" onclick="markApplied('${esc(j.job_id)}')">Mark Applied</button>`;
    const link = j.apply_url ? `<a class="apply-link" href="${esc(j.apply_url)}" target="_blank">Apply</a>` : '';

    tr.innerHTML = `
      <td>${j.date_found||''}</td>
      <td>${j.company||''}</td>
      <td>${j.title||''}</td>
      <td>${j.location||''}</td>
      <td>${relSel}</td>
      <td>${j.job_status||''}</td>
      <td>${appSel}</td>
      <td>${j.applied?'Yes':'No'}</td>
      <td>${link}</td>
      <td>${applyBtn}</td>
    `;
    tbody.appendChild(tr);
  });
}

function esc(s) { return String(s).replace(/'/g,"\\'").replace(/"/g,'&quot;'); }

async function markApplied(jobId) {
  await fetch('/api/mark_applied', {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({job_id: jobId})});
  loadJobs();
}

async function setRelevance(jobId, rel) {
  await fetch('/api/set_relevance', {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({job_id: jobId, relevance: rel})});
}

async function setStatus(jobId, status) {
  await fetch('/api/set_status', {method:'POST', headers:{'Content-Type':'application/json'}, body: JSON.stringify({job_id: jobId, status: status})});
}

loadJobs();
</script>
</body>
</html>
"""

    HTML = """
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Fortune 100 Job Tracker</title>
<style>
  :root {
    --navy: #19324a;
    --line: #d7dde5;
    --bg: #f5f7fa;
    --text: #18212f;
    --muted: #657386;
    --green: #1f7a4a;
    --blue: #2f6fab;
    --red: #b84343;
    --gold: #c5911f;
  }
  * { box-sizing: border-box; }
  body { margin: 0; color: var(--text); background: linear-gradient(180deg, #eef3f7 0, #f7f8fa 260px); font-family: Arial, sans-serif; }
  .app-shell { position: sticky; top: 0; z-index: 20; box-shadow: 0 10px 24px rgba(25,50,74,.12); }
  .topbar { background: var(--navy); color: #fff; padding: 14px 24px; display: flex; align-items: center; gap: 18px; flex-wrap: wrap; border-bottom: 1px solid rgba(255,255,255,.12); }
  .topbar h1 { margin: 0; font-size: 20px; line-height: 1.2; margin-right: auto; }
  .stat { min-width: 86px; padding: 8px 10px; background: rgba(255,255,255,.1); border: 1px solid rgba(255,255,255,.14); border-radius: 8px; }
  .stat .num { font-size: 24px; font-weight: 700; }
  .stat .lbl { font-size: 12px; color: #d8e4ef; }
  .filters { display: grid; grid-template-columns: minmax(260px, 2fr) repeat(4, minmax(132px, 1fr)) auto; gap: 10px; padding: 14px 24px; background: rgba(255,255,255,.97); border-bottom: 1px solid var(--line); backdrop-filter: blur(10px); }
  input, select, button { min-height: 36px; border: 1px solid #b9c3cf; border-radius: 6px; background: #fff; color: var(--text); font-size: 14px; padding: 7px 10px; }
  button { cursor: pointer; font-weight: 600; }
  button.primary { background: var(--green); border-color: var(--green); color: #fff; }
  button.ghost { background: #eef2f6; }
  button:disabled { cursor: default; opacity: .55; }
  .meta-row { display: flex; align-items: center; justify-content: space-between; gap: 14px; padding: 14px 24px 10px; }
  .meta { color: var(--muted); font-size: 13px; }
  .pager { display: flex; align-items: center; gap: 8px; color: var(--muted); font-size: 13px; flex-wrap: wrap; }
  .pager button { min-height: 32px; padding: 5px 10px; }
  .pager select { min-height: 32px; padding: 5px 8px; }
  .container { overflow-x: auto; padding: 0 24px 24px; }
  table { width: 100%; min-width: 1240px; border-collapse: separate; border-spacing: 0; background: #fff; font-size: 13px; border: 1px solid var(--line); border-radius: 8px; overflow: hidden; box-shadow: 0 8px 22px rgba(25,50,74,.07); }
  th { position: sticky; top: 0; z-index: 1; background: #243f59; color: #fff; padding: 10px; text-align: left; white-space: nowrap; }
  td { padding: 8px 10px; border-bottom: 1px solid #edf0f4; vertical-align: middle; }
  tbody tr:hover { background: #f8fbfd; }
  tr.applied { background: #e5f4ec; }
  tr.interview { background: #e4f0fb; }
  tr.rejected { background: #fbe6e6; }
  tr.closed td { text-decoration: line-through; color: #7a8492; }
  tr.strong td.title { font-weight: 700; border-left: 4px solid var(--gold); }
  .title { min-width: 280px; }
  .muted { color: var(--muted); }
  .apply-link { color: var(--blue); font-weight: 700; text-decoration: none; }
  .apply-link:hover { text-decoration: underline; }
  .row-actions { display: flex; gap: 8px; align-items: center; }
  .small-select { min-height: 30px; padding: 4px 6px; font-size: 12px; }
  .chip { display: inline-flex; align-items: center; min-height: 24px; border-radius: 999px; padding: 2px 9px; font-size: 12px; font-weight: 700; }
  .chip.today { color: #0f5c38; background: #def3e8; }
  .chip.no { color: #6b7280; background: #eef1f4; }
  .empty { background: #fff; border: 1px solid var(--line); padding: 34px; text-align: center; color: var(--muted); }
  @media (max-width: 1100px) {
    .filters { grid-template-columns: 1fr 1fr; }
  }
  @media (max-width: 720px) {
    .topbar, .filters, .meta-row, .container { padding-left: 14px; padding-right: 14px; }
    .filters { grid-template-columns: 1fr; }
    .meta-row { align-items: flex-start; flex-direction: column; }
  }
</style>
</head>
<body>
<div class="app-shell">
<div class="topbar">
  <h1>Today's IT Job Openings</h1>
  <div class="stat"><div class="num" id="s-total">0</div><div class="lbl">Showing</div></div>
  <div class="stat"><div class="num" id="s-strong">0</div><div class="lbl">Strong</div></div>
  <div class="stat"><div class="num" id="s-applied">0</div><div class="lbl">Applied</div></div>
  <div class="stat"><div class="num" id="s-interview">0</div><div class="lbl">Interview</div></div>
</div>

<div class="filters">
  <input id="f-keyword" placeholder="Search software, cloud, data, security...">
  <select id="f-company"><option value="">All companies</option></select>
  <input id="f-location" placeholder="Location">
  <select id="f-app-status">
    <option value="">All app statuses</option>
    <option>Not Applied</option>
    <option>Applied</option>
    <option>Phone Screen</option>
    <option>Interview</option>
    <option>Final Round</option>
    <option>Offer</option>
    <option>Rejected</option>
    <option>Withdrawn</option>
  </select>
  <select id="f-posted-date">
    <option value="">Any posted date</option>
    <option value="today">Posted today</option>
    <option value="week">Posted past week</option>
  </select>
  <button class="ghost" id="reset-btn" type="button">Reset</button>
</div>
</div>

<div class="meta-row">
  <div class="meta" id="result-meta">Loading jobs...</div>
  <div class="pager">
    <button class="ghost" id="prev-page" type="button">Previous</button>
    <span id="page-meta">Page 1</span>
    <button class="ghost" id="next-page" type="button">Next</button>
    <select id="page-size">
      <option value="25">25 / page</option>
      <option value="50">50 / page</option>
      <option value="100">100 / page</option>
    </select>
  </div>
</div>
<div class="container">
  <table>
    <thead>
      <tr>
        <th>Company</th>
        <th>Job ID</th>
        <th>Job Title</th>
        <th>Location</th>
        <th>Relevance</th>
        <th>Application</th>
        <th>Date Posted</th>
        <th>Posted Today</th>
        <th>Date Found</th>
        <th>Apply</th>
        <th>Actions</th>
      </tr>
    </thead>
    <tbody id="table-body"></tbody>
  </table>
  <div class="empty" id="empty-state" hidden>No jobs match these filters.</div>
</div>

<script>
const appStatuses = ['Not Applied','Applied','Phone Screen','Interview','Final Round','Offer','Rejected','Withdrawn'];
const relOptions = ['*** Strong','** Partial','* Low','- Skip'];
let currentJobs = [];
let filteredJobs = [];
let currentPage = 1;
let pageSize = 25;
let searchTimer = null;

function el(tag, className) {
  const node = document.createElement(tag);
  if (className) node.className = className;
  return node;
}

function textCell(value, className) {
  const td = el('td', className);
  td.textContent = value || '';
  return td;
}

function normalizeText(value) {
  return String(value || '').toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function levenshtein(a, b) {
  if (a === b) return 0;
  if (!a.length) return b.length;
  if (!b.length) return a.length;
  const previous = Array.from({length: b.length + 1}, (_, index) => index);
  const current = new Array(b.length + 1);
  for (let i = 1; i <= a.length; i += 1) {
    current[0] = i;
    for (let j = 1; j <= b.length; j += 1) {
      const cost = a[i - 1] === b[j - 1] ? 0 : 1;
      current[j] = Math.min(current[j - 1] + 1, previous[j] + 1, previous[j - 1] + cost);
    }
    for (let j = 0; j <= b.length; j += 1) previous[j] = current[j];
  }
  return previous[b.length];
}

function fuzzyMatches(job, query) {
  const normalizedQuery = normalizeText(query);
  if (!normalizedQuery) return true;
  const haystack = normalizeText([
    job.company,
    job.job_id,
    job.title,
    job.location,
    job.department,
    job.description_snippet,
  ].join(' '));
  if (haystack.includes(normalizedQuery)) return true;
  const hayWords = haystack.split(' ').filter(Boolean);
  return normalizedQuery.split(' ').filter(Boolean).every(token => {
    if (token.length < 3) return haystack.includes(token);
    return hayWords.some(word => {
      if (word.includes(token) || token.includes(word)) return true;
      const limit = Math.max(1, Math.floor(token.length * 0.28));
      return Math.abs(word.length - token.length) <= limit && levenshtein(word, token) <= limit;
    });
  });
}

function parseJobDate(value) {
  const text = String(value || '').trim();
  if (!text || text === 'Not listed') return null;
  const lower = text.toLowerCase();
  const today = new Date();
  if (lower.includes('today')) return new Date(today.getFullYear(), today.getMonth(), today.getDate());
  if (lower.includes('yesterday')) return new Date(today.getFullYear(), today.getMonth(), today.getDate() - 1);
  const iso = text.match(/\\d{4}-\\d{2}-\\d{2}/);
  const parsed = new Date(iso ? iso[0] : text);
  return Number.isNaN(parsed.getTime()) ? null : parsed;
}

function isPostedWithin(job, days) {
  const parsed = parseJobDate(job.date_posted);
  if (!parsed) return false;
  const today = new Date();
  const start = new Date(today.getFullYear(), today.getMonth(), today.getDate() - (days - 1));
  const end = new Date(today.getFullYear(), today.getMonth(), today.getDate() + 1);
  return parsed >= start && parsed < end;
}

function statsFor(jobs) {
  return {
    total: jobs.length,
    open: jobs.filter(job => (job.job_status || 'Unknown') === 'Open').length,
    applied: jobs.filter(job => job.applied || job.application_status === 'Applied').length,
    interviews: jobs.filter(job => job.application_status === 'Interview').length,
    strong: jobs.filter(job => job.relevance === '*** Strong').length,
  };
}

function populateSelect(id, values) {
  const select = document.getElementById(id);
  const first = select.firstElementChild;
  select.replaceChildren(first);
  values.forEach(value => {
    const option = document.createElement('option');
    option.value = value;
    option.textContent = value;
    select.appendChild(option);
  });
}

async function loadOptions() {
  const response = await fetch('/api/filter_options');
  const options = await response.json();
  populateSelect('f-company', options.companies || []);
}

function buildQuery() {
  const params = new URLSearchParams();
  const mapping = {
    company: 'f-company',
    location: 'f-location',
    app_status: 'f-app-status',
  };
  Object.entries(mapping).forEach(([param, id]) => {
    const value = document.getElementById(id).value.trim();
    if (value) params.set(param, value);
  });
  params.set('target_only', 'false');
  params.set('exact_only', 'true');
  params.set('us_only', 'true');
  params.set('today_only', 'true');
  params.set('registry_only', 'true');
  params.set('job_status', 'Open');
  return params.toString();
}

async function loadJobs() {
  const query = buildQuery();
  const response = await fetch('/api/jobs' + (query ? '?' + query : ''));
  const payload = await response.json();
  currentJobs = payload.jobs || [];
  currentPage = 1;
  applyClientFilters();
}

function updateStats(stats) {
  document.getElementById('s-total').textContent = stats.total || 0;
  document.getElementById('s-applied').textContent = stats.applied || 0;
  document.getElementById('s-interview').textContent = stats.interviews || 0;
  document.getElementById('s-strong').textContent = stats.strong || 0;
}

function makeSelect(options, selected, onChange) {
  const select = el('select', 'small-select');
  options.forEach(value => {
    const option = document.createElement('option');
    option.value = value;
    option.textContent = value;
    if (value === selected) option.selected = true;
    select.appendChild(option);
  });
  select.addEventListener('change', () => onChange(select.value));
  return select;
}

function applyClientFilters() {
  const keyword = document.getElementById('f-keyword').value;
  const postedDate = document.getElementById('f-posted-date').value;
  filteredJobs = currentJobs.filter(job => {
    if (!fuzzyMatches(job, keyword)) return false;
    if (postedDate === 'today') return !!job.posted_today || isPostedWithin(job, 1);
    if (postedDate === 'week') return isPostedWithin(job, 7);
    return true;
  });
  const totalPages = Math.max(1, Math.ceil(filteredJobs.length / pageSize));
  if (currentPage > totalPages) currentPage = totalPages;
  updateStats(statsFor(filteredJobs));
  renderTable(filteredJobs);
  renderPagination();
}

function renderPagination() {
  const totalPages = Math.max(1, Math.ceil(filteredJobs.length / pageSize));
  if (currentPage > totalPages) currentPage = totalPages;
  const start = filteredJobs.length ? ((currentPage - 1) * pageSize) + 1 : 0;
  const end = Math.min(currentPage * pageSize, filteredJobs.length);
  document.getElementById('result-meta').textContent =
    `${filteredJobs.length} result${filteredJobs.length === 1 ? '' : 's'} matched, showing ${start}-${end}`;
  document.getElementById('page-meta').textContent = `Page ${currentPage} of ${totalPages}`;
  document.getElementById('prev-page').disabled = currentPage <= 1;
  document.getElementById('next-page').disabled = currentPage >= totalPages;
}

function renderTable(jobs) {
  const tbody = document.getElementById('table-body');
  const empty = document.getElementById('empty-state');
  tbody.replaceChildren();
  empty.hidden = jobs.length > 0;

  const pageJobs = jobs.slice((currentPage - 1) * pageSize, currentPage * pageSize);
  pageJobs.forEach(job => {
    const tr = document.createElement('tr');
    const classes = [];
    if (job.applied) classes.push('applied');
    if (job.application_status === 'Interview') classes.push('interview');
    if (job.application_status === 'Rejected') classes.push('rejected');
    if (job.relevance === '*** Strong') classes.push('strong');
    tr.className = classes.join(' ');

    tr.appendChild(textCell(job.company));
    tr.appendChild(textCell(job.job_id));
    tr.appendChild(textCell(job.title, 'title'));
    tr.appendChild(textCell(job.location || 'Not listed', job.location ? '' : 'muted'));

    const relCell = document.createElement('td');
    relCell.appendChild(makeSelect(relOptions, job.relevance || '- Skip', value => setRelevance(job.job_id, value)));
    tr.appendChild(relCell);

    const appCell = document.createElement('td');
    appCell.appendChild(makeSelect(appStatuses, job.application_status || 'Not Applied', value => setStatus(job.job_id, value)));
    tr.appendChild(appCell);

    tr.appendChild(textCell(job.date_posted || 'Not listed', job.date_posted ? '' : 'muted'));
    const todayCell = document.createElement('td');
    const todayChip = el('span', job.posted_today ? 'chip today' : 'chip no');
    todayChip.textContent = job.posted_today ? 'Today' : 'No';
    todayCell.appendChild(todayChip);
    tr.appendChild(todayCell);
    tr.appendChild(textCell(job.date_found));

    const linkCell = document.createElement('td');
    if (job.apply_url && /^https?:\\/\\//i.test(job.apply_url)) {
      const link = el('a', 'apply-link');
      link.href = job.apply_url;
      link.target = '_blank';
      link.rel = 'noopener noreferrer';
      link.textContent = 'Apply';
      linkCell.appendChild(link);
    }
    tr.appendChild(linkCell);

    const actionCell = el('td', 'row-actions');
    const button = el('button', 'primary');
    button.type = 'button';
    button.textContent = job.applied ? 'Applied' : 'Mark Applied';
    button.disabled = !!job.applied;
    button.addEventListener('click', () => markApplied(job.job_id));
    actionCell.appendChild(button);
    tr.appendChild(actionCell);

    tbody.appendChild(tr);
  });
}

function scheduleLoad() {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(loadJobs, 180);
}

function scheduleClientFilter() {
  window.clearTimeout(searchTimer);
  searchTimer = window.setTimeout(() => {
    currentPage = 1;
    applyClientFilters();
  }, 120);
}

async function postJson(url, payload) {
  await fetch(url, {
    method: 'POST',
    headers: {'Content-Type': 'application/json'},
    body: JSON.stringify(payload),
  });
}

async function markApplied(jobId) {
  await postJson('/api/mark_applied', {job_id: jobId});
  await loadJobs();
}

async function setRelevance(jobId, relevance) {
  await postJson('/api/set_relevance', {job_id: jobId, relevance});
  await loadJobs();
}

async function setStatus(jobId, status) {
  await postJson('/api/set_status', {job_id: jobId, status});
  await loadJobs();
}

function resetFilters() {
  document.getElementById('f-keyword').value = '';
  document.getElementById('f-company').value = '';
  document.getElementById('f-location').value = '';
  document.getElementById('f-app-status').value = '';
  document.getElementById('f-posted-date').value = '';
  document.getElementById('page-size').value = '25';
  pageSize = 25;
  currentPage = 1;
  loadJobs();
}

document.getElementById('f-keyword').addEventListener('input', scheduleClientFilter);
document.getElementById('f-location').addEventListener('input', scheduleLoad);
['f-company','f-app-status'].forEach(id => document.getElementById(id).addEventListener('change', loadJobs));
document.getElementById('f-posted-date').addEventListener('change', () => {
  currentPage = 1;
  applyClientFilters();
});
document.getElementById('prev-page').addEventListener('click', () => {
  currentPage = Math.max(1, currentPage - 1);
  renderTable(filteredJobs);
  renderPagination();
  window.scrollTo({top: 0, behavior: 'smooth'});
});
document.getElementById('next-page').addEventListener('click', () => {
  currentPage += 1;
  renderTable(filteredJobs);
  renderPagination();
  window.scrollTo({top: 0, behavior: 'smooth'});
});
document.getElementById('page-size').addEventListener('change', event => {
  pageSize = Number(event.target.value) || 25;
  currentPage = 1;
  renderTable(filteredJobs);
  renderPagination();
});
document.getElementById('reset-btn').addEventListener('click', resetFilters);

loadOptions().then(loadJobs);
</script>
</body>
</html>
"""

    @app.route("/")
    def index():
        return render_template_string(HTML)

    @app.route("/api/jobs")
    def api_jobs():
        jobs = _filter_jobs(_db, dict(request.args))
        return jsonify({"jobs": jobs, "stats": _dashboard_stats(jobs)})

    @app.route("/api/filter_options")
    def api_filter_options():
        return jsonify({
            "companies": _unique_options(_db, "company"),
        })

    @app.route("/api/mark_applied", methods=["POST"])
    def api_mark_applied():
        data = request.get_json() or {}
        job_id = data.get("job_id", "")
        mark_applied(_db, job_id)
        save_tracker_db(_db)
        build_xlsx(_db)
        return jsonify({"ok": True})

    @app.route("/api/set_relevance", methods=["POST"])
    def api_set_relevance():
        data = request.get_json() or {}
        set_relevance(_db, data.get("job_id", ""), data.get("relevance", ""))
        save_tracker_db(_db)
        build_xlsx(_db)
        return jsonify({"ok": True})

    @app.route("/api/set_status", methods=["POST"])
    def api_set_status():
        data = request.get_json() or {}
        set_status(_db, data.get("job_id", ""), data.get("status", ""))
        save_tracker_db(_db)
        build_xlsx(_db)
        return jsonify({"ok": True})

    return app


def main():
    parser = argparse.ArgumentParser(description="Fortune 100 Job Tracker")
    parser.add_argument("--update", action="store_true", help="Ingest today's filtered jobs, rebuild Excel")
    parser.add_argument("--mark-applied", metavar="JOB_ID", help="Mark a job as applied")
    parser.add_argument("--set-relevance", nargs=2, metavar=("JOB_ID", "RELEVANCE"))
    parser.add_argument("--set-status", nargs=2, metavar=("JOB_ID", "STATUS"))
    parser.add_argument("--serve", action="store_true", help="Start Flask web UI")
    parser.add_argument("--host", default="127.0.0.1", help="Host for --serve")
    parser.add_argument("--port", default=5000, type=int, help="Port for --serve")
    parser.add_argument("--date", default=None, help="Date to ingest (YYYY-MM-DD), defaults to today")
    args = parser.parse_args()

    db = load_tracker_db()
    profile = load_profile()

    if args.update:
        added = ingest_filtered(db, profile, args.date)
        save_tracker_db(db)
        build_xlsx(db)
        print(f"[job_tracker] Added {added} new jobs. Total in tracker: {len(db)}")

    elif args.mark_applied:
        mark_applied(db, args.mark_applied)
        save_tracker_db(db)
        build_xlsx(db)

    elif args.set_relevance:
        set_relevance(db, args.set_relevance[0], args.set_relevance[1])
        save_tracker_db(db)
        build_xlsx(db)

    elif args.set_status:
        set_status(db, args.set_status[0], args.set_status[1])
        save_tracker_db(db)
        build_xlsx(db)

    elif args.serve:
        flask_app = build_flask_app(db)
        print(f"[job_tracker] Web UI at http://{args.host}:{args.port}")
        flask_app.run(host=args.host, port=args.port, debug=False)

    else:
        parser.print_help()


if __name__ == "__main__":
    main()

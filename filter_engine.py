"""
Dedup + filter engine.
Loads today's raw data, deduplicates against 30-day history (SQLite),
applies optional filters, and writes filtered JSON + XLSX output.

Usage:
    python filter_engine.py
    python filter_engine.py --date 2025-05-14
    python filter_engine.py --industry "Health Care" --location "New York" --keyword "engineer"
"""
import argparse
import json
import os
import sqlite3
from datetime import date, datetime, timedelta

import pandas as pd

from role_filter import (
    is_software_computing_informatics_job,
    looks_like_exact_job_url,
    looks_like_job_title,
)
from scraper_engine import is_us_location

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DB_PATH = os.path.join(BASE_DIR, "data", "jobs_history.db")
RAW_DIR = os.path.join(BASE_DIR, "data", "raw")
FILTERED_DIR = os.path.join(BASE_DIR, "data", "filtered")
REGISTRY_FILE = os.path.join(BASE_DIR, "mcps", "registry.json")
PROFILE_FILE = os.path.join(BASE_DIR, "profile.json")


def is_posted_today(date_posted: str, date_str: str) -> bool:
    text = str(date_posted or "").strip()
    if not text:
        return False
    formats = ("%Y-%m-%d", "%B %d, %Y", "%b %d, %Y", "%B %d, %y", "%b %d, %y")
    for fmt in formats:
        try:
            return datetime.strptime(text[:10] if fmt == "%Y-%m-%d" else text, fmt).strftime("%Y-%m-%d") == date_str
        except ValueError:
            continue
    return text.startswith(date_str)


def get_db() -> sqlite3.Connection:
    os.makedirs(os.path.dirname(DB_PATH), exist_ok=True)
    conn = sqlite3.connect(DB_PATH)
    conn.execute("""
        CREATE TABLE IF NOT EXISTS seen_jobs (
            job_id   TEXT PRIMARY KEY,
            company  TEXT,
            first_seen DATE,
            last_seen  DATE
        )
    """)
    conn.commit()
    return conn


def load_registry() -> dict:
    with open(REGISTRY_FILE) as f:
        return json.load(f)


def load_profile() -> dict:
    if os.path.exists(PROFILE_FILE):
        with open(PROFILE_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {}


def role_terms_from_profile(profile: dict, role: str = "") -> list[str]:
    if role:
        return [role]
    configured_terms = [
        str(t)
        for key in ("target_titles", "keywords")
        for t in profile.get(key, [])
        if str(t).strip()
    ]
    return configured_terms


def matches_role(job: dict, role_terms: list[str]) -> bool:
    return is_software_computing_informatics_job(job, role_terms)


def load_raw_jobs(
    date_str: str,
    registry: dict,
    industry_filter: str,
    location_filter: str,
    keyword_filter: str,
    role_terms: list[str] | None,
    require_exact_links: bool,
) -> list[dict]:
    raw_date_dir = os.path.join(RAW_DIR, date_str)
    if not os.path.isdir(raw_date_dir):
        return []

    jobs = []
    for mcp_name, info in registry.items():
        raw_file = os.path.join(raw_date_dir, f"{mcp_name}.json")
        if not os.path.exists(raw_file):
            continue

        # Industry filter
        if industry_filter:
            if industry_filter.lower() not in info.get("industry", "").lower():
                continue

        with open(raw_file, encoding="utf-8") as f:
            try:
                raw = json.load(f)
            except json.JSONDecodeError:
                continue

        if not isinstance(raw, list):
            continue

        for j in raw:
            if not isinstance(j, dict) or not j.get("job_id"):
                continue
            if not looks_like_job_title(j.get("title", "")):
                continue
            if require_exact_links and not looks_like_exact_job_url(j.get("apply_url", "")):
                continue
            if not is_us_location(j.get("location", "")) and not is_us_location(j.get("apply_url", "")):
                continue
            if role_terms is not None and not matches_role(j, role_terms):
                continue

            # Location filter
            if location_filter:
                if location_filter.lower() not in j.get("location", "").lower():
                    continue

            # Keyword filter
            if keyword_filter:
                haystack = (j.get("title", "") + " " + j.get("description_snippet", "")).lower()
                if keyword_filter.lower() not in haystack:
                    continue

            j["_mcp_name"] = mcp_name
            j["_company"] = info["company"]
            j["_industry"] = info["industry"]
            j["_rank"] = info.get("rank", 0)
            j["_state"] = info.get("state", "")
            j["_posted_today"] = is_posted_today(j.get("date_posted", ""), date_str)
            jobs.append(j)

    return jobs


def dedup_jobs(jobs: list[dict], conn: sqlite3.Connection, today: str) -> tuple[list[dict], int]:
    cutoff = (datetime.strptime(today, "%Y-%m-%d") - timedelta(days=30)).strftime("%Y-%m-%d")

    seen_ids = set(
        row[0] for row in conn.execute(
            "SELECT job_id FROM seen_jobs WHERE last_seen >= ?", (cutoff,)
        )
    )

    net_new_ids = set()
    net_new = []
    for j in jobs:
        jid = j["job_id"]
        if jid not in seen_ids:
            net_new_ids.add(jid)
            net_new.append(j)

    # Upsert all current jobs into history
    all_ids = {j["job_id"]: j.get("_company", "") for j in jobs}
    for jid, company in all_ids.items():
        conn.execute("""
            INSERT INTO seen_jobs (job_id, company, first_seen, last_seen)
            VALUES (?, ?, ?, ?)
            ON CONFLICT(job_id) DO UPDATE SET last_seen=excluded.last_seen
        """, (jid, company, today, today))
    conn.commit()

    for j in jobs:
        j["_is_net_new"] = j["job_id"] in net_new_ids

    duplicates_removed = len(jobs) - len(net_new)
    return net_new, duplicates_removed


def save_filtered(jobs: list[dict], date_str: str):
    os.makedirs(FILTERED_DIR, exist_ok=True)
    json_path = os.path.join(FILTERED_DIR, f"{date_str}_filtered.json")
    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(jobs, f, indent=2)

    if not jobs:
        return json_path, None

    rows = []
    for j in jobs:
        rows.append({
            "Date Found": date_str,
            "Company": j.get("_company", ""),
            "Rank": j.get("_rank", ""),
            "Industry": j.get("_industry", ""),
            "Job Title": j.get("title", ""),
            "Location": j.get("location", ""),
            "Department": j.get("department", ""),
            "Date Posted": j.get("date_posted", ""),
            "Posted Today": j.get("_posted_today", ""),
            "Apply URL": j.get("apply_url", ""),
            "Job ID": j.get("job_id", ""),
            "Description": j.get("description_snippet", ""),
        })

    df = pd.DataFrame(rows)
    xlsx_path = os.path.join(FILTERED_DIR, f"{date_str}_filtered.xlsx")
    df.to_excel(xlsx_path, index=False)
    return json_path, xlsx_path


def main():
    parser = argparse.ArgumentParser(description="Fortune 100 dedup + filter engine")
    parser.add_argument("--date", default=datetime.now().strftime("%Y-%m-%d"), help="Date to process (YYYY-MM-DD)")
    parser.add_argument("--fortune100", action="store_true", default=True, help="Process all 100 (default)")
    parser.add_argument("--industry", default="", help='Filter by industry e.g. "Health Care"')
    parser.add_argument("--location", default="", help='Filter by location e.g. "New York"')
    parser.add_argument("--keyword", default="", help='Filter by keyword e.g. "engineer"')
    parser.add_argument("--role", default="", help='Specific role title e.g. "Software Engineer"')
    parser.add_argument("--target-roles-only", action="store_true", help="Restrict to software/data/IT target roles")
    parser.add_argument("--allow-generic-links", action="store_true", help="Allow jobs whose link is not an exact job URL")
    args = parser.parse_args()

    registry = load_registry()
    profile = load_profile()
    role_terms = role_terms_from_profile(profile, args.role) if args.target_roles_only else None
    conn = get_db()

    raw_jobs = load_raw_jobs(
        args.date,
        registry,
        args.industry,
        args.location,
        args.keyword,
        role_terms,
        require_exact_links=not args.allow_generic_links,
    )
    net_new, dupes = dedup_jobs(raw_jobs, conn, args.date)
    conn.close()

    json_path, xlsx_path = save_filtered(raw_jobs, args.date)

    print(f"Matched today: {len(raw_jobs):,} | Already seen: {dupes:,} | Net new: {len(net_new):,}")
    print(f"  JSON  -> {json_path}")
    if xlsx_path:
        print(f"  Excel -> {xlsx_path}")
    return net_new


if __name__ == "__main__":
    main()

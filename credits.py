"""
Credit tracker — 1 credit = 1 net-new filtered job per team member's assigned companies.
Usage:
    python credits.py
    python credits.py --date 2025-05-14
"""
import argparse
import json
import os
from datetime import datetime

import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEAM_FILE = os.path.join(BASE_DIR, "team_assignments.json")
FILTERED_DIR = os.path.join(BASE_DIR, "data", "filtered")
CREDITS_DIR = os.path.join(BASE_DIR, "credits")
LEADERBOARD_FILE = os.path.join(CREDITS_DIR, "leaderboard.json")


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_team() -> list[dict]:
    with open(TEAM_FILE) as f:
        return json.load(f)["team_members"]


def load_leaderboard() -> dict:
    if os.path.exists(LEADERBOARD_FILE):
        with open(LEADERBOARD_FILE) as f:
            return json.load(f)
    return {}


def save_leaderboard(lb: dict):
    os.makedirs(CREDITS_DIR, exist_ok=True)
    with open(LEADERBOARD_FILE, "w") as f:
        json.dump(lb, f, indent=2)


def load_filtered_jobs(date_str: str) -> list[dict]:
    path = os.path.join(FILTERED_DIR, f"{date_str}_filtered.json")
    if not os.path.exists(path):
        return []
    with open(path, encoding="utf-8") as f:
        return json.load(f)


def compute_credits(team: list[dict], jobs: list[dict], date_str: str, leaderboard: dict) -> list[dict]:
    # Build mcp_name -> job count
    jobs_by_company: dict[str, int] = {}
    for j in jobs:
        if j.get("_is_net_new") is False:
            continue
        mcp = j.get("_mcp_name", "")
        jobs_by_company[mcp] = jobs_by_company.get(mcp, 0) + 1

    rows = []
    for member in team:
        name = member["name"]
        companies = member["companies"]
        total_found = sum(jobs_by_company.get(c, 0) for c in companies)
        net_new = total_found  # filtered file is already net-new
        credits_today = net_new

        prior = leaderboard.get(name, {}).get("running_total", 0)
        running_total = prior + credits_today
        leaderboard[name] = {
            "running_total": running_total,
            "last_updated": date_str,
            "email": member.get("email", ""),
        }
        rows.append({
            "Team Member": name,
            "Companies Owned": ", ".join(companies[:5]) + ("..." if len(companies) > 5 else ""),
            "Jobs Found Today": total_found,
            "Net New": net_new,
            "Credits Earned": credits_today,
            "Running Total": running_total,
        })

    # Sort by credits earned desc
    rows.sort(key=lambda r: r["Credits Earned"], reverse=True)
    return rows


def write_credits_xlsx(rows: list[dict], date_str: str):
    os.makedirs(CREDITS_DIR, exist_ok=True)
    path = os.path.join(CREDITS_DIR, f"credits_{date_str}.xlsx")
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Credits"

    headers = list(rows[0].keys()) if rows else []
    ws.append(headers)

    header_fill = PatternFill("solid", fgColor="1F4E79")
    header_font = Font(color="FFFFFF", bold=True)
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")

    gold_fill = PatternFill("solid", fgColor="FFD700")
    for i, row in enumerate(rows, start=2):
        ws.append(list(row.values()))
        if i == 2:  # Top earner
            for cell in ws[i]:
                cell.fill = gold_fill
                cell.font = Font(bold=True)

    widths = [16, 55, 18, 10, 16, 14]
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    wb.save(path)
    return path


def main():
    parser = argparse.ArgumentParser(description="Fortune 100 credit tracker")
    parser.add_argument("--date", default=today_str(), help="Date to process (YYYY-MM-DD)")
    args = parser.parse_args()

    team = load_team()
    jobs = load_filtered_jobs(args.date)
    leaderboard = load_leaderboard()

    if not jobs:
        print(f"[credits] No filtered jobs found for {args.date} — run filter_engine.py first")

    rows = compute_credits(team, jobs, args.date, leaderboard)
    save_leaderboard(leaderboard)

    if rows:
        path = write_credits_xlsx(rows, args.date)
        print(f"[credits] Excel saved: {path}")
        print(f"[credits] Leaderboard updated: {LEADERBOARD_FILE}")
        print("\n  Leaderboard:")
        for r in rows:
            print(f"    {r['Team Member']:10s}  net_new={r['Net New']:5d}  running_total={r['Running Total']:6d}")
    else:
        print("[credits] No team members configured")

    return rows


if __name__ == "__main__":
    main()

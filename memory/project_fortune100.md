---
name: project-fortune100
description: Fortune 100 Daily Job Tracker system — full pipeline, file locations, and how to run it
metadata:
  type: project
---

Built a complete Fortune 100 Job Tracker in C:\Users\prati\Fortune 100.

**Why:** User wants to track job postings from all Fortune 100 companies daily with deduplication, relevance scoring, and an Excel/web dashboard.

**How to apply:** All core scripts are in the project root. Use these commands to run the system.

## Key commands
- Full daily pipeline: `python run_daily.py`
- Batch scrape only: `python batch_runner.py --run-now`
- Filter/dedup: `python filter_engine.py`
- Update tracker Excel: `python job_tracker.py --update`
- Web UI: `python job_tracker.py --serve` → http://localhost:5000
- Credits: `python credits.py`
- Regenerate all MCP servers: `python generate_mcps.py`

## File layout
- `mcps/` — 100 MCP server dirs (server.py each) + registry.json (ports 3100–3199)
- `scraper_engine.py` — shared ATS scraping logic (greenhouse/lever/workday/taleo/icims/default)
- `data/raw/YYYY-MM-DD/` — raw JSON per company per day
- `data/filtered/` — deduped net-new jobs (JSON + XLSX)
- `data/jobs_history.db` — SQLite 30-day dedup store
- `tracker/job_tracker.xlsx` — 5-sheet Excel: All Jobs, Applied Jobs, Strong Matches, Pipeline, Company Summary
- `tracker/tracker_db.json` — JSON backing store for tracker
- `credits/` — daily credit XLSX + leaderboard.json
- `profile.json` — relevance scoring profile (titles, keywords, locations)
- `team_assignments.json` — 5 team members, 20 companies each

## First run results (2026-05-14)
- 714 raw jobs scraped from 100 companies
- 672 jobs in tracker (42 filtered for missing job_id)
- 1 Strong match, 3 Partial matches (profile targets SE/DE/ML in NYC/Remote)
- Top companies: Amazon (10 jobs, score 13), UnitedHealth (75 jobs), Elevance (15 jobs)

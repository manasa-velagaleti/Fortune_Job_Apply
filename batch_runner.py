"""
Daily batch runner — scrapes all 100 companies and saves raw results.
Uses scraper_engine.py directly (no HTTP) for reliability.

Usage:
    python batch_runner.py            # starts scheduler (runs at 2:00 AM daily)
    python batch_runner.py --run-now  # runs immediately once
"""
import argparse
import asyncio
import json
import os
import sys
import time
from datetime import datetime, timezone

from scraper_engine import detect_ats, fetch_jobs

try:
    from apscheduler.schedulers.blocking import BlockingScheduler
    HAS_SCHEDULER = True
except ImportError:
    HAS_SCHEDULER = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REGISTRY_FILE = os.path.join(BASE_DIR, "mcps", "registry.json")
RAW_DIR = os.path.join(BASE_DIR, "data", "raw")
LOGS_DIR = os.path.join(BASE_DIR, "logs")
MAX_CONCURRENT = 20


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_registry() -> dict:
    with open(REGISTRY_FILE) as f:
        return json.load(f)


async def scrape_company(sem: asyncio.Semaphore, mcp_name: str, info: dict) -> dict:
    async with sem:
        t0 = time.time()
        careers_url = info["careers_url"]
        ats = detect_ats(careers_url)
        try:
            jobs = await fetch_jobs(careers_url, ats)
            status = "success"
            error = None
        except Exception as exc:
            jobs = []
            status = "error"
            error = str(exc)

        duration_ms = int((time.time() - t0) * 1000)
        return {
            "mcp_name": mcp_name,
            "info": info,
            "jobs": jobs,
            "log_entry": {
                "company": info["company"],
                "mcp_name": mcp_name,
                "status": status,
                "jobs_found": len(jobs),
                "duration_ms": duration_ms,
                "timestamp": now_iso(),
                **({"error": error} if error else {}),
            },
        }


async def run_batch(registry: dict, date_str: str) -> list[dict]:
    raw_date_dir = os.path.join(RAW_DIR, date_str)
    os.makedirs(raw_date_dir, exist_ok=True)
    os.makedirs(LOGS_DIR, exist_ok=True)

    sem = asyncio.Semaphore(MAX_CONCURRENT)
    tasks = [scrape_company(sem, name, info) for name, info in registry.items()]
    results = await asyncio.gather(*tasks)

    batch_log = []
    for r in results:
        # Save raw file
        raw_path = os.path.join(raw_date_dir, f"{r['mcp_name']}.json")
        with open(raw_path, "w", encoding="utf-8") as f:
            json.dump(r["jobs"], f, indent=2)
        batch_log.append(r["log_entry"])

    log_path = os.path.join(LOGS_DIR, f"batch_{date_str}.json")
    with open(log_path, "w", encoding="utf-8") as f:
        json.dump(batch_log, f, indent=2)

    return batch_log


def run_batch_sync() -> list[dict]:
    registry = load_registry()
    date_str = today_str()
    print(f"[batch_runner] Starting batch for {date_str} ({len(registry)} companies, max {MAX_CONCURRENT} concurrent) ...")
    log = asyncio.run(run_batch(registry, date_str))
    ok = sum(1 for e in log if e["status"] == "success")
    total_jobs = sum(e["jobs_found"] for e in log)
    errors = sum(1 for e in log if e["status"] == "error")
    print(f"[batch_runner] Done: {ok}/{len(log)} success | {total_jobs:,} jobs | {errors} errors")
    return log


def main():
    parser = argparse.ArgumentParser(description="Fortune 100 daily batch runner")
    parser.add_argument("--run-now", action="store_true", help="Run batch immediately")
    args = parser.parse_args()

    if args.run_now:
        run_batch_sync()
        return

    if not HAS_SCHEDULER:
        print("APScheduler not installed — run with --run-now")
        sys.exit(1)

    scheduler = BlockingScheduler()
    scheduler.add_job(run_batch_sync, "cron", hour=2, minute=0, id="daily_batch")
    print("[batch_runner] Scheduler started — runs at 2:00 AM daily. Ctrl+C to stop.")
    try:
        scheduler.start()
    except KeyboardInterrupt:
        scheduler.shutdown()


if __name__ == "__main__":
    main()

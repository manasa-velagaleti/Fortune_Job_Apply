"""
Orchestrator — runs the full Fortune 100 job tracker pipeline with one command.
Usage:
    python run_daily.py
    python run_daily.py --skip-servers   # don't start MCP servers
    python run_daily.py --skip-batch     # skip the batch scrape
"""
import argparse
import json
import os
import subprocess
import sys
import time
from datetime import datetime

try:
    from rich.console import Console
    from rich.panel import Panel
    from rich.table import Table
    from rich import box
    HAS_RICH = True
except ImportError:
    HAS_RICH = False

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
REGISTRY_FILE = os.path.join(BASE_DIR, "mcps", "registry.json")
LOGS_DIR = os.path.join(BASE_DIR, "logs")
MCPS_DIR = os.path.join(BASE_DIR, "mcps")
PYTHON = sys.executable

console = Console() if HAS_RICH else None


def today_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def log(msg: str):
    if HAS_RICH:
        console.print(f"[cyan]{msg}[/cyan]")
    else:
        print(msg)


def run_step(label: str, cmd: list[str]) -> int:
    log(f"\n[Step] {label}")
    result = subprocess.run(cmd, capture_output=False)
    return result.returncode


def start_mcp_servers(registry: dict, skip: bool) -> tuple[int, int]:
    if skip:
        log("[servers] Skipping MCP server startup.")
        return 0, len(registry)

    started = 0
    failed = 0
    log(f"[servers] Starting {len(registry)} MCP servers ...")

    for mcp_name, info in registry.items():
        server_path = os.path.join(MCPS_DIR, mcp_name, "server.py")
        if not os.path.exists(server_path):
            failed += 1
            continue
        try:
            # Start server in background (stdio mode — they don't bind a port normally,
            # so we just ensure the process is available via subprocess pipes in production)
            # In this demo setup they run as background processes
            subprocess.Popen(
                [PYTHON, server_path],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == "win32" else 0,
            )
            started += 1
        except Exception:
            failed += 1

    log(f"[servers] Started: {started} | Failed: {failed}")
    return started, failed


def load_batch_log(date_str: str) -> list[dict]:
    log_path = os.path.join(LOGS_DIR, f"batch_{date_str}.json")
    if os.path.exists(log_path):
        with open(log_path, encoding="utf-8") as f:
            return json.load(f)
    return []


def load_filtered_summary(date_str: str) -> tuple[int, int, int]:
    """Returns (raw_count, net_new_count, dupes_count) — parsed from filtered JSON."""
    import json, os
    filtered_path = os.path.join(BASE_DIR, "data", "filtered", f"{date_str}_filtered.json")
    if not os.path.exists(filtered_path):
        return 0, 0, 0
    with open(filtered_path, encoding="utf-8") as f:
        jobs = json.load(f)
    net_new = len(jobs)

    raw_dir = os.path.join(BASE_DIR, "data", "raw", date_str)
    raw_total = 0
    if os.path.isdir(raw_dir):
        for fname in os.listdir(raw_dir):
            try:
                with open(os.path.join(raw_dir, fname), encoding="utf-8") as f2:
                    raw_jobs = json.load(f2)
                    if isinstance(raw_jobs, list):
                        raw_total += len(raw_jobs)
            except Exception:
                pass
    dupes = raw_total - net_new
    return raw_total, net_new, max(dupes, 0)


def load_tracker_summary() -> dict:
    tracker_db_path = os.path.join(BASE_DIR, "tracker", "tracker_db.json")
    if not os.path.exists(tracker_db_path):
        return {}
    with open(tracker_db_path, encoding="utf-8") as f:
        db = json.load(f)

    from job_tracker import RELEVANCE_STRONG
    strong = sum(1 for j in db.values() if j.get("relevance") == RELEVANCE_STRONG)
    closed = sum(1 for j in db.values() if j.get("job_status") == "Closed")
    return {"strong": strong, "closed": closed, "total": len(db)}


def load_credits_summary(date_str: str) -> int:
    credits_path = os.path.join(BASE_DIR, "credits", f"credits_{date_str}.xlsx")
    leaderboard_path = os.path.join(BASE_DIR, "credits", "leaderboard.json")
    if os.path.exists(leaderboard_path):
        with open(leaderboard_path) as f:
            lb = json.load(f)
        return sum(v.get("running_total", 0) for v in lb.values())
    return 0


def print_rich_summary(date_str: str, servers_started: int, batch_log: list, raw_total: int, net_new: int, dupes: int, tracker: dict, errors: int):
    if not HAS_RICH:
        print("\n" + "="*44)
        print(f"  Fortune 100 Job Tracker — Daily Report")
        print(f"  {datetime.now().strftime('%B %d, %Y')}")
        print("="*44)
        print(f"  Companies scraped:      {len(batch_log) - errors} / {len(batch_log)}")
        print(f"  Raw jobs pulled:        {raw_total:,}")
        print(f"  Duplicates removed:     {dupes:,}")
        print(f"  Net new jobs:           {net_new:,}")
        print(f"  Strong matches (***):   {tracker.get('strong', 0)}")
        print(f"  Jobs now closed:        {tracker.get('closed', 0)}")
        print(f"  Errors:                 {errors}")
        print("="*44)
        print(f"  Tracker: tracker/job_tracker.xlsx")
        print(f"  Web UI:  http://localhost:5000")
        print("="*44)
        return

    table = Table(box=box.SIMPLE, show_header=False, padding=(0, 2))
    table.add_column(style="bold cyan", no_wrap=True)
    table.add_column(style="bold white", justify="right")

    table.add_row("Companies scraped", f"{len(batch_log) - errors} / {len(batch_log)}")
    table.add_row("Raw jobs pulled", f"{raw_total:,}")
    table.add_row("Duplicates removed", f"{dupes:,}")
    table.add_row("Net new jobs", f"[green]{net_new:,}[/green]")
    table.add_row("Strong matches (***)", f"[yellow]{tracker.get('strong', 0)}[/yellow]")
    table.add_row("Jobs now closed", str(tracker.get("closed", 0)))
    table.add_row("Credits awarded today", f"[green]{net_new:,}[/green]")
    table.add_row("Errors", f"[red]{errors}[/red]" if errors else "0")
    table.add_row("", "")
    table.add_row("Tracker", "tracker/job_tracker.xlsx")
    table.add_row("Web UI", "http://localhost:5000")

    panel = Panel(
        table,
        title=f"[bold blue]Fortune 100 Job Tracker — Daily Report[/bold blue]  [dim]{datetime.now().strftime('%B %d, %Y')}[/dim]",
        border_style="blue",
        padding=(1, 2),
    )
    console.print(panel)

    if errors:
        console.print(f"[dim]  See: logs/batch_{date_str}.json for error details[/dim]")


def main():
    parser = argparse.ArgumentParser(description="Fortune 100 daily orchestrator")
    parser.add_argument("--skip-servers", action="store_true")
    parser.add_argument("--skip-batch", action="store_true")
    args = parser.parse_args()

    date_str = today_str()
    log(f"[run_daily] Starting pipeline for {date_str}")

    # Load registry
    with open(REGISTRY_FILE) as f:
        registry = json.load(f)

    # Step 1: Start MCP servers
    started, srv_failed = start_mcp_servers(registry, args.skip_servers)
    if not args.skip_servers:
        time.sleep(2)  # brief warmup

    # Step 2: Batch runner
    if not args.skip_batch:
        run_step("Batch Runner", [PYTHON, os.path.join(BASE_DIR, "batch_runner.py"), "--run-now"])
    else:
        log("[batch] Skipping batch runner.")

    # Step 3: Filter engine
    run_step("Filter Engine", [PYTHON, os.path.join(BASE_DIR, "filter_engine.py")])

    # Step 4: Job Tracker update
    run_step("Job Tracker", [PYTHON, os.path.join(BASE_DIR, "job_tracker.py"), "--update"])

    # Step 5: Credits
    run_step("Credits", [PYTHON, os.path.join(BASE_DIR, "credits.py")])

    # Summary
    batch_log = load_batch_log(date_str)
    raw_total, net_new, dupes = load_filtered_summary(date_str)
    tracker = load_tracker_summary()
    errors = sum(1 for e in batch_log if e.get("status") == "error")

    print_rich_summary(date_str, started, batch_log, raw_total, net_new, dupes, tracker, errors)


if __name__ == "__main__":
    main()

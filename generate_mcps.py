"""Generates MCP server files and registry.json from a Fortune company build list."""
import argparse
import json
import os
import sys

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DEFAULT_DATA_FILE = os.path.join(BASE_DIR, "fortune10_mcp_build_list.json")
FULL_DATA_FILE = os.path.join(BASE_DIR, "fortune100_mcp_build_list.json")
MCPS_DIR = os.path.join(BASE_DIR, "mcps")
START_PORT = 3100


def detect_ats(url: str) -> str:
    u = url.lower()
    if "amazon.jobs" in u:
        return "amazon"
    if "greenhouse.io" in u:
        return "greenhouse"
    if "lever.co" in u:
        return "lever"
    if "myworkdayjobs.com" in u:
        return "workday"
    if "taleo.net" in u:
        return "taleo"
    if "icims.com" in u:
        return "icims"
    return "default"


def server_template(company: dict, port: int, ats: str) -> str:
    cn = company["company"]
    mcp = company["mcp_name"]
    url = company["careers_url"]
    industry = company["industry"]

    # Use two levels up so the import works from mcps/{mcp_name}/server.py
    return f'''\
"""MCP Server for {cn} (rank {company["rank"]}) — port {port}"""
import asyncio
import json
import sys
import os

# Allow importing scraper_engine from project root
sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", ".."))
from scraper_engine import fetch_jobs, check_job_live, detect_ats

from datetime import datetime, timezone
from mcp.server import Server
from mcp.server.stdio import stdio_server
from mcp.types import TextContent, Tool

COMPANY = "{cn}"
MCP_NAME = "{mcp}"
INDUSTRY = "{industry}"
CAREERS_URL = "{url}"
PORT = {port}
ATS_TYPE = "{ats}"

app = Server(MCP_NAME)

_job_cache: list = []
_cache_ts: datetime | None = None
CACHE_TTL = 3600


def _now() -> str:
    return datetime.now(timezone.utc).isoformat()


@app.list_tools()
async def list_tools() -> list[Tool]:
    return [
        Tool(
            name="get_jobs",
            description=f"Fetch live job postings from {{COMPANY}}",
            inputSchema={{
                "type": "object",
                "properties": {{
                    "keyword": {{"type": "string"}},
                    "location": {{"type": "string"}},
                }},
                "required": [],
            }},
        ),
        Tool(
            name="get_job_status",
            description=f"Check if a {{COMPANY}} job posting is still live",
            inputSchema={{
                "type": "object",
                "properties": {{"job_id": {{"type": "string"}}}},
                "required": ["job_id"],
            }},
        ),
    ]


@app.call_tool()
async def call_tool(name: str, arguments: dict) -> list[TextContent]:
    global _job_cache, _cache_ts

    if name == "get_jobs":
        keyword = (arguments.get("keyword") or "").lower()
        location = (arguments.get("location") or "").lower()
        try:
            now = datetime.now(timezone.utc)
            if not _cache_ts or (now - _cache_ts).total_seconds() > CACHE_TTL:
                _job_cache = await fetch_jobs(CAREERS_URL, ATS_TYPE)
                _cache_ts = now
            jobs = _job_cache
            if keyword:
                jobs = [j for j in jobs if keyword in (j.get("title","") + j.get("description_snippet","")).lower()]
            if location:
                jobs = [j for j in jobs if location in j.get("location","").lower()]
            return [TextContent(type="text", text=json.dumps(jobs, indent=2))]
        except Exception as exc:
            err = {{"error": "portal_unavailable", "company": COMPANY, "timestamp": _now(), "retry_after": 3600, "detail": str(exc)}}
            return [TextContent(type="text", text=json.dumps(err))]

    elif name == "get_job_status":
        job_id = arguments.get("job_id", "")
        status = await check_job_live(job_id)
        return [TextContent(type="text", text=json.dumps({{"job_id": job_id, "status": status, "checked_at": _now()}}))]

    return [TextContent(type="text", text=json.dumps({{"error": "unknown_tool"}}))]


async def main():
    async with stdio_server() as (r, w):
        await app.run(r, w, app.create_initialization_options())


if __name__ == "__main__":
    asyncio.run(main())
'''


def generate_registry(companies: list[dict]) -> dict:
    return {
        co["mcp_name"]: {
            "port": START_PORT + i,
            "careers_url": co["careers_url"],
            "company": co["company"],
            "industry": co["industry"],
            "rank": co["rank"],
            "state": co["state"],
        }
        for i, co in enumerate(companies)
    }


def main():
    parser = argparse.ArgumentParser(description="Generate MCP servers and registry from a company build list")
    parser.add_argument(
        "--data-file",
        default=DEFAULT_DATA_FILE,
        help="Path to build-list JSON. Defaults to fortune10_mcp_build_list.json.",
    )
    parser.add_argument(
        "--fortune100",
        action="store_true",
        help="Use fortune100_mcp_build_list.json instead of the top 10 list.",
    )
    args = parser.parse_args()

    data_file = FULL_DATA_FILE if args.fortune100 else args.data_file
    with open(data_file, encoding="utf-8") as f:
        data = json.load(f)
    companies = data["companies"]

    registry = generate_registry(companies)
    os.makedirs(MCPS_DIR, exist_ok=True)
    with open(os.path.join(MCPS_DIR, "registry.json"), "w") as f:
        json.dump(registry, f, indent=2)
    print(f"[OK] registry.json written ({len(registry)} entries)")

    for i, co in enumerate(companies):
        port = START_PORT + i
        ats = detect_ats(co["careers_url"])
        server_dir = os.path.join(MCPS_DIR, co["mcp_name"])
        os.makedirs(server_dir, exist_ok=True)
        code = server_template(co, port, ats)
        with open(os.path.join(server_dir, "server.py"), "w", encoding="utf-8") as f:
            f.write(code)
        init = os.path.join(server_dir, "__init__.py")
        if not os.path.exists(init):
            open(init, "w").close()
        print(f"  [{i+1:3d}/{len(companies)}] {co['mcp_name']:40s} port={port}  ats={ats}")

    print(f"\n[OK] Generated {len(companies)} MCP servers under mcps/")


if __name__ == "__main__":
    main()

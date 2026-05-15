"""
Shared scraping engine — ATS detection + job fetching for all companies.
Used by both batch_runner.py (direct import) and the MCP server modules.
"""
import asyncio
import re
from datetime import datetime, timezone
from urllib.parse import urljoin, urlparse

import httpx
from bs4 import BeautifulSoup

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36",
    "Accept": "application/json, text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "en-US,en;q=0.9",
}

TIMEOUT = 20
MAX_JOBS = 150


def now_iso() -> str:
    return datetime.now(timezone.utc).isoformat()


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


def _slug(url: str) -> str:
    parts = urlparse(url).path.strip("/").split("/")
    return parts[-1] if parts else ""


NON_JOB_TITLE_PATTERNS = (
    "blog", "saved jobs", "bookmarked", "talent community", "job seeker resources",
    "how we hire", "office locations", "terms", "privacy", "applicant rights",
    "benefits", "culture", "early careers", "students", "military", "events",
    "join our", "life at", "career areas", "stores and clubs",
)

JOB_URL_PATTERNS = (
    "/job/", "/jobs/", "/jobdetail", "/job-detail", "/jobsearch/", "/search-jobs/",
    "/careers/job", "/position/", "/posting/", "/req/", "/requisition/",
)

NON_JOB_URL_PATTERNS = (
    "/category/", "/categories/", "/career-areas/", "/resources/", "/saved-jobs",
    "/job-seeker-resources/", "/search-results", "/search?", "/events/",
)


def _clean_text(value: object) -> str:
    text = BeautifulSoup(str(value or ""), "lxml").get_text(" ", strip=True)
    return re.sub(r"\s+", " ", text).strip()


def _first_value(source: dict, keys: tuple[str, ...]) -> str:
    for key in keys:
        value = source.get(key)
        if value:
            return str(value)
    return ""


def _best_apply_url(job: dict, careers_url: str) -> str:
    url = _first_value(job, (
        "url_next_step", "absolute_url", "hostedUrl", "hosted_url", "apply_url", "applyUrl",
        "job_url", "jobUrl", "url", "postingUrl", "posting_url",
        "canonicalPositionUrl", "canonical_url", "externalPath", "job_path",
        "jobPath", "path",
    ))
    return urljoin(careers_url.rstrip("/") + "/", url) if url else ""


def _job_identity(job: dict, apply_url: str) -> str:
    return str(job.get("id") or job.get("job_id") or job.get("req_id") or job.get("requisitionId") or apply_url)


def _looks_like_exact_job_url(url: str) -> bool:
    if not url.startswith("http"):
        return False
    parsed = urlparse(url)
    path = parsed.path.lower().rstrip("/")
    if any(pattern in path for pattern in NON_JOB_URL_PATTERNS):
        return False
    if not path or path in ("", "/", "/careers", "/jobs", "/search", "/search-jobs"):
        return False
    if any(pattern in path for pattern in JOB_URL_PATTERNS):
        return True
    return bool(re.search(r"(\d{4,}|req|requisition|jobid|job_id)", path))


def _looks_like_job_title(title: str) -> bool:
    cleaned = title.lower().strip()
    if len(cleaned) < 4:
        return False
    if re.match(r"^\d+\s*[a-z ].*\bjobs?\b$", cleaned):
        return False
    if any(pattern in cleaned for pattern in NON_JOB_TITLE_PATTERNS):
        return False
    return True


def _normalize_job(job: dict, careers_url: str) -> dict | None:
    title = _clean_text(job.get("title") or job.get("name") or job.get("text") or job.get("jobtitle"))
    apply_url = _best_apply_url(job, careers_url)
    if not _looks_like_job_title(title) or not _looks_like_exact_job_url(apply_url):
        return None

    location = job.get("location", "")
    if isinstance(location, dict):
        location = location.get("name") or location.get("city") or location.get("descriptor") or ""

    department = job.get("department") or job.get("team") or job.get("joblevel") or ""
    if isinstance(department, dict):
        department = department.get("name") or department.get("title") or department.get("label") or department.get("descriptor") or ""

    description = job.get("description_snippet") or job.get("descriptionPlain") or job.get("description") or job.get("content") or job.get("jobad") or job.get("snippet") or ""
    return {
        "job_id": _job_identity(job, apply_url),
        "title": title[:160],
        "location": _clean_text(location),
        "department": _clean_text(department),
        "date_posted": str(job.get("date_posted") or job.get("posted_at") or job.get("createdon") or job.get("updated_at") or "")[:10],
        "apply_url": apply_url,
        "description_snippet": _clean_text(description)[:500],
    }


def _normalize_jobs(jobs: list[dict], careers_url: str) -> list[dict]:
    normalized = []
    seen: set[str] = set()
    for job in jobs:
        if not isinstance(job, dict):
            continue
        clean = _normalize_job(job, careers_url)
        if not clean:
            continue
        key = clean["apply_url"].lower()
        if key in seen:
            continue
        seen.add(key)
        normalized.append(clean)
    return normalized[:MAX_JOBS]


async def _scrape_greenhouse(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    slug = _slug(careers_url)
    url = f"https://boards.greenhouse.io/v1/boards/{slug}/jobs?content=true"
    resp = await client.get(url, timeout=TIMEOUT)
    resp.raise_for_status()
    data = resp.json()
    jobs = []
    for j in data.get("jobs", []):
        jobs.append({
            "job_id": str(j.get("id", j.get("absolute_url", ""))),
            "title": j.get("title", ""),
            "location": j.get("location", {}).get("name", ""),
            "department": (j.get("departments") or [{}])[0].get("name", ""),
            "date_posted": j.get("updated_at", "")[:10],
            "apply_url": j.get("absolute_url", ""),
            "description_snippet": BeautifulSoup(j.get("content", ""), "lxml").get_text()[:300],
        })
    return jobs[:MAX_JOBS]


async def _scrape_lever(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    slug = _slug(careers_url)
    url = f"https://api.lever.co/v0/postings/{slug}?mode=json"
    resp = await client.get(url, timeout=TIMEOUT)
    resp.raise_for_status()
    data = resp.json()
    jobs = []
    for j in (data if isinstance(data, list) else []):
        jobs.append({
            "job_id": j.get("id", j.get("hostedUrl", "")),
            "title": j.get("text", ""),
            "location": j.get("categories", {}).get("location", ""),
            "department": j.get("categories", {}).get("department", ""),
            "date_posted": "",
            "apply_url": j.get("hostedUrl", ""),
            "description_snippet": j.get("descriptionPlain", "")[:300],
        })
    return jobs[:MAX_JOBS]


async def _scrape_workday(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    resp = await client.get(careers_url, timeout=TIMEOUT)
    resp.raise_for_status()
    match = re.search(r'"(?:apiUrl|baseUrl)"\s*:\s*"([^"]+)"', resp.text)
    api_base = match.group(1) if match else careers_url.rstrip("/")
    jobs_url = f"{api_base}/jobs?format=json&limit=50&offset=0"
    jr = await client.get(jobs_url, timeout=15)
    jr.raise_for_status()
    data = jr.json()
    jobs = []
    for j in data.get("jobPostings", data.get("jobs", [])):
        dept = j.get("jobFamilyGroup", {})
        jobs.append({
            "job_id": j.get("externalPath", j.get("id", "")),
            "title": j.get("title", ""),
            "location": j.get("locationsText", j.get("location", "")),
            "department": dept.get("descriptor", "") if isinstance(dept, dict) else "",
            "date_posted": j.get("postedOn", ""),
            "apply_url": careers_url.rstrip("/") + j.get("externalPath", ""),
            "description_snippet": j.get("jobDescription", "")[:300],
        })
    return jobs[:MAX_JOBS]


async def _scrape_taleo(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    resp = await client.get(careers_url + "?lang=en", timeout=TIMEOUT)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "lxml")
    jobs = []
    for row in soup.select("tr.searchResultsRow")[:MAX_JOBS]:
        cells = row.find_all("td")
        link = row.find("a", href=True)
        href = link["href"] if link else ""
        jobs.append({
            "job_id": href,
            "title": cells[0].get_text(strip=True) if cells else "",
            "location": cells[1].get_text(strip=True) if len(cells) > 1 else "",
            "department": "",
            "date_posted": cells[-1].get_text(strip=True) if len(cells) > 2 else "",
            "apply_url": href,
            "description_snippet": "",
        })
    return jobs


async def _scrape_icims(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    api_url = careers_url.replace("/jobs", "/api/jobs") + "?format=json&limit=50"
    resp = await client.get(api_url, timeout=TIMEOUT)
    resp.raise_for_status()
    data = resp.json()
    jobs = []
    for j in data.get("items", [])[:MAX_JOBS]:
        loc = j.get("joblocation", {})
        jobs.append({
            "job_id": j.get("id", j.get("url", "")),
            "title": j.get("jobtitle", j.get("title", "")),
            "location": loc.get("city", "") if isinstance(loc, dict) else str(loc),
            "department": j.get("joblevel", ""),
            "date_posted": j.get("createdon", "")[:10],
            "apply_url": j.get("url", ""),
            "description_snippet": j.get("jobad", "")[:300],
        })
    return jobs


async def _scrape_amazon(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    api_url = "https://www.amazon.jobs/en/search.json"
    categories = [
        "software-development",
        "machine-learning-science",
        "data-science",
        "operations-it-support-engineering",
        "solutions-architect",
    ]
    jobs = []
    seen: set[str] = set()
    for category in categories:
        params = {
            "offset": 0,
            "result_limit": 100,
            "category[]": category,
        }
        resp = await client.get(api_url, params=params, timeout=TIMEOUT)
        resp.raise_for_status()
        data = resp.json()
        for job in data.get("jobs", []):
            apply_url = job.get("url_next_step") or urljoin("https://www.amazon.jobs", job.get("job_path", ""))
            job_id = str(job.get("id_icims") or job.get("id") or apply_url)
            if job_id in seen:
                continue
            seen.add(job_id)
            jobs.append({
                "job_id": job_id,
                "title": job.get("title", ""),
                "location": job.get("normalized_location") or job.get("location", ""),
                "department": job.get("job_category") or job.get("job_family") or category,
                "date_posted": job.get("posted_date", ""),
                "apply_url": apply_url,
                "description_snippet": job.get("description_short") or job.get("description", ""),
            })
            if len(jobs) >= MAX_JOBS:
                return jobs
    return jobs


async def _scrape_html_fallback(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    """Generic HTML scrape — heuristic link extraction."""
    resp = await client.get(careers_url, timeout=TIMEOUT, follow_redirects=True)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "lxml")

    selectors = [
        "a[href*='job']", "a[href*='career']", "a[href*='position']",
        "a[href*='opening']", ".job-listing a", ".career-item a", "li.job a",
    ]
    seen: set[str] = set()
    jobs = []
    for sel in selectors:
        for tag in soup.select(sel)[:80]:
            href = tag.get("href", "")
            title = tag.get_text(strip=True)
            if not title or len(title) < 4 or href in seen:
                continue
            seen.add(href)
            full_url = urljoin(careers_url.rstrip("/") + "/", href)
            if not _looks_like_exact_job_url(full_url) or not _looks_like_job_title(title):
                continue
            jobs.append({
                "job_id": full_url,
                "title": title[:120],
                "location": "",
                "department": "",
                "date_posted": "",
                "apply_url": full_url,
                "description_snippet": "",
            })
        if jobs:
            break

    return jobs[:MAX_JOBS]


async def _try_json_endpoints(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    """Try common JSON API endpoint patterns before falling back to HTML."""
    candidates = [
        careers_url.rstrip("/") + "/api/jobs.json",
        careers_url.rstrip("/") + "/search.json",
        careers_url.rstrip("/") + "/jobs.json",
        careers_url.rstrip("/") + "/api/jobs",
        careers_url.rstrip("/") + "/careers.json",
    ]
    for url in candidates:
        try:
            r = await client.get(url, timeout=10, follow_redirects=True)
            if r.status_code == 200 and "json" in r.headers.get("content-type", ""):
                data = r.json()
                src = data if isinstance(data, list) else data.get("jobs", data.get("results", data.get("postings", [])))
                if isinstance(src, list) and src:
                    jobs = []
                    for j in src[:MAX_JOBS]:
                        if not isinstance(j, dict):
                            continue
                        apply_url = _best_apply_url(j, careers_url)
                        jobs.append({
                            "job_id": str(j.get("id", apply_url)),
                            "title": str(j.get("title", j.get("name", j.get("text", "")))),
                            "location": j.get("location", j.get("city", "")),
                            "department": j.get("department", j.get("team", "")),
                            "date_posted": str(j.get("date", j.get("posted_at", j.get("updated_at", "")))[:10]),
                            "apply_url": apply_url,
                            "description_snippet": str(j.get("description", j.get("snippet", j.get("descriptionPlain", ""))))[:300],
                        })
                    if jobs:
                        return jobs
        except Exception:
            pass
    return []


async def fetch_jobs(careers_url: str, ats: str | None = None) -> list[dict]:
    """Main entry point — detect ATS and scrape jobs."""
    if ats is None:
        ats = detect_ats(careers_url)

    async with httpx.AsyncClient(headers=HEADERS, follow_redirects=True) as client:
        try:
            if ats == "greenhouse":
                jobs = await _scrape_greenhouse(client, careers_url)
            elif ats == "amazon":
                jobs = await _scrape_amazon(client, careers_url)
            elif ats == "lever":
                jobs = await _scrape_lever(client, careers_url)
            elif ats == "workday":
                jobs = await _scrape_workday(client, careers_url)
            elif ats == "taleo":
                jobs = await _scrape_taleo(client, careers_url)
            elif ats == "icims":
                jobs = await _scrape_icims(client, careers_url)
            else:
                # Try JSON endpoints first, fall back to HTML
                jobs = await _try_json_endpoints(client, careers_url)
                if not jobs:
                    jobs = await _scrape_html_fallback(client, careers_url)
            return _normalize_jobs(jobs, careers_url)
        except Exception as exc:
            # Last resort: HTML fallback
            try:
                async with httpx.AsyncClient(headers=HEADERS, follow_redirects=True) as c2:
                    return _normalize_jobs(await _scrape_html_fallback(c2, careers_url), careers_url)
            except Exception:
                return []


async def check_job_live(job_id: str) -> str:
    """Returns 'open', 'closed', 'expired', or 'unknown'."""
    if not job_id.startswith("http"):
        return "unknown"
    async with httpx.AsyncClient(headers=HEADERS, follow_redirects=True) as client:
        try:
            resp = await client.head(job_id, timeout=10)
            if resp.status_code == 200:
                return "open"
            if resp.status_code in (404, 410):
                return "closed"
            if resp.status_code in (301, 302, 308):
                return "expired"
            return "unknown"
        except Exception:
            return "unknown"

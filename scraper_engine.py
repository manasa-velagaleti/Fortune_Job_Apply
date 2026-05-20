"""
Shared scraping engine — ATS detection + job fetching for all companies.
Used by both batch_runner.py (direct import) and the MCP server modules.
"""
import re
import json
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

US_STATE_ABBRS = {
    "al", "ak", "az", "ar", "ca", "co", "ct", "dc", "de", "fl", "ga", "hi",
    "ia", "id", "il", "in", "ks", "ky", "la", "ma", "md", "me", "mi", "mn",
    "mo", "ms", "mt", "nc", "nd", "ne", "nh", "nj", "nm", "nv", "ny", "oh",
    "ok", "or", "pa", "ri", "sc", "sd", "tn", "tx", "ut", "va", "vt", "wa",
    "wi", "wv", "wy",
}

US_STATE_NAMES = {
    "alabama", "alaska", "arizona", "arkansas", "california", "colorado",
    "connecticut", "delaware", "district of columbia", "florida", "georgia",
    "hawaii", "idaho", "illinois", "indiana", "iowa", "kansas", "kentucky",
    "louisiana", "maine", "maryland", "massachusetts", "michigan",
    "minnesota", "mississippi", "missouri", "montana", "nebraska", "nevada",
    "new hampshire", "new jersey", "new mexico", "new york",
    "north carolina", "north dakota", "ohio", "oklahoma", "oregon",
    "pennsylvania", "rhode island", "south carolina", "south dakota",
    "tennessee", "texas", "utah", "vermont", "virginia", "washington",
    "west virginia", "wisconsin", "wyoming",
}

NON_US_LOCATION_TERMS = {
    "canada", "india", "united kingdom", "uk", "england", "ireland", "germany",
    "france", "spain", "italy", "poland", "netherlands", "sweden", "australia",
    "singapore", "japan", "china", "brazil", "mexico", "israel", "romania",
}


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


def is_us_location(location: str) -> bool:
    text = _clean_text(location).lower()
    if not text:
        return False
    if any(term in text for term in NON_US_LOCATION_TERMS):
        return False
    if re.search(r"\b(united states|usa|u\.s\.|us)\b", text):
        return True
    if "remote" in text and re.search(r"\b(us|usa|united states)\b", text):
        return True
    if re.search(r"(?:^|[^a-z])(?:al|ak|az|ar|ca|co|ct|dc|de|fl|ga|hi|ia|id|il|in|ks|ky|la|ma|md|me|mi|mn|mo|ms|mt|nc|nd|ne|nh|nj|nm|nv|ny|oh|ok|or|pa|ri|sc|sd|tn|tx|ut|va|vt|wa|wi|wv|wy)[-\s]*\d{5}\\b", text):
        return True
    parts = {p.strip(" .").lower() for p in re.split(r"[,/|()-]+", text)}
    if parts & US_STATE_ABBRS:
        return True
    return any(state in text for state in US_STATE_NAMES)


def _clean_date(value: object) -> str:
    text = _clean_text(value)
    if not text:
        return ""
    if re.match(r"^\d{4}-\d{2}-\d{2}", text):
        return text[:10]
    return text


def _date_from_timestamp(value: object) -> str:
    try:
        ts = int(value)
    except (TypeError, ValueError):
        return ""
    if ts > 10_000_000_000:
        ts //= 1000
    return datetime.fromtimestamp(ts, timezone.utc).strftime("%Y-%m-%d")


def _extract_balanced(text: str, start: int) -> str:
    if start < 0 or start >= len(text):
        return ""
    opener = text[start]
    closer = "}" if opener == "{" else "]"
    stack = []
    in_string = False
    escaped = False
    for idx, ch in enumerate(text[start:], start):
        if in_string:
            if escaped:
                escaped = False
            elif ch == "\\":
                escaped = True
            elif ch == '"':
                in_string = False
            continue
        if ch == '"':
            in_string = True
        elif ch == opener:
            stack.append(ch)
        elif ch == closer:
            stack.pop()
            if not stack:
                return text[start:idx + 1]
    return ""


def _first_value(source: dict, keys: tuple[str, ...]) -> str:
    for key in keys:
        value = source.get(key)
        if value:
            return str(value)
    return ""


def _best_apply_url(job: dict, careers_url: str) -> str:
    url = _first_value(job, (
        "absolute_url", "hostedUrl", "hosted_url", "canonicalPositionUrl",
        "canonical_url", "job_path", "jobPath", "path", "job_url", "jobUrl",
        "url", "postingUrl", "posting_url", "apply_url", "applyUrl",
        "url_next_step",
        "externalPath",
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
        "date_posted": _clean_date(job.get("date_posted") or job.get("posted_at") or job.get("createdon") or job.get("updated_at") or ""),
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
    parsed = urlparse(careers_url)
    tenant = parsed.netloc.split(".")[0]
    site = parsed.path.strip("/").split("/")[0] or tenant
    jobs_url = f"{parsed.scheme}://{parsed.netloc}/wday/cxs/{tenant}/{site}/jobs"
    workday_headers = {
        "User-Agent": HEADERS["User-Agent"],
        "Accept": "application/json",
        "Accept-Language": "en-US,en;q=0.9",
        "Content-Type": "application/json",
        "Origin": f"{parsed.scheme}://{parsed.netloc}",
        "Referer": careers_url,
    }
    async with httpx.AsyncClient(headers=workday_headers, follow_redirects=True, timeout=60, verify=False) as wd_client:
        jr = await wd_client.post(
            jobs_url,
            json={"appliedFacets": {}, "limit": 10, "offset": 0, "searchText": "software"},
        )
    jr.raise_for_status()
    data = jr.json()
    jobs = []
    for j in data.get("jobPostings", data.get("jobs", [])):
        dept = j.get("jobFamilyGroup", {})
        external_path = j.get("externalPath", "")
        jobs.append({
            "job_id": (j.get("bulletFields") or [external_path])[0],
            "title": j.get("title", ""),
            "location": j.get("locationsText", j.get("location", "")),
            "department": dept.get("descriptor", "") if isinstance(dept, dict) else "",
            "date_posted": j.get("postedOn", ""),
            "apply_url": urljoin(careers_url.rstrip("/") + "/", external_path.lstrip("/")),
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
    if "fedex" in careers_url.lower():
        return await _scrape_fedex(client, careers_url)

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


async def _scrape_fedex(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    base = "https://careers.fedex.com"
    await client.get(base + "/", timeout=TIMEOUT)
    resp = await client.post(
        base + "/api/get-jobs?keyword=software&location=United%20States&page_number=1",
        json={"disable_switch_search_mode": False, "site_available_languages": ["en"]},
        headers={"Origin": base, "Referer": base + "/", "X-Requested-With": "XMLHttpRequest"},
        timeout=TIMEOUT,
    )
    resp.raise_for_status()
    data = resp.json()
    jobs = []
    for j in data.get("jobs", [])[:MAX_JOBS]:
        loc = j.get("locations") or j.get("location") or j.get("city") or ""
        if isinstance(loc, list):
            loc = ", ".join(str(x) for x in loc[:3])
        ref = j.get("requisitionID") or j.get("reference") or j.get("uniqueID") or ""
        url = j.get("url") or j.get("applyUrl") or j.get("jobUrl") or ""
        if not url and ref:
            url = f"{base}/jobs/{ref}"
        jobs.append({
            "job_id": ref or url,
            "title": j.get("title", ""),
            "location": loc,
            "department": j.get("category") or j.get("jobCategory") or "",
            "date_posted": _clean_date(j.get("datePosted") or j.get("postedDate") or j.get("createDate") or ""),
            "apply_url": urljoin(base, url),
            "description_snippet": _clean_text(j.get("description", ""))[:300],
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
            "country[]": "USA",
        }
        resp = await client.get(api_url, params=params, timeout=TIMEOUT)
        resp.raise_for_status()
        data = resp.json()
        for job in data.get("jobs", []):
            apply_url = urljoin("https://www.amazon.jobs", job.get("job_path", "")) or job.get("url_next_step", "")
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


async def _scrape_oracle(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    api_url = (
        "https://eeho.fa.us2.oraclecloud.com/hcmRestApi/resources/latest/"
        "recruitingCEJobRequisitions?onlyData=true&limit=50&offset=0&"
        "finder=findReqs;siteNumber=CX_1,keyword=software,locationId=300000000149325&expand=all"
    )
    resp = await client.get(api_url, timeout=TIMEOUT)
    resp.raise_for_status()
    data = resp.json()
    search = (data.get("items") or [{}])[0]
    requisitions = search.get("RequisitionList") or search.get("requisitionList") or search.get("Items") or []
    jobs = []
    for j in requisitions[:MAX_JOBS]:
        req_id = str(j.get("Id") or j.get("RequisitionId") or j.get("RequisitionNumber") or j.get("ExternalId") or "")
        title = j.get("Title") or j.get("JobTitle") or j.get("Name") or ""
        loc = j.get("PrimaryLocation") or j.get("Location") or j.get("Locations") or ""
        if isinstance(loc, list):
            loc = ", ".join(str(x) for x in loc[:3])
        detail = (
            f"https://careers.oracle.com/en/sites/jobsearch/job/{req_id}"
            if req_id else "https://careers.oracle.com/en/sites/jobsearch"
        )
        jobs.append({
            "job_id": req_id or title,
            "title": title,
            "location": loc,
            "department": j.get("JobFamily") or j.get("Category") or "",
            "date_posted": _clean_date(j.get("PostedDate") or j.get("PostingDate") or ""),
            "apply_url": detail,
            "description_snippet": _clean_text(j.get("ShortDescription") or j.get("Description") or "")[:300],
        })
    return jobs


async def _scrape_apple(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    url = "https://jobs.apple.com/en-us/search?search=software&location=united-states-USA"
    resp = await client.get(url, timeout=TIMEOUT)
    resp.raise_for_status()
    soup = BeautifulSoup(resp.text, "lxml")
    jobs = []
    seen = set()
    for a in soup.select('a[href*="/details/"]'):
        href = a.get("href", "")
        if "see full role description" in a.get_text(" ", strip=True).lower():
            continue
        full_url = urljoin("https://jobs.apple.com", href)
        if full_url in seen:
            continue
        seen.add(full_url)
        container = a.find_parent("li") or a.find_parent("div")
        text = container.get_text(" | ", strip=True) if container else ""
        parts = [p.strip() for p in text.split("|") if p.strip()]
        title = a.get_text(" ", strip=True)
        req_match = re.search(r"(\d{9,}(?:-\d+)?)", href)
        loc = ""
        if "Location" in parts:
            idx = parts.index("Location")
            if idx + 1 < len(parts):
                loc = parts[idx + 1]
        posted = ""
        for part in parts:
            if re.search(r"\b(?:Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec)[a-z]*\s+\d{1,2},\s+\d{4}\b", part):
                posted = part
                break
        jobs.append({
            "job_id": req_match.group(1) if req_match else full_url,
            "title": title,
            "location": f"{loc}, United States" if loc and "united" not in loc.lower() else loc,
            "department": (container.select_one(".team-name").get_text(" ", strip=True) if container and container.select_one(".team-name") else ""),
            "date_posted": posted,
            "apply_url": full_url,
            "description_snippet": text[:300],
        })
        if len(jobs) >= MAX_JOBS:
            break
    return jobs


async def _scrape_microsoft(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    base = "https://apply.careers.microsoft.com"
    await client.get(f"{base}/careers?query=software&location=United%20States", timeout=TIMEOUT)
    resp = await client.get(
        f"{base}/api/pcsx/search?domain=microsoft.com&query=software&location=United%20States&start=0",
        headers={"Referer": f"{base}/careers?query=software&location=United%20States"},
        timeout=TIMEOUT,
    )
    resp.raise_for_status()
    data = resp.json().get("data", {})
    jobs = []
    for j in data.get("positions", [])[:MAX_JOBS]:
        locations = j.get("standardizedLocations") or j.get("locations") or []
        loc = ", ".join(locations[:3]) if isinstance(locations, list) else str(locations)
        pos_url = j.get("positionUrl") or f"/careers/job/{j.get('id')}"
        jobs.append({
            "job_id": str(j.get("displayJobId") or j.get("atsJobId") or j.get("id") or ""),
            "title": j.get("name", ""),
            "location": loc,
            "department": j.get("department", ""),
            "date_posted": _date_from_timestamp(j.get("postedTs")),
            "apply_url": urljoin(base, pos_url),
            "description_snippet": "",
        })
    return jobs


def _positions_from_eightfold_html(text: str) -> list[dict]:
    import html as html_lib

    unescaped = html_lib.unescape(text)
    marker = '"positions"'
    idx = unescaped.find(marker)
    if idx < 0:
        return []
    start = unescaped.find("[", idx)
    payload = _extract_balanced(unescaped, start)
    if not payload:
        return []
    try:
        return json.loads(payload)
    except json.JSONDecodeError:
        return []


async def _scrape_netflix(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    resp = await client.get(
        "https://explore.jobs.netflix.net/careers?query=software&domain=netflix.com&location=United%20States",
        timeout=TIMEOUT,
    )
    resp.raise_for_status()
    jobs = []
    for j in _positions_from_eightfold_html(resp.text)[:MAX_JOBS]:
        locations = j.get("locations") or [j.get("location", "")]
        loc = ", ".join(locations[:3]) if isinstance(locations, list) else str(locations)
        jobs.append({
            "job_id": str(j.get("display_job_id") or j.get("ats_job_id") or j.get("id") or ""),
            "title": j.get("name") or j.get("posting_name") or "",
            "location": loc,
            "department": j.get("department") or j.get("business_unit") or "",
            "date_posted": _date_from_timestamp(j.get("t_create") or j.get("t_update")),
            "apply_url": j.get("canonicalPositionUrl") or f"https://explore.jobs.netflix.net/careers/job/{j.get('id')}",
            "description_snippet": _clean_text(j.get("job_description", ""))[:300],
        })
    return jobs


async def _scrape_cisco(client: httpx.AsyncClient, careers_url: str) -> list[dict]:
    resp = await client.get(
        "https://careers.cisco.com/global/en/search-results?keywords=software&from=0&s=1",
        timeout=TIMEOUT,
    )
    resp.raise_for_status()
    import html as html_lib

    text = html_lib.unescape(resp.text)
    idx = text.find("phApp.ddo")
    start = text.find("{", idx)
    payload = _extract_balanced(text, start)
    jobs_data = []
    if payload:
        try:
            ddo = json.loads(payload)
            jobs_data = ddo.get("eagerLoadRefineSearch", {}).get("data", {}).get("jobs", [])
        except json.JSONDecodeError:
            jobs_data = []
    jobs = []
    for j in jobs_data[:MAX_JOBS]:
        jobs.append({
            "job_id": str(j.get("jobId") or j.get("reqId") or ""),
            "title": j.get("title", ""),
            "location": j.get("location") or j.get("cityStateCountry") or "",
            "department": j.get("category") or j.get("department") or "",
            "date_posted": _clean_date(j.get("postedDate", "")[:10]),
            "apply_url": j.get("applyUrl") or f"https://careers.cisco.com/global/en/job/{j.get('jobId')}",
            "description_snippet": _clean_text(j.get("descriptionTeaser", ""))[:300],
        })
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
                if "oracle" in careers_url.lower():
                    jobs = await _scrape_oracle(client, careers_url)
                else:
                    jobs = await _scrape_taleo(client, careers_url)
            elif ats == "icims":
                jobs = await _scrape_icims(client, careers_url)
            else:
                lowered = careers_url.lower()
                if "jobs.apple.com" in lowered:
                    jobs = await _scrape_apple(client, careers_url)
                elif "microsoft" in lowered:
                    jobs = await _scrape_microsoft(client, careers_url)
                elif "netflix" in lowered:
                    jobs = await _scrape_netflix(client, careers_url)
                elif "cisco" in lowered:
                    jobs = await _scrape_cisco(client, careers_url)
                elif "fedex" in lowered:
                    jobs = await _scrape_fedex(client, careers_url)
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

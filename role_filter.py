"""Shared filtering rules for software, computing, IT, and informatics roles."""
import re
from urllib.parse import urlparse


JOB_URL_PATTERNS = (
    "/job/", "/jobs/", "/jobdetail", "/job-detail", "/jobsearch/", "/search-jobs/",
    "/careers/job", "/position/", "/posting/", "/req/", "/requisition/",
)

NON_JOB_URL_PATTERNS = (
    "/category/", "/categories/", "/career-areas/", "/resources/", "/saved-jobs",
    "/job-seeker-resources/", "/search-results", "/search?", "/events/",
)

NON_JOB_TITLE_PATTERNS = (
    "blog", "saved jobs", "bookmarked", "talent community", "job seeker resources",
    "how we hire", "office locations", "terms", "privacy", "applicant rights",
    "benefits", "culture", "early careers", "students", "military", "events",
    "join our", "life at", "career areas", "stores and clubs",
)

NON_IT_TITLE_PATTERNS = (
    "therapist", "nurse", "physician", "pharmacist", "clinical", "retail associate",
    "cashier", "warehouse", "driver", "mechanic", "counsel", "attorney",
    "sales associate", "store associate", "customer service", "account specialist",
    "audit advisor", "compliance advisor", "financial advisor", "claims",
)

IT_TITLE_PHRASES = (
    "software", "developer", "programmer", "informatics", "information technology",
    "computer", "application", "backend", "back end", "frontend", "front end",
    "full stack", "fullstack", "platform", "site reliability", "sre", "devops",
    "cloud", "solutions architect", "data engineer", "analytics engineer",
    "data scientist", "machine learning", "ml engineer", "ai engineer",
    "artificial intelligence engineer", "database", "dba", "systems engineer",
    "system engineer", "network engineer", "cybersecurity", "cyber security",
    "information security", "security engineer", "it analyst", "it specialist",
    "technology analyst", "technology engineer", "infrastructure engineer",
    "api engineer", "qa automation", "test automation", "data center technician",
    "engineering operations technician",
)

IT_CONTEXT_TERMS = (
    "python", "java", "javascript", "typescript", "c++", "c#", "sql", "api",
    "microservices", "kubernetes", "docker", "aws", "azure", "gcp", "cloud",
    "linux", "windows server", "network", "database", "etl", "spark", "kafka",
    "machine learning", "deep learning", "tensorflow", "pytorch", "software",
    "application", "infrastructure", "platform", "devops", "security",
    "data pipeline", "informatics", "information systems", "computer science",
)

ROLE_WORDS = (
    "engineer", "developer", "analyst", "architect", "administrator",
    "specialist", "technician", "scientist", "programmer",
)


def normalize_text(value: object) -> str:
    return re.sub(r"\s+", " ", str(value or "")).strip().lower()


def looks_like_exact_job_url(url: str) -> bool:
    if not url or not url.startswith("http"):
        return False
    path = urlparse(url).path.lower().rstrip("/")
    if any(pattern in path for pattern in NON_JOB_URL_PATTERNS):
        return False
    if path in ("", "/", "/careers", "/jobs", "/search", "/search-jobs"):
        return False
    if any(pattern in path for pattern in JOB_URL_PATTERNS):
        return True
    return bool(re.search(r"(\d{4,}|req|requisition|jobid|job_id)", path))


def looks_like_job_title(title: str) -> bool:
    cleaned = normalize_text(title)
    if len(cleaned) < 4:
        return False
    if re.match(r"^\d+\s*[a-z ].*\bjobs?\b$", cleaned):
        return False
    return not any(pattern in cleaned for pattern in NON_JOB_TITLE_PATTERNS)


def term_in_text(term: str, text: str) -> bool:
    term = normalize_text(term)
    if not term:
        return False
    if len(term) <= 3:
        return bool(re.search(rf"\b{re.escape(term)}\b", text))
    return term in text


def is_software_computing_informatics_job(job: dict, extra_terms: list[str] | None = None) -> bool:
    title = normalize_text(job.get("title", ""))
    if not looks_like_job_title(title):
        return False
    if any(pattern in title for pattern in NON_IT_TITLE_PATTERNS):
        return False

    haystack = " ".join(
        normalize_text(job.get(field, ""))
        for field in ("title", "department", "description_snippet")
    )

    title_terms = set(IT_TITLE_PHRASES)
    if extra_terms:
        title_terms.update(normalize_text(term) for term in extra_terms if normalize_text(term))

    if any(term_in_text(term, title) for term in title_terms):
        return True

    has_role_word = any(term_in_text(word, title) for word in ROLE_WORDS)
    has_it_context = any(term_in_text(term, haystack) for term in IT_CONTEXT_TERMS)
    return has_role_word and has_it_context

"""
Client Configuration Module
Recruitment and Outreach Automation System

Defines candidate profiles (CLIENTS), role targeting (CANDIDATE_ROLES),
and shared filtering/hooking constants used across the pipeline.

All values are exact blueprint specifications — no placeholders.
"""

import re
from pathlib import Path
from typing import Dict, List, Any, Optional, Tuple


# =============================================================================
# CLIENTS — Candidate Registry
# =============================================================================
# One record per registered client candidate. Keys are canonical candidate IDs
# used throughout the pipeline (scraping, tailoring, dispatch, analytics).
CLIENTS: Dict[str, Dict[str, Any]] = {
    "safi": {
        "name": "Safi",
        "email": "safi@example.com",
        "phone": "+1-555-0100",
        "linkedin": "https://www.linkedin.com/in/safi-profile",
        "location": "Dallas, TX",
        "relocation": "Open to remote / hybrid in Dallas, TX",
        "work_auth": "Authorized to work in the US on C2C",
        "availability": "Available to start within 1 week",
        "experience": "8+ years in Java full-stack development",
        "resume_candidates": [
            "clients/safi_resume.docx",
            "clients/safi_resume.pdf",
        ],
    },
}


# =============================================================================
# CANDIDATE_ROLES — Role Targeting Registry
# =============================================================================
# Per-candidate role targeting used by scraper queries and resume resolution.
# Keys MUST match CLIENTS keys exactly.
CANDIDATE_ROLES: Dict[str, Dict[str, Any]] = {
    "safi": {
        "primary_role": "Java Full Stack Developer",
        "search_roles": [
            "Java Full Stack Developer",
            "Java Developer",
            "Full Stack Engineer",
            "Spring Boot Developer",
        ],
        "exclusion_keywords": [
            "hotlist",
            "fulltime",
            "full-time",
            "available consultants",
            "bench",
            "QA",
            "Salesforce",
            "DevOps",
        ],
    },
}


# =============================================================================
# Global Filtering & Hooking Constants
# =============================================================================

# JD_KEYWORDS — 60+ technology/domain keywords used by gmail_sender.py
# (top 3 matches woven into subject/body) and resume tailoring.
# Must contain at least 60 entries. Sorted alphabetically for readability.
JD_KEYWORDS: List[str] = [
    "Angular",
    "Ansible",
    "Apache Kafka",
    "Apache Spark",
    "AWS",
    "Azure",
    "Bootstrap",
    "C#",
    "C++",
    "CI/CD",
    "CSS",
    "Databricks",
    "Docker",
    "Elasticsearch",
    "Express.js",
    "Flask",
    "Git",
    "GraphQL",
    "HTML",
    "Java",
    "JavaScript",
    "Jenkins",
    "Jira",
    "Kubernetes",
    "MongoDB",
    "MySQL",
    "Node.js",
    "Oracle",
    "PostgreSQL",
    "Python",
    "React",
    "React Native",
    "Redis",
    "REST API",
    "Ruby on Rails",
    "Selenium",
    "Snowflake",
    "Spring Boot",
    "Spring Cloud",
    "SQL",
    "Tableau",
    "Terraform",
    "TypeScript",
    "Vue.js",
    "Vuex",
    "Webpack",
    "Agile",
    "Scrum",
    "Microservices",
    "Serverless",
    "gRPC",
    "Message Queue",
    "RabbitMQ",
    "ActiveMQ",
    "Kafka",
    "Event-Driven",
    "Domain-Driven Design",
    "Test-Driven Development",
    "Clean Architecture",
    "SOLID Principles",
    "Design Patterns",
    "Data Structures",
    "Algorithms",
    "System Design",
    "Cloud Architecture",
    "DevOps",
    "Site Reliability Engineering",
    "Observability",
    "Monitoring",
    "Logging",
]

# NON_USA_INDICATORS — location substrings that reject a post in is_usa_job()
NON_USA_INDICATORS: List[str] = [
    "Pune",
    "Noida",
    "India",
    "Canada",
    "Bengaluru",
    "Bangalore",
    "Hyderabad",
    "Chennai",
    "Mumbai",
    "Delhi",
    "Gurgaon",
    "Gurugram",
    "Remote - India",
    "Remote - Canada",
]

# US state abbreviations and common US city names for positive matching in is_usa_job()
US_STATES: List[str] = [
    "AL", "AK", "AZ", "AR", "CA", "CO", "CT", "DE", "FL", "GA",
    "HI", "ID", "IL", "IN", "IA", "KS", "KY", "LA", "ME", "MD",
    "MA", "MI", "MN", "MS", "MO", "MT", "NE", "NV", "NH", "NJ",
    "NM", "NY", "NC", "ND", "OH", "OK", "OR", "PA", "RI", "SC",
    "SD", "TN", "TX", "UT", "VT", "VA", "WA", "WV", "WI", "WY",
    "DC",
]

US_CITIES: List[str] = [
    "New York", "Los Angeles", "Chicago", "Houston", "Phoenix",
    "Philadelphia", "San Antonio", "San Diego", "Dallas", "San Jose",
    "Austin", "Jacksonville", "Fort Worth", "Columbus", "Charlotte",
    "San Francisco", "Indianapolis", "Seattle", "Denver", "Washington",
    "Boston", "El Paso", "Nashville", "Detroit", "Oklahoma City",
    "Portland", "Las Vegas", "Memphis", "Louisville", "Baltimore",
    "Milwaukee", "Albuquerque", "Tucson", "Fresno", "Sacramento",
    "Mesa", "Kansas City", "Atlanta", "Long Beach", "Colorado Springs",
    "Raleigh", "Omaha", "Miami", "Virginia Beach", "Oakland",
    "Minneapolis", "Tulsa", "Arlington", "Tampa", "New Orleans",
    "Wichita", "Cleveland", "Bakersfield", "Aurora", "Anaheim",
    "Santa Ana", "Corpus Christi", "Riverside", "Lexington", "Stockton",
    "Henderson", "Saint Paul", "St. Louis", "Cincinnati", "Pittsburgh",
    "Anchorage", "Greensboro", "Plano", "Lincoln", "Orlando",
    "Irvine", "Newark", "Toledo", "Durham", "Chula Vista",
    "Fort Wayne", "Jersey City", "St. Petersburg", "Laredo", "Chandler",
    "Madison", "Lubbock", "Scottsdale", "Buffalo", "Gilbert",
    "Glendale", "North Las Vegas", "Winston-Salem", "Chesapeake", "Norfolk",
    "Fremont", "Garland", "Richmond", "Baton Rouge", "Boise",
    "San Bernardino", "Birmingham", "Modesto", "Fontana", "Des Moines",
]

# Bench-marketing / spam exclusion phrases for matches_strict_filter()
BENCH_PHRASES: List[str] = [
    "on my bench",
    "candidate available",
    "available consultants",
    "marketing my consultant",
    "hotlist",
    "bench consultants",
    "available for immediate start",
    "bench resources",
    "consultants available",
    "on bench",
]

# Domain mismatch indicators — roles/technologies that signal a mismatch
# when targeting a specific engineering profile (e.g., developer).
# Used in matches_strict_filter() to flag `mismatched_role`.
DOMAIN_MISMATCH_INDICATORS: Dict[str, List[str]] = {
    "developer": [
        "QA",
        "Quality Assurance",
        "Test Engineer",
        "Salesforce",
        "Admin",
        "DevOps",
        "SRE",
        "Site Reliability",
        "Platform Engineer",
        "Infrastructure",
        "Network Engineer",
        "Security Analyst",
        "SOC",
        "Business Analyst",
        "Product Manager",
        "Project Manager",
        "Scrum Master",
        "Technical Writer",
        "DBA",
        "Database Administrator",
    ],
    "data_engineer": [
        "Frontend",
        "React",
        "Angular",
        "Vue",
        "Mobile",
        "iOS",
        "Android",
        "QA",
        "Salesforce",
        "DevOps",
    ],
    "data_scientist": [
        "Frontend",
        "React",
        "Angular",
        "Vue",
        "Mobile",
        "QA",
        "Salesforce",
        "DevOps",
        "Backend",
        "Java",
        "Spring Boot",
    ],
}


# =============================================================================
# Operational Dispatch Settings (TRD §6.1, docs/05 §2.1)
# =============================================================================
# Kept outside CLIENTS so each candidate profile keeps exactly the 10 fields
# locked in docs/05 §2.1.
ADMIN_BCC_EMAIL: str = "admin@example.com"
DEFAULT_FOLLOWUP_DAYS: int = 7
DEFAULT_DAILY_SEND_LIMIT: int = 20

CANDIDATE_SETTINGS: Dict[str, Dict[str, Any]] = {
    "safi": {
        "daily_limit": 20,
        "followup_days": 7,
        "customizer_module": None,
    },
}


def get_candidate_settings(candidate_id: str) -> Dict[str, Any]:
    """Resolve operational dispatch settings for a candidate (safe defaults)."""
    if candidate_id not in CLIENTS:
        raise KeyError(f"Unknown candidate: {candidate_id}")
    defaults: Dict[str, Any] = {
        "daily_limit": DEFAULT_DAILY_SEND_LIMIT,
        "followup_days": DEFAULT_FOLLOWUP_DAYS,
        "customizer_module": None,
    }
    settings = CANDIDATE_SETTINGS.get(candidate_id, {})
    return {**defaults, **settings}


# =============================================================================
# Validation Helpers
# =============================================================================

def validate_clients_config() -> List[str]:
    """
    Validate CLIENTS and CANDIDATE_ROLES configuration.
    Returns a list of error strings (empty if valid).
    """
    errors = []

    # 1. All CLIENTS must have a CANDIDATE_ROLES entry and vice versa
    client_keys = set(CLIENTS.keys())
    role_keys = set(CANDIDATE_ROLES.keys())

    missing_roles = client_keys - role_keys
    if missing_roles:
        errors.append(f"Candidates missing CANDIDATE_ROLES entry: {sorted(missing_roles)}")

    extra_roles = role_keys - client_keys
    if extra_roles:
        errors.append(f"CANDIDATE_ROLES entries with no CLIENTS entry: {sorted(extra_roles)}")

    # 2. Required fields per candidate
    required_fields = [
        "name", "email", "phone", "linkedin", "location",
        "relocation", "work_auth", "availability", "experience", "resume_candidates",
    ]

    for candidate_id, profile in CLIENTS.items():
        for field in required_fields:
            if field not in profile:
                errors.append(f"CLIENTS['{candidate_id}'] missing required field: {field}")

        # resume_candidates must be a non-empty list
        rc = profile.get("resume_candidates", [])
        if not isinstance(rc, list) or len(rc) == 0:
            errors.append(f"CLIENTS['{candidate_id}'].resume_candidates must be a non-empty list")

    # 3. Verify resume files exist (at least one per candidate)
    for candidate_id, profile in CLIENTS.items():
        rc = profile.get("resume_candidates", [])
        found = False
        for path in rc:
            if Path(path).exists():
                found = True
                break
        if not found:
            errors.append(
                f"CLIENTS['{candidate_id}']: no resume file found in resume_candidates: {rc}"
            )

    # 4. CANDIDATE_ROLES required structure
    for candidate_id, roles in CANDIDATE_ROLES.items():
        if "primary_role" not in roles:
            errors.append(f"CANDIDATE_ROLES['{candidate_id}'] missing primary_role")
        if "search_roles" not in roles or not isinstance(roles["search_roles"], list) or len(roles["search_roles"]) == 0:
            errors.append(f"CANDIDATE_ROLES['{candidate_id}'] search_roles must be a non-empty list")
        if "exclusion_keywords" not in roles or not isinstance(roles["exclusion_keywords"], list):
            errors.append(f"CANDIDATE_ROLES['{candidate_id}'] exclusion_keywords must be a list")

    # 5. Operational dispatch settings
    for candidate_id in CLIENTS:
        settings = CANDIDATE_SETTINGS.get(candidate_id, {})
        if not isinstance(settings, dict):
            errors.append(f"CANDIDATE_SETTINGS['{candidate_id}'] must be a dict")
            continue
        limit = settings.get("daily_limit", DEFAULT_DAILY_SEND_LIMIT)
        if not isinstance(limit, int) or isinstance(limit, bool) or limit <= 0:
            errors.append(f"CANDIDATE_SETTINGS['{candidate_id}'].daily_limit must be a positive integer")
        days = settings.get("followup_days", DEFAULT_FOLLOWUP_DAYS)
        if not isinstance(days, int) or isinstance(days, bool) or days <= 0:
            errors.append(f"CANDIDATE_SETTINGS['{candidate_id}'].followup_days must be a positive integer")
        hook = settings.get("customizer_module")
        if hook is not None and (not isinstance(hook, str) or not hook.strip()):
            errors.append(f"CANDIDATE_SETTINGS['{candidate_id}'].customizer_module must be None or a module name")

    if not isinstance(ADMIN_BCC_EMAIL, str) or "@" not in ADMIN_BCC_EMAIL:
        errors.append("ADMIN_BCC_EMAIL must be a configured email address")

    return errors


def get_resume_path(candidate_id: str) -> str:
    """
    Resolve the first existing resume path for a candidate.
    Returns the path string or raises FileNotFoundError.
    """
    if candidate_id not in CLIENTS:
        raise KeyError(f"Unknown candidate: {candidate_id}")

    for path in CLIENTS[candidate_id]["resume_candidates"]:
        p = Path(path)
        if p.exists():
            return str(p)

    raise FileNotFoundError(
        f"No resume file found for candidate '{candidate_id}' in resume_candidates: "
        f"{CLIENTS[candidate_id]['resume_candidates']}"
    )


def get_primary_role(candidate_id: str) -> str:
    """Get the primary role for a candidate."""
    return CANDIDATE_ROLES[candidate_id]["primary_role"]


def get_search_roles(candidate_id: str) -> List[str]:
    """Get all search roles for a candidate."""
    return CANDIDATE_ROLES[candidate_id]["search_roles"]


def get_exclusion_keywords(candidate_id: str) -> List[str]:
    """Get exclusion keywords for a candidate."""
    return CANDIDATE_ROLES[candidate_id]["exclusion_keywords"]


# Bench-marketing exclusion phrases, also exposed under the scraper's alias.
BENCH_MARKETING_PHRASES: List[str] = BENCH_PHRASES

# C2C eligibility: W2-only / full-time-only posts are rejected (FR-3.2)
W2_ONLY_TERMS: List[str] = [
    "w2 only",
    "w-2 only",
    "w2-only",
    "w-2-only",
    "full-time only",
    "full time only",
    "fulltime only",
]

# Explicit US location terms accepted by is_usa_job() (TRD §3.5)
US_LOCATION_TERMS: List[str] = [
    "united states",
    "usa",
    "u.s.",
    "u.s.a.",
    "remote - us",
    "remote - usa",
    "remote us",
    "est",
    "pst",
    "cst",
    "mst",
]

# Two-letter state codes that collide with common English words ("Java, or
# Python", "based in ...", "contact me"). For these the code must be uppercase
# before it is accepted as a location signal.
_AMBIGUOUS_STATE_CODES = {
    "OR", "IN", "ME", "OK", "HI", "DE", "LA", "MS", "PA", "AL", "AR", "ID", "OH",
}

# Greeting / boilerplate openers that are not the declared job title
_GENERIC_OPENERS = (
    "hi all",
    "hello all",
    "hi everyone",
    "hello everyone",
    "hi connections",
    "hello connections",
    "hi team",
    "hello team",
    "greetings",
    "urgent requirement",
    "urgent requirements",
    "urgent hiring",
    "we are hiring",
    "we're hiring",
    "hiring now",
    "job opportunity",
    "new job opportunity",
    "job opening",
)

# Splits a declared title at the point where secondary skills/context begin:
# "Java Developer with DevOps" -> "Java Developer"; "QA Engineer - Dallas" -> "QA Engineer"
_TITLE_HEAD_SPLIT = re.compile(
    r"\b(?:with|having|plus|including|and)\b|[(\-/\u2013\u2014|,]", re.IGNORECASE
)


def _normalize_for_filter(text: str) -> str:
    """Normalize dash variants and horizontal whitespace for filter matching."""
    normalized = (text or "")
    for dash in ("\u2013", "\u2014", "\u2212"):
        normalized = normalized.replace(dash, "-")
    return re.sub(r"[ \t]+", " ", normalized)


def _contains_term(text: str, term: str) -> bool:
    """
    Case-insensitive, whole-word phrase match.

    Word boundaries keep short terms honest: "India" must not match
    "Indianapolis", "QA" must not match "QATest", and the EST/PST timezone
    terms must not match "latest"/"request".
    """
    if not term:
        return False
    pattern = r"(?<![A-Za-z0-9])" + re.escape(term) + r"(?![A-Za-z0-9])"
    return re.search(pattern, text or "", re.IGNORECASE) is not None


def _domain_key_for_role(target_role: str) -> str:
    """
    Map a candidate's target role to a DOMAIN_MISMATCH_INDICATORS key.

    Returns "" when the target role is itself the domain being screened for
    (e.g. a QA profile), so that domain is not treated as a mismatch.
    """
    role = (target_role or "").lower()
    if "data engineer" in role:
        return "data_engineer"
    if "data scientist" in role or "machine learning" in role or "ml engineer" in role:
        return "data_scientist"
    if any(term in role for term in ("qa", "quality assurance", "salesforce", "devops", "sre")):
        return ""
    return "developer"


def _strip_generic_opener(line: str) -> str:
    """Remove a greeting/boilerplate prefix from a candidate title line."""
    lowered = line.lower()
    for opener in _GENERIC_OPENERS:
        if lowered.startswith(opener):
            return line[len(opener):].lstrip(" ,:;-")
    return line


def _extract_declared_title(post_text: str, max_chars: int = 200) -> str:
    """
    Parse the declared job title from the opening/header lines of a post.

    - Skips blank lines and greeting/boilerplate openers ("Hi All", "We are
      hiring", "Urgent requirement").
    - Stops at the first sentence boundary so trailing body prose (e.g.
      "Work closely with the QA team.") is never mistaken for the title.
    """
    for raw_line in _normalize_for_filter(post_text).splitlines():
        line = re.sub(r"\s+", " ", raw_line).strip(" \t\u200b\u2022\u25cf*-|>")
        if not line:
            continue
        line = _strip_generic_opener(line).strip()
        if len(line) < 3:
            continue
        # First sentence only ("QA Engineer in Dallas, TX. Selenium." -> title)
        line = re.split(r"(?<=[.!?])\s+", line, maxsplit=1)[0].strip(" .,:;!-")
        if len(line) < 3:
            continue
        return line[:max_chars]
    return ""


def _role_head(title: str) -> str:
    """Keep the declared role portion of a title, before skills/context modifiers."""
    head = _TITLE_HEAD_SPLIT.split(title, maxsplit=1)[0].strip()
    return head or title


def _find_domain_mismatch(title: str, domain_key: str) -> Optional[str]:
    """
    Return the first DOMAIN_MISMATCH_INDICATORS term in the declared role head.

    Only the role head is judged, so "Java Developer with DevOps" stays a
    developer post while "DevOps Engineer with Java" is classified mismatched.
    """
    head = _role_head(title)
    for indicator in DOMAIN_MISMATCH_INDICATORS.get(domain_key, []):
        if _contains_term(head, indicator):
            return indicator
    return None


def is_usa_job(job_text: str) -> bool:
    """
    Stage 1 geographic validation (TRD §3.5).

    Reject when any NON_USA_INDICATORS entry matches; accept when a US
    city/state signal (e.g. "Dallas, TX") or an explicit US term (e.g. "USA",
    "United States", "Remote - US", "EST") is present.
    """
    text = _normalize_for_filter(job_text if isinstance(job_text, str) else "")
    if not text.strip():
        return False

    # 1. Reject immediately on any non-US indicator
    for indicator in NON_USA_INDICATORS:
        if _contains_term(text, indicator):
            return False

    # 2. Accept explicit US terms
    for term in US_LOCATION_TERMS:
        if _contains_term(text, term):
            return True

    # 3. Accept "City, ST" / "City ST" state signals
    for state in US_STATES:
        ambiguous = state in _AMBIGUOUS_STATE_CODES
        flags = 0 if ambiguous else re.IGNORECASE
        # Comma form: "Dallas, TX"
        if re.search(rf",\s*{state}(?![A-Za-z])", text, flags):
            return True
        # No-comma form: "Dallas TX" (only for unambiguous codes, so
        # "Java or Python" can never be read as Oregon)
        if not ambiguous and re.search(
            rf"[A-Z][a-z]+(?:\s+[A-Z][a-z]+)?\s+{state}(?![A-Za-z])", text
        ):
            return True

    # 4. Accept major US city names
    for city in US_CITIES:
        if _contains_term(text, city):
            return True

    return False


# Canonical lead/filter status constants (docs/04 §5.1)
PENDING_STATUS = "pending"
MISMATCHED_STATUS = "mismatched_role"


def classify_post(
    post_text: str,
    target_role: str,
    exclusion_keywords: Optional[List[str]] = None,
) -> Tuple[bool, str, str]:
    """
    Strict relevance & domain classification (TRD §3.5, FR-3.2).

    Returns (is_match, status, reason):
      - (False, "non_usa", ...)           skipped - no US signal / non-US indicator
      - (False, "w2_only", ...)           skipped - W2-only or full-time-only
      - (False, "bench_marketing", ...)   skipped - bench / hotlist solicitation
      - (False, "mismatched_role", ...)   persisted as filtered (domain mismatch)
      - (False, "exclusion_keyword", ...) skipped - candidate-specific exclusion term
      - (True, "pending", ...)            persisted as actionable
    """
    text = _normalize_for_filter(post_text if isinstance(post_text, str) else "")
    if not text.strip():
        return False, "non_usa", "Empty post text"

    # 1. Geographic validation (stage 1)
    if not is_usa_job(text):
        return False, "non_usa", "No US location signal (or non-US indicator matched)"

    # 2. C2C eligibility - W2-only / full-time-only posts are not C2C
    for term in W2_ONLY_TERMS:
        if _contains_term(text, term):
            return False, "w2_only", f"W2/full-time-only term: {term}"

    # 3. Bench-marketing / consultant-hotlist exclusion
    for phrase in BENCH_MARKETING_PHRASES:
        if _contains_term(text, phrase):
            return False, "bench_marketing", f"Bench-marketing phrase: {phrase}"

    # 4. Domain match against the declared title (not body prose, so
    #    "Work closely with the QA team" does not flag a developer post)
    domain_key = _domain_key_for_role(target_role)
    title = _extract_declared_title(text)
    mismatch = _find_domain_mismatch(title, domain_key)
    if mismatch:
        return (
            False,
            MISMATCHED_STATUS,
            f"Declared title '{title}' does not match the {domain_key} domain (matched: {mismatch})",
        )

    # 5. Candidate-specific exclusion keywords. Domain-indicator keywords are
    #    judged on the declared role head only (same precision rule as step 4);
    #    all other exclusion terms are scanned across the full post text.
    domain_terms = {
        term.lower()
        for terms in DOMAIN_MISMATCH_INDICATORS.values()
        for term in terms
    }
    role_head = _role_head(title)
    for keyword in exclusion_keywords or []:
        scope = role_head if keyword.lower() in domain_terms else text
        if _contains_term(scope, keyword):
            return False, "exclusion_keyword", f"Exclusion keyword: {keyword}"

    return True, PENDING_STATUS, "passed"


def matches_strict_filter(job_text: str, candidate_id: str) -> Tuple[bool, str]:
    """
    Strict filtering for job postings against a registered candidate.
    Returns (passes, reason). An unknown candidate is a typed rejection
    ("unknown_candidate"), never an uncaught KeyError.
    """
    if candidate_id not in CANDIDATE_ROLES:
        return False, "unknown_candidate"

    roles = CANDIDATE_ROLES[candidate_id]
    is_match, status, _reason = classify_post(
        job_text,
        roles.get("primary_role", ""),
        roles.get("exclusion_keywords", []),
    )
    if is_match:
        return True, "passed"
    return False, status


def validate_config() -> bool:
    """
    Validate entire configuration. Prints errors to stdout.
    Returns True if valid, False otherwise.
    """
    errors = validate_clients_config()
    if errors:
        print("Configuration validation failed:")
        for err in errors:
            print(f"  ERROR: {err}")
        return False
    print("Configuration validation passed.")
    return True


if __name__ == "__main__":
    # CLI test: python client_config.py
    print("=== Client Config Validation ===")
    print(f"CLIENTS: {list(CLIENTS.keys())}")
    print(f"CANDIDATE_ROLES: {list(CANDIDATE_ROLES.keys())}")
    print(f"JD_KEYWORDS count: {len(JD_KEYWORDS)}")
    print(f"NON_USA_INDICATORS: {len(NON_USA_INDICATORS)}")
    print(f"BENCH_PHRASES: {len(BENCH_PHRASES)}")

    print()
    valid = validate_config()

    if valid:
        for cid in CLIENTS:
            try:
                resume = get_resume_path(cid)
                print(f"  {cid}: resume resolved -> {resume}")
            except FileNotFoundError as e:
                print(f"  {cid}: {e}")
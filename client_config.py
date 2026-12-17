"""
Client Configuration Module
Recruitment and Outreach Automation System

Defines candidate profiles (CLIENTS), role targeting (CANDIDATE_ROLES),
and shared filtering/hooking constants used across the pipeline.

All values are exact blueprint specifications — no placeholders.
"""

from pathlib import Path
from typing import Dict, List, Any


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
    "GraphQL",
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


def is_usa_job(job_text: str) -> bool:
    """
    Check if a job posting is US-based.
    Returns True if US city/state or explicit US term found,
    False if any NON_USA_INDICATORS found.
    """
    text_lower = job_text.lower()

    # Check for non-US indicators first
    for indicator in NON_USA_INDICATORS:
        if indicator.lower() in text_lower:
            return False

    # Check for explicit US terms
    us_terms = ["united states", "usa", "u.s.", "remote - us", "remote - usa", "remote united states"]
    for term in us_terms:
        if term in text_lower:
            return True

    # Check for US city/state patterns (e.g., "Dallas, TX", "Remote - Dallas, TX")
    for state in US_STATES:
        # Match patterns like "Dallas, TX" or "Dallas TX" or "Remote - Dallas, TX"
        import re
        pattern = rf"\b\w+,?\s*{re.escape(state)}\b"
        if re.search(pattern, job_text):
            return True

    for city in US_CITIES:
        pattern = rf"\b{re.escape(city)}\b"
        if re.search(pattern, job_text):
            return True

    return False


def matches_strict_filter(job_text: str, candidate_id: str) -> tuple[bool, str]:
    """
    Strict filtering for job postings.
    Returns (passes, reason).
    """
    text_lower = job_text.lower()

    # 1. Must be US-based
    if not is_usa_job(job_text):
        return False, "non_usa"

    # 2. Must be C2C-eligible (not W2-only or full-time-only)
    w2_only_terms = ["w2 only", "w-2 only", "w2-only", "w-2 only", "full-time only", "fulltime only"]
    for term in w2_only_terms:
        if term in job_text.lower():
            return False, "w2_only"

    # 3. Bench marketing exclusion
    for phrase in BENCH_PHRASES:
        if phrase in job_text.lower():
            return False, "bench_marketing"

    # 4. Domain mismatch check
    # Determine candidate's target domain from primary_role
    primary = CANDIDATE_ROLES[candidate_id]["primary_role"].lower()
    domain_key = "developer"  # default
    if "data engineer" in primary:
        domain_key = "data_engineer"
    elif "data scientist" in primary or "ml engineer" in primary:
        domain_key = "data_scientist"

    mismatches = DOMAIN_MISMATCH_INDICATORS.get(domain_key, [])
    for mismatch in mismatches:
        if mismatch.lower() in job_text.lower():
            return False, "mismatched_role"

    # 5. Candidate-specific exclusion keywords
    for kw in CANDIDATE_ROLES[candidate_id]["exclusion_keywords"]:
        if kw.lower() in job_text.lower():
            return False, "exclusion_keyword"

    return True, "passed"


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
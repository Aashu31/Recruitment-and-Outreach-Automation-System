"""
LinkedIn Content Search & Scraper Module
Recruitment and Outreach Automation System

Authenticated headless scraping of US C2C recruiter posts with:
- Session.json authentication (headless)
- Exact query syntax with geoUrn=103644278, past-24h, date_posted sort
- 6-pass scroll with "See more" expansion
- Post card extraction for downstream clipboard URL interceptor and email/profile extraction
"""

import os
import re
import urllib.parse
from datetime import datetime
from typing import List, Dict, Any, Optional, Tuple, Set
from playwright.sync_api import sync_playwright, Page, BrowserContext, Browser, Locator
from client_config import get_search_roles, get_exclusion_keywords, CANDIDATE_ROLES
from csv_store import append_recruiter, auto_migrate_csvs, load_recruiters, RECRUITERS_HEADERS
from env_loader import load_env

# Try to import BeautifulSoup for text node parsing
try:
    from bs4 import BeautifulSoup
    HAS_BS4 = True
except ImportError:
    HAS_BS4 = False


# =============================================================================
# Three-Dots Clipboard URL Interceptor (Sub-Phase 2.3)
# =============================================================================

def grant_clipboard_permissions(context: BrowserContext) -> None:
    """
    Grant clipboard-read and clipboard-write permissions to the browser context
    for LinkedIn domain. Must be called after context creation and before navigation.
    """
    try:
        context.grant_permissions(["clipboard-read", "clipboard-write"], origin="https://www.linkedin.com")
    except Exception:
        # Permissions may already be granted or not supported in some contexts
        pass


def extract_post_url_via_clipboard(page: Page, card: Locator, timeout_ms: int = 5000) -> str:
    """
    Three-Dots Clipboard URL Interceptor (Sub-Phase 2.3).
    
    Exact flow per blueprint:
    1. Scroll card to center of viewport.
    2. Clear clipboard via navigator.clipboard.writeText('').
    3. Click the three-dots menu button (aria-label*='control menu for post').
    5. Click "Copy link" menu item.
    6. Read clipboard via navigator.clipboard.readText().
    6. Strip query parameters from URL.
    7. Dismiss any lingering menu with Escape.
    
    Returns:
        Clean post URL (scheme + netloc + path only) or empty string on failure.
    """
    try:
        # 1. Scroll card to center of viewport
        card.evaluate("el => el.scrollIntoView({block: 'center', behavior: 'smooth'})")
        page.wait_for_timeout(300)  # Brief wait for scroll to complete
        
        # 2. Clear clipboard first to avoid stale URL contamination
        page.evaluate("async () => await navigator.clipboard.writeText('')")
        page.wait_for_timeout(200)
        
        # 3. Locate and click the three-dots menu button
        menu_button = card.locator(THREE_DOTS_MENU_SELECTOR).first
        if not menu_button.count():
            return ""
        
        menu_button.click()
        page.wait_for_timeout(500)  # Wait for dropdown to render
        
        # 4. Find and click "Copy link" menu item
        copy_link = page.locator(COPY_LINK_MENU_ITEM).first
        if not copy_link.count():
            # Dismiss menu and return empty
            page.keyboard.press("Escape")
            return ""
        
        copy_link.click()
        page.wait_for_timeout(500)  # Wait for clipboard write
        
        # 5. Read clipboard content
        clipboard_text = page.evaluate("async () => await navigator.clipboard.readText()")
        
        # 7. Dismiss any lingering menu
        page.keyboard.press("Escape")
        page.wait_for_timeout(200)
        
        # 6. Clean URL: strip query parameters, keep scheme + netloc + path
        if clipboard_text and clipboard_text.startswith("https://www.linkedin.com"):
            parsed = urllib.parse.urlsplit(clipboard_text.strip())
            clean_url = urllib.parse.urlunsplit((
                parsed.scheme,
                parsed.netloc,
                parsed.path,
                "",  # No query
                ""   # No fragment
            ))
            return clean_url
        
        return ""
        
    except Exception as e:
        # Graceful failure: dismiss menu, log warning, return empty
        try:
            page.keyboard.press("Escape")
        except Exception:
            pass
        # Log warning (no crash, no crash loop)
        print(f"  [CLIPBOARD WARN] URL extraction failed: {type(e).__name__}")
        return ""


# =============================================================================
# Contact Extraction Helpers (Sub-Phase 2.4)
# =============================================================================

def extract_emails_from_card(card: Locator, raw_text: str) -> List[str]:
    """
    Extract recruiter email addresses from a post card.
    
    Priority order:
    1. mailto: anchor links (a[href^='mailto:']) - strip 'mailto:' and query params
    2. Whitespace-separated text nodes via regex on BeautifulSoup-parsed text
    
    Returns deduplicated, lowercase, normalized emails in order of discovery.
    """
    emails: List[str] = []
    seen: Set[str] = set()
    
    def normalize_email(email: str) -> str:
        """Normalize email: lowercase, strip trailing punctuation, remove mailto: and query params."""
        email = email.strip().lower()
        # Remove mailto: prefix
        if email.startswith("mailto:"):
            email = email[7:]
        # Strip query parameters
        if "?" in email:
            email = email.split("?")[0]
        # Strip trailing punctuation that might be captured
        email = email.rstrip(".,;)")
        return email
    
    def add_email(email: str) -> None:
        """Add email if valid and not seen."""
        normalized = normalize_email(email)
        # Validate with regex
        if EMAIL_REGEX.fullmatch(normalized) and normalized not in seen:
            seen.add(normalized)
            emails.append(normalized)
    
    try:
        # 1. Check mailto: links first (highest priority)
        mailto_links = card.locator("a[href^='mailto:']").all()
        for link in mailto_links:
            href = link.get_attribute("href") or ""
            if href.startswith("mailto:"):
                email = href[7:]  # Remove "mailto:" prefix
                # Split on ? to remove query params
                if "?" in email:
                    email = email.split("?")[0]
                add_email(email)
    except Exception:
        pass
    
    try:
        # 2. Extract from text nodes (whitespace-separated)
        # Get full HTML of card for BeautifulSoup parsing
        html = card.inner_html()
        if HAS_BS4 and html:
            soup = BeautifulSoup(html, "html.parser")
            # Get text, split by whitespace to find emails
            text = soup.get_text(" ")
            # Find all email-like patterns
            email_matches = EMAIL_REGEX.findall(text)
            for email in email_matches:
                add_email(email)
        else:
            # Fallback: use raw text from Playwright
            text = card.inner_text()
            email_matches = EMAIL_REGEX.findall(text)
            for email in email_matches:
                add_email(email)
    except Exception:
        pass
    
    return emails


def extract_recruiter_name(card: Locator) -> str:
    """
    Extract recruiter name from LinkedIn profile link (/in/).
    
    Locates a[href*='/in/'] anchor, extracts visible display name,
    strips connection degree badges (• 2nd, • 3rd+), extra whitespace.
    
    Returns "Unknown Recruiter" if no valid profile link found.
    """
    try:
        # Find all /in/ links in the card
        profile_links = card.locator("a[href*='/in/']").all()
        
        for link in profile_links:
            href = link.get_attribute("href") or ""
            if "/in/" not in href:
                continue
            
            # Get visible text of the link
            name = link.inner_text().strip()
            
            # Clean up the name
            # Remove connection degree badges (• 2nd, • 3rd+, etc.)
            name = re.sub(r"\s*[•●]\s*(1st|2nd|3rd\+?|3rd|1st|2nd|3rd)", "", name, flags=re.IGNORECASE)
            # Remove connection count if present (e.g., "500+ connections")
            name = re.sub(r"\s*\d+\+?\s*connections?", "", name, flags=re.IGNORECASE)
            # Remove degree indicators
            name = re.sub(r"\s*(1st|2nd|3rd|3rd\+)\s*", " ", name, flags=re.IGNORECASE)
            # Clean up extra whitespace
            name = re.sub(r"\s+", " ", name).strip()
            # Remove common LinkedIn suffixes
            name = re.sub(r"\s*\|\s*LinkedIn\s*$", "", name, flags=re.IGNORECASE)
            
            # Validate: must have some meaningful content
            if len(name) >= 2 and not name.lower() in ["unknown", "linkedin", "member"]:
                return name
    except Exception:
        pass
    
    return "Unknown Recruiter"


def clean_job_description(text: str) -> str:
    """
    Clean and normalize job description text.
    
    - Normalizes whitespace (collapse multiple spaces/tabs)
    - Preserves meaningful line breaks (for bullet lists, paragraphs)
    - Removes zero-width spaces and other invisible characters
    - Strips leading/trailing whitespace
    """
    if not text:
        return ""
    
    # Replace zero-width and other invisible chars
    text = text.replace("\u200b", "").replace("\ufeff", "")
    
    # Normalize line endings
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    
    # Collapse multiple spaces/tabs (but preserve line breaks)
    lines = text.split("\n")
    cleaned_lines = []
    for line in lines:
        # Collapse multiple spaces/tabs within line
        line = re.sub(r"[ \t]+", " ", line).strip()
        if line:  # Only keep non-empty lines
            cleaned_lines.append(line)
    
    # Join with single newlines, collapse multiple consecutive newlines
    result = "\n".join(cleaned_lines)
    result = re.sub(r"\n{3,}", "\n\n", result)
    
    return result.strip()


def extract_post_data(card: Locator) -> Dict[str, Any]:
    """
    Extract recruiter name, email, post URL, and job description from a post card.
    Returns dict with keys matching csv_store.py schema.
    """
    data = {
        "recruiter_name": "",
        "recruiter_email": "",
        "role": "",
        "post_url": "",
        "job_description": "",
        "email_sent_status": "pending",
        "timestamp": datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
    }

    try:
        # Get full post text (expanded after "See more" click)
        text_elements = card.locator(POST_TEXT_SELECTOR).all()
        full_text = "\n".join([elem.inner_text() for elem in text_elements])
        data["job_description"] = clean_job_description(full_text)
        
        # Extract recruiter email (Sub-Phase 2.4)
        emails = extract_emails_from_card(card, full_text)
        if emails:
            data["recruiter_email"] = emails[0]  # Use first valid email
        
        # Extract recruiter name from profile link (Sub-Phase 2.4)
        data["recruiter_name"] = extract_recruiter_name(card)
        
    except Exception as e:
        print(f"  [EXTRACT WARN] Failed to extract post data: {type(e).__name__}")
    
    return data


# =============================================================================
# Constants & Configuration
# =============================================================================

# LinkedIn content search base URL
LINKEDIN_SEARCH_URL = "https://www.linkedin.com/search/results/content/"

# Query parameters (exact blueprint values)
SEARCH_PARAMS = {
    "datePosted": "past-24h",      # Last 24 hours
    "sortBy": "date_posted",       # Sort by date (most recent)
    "geoUrn": "103644278",         # United States
}

# Selectors
POST_CARD_SELECTOR = "div.feed-shared-update-v2, div.occludable-update, div.update-components-actor"
SEE_MORE_SELECTOR = "button.see-more-less__see-more, button[data-test-id='see-more'], button.feed-shared-inline-show-more-text__see-more-less-toggle"
POST_TEXT_SELECTOR = "div.feed-shared-text, div.update-components-text, span.break-words"
THREE_DOTS_MENU_SELECTOR = "button[aria-label*='control menu for post'], button[data-control-name='post_menu'], button[aria-label*='More actions']"
COPY_LINK_MENU_ITEM = "div[role='menuitem']:has-text('Copy link'), button:has-text('Copy link'), a:has-text('Copy link')"

# Email regex (matches standard email format)
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")


# =============================================================================
# Session & Browser Context Management
# =============================================================================

def create_authenticated_context(playwright, headless: bool = True) -> Tuple[Browser, BrowserContext]:
    """
    Create authenticated browser context from session.json with clipboard permissions.
    Returns (browser, context) tuple.
    Raises RuntimeError if session.json is missing/invalid.
    """
    if not os.path.exists("session.json"):
        raise RuntimeError(
            "session.json not found. Run Option 2 (Setup/Test LinkedIn Login Session) "
            "in main.py to create a valid session."
        )

    browser = playwright.chromium.launch(headless=True)
    context = browser.new_context(storage_state="session.json")
    # Grant clipboard permissions for clipboard URL interceptor
    grant_clipboard_permissions(context)
    return browser, context


def verify_session(context: BrowserContext) -> bool:
    """
    Verify the session is still authenticated by checking for global nav on feed.
    Returns True if authenticated, False otherwise.
    """
    page = context.new_page()
    try:
        page.goto("https://www.linkedin.com/feed/", wait_until="domcontentloaded", timeout=30000)
        # Check for global navigation (authenticated)
        page.wait_for_selector("nav.global-nav", timeout=10000)
        return True
    except Exception:
        return False
    finally:
        page.close()


def get_authenticated_browser(playwright) -> Tuple[Browser, BrowserContext]:
    """
    Get authenticated browser and context, with validation.
    Reusable for Option 8 batch mode (single session init).
    """
    browser, context = create_authenticated_context(playwright)
    if not verify_session(context):
        context.close()
        browser.close()
        raise RuntimeError(
            "LinkedIn session expired or invalid. "
            "Run Option 2 (Setup/Test LinkedIn Login Session) in main.py to re-authenticate."
        )
    return browser, context


# =============================================================================
# Query Builder
# =============================================================================

def build_search_query(role: str) -> str:
    """
    Build the exact search query per blueprint:
    "<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"
    """
    # Escape the role for safe URL encoding
    role_escaped = urllib.parse.quote(role.strip())
    # The exact query format from blueprint
    query = f'"{role}" + C2C -hotlist -fulltime -"available consultants" -Bench'
    return urllib.parse.quote(query)


def build_search_url(query: str) -> str:
    """Build the full LinkedIn content search URL with all filters."""
    params = {
        "keywords": query,
        "datePosted": "past-24h",
        "sortBy": "date_posted",
        "geoUrn": "103644278",
    }
    param_str = "&".join(f"{k}={v}" for k, v in params.items())
    return f"{LINKEDIN_SEARCH_URL}?{param_str}"


# =============================================================================
# Feed Scrolling & "See More" Expansion
# =============================================================================

def scroll_feed(page: Page, passes: int = 6) -> None:
    """
    Scroll the feed 'passes' times with pauses to load lazy content.
    """
    for i in range(passes):
        # Scroll down progressively
        page.evaluate("window.scrollBy(0, document.body.scrollHeight * 0.8)")
        page.wait_for_timeout(800)  # Pause for lazy loading
        # Small random-ish delay to appear human-like
        page.wait_for_timeout(200)


def expand_see_more_buttons(page: Page) -> int:
    """
    Find and click all visible 'See more' buttons to expand truncated posts.
    Returns count of buttons clicked.
    """
    clicked = 0
    try:
        # Find all visible see-more buttons
        buttons = page.locator(SEE_MORE_SELECTOR).all()
        for btn in buttons:
            try:
                if btn.is_visible():
                    btn.click()
                    page.wait_for_timeout(300)
                    clicked += 1
            except Exception:
                continue
    except Exception:
        pass
    return clicked


def collect_post_cards(page: Page) -> List[Locator]:
    """
    Return list of post card locators currently rendered in the feed.
    """
    cards = page.locator(POST_CARD_SELECTOR).all()
    return cards


# =============================================================================
# High-Level Scraping Pipeline
# =============================================================================

def scrape_candidate_roles(candidate_id: str, browser: Browser, context: BrowserContext) -> List[Dict[str, Any]]:
    """
    Scrape every configured search role for one candidate.

    Per card: extract (2.4) -> clipboard URL (2.3) -> strict filter (2.5) ->
    persist to recruiters.csv as `pending` or `mismatched_role`.
    Returns the inserted lead records (exactly the 7 recruiters.csv keys).
    """
    roles_config = CANDIDATE_ROLES.get(candidate_id, {})
    search_roles = roles_config.get("search_roles", [])
    if not search_roles:
        print(f"  [SCRAPER] No search roles configured for '{candidate_id}'")
        return []

    target_role = roles_config.get("primary_role", "")
    exclusion_keywords = roles_config.get("exclusion_keywords", [])

    # De-dupe key (recruiter_email, post_url). Seed with rows already on disk
    # so a re-scrape of the same post is never appended twice.
    seen_keys: Set[Tuple[str, str]] = set()
    try:
        for row in load_recruiters():
            existing_email = (row.get("recruiter_email") or "").strip().lower()
            if existing_email:
                seen_keys.add((existing_email, (row.get("post_url") or "").strip()))
    except Exception:
        pass

    stats = {
        "total_cards": 0,
        "emails_found": 0,
        "no_email_skipped": 0,
        "rejected_non_usa": 0,
        "rejected_bench": 0,
        "rejected_w2": 0,
        "rejected_exclusion": 0,
        "tagged_mismatch": 0,
        "saved_pending": 0,
        "saved_mismatched": 0,
        "duplicates_skipped": 0,
    }

    inserted_leads: List[Dict[str, Any]] = []
    page = context.new_page()

    try:
        for role in search_roles:
            search_url = build_search_url(role)
            print(f"  [SCRAPER] Searching: {role}")

            try:
                page.goto(search_url, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_selector(POST_CARD_SELECTOR, timeout=15000)

                # 6 scroll passes with "See more" expansion (TRD §3.3)
                for _ in range(6):
                    scroll_feed(page, passes=1)
                    expand_see_more_buttons(page)

                cards = collect_post_cards(page)
                stats["total_cards"] += len(cards)

                for card in cards:
                    lead = extract_post_data(card)
                    lead["role"] = role

                    # Canonical post URL via three-dots clipboard (2.3)
                    post_url = extract_post_url_via_clipboard(page, card)
                    if post_url:
                        lead["post_url"] = post_url

                    # Expanded post text (cleaned JD when available)
                    post_text = lead.get("job_description") or ""
                    if not post_text:
                        try:
                            post_text = card.inner_text()
                        except Exception:
                            post_text = ""

                    is_match, status, reason = matches_strict_filter(
                        post_text, target_role, exclusion_keywords
                    )
                    lead["email_sent_status"] = PENDING_STATUS if is_match else status

                    has_email = bool((lead.get("recruiter_email") or "").strip())
                    if has_email:
                        stats["emails_found"] += 1
                    else:
                        stats["no_email_skipped"] += 1

                    if status == "non_usa":
                        stats["rejected_non_usa"] += 1
                    elif status == "bench_marketing":
                        stats["rejected_bench"] += 1
                    elif status == "w2_only":
                        stats["rejected_w2"] += 1
                    elif status == "exclusion_keyword":
                        stats["rejected_exclusion"] += 1
                    elif status == MISMATCHED_STATUS:
                        stats["tagged_mismatch"] += 1
                        print(f"    [FILTER] mismatched_role: {reason}")

                    # Persist only pending / mismatched_role rows carrying an
                    # email; skipped spam/non-US rows never reach the CSV.
                    if status in (PENDING_STATUS, MISMATCHED_STATUS) and has_email:
                        if save_lead_to_csv(lead, seen_keys):
                            if status == PENDING_STATUS:
                                stats["saved_pending"] += 1
                            else:
                                stats["saved_mismatched"] += 1
                            # Return exactly the 7 canonical recruiters.csv keys
                            clean_lead = {
                                field: lead.get(field, "") for field in RECRUITERS_HEADERS
                            }
                            clean_lead["recruiter_email"] = (
                                clean_lead.get("recruiter_email") or ""
                            ).strip().lower()
                            inserted_leads.append(clean_lead)
                        else:
                            stats["duplicates_skipped"] += 1

            except Exception as e:
                print(f"  [SCRAPER ERROR] Role '{role}' failed: {e}")
                continue

    finally:
        page.close()

    print(f"  [SCRAPER SUMMARY] Candidate: {candidate_id}")
    print(
        f"    Cards scanned: {stats['total_cards']} | Emails found: {stats['emails_found']}"
        f" | No email (skipped): {stats['no_email_skipped']}"
    )
    print(
        f"    Rejected: non-US {stats['rejected_non_usa']} | bench {stats['rejected_bench']}"
        f" | W2/full-time {stats['rejected_w2']} | exclusion {stats['rejected_exclusion']}"
    )
    print(
        f"    Tagged mismatched_role: {stats['tagged_mismatch']}"
        f" | Saved pending: {stats['saved_pending']} | Saved mismatched: {stats['saved_mismatched']}"
        f" | Duplicates skipped: {stats['duplicates_skipped']}"
    )

    return inserted_leads


# =============================================================================
# Strict Filtering & Geographic Validation (Sub-Phase 2.5)
# =============================================================================

# Bench-marketing / consultant-hotlist phrases (GOV-4.2). Same semantic class
# as the query's -hotlist / -"available consultants" / -Bench operators.
BENCH_MARKETING_PHRASES: List[str] = [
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

# Status values written to recruiters.csv for scraped rows (docs/04 §5.1)
PENDING_STATUS = "pending"
MISMATCHED_STATUS = "mismatched_role"

# Filter outcomes that are skipped entirely (never persisted to recruiters.csv)
# non_usa | w2_only | bench_marketing | exclusion_keyword  (see matches_strict_filter)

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
# Python", "based in ...", "contact me"). For these we require the code to be
# uppercase before accepting it as a location signal.
_AMBIGUOUS_STATE_CODES = {"OR", "IN", "ME", "OK", "HI", "DE", "LA", "MS", "PA", "AL", "AR", "ID", "OH"}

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


def _normalize_for_filter(text: str) -> str:
    """Normalize dash variants so location/bench phrases match consistently."""
    return (
        (text or "")
        .replace("\u2013", "-")   # en dash
        .replace("\u2014", "-")   # em dash
        .replace("\u2212", "-")   # minus sign
    )


def _contains_term(text: str, term: str) -> bool:
    """
    Case-insensitive, whole-word phrase match.

    Word boundaries keep short terms honest: "India" must not match
    "Indianapolis", "QA" must not match "QAtest", and the EST/PST timezone
    terms must not match "latest"/"request".
    """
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


# Splits a declared title at the point where secondary skills/context begin:
# "Java Developer with DevOps" -> "Java Developer"; "QA Engineer - Dallas" -> "QA Engineer"
_TITLE_HEAD_SPLIT = re.compile(r"\b(?:with|having|plus|including|and)\b|[(\-/\u2013\u2014|,]", re.IGNORECASE)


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
    from client_config import DOMAIN_MISMATCH_INDICATORS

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
    from client_config import NON_USA_INDICATORS, US_STATES, US_CITIES

    text = _normalize_for_filter(job_text)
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


def matches_strict_filter(
    post_text: str,
    target_role: str,
    exclusion_keywords: Optional[List[str]] = None,
) -> Tuple[bool, str, str]:
    """
    Stage 2 strict relevance & domain filter (TRD §3.5, FR-3.2).

    Returns (is_match, status, reason):
      - ("non_usa")            skipped - no US signal / non-US indicator
      - ("w2_only")            skipped - W2-only or full-time-only
      - ("bench_marketing")    skipped - bench / hotlist solicitation
      - ("exclusion_keyword")  skipped - candidate-specific exclusion term
      - ("mismatched_role")    persisted as filtered (domain mismatch)
      - ("pending")            persisted as actionable
    """
    from client_config import DOMAIN_MISMATCH_INDICATORS

    text = _normalize_for_filter(post_text)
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


def save_lead_to_csv(lead: Dict[str, Any], seen_keys: Set[Tuple[str, str]]) -> bool:
    """
    Persist one lead to recruiters.csv (Phase 1.4 helper, 7-column schema).

    Only rows classified `pending` or `mismatched_role` with an extracted
    email are written; skipped spam/non-US/W2 rows never reach the CSV.
    De-duplicates on (recruiter_email, post_url) within the scrape run.

    Returns True when a row was appended, False when skipped.
    """
    email = (lead.get("recruiter_email") or "").strip().lower()
    post_url = (lead.get("post_url") or "").strip()
    status = lead.get("email_sent_status") or ""

    if status not in (PENDING_STATUS, MISMATCHED_STATUS):
        return False
    if not email:
        return False  # zero-email posts are skipped before persistence (2.4)

    key = (email, post_url)
    if key in seen_keys:
        return False

    append_recruiter(
        recruiter_name=lead.get("recruiter_name", ""),
        recruiter_email=email,
        role=lead.get("role", ""),
        post_url=post_url,
        job_description=lead.get("job_description", ""),
        email_sent_status=status,
    )
    seen_keys.add(key)
    return True


# =============================================================================
# High-Level Batch Scraping (for Option 8)
# =============================================================================

def scrape_all_candidates(browser: Browser, context: BrowserContext) -> Dict[str, List[Dict[str, Any]]]:
    """
    Scrape all candidates from CANDIDATE_ROLES.
    Returns dict mapping candidate_id -> list of leads.
    """
    from client_config import CANDIDATE_ROLES

    results = {}
    for candidate_id in CANDIDATE_ROLES:
        print(f"[SCRAPER] Candidate: {candidate_id}")
        leads = scrape_candidate_roles(candidate_id, browser, context)
        results[candidate_id] = leads
        print(f"  Found {len(leads)} leads for {candidate_id}")
    return results


# =============================================================================
# Self-Test / Verification
# =============================================================================

def run_verification() -> bool:
    """
    Self-test checklist for Phase 2 (Sub-Phases 2.2 - 2.5).

    Covers query/URL builders, email regex, geographic filter, bench/W2
    exclusion, title-scoped domain mismatch, and recruiters.csv persistence
    with in-run de-duplication and ISO timestamps (temp CSV - never touches
    the real recruiters.csv).
    """
    print("=== Phase 2 Verification (2.2 - 2.5) ===")

    # 1. Query builder
    print("1. Query builder...")
    query = build_search_query("Java Developer")
    assert "Java%20Developer" in query or "Java+Developer" in query
    assert "C2C" in query
    assert "hotlist" in query
    assert "fulltime" in query
    assert "available%20consultants" in query
    assert "Bench" in query
    print("  [OK] Query format correct")

    # 2. URL builder
    print("2. URL builder...")
    url = build_search_url("Java Developer")
    assert "geoUrn=103644278" in url
    assert "datePosted=past-24h" in url
    assert "sortBy=date_posted" in url
    print("  [OK] URL contains all required params")

    # 3. Email regex
    print("3. Email regex...")
    assert EMAIL_REGEX.search("test@example.com")
    assert EMAIL_REGEX.search("name.last@company.org")
    assert not EMAIL_REGEX.search("not-an-email")
    print("  [OK] Email regex works")

    # 4. is_usa_job - rejections
    print("4. is_usa_job...")
    for bad in (
        "Java Developer in Pune",
        "Java Developer in Noida",
        "Java Developer in India",
        "Java Developer in Toronto, Canada",
        "Java Developer in Bengaluru, India",
    ):
        assert is_usa_job(bad) is False, bad
    # 4b. is_usa_job - US signals accepted
    for good in (
        "Java Developer in Dallas, TX",
        "Java Developer - USA",
        "Java Developer - United States",
        "Java Developer Remote - US",
        "Java Developer EST",
        "Java Developer in New York, NY",
        "Java Developer in Indianapolis, IN",
    ):
        assert is_usa_job(good) is True, good
    # 4c. False-positive guards for state-code words / substrings
    assert is_usa_job("Java Developer. Must know Java OR Python. Remote worldwide.") is False
    assert is_usa_job("Java Developer. Must know Java or Python.") is False
    assert is_usa_job("Java Developer in Pune, India, or remote") is False
    print("  [OK] is_usa_job rejects Pune/Noida/India/Canada, accepts Dallas, TX / US terms")

    from client_config import CANDIDATE_ROLES
    safi_role = CANDIDATE_ROLES["safi"]["primary_role"]
    safi_excl = CANDIDATE_ROLES["safi"]["exclusion_keywords"]

    # 5. Bench-marketing exclusion
    print("5. Bench-marketing exclusion...")
    for phrase in ("on my bench", "candidate available", "marketing my consultant", "hotlist"):
        ok, status, _ = matches_strict_filter(
            f"Java Developer in Dallas, TX. {phrase}.", safi_role, safi_excl
        )
        assert ok is False and status == "bench_marketing", phrase
    print("  [OK] bench phrases -> bench_marketing (skipped)")

    # 6. W2-only / full-time-only exclusion
    print("6. W2-only / full-time-only exclusion...")
    for term in ("W2 only", "Full-time only"):
        ok, status, _ = matches_strict_filter(
            f"Java Developer in Dallas, TX. {term}.", safi_role, safi_excl
        )
        assert ok is False and status == "w2_only", term
    print("  [OK] W2/full-time-only -> w2_only (skipped)")

    # 7. Domain mismatch is title-scoped and tagged mismatched_role
    print("7. Domain mismatch classification...")
    ok, status, _ = matches_strict_filter(
        "QA Engineer in Dallas, TX. Selenium.", safi_role, safi_excl
    )
    assert ok is False and status == "mismatched_role"
    ok, status, _ = matches_strict_filter(
        "Salesforce Developer in Austin, TX.", safi_role, safi_excl
    )
    assert ok is False and status == "mismatched_role"
    # Domain term mentioned in body prose must NOT flag a developer post
    ok, status, _ = matches_strict_filter(
        "Java Developer in Dallas, TX. Work closely with the QA team.",
        safi_role, safi_excl,
    )
    assert ok is True and status == "pending", (ok, status)
    # A mismatched skill mentioned after the role head does not change the role
    ok, status, _ = matches_strict_filter(
        "Java Developer with DevOps exposure in Dallas, TX.", safi_role, safi_excl
    )
    assert ok is True and status == "pending", (ok, status)
    # ...but the mismatched domain leading the title still does
    ok, status, _ = matches_strict_filter(
        "DevOps Engineer with Java in Dallas, TX.", safi_role, safi_excl
    )
    assert ok is False and status == "mismatched_role"
    # Valid US C2C post passes both stages
    ok, status, _ = matches_strict_filter(
        "Java Full Stack Developer C2C in Dallas, TX. Spring Boot, React. Email: john@company.com",
        safi_role, safi_excl,
    )
    assert ok is True and status == "pending"
    # Candidate-specific exclusion keyword still applies
    ok, status, _ = matches_strict_filter(
        "Java Developer in Dallas, TX. Active security clearance required.",
        safi_role, ["security clearance"],
    )
    assert ok is False and status == "exclusion_keyword"
    # Non-US posts are skipped before any persistence
    ok, status, _ = matches_strict_filter(
        "Java Developer in Pune, India. Email: john@company.com", safi_role, safi_excl
    )
    assert ok is False and status == "non_usa"
    print("  [OK] QA/Salesforce title -> mismatched_role; body prose does not flag")

    # 8. recruiters.csv persistence + de-duplication (temporary CSV)
    print("8. recruiters.csv persistence / de-duplication...")
    import csv as _csv
    import tempfile
    import csv_store as _csv_store

    original_path = _csv_store.RECRUITERS_CSV
    with tempfile.TemporaryDirectory() as tmp:
        _csv_store.RECRUITERS_CSV = os.path.join(tmp, "recruiters.csv")
        try:
            seen = set()
            lead = {
                "recruiter_name": "Jane Doe",
                "recruiter_email": "Jane.Doe@Example.com",
                "role": "Java Developer",
                "post_url": "https://www.linkedin.com/posts/jane_activity-1",
                "job_description": clean_job_description(
                    "Java Developer\n- Spring Boot\n- Dallas, TX\nJosé — 5 yrs"
                ),
                "email_sent_status": "pending",
            }
            assert save_lead_to_csv(lead, seen) is True
            assert save_lead_to_csv(lead, seen) is False  # in-run dedupe
            # Skipped classifications / missing email never reach the CSV
            assert save_lead_to_csv({**lead, "email_sent_status": "non_usa"}, seen) is False
            assert save_lead_to_csv({**lead, "email_sent_status": "bench_marketing"}, seen) is False
            assert save_lead_to_csv({**lead, "recruiter_email": ""}, seen) is False
            # mismatched_role rows with an email ARE persisted, tagged
            assert save_lead_to_csv(
                {
                    **lead,
                    "recruiter_email": "qa@example.com",
                    "role": "QA Engineer",
                    "email_sent_status": "mismatched_role",
                },
                seen,
            ) is True

            with open(_csv_store.RECRUITERS_CSV, "r", encoding="utf-8", newline="") as f:
                raw_rows = list(_csv.DictReader(f))
            assert len(raw_rows) == 2, raw_rows
            first = raw_rows[0]
            assert list(first.keys()) == _csv_store.RECRUITERS_HEADERS
            assert first["recruiter_email"] == "jane.doe@example.com"
            assert first["email_sent_status"] == "pending"
            assert re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}", first["timestamp"]), first["timestamp"]
            assert "\n" in first["job_description"]
            assert "José" in first["job_description"]
            assert raw_rows[1]["email_sent_status"] == "mismatched_role"
            assert raw_rows[1]["role"] == "QA Engineer"
            assert set(raw_rows[0].keys()) == {
                "recruiter_name", "recruiter_email", "role", "post_url",
                "job_description", "email_sent_status", "timestamp",
            }
        finally:
            _csv_store.RECRUITERS_CSV = original_path
    print("  [OK] valid rows append with ISO timestamps + UTF-8 multiline JD; pending/mismatched_role only; deduped")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    run_verification()
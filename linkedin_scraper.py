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
from csv_store import append_recruiter, auto_migrate_csvs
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


def extract_post_url_via_clipboard(page: Page, card: Locator, timeout_ms: int = 5000) -> str:
    """
    Alias for extract_post_url_via_clipboard for backward compatibility.
    """
    return extract_post_url_via_clipboard(page, card)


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
# Post Card Extraction (for Sub-Phases 2.3 & 2.4)
# =============================================================================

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
        # Get full post text
        text_elements = card.locator(POST_TEXT_SELECTOR).all()
        full_text = "\n".join([elem.inner_text() for elem in text_elements])
        data["job_description"] = full_text.strip()

        # Extract email from full text
        email_matches = EMAIL_REGEX.findall(full_text)
        if email_matches:
            data["recruiter_email"] = email_matches[0]

        # Extract recruiter name from profile link (if present)
        # Look for /in/ links in the card
        profile_links = card.locator("a[href*='/in/']").all()
        for link in profile_links:
            href = link.get_attribute("href") or ""
            if "/in/" in href:
                # Extract name from profile URL
                match = re.search(r"/in/([^/?]+)", href)
                if match:
                    data["recruiter_name"] = match.group(1).replace("-", " ").title()
                    break

    except Exception:
        pass

    return data


# =============================================================================
# High-Level Scraping Pipeline
# =============================================================================

def scrape_candidate_roles(candidate_id: str, browser: Browser, context: BrowserContext) -> List[Dict[str, Any]]:
    """
    Scrape all search roles for a single candidate.
    Returns list of lead records ready for csv_store.append_recruiter().
    """
    roles_config = CANDIDATE_ROLES.get(candidate_id, {})
    search_roles = roles_config.get("search_roles", [])
    if not search_roles:
        return []

    all_leads = []
    page = context.new_page()

    try:
        for role in search_roles:
            query = build_search_query(role)
            search_url = build_search_url(role)

            print(f"  [SCRAPER] Searching: {role}")

            try:
                page.goto(search_url, wait_until="domcontentloaded", timeout=60000)
                page.wait_for_selector(POST_CARD_SELECTOR, timeout=15000)

                # Scroll 6 passes with "See more" expansion
                for pass_num in range(6):
                    scroll_feed(page, passes=1)
                    expand_see_more_buttons(page)

                # Collect post cards
                cards = collect_post_cards(page)

                for card in cards:
                    # Extract base post data (name, email, JD)
                    lead = extract_post_data(card)
                    lead["role"] = role  # Set the search role
                    
                    # Extract post URL via clipboard interceptor (Sub-Phase 2.3)
                    post_url = extract_post_url_via_clipboard(page, card)
                    if post_url:
                        lead["post_url"] = post_url
                    
                    # Apply strict filtering
                    passes, reason = matches_strict_filter(card, role)
                    if passes:
                        lead["email_sent_status"] = "pending"
                    else:
                        lead["email_sent_status"] = "mismatched_role"

                    all_leads.append(lead)

            except Exception as e:
                print(f"  [SCRAPER ERROR] Role '{role}' failed: {e}")
                continue

    finally:
        page.close()

    return all_leads


# =============================================================================
# Strict Filtering (from client_config blueprint)
# =============================================================================

def is_usa_job(job_text: str) -> bool:
    """
    Check if job is US-based using NON_USA_INDICATORS and US location signals.
    """
    from client_config import NON_USA_INDICATORS, US_STATES, US_CITIES

    text_lower = job_text.lower()

    # Check for non-US indicators
    for indicator in NON_USA_INDICATORS:
        if indicator.lower() in text_lower:
            return False

    # Check for explicit US terms
    us_terms = ["united states", "usa", "u.s.", "remote - us", "remote - usa"]
    for term in us_terms:
        if term in text_lower:
            return True

    # Check for US city/state
    for state in US_STATES:
        import re
        if re.search(rf"\b\w+,?\s*{re.escape(state)}\b", job_text, re.IGNORECASE):
            return True

    for city in US_CITIES:
        if re.search(rf"\b{re.escape(city)}\b", job_text, re.IGNORECASE):
            return True

    return False


def matches_strict_filter(card: Locator, role: str) -> Tuple[bool, str]:
    """
    Strict filtering per blueprint:
    - Must be US-based
    - Must be C2C-eligible (not W2-only/full-time-only)
    - Not bench marketing
    - Domain match vs candidate's target role
    Returns (passes, reason).
    """
    # Get full card text
    try:
        text = card.inner_text()
    except Exception:
        return False, "extract_failed"

    text_lower = card.inner_text().lower()

    # 1. Must be US-based
    if not is_usa_job(card.inner_text()):
        return False, "non_usa"

    # 2. C2C-eligible (not W2-only/full-time-only)
    w2_terms = ["w2 only", "w-2 only", "w2-only", "full-time only", "fulltime only"]
    for term in ["w2 only", "full-time only", "fulltime only"]:
        if term in card.inner_text().lower():
            return False, "w2_only"

    # 3. Bench marketing exclusion
    bench_phrases = [
        "on my bench", "candidate available", "available consultants",
        "marketing my consultant", "hotlist", "bench consultants",
        "available for immediate start", "bench resources", "consultants available", "on bench"
    ]
    for phrase in bench_phrases:
        if phrase in card.inner_text().lower():
            return False, "bench_marketing"

    # 4. Domain mismatch check
    # (This would be per-candidate; simplified here)
    # The actual domain check is candidate-specific and done in matches_strict_filter with candidate_id

    return True, "passed"


def matches_strict_filter_candidate(card_text: str, candidate_id: str) -> Tuple[bool, str]:
    """
    Candidate-specific strict filtering using client_config exclusion keywords
    and domain mismatch indicators.
    """
    from client_config import get_exclusion_keywords, CANDIDATE_ROLES, BENCH_PHRASES, NON_USA_INDICATORS, US_STATES, US_CITIES, DOMAIN_MISMATCH_INDICATORS

    text_lower = card_text.lower()

    # Non-US check
    for indicator in NON_USA_INDICATORS:
        if indicator.lower() in card_text.lower():
            return False, "non_usa"

    # US location positive check
    us_found = False
    for state in US_STATES:
        if re.search(rf"\b\w+,?\s*{re.escape(state)}\b", card_text, re.IGNORECASE):
            us_found = True
            break
    for city in US_CITIES:
        if re.search(rf"\b{re.escape(city)}\b", card_text, re.IGNORECASE):
            us_found = True
            break
    if not us_found and "united states" not in card_text.lower() and "usa" not in card_text.lower() and "u.s." not in card_text.lower():
        return False, "non_usa"

    # W2-only / full-time-only
    for term in ["w2 only", "full-time only", "fulltime only"]:
        if term in card_text.lower():
            return False, "w2_only"

    # Bench phrases
    for phrase in BENCH_PHRASES:
        if phrase in card_text.lower():
            return False, "bench_marketing"

    # Exclusion keywords
    candidate_id = candidate_id  # from caller
    if candidate_id in CANDIDATE_ROLES:
        for kw in CANDIDATE_ROLES.get(candidate_id, {}).get("exclusion_keywords", []):
            if kw.lower() in card_text.lower():
                return False, "exclusion_keyword"

    # Domain mismatch
    primary = CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", "").lower()
    domain_key = "developer"
    if "data engineer" in primary:
        domain_key = "data_engineer"
    elif "data scientist" in primary or "ml engineer" in primary:
        domain_key = "data_scientist"

    from client_config import DOMAIN_MISMATCH_INDICATORS
    mismatches = DOMAIN_MISMATCH_INDICATORS.get(domain_key, [])
    for mismatch in DOMAIN_MISMATCH_INDICATORS.get(domain_key, []):
        if mismatch.lower() in card_text.lower():
            return False, "mismatched_role"

    return True, "passed"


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
    Verification checklist for Sub-Phase 2.2.
    """
    print("=== Phase 2.2 Verification ===")
    all_pass = True

    # 1. Query builder
    print("1. Query builder...")
    query = build_search_query("Java Developer")
    assert "Java+Developer" in query or "Java%20Developer" in query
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

    # 4. is_usa_job
    print("4. is_usa_job...")
    assert is_usa_job("Java Developer in Dallas, TX") == True
    assert is_usa_job("Java Developer in Pune, India") == False
    assert is_usa_job("Remote - US, Java Developer") == True
    print("  [OK] is_usa_job works")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    run_verification()
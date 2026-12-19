"""
LinkedIn Content Search & Scraper Module
Recruitment and Outreach Automation System

Authenticated headless scraping of US C2C recruiter posts with:
- Persistent profile (linkedin_profile/) authentication, session.json fallback (headless)
- Exact query syntax with geoUrn=103644278, past-24h, date_posted sort
- 6-pass scroll with "See more" expansion
- Post card extraction for downstream clipboard URL interceptor and email/profile extraction
"""

import os
import re
import time
import urllib.parse
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple, Set
from playwright.sync_api import sync_playwright, Page, BrowserContext, Browser, Locator
from client_config import (
    CANDIDATE_ROLES,
    CLIENTS,
    classify_post,
    is_usa_job,
    BENCH_MARKETING_PHRASES,
    W2_ONLY_TERMS,
    US_LOCATION_TERMS,
    PENDING_STATUS,
    MISMATCHED_STATUS,
    NON_USA_INDICATORS,
    US_STATES,
    US_CITIES,
    DOMAIN_MISMATCH_INDICATORS,
    get_search_roles,
    get_exclusion_keywords,
)
from csv_store import append_recruiter, auto_migrate_csvs, load_recruiters, RECRUITERS_HEADERS
from env_loader import load_env
import linkedin_login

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
    2. Clear clipboard via navigator.clipboard.writeText('') so a stale/previous
       card URL can never be read if this card's Copy link fails.
    3. Click the three-dots menu button (aria-label*='control menu for post').
    4. Click "Copy link" menu item.
    5. Read clipboard via navigator.clipboard.readText().
    6. Strip query parameters/fragment from the URL and validate it is a
       canonical LinkedIn post URL.
    7. Dismiss any lingering menu with Escape.

    Returns:
        Clean canonical post URL or empty string on failure.
    """
    try:
        # 1. Scroll card to center of viewport
        card.evaluate("el => el.scrollIntoView({block: 'center', behavior: 'smooth'})")
        page.wait_for_timeout(300)  # Brief wait for scroll to complete

        # 2. Clear clipboard BEFORE opening menu / clicking "Copy link"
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
            page.keyboard.press("Escape")
            return ""

        copy_link.click()
        page.wait_for_timeout(500)  # Wait for clipboard write

        # 5. Read clipboard content
        clipboard_text = page.evaluate("async () => await navigator.clipboard.readText()")

        # 7. Dismiss any lingering menu
        page.keyboard.press("Escape")
        page.wait_for_timeout(200)

        # 6. Validate + clean URL: LinkedIn host, https, no query/fragment
        if not isinstance(clipboard_text, str):
            return ""
        candidate_url = clipboard_text.strip()
        if not candidate_url or any(ch.isspace() for ch in candidate_url):
            return ""
        parsed = urllib.parse.urlsplit(candidate_url)
        if parsed.scheme.lower() != "https" or parsed.username or parsed.password:
            return ""
        try:
            host = (parsed.hostname or "").lower()
        except ValueError:
            return ""
        if host not in ("www.linkedin.com", "linkedin.com"):
            return ""
        path = parsed.path or ""
        if not path.startswith("/") or len(path) <= 1:
            return ""
        canonical_netloc = "www.linkedin.com" if host == "linkedin.com" else host
        clean_url = urllib.parse.urlunsplit(("https", canonical_netloc, path, "", ""))
        return clean_url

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
    1. mailto: anchor links (a[href^='mailto:']) - strip 'mailto:', query/fragment
    2. Whitespace-separated text nodes via regex on BeautifulSoup-parsed text
       (fallback to raw_text / inner_text when parsing is unavailable)

    Returns deduplicated, lowercase, normalized emails in order of discovery.
    """
    emails: List[str] = []
    seen: Set[str] = set()

    def normalize_email(email: str) -> str:
        """Normalize: strip mailto:/query/fragment, lowercase, clean trailing punctuation."""
        email = str(email or "").strip()
        if email.lower().startswith("mailto:"):
            email = email[7:].strip()
        if "?" in email:
            email = email.split("?", 1)[0]
        if "#" in email:
            email = email.split("#", 1)[0]
        try:
            email = urllib.parse.unquote(email)
        except Exception:
            pass
        email = email.strip().strip("<>\"'").strip().lower()
        # Strip trailing punctuation that prose may attach to an address
        email = email.rstrip(".,;:!?)]}>\"'")
        return email

    def add_email(email: str) -> None:
        """Add email if valid and not already seen (case-insensitive)."""
        normalized = normalize_email(email)
        if normalized and EMAIL_REGEX.fullmatch(normalized) and normalized not in seen:
            seen.add(normalized)
            emails.append(normalized)

    try:
        # 1. Check mailto: links first (highest priority)
        mailto_links = card.locator("a[href^='mailto:']").all()
        for link in mailto_links:
            href = (link.get_attribute("href") or "").strip()
            if href.lower().startswith("mailto:"):
                add_email(href)
    except Exception:
        pass

    # 2. Regex over whitespace-separated text nodes
    text = ""
    try:
        html = card.inner_html()
        if HAS_BS4 and html:
            soup = BeautifulSoup(html, "html.parser")
            text = soup.get_text(" ")
        else:
            text = raw_text or ""
    except Exception:
        text = raw_text or ""
    if text:
        try:
            for email in EMAIL_REGEX.findall(text):
                add_email(email)
        except Exception:
            pass

    return emails


def _name_from_profile_slug(href: str) -> str:
    """Derive a display name from a LinkedIn `/in/<slug>` profile URL."""
    try:
        parsed = urllib.parse.urlsplit(href.strip())
        path = parsed.path or ""
        lowered = path.lower()
        marker = "/in/"
        idx = lowered.find(marker)
        if idx == -1:
            return ""
        remainder = path[idx + len(marker):]
        slug = remainder.split("/", 1)[0].strip()
        if not slug:
            return ""
        slug = urllib.parse.unquote(slug)
        name = re.sub(r"[-_]+", " ", slug).strip()
        parts = [p for p in name.split() if p]
        # LinkedIn slugs often append a numeric/hex disambiguator
        if len(parts) > 1 and re.fullmatch(r"\d+|[0-9a-f]{6,}", parts[-1], re.IGNORECASE):
            parts.pop()
        name = " ".join(parts).strip()
        if len(name) < 2 or name.lower() in {"unknown", "linkedin", "member"}:
            return ""
        return name.title()
    except Exception:
        return ""


def extract_recruiter_name(card: Locator) -> str:
    """
    Extract recruiter name from LinkedIn profile link (/in/).

    Locates a[href*='/in/'] anchors, extracts the visible display name
    (cleaning degree badges / connection counts), and falls back to the
    profile URL slug when display text is unavailable.

    Returns "Unknown Recruiter" if no valid profile link/name found.
    """
    try:
        profile_links = card.locator("a[href*='/in/']").all()
        fallback_name = ""

        for link in profile_links:
            href = (link.get_attribute("href") or "").strip()
            if "/in/" not in href.lower():
                continue
            if not fallback_name:
                fallback_name = _name_from_profile_slug(href)

            try:
                raw_name = link.inner_text() or ""
            except Exception:
                raw_name = ""
            # Profile anchor text can wrap name + degree + headline lines
            lines = [line.strip() for line in raw_name.splitlines() if line.strip()]
            name = lines[0] if lines else ""
            if name:
                # Remove connection degree badges (• 2nd, • 3rd+, etc.)
                name = re.sub(
                    r"\s*[•●·]\s*(?:1st|2nd|3rd\+?)(?![A-Za-z0-9])",
                    "",
                    name,
                    flags=re.IGNORECASE,
                )
                # Remove connection counts (e.g., "500+ connections")
                name = re.sub(
                    r"\s*\b\d+\+?\s*connections?\b",
                    "",
                    name,
                    flags=re.IGNORECASE,
                )
                # Remove standalone degree indicators
                name = re.sub(
                    r"(?:^|\s)\b(?:1st|2nd|3rd\+?)\b(?=\s|$)",
                    " ",
                    name,
                    flags=re.IGNORECASE,
                )
                # Remove common LinkedIn suffixes
                name = re.sub(r"\s*\|\s*LinkedIn\s*$", "", name, flags=re.IGNORECASE)
                name = re.sub(r"\s+", " ", name).strip(" \t•●·|,-")

            if (
                len(name) >= 2
                and name.lower() not in {"unknown", "linkedin", "member"}
                and "/in/" not in name.lower()
            ):
                return name

        if fallback_name:
            return fallback_name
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
        parts: List[str] = []
        for elem in text_elements:
            try:
                part = elem.inner_text()
            except Exception:
                continue
            if part:
                parts.append(part)
        full_text = "\n".join(parts)
        if not full_text.strip():
            try:
                full_text = card.inner_text() or ""
            except Exception:
                full_text = ""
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

# Selectors. NOTE: LinkedIn now renders post cards as plain DIVs with
# obfuscated/hashed class names, so the legacy class selectors below no
# longer match anything (verified live). Current cards are located
# structurally via each post's "control menu" button and marked with
# data-scraper-card (see _mark_post_cards); legacy selectors remain as a
# fallback for older markup (e.g. the feed).
POST_CARD_SELECTOR = "div.feed-shared-update-v2, div.occludable-update, div.update-components-actor"
POST_CARD_MARKER_SELECTOR = "div[data-scraper-card='1']"
SEE_MORE_SELECTOR = "button.see-more-less__see-more, button[data-test-id='see-more'], button.feed-shared-inline-show-more-text__see-more-less-toggle, button:has-text('See more')"
POST_TEXT_SELECTOR = "div.feed-shared-text, div.update-components-text, span.break-words"
THREE_DOTS_MENU_SELECTOR = "button[aria-label*='control menu' i], button[data-control-name='post_menu'], button[aria-label*='More actions' i]"
COPY_LINK_MENU_ITEM = "div[role='menuitem']:has-text('Copy link'), button:has-text('Copy link'), a:has-text('Copy link')"

# Email regex (matches standard email format)
EMAIL_REGEX = re.compile(r"[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}")


# =============================================================================
# Session & Browser Context Management
# =============================================================================

def _is_auth_redirect_url(url: object) -> bool:
    """Detect LinkedIn login/authwall/checkpoint redirects (expired session)."""
    if not isinstance(url, str) or not url:
        return False
    try:
        parsed = urllib.parse.urlsplit(url)
    except ValueError:
        return False
    host = (parsed.hostname or "").lower()
    if host not in ("www.linkedin.com", "linkedin.com"):
        return False
    path = (parsed.path or "").lower()
    return any(
        marker in path
        for marker in ("/login", "/authwall", "/checkpoint", "/uas/login", "/signup")
    )


def create_authenticated_context(playwright, headless: bool = True) -> Tuple[Optional[Browser], BrowserContext]:
    """
    Create an authenticated browser context with clipboard permissions.

    Preference order:
    1. Persistent profile (linkedin_profile/) when it exists - keeps the
       same cookies/localStorage/device trust as the Option 2 login, with
       the operator's detected real timezone/locale (never a hardcoded
       foreign timezone, fake geolocation, or proxy; the US geoUrn search
       parameter below is a search filter, unrelated to browser context).
    2. session.json fallback via a regular browser context (unchanged
       call shape; Chromium inherits the OS timezone/locale here, matching
       the values detected at login).

    Returns (browser, context); browser is None for a persistent context
    (closing the context closes the browser). Callers must guard
    ``browser.close()`` accordingly.
    Raises RuntimeError if neither source yields an authenticated session.
    """
    if linkedin_login.has_persistent_profile():
        try:
            context = playwright.chromium.launch_persistent_context(
                user_data_dir=str(linkedin_login.get_profile_dir()),
                headless=headless,
                **linkedin_login.get_login_context_options(),
            )
            grant_clipboard_permissions(context)
            return None, context
        except Exception:
            pass  # fall through to the session.json context below

    if not linkedin_login.is_session_valid():
        raise RuntimeError(
            "session.json not found or invalid (missing authenticated li_at cookie) "
            "and no persistent linkedin_profile/ is available. "
            "Run Option 2 (Setup/Test LinkedIn Login Session) in main.py to create a valid session."
        )

    session_path = str(Path(linkedin_login.SESSION_FILE))
    browser = playwright.chromium.launch(headless=headless)
    try:
        context = browser.new_context(storage_state=session_path)
    except Exception:
        try:
            browser.close()
        except Exception:
            pass
        raise
    # Grant clipboard permissions for clipboard URL interceptor
    grant_clipboard_permissions(context)
    return browser, context


def verify_session(context: BrowserContext) -> bool:
    """
    Verify the session is still authenticated by checking for global nav on feed
    and rejecting redirects to login/authwall/checkpoint pages.
    Returns True if authenticated, False otherwise.
    """
    try:
        page = context.new_page()
    except Exception:
        return False
    try:
        page.goto("https://www.linkedin.com/feed/", wait_until="domcontentloaded", timeout=30000)
        if _is_auth_redirect_url(getattr(page, "url", "")):
            return False
        # Check for the authenticated header (combined selector: LinkedIn
        # dropped the old .global-nav class; see linkedin_login.GLOBAL_NAV_SELECTOR)
        page.wait_for_selector(linkedin_login.GLOBAL_NAV_SELECTOR, timeout=10000)
        if _is_auth_redirect_url(getattr(page, "url", "")):
            return False
        return True
    except Exception:
        return False
    finally:
        try:
            page.close()
        except Exception:
            pass


def get_authenticated_browser(playwright, headless: bool = True) -> Tuple[Optional[Browser], BrowserContext]:
    """
    Get authenticated browser and context, with validation.
    Reusable for Option 8 batch mode (single session init).

    After the session verifies as authenticated, session.json is
    atomically refreshed from the live context so renewed cookies are
    not lost between runs (a refresh failure never fails the scrape).
    """
    browser, context = create_authenticated_context(playwright, headless=headless)
    if not verify_session(context):
        try:
            context.close()
        except Exception:
            pass
        try:
            if browser is not None:
                browser.close()
        except Exception:
            pass
        raise RuntimeError(
            "LinkedIn session expired or invalid. "
            "Run Option 2 (Setup/Test LinkedIn Login Session) in main.py to re-authenticate."
        )
    try:
        linkedin_login.refresh_session_from_context(context)
    except Exception:
        pass  # refresh is best-effort; the verified session is still usable
    return browser, context


# =============================================================================
# Query Builder
# =============================================================================

def build_search_query(role: str) -> str:
    """
    Build the exact search query per blueprint:
    <Role> + C2C -hotlist -fulltime -"available consultants" -Bench

    Returns the URL-encoded query value (spaces as %20, quotes as %22).
    """
    clean_role = " ".join(str(role or "").split())
    query = f'{clean_role} + C2C -hotlist -fulltime -"available consultants" -Bench'
    return urllib.parse.quote(query, safe="")


def build_search_url(role: str) -> str:
    """Build the full LinkedIn content search URL with all locked filters."""
    query = build_search_query(role)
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


_MARK_POST_CARDS_JS = """
() => {
  const root = document.querySelector('main') || document;
  document.querySelectorAll('[data-scraper-card]').forEach(e => e.removeAttribute('data-scraper-card'));
  const label = b => (b.getAttribute('aria-label') || '').toLowerCase();
  const statsKey = el => [
    el.querySelectorAll('button').length,
    el.querySelectorAll("a[href*='/in/']").length,
    (el.innerText || '').length,
  ].join('|');
  const btns = Array.from(root.querySelectorAll('button'))
    .filter(b => label(b).includes('control menu'));
  const seen = new Set();
  let marked = 0;
  for (const btn of btns) {
    // Card = first DIV ancestor that looks like a whole post (reaction /
    // action buttons + post text), not just the author header row.
    let el = btn.parentElement;
    let card = null;
    while (el && el.tagName === 'DIV') {
      const buttons = el.querySelectorAll('button').length;
      const textLen = (el.innerText || '').length;
      if (buttons >= 3 && textLen > 100) { card = el; break; }
      el = el.parentElement;
    }
    if (!card) continue;
    // Climb single-child wrapper DIVs (identical stats) to the outermost
    // wrapper that still contains exactly this one post.
    while (card.parentElement && card.parentElement.tagName === 'DIV'
        && statsKey(card.parentElement) === statsKey(card)) {
      card = card.parentElement;
    }
    if (!seen.has(card)) {
      seen.add(card);
      card.setAttribute('data-scraper-card', '1');
      marked++;
    }
  }
  return marked;
}
"""


def _mark_post_cards(page: Page) -> int:
    """
    Mark current post-card containers with data-scraper-card="1" via a
    structural JS heuristic (hashed CSS classes make class selectors
    useless). Returns how many cards were marked (0 on any failure).
    """
    try:
        marked = page.evaluate(_MARK_POST_CARDS_JS)
    except Exception:
        return 0
    return marked if isinstance(marked, int) and not isinstance(marked, bool) and marked > 0 else 0


def _wait_for_post_cards(page: Page, timeout_ms: int = 30000) -> bool:
    """
    Wait until post cards are rendered: marked structural cards first,
    legacy class-selector cards as fallback. Raises TimeoutError with
    diagnostics (handled per-role by the caller) instead of hanging on a
    single stale selector.
    """
    deadline = time.monotonic() + max(timeout_ms, 0) / 1000.0
    while True:
        if _mark_post_cards(page) > 0:
            return True
        try:
            if page.locator(POST_CARD_SELECTOR).count() > 0:
                return True
        except Exception:
            pass
        if time.monotonic() >= deadline:
            raise TimeoutError(
                "Timed out waiting for LinkedIn post cards "
                f"(marked=0, legacy selector={POST_CARD_SELECTOR!r})"
            )
        try:
            page.wait_for_timeout(500)
        except Exception:
            time.sleep(0.25)


def collect_post_cards(page: Page) -> List[Locator]:
    """
    Return list of post card locators currently rendered in the feed.
    Prefers structurally marked cards (current LinkedIn markup); falls
    back to the legacy class selector.
    """
    if _mark_post_cards(page) > 0:
        return page.locator(POST_CARD_MARKER_SELECTOR).all()
    return page.locator(POST_CARD_SELECTOR).all()


# =============================================================================
# High-Level Scraping Pipeline
# =============================================================================

def scrape_candidate_roles(candidate_id: str, browser: Browser, context: BrowserContext) -> List[Dict[str, Any]]:
    """
    Scrape every configured search role for one candidate.

    Per card: extract (2.4) -> clipboard URL (2.3) -> strict filter (2.5) ->
    persist to recruiters.csv as `pending` or `mismatched_role`.
    A single card's failure is logged and skipped without aborting the pass.
    Browser/context are owned by the caller (reusable across candidates/batch).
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
        "cards_errored": 0,
    }

    inserted_leads: List[Dict[str, Any]] = []
    page = context.new_page()

    try:
        for role in search_roles:
            search_url = build_search_url(role)
            print(f"  [SCRAPER] Searching: {role}")

            try:
                page.goto(search_url, wait_until="domcontentloaded", timeout=60000)
                if _is_auth_redirect_url(getattr(page, "url", "")):
                    print(
                        "  [SCRAPER ERROR] LinkedIn session expired (redirected to login). "
                        "Aborting scrape."
                    )
                    break
                _wait_for_post_cards(page, timeout_ms=30000)

                # 6 scroll passes with "See more" expansion (TRD §3.2-3.3)
                for _ in range(6):
                    scroll_feed(page, passes=1)
                    expand_see_more_buttons(page)

                cards = collect_post_cards(page)
                stats["total_cards"] += len(cards)

                for card_index, card in enumerate(cards):
                    try:
                        lead = extract_post_data(card)
                        lead["role"] = role

                        # Canonical post URL via three-dots clipboard (2.3).
                        # Clipboard failures degrade to an empty URL rather
                        # than discarding the card's lead.
                        try:
                            post_url = extract_post_url_via_clipboard(page, card)
                        except Exception:
                            post_url = ""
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

                        # Persist only pending / mismatched_role rows carrying
                        # an email; skipped spam/non-US rows never reach CSV.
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
                        stats["cards_errored"] += 1
                        print(
                            f"    [SCRAPER WARN] Skipped card {card_index + 1} for "
                            f"role '{role}': {type(e).__name__}"
                        )
                        continue

            except Exception as e:
                print(f"  [SCRAPER ERROR] Role '{role}' failed: {e}")
                continue

    finally:
        try:
            page.close()
        except Exception:
            pass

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
        f" | Cards errored: {stats['cards_errored']}"
    )

    return inserted_leads


# =============================================================================
# Strict Filtering & Geographic Validation (Sub-Phase 2.5)
# =============================================================================

# Public filter constants/functions are re-exported from client_config (single
# source of truth): BENCH_MARKETING_PHRASES, W2_ONLY_TERMS, US_LOCATION_TERMS,
# PENDING_STATUS, MISMATCHED_STATUS, NON_USA_INDICATORS, is_usa_job, etc.

def matches_strict_filter(
    post_text: str,
    target_role: str,
    exclusion_keywords: Optional[List[str]] = None,
) -> Tuple[bool, str, str]:
    """
    Stage 2 strict relevance & domain filter wrapper (TRD §3.5, FR-3.2).

    Delegates to client_config.classify_post() so the scraper and Gmail sender
    share one implementation. Returns (is_match, status, reason):
      - (False, "non_usa", ...)            skipped
      - (False, "w2_only", ...)            skipped
      - (False, "bench_marketing", ...)    skipped
      - (False, "exclusion_keyword", ...)  skipped
      - (False, "mismatched_role", ...)    persisted as filtered
      - (True, "pending", ...)             persisted as actionable
    """
    return classify_post(post_text, target_role, exclusion_keywords)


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
    Scrape all candidates registered in CLIENTS (keys mirror CANDIDATE_ROLES).
    Returns dict mapping candidate_id -> list of leads.
    """
    from client_config import CLIENTS

    results = {}
    for candidate_id in CLIENTS:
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
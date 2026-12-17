"""
LinkedIn Login & Session Persistence Module
Recruitment and Outreach Automation System

Headful login flow with 2FA/CAPTCHA support, global navigation detection,
and Playwright storage state persistence to session.json.
"""

from __future__ import annotations

import json
import os
from pathlib import Path
from typing import TYPE_CHECKING, Optional

# Load environment variables
from env_loader import load_env

if TYPE_CHECKING:
    from playwright.sync_api import BrowserContext, Page

# Constants
SESSION_FILE = Path("session.json")
LINKEDIN_LOGIN_URL = "https://www.linkedin.com/login"
LINKEDIN_FEED_URL = "https://www.linkedin.com/feed/"
GLOBAL_NAV_SELECTOR = "nav.global-nav"  # Authenticated feed global navigation
LOGIN_FORM_SELECTOR = "form.login__form"
USERNAME_SELECTOR = "#username"
PASSWORD_SELECTOR = "#password"
SUBMIT_SELECTOR = "button[type='submit']"

# Cookie LinkedIn uses to represent an authenticated session.
SESSION_COOKIE_NAME = "li_at"


# =============================================================================
# Session Validation
# =============================================================================

def _session_path() -> Path:
    """Resolve the current SESSION_FILE (re-read each call so tests can patch)."""
    return Path(SESSION_FILE)


def is_session_valid() -> bool:
    """
    Check if session.json exists and contains valid storage state with an
    authenticated LinkedIn session cookie (non-empty `li_at`).

    A storage state containing only analytics cookies (e.g., `_ga`) is not a
    logged-in session and must be rejected before any scrape/persistence.
    """
    session_path = _session_path()
    if not session_path.exists() or not session_path.is_file():
        return False
    try:
        with open(session_path, "r", encoding="utf-8") as f:
            state = json.load(f)
        if not isinstance(state, dict):
            return False
        cookies = state.get("cookies", [])
        if not isinstance(cookies, list) or not cookies:
            return False
        for cookie in cookies:
            if not isinstance(cookie, dict):
                continue
            if cookie.get("name") == SESSION_COOKIE_NAME:
                value = cookie.get("value")
                if isinstance(value, str) and value.strip():
                    return True
        return False
    except (json.JSONDecodeError, OSError, ValueError, TypeError):
        return False


def load_session_state() -> Optional[dict]:
    """
    Load session state from session.json.
    Returns the parsed state dict or None if invalid/missing.
    """
    if not is_session_valid():
        return None
    try:
        with open(_session_path(), "r", encoding="utf-8") as f:
            state = json.load(f)
        return state if isinstance(state, dict) else None
    except (OSError, json.JSONDecodeError, ValueError, TypeError):
        return None


def clear_session() -> None:
    """Remove session.json (e.g., on explicit logout or expiry)."""
    try:
        _session_path().unlink(missing_ok=True)
    except OSError:
        pass


# =============================================================================
# Headful Login Flow
# =============================================================================

def _wait_for_global_nav(page: "Page", timeout: float = 120.0) -> bool:
    """
    Wait for LinkedIn global navigation to appear, indicating successful login.
    Returns True if found within timeout, False otherwise.
    """
    try:
        page.wait_for_selector(GLOBAL_NAV_SELECTOR, timeout=timeout * 1000)
        return True
    except Exception:
        return False


def _fill_login_form(page: "Page", email: str, password: str) -> bool:
    """
    Fill the LinkedIn login form with credentials.
    Returns True if form was filled, False if form not found.
    """
    try:
        page.wait_for_selector(LOGIN_FORM_SELECTOR, timeout=10000)
        page.fill(USERNAME_SELECTOR, email)
        page.fill(PASSWORD_SELECTOR, password)
        page.click(SUBMIT_SELECTOR)
        return True
    except Exception:
        return False


def _handle_2fa_or_captcha(page: "Page", timeout: float = 300.0) -> bool:
    """
    Wait for operator to complete any 2FA/CAPTCHA challenges.
    Returns True if global nav appears, False on timeout.
    """
    print("  [LOGIN] Waiting for 2FA/CAPTCHA completion...")
    print("  [LOGIN] Complete any verification in the browser window.")
    print(f"  [LOGIN] Timeout: {timeout}s")
    return _wait_for_global_nav(page, timeout)


def _save_session(context: "BrowserContext") -> bool:
    """Save Playwright storage state to session.json (only after auth confirmed)."""
    session_path = _session_path()
    try:
        session_path.parent.mkdir(parents=True, exist_ok=True)
        context.storage_state(path=str(session_path))
        print(f"  [LOGIN] Session saved to {session_path.name}")
        return True
    except Exception as e:
        print(f"  [LOGIN ERROR] Failed to save session: {type(e).__name__}")
        return False


def setup_linkedin_session(
    headful: bool = True,
    login_timeout: float = 300.0,
    use_env_credentials: bool = True,
) -> bool:
    """
    Run the LinkedIn headful login flow and persist session.json.

    Args:
        headful: Launch browser in headful mode (visible). Set False for CI/testing.
        login_timeout: Max seconds to wait for global navigation after form submit.
        use_env_credentials: If True, pre-fill form from LINKEDIN_EMAIL/PASSWORD env vars.

    Returns:
        True if login succeeded and session.json saved, False otherwise.
    """
    load_env()

    email = os.getenv("LINKEDIN_EMAIL", "") if use_env_credentials else ""
    password = os.getenv("LINKEDIN_PASSWORD", "") if use_env_credentials else ""

    print("=== LinkedIn Login Setup ===")
    print(f"  Mode: {'Headful' if headful else 'Headless'}")
    print(f"  Credentials from .env: {'Yes' if email and password else 'No (manual entry)'}")

    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headful)
        try:
            context = browser.new_context()
            try:
                page = context.new_page()
                page.set_default_navigation_timeout(60000)
                page.goto(LINKEDIN_LOGIN_URL, wait_until="domcontentloaded", timeout=60000)

                # Fill credentials if provided
                if email and password:
                    print("  [LOGIN] Pre-filling credentials from .env...")
                    if not _fill_login_form(page, email, password):
                        print("  [LOGIN WARN] Login form not found, will wait for manual entry")
                else:
                    print("  [LOGIN] Waiting for manual credential entry...")

                # Wait for global navigation (includes any 2FA/CAPTCHA)
                if _wait_for_global_nav(page, timeout=15.0):
                    print("  [LOGIN] Already authenticated (session reused)")
                else:
                    print("  [LOGIN] Waiting for login completion (incl. 2FA/CAPTCHA)...")
                    if not _handle_2fa_or_captcha(page, timeout=login_timeout):
                        print("  [LOGIN ERROR] Login timed out or failed")
                        return False

                # Save only after authenticated navigation is confirmed
                if _save_session(context):
                    print("  [LOGIN] Success! session.json saved.")
                    return True
                return False

            except Exception as e:
                print(f"  [LOGIN ERROR] Unexpected error: {type(e).__name__}")
                return False
            finally:
                try:
                    context.close()
                except Exception:
                    pass
        finally:
            try:
                browser.close()
            except Exception:
                pass


def setup_linkedin_session_headless() -> bool:
    """
    Test if existing session.json works in headless mode.
    Used by scraper to validate before scraping.
    Returns True if headless navigation to feed succeeds with session.
    """
    if not is_session_valid():
        return False

    from playwright.sync_api import sync_playwright

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = None
        try:
            context = browser.new_context(storage_state=str(_session_path()))
            page = context.new_page()
            page.set_default_navigation_timeout(60000)
            page.goto(LINKEDIN_FEED_URL, wait_until="domcontentloaded", timeout=60000)
            # Verify authenticated by checking global nav (redirects to login fail)
            return _wait_for_global_nav(page, timeout=15.0)
        except Exception:
            return False
        finally:
            if context is not None:
                try:
                    context.close()
                except Exception:
                    pass
            try:
                browser.close()
            except Exception:
                pass


# =============================================================================
# CLI Entry Point
# =============================================================================

def main() -> int:
    """CLI entry point for Option 2: Setup/Test LinkedIn Login Session."""
    print("LinkedIn Login Setup (Option 2)")
    print("=" * 40)

    # Check if session already valid
    if is_session_valid():
        print("  [INFO] Existing session.json found and valid.")
        response = input("  Re-login anyway? (y/N): ").strip().lower()
        if response != "y":
            print("  [INFO] Keeping existing session. Exiting.")
            return 0

    success = setup_linkedin_session(headful=True, login_timeout=300.0)
    return 0 if success else 1


if __name__ == "__main__":
    exit(main())

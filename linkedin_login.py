"""
LinkedIn Login & Session Persistence Module
Recruitment and Outreach Automation System

Headful login flow with 2FA/CAPTCHA support, global navigation detection,
and Playwright storage state persistence to session.json.
"""

import os
import json
import time
from pathlib import Path
from typing import Optional, Tuple
from playwright.sync_api import sync_playwright, Page, BrowserContext

# Load environment variables
from env_loader import load_env

# Constants
SESSION_FILE = Path("session.json")
LINKEDIN_LOGIN_URL = "https://www.linkedin.com/login"
LINKEDIN_FEED_URL = "https://www.linkedin.com/feed/"
GLOBAL_NAV_SELECTOR = "nav.global-nav"  # Authenticated feed global navigation
LOGIN_FORM_SELECTOR = "form.login__form"
USERNAME_SELECTOR = "#username"
PASSWORD_SELECTOR = "#password"
SUBMIT_SELECTOR = "button[type='submit']"


# =============================================================================
# Session Validation
# =============================================================================

def is_session_valid() -> bool:
    """
    Check if session.json exists and contains valid storage state.
    Returns True if session file exists and is valid JSON with cookies.
    """
    if not Path("session.json").exists():
        return False
    try:
        with open("session.json", "r", encoding="utf-8") as f:
            state = json.load(f)
        # Must have cookies array
        cookies = state.get("cookies", [])
        return isinstance(cookies, list) and len(cookies) > 0
    except (json.JSONDecodeError, OSError):
        return False


def load_session_state() -> Optional[dict]:
    """
    Load session state from session.json.
    Returns the parsed state dict or None if invalid/missing.
    """
    if not is_session_valid():
        return None
    with open("session.json", "r", encoding="utf-8") as f:
        return json.load(f)


def clear_session() -> None:
    """Remove session.json (e.g., on explicit logout or expiry)."""
    try:
        Path("session.json").unlink(missing_ok=True)
    except OSError:
        pass


# =============================================================================
# Headful Login Flow
# =============================================================================

def _wait_for_global_nav(page: Page, timeout: float = 120.0) -> bool:
    """
    Wait for LinkedIn global navigation to appear, indicating successful login.
    Returns True if found within timeout, False otherwise.
    """
    try:
        page.wait_for_selector(GLOBAL_NAV_SELECTOR, timeout=timeout * 1000)
        return True
    except Exception:
        return False


def _fill_login_form(page: Page, email: str, password: str) -> bool:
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


def _handle_2fa_or_captcha(page: Page, timeout: float = 300.0) -> bool:
    """
    Wait for operator to complete any 2FA/CAPTCHA challenges.
    Returns True if global nav appears, False on timeout.
    """
    print("  [LOGIN] Waiting for 2FA/CAPTCHA completion...")
    print("  [LOGIN] Complete any verification in the browser window.")
    print(f"  [LOGIN] Timeout: {timeout}s")
    return _wait_for_global_nav(page, timeout)


def _save_session(context: BrowserContext) -> bool:
    """Save Playwright storage state to session.json."""
    try:
        context.storage_state(path="session.json")
        print("  [LOGIN] Session saved to session.json")
        return True
    except Exception as e:
        print(f"  [LOGIN ERROR] Failed to save session: {e}")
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

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headful)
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

            # Save session
            if _save_session(context):
                print("  [LOGIN] Success! session.json saved.")
                return True
            return False

        except Exception as e:
            print(f"  [LOGIN ERROR] Unexpected error: {e}")
            return False
        finally:
            try:
                context.close()
            except Exception:
                pass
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

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=True)
        context = browser.new_context(storage_state="session.json")
        try:
            page = context.new_page()
            page.set_default_navigation_timeout(60000)
            page.goto(LINKEDIN_FEED_URL, wait_until="domcontentloaded", timeout=60000)
            # Verify authenticated by checking global nav
            if _wait_for_global_nav(page, timeout=15.0):
                return True
            return False
        except Exception:
            return False
        finally:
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
        print(f"  [INFO] Existing session.json found and valid.")
        response = input("  Re-login anyway? (y/N): ").strip().lower()
        if response != "y":
            print("  [INFO] Keeping existing session. Exiting.")
            return 0

    success = setup_linkedin_session(headful=True, login_timeout=300.0)
    return 0 if success else 1


if __name__ == "__main__":
    exit(main())
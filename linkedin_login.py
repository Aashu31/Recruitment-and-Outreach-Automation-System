"""
LinkedIn Login & Session Persistence Module
Recruitment and Outreach Automation System

Headful login flow with 2FA/CAPTCHA support, continuous session capture,
a persistent Playwright browser profile, and atomic session.json writes.

Location alignment (Feature 2): the login context is aligned to the
operator's real machine timezone/locale (detected at runtime). No foreign
timezone/locale defaults, fake geolocation, or proxy servers are injected.
Note: LinkedIn determines the reported login city/region primarily from the
public IP address, so a VPN/proxy or ISP/mobile routing can still make a
different city appear - the pre-login diagnostics panel shows the public
IP/location LinkedIn will see before credentials are submitted.

Security: raw cookie values (e.g. the session cookie), credentials, and
.env values are never printed or logged. Playwright/Rich imports stay lazy
so this module remains importable without Playwright installed.
"""

from __future__ import annotations

import json
import locale as sys_locale
import os
import re
import sys
import tempfile
import time
import urllib.parse
import urllib.request
from datetime import datetime
from pathlib import Path
from typing import TYPE_CHECKING, Dict, List, Optional, Tuple

# Load environment variables
from env_loader import load_env

if TYPE_CHECKING:
    from playwright.sync_api import BrowserContext, Page

# Constants
SESSION_FILE = Path("session.json")
# Persistent Playwright user-data directory (profile). Kept in addition to
# session.json so cookies/localStorage/device-trust state survive across
# runs and LinkedIn prompts for 2FA less often. Listed in .gitignore.
PROFILE_DIR = Path("linkedin_profile")
LINKEDIN_LOGIN_URL = "https://www.linkedin.com/login"
LINKEDIN_FEED_URL = "https://www.linkedin.com/feed/"
GLOBAL_NAV_SELECTOR = "nav.global-nav"  # Authenticated feed global navigation
LOGIN_FORM_SELECTOR = "form.login__form"
USERNAME_SELECTOR = "#username"
PASSWORD_SELECTOR = "#password"
SUBMIT_SELECTOR = "button[type='submit']"

# Cookie LinkedIn uses to represent an authenticated session.
SESSION_COOKIE_NAME = "li_at"

# Continuous-capture polling cadence during the headful login flow.
POLL_INTERVAL_SECONDS = 2.5

# URL path markers that mean "not authenticated yet".
_AUTH_WALL_MARKERS = ("/login", "/checkpoint", "/authwall", "/uas/login", "/signup")

# Proxy environment variables watched for the diagnostics panel. Only the
# variable NAMES are ever reported - never their values (they may embed
# credentials).
_PROXY_ENV_NAMES = ("HTTP_PROXY", "HTTPS_PROXY", "ALL_PROXY")


# =============================================================================
# Path Resolution (re-read each call so tests can patch the globals)
# =============================================================================

def _session_path() -> Path:
    """Resolve the current SESSION_FILE (re-read each call so tests can patch)."""
    return Path(SESSION_FILE)


def _profile_path() -> Path:
    """Resolve the current PROFILE_DIR (re-read each call so tests can patch)."""
    return Path(PROFILE_DIR)


def get_profile_dir() -> Path:
    """Public accessor for the persistent profile directory."""
    return _profile_path()


def has_persistent_profile() -> bool:
    """True when the persistent profile directory exists and is non-empty."""
    profile_path = _profile_path()
    try:
        if not profile_path.exists() or not profile_path.is_dir():
            return False
        return any(profile_path.iterdir())
    except OSError:
        return False


# =============================================================================
# Session Validation
# =============================================================================

def _state_has_li_at(state: object) -> bool:
    """True when a storage-state dict holds a non-empty session cookie.

    The cookie value itself is never printed or logged anywhere.
    """
    if not isinstance(state, dict):
        return False
    cookies = state.get("cookies", [])
    return _cookies_have_li_at(cookies)


def _cookies_have_li_at(cookies: object) -> bool:
    """True when a Playwright cookie list holds a non-empty session cookie."""
    if not isinstance(cookies, list):
        return False
    for cookie in cookies:
        if not isinstance(cookie, dict):
            continue
        if cookie.get("name") == SESSION_COOKIE_NAME:
            value = cookie.get("value")
            if isinstance(value, str) and value.strip():
                return True
    return False


def is_session_valid() -> bool:
    """
    Check if session.json exists and contains valid storage state with an
    authenticated LinkedIn session cookie (non-empty session cookie).

    A storage state containing only analytics cookies is not a logged-in
    session and must be rejected before any scrape/persistence. The
    persistent profile (linkedin_profile/) is the other half of the login
    state; session.json is atomically refreshed from it whenever an
    authenticated session is verified, so this file remains the portable
    validity check used by main.py and the scraper startup.
    """
    session_path = _session_path()
    if not session_path.exists() or not session_path.is_file():
        return False
    try:
        with open(session_path, "r", encoding="utf-8") as f:
            state = json.load(f)
        return _state_has_li_at(state)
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
# Real Local Timezone / Locale Detection (Feature 2)
# =============================================================================
#
# Root-cause audit: neither the login flow nor the scraper previously set a
# timezone/locale/geolocation/proxy explicitly. That is normally fine, but
# making the alignment explicit (and visible in diagnostics) prevents any
# future config from silently injecting a mismatched foreign default into
# the login context, and lets the operator verify what will be sent.
#
# Detection returns None when unknown. In that case the option is OMITTED
# from the browser context entirely (Chromium then inherits the OS setting),
# rather than substituting an arbitrary foreign default.

# Windows timezone name -> IANA name (common zones; unmapped zones simply
# fall back to "omit timezone_id", which inherits the OS timezone).
_WINDOWS_TIMEZONE_MAP = {
    "India Standard Time": "Asia/Kolkata",
    "Pakistan Standard Time": "Asia/Karachi",
    "Bangladesh Standard Time": "Asia/Dhaka",
    "Sri Lanka Standard Time": "Asia/Colombo",
    "Nepal Standard Time": "Asia/Kathmandu",
    "China Standard Time": "Asia/Shanghai",
    "Hong Kong Standard Time": "Asia/Hong_Kong",
    "Singapore Standard Time": "Asia/Singapore",
    "Taipei Standard Time": "Asia/Taipei",
    "Tokyo Standard Time": "Asia/Tokyo",
    "Korea Standard Time": "Asia/Seoul",
    "SE Asia Standard Time": "Asia/Bangkok",
    "N. Central Asia Standard Time": "Asia/Novosibirsk",
    "Russian Standard Time": "Europe/Moscow",
    "Turkey Standard Time": "Europe/Istanbul",
    "Arab Standard Time": "Asia/Riyadh",
    "Arabic Standard Time": "Asia/Baghdad",
    "Iran Standard Time": "Asia/Tehran",
    "Afghanistan Standard Time": "Asia/Kabul",
    "Mauritius Standard Time": "Indian/Mauritius",
    "South Africa Standard Time": "Africa/Johannesburg",
    "GMT Standard Time": "Europe/London",
    "W. Europe Standard Time": "Europe/Berlin",
    "Central Europe Standard Time": "Europe/Budapest",
    "Romance Standard Time": "Europe/Paris",
    "E. Europe Standard Time": "Europe/Chisinau",
    "GTB Standard Time": "Europe/Bucharest",
    "Mid-Atlantic Standard Time": "Atlantic/South_Georgia",
    "UTC": "UTC",
    "AUS Eastern Standard Time": "Australia/Sydney",
    "Cen. Australia Standard Time": "Australia/Adelaide",
    "W. Australia Standard Time": "Australia/Perth",
    "New Zealand Standard Time": "Pacific/Auckland",
    "Fiji Standard Time": "Pacific/Fiji",
    "Tonga Standard Time": "Pacific/Tongatapu",
}

# Locale fallback derived from the detected timezone (language-country).
_TZ_LOCALE_FALLBACK = {
    "Asia/Kolkata": "en-IN",
    "Asia/Karachi": "en-PK",
    "Asia/Dhaka": "en-BD",
    "Asia/Colombo": "en-LK",
    "Asia/Kathmandu": "en-NP",
    "Asia/Shanghai": "zh-CN",
    "Asia/Hong_Kong": "zh-HK",
    "Asia/Singapore": "en-SG",
    "Asia/Tokyo": "ja-JP",
    "Asia/Seoul": "ko-KR",
    "Europe/London": "en-GB",
    "Australia/Sydney": "en-AU",
    "Pacific/Auckland": "en-NZ",
}

_LANGUAGE_NAMES = {
    "english": "en", "hindi": "hi", "urdu": "ur", "bengali": "bn",
    "tamil": "ta", "telugu": "te", "marathi": "mr",
    "malayalam": "ml", "german": "de", "french": "fr", "spanish": "es",
    "portuguese": "pt", "japanese": "ja", "chinese": "zh", "korean": "ko",
    "arabic": "ar", "italian": "it", "dutch": "nl",
}

_COUNTRY_NAMES = {
    "india": "IN", "united states": "US", "united kingdom": "GB",
    "pakistan": "PK", "bangladesh": "BD", "sri lanka": "LK",
    "nepal": "NP", "canada": "CA", "australia": "AU",
    "germany": "DE", "france": "FR", "japan": "JP", "china": "CN",
    "south korea": "KR", "korea": "KR", "singapore": "SG",
    "united arab emirates": "AE", "uae": "AE", "new zealand": "NZ",
    "ireland": "IE", "netherlands": "NL", "spain": "ES",
    "italy": "IT", "brazil": "BR", "hong kong": "HK",
}


def _windows_timezone_to_iana(name: object) -> Optional[str]:
    """Map a Windows timezone name to its IANA name, or None if unmapped."""
    if not isinstance(name, str):
        return None
    return _WINDOWS_TIMEZONE_MAP.get(name.strip())


def _iana_or_mapped(name: object) -> Optional[str]:
    """Accept an IANA-looking name as-is, or translate a Windows name."""
    if not isinstance(name, str):
        return None
    candidate = name.strip()
    if not candidate:
        return None
    if candidate == "UTC" or "/" in candidate:
        return candidate
    return _windows_timezone_to_iana(candidate)


def detect_local_timezone_id() -> Optional[str]:
    """
    Detect the operator's real local timezone as an IANA name.

    Order: tzlocal (if installed) -> stdlib zoneinfo key -> TZ env ->
    Windows registry TimeZoneKeyName mapped to IANA. Returns None when
    undetectable (caller then omits timezone_id so Chromium inherits the
    OS timezone instead of receiving a foreign default).
    """
    # 1. tzlocal, if installed
    try:
        from tzlocal import get_localzone_name  # type: ignore[import-not-found]

        mapped = _iana_or_mapped(get_localzone_name())
        if mapped:
            return mapped
    except Exception:
        pass

    # 2. stdlib: ZoneInfo-backed local tz exposes .key (POSIX systems)
    try:
        tzinfo = datetime.now().astimezone().tzinfo
        mapped = _iana_or_mapped(getattr(tzinfo, "key", None))
        if mapped:
            return mapped
    except Exception:
        pass

    # 3. TZ environment variable holding an IANA-looking value
    try:
        tz_env = os.environ.get("TZ", "").strip().lstrip(":")
        if tz_env and "/" in tz_env and " " not in tz_env:
            return tz_env
    except Exception:
        pass

    # 4. Windows registry fallback
    if sys.platform.startswith("win"):
        try:
            import winreg

            with winreg.OpenKey(
                winreg.HKEY_LOCAL_MACHINE,
                r"SYSTEM\CurrentControlSet\Control\TimeZoneInformation",
            ) as key:
                tz_name, _ = winreg.QueryValueEx(key, "TimeZoneKeyName")
            mapped = _windows_timezone_to_iana(tz_name)
            if mapped:
                return mapped
        except Exception:
            pass

    return None


def _locale_from_timezone(timezone_id: Optional[str]) -> Optional[str]:
    """Best-effort locale derived from a detected IANA timezone."""
    if timezone_id:
        return _TZ_LOCALE_FALLBACK.get(timezone_id)
    return None


def _normalize_locale_name(raw: object, timezone_id: Optional[str] = None) -> Optional[str]:
    """
    Normalize a system locale string to BCP-47-ish ``lang-COUNTRY`` form.

    Handles values such as "en_IN.UTF-8", "en-IN", and Windows-style
    "English_India" (full language/country names). Falls back to a
    timezone-derived locale, then None.
    """
    if isinstance(raw, str) and raw.strip():
        # Strip encoding/modifier suffixes ("en_IN.UTF-8", "en_IN@euro") but
        # keep spaces: Windows names look like "English_United Kingdom".
        token = re.split(r"[;.]", raw.strip())[0].split("@")[0].strip().replace("-", "_")
        parts = [p.strip() for p in token.split("_") if p.strip()]
        if parts:
            lang_raw = parts[0]
            lang = _LANGUAGE_NAMES.get(lang_raw.lower())
            if lang is None and len(lang_raw) == 2 and lang_raw.isalpha():
                lang = lang_raw.lower()
            if lang:
                if len(parts) >= 2:
                    country_raw = " ".join(parts[1:])
                    country = _COUNTRY_NAMES.get(country_raw.lower())
                    if country is None and len(country_raw) == 2 and country_raw.isalpha():
                        country = country_raw.upper()
                    if country:
                        return f"{lang}-{country}"
                return lang
    return _locale_from_timezone(timezone_id)


def detect_system_locale(timezone_id: Optional[str] = None) -> Optional[str]:
    """Detect the operator's system locale (e.g. en-IN), or None."""

    def _align_to_timezone(candidate: Optional[str]) -> Optional[str]:
        # Same language but a different (or missing) country than the
        # detected timezone's country -> align the country to the real
        # local timezone (e.g. system en-GB + Asia/Kolkata -> en-IN).
        if candidate and timezone_id:
            tz_locale = _locale_from_timezone(timezone_id)
            if tz_locale and candidate.split("-")[0] == tz_locale.split("-")[0]:
                return tz_locale
        return candidate

    # 1. Locale environment variables
    for var in ("LANGUAGE", "LC_ALL", "LC_CTYPE", "LANG"):
        value = os.environ.get(var, "")
        if value:
            first = value.split(":")[0]
            normalized = _normalize_locale_name(first, timezone_id)
            if normalized:
                return _align_to_timezone(normalized)

    # 2. C library / Python locale settings
    try:
        current, _encoding = sys_locale.getlocale()
        normalized = _normalize_locale_name(current, timezone_id)
        if normalized:
            return _align_to_timezone(normalized)
    except Exception:
        pass

    # 3. Timezone-derived fallback
    return _locale_from_timezone(timezone_id)


def get_login_context_options() -> Dict[str, str]:
    """
    Browser-context options aligning the login context to this machine.

    Contains only the detected ``timezone_id`` and/or ``locale`` when they
    could be determined. Intentionally NEVER contains geolocation, proxy,
    permissions, or a spoofed user-agent: LinkedIn's reported login
    location comes primarily from the public IP address, so fake/browser
    geo settings must not be injected into the Option 2 login context.
    """
    timezone_id = detect_local_timezone_id()
    locale_value = detect_system_locale(timezone_id)
    options: Dict[str, str] = {}
    if timezone_id:
        options["timezone_id"] = timezone_id
    if locale_value:
        options["locale"] = locale_value
    return options


# =============================================================================
# Proxy Detection + Public-IP Diagnostics (names/values hygiene)
# =============================================================================

def detect_proxy_env_names(env: Optional[Dict[str, str]] = None) -> List[str]:
    """
    Return the NAMES of proxy env vars that are set (HTTP_PROXY,
    HTTPS_PROXY, ALL_PROXY, case-insensitive). Values are never returned,
    logged, or printed - they may embed credentials.
    """
    source = os.environ if env is None else env
    lowered = {str(k).upper(): v for k, v in source.items()}
    return [
        name for name in _PROXY_ENV_NAMES
        if isinstance(lowered.get(name), str) and lowered[name].strip()
    ]


def fetch_public_ip_location(timeout: float = 3.0, opener=None) -> Optional[Dict[str, str]]:
    """
    Best-effort public IP / approximate city lookup (std lib only).

    This is the same public-IP location LinkedIn will primarily see, so
    the operator can verify the reported login city BEFORE signing in.
    Returns a small dict with ip/city/region/country, or None on any
    failure (offline, timeout, bad payload). Never raises.
    """
    urlopen = opener if opener is not None else urllib.request.urlopen
    endpoints = ("https://ipapi.co/json/", "http://ip-api.com/json/")
    for endpoint in endpoints:
        try:
            request = urllib.request.Request(
                endpoint,
                headers={"User-Agent": "RecruitmentOutreach/1.0"},
            )
            with urlopen(request, timeout=timeout) as response:
                raw = response.read(65536)
            if isinstance(raw, (bytes, bytearray)):
                raw = raw.decode("utf-8", errors="ignore")
            data = json.loads(raw)
            if not isinstance(data, dict):
                continue
            location = {
                "ip": str(data.get("ip") or data.get("query") or "").strip(),
                "city": str(data.get("city") or "").strip(),
                "region": str(data.get("regionName") or data.get("region") or "").strip(),
                "country": str(data.get("country_name") or data.get("country") or "").strip(),
            }
            location = {k: v for k, v in location.items() if v}
            if location.get("ip"):
                return location
        except Exception:
            continue
    return None


def get_login_diagnostics(
    check_public_ip: bool = True,
    context_options: Optional[Dict[str, str]] = None,
) -> Dict[str, object]:
    """Collect the non-sensitive pre-login diagnostic facts."""
    options = get_login_context_options() if context_options is None else context_options
    return {
        "timezone_id": options.get("timezone_id"),
        "locale": options.get("locale"),
        "proxy_env_names": detect_proxy_env_names(),
        "public_ip_location": fetch_public_ip_location() if check_public_ip else None,
    }


def _diagnostic_lines(diagnostics: Dict[str, object]) -> List[str]:
    timezone_id = diagnostics.get("timezone_id") or "system default (not overridden)"
    locale_value = diagnostics.get("locale") or "system default (not overridden)"
    proxy_names = diagnostics.get("proxy_env_names") or []
    lines = [
        f"Timezone (timezone_id): {timezone_id}",
        f"Locale: {locale_value}",
        "Proxy env vars detected: "
        + (", ".join(proxy_names) if proxy_names else "none"),
    ]
    if proxy_names:
        lines.append(
            "  [WARN] A proxy/VPN may be active: it can change the public IP "
            "LinkedIn sees (and therefore the reported login city)."
        )
    location = diagnostics.get("public_ip_location")
    if isinstance(location, dict) and location:
        place = ", ".join(
            str(location[k]) for k in ("city", "region", "country") if location.get(k)
        )
        lines.append(
            f"Public IP / approx. location: {location.get('ip', '')}"
            + (f" - {place}" if place else "")
        )
    else:
        lines.append("Public IP / approx. location: unavailable (offline check skipped/failed)")
    lines.append(
        "Note: LinkedIn reports the login city/region primarily from the "
        "public IP address (VPNs, proxies, or mobile/ISP routing can still "
        "show a different city). No fake geolocation/proxy is injected."
    )
    return lines


def print_login_diagnostics(
    check_public_ip: bool = True,
    context_options: Optional[Dict[str, str]] = None,
    diagnostics: Optional[Dict[str, object]] = None,
) -> Dict[str, object]:
    """
    Print the concise pre-login location panel (Rich when available).

    Shows only the active timezone_id/locale, proxy env var NAMES, and the
    best-effort public IP/city. Never prints proxy values, credentials,
    cookies, or .env contents. Returns the diagnostics dict.
    """
    if diagnostics is None:
        diagnostics = get_login_diagnostics(
            check_public_ip=check_public_ip, context_options=context_options
        )
    lines = _diagnostic_lines(diagnostics)
    printed = False
    try:
        from rich.console import Console
        from rich.panel import Panel

        Console().print(
            Panel(
                "\n".join(lines),
                title="LinkedIn Login Location Diagnostics",
                border_style="cyan",
            )
        )
        printed = True
    except Exception:
        printed = False
    if not printed:
        print("  [LOGIN] LinkedIn login location diagnostics:")
        for line in lines:
            print(f"    {line}")
    return diagnostics


# =============================================================================
# Atomic Session Capture
# =============================================================================

def _atomic_write_session_state(state: dict) -> bool:
    """
    Atomically write a validated storage state to session.json.

    Refuses (returns False, existing file untouched) when `state` has no
    valid session cookie - a valid session.json must never be overwritten
    with an empty/anonymous snapshot. Writes via a temp file in the same
    directory + os.replace, so a crash mid-write cannot corrupt the file.
    """
    if not _state_has_li_at(state):
        print("  [SESSION WARN] No authenticated cookie in state; keeping existing session.json untouched.")
        return False
    session_path = _session_path()
    tmp_path: Optional[Path] = None
    try:
        session_path.parent.mkdir(parents=True, exist_ok=True)
        fd, tmp_name = tempfile.mkstemp(
            dir=str(session_path.parent), prefix=".session-", suffix=".tmp"
        )
        tmp_path = Path(tmp_name)
        with os.fdopen(fd, "w", encoding="utf-8") as f:
            json.dump(state, f)
            f.flush()
            try:
                os.fsync(f.fileno())
            except OSError:
                pass
        os.replace(tmp_path, session_path)
        tmp_path = None
        return True
    except Exception as e:
        print(f"  [SESSION ERROR] Failed to save session: {type(e).__name__}")
        return False
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass


def _storage_state_from_context(context: "BrowserContext") -> Optional[dict]:
    """Fetch storage state dict from a context (path-arg fallback for fakes)."""
    try:
        state = context.storage_state()
    except TypeError:
        # Strict fake/legacy callables requiring path= : capture to a temp
        # file, read it back, then let the atomic writer persist it.
        tmp_path: Optional[Path] = None
        try:
            fd, tmp_name = tempfile.mkstemp(prefix=".session-state-", suffix=".tmp")
            os.close(fd)
            tmp_path = Path(tmp_name)
            context.storage_state(path=str(tmp_path))
            with open(tmp_path, "r", encoding="utf-8") as f:
                state = json.load(f)
        except Exception as e:
            print(f"  [SESSION ERROR] Failed to read session state: {type(e).__name__}")
            return None
        finally:
            if tmp_path is not None:
                try:
                    tmp_path.unlink(missing_ok=True)
                except OSError:
                    pass
    except Exception as e:
        print(f"  [SESSION ERROR] Failed to read session state: {type(e).__name__}")
        return None
    return state if isinstance(state, dict) else None


def _capture_context_to_session(context: "BrowserContext") -> bool:
    """Capture a context's storage state to session.json if authenticated."""
    state = _storage_state_from_context(context)
    if state is None:
        return False
    return _atomic_write_session_state(state)


def _save_session(context: "BrowserContext") -> bool:
    """Save Playwright storage state to session.json (only after auth confirmed)."""
    if _capture_context_to_session(context):
        print(f"  [LOGIN] Session saved to {_session_path().name}")
        return True
    return False


def refresh_session_from_context(context: "BrowserContext") -> bool:
    """
    Atomically refresh session.json from a verified authenticated context
    (used by the scraper after verify_session so renewed cookies are kept).
    No-op (False) when the context has no valid session cookie.
    """
    if _capture_context_to_session(context):
        print("  [SESSION] session.json refreshed from verified session.")
        return True
    return False


# =============================================================================
# Continuous Polling Capture During Login (Feature 1)
# =============================================================================

def _is_closed_error(exc: BaseException) -> bool:
    """True when an exception means the browser/context was closed manually."""
    if type(exc).__name__ == "TargetClosedError":
        return True
    message = str(exc).lower()
    return (
        "target closed" in message
        or "has been closed" in message
    )


def _safe_page_url(page: "Page") -> str:
    try:
        url = getattr(page, "url", "")
        return url if isinstance(url, str) else ""
    except Exception:
        return ""


def _is_auth_wall_url(url: str) -> bool:
    """True for login/checkpoint/authwall URLs (not authenticated yet)."""
    if not url:
        return False
    try:
        path = (urllib.parse.urlsplit(url).path or "").lower()
    except ValueError:
        return False
    return any(marker in path for marker in _AUTH_WALL_MARKERS)


def _is_authenticated_url(url: str) -> bool:
    """True when on the LinkedIn feed (/feed) or a profile (/in/...) page."""
    if not url:
        return False
    try:
        parsed = urllib.parse.urlsplit(url)
    except ValueError:
        return False
    host = (parsed.hostname or "").lower()
    if host and host not in ("www.linkedin.com", "linkedin.com"):
        return False
    path = (parsed.path or "").lower()
    return path == "/feed" or path.startswith("/feed/") or path == "/in" or path.startswith("/in/")


def _poll_and_capture(
    context: "BrowserContext", page: "Page", last_saved_url: str = ""
) -> Tuple[bool, str, bool]:
    """
    One polling tick during login.

    Returns (saved_now, current_url, browser_closed):
    - Polls context.cookies(); the moment a valid session cookie exists
      AND the page has moved past login/checkpoint/authwall URLs, the
      session is immediately captured to session.json (atomically) -
      unless this exact URL was already captured.
    - Never touches an existing session.json with an empty snapshot.
    - A manually closed browser (TargetClosedError) is reported via
      browser_closed=True instead of raising, so a session captured on an
      earlier tick survives.
    """
    current_url = _safe_page_url(page)
    if _is_auth_wall_url(current_url):
        return False, current_url, False
    try:
        cookies = context.cookies()
    except Exception as e:
        return False, current_url, _is_closed_error(e)
    if not _cookies_have_li_at(cookies):
        return False, current_url, False
    if current_url and current_url == last_saved_url:
        return False, current_url, False
    saved = _capture_context_to_session(context)
    return saved, current_url, False


def _is_global_nav_present(page: "Page", timeout_ms: int = 500) -> bool:
    """Quick (non-blocking-ish) probe for the authenticated global nav."""
    try:
        page.wait_for_selector(GLOBAL_NAV_SELECTOR, timeout=timeout_ms)
        return True
    except Exception:
        return False


def _wait_for_login_with_polling(
    context: "BrowserContext",
    page: "Page",
    timeout: float = 300.0,
    poll_interval: float = POLL_INTERVAL_SECONDS,
) -> Tuple[bool, bool, bool]:
    """
    Poll for login completion while continuously capturing the session.

    Returns (authenticated, captured, browser_closed):
    - authenticated: confirmed on /feed or a profile page with global nav
    - captured: a valid session.json snapshot was saved during polling
    - browser_closed: the operator closed the browser (polling stopped
      gracefully; any earlier capture is already safely on disk)
    """
    deadline = time.monotonic() + max(float(timeout), 0.0)
    captured = False
    last_saved_url = ""
    while True:
        saved_now, current_url, closed = _poll_and_capture(
            context, page, last_saved_url
        )
        if saved_now:
            captured = True
            last_saved_url = current_url
        if closed:
            return False, captured, True

        # Authentication is confirmed on the feed/profile page. Keep
        # polling until a capture has happened so we never declare
        # success without a saved session.
        if _is_authenticated_url(current_url) and _is_global_nav_present(page):
            if captured:
                return True, captured, False

        now = time.monotonic()
        if now >= deadline:
            break
        if poll_interval and poll_interval > 0:
            time.sleep(min(float(poll_interval), max(deadline - now, 0.0)))
        # poll_interval == 0 (unit tests): loop re-polls immediately;
        # termination is still bounded by the monotonic deadline above.
    return False, captured, False


# =============================================================================
# Headful Login Flow (legacy helpers kept for compatibility)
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
    (Legacy helper; the Option 2 flow uses continuous polling capture.)
    """
    print("  [LOGIN] Waiting for 2FA/CAPTCHA completion...")
    print("  [LOGIN] Complete any verification in the browser window.")
    print(f"  [LOGIN] Timeout: {timeout}s")
    return _wait_for_global_nav(page, timeout)


def _launch_login_context(playwright, headful: bool, context_options: Dict[str, str],
                            use_persistent_profile: bool = True):
    """
    Launch the login context, preferring a persistent profile.

    Returns (context, browser) where browser is None for a persistent
    context. Falls back to a regular browser context (session.json flow)
    when the persistent profile cannot be launched. context_options only
    ever carries detected timezone_id/locale (see get_login_context_options).
    """
    if use_persistent_profile:
        profile_dir = _profile_path()
        try:
            profile_dir.mkdir(parents=True, exist_ok=True)
            context = playwright.chromium.launch_persistent_context(
                user_data_dir=str(profile_dir),
                headless=not headful,
                **context_options,
            )
            return context, None
        except Exception as e:
            print(
                f"  [LOGIN WARN] Persistent profile launch failed "
                f"({type(e).__name__}); falling back to a regular context."
            )
    browser = playwright.chromium.launch(headless=not headful)
    return browser.new_context(**context_options), browser


def setup_linkedin_session(
    headful: bool = True,
    login_timeout: float = 300.0,
    use_env_credentials: bool = True,
    use_persistent_profile: bool = True,
    poll_interval: float = POLL_INTERVAL_SECONDS,
    check_public_ip: bool = True,
) -> bool:
    """
    Run the LinkedIn headful login flow and persist session.json.

    Uses a persistent browser profile (linkedin_profile/) when available so
    LinkedIn keeps cookies/localStorage/device trust consistent, and polls
    ``context.cookies()`` throughout login - capturing session.json
    atomically the moment a valid session cookie appears past any
    login/checkpoint page, so closing the browser right after login (or
    completing 2FA/CAPTCHA) never loses the session.

    Args:
        headful: Launch browser in headful mode (visible). Set False for CI/testing.
        login_timeout: Max seconds to wait for global navigation after form submit.
        use_env_credentials: If True, pre-fill form from LINKEDIN_EMAIL/PASSWORD env vars.
        use_persistent_profile: Prefer launch_persistent_context(profile dir).
        poll_interval: Seconds between continuous-capture polls during login.
        check_public_ip: Best-effort public IP/city lookup for diagnostics.

    Returns:
        True if login succeeded and session.json saved, False otherwise.
    """
    load_env()

    email = os.getenv("LINKEDIN_EMAIL", "") if use_env_credentials else ""
    password = os.getenv("LINKEDIN_PASSWORD", "") if use_env_credentials else ""

    context_options = get_login_context_options()

    print("=== LinkedIn Login Setup ===")
    print(f"  Mode: {'Headful' if headful else 'Headless'}")
    print(f"  Credentials from .env: {'Yes' if email and password else 'No (manual entry)'}")
    print(f"  Persistent profile: {_profile_path().name}/"
          f"{' (enabled)' if use_persistent_profile else ' (disabled)'}")
    print_login_diagnostics(
        check_public_ip=check_public_ip, context_options=context_options
    )

    from playwright.sync_api import sync_playwright  # lazy: importable without Playwright

    context = None
    browser = None
    with sync_playwright() as p:
        try:
            context, browser = _launch_login_context(
                p, headful, context_options,
                use_persistent_profile=use_persistent_profile,
            )
            page = context.new_page()
            page.set_default_navigation_timeout(60000)
            page.goto(LINKEDIN_LOGIN_URL, wait_until="domcontentloaded", timeout=60000)

            # Fill credentials if provided (skipped when the persistent
            # profile is already authenticated and redirected to the feed)
            if email and password and not _is_authenticated_url(_safe_page_url(page)):
                print("  [LOGIN] Pre-filling credentials from .env...")
                if not _fill_login_form(page, email, password):
                    print("  [LOGIN WARN] Login form not found, will wait for manual entry")
            elif not (email and password):
                print("  [LOGIN] Waiting for manual credential entry...")

            print("  [LOGIN] Waiting for login completion (incl. 2FA/CAPTCHA)...")
            print("  [LOGIN] Session is captured continuously as soon as login succeeds.")
            authenticated, captured, closed = _wait_for_login_with_polling(
                context, page, timeout=login_timeout, poll_interval=poll_interval
            )

            # Final atomic snapshot before closing (inside the protected
            # flow; the `finally:` below only closes handles). When the
            # browser was closed manually this fails gracefully and the
            # already-captured session.json is left untouched.
            if context is not None and (authenticated or captured):
                if _save_session(context):
                    captured = True

            if authenticated and captured:
                print("  [LOGIN] Success! session.json saved.")
                return True
            if closed and captured and is_session_valid():
                print("  [LOGIN] Browser closed after login; captured session.json kept.")
                return True
            if closed:
                print("  [LOGIN WARN] Browser closed before login completed.")
            elif captured:
                print("  [LOGIN WARN] Session captured but authentication was not confirmed before timeout.")
            else:
                print("  [LOGIN ERROR] Login timed out or failed")
            return False

        except Exception as e:
            print(f"  [LOGIN ERROR] Unexpected error: {type(e).__name__}")
            return False
        finally:
            try:
                if context is not None:
                    context.close()
            except Exception:
                pass
            try:
                if browser is not None:
                    browser.close()
            except Exception:
                pass


def _verify_context_is_authenticated(context: "BrowserContext") -> bool:
    """Navigate a fresh page to the feed and require the global nav."""
    page = None
    try:
        page = context.new_page()
        page.set_default_navigation_timeout(60000)
        page.goto(LINKEDIN_FEED_URL, wait_until="domcontentloaded", timeout=60000)
        if _is_auth_wall_url(_safe_page_url(page)):
            return False
        return _wait_for_global_nav(page, timeout=15.0)
    except Exception:
        return False
    finally:
        if page is not None:
            try:
                page.close()
            except Exception:
                pass


def setup_linkedin_session_headless() -> bool:
    """
    Test if the existing login state works in headless mode.
    Tries the persistent profile first, then the session.json fallback.
    On successful verification, atomically refreshes session.json so
    renewed cookies from the verified session are not lost.
    Returns True if headless navigation to the feed succeeds authenticated.
    """
    session_ok = is_session_valid()
    profile_ok = has_persistent_profile()
    if not session_ok and not profile_ok:
        return False

    from playwright.sync_api import sync_playwright  # lazy import

    with sync_playwright() as p:
        # Attempt 1: persistent profile (freshest cookies/localStorage)
        if profile_ok:
            context = None
            try:
                context = p.chromium.launch_persistent_context(
                    user_data_dir=str(_profile_path()),
                    headless=True,
                    **get_login_context_options(),
                )
                if _verify_context_is_authenticated(context):
                    refresh_session_from_context(context)
                    return True
            except Exception:
                pass
            finally:
                if context is not None:
                    try:
                        context.close()
                    except Exception:
                        pass

        # Attempt 2: session.json fallback (original behaviour)
        if not session_ok:
            return False
        browser = None
        context = None
        try:
            browser = p.chromium.launch(headless=True)
            context = browser.new_context(storage_state=str(_session_path()))
            if _verify_context_is_authenticated(context):
                refresh_session_from_context(context)
                return True
            return False
        except Exception:
            return False
        finally:
            if context is not None:
                try:
                    context.close()
                except Exception:
                    pass
            if browser is not None:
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
    if has_persistent_profile():
        print("  [INFO] Existing persistent profile found (linkedin_profile/).")
    if is_session_valid():
        response = input("  Re-login anyway? (y/N): ").strip().lower()
        if response != "y":
            print("  [INFO] Keeping existing session. Exiting.")
            return 0

    success = setup_linkedin_session(headful=True, login_timeout=300.0)
    return 0 if success else 1


if __name__ == "__main__":
    exit(main())

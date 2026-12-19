"""Mocked tests: continuous session capture, persistent profile, location alignment.

No real browser, network, or LinkedIn access. Dummy token strings below are
fakes used only to assert file contents/guard behaviour; nothing real is
printed by the code under test.
"""
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

import linkedin_login
import linkedin_scraper


# =============================================================================
# Fakes
# =============================================================================

class TargetClosedError(Exception):
    """Stand-in for playwright's TargetClosedError (matched by type name)."""


def _state(token):
    return {"cookies": [{"name": "li_at", "value": token}], "origins": []}


def _cookies(token):
    return [{"name": "li_at", "value": token}]


class FakePage:
    def __init__(self, url="https://www.linkedin.com/feed/"):
        self.url = url
        self.nav_ok = True
        self.filled = {}

    def wait_for_selector(self, selector, timeout=None):
        if selector == linkedin_login.GLOBAL_NAV_SELECTOR and self.nav_ok and "/feed" in self.url:
            return object()
        if selector == linkedin_login.LOGIN_FORM_SELECTOR and "/login" in self.url:
            return object()
        raise Exception("selector not found")

    def set_default_navigation_timeout(self, _ms):
        pass

    def goto(self, url, **_kw):
        self.url = url

    def fill(self, selector, value):
        self.filled[selector] = value

    def click(self, _selector):
        self.url = "https://www.linkedin.com/feed/"


class FakeContext:
    """Cookie sequence driver: each cookies() call pops one step.

    A step is either a cookie list or an exception instance to raise.
    The last step repeats once the sequence is exhausted.
    """

    def __init__(self, page, cookie_steps, state_token="dummy-token-1"):
        self.page = page
        self.cookie_steps = list(cookie_steps)
        self.state_token = state_token
        self.cookies_calls = 0
        self.storage_calls = 0
        self.closed = False
        self.granted = None

    def cookies(self):
        self.cookies_calls += 1
        if not self.cookie_steps:
            return []
        step = self.cookie_steps.pop(0) if len(self.cookie_steps) > 1 else self.cookie_steps[0]
        if isinstance(step, BaseException):
            raise step
        return step

    def storage_state(self, path=None):
        self.storage_calls += 1
        return _state(self.state_token)

    def new_page(self):
        return self.page

    def close(self):
        self.closed = True

    def grant_permissions(self, permissions, origin=None):
        self.granted = (permissions, origin)


def _patch_session_files(tmp_path, monkeypatch):
    session = tmp_path / "session.json"
    profile = tmp_path / "linkedin_profile"
    monkeypatch.setattr(linkedin_login, "SESSION_FILE", session)
    monkeypatch.setattr(linkedin_login, "PROFILE_DIR", profile)
    return session, profile


# =============================================================================
# Continuous polling capture
# =============================================================================

def test_polling_captures_atomically_as_soon_as_li_at_appears(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    page = FakePage(url="https://www.linkedin.com/feed/")
    # Tick 1: still no session cookie. Tick 2: session cookie appears.
    ctx = FakeContext(page, [[], _cookies("dummy-token-2")], state_token="dummy-token-2")

    authenticated, captured, closed = linkedin_login._wait_for_login_with_polling(
        ctx, page, timeout=10.0, poll_interval=0
    )

    assert (authenticated, captured, closed) == (True, True, False)
    assert ctx.cookies_calls >= 2
    assert session.exists()
    assert linkedin_login.is_session_valid() is True
    # No temp-file litter left behind by the atomic write.
    assert not list(tmp_path.glob(".session-*.tmp"))


def test_poll_does_not_capture_while_on_authwall_even_with_cookie(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    page = FakePage(url="https://www.linkedin.com/checkpoint/challenge/")
    ctx = FakeContext(page, [_cookies("dummy-token-3")], state_token="dummy-token-3")

    saved_now, _url, closed = linkedin_login._poll_and_capture(ctx, page)

    assert saved_now is False
    assert closed is False
    assert ctx.storage_calls == 0
    assert not session.exists()


def test_early_browser_close_does_not_overwrite_valid_session(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    original = json.dumps(_state("original-dummy-token"))
    session.write_text(original, encoding="utf-8")

    page = FakePage(url="https://www.linkedin.com/feed/")
    ctx = FakeContext(page, [TargetClosedError("Target page, context or browser has been closed")])

    saved_now, _url, closed = linkedin_login._poll_and_capture(ctx, page, last_saved_url="")

    assert saved_now is False
    assert closed is True
    assert session.read_text(encoding="utf-8") == original


def test_manual_close_after_capture_keeps_captured_session(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    page = FakePage(url="https://www.linkedin.com/feed/")
    page.nav_ok = False  # nav probe never succeeds; operator closes instead
    ctx = FakeContext(
        page,
        [_cookies("dummy-token-4"), TargetClosedError("closed")],
        state_token="dummy-token-4",
    )

    authenticated, captured, closed = linkedin_login._wait_for_login_with_polling(
        ctx, page, timeout=10.0, poll_interval=0
    )

    assert (authenticated, captured, closed) == (False, True, True)
    assert linkedin_login.is_session_valid() is True


def test_save_session_refuses_empty_state_and_preserves_file(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    original = json.dumps(_state("original-dummy-token"))
    session.write_text(original, encoding="utf-8")

    class EmptyContext(FakeContext):
        def storage_state(self, path=None):
            return {"cookies": [{"name": "_ga", "value": "anon"}], "origins": []}

    ctx = EmptyContext(FakePage(), [_cookies("x")])
    assert linkedin_login._save_session(ctx) is False
    assert linkedin_login.refresh_session_from_context(ctx) is False
    assert session.read_text(encoding="utf-8") == original


# =============================================================================
# Location / timezone / locale alignment
# =============================================================================

def test_windows_timezone_mapping():
    assert linkedin_login._windows_timezone_to_iana("India Standard Time") == "Asia/Kolkata"
    assert linkedin_login._windows_timezone_to_iana("No Such Zone") is None


def test_locale_normalization():
    assert linkedin_login._normalize_locale_name("en_IN.UTF-8") == "en-IN"
    assert linkedin_login._normalize_locale_name("English_India") == "en-IN"
    assert linkedin_login._normalize_locale_name("English_United Kingdom") == "en-GB"
    assert linkedin_login._normalize_locale_name("en-IN") == "en-IN"
    assert linkedin_login._normalize_locale_name(None, "Asia/Kolkata") == "en-IN"
    assert linkedin_login._normalize_locale_name(None, None) is None


def test_context_options_use_detected_values_only(tmp_path, monkeypatch):
    monkeypatch.setattr(linkedin_login, "detect_local_timezone_id", lambda: "Asia/Kolkata")
    monkeypatch.setattr(linkedin_login, "detect_system_locale", lambda timezone_id=None: "en-IN")
    options = linkedin_login.get_login_context_options()
    assert options == {"timezone_id": "Asia/Kolkata", "locale": "en-IN"}
    assert "geolocation" not in options
    assert "proxy" not in options


def test_context_options_omit_undetectable_instead_of_foreign_default(monkeypatch):
    monkeypatch.setattr(linkedin_login, "detect_local_timezone_id", lambda: None)
    monkeypatch.setattr(linkedin_login, "detect_system_locale", lambda timezone_id=None: None)
    options = linkedin_login.get_login_context_options()
    assert options == {}
    assert "America/New_York" not in options.values()


def test_login_source_has_no_hardcoded_foreign_defaults():
    source = Path(linkedin_login.__file__).read_text(encoding="utf-8")
    context_body = source.split("def get_login_context_options")[1].split("def detect_proxy_env_names")[0]
    assert "America/New_York" not in context_body
    # Word may appear in the explanatory comment; it must never be a context key.
    assert '"geolocation"' not in context_body
    assert '"proxy"' not in context_body
    assert "options[\"geolocation\"]" not in context_body


# =============================================================================
# Proxy diagnostics hygiene
# =============================================================================

def test_proxy_detection_returns_names_only():
    env = {
        "HTTP_PROXY": "http://user:s3cr3t-value@proxy.example:8080",
        "https_proxy": "http://127.0.0.1:3128",
        "UNRELATED": "x",
    }
    names = linkedin_login.detect_proxy_env_names(env)
    assert names == ["HTTP_PROXY", "HTTPS_PROXY"]
    assert "s3cr3t-value" not in str(names)
    assert linkedin_login.detect_proxy_env_names({}) == []


def test_diagnostics_panel_shows_location_without_leaking_proxy_secret(
    tmp_path, monkeypatch, capsys
):
    monkeypatch.setattr(linkedin_login, "detect_local_timezone_id", lambda: "Asia/Kolkata")
    monkeypatch.setattr(linkedin_login, "detect_system_locale", lambda timezone_id=None: "en-IN")
    monkeypatch.setattr(
        linkedin_login,
        "fetch_public_ip_location",
        lambda timeout=3.0, opener=None: {
            "ip": "203.0.113.10", "city": "Pune", "region": "Maharashtra", "country": "India",
        },
    )
    monkeypatch.setenv("HTTP_PROXY", "http://user:s3cr3t-diag@proxy.example:8080")

    diagnostics = linkedin_login.print_login_diagnostics(check_public_ip=True)
    out = capsys.readouterr().out

    assert diagnostics["proxy_env_names"] == ["HTTP_PROXY"]
    assert "Asia/Kolkata" in out
    assert "en-IN" in out
    assert "Pune" in out
    assert "HTTP_PROXY" in out
    assert "primarily from the" in out  # public-IP explanation present
    assert "s3cr3t-diag" not in out
    assert "203.0.113.10" in out  # operator's own public IP is the intended diagnostic


def test_public_ip_fetch_falls_back_cleanly_offline():
    def failing_opener(request, timeout=None):
        raise OSError("network unreachable")

    assert linkedin_login.fetch_public_ip_location(timeout=0.1, opener=failing_opener) is None


# =============================================================================
# Full Option 2 flow (mocked Playwright): persistent context + capture
# =============================================================================

class _FakeChromiumSetup:
    def __init__(self, context):
        self.context = context
        self.persistent_kwargs = None
        self.launch_kwargs = None

    def launch_persistent_context(self, user_data_dir=None, headless=None, **kwargs):
        self.persistent_kwargs = {"user_data_dir": user_data_dir, "headless": headless, **kwargs}
        return self.context

    def launch(self, headless=None):
        self.launch_kwargs = {"headless": headless}
        raise AssertionError("persistent launch should have been used")


class _FakePlaywrightSetup:
    def __init__(self, chromium):
        self.chromium = chromium

    def __enter__(self):
        return self

    def __exit__(self, *exc):
        return False


def test_setup_uses_persistent_profile_and_aligned_context_without_leaks(
    tmp_path, monkeypatch, capsys
):
    session, profile = _patch_session_files(tmp_path, monkeypatch)
    monkeypatch.setattr(linkedin_login, "detect_local_timezone_id", lambda: "Asia/Kolkata")
    monkeypatch.setattr(linkedin_login, "detect_system_locale", lambda timezone_id=None: "en-IN")
    monkeypatch.setattr(linkedin_login, "load_env", lambda: None)
    monkeypatch.setenv("LINKEDIN_EMAIL", "operator@example.com")
    monkeypatch.setenv("LINKEDIN_PASSWORD", "dummy-login-secret")

    page = FakePage(url="about:blank")
    ctx = FakeContext(page, [_cookies("dummy-setup-token")], state_token="dummy-setup-token")
    chromium = _FakeChromiumSetup(ctx)
    fake_pw = _FakePlaywrightSetup(chromium)
    monkeypatch.setattr("playwright.sync_api.sync_playwright", lambda: fake_pw)

    ok = linkedin_login.setup_linkedin_session(
        headful=True, login_timeout=10.0, poll_interval=0, check_public_ip=False
    )
    out = capsys.readouterr().out

    assert ok is True
    assert linkedin_login.is_session_valid() is True
    assert session.exists()

    kwargs = chromium.persistent_kwargs
    assert kwargs is not None
    assert kwargs["user_data_dir"] == str(profile)
    assert kwargs["headless"] is False
    assert kwargs["timezone_id"] == "Asia/Kolkata"
    assert kwargs["locale"] == "en-IN"
    assert "geolocation" not in kwargs
    assert "proxy" not in kwargs
    assert "storage_state" not in kwargs
    assert ctx.closed is True

    # Credentials and cookie values never appear in CLI output.
    assert "dummy-login-secret" not in out
    assert "dummy-setup-token" not in out


# =============================================================================
# Scraper integration: persistent-first + session.json fallback + refresh
# =============================================================================

class _FakeBrowser:
    def __init__(self, context):
        self.context = context
        self.new_context_kwargs = None
        self.closed = False

    def new_context(self, **kwargs):
        self.new_context_kwargs = kwargs
        return self.context

    def close(self):
        self.closed = True


class _FakeChromiumScraper:
    def __init__(self, context):
        self.context = context
        self.browser = _FakeBrowser(context)
        self.persistent_kwargs = None

    def launch_persistent_context(self, user_data_dir=None, headless=None, **kwargs):
        self.persistent_kwargs = {"user_data_dir": user_data_dir, "headless": headless, **kwargs}
        return self.context

    def launch(self, headless=None):
        return self.browser


class _FakePlaywrightScraper:
    def __init__(self, context):
        self.chromium = _FakeChromiumScraper(context)


def test_scraper_prefers_persistent_profile_when_available(tmp_path, monkeypatch):
    _session, profile = _patch_session_files(tmp_path, monkeypatch)
    profile.mkdir(parents=True)
    (profile / "Default").mkdir()
    (profile / "Default" / "Cookies").write_text("dummy", encoding="utf-8")

    page = FakePage()
    ctx = FakeContext(page, [_cookies("dummy-scraper-token")])
    fake = _FakePlaywrightScraper(ctx)

    browser, context = linkedin_scraper.create_authenticated_context(fake, headless=True)

    assert browser is None  # persistent context owns its browser
    assert context is ctx
    assert fake.chromium.persistent_kwargs["user_data_dir"] == str(profile)
    assert "storage_state" not in fake.chromium.persistent_kwargs
    assert ctx.granted is not None  # clipboard permissions still granted


def test_scraper_falls_back_to_session_json_and_refreshes_it(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    session.write_text(json.dumps(_state("old-dummy-token")), encoding="utf-8")
    # profile dir intentionally absent/empty -> session.json fallback

    page = FakePage()
    ctx = FakeContext(page, [_cookies("new-dummy-token")], state_token="new-dummy-token")
    fake = _FakePlaywrightScraper(ctx)
    monkeypatch.setattr(linkedin_scraper, "verify_session", lambda context: True)

    browser, context = linkedin_scraper.get_authenticated_browser(fake, headless=True)

    assert browser is fake.chromium.browser
    assert context is ctx
    assert fake.chromium.browser.new_context_kwargs == {"storage_state": str(session)}
    # Verified session refreshed session.json atomically with renewed cookie.
    refreshed = json.loads(session.read_text(encoding="utf-8"))
    assert refreshed["cookies"][0]["value"] == "new-dummy-token"
    assert linkedin_login.is_session_valid() is True

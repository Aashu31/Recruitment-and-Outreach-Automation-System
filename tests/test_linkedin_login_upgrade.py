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
    ctx = FakeContext(
        page,
        [_cookies("dummy-token-4"), TargetClosedError("closed")],
        state_token="dummy-token-4",
    )

    saved_first, url_first, closed_first = linkedin_login._poll_and_capture(ctx, page)
    assert (saved_first, closed_first) == (True, False)

    # Operator closes the browser right after capture: next poll reports
    # closed gracefully and the captured session.json survives untouched.
    saved_second, _url, closed_second = linkedin_login._poll_and_capture(
        ctx, page, last_saved_url=url_first
    )
    assert (saved_second, closed_second) == (False, True)
    assert linkedin_login.is_session_valid() is True


def test_save_session_refuses_empty_state_and_preserves_file(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    original = json.dumps(_state("original-dummy-token"))
    session.write_text(original, encoding="utf-8")

    class EmptyContext(FakeContext):
        def storage_state(self, path=None):
            return {"cookies": [{"name": "_ga", "value": "anon"}], "origins": []}

    # Both storage_state() and cookies() lack a session cookie here.
    ctx = EmptyContext(FakePage(), [[]])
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


# =============================================================================
# Hang fix: all-pages detection, cookie URL variants, resilient capture
# =============================================================================

def test_authenticated_url_broadening():
    for path in ("/feed/", "/mynetwork/", "/jobs/", "/in/someone/", "/messaging/", "/notifications/"):
        assert linkedin_login._is_authenticated_url(f"https://www.linkedin.com{path}") is True, path
    for path in ("/login", "/uas/login", "/checkpoint/challenge/", "/authwall"):
        assert linkedin_login._is_authenticated_url(f"https://www.linkedin.com{path}") is False, path
        assert linkedin_login._is_auth_wall_url(f"https://www.linkedin.com{path}") is True, path


def test_secondary_page_and_url_filtered_cookies_trigger_capture_and_exit(
    tmp_path, monkeypatch, capsys
):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    primary = FakePage(url="https://www.linkedin.com/checkpoint/challenge/")
    secondary = FakePage(url="https://www.linkedin.com/mynetwork/")
    secondary.nav_ok = False  # nav selector must not be required anymore

    class UrlAwareContext(FakeContext):
        def __init__(self, *args, **kwargs):
            super().__init__(*args, **kwargs)
            self.urls_seen = []

        def cookies(self, urls=None):
            self.urls_seen.append(urls)
            self.cookies_calls += 1
            # Session cookie visible only via the URL-filtered variant.
            return _cookies("dummy-secondary-token") if urls else []

        def storage_state(self, path=None):
            raise RuntimeError("storage-boom-secret")

    ctx = UrlAwareContext(primary, [])
    ctx.pages = [primary, secondary]

    authenticated, captured, closed = linkedin_login._wait_for_login_with_polling(
        ctx, primary, timeout=10.0, poll_interval=0
    )
    out = capsys.readouterr().out

    assert (authenticated, captured, closed) == (True, True, False)
    assert ctx.urls_seen and ctx.urls_seen[0] == [
        "https://www.linkedin.com", "https://linkedin.com",
    ]
    assert linkedin_login.is_session_valid() is True
    saved = json.loads(session.read_text(encoding="utf-8"))
    assert saved["cookies"][0]["value"] == "dummy-secondary-token"
    assert "Detected authenticated session on /mynetwork/" in out
    assert "storage-boom-secret" not in out
    assert not list(tmp_path.glob(".session-*.tmp"))


def test_cookies_fallback_when_filtered_variant_misses_session_cookie(tmp_path, monkeypatch):
    _patch_session_files(tmp_path, monkeypatch)

    class VariantContext(FakeContext):
        def cookies(self, urls=None):
            # Filtered read misses it (partitioning quirk); unfiltered sees it.
            return [] if urls else _cookies("dummy-unfiltered-token")

    ctx = VariantContext(FakePage(), [])
    cookies, closed = linkedin_login._fetch_linkedin_cookies(ctx)
    assert closed is False
    assert linkedin_login._cookies_have_li_at(cookies) is True


def test_storage_state_failure_falls_back_to_cookies_save(tmp_path, monkeypatch, capsys):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    session.write_text(json.dumps(_state("original-dummy-token")), encoding="utf-8")

    class RaisingStorageContext(FakeContext):
        def cookies(self, urls=None):
            return _cookies("dummy-cookie-fallback-token")

        def storage_state(self, path=None):
            raise RuntimeError("storage-boom-secret")

    ctx = RaisingStorageContext(FakePage(), [])
    assert linkedin_login._save_session(ctx) is True
    out = capsys.readouterr().out

    saved = json.loads(session.read_text(encoding="utf-8"))
    assert saved["cookies"][0]["value"] == "dummy-cookie-fallback-token"
    assert "RuntimeError" in out  # exception class name only
    assert "storage-boom-secret" not in out
    assert "dummy-cookie-fallback-token" not in out


def test_failed_capture_does_not_clobber_existing_valid_session(tmp_path, monkeypatch):
    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    original = json.dumps(_state("original-dummy-token"))
    session.write_text(original, encoding="utf-8")

    class AllFailingContext(FakeContext):
        def cookies(self, urls=None):
            return []

        def storage_state(self, path=None):
            raise RuntimeError("boom")

    ctx = AllFailingContext(FakePage(), [])
    assert linkedin_login._save_session(ctx) is False
    assert linkedin_login.refresh_session_from_context(ctx) is False
    assert session.read_text(encoding="utf-8") == original


def test_prefill_skips_cleanly_when_login_inputs_not_visible():
    class _ZeroLocator:
        def count(self):
            return 0

    class NoInputsPage(FakePage):
        def locator(self, _selector):
            return _ZeroLocator()

    page = NoInputsPage(url="https://www.linkedin.com/feed/")
    assert linkedin_login._login_inputs_visible(page) is False
    assert linkedin_login._fill_login_form(page, "operator@example.com", "dummy-secret") is False
    assert page.filled == {}
    assert page.url == "https://www.linkedin.com/feed/"  # no submit/click happened


# =============================================================================
# main._run_scraping wiring (browser/context args)
# =============================================================================

def test_run_scraping_opens_authenticated_context_and_scrapes_candidate(
    tmp_path, monkeypatch, capsys
):
    import main as main_module

    session, _profile = _patch_session_files(tmp_path, monkeypatch)
    session.write_text(json.dumps(_state("dummy-token")), encoding="utf-8")

    class _FakeHandle:
        def __init__(self):
            self.closed = False

        def close(self):
            self.closed = True

    browser, context = _FakeHandle(), _FakeHandle()
    calls = {}

    class _FakePlaywrightCM:
        def __enter__(self):
            return object()

        def __exit__(self, *exc):
            return False

    def fake_scrape(candidate_id, b, c):
        calls["args"] = (candidate_id, b, c)
        return [{"recruiter_email": "lead@example.com"}]

    monkeypatch.setattr("playwright.sync_api.sync_playwright", lambda: _FakePlaywrightCM())
    monkeypatch.setattr(
        main_module.linkedin_scraper, "get_authenticated_browser",
        lambda playwright, headless=True: (browser, context),
    )
    monkeypatch.setattr(main_module.linkedin_scraper, "scrape_candidate_roles", fake_scrape)

    main_module._run_scraping("safi")
    out = capsys.readouterr().out

    assert calls["args"] == ("safi", browser, context)
    assert context.closed is True and browser.closed is True
    assert "Found 1 leads" in out
    assert "TypeError" not in out

    # Persistent-profile variant: browser is None, context close still guarded.
    context2 = _FakeHandle()
    monkeypatch.setattr(
        main_module.linkedin_scraper, "get_authenticated_browser",
        lambda playwright, headless=True: (None, context2),
    )
    main_module._run_scraping("safi")
    out2 = capsys.readouterr().out
    assert calls["args"] == ("safi", None, context2)
    assert context2.closed is True
    assert "Found 1 leads" in out2


# =============================================================================
# Authenticated-header selector (LinkedIn dropped .global-nav)
# =============================================================================

def test_global_nav_selector_uses_current_auth_indicators():
    selector = linkedin_login.GLOBAL_NAV_SELECTOR
    assert "button[aria-label*='Me']" in selector
    assert "input[placeholder*='Search']" in selector


def test_verify_session_accepts_feed_with_current_header_indicators():
    class _Page:
        url = "https://www.linkedin.com/feed/"

        def goto(self, url, **_kw):
            self.url = url

        def wait_for_selector(self, selector, timeout=None):
            # Only the combined current-markup selector matches.
            assert selector == linkedin_login.GLOBAL_NAV_SELECTOR
            return object()

        def close(self):
            pass

    class _Context:
        def new_page(self):
            return _Page()

    assert linkedin_scraper.verify_session(_Context()) is True


def test_verify_session_rejects_auth_redirect():
    class _Page:
        url = "https://www.linkedin.com/login?fromSignIn=true"

        def goto(self, url, **_kw):
            self.url = url

        def wait_for_selector(self, selector, timeout=None):
            raise AssertionError("must not probe header after auth redirect")

        def close(self):
            pass

    class _Context:
        def new_page(self):
            return _Page()

    assert linkedin_scraper.verify_session(_Context()) is False


# =============================================================================
# Post-card detection on current LinkedIn markup (hashed classes)
# =============================================================================

class _FakeLocator:
    def __init__(self, page, selector):
        self.page = page
        self.selector = selector

    def count(self):
        return self.page.legacy_count

    def all(self):
        return self.page.cards_by_selector.get(self.selector, [])


class _FakeCardsPage:
    def __init__(self, marked_sequence, legacy_count=0, cards_by_selector=None):
        self.marked_sequence = list(marked_sequence)
        self.legacy_count = legacy_count
        self.cards_by_selector = cards_by_selector or {}
        self.evaluate_calls = 0
        self.selectors_seen = []

    def evaluate(self, _js):
        self.evaluate_calls += 1
        if not self.marked_sequence:
            return 0
        return self.marked_sequence.pop(0) if len(self.marked_sequence) > 1 else self.marked_sequence[0]

    def locator(self, selector):
        self.selectors_seen.append(selector)
        return _FakeLocator(self, selector)

    def wait_for_timeout(self, _ms):
        pass


def test_wait_for_post_cards_succeeds_after_marking_on_later_poll():
    page = _FakeCardsPage([0, 0, 3])
    assert linkedin_scraper._wait_for_post_cards(page, timeout_ms=5000) is True
    assert page.evaluate_calls == 3


def test_wait_for_post_cards_legacy_selector_fallback():
    page = _FakeCardsPage([0], legacy_count=2)
    assert linkedin_scraper._wait_for_post_cards(page, timeout_ms=5000) is True


def test_wait_for_post_cards_timeout_raises_with_diagnostics():
    import time as _time

    page = _FakeCardsPage([0], legacy_count=0)
    page.wait_for_timeout = lambda ms: _time.sleep(0.05)
    try:
        linkedin_scraper._wait_for_post_cards(page, timeout_ms=200)
        raise AssertionError("expected TimeoutError")
    except TimeoutError as e:
        assert "post cards" in str(e)


def test_collect_post_cards_prefers_marked_cards():
    cards = [object(), object()]
    page = _FakeCardsPage(
        [2],
        cards_by_selector={linkedin_scraper.POST_CARD_MARKER_SELECTOR: cards},
    )
    assert linkedin_scraper.collect_post_cards(page) == cards
    assert page.selectors_seen == [linkedin_scraper.POST_CARD_MARKER_SELECTOR]


def test_collect_post_cards_falls_back_to_legacy_selector():
    cards = [object()]
    page = _FakeCardsPage(
        [0],
        cards_by_selector={linkedin_scraper.POST_CARD_SELECTOR: cards},
    )
    assert linkedin_scraper.collect_post_cards(page) == cards
    assert page.selectors_seen == [linkedin_scraper.POST_CARD_SELECTOR]


def test_run_analytics_generates_report_and_opens_it(tmp_path, monkeypatch, capsys):
    import main as main_module

    report = tmp_path / "analytics_report.html"
    report.write_text("<html>dummy</html>", encoding="utf-8")
    opened = []
    monkeypatch.setattr(main_module.analytics, "run_analytics_report", lambda: report)
    monkeypatch.setattr(main_module.webbrowser, "open", lambda uri: opened.append(uri))

    main_module._run_analytics()
    out = capsys.readouterr().out

    assert "Analytics report generated" in out
    assert opened and opened[0].endswith("analytics_report.html")


def test_mark_post_cards_swallows_evaluate_errors():
    class _BoomPage:
        def evaluate(self, _js):
            raise RuntimeError("boom")

    assert linkedin_scraper._mark_post_cards(_BoomPage()) == 0

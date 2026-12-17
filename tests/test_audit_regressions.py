"""Regression tests for testing-team audit fixes (2026-12-17)."""
import csv
import json
import os
import sys
import time
from pathlib import Path

sys.path.insert(0, str(Path(__file__).parent.parent))

import client_config
import csv_store
import linkedin_login
from lock_util import WordCOMLock


def test_usa_filter_regressions():
    assert client_config.is_usa_job("Java Developer in Indianapolis, IN") is True
    assert client_config.is_usa_job("hiring java developer in dallas, tx") is True
    assert client_config.is_usa_job("Must know Java OR Python. Remote worldwide.") is False
    assert client_config.is_usa_job("Candidate, based in Manila, Philippines") is False


def test_domain_mismatch_is_title_scoped():
    ok, _ = client_config.matches_strict_filter(
        "Java Developer in Dallas, TX. Work closely with the QA team.", "safi")
    assert ok is True
    ok, reason = client_config.matches_strict_filter(
        "QA Engineer in Dallas, TX. Selenium.", "safi")
    assert (ok, reason) == (False, "mismatched_role")


def test_unknown_candidate_is_typed_rejection():
    assert client_config.matches_strict_filter("Java in Dallas, TX", "nobody") == (
        False, "unknown_candidate")


def test_jd_keywords_unique():
    assert len(client_config.JD_KEYWORDS) == len(set(client_config.JD_KEYWORDS)) >= 60


def test_csv_duplicate_header_migration(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    (tmp_path / "recruiters.csv").write_text(
        "recruiter_name,recruiter_email,recruiter_email,role\n"
        "Alice,alice@x.com,DUP@x.com,Java Dev\n", encoding="utf-8")
    csv_store.auto_migrate_csvs()
    rows = csv_store.load_recruiters()
    assert rows[0]["recruiter_email"] == "alice@x.com"  # first occurrence wins
    assert rows[0]["role"] == "Java Dev"                # not shifted/corrupted


def test_csv_junk_int_cells_do_not_crash(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    csv_store.auto_migrate_csvs()
    csv_store.record_send("R", "a@x.com", "Java", "u", "safi", "S", "<m1>")
    rows = csv_store.load_history()
    rows[0]["followup_count"] = "oops"
    csv_store._write_rows_atomic(Path("email_sent_history.csv"), csv_store.HISTORY_HEADERS, rows)
    assert csv_store.update_followup("a@x.com", "safi", "<m1>") is True
    assert csv_store.get_pipeline_counts()["followups_sent"] == 1  # junk counted as 0, then +1


def test_csv_pending_filter_and_replied_guard(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    csv_store.auto_migrate_csvs()
    csv_store.append_recruiter("A", "a@x.com", "Java Developer", "u", "jd", "pending")
    csv_store.append_recruiter("B", "b@x.com", "Python Developer", "u", "jd", "pending")
    pending = csv_store.get_pending_recruiters("safi")
    assert [r["recruiter_email"] for r in pending] == ["a@x.com"]
    csv_store.record_send_failed("A", "a@x.com", "Java Developer", "u", "safi", "S")
    failed_id = csv_store.load_history()[0]["message_id"]
    assert csv_store.mark_replied("a@x.com", "safi", failed_id) is False  # failed != sent


def test_csv_duplicate_sent_blocked(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    csv_store.auto_migrate_csvs()
    csv_store.record_send("R", "dup@x.com", "Java", "u", "safi", "S", "<m1>")
    try:
        csv_store.record_send("R", "DUP@x.com", "Java", "u", "safi", "S", "<m2>")
        raise AssertionError("duplicate sent record was not blocked")
    except ValueError:
        pass


def test_csv_formula_injection_neutralised(tmp_path, monkeypatch):
    monkeypatch.chdir(tmp_path)
    csv_store.auto_migrate_csvs()
    csv_store.append_recruiter("=cmd", "a@x.com", "Java", "u", "=2+5", "pending")
    raw = (tmp_path / "recruiters.csv").read_text(encoding="utf-8")
    assert "'=cmd" in raw and "'=2+5" in raw


def test_lock_token_and_stale_reclaim(tmp_path):
    lock = WordCOMLock(lock_dir=tmp_path, timeout=1.0)
    with lock:
        stash = lock.lock_path.read_text(encoding="utf-8")
        assert stash.startswith(f"{os.getpid()}:")
    assert not lock.lock_path.exists()
    # Stale lock (crashed holder): aged file is reclaimed instead of blocking forever
    stale = tmp_path / "word_com.lock"
    stale.write_text("99999:dead", encoding="utf-8")
    old = time.time() - 10000
    os.utime(stale, (old, old))
    with WordCOMLock(lock_dir=tmp_path, timeout=2.0, stale_after=600):
        pass
    assert not stale.exists()


def test_session_requires_li_at_cookie(tmp_path, monkeypatch):
    session = tmp_path / "session.json"
    monkeypatch.setattr(linkedin_login, "SESSION_FILE", session)
    session.write_text(json.dumps({"cookies": [{"name": "_ga", "value": "x"}]}), encoding="utf-8")
    assert linkedin_login.is_session_valid() is False
    session.write_text(json.dumps({"cookies": [{"name": "li_at", "value": "token"}]}), encoding="utf-8")
    assert linkedin_login.is_session_valid() is True


def test_linkedin_login_importable_without_playwright():
    # Module import must not require playwright (lazy import inside functions)
    assert hasattr(linkedin_login, "setup_linkedin_session")

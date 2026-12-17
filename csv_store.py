"""
Flat CSV Database Persistence Module
Recruitment and Outreach Automation System

Provides canonical schemas, runtime auto-migration, read/append/update helpers,
and de-duplication for the two flat CSV databases:
- recruiters.csv: lead pipeline state
- email_sent_history.csv: append-only send ledger + de-duplication source

All I/O uses UTF-8 encoding and safe atomic rewrites.
"""

import csv
import os
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple, Set
from tempfile import NamedTemporaryFile


# =============================================================================
# Canonical Schemas
# =============================================================================

RECRUITERS_CSV = "recruiters.csv"
HISTORY_CSV = "email_sent_history.csv"

RECRUITERS_HEADERS = [
    "recruiter_name",
    "recruiter_email",
    "role",
    "post_url",
    "job_description",
    "email_sent_status",
    "timestamp",
]

HISTORY_HEADERS = [
    "recruiter_name",
    "recruiter_email",
    "role",
    "post_url",
    "candidate",
    "email_sent_status",
    "timestamp",
    "subject",
    "message_id",
    "followup_count",
    "last_followup_at",
    "replied",
]

RECRUITERS_STATUSES = {"pending", "sent", "failed", "mismatched_role"}
HISTORY_STATUSES = {"sent", "failed"}

# Safe defaults for auto-migration
DEFAULT_VALUES = {
    "recruiter_name": "",
    "recruiter_email": "",
    "role": "",
    "post_url": "",
    "job_description": "",
    "email_sent_status": "pending",
    "timestamp": "",  # Will be set to current time during migration if missing
    "candidate": "",
    "subject": "",
    "message_id": "",
    "followup_count": 0,
    "last_followup_at": "",
    "replied": 0,
}

# Migration-specific defaults (used during auto-migration for missing columns)
MIGRATION_DEFAULTS = {
    "recruiter_name": "",
    "recruiter_email": "",
    "role": "",
    "post_url": "",
    "job_description": "",
    "email_sent_status": "pending",
    "timestamp": "",  # Filled with current timestamp during migration
    "candidate": "",
    "subject": "",
    "message_id": "",
    "followup_count": 0,
    "last_followup_at": "",
    "replied": 0,
}

CSV_ENCODING = "utf-8"
CSV_NEWLINE = ""
TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"


# =============================================================================
# Core I/O Helpers
# =============================================================================

def _now_timestamp() -> str:
    """Return current local time as YYYY-MM-DD HH:MM:SS string."""
    return datetime.now().strftime(TIMESTAMP_FORMAT)


def _read_rows(path: Path) -> List[Dict[str, str]]:
    """Read all rows from a CSV as dicts. Returns empty list if file missing/empty."""
    if not path.exists() or path.stat().st_size == 0:
        return []
    with open(path, "r", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        reader = csv.DictReader(f)
        return list(reader)


def _write_rows_atomic(path: Path, headers: List[str], rows: List[Dict[str, str]]) -> None:
    """
    Write rows to CSV atomically using a temp file + os.replace.
    Ensures no partial/corrupted CSV on crash or interruption.
    """
    # Ensure all rows have all headers
    for row in rows:
        for h in headers:
            if h not in row:
                row[h] = DEFAULT_VALUES.get(h, "")

    with NamedTemporaryFile(
        mode="w",
        encoding=CSV_ENCODING,
        newline=CSV_NEWLINE,
        dir=path.parent,
        delete=False,
        suffix=".tmp",
    ) as tmp:
        writer = csv.DictWriter(tmp, fieldnames=headers, extrasaction="ignore")
        writer.writeheader()
        writer.writerows(rows)
        tmp_path = Path(tmp.name)

    # Atomic replace on same filesystem
    os.replace(tmp_path, path)


def _ensure_csv(path: Path, headers: List[str]) -> None:
    """Create CSV with canonical headers if missing."""
    if not path.exists():
        _write_rows_atomic(path, headers, [])


# =============================================================================
# Auto-Migration
# =============================================================================

def auto_migrate_csvs() -> None:
    """
    Runtime startup migration for both CSVs.
    - Creates missing files with canonical headers.
    - Adds missing columns with safe defaults.
    - Preserves all existing rows and data.
    - Handles duplicate headers (keeps first occurrence).
    """
    # recruiters.csv
    _migrate_single(RECRUITERS_CSV, RECRUITERS_HEADERS, "pending")

    # email_sent_history.csv
    _migrate_single(HISTORY_CSV, HISTORY_HEADERS, "")


def _migrate_single(path_str: str, canonical_headers: List[str], default_status: str) -> None:
    """Migrate a single CSV to canonical headers."""
    path = Path(path_str)

    if not path.exists():
        _write_rows_atomic(path, canonical_headers, [])
        return

    # Read existing with all columns
    with open(path, "r", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        reader = csv.reader(f)
        rows = list(reader)

    if not rows:
        # Empty file — rewrite with canonical headers
        _write_rows_atomic(path, canonical_headers, [])
        return

    # Parse headers (first row)
    raw_headers = rows[0]
    # Deduplicate headers: keep first occurrence
    seen = set()
    deduped_headers = []
    for h in raw_headers:
        if h not in seen:
            seen.add(h)
            deduped_headers.append(h)

    # Parse data rows
    data_rows = rows[1:]

    # Build column index map for existing headers
    col_index = {h: i for i, h in enumerate(deduped_headers)}

    # Determine missing columns
    missing = [h for h in canonical_headers if h not in col_index]

    if not missing:
        # Already up to date
        return

    # Build new rows with missing columns added (migration defaults)
    migration_defaults = MIGRATION_DEFAULTS.copy()
    migration_defaults["timestamp"] = _now_timestamp()  # Use current time for missing timestamps
    migration_defaults["email_sent_status"] = default_status

    new_rows = []
    for row in data_rows:
        new_row = {}
        for h in canonical_headers:
            if h in col_index and col_index[h] < len(row):
                val = row[col_index[h]]
                new_row[h] = val if val != "" else migration_defaults.get(h, "")
            else:
                new_row[h] = migration_defaults.get(h, "")
        new_rows.append(new_row)

    # Write back atomically
    _write_rows_atomic(path, canonical_headers, new_rows)


# =============================================================================
# Recruiters CSV — Lead Pipeline
# =============================================================================

def load_recruiters() -> List[Dict[str, str]]:
    """Load all recruiter lead records."""
    _ensure_csv(Path(RECRUITERS_CSV), RECRUITERS_HEADERS)
    return _read_rows(Path(RECRUITERS_CSV))


def append_recruiter(
    recruiter_name: str,
    recruiter_email: str,
    role: str,
    post_url: str,
    job_description: str,
    email_sent_status: str,
) -> None:
    """
    Append a new scraped recruiter lead.
    email_sent_status must be 'pending' or 'mismatched_role'.
    """
    if email_sent_status not in ("pending", "mismatched_role"):
        raise ValueError(f"Invalid status for new recruiter: {email_sent_status}")

    row = {
        "recruiter_name": recruiter_name or "",
        "recruiter_email": recruiter_email or "",
        "role": role,
        "post_url": post_url or "",
        "job_description": job_description or "",
        "email_sent_status": email_sent_status,
        "timestamp": _now_timestamp(),
    }

    path = Path(RECRUITERS_CSV)
    _ensure_csv(path, RECRUITERS_HEADERS)
    with open(path, "a", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        writer = csv.DictWriter(f, fieldnames=RECRUITERS_HEADERS, extrasaction="ignore")
        writer.writerow(row)


def update_recruiter_status(recruiter_email: str, role: str, new_status: str) -> bool:
    """
    Update email_sent_status for a lead matching (recruiter_email, role).
    Returns True if updated, False if not found.
    """
    if new_status not in RECRUITERS_STATUSES:
        raise ValueError(f"Invalid status: {new_status}")

    path = Path(RECRUITERS_CSV)
    rows = load_recruiters()
    updated = False
    for row in rows:
        if row.get("recruiter_email", "").strip().lower() == recruiter_email.strip().lower() \
           and row.get("role", "") == role:
            row["email_sent_status"] = new_status
            updated = True

    if updated:
        _write_rows_atomic(Path(RECRUITERS_CSV), RECRUITERS_HEADERS, rows)
    return updated


def get_pending_recruiters(candidate_id: Optional[str] = None) -> List[Dict[str, str]]:
    """Get all pending recruiters, optionally filtered by role (via candidate's CANDIDATE_ROLES)."""
    rows = load_recruiters()
    pending = [r for r in rows if r.get("email_sent_status") == "pending"]
    return pending


def recruiter_exists(recruiter_email: str, role: str) -> bool:
    """Check if a lead already exists for this email+role."""
    rows = load_recruiters()
    for r in rows:
        if r.get("recruiter_email", "").strip().lower() == recruiter_email.strip().lower() \
           and r.get("role", "") == role:
            return True
    return False


# =============================================================================
# Email History CSV — Send Ledger & De-Duplication
# =============================================================================

def load_history() -> List[Dict[str, str]]:
    """Load all outreach history records."""
    _ensure_csv(Path(HISTORY_CSV), HISTORY_HEADERS)
    return _read_rows(Path(HISTORY_CSV))


def has_sent_to(recruiter_email: str, candidate: str) -> bool:
    """
    De-duplication check: has this candidate already sent to this recruiter?
    Returns True if a 'sent' record exists for (candidate, recruiter_email).
    """
    rows = load_history()
    email_norm = recruiter_email.strip().lower()
    for r in rows:
        if r.get("candidate", "") == candidate \
           and r.get("recruiter_email", "").strip().lower() == recruiter_email.strip().lower() \
           and r.get("email_sent_status") == "sent":
            return True
    return False


def record_send(
    recruiter_name: str,
    recruiter_email: str,
    role: str,
    post_url: str,
    candidate: str,
    subject: str,
    message_id: str,
) -> None:
    """Record a successful send in the history ledger."""
    row = {
        "recruiter_name": recruiter_name or "",
        "recruiter_email": recruiter_email,
        "role": role,
        "post_url": post_url or "",
        "candidate": candidate,
        "email_sent_status": "sent",
        "timestamp": _now_timestamp(),
        "subject": subject,
        "message_id": message_id,
        "followup_count": "0",
        "last_followup_at": "",
        "replied": "0",
    }
    path = Path(HISTORY_CSV)
    _ensure_csv(path, HISTORY_HEADERS)
    with open(path, "a", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        writer = csv.DictWriter(f, fieldnames=HISTORY_HEADERS, extrasaction="ignore")
        writer.writerow(row)


def record_send_failed(
    recruiter_name: str,
    recruiter_email: str,
    role: str,
    post_url: str,
    candidate: str,
    subject: str,
) -> None:
    """Record a failed send attempt (does not block future retries)."""
    row = {
        "recruiter_name": recruiter_name or "",
        "recruiter_email": recruiter_email,
        "role": role,
        "post_url": post_url or "",
        "candidate": candidate,
        "email_sent_status": "failed",
        "timestamp": _now_timestamp(),
        "subject": subject,
        "message_id": "",
        "followup_count": "0",
        "last_followup_at": "",
        "replied": "0",
    }
    path = Path(HISTORY_CSV)
    _ensure_csv(path, HISTORY_HEADERS)
    with open(path, "a", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        writer = csv.DictWriter(f, fieldnames=HISTORY_HEADERS, extrasaction="ignore")
        writer.writerow(row)


def update_followup(recruiter_email: str, candidate: str, message_id: str) -> bool:
    """
    Increment followup_count and set last_followup_at for a sent thread.
    Returns True if updated, False if thread not found.
    """
    path = Path(HISTORY_CSV)
    rows = load_history()
    updated = False
    for row in rows:
        if row.get("candidate", "") == candidate \
           and row.get("recruiter_email", "").strip().lower() == recruiter_email.strip().lower() \
           and row.get("message_id", "") == message_id \
           and row.get("email_sent_status") == "sent":
            row["followup_count"] = str(int(row.get("followup_count", "0")) + 1)
            row["last_followup_at"] = _now_timestamp()
            updated = True

    if updated:
        _write_rows_atomic(path, HISTORY_HEADERS, rows)
    return updated


def mark_replied(recruiter_email: str, candidate: str, message_id: str) -> bool:
    """
    Mark a thread as replied (replied = 1).
    Returns True if updated, False if thread not found.
    """
    path = Path(HISTORY_CSV)
    rows = load_history()
    updated = False
    for row in rows:
        if row.get("candidate", "") == candidate \
           and row.get("recruiter_email", "").strip().lower() == recruiter_email.strip().lower() \
           and row.get("message_id", "") == message_id:
            row["replied"] = "1"
            updated = True

    if updated:
        _write_rows_atomic(path, HISTORY_HEADERS, rows)
    return updated


def get_eligible_for_followup(candidate: str, days: int = 7) -> List[Dict[str, str]]:
    """
    Get threads eligible for follow-up:
    - email_sent_status == "sent"
    - followup_count == 0
    - replied == 0
    - timestamp >= days old
    """
    rows = load_history()
    cutoff = datetime.now().timestamp() - (days * 86400)
    eligible = []
    for r in rows:
        if r.get("candidate", "") != candidate:
            continue
        if r.get("email_sent_status") != "sent":
            continue
        if int(r.get("followup_count", "0")) != 0:
            continue
        if r.get("replied", "0") != "0":
            continue
        try:
            ts = datetime.strptime(r.get("timestamp", ""), TIMESTAMP_FORMAT).timestamp()
            if ts <= cutoff:
                eligible.append(r)
        except ValueError:
            continue
    return eligible


def get_oldest_unreplied_sent_timestamp() -> Optional[datetime]:
    """
    Get the oldest 'sent' + 'replied == 0' timestamp for IMAP window anchor.
    Returns None if no such records.
    """
    rows = load_history()
    oldest = None
    for r in rows:
        if r.get("email_sent_status") == "sent" and r.get("replied", "0") == "0":
            try:
                ts = datetime.strptime(r.get("timestamp", ""), TIMESTAMP_FORMAT)
                if oldest is None or ts < oldest:
                    oldest = ts
            except ValueError:
                continue
    return oldest


def get_all_sent_history() -> List[Dict[str, str]]:
    """Get all 'sent' records for analytics."""
    rows = load_history()
    return [r for r in rows if r.get("email_sent_status") == "sent"]


# =============================================================================
# Analytics Helpers
# =============================================================================

def get_pipeline_counts(candidate: Optional[str] = None) -> Dict[str, int]:
    """Get pipeline counts for analytics."""
    recruiters = load_recruiters()
    history = load_history()

    if candidate:
        # Filter by role for this candidate (approximate via role match)
        from client_config import get_search_roles
        search_roles = get_search_roles(candidate) if candidate in __import__("client_config").CLIENTS else []
        recruiters = [r for r in recruiters if r.get("role") in search_roles]
        history = [h for h in history if h.get("candidate") == candidate]

    counts = {
        "total_scraped": len(recruiters),
        "pending": sum(1 for r in recruiters if r.get("email_sent_status") == "pending"),
        "sent": sum(1 for r in recruiters if r.get("email_sent_status") == "sent"),
        "failed": sum(1 for r in recruiters if r.get("email_sent_status") == "failed"),
        "mismatched_role": sum(1 for r in recruiters if r.get("email_sent_status") == "mismatched_role"),
        "history_sent": sum(1 for h in history if h.get("email_sent_status") == "sent"),
        "history_failed": sum(1 for h in history if h.get("email_sent_status") == "failed"),
        "followups_sent": sum(int(h.get("followup_count", "0")) for h in history),
        "replies": sum(1 for h in history if h.get("replied") == "1"),
    }
    counts["reply_rate"] = round((counts["replies"] / counts["history_sent"] * 100), 1) if counts["history_sent"] > 0 else 0.0
    return counts


# =============================================================================
# Self-Test / Verification
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phase 1.4.
    Returns True if all checks pass.
    """
    print("=== Phase 1.4 Verification ===")
    all_pass = True

    # 1. Missing CSV creation
    print("1. Missing CSV creation...")
    for f in [RECRUITERS_CSV, HISTORY_CSV]:
        if Path(f).exists():
            Path(f).unlink()
    auto_migrate_csvs()
    assert Path(RECRUITERS_CSV).exists(), "recruiters.csv not created"
    assert Path(HISTORY_CSV).exists(), "email_sent_history.csv not created"
    with open(RECRUITERS_CSV, "r", encoding=CSV_ENCODING) as f:
        assert f.readline().strip() == ",".join(RECRUITERS_HEADERS)
    with open(HISTORY_CSV, "r", encoding=CSV_ENCODING) as f:
        assert f.readline().strip() == ",".join(HISTORY_HEADERS)
    print("  [OK] Missing CSVs created with canonical headers")

    # 2. Auto-migration on legacy CSV
    print("2. Auto-migration on legacy CSV...")
    with open(RECRUITERS_CSV, "w", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        f.write("recruiter_name,recruiter_email,role\n")  # missing columns
        f.write("Test,test@ex.com,Java Dev\n")
    auto_migrate_csvs()
    rows = load_recruiters()
    assert len(rows) == 1
    assert rows[0]["email_sent_status"] == "pending"
    assert rows[0]["timestamp"] != ""
    assert rows[0]["post_url"] == ""
    print("  [OK] Legacy CSV migrated with safe defaults, data preserved")

    # 3. Multiline job_description round-trip
    print("3. Multiline job_description round-trip...")
    job_desc = "Line 1\nLine 2 with, comma\nLine 3"
    append_recruiter("Test", "multi@ex.com", "Java Dev", "url", job_desc, "pending")
    rows = load_recruiters()
    found = next(r for r in rows if r["recruiter_email"] == "multi@ex.com")
    assert found["job_description"] == job_desc
    print("  [OK] Multiline description round-trips correctly")

    # 4. De-duplication
    print("4. De-duplication check...")
    record_send("Recruiter", "dup@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-1>")
    assert has_sent_to("dup@ex.com", "safi") == True
    assert has_sent_to("dup@ex.com", "other") == False
    # Failed send doesn't block
    record_send_failed("Recruiter", "dup@ex.com", "Java Dev", "url", "safi", "Subject")
    assert has_sent_to("dup@ex.com", "safi") == True  # still has sent
    print("  [OK] De-duplication works (sent blocks, failed retries)")

    # 5. Follow-up / replied updates
    print("5. Follow-up / replied updates...")
    record_send("Recruiter", "fu@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-2>")
    assert update_followup("fu@ex.com", "safi", "<msg-2>") == True
    rows = load_history()
    fu_row = next(r for r in rows if r["message_id"] == "<msg-2>")
    assert fu_row["followup_count"] == "1"
    assert fu_row["last_followup_at"] != ""
    assert mark_replied("fu@ex.com", "safi", "<msg-2>") == True
    rows = load_history()
    fu_row = next(r for r in rows if r["message_id"] == "<msg-2>")
    assert fu_row["replied"] == "1"
    print("  [OK] followup_count, last_followup_at, replied updates work")

    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    run_verification()
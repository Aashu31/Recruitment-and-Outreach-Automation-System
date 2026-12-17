"""
Flat CSV Database Persistence Module
Recruitment and Outreach Automation System

Provides canonical schemas, runtime auto-migration, read/append/update helpers,
and de-duplication for the two flat CSV databases:
- recruiters.csv: lead pipeline state
- email_sent_history.csv: append-only send ledger + de-duplication source

All I/O uses UTF-8 encoding and safe atomic rewrites. String cells that start
with spreadsheet formula characters are written with a protective leading
apostrophe (CSV injection defense) and transparently restored on read.
"""

import csv
import os
from datetime import datetime, timedelta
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
    "timestamp": "",
    "candidate": "",
    "subject": "",
    "message_id": "",
    "followup_count": "0",
    "last_followup_at": "",
    "replied": "0",
}

# Migration-specific defaults (used during auto-migration for missing columns)
MIGRATION_DEFAULTS = {
    "recruiter_name": "",
    "recruiter_email": "",
    "role": "",
    "post_url": "",
    "job_description": "",
    "email_sent_status": "pending",
    "timestamp": "",  # Empty: treated as "no send yet", never as eligible
    "candidate": "",
    "subject": "",
    "message_id": "",
    "followup_count": "0",
    "last_followup_at": "",
    "replied": "0",
}

CSV_ENCODING = "utf-8"
CSV_NEWLINE = ""
TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"

_FORMULA_TRIGGER_CHARS = ("=", "+", "-", "@", "\t", "\r")


# =============================================================================
# Core Helpers
# =============================================================================

def _now_timestamp() -> str:
    """Return current local time as YYYY-MM-DD HH:MM:SS string."""
    return datetime.now().strftime(TIMESTAMP_FORMAT)


def _safe_int(value: Any, default: int = 0) -> int:
    """Parse an integer CSV cell without crashing on junk values."""
    try:
        if isinstance(value, bool):
            return max(default, int(value))
        text = str(value).strip()
        if text == "":
            return default
        number = int(text)
        return number if number >= 0 else default
    except (TypeError, ValueError):
        return default


def _sanitize_formula(value: Any) -> Any:
    """Prepend an apostrophe to cells that spreadsheets would treat as formulas."""
    if isinstance(value, str) and value and value[0] in _FORMULA_TRIGGER_CHARS:
        return "'" + value
    return value


def _unsanitize_formula(value: Any) -> Any:
    """Reverse _sanitize_formula so logical cell values round-trip unchanged."""
    if (
        isinstance(value, str)
        and len(value) >= 2
        and value[0] == "'"
        and value[1] in _FORMULA_TRIGGER_CHARS
    ):
        return value[1:]
    return value


def _cell_text(value: Any, default: str = "") -> str:
    """Coerce a CSV cell to a sanitized string value."""
    if value is None:
        value = default
    if not isinstance(value, str):
        value = str(value)
    return _sanitize_formula(value)


def _read_rows(path: Path) -> List[Dict[str, str]]:
    """Read all rows from a CSV as dicts. Returns empty list if file missing/empty."""
    if not path.exists() or path.stat().st_size == 0:
        return []
    with open(path, "r", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        reader = csv.DictReader(f)
        rows: List[Dict[str, str]] = []
        for row in reader:
            clean: Dict[str, str] = {}
            for key, value in row.items():
                if key is None:
                    continue  # Ignore overflow cells beyond the header
                if isinstance(key, str):
                    key = key.lstrip("\ufeff").strip()
                if isinstance(value, list):
                    value = ",".join(value)
                clean[key] = _unsanitize_formula(value if value is not None else "")
            rows.append(clean)
        return rows


def _read_raw_rows(path: Path) -> List[List[str]]:
    """Read a CSV file as raw rows (header included)."""
    with open(path, "r", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        return list(csv.reader(f))


def _normalize_header_list(raw_headers: List[str]) -> Tuple[List[str], List[int]]:
    """
    Keep the first occurrence of each non-empty header name and remember its
    original column index, so duplicate/blank headers can never shift values.
    """
    kept_headers: List[str] = []
    kept_indices: List[int] = []
    seen: Set[str] = set()
    for idx, raw_name in enumerate(raw_headers):
        name = (raw_name or "")
        if idx == 0:
            name = name.lstrip("\ufeff")
        name = name.strip()
        if not name or name in seen:
            continue
        seen.add(name)
        kept_headers.append(name)
        kept_indices.append(idx)
    return kept_headers, kept_indices


def _file_headers(path: Path, canonical_headers: List[str]) -> List[str]:
    """
    Return the on-disk header order for rewrites so forward-compatible extra
    columns are preserved; fall back to canonical headers when unavailable.
    """
    try:
        if path.exists() and path.stat().st_size > 0:
            rows = _read_raw_rows(path)
            if rows:
                raw = rows[0]
                if raw:
                    raw[0] = raw[0].lstrip("\ufeff")
                kept, _ = _normalize_header_list(raw)
                if kept and all(h in kept for h in canonical_headers):
                    return kept
    except OSError:
        pass
    return list(canonical_headers)


def _write_rows_atomic(path: Path, headers: List[str], rows: List[Dict[str, Any]]) -> None:
    """
    Write rows to CSV atomically using a same-directory temp file + os.replace.
    Ensures no partial/corrupted CSV on crash or interruption.
    """
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)

    normalized: List[Dict[str, Any]] = []
    for row in rows:
        new_row: Dict[str, Any] = {}
        for h in headers:
            value = row.get(h, DEFAULT_VALUES.get(h, ""))
            if value is None:
                value = DEFAULT_VALUES.get(h, "")
            new_row[h] = _cell_text(value, DEFAULT_VALUES.get(h, ""))
        normalized.append(new_row)

    tmp_path: Optional[Path] = None
    try:
        with NamedTemporaryFile(
            mode="w",
            encoding=CSV_ENCODING,
            newline=CSV_NEWLINE,
            dir=str(path.parent),
            delete=False,
            suffix=".tmp",
        ) as tmp:
            writer = csv.DictWriter(
                tmp,
                fieldnames=headers,
                extrasaction="ignore",
                quoting=csv.QUOTE_MINIMAL,
            )
            writer.writeheader()
            writer.writerows(normalized)
            tmp_path = Path(tmp.name)

        # Atomic replace on same filesystem
        os.replace(tmp_path, path)
        tmp_path = None
    finally:
        if tmp_path is not None:
            try:
                tmp_path.unlink(missing_ok=True)
            except OSError:
                pass


def _ensure_csv(path: Path, headers: List[str]) -> None:
    """Create CSV with canonical headers if missing or empty (header-less)."""
    path = Path(path)
    if not path.exists() or path.stat().st_size == 0:
        _write_rows_atomic(path, headers, [])


def _append_row(path: Path, canonical_headers: List[str], row: Dict[str, Any]) -> None:
    """
    Append one row using the on-disk header order (so extra forward-compatible
    columns stay aligned) with formula-injection neutralization.
    """
    path = Path(path)
    _ensure_csv(path, canonical_headers)
    headers = _file_headers(path, canonical_headers)
    clean_row: Dict[str, Any] = {}
    for h in headers:
        value = row.get(h, DEFAULT_VALUES.get(h, ""))
        clean_row[h] = _cell_text(value, DEFAULT_VALUES.get(h, ""))

    with open(path, "a", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
        writer = csv.DictWriter(
            f,
            fieldnames=headers,
            extrasaction="ignore",
            quoting=csv.QUOTE_MINIMAL,
        )
        writer.writerow(clean_row)


# =============================================================================
# Auto-Migration
# =============================================================================

def auto_migrate_csvs() -> None:
    """
    Runtime startup migration for both CSVs (docs/04 §6).
    - Creates missing files with canonical headers.
    - De-duplicates duplicate/blank headers keeping the first occurrence's values.
    - Appends missing canonical columns in canonical order with safe defaults.
    - Preserves existing column order, extra columns, and all existing rows.
    """
    _migrate_single(RECRUITERS_CSV, RECRUITERS_HEADERS, "pending")
    _migrate_single(HISTORY_CSV, HISTORY_HEADERS, "")


def _migrate_single(path_str: str, canonical_headers: List[str], default_status: str) -> None:
    """Migrate a single CSV to include the full canonical header set."""
    path = Path(path_str)

    if not path.exists():
        _write_rows_atomic(path, list(canonical_headers), [])
        return

    rows = _read_raw_rows(path)
    if not rows:
        # Empty file — rewrite with canonical headers
        _write_rows_atomic(path, list(canonical_headers), [])
        return

    raw_headers = list(rows[0])
    kept_headers, kept_indices = _normalize_header_list(raw_headers)
    data_rows = rows[1:]

    seen = set(kept_headers)
    missing = [h for h in canonical_headers if h not in seen]

    # Rewrite when canonical columns are missing or junk (blank/duplicate/
    # BOM/whitespace) headers had to be dropped; otherwise the file is canonical.
    had_bom = bool(raw_headers and raw_headers[0].startswith("\ufeff"))
    headers_drifted = any(
        (h or "").strip() == "" or (h or "").strip() != (h or "")
        for h in raw_headers
    )
    needs_rewrite = bool(missing) or len(kept_headers) != len(raw_headers) or had_bom or headers_drifted
    if not needs_rewrite:
        return

    migration_defaults = dict(MIGRATION_DEFAULTS)
    migration_defaults["email_sent_status"] = default_status
    migration_defaults["timestamp"] = ""  # Never fabricated; empty means "no send yet"

    new_headers = kept_headers + missing  # Preserve existing order (incl. extras)
    new_rows: List[Dict[str, str]] = []

    for row in data_rows:
        if not row:
            continue  # Skip blank physical lines
        new_row: Dict[str, str] = {}
        # Existing columns keep their values unchanged (no default substitution)
        for header, idx in zip(kept_headers, kept_indices):
            new_row[header] = row[idx] if idx < len(row) else ""
        # Missing canonical columns get safe defaults
        for header in missing:
            new_row[header] = migration_defaults.get(header, DEFAULT_VALUES.get(header, ""))
        new_rows.append(new_row)

    _write_rows_atomic(path, new_headers, new_rows)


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
        "recruiter_name": "" if recruiter_name is None else str(recruiter_name),
        "recruiter_email": str(recruiter_email or "").strip().lower(),
        "role": "" if role is None else str(role),
        "post_url": str(post_url or "").strip(),
        "job_description": "" if job_description is None else str(job_description),
        "email_sent_status": email_sent_status,
        "timestamp": _now_timestamp(),
    }

    _append_row(Path(RECRUITERS_CSV), RECRUITERS_HEADERS, row)


def update_recruiter_status(recruiter_email: str, role: str, new_status: str) -> bool:
    """
    Update email_sent_status for leads matching (recruiter_email, role).
    Returns True if updated, False if not found.
    """
    if new_status not in RECRUITERS_STATUSES:
        raise ValueError(f"Invalid status: {new_status}")

    path = Path(RECRUITERS_CSV)
    rows = load_recruiters()
    email_norm = str(recruiter_email or "").strip().lower()
    updated = False
    for row in rows:
        if (
            (row.get("recruiter_email") or "").strip().lower() == email_norm
            and (row.get("role") or "") == role
        ):
            row["email_sent_status"] = new_status
            updated = True

    if updated:
        _write_rows_atomic(path, _file_headers(path, RECRUITERS_HEADERS), rows)
    return updated


def get_pending_recruiters(candidate_id: Optional[str] = None) -> List[Dict[str, str]]:
    """
    Get pending recruiters. When candidate_id is supplied, only leads whose
    role belongs to that candidate's CANDIDATE_ROLES search/primary roles are
    returned.
    """
    rows = load_recruiters()
    pending = [r for r in rows if (r.get("email_sent_status") or "") == "pending"]

    if candidate_id is not None:
        from client_config import CANDIDATE_ROLES, get_search_roles, get_primary_role

        if candidate_id not in CANDIDATE_ROLES:
            return []
        allowed_roles = set(get_search_roles(candidate_id)) | {get_primary_role(candidate_id)}
        pending = [r for r in pending if (r.get("role") or "").strip() in allowed_roles]

    return pending


def recruiter_exists(recruiter_email: str, role: str) -> bool:
    """Check if a lead already exists for this email+role."""
    rows = load_recruiters()
    email_norm = str(recruiter_email or "").strip().lower()
    for r in rows:
        if (
            (r.get("recruiter_email") or "").strip().lower() == email_norm
            and (r.get("role") or "") == role
        ):
            return True
    return False


# =============================================================================
# Email History CSV — Send Ledger & De-Duplication
# =============================================================================

def load_history() -> List[Dict[str, str]]:
    """Load all outreach history records."""
    _ensure_csv(Path(HISTORY_CSV), HISTORY_HEADERS)
    return _read_rows(Path(HISTORY_CSV))


def _norm_email(value: Any) -> str:
    return str(value or "").strip().lower()


def _norm_candidate(value: Any) -> str:
    return str(value or "").strip().lower()


def _thread_matches(row: Dict[str, str], recruiter_email: str, candidate: str) -> bool:
    """Case-insensitive, whitespace-trimmed (candidate, recruiter_email) match."""
    return (
        _norm_candidate(row.get("candidate")) == _norm_candidate(candidate)
        and _norm_email(row.get("recruiter_email")) == _norm_email(recruiter_email)
    )


def has_sent_to(recruiter_email: str, candidate: str) -> bool:
    """
    De-duplication check: has this candidate already sent to this recruiter?
    Returns True if a 'sent' record exists for (candidate, recruiter_email).
    """
    rows = load_history()
    email_norm = str(recruiter_email or "").strip().lower()
    return any(
        _thread_matches(r, email_norm, candidate)
        and (r.get("email_sent_status") or "") == "sent"
        for r in rows
    )


def record_send(
    recruiter_name: str,
    recruiter_email: str,
    role: str,
    post_url: str,
    candidate: str,
    subject: str,
    message_id: str,
) -> None:
    """
    Record a successful send in the history ledger.

    - Raises ValueError if a 'sent' row already exists for
      (candidate, recruiter_email) — duplicate sends are blocked.
    - If a retryable 'failed' row exists for the pair, it is updated in place
      to 'sent' (one thread row per candidate × recruiter, docs/04 §4/§5.2).
    - Otherwise a new row is appended.
    """
    email_norm = str(recruiter_email or "").strip().lower()
    path = Path(HISTORY_CSV)
    history = load_history()

    if any(
        _thread_matches(r, email_norm, candidate)
        and (r.get("email_sent_status") or "") == "sent"
        for r in history
    ):
        raise ValueError(
            f"Duplicate send blocked for candidate '{candidate}' and '{email_norm}'"
        )

    now = _now_timestamp()
    new_values = {
        "recruiter_name": "" if recruiter_name is None else str(recruiter_name),
        "recruiter_email": email_norm,
        "role": "" if role is None else str(role),
        "post_url": str(post_url or "").strip(),
        "candidate": "" if candidate is None else str(candidate),
        "email_sent_status": "sent",
        "timestamp": now,
        "subject": "" if subject is None else str(subject),
        "message_id": "" if message_id is None else str(message_id),
        "followup_count": "0",
        "last_followup_at": "",
        "replied": "0",
    }

    existing_failed = None
    for row in history:
        if (
            _thread_matches(row, email_norm, candidate)
            and (row.get("email_sent_status") or "") == "failed"
        ):
            existing_failed = row
            break

    if existing_failed is not None:
        existing_failed.update(new_values)
        _write_rows_atomic(path, _file_headers(path, HISTORY_HEADERS), history)
    else:
        _append_row(path, HISTORY_HEADERS, new_values)


def record_send_failed(
    recruiter_name: str,
    recruiter_email: str,
    role: str,
    post_url: str,
    candidate: str,
    subject: str,
) -> None:
    """
    Record a failed send attempt (retryable — never blocks a future send).
    Existing 'sent' rows are never downgraded; repeated failed attempts for
    the same (candidate, recruiter_email) pair update that thread's failed row.
    """
    email_norm = str(recruiter_email or "").strip().lower()
    path = Path(HISTORY_CSV)
    history = load_history()

    if any(
        _thread_matches(r, email_norm, candidate)
        and (r.get("email_sent_status") or "") == "sent"
        for r in history
    ):
        return

    now = _now_timestamp()
    new_values = {
        "recruiter_name": "" if recruiter_name is None else str(recruiter_name),
        "recruiter_email": email_norm,
        "role": "" if role is None else str(role),
        "post_url": str(post_url or "").strip(),
        "candidate": "" if candidate is None else str(candidate),
        "email_sent_status": "failed",
        "timestamp": now,
        "subject": "" if subject is None else str(subject),
        "message_id": "",
        "followup_count": "0",
        "last_followup_at": "",
        "replied": "0",
    }

    existing_failed = None
    for row in history:
        if (
            _thread_matches(row, email_norm, candidate)
            and (row.get("email_sent_status") or "") == "failed"
        ):
            existing_failed = row
            break

    if existing_failed is not None:
        existing_failed.update(new_values)
        _write_rows_atomic(path, _file_headers(path, HISTORY_HEADERS), history)
    else:
        _append_row(path, HISTORY_HEADERS, new_values)


def update_followup(recruiter_email: str, candidate: str, message_id: str) -> bool:
    """
    Increment followup_count and set last_followup_at for a sent thread.
    Returns True if updated, False if thread not found.
    """
    path = Path(HISTORY_CSV)
    rows = load_history()
    email_norm = str(recruiter_email or "").strip().lower()
    message_norm = str(message_id or "").strip()
    updated = False
    for row in rows:
        if (
            _norm_candidate(row.get("candidate")) == _norm_candidate(candidate)
            and _norm_email(row.get("recruiter_email")) == email_norm
            and (row.get("message_id") or "").strip() == message_norm
            and (row.get("email_sent_status") or "") == "sent"
        ):
            current = _safe_int(row.get("followup_count", "0"), 0)
            row["followup_count"] = str(current + 1)
            row["last_followup_at"] = _now_timestamp()
            updated = True

    if updated:
        _write_rows_atomic(path, _file_headers(path, HISTORY_HEADERS), rows)
    return updated


def mark_replied(recruiter_email: str, candidate: str, message_id: str) -> bool:
    """
    Mark a sent thread as replied (replied = 1). Failed rows are never marked.
    Returns True if updated, False if thread not found.
    """
    path = Path(HISTORY_CSV)
    rows = load_history()
    email_norm = str(recruiter_email or "").strip().lower()
    message_norm = str(message_id or "").strip()
    updated = False
    for row in rows:
        if (
            _norm_candidate(row.get("candidate")) == _norm_candidate(candidate)
            and _norm_email(row.get("recruiter_email")) == email_norm
            and (row.get("message_id") or "").strip() == message_norm
            and (row.get("email_sent_status") or "") == "sent"
        ):
            row["replied"] = "1"
            updated = True

    if updated:
        _write_rows_atomic(path, _file_headers(path, HISTORY_HEADERS), rows)
    return updated


def get_eligible_for_followup(candidate: str, days: int = 7) -> List[Dict[str, str]]:
    """
    Get threads eligible for follow-up:
    - email_sent_status == "sent"
    - followup_count == 0
    - replied == 0
    - timestamp <= now - days
    """
    rows = load_history()
    cutoff = datetime.now() - timedelta(days=days)
    candidate_norm = _norm_candidate(candidate)
    eligible = []
    for r in rows:
        if _norm_candidate(r.get("candidate")) != candidate_norm:
            continue
        if (r.get("email_sent_status") or "") != "sent":
            continue
        if _safe_int(r.get("followup_count", "0"), 0) != 0:
            continue
        if _safe_int(r.get("replied", "0"), 0) != 0:
            continue
        try:
            ts = datetime.strptime((r.get("timestamp") or "").strip(), TIMESTAMP_FORMAT)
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
        if (r.get("email_sent_status") or "") == "sent" and _safe_int(r.get("replied", "0"), 0) == 0:
            try:
                ts = datetime.strptime((r.get("timestamp") or "").strip(), TIMESTAMP_FORMAT)
                if oldest is None or ts < oldest:
                    oldest = ts
            except ValueError:
                continue
    return oldest


def get_all_sent_history() -> List[Dict[str, str]]:
    """Get all 'sent' records for analytics."""
    rows = load_history()
    return [r for r in rows if (r.get("email_sent_status") or "") == "sent"]


# =============================================================================
# Analytics Helpers
# =============================================================================

def get_pipeline_counts(candidate: Optional[str] = None) -> Dict[str, int]:
    """Get pipeline counts for analytics."""
    recruiters = load_recruiters()
    history = load_history()

    if candidate:
        from client_config import CANDIDATE_ROLES, get_search_roles, get_primary_role

        if candidate in CANDIDATE_ROLES:
            search_roles = set(get_search_roles(candidate)) | {get_primary_role(candidate)}
        else:
            search_roles = set()
        recruiters = [r for r in recruiters if (r.get("role") or "").strip() in search_roles]
        history = [
            h for h in history
            if _norm_candidate(h.get("candidate")) == _norm_candidate(candidate)
        ]

    counts = {
        "total_scraped": len(recruiters),
        "pending": sum(1 for r in recruiters if r.get("email_sent_status") == "pending"),
        "sent": sum(1 for r in recruiters if r.get("email_sent_status") == "sent"),
        "failed": sum(1 for r in recruiters if r.get("email_sent_status") == "failed"),
        "mismatched_role": sum(1 for r in recruiters if r.get("email_sent_status") == "mismatched_role"),
        "history_sent": sum(1 for h in history if h.get("email_sent_status") == "sent"),
        "history_failed": sum(1 for h in history if h.get("email_sent_status") == "failed"),
        "followups_sent": sum(_safe_int(h.get("followup_count", "0"), 0) for h in history),
        "replies": sum(1 for h in history if _safe_int(h.get("replied", "0"), 0) == 1),
    }
    counts["reply_rate"] = (
        round((counts["replies"] / counts["history_sent"] * 100), 1)
        if counts["history_sent"] > 0
        else 0.0
    )
    return counts


# =============================================================================
# Self-Test / Verification
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phase 1.4. Runs in an isolated temporary
    directory so the real recruiters.csv / email_sent_history.csv are never
    modified. Returns True if all checks pass.
    """
    import tempfile

    global RECRUITERS_CSV, HISTORY_CSV
    original_recruiters, original_history = RECRUITERS_CSV, HISTORY_CSV

    print("=== Phase 1.4 Verification ===")

    with tempfile.TemporaryDirectory() as tmp:
        RECRUITERS_CSV = os.path.join(tmp, "recruiters.csv")
        HISTORY_CSV = os.path.join(tmp, "email_sent_history.csv")
        try:
            # 1. Missing CSV creation
            print("1. Missing CSV creation...")
            auto_migrate_csvs()
            assert Path(RECRUITERS_CSV).exists(), "recruiters.csv not created"
            assert Path(HISTORY_CSV).exists(), "email_sent_history.csv not created"
            with open(RECRUITERS_CSV, "r", encoding=CSV_ENCODING) as f:
                assert f.readline().strip() == ",".join(RECRUITERS_HEADERS)
            with open(HISTORY_CSV, "r", encoding=CSV_ENCODING) as f:
                assert f.readline().strip() == ",".join(HISTORY_HEADERS)
            print("  [OK] Missing CSVs created with canonical headers")

            # 2. Auto-migration on legacy CSV (missing columns, safe defaults)
            print("2. Auto-migration on legacy CSV...")
            with open(RECRUITERS_CSV, "w", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
                f.write("recruiter_name,recruiter_email,role\n")  # missing columns
                f.write("Test,test@ex.com,Java Dev\n")
            auto_migrate_csvs()
            rows = load_recruiters()
            assert len(rows) == 1
            assert rows[0]["recruiter_email"] == "test@ex.com"
            assert rows[0]["role"] == "Java Dev"
            assert rows[0]["email_sent_status"] == "pending"
            assert rows[0]["timestamp"] == ""  # docs/04 §6 safe default
            assert rows[0]["post_url"] == ""
            print("  [OK] Legacy CSV migrated with safe defaults, data preserved")

            # 3. Duplicate/blank headers keep first occurrence without shifting
            print("3. Duplicate header migration...")
            with open(RECRUITERS_CSV, "w", encoding=CSV_ENCODING, newline=CSV_NEWLINE) as f:
                f.write("recruiter_name,recruiter_email,recruiter_email,role\n")
                f.write("Alice,alice@x.com,DUP@x.com,Java Dev\n")
            auto_migrate_csvs()
            rows = load_recruiters()
            assert rows[0]["recruiter_email"] == "alice@x.com"
            assert rows[0]["role"] == "Java Dev"
            print("  [OK] Duplicate header columns deduplicated without misalignment")

            # 4. Multiline job_description round-trip
            print("4. Multiline job_description round-trip...")
            job_desc = "Line 1\nLine 2 with, comma\nLine 3"
            append_recruiter("Test", "multi@ex.com", "Java Dev", "url", job_desc, "pending")
            rows = load_recruiters()
            found = next(r for r in rows if r["recruiter_email"] == "multi@ex.com")
            assert found["job_description"] == job_desc
            print("  [OK] Multiline description round-trips correctly")

            # 5. Formula injection neutralized on disk, original restored on read
            print("5. Formula injection neutralization...")
            append_recruiter("=cmd", "formula@ex.com", "Java Dev", "url", "=2+5", "pending")
            raw = Path(RECRUITERS_CSV).read_text(encoding=CSV_ENCODING)
            assert "'=cmd" in raw and "'=2+5" in raw
            rows = load_recruiters()
            frow = next(r for r in rows if r["recruiter_email"] == "formula@ex.com")
            assert frow["recruiter_name"] == "=cmd" and frow["job_description"] == "=2+5"
            print("  [OK] Formula-like cells neutralized on disk and round-trip safely")

            # 6. De-duplication (sent blocks, failed retries)
            print("6. De-duplication check...")
            record_send("Recruiter", "dup@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-1>")
            assert has_sent_to("dup@ex.com", "safi") is True
            assert has_sent_to("DUP@EX.COM", "safi") is True  # case-insensitive
            assert has_sent_to("dup@ex.com", "other") is False
            try:
                record_send("Recruiter", "DUP@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-2>")
                raise AssertionError("duplicate sent record was not blocked")
            except ValueError:
                pass
            # Failed send doesn't block and does not downgrade a sent row
            record_send_failed("Recruiter", "dup@ex.com", "Java Dev", "url", "safi", "Subject")
            assert has_sent_to("dup@ex.com", "safi") is True
            record_send_failed("Recruiter", "retry@ex.com", "Java Dev", "url", "safi", "Subject")
            assert has_sent_to("retry@ex.com", "safi") is False
            record_send("Recruiter", "retry@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-3>")
            assert has_sent_to("retry@ex.com", "safi") is True
            print("  [OK] De-duplication works (sent blocks, failed retries)")

            # 7. Follow-up / replied updates + junk int guard + failed guard
            print("7. Follow-up / replied updates...")
            record_send("Recruiter", "fu@ex.com", "Java Dev", "url", "safi", "Subject", "<msg-4>")
            history = load_history()
            for h in history:
                if h["message_id"] == "<msg-4>":
                    h["followup_count"] = "oops"
            _write_rows_atomic(Path(HISTORY_CSV), HISTORY_HEADERS, history)
            assert update_followup("fu@ex.com", "safi", "<msg-4>") is True
            rows = load_history()
            fu_row = next(r for r in rows if r["message_id"] == "<msg-4>")
            assert fu_row["followup_count"] == "1"
            assert fu_row["last_followup_at"] != ""
            assert mark_replied("fu@ex.com", "safi", "<msg-4>") is True
            rows = load_history()
            fu_row = next(r for r in rows if r["message_id"] == "<msg-4>")
            assert fu_row["replied"] == "1"
            failed_row = next(r for r in rows if r["recruiter_email"] == "retry@ex.com")
            # A sent row cannot be marked replied through an empty message id
            assert mark_replied("retry@ex.com", "safi", "") is False
            assert int(failed_row["replied"]) == 0
            print("  [OK] followup_count, last_followup_at, replied updates work safely")

            print()
            print("=== ALL VERIFICATION CHECKS PASSED ===")
            return True
        finally:
            RECRUITERS_CSV, HISTORY_CSV = original_recruiters, original_history


if __name__ == "__main__":
    run_verification()

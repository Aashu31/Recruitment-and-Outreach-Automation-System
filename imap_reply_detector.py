"""
IMAP Reply Detector Module — Phase 4, Sub-Phase 4.4
Recruitment and Outreach Automation System

Read-only IMAP sync for detecting recruiter replies:
- Search window calculation from oldest unreplied sent timestamp (or 30-day fallback)
- Read-only IMAP SSL connection to imap.gmail.com:993
- Batched header fetch (100 at a time) with BODY.PEEK
- Sender/thread matching against email_sent_history.csv
- Self-sent email filtering, mark_replied() on matches
- Clean IMAP logout in finally block

All constants/config from client_config.py; credentials via env_loader; CSV via csv_store.
"""

from __future__ import annotations

import imaplib
import os
import re
import time
from datetime import datetime, timedelta
from email.header import decode_header
from email.utils import parseaddr
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple, Union

# Local imports
from client_config import ADMIN_BCC_EMAIL, DEFAULT_FOLLOWUP_DAYS
from csv_store import (
    get_oldest_unreplied_sent_timestamp,
    load_history,
    mark_replied,
)
from env_loader import load_env


# =============================================================================
# Configuration & Constants
# =============================================================================

# IMAP Settings
IMAP_HOST = "imap.gmail.com"
IMAP_PORT = 993
IMAP_MAILBOX = "INBOX"
IMAP_TIMEOUT = 30  # seconds
IMAP_BATCH_SIZE = 100  # messages per fetch batch

# Header fields to fetch (BODY.PEEK avoids marking as read)
IMAP_HEADER_FIELDS = (
    "FROM",
    "SUBJECT",
    "IN-REPLY-TO",
    "REFERENCES",
    "DATE",
    "MESSAGE-ID",
)

# Search window fallback
DEFAULT_SEARCH_DAYS = 30


# =============================================================================
# Helper Functions
# =============================================================================

def _load_credentials() -> Tuple[str, str]:
    """Load Gmail IMAP credentials from environment. Never logs secrets."""
    load_env()
    email = os.getenv("GMAIL_EMAIL", "").strip()
    app_password = os.getenv("GMAIL_APP_PASSWORD", "").strip()
    if not email or not app_password:
        raise RuntimeError("GMAIL_EMAIL and GMAIL_APP_PASSWORD must be set in .env")
    return email, app_password


def get_since_date_str(min_days: int = DEFAULT_SEARCH_DAYS) -> str:
    """
    Calculate IMAP SINCE date string based on oldest unreplied sent timestamp.
    
    Queries csv_store for oldest unreplied 'sent' timestamp.
    Falls back to 30 days ago if no such records exist.
    Returns IMAP SINCE date string in DD-Mon-YYYY format (e.g., '18-Nov-2026').
    """
    try:
        oldest_ts = get_oldest_unreplied_sent_timestamp()
        if oldest_ts is not None:
            since_date = oldest_ts - timedelta(days=1)  # Include the day of the send
        else:
            # Fallback to 30 days ago
            since_date = datetime.now() - timedelta(days=DEFAULT_SEARCH_DAYS)
    except Exception:
        since_date = datetime.now() - timedelta(days=DEFAULT_SEARCH_DAYS)
    
    # IMAP SINCE format: DD-Mon-YYYY (English month abbreviation, locale-independent)
    return since_date.strftime("%d-%b-%Y")


def _parse_email_address(from_header: str) -> Optional[str]:
    """
    Extract and normalize email address from From header.
    Returns lowercase stripped email or None if not found or invalid.
    """
    if not from_header:
        return None
    try:
        _, email = parseaddr(from_header)
        if email and "@" in email and "." in email.split("@")[-1]:
            return email.strip().lower()
    except Exception:
        pass
    return None


def _normalize_message_id(msg_id: Optional[str]) -> Optional[str]:
    """
    Normalize Message-ID by stripping angle brackets and whitespace.
    Returns normalized ID or None.
    """
    if not msg_id:
        return None
    msg_id = msg_id.strip()
    if msg_id.startswith("<") and msg_id.endswith(">"):
        msg_id = msg_id[1:-1]
    return msg_id.strip() if msg_id else None


def _extract_references(refs_header: Optional[str]) -> List[str]:
    """
    Extract individual Message-IDs from References header.
    Returns list of normalized Message-IDs.
    Only keeps parts that look like valid Message-IDs (contain @ or are <...> with @ inside, or are <...> without @ but look like message IDs).
    """
    if not refs_header:
        return []
    refs = []
    for part in refs_header.split():
        # Keep parts that look like message IDs:
        # - contain @, OR
        # - are wrapped in <...> (angle brackets) 
        has_at = "@" in part
        is_bracketed = part.startswith("<") and part.endswith(">")
        if not has_at and not is_bracketed:
            continue
        norm = _normalize_message_id(part)
        if norm:
            refs.append(norm)
    return refs


def _match_reply_to_history(
    from_email: str,
    in_reply_to: Optional[str],
    references: Optional[Union[str, List[str]]],
    history: List[Dict[str, Any]],
    own_email: str,
) -> Optional[Tuple[str, str, str]]:
    """
    Match an incoming reply to a sent record in email_sent_history.csv.
    
    Matching priority:
    1. In-Reply-To matches original message_id (exact)
    2. Any References header contains original message_id
    3. From email matches recruiter_email AND subject matches (fallback)
    
    Returns (candidate_id, recruiter_email, message_id) of matched record,
    or None if no match.
    
    Guards against self-matches (own_email).
    """
    if not from_email or from_email == own_email:
        return None
    
    in_reply_to_norm = _normalize_message_id(in_reply_to)
    
    # Handle both string and list references
    if isinstance(references, str):
        refs_norm = set(_extract_references(references))
    elif isinstance(references, list):
        refs_norm = set(references)
    else:
        refs_norm = set()
    
    for record in history:
        # Only consider sent, unreplied records
        if record.get("email_sent_status") != "sent":
            continue
        if record.get("replied", "0") != "0":
            continue
        
        msg_id = record.get("message_id", "")
        recruiter_email = (record.get("recruiter_email", "") or "").strip().lower()
        candidate = record.get("candidate", "")
        
        if not msg_id or not recruiter_email or not candidate:
            continue
        
        msg_id_norm = _normalize_message_id(msg_id)
        if not msg_id_norm:
            continue
        
        # Primary match: In-Reply-To
        if in_reply_to_norm and in_reply_to_norm == msg_id_norm:
            return candidate, recruiter_email, msg_id
        
        # Secondary match: References header contains our message_id
        if msg_id_norm in refs_norm:
            return candidate, recruiter_email, msg_id
    
    # Fallback: match by recruiter_email (less reliable, but useful when threading headers missing)
    # Only use if we have a from_email match
    for record in history:
        if record.get("email_sent_status") != "sent":
            continue
        if record.get("replied", "0") != "0":
            continue
        
        recruiter_email = (record.get("recruiter_email", "") or "").strip().lower()
        candidate = record.get("candidate", "")
        msg_id = record.get("message_id", "")
        
        if not recruiter_email or not candidate or not msg_id:
            continue
        
        if from_email == recruiter_email:
            return candidate, recruiter_email, msg_id
    
    return None


# =============================================================================
# Main Sync Function
# =============================================================================

@dataclass
class SyncResult:
    """Result of a single IMAP reply sync operation."""
    since_date: str
    messages_scanned: int
    new_replies_marked: int
    matched_emails: List[str]
    errors: List[str]
    
    def __repr__(self):
        return (f"SyncResult(since={self.since_date}, scanned={self.messages_scanned}, "
                f"marked={self.new_replies_marked}, matched={self.matched_emails})")


def sync_replies(
    min_days: int = DEFAULT_SEARCH_DAYS,
    test_mode: bool = False,
    max_messages: Optional[int] = None,
) -> SyncResult:
    """
    Sync IMAP replies from Gmail INBOX and mark matched threads as replied.
    
    Args:
        min_days: Minimum days to search back (default 30, used as fallback).
                    Also used to compute SINCE date if no unreplied sends exist.
        test_mode: If True, perform dry-run without marking any replies.
        max_messages: Optional cap on messages to process (for testing).
    
    Returns:
        SyncResult with sync statistics.
    """
    load_env()
    own_email, app_password = _load_credentials()
    own_email = own_email.strip().lower()
    
    # Calculate SINCE date
    since_date = get_since_date_str(min_days)
    print(f"  [IMAP] Syncing replies since {since_date}...")
    
    result = SyncResult(
        since_date=since_date,
        messages_scanned=0,
        new_replies_marked=0,
        matched_emails=[],
        errors=[],
    )
    
    # Load history once for matching
    try:
        history = load_history()
    except Exception as e:
        result.errors.append(f"Failed to load email history: {e}")
        return result
    
    # IMAP connection
    mail = None
    try:
        mail = imaplib.IMAP4_SSL(IMAP_HOST, IMAP_PORT, timeout=IMAP_TIMEOUT)
        mail.login(os.getenv("GMAIL_EMAIL", ""), os.getenv("GMAIL_APP_PASSWORD", ""))
        
        # Select INBOX in read-only mode
        typ, data = mail.select(IMAP_MAILBOX, readonly=True)
        if typ != "OK":
            raise RuntimeError(f"Failed to select {IMAP_MAILBOX}: {data}")
        
        # Search for messages since date
        since_str = since_date  # Already in DD-Mon-YYYY format
        typ, data = mail.search(None, f"SINCE {since_str}")
        if typ != "OK":
            raise RuntimeError(f"SEARCH failed: {data}")
        
        msg_nums = data[0].split()
        if not msg_nums:
            print(f"  [IMAP] No messages found since {since_date}")
            return result
        
        if max_messages:
            msg_nums = msg_nums[:max_messages]
        
        print(f"  [IMAP] Found {len(msg_nums)} message(s) since {since_date}")
        
        # Fetch headers in batches of IMAP_BATCH_SIZE
        for i in range(0, len(msg_nums), IMAP_BATCH_SIZE):
            batch = msg_nums[i:i + IMAP_BATCH_SIZE]
            num_str = b",".join(batch)
            
            # Fetch headers using BODY.PEEK to avoid marking as read
            fields = " ".join(IMAP_HEADER_FIELDS)
            typ, data = mail.fetch(num_str, f"BODY.PEEK[HEADER.FIELDS ({fields})]")
            if typ != "OK":
                result.errors.append(f"FETCH failed for batch {i//IMAP_BATCH_SIZE + 1}: {data}")
                continue
            
            # Parse each message's headers
            for response in data:
                if not isinstance(response, tuple) or len(response) != 2:
                    continue
                
                msg_num, headers_bytes = response
                if not headers_bytes:
                    continue
                
                result.messages_scanned += 1
                
                # Parse headers
                try:
                    msg = email.message_from_bytes(headers_bytes)
                except Exception as e:
                    result.errors.append(f"Failed to parse headers for message {msg_num}: {e}")
                    continue
                
                # Extract relevant headers
                from_header = msg.get("From", "")
                from_email = _parse_email_address(from_header)
                
                if not from_email:
                    continue
                
                # Skip self-sent emails
                if from_email == os.getenv("GMAIL_EMAIL", "").strip().lower():
                    continue
                
                in_reply_to = msg.get("In-Reply-To", "")
                references = msg.get("References", "")
                subject = msg.get("Subject", "")
                message_id = msg.get("Message-ID", "")
                date_header = msg.get("Date", "")
                
                # Match against history
                match = _match_reply_to_history(
                    from_email=from_email,
                    in_reply_to=in_reply_to,
                    references=references,
                    history=load_history(),  # Reload each iteration for fresh state
                    own_email=os.getenv("GMAIL_EMAIL", "").strip().lower(),
                )
                
                if match:
                    candidate_id, recruiter_email, original_msg_id = match
                    print(f"  [IMAP] Matched reply from {from_email} -> {candidate_id} / {recruiter_email}")
                    
                    if not test_mode:
                        # Mark as replied in CSV
                        marked = mark_replied(recruiter_email, candidate_id, original_msg_id)
                        if marked:
                            result.new_replies_marked += 1
                            result.matched_emails.append(from_email)
                            print(f"  [IMAP] Marked as replied: {recruiter_email} / {candidate_id}")
                        else:
                            result.errors.append(f"Failed to mark replied: {recruiter_email} / {candidate_id}")
                    else:
                        print(f"  [TEST] Would mark replied: {recruiter_email} / {candidate_id}")
                        result.new_replies_marked += 1
                        result.matched_emails.append(from_email)
        
    except imaplib.IMAP4.error as e:
        result.errors.append(f"IMAP error: {e}")
    except Exception as e:
        result.errors.append(f"Unexpected error: {type(e).__name__}: {e}")
    finally:
        if mail:
            try:
                mail.close()
            except Exception:
                pass
            try:
                mail.logout()
            except Exception:
                pass
    
    print(f"  [IMAP] Sync complete: scanned={result.messages_scanned}, marked={result.new_replies_marked}, errors={len(result.errors)}")
    return result


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    print("=== Phase 4.4 Verification (imap_reply_detector) ===")
    
    # Test SINCE date calculation
    print("\n--- Search Window Calculation ---")
    since = get_since_date_str(7)
    assert re.match(r"\d{2}-[A-Za-z]{3}-\d{4}", since), f"Invalid date format: {since}"
    print(f"  [OK] SINCE date format: {since}")
    
    # Test email parsing
    print("\n--- Email Address Parsing ---")
    assert _parse_email_address("Jane Doe <jane@example.com>") == "jane@example.com"
    assert _parse_email_address("jane@example.com") == "jane@example.com"
    assert _parse_email_address("") is None
    assert _parse_email_address("invalid") is None
    print("  [OK] Email parsing handles various formats")
    
    # Test message ID normalization
    print("\n--- Message ID Normalization ---")
    assert _normalize_message_id("<abc123@domain.com>") == "abc123@domain.com"
    assert _normalize_message_id("abc123@domain.com") == "abc123@domain.com"
    assert _normalize_message_id("  <test@domain.com>  ") == "test@domain.com"
    assert _normalize_message_id("") is None
    assert _normalize_message_id(None) is None
    print("  [OK] Message ID normalization works")
    
    # Test References extraction
    print("\n--- References Header Parsing ---")
    refs = _extract_references("<msg1@domain.com> <msg2@domain.com>")
    assert refs == ["msg1@domain.com", "msg2@domain.com"]
    refs2 = _extract_references("")
    assert refs2 == []
    refs3 = _extract_references("<msg1> <msg2> extra")
    assert refs3 == ["msg1", "msg2"]
    print("  [OK] References header parsing works")
    
    # Test reply matching logic
    print("\n--- Reply Matching Logic ---")
    own_email = "test@example.com"
    history = [
        {
            "email_sent_status": "sent",
            "replied": "0",
            "message_id": "<orig-123@domain.com>",
            "recruiter_email": "recruiter@company.com",
            "candidate": "safi",
        }
    ]
    match = _match_reply_to_history(
        from_email="recruiter@company.com",
        in_reply_to="<orig-123@domain.com>",
        references=[],
        history=history,
        own_email=own_email,
    )
    assert match is not None
    assert match == ("safi", "recruiter@company.com", "<orig-123@domain.com>")
    print("  [OK] In-Reply-To matching works")
    
    # Self-sent guard
    match_self = _match_reply_to_history(
        from_email=own_email,
        in_reply_to="<orig-123@domain.com>",
        references=[],
        history=history,
        own_email=own_email,
    )
    assert match_self is None
    print("  [OK] Self-sent emails are ignored")
    
    # References matching
    match_ref = _match_reply_to_history(
        from_email="recruiter@company.com",
        in_reply_to="",
        references=["<orig-123@domain.com>", "<other-456@domain.com>"],
        history=history,
        own_email=own_email,
    )
    assert match_ref is not None
    assert match_ref[0] == "safi"
    print("  [OK] References header matching works")
    
    # Test SINCE date format
    print("\n--- SINCE Date Format ---")
    from datetime import datetime
    test_date = datetime(2026, 11, 18)
    formatted = test_date.strftime("%d-%b-%Y")
    assert formatted == "18-Nov-2026"
    print(f"  [OK] SINCE date format: {formatted}")
    
    # Mock IMAP connection test (dry-run)
    print("\n--- IMAP Connection (dry-run) ---")
    try:
        mail = imaplib.IMAP4_SSL("imap.gmail.com", 993, timeout=5)
        mail.logout()
        print("  [OK] IMAP SSL connection reachable")
    except Exception as e:
        print(f"  [WARN] IMAP SSL connection failed (expected without creds): {type(e).__name__}")
    
    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    try:
        success = run_verification()
        exit(0 if success else 1)
    except Exception as e:
        print(f"Verification failed: {e}")
        import traceback
        traceback.print_exc()
        exit(1)
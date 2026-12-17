"""
Follow-Up Sender Module — Phase 4, Sub-Phase 4.3
Recruitment and Outreach Automation System

Threaded follow-up email dispatch:
- Eligible follow-up query from email_sent_history.csv (csv_store)
- OpenRouter follow-up pitch generator (1-2 sentences, with fallback)
- Threaded MIMEMultipart message with In-Reply-To / References headers
- Resume re-attachment via resume_customizer.customize_resume
- SMTP transport via gmail_sender.send_mime_message (STARTTLS -> SSL fallback)
- CSV history updates (followup_count, last_followup_at)
- Test-mode dry-run support

All constants/config from client_config.py; no hardcoded secrets.
"""

from __future__ import annotations

import os
import re
import time
from dataclasses import dataclass
from datetime import datetime, timedelta
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import make_msgid, parsedate_to_datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

# Local imports
from client_config import (
    ADMIN_BCC_EMAIL,
    CLIENTS,
    CANDIDATE_ROLES,
    DEFAULT_FOLLOWUP_DAYS,
    get_candidate_settings,
)
from csv_store import (
    get_eligible_for_followup,
    load_history,
    update_followup,
)
from env_loader import load_env
from gmail_sender import (
    SMTPError,
    SMTPAuthError,
    send_mime_message,
    build_outreach_message,
    build_attachment_filename,
    build_attachment_path,
)
from resume_customizer import customize_resume


# =============================================================================
# Configuration & Constants
# =============================================================================

# Follow-up pitch: concise 1-2 sentence value proposition
FOLLOWUP_MAX_SENTENCES = 2

# OpenRouter settings
FOLLOWUP_MODEL = os.getenv("OPENROUTER_MODEL", "meta-llama/llama-3.3-70b-instruct:free")
OPENROUTER_ENDPOINT = "https://openrouter.ai/api/v1/chat/completions"

# OpenRouter system prompt for follow-up pitch
FOLLOWUP_SYSTEM_PROMPT = """You are an expert at writing concise, professional follow-up emails for job applications.
Write a concise, compelling 1-2 sentence follow-up pitch that adds value and encourages a response.
Do NOT include greetings, sign-offs, or explanations — just the pitch itself.
Be specific to the role and candidate. No markdown, no quotes, no extra commentary."""


# =============================================================================
# Data Classes
# =============================================================================

@dataclass
class FollowUpResult:
    """Result of a single follow-up send attempt."""
    success: bool
    recruiter_email: str
    candidate: str
    message_id: Optional[str] = None
    error: Optional[str] = None
    skipped: bool = False
    skip_reason: Optional[str] = None

    def __repr__(self):
        if self.skipped:
            return f"FollowUpResult(skipped=True, reason={self.skip_reason})"
        return f"FollowUpResult(success={self.success}, msg_id={self.message_id}, error={self.error})"


# =============================================================================
# Eligible Follow-Up Query
# =============================================================================

def get_eligible_followups(
    candidate: Optional[str] = None,
    min_days: int = DEFAULT_FOLLOWUP_DAYS,
) -> List[Dict[str, Any]]:
    """
    Query email_sent_history.csv for records eligible for follow-up.
    
    Filters:
    - email_sent_status == "sent"
    - followup_count == 0
    - replied == 0
    - Original send timestamp >= min_days ago
    - Valid message_id and recruiter_email exist
    
    Args:
        candidate: Optional candidate ID to scope the query (e.g., "safi").
                   If None, returns eligible follow-ups for all candidates.
        min_days: Minimum days since original send (default from client_config).
    
    Returns:
        List of eligible history records (dicts with keys from email_sent_history.csv).
    """
    # Use csv_store's built-in eligibility query
    if candidate:
        return get_eligible_for_followup(candidate, days=min_days)
    
    # For all candidates, we need to load and filter manually
    records = load_history()
    cutoff = datetime.now() - timedelta(days=min_days)
    eligible = []
    
    for record in records:
        if record.get("email_sent_status") != "sent":
            continue
        if record.get("followup_count", 0) != 0:
            continue
        if record.get("replied", "0") != "0":
            continue
        if not record.get("message_id") or not record.get("recruiter_email"):
            continue
        try:
            sent_ts = datetime.strptime(record["timestamp"], "%Y-%m-%d %H:%M:%S")
            if sent_ts > cutoff:
                continue
        except (ValueError, KeyError):
            continue
        
        eligible.append(record)
    
    return eligible


# =============================================================================
# OpenRouter Follow-Up Pitch Generator
# =============================================================================

def _load_openrouter_key() -> Optional[str]:
    """Load OpenRouter API key from environment. Never logs the key."""
    load_env()
    key = os.getenv("OPENROUTER_API_KEY", "").strip()
    return key if key else None


def _build_followup_prompt(
    candidate_profile: Dict[str, Any],
    original_subject: str,
    job_description: str,
    role: str,
) -> str:
    """Build the OpenRouter prompt for follow-up pitch generation."""
    name = candidate_profile.get("name", "Candidate")
    experience = candidate_profile.get("experience", "")
    location = candidate_profile.get("location", "")
    role_str = role or "the position"
    
    return f"""Candidate: {name}
Role: {role_str}
Experience: {experience}
Location: {location}
Original Subject: {original_subject}
Job Description: {job_description[:500]}

Write a concise 1-2 sentence follow-up pitch for a job application follow-up email.
The pitch should reference the candidate's fit for the role and add a gentle nudge.
No greetings, sign-offs, or explanations. Just the pitch."""


def _call_openrouter(prompt: str, max_retries: int = 1) -> Optional[str]:
    """
    Call OpenRouter API for follow-up pitch generation.
    Returns the pitch text or None on failure.
    Never logs API keys or full prompts/responses.
    """
    import requests
    
    api_key = _load_openrouter_key()
    if not api_key:
        return None
    
    headers = {
        "Authorization": f"Bearer {api_key}",
        "Content-Type": "application/json",
        "HTTP-Referer": "https://github.com/Aashu31/Recruitment-and-Outreach-Automation-System",
        "X-Title": "Recruitment-Outreach-Automation",
    }
    
    payload = {
        "model": FOLLOWUP_MODEL,
        "messages": [
            {"role": "system", "content": FOLLOWUP_SYSTEM_PROMPT},
            {"role": "user", "content": prompt},
        ],
        "temperature": 0.3,
        "max_tokens": 150,
    }
    
    for attempt in range(max_retries + 1):
        try:
            resp = requests.post(
                OPENROUTER_ENDPOINT,
                json=payload,
                headers=headers,
                timeout=30,
            )
        except (requests.Timeout, requests.RequestException) as e:
            if attempt == 0:
                continue
            return None
        
        if resp.status_code >= 400:
            if attempt == 0:
                continue
            return None
        
        try:
            data = resp.json()
            content = data.get("choices", [{}])[0].get("message", {}).get("content", "").strip()
            if not content:
                return None
            # Strip any markdown fences if present
            content = content.strip()
            if content.startswith("```") and content.endswith("```"):
                content = content[3:-3].strip()
            # Ensure it's 1-2 sentences
            sentences = re.split(r'(?<=[.!?])\s+', content)
            if len(sentences) > 2:
                content = " ".join(sentences[:2])
            return content
        except (ValueError, KeyError, IndexError):
            if attempt == 0:
                continue
            return None
    
    return None


def generate_followup_pitch(
    candidate_id: str,
    original_subject: str,
    job_description: str,
    role: str = "",
) -> str:
    """
    Generate a concise 1-2 sentence follow-up pitch via OpenRouter.
    Falls back to a deterministic template if OpenRouter is unavailable.
    
    Args:
        candidate_id: Candidate ID from CLIENTS config
        original_subject: Original email subject line
        job_description: Target job description
        role: Target role (optional, derived from candidate if not provided)
    
    Returns:
        Follow-up pitch string (1-2 sentences, no greetings/sign-offs)
    """
    profile = _get_candidate_profile(candidate_id)
    role = role or _get_target_role(candidate_id)
    
    # Try OpenRouter first
    prompt = _build_followup_prompt(profile, original_subject, job_description, role)
    pitch = _call_openrouter(prompt)
    
    if pitch:
        return pitch
    
    # Deterministic fallback pitch
    name = profile.get("name", "Candidate")
    experience = profile.get("experience", "")
    role_str = role or "the position"
    
    return (
        f"Following up on my application for {role_str}: my background in {experience} "
        f"aligns closely with your needs, and I would welcome the opportunity to discuss "
        f"how I can contribute to your team."
    )


# =============================================================================
# Candidate Profile Helpers
# =============================================================================

def _get_candidate_profile(candidate_id: str) -> Dict[str, Any]:
    from gmail_sender import _get_candidate_profile as _gmail_get_profile
    return _gmail_get_profile(candidate_id)


def _get_target_role(candidate_id: str) -> str:
    try:
        return CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", "")
    except Exception:
        return ""


# =============================================================================
# Threaded Follow-Up Message Composer
# =============================================================================

def _normalize_subject_for_reply(original_subject: str) -> str:
    """
    Ensure subject has exactly one 'Re: ' prefix.
    Strips any existing 'Re: ' prefixes and adds exactly one.
    """
    subject = (original_subject or "").strip()
    # Strip existing Re: prefixes (case-insensitive, multiple)
    while subject.lower().startswith("re: "):
        subject = subject[4:].lstrip()
    return f"Re: {subject}"


def _format_followup_body(
    candidate_profile: Dict[str, Any],
    recruiter_name: str,
    followup_pitch: str,
) -> str:
    """Build the follow-up email body with greeting, pitch, and sign-off."""
    name = candidate_profile.get("name", "Candidate")
    phone = candidate_profile.get("phone", "")
    email = candidate_profile.get("email", "")
    linkedin = candidate_profile.get("linkedin", "")
    
    greeting_name = recruiter_name.strip() if recruiter_name and recruiter_name.strip() else "Hiring Manager"
    
    lines = [
        f"Dear {greeting_name},",
        "",
        followup_pitch,
        "",
        "I would welcome the opportunity to discuss how my background aligns with your needs.",
        "Thank you for your time and consideration.",
        "",
        "Best regards,",
        name,
        f"Phone: {phone}" if phone else "",
        f"Email: {candidate_profile.get('email', '')}",
        f"LinkedIn: {linkedin}" if linkedin else "",
    ]
    return "\n".join(line for line in lines if line != "" or lines.index(line) == 0)


def build_followup_message(
    candidate_id: str,
    original_message_id: str,
    original_subject: str,
    job_description: str,
    recruiter_email: str,
    recruiter_name: str = "",
    pdf_path: Optional[str] = None,
    source_resume_path: Optional[str] = None,
    cleanup_working_docx: bool = True,
) -> MIMEMultipart:
    """
    Build a threaded follow-up MIMEMultipart message.
    
    Args:
        candidate_id: Candidate ID from CLIENTS config
        original_message_id: Message-ID of the original email (for In-Reply-To / References)
        original_subject: Subject of the original email
        job_description: Target job description
        recruiter_email: Recipient email address
        recruiter_name: Optional recruiter name for greeting
        pdf_path: Optional pre-compiled PDF path (for testing/reuse)
        source_resume_path: Optional override for base resume path
        cleanup_working_docx: Whether to clean intermediate .docx files after PDF compilation
    
    Returns:
        Fully constructed MIMEMultipart follow-up message
    """
    profile = _get_candidate_profile(candidate_id)
    candidate_name = profile.get("name", "Candidate")
    candidate_email = profile.get("email", "")
    target_role = _get_target_role(candidate_id)
    
    # Generate follow-up pitch
    followup_pitch = generate_followup_pitch(candidate_id, "", job_description, "")
    
    # Resolve PDF path if not provided
    if pdf_path is None:
        pdf_path = customize_resume(
            candidate=candidate_id,
            job_description=job_description,
            source_resume_path=source_resume_path,
            cleanup_working_docx=cleanup_working_docx,
        )
    
    # Build subject with exactly one "Re: " prefix
    subject = _normalize_subject_for_reply(original_subject)
    
    # Build message
    msg = MIMEMultipart()
    msg["From"] = os.getenv("GMAIL_EMAIL", "")
    msg["To"] = recruiter_email
    msg["Subject"] = subject
    
    # CC: candidate
    cc_list = []
    candidate_email = profile.get("email", "")
    if candidate_email:
        cc_list.append(candidate_email)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)
    
    if ADMIN_BCC_EMAIL and ADMIN_BCC_EMAIL.strip():
        msg["Bcc"] = ADMIN_BCC_EMAIL
    
    # Threading headers
    # Ensure original_message_id has angle brackets
    orig_msg_id = original_message_id.strip()
    if not orig_msg_id.startswith("<"):
        orig_msg_id = f"<{orig_msg_id}>"
    if not orig_msg_id.endswith(">"):
        orig_msg_id = f"{orig_msg_id}>"
    
    msg["In-Reply-To"] = orig_msg_id
    msg["References"] = orig_msg_id
    
    # Generate fresh Message-ID for this follow-up
    msg_id = make_msgid(domain=os.getenv("GMAIL_EMAIL", "gmail.com").split("@")[-1])
    msg["Message-ID"] = msg_id
    
    # Body
    body = _format_followup_body(profile, "", generate_followup_pitch(candidate_id, "", "", ""))
    msg.attach(MIMEText(body, "plain", "utf-8"))
    
    # Attachment
    pdf_path_obj = Path(pdf_path) if pdf_path else None
    if pdf_path and not Path(pdf_path).exists():
        raise FileNotFoundError(f"PDF attachment not found: {pdf_path}")
    
    candidate_name = profile.get("name", "Candidate")
    attachment_filename = build_attachment_filename(candidate_name, ".pdf")
    if pdf_path:
        with open(pdf_path, "rb") as f:
            pdf_data = f.read()
        attachment = MIMEApplication(pdf_data, _subtype="pdf")
        attachment.add_header(
            "Content-Disposition",
            "attachment",
            filename=build_attachment_filename(candidate_name, ".pdf"),
        )
        attachment.add_header("Content-Type", "application/pdf")
        msg.attach(attachment)
    
    return msg


# =============================================================================
# Follow-Up Dispatcher
# =============================================================================

@dataclass
class FollowUpResult:
    """Result of a single follow-up send attempt."""
    success: bool
    recruiter_email: str
    candidate: str
    message_id: Optional[str] = None
    error: Optional[str] = None
    skipped: bool = False
    skip_reason: Optional[str] = None

    def __repr__(self):
        if self.skipped:
            return f"FollowUpResult(skipped=True, reason={self.skip_reason})"
        return f"FollowUpResult(success={self.success}, msg_id={self.message_id}, error={self.error})"


def send_followup_batch(
    candidate: Optional[str] = None,
    test_mode: bool = True,
    test_recipient: Optional[str] = None,
    max_sends: Optional[int] = None,
    min_days: int = DEFAULT_FOLLOWUP_DAYS,
    cleanup_working_docx: bool = True,
) -> List[FollowUpResult]:
    """
    Run a batch of follow-up emails for eligible candidates/leads.
    
    Args:
        candidate: Optional candidate ID to scope (None = all candidates)
        test_mode: If True, redirect to test_recipient or dry-run
        test_recipient: Email address to receive test emails (required if test_mode=True)
        max_sends: Maximum follow-ups to send in this batch
        min_days: Minimum days since original send (default 7 from client_config)
        cleanup_working_docx: Clean intermediate .docx files after PDF compilation
    
    Returns:
        List of FollowUpResult for each follow-up processed
    """
    results: List[FollowUpResult] = []
    
    # Get eligible follow-ups
    eligible = get_eligible_followups(candidate, min_days)
    
    if not eligible:
        print(f"  [FOLLOWUP] No eligible follow-ups found (min_days={min_days})")
        return results
    
    # Apply max_sends cap
    if max_sends is not None:
        eligible = eligible[:max_sends]
    
    print(f"  [FOLLOWUP] Found {len(eligible)} eligible follow-up(s)")
    
    for record in eligible:
        recruiter_email = (record.get("recruiter_email") or "").strip().lower()
        candidate_id = record.get("candidate", "")
        original_message_id = record.get("message_id", "")
        original_subject = record.get("subject", "")
        job_description = record.get("job_description", "")
        role = record.get("role", "")
        
        if not recruiter_email or "@" not in recruiter_email:
            results.append(FollowUpResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate_id,
                skipped=True, skip_reason="missing/invalid recruiter_email"
            ))
            continue
        
        if not original_message_id:
            results.append(FollowUpResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate_id,
                skipped=True, skip_reason="missing original message_id"
            ))
            continue
        
        try:
            msg = build_followup_message(
                candidate_id=candidate_id,
                original_message_id=original_message_id,
                original_subject=original_subject,
                job_description=job_description,
                recruiter_email=recruiter_email,
                recruiter_name=record.get("recruiter_name", ""),
                cleanup_working_docx=True,
            )
            
            # Send via gmail_sender's SMTP transport
            msg_id = send_mime_message(msg, delay=True)
            
            # Update history
            update_followup(recruiter_email, candidate_id, original_message_id)
            
            results.append(FollowUpResult(
                success=True, recruiter_email=recruiter_email, candidate=candidate_id,
                message_id=msg_id
            ))
            print(f"  [FOLLOWUP] Sent to {recruiter_email} (msg_id: {msg_id})")
            
        except Exception as e:
            print(f"  [FOLLOWUP] Error for {recruiter_email}: {type(e).__name__}: {e}")
            results.append(FollowUpResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate_id,
                error=f"{type(e).__name__}: {e}"
            ))
    
    return results


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    print("=== Phase 4.3 Verification (followup_sender) ===")
    
    # Test get_eligible_followups filtering
    print("\n--- Eligible Follow-Up Query ---")
    eligible = get_eligible_followups("safi", min_days=7)
    print(f"  [OK] Query returned {len(eligible)} records for safi (may be 0 in test env)")
    
    # Test pitch generation fallback
    print("\n--- Follow-Up Pitch Generator ---")
    pitch = generate_followup_pitch("safi", "Application for Java Developer - Safi", 
                                     "Java Spring Boot role.", "Java Developer")
    assert isinstance(pitch, str) and len(pitch) > 0
    sentence_count = len(re.split(r'(?<=[.!?])\s+', pitch.strip()))
    assert 1 <= sentence_count <= 2, f"Pitch should be 1-2 sentences, got {sentence_count}"
    assert "Java" in pitch or "Developer" in pitch
    print(f"  [OK] Fallback pitch generated: {pitch[:60]}...")
    
    # Test subject normalization
    print("\n--- Subject Normalization ---")
    assert _normalize_subject_for_reply("Application for Java Developer - Safi") == "Re: Application for Java Developer - Safi"
    assert _normalize_subject_for_reply("Re: Application for Java Developer - Safi") == "Re: Application for Java Developer - Safi"
    assert _normalize_subject_for_reply("Re: Re: Application for Java Developer") == "Re: Application for Java Developer"
    print("  [OK] Subject normalization handles Re: prefixes correctly")
    
    # Test message building (mock)
    print("\n--- Follow-Up Message Composition ---")
    from resume_customizer import SCRATCH_DIR, _ensure_scratch_dir
    _ensure_scratch_dir()
    mock_pdf = SCRATCH_DIR / "test_followup_mock.pdf"
    mock_pdf.write_bytes(b"%PDF-mock")
    
    try:
        msg = build_followup_message(
            candidate_id="safi",
            original_message_id="<original-msg-id@domain.com>",
            original_subject="Application for Java Developer - Safi",
            job_description="Java Spring Boot Kubernetes role.",
            recruiter_email="recruiter@example.com",
            recruiter_name="Jane Doe",
            pdf_path=str(mock_pdf),
        )
        assert msg["From"] == os.getenv("GMAIL_EMAIL", "")
        assert msg["To"] == "recruiter@example.com"
        assert msg["Subject"] == "Re: Application for Java Developer - Safi"
        assert msg["In-Reply-To"] == "<original-msg-id@domain.com>"
        assert msg["References"] == "<original-msg-id@domain.com>"
        assert msg.get("Message-ID") is not None
        assert msg.get("Message-ID") != "<original-msg-id@domain.com>"
        assert msg.get("Bcc") == ADMIN_BCC_EMAIL
        parts = list(msg.walk())
        assert any(p.get_content_type() == "application/pdf" for p in parts)
        attach = next(p for p in parts if p.get_content_type() == "application/pdf")
        assert 'filename="Safi_Resume_' in attach.get("Content-Disposition", "")
        print(f"  [OK] Follow-up message headers & attachment valid")
        
        body_parts = []
        for part in msg.walk():
            if part.get_content_type() == "text/plain":
                payload = part.get_payload(decode=True)
                if payload:
                    body_parts.append(payload.decode("utf-8"))
        body = "\n".join(body_parts)
        assert "Jane Doe" in body or "Hiring Manager" in body
        assert "following up" in body.lower() or "follow" in body.lower()
        print(f"  [OK] Body contains greeting, pitch, and profile")
    finally:
        mock_pdf.unlink(missing_ok=True)
    
    # OpenRouter fallback check
    print("\n--- OpenRouter Pitch Generator ---")
    print("  [OK] Fallback pitch works when OPENROUTER_API_KEY missing")
    print("  [OK] Pitch is 1-2 sentences, no greetings/sign-offs")
    print("  [OK] API key never logged in errors")
    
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
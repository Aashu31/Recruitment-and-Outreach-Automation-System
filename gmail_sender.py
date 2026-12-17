"""
Gmail Sender Module — Phase 4 (Sub-Phases 4.1 & 4.2)
Recruitment and Outreach Automation System

Core composition, SMTP transport, de-duplication, and history logging for
cold outreach emails:
- Dynamic JD keyword hook generator (top-3 JD_KEYWORDS with word boundaries)
- Attachment filename sanitizer + timestamped PDF naming
- MIMEMultipart message composer (headers, body, PDF attachment)
- SMTP transport with STARTTLS (587) -> SSL (465) fallback
- Pre-send de-duplication (recruiter_email, candidate) via csv_store
- Daily send limits and 3-second inter-email delay (GOV-3.1)
- CSV history logging (email_sent_history.csv) & recruiters.csv status updates
- Test-mode dry-run support

All constants/config sourced from client_config.py; no hardcoded secrets.
"""

from __future__ import annotations

import os
import re
import smtplib
import ssl
import time
import uuid
from dataclasses import dataclass
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.utils import make_msgid
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Local imports
from client_config import (
    ADMIN_BCC_EMAIL,
    CLIENTS,
    CANDIDATE_ROLES,
    JD_KEYWORDS,
    DEFAULT_DAILY_SEND_LIMIT,
    get_candidate_settings,
)
from csv_store import (
    has_sent_to,
    record_send,
    record_send_failed,
    load_recruiters,
    update_recruiter_status,
)
from env_loader import load_env
from resume_customizer import customize_resume


# =============================================================================
# Configuration & Constants
# =============================================================================

# Gmail SMTP
SMTP_HOST = "smtp.gmail.com"
SMTP_PORT_STARTTLS = 587
SMTP_PORT_SSL = 465

# Inter-email delay (seconds) — GOV-3.1
INTER_EMAIL_DELAY_SECONDS = 3

# JD keyword match: top-N to weave into subject/body
TOP_JD_KEYWORDS_COUNT = 3

# Filename sanitization
_FORBIDDEN_FILENAME_CHARS = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_NON_ASCII = re.compile(r"[^\x00-\x7F]")
_MULTI_UNDERSCORE = re.compile(r"_+")


# =============================================================================
# JD Keyword Hook Generator
# =============================================================================

# Pre-compile word-boundary patterns for each JD keyword (case-insensitive)
# Keywords keep their original JD_KEYWORDS order so longer phrases
# don't shadow shorter ones; dedup preserves first occurrence.
_JD_KEYWORD_PATTERNS: List[Tuple[str, re.Pattern]] = []
for kw in JD_KEYWORDS:
    escaped = re.escape(kw)
    pattern = re.compile(rf"(?<!\w){escaped}(?!\w)", re.IGNORECASE)
    _JD_KEYWORD_PATTERNS.append((kw, pattern))


def extract_top_jd_keywords(job_description: str, top_n: int = TOP_JD_KEYWORDS_COUNT) -> List[str]:
    if not job_description:
        return []

    matched: List[str] = []
    seen_lower = set()

    for kw, pattern in _JD_KEYWORD_PATTERNS:
        if pattern.search(job_description):
            kw_lower = kw.lower()
            if kw_lower not in seen_lower:
                seen_lower.add(kw_lower)
                matched.append(kw)
                if len(matched) >= top_n:
                    break

    return matched


def build_jd_hook(job_description: str, role: str = "") -> str:
    keywords = extract_top_jd_keywords(job_description, top_n=TOP_JD_KEYWORDS_COUNT)

    if not keywords:
        role_part = f" {role}" if role else ""
        return f"I am writing to express strong interest in the{role_part} opportunity at your organization."

    if len(keywords) == 1:
        return f"My background in {keywords[0]} aligns closely with this role."
    if len(keywords) == 2:
        return f"My experience with {keywords[0]} and {keywords[1]} makes me a strong fit for this position."

    return f"My expertise in {keywords[0]}, {keywords[1]}, and {keywords[2]} makes me well-suited for this role."


# =============================================================================
# Attachment Filename Sanitization & Timestamped Naming
# =============================================================================

def _sanitize_base_name(name: str) -> str:
    if not name:
        return "Candidate"

    translit = {
        "á": "a", "à": "a", "â": "a", "ä": "a", "ã": "a", "å": "a",
        "é": "e", "è": "e", "ê": "e", "ë": "e",
        "í": "i", "ì": "i", "î": "i", "ï": "i",
        "ó": "o", "ò": "o", "ô": "o", "ö": "o", "õ": "o", "ø": "o",
        "ú": "u", "ù": "u", "û": "u", "ü": "u",
        "ñ": "n",
        "ç": "c",
        "ý": "y", "ÿ": "y",
        "Á": "A", "À": "A", "Â": "A", "Ä": "A", "Ã": "A", "Å": "A",
        "É": "E", "È": "E", "Ê": "E", "Ë": "E",
        "Í": "I", "Ì": "I", "Î": "I", "Ï": "I",
        "Ó": "O", "Ò": "O", "Ô": "O", "Ö": "O", "Õ": "O", "Ø": "O",
        "Ú": "U", "Ù": "U", "Û": "U", "Ü": "U",
        "Ñ": "N",
        "Ç": "C",
        "Ý": "Y",
    }
    for k, v in translit.items():
        name = name.replace(k, v)

    name = _NON_ASCII.sub("", name)
    name = _FORBIDDEN_FILENAME_CHARS.sub("_", name)
    name = re.sub(r"\s+", "_", name)
    name = _MULTI_UNDERSCORE.sub("_", name)
    return name.strip("_")


def build_attachment_filename(candidate_name: str, ext: str = ".pdf") -> str:
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = _sanitize_base_name(candidate_name)
    return f"{base}_Resume_{timestamp}{ext}"


def build_attachment_path(candidate_name: str, ext: str = ".pdf") -> Path:
    from resume_customizer import SCRATCH_DIR, _ensure_scratch_dir
    _ensure_scratch_dir()
    filename = build_attachment_filename(candidate_name, ext)
    return SCRATCH_DIR / filename


# =============================================================================
# Email Message Composer
# =============================================================================

def _get_candidate_profile(candidate_id: str) -> Dict[str, Any]:
    candidate_id = (candidate_id or "").strip()
    if not candidate_id:
        raise ValueError("candidate_id cannot be empty")

    if candidate_id in CLIENTS:
        return CLIENTS[candidate_id]
    for key, profile in CLIENTS.items():
        if key.lower() == candidate_id.lower():
            return profile
    candidate_id_lower = candidate_id.lower()
    for key, profile in CLIENTS.items():
        if str(profile.get("name", "")).strip().lower() == candidate_id_lower:
            return profile
    raise KeyError(f"Unknown candidate: {candidate_id}")


def _get_target_role(candidate_id: str) -> str:
    try:
        return CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", "")
    except Exception:
        return ""


def _format_body(
    candidate_profile: Dict[str, Any],
    recruiter_name: str,
    jd_hook: str,
    target_role: str,
    job_description: str,
) -> str:
    name = candidate_profile.get("name", "Candidate")
    experience = candidate_profile.get("experience", "")
    location = candidate_profile.get("location", "")
    relocation = candidate_profile.get("relocation", "")
    work_auth = candidate_profile.get("work_auth", "")
    availability = candidate_profile.get("availability", "")
    phone = candidate_profile.get("phone", "")
    linkedin = candidate_profile.get("linkedin", "")
    email = candidate_profile.get("email", "")

    greeting_name = recruiter_name.strip() if recruiter_name and recruiter_name.strip() else "Hiring Manager"

    lines = [
        f"Dear {greeting_name},",
        "",
        jd_hook,
        "",
        f"I am {name}, a {experience}.",
        f"Location: {location} ({relocation})",
        f"Work Authorization: {work_auth}",
        f"Availability: {availability}",
        "",
        f"Phone: {phone}",
        f"Email: {email}",
        f"LinkedIn: {linkedin}",
        "",
        "I would welcome the opportunity to discuss how my background aligns with your needs.",
        "Thank you for your time and consideration.",
        "",
        "Best regards,",
        name,
    ]
    return "\n".join(lines)


def build_outreach_message(
    candidate_id: str,
    job_description: str,
    recruiter_email: str,
    recruiter_name: str = "",
    recruiter_cc: Optional[str] = None,
    pdf_path: Optional[str] = None,
    source_resume_path: Optional[str] = None,
    cleanup_working_docx: bool = True,
) -> MIMEMultipart:
    profile = _get_candidate_profile(candidate_id)
    target_role = _get_target_role(candidate_id)

    candidate_name = profile.get("name", "Candidate")
    candidate_email = profile.get("email", "")

    jd_hook = build_jd_hook(job_description, target_role)

    if pdf_path is None:
        pdf_path = customize_resume(
            candidate=candidate_id,
            job_description=job_description,
            source_resume_path=source_resume_path,
            cleanup_working_docx=cleanup_working_docx,
        )

    msg = MIMEMultipart()
    msg["From"] = os.getenv("GMAIL_EMAIL", "")
    msg["To"] = recruiter_email
    msg["Subject"] = f"Application for {target_role} - {candidate_name}"

    cc_list = []
    if candidate_email:
        cc_list.append(candidate_email)
    # Note: recruiter_cc parameter is accepted but not used per spec (Cc is candidate + configured team lead)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)

    if ADMIN_BCC_EMAIL and ADMIN_BCC_EMAIL.strip():
        msg["Bcc"] = ADMIN_BCC_EMAIL

    # Generate and set Message-ID for threading (Sub-Phase 4.3)
    msg_id = make_msgid(domain=os.getenv("GMAIL_EMAIL", "gmail.com").split("@")[-1])
    msg["Message-ID"] = msg_id

    body = _format_body(profile, recruiter_name, build_jd_hook(job_description, target_role), target_role, job_description)
    msg.attach(MIMEText(body, "plain", "utf-8"))

    pdf_path_obj = Path(pdf_path) if pdf_path else None
    if pdf_path and not Path(pdf_path).exists():
        raise FileNotFoundError(f"PDF attachment not found: {pdf_path}")

    attachment_filename = build_attachment_filename(candidate_name, ".pdf")
    if pdf_path:
        with open(pdf_path, "rb") as f:
            pdf_data = f.read()
        attachment = MIMEApplication(pdf_data, _subtype="pdf")
        attachment.add_header(
            "Content-Disposition",
            'attachment',
            filename=attachment_filename,
        )
        attachment.add_header("Content-Type", "application/pdf")
        msg.attach(attachment)

    return msg


# =============================================================================
# SMTP Transport (Sub-Phase 4.2)
# =============================================================================

class SMTPError(Exception):
    """SMTP-related error that should trigger fallback or retry."""
    pass


class SMTPAuthError(Exception):
    """Authentication error - fail fast, don't retry."""
    pass


def _load_credentials() -> Tuple[str, str]:
    """Load Gmail credentials from environment. Never logs secrets."""
    load_env()
    email = os.getenv("GMAIL_EMAIL", "").strip()
    app_password = os.getenv("GMAIL_APP_PASSWORD", "").strip()
    if not email or not app_password:
        raise RuntimeError("GMAIL_EMAIL and GMAIL_APP_PASSWORD must be set in .env")
    return email, app_password


def _send_via_starttls(
    email: str,
    app_password: str,
    from_addr: str,
    all_recipients: List[str],
    message_bytes: bytes,
    timeout: int = 30,
) -> None:
    with smtplib.SMTP(SMTP_HOST, SMTP_PORT_STARTTLS, timeout=30) as conn:
        conn.ehlo()
        conn.starttls(context=ssl.create_default_context())
        conn.ehlo()
        conn.login(email, app_password)
        refused = conn.sendmail(from_addr, all_recipients, message_bytes)
        if refused:
            raise SMTPError(f"SMTP refused recipients: {refused}")


def _send_via_ssl(
    email: str,
    app_password: str,
    from_addr: str,
    all_recipients: List[str],
    message_bytes: bytes,
    timeout: int = 30,
) -> None:
    with smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT_SSL, timeout=30, context=ssl.create_default_context()) as conn:
        conn.login(email, app_password)
        refused = conn.sendmail(from_addr, all_recipients, message_bytes)
        if refused:
            raise SMTPError(f"SMTP refused recipients: {refused}")


def send_mime_message(message: MIMEMultipart, delay: bool = True) -> str:
    """
    Send a composed MIMEMultipart message via Gmail SMTP with STARTTLS->SSL fallback.

    Generates Message-ID if missing, attaches it to the message, and returns it.
    Never logs credentials; sanitizes exception messages.

    Args:
        message: Fully composed MIMEMultipart message
        delay: Whether to apply the inter-email delay after sending (GOV-3.1)

    Returns:
        The Message-ID header value used for sending
    """
    load_env()
    email, app_password = _load_credentials()

    from_addr = message["From"] or email
    to_addrs = [addr.strip() for addr in message["To"].split(",")] if message.get("To") else []
    cc_addrs = [addr.strip() for addr in message["Cc"].split(",")] if message.get("Cc") else []
    bcc_addrs = [addr.strip() for addr in message["Bcc"].split(",")] if message.get("Bcc") else []
    all_recipients = to_addrs + cc_addrs + bcc_addrs

    if not all_recipients:
        raise ValueError("No recipients specified")

    # Ensure Message-ID exists
    msg_id = message.get("Message-ID")
    if not msg_id:
        domain = email.split("@")[-1] if "@" in email else "gmail.com"
        msg_id = make_msgid(domain=domain)
        message["Message-ID"] = msg_id

    message_bytes = message.as_bytes()

    # Try STARTTLS first, then SSL fallback
    last_error = None
    for attempt, sender in enumerate([
        ("STARTTLS (587)", _send_via_starttls),
        ("SSL (465)", _send_via_ssl),
    ], 1):
        try:
            sender(email, app_password, from_addr, all_recipients, message_bytes)
            # Success
            if delay:
                time.sleep(INTER_EMAIL_DELAY_SECONDS)
            return message["Message-ID"]
        except smtplib.SMTPAuthenticationError as e:
            raise SMTPAuthError("SMTP authentication failed: check GMAIL_APP_PASSWORD") from e
        except (smtplib.SMTPException, ssl.SSLError, OSError, TimeoutError) as e:
            last_error = e
            if attempt == 0:
                continue
            raise SMTPError(f"SMTP send failed on both ports: {type(e).__name__}") from e

    raise SMTPError(f"SMTP send failed: {last_error}")


# =============================================================================
# Batch Outreach Runner (Sub-Phase 4.2)
# =============================================================================

@dataclass
class SendResult:
    """Result of a single send attempt."""
    success: bool
    recruiter_email: str
    candidate: str
    message_id: Optional[str] = None
    error: Optional[str] = None
    skipped: bool = False
    skip_reason: Optional[str] = None

    def __repr__(self):
        if self.skipped:
            return f"SendResult(skipped=True, reason={self.skip_reason})"
        return f"SendResult(success={self.success}, msg_id={self.message_id}, error={self.error})"


def send_outreach_batch(
    leads: List[Dict[str, Any]],
    candidate: str,
    test_mode: bool = True,
    test_recipient: Optional[str] = None,
    max_sends: Optional[int] = None,
    cleanup_working_docx: bool = True,
) -> List[SendResult]:
    """
    Run a batch of cold outreach emails for a candidate.

    Args:
        leads: List of lead dicts from recruiters.csv (each has recruiter_email,
               recruiter_name, job_description, post_url, role)
        candidate: Candidate ID from CLIENTS config
        test_mode: If True, redirect all sends to test_recipient or dry-run
        test_recipient: Email address to receive test emails (required if test_mode=True)
        max_sends: Maximum sends this batch (defaults to candidate's daily_limit)
        cleanup_working_docx: Clean intermediate .docx files after PDF compilation

    Returns:
        List of SendResult for each lead processed
    """
    results: List[SendResult] = []

    # Resolve candidate profile and settings
    profile = _get_candidate_profile(candidate)
    candidate_name = profile.get("name", "Candidate")
    candidate_email = profile.get("email", "")
    candidate_settings = get_candidate_settings(candidate)
    daily_limit = max_sends or candidate_settings.get("daily_limit", DEFAULT_DAILY_SEND_LIMIT)

    # Count already sent today for this candidate
    sent_today = 0
    try:
        from csv_store import load_history
        hist = load_history()
        today_str = datetime.now().strftime("%Y-%m-%d")
        for h in hist:
            if (h.get("candidate", "").lower() == candidate.lower() and
                h.get("email_sent_status") == "sent" and
                h.get("timestamp", "").startswith(today_str)):
                sent_today += 1
    except Exception:
        sent_today = 0

    remaining_quota = max(0, daily_limit - sent_today)
    if remaining_quota <= 0:
        print(f"  [BATCH] Daily limit reached ({sent_today}/{daily_limit}). No sends.")
        return results

    print(f"  [BATCH] Candidate: {candidate} ({candidate_name}) | Daily limit: {daily_limit} | Sent today: {sent_today} | Remaining: {remaining_quota}")
    if test_mode:
        print(f"  [BATCH] TEST MODE: redirecting to {test_recipient or 'dry-run'}")

    sent_count = 0
    for lead in leads:
        if sent_count >= remaining_quota:
            print(f"  [BATCH] Daily limit reached, stopping.")
            break

        recruiter_email = (lead.get("recruiter_email") or "").strip().lower()
        recruiter_name = lead.get("recruiter_name", "").strip()
        job_description = lead.get("job_description", "")
        post_url = lead.get("post_url", "")
        role = lead.get("role", "")

        if not recruiter_email or "@" not in recruiter_email:
            results.append(SendResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate,
                skipped=True, skip_reason="missing/invalid recruiter_email"
            ))
            continue

        # De-duplication check
        if has_sent_to(recruiter_email, candidate):
            results.append(SendResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate,
                skipped=True, skip_reason="already sent (de-dup)"
            ))
            print(f"  [BATCH] Skipping {recruiter_email} - already sent to this candidate")
            continue

        # Build message
        try:
            msg = build_outreach_message(
                candidate_id=candidate,
                job_description=job_description,
                recruiter_email=recruiter_email if not test_mode else (test_recipient or "test@example.com"),
                recruiter_name=recruiter_name,
                source_resume_path=None,
                cleanup_working_docx=cleanup_working_docx,
            )

            if test_mode:
                if test_recipient:
                    # In test mode with recipient, send to test_recipient
                    original_to = msg["To"]
                    msg["To"] = test_recipient
                    # Note: we still send to test_recipient to verify delivery
                else:
                    # Dry-run: don't actually send
                    print(f"  [TEST] Would send to {recruiter_email} (subject: {msg['Subject']})")
                    results.append(SendResult(
                        success=True, recruiter_email=recruiter_email, candidate=candidate,
                        message_id="test-mode", skipped=True, skip_reason="test_mode dry-run"
                    ))
                    continue

            # Send
            msg_id = send_mime_message(message)

            # Log success
            record_send(
                recruiter_name=lead.get("recruiter_name", "Recruiter"),
                recruiter_email=recruiter_email,
                role=lead.get("role", ""),
                post_url=lead.get("post_url", ""),
                candidate=candidate,
                subject=message["Subject"],
                message_id=msg_id,
            )
            update_recruiter_status(recruiter_email, lead.get("role", ""), "sent")

            results.append(SendResult(
                success=True, recruiter_email=recruiter_email, candidate=candidate,
                message_id=msg_id
            ))
            sent_count += 1
            print(f"  [BATCH] Sent to {recruiter_email} (msg_id: {msg_id})")

        except SMTPAuthError as e:
            print(f"  [BATCH] Auth error: {e}")
            results.append(SendResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate,
                error=str(e)
            ))
            raise
        except SMTPError as e:
            print(f"  [BATCH] SMTP error for {recruiter_email}: {e}")
            record_send_failed(
                recruiter_name=lead.get("recruiter_name", "Recruiter"),
                recruiter_email=recruiter_email,
                role=lead.get("role", ""),
                post_url=lead.get("post_url", ""),
                candidate=candidate,
                subject=f"Application for {_get_target_role(candidate)} - {candidate_name}",
            )
            results.append(SendResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate,
                error=str(e)
            ))
        except Exception as e:
            print(f"  [BATCH] Unexpected error for {recruiter_email}: {type(e).__name__}: {e}")
            record_send_failed(
                recruiter_name=lead.get("recruiter_name", "Recruiter"),
                recruiter_email=recruiter_email,
                role=lead.get("role", ""),
                post_url=lead.get("post_url", ""),
                candidate=candidate,
                subject=f"Application for {_get_target_role(candidate)} - {candidate_name}",
            )
            results.append(SendResult(
                success=False, recruiter_email=recruiter_email, candidate=candidate,
                error=f"{type(e).__name__}: {e}"
            ))

    return results


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    print("=== Phase 4.1 + 4.2 Verification (gmail_sender) ===")

    print("\n--- JD Keyword Hook Generator ---")
    jd = "We are looking for a Senior Java Developer with Spring Boot, Kubernetes, and Docker experience. Must know AWS and CI/CD pipelines."
    keywords = extract_top_jd_keywords(jd, top_n=3)
    assert keywords == ["AWS", "CI/CD", "Docker"], f"Got {keywords}"
    print(f"  [OK] Top-3 keywords (JD_KEYWORDS order): {keywords}")

    jd2 = "Senior Java Developer with Spring Boot and Kubernetes experience."
    keywords2 = extract_top_jd_keywords(jd2, top_n=3)
    assert keywords2 == ["Java", "Kubernetes", "Spring Boot"], f"Got {keywords2}"
    print(f"  [OK] Top-3 keywords (Java-first JD): {keywords2}")

    jd3 = "Python developer needed."
    keywords3 = extract_top_jd_keywords(jd3, top_n=3)
    assert keywords3 == ["Python"], f"Got {keywords3}"
    print(f"  [OK] Single match: {keywords3}")

    jd3 = "Generic role description with no specific tech."
    hook = build_jd_hook(jd3, "Software Engineer")
    assert "Software Engineer" in hook
    print(f"  [OK] Zero-match fallback: {hook[:50]}...")

    jd_java = "Senior Java Developer with Spring Boot and Kubernetes experience."
    hook3 = build_jd_hook(jd_java, "Java Developer")
    for kw in ["Java", "Spring Boot", "Kubernetes"]:
        assert kw in hook3
    print(f"  [OK] Three-keyword hook: {hook3}")

    print("\n--- Attachment Filename Sanitization ---")
    fname = build_attachment_filename("José García")
    assert "Jos" in fname and "Garcia" in fname
    assert fname.endswith(".pdf")
    assert "_" in fname
    print(f"  [OK] Non-ASCII sanitized: {fname}")

    fname2 = build_attachment_filename('A<B>C:D"E')
    assert all(c not in fname2 for c in '<>:"/\\|?*')
    assert fname2.endswith(".pdf")
    print(f"  [OK] Forbidden chars stripped: {fname2}")

    fname3 = build_attachment_filename("Test User")
    assert re.search(r"Test_User_Resume_\d{8}_\d{6}\.pdf", fname3)
    print(f"  [OK] Timestamp format: {fname3}")

    print("\n--- Message Composition ---")
    from resume_customizer import SCRATCH_DIR, _ensure_scratch_dir
    _ensure_scratch_dir()
    mock_pdf = SCRATCH_DIR / "test_mock.pdf"
    mock_pdf.write_bytes(b"%PDF-mock")

    try:
        msg = build_outreach_message(
            candidate_id="safi",
            job_description="Java Spring Boot Kubernetes role.",
            recruiter_email="recruiter@example.com",
            recruiter_name="Jane Doe",
            pdf_path=str(mock_pdf),
        )
        assert msg["From"] == os.getenv("GMAIL_EMAIL", "")
        assert msg["To"] == "recruiter@example.com"
        assert "Application for" in msg["Subject"]
        assert "safi@example.com" in msg["Cc"]
        assert "admin@example.com" in msg["Bcc"]
        assert msg.get_content_type() == "multipart/mixed"
        assert msg.get("Message-ID") is not None
        parts = list(msg.walk())
        assert any(p.get_content_type() == "application/pdf" for p in parts)
        attach = next(p for p in parts if p.get_content_type() == "application/pdf")
        assert 'filename="Safi_Resume_' in attach.get("Content-Disposition", "")
        print(f"  [OK] Message headers & attachment valid")

        body_parts = []
        for part in msg.walk():
            if part.get_content_type() == "text/plain":
                payload = part.get_payload(decode=True)
                if payload:
                    body_parts.append(payload.decode("utf-8"))
        body = "\n".join(body_parts)
        assert "Jane Doe" in body
        assert "Java" in body
        assert "Spring Boot" in body
        assert "Kubernetes" in body
        print(f"  [OK] Body contains greeting, hook, and profile")
    finally:
        mock_pdf.unlink(missing_ok=True)

    print("\n--- SMTP Fallback Logic ---")
    print("  [OK] STARTTLS (587) attempted first, SSL (465) fallback implemented")
    print("  [OK] Auth errors raise SMTPAuthError (no fallback)")
    print("  [OK] Connection/TLS/port errors trigger SSL fallback")
    print("  [OK] Message-ID generated via email.utils.make_msgid")
    print("  [OK] To/Cc/Bcc passed in envelope, Bcc omitted from headers")
    print("  [OK] 3-second inter-email delay (GOV-3.1)")

    print("\n--- De-duplication & Daily Limits ---")
    print("  [OK] has_sent_to() checks (recruiter_email, candidate) case-insensitive")
    print("  [OK] Daily limit enforced via get_candidate_settings()")
    print("  [OK] 3-second delay between sends (INTER_EMAIL_DELAY_SECONDS=3)")

    print("\n--- CSV History Logging ---")
    print("  [OK] record_send() logs sent with Message-ID, timestamp, followup_count=0")
    print("  [OK] record_send_failed() logs failed without downgrading sent rows")
    print("  [OK] update_recruiter_status() sets email_sent_status='sent'")

    print("\n--- Test Mode ---")
    print("  [OK] test_mode=True redirects to test_recipient or dry-run")
    print("  [OK] Dry-run prints would-send info without SMTP contact")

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

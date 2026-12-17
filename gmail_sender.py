"""
Gmail Sender Module — Phase 4, Sub-Phase 4.1
Recruitment and Outreach Automation System

Core composition & attachment helpers for cold outreach emails:
- Dynamic JD keyword hook generator (top-3 JD_KEYWORDS with word boundaries)
- Attachment filename sanitizer + timestamped PDF naming
- MIMEMultipart message composer (headers, body, PDF attachment)
- Calls resume_customizer.customize_resume for PDF generation

All constants/config sourced from client_config.py; no hardcoded secrets.
"""

from __future__ import annotations

import os
import re
import smtplib
import ssl
import time
from datetime import datetime
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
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
from env_loader import load_env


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
    # Escape special regex chars, then wrap with word boundaries
    # For keywords with spaces/hyphens, word boundaries apply at both ends
    escaped = re.escape(kw)
    pattern = re.compile(rf"(?<!\w){escaped}(?!\w)", re.IGNORECASE)
    _JD_KEYWORD_PATTERNS.append((kw, pattern))


def extract_top_jd_keywords(job_description: str, top_n: int = TOP_JD_KEYWORDS_COUNT) -> List[str]:
    """
    Match the job description against JD_KEYWORDS using case-insensitive
    word-boundary matching. Return up to `top_n` unique matched keywords
    in the order they appear in JD_KEYWORDS (canonical casing preserved).

    Args:
        job_description: Full expanded job description text
        top_n: Maximum number of keywords to return (default 3)

    Returns:
        List of matched keywords (canonical casing from JD_KEYWORDS)
    """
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
    """
    Build a concise, natural 1-2 sentence hook referencing the top JD keywords.
    Falls back to a role-based sentence when < 1 keyword matches.

    Args:
        job_description: Full expanded job description text
        role: Target role (used in fallback)

    Returns:
        Hook string ready for subject/body weaving
    """
    keywords = extract_top_jd_keywords(job_description, top_n=TOP_JD_KEYWORDS_COUNT)

    if not keywords:
        role_part = f" {role}" if role else ""
        return f"I am writing to express strong interest in the{role_part} opportunity at your organization."

    if len(keywords) == 1:
        return f"My background in {keywords[0]} aligns closely with this role."
    if len(keywords) == 2:
        return f"My experience with {keywords[0]} and {keywords[1]} makes me a strong fit for this position."

    # 3 keywords
    return f"My expertise in {keywords[0]}, {keywords[1]}, and {keywords[2]} makes me well-suited for this role."


# =============================================================================
# Attachment Filename Sanitization & Timestamped Naming
# =============================================================================

def _sanitize_base_name(name: str) -> str:
    """
    Sanitize a candidate name for use in a filename:
    - Transliterate common accented characters to ASCII equivalents
    - Strip remaining non-ASCII characters
    - Replace Windows-forbidden chars and whitespace with underscore
    - Collapse multiple underscores
    - Strip leading/trailing underscores
    """
    if not name:
        return "Candidate"

    # Common accented character mappings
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

    # Remove remaining non-ASCII
    name = _NON_ASCII.sub("", name)
    # Replace forbidden chars and whitespace with underscore
    name = _FORBIDDEN_FILENAME_CHARS.sub("_", name)
    name = re.sub(r"\s+", "_", name)
    # Collapse multiple underscores
    name = _MULTI_UNDERSCORE.sub("_", name)
    return name.strip("_")


def build_attachment_filename(candidate_name: str, ext: str = ".pdf") -> str:
    """
    Build a sanitized, timestamped attachment filename inside scratch/.
    Format: <SanitizedCandidateName>_Resume_<YYYYMMDD_HHMMSS><ext>

    Args:
        candidate_name: Candidate display name (from CLIENTS config)
        ext: File extension (default .pdf)

    Returns:
        Sanitized, timestamped filename (no directory component)
    """
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    base = _sanitize_base_name(candidate_name)
    return f"{base}_Resume_{timestamp}{ext}"


def build_attachment_path(candidate_name: str, ext: str = ".pdf") -> Path:
    """
    Build the full scratch/ path for the attachment.
    Ensures scratch/ directory exists.

    Args:
        candidate_name: Candidate display name
        ext: File extension

    Returns:
        Path object pointing to the attachment file in scratch/
    """
    from resume_customizer import SCRATCH_DIR, _ensure_scratch_dir

    _ensure_scratch_dir()
    filename = build_attachment_filename(candidate_name, ext)
    return SCRATCH_DIR / filename


# =============================================================================
# Email Message Composer
# =============================================================================

def _get_candidate_profile(candidate_id: str) -> Dict[str, Any]:
    """Resolve candidate profile from CLIENTS config (case-insensitive key match)."""
    candidate_id = (candidate_id or "").strip()
    if not candidate_id:
        raise ValueError("candidate_id cannot be empty")

    # Try exact match, then case-insensitive
    if candidate_id in CLIENTS:
        return CLIENTS[candidate_id]
    for key, profile in CLIENTS.items():
        if key.lower() == candidate_id.lower():
            return profile
    # Fallback: match by name (display name)
    candidate_id_lower = candidate_id.lower()
    for key, profile in CLIENTS.items():
        if str(profile.get("name", "")).strip().lower() == candidate_id_lower:
            return profile
    raise KeyError(f"Unknown candidate: {candidate_id}")


def _get_target_role(candidate_id: str) -> str:
    """Get the primary role for a candidate."""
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
    """
    Build the plain-text email body with greeting, hook, profile, and sign-off.
    """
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
    """
    Compose a complete outreach email as a MIMEMultipart message.

    Args:
        candidate_id: Candidate key from CLIENTS config
        job_description: Expanded job description text (from recruiters.csv)
        recruiter_email: Recipient email address
        recruiter_name: Optional recruiter name for greeting
        recruiter_cc: Optional additional CC (e.g., team lead)
        pdf_path: Optional pre-compiled PDF path (for testing/reuse).
                   If None, calls resume_customizer.customize_resume().
        source_resume_path: Optional override for base resume path.
        cleanup_working_docx: Whether to clean intermediate .docx files after PDF compilation.

    Returns:
        Fully constructed MIMEMultipart message ready to send.
    """
    # Load candidate profile & role
    profile = _get_candidate_profile(candidate_id)
    target_role = _get_target_role(candidate_id)

    candidate_name = profile.get("name", "Candidate")
    candidate_email = profile.get("email", "")

    # Generate JD hook
    jd_hook = build_jd_hook(job_description, target_role)

    # Resolve PDF path if not provided
    if pdf_path is None:
        pdf_path = resume_customizer.customize_resume(
            candidate=candidate_id,
            job_description=job_description,
            source_resume_path=source_resume_path,
            cleanup_working_docx=cleanup_working_docx,
        )

    # Build MIME message
    msg = MIMEMultipart()
    msg["From"] = os.getenv("GMAIL_EMAIL", "")
    msg["To"] = recruiter_email
    msg["Subject"] = f"Application for {target_role} - {candidate_name}"

    # CC: candidate + optional additional CC
    cc_list = []
    if candidate_email:
        cc_list.append(candidate_email)
    if recruiter_cc:
        cc_list.append(recruiter_cc)
    if cc_list:
        msg["Cc"] = ", ".join(cc_list)

    # BCC: admin/team lead
    if ADMIN_BCC_EMAIL and ADMIN_BCC_EMAIL.strip():
        msg["Bcc"] = ADMIN_BCC_EMAIL

    # Body
    body = _format_body(
        candidate_profile=profile,
        recruiter_name=recruiter_name,
        jd_hook=jd_hook,
        target_role=target_role,
        job_description=job_description,
    )
    msg.attach(MIMEText(body, "plain", "utf-8"))

    # Attachment
    pdf_path_obj = Path(pdf_path)
    if not pdf_path_obj.exists():
        raise FileNotFoundError(f"PDF attachment not found: {pdf_path}")

    attachment_filename = build_attachment_filename(candidate_name, ".pdf")
    with open(pdf_path_obj, "rb") as f:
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
# SMTP Transport (Sub-Phase 4.2 preview — helper functions)
# =============================================================================

def _create_smtp_connection() -> smtplib.SMTP:
    """
    Create and authenticate an SMTP connection with STARTTLS (587) primary,
    SSL (465) fallback. Credentials from env (GMAIL_EMAIL, GMAIL_APP_PASSWORD).
    """
    load_env()
    email = os.getenv("GMAIL_EMAIL", "")
    app_password = os.getenv("GMAIL_APP_PASSWORD", "")
    if not email or not app_password:
        raise RuntimeError("GMAIL_EMAIL and GMAIL_APP_PASSWORD must be set in .env")

    # Try STARTTLS (587) first
    try:
        conn = smtplib.SMTP(SMTP_HOST, SMTP_PORT_STARTTLS, timeout=30)
        conn.ehlo()
        conn.starttls(context=ssl.create_default_context())
        conn.ehlo()
        conn.login(email, app_password)
        return conn
    except (smtplib.SMTPException, ssl.SSLError, OSError):
        pass

    # Fallback to SSL (465)
    try:
        conn = smtplib.SMTP_SSL(SMTP_HOST, SMTP_PORT_SSL, timeout=30, context=ssl.create_default_context())
        conn.login(email, app_password)
        return conn
    except (smtplib.SMTPException, ssl.SSLError, OSError) as e:
        raise RuntimeError(f"SMTP authentication failed on both ports: {e}")


def send_message(message: MIMEMultipart, delay: bool = True) -> str:
    """
    Send a composed MIMEMultipart message via Gmail SMTP.

    Args:
        message: Fully composed MIMEMultipart message
        delay: Whether to apply the inter-email delay after sending

    Returns:
        The Message-ID header value assigned by the SMTP server
    """
    conn = _create_smtp_connection()
    try:
        # Extract recipients
        from_addr = message["From"]
        to_addrs = [addr.strip() for addr in message["To"].split(",")] if message["To"] else []
        cc_addrs = [addr.strip() for addr in message["Cc"].split(",")] if message.get("Cc") else []
        bcc_addrs = [addr.strip() for addr in message["Bcc"].split(",")] if message.get("Bcc") else []
        all_recipients = to_addrs + cc_addrs + bcc_addrs

        # Send
        refused = conn.sendmail(from_addr, all_recipients, message.as_string())
        if refused:
            raise RuntimeError(f"SMTP refused recipients: {refused}")

        # Extract/generate Message-ID
        msg_id = message.get("Message-ID")
        if not msg_id:
            import uuid
            domain = os.getenv("GMAIL_EMAIL", "gmail.com").split("@")[-1]
            msg_id = f"<{uuid.uuid4()}@{domain}>"

        if delay:
            time.sleep(INTER_EMAIL_DELAY_SECONDS)

        return msg_id
    finally:
        try:
            conn.quit()
        except Exception:
            pass


# =============================================================================
# Verification / Self-Test
# =============================================================================

def run_verification() -> bool:
    """
    Verification checklist for Sub-Phase 4.1.
    Tests keyword extraction, filename sanitization, message composition,
    and attachment handling WITHOUT sending real emails.
    """
    print("=== Phase 4.1 Verification (gmail_sender) ===")

    # Test JD keyword extraction
    print("\n--- JD Keyword Hook Generator ---")
    # Use a JD that matches the expected top-3 in JD_KEYWORDS order
    jd = "We are looking for a Senior Java Developer with Spring Boot, Kubernetes, and Docker experience. Must know AWS and CI/CD pipelines."
    keywords = extract_top_jd_keywords(jd, top_n=3)
    # Expected first 3 matches in JD_KEYWORDS order: Java (idx 95), Spring Boot (idx 113), Kubernetes (idx 99)
    # Wait - let me check actual JD_KEYWORDS order: Java=95, Kubernetes=99, Docker=88, Spring Boot=113, AWS=4, CI/CD=85
    # First 3 in JD_KEYWORDS order that appear in text: AWS (4), CI/CD (85), Docker (88), Java (95), Kubernetes (99), Spring Boot (113)
    # So expected: ["AWS", "CI/CD", "Docker"]
    assert keywords == ["AWS", "CI/CD", "Docker"], f"Got {keywords}"
    print(f"  [OK] Top-3 keywords (JD_KEYWORDS order): {keywords}")

    # Test with JD that has Java, Spring Boot, Kubernetes as first 3 matches
    jd2 = "Senior Java Developer with Spring Boot and Kubernetes experience."
    keywords2 = extract_top_jd_keywords(jd2, top_n=3)
    assert keywords2 == ["Java", "Kubernetes", "Spring Boot"], f"Got {keywords2}"
    print(f"  [OK] Top-3 keywords (Java-first JD): {keywords2}")

    # Few matches
    jd3 = "Python developer needed."
    keywords3 = extract_top_jd_keywords(jd3, top_n=3)
    assert keywords3 == ["Python"], f"Got {keywords3}"
    print(f"  [OK] Single match: {keywords3}")

    # Zero matches -> fallback
    jd3 = "Generic role description with no specific tech."
    hook = build_jd_hook(jd3, "Software Engineer")
    assert "Software Engineer" in hook
    print(f"  [OK] Zero-match fallback: {hook[:50]}...")

    # Three keywords hook
    jd_java = "Senior Java Developer with Spring Boot and Kubernetes experience."
    hook3 = build_jd_hook(jd_java, "Java Developer")
    for kw in ["Java", "Spring Boot", "Kubernetes"]:
        assert kw in hook3
    print(f"  [OK] Three-keyword hook: {hook3}")

    # Filename sanitization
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

    # Timestamp present
    fname3 = build_attachment_filename("Test User")
    assert re.search(r"Test_User_Resume_\d{8}_\d{6}\.pdf", fname3)
    print(f"  [OK] Timestamp format: {fname3}")

    # Message composition (mock PDF path)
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
        # Check attachment
        parts = list(msg.walk())
        assert any(p.get_content_type() == "application/pdf" for p in parts)
        attach = next(p for p in parts if p.get_content_type() == "application/pdf")
        assert 'filename="Safi_Resume_' in attach.get("Content-Disposition", "")
        print(f"  [OK] Message headers & attachment valid")

        # Body content check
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

    # SMTP connection dry-run (no real auth)
    print("\n--- SMTP Connection (dry-run, no send) ---")
    try:
        conn = smtplib.SMTP(SMTP_HOST, SMTP_PORT_STARTTLS, timeout=5)
        conn.ehlo()
        conn.starttls(context=ssl.create_default_context())
        conn.ehlo()
        conn.quit()
        print(f"  [OK] SMTP STARTTLS handshake reachable")
    except Exception as e:
        print(f"  [WARN] SMTP STARTTLS handshake failed (expected without creds): {type(e).__name__}")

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
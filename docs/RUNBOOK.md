# Operator Runbook & Troubleshooting Guide

**Recruitment and Outreach Automation System** — Phase 6.2
Windows 10/11 • Python 3.10+ • Licensed MS Word

---

## 1. First-Time Configuration

### 1.1 Prerequisites Checklist
- [ ] Windows 10/11
- [ ] Python 3.10+ installed and in PATH
- [ ] Licensed Microsoft Word (required for `docx2pdf` COM automation)
- [ ] Gmail account with **2-Step Verification** enabled
- [ ] Gmail **App Password** generated (16 chars, no spaces)
- [ ] At least one LLM API key: **Gemini** (primary), **Groq**, or **OpenRouter** (fallback)

### 1.2 Environment Setup
```powershell
# Run the setup helper (one-time)
.\setup.ps1

# Edit .env with YOUR credentials (NEVER commit .env)
notepad .env
```

**Required `.env` variables:**
| Variable | Required For | Notes |
|----------|--------------|-------|
| `GMAIL_EMAIL` | All email operations | Your Gmail address |
| `GMAIL_APP_PASSWORD` | SMTP auth (587/465) | **App Password only** — never main password |
| `GEMINI_API_KEY` | Resume tailoring (primary) | Google AI Studio key |
| `GROQ_API_KEY` | Resume tailoring (fallback) | Groq Cloud key |
| `OPENROUTER_API_KEY` | Resume tailoring (fallback) | OpenRouter key |
| `LINKEDIN_EMAIL` | Scraping (Option 1, 8) | Only if running scrape |
| `LINKEDIN_PASSWORD` | Scraping (Option 1, 8) | Only if running scrape |

> **Security:** `.env` is in `.gitignore`. Never commit real credentials. The setup script copies `.env.example` → `.env` only if `.env` doesn't exist.

### 1.3 Candidate Resume Placement
Place each candidate's base resume in `clients/`:
```
clients/
├── safi_resume.docx      # Preferred: DOCX (style-preserving)
├── safi_resume.pdf       # Fallback: PDF (converted via pdf2docx)
└── tanuja_resume.docx
```

Update `client_config.py` → `CLIENTS["<candidate>"]["resume_candidates"]` with the filename(s).

---

## 2. Daily Workflows

### 2.1 First-Time LinkedIn Login (Option 2)
Run **once**, and again whenever `session.json` expires:

```powershell
.\run.ps1
# Select Option 2: "Login / Session"
# → Headful Chromium opens
# → Complete email/password + 2FA + CAPTCHA manually
# → session.json saved automatically
```

**What happens:**
- Playwright launches headful Chrome with your `.env` credentials prefilled
- You complete 2FA (SMS/Authenticator) and any CAPTCHA
- On successful global navigation detection, `storage_state` → `session.json`
- Later runs reuse `session.json` **headlessly**

**Session Expiry:** LinkedIn sessions typically last days–weeks. Expired sessions abort scraping before any write and prompt you to re-run Option 2.

### 2.2 Interactive Outreach (Single Candidate)
```powershell
.\run.ps1
# 1. Option 1: Scrape → populates recruiters.csv with pending/mismatched
# 2. Inspect pending records in the Rich table
# 3. Option 3: Outreach → Test Mode first (dry-run or test inbox)
# 4. Review tailored PDFs in scratch/
# 5. Option 3: Outreach → Live Mode → Type exactly: SEND
# 6. Option 4: Follow-Up (eligible threads, ≥7 days, no reply)
# 7. Option 5: Reply Sync (IMAP read-only, marks replied=1)
# 8. Option 6: Analytics → opens analytics_report.html
```

**Critical:** The `SEND` gate requires **exact uppercase `SEND`** (whitespace-trimmed). Anything else cancels — zero emails leave SMTP without it.

### 2.3 Automated Batch Mode (Option 8)
```powershell
.\run.ps1
# Select Option 8: "Batch Mode"
# → Test Mode? (Y/n) — ALWAYS test first
# → Test recipient? (Enter for dry-run, or test@email.com)
# → Select candidates (All / single)
# → Global daily limit (default 20)
# → Run reply sync first? (y/N)
# → Process follow-ups after? (y/N)
# → Type exactly: SEND to start
```

**Batch Flow:**
1. Initialize LinkedIn session once (reused across candidates)
2. For each candidate: Scrape → Filter already-contacted → SEND gate (Live only) → Dispatch
3. Optional: IMAP reply sync → Follow-ups
4. Summary table + `analytics_report.html` regeneration

> **Rule:** Test Mode must pass for a candidate — and after any config/customizer change — before Live is authorized.

---

## 3. Common Windows Issues & Recovery

### 3.1 Hung `WINWORD.EXE` (PDF Compilation Stalls)
**Symptoms:** `docx2pdf` hangs indefinitely; `scratch/` has `.docx` but no `.pdf`.

**Cause:** Word COM automation can leave orphaned `WINWORD.EXE` processes.

**Recovery:**
```powershell
# The lock_util.py mutex handles this automatically on NEXT run:
#   - Acquires file lock
#   - Runs: taskkill /f /im winword.exe
#   - Releases lock

# Manual immediate fix:
taskkill /f /im winword.exe
```
**Prevention:** The `lock_util.py` file mutex ensures only one conversion runs at a time and recovers hung processes within the lock lifecycle. Do not run multiple concurrent instances.

### 3.2 SMTP Authentication Failures
**Symptoms:** `SMTPAuthError: SMTP authentication failed: check GMAIL_APP_PASSWORD`

**Checklist:**
- [ ] 2-Step Verification **enabled** on Google account
- [ ] **App Password** used (16 chars, no spaces) — not main password
- [ ] `GMAIL_EMAIL` matches the account that generated the App Password
- [ ] Less secure apps setting irrelevant (App Passwords work regardless)

**587 STARTTLS → 465 SSL Fallback:**
The system tries port 587 (STARTTLS) first. On **network/SSL errors only**, it falls back to 465 (SSL). **Auth failures fail fast** — no fallback on bad credentials (prevents lockout).

### 3.3 Expired / Invalid `session.json`
**Symptoms:** "LinkedIn session invalid. Run Option 2 first." or scraping returns 0 leads.

**Recovery:**
```powershell
# Option A: Re-run Option 2 (recommended)
.\run.ps1  # Select Option 2

# Option B: Delete and re-login
del session.json
.\run.ps1  # Select Option 2
```
**Note:** Deleting `session.json` forces fresh login. The scraper validates session before any write.

### 3.4 Non-English Locale IMAP `SINCE DD-Mon-YYYY` Issues
**Symptoms:** Reply sync scans 0 messages or throws date parse errors.

**Cause:** IMAP `SINCE` command expects English month abbreviations (`DD-Mon-YYYY`). Non-English Windows locales can cause `imaplib` to send localized dates.

**Fix:** The code forces `LC_TIME=C` / `en_US.UTF-8` locale for the IMAP date format. If issues persist:
```powershell
# Set system locale temporarily for the session
$env:LC_ALL = "C"
$env:LANG = "en_US.UTF-8"
.\run.ps1
```
Or ensure Windows Region Format is set to **English (United States)**.

### 3.5 Playwright / Chromium Issues
**Symptoms:** "Executable doesn't exist" or browser launch fails.

**Fix:**
```powershell
playwright install chromium
# Or full install:
playwright install
```
Run inside the activated `.venv`.

### 3.6 PDF Visual Fidelity Issues
**Symptoms:** Tailored PDF loses formatting (fonts, bold, tables, spacing).

**Checklist:**
- [ ] Licensed MS Word installed and activatable (not "Product Activation Failed")
- [ ] `docx2pdf` uses Word COM — **Word must be able to open/save without UI prompts**
- [ ] Run Word once manually as the same user to dismiss any first-run dialogs
- [ ] Check `scratch/` for intermediate `.docx` — open it to verify content before PDF compile

---

## 4. Safe Rollout Sequence (Per Candidate)

| Stage | Action | Gate |
|-------|--------|------|
| **0. Prereqs** | `.env` configured, resume in `clients/`, `session.json` valid | — |
| **1. Test Scrape** | Option 1 → verify `recruiters.csv` has pending leads | Visual inspect |
| **2. Test Tailor** | Option 3 (Test) → check `scratch/*.pdf` for fidelity | Open PDF, verify |
| **3. Test Dispatch** | Option 3 (Test, test@inbox) → verify draft received, headers correct | Internal inbox |
| **4. Test Batch** | Option 8 (Test Mode, dry-run) → full pipeline 0 sends | Summary table OK |
| **5. Admin Auth** | Get written approval for Live sends | **Required** |
| **6. Live Small-Cap** | Option 8 (Live, low daily limit e.g. 5) → monitor | First real sends |
| **7. Full Live** | Option 8 (Live, normal limits) → routine operation | Ongoing |

**Never skip stages.** Each stage validates a layer: scrape → tailor → dispatch → batch → live.

---

## 5. File & Directory Reference

| Path | Purpose | Git Tracked? |
|------|---------|--------------|
| `.env` | Secrets (API keys, passwords) | **No** (gitignored) |
| `session.json` | LinkedIn auth state | **No** (gitignored) |
| `clients/` | Base resumes (read-only input) | **No** (gitignored) |
| `scratch/` | Tailored DOCX/PDF working files | **No** (gitignored) |
| `recruiters.csv` | Lead pipeline state | **No** (gitignored) |
| `email_sent_history.csv` | Send ledger / de-dup source | **No** (gitignored) |
| `analytics_report.html` | Generated dashboard | **No** (gitignored) |
| `.venv/` | Python virtual environment | **No** (gitignored) |

**All runtime state is local-only.** Clone → `setup.ps1` → configure `.env` → run.

---

## 6. Verification Commands

```powershell
# Syntax check all modules
python -m py_compile main.py client_config.py linkedin_login.py linkedin_scraper.py resume_customizer.py gmail_sender.py followup_sender.py imap_reply_detector.py analytics.py lock_util.py csv_store.py env_loader.py

# Run full test suite (44 tests: regression + E2E)
python -m pytest tests -v

# Quick smoke test (no external services)
python -m pytest tests/test_e2e_pipeline.py -v

# Validate client config
python client_config.py
```

---

## 7. Support & Escalation

| Issue | Action |
|-------|--------|
| Persistent `WINWORD.EXE` hangs | Reboot → `taskkill /f /im winword.exe` → verify Word opens manually |
| SMTP 587/465 both fail | Check firewall/antivirus; try corporate network vs home |
| LinkedIn CAPTCHA every run | Session expired → Option 2; ensure cookies not cleared |
| LLM quota exhausted | Check provider dashboard; Groq/OpenRouter free tiers have limits |
| CSV corruption | `recruiters.csv` / `email_sent_history.csv` are append-only; restore from backup if needed |

**No external dependencies beyond:** Python packages, Playwright Chromium, MS Word, Gmail, LLM APIs.

---

*Runbook version: Phase 6.2 • Keep this file updated with operational learnings.*
# Recruitment and Outreach Automation System

A CLI-driven pipeline for US Corp-to-Corp (C2C) contract recruiter outreach, run in Client Application Mode on behalf of registered client candidates. It finds fresh LinkedIn posts, filters them strictly, tailors each candidate's resume with AI, and sends human-approved outreach over Gmail — then tracks replies, follow-ups, and the full funnel locally. Single operator, single Windows workstation, flat CSV state. No email is ever sent without the operator typing `SEND`.

---

## Core Capabilities

| Pillar | What it does |
|---|---|
| **Targeted US C2C scraping** | Playwright Chromium searches LinkedIn with `geoUrn=103644278`, last-24h filter, sort by date; post URLs are captured via the three-dots clipboard interceptor, not anchor scraping |
| **Strict filtering** | `is_usa_job` / `matches_strict_filter` reject non-US (`NON_USA_INDICATORS`: Pune, Noida, India, Canada…), bench-marketing, W2/full-time-only, and domain-mismatched posts (`mismatched_role`) before anything reaches review |
| **AI resume customization** | `resume_customizer.py` converts PDF inputs with `pdf2docx`, rewrites Summary/Projects/Skills via Gemini `gemini-2.0-flash` with Groq `llama-3.3-70b-versatile` → OpenRouter `meta-llama/llama-3.3-70b-instruct:free` fallback, applies edits at run level preserving DOCX styles, and compiles PDFs locked through Word COM into `scratch/`; per-candidate `*_customizer.py` hooks plug in after the generic rewrite |
| **Cold outreach dispatch** | `gmail_sender.py` builds top-3 `JD_KEYWORDS` hooks, sends via SMTP 587 STARTTLS with 465 SSL fallback, enforces a 3-second inter-email delay, attaches a sanitized timestamped PDF (`CandidateName_Resume_<timestamp>.pdf`), CCs the candidate, BCCs the Admin/Team Lead, and de-duplicates on `(recruiter_email, candidate)` against `email_sent_history.csv` |
| **Threaded follow-ups** | `followup_sender.py` follows up eligible threads (sent, `followup_count == 0`, `replied == 0`, ≥ X days, default 7) with an OpenRouter 1–2 sentence pitch, `"Re: "` subject, and `In-Reply-To` / `References` headers; tracks `followup_count` and `last_followup_at` |
| **IMAP reply detection** | `imap_reply_detector.py` scans `imap.gmail.com:993` SSL in read-only `INBOX` mode, `SINCE DD-Mon-YYYY` from the oldest unreplied timestamp (30-day fallback), batches of 100 headers, and sets `replied = 1` on matches |
| **CLI & analytics** | `main.py` Rich menus + Option 8 Automated Batch Mode behind the explicit `SEND` gate; `analytics.py` exports a self-contained dark-themed `analytics_report.html` |

---

## Architecture & Execution Flow

```mermaid
sequenceDiagram
    autonumber
    actor Operator
    participant CLI as CLI Console (main.py)
    participant Scraper as LinkedIn Scraper (linkedin_scraper.py)
    participant Customizer as Resume Customizer (resume_customizer.py)
    participant Sender as Gmail Sender (gmail_sender.py)
    participant DB as Flat DB (CSV Files)
    participant IMAP as IMAP Client (imap_reply_detector.py)

    Operator->>CLI: Launch main.py and select candidate / role criteria
    CLI->>DB: Auto-migrate recruiters.csv and email_sent_history.csv headers
    CLI->>Scraper: Load session.json and verify LinkedIn authentication
    Scraper-->>CLI: Session valid (headless reuse) or expired prompt to re-login
    CLI->>Scraper: Run USA-based scrape (geoUrn=103644278, last 24h) and strict filter
    Scraper->>DB: Save leads and filter outcomes to recruiters.csv
    CLI-->>Operator: Present pending records for inspection
    Operator->>CLI: Type SEND to approve dispatch
    CLI->>Sender: Hand approved records to Gmail Sender
    Sender->>DB: Connect SMTP and de-duplicate against email_sent_history.csv
    loop Per approved record
        CLI->>Customizer: customize_resume() - LLM rewrite with style preservation
        Customizer->>Customizer: Acquire lock_util mutex and export PDF via Word COM
        Customizer-->>Sender: Tailored PDF ready in scratch/
        Sender->>Sender: Build JD keyword hook subject and body
        Sender->>Sender: Send email with candidate CC and Admin BCC (3s delay)
        Sender->>DB: Record send event in email_sent_history.csv and mark sent
    end
    CLI->>IMAP: check_replies() - IMAP SSL read-only scan
    IMAP->>DB: Match replies to threads and set replied=1
    IMAP-->>CLI: Reply sync complete, follow-ups suppressed for replied threads
    CLI-->>Operator: Run summary printed to console
```

---

## Repository Structure

```text
Recruitment and Outreach/
├── main.py                     # CLI entry point: Rich menus, SEND gate, Option 8 batch
├── client_config.py            # CLIENTS + CANDIDATE_ROLES registry, JD_KEYWORDS, filters
├── linkedin_login.py           # Headful login → session.json (Option 2)
├── linkedin_scraper.py         # US C2C scraping, clipboard URL interceptor, strict filters
├── resume_customizer.py        # LLM tailoring + run-level DOCX rewrite + locked PDF export
├── safi_customizer.py          # Client hook (example of *_customizer.py pattern)
├── tanuja_customizer.py        # Client hook (example of *_customizer.py pattern)
├── gmail_sender.py             # SMTP dispatch, JD hooks, de-duplication, ledger logging
├── followup_sender.py          # Threaded follow-ups (In-Reply-To / References)
├── imap_reply_detector.py      # Read-only IMAP reply sync (replied = 1)
├── analytics.py                # Funnel aggregation → analytics_report.html
├── lock_util.py                # Word COM file mutex + hung WINWORD.EXE recovery
├── requirements.txt            # Pinned Python dependencies (see Setup)
├── setup.ps1                   # Windows setup helper (Python, venv, deps, Playwright)
├── run.ps1                     # Windows launch helper (activates venv, runs main.py)
├── run.bat                     # Windows batch launcher alternative
├── .env.example                # Environment template (copy to .env)
├── .env                        # Secrets (gitignored — never commit)
├── session.json                # LinkedIn session state, local-only (gitignored)
├── recruiters.csv              # Lead pipeline state (gitignored)
├── email_sent_history.csv      # Append-only send ledger / de-duplication (gitignored)
├── analytics_report.html       # Generated dark-themed dashboard (regenerable)
├── clients/                    # Candidate base resumes (read-only inputs, gitignored)
├── scratch/                    # Tailored DOCX/PDF working files (gitignored)
└── docs/                       # 01 PRD · 02 Flow · 03 TRD · 04 Database · 05 Backend
                                # 06 Security · 07 UI/UX · 08 Governance · 09 QA · 10 Plan · 11 Tasks
                                # RUNBOOK.md — Operator runbook & troubleshooting
```

Modules are built in the phased order of `docs/10_Implementation_Plan.md` (tasks T-1.1…T-6.2 in `docs/11_Task_Breakdown.md`).

---

## Prerequisites & Setup

**System requirements**

- Windows 10/11 with **licensed Microsoft Word** installed — required for COM automation via `docx2pdf`
- Python 3.10+
- Gmail account with **2-Step Verification** and an **App Password** (the main Google password is never used)
- API keys for at least one LLM provider: **Gemini** (primary), **Groq**, or **OpenRouter** (fallbacks)

**Quick Start (Windows PowerShell)**

```powershell
# 1. Run the setup helper (checks Python, creates venv, installs deps, Playwright, directories, .env)
.\setup.ps1

# 2. Edit .env with your credentials (never commit .env)
notepad .env

# 3. Place candidate resume(s) in clients/ (e.g., clients/safi_resume.docx)

# 4. Launch the application
.\run.ps1
# Or: python main.py
```

**Manual Install (if not using setup.ps1)**

```powershell
pip install -r requirements.txt
playwright install
```

`requirements.txt` pins: `playwright>=1.40.0`, `pandas>=2.0.0`, `python-dotenv>=1.0.0`, `beautifulsoup4>=4.12.0`, `rich>=13.0.0`, `pypdf>=3.17.0`, `python-docx>=1.0.0`, `pdf2docx>=0.5.6`, `docx2pdf>=0.1.8`, `requests>=2.31.0`. The `playwright install` step downloads the Chromium build used for login and scraping.

**Configure `.env`** (copy from `.env.example`; never commit the real file):

```dotenv
LINKEDIN_EMAIL=
LINKEDIN_PASSWORD=
GMAIL_EMAIL=
GMAIL_APP_PASSWORD=
GEMINI_API_KEY=
GEMINI_MODEL=gemini-2.0-flash
OPENROUTER_API_KEY=
OPENROUTER_MODEL=meta-llama/llama-3.3-70b-instruct:free
GROQ_API_KEY=
GROQ_MODEL=llama-3.3-70b-versatile
```

Model variables above are locked defaults and can be overridden in `.env` without code changes.

> **Note:** At minimum, you need `GMAIL_EMAIL`, `GMAIL_APP_PASSWORD`, and at least one LLM key (`GEMINI_API_KEY` preferred). LinkedIn credentials (`LINKEDIN_EMAIL`, `LINKEDIN_PASSWORD`) are only required for scraping (Option 1/8).

---

## Daily Workflows

**First-time LinkedIn login** — once, and again whenever the session expires:

```powershell
python main.py   # select Option 2 → headful browser → complete login / 2FA / CAPTCHA by hand → session.json saved
```

Later runs reuse `session.json` headlessly; an expired session stops scraping before anything is written and prompts you to repeat Option 2.

**Interactive outreach** (single candidate): scrape → inspect the pending-records table → review each tailored resume → type `SEND` (exact uppercase) to dispatch → run follow-ups and IMAP reply sync from the menu. Anything other than `SEND` cancels — nothing leaves SMTP without it.

**Automated Batch Mode** — menu **Option 8**: choose Test (no sends) or Live, set the global daily limit, and the pipeline iterates every candidate in `client_config.py` (validate → scrape → filter already-contacted → customize → `SEND` gate → send → log), then syncs replies, sends due follow-ups, and regenerates the dashboard. Test Mode must pass for a candidate — and after any config or customizer change — before Live is authorized for them.

---

## Adding a Candidate & Custom Resume Hooks

1. Add the profile to `CLIENTS` in `client_config.py`: `name`, `email`, `phone`, `linkedin`, `location`, `relocation`, `work_auth`, `availability`, `experience`, `resume_candidates`.
2. Add targeting to `CANDIDATE_ROLES`: `primary_role`, `search_roles`, `exclusion_keywords`.
3. Place the base resume in `clients/` and list it in `resume_candidates` (DOCX preferred; PDF-only inputs are converted with `pdf2docx`). Originals stay read-only — all outputs go to `scratch/`.
4. Optional hook for custom tables/layouts: create `<candidate>_customizer.py` in the root (pattern: `safi_customizer.py`, `tanuja_customizer.py`) implementing

   ```python
   def apply_customization(docx_path: str, candidate_id: str, job_description: str) -> str: ...
   ```

   - `docx_path`: Path to the working DOCX copy in `scratch/`
   - `candidate_id`: Canonical candidate key (e.g., `"safi"`), matches `CLIENTS` keys
   - `job_description`: Raw JD text for contextual tailoring
   - **Returns:** Path to tailored output (`.pdf` in `scratch/` returned as-is; `.docx` compiled to PDF via locked Word COM)

   Register the hook in `client_config.py` via `CANDIDATE_SETTINGS["<candidate>"]["customizer_module"] = "<candidate>_customizer"`. The dispatch in `resume_customizer.py` runs the generic rewrite first, then the hook; a hook error falls back to the default pipeline on a pristine working copy.
5. Verify the candidate in **Test Mode** (see `docs/RUNBOOK.md`) and get Admin authorization before any Live send.

---

## Documentation

- **Operator Runbook & Troubleshooting:** `docs/RUNBOOK.md` — first-time setup, daily workflows, common Windows issues, and recovery procedures
- **Implementation Plan & Tasks:** `docs/10_Implementation_Plan.md`, `docs/11_Task_Breakdown.md`
- **Governance & Audits:** `docs/08_Governance_Rules.md`, `docs/09_Audits_and_QA.md`

---

## Safety, Governance & Data Notes

- **Word COM safety:** every `docx2pdf` conversion runs under the `lock_util.py` file mutex; a hung `WINWORD.EXE` is recovered with `taskkill /f /im winword.exe` inside the lock lifecycle only.
- **Anti-spam pacing:** minimum 3-second delay between SMTP sends, per-candidate and Option 8 global daily caps as hard stops, and at most one automated follow-up per thread (`followup_count == 0`, `replied == 0`, ≥ 7 days by default).
- **De-duplication:** no candidate is ever emailed to the same recruiter twice — `(recruiter_email, candidate)` is checked against `email_sent_history.csv` before every dispatch.
- **Schema safety:** both CSVs are checked at startup; missing columns are appended by runtime auto-migration with safe defaults and existing rows preserved. Editing CSVs in Excel while the app runs is prohibited (single-operator file).
- **Secrets stay local:** `.env`, `session.json`, `clients/`, `scratch/`, `recruiters.csv`, and `email_sent_history.csv` are gitignored and never logged. SMTP authenticates with a Google App Password over TLS (587 STARTTLS → 465 SSL); IMAP is read-only.
- **Truthfulness:** AI tailoring may rephrase and weave JD keywords (2–3× per project) but never invent roles, employers, dates, or skills — and the operator inspects every tailored PDF before approving dispatch.

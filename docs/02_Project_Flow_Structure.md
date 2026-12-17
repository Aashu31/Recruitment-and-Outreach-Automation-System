# Project & Flow Structure Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Cross-References

| Field | Detail |
|---|---|
| Document | `docs/02_Project_Flow_Structure.md` — Project & Flow Structure Specification |
| Baseline | [`docs/01_PRD.md`](01_PRD.md) — Product Requirements Document v1.0 |
| Version | 1.0 (aligned to PRD v1.0) |
| Date | 2026-12-17 |
| Platform | Windows 10/11 + Python 3.10+ + Licensed MS Word; local single-operator CLI application |

### 1.1 Purpose

This document maps the product requirements in [`docs/01_PRD.md`](01_PRD.md) to (a) the repository layout — exact filenames, directories, and each file's responsibility and read/write surface — and (b) the execution flows that connect those files at runtime: the end-to-end sequence, the `main.py` CLI/Operator workflows, and the detailed sub-system data flows for scraping, resume compilation, follow-ups, and reply sync.

Where this document and the PRD differ, the PRD governs product behavior (scope, FR-1…FR-8 acceptance criteria, NFRs); this document governs structure and flow. Neither document invents features beyond the other.

### 1.2 Requirement-to-Structure Map

| PRD Requirement | Repository Home | Flow Section in This Document |
|---|---|---|
| FR-1 LinkedIn Authentication & Session Persistence | `linkedin_login.py`, `session.json` | §4.1 First-Time Auth Flow; §3 step 2 |
| FR-2 Targeted Scraping & Email/URL Extraction | `linkedin_scraper.py`, `recruiters.csv` | §5.1; §3 steps 3–4 |
| FR-3 Strict Filtering (`is_usa_job`, `matches_strict_filter`) | `linkedin_scraper.py` filter stage, `recruiters.csv` classification | §5.1 final stage; §3 step 3 |
| FR-4 AI Resume Customization & PDF Conversion | `resume_customizer.py`, `lock_util.py`, `safi_customizer.py`, `tanuja_customizer.py`, `scratch/` | §5.2; §3 loop body |
| FR-5 Cold Outreach Dispatch & De-duplication | `gmail_sender.py`, `email_sent_history.csv`, `recruiters.csv` | §3 steps 5–9; §4.2–§4.3 |
| FR-6 Threaded Follow-Up Automation | `followup_sender.py`, `email_sent_history.csv` | §5.3; §4.4 |
| FR-7 IMAP Reply Detection & Sync | `imap_reply_detector.py`, `recruiters.csv`, `email_sent_history.csv` | §5.3; §3 step 10; §4.4 |
| FR-8 CLI Orchestration, Batch Mode & Analytics | `main.py`, `analytics.py`, `analytics_report.html`, `client_config.py` | §4 (all flows); §3 |

### 1.3 Verified-On-Disk Note

At the time of writing, only `docs/01_PRD.md`, `TEAM_MEMORY.md`, and `PROJECT_STATE.md` exist in the repository. Every other path in §2 is the specified v1.0 layout to be created by implementation — file names and responsibilities below are contracts, not claims of existing code.

---

## 2. Repository Directory & File Layout

### 2.1 ASCII Directory Tree

```text
Recruitment and Outreach/
|
|-- main.py                        # CLI entry point: interactive menu + Option 8 Automated Batch Mode (FR-8)
|-- client_config.py               # Per-candidate registry: roles, resume paths, limits, follow-up interval (FR-8)
|-- linkedin_login.py              # Headful LinkedIn login; writes session.json (FR-1)
|-- linkedin_scraper.py            # Playwright Chromium scraping, clipboard URL interceptor, filters (FR-2, FR-3)
|-- resume_customizer.py           # LLM tailoring (Gemini/Groq/OpenRouter) + DOCX run-level rewrite + PDF export (FR-4)
|-- lock_util.py                   # Word COM mutex + hung WINWORD.EXE recovery (FR-4, NFR-R3/R4)
|-- safi_customizer.py             # Client-specific hook: candidate "Safi" resume adjustments (FR-4)
|-- tanuja_customizer.py           # Client-specific hook: candidate "Tanuja" resume adjustments (FR-4)
|-- gmail_sender.py                # Gmail SMTP STARTTLS/SSL dispatch, JD hooks, de-duplication (FR-5)
|-- followup_sender.py             # Threaded follow-ups: In-Reply-To / References, "Re: " subject (FR-6)
|-- imap_reply_detector.py         # IMAP SSL read-only reply scan; sets replied=1 (FR-7)
|-- analytics.py                   # Funnel aggregation -> analytics_report.html (FR-8)
|
|-- .env                           # Secrets: Gmail App Password, Gemini/Groq/OpenRouter keys (never logged)
|-- requirements.txt               # Python 3.10+ dependencies (Playwright, docx2pdf, pdf2docx, python-docx, ...)
|-- session.json                   # Persisted LinkedIn storage state; local-only, credential-equivalent (FR-1)
|-- recruiters.csv                 # Flat DB: lead pipeline state (pending/filtered/sent, replied, followup_count)
|-- email_sent_history.csv         # Flat DB: append-only send ledger + de-duplication source (FR-5)
|-- analytics_report.html          # Dark-themed per-candidate funnel report (FR-8)
|
|-- clients/                       # Candidate base resumes & templates (inputs, read-only at runtime)
|   |-- <candidate>_resume.pdf     # Base resume as PDF (converted via pdf2docx when DOCX is needed, FR-4)
|   |-- <candidate>_resume.docx    # Base resume as DOCX (preferred working source, run-level preserved)
|   `-- ...                        # Additional per-candidate templates referenced from client_config.py
|
|-- scratch/                       # Temporary tailored DOCX/PDF conversions (timestamped, sanitized filenames)
|   |-- <candidate>_<recruiter>_<timestamp>.docx   # Tailored working DOCX (run-level XML preserved)
|   `-- <candidate>_<recruiter>_<timestamp>.pdf    # Word COM PDF export attached to the email (FR-4)
|
|-- docs/                          # Specifications
|   |-- 01_PRD.md                  # Product Requirements Document v1.0 (baseline)
|   `-- 02_Project_Flow_Structure.md  # This document: repository layout + execution flows
|
|-- TEAM_MEMORY.md                 # Shared team handoff log (process file, not runtime code)
`-- PROJECT_STATE.md               # Project state / locked decisions (process file, not runtime code)
```

The extensible `*_customizer.py` pattern: one hook module per candidate-specific adjustment set, named `<candidate>_customizer.py` (current instances: `safi_customizer.py`, `tanuja_customizer.py`). `resume_customizer.py` discovers and invokes the hook registered for the active candidate in `client_config.py` after the generic LLM rewrite, without breaking run-level style preservation (PRD FR-4.3).

### 2.2 File & Directory Summary

| File / Directory | Layer / Role | Primary Responsibility | Reads | Writes |
|---|---|---|---|---|
| `main.py` | Entry point / Orchestration (FR-8) | Interactive CLI menu, Option 8 Automated Batch Mode, Test/Live switch, CSV header auto-migration at startup, `"SEND"` gate prompting | `client_config.py`, `.env`, `session.json`, `recruiters.csv`, `email_sent_history.csv` | `recruiters.csv`, `email_sent_history.csv` (via downstream modules), `analytics_report.html` (via `analytics.py`) |
| `client_config.py` | Configuration | Registered-candidate registry: target roles/criteria, base resume paths in `clients/`, Admin BCC, candidate CC, daily send limit, follow-up interval X days (default 7), customizer hook mapping | — (imported as data) | — (hand-edited by Admin/Team Lead only) |
| `linkedin_login.py` | Auth (FR-1) | Headful Playwright Chromium login (incl. 2FA/CAPTCHA assistance), session-validity check, expiry detection | `.env` (if used), `session.json` (validation) | `session.json` |
| `linkedin_scraper.py` | Acquisition + Filtering (FR-2, FR-3) | Query building (`geoUrn=103644278`, last 24h), 6 scrolls + "See more", three-dots clipboard URL interceptor, `mailto:`/regex email extraction, `is_usa_job`, `matches_strict_filter` | `session.json`, `client_config.py` (criteria) | `recruiters.csv` (leads + classification/reason) |
| `resume_customizer.py` | Tailoring (FR-4) | `customize_resume()`: base resume load (+ `pdf2docx` conversion if PDF-only), section extraction, Gemini/Groq/OpenRouter JSON rewrite, run-level XML style preservation, client hook invocation, `docx2pdf` export | `clients/` base resumes, JD text from `recruiters.csv`, `client_config.py`, `.env` (LLM keys) | `scratch/*.docx`, `scratch/*.pdf` (timestamped, sanitized) |
| `lock_util.py` | Infrastructure (FR-4, NFR-R3/R4) | Named mutex serializing all Word COM conversions; hung `WINWORD.EXE` recovery (`taskkill /f /im winword.exe`, lock release) | Process/lock state | Lock state; terminates stale `WINWORD.EXE` |
| `safi_customizer.py` | Client hook (FR-4) | Candidate-specific post-LLM adjustments for Safi (wording/sections), inside the style-preservation contract | Tailored DOCX working copy in `scratch/`, `client_config.py` | Tailored DOCX working copy in `scratch/` |
| `tanuja_customizer.py` | Client hook (FR-4) | Candidate-specific post-LLM adjustments for Tanuja, inside the style-preservation contract | Tailored DOCX working copy in `scratch/`, `client_config.py` | Tailored DOCX working copy in `scratch/` |
| `gmail_sender.py` | Dispatch (FR-5) | SMTP STARTTLS 587 → SSL 465 fallback, JD keyword hooks in subject/body, PDF attachment, CC candidate / BCC Admin, ≥3s delay, daily-limit enforcement, `customize_resume()` loop, send-event recording | `recruiters.csv` (pending), `email_sent_history.csv` (de-dup check), `scratch/*.pdf`, `client_config.py`, `.env` (App Password) | `email_sent_history.csv` (append send/skip events), `recruiters.csv` (state → `sent`) |
| `followup_sender.py` | Follow-up dispatch (FR-6) | Eligibility filter on sent/unreplied/aged threads, OpenRouter follow-up pitch, threaded send (`In-Reply-To`/`References`, `"Re: "` subject) | `recruiters.csv`, `email_sent_history.csv`, `client_config.py`, `.env` | `email_sent_history.csv` (follow-up events), `recruiters.csv` (`followup_count`) |
| `imap_reply_detector.py` | Reply sync (FR-7) | `check_replies()`: IMAP SSL read-only scan (`SINCE DD-Mon-YYYY`, batch fetch of 100), thread correlation, `replied=1` marking | Gmail inbox (IMAP read-only), `email_sent_history.csv`, `recruiters.csv`, `.env` | `recruiters.csv` (`replied=1`), `email_sent_history.csv` (reply linkage) |
| `analytics.py` | Reporting (FR-8) | Per-candidate funnel aggregation (scraped/filtered/tailored/sent/followed-up/replied, reply rate) | `recruiters.csv`, `email_sent_history.csv` | `analytics_report.html` |
| `.env` | Secrets (NFR-SEC1/SEC4) | Gmail App Password; Gemini/Groq/OpenRouter API keys | — (loaded by modules at runtime) | — (hand-edited by Operator/Admin only; never logged) |
| `requirements.txt` | Dependencies | Pinned Python 3.10+ packages: Playwright, `docx2pdf`, `pdf2docx`, `python-docx`, LLM/SMTP/IMAP support libraries | — (read by `pip install`) | — (hand-edited only) |
| `session.json` | State (FR-1) | Persisted LinkedIn browser storage state for headless reuse; local-only, credential-equivalent | `linkedin_login.py`, `linkedin_scraper.py`, `main.py` | `linkedin_login.py` |
| `recruiters.csv` | Flat DB — pipeline state | One row per (candidate, lead): post URL, email, JD, filter classification + reason, status (`pending`/`filtered`/`sent`), `replied`, `followup_count`, timestamps | `main.py`, `linkedin_scraper.py`, `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`, `analytics.py` | `linkedin_scraper.py`, `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`, `main.py` (header auto-migration) |
| `email_sent_history.csv` | Flat DB — send ledger | Append-only record of every cold send, follow-up, skip, and reply linkage (`Message-ID`, `In-Reply-To`, `References`); de-duplication source of truth | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`, `analytics.py`, `main.py` | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` (append-only), `main.py` (header auto-migration) |
| `analytics_report.html` | Report output (FR-8) | Self-contained dark-themed funnel dashboard; refreshed at the end of every completed run | Operator / Admin (browser) | `analytics.py` |
| `clients/` | Input assets | Candidate base resumes (PDF/DOCX) and templates referenced by `client_config.py` | `resume_customizer.py` | Operator/Admin (manual placement only; runtime code never writes here) |
| `scratch/` | Working area | Temporary tailored DOCX + timestamped Word COM PDF outputs; PDFs built here are the attachments sent by `gmail_sender.py` | `gmail_sender.py` (attachment), `safi_customizer.py`, `tanuja_customizer.py` | `resume_customizer.py`, client hooks |
| `docs/` | Specifications | `01_PRD.md` (product baseline) and `02_Project_Flow_Structure.md` (this document) | All skills/agents | Document Manager Team |

---

## 3. End-to-End System Sequence Diagram (Mermaid)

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

Reading notes:

- Step 5→6 is the FR-2/FR-3 pair: `linkedin_scraper.py` scrapes with `session.json`, applies `is_usa_job` and `matches_strict_filter`, and persists outcomes to `recruiters.csv` before anything is presented for review.
- Step 9 is the PRD `"SEND"` gate (FR-5.1, NFR-S4): no record reaches `gmail_sender.py` without the Operator typing `"SEND"`.
- The loop body is FR-4 + FR-5 per record: `customize_resume()` → Word COM lock PDF export (`lock_util.py`) → JD keyword hook → SMTP send with CC/BCC → send event appended to `email_sent_history.csv`.
- `check_replies()` runs **before** follow-up selection in the same run (PRD FR-7.4), so a detected reply (`replied=1`) suppresses that thread's follow-up.

---

## 4. CLI Menu & Operator Workflow (`main.py`)

`main.py` is the only entry point. At startup it auto-migrates CSV headers (FR-8.4), loads `.env` and `client_config.py`, and presents the interactive menu. Test Mode vs Live Mode is explicit before any dispatch (FR-8.5; PRD NFR-S3).

### 4.1 First-Time Auth Flow — Option 2: Setup/Test LinkedIn Login Session

| Step | Actor / Module | Action |
|---|---|---|
| 1 | Operator → `main.py` | Select **Option 2 (Setup/Test LinkedIn Login Session)** |
| 2 | `linkedin_login.py` | Launch Playwright Chromium **headful** (visible browser) |
| 3 | Operator | Complete LinkedIn login interactively, including any 2FA / CAPTCHA challenge LinkedIn presents |
| 4 | `linkedin_login.py` | Verify authenticated state, then save storage state to `session.json` |
| 5 | `linkedin_scraper.py` / `main.py` | All later runs load `session.json` and reuse it **headless**; validity is re-checked before each scrape (FR-1.2) |
| 6 | — | If the session expires or is corrupt, scraping aborts gracefully and the Operator is prompted to re-run Option 2 (FR-1.3) — no partial records are written |

### 4.2 Single-Candidate Pipeline Flow

| Step | Module | Action |
|---|---|---|
| 1 | Operator → `main.py` | Select candidate (from `client_config.py`) and target role criteria |
| 2 | `linkedin_scraper.py` | Headless USA-based scrape with `session.json` (`geoUrn=103644278`, last 24h) → strict filter (`is_usa_job`, `matches_strict_filter`) → leads + classifications saved to `recruiters.csv` |
| 3 | Operator | Inspect pending records in `recruiters.csv` / the CLI review list (JD, recruiter email, post URL) |
| 4 | Operator → `main.py` | Type `"SEND"` to approve outreach for the reviewed record(s); any other input skips them — nothing sends without it |
| 5 | `resume_customizer.py` | `customize_resume()` per approved record: LLM rewrite (Gemini → Groq → OpenRouter), run-level style preservation, client hook (`safi_customizer.py` / `tanuja_customizer.py` as applicable), Word COM PDF export under `lock_util.py` → `scratch/` |
| 6 | `gmail_sender.py` | SMTP connect (587 STARTTLS → 465 SSL fallback), de-duplicate against `email_sent_history.csv`, build JD keyword hooks, send with tailored PDF attached, candidate CC + Admin BCC, ≥3s delay, daily-limit check; append send event and mark record `sent` |
| 7 | `imap_reply_detector.py` | `check_replies()` IMAP scan; matching threads marked `replied=1` (suppresses later follow-ups) |

### 4.3 Automated Batch Mode Flow — Option 8

| Step | Module | Action |
|---|---|---|
| 1 | Operator → `main.py` | Select **Option 8 (Automated Batch Mode)** |
| 2 | `main.py` | Select **Test/Live mode** and the **global daily limit** for the batch (per-candidate limits in `client_config.py` still apply) |
| 3 | `main.py` / `linkedin_login.py` | Initialize the LinkedIn session **once** (validate `session.json`); an invalid session aborts the batch before any candidate runs |
| 4 | `main.py` | Iterate **all candidates** registered in `client_config.py` |
| 5 | `main.py` (per candidate) | Validate candidate config and base resume in `clients/`; a validation failure is logged and that candidate is skipped without aborting the batch (NFR-R5) |
| 6 | `linkedin_scraper.py` | Headless scrape for the candidate's criteria → strict filter → **filter out already-contacted recipients** (de-duplication vs `email_sent_history.csv`) → save to `recruiters.csv` |
| 7 | `resume_customizer.py` | `customize_resume()` for each surviving lead (LLM fallback chain, client hook, locked Word COM PDF in `scratch/`) |
| 8 | `main.py` / `gmail_sender.py` | Operator passes the `"SEND"` gate for the batch; sender dispatches with JD hooks, CC/BCC, ≥3s delay, daily limits; every send/skip is appended to `email_sent_history.csv` |
| 9 | `imap_reply_detector.py` | `check_replies()` sync (runs before follow-up selection, FR-7.4) |
| 10 | `followup_sender.py` | Threaded follow-ups for eligible threads (see §4.4 / §5.3) |
| 11 | `analytics.py` | Regenerate `analytics_report.html`; print the batch summary |

In Test Mode, steps 6–11 execute fully with draft rendering instead of dispatch: 0 emails are sent and every suppressed send is logged (PRD AC-8.4). Option 8 never bypasses the `"SEND"` gate (PRD O-5, NFR-S4).

### 4.4 Standalone Maintenance Flows

| Flow | Entry | Steps |
|---|---|---|
| Follow-ups | `main.py` menu → `followup_sender.py` | Read `recruiters.csv`/`email_sent_history.csv`; select eligibility (`sent`, `followup_count == 0`, `replied == 0`, age ≥ X days, default 7); generate OpenRouter follow-up pitch; send threaded (`In-Reply-To`/`References`, `"Re: "` subject) via the same SMTP path and limits as FR-5; append follow-up events and increment `followup_count` |
| Reply Sync | `main.py` menu → `imap_reply_detector.py` | `check_replies()`: IMAP SSL read-only connection; `SINCE DD-Mon-YYYY` search; batch fetch of most recent 100 messages; correlate to sent threads; set `replied=1`; report newly detected replies. IMAP failure is logged and state is left unchanged |
| Dashboard export | `main.py` menu → `analytics.py` | Aggregate `recruiters.csv` + `email_sent_history.csv` per candidate (scraped/filtered/tailored/sent/followed-up/replied, reply rate) → write dark-themed `analytics_report.html` |

---

## 5. Detailed Sub-System Data Flow Breakdowns

### 5.1 LinkedIn Scraping & Three-Dots Clipboard URL Interceptor Flow

Owner: `linkedin_scraper.py` (FR-2, FR-3). Inputs: `session.json`, candidate criteria from `client_config.py`. Output: classified rows in `recruiters.csv`.

```mermaid
flowchart TD
    A["Build query from candidate criteria in client_config.py"] --> B["Apply filters: geoUrn=103644278 (USA), last 24 hours"]
    B --> C["Load session.json in headless Playwright Chromium"]
    C --> D["Scroll results 6 times, clicking See more between scrolls"]
    D --> E["For each post card: scroll card to center"]
    E --> F["Open the three-dots menu on the card"]
    F --> G["Click Copy link"]
    G --> H["Read OS clipboard and sanitize the post URL"]
    H --> I["Expand post text and extract email via mailto: link or email regex"]
    I --> J{"is_usa_job(post)?"}
    J -- "No" --> K["Classify filtered (non-US) in recruiters.csv"]
    J -- "Yes" --> L{"matches_strict_filter(post, candidate)?"}
    L -- "No: W2-only / full-time / bench / domain mismatch" --> M["Classify filtered with reason in recruiters.csv"]
    L -- "Yes" --> N["Persist lead as pending in recruiters.csv (post URL, email, JD)"]
```

Numbered flow:

1. **Query building** — C2C-oriented keywords from the candidate's `client_config.py` entry, with `geoUrn=103644278` and the last-24-hours date filter applied to the LinkedIn search URL (PRD FR-2.2).
2. **Session load** — headless Chromium reuses `session.json`; an expired session aborts before scraping (FR-1.3).
3. **Result harvesting** — 6 scrolls with "See more" expansion between scrolls to load the fresh-post set.
4. **Per-card URL capture** — scroll the card to centre, open its three-dots menu, click "Copy link", read and sanitize the clipboard value into the canonical post URL. Anchor-href scraping is deliberately not used; the clipboard is the source of truth for the URL (PRD FR-2.3).
5. **Email extraction** — expand the post text; extract the recruiter address from a `mailto:` link when present, otherwise by email regex over the post body. Posts with no extractable email are persisted with the email marked missing and are never eligible for sending (FR-2.4).
6. **Strict classification** — `is_usa_job` first (non-US → `filtered`), then `matches_strict_filter` (W2-only / full-time-only / bench-marketing / domain mismatch vs the candidate's criteria → `filtered` + reason). Only passing leads enter the `pending` review queue (FR-3).

### 5.2 Resume Customization & Word COM Compilation Flow

Owner: `resume_customizer.py` + `lock_util.py` + client hooks (FR-4). Inputs: base resume in `clients/`, JD text. Output: tailored DOCX + timestamped PDF in `scratch/`.

```mermaid
flowchart TD
    A["Load candidate base resume from clients/ via client_config.py"] --> B{"Base resume is PDF only?"}
    B -- "Yes" --> C["Convert PDF to DOCX with pdf2docx"]
    B -- "No" --> D["Use base DOCX directly"]
    C --> D
    D --> E["Extract sections and runs from the DOCX"]
    E --> F["Gemini rewrite: JD-targeted JSON edits"]
    F --> G{"Gemini succeeded?"}
    G -- "No" --> H["Groq rewrite, then OpenRouter rewrite (fallback chain)"]
    H --> I["Apply JSON rewrites at run level (XML style preservation)"]
    G -- "Yes" --> I
    I --> J["Run candidate hook: safi_customizer.py / tanuja_customizer.py"]
    J --> K["Acquire lock_util.py mutex"]
    K --> L{"Hung WINWORD.EXE detected?"}
    L -- "Yes" --> M["taskkill /f /im winword.exe and release stale lock"]
    M --> N["docx2pdf export via MS Word COM"]
    L -- "No" --> N
    N --> O["Write timestamped, sanitized DOCX and PDF to scratch/"]
    O --> P["Release lock_util.py mutex and link outputs to the recruiters.csv record"]
```

Numbered flow:

1. **Source load** — the base resume path comes from `client_config.py`; preferred source is DOCX in `clients/`.
2. **PDF→DOCX conversion (only when needed)** — if the candidate's base resume exists only as PDF, `pdf2docx` converts it to a working DOCX first. DOCX-native resumes skip this step.
3. **Section extraction** — the DOCX is parsed into sections/runs so edits can be targeted without touching untouched formatting.
4. **LLM JSON rewrite** — the JD + extracted sections go to Gemini with instructions to return targeted JSON edits (never a rebuilt document); on provider failure/quota error the call falls back Groq → OpenRouter (FR-4.1).
5. **Run-level XML style preservation** — JSON edits are applied onto existing DOCX runs: font, size, bold/italic, styles, tables, and layout are preserved; only the targeted run text changes (FR-4.2).
6. **Client hook** — the candidate's `*_customizer.py` hook (`safi_customizer.py` / `tanuja_customizer.py`) applies candidate-specific adjustments inside the same preservation contract (FR-4.3).
7. **Locked Word COM compilation** — `lock_util.py` mutex serializes conversion; if a hung `WINWORD.EXE` from a crashed run is detected, `taskkill /f /im winword.exe` clears it and the stale lock is released (NFR-R3/R4), then `docx2pdf` exports the PDF through MS Word COM.
8. **Outputs** — timestamped, non-ASCII-sanitized DOCX and PDF are written to `scratch/` and linked to the `recruiters.csv` record before dispatch (FR-4.5/FR-4.6).

### 5.3 Follow-Up & IMAP Reply Sync Loop

Owners: `followup_sender.py` (FR-6) and `imap_reply_detector.py` (FR-7). The loop always runs reply-sync **first**, then follow-up selection (PRD FR-7.4). State lives in `recruiters.csv` (`sent` status, `replied`, `followup_count`) and `email_sent_history.csv` (thread `Message-ID` chain).

```mermaid
flowchart TD
    A["Start follow-up / reply-sync cycle"] --> B["IMAP SSL connect (read-only, .env App Password)"]
    B --> C["Search INBOX SINCE DD-Mon-YYYY and fetch latest 100 messages"]
    C --> D{"Reply matches a sent thread?"}
    D -- "Yes" --> E["Set replied=1 on the recruiters.csv record"]
    E --> F["Thread is now ineligible for follow-up"]
    D -- "No" --> G["No state change"]
    F --> H["Select follow-up candidates from recruiters.csv"]
    G --> H
    H --> I{"sent AND followup_count == 0 AND replied == 0 AND age >= X days?"}
    I -- "No" --> J["Skip record"]
    I -- "Yes" --> K["Generate follow-up pitch via OpenRouter"]
    K --> L["Build threaded email: In-Reply-To / References + Re: subject"]
    L --> M["SMTP send (587 STARTTLS, 465 SSL fallback; CC candidate, BCC Admin, >=3s delay)"]
    M --> N["Append follow-up to email_sent_history.csv and increment followup_count"]
    J --> O["Cycle complete"]
    N --> O
```

Numbered flow:

1. **IMAP reply scan (sync first)** — `imap_reply_detector.py` connects over IMAP SSL (read-only), searches `SINCE DD-Mon-YYYY` (covering the oldest still-follow-up-eligible send), and batch-fetches the most recent 100 messages.
2. **Reply correlation** — each inbox reply is matched to a sent thread via `In-Reply-To`/`References`/subject-recipient correlation against `email_sent_history.csv`; matches set `replied=1` on the `recruiters.csv` record (FR-7.2/FR-7.3).
3. **Eligibility filter** — follow-up candidates must satisfy **all** of: status `sent`, `followup_count == 0`, `replied == 0`, and age ≥ X days (X from `client_config.py`, default 7). Replied threads are excluded by construction (FR-6.1, AC-6.3).
4. **Pitch generation** — `followup_sender.py` generates the follow-up body via OpenRouter, referencing the original application and its tailored resume.
5. **Threaded send** — the follow-up sets `In-Reply-To` to the original `Message-ID`, `References` to the thread chain, and subject `"Re: <original subject>"`, then sends via the FR-5 SMTP path (candidate CC, Admin BCC, ≥3s delay, daily limits). The original tailored PDF from `scratch/` is re-attached unless config says otherwise (FR-6.4).
6. **Bookkeeping** — the follow-up is appended to `email_sent_history.csv` linked to the original send, and `followup_count` is incremented, so each thread receives at most one follow-up per cycle (FR-6.5).

---

## 6. Component Dependency Matrix

Each row lists the downstream modules the component calls/imports and the external services or state files it touches. `main.py` is the only orchestrator; no module calls `main.py`.

| Module | Calls / Imports (downstream modules) | External Services | Reads | Writes |
|---|---|---|---|---|
| `main.py` | `linkedin_login.py`, `linkedin_scraper.py`, `resume_customizer.py`, `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`, `analytics.py`, `client_config.py` | — (delegates all I/O) | `client_config.py`, `.env`, `session.json`, `recruiters.csv`, `email_sent_history.csv` | `recruiters.csv`, `email_sent_history.csv` (header auto-migration only) |
| `client_config.py` | — (pure configuration data) | — | — | — |
| `linkedin_login.py` | Playwright (Chromium launch) | LinkedIn (login, 2FA/CAPTCHA pages) | `session.json` (validation) | `session.json` |
| `linkedin_scraper.py` | Playwright (headless Chromium), `is_usa_job`, `matches_strict_filter`; OS clipboard read for the three-dots interceptor | LinkedIn (search results, post pages) | `session.json`, `client_config.py` | `recruiters.csv` |
| `resume_customizer.py` | `lock_util.py`, `safi_customizer.py`, `tanuja_customizer.py` (per-candidate hook), `docx2pdf`, `pdf2docx`, `python-docx` | Gemini → Groq → OpenRouter (LLM rewrite); MS Word COM via `docx2pdf` | `clients/` base resumes, JD rows from `recruiters.csv`, `client_config.py`, `.env` (LLM keys) | `scratch/*.docx`, `scratch/*.pdf` |
| `lock_util.py` | OS process control (`taskkill /f /im winword.exe`), named mutex | MS Word (`WINWORD.EXE`) process/lock state | Word process state | Lock state (acquire/release) |
| `safi_customizer.py` | `python-docx` (run-level edits) | — | `scratch/` tailored DOCX (invoked by `resume_customizer.py`) | `scratch/` tailored DOCX |
| `tanuja_customizer.py` | `python-docx` (run-level edits) | — | `scratch/` tailored DOCX (invoked by `resume_customizer.py`) | `scratch/` tailored DOCX |
| `gmail_sender.py` | `resume_customizer.py` (`customize_resume()`), `lock_util.py` (indirectly, via customizer) | Gmail SMTP (STARTTLS 587 → SSL 465 fallback) | `recruiters.csv`, `email_sent_history.csv`, `scratch/*.pdf`, `client_config.py`, `.env` (App Password) | `email_sent_history.csv`, `recruiters.csv` |
| `followup_sender.py` | `gmail_sender.py` SMTP path (shared dispatch conventions) | Gmail SMTP; OpenRouter (follow-up pitch) | `recruiters.csv`, `email_sent_history.csv`, `client_config.py`, `.env` | `email_sent_history.csv`, `recruiters.csv` (`followup_count`) |
| `imap_reply_detector.py` | — (leaf module; called only by `main.py`) | Gmail IMAP SSL (read-only) | Gmail inbox, `email_sent_history.csv`, `recruiters.csv`, `.env` | `recruiters.csv` (`replied=1`), `email_sent_history.csv` |
| `analytics.py` | — (leaf module; called only by `main.py`) | — | `recruiters.csv`, `email_sent_history.csv` | `analytics_report.html` |

### 6.1 External Dependency Summary

| External Service | Used By | Purpose | Fallback (per PRD) |
|---|---|---|---|
| Playwright Chromium | `linkedin_login.py`, `linkedin_scraper.py` | Headful login (Option 2) and headless scraping with `session.json` reuse | Expired session → abort + prompt re-login (FR-1.3); DOM-breakage → per-post logged failure, batch continues (NFR-R5) |
| Gemini | `resume_customizer.py` | Primary JD-targeted resume rewrite (JSON edits) | Groq → OpenRouter (FR-4.1) |
| Groq | `resume_customizer.py` | Secondary resume-rewrite provider | OpenRouter |
| OpenRouter | `resume_customizer.py`, `followup_sender.py` | Final resume-rewrite fallback; follow-up pitch generation | Record/thread stays pending for a later run |
| Gmail SMTP | `gmail_sender.py`, `followup_sender.py` | Cold outreach and threaded follow-up dispatch (CC/BCC, PDF attachment) | STARTTLS 587 → SSL 465 (FR-5.2) |
| Gmail IMAP SSL | `imap_reply_detector.py` | Read-only reply detection (`SINCE DD-Mon-YYYY`, batch of 100) | Failure logged; state unchanged; run continues (AC-7.3) |
| MS Word COM (`docx2pdf`) | `resume_customizer.py` via `lock_util.py` | DOCX → PDF export with run-level formatting intact | `lock_util.py` mutex + `taskkill /f /im winword.exe` hung-process recovery (NFR-R3/R4) |
| OS clipboard | `linkedin_scraper.py` | Three-dots "Copy link" post-URL capture | Per-post failure logged; lead retained without URL, not sent |

---

*End of Project & Flow Structure v1.0 — `docs/02_Project_Flow_Structure.md` (baseline: `docs/01_PRD.md`)*

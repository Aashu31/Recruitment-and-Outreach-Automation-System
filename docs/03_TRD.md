# Technical Requirements Document (TRD)

## Recruitment and Outreach Automation System

### LinkedIn & Gmail Automation System for US Corp-to-Corp (C2C) Contract Roles

---

## 1. Document Control & System Stack Overview

| Field | Detail |
|---|---|
| Document | `docs/03_TRD.md` — Technical Requirements Document (TRD) |
| Version | 1.0 (aligned to PRD v1.0 and Project & Flow Structure v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md); [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) |
| Target OS | Windows 10/11 with licensed Microsoft Word installed — required for COM automation via `docx2pdf` |
| Runtime | Python 3.10+ |
| Architectural Paradigm | CLI-driven local pipeline with flat CSV state; single-operator execution on one Windows host; no server, no database service, no web UI |
| Entry Point | `main.py` (interactive CLI menu + Option 8 Automated Batch Mode) |

### 1.1 System Stack at a Glance

| Layer | Technology | Where It Runs / Owner Module |
|---|---|---|
| CLI & orchestration | Python 3.10+ stdlib + `rich` terminal rendering | `main.py` |
| Configuration & secrets | `client_config.py` (candidate registry), `.env` loaded via `python-dotenv` | All modules |
| Browser automation | Playwright (Chromium), headful login → headless reuse via `session.json` | `linkedin_login.py`, `linkedin_scraper.py` |
| DOM parsing | BeautifulSoup4 (`bs4`) over post HTML / text nodes | `linkedin_scraper.py` |
| Document processing | `pdf2docx` (PDF→DOCX), `python-docx` (run-level XML rewrite), `pypdf` (PDF text/metadata reads) | `resume_customizer.py` |
| PDF compilation | `docx2pdf` over MS Word COM, serialized by file-based mutex in `lock_util.py` | `resume_customizer.py`, `lock_util.py` |
| LLM tailoring & copy | Gemini (primary) → Groq → OpenRouter (fallback chain); OpenRouter also drafts follow-up pitches | `resume_customizer.py`, `followup_sender.py` |
| HTTP clients for LLMs | `requests` | `resume_customizer.py`, `followup_sender.py` |
| Mail transport | Gmail SMTP (`smtplib`: STARTTLS 587 → SSL 465) and Gmail IMAP SSL (`imaplib`: 993, read-only) | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` |
| State store | Flat CSV files managed with `pandas` + stdlib `csv` semantics: `recruiters.csv`, `email_sent_history.csv` | All state-touching modules |
| Reporting | Self-contained dark-themed `analytics_report.html` generated locally | `analytics.py` |

### 1.2 Architectural Rules (locked)

- `main.py` is the sole orchestrator; it delegates all I/O to downstream modules and no module calls back into `main.py` (docs/02 §6).
- All persistent state is flat CSV on the local disk — `recruiters.csv` (pipeline) and `email_sent_history.csv` (append-only send ledger). There is no database server and no concurrent-writer support; execution is single-operator (PRD A-1).
- No email is dispatched without the Operator typing `"SEND"` (PRD FR-5.1, NFR-S4), including in Option 8 batch mode.
- Word COM access is exclusive: every DOCX→PDF conversion is serialized through the `lock_util.py` file-based mutex (PRD NFR-R4).

---

## 2. Runtime Environment & Dependencies (`requirements.txt` & `.env`)

### 2.1 `requirements.txt` — Required Python Packages

Exact minimum versions (Python 3.10+):

```text
playwright>=1.40.0
pandas>=2.0.0
python-dotenv>=1.0.0
beautifulsoup4>=4.12.0
rich>=13.0.0
pypdf>=3.17.0
python-docx>=1.0.0
pdf2docx>=0.5.6
docx2pdf>=0.1.8
requests>=2.31.0
```

| Package | Floor Version | Used By | Purpose in This System |
|---|---|---|---|
| `playwright` | `>=1.40.0` | `linkedin_login.py`, `linkedin_scraper.py` | Chromium launch (headful login, headless scrape), clipboard evaluation, storage-state persistence to `session.json` |
| `pandas` | `>=2.0.0` | `main.py`, `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`, `analytics.py` | CSV read/write, header auto-migration support, eligibility filtering, funnel aggregation |
| `python-dotenv` | `>=1.0.0` | All config-reading modules | Loads `.env` into the process environment at startup; secrets are never hard-coded (PRD NFR-SEC1/SEC4) |
| `beautifulsoup4` | `>=4.12.0` | `linkedin_scraper.py` | Parses post HTML and whitespace-separated text nodes for email/profile extraction |
| `rich` | `>=13.0.0` | `main.py` | Interactive terminal menu, pending-record review tables, progress and error rendering |
| `pypdf` | `>=3.17.0` | `resume_customizer.py` | Reads PDF base resumes (text/metadata) when the candidate input is PDF |
| `python-docx` | `>=1.0.0` | `resume_customizer.py`, `*_customizer.py` | Opens DOCX, walks paragraphs/tables/runs, applies run-level XML rewrites preserving formatting |
| `pdf2docx` | `>=0.5.6` | `resume_customizer.py` | Converts a PDF-only base resume to a working DOCX before tailoring (§4.1) |
| `docx2pdf` | `>=0.1.8` | `resume_customizer.py` (guarded by `lock_util.py`) | DOCX→PDF export through MS Word COM on Windows |
| `requests` | `>=2.31.0` | `resume_customizer.py`, `followup_sender.py` | HTTP calls to Gemini, Groq, and OpenRouter APIs |

**Post-install step (mandatory):** after `pip install -r requirements.txt`, run:

```text
playwright install
```

This downloads the Playwright-managed Chromium build used by both `linkedin_login.py` (headful) and `linkedin_scraper.py` (headless). The application never drives the Operator's personal Chrome profile; the automation browser is always the Playwright Chromium build with `session.json` storage state.

**System (non-Python) prerequisites:**

| Prerequisite | Why |
|---|---|
| Windows 10/11 | Word COM automation is Windows-only (PRD O-6, C-1) |
| Licensed Microsoft Word (`WINWORD.EXE` invocable by the Operator's account) | `docx2pdf` conversion; hung-process recovery assumes the account may terminate/relaunch it (PRD A-5) |
| Gmail account with App Password enabled | SMTP and IMAP auth via `GMAIL_APP_PASSWORD` (PRD C-5) |
| API keys for Gemini, Groq, OpenRouter | LLM tailoring and follow-up drafting (§2.2) |

### 2.2 `.env` Variables

Loaded once at startup via `python-dotenv`. Values are secrets: never logged, never written to CSVs or `analytics_report.html`, never committed.

| Variable | Required By | Purpose | Notes / Locked Default |
|---|---|---|---|
| `LINKEDIN_EMAIL` | `linkedin_login.py` | LinkedIn account identifier pre-filled at login | Operator-assisted login still handles 2FA/CAPTCHA interactively (§3.1) |
| `LINKEDIN_PASSWORD` | `linkedin_login.py` | LinkedIn account password for the headful login form | Used only in the headful flow; headless reuse reads `session.json`, not this variable |
| `GMAIL_EMAIL` | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` | Sending mailbox identity for SMTP auth and IMAP sync | Same mailbox receives replies (PRD A-4) |
| `GMAIL_APP_PASSWORD` | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` | Gmail App Password for SMTP (587/465) and IMAP SSL (993) | App Passwords only; OAuth is out of scope (PRD C-5) |
| `GEMINI_API_KEY` | `resume_customizer.py` | Gemini API credential (primary LLM) | — |
| `GEMINI_MODEL` | `resume_customizer.py` | Gemini model identifier | Default: `gemini-2.0-flash` |
| `GROQ_API_KEY` | `resume_customizer.py` | Groq API credential (first fallback LLM) | — |
| `GROQ_MODEL` | `resume_customizer.py` | Groq model identifier | Default: `llama-3.3-70b-versatile` |
| `OPENROUTER_API_KEY` | `resume_customizer.py`, `followup_sender.py` | OpenRouter API credential (final LLM fallback; follow-up pitch generator) | — |
| `OPENROUTER_MODEL` | `resume_customizer.py`, `followup_sender.py` | OpenRouter model identifier | Default: `meta-llama/llama-3.3-70b-instruct:free` |

Model variables are overridable via `.env` without code changes; the defaults above are the locked v1.0 values. The LLM fallback chain itself is fixed: Gemini → Groq → OpenRouter (§4.2).

---

## 3. Browser Automation & LinkedIn Scraper Technical Specs (`linkedin_login.py`, `linkedin_scraper.py`)

### 3.1 Headful Login & `session.json` Persistence (`linkedin_login.py`, FR-1)

1. Launch Playwright Chromium **headful** (visible window) — Option 2 in `main.py` ("Setup/Test LinkedIn Login Session").
2. Pre-fill `LINKEDIN_EMAIL` / `LINKEDIN_PASSWORD` from `.env`; the Operator completes any 2FA prompt or CAPTCHA challenge LinkedIn presents in the visible browser.
3. **Global-navigation detection:** the login is considered complete when LinkedIn's authenticated app shell (global navigation) loads after credential submission. Only then is the session persisted — `context.storage_state(...)` writes cookies + storage to `session.json` in the project root.
4. **Headless reuse:** every later run (`linkedin_scraper.py`, Option 8) loads `session.json` into a headless Chromium context and re-validates authentication before scraping. An expired/corrupt session aborts the run before any record is written and prompts the Operator to re-run Option 2 (PRD FR-1.3, AC-1.2).
5. `session.json` is local-only and credential-equivalent: never committed, emailed, or uploaded (PRD NFR-SEC3).

### 3.2 Search Query Construction & Result Harvesting (`linkedin_scraper.py`, FR-2)

**Query syntax** (role substituted per candidate from `CANDIDATE_ROLES` / `client_config.py` criteria):

```text
"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"
```

| Parameter | Locked Value | Effect |
|---|---|---|
| Date filter | Last 24 hours | Only posts from the last 24h are harvested (PRD FR-2.2) |
| Sort | Sort by date (most recent first) | Freshest recruiter posts are processed first |
| Geography | `geoUrn=103644278` | United States geo-targeting applied to the search URL |

**Scroll & expansion:** after loading results, the scraper performs **6 scroll iterations**, clicking the **"See more"** text-expansion control between scrolls so truncated post bodies (where emails live) are expanded before extraction.

### 3.3 Three-Dots Clipboard URL Interceptor (FR-2.3)

Post URLs are captured from the clipboard, never from anchor `href`s:

1. Scroll the post card into the centre of the viewport.
2. Click the card's control-menu button: `button[aria-label*='control menu for post']`.
3. Click the menu's **"Copy link"** item.
4. **Clear-then-read via `page.evaluate`:** first `navigator.clipboard.writeText('')` (empties the clipboard so a failed copy can never yield a stale URL from a previous card), then `navigator.clipboard.readText()`.
5. **Sanitize:** strip all query parameters from the copied URL, leaving the canonical post URL; an empty/whitespace read is a per-post failure (logged, batch continues — §7).

### 3.4 Email & Recruiter-Name Extraction (FR-2.4)

Applied to the expanded post body, in this order:

1. **`mailto:` first** — inspect anchor hrefs for `mailto:` links; the address after `mailto:` is the recruiter email.
2. **Regex over text nodes** — split the post text into whitespace-separated text nodes (BeautifulSoup4) and apply `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` to each node; first match wins.
3. **Profile name from `/in/` URL** — when the post links a LinkedIn profile (`/in/<slug>`), the recruiter display name is derived from the profile slug for use in greeting/copy.

Posts yielding no email are persisted to `recruiters.csv` with the email marked missing and are never eligible for dispatch (PRD AC-2.3 path).

### 3.5 Strict Filtering (`is_usa_job`, `matches_strict_filter`, FR-3)

Two-stage classification, persisted to `recruiters.csv` with a reason for every exclusion:

**Stage 1 — `is_usa_job(post)`:**

- Reject when the post matches any `NON_USA_INDICATORS` entry — e.g. `Pune`, `Noida`, `India`, `Canada` (indicator list is a module-level constant in `linkedin_scraper.py`).
- Accept when the post carries a US city/state signal (e.g. `Dallas, TX`) **or** an explicit US term (e.g. `USA`, `United States`, US state names appearing as the role location).

**Stage 2 — `matches_strict_filter(post, candidate)`:**

- C2C eligibility: exclude W2-only and full-time-only posts.
- Bench/consultant-marketing exclusion: reject posts carrying bench-marketing or consultant-hotlist phrasing (the same class of phrases excluded by the query's `-hotlist`, `-"available consultants"`, `-Bench` operators).
- Domain match: the post's role domain must match the candidate's target criteria (`CANDIDATE_ROLES` / `client_config.py`); on mismatch the lead is classified **`mismatched_role`** and filtered.
- Only leads passing both stages enter the `pending` review queue presented behind the `"SEND"` gate (PRD FR-3.3).

---

## 4. Document Processing, LLM Tailoring & COM Compilation Specs (`resume_customizer.py`, `lock_util.py`, `*_customizer.py`)

### 4.1 Source Resume Ingestion & Section Extraction (FR-4)

1. **Source selection:** the candidate's base resume path comes from `client_config.py` (`clients/`). DOCX is the preferred working source.
2. **PDF→DOCX conversion (PDF inputs only):** when the base resume exists only as PDF, `pdf2docx` converts it to a working DOCX in `scratch/` first. `pypdf` supports metadata/text reads around this step. DOCX-native resumes skip conversion entirely.
3. **Section extraction:** the DOCX is parsed (`python-docx`) into the three tailoring targets:
   - **Professional Summary** paragraph(s);
   - **Project / Experience paragraphs** (one logical block per project/role);
   - **Technical Skills** (skill tables and bullet lists, kept structurally intact).

### 4.2 LLM Fallback Chain (FR-4.1)

Fixed provider order, via `requests` calls configured from `.env`:

| Order | Provider | Model Variable | Locked Default Model |
|---|---|---|---|
| 1 (primary) | Gemini | `GEMINI_MODEL` | `gemini-2.0-flash` |
| 2 (fallback) | Groq | `GROQ_MODEL` | `llama-3.3-70b-versatile` |
| 3 (final fallback) | OpenRouter | `OPENROUTER_MODEL` | `meta-llama/llama-3.3-70b-instruct:free` |

A provider is abandoned on any failure — HTTP error, quota/rate-limit response, timeout, or malformed output (§7) — and the next provider in the chain is tried with the same prompt. A record is only marked un-tailorable after all three fail; it then remains `pending` for a later retry (PRD NFR-R2).

### 4.3 LLM JSON Output Contract (FR-4.1/FR-4.2)

The model must return **only** a JSON object (no prose, no markdown fences) with exactly these fields:

| Field | Type | Content Rule |
|---|---|---|
| `rewritten_summary` | string | Rewritten Professional Summary weaving the JD's keywords naturally |
| `rewritten_paragraphs` | list of strings | One rewritten paragraph per extracted Project/Experience paragraph, same order/count as the input sections |
| `rewritten_skills` | list of strings (or structured skill rows matching the source table shape) | Technical Skills reordered/emphasized toward JD keywords without inventing skills the candidate does not have |

**Keyword-weaving rule:** JD technology keywords are woven **2–3 mentions per project paragraph** — enough to demonstrate match, never keyword-stuffed — while **preserving each project's historical context** (employer, timeframe, scope, and factual claims stay as they were; only phrasing and emphasis change).

### 4.4 Run-Level XML Rewrite With Style Preservation (FR-4.2)

Edits are applied at DOCX run level (`python-docx` / underlying XML):

- **Replace text only:** the rewrite substitutes the text inside existing `w:t` runs; run properties (`w:rPr`) are never rebuilt.
- **Preserved verbatim:** font name, font size, bold, italic, underline, text color, paragraph styles, paragraph alignment, and continuous section boundaries.
- **Spacing cleanup:** after substitution, paragraph spacing is normalized so rewritten text never leaves double spaces or broken line spacing.
- The tailored working DOCX is written to `scratch/`; the base resume in `clients/` is never modified.

### 4.5 Word COM Compilation & `lock_util.py` File-Based Mutex (FR-4.4, NFR-R3/R4)

1. **Acquire lock:** `lock_util.py` provides a file-based mutex around every COM conversion — a lock file in the working area that exactly one conversion may hold at a time, serializing all `docx2pdf` calls.
2. **Hung-process cleanup:** before converting, if a stale `WINWORD.EXE` from a crashed run is detected, it is forcibly terminated with `taskkill /f /im winword.exe` and the stale lock is released, then conversion proceeds (PRD AC-4.3).
3. **Convert:** `docx2pdf` drives MS Word COM to export the tailored DOCX to PDF in `scratch/` with a timestamped, non-ASCII-sanitized filename: `CandidateName_Resume_<timestamp>.pdf` (PRD FR-4.5, NFR-D2/D3).
4. **Release lock** in a `finally` path so a failed conversion never wedges the mutex for the next record.

### 4.6 Client-Specific Customizer Dispatch (`*_customizer.py`, FR-4.3)

Dispatch pattern in `resume_customizer.py`:

1. After the generic LLM rewrite + run-level application, `resume_customizer.py` resolves the active candidate's hook from `client_config.py` (e.g. `safi_customizer.py` for Safi, `tanuja_customizer.py` for Tanuja).
2. The hook module is imported dynamically and invoked with the tailored working DOCX context (working file in `scratch/`, candidate config, JD).
3. The hook applies candidate-specific adjustments (wording, section emphasis) **inside the same run-level preservation contract** — it edits runs, never rebuilds the document — and returns the updated working DOCX for COM compilation.
4. Candidates without a registered hook skip this step; adding a candidate hook is a new `*_customizer.py` file plus a `client_config.py` mapping entry, no core changes (docs/02 §2.1).

---

## 5. Mail Protocols, Threading & Reply Sync Specs (`gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`)

### 5.1 Dynamic JD Hooking (`gmail_sender.py`, FR-5.3)

- A module-level **`JD_KEYWORDS`** vocabulary of **60+ technology/domain keywords** is scanned against each JD.
- The **top 3 matching keywords** for that JD become the dynamic hooks woven into the subject line and email body (role line, opening hook, skills sentence) — every cold email is JD-specific, never a fixed template blast.
- The message carries the FR-4 tailored PDF from `scratch/` as the attachment.

### 5.2 SMTP Transport Spec (FR-5.2/FR-5.4, NFR-R1/S1/S2)

| Aspect | Locked Spec |
|---|---|
| Host / primary port | `smtp.gmail.com:587` with `STARTTLS` (`smtplib.SMTP` + `starttls()`) |
| Fallback transport | `smtp.gmail.com:465` over SSL (`smtplib.SMTP_SSL`) — used automatically when 587/STARTTLS fails (PRD AC-5.3) |
| Credentials | `GMAIL_EMAIL` + `GMAIL_APP_PASSWORD` from `.env` |
| Inter-email delay | **3 seconds minimum** between consecutive sends (`time.sleep`), enforced in both cold dispatch and follow-ups |
| Daily limits | Per-candidate limit from `client_config.py` (and the Option 8 global limit); hitting the limit pauses that candidate for the day without losing records |
| Recipient rules | **CC** = registered candidate; **BCC** = Admin/Team Lead address from `client_config.py`; both applied by sender code, operator cannot remove them (PRD NFR-S5) |
| Attachment naming | `CandidateName_Resume_<timestamp>.pdf`, non-ASCII characters sanitized out before attach (PRD FR-4.5, NFR-D2/D3) |
| De-duplication | `(candidate, recipient)` checked against `email_sent_history.csv` before every send; duplicates are skipped and logged — zero duplicate outreach (PRD FR-5.5) |
| Human gate | Stateful send only after the Operator types `"SEND"` for the reviewed record/batch (PRD FR-5.1) |
| Bookkeeping | Every send/skip appends to `email_sent_history.csv`; the `recruiters.csv` record moves to `sent` with timestamp and the generated `Message-ID` retained for threading/reply correlation |

### 5.3 Threaded Follow-Up Spec (`followup_sender.py`, FR-6)

**Eligibility (all must hold):**

| Condition | Field Check |
|---|---|
| Original email sent | `email_sent_status == "sent"` |
| Not yet followed up | `followup_count == 0` |
| No reply detected | `replied == 0` |
| Aged enough | Sent **X days** ago or more; X from `client_config.py`, **default 7** |

**Composition and send:**

- **Pitch:** a 1–2 sentence value proposition generated via OpenRouter (`OPENROUTER_MODEL`, `meta-llama/llama-3.3-70b-instruct:free`) referencing the original application.
- **Subject:** `"Re: "` + the original cold-email subject.
- **Threading headers:** `In-Reply-To` set to the original message's `Message-ID`, and `References` set to the thread chain containing that ID — the follow-up lands inside the recruiter's original Gmail thread (PRD AC-6.2).
- **Transport:** same SMTP spec as §5.2 (587 STARTTLS → 465 SSL fallback, 3s delay, daily limits, candidate CC, Admin BCC); the original tailored PDF is re-attached unless config says otherwise (PRD FR-6.4).
- **Bookkeeping:** follow-up appended to `email_sent_history.csv` linked to the original send; `followup_count` incremented, so a thread gets at most one follow-up per cycle (PRD FR-6.5).

### 5.4 IMAP Reply Sync Spec (`imap_reply_detector.py`, FR-7)

Runs **before** follow-up selection in every cycle (PRD FR-7.4): sync replies first, then follow-ups.

| Aspect | Locked Spec |
|---|---|
| Connection | `imap.gmail.com:993` over SSL (`imaplib.IMAP4_SSL`), credentials from `.env` |
| Window start | Timestamp of the **oldest unreplied sent** record still in play; **default lookback 30 days** when no such record exists |
| Search | `SINCE DD-Mon-YYYY` (e.g. `SINCE 17-Nov-2026`) against `INBOX` |
| Access mode | **Read-only** — mailbox is selected read-only; no moves, deletes, or flag mutations beyond detection needs (PRD FR-7.1) |
| Batch fetch | Header fetch of the most recent **100** messages (`BODY.PEEK[HEADER]` style fetch), parsed with `email.message_from_bytes` |
| Correlation | `In-Reply-To` / `References` / subject-recipient match against `email_sent_history.csv` thread records (PRD FR-7.2) |
| State effect | Match ⇒ `replied = 1` on the `recruiters.csv` record (and reply linkage in `email_sent_history.csv`); that thread is then ineligible for follow-up (§5.3) |
| Failure posture | IMAP errors are logged and state is left unchanged; the run continues (PRD AC-7.3) |

---

## 6. Configuration, State & Reporting Specs (`client_config.py`, CSVs, `analytics.py`, `main.py`)

### 6.1 `client_config.py` Structures

| Structure | Role | Contents (per registered candidate) |
|---|---|---|
| `CLIENTS` | Candidate registry — everything dispatch and tailoring need about a candidate | Candidate identity/name (drives `CandidateName_Resume_<timestamp>.pdf`), base resume path in `clients/`, candidate CC email, Admin/Team Lead BCC address, daily send limit, follow-up interval X days (default 7), client customizer hook module (`safi_customizer.py` / `tanuja_customizer.py` / none) |
| `CANDIDATE_ROLES` | Role-targeting map — the `<Role>` substituted into the §3.2 query and the domain criteria used by `matches_strict_filter` | Candidate key → target role string(s); a post whose domain matches no registered role for that candidate is classified `mismatched_role` (§3.5) |

Validation at batch start (Option 8, step 5 of docs/02 §4.3): each iterated candidate's config entry and base-resume file must resolve; failures are logged and that candidate is skipped without aborting the batch (PRD NFR-R5).

### 6.2 Flat CSV State & Header Auto-Migration

| File | Role | Key Fields the Code Relies On |
|---|---|---|
| `recruiters.csv` | Lead pipeline (one row per candidate × lead) | Candidate, post URL (canonical, query-stripped), recruiter email, recruiter name (from `/in/` slug), JD text, filter classification + reason (`pending` / `filtered` / `mismatched_role`), `email_sent_status` (`sent` once dispatched), sent timestamp, `followup_count`, `replied` (`0`/`1`) |
| `email_sent_history.csv` | Append-only send ledger + de-duplication source of truth | Candidate, recipient, event type (cold send / follow-up / skip / reply linkage), `Message-ID`, `In-Reply-To`, `References`, timestamp |

- **Runtime header auto-migration (PRD FR-8.4, NFR-D1):** at `main.py` startup, both CSVs are checked for the full expected header set; any missing column is added in place with existing rows preserved, before any downstream module reads them.
- **De-duplication (PRD FR-5.5):** `gmail_sender.py` checks `(candidate, recipient)` in `email_sent_history.csv` before connecting/sending; Option 8 additionally pre-filters already-contacted recipients right after scraping (docs/02 §4.3 step 6).
- **Idempotency:** re-running a stage never duplicates rows for the same event (PRD NFR-R6); the ledger is append-only and never silently edited (PRD NFR-D4).

### 6.3 CLI Orchestration (`main.py`, FR-8)

- Interactive `rich`-rendered menu: LinkedIn session setup (Option 2), single-candidate pipeline (scrape → inspect pending → `"SEND"` → customize → dispatch → check replies), follow-ups, reply sync, dashboard export, and **Option 8 — Automated Batch Mode**.
- **Option 8:** select Test/Live mode + global daily limit → initialize LinkedIn session once → iterate all `CLIENTS` → per candidate validate → headless scrape → filter already-contacted → customize → `"SEND"` gate → send → log → IMAP sync → follow-ups → analytics. Test mode executes the full flow with 0 dispatches (PRD AC-8.4).
- Startup sequence: load `.env` (`python-dotenv`) → load `client_config.py` → auto-migrate CSV headers → present menu.

### 6.4 Analytics Export (`analytics.py`, FR-8.3)

- Aggregates `recruiters.csv` + `email_sent_history.csv` with `pandas` per candidate: leads scraped, leads filtered (by reason), resumes tailored, cold emails sent, follow-ups sent, replies detected, daily-limit hits, and reply rate (replies ÷ cold sends).
- Writes a single self-contained **dark-themed `analytics_report.html`** (no external assets), refreshed at the end of every completed run; counts must reconcile with the CSVs (PRD AC-8.3).

---

## 7. Technical Failure Modes, Timeouts & Resilience Requirements

Every external operation (browser, LLM HTTP, COM conversion, SMTP, IMAP) is executed with a bounded timeout and logged with its outcome; a failure is always per-record/per-candidate and never corrupts state — `main.py` logs, skips, and continues the batch (PRD NFR-R5). State transitions happen only on confirmed success (a record is marked `sent` only after SMTP acceptance; `replied = 1` only after a correlated IMAP match).

| # | Failure Scenario | Affected Module(s) | Detection | Technical Mitigation (locked behavior) |
|---|---|---|---|---|
| F-1 | **LinkedIn auth expiry / CAPTCHA / 2FA challenge** mid-login or at headless-reuse time | `linkedin_login.py`, `linkedin_scraper.py` | Global-navigation (authenticated shell) never loads; session-validity check fails on `session.json` load | Headful Option 2 flow is operator-assisted (2FA/CAPTCHA completed by hand); expired session aborts scraping **before any row is written** and prompts re-login (FR-1.3). Batch mode initializes the session once up front, so an invalid session aborts Option 8 before any candidate runs — never an aggressive automated retry loop against LinkedIn |
| F-2 | **Clipboard access issues** — `readText()` returns empty/stale, or clipboard permission is denied in the automation context | `linkedin_scraper.py` three-dots interceptor (§3.3) | Post-copy clipboard read is empty after the `writeText('')` clear; URL fails canonicalization (query-strip) validation | Clear-before-read guarantees a failed copy reads empty rather than the previous card's URL; the lead is still persisted to `recruiters.csv` with the URL marked missing and is **ineligible for dispatch** until a later run recaptures it. Per-post failure is logged; the remaining cards and candidates continue (NFR-R5) |
| F-3 | **LLM malformed JSON** — provider returns prose/markdown instead of the §4.3 contract, or a field is missing/mistyped | `resume_customizer.py` | Strict JSON parse of the response fails, or required keys (`rewritten_summary`, `rewritten_paragraphs`, `rewritten_skills`) / paragraph count do not match the extracted sections | Response is rejected wholesale (never partially applied to the DOCX) and the **next provider in the Gemini → Groq → OpenRouter chain** is called with the same JSON-only prompt. If all three return malformed output, the record stays `pending` in `recruiters.csv` for a later retry; no PDF is produced from unvalidated text |
| F-4 | **LLM rate limits / quota exhaustion / provider outage** | `resume_customizer.py`, `followup_sender.py` | HTTP 429/quota errors, 5xx responses, or request timeouts from `requests` | Automatic fallback down the locked chain Gemini (`gemini-2.0-flash`) → Groq (`llama-3.3-70b-versatile`) → OpenRouter (`meta-llama/llama-3.3-70b-instruct:free`) per PRD FR-4.1/NFR-R2. Follow-up pitch generation (OpenRouter) failure skips that thread's follow-up this cycle; the thread remains eligible next cycle (`followup_count` unchanged) |
| F-5 | **Word COM lock contention / hung `WINWORD.EXE`** — crashed conversion leaves Word running and/or the mutex held | `lock_util.py`, `resume_customizer.py` | Lock file present without a live holder; `WINWORD.EXE` process alive with no completing conversion; `docx2pdf` call exceeds its bounded timeout | File-based mutex serializes all conversions (NFR-R4); on a stale/hung state, recovery runs `taskkill /f /im winword.exe`, releases the stale lock, and retries the conversion once. The lock is released in a `finally` path so a failed conversion cannot wedge subsequent records (PRD AC-4.3) |
| F-6 | **SMTP TLS/port block** — 587 refused, STARTTLS negotiation fails, or the network/firewall blocks one port | `gmail_sender.py`, `followup_sender.py` | `smtplib` connection/handshake exception on `smtp.gmail.com:587` | Automatic transport fallback to `smtp.gmail.com:465` over SSL (NFR-R1, PRD AC-5.3). If both ports fail, the send is **not** marked sent: the record stays `pending`, the failure is logged, and the next run retries — the ledger never records a send SMTP did not accept |
| F-7 | **IMAP large-inbox latency / slow `SINCE` scan** on a mailbox with heavy history | `imap_reply_detector.py` | `IMAP4_SSL` search/fetch exceeding its bounded timeout, or an oversized result set | The scan window is anchored at the **oldest unreplied sent timestamp** (default 30-day lookback) instead of scanning all history, and the fetch is capped at the most recent **100** headers parsed via `email.message_from_bytes` (§5.4). On timeout/error, sync logs and leaves state unchanged; follow-up selection for that run proceeds on last-known `replied` flags rather than blocking the pipeline (PRD AC-7.3) |
| F-8 | **LinkedIn DOM/UI change** — three-dots selector or card structure stops matching | `linkedin_scraper.py` | `button[aria-label*='control menu for post']` not found / "Copy link" item absent on successive cards | Selectors are centralized in `linkedin_scraper.py` for one-point repair; per-post failures degrade to logged skips (batch continues, NFR-R5) and the change is caught by the PRD §9 read-through (R-3) before Live resumes |

---

*End of TRD v1.0 — `docs/03_TRD.md` (baselines: `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`)*

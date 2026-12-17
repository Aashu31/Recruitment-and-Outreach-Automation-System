# Backend Schema & Module Contracts Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Module Architecture Overview

| Field | Detail |
|---|---|
| Document | `docs/05_Backend_Schema.md` — Backend Schema & Module Contracts |
| Version | 1.0 (aligned to PRD / Flow Structure / TRD / Database Schema v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md) · [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) · [`docs/03_TRD.md`](03_TRD.md) · [`docs/04_Database_Schema.md`](04_Database_Schema.md) |
| Runtime | Python 3.10+, Windows 10/11, single-operator local CLI (`main.py`) |

### 1.1 Purpose and Architectural Style

This document is the implementable contract layer between the product spec (PRD), the flow spec (docs/02), the technical spec (TRD), and the storage spec (docs/04): it fixes the Python module decomposition, the exact `client_config.py` data structures, every module's function-level input/output/error contract, and the LLM structured-output schema.

Architecturally, the system is a set of **decoupled CLI-driven Python modules** — no classes-as-services, no IPC, no network calls between modules. Modules communicate through exactly three channels:

| Channel | Mechanism | Rules |
|---|---|---|
| Typed dicts / lists | Plain Python `dict`/`list` values passed between functions: lead-record dicts (keys = `recruiters.csv` columns, docs/04 §3), history-record dicts (keys = `email_sent_history.csv` columns, docs/04 §4), candidate-config dicts (§2), LLM result dicts (§4) | Keys are always the canonical column/field names — never positional tuples or ad-hoc key names; timestamps are `YYYY-MM-DD HH:MM:SS` strings |
| Flat CSV files | `recruiters.csv` (lead pipeline, 7 cols) and `email_sent_history.csv` (outreach ledger, 12 cols) are the only durable shared state | `encoding="utf-8"`, `newline=""`; whole-file rewrites go through same-directory temp file + `os.replace` (docs/04 §7.2); no CSV locking exists — single-operator assumption (docs/04 §7.4) |
| Local file locks | `lock_util.py` file-based mutex serializes MS Word COM conversions only | The mutex protects `docx2pdf` calls, nothing else; it is **not** a CSV lock (docs/04 §7.4) |

`main.py` is the sole orchestrator: it loads `.env` + `client_config.py`, auto-migrates CSV headers at startup, presents the interactive menu, enforces the `"SEND"` gate, and calls downstream module functions. No downstream module imports or calls `main.py`.

### 1.2 Module Responsibility Map

| Module | Core Responsibility | PRD / TRD Anchor |
|---|---|---|
| `main.py` | CLI entry point: interactive menu handlers, `"SEND"` confirmation gate, CSV header auto-migration at startup, Test/Live switch, Option 8 Automated Batch Mode orchestration | FR-8; TRD §6.3 |
| `client_config.py` | Static configuration data only: `CLIENTS` candidate registry, `CANDIDATE_ROLES` targeting, global filter/hook constants (`JD_KEYWORDS`, `NON_USA_INDICATORS`, bench phrases) — §2 | FR-8; TRD §6.1 |
| `linkedin_login.py` | Headful Playwright login (2FA/CAPTCHA operator-assisted), global-navigation detection, persistence of `session.json` | FR-1; TRD §3.1 |
| `linkedin_scraper.py` | Query building, 6-pass scroll + "See more" expansion, three-dots clipboard URL interceptor, `mailto:`/regex email and `/in/` name extraction, `is_usa_job()` / `matches_strict_filter()` classification, insert into `recruiters.csv` | FR-2, FR-3; TRD §3.2–§3.5 |
| `resume_customizer.py` | Generic tailoring engine: PDF→DOCX conversion, section extraction, LLM fallback chain, run-level XML rewrite, `docx2pdf` compilation into `scratch/` | FR-4; TRD §4 |
| `*_customizer.py` (`safi_customizer.py`, `tanuja_customizer.py`) | Pluggable per-candidate adapters invoked after generic tailoring for custom tables/layouts — §5 | FR-4; TRD §4.6 |
| `lock_util.py` | File-based mutex context manager serializing Word COM calls; hung `WINWORD.EXE` recovery (`taskkill /f /im winword.exe`) | FR-4, NFR-R3/R4; TRD §4.5 |
| `gmail_sender.py` | Cold dispatch: `customize_resume()` dispatch point (§5), JD keyword hook builder (top 3), de-duplication vs `email_sent_history.csv`, SMTP 587 STARTTLS → 465 SSL, MIME/sanitized timestamped attachment, CC/BCC, 3s delay, history logging | FR-5; TRD §5.1–§5.2 |
| `followup_sender.py` | Threaded follow-ups: eligibility query on `email_sent_history.csv` (default X = 7 days), OpenRouter 1–2 sentence pitch, `In-Reply-To`/`References` + `"Re: "`, resume re-attachment, history update | FR-6; TRD §5.3 |
| `imap_reply_detector.py` | `check_replies()`: oldest-unreplied window lookup (default 30 days), read-only IMAP SSL `imap.gmail.com:993`, `SINCE DD-Mon-YYYY`, batch-100 header fetch via `email.message_from_bytes`, sets `replied = 1` | FR-7; TRD §5.4 |
| `analytics.py` | Aggregation over both CSVs (docs/04 §5.5) and dark-themed `analytics_report.html` generation | FR-8; TRD §6.4 |

---

## 2. Configuration Schema (`client_config.py`)

`client_config.py` is import-only configuration data — no I/O, no logic. It is hand-edited by the Admin/Team Lead. Two registries keyed by candidate name, plus global constants.

### 2.1 `CLIENTS` — Candidate Registry

One record (dict) per registered client candidate, with exactly these fields:

| Field | Type | Required | Description |
|---|---|---|---|
| `name` | `str` | Yes | Candidate display name; also the `candidate` value written to `email_sent_history.csv` and the `CandidateName` prefix in `CandidateName_Resume_<ts>.pdf` |
| `email` | `str` | Yes | Candidate email address — the CC applied on every cold application and follow-up for this candidate (TRD §5.2) |
| `phone` | `str` | Yes | Candidate contact phone used in email signature/copy |
| `linkedin` | `str` | Yes | Candidate LinkedIn profile URL referenced in outreach copy |
| `location` | `str` | Yes | Candidate location (city, state) used in copy (e.g. `Dallas, TX`) |
| `relocation` | `str` | Yes | Relocation/remote preference statement (`Yes`/`No` or a preference phrase, as authored in config) |
| `work_auth` | `str` | Yes | Work authorization statement for C2C roles (as authored in config; copied into copy verbatim) |
| `availability` | `str` | Yes | Availability statement (e.g. start timeline) used in copy |
| `experience` | `str` | Yes | Experience summary (years/total profile text) used in summary tailoring prompts and copy |
| `resume_candidates` | `list[str]` | Yes, non-empty | Candidate base-resume file paths under `clients/` (PDF and/or DOCX). Resolution: first existing path wins, DOCX preferred over PDF when both exist (PDF-only inputs go through `pdf2docx`, §3.3) |

Example record (illustrative values):

```python
"Safi": {
    "name": "Safi",
    "email": "safi.candidate@example.com",
    "phone": "+1-214-555-0100",
    "linkedin": "https://www.linkedin.com/in/safi-example",
    "location": "Dallas, TX",
    "relocation": "Open to remote / hybrid in Dallas, TX",
    "work_auth": "Authorized to work in the US on C2C",
    "availability": "Available to start within 1 week",
    "experience": "8+ years in Java full-stack development",
    "resume_candidates": ["clients/safi_resume.docx", "clients/safi_resume.pdf"],
},
```

Operational dispatch settings locked in earlier baselines (per-candidate daily send limit, follow-up interval X days default 7, Admin/Team Lead BCC address, customizer-module mapping) remain `client_config.py` configuration owned by the same file per TRD §6.1; they are operational settings, not part of the candidate *profile* record above.

### 2.2 `CANDIDATE_ROLES` — Role Targeting Registry

One record (dict) per candidate key, with exactly these fields:

| Field | Type | Required | Description |
|---|---|---|---|
| `primary_role` | `str` | Yes | The candidate's primary target role; used as the `<Role>` substituted into the scraper query (TRD §3.2) and written to `recruiters.csv.role` for that candidate's leads |
| `search_roles` | `list[str]` | Yes, non-empty | All role strings searched for this candidate (primary first); each generates its own query pass |
| `exclusion_keywords` | `list[str]` | Yes (may be empty list) | Candidate-specific exclusion terms; a post matching any term is filtered by `matches_strict_filter()` (§3.2) |

Example record:

```python
"Safi": {
    "primary_role": "Java Full Stack Developer",
    "search_roles": ["Java Full Stack Developer", "Java Developer", "Full Stack Engineer"],
    "exclusion_keywords": ["QA", "Manual Testing"],
},
```

### 2.3 Global Filter / Hook Constants

| Constant | Type | Definition |
|---|---|---|
| `JD_KEYWORDS` | `list[str]`, **60+ entries** | Technology/domain keyword vocabulary scanned against every JD by `gmail_sender.py`; the top 3 matches become the subject/body hooks (TRD §5.1). Representative entries (the constant itself must contain 60+): `Java`, `Spring Boot`, `React`, `Angular`, `TypeScript`, `PostgreSQL`, `MySQL`, `AWS`, `Azure`, `Kubernetes`, `Docker`, `CI/CD`, `REST API`, `Kafka`, `Spark`, `Databricks`, `Python`, `SQL`, `Selenium`, `Cypress`, `Snowflake`, `Terraform`… |
| `NON_USA_INDICATORS` | `list[str]` | Location substrings that reject a post in `is_usa_job()` — e.g. `Pune`, `Noida`, `India`, `Canada` (TRD §3.5). A post with a US city/state signal (e.g. `Dallas, TX`) or explicit US term passes this stage instead |
| Bench-marketing exclusion phrases | `list[str]` (module-level phrase list in `linkedin_scraper.py`) | Phrases that mark a post as bench/consultant marketing, rejected by `matches_strict_filter()` — the same semantic class as the query operators `-hotlist`, `-"available consultants"`, `-Bench` (TRD §3.2/§3.5), e.g. bench/hotlist consultant solicitation phrasing |

---

## 3. Module-by-Module Function & I/O Contracts

Conventions for every contract below: **Inputs** are the exact parameters the caller (`main.py` or the dispatching module) passes; **Returns** use the standard patterns of §6.1 (success value, or `None`/`False`/empty list on per-record failure); **Side effects** list every file/network write; **Error handling** states what is caught locally vs. allowed to abort.

### 3.1 `linkedin_login.py` — Session Setup (FR-1)

| Aspect | Contract |
|---|---|
| Core functions | Headful login setup: launch Playwright Chromium headful, pre-fill `LINKEDIN_EMAIL`/`LINKEDIN_PASSWORD` from `.env`, wait for LinkedIn global navigation (authenticated app shell) after Operator completes any 2FA/CAPTCHA, detect session validity |
| Inputs | `.env` credentials (loaded by caller/`python-dotenv`); no parameters from `main.py` beyond the Option 2 menu invocation |
| Returns | `bool` — `True` when a valid session was persisted; `False` when login did not reach authenticated global navigation |
| Side effects | Writes `session.json` (Playwright storage state: cookies + storage) in the project root — **only** on detected authenticated navigation (TRD §3.1) |
| Error handling | Timeout waiting for global navigation / CAPTCHA unresolved → return `False`, write nothing, log the stage reached. A `False` return aborts the calling flow before any CSV write (§6.2) |

### 3.2 `linkedin_scraper.py` — Scraping & Strict Filtering (FR-2, FR-3)

| Aspect | Contract |
|---|---|
| Core functions | Query builder (`"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"`, last-24h, sort-by-date, `geoUrn=103644278`); pagination/scroll — **6 passes** with **"See more"** expansion between passes; three-dots clipboard URL interceptor (`button[aria-label*='control menu for post']` → "Copy link" → `navigator.clipboard.writeText('')` + `readText()` → strip query params); email/name extraction (`mailto:` first, then regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` over whitespace-separated text nodes; recruiter name from `/in/` profile slug); `is_usa_job(post_text) -> bool`; `matches_strict_filter(post_text, candidate_key) -> bool` (C2C eligibility, bench-phrase rejection, `CANDIDATE_ROLES` domain match + `exclusion_keywords`) |
| Inputs | `candidate_key: str` (resolves `CLIENTS[candidate_key]` + `CANDIDATE_ROLES[candidate_key]`); `session.json` path (must already exist and validate) |
| Returns | `list[dict]` of lead records actually inserted, each a typed dict with exactly the `recruiters.csv` keys (`recruiter_name`, `recruiter_email`, `role`, `post_url`, `job_description`, `email_sent_status`, `timestamp`). Per-card failures (clipboard empty, card vanished) skip that card and continue — they never abort the pass |
| Side effects | Appends inserted rows to `recruiters.csv` with `email_sent_status` = `pending` (passed both filters) or `mismatched_role` (domain mismatch) and the current timestamp; reads `session.json` (headless Chromium) and `client_config.py` |
| Error handling | Invalid/expired `session.json` → return empty list after logging, abort **before** any insert (FR-1.3). Clipboard/DOM per-card errors → log per post (post URL if known, else card index), insert the lead with empty `post_url`/email where applicable, continue. Selector breakage across all cards surfaces as an all-empty result for the run (§6.2) |

### 3.3 `resume_customizer.py` — Generic Tailoring Engine (FR-4)

| Aspect | Contract |
|---|---|
| Core functions | `customize_resume(...)` (generic path — see §5 for the `gmail_sender.py` dispatch wrapper of the same name); PDF→DOCX conversion via `pdf2docx` when the resolved base resume is PDF-only; section extraction (Professional Summary, Project/Experience paragraphs, Technical Skills tables/bullets); LLM call with fallback chain Gemini → Groq → OpenRouter (§4); run-level XML rewrite (replace run text only — font name/size, bold/italic/underline, colors, paragraph styles, alignment, continuous section boundaries preserved; spacing cleanup after substitution); `docx2pdf` compilation into `scratch/` under `lock_util.py` |
| Inputs | `candidate_key: str`, `role: str`, `job_description: str`, resolved base-resume path (from `CLIENTS[candidate_key].resume_candidates`) |
| Returns | `str` path to the tailored PDF in `scratch/` (`CandidateName_Resume_<timestamp>.pdf`) on success; `None` on per-record failure (all LLM providers failed validation, COM conversion failed after recovery) |
| Side effects | Writes working DOCX + PDF to `scratch/` (timestamped, non-ASCII-sanitized filenames); reads `clients/` base resume (never modifies it); calls LLM APIs (`requests`); acquires `lock_util.py` mutex during COM conversion only |
| Error handling | LLM HTTP error / timeout / malformed-or-invalid JSON → next provider in chain (§4.3); malformed output is rejected wholesale, never partially applied (TRD F-3). COM hang → `lock_util.py` recovery then one retry (TRD F-5). Exhaustion → return `None`, log candidate + role + stage; caller leaves the lead `pending` for a later run |

### 3.4 `lock_util.py` — Word COM File Mutex (FR-4, NFR-R3/R4)

| Aspect | Contract |
|---|---|
| Core functions | File-based mutex **context manager** (`with` block): acquire lock → (recovery check) → yield → release in `finally`. Recovery: detect hung `WINWORD.EXE` / stale lock, run `taskkill /f /im winword.exe`, release stale lock |
| Inputs | None beyond import; the context manager is entered by `resume_customizer.py` around every `docx2pdf` call |
| Returns | Context-manager protocol only — no return value; entering the block means the caller exclusively owns COM conversion |
| Side effects | Creates/removes the lock file in the working area; may terminate a stale `WINWORD.EXE` process via `taskkill /f /im winword.exe` |
| Error handling | Stale lock from a crashed run is cleared, not waited on forever; acquisition failure after recovery raises to the caller **inside** the per-record try block (§6.2), which logs and returns `None` for that record. Release in `finally` guarantees a failed conversion never wedges the mutex |

### 3.5 `gmail_sender.py` — Cold Dispatch (FR-5)

| Aspect | Contract |
|---|---|
| Core functions | `customize_resume(...)` dispatch wrapper (§5); JD keyword hook builder — scan JD against `JD_KEYWORDS` (60+), take **top 3 matches** into subject/body; de-duplication check against `email_sent_history.csv` (`(candidate, recruiter_email)` with `email_sent_status == "sent"`, docs/04 §5.2); SMTP handshake `smtp.gmail.com:587` STARTTLS with fallback `smtp.gmail.com:465` SSL; MIME assembly with sanitized attachment name `CandidateName_Resume_<ts>.pdf`; CC candidate (`CLIENTS[candidate].email`) + BCC Admin/Team Lead; **3-second** inter-email delay; daily-limit enforcement; history logging |
| Inputs | `candidate_key: str`, lead dict (one `recruiters.csv` row, `email_sent_status == "pending"`, non-empty `recruiter_email`), `test_mode: bool` |
| Returns | `bool` — `True` only on SMTP acceptance (or, in Test Mode, on a fully rendered draft with zero dispatch); `False` on de-dup skip, no-email lead, daily-limit hit, or transport failure after the 465 fallback |
| Side effects | On success: inserts/updates the `(candidate, recruiter_email)` row in `email_sent_history.csv` (`sent`, `timestamp`, `subject`, `message_id`, `followup_count=0`, `last_followup_at=""`, `replied=0`) and sets the lead's `email_sent_status` to `sent` in `recruiters.csv`. On attempted-but-failed dispatch: history row `failed` (does not block retry). Sends via Gmail SMTP unless Test Mode. Reads `scratch/` PDF attachment produced via §5 dispatch |
| Error handling | De-dup hit → log skip, return `False`, **no** history/blocking change. 587 failure → retry 465 (TRD F-6); both failing → log, mark `failed`, return `False`, batch continues with the next record. Per-record exceptions are caught here (§6.2) — one bad record never aborts the loop |

### 3.6 `followup_sender.py` — Threaded Follow-Ups (FR-6)

| Aspect | Contract |
|---|---|
| Core functions | Eligibility query over `email_sent_history.csv`: `email_sent_status == "sent"` AND `followup_count == 0` AND `replied == 0` AND `timestamp` ≥ X days old (X per candidate config, default **7**); OpenRouter pitch generation (§4.4); threaded compose: subject `"Re: " + original subject`, headers `In-Reply-To` = original `message_id`, `References` containing it; SMTP send on the §3.5 transport spec (587→465, 3s delay, candidate CC, Admin BCC); resume re-attachment (original tailored PDF unless config says otherwise); history update |
| Inputs | `candidate_key: str` (or run-for-all when called from Option 8), `test_mode: bool` |
| Returns | `int` — count of follow-ups actually dispatched this run (0 in Test Mode) |
| Side effects | Per dispatched follow-up: `followup_count` → incremented (0→1), `last_followup_at` → now on that history row (original `timestamp` unchanged, docs/04 §5.3); one SMTP message per eligible thread |
| Error handling | Pitch generation failure (OpenRouter error/empty) → skip that thread this cycle, `followup_count` unchanged, log and continue (TRD F-4). SMTP failure after fallback → log, no history change, thread stays eligible next cycle. Threads with `replied == 1` are never selected |

### 3.7 `imap_reply_detector.py` — Reply Sync (FR-7)

| Aspect | Contract |
|---|---|
| Core functions | `check_replies()`; oldest-unreplied lookup — `MIN(timestamp)` over `email_sent_history.csv` where `email_sent_status == "sent" AND replied == 0`, defaulting to **now − 30 days** when that set is empty; read-only IMAP SSL session to `imap.gmail.com:993`; `SINCE DD-Mon-YYYY` search derived from the window start; batch fetch of the most recent **100** headers, each parsed with `email.message_from_bytes`; correlation by `In-Reply-To`/`References` → stored `message_id` (subject/sender fallback) |
| Inputs | None required (reads `.env` Gmail credentials itself); called by `main.py` **before** follow-up selection in every cycle (§6.3) |
| Returns | `int` — count of threads newly marked replied this scan |
| Side effects | Updates matched history rows: `replied = 1` (atomic temp-file rewrite, docs/04 §7.2). IMAP access is strictly read-only — no moves/deletes/flag mutations (TRD §5.4) |
| Error handling | Connect/search/fetch failure or timeout → log, return `0`, leave all rows untouched; the run continues on last-known `replied` flags (TRD F-7, PRD AC-7.3) |

### 3.8 `analytics.py` — Reporting (FR-8)

| Aspect | Contract |
|---|---|
| Core functions | Pipeline aggregation per docs/04 §5.5: scraped / pending / filtered (`mismatched_role`) from `recruiters.csv`; sent / failed / `SUM(followup_count)` / replies / reply rate / follow-up rate from `email_sent_history.csv`, each scoped by `candidate` (and `role` where broken out); dark-themed HTML rendering |
| Inputs | None — reads both CSVs directly (`pandas`, `encoding="utf-8"`); optional candidate filter from `main.py` menu choice |
| Returns | `str` — path to the generated `analytics_report.html`; counts dict internally for the console summary `main.py` prints |
| Side effects | Writes `analytics_report.html` (self-contained, no external assets) via the atomic temp+replace path. Never writes either CSV |
| Error handling | Missing/empty CSV (fresh install) → report renders zeroed metrics rather than failing; unreadable CSV → logged, previous report left in place, error returned to `main.py` which surfaces it without aborting prior work |

### 3.9 `main.py` — CLI Orchestration & Batch Mode (FR-8)

| Aspect | Contract |
|---|---|
| Core functions | Startup: load `.env` (`python-dotenv`), load `client_config.py`, auto-migrate both CSV headers (docs/04 §6). Interactive menu handlers: Option 2 session setup (`linkedin_login.py`), single-candidate pipeline, follow-ups, reply sync, dashboard export. Explicit `"SEND"` confirmation gate before **every** dispatch path. Option 8 Automated Batch Mode: select Test/Live + global daily limit → validate `session.json` once → iterate all `CLIENTS` keys → per candidate: validate config/resume → headless scrape → filter already-contacted → customize → send → log → `check_replies()` → follow-ups → analytics |
| Inputs | Operator keystrokes only: menu selection, candidate/role choices, Test/Live mode, global daily limit, `"SEND"` per review/batch |
| Returns | Process exit code `0` on completed runs (including runs with per-record failures, which are logged); non-zero only for fatal startup failures (unreadable `.env`/`client_config.py`, invalid session aborting Option 8 before any candidate) |
| Side effects | Delegates all writes to downstream modules; owns CSV header auto-migration rewrites at startup; prints per-run summaries via `rich` |
| Error handling | Per-candidate/per-record failures are caught at this layer and logged with candidate + stage, then the batch continues (PRD NFR-R5). Test Mode: full pipeline executes, 0 dispatches, every suppressed send logged (PRD AC-8.4). The `"SEND"` gate cannot be bypassed by any flag or config (PRD NFR-S4) |

---

## 4. AI / LLM Structured Output Schema & Prompt Contract

### 4.1 Provider Chain and Models

| Order | Provider | Env Model Variable | Locked Default Model |
|---|---|---|---|
| 1 (primary) | Gemini | `GEMINI_MODEL` | `gemini-2.0-flash` |
| 2 (fallback) | Groq | `GROQ_MODEL` | `llama-3.3-70b-versatile` |
| 3 (final fallback) | OpenRouter | `OPENROUTER_MODEL` | `meta-llama/llama-3.3-70b-instruct:free` |

The same prompt and the same schema (§4.2) are sent to whichever provider is active; `resume_customizer.py` tries providers in this order until one returns schema-valid output (§4.3). `followup_sender.py` uses OpenRouter only, for the separate pitch contract in §4.4.

### 4.2 Resume-Rewrite JSON Schema (exact)

The model must return **only** a JSON object (no prose, no markdown fences) conforming to:

```json
{
  "type": "object",
  "required": ["rewritten_summary", "rewritten_paragraphs", "rewritten_skills"],
  "properties": {
    "rewritten_summary": { "type": "string", "minLength": 1 },
    "rewritten_paragraphs": {
      "type": "array",
      "items": { "type": "string", "minLength": 1 }
    },
    "rewritten_skills": {
      "type": "array",
      "items": { "type": "string", "minLength": 1 }
    }
  },
  "additionalProperties": false
}
```

Field semantics:

| Field | Type | Contract |
|---|---|---|
| `rewritten_summary` | `string` | Rewritten Professional Summary weaving JD keywords naturally (2–3 JD tech-keyword mentions per project paragraph applied analogously here; never keyword lists) |
| `rewritten_paragraphs` | `array<string>` | **Exactly as many entries, in the same order**, as the extracted Project/Experience paragraphs supplied in the prompt; entry *i* rewrites paragraph *i*, preserving its historical context (employer, timeframe, scope, factual claims) while weaving JD keywords **2–3 times per project** |
| `rewritten_skills` | `array<string>` (or structured rows matching the source table shape) | Technical Skills reordered/emphasized toward the JD, matching the original layout (same table/bullet structure); no skills invented that the candidate does not have |

### 4.3 Validation Rules & Fallback Trigger Conditions

Applied by `resume_customizer.py` to every provider response **before** any DOCX run is touched. A response failing any rule is rejected wholesale and triggers the next provider:

| # | Validation rule | Checked how |
|---|---|---|
| V-1 | Response parses as JSON (after stripping nothing but surrounding whitespace — fenced/prose-wrapped output is invalid) | Strict `json.loads` in `try/except` |
| V-2 | Top-level object contains exactly `rewritten_summary`, `rewritten_paragraphs`, `rewritten_skills` (no missing keys, no extras) | Key-set equality |
| V-3 | `rewritten_summary` is a non-empty string | Type + length check |
| V-4 | `rewritten_paragraphs` is a list of non-empty strings with **count == extracted paragraph count** and same order | Count + per-item type/length check |
| V-5 | `rewritten_skills` is a non-empty list whose shape matches the source skills layout (same entry count/shape as extracted) | Count/shape check against extraction |
| V-6 | No entry contains placeholder markers or empty/whitespace-only text | Per-entry content check |

| Fallback trigger (any one advances Gemini → Groq → OpenRouter) | Applies to |
|---|---|
| HTTP error status (including 429 quota/rate-limit and 5xx) from `requests` | All providers |
| Request timeout (bounded per-call timeout) | All providers |
| Malformed JSON (V-1) or schema violation (V-2…V-6) | All providers |
| All three providers exhausted | Record fails §3.3-side: return `None`, lead stays `pending`, error logged (TRD F-3/F-4) |

### 4.4 OpenRouter Follow-Up Pitch Contract

Separate, deliberately small contract used only by `followup_sender.py`:

| Aspect | Contract |
|---|---|
| Provider / model | OpenRouter, `OPENROUTER_MODEL` = `meta-llama/llama-3.3-70b-instruct:free` |
| Output type | Plain text (not JSON) |
| Length | **1–2 sentences** — a single value-proposition sentence referencing the original application/role; enforced by stripping whitespace and rejecting empty or >2-sentence responses |
| Fallback | No chain: OpenRouter failure/invalid pitch → skip that thread this cycle, `followup_count` unchanged, logged (TRD §3.6) |

---

## 5. Client-Specific Customizer Hook Interface (`*_customizer.py`)

### 5.1 Pluggable Adapter Pattern

Clients whose base resume uses **custom tables/layouts** (skills grids, project tables, or section structures the generic paragraph rewrite cannot address safely) register a dedicated hook module named `<candidate>_customizer.py` — current instances: `safi_customizer.py`, `tanuja_customizer.py`. The mapping from candidate → hook module lives in `client_config.py` (TRD §4.6); candidates without a mapping use the generic path only.

### 5.2 Required Hook Signature

Every `*_customizer.py` module must expose exactly this function:

```python
def apply_customization(docx_path: str, candidate: dict, job_description: str) -> str:
    ...
```

| Element | Contract |
|---|---|
| `docx_path` | Path to the **generic-tailored working DOCX** in `scratch/` (run-level rewrite already applied) |
| `candidate` | The `CLIENTS[candidate_key]` dict (§2.1) |
| `job_description` | Raw JD text for this lead (from `recruiters.csv.job_description`) |
| Returns | `str` — path to the (possibly same) working DOCX with candidate-specific adjustments applied; the path is then handed to `docx2pdf` compilation (§3.3 step: locked COM export) |
| Editing rule | Run-level edits only (`python-docx` runs/XML): font name/size, bold/italic/underline, colors, paragraph styles, alignment, continuous section boundaries all preserved — the hook must never rebuild the document as plain text (TRD §4.4) |
| Failures | Raise on unrecoverable problems; the dispatcher (§5.3) catches, logs the hook module name, and falls back to the generic-tailored DOCX rather than failing the record |

### 5.3 Dispatch: `customize_resume()` in `gmail_sender.py`

`gmail_sender.py` owns the per-record dispatch entry point named `customize_resume(...)`. Called after the `"SEND"` gate for an approved lead, it executes:

1. **Resolve source** — first existing path from `CLIENTS[candidate_key].resume_candidates`, DOCX preferred over PDF (PDF-only → `pdf2docx` conversion, §3.3).
2. **Generic tailoring** — delegate to `resume_customizer.py`: section extraction → LLM chain (§4) → run-level XML rewrite → working DOCX in `scratch/`.
3. **Hook dispatch (custom layouts only)** — look up the candidate's customizer module in `client_config.py`; when the candidate's resume is flagged/registered as using custom tables/layouts, dynamically import that module (e.g. `safi_customizer`, `tanuja_customizer`) and call `apply_customization(working_docx_path, candidate_dict, job_description)`. No mapping (or import/hook failure, logged) → continue with the generic DOCX.
4. **Compile** — locked `docx2pdf` export via `lock_util.py` context manager → `CandidateName_Resume_<timestamp>.pdf` in `scratch/`.
5. **Return** the PDF path to the §3.5 send path (attachment, sanitized filename), or `None` on any unrecovered failure.

---

## 6. Error Handling & Inter-Module Contract Rules

### 6.1 Standard Return Patterns

| Pattern | Meaning | Used by |
|---|---|---|
| Success value (`str` path, `int` count, `list[dict]`, `True`) | Operation completed; caller may persist state transitions | All modules (per §3 tables) |
| `False` | Per-record rejection that is **expected**, not exceptional: de-dup skip, daily-limit hit, unresolved login | `linkedin_login.py`, `gmail_sender.py` |
| `None` | Per-record processing failed after internal fallbacks (LLM chain exhausted, COM failed after recovery, hook+generic both failed) | `resume_customizer.py` §3.3, dispatch §5.3 |
| Empty list / `0` | No work produced or completed this call (expired session with zero inserts, IMAP scan found nothing, no eligible follow-ups) | `linkedin_scraper.py`, `imap_reply_detector.py`, `followup_sender.py` |
| Exception escaping the module | **Fatal only:** startup config/env unreadable (in `main.py`), invalid session aborting Option 8 before any candidate. Everything per-record is caught inside §6.2 | `main.py` only |

### 6.2 Safe Fallback — One Bad Record Never Crashes a Batch

- Every per-record unit of work (one scraped card, one tailored resume, one SMTP send, one follow-up thread) runs inside a `try/except` at its looping layer (`linkedin_scraper.py`, `gmail_sender.py`, `followup_sender.py`, and `main.py`'s Option 8 candidate loop).
- On failure the loop **logs (§6.4), records the per-record outcome** (`failed` status where the schema has one — docs/04 §5.2), leaves the lead in its retryable state (`pending` in `recruiters.csv`, unchanged `followup_count`/`replied` in history), and **continues with the next record/candidate** (PRD NFR-R5).
- State is only ever advanced on confirmed success: `sent` needs SMTP acceptance; `replied = 1` needs an IMAP correlation; `followup_count` increments only after the follow-up SMTP acceptance (docs/04 §5).
- Provider/transport fallbacks are internal to the owning module and invisible to callers: LLM chain (§4.3), SMTP 587→465 (TRD F-6), COM recovery (TRD F-5).

### 6.3 Inter-Module Contract Rules (strict)

1. **Canonical keys only:** dicts crossing module boundaries use exactly the docs/04 column names (`recruiters.csv` 7 keys for leads; `email_sent_history.csv` 12 keys for threads) and the §2 config field names. No positional tuples, no renamed keys.
2. **Timestamps:** every timestamp value crossing a boundary is the string `YYYY-MM-DD HH:MM:SS` (docs/04 §3/§4); comparisons and `SINCE` derivations rely on lexical = chronological order.
3. **Sync-before-follow-up ordering:** `main.py` always runs `imap_reply_detector.check_replies()` before `followup_sender.py` eligibility selection in the same cycle (§§3.6–3.7), so a just-detected reply suppresses its follow-up.
4. **The `"SEND"` gate is in `main.py`, not in senders:** `gmail_sender.py`/`followup_sender.py` dispatch only what `main.py` hands them post-gate (including Option 8's batch gate). The Test/Live decision is also `main.py`'s: in Test Mode `main.py` renders the would-be dispatch and logs the suppression without invoking the senders' transport (PRD AC-8.4).
5. **File discipline:** downstream modules never write canonical CSVs directly except through the docs/04 §7.2 atomic-rewrite/append patterns, and never write `clients/`; tailored artifacts go to `scratch/` only.
6. **Enums:** `email_sent_status` values are exactly `pending|sent|failed|mismatched_role` (recruiters) and `sent|failed` (history); `replied ∈ {0,1}`; no module invents additional status strings — new states require a docs/04 revision.

### 6.4 Logging Requirements (strict)

| Rule | Requirement |
|---|---|
| Log every failure with context | Module name, stage (scrape/filter/tailor/compile/send/follow-up/IMAP), candidate key, and the record identity available at that stage (`recruiter_email` and/or `post_url`/`message_id`) |
| Log every skip | De-dup skips, daily-limit stops, Test-Mode suppressed sends, ineligible follow-up skips — each with its reason, so `analytics_report.html` counts reconcile with the log |
| Log fallbacks taken | LLM provider switches (Gemini→Groq→OpenRouter), SMTP 587→465 switches, COM `taskkill` recoveries — with the trigger (HTTP status, timeout, validation rule ID from §4.3) |
| Never log secrets | `.env` values (App Password, API keys, LinkedIn password), `session.json` contents, or full email bodies — secrets are loaded, used, and dropped (PRD NFR-SEC1/SEC4) |
| Surface, don't swallow | Caught per-record errors (§6.2) are logged **and** reflected in the record's persisted state/outcome; silence is a contract violation |

---

*End of Backend Schema & Module Contracts v1.0 — `docs/05_Backend_Schema.md` (baselines: `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`, `docs/03_TRD.md`, `docs/04_Database_Schema.md`)*

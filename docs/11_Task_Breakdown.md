# Task Breakdown Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

Granular, checkbox-ready breakdown of the build in [`docs/10_Implementation_Plan.md`](10_Implementation_Plan.md): 24 tasks across Phases 1–5 plus final verification.

---

## 1. Document Purpose & Execution Conventions

| Field | Detail |
|---|---|
| Document | `docs/11_Task_Breakdown.md` — Task Breakdown (checkbox-ready) |
| Version | 1.0 (aligned to docs/01–10 v1.0) |
| Date | 2026-12-17 |
| Plan Baseline | [`docs/10_Implementation_Plan.md`](10_Implementation_Plan.md) §§2–4 (phases, gates G1–G5/G-Live, 12h sprint) |
| Execution Order | Strictly top-to-bottom: T-1.x → T-2.x → T-3.x → T-4.x → T-5.x → T-6.x; a phase's tasks complete only when its exit criteria (docs/10 §2) pass |

### 1.1 Task Format

Every task carries, in this order: unique **ID** (`T-<phase>.<n>`), a **`[ ]` checkbox**, **Priority**, **Target File(s)**, concrete **Deliverable / Implementation Steps**, and testable **Acceptance Criteria**. A task is done only when every acceptance criterion is observed true — "code written" is never the criterion.

### 1.2 Priority Definitions

| Priority | Meaning |
|---|---|
| `P0` | MVP blocker — the pipeline cannot reach its next gate without it |
| `P1` | Required for the full pipeline (per PRD: FR-6 follow-ups, FR-7 IMAP sync, FR-8 analytics detail) |
| `P2` | Polish/reporting — reserved for post-MVP refinement (e.g. additional per-candidate hooks, dashboard cosmetics); no P2 task blocks the MVP path |

### 1.3 Status Tracking

| Marker | Meaning |
|---|---|
| `[ ]` | Pending — not started, or started but acceptance criteria not yet all observed |
| `[x]` | Complete — every acceptance criterion verified; flip the box only at verification time, never at code-complete time |

All 24 tasks start `[ ]` (no code exists yet). Gate rule: **no Live dispatch exists until T-6.1 and T-6.2 are `[x]`** and the Admin/Team Lead authorizes (docs/09 §5, GOV-2.2).

---

## 2. Phase 1: Foundation, Config & Safe State Layer

- [ ] **T-1.1 — Project scaffolding, pinned dependencies, secret protection**
  - **Priority:** P0
  - **Target File(s):** `clients/`, `scratch/`, `docs/` (directories); `requirements.txt`; `.gitignore`
  - **Deliverable / Implementation Steps:** Create `clients/` (read-only base resumes), `scratch/` (working conversions), `docs/` (exists). Write `requirements.txt` with exact TRD §2.1 floors — `playwright>=1.40.0`, `pandas>=2.0.0`, `python-dotenv>=1.0.0`, `beautifulsoup4>=4.12.0`, `rich>=13.0.0`, `pypdf>=3.17.0`, `python-docx>=1.0.0`, `pdf2docx>=0.5.6`, `docx2pdf>=0.1.8`, `requests>=2.31.0` — plus a comment recording the mandatory post-install step `playwright install`; run `pip install -r requirements.txt` then `playwright install`. Write `.gitignore` with the docs/06 §2.2 minimum set: `.env`, `session.json`, `clients/`, `scratch/`, `recruiters.csv`, `email_sent_history.csv`.
  - **Acceptance Criteria:** `pip install` + `playwright install` complete with no errors on the Windows host; `playwright` Chromium launches; all three directories exist; `.gitignore` contains all six entries verbatim (docs/09 §5.1).

- [ ] **T-1.2 — `.env` template and loader validation**
  - **Priority:** P0
  - **Target File(s):** `.env.example`, `.env` (Operator-filled, gitignored)
  - **Deliverable / Implementation Steps:** Create `.env.example` listing all ten variables from TRD §2.2 with blank values (model variables pre-filled with locked defaults `GEMINI_MODEL=gemini-2.0-flash`, `GROQ_MODEL=llama-3.3-70b-versatile`, `OPENROUTER_MODEL=meta-llama/llama-3.3-70b-instruct:free`): `LINKEDIN_EMAIL`, `LINKEDIN_PASSWORD`, `GMAIL_EMAIL`, `GMAIL_APP_PASSWORD`, `GEMINI_API_KEY`, `GEMINI_MODEL`, `OPENROUTER_API_KEY`, `OPENROUTER_MODEL`, `GROQ_API_KEY`, `GROQ_MODEL`. Operator copies it to `.env` and fills values (Gmail = **App Password** with 2-Step Verification enabled, never the main Google password — docs/06 §2.1). Implement a startup loader/validator (`python-dotenv`) that checks every required name ispresent and non-empty, reporting failures by variable *name* only.
  - **Acceptance Criteria:** With `.env` complete, startup validation shows all keys loaded (names only, docs/07 §2.3 `[OK] .env`); removing any one variable produces the named-variable `[MISSING]` message and nothing else breaks; no value is ever printed/logged; `.env.example` contains no real secrets.

- [ ] **T-1.3 — `client_config.py` configuration schema**
  - **Priority:** P0
  - **Target File(s):** `client_config.py`
  - **Deliverable / Implementation Steps:** Define `CLIENTS` (10-field records per docs/05 §2.1: `name`, `email`, `phone`, `linkedin`, `location`, `relocation`, `work_auth`, `availability`, `experience`, `resume_candidates`) and `CANDIDATE_ROLES` (`primary_role`, `search_roles`, `exclusion_keywords`), plus operational settings (daily limit, follow-up X days default 7, Admin BCC, customizer mapping — TRD §6.1). Define `JD_KEYWORDS` (60+ tech keywords, docs/05 §2.3), `NON_USA_INDICATORS` (incl. `Pune`, `Noida`, `India`, `Canada`), and the bench-marketing exclusion phrase list (`"on my bench"`, `"candidate available"`, `"marketing my consultant"` class, GOV-4.2). Seed with **one test candidate** fully populated.
  - **Acceptance Criteria:** Module imports cleanly; seeded candidate resolves end-to-end (profile + roles + resume path); `JD_KEYWORDS` length ≥ 60; startup validation finds the seeded resume in `clients/` (docs/09 §5.1).

- [ ] **T-1.4 — Flat CSV persistence & runtime header auto-migration helpers**
  - **Priority:** P0
  - **Target File(s):** CSV helpers (consumed by all state modules); `recruiters.csv`, `email_sent_history.csv` (created on first run)
  - **Deliverable / Implementation Steps:** Implement read/write helpers at `encoding="utf-8"`, `newline=""` with `QUOTE_MINIMAL` escaping so multiline `job_description` fields round-trip safely (docs/04 §7.1). Implement startup auto-migration (docs/04 §6): missing file → create with canonical header only — `recruiters.csv` 7 cols (`recruiter_name,recruiter_email,role,post_url,job_description,email_sent_status,timestamp`), `email_sent_history.csv` 12 cols (docs/04 §4 order); missing columns appended in canonical order with safe defaults (`followup_count`/`replied`=`0`, recruiters status=`pending`, strings=`""`), existing rows preserved/reordered-never; whole-file rewrites via same-directory temp file + `os.replace`. Implement the `(recruiter_email, candidate)` de-duplication check helper for later use by `gmail_sender.py` (sent-only blocks, docs/04 §5.2).
  - **Acceptance Criteria:** Fresh start creates both files with exact canonical headers; deleting one header from a *copy* of a CSV and relaunching restores it with all rows intact and values unchanged (D-1/D-2 pass, docs/09 §4); a row with commas/newlines in `job_description` parses back identically.

- [ ] **T-1.5 — `lock_util.py` Word COM mutex & hung-process recovery**
  - **Priority:** P0
  - **Target File(s):** `lock_util.py`
  - **Deliverable / Implementation Steps:** Implement the file-based mutex **context manager** serializing all `docx2pdf`/MS Word COM calls (acquire → yield → release in `finally`, docs/05 §3.4). Implement safe recovery helper: detect stale lock / hung `WINWORD.EXE`, run `taskkill /f /im winword.exe`, release stale lock — authorized only in the GOV-6.2 recovery windows (pre-conversion stale check, hung-conversion recovery, lock-owned post-conversion cleanup).
  - **Acceptance Criteria:** A sample DOCX→PDF conversion runs under the mutex; deliberately orphaned `WINWORD.EXE` + stale lock are cleared and the next conversion succeeds (forced drill, PRD AC-4.3); a second concurrent conversion attempt waits/fails safe instead of interleaving COM calls; the lock is released even when conversion raises.

---

## 3. Phase 2: LinkedIn Session & Scraper Engine

- [ ] **T-2.1 — `linkedin_login.py` headful session setup**
  - **Priority:** P0
  - **Target File(s):** `linkedin_login.py`; output `session.json`
  - **Deliverable / Implementation Steps:** Launch Playwright Chromium headful; prefill `LINKEDIN_EMAIL`/`LINKEDIN_PASSWORD`, with manual-entry fallback in the visible browser; wait for Operator completion of any CAPTCHA/2FA; detect LinkedIn **global navigation** (authenticated app shell) as the success signal; only then persist Playwright storage state (cookies + local storage) to `session.json`. Return `True`/`False` per docs/05 §3.1; write nothing on failure.
  - **Acceptance Criteria:** Option 2 login completes interactively incl. a challenge if presented; `session.json` exists afterward and a fresh headless context loads it authenticated; an abandoned/failed login writes no file and returns `False` (docs/09 §5.2).

- [ ] **T-2.2 — Query builder & filtered search navigation with 6-pass scroll**
  - **Priority:** P0
  - **Target File(s):** `linkedin_scraper.py`
  - **Deliverable / Implementation Steps:** Build query `"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"` per `CANDIDATE_ROLES` role; navigate with last-24h filter, sort-by-date, and `geoUrn=103644278`; load `session.json` headless (validate first — expired ⇒ abort before writes, GOV-4.4); harvest with **6 scroll passes**, clicking "See more" expansion between passes; emit docs/09 §2 scrape log fields (role, geo filter, cards scanned).
  - **Acceptance Criteria:** A dry-run scrape returns only in-window (≤24h) US posts; spot-check of 10 consecutive records shows no older/non-US posts; pass counter/logs show exactly 6 passes; expired session aborts with zero rows written.

- [ ] **T-2.3 — Three-dots clipboard URL interceptor**
  - **Priority:** P0
  - **Target File(s):** `linkedin_scraper.py`
  - **Deliverable / Implementation Steps:** Per post card: scroll card to centre; click `button[aria-label*='control menu for post']`; click "Copy link"; via `page.evaluate`: `navigator.clipboard.writeText('')` (clear first) → `readText()`; strip query params to the canonical post URL. Empty/invalid read ⇒ per-post skip with log, loop continues (TRD F-2); raw clipboard content is never stored or logged beyond the cleaned URL (docs/06 §6.3).
  - **Acceptance Criteria:** ≥95% of presented posts carry a non-empty canonical URL; a forced clipboard failure on one card leaves that lead URL-empty/logged while the remaining cards insert normally and the pass completes.

- [ ] **T-2.4 — Recruiter name & email extraction**
  - **Priority:** P0
  - **Target File(s):** `linkedin_scraper.py`
  - **Deliverable / Implementation Steps:** Expand post text; extract email with `mailto:` priority, else regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` over whitespace-separated text nodes (BeautifulSoup4); derive `recruiter_name` from the `/in/` profile slug when present. Posts with no extractable email persist with email empty and are marked non-dispatchable (PRD FR-2.4).
  - **Acceptance Criteria:** Sample posts yield the correct address via each path (`mailto:` wins when both exist); `/in/` linked posts produce a display name; no-email posts are inserted flagged missing and never reach the pending-dispatchable set.

- [ ] **T-2.5 — Strict filtering (`is_usa_job`, `matches_strict_filter`) & persistence**
  - **Priority:** P0
  - **Target File(s):** `linkedin_scraper.py`; writes `recruiters.csv`
  - **Deliverable / Implementation Steps:** `is_usa_job(post)`: reject on any `NON_USA_INDICATORS` hit, accept on US city/state or explicit US term. `matches_strict_filter(post, candidate)`: C2C-eligible only (reject W2/full-time-only), bench-phrase rejection (GOV-4.2 phrases + hotlists), domain match vs `CANDIDATE_ROLES` + `exclusion_keywords`. Insert each lead as a typed dict with exactly the docs/04 7 keys: status `pending` (pass) or `mismatched_role` (domain mismatch) with reason persisted; dedupe re-scrapes of the same post URL per role.
  - **Acceptance Criteria:** Synthetic/seeded set (non-US, W2-only, bench, wrong-domain, one clean US C2C) classifies exactly as expected with reasons in CSV and only the clean lead `pending` (PRD AC-3.1/AC-3.2); re-running the scrape inserts no duplicate lead row.

---

## 4. Phase 3: AI Resume Customization & PDF Compilation

- [ ] **T-3.1 — Source resume loader & section extractors**
  - **Priority:** P0
  - **Target File(s):** `resume_customizer.py`; reads `clients/`, writes working copies to `scratch/`
  - **Deliverable / Implementation Steps:** Resolve the base resume from `CLIENTS[candidate].resume_candidates` (first existing path, DOCX preferred); if PDF-only, convert with `pdf2docx` into `scratch/` (original in `clients/` never modified). Extract the three tailoring targets with `python-docx`: Professional Summary paragraph(s), Project/Experience paragraphs (ordered list), Technical Skills (tables/bullets structurally retained).
  - **Acceptance Criteria:** DOCX and PDF-only inputs both yield the three extracted sections; a resume with a skills table and a bulleted variant extracts with structure/order intact; `clients/` file timestamps/content unchanged after load.

- [ ] **T-3.2 — LLM tailoring client with fallback chain & JSON contract**
  - **Priority:** P0
  - **Target File(s):** `resume_customizer.py`
  - **Deliverable / Implementation Steps:** Implement provider calls via `requests` in fixed order Gemini (`gemini-2.0-flash`) → Groq (`llama-3.3-70b-versatile`) → OpenRouter (`meta-llama/llama-3.3-70b-instruct:free`), each with its own `.env` key, JSON-only prompt carrying JD keywords woven 2–3×/project with historical context preserved (GOV-5.1). Enforce the docs/05 §4.2 schema (`rewritten_summary`, `rewritten_paragraphs`, `rewritten_skills`, no extra keys) with V-1…V-6 validation; any HTTP error/timeout/malformed/schema failure advances the chain; rejected output is never partially applied.
  - **Acceptance Criteria:** Valid responses from each provider (forced one-at-a-time) pass validation and rewrite in order; forced primary failure completes via fallback with the switch logged; malformed-JSON fixture is rejected wholesale; all-providers-failed returns `None` and leaves the record `pending` (docs/09 §5.2 fallback drills).

- [ ] **T-3.3 — Run-level DOCX XML rewriter**
  - **Priority:** P0
  - **Target File(s):** `resume_customizer.py`; writes tailored DOCX to `scratch/`
  - **Deliverable / Implementation Steps:** Apply the validated JSON onto existing DOCX runs: substitute text inside `w:t` runs only, count/order-locked to the extracted paragraphs; preserve font name, font size, bold/italic, underline, colors, paragraph styles, alignment, continuous section boundaries, tables; spacing cleanup (no double spaces/broken line spacing) after substitution.
  - **Acceptance Criteria:** Tailored DOCX opened in Word retains every style of the original (visual diff clean outside rewritten text); paragraph count/order and skills layout match the source; no plain-text rebuild artifacts.

- [ ] **T-3.4 — Locked `docx2pdf` compilation into `scratch/`**
  - **Priority:** P0
  - **Target File(s):** `resume_customizer.py` (using `lock_util.py` from T-1.5); outputs to `scratch/`
  - **Deliverable / Implementation Steps:** Export the tailored DOCX to PDF via `docx2pdf` (MS Word COM) **inside** the `lock_util.py` mutex context; write `CandidateName_Resume_<timestamp>.pdf` (non-ASCII sanitized, traversal-safe basename) to `scratch/` only; log export duration + output path (docs/09 §2.2); `finally`-release the lock.
  - **Acceptance Criteria:** PDF opens and matches the tailored DOCX visually (fonts/bold/italic/tables/spacing); two conversions of one record produce distinct timestamped filenames; hung-WORD recovery path exercised (T-1.5 drill) leaves no partial PDF as the output; `clients/` original untouched.

- [ ] **T-3.5 — Pluggable `*_customizer.py` hook dispatch**
  - **Priority:** P1
  - **Target File(s):** `gmail_sender.py` (`customize_resume()` dispatch, docs/05 §5.3); hook modules `safi_customizer.py`, `tanuja_customizer.py` (pattern)
  - **Deliverable / Implementation Steps:** In the dispatch wrapper: resolve resume → generic tailoring (T-3.1–T-3.3) → if the candidate is mapped to a hook in `client_config.py` (custom tables/layouts), dynamically import `<candidate>_customizer.py` and call `apply_customization(docx_path, candidate_dict, job_description) -> str` → locked COM compile (T-3.4). Hook import/crash failure → log the hook name and continue with the generic DOCX. Prove the generic path hook-free first, then with one real candidate hook.
  - **Acceptance Criteria:** Candidate without mapping compiles via generic path only; candidate with a hook gets its adjustments with styles still preserved; a deliberately crashing hook degrades to the generic DOCX with a logged warning, record still completes.

---

## 5. Phase 4: Outreach Dispatch, Follow-Ups & IMAP Reply Sync

- [ ] **T-4.1 — JD hook generator, attachment sanitizer & timestamped filename builder**
  - **Priority:** P0
  - **Target File(s):** `gmail_sender.py`
  - **Deliverable / Implementation Steps:** Scan each JD against `JD_KEYWORDS` (60+) and select the **top 3 matches** woven into subject/body hooks. Build the attachment name `CandidateName_Resume_<ts>.pdf`: strip non-ASCII characters (prevents malformed `"noname"` MIME, docs/06 §6.1), timestamp for anti-cache uniqueness, confine the source file to `scratch/`.
  - **Acceptance Criteria:** Sample JDs produce subject/body hooks naming their actual top-3 keywords; a name with non-ASCII input is sanitized to a clean ASCII `.pdf` name; two sends never share one attachment filename.

- [ ] **T-4.2 — SMTP transport, gating-safe dispatch & ledger logging**
  - **Priority:** P0
  - **Target File(s):** `gmail_sender.py`; writes `email_sent_history.csv` + `recruiters.csv` status
  - **Deliverable / Implementation Steps:** SMTP to `smtp.gmail.com:587` STARTTLS first, fallback `smtp.gmail.com:465` SSL, auth with `GMAIL_APP_PASSWORD` only after TLS (docs/06 §4.1); **3-second** delay between consecutive sends; CC = candidate (`CLIENTS[].email`), BCC = Admin/Team Lead (GOV-2.3, non-removable); pre-send de-dup `(candidate, recruiter_email)` vs `email_sent_history.csv` (`sent` blocks, `failed` retries, docs/04 §5.2); daily limits enforced; on acceptance capture `message_id` and write/update the thread row (`sent`, `subject`, `timestamp`, `followup_count=0`, `last_followup_at=""`, `replied=0`) and set the lead `sent`; on failure write `failed` and leave the lead retryable. `"SEND"` gate itself is owned by `main.py` (T-5.1) — this module dispatches only post-gate records.
  - **Acceptance Criteria:** Internal-test-address smoke (docs/09 §5.3) received with hooks, CC, BCC, clean attachment; forced 587 failure delivers via 465 with both logged; seeded already-`sent` pair is skipped+logged with no new row; consecutive sends timestamped ≥3s apart; ledger row's `message_id` matches the received message's header.

- [ ] **T-4.3 — `followup_sender.py` threaded follow-ups**
  - **Priority:** P1
  - **Target File(s):** `followup_sender.py`; updates `email_sent_history.csv`
  - **Deliverable / Implementation Steps:** Select rows satisfying `email_sent_status == "sent"` AND `followup_count == 0` AND `replied == 0` AND `timestamp` ≥ X days old (X from config, default 7). Generate the OpenRouter pitch (1–2 sentences, docs/05 §4.4); compose subject `"Re: " + original subject` with `In-Reply-To` = stored `message_id` and `References` chain; send via the T-4.2 SMTP path (CC/BCC, 3s delay, limits) re-attaching the original tailored PDF; on acceptance set `followup_count = 1` and `last_followup_at = now` (original `timestamp` untouched). Pitch failure → skip thread this cycle, count unchanged, logged.
  - **Acceptance Criteria:** Thread at 6 days (X=7) untouched, at 7 days followed up exactly once; received follow-up threads inside the original Gmail thread with raw headers showing both threading headers; second cycle sends nothing more to that thread; replied threads never selected (docs/09 §5.4).

- [ ] **T-4.4 — `imap_reply_detector.py` read-only reply sync (`check_replies()`)**
  - **Priority:** P1
  - **Target File(s):** `imap_reply_detector.py`; updates `email_sent_history.csv.replied`
  - **Deliverable / Implementation Steps:** Compute window start = `MIN(timestamp)` over `sent AND replied == 0` rows, default **now − 30 days** when empty. Connect `imap.gmail.com:993` SSL, select `INBOX` **read-only** (EXAMINE), search `SINCE DD-Mon-YYYY`, batch-fetch up to **100** headers (PEEK) parsed via `email.message_from_bytes`. Correlate by `In-Reply-To`/`References` → `message_id` (subject/sender fallback); on match set `replied = 1` via atomic rewrite. IMAP failure → log, return 0, state untouched. Ordering contract: `main.py` runs this **before** follow-up selection (docs/05 §6.3).
  - **Acceptance Criteria:** Test-inbox reply to the smoke thread flips its row to `replied = 1` on next scan and the log shows window + batch count; mailbox messages are unmoved/unflagged after sync; a same-run follow-up pass then skips that thread (docs/09 §5.5).

---

## 6. Phase 5: CLI Orchestration, Batch Mode & Analytics

- [ ] **T-5.1 — `main.py` interactive Rich CLI, startup validation & `"SEND"` gate**
  - **Priority:** P0
  - **Target File(s):** `main.py`
  - **Deliverable / Implementation Steps:** Rich startup validation view (`.env` names, `session.json` status, `clients/` resume availability per candidate, both CSV schema checks with auto-migration notices — docs/07 §2.3); main menu with header (mode + session + candidate count), **Option 2** wired to `linkedin_login.py`, plus scrape / pending-review / single-candidate outreach / follow-ups / IMAP sync / analytics entries (remaining numbers assigned consistently in code — only 2/8 locked). Pending inspection Rich table with locked columns `# | Recruiter | Email | Role | Status | Post URL | Scraped At` (missing email shown `*(missing)*`, non-dispatchable). Explicit gate panel (mode, candidate, roles, eligible count, daily-limit headroom, CC/BCC routing) requiring literal uppercase `SEND` before any sender call; Test Mode variant gates the render with the TEST banner. Live progress states (scrape passes, tailor/COM stages, 3s cooldown countdown, IMAP batch fetch) per docs/07 §3.3.
  - **Acceptance Criteria:** Startup view correctly reports each check incl. a deliberately broken one (named fix, no traceback); pending table renders seeded rows with correct badges/truncation; typing anything but `SEND` (incl. lowercase) cancels with zero dispatch; `SEND` in Test Mode renders drafts with 0 sends logged as suppressed.

- [ ] **T-5.2 — Option 8 Automated Batch Mode**
  - **Priority:** P0
  - **Target File(s):** `main.py`
  - **Deliverable / Implementation Steps:** Batch prompt sequence: Test/Live selector (Test first) → global daily-limit input (invalid re-prompt; Ctrl+C cancels pre-run) → **single** LinkedIn session initialization (expired aborts batch before any candidate) → iterate all `CLIENTS`: validate config/resume (invalid candidate skipped+logged, batch continues) → headless scrape → filter already-contacted → customize (T-3.5 dispatch) → batch `"SEND"` gate with per-candidate banner (`Candidate n/N`, roles, pending/already-contacted counts) → send → log → `check_replies()` sync → follow-ups → analytics. Ctrl+C between records aborts safely: sent stand, in-flight stays `pending`, summary prints sent/skipped/failed/remaining.
  - **Acceptance Criteria:** Option 8 in Test Mode completes all seeded candidates with 0 dispatches and per-suppression logs; one deliberately broken candidate (missing resume) is skipped while others finish; Ctrl+C abort mid-batch leaves the ledger consistent (docs/09 D-checks pass) with no partial email; Live path behind the same gate respects global + per-candidate caps.

- [ ] **T-5.3 — `analytics.py` KPI computation & dashboard export**
  - **Priority:** P1
  - **Target File(s):** `analytics.py`; output `analytics_report.html`
  - **Deliverable / Implementation Steps:** Aggregate both CSVs per docs/04 §5.5: scraped, pending, filtered (`mismatched_role`), sent, failed, `SUM(followup_count)`, replies (`replied = 1`), reply rate %, follow-up rate, per-candidate breakdowns. Render the docs/07 §5 layout (header with generation timestamp/window/filter summary; six KPI cards; per-candidate table; role distribution; `Scraped → Filtered → Sent → Follow-Up → Replied` funnel; recent activity) as one **self-contained** file — inline `<style>` only, zero external requests, no JS dependency; write via atomic temp+replace; never write either CSV.
  - **Acceptance Criteria:** Report opens offline from `file://` with correct layout/badges; every KPI hand-reconciles against CSV counts (docs/09 §5.6); empty-CSV fresh install renders zeroed metrics instead of crashing; regenerating overwrites cleanly.

---

## 7. Final Verification & Release Sign-Off Tasks

- [ ] **T-6.1 — Test Mode end-to-end dry run**
  - **Priority:** P0
  - **Target File(s):** Whole pipeline (`main.py` Option 8 / single-candidate flow); evidence in `recruiters.csv`, `email_sent_history.csv`, `scratch/`, `analytics_report.html`
  - **Deliverable / Implementation Steps:** Execute the full docs/09 §5 procedure in order for the test candidate: scrape dry run → customize + visual PDF check → internal-test-address email (hooks/CC/BCC/attachment/`message_id`) → threaded follow-up verification → IMAP reply sync to `replied = 1` → dashboard regeneration + reconciliation. Tick off each docs/09 §5.1–§5.6 box as observed; log any failure to its §3 playbook and re-run that stage.
  - **Acceptance Criteria:** Every docs/09 §5 box observed true for the test candidate; zero production (recruiter) dispatches occurred during the dry run; the internal smoke thread shows cold send → follow-up → reply fully threaded/bookkept end to end.

- [ ] **T-6.2 — CSV integrity, de-duplication & secret-protection confirmation (Live gate)**
  - **Priority:** P0
  - **Target File(s):** `recruiters.csv`, `email_sent_history.csv`, `.gitignore`, `.env` (names only)
  - **Deliverable / Implementation Steps:** Run all docs/09 §4 audits D-1…D-7 (headers, UTF-8 widths/multiline, zero duplicate `(recruiter_email, candidate)`/`message_id`, enum validity, timestamp format, orphan-follow-up check, cross-table integrity) and confirm zero findings; verify `.gitignore` still covers `.env`, `session.json`, `clients/`, `scratch/`, both CSVs and that no secret value appears in code/logs (docs/06 §2.2); confirm PRD §9 R-1…R-12 evidence collected. Present the completed T-6.1/T-6.2 evidence for **Admin/Team Lead authorization** of the per-candidate Test → Live switch (GOV-2.2) — this task authorizes nothing by itself.
  - **Acceptance Criteria:** D-1…D-7 all pass on the live CSVs; `.gitignore` verified verbatim; no duplicate `(recruiter_email, candidate)` `sent` rows exist; Admin/Team Lead sign-off recorded against the candidate before any Live dispatch (rollout R-1, docs/10 §4.2).

---

*End of Task Breakdown v1.0 — `docs/11_Task_Breakdown.md` (baselines: `docs/10_Implementation_Plan.md`, `docs/03_TRD.md` … `docs/09_Audits_and_QA.md`)*
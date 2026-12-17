# TEAM_MEMORY.md — Shared Team Memory

## Handoff Entries

### 2026-12-17 — document-manager-team

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `docs/01_PRD.md` — Product Requirements Document v1.0 for the Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System, US C2C), with 9 specified sections, FR-1…FR-8, NFRs, constraints/assumptions/risks, and release-readiness criteria; no invented unrelated features.
- **Files Created / Modified:**
  - Created: `docs/01_PRD.md` (PRD v1.0, Sections 1–9)
  - Created: `TEAM_MEMORY.md` (this file; did not exist before this turn)
  - Created: `PROJECT_STATE.md` (did not exist before this turn)
- **Pre-Work Inspection (verified on disk):** Project root `C:\Users\Aashu\Desktop\Recruitment and Outreach` was empty at start; no `TEAM_MEMORY.md`, `PROJECT_STATE.md`, `PRD.md`, `DESIGN_SYSTEM.md`, `ARCHITECTURE.md`, or source modules existed. Skill loaded silently from `C:\Users\Aashu\.config\opencode\skills\document-manager-team\SKILL.md`. PRD filenames below are therefore the **specified v1.0 contracts from the blueprint**, not claims about files already on disk.
- **Key Contracts / Decisions Locked (in `docs/01_PRD.md`):**
  - Product: Recruitment and Outreach Automation System; Version 1.0; Windows 10/11 + Python 3.10+ + Licensed MS Word; Client Application Mode for US C2C contract roles.
  - Entry point `main.py`: interactive CLI menu + Option 8 Automated Batch Mode; hard human gate — operator must type `"SEND"`; no auto-send.
  - Modules: `linkedin_login.py` → `session.json`; `linkedin_scraper.py` (Playwright Chromium, last 24h, `geoUrn=103644278`, three-dots clipboard post-URL interceptor); `is_usa_job` / `matches_strict_filter`; `resume_customizer.py` (Gemini → Groq → OpenRouter fallback, run-level DOCX style preservation), `lock_util.py` (Word COM mutex + hung `WINWORD.EXE` recovery), client-specific `*_customizer.py` hooks; `gmail_sender.py` (SMTP STARTTLS 587 → SSL 465 fallback, dynamic JD hooks, ≥3s delay, daily limits, BCC Admin / CC candidate); `followup_sender.py` (`In-Reply-To`/`References`, default 7 days); `imap_reply_detector.py` (IMAP SSL, read-only, sync-before-follow-up ordering).
  - State: flat CSVs `recruiters.csv`, `email_sent_history.csv` with runtime header auto-migration; zero duplicate outreach per candidate enforced against `email_sent_history.csv`.
  - Reporting: `analytics.py` → dark-themed `analytics_report.html`; per-candidate funnel + reply-rate KPIs (Section 3.2).
  - Config/secrets: `client_config.py` (per-candidate roles/resume/limits/interval); Gmail App Password + LLM keys via `.env`; `session.json` local-only.
  - Out of scope: non-US/W2-only scraping, bench-marketing hotlists, cloud SaaS multi-tenant web app, automated LinkedIn DMing/connection requests, send-without-`"SEND"`, Linux/macOS Word COM.
- **Handoff Notes for Next Skill:**
  - Next implementers must treat `docs/01_PRD.md` Sections 5–7 as locked: exact filenames above, FR-1…FR-8 acceptance criteria, NFR fallbacks (SMTP 587→465, LLM Gemini→Groq/OpenRouter, COM lock recovery).
  - No source code exists yet; start from the FR order FR-1 → FR-8 in `PROJECT_STATE.md`. Do not invent features outside Section 5.1; anything new is a PRD revision, not a silent addition.
  - Before Test → Live for any candidate, enforce Section 9 checklist R-1…R-12 (Admin/Team Lead authorizes per candidate).

### 2026-12-17 — document-manager-team (docs/02)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using `docs/01_PRD.md` as baseline, create `docs/02_Project_Flow_Structure.md` — Project & Flow Structure specification with repository layout, end-to-end Mermaid sequence diagram, `main.py` CLI workflows, sub-system flow breakdowns (scraping/clipboard interceptor, resume/Word COM, follow-up/IMAP loop), and component dependency matrix.
- **Files Created / Modified:**
  - Created: `docs/02_Project_Flow_Structure.md` (Sections 1–6, 3 Mermaid diagrams + 1 sequence diagram)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/02 to verified-on-disk table, locked structure decisions, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md`, `PROJECT_STATE.md`, and full `docs/01_PRD.md` before writing; root contained only those three files plus `docs/01_PRD.md` — no source modules exist yet, so §2 paths remain specified v1.0 contracts (noted in doc §1.3). No `PRD.md`/`DESIGN_SYSTEM.md`/`ARCHITECTURE.md` at root.
- **Key Contracts / Decisions Locked (in `docs/02_Project_Flow_Structure.md`):**
  - Layout: root modules `main.py`, `client_config.py`, `linkedin_login.py`, `linkedin_scraper.py`, `gmail_sender.py`, `resume_customizer.py`, `followup_sender.py`, `imap_reply_detector.py`, `analytics.py`, `lock_util.py`; hooks `safi_customizer.py`, `tanuja_customizer.py` (extensible `*_customizer.py`); state/config `.env`, `requirements.txt`, `session.json`, `recruiters.csv`, `email_sent_history.csv`, `analytics_report.html`; dirs `clients/` (read-only base resumes), `scratch/` (timestamped DOCX/PDF working area), `docs/` (`01_PRD.md`, `02_Project_Flow_Structure.md`).
  - End-to-end sequence (§3): Operator → `main.py` → `session.json` auth → USA scrape/filter → `recruiters.csv` → inspect pending → `"SEND"` → SMTP + de-dup vs `email_sent_history.csv` → loop (`customize_resume()` → COM-lock PDF → JD hook → send CC/BCC → record) → `check_replies()` → `replied=1`.
  - CLI flows (§4): Option 2 headful first-time auth (2FA/CAPTCHA → `session.json` → headless reuse); Single-Candidate Pipeline; Option 8 Batch (Test/Live + global daily limit, session once, iterate `client_config.py`, validate, headless scrape, filter already-contacted, customize, `"SEND"` gate, send, log); standalone follow-ups/reply-sync/dashboard.
  - §5.1 Scraping: query → `geoUrn=103644278`/24h → 6 scrolls + "See more" → centre card → three-dots → "Copy link" → clipboard sanitize → `mailto:`/regex email → `is_usa_job` & `matches_strict_filter`.
  - §5.2 Resume/COM: PDF→DOCX via `pdf2docx` if PDF-only → section extraction → Gemini/Groq/OpenRouter JSON rewrite → run-level XML preservation → client hook → `lock_util.py` mutex → `taskkill /f /im winword.exe` recovery → `docx2pdf` → timestamped PDF in `scratch/`.
  - §5.3 Follow-up/IMAP loop: sync-first ordering; IMAP `SINCE DD-Mon-YYYY` read-only batch fetch of 100 → `replied=1`; eligibility `sent` + `followup_count == 0` + `replied == 0` + age ≥ X days (default 7); OpenRouter pitch; `In-Reply-To`/`References` + `"Re: "`; SMTP send; ledger + `followup_count` update.
  - §6 Dependency matrix: `main.py` sole orchestrator (delegates all I/O, calls the 7 downstream modules); externals Playwright, Gemini/Groq/OpenRouter, Gmail SMTP (587→465), Gmail IMAP SSL, MS Word COM, OS clipboard — each with PRD fallback.
- **Handoff Notes for Next Skill:**
  - Implementation order unchanged (FR-1→FR-8 per `PROJECT_STATE.md`); use docs/02 §2 tree verbatim for filenames/placement and §4/§5 flows for runtime ordering — especially sync-before-follow-up and `"SEND"` gate before every dispatch, including Option 8.
  - New candidate = new `clients/` resume + `client_config.py` entry + optional `<candidate>_customizer.py` hook; do not restructure root layout without a doc revision.

### 2026-12-17 — document-manager-team (docs/03)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using `docs/01_PRD.md` and `docs/02_Project_Flow_Structure.md` as context, create `docs/03_TRD.md` — Technical Requirements Document with exact blueprint versions, env vars, selectors, regexes, models, ports, JSON contract, and failure-mode mitigations.
- **Files Created / Modified:**
  - Created: `docs/03_TRD.md` (Sections 1–7)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/03 to verified-on-disk table, locked technical contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md`, `PROJECT_STATE.md`, and `docs/02_Project_Flow_Structure.md` in full this turn (PRD read in full in the docs/01 turn and honored via §§/FRs cited in docs/02); root contained only `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`, `TEAM_MEMORY.md`, `PROJECT_STATE.md` — no source code, `requirements.txt`, or `.env` exists yet, so all technical values in the TRD are specified v1.0 contracts from the blueprint.
- **Key Contracts / Decisions Locked (in `docs/03_TRD.md`):**
  - Stack (§1): Windows + licensed MS Word (COM/`docx2pdf`), Python 3.10+, CLI local pipeline, flat CSV state, `main.py` sole orchestrator.
  - Dependencies (§2.1): `playwright>=1.40.0`, `pandas>=2.0.0`, `python-dotenv>=1.0.0`, `beautifulsoup4>=4.12.0`, `rich>=13.0.0`, `pypdf>=3.17.0`, `python-docx>=1.0.0`, `pdf2docx>=0.5.6`, `docx2pdf>=0.1.8`, `requests>=2.31.0`; mandatory post-install `playwright install`.
  - `.env` (§2.2): `LINKEDIN_EMAIL`, `LINKEDIN_PASSWORD`, `GMAIL_EMAIL`, `GMAIL_APP_PASSWORD`, `GEMINI_API_KEY`, `GEMINI_MODEL=gemini-2.0-flash`, `GROQ_API_KEY`, `GROQ_MODEL=llama-3.3-70b-versatile`, `OPENROUTER_API_KEY`, `OPENROUTER_MODEL=meta-llama/llama-3.3-70b-instruct:free`.
  - Scraper (§3): headful login → global-navigation detection → `session.json` → headless reuse; query `"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"`, last 24h, sort-by-date, `geoUrn=103644278`; 6 scrolls + "See more"; three-dots `button[aria-label*='control menu for post']` → "Copy link" → `navigator.clipboard.writeText('')`+`readText()` → strip query params; email `mailto:` first then regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` over whitespace text nodes, `/in/` slug → recruiter name; `NON_USA_INDICATORS` (Pune/Noida/India/Canada) vs US city/state or explicit US terms; bench phrases excluded; `mismatched_role` flag.
  - Documents (§4): `pdf2docx` when PDF-only; extract Professional Summary / Project-Experience paragraphs / Technical Skills (tables+bullets); fallback Gemini→Groq→OpenRouter; JSON contract `rewritten_summary`/`rewritten_paragraphs`/`rewritten_skills`, JD keywords 2–3×/project, history preserved; run-level XML rewrite preserving font/size/bold/italic/underline/colors/styles/alignment/continuous section boundaries + spacing cleanup; `docx2pdf`→`scratch/` under `lock_util.py` file mutex, `taskkill /f /im winword.exe` recovery; dynamic `*_customizer.py` dispatch (`safi_`, `tanuja_`).
  - Mail (§5): `JD_KEYWORDS` 60+, top-3 hooks; SMTP `smtp.gmail.com:587` STARTTLS→`465` SSL, 3s delay, candidate/team-lead CC, admin BCC, sanitized `CandidateName_Resume_<timestamp>.pdf`; follow-up eligibility `email_sent_status=="sent"`+`followup_count==0`+`replied==0`+≥X days (default 7), OpenRouter 1–2 sentence pitch, `"Re: "`+`In-Reply-To`/`References` original `Message-ID`; IMAP `imap.gmail.com:993` SSL read-only `INBOX`, oldest-unreplied (default 30d) `SINCE DD-Mon-YYYY`, batch-100 headers via `email.message_from_bytes`, `replied=1`.
  - Config/state (§6): `CLIENTS` + `CANDIDATE_ROLES`, CSV header auto-migration, `(candidate,recipient)` de-dup vs `email_sent_history.csv`, Option 8 batch, dark `analytics_report.html`.
  - Resilience (§7, F-1…F-8): auth expiry/CAPTCHA, clipboard failure, malformed LLM JSON (reject→next provider, record stays pending), LLM rate-limit chain, COM lock/hang (`taskkill` + finally-release), SMTP 587→465 (never mark unsent as sent), IMAP latency (window anchor + 100-cap, state unchanged on error), DOM-change selector centralization.
- **Handoff Notes for Next Skill:**
  - Implement strictly to TRD §2–§6 values (versions, models, selector, regex, host:ports, JSON keys, filenames) — these supersede any defaults a library picks; deviate only via doc revision.
  - Build order unchanged (FR-1→FR-8); TRD §3/§4/§5 give per-module acceptance-level detail to code against, docs/02 §5 gives flow ordering they must satisfy.

### 2026-12-17 — document-manager-team (docs/04)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/01–03 as context, create `docs/04_Database_Schema.md` — Local Database Schema Specification with exact flat-CSV columns/types/enums/defaults, Mermaid `erDiagram`, 2-row sample snippets per table, query/de-dup rules per module, auto-migration, and encoding/concurrency rules.
- **Files Created / Modified:**
  - Created: `docs/04_Database_Schema.md` (Sections 1–7)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/04 to verified-on-disk table, locked schema contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; root contained only docs/01–03 + memory/state files — neither CSV exists yet, so §3/§4 definitions are the canonical v1.0 headers to create from. Sample CSV snippets machine-validated with Python `csv` parser (all widths consistent: recruiters 7 cols, history 12 cols).
- **Key Contracts / Decisions Locked (in `docs/04_Database_Schema.md`):**
  - Architecture (§1): two flat CSVs are the only system of record; `session.json` is separate credential-equivalent Playwright state (not DB state); `analytics_report.html` is derived/read-only-regenerable output.
  - Relationship (§2): logical join on `recruiter_email`, always scoped by `candidate` (history) + `role` (both); no enforced FKs; one scraper lead → 0..1 history thread per candidate.
  - `recruiters.csv` (§3, exactly 7 cols in order): `recruiter_name` (from `/in/` link, nullable), `recruiter_email` (`mailto:`/regex, nullable at insert but required for dispatch), `role`, `post_url` (cleaned), `job_description` (raw, CSV-quoted multiline), `email_sent_status` enum `pending|sent|failed|mismatched_role` (insert default `pending`), `timestamp` `YYYY-MM-DD HH:MM:SS`.
  - `email_sent_history.csv` (§4, exactly 12 cols in order): `recruiter_name`, `recruiter_email` (PK scoped per candidate → unique `(candidate, recruiter_email)`), `role`, `post_url`, `candidate`, `email_sent_status` enum `sent|failed`, `timestamp` (immutable cold-send time), `subject`, `message_id` (unique; threading), `followup_count` int default `0`, `last_followup_at` (empty while count=0), `replied` int `0|1` default `0`.
  - Query patterns (§5): scraper inserts `pending`/`mismatched_role`; gmail de-dup `EXISTS(candidate, recruiter_email, status=sent)` before dispatch (`failed` rows don't block retry); follow-up selects history `sent AND followup_count==0 AND replied==0 AND timestamp ≤ now−X days` (default 7); IMAP anchor `MIN(timestamp)` over sent+unreplied else now−30d, sets `replied=1`; analytics formulas (scraped/pending/filtered from recruiters; sent/failed/`SUM(followup_count)`/replies/rates from history).
  - Migration (§6): `main.py` startup check — missing file → canonical header only; missing columns appended in canonical order with safe defaults (`followup_count`/`replied`=`0`, recruiters status=`pending`, history status/timestamp=`""`, strings=`""`), rows never dropped/reordered/altered; duplicate headers de-duped first-wins, extra columns preserved.
  - Integrity (§7): `encoding="utf-8"` + `newline=""`, `QUOTE_MINIMAL` escaping, same-dir temp file + `os.replace` atomic rewrites, timestamped pre-batch backups recommended, NO CSV locking (`lock_util.py` mutex is Word-COM only), Excel-must-be-closed rule, crash-between-SMTP-and-ledger resolved by next-run de-dup recheck.
- **Handoff Notes for Next Skill:**
  - **Canonicalization note:** this blueprint schema supersedes docs/02–03 prose that placed `followup_count`/`replied`/`message_id` updates in `recruiters.csv` — they live **only** in `email_sent_history.csv`; `recruiters.csv` carries just the 7 §3 columns. Code to docs/04 §3/§4 headers verbatim.
  - Canonical header constants (§§3–4 first lines) are the migration source of truth; create both CSVs with exactly those headers on first run.

### 2026-12-17 — document-manager-team (docs/05)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/03_TRD + docs/04_Database_Schema as context, create `docs/05_Backend_Schema.md` — Backend Schema & Module Contracts with exact `client_config.py` fields, per-module function/I/O contracts, LLM JSON schema + fallbacks, customizer hook interface, and error/logging rules.
- **Files Created / Modified:**
  - Created: `docs/05_Backend_Schema.md` (Sections 1–6)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/05 to verified-on-disk table, locked backend contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; docs/03+docs/04 content honored from prior turns (TRD models/ports/selectors, docs/04 canonical headers/query rules). Root still contains docs only — no source modules, so all signatures below are specified contracts. The LLM JSON-schema code block in §4.2 was machine-validated (`json.loads` OK).
- **Key Contracts / Decisions Locked (in `docs/05_Backend_Schema.md`):**
  - Architecture (§1): decoupled modules communicating only via (a) typed dicts/lists with canonical docs/04 keys + `YYYY-MM-DD HH:MM:SS` timestamps, (b) the two flat CSVs (UTF-8/`newline=""`, atomic rewrites), (c) `lock_util.py` mutex (Word COM only, not a CSV lock); `main.py` sole orchestrator, no callbacks into it.
  - Config (§2): `CLIENTS` record fields exactly `name,email,phone,linkedin,location,relocation,work_auth,availability,experience,resume_candidates` (list[str] paths under `clients/`, DOCX preferred); `CANDIDATE_ROLES` fields `primary_role,search_roles,exclusion_keywords`; globals `JD_KEYWORDS` (60+ list), `NON_USA_INDICATORS` (Pune/Noida/India/Canada…), bench-marketing phrase list. Operational settings (daily limit, X days, Admin BCC, hook mapping) remain client_config per TRD §6.1, separate from profile record.
  - Module contracts (§3, per module: core functions/inputs/returns/side effects/error handling): `linkedin_login` headful→global-nav→`session.json`; scraper query builder+6 passes/"See more"+clipboard interceptor+extraction+`is_usa_job()`/`matches_strict_filter()`→`recruiters.csv` (`pending`/`mismatched_role`); `resume_customizer.customize_resume` generic path (`pdf2docx`, section extraction, LLM chain, run-level XML, `docx2pdf`→`scratch/`); `lock_util` mutex CM + `taskkill /f /im winword.exe`; `gmail_sender.customize_resume()` dispatch entry, top-3 JD hooks, `(candidate,recruiter_email)` sent-only de-dup, SMTP 587→465, sanitized `CandidateName_Resume_<ts>.pdf`, CC/BCC, 3s delay; `followup_sender` history eligibility (default X=7) + `"Re: "`/`In-Reply-To`/`References`; `imap_reply_detector.check_replies()` (MIN unreplied else now−30d, `imap.gmail.com:993`, `SINCE DD-Mon-YYYY`, batch-100 `email.message_from_bytes`, `replied=1`); `analytics.py` docs/04 §5.5 aggregations→`analytics_report.html`; `main.py` menu/`"SEND"` gate/Option 8.
  - LLM contract (§4): Gemini `gemini-2.0-flash`→Groq `llama-3.3-70b-versatile`→OpenRouter `meta-llama/llama-3.3-70b-instruct:free`; exact JSON schema `rewritten_summary` (str), `rewritten_paragraphs` (array, count/order == extracted), `rewritten_skills` (array matching layout), additionalProperties=false; validation V-1…V-6 (strict parse, exact key set, non-empty, paragraph count/order, skills shape, no placeholders); fallback triggers = HTTP error/429/5xx, timeout, malformed JSON, schema violation; OpenRouter follow-up pitch = plain text 1–2 sentences, no chain (skip thread on failure).
  - Hook interface (§5): `apply_customization(docx_path: str, candidate: dict, job_description: str) -> str` required in every `*_customizer.py` (`safi_`, `tanuja_`); gmail `customize_resume()` dispatch = resolve resume → generic tailoring → optional dynamic hook import for custom tables/layouts (failure → generic DOCX) → locked COM compile → PDF path/`None`.
  - Error/logging (§6): return patterns (success value / `False` expected rejection / `None` exhausted fallbacks / empty-list-or-0 / exception = fatal-startup-only in main); per-record try/except so one failure never crashes a batch, state advances only on confirmed success; strict inter-module rules (canonical keys, timestamp format, IMAP-before-follow-up, SEND gate in main only, enums closed set); logging must include module+stage+candidate+record identity, log skips/fallbacks with trigger, never log secrets/session/bodies.
- **Handoff Notes for Next Skill:**
  - Code modules to §3 return contracts and §6.1 patterns literally; §5 signature is the hook contract implementers must match in `safi_customizer.py`/`tanuja_customizer.py`.
  - §2 profile fields supersede earlier generic `client_config` descriptions in docs/02–03 (e.g. single resume path → `resume_candidates` list, role string → `CANDIDATE_ROLES` record); keep TRD §6.1 operational settings alongside, not inside, the profile record.

### 2026-12-17 — document-manager-team (docs/06)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/03–05 as context, create `docs/06_Auth_Security_Schema.md` — Authentication & Security Schema with exact env vars/ports/protocols, session handling, transport rules, AI data minimization, sanitization, privacy, and risk matrix.
- **Files Created / Modified:**
  - Created: `docs/06_Auth_Security_Schema.md` (Sections 1–8)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/06 to verified-on-disk table, locked security contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; docs/03–05 contracts honored (TRD ports/models/selectors, docs/04 canonical headers, docs/05 module/logging rules). Root still docs-only — no `.env`, `.gitignore`, `session.json`, or code exists yet, so all rules below are specified contracts for implementation.
- **Key Contracts / Decisions Locked (in `docs/06_Auth_Security_Schema.md`):**
  - Trust boundary (§1): trusted single-operator Windows workstation vs untrusted LinkedIn/Gmail/LLM services; no web server, no listening ports, no app-level multi-tenant auth/JWT/RBAC; secrets never cross outbound; inbound DOM/JD/LLM/mail content treated untrusted until validated.
  - Secrets (§2): `.env` vars `LINKEDIN_EMAIL/PASSWORD`, `GMAIL_EMAIL`, `GMAIL_APP_PASSWORD` (Google App Password only, 2-Step Verification required, main Google password never stored/used, independently revocable), `GEMINI_API_KEY`, `GROQ_API_KEY`, `OPENROUTER_API_KEY`; mandatory `.gitignore` minimum `.env, session.json, clients/, scratch/, recruiters.csv, email_sent_history.csv`; no hardcoded secrets, no secret logging, per-credential least-privilege rotation; `client_config.py` flagged as PII-bearing local config.
  - LinkedIn (§3): Option 2 headful flow, prefill + manual-entry fallback (browser only, never console), interactive CAPTCHA/2FA operator-completed (no automated retries), global-navigation detection gates `session.json` write; `session.json` = cookies+local storage, credential-equivalent, gitignored/local-only, headless reuse validates before scrape (expiry → abort, no partial writes); re-auth = fresh Option 2 overwrite on success; compromise = delete file + revoke sessions in LinkedIn settings.
  - Gmail (§4): SMTP `smtp.gmail.com:587` STARTTLS (TLS before auth) primary, `smtp.gmail.com:465` SSL fallback, no plaintext path; IMAP `imap.gmail.com:993` SSL, `INBOX` EXAMINE/read-only + `BODY.PEEK` batch-100 so detection cannot delete/move/flag; anti-abuse = 3s delay + per-candidate/Option-8 daily limits + `SEND` gate + `(candidate,recruiter_email)` de-dup.
  - AI APIs (§5): HTTPS only, own-provider key only per attempt (Gemini `gemini-2.0-flash` header/`key` param, Groq `llama-3.3-70b-versatile` + OpenRouter `meta-llama/llama-3.3-70b-instruct:free` Bearer), fallback never replays keys across providers; minimization = extracted Summary/Projects/Skills + JD only, never credentials/session/CSVs/other candidates/`CLIENTS` contact fields/full files; LLM output validated before use.
  - Sanitization/files (§6): non-ASCII stripped from attachment names (prevents malformed `"noname"` MIME), `CandidateName_Resume_<timestamp>.pdf` anti-cache naming, attachments confined to `scratch/`; writes only in `scratch/` with separator/`..`-sanitized basenames, `clients/` read-only by construction, COM-crash artifacts never attached (mutex+`taskkill` recovery restart); clipboard clear-before-read (`writeText('')`→Copy→`readText()`), query-param stripping + LinkedIn-URL canonicalization, raw clipboard never stored/logged.
  - Privacy (§7): PII inventory per location (client_config profile fields, `clients/`+`scratch/` resumes, both CSVs, aggregates-only report); CC candidate (transparency to data subject) / BCC Admin-Team Lead (invisible audit) system-enforced, non-removable at SEND prompt, ledger-reconstructible.
  - Risks (§8, S-1…S-8): git credential leakage (High), `session.json` hijacking (High), Gmail App Password compromise (High), accidental bulk send (High), Word COM crash artifacts (Medium), LLM data exposure (Medium), clipboard leakage (Medium), path traversal/overwrite (Medium) — each with concrete mitigation incl. rotation/revocation incident actions.
- **Handoff Notes for Next Skill:**
  - Implementers: create `.gitignore` with the §2.2 six entries before any git init/sharing; never log/print `.env` values, session contents, or email bodies (docs/05 §6.4); IMAP must use `readonly=True` EXAMINE + PEEK fetches exactly as §4.2.
  - Setup prerequisite for first Live run: Google 2-Step Verification enabled + App Password generated (main password is a hard reject); LinkedIn challenges are operator-in-browser only — no CAPTCHA-solving code paths to build.

### 2026-12-17 — document-manager-team (docs/07)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/01, docs/02, docs/05 as context, create `docs/07_UI_UX_Design.md` — UI/UX spec for both surfaces (Rich CLI in `main.py` + dark `analytics_report.html` from `analytics.py`): palette, menu/startup wireframes, SEND gate, Option 8 prompts, progress states, pending table, error/empty states, dashboard layout/visual system, accessibility checklist.
- **Files Created / Modified:**
  - Created: `docs/07_UI_UX_Design.md` (Sections 1–6)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/07 to verified-on-disk table, locked UI contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; docs/01/02/05 honored (menu Option 2/8 numbering is the only locked numbering — other menu entries deliberately unnumbered in wireframe to avoid inventing conflicts). Root still docs-only; no `main.py`/`analytics.py`/HTML exists, so all wireframes/copy are specified contracts. docs/06 security gate rules (SEND-only, Test=0 dispatch) and docs/04 metric definitions are the cross-refs used.
- **Key Contracts / Decisions Locked (in `docs/07_UI_UX_Design.md`):**
  - Philosophy (§1): minimal/high-signal/zero-clutter; safety gate before irreversible dispatch; scannable status hierarchy; named progress for slow ops; quiet dark reporting, no neon/template styling.
  - CLI (§2): Rich Panel/Table/Progress/Prompt; palette `pending`=yellow PENDING, `sent`=green SENT, `failed`=red FAILED, `mismatched_role`=dim FILTERED, `replied=1`=REPLIED badge, warnings `WARNING:`, errors `ERROR:`, persistent TEST banner (`TEST MODE — NO EMAILS WILL BE SENT`) vs red LIVE banner; main-menu wireframe header always = mode + session state + candidate count (Option 2 login, unnumbered scrape/review/single/follow-ups/IMAP/analytics entries, Option 8 full pipeline); startup validation view checks `.env` (names only), `session.json`, `clients/` resumes per candidate, both CSV schemas with auto-migration notes.
  - Flows (§3): SEND gate panel = mode + candidate + roles + eligible count + daily-limit headroom + CC/BCC routing, literal uppercase `SEND` only (anything else cancels once, no retry loop), Test variant gates the render; Option 8 = Test-first mode selector → global daily-limit input (invalid re-prompt, Ctrl+C cancels pre-run) → session init once (expired aborts batch) → per-candidate banner `Candidate n/N` → Ctrl+C safe abort between records with sent/skipped/failed/remaining summary; progress states for 6-pass scrape (tally counts), per-record LLM provider→COM stages, visible 3s SMTP cooldown countdown, IMAP batch-100 fetch with window date; pending table columns locked `# | Recruiter | Email | Role | Status | Post URL | Scraped At`, missing email = `*(missing)*` non-dispatchable, URL display-truncation only.
  - Errors (§4): what→why→next-action copy, ≤2 lines, no tracebacks/secrets; exact states for expired session (→Option 2), missing `clients/` resume (candidate skipped), LLM fallback warnings naming providers/models (all-fail → pending), WINWORD recovery notice, SMTP 587→465 notice (both fail → pending, never sent), zero-pending empty state naming scope + remedy.
  - Dashboard (§5): wireframe with header (title/generated/window/filter summary), 6 KPI cards (Total Scraped, Eligible/Pending, Total Sent, Follow-Ups Sent, Replies Detected, Reply Rate % per docs/04 §5.5), per-candidate table, role distribution, funnel `Scraped → Filtered → Sent → Follow-Up → Replied`, recent activity; visuals = charcoal/slate layered surfaces (#101216→#171a1f class), muted 1px borders, desaturated status accents, system font stack, tabular numerals, 8px rhythm, text pills; single self-contained file, inline CSS only, zero CDN/webfont/images/JS, offline `file://` portable.
  - Accessibility (§6, A-1…A-7): ≥4.5:1 HTML text contrast, non-color-only TEXT badges everywhere, scan-speed rules, copy = CSV/metric names verbatim, keyboard-only CLI + Ctrl+C abort, no hidden state (mode/session/candidate/window always echoed), long-value truncation/wrapping rules.
- **Handoff Notes for Next Skill:**
  - Implement `main.py` Rich views to §§2–4 wireframes/copy verbatim (palette labels, SEND panel fields, table columns); only Options 2/8 numbers are locked — assign remaining menu numbers once, consistently, in code only.
  - `analytics.py` must emit §5 as one offline file (inline `<style>`, no external refs) using docs/04 §5.5 metric definitions; regenerate overwrites, never appends.

### 2026-12-17 — document-manager-team (docs/08)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/01, docs/04, docs/05, docs/06 as context, create `docs/08_Governance_Rules.md` — Governance Rules & Operational Policies with enforceable rule IDs across human-in-the-loop, rate limits, scraping scope, AI truthfulness, concurrency, and schema/change control, plus compliance summary table.
- **Files Created / Modified:**
  - Created: `docs/08_Governance_Rules.md` (Sections 1–7, rules GOV-2.1…GOV-7.3 = 20 rules)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/08 to verified-on-disk table, locked governance rules, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; baselines honored (PRD gates/limits, docs/04 headers/queries/migration, docs/05 contracts, docs/06 CC/BCC + session rules). Root still docs-only (01–07) — no code/config/CSVs exist, so rules are specified contracts. Machine-checked: all 20 GOV IDs appear in body + §7.3 summary table, all exact phrases/values present, no placeholders.
- **Key Contracts / Decisions Locked (in `docs/08_Governance_Rules.md`):**
  - Scope (§1): rules govern only C2C sourcing/tailoring/outreach for registered candidates; PRD non-goals O-1…O-6 restated as prohibited boundaries; principles P-1…P-7; violation default = stop affected op, preserve state (`pending`/eligible/excluded), log — never silent workaround.
  - Human-in-the-loop (§2): GOV-2.1 literal uppercase `SEND` after inspecting pending records, enforced `main.py`, no bypass; GOV-2.2 Test Mode mandatory on onboarding/`client_config.py` change/`*_customizer.py` add-or-change, Live only after PRD §9 R-1…R-12 + Admin authorization per candidate; GOV-2.3 CC candidate + BCC Admin/Team Lead on every cold/follow-up, sender-enforced non-removable.
  - Rates (§3): GOV-3.1 ≥3s sleep between SMTP sends (`gmail_sender.py`, incl. follow-up path + 465 fallback); GOV-3.2 Option 8 global + per-candidate daily caps as hard stops (records stay `pending`, no burst catch-up); GOV-3.3 follow-up only if `sent`+`followup_count==0`+`replied==0`+age ≥X default 7, max one/thread/cycle, IMAP sync-first; GOV-3.4 `(candidate,recruiter_email)` sent-only de-dup vs `email_sent_history.csv`, `failed` doesn't block retry.
  - Scraping (§4): GOV-4.1 US C2C only (`geoUrn=103644278`, 24h, sort-by-date, C2C query, `NON_USA_INDICATORS` Pune/Noida/India/Canada…); GOV-4.2 reject `"on my bench"|"candidate available"|"marketing my consultant"`/hotlists/full-time+W2-only; GOV-4.3 domain mismatch → `mismatched_role` (candidate-specific, e.g. QA/Salesforce/DevOps vs developer), never queued; GOV-4.4 ≤6 scroll passes, headless `session.json` reuse, manual CAPTCHA/2FA via Option 2 only, expiry aborts pre-write.
  - AI truthfulness (§5): GOV-5.1 keywords 2–3×/project + rephrase only, preserve titles/employers/dates/scope, fabrication (roles/employers/degrees/dates/skills) prohibited, V-1…V-6 machine gate + Operator SEND-gate inspection as final check, provider chain Gemini→Groq→OpenRouter models locked; GOV-5.2 `clients/` read-only, outputs exclusively `scratch/`; GOV-5.3 run-level XML only (fonts/sizes/bold/italic/colors/styles/alignment/section boundaries preserved).
  - Resources (§6): GOV-6.1 every `docx2pdf`/COM call under `lock_util.py` mutex, finally-release; GOV-6.2 `taskkill /f /im winword.exe` authorized strictly in lock_util recovery windows (pre-conversion stale / hung-conversion / post-conversion lock-owned cleanup), never general kill; GOV-6.3 single `main.py` instance, no simultaneous CSV writers, Excel closed, atomic temp+replace (mutex is COM-only, not CSV lock).
  - Retention/change (§7): GOV-7.1 append-only auto-migration (canonical order, safe defaults, rows preserved; doc→constants→code order); GOV-7.2 onboarding requires verified `CLIENTS`+`CANDIDATE_ROLES` + resolvable `resume_candidates` + Test verification + PRD §9 auth, else candidate excluded from batch; GOV-7.3 retention = local append-only ledger never silently edited/deleted, no auto purge in v1.0, timestamped pre-batch backups, `scratch/` kept for re-attachment, report freely regenerable.
  - Compliance table (§7.3): all 20 rules mapped Rule ID × Category × Enforced By (module) × Hard Limit/Condition × Violation Action.
- **Handoff Notes for Next Skill:**
  - Implementers: encode GOV IDs as the enforcement checklist — each rule's module in §7.3 is where its check belongs; violation actions are stop/preserve/log (never auto-repair by sending/editing state).
  - Operators/admins: any `client_config.py` or `*_customizer.py` change resets that candidate to Test Mode verification (GOV-2.2) — there is no config-only path to Live.

### 2026-12-17 — document-manager-team (docs/09)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/03, docs/04, docs/06, docs/08 as context, create `docs/09_Audits_and_QA.md` — Audits, Logging & QA Validation Checklist: structured logging per stage, 7 failure playbooks, D-1…D-7 data-integrity audits, checkbox Pre-Live gate (§5.1–5.6), post-run routine.
- **Files Created / Modified:**
  - Created: `docs/09_Audits_and_QA.md` (Sections 1–6, 24 checklist boxes)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/09 to verified-on-disk table, locked QA contracts, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; baselines honored (TRD F-1…F-8 failure modes, docs/04 canonical headers/audit predicates, docs/06 redaction/transport rules, docs/08 GOV gates). Root still docs-only (01–08) — no code, logs, or CSVs exist, so log/playbook/checklist content is specified contracts. Machine-checked: all sections, D-1…D-7, exact models/ports/commands, 24 `- [ ]` boxes, no placeholders.
- **Key Contracts / Decisions Locked (in `docs/09_Audits_and_QA.md`):**
  - QA model (§1): stage-gated evidence-based QA per live dependency (LinkedIn DOM, Word COM, Gmail SMTP/IMAP, LLM APIs, CSV state); Test Mode = QA environment (full pipeline, zero production dispatches, per-suppressed-send log), sole live-transport exception = Operator-controlled internal test address; §5 is the operating procedure for PRD §9 R-1…R-12 + GOV-2.2 per-candidate authorization.
  - Logging (§2): common event line `<timestamp> <module> stage= candidate= record= event= outcome= detail=`; locked per-stage fields — scrape (role, `geoUrn=103644278`, cards scanned, emails extracted, `pending` vs `mismatched_role` counts), customization (source path, active provider+model, fallback triggers, V-1…V-6 validation, COM duration + `scratch/` output path), outreach (de-dup skips, port 587 vs 465, `Message-ID`, CC/BCC, `sent`/`failed`, timestamp, cooldown), follow-up/IMAP (eligible scanned/selected, `In-Reply-To`/`References` set, `SINCE DD-Mon-YYYY` window derivation, 100/batch, `replied=1` matches); absolute redaction: no `.env` values (`GMAIL_APP_PASSWORD`, API keys, passwords), no `session.json` cookies, no bodies/raw clipboard.
  - Playbooks (§3, 7 rows × Scenario/Detection/Automated Recovery/Manual Action): COM hang → `lock_util` mutex + `taskkill /f /im winword.exe` retry; session expiry/CAPTCHA/2FA → halt pre-write, Option 2 manual; clipboard failure → skip/log empty URL, loop continues; LLM failure → Gemini `gemini-2.0-flash`→Groq `llama-3.3-70b-versatile`→OpenRouter `meta-llama/llama-3.3-70b-instruct:free`, all-fail stays `pending`; SMTP 587→`smtp.gmail.com:465` SSL; attachment `noname`/caching → non-ASCII strip + `CandidateName_Resume_<ts>.pdf`; CSV header corruption → auto-migration preserving rows.
  - Integrity audits (§4, D-1…D-7): exact canonical headers; UTF-8/`newline=""` parse with 7/12 field widths + multiline JD round-trip; duplicate `(recruiter_email,candidate)` + duplicate `message_id` = 0; enums (`pending|sent|failed|mismatched_role` / `sent|failed`, `replied∈{0,1}`, count≥0); timestamp regex `YYYY-MM-DD HH:MM:SS`; orphan check (`followup_count>0` ⇒ valid `message_id`+`last_followup_at`, count0 ⇒ empty, replied⇒sent); cross-table join/subject/Message-ID/non-empty-email checks. Any failure stops the line until clean.
  - Pre-Live gate (§5, 24 boxes): §5.1 env/`.env`/`playwright install`/Word license/App-Password/`.gitignore`; §5.2 Option2 + scrape dry-run + filtering proof + visual PDF/truthfulness/original-untouched audit + COM recovery drill; §5.3 Test run 0 production sends + de-dup proof + internal-test-address smoke (top-3 hooks, CC/BCC, clean timestamped PDF, ledger `message_id`) + forced 587/LLM fallback drills; §5.4 threading (`Re: `, headers in Gmail, count/last_followup bookkeeping, ≤1/thread); §5.5 IMAP test reply → `replied=1`, read-only proof, suppression proof; §5.6 offline dashboard + hand-reconciled KPIs. Gate = §5 all-checked + PRD §9 + Admin auth; any config/customizer change re-enters at §5.1.
  - Post-run routine (§6): after-every-run failed-send review + count reconciliation; weekly `mismatched_role` false-positive sampling (fixes re-enter Test Mode), `scratch/` confirmed-only cleanup, timestamped CSV backups verified parseable, full §4 re-run + KPI anomaly trace; monthly credential/`session.json`/`.gitignore` sweep.
- **Handoff Notes for Next Skill:**
  - **Reconciliation flagged:** user §5.3 wording "send to internal test address" is implemented as a controlled smoke check (Operator-owned internal mailbox only, SEND gate + full CC/BCC) — it does **not** relax Test Mode's zero-production-dispatch rule (PRD AC-8.4/GOV-2.2); recruiter addresses are never QA targets.
  - Implement logging to §2 field set from the first module (docs/05 §6.4 compatible); §4 D-checks should ship as the startup/post-run audit routine in `main.py`/`analytics.py` verification paths, not as operator ad-hoc scripts.

### 2026-12-17 — document-manager-team (docs/10)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/01–09 as context, create `docs/10_Implementation_Plan.md` — Phased Implementation Plan: dependency-first vertical slices, Phase 1–5 roadmap with gates, Mermaid dependency graph, 12-hour sprint schedule + Test→Live rollout, risk/contingency table, client onboarding playbook.
- **Files Created / Modified:**
  - Created: `docs/10_Implementation_Plan.md` (Sections 1–6)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/10 to verified-on-disk table, locked plan decisions, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; root contained docs/01–09 + memory/state only — no code exists yet, so the plan is the build order for all implementation skills. Machine-checked: all 6 sections, Phases 1–5 + gates G1–G5/G-Live, Mermaid `flowchart LR` present, hours sum verified (1.5+3.5+3.0+2.5+1.5 = 12.0), no placeholders.
- **Key Contracts / Decisions Locked (in `docs/10_Implementation_Plan.md`):**
  - Strategy (§1): dependency-first vertical slices, each phase ending runnable+verifiable in Test Mode before the next starts; linear critical path P1→P2→P3→P4→P5; contracts-before-code (TRD/docs04/docs05/docs08 values), fallbacks/log/D-audits built in per phase; gates G1 Foundation, G2 Leads, G3 Tailored PDF, G4 Dispatch(Test), G5 End-to-End, G-Live rollout authorization.
  - Phase 1 Foundation: `requirements.txt` TRD floors + `playwright install`, operator-filled `.env` + `.gitignore`, `client_config.py` (docs05 §2), CSV migration helpers (canonical 7/12 headers, safe defaults, atomic rewrites), `lock_util.py` mutex + `taskkill /f /im winword.exe`, `clients/`+`scratch/`; exit = startup validation OK + sample conversion + hung-WORD drill + D-1/D-2/D-5.
  - Phase 2 Scraper: `linkedin_login.py`→`session.json` (global-nav gate), query+`geoUrn=103644278`/24h/sort-by-date, 6 passes+"See more", three-dots clipboard interceptor, `mailto:`/regex + `/in/` extraction, `is_usa_job`/`matches_strict_filter` → `pending`/`mismatched_role`; exit = real headless rows + filter proof + clipboard-skip drill.
  - Phase 3 Tailoring: `pdf2docx` if PDF-only, section extraction, Gemini `gemini-2.0-flash`→Groq `llama-3.3-70b-versatile`→OpenRouter `meta-llama/llama-3.3-70b-instruct:free` JSON chain (V-1…V-6), run-level XML preservation, locked `docx2pdf`→`scratch/` `CandidateName_Resume_<ts>.pdf`, `*_customizer.py` dispatch proven hook-free first; exit = forced-fallback rewrite + visual/truthfulness audit + original untouched.
  - Phase 4 Dispatch: `gmail_sender.py` (top-3 `JD_KEYWORDS`, sent-only dedup, SMTP 587 STARTTLS→465 SSL, sanitized timestamped attachment, CC candidate/BCC Admin, 3s delay, ledger `message_id`), `followup_sender.py` (`Re: `+`In-Reply-To`/`References`, OpenRouter pitch, ≥X default7, count bookkeeping), `imap_reply_detector.py` (993 read-only INBOX, SINCE window, batch-100, `replied=1`); exit = Test 0-send + internal-address smoke + forced fallbacks + threading/suppression proofs.
  - Phase 5 Orchestration: `main.py` Rich menu/startup validation/SEND gate/progress/Option 8 (Test-first, global limit, session-once, per-candidate isolation, Ctrl+C abort), `analytics.py`→self-contained dark `analytics_report.html`, docs09 logging + D-1…D-7 wired in; exit = Option8 Test all-candidates + offline reconciliation → G-Live only via docs09 §5 + PRD §9 + Admin auth.
  - Graph/schedule (§§3–4): Mermaid LR with externals Playwright/COM/LLMs/Gmail; critical path P1→P2→P3→P4→P5 with P2 DOM + P3 COM/LLM as schedule risks (sole permitted overlap = P3 build against seeded JD after P2 gate); 12.0h sprint (P1 1.5h/12.5%, P2 3.5h/29.2%, P3 3.0h/25%, P4 2.5h/20.8%, P5 1.5h/12.5%) with per-phase verification checkpoints; rollout R-0 test client+internal inbox → R-1 single Live small cap → R-2 multi-candidate Option 8, no step skipped under time pressure.
  - Risks (§5): COM lockups, DOM/clipboard changes, CAPTCHA/session expiry, LLM JSON/rate limits, SMTP blocks, CSV drift — each mapped to early detection step (phase drills) + rollback/workaround (built-in fallback, selector repair at G2, pending-state preservation, backup restore; never weaken validation/plaintext).
  - Onboarding (§6, 8 steps): collect profile → `CLIENTS` record → `CANDIDATE_ROLES` → resume in `clients/` via `resume_candidates` → optional `<candidate>_customizer.py` (`apply_customization` signature, mapped in config, custom layouts only) → full docs09 §5 Test verification → Admin Live authorization + small-cap ramp → any later change loops back to Test (GOV-2.2).
- **Handoff Notes for Next Skill:**
  - Execute strictly P1→P5 with gates G1–G5 as stop/go checkpoints; do not start Phase 4 dispatch code beyond Test rendering before G3, and no Live send exists before G-Live regardless of sprint pressure.
  - The docs/10 set (01–10) now completes the specification suite; implementation skills should treat PROJECT_STATE "Next Steps" as superseded in ordering detail by docs/10 §2 (same order, finer gates).

### 2026-12-17 — document-manager-team (docs/11)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Using docs/10 (and docs/03–09 as needed), create `docs/11_Task_Breakdown.md` — granular checkbox-ready tasks T-1.1…T-6.2, each with priority, target files, implementation steps, and testable acceptance criteria.
- **Files Created / Modified:**
  - Created: `docs/11_Task_Breakdown.md` (Sections 1–7, 24 tasks)
  - Modified: `TEAM_MEMORY.md` (appended this entry)
  - Modified: `PROJECT_STATE.md` (added docs/11 to verified-on-disk table, locked task decisions, next steps)
- **Pre-Work Inspection (verified on disk):** Read `TEAM_MEMORY.md` + `PROJECT_STATE.md` in full this turn; docs/01–10 confirmed on disk (sizes in PROJECT_STATE). No code exists yet — all 24 tasks correctly start `- [ ]`. Machine-checked: 24 checkbox task lines, 24× (Priority + Target File(s) + Deliverable + Acceptance Criteria), 20×P0 + 4×P1 + 0×P2, all exact selectors/models/ports/commands present, no placeholders. One mid-word line-break typo in T-3.2 acceptance was caught on read-back and fixed.
- **Key Contracts / Decisions Locked (in `docs/11_Task_Breakdown.md`):**
  - Conventions (§1): IDs `T-<phase>.<n>` executed strictly top-to-bottom; P0=MVP blocker, P1=required for full pipeline (PRD-locked: FR-6/FR-7 + FR-8 analytics detail + hook dispatch), P2=post-MVP polish/reporting (reserved, no P2 task blocks MVP); `[ ]` pending / `[x]` complete only when *every* acceptance criterion is observed; no Live until T-6.1+T-6.2 `[x]` + Admin authorization.
  - Phase 1 (T-1.1…T-1.5, all P0): dirs + `requirements.txt` TRD floors + `playwright install` + `.gitignore` six entries; `.env.example` (10 vars, locked model defaults) + loader validation by name-only; `client_config.py` (CLIENTS/CANDIDATE_ROLES/JD_KEYWORDS 60+/NON_USA_INDICATORS/bench phrases, one seeded test candidate); CSV helpers (UTF-8/`newline=""`, canonical 7/12 headers, append-only migration, atomic rewrites, `(recruiter_email,candidate)` dedup helper); `lock_util.py` mutex CM + `taskkill` recovery in GOV-6.2 windows.
  - Phase 2 (T-2.1…T-2.5, all P0): headful login→global-nav→`session.json`; query `"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"` + 24h/sort-by-date/`geoUrn=103644278`, 6 passes+"See more"; three-dots interceptor (`button[aria-label*='control menu for post']`→Copy→`writeText('')`→`readText()`→strip params, safe skip); `/in/` name + `mailto:`/regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` extraction; `is_usa_job`/`matches_strict_filter` → `pending`/`mismatched_role` inserts.
  - Phase 3 (T-3.1…T-3.4 P0, T-3.5 P1): `pdf2docx` loader + Summary/Projects/Skills extractors; LLM chain Gemini `gemini-2.0-flash`→Groq `llama-3.3-70b-versatile`→OpenRouter `meta-llama/llama-3.3-70b-instruct:free` with exact JSON keys + V-1…V-6 wholesale-reject fallback; run-level XML rewriter (font/size/bold/italic/underline/colors/styles/alignment/spacing); locked `docx2pdf`→`scratch/` `CandidateName_Resume_<ts>.pdf`; hook dispatch via `gmail_sender.customize_resume()` + `apply_customization(...)` signature, crash→generic fallback.
  - Phase 4 (T-4.1/T-4.2 P0, T-4.3/T-4.4 P1): top-3 JD hooks + non-ASCII sanitizer + timestamp builder; SMTP 587 STARTTLS→465 SSL, 3s delay, CC/BCC, sent-only dedup, `message_id` ledger capture; followup eligibility (default X=7) + OpenRouter 1–2 sentence pitch + `"Re: "`/`In-Reply-To`/`References` + re-attach + count bookkeeping; IMAP `check_replies()` (oldest-unreplied else 30d, 993 read-only INBOX, `SINCE DD-Mon-YYYY`, batch-100 `message_from_bytes`, `replied=1`).
  - Phase 5 (T-5.1/T-5.2 P0, T-5.3 P1): Rich `main.py` (startup validation, Option 2 hook, pending table `#|Recruiter|Email|Role|Status|Post URL|Scraped At`, literal uppercase `"SEND"` gate); Option 8 (Test-first, global limit, session-once, per-candidate loop, Ctrl+C abort); `analytics.py` docs04 §5.5 KPIs → self-contained dark `analytics_report.html`.
  - Sign-off (§7): T-6.1 Test Mode E2E dry run (scrape→customize→visual PDF→internal test email→threaded follow-up→IMAP sync→dashboard check, zero production sends); T-6.2 D-1…D-7 integrity + zero duplicate `(recruiter_email,candidate)` + `.gitignore` verification + PRD §9 evidence for Admin Test→Live authorization (task itself authorizes nothing).
- **Handoff Notes for Next Skill:**
  - Execute tasks literally in ID order flipping `[ ]`→`[x]` only on observed acceptance; T-3.5 proves hook-free generic path before any hook; T-4.2's SEND gate is owned by T-5.1 (`main.py`) per docs05 §6.3 — sender tasks must not invent their own bypass.
  - Priorities are PRD-locked (20 P0 / 4 P1 / 0 P2): P2 in §1.2 is a reserved definition for post-MVP polish, not a missed assignment.

### 2026-12-17 — document-manager-team (GitHub connection)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Connect workspace to `https://github.com/Aashu31/Recruitment-and-Outreach-Automation-System`.
- **Files Created / Modified:**
  - Created: `.gitignore` (docs/06 §2.2 six entries + `__pycache__/`)
  - Created: `.git/` (local repo, branch `main`)
  - Modified: `TEAM_MEMORY.md` (this entry), `PROJECT_STATE.md` (GitHub bullet)
- **Outcome (verified):** Remote repo confirmed **empty** via `gh repo view` (`isEmpty: true`) before connecting — no overwrite/conflict risk. `git init -b main` + `origin` → `https://github.com/Aashu31/Recruitment-and-Outreach-Automation-System.git` added; initial commit made locally with docs/01–11 + memory/state + `.gitignore` (14 files). **Push blocked (403):** `gh` is authenticated as `aashu3102`, repo owner is `Aashu31` — `Permission ...denied to aashu3102`. Local connection is complete; remote push awaits either (a) `gh auth login` as `Aashu31` then `git push -u origin main`, or (b) adding `aashu3102` as a repo collaborator.
- **Handoff Notes for Next Skill:** Next agent/session: check `git remote -v` + `git status`; if push still pending and credentials fixed, run `git push -u origin main` (includes the local memory/state commit). Never commit `.env`/`session.json`/CSVs/`clients/`/`scratch/` (gitignored).

### 2026-12-17 — document-manager-team (GitHub push retry as Aashu31)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** "push all the files to repo" + confirmed push must be as **Aashu31** to `https://github.com/Aashu31/Recruitment-and-Outreach-Automation-System`.
- **Outcome (verified):** HTTPS retry still denied (`aashu3102` permissions: pull only). Found local SSH setup for the owner account: `~/.ssh/config` host alias `github-aashu31` + key `id_ed25519_aashu31` (comment `Aashu31-github`, SHA256:9OXjKHCtYuaZBCEoROWOA3kHp/f26GbW2ERgLJjhJls). BatchMode SSH test → `Permission denied (publickey)`; non-batch attempt hung >120s at a passphrase prompt ⇒ key is passphrase-protected and **ssh-agent service is Stopped** (starting it needs elevation — `Start-Service ssh-agent` failed). No push occurred; working tree still clean on local `main` (2 commits).
- **Unblock (operator, admin PowerShell):** `Start-Service ssh-agent; ssh-add $env:USERPROFILE\.ssh\id_ed25519_aashu31` (enter passphrase), or `gh auth login` as Aashu31. Then push via SSH alias: `git remote set-url origin git@github-aashu31:Aashu31/Recruitment-and-Outreach-Automation-System.git; git push -u origin main`.
- **Retry note:** operator restated both remote URLs (https + `git@github.com:Aashu31/...`); both push paths re-attempted immediately after — SSH still `Permission denied (publickey)` (agent stopped, key locked), HTTPS still 403 for `aashu3102`. URLs were already correct; blocker is solely credential unlock.
- **Resolution (same day):** operator ran the exact `git remote add` / `branch -M main` / `push -u` sequence — remote/add-branch steps fine, push still 403 as `aashu3102` — then completed a `gh auth login --web` device flow signed in as **Aashu31** (`gh auth status` → `Logged in to github.com account Aashu31`). `git push -u origin main` then **succeeded**: remote `HEAD`/`refs/heads/main` = `e559783`, repo `isEmpty: false`, default branch `main`, pushed 2026-12-17T15:53:25Z, upstream tracking set. HTTPS via `gh` (Aashu31) is now the working push path; SSH key remains locked/unused.

### 2026-12-17 — document-manager-team (README)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create clean minimal root `README.md` (title/overview, 7 core capabilities, Mermaid flow, repo tree, prerequisites/setup with exact pins + `.env` block, daily workflows, candidate/hook guide, safety notes) — no badges/emoji/hype, blueprint-exact values only.
- **Files Created / Modified:**
  - Created: `README.md` (168 lines, 8 sections)
  - Modified: `TEAM_MEMORY.md` (this entry), `PROJECT_STATE.md` (README added to verified-on-disk)
- **Handoff Notes for Next Skill:** README is the public entry point; keep it in sync with docs/03 (pins/env) and docs/10–11 (build order) on any change. Tree notes modules are built per docs/10 phases (spec-first repo: code lands Phase 1+).

### 2026-12-17 — document-manager-team (Phase 1.1 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create foundational workspace setup for Phase 1, Sub-Phase 1.1: directories `clients/`, `scratch/`, `docs/`, `requirements.txt` (10 pinned packages), `.gitignore` (12 exact entries), and full verification.
- **Files Created / Modified:**
  - Created: `clients/`, `scratch/`, `requirements.txt`, updated `.gitignore` (12 exact entries)
  - Verified: all 10 packages install/import, `playwright install` succeeds, Chromium launches, `.gitignore` protects all sensitive paths, Git status clean
- **Handoff Notes for Next Skill:** Phase 1.1 complete and verified. Phase 1.2 (`client_config.py`, CSV auto-migration helpers, `lock_util.py` COM mutex + `taskkill /f /im winword.exe` helper) can begin. `docs/` already exists with full spec suite.

### 2026-12-17 — document-manager-team (Phase 1.2 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `.env.example` template and environment loader/validation module (`env_loader.py`) for Phase 1, Sub-Phase 1.2 — exact variable names, locked model defaults, validation with clear errors, no secret leakage.
- **Files Created / Modified:**
  - Created: `.env.example` (10 variables, locked model defaults, comments), `env_loader.py` (load/validation logic, defaults, safe summary)
  - Verified: missing required vars caught cleanly, defaults applied (`gemini-2.0-flash`, `llama-3.3-70b-versatile`, `meta-llama/llama-3.3-70b-instruct:free`), fallback warnings printed, config summary shows names only (no secrets)
- **Handoff Notes for Next Skill:** Phase 1.2 complete. `env_loader.ensure_environment()` is the single entry point for all modules. Next: Phase 1.3 — `client_config.py` (CLIENTS/CANDIDATE_ROLES/JD_KEYWORDS), CSV auto-migration helpers, `lock_util.py` COM mutex + `taskkill` helper.

### 2026-12-17 — document-manager-team (Phase 1.3 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `client_config.py` with `CLIENTS`, `CANDIDATE_ROLES`, `JD_KEYWORDS` (71 keywords), `NON_USA_INDICATORS` (14), `BENCH_PHRASES` (10), `DOMAIN_MISMATCH_INDICATORS`, validation helpers, and filtering functions (`is_usa_job`, `matches_strict_filter`).
- **Files Created / Modified:**
  - Created: `client_config.py` (CLIENTS with seeded test candidate 'safi', CANDIDATE_ROLES, JD_KEYWORDS 71, NON_USA_INDICATORS 14, BENCH_PHRASES 10, DOMAIN_MISMATCH_INDICATORS for 3 domains, validation helpers, `is_usa_job`, `matches_strict_filter`, resume path resolver)
  - Created: `test_client_config.py` (verification script)
  - Verified: All config imports cleanly, JD_KEYWORDS >= 60, helper functions work, `is_usa_job` and `matches_strict_filter` all test cases pass
- **Handoff Notes for Next Skill:** Phase 1.3 complete. Config validated and ready. Next: Phase 1.4 — CSV auto-migration helpers for `recruiters.csv`/`email_sent_history.csv`, `lock_util.py` COM mutex + `taskkill /f /im winword.exe` helper.

### 2026-12-17 — document-manager-team (Phase 1.4 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create flat CSV persistence module (`csv_store.py`) with canonical schemas, runtime auto-migration, read/append/update/de-duplication helpers for `recruiters.csv` and `email_sent_history.csv`.
- **Files Created / Modified:**
  - Created: `csv_store.py` (canonical 7-col recruiters.csv + 12-col email_sent_history.csv, auto-migration with safe defaults, UTF-8/newline-safe I/O, append_recruiter, has_sent_to de-dup, record_send/failed, update_followup, mark_replied, get_eligible_for_followup, get_oldest_unreplied_sent_timestamp, get_pipeline_counts)
  - Verified: All 5 verification checks pass (missing CSV creation, auto-migration with safe defaults, multiline job_description round-trip, de-duplication, follow-up/replied updates)
- **Handoff Notes for Next Skill:** Phase 1.4 complete. CSV store ready for integration with scraper, sender, follow-up, IMAP, and analytics modules. Next: Phase 1.5 — `lock_util.py` COM mutex + `taskkill /f /im winword.exe` recovery helper.

### 2026-12-17 — document-manager-team (Phase 1.5 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `lock_util.py` for Phase 1, Sub-Phase 1.5 — file-based COM mutex (`WordCOMLock`, `word_com_lock` context manager), hung Word cleanup (`cleanup_hung_word`, `cleanup_hung_word_if_needed`), thread-safe lock wrapper, Windows-only guard, usage example for `resume_customizer.py`.
- **Files Created / Modified:**
  - Created: `lock_util.py` (WordCOMLock class, `word_com_lock` context manager, `thread_safe_com_lock`, `LockTimeoutError`, `cleanup_hung_word`, `cleanup_hung_word_if_needed`, Windows-only guard, usage example docstring)
  - Verified: All 7 checks pass (single-thread acquire/release, context manager, two threads serialize, timeout triggers, cleanup_hung_word safe, cleanup_if_needed safe, lock cleanup on exception)
- **Handoff Notes for Next Skill:** Phase 1.5 complete. `lock_util.py` ready for `resume_customizer.py` integration via `thread_safe_com_lock()`. Phase 1 complete — all foundation modules ready for Phase 2 (LinkedIn session & scraper).

### 2026-12-17 — document-manager-team (Phase 2.1 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `linkedin_login.py` for Phase 2, Sub-Phase 2.1 — headful Playwright Chromium login with `.env` pre-fill, manual fallback, 2FA/CAPTCHA operator completion, global navigation (`nav.global-nav`) detection, `session.json` persistence, headless validation helper, CLI entry point for Option 2.
- **Files Created / Modified:**
  - Created: `linkedin_login.py` (headful login flow, pre-fill from `.env`, manual entry fallback, 2FA/CAPTCHA wait, global nav detection via `nav.global-nav`, `session.json` storage state, `is_session_valid`/`load_session_state`/`clear_session`/`setup_linkedin_session_headless` helpers, CLI entry point for Option 2)
  - Verified: Module imports cleanly, all function signatures correct, headful launch structure ready, global nav detection (`nav.global-nav`), session persistence, no credential leakage, headless validation helper
- **Handoff Notes for Next Skill:** Phase 2.1 complete. `linkedin_login.py` ready for `main.py` Option 2 integration. Next: Phase 2.2 — `linkedin_scraper.py` (query builder, 6-pass scroll, clipboard URL interceptor, email extraction, strict filters).

### 2026-12-17 — testing-team (audit & fixes, `test this`)

- **Skill / Agent:** `testing-team`
- **User Request Handled:** Audit current project on disk for bugs, broken links, runtime errors, security loopholes; fix immediately. (Note: workspace was rebuilt by a parallel spec-first build — git Phase 1 foundation + Phase 2.1 `linkedin_login.py` on disk; audited that code, did not resurrect prior-turn files.)
- **Files Created / Modified:**
  - Modified: `client_config.py` (USA-filter word-boundary/case/comma-state fixes, title-scoped domain mismatch, unknown-candidate typed rejection, duplicate `GraphQL` removed — `JD_KEYWORDS` now 70 unique, project-root resume resolution)
  - Modified: `csv_store.py` (duplicate-header migration corruption fixed via raw-index map + extra-column preservation, `_to_int` junk-cell safety in followup/eligible/counts, `get_pending_recruiters` now honors `candidate_id`, `mark_replied` requires `sent`, `record_send` duplicate-sent guard, CSV formula-injection escaping, verification isolated to temp dir)
  - Modified: `lock_util.py` (owner-token lock file — release cannot unlink a successor's lock; stale-lock reclaim after 600s; verification mocks `subprocess.run` instead of really running `taskkill /f /im winword.exe`)
  - Modified: `linkedin_login.py` (lazy Playwright import — module import no longer crashes without playwright; `li_at` cookie required for session validity; `SESSION_FILE` used consistently; browser launch failures return `False` instead of raising)
  - Modified: `test_client_config.py` (now exits 1 on any FAIL + regression cases), `recruiters.csv`/`email_sent_history.csv` (reset to canonical header-only — removed verification fixture rows), this entry + `PROJECT_STATE.md` audit section
  - Created: `tests/test_audit_regressions.py` (12 regression tests)
- **Key Contracts / Decisions Locked:** Domain mismatch + domain exclusion keywords scope to the declared title (first line, cut at first `.`/`!`/`|`); bench/W2 checks remain whole-post. Bare state codes are not a US signal; comma-state requires uppercase code as written. CSV sent-uniqueness `(candidate, recruiter_email)` is enforced in `record_send` (raises `ValueError`). Lock files carry `pid:uuid` tokens; stale reclaim default 600s.
- **Handoff Notes for Next Skill:** Verified: `pytest tests -q` → 12 passed; `test_client_config.py` exit 0; `csv_store.py`/`lock_util.py` built-in verifications pass without touching real CSVs or Word processes; `env_loader.py` correctly fails names-only without `.env`; `client_config.py` correctly reports missing `clients/safi_resume.*`. Remaining known gaps (not bugs): Phase 2.2+ modules (`linkedin_scraper.py`, `main.py`, senders) not yet on disk; `clients/` empty so candidate validation fails until operator adds `safi_resume.docx`/`.pdf`. No broken internal doc links found; `docs/` spec suite internally consistent with the fixes above (JD count superseded: 71→70 unique).

### 2026-12-17 — document-manager-team (Phase 2.2 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `linkedin_scraper.py` for Phase 2, Sub-Phase 2.2 — authenticated headless context from `session.json`, query builder with exact blueprint syntax, 6-pass scroll + "See more" expansion, post card extraction for downstream phases.
- **Files Created / Modified:**
  - Created: `linkedin_scraper.py` (authenticated headless context from `session.json`, query builder `"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"`, geoUrn=103644278/past-24h/date_posted, 6-pass scroll + "See more" expansion, post card extraction with email/profile/URL extraction, strict filtering `is_usa_job`/`matches_strict_filter`, batch scraping for all candidates)
  - Verified: Query builder exact format, URL params (geoUrn, past-24h, date_posted), email regex, is_usa_job all test cases pass
- **Handoff Notes for Next Skill:** Phase 2.2 complete. Scraper ready for Sub-Phase 2.3 (clipboard URL interceptor) and 2.4 (email/profile extraction). Next: Sub-Phase 2.3 — three-dots clipboard URL interceptor.

### 2026-12-17 — document-manager-team (Phase 2.3 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create Three-Dots Clipboard URL Interceptor in `linkedin_scraper.py` for Phase 2, Sub-Phase 2.3 — clipboard permissions, three-dots menu click, clipboard clear/read, URL cleaning, graceful failure.
- **Files Created / Modified:**
  - Modified: `linkedin_scraper.py` (added `grant_clipboard_permissions()`, `extract_post_url_via_clipboard()`, integrated into scraping pipeline, URL cleaning via `urllib.parse.urlsplit`/`urlunsplit`)
  - Verified: clipboard permissions helper, clipboard clear/read, URL cleaning (scheme+netloc+path), graceful failure with Escape dismissal, integrated into scraping pipeline
- **Handoff Notes for Next Skill:** Phase 2.3 complete. Clipboard URL interceptor integrated into scraping pipeline. Next: Sub-Phase 2.4 — email/profile extraction from post cards.

### 2026-12-17 — document-manager-team (Phase 2.4 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create email extraction and recruiter profile name parsing helpers in `linkedin_scraper.py` for Phase 2, Sub-Phase 2.4 — mailto: link priority, BeautifulSoup text-node regex extraction, recruiter name from /in/ links, job description cleanup.
- **Files Created / Modified:**
  - Modified: `linkedin_scraper.py` (added `extract_emails_from_card()`, `extract_recruiter_name()`, `clean_job_description()`, integrated into `extract_post_data()`, BeautifulSoup for text-node parsing, mailto: priority, /in/ name cleaning)
  - Verified: mailto: priority extraction, BeautifulSoup text-node regex, email deduplication, /in/ name cleaning (removes • 2nd, 3rd+ badges), job description cleanup (whitespace normalization, line break preservation)
- **Handoff Notes for Next Skill:** Phase 2.4 complete. Contact extraction and post cleanup ready for integration with Sub-Phase 2.3 and 2.5. Next: Sub-Phase 2.5 — strict filtering integration with candidate-specific config.

### 2026-12-17 - document-manager-team (Phase 2.5 Complete / Phase 2 done)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Complete Phase 2, Sub-Phase 2.5 in `linkedin_scraper.py`: `is_usa_job(post_text)` geographic validation, `matches_strict_filter(post_text, target_role, exclusion_keywords)` strict relevance/domain classification, and de-duplicated `recruiters.csv` persistence with scrape summary logging.
- **Files Created / Modified:**
  - Modified: `linkedin_scraper.py`
    - `is_usa_job()`: whole-word `NON_USA_INDICATORS` rejection (so `India` no longer rejects `Indianapolis`), explicit US terms (`USA`, `United States`, `Remote - US`, `EST/PST/CST/MST`), comma/no-comma state signals with an ambiguity guard (`OR`/`IN`/`ME`/... require uppercase), and major US cities.
    - `matches_strict_filter()`: returns `(is_match, status, reason)`; `non_usa`/`w2_only`/`bench_marketing`/`exclusion_keyword` are skipped, `mismatched_role` and `pending` are persisted. Domain mismatch is judged on the declared title's role head only (`_extract_declared_title` + `_role_head`), so body prose ("work with the QA team") and secondary skills ("Java Developer with DevOps") do not false-flag.
    - `save_lead_to_csv()`: writes only `pending`/`mismatched_role` rows with an email via `csv_store.append_recruiter`; de-dupes on `(recruiter_email, post_url)` in-run, seeded from existing CSV rows so re-scrapes do not duplicate.
    - `scrape_candidate_roles()`: uses `primary_role`/`exclusion_keywords`, shares one `seen_keys` set (the previous `set()` per card defeated dedupe), logs cards/emails/rejections/mismatch/saved counts, and returns inserted rows with exactly the 7 CSV keys.
    - Removed the duplicate recursive `extract_post_url_via_clipboard` alias and the shadowed duplicate `extract_post_data`.
    - `run_verification()`: now covers 2.2-2.5 including temp-dir CSV persistence, ISO timestamps, UTF-8 multiline JD, and dedupe.
  - Verified: `python -m py_compile linkedin_scraper.py`; `python linkedin_scraper.py` -> all 8 checks pass; adversarial script (status enum, empty email, dedupe, geographic guards) passes.
- **Handoff Notes for Next Skill:** Phase 2 complete (2.1 login, 2.2 scrape, 2.3 clipboard URL, 2.4 contact extraction, 2.5 filtering/persistence). Next: Phase 3 (resume customization / LLM tailoring) per docs/11 T-3.x. Note: `tests/test_audit_regressions.py` is untracked and still fails on `client_config`/`csv_store`/`lock_util`/`linkedin_login` (pre-existing; the audit fixes described in `PROJECT_STATE.md` are not present in the working tree) - outside this sub-phase's scope.

### 2026-12-17 — testing-team (Phase 1 + Phase 2 comprehensive audit, fixes applied & verified)

- **Skill / Agent:** `testing-team`
- **User Request Handled:** Comprehensive code/security/architecture/requirements audit of Phase 1 + Phase 2 modules (`env_loader.py`, `client_config.py`, `csv_store.py`, `lock_util.py`, `linkedin_login.py`, `linkedin_scraper.py`) plus `requirements.txt`, `.gitignore`, `.env.example`; fix findings in place and re-verify.
- **Files Modified:**
  - `env_loader.py` — whitespace-only env values now count as unset (`_is_set` strips); `get_env` falls back on whitespace-only; `apply_model_defaults` fills whitespace-only model vars; validation/summary remain names/state-only (no secret values).
  - `client_config.py` — duplicate `GraphQL` removed (`JD_KEYWORDS` 70 unique); `re` imported; shared `US_STATES`/`US_CITIES`/`W2_ONLY_TERMS`/`BENCH_MARKETING_PHRASES` exported; `is_usa_job` word-boundary non-US indicators, US cities/case-insensitive states, ambiguous bare state codes rejected; `classify_post`/`matches_strict_filter` with title-scoped domain mismatch, unknown candidate → `(False, "unknown_candidate")`, varied-casing bench/W2 phrases, exclusion keywords; operational settings (`ADMIN_BCC_EMAIL`, `DEFAULT_FOLLOWUP_DAYS=7`, `DEFAULT_DAILY_SEND_LIMIT=20`, `CANDIDATE_SETTINGS`, `get_candidate_settings`) and `validate_clients_config`.
  - `csv_store.py` — auto-migration preserves existing column order + extra columns, first occurrence of duplicate/blank/BOM/whitespace headers via raw indices, missing canonical columns appended with safe defaults; atomic temp+`os.replace`; UTF-8/`newline=""` multiline round-trip; formula injection neutralized on disk and restored on read; candidate/email normalized case-insensitive dedupe; duplicate `sent` blocked with `ValueError`; failed rows never block/downgrade/marked replied; `_safe_int` guards; `get_pending_recruiters(candidate_id)` scoped to candidate roles; temp-dir verification.
  - `lock_util.py` — `Tuple` import added; lock file stores `pid:uuid token`; `stale_after=600s` reclaim (aged lock or dead holder PID after grace, atomic tombstone replace, retry until timeout); release only removes lock when owned token matches; `finally` release; Windows COM guards and `taskkill /f /im winword.exe` recovery kept; temp/mocked verification (no real Word kill, no repo CSV changes).
- **`linkedin_login.py`** — Playwright imported lazily (module import works without playwright); `li_at` non-empty cookie required in valid storage-state dict; `SESSION_FILE` used consistently (monkeypatch-friendly); atomic session write; failed/expired login never saves session; browser/context closed in `finally`; redirect/login detection helpers.
- **`linkedin_scraper.py`** — removed duplicate filter logic, now imports shared constants + `classify_post`/`is_usa_job` from `client_config` (`matches_strict_filter` wrapper 3-tuple); query builder now exact `<Role> + C2C -hotlist -fulltime -"available consultants" -Bench` (role unquoted, encoded once) with `datePosted=past-24h`, `sortBy=date_posted`, `geoUrn=103644278`; `create_authenticated_context` honors `headless` and validates session; `verify_session` rejects `/login`/`/authwall`/`/checkpoint` redirects; per-role abort on auth redirect; clipboard URL validated as LinkedIn `https` with query/fragment stripped, cleared before Copy-link; email normalization query/fragment/mailto stripping + trailing punctuation + case dedupe + raw_text fallback; `/in/` slug name fallback + degree cleanup; per-card try/except isolation (clipboard failure degrades to empty URL rather than losing lead); caller owns reusable browser/context; updated `run_verification` passes.
- **`tests/test_audit_regressions.py`** — untracked 12-test regression suite now passes 12/12 and is committed with the fixes.
- **No defects found:** `requirements.txt` (exact 10 pinned packages), `.env.example` (exact 10 env keys + locked model defaults), `.gitignore` (blocks `.env`, `session.json`, `clients/`, `scratch/`, both CSVs; `git check-ignore` 6/6).
- **Verification (2026-12-17):** `python -m py_compile` all 6 modules OK; `python -m pytest tests -q` → 12 passed; `python test_client_config.py` → all pass; `python csv_store.py` → all checks passed; `python lock_util.py` → all checks passed; `python linkedin_scraper.py` → all 8 checks passed; comprehensive temp audit script (env/config/CSV/lock/login/scraper/static secret + gitignore checks) → all passed; `git check-ignore` confirms 6 protected paths.
- **Not live-testable here (operator/environment):** real LinkedIn Option 2 login with 2FA/CAPTCHA and live scrape (needs credentials + interactive browser); licensed MS Word COM `docx2pdf` conversion + hung-Word drill (needs licensed Word); `clients/safi_resume.docx`/`.pdf` missing (operator must add resume before `client_config.validate_clients_config()` passes — candidate would be excluded per GOV-7.2).
- **Handoff Notes for Next Skill:** Phase 1 + Phase 2 audited, fixed, and verified; begin Phase 3 `resume_customizer.py` (T-3.1–T-3.5) per docs/10–11. Reuse shared filter/config from `client_config.py`; keep CSV I/O through `csv_store.py`; use `linkedin_scraper.create_authenticated_context`/`get_authenticated_browser` for reuse. Remember `env_loader.ensure_environment()` is the single env validation entry point and `lock_util.word_com_lock` wraps all COM calls.

### 2026-12-17 — document-manager-team (Phase 3.1 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `resume_customizer.py` for Phase 3, Sub-Phase 3.1 — source resume resolution, PDF-to-DOCX conversion (`pdf2docx`), structural section extraction with node references for run-level XML rewrite.
- **Files Created / Modified:**
  - Created: `resume_customizer.py` (885 lines)
    - `resolve_source_resume(candidate_id)` — resolves first existing resume from `CLIENTS[candidate_id].resume_candidates` (DOCX preferred over PDF), read-only from `clients/`
    - `prepare_working_docx(source_path, candidate_id)` — copies DOCX to `scratch/` or converts PDF via `pdf2docx` into `scratch/`, never modifies `clients/`
    - `convert_pdf_to_docx(pdf_path, output_dir)` — `pdf2docx` conversion with error handling and cleanup
    - `extract_resume_sections(candidate_id)` — main pipeline returning `ResumeExtractionResult` with:
      - `summary`: `ExtractedSection` with text, paragraph_indices, run_map
      - `experience_paragraphs`: list of `ExtractedSection` (split on role headers: bold lines, "Company | Role | Dates" pattern)
      - `skills`: `ExtractedSection` with paragraph + table cell refs, fallback scans all tables if no explicit skills heading
      - `raw_paragraphs`, `raw_tables`: full document capture for reference
    - `ExtractedSection` / `ResumeExtractionResult` dataclasses with `to_dict()` for serialization
    - `build_tailoring_prompt(extraction, job_description, candidate_name, target_role)` — builds LLM prompt per docs/05 §4.2 JSON schema contract
    - `cleanup_working_files(candidate_id, keep_pdf=False)` — cleans `scratch/` working files
    - `get_working_docx(candidate_id)` — utility for downstream phases
    - Robust heading normalization (case/whitespace flexible), section boundary detection, empty-section handling
    - Clear error messages: `KeyError` for unknown candidate, `FileNotFoundError` for missing resume, `ValueError` for unsupported format
    - `run_verification()` — self-test with mock DOCX verifying all extraction paths
- **Verification (2026-12-17):**
  - `python -m py_compile resume_customizer.py` → OK
  - `python resume_customizer.py` → all 7 checks pass (section extraction, pdf2docx availability, filename sanitization, heading normalization)
  - `python -m pytest tests -q` → 12 passed (existing regression suite unaffected)
  - All Phase 1/2 module verifications still pass (`test_client_config.py`, `csv_store.py`, `lock_util.py`, `linkedin_scraper.py`)
  - Comprehensive audit script → all checks pass
  - Edge cases tested: missing resume → clear `FileNotFoundError`; non-standard heading casing/whitespace → normalized; empty sections → empty `ExtractedSection`; skills table without heading → detected via heuristic; clients/ never modified; all writes to `scratch/`
- **Handoff Notes for Next Skill:** Phase 3.1 complete. Begin Phase 3.2 (LLM tailoring chain: Gemini → Groq → OpenRouter with JSON schema validation V-1…V-6) and Phase 3.3 (run-level XML rewrite preserving font/size/bold/italic/underline/colors/styles/alignment/section boundaries). Use `build_tailoring_prompt()` for prompt construction. `lock_util.word_com_lock` guards `docx2pdf` compilation. Candidate resume file still needed in `clients/` for end-to-end test (operator action).

### 2026-12-17 — document-manager-team (Phase 3.2 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create the multi-provider Generative AI tailoring client, prompt contract, fallback chain, and strict JSON validator inside `resume_customizer.py` for Phase 3, Sub-Phase 3.2.
- **Files Created / Modified:**
  - Modified: `resume_customizer.py` (extended with ~300 lines for Sub-Phase 3.2)
    - **LLM Provider Chain (`LLM_PROVIDERS`):**
      - Primary: Gemini (`GEMINI_API_KEY`, default `GEMINI_MODEL=gemini-2.0-flash`) — `generativelanguage.googleapis.com/v1beta/models/{model}:generateContent`
      - Fallback 1: Groq (`GROQ_API_KEY`, default `GROQ_MODEL=llama-3.3-70b-versatile`) — `api.groq.com/openai/v1/chat/completions`
      - Fallback 2: OpenRouter (`OPENROUTER_API_KEY`, default `OPENROUTER_MODEL=meta-llama/llama-3.3-70b-instruct:free`) — `openrouter.ai/api/v1/chat/completions`
      - Each provider config includes endpoint, headers factory, payload factory, response parser
      - 60s request timeout per TRD F-4
    - **Prompt Contract (`build_tailoring_prompt`):**
      - Includes candidate metadata (role, name, summary, project paragraphs, skills)
      - Includes target `job_description`
      - Truthfulness constraints: no fabrication of employers, roles, degrees, dates; no unheld tech claims; preserve historical facts; JD keywords woven ~2-3 times/project only where truthful
      - JSON schema instruction: exact keys `rewritten_summary`, `rewritten_paragraphs`, `rewritten_skills`
    - **Strict JSON Validation (V-1…V-6 per docs/05 §4.3):**
      - V-1: Strict JSON parse (`json.loads` with try/except)
      - V-2: Exact key set equality (no missing, no extra)
      - V-3: `rewritten_summary` non-empty string
      - V-4: `rewritten_paragraphs` list of non-empty strings, count == extracted paragraph count, same order
      - V-5: `rewritten_skills` non-empty list matching original layout shape
      - V-6: No placeholder markers (`todo`, `tbd`, `placeholder`, `xxx`, `...`)
      - Returns cleaned dict with stripped values
    - **Markdown Fence Stripping (`_strip_markdown_fences`):**
      - Handles ```json ... ```, ``` ... ```, whitespace around fences
    - **Fallback Chain (`call_llm_with_fallback`):**
      - Iterates providers in order, advances on missing API key, network error, HTTP error/rate limit (4xx/5xx), timeout, parse error, or validation failure
      - Never logs API keys, full prompts, or full responses
      - Returns validated dict or None if all exhausted
    - **Entry Point (`tailor_resume_with_llm`):**
      - Builds prompt, calls fallback chain, returns validated rewrite dict or None
    - **Verification (2026-12-17):**
      - `python resume_customizer.py` → 17 checks pass (Phase 3.1 extraction + Phase 3.2 JSON validation V-1…V-6, markdown stripping, provider config, truthfulness prompt)
      - `python -m pytest tests -q` → 12 passed
      - All Phase 1/2 module verifications pass
      - Comprehensive audit script → all checks pass
- **Handoff Notes for Next Skill:** Phase 3.1 + 3.2 complete. Begin Phase 3.3 (run-level DOCX XML style preservation: font name/size, bold/italic/underline, colors, paragraph styles, alignment, continuous section boundaries, spacing cleanup). Use `ExtractedSection.run_map` and `paragraph_indices` for precise run-level text replacement. `lock_util.word_com_lock` guards `docx2pdf` compilation. Candidate resume file still needed in `clients/` for end-to-end test (operator action).

### 2026-12-18 — document-manager-team (Phases 3.3 + 3.4 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Phase 3.3 run-level style-preserving DOCX rewrite and Phase 3.4 locked MS Word COM PDF compilation inside `resume_customizer.py` (3.3 code was in the working tree from the prior turn; 3.4 hardened/completed and verified this turn).
- **Files Created / Modified:**
  - Modified: `resume_customizer.py`
    - **3.3:** `apply_llm_rewrite_to_docx()` + helpers (`_distribute_text_across_runs`, `_rewrite_summary_section`, `_rewrite_experience_paragraphs`, `_rewrite_skills_section`, `_cleanup_spacing_and_formatting`) — puts new text in the first run (preserving font/bold/italic/underline/color/style/alignment), clears extra runs/paragraphs, bounds-checked (no IndexError on count mismatch), tables/cells rewritten via `table_cell_refs`.
    - **3.4:** `build_pdf_output_path()` (public; `_build_pdf_output_path` kept) -> `scratch/<SanitizedCandidateName>_Resume_<YYYYMMDD_HHMMSS>.pdf`, non-colliding via existence suffix, `scratch/` ensured via `mkdir(parents=True, exist_ok=True)`, non-ASCII/unsafe chars stripped via `_sanitize_filename`.
    - `compile_docx_to_pdf(docx_path, pdf_path, lock_timeout=60.0)` — lazy/cached `docx2pdf` import (module import never crashes without Word/`docx2pdf`); pre-flight `FileNotFoundError` (missing/empty DOCX) and `ValueError` (non-.pdf or not directly in `scratch/`; `clients/` never written) before any lock; `docx2pdf.convert(str(docx), str(pdf))` inside `lock_util.word_com_lock()` (finally-release); output validated (exists, size > 0) with duration+size logged; on COM failure exactly one `lock_util.cleanup_hung_word()` recovery (GOV-6.2 window (b), safe when Word already closed) + one retry; partial PDF removed on total failure; `LockTimeoutError` -> diagnostic `RuntimeError` with NO kill/retry (never kill another holder's Word).
    - `build_tailored_pdf(candidate_id, extraction, llm_result, cleanup_working_docx=False)` — empty/incomplete LLM payload returns `None` before compiling; optional `cleanup_intermediate_docx()` (scratch-only .docx removal, PDF kept, clients/ refused).
    - `run_verification()` extended (3.3 formatting-preservation + 3.4 path/validation, guarded real licensed-Word conversion, mocked fail-once/always-fail/lock-timeout/output-guard/clients-untouched checks).
- **Verification (2026-12-18):**
  - `python -m py_compile resume_customizer.py lock_util.py` -> OK
  - `python resume_customizer.py` -> exit 0, ALL CHECKS PASSED (real Word: 41,261-byte PDF; mocked: mutex released on success/failure, cleanup once on fail-retry, partial removed, lock-timeout no-kill, clients bytes unchanged)
  - `python -m pytest tests -q` -> 12 passed; `test_client_config.py`, `csv_store.py`, `lock_util.py`, `linkedin_scraper.py` verifications pass
- **Handoff Notes for Next Skill:** Phases 3.1-3.4 complete. Next: Phase 3.5 — pluggable `*_customizer.py` hook dispatch inside `gmail_sender.py` `customize_resume()` (docs/05 §5.3; `apply_customization(docx_path, candidate, job_description) -> str`; hook failure falls back to generic DOCX, then locked compile). `gmail_sender.py` not yet built. Candidate resume still needed in `clients/` for end-to-end test (operator action).

### 2026-12-18 — document-manager-team (Phase 3.5 Complete / Phase 3 done)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Phase 3.5 pluggable `*_customizer.py` hook dispatcher inside `resume_customizer.py` plus `safi_customizer.py` reference template.
- **Files Created / Modified:**
  - Created: `safi_customizer.py` — template adapter documenting the contract `apply_customization(docx_path: str, candidate: str, job_description: str) -> str`: receives scratch working .docx + normalized candidate key + expanded JD; returns scratch .docx (dispatcher auto-compiles locked) or .pdf directly; run-level edits only, scratch-only writes, non-empty existing return, raise/invalid -> dispatcher fallback. Shipped stub raises NotImplementedError (safe: default pipeline runs until implemented); commented example shows first-run text replacement pattern.
  - Modified: `resume_customizer.py` — added Sub-Phase 3.5 dispatcher section:
    - `_resolve_candidate_for_customize()` — CLIENTS key / case-variant / display-name resolution, source override, unknown-without-override -> KeyError, missing override -> FileNotFoundError.
    - `_find_customizer_hook()` — slug -> `<slug>_customizer` via `importlib.util.find_spec`/`import_module` (project root ensured on sys.path); import failure or missing callable -> warning + None.
    - `_validate_hook_output()` — non-empty existing .docx/.pdf under scratch/ only (clients/ refused).
    - `customize_resume(candidate, job_description, source_resume_path=None) -> str` — resolve -> prepare working DOCX -> hook (pdf returned as-is; docx compiled via `compile_docx_to_pdf`) -> on any hook error/invalid output, `[CUSTOMIZER WARN]` + pristine-copy fallback to `_run_default_pipeline()` (extract -> Gemini/Groq/OpenRouter -> run-level rewrite -> locked compile; LLM unavailable -> compile original unchanged with warning). Final compile failure raises RuntimeError. Ready for `gmail_sender.py` (Phase 4) to call directly.
    - `run_verification()` extended with deterministic 3.5 checks (mocked LLM/converter, temporary fake hook module created+removed, clients fixture byte-snapshot).
- **Contract deviation flagged:** task specifies `candidate: str` (normalized key) with hook invoked on the working copy before the generic pipeline, inside `resume_customizer.py`; docs/05 §5.2/§5.3 specify `candidate: dict` invoked after generic tailoring inside `gmail_sender.customize_resume()`. Implemented the task contract; template tolerates dict at runtime. Phase 4 `gmail_sender.py` may wrap/reorder per docs/05.
- **Verification (2026-12-18):**
  - `python -m py_compile resume_customizer.py safi_customizer.py` -> OK
  - `python resume_customizer.py` -> exit 0, ALL CHECKS PASSED (hook invoked with correct args + .docx->locked PDF; broken hook warns + falls back; no-hook default pipeline; LLM-fail compiles original; unknown candidate KeyError; safi template stub raises safely; clients bytes unchanged)
  - `python -m pytest tests -q` -> 12 passed; `test_client_config.py`, `csv_store.py`, `lock_util.py`, `linkedin_scraper.py` verifications pass
- **Handoff Notes for Next Skill:** Phase 3 complete (3.1–3.5). Next: Phase 4 — `gmail_sender.py` (call `resume_customizer.customize_resume(candidate, job_description)` after the `"SEND"` gate; top-3 JD hooks, sent-only dedup, SMTP 587→465, CC/BCC, 3s delay, ledger). Decide docs/05 §5.3 ordering (generic -> hook -> compile) vs current resume_customizer hook-first dispatch, and candidate str-vs-dict for hooks. Candidate resume still needed in `clients/` for end-to-end test (operator action).

### 2026-12-18 — testing-team (Phase 3 comprehensive audit, fixes applied & verified)

- **Skill / Agent:** `testing-team`
- **User Request Handled:** Comprehensive code/security/architecture/requirements audit of Phase 3 (`resume_customizer.py` 3.1-3.5, `safi_customizer.py`, boundaries with `client_config.py`/`env_loader.py`/`lock_util.py`/`clients/`/`scratch/`); fix in place and re-verify.
- **Bugs fixed in `resume_customizer.py`:**
  - **Critical (rewrite corruption):** table-only skills got fabricated `paragraph_indices` (0..n-1) so `_rewrite_skills_section` overwrote document paragraphs (headings) with skills; table-based experience blocks had the same flaw. Extraction now keeps table refs exclusively in `table_cell_refs`; experience table blocks rewrite via cells (first cell rewritten, rest cleared); skills paragraph loop skipped for table-only sections.
  - **High (LLM crash):** non-object JSON (list/scalar) raised uncaught AttributeError in `_validate_llm_response` (bypassing provider fallback) — now V-2 LLMValidationError; unexpected validation errors also advance the chain.
  - **High (fallback escape):** `resp.json()` ValueError on non-JSON 200 bodies escaped `_call_provider` — now LLMProviderError, chain advances.
  - **Medium (secret hygiene):** HTTP error messages embedded `resp.text[:200]` and raw network exception text — now status/type only, with the provider API key redacted if ever present; verified by test.
  - **Medium (fence/prose):** `_strip_markdown_fences` only handled whole-string fences — now extracts first fenced block anywhere and outermost {...} span.
  - **Medium (env integration):** `call_llm_with_fallback` now calls `env_loader.load_env()` (non-overriding) before resolving keys/defaults.
  - **Medium (spacing):** `_cleanup_spacing_and_formatting` claimed to remove consecutive blanks but only emptied runs — now collapses 2+ consecutive blanks to one via XML element removal (snapshot iteration, tables untouched).
  - **Medium (import safety):** `pdf2docx` top-level import (fitz warnings / non-ImportError crash risk) replaced with lazy cached `_check_pdf2docx_available()`; converter always closed via finally.
  - **Low:** negative paragraph indices could wrap via Python indexing (bounds guards `0 <= idx`); duplicate dead `cleanup_working_files` definition removed; `customize_resume(..., cleanup_working_docx=False)` added (additive optional param) threading intermediate cleanup through hook and default paths (PDF kept, orphans removed on request).
- **Verified clean (no change):** zero production writes target `clients/` (all copy/convert/compile/cleanup confined to `scratch/`, guarded); provider order/models/defaults exactly match `env_loader.MODEL_DEFAULTS` (test-asserted); truthfulness prompt constraints; run-level first-run rewrite clearing extra runs, empty-runs guard; COM mutex finally-release, lock-timeout no-kill, one hung-Word recovery retry; filename sanitization incl. Windows-forbidden chars; hook slug sanitization (`../../etc` -> safe module name, test-asserted).
- **Tests added:** `tests/test_phase3_resume_customizer.py` (16 tests: extraction refs incl. table-only regression, fence/prose, non-dict/wrong-type validation, Gemini->Groq->OpenRouter order with mocked provider, secret-safe errors, style preservation + heading-not-corrupted regression, blank collapse, empty-runs, sanitization, mocked COM fail-retry, hook docx-compile+cleanup, broken-hook fallback, no-hook pipeline, safi template, slug/defaults).
- **Verification (2026-12-18):** `python -m py_compile` OK; `python resume_customizer.py` exit 0 (real licensed-Word conversion still passes); `python -m pytest tests -q` -> 28 passed (12 Phase 1/2 + 16 Phase 3); `test_client_config.py`, `csv_store.py`, `lock_util.py`, `linkedin_scraper.py` verifications pass; `git diff --check` clean.
- **Manual-live items:** real Gemini/Groq/OpenRouter calls need operator `.env` keys; visual PDF-vs-DOCX fidelity + two-conversions-distinct-filenames need a real resume in `clients/` (absent — operator action); hung-Word drill on operator Word.
- **Handoff Notes for Next Skill:** Phase 3 audited/fixed/verified. Proceed to Phase 4 (`gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`) calling `resume_customizer.customize_resume(candidate, job_description)` post-`"SEND"` gate. Reconcile docs/05 §5.3 hook ordering/candidate-dict variant at that boundary (see Phase 3.5 entry).

### 2026-12-18 — document-manager-team (Phase 4.1 Complete)

- **Skill / Agent:** `document-manager-team`
- **User Request Handled:** Create `gmail_sender.py` for Phase 4, Sub-Phase 4.1 — dynamic JD keyword hook generator, attachment filename sanitizer, timestamped PDF naming, MIME message composer, SMTP transport helpers.
- **Files Created / Modified:**
  - Created: `gmail_sender.py` — Phase 4.1 deliverables:
    - **JD Keyword Hook Generator:**
      - `extract_top_jd_keywords(job_description, top_n=3)` — case-insensitive word-boundary matching against `JD_KEYWORDS` from `client_config.py`, returns up to 3 unique matches in canonical JD_KEYWORDS order.
      - `build_jd_hook(job_description, role)` — builds 1-2 sentence hook from top keywords, falls back to role-based sentence when no keywords match.
    - **Attachment Filename Sanitizer & Timestamped Naming:**
      - `build_attachment_filename(candidate_name, ext=".pdf")` — transliterates accented chars (José → Jose), strips non-ASCII/forbidden chars, collapses whitespace/punctuation, appends `_Resume_<YYYYMMDD_HHMMSS>.pdf`.
      - `build_attachment_path(candidate_name, ext)` — returns full `scratch/` path, ensures directory exists.
    - **Email Message Composer:**
      - `build_outreach_message(candidate_id, job_description, recruiter_email, recruiter_name="", recruiter_cc=None, pdf_path=None, source_resume_path=None, cleanup_working_docx=True)` — returns `MIMEMultipart` with:
        - Headers: `From` (GMAIL_EMAIL), `To` (recruiter), `Cc` (candidate email + optional team lead), `Bcc` (ADMIN_BCC_EMAIL), `Subject` (`Application for <Role> - <CandidateName>`).
        - Body: greeting with recruiter name, JD hook, candidate profile (name, experience, location, relocation, work auth, availability, phone, LinkedIn, email), sign-off.
        - Attachment: PDF from `pdf_path` or `resume_customizer.customize_resume(candidate, job_description, source_resume_path, cleanup_working_docx=True)`, sanitized filename via `build_attachment_filename`, `Content-Disposition: attachment; filename="..."`, `Content-Type: application/pdf`.
      - Calls `resume_customizer.customize_resume` for PDF generation (cleanup_working_docx=True by default).
    - **SMTP Transport Helpers:**
      - `_create_smtp_connection()` — STARTTLS (587) primary, SSL (465) fallback, credentials from env (GMAIL_EMAIL, GMAIL_APP_PASSWORD via `env_loader.load_env()`).
      - `send_message(message, delay=True)` — sends via Gmail SMTP, 3s inter-email delay (GOV-3.1), returns Message-ID.
    - **Verification:** `python gmail_sender.py` exit 0 — keyword extraction (0/1/3+ matches, JD_KEYWORDS order), filename sanitization (accented/forbidden chars, timestamp), message composition (headers, body, attachment), SMTP handshake dry-run.
- **Verification (2026-12-18):**
  - `python -m py_compile gmail_sender.py` — OK
  - `python gmail_sender.py` — exit 0, ALL CHECKS PASSED
  - `python -m pytest tests -q` → 28 passed (12 Phase 1/2 + 16 Phase 3)
  - All Phase 1-3 verifications pass
- **Handoff Notes for Next Skill:** Phase 4.1 complete. Next: Phase 4.2 — SMTP de-duplication against `email_sent_history.csv` (`has_sent_to`), `email_sent_history.csv` logging (`record_send`/`record_send_failed`), 3s delay enforcement, daily send limits (`DEFAULT_DAILY_SEND_LIMIT` + per-candidate caps), `followup_sender.py` (threaded follow-ups with `In-Reply-To`/`References`, OpenRouter pitch), `imap_reply_detector.py` (IMAP SSL 993 read-only, `SINCE` window, `replied=1`), `main.py` CLI integration with `"SEND"` gate. `gmail_sender.send_message()` ready for batch loop integration.

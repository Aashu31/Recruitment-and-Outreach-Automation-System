# Product Requirements Document (PRD)

## Recruitment and Outreach Automation System

### LinkedIn & Gmail Automation System for US Corp-to-Corp (C2C) Contract Roles

---

## 1. Document Control & Overview

| Field | Detail |
|---|---|
| Product Name | Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System) |
| Document | `docs/01_PRD.md` — Product Requirements Document (PRD) |
| Version | 1.0 |
| Document Status | Baseline for MVP / v1.0 implementation |
| Date | 2026-12-17 |
| Target Platform | Windows 10/11 + Python 3.10+ + Licensed MS Word |
| Operating Mode | Client Application Mode for US Corp-to-Corp / C2C contract roles |
| Execution Model | Local, single-operator CLI application (`main.py`); no hosted server or multi-tenant web UI |
| Primary Integrations | LinkedIn (Playwright Chromium), Gmail SMTP/IMAP, Gemini / Groq / OpenRouter (LLM resume tailoring), MS Word COM via `docx2pdf` |
| Primary State Store | Flat CSV files: `recruiters.csv`, `email_sent_history.csv` |
| Primary Report | `analytics_report.html` (dark-themed, locally generated) |

### 1.1 Purpose

This PRD defines the scope, functional requirements, non-functional requirements, constraints, and release criteria for v1.0. It is the controlling product specification for the modules named herein. Implementation must use the exact filenames and contracts in Sections 5–7 unless a later approved revision supersedes them.

### 1.2 How to Read This Document

- Requirement IDs `FR-1` … `FR-8` are functional requirements; `NFR-*` are non-functional requirements.
- Priority: `P0` = required for MVP release, `P1` = required for a complete v1.0 workflow, `P2` = included in v1.0 scope but not a release blocker if a documented fallback exists.
- Acceptance criteria are stated as testable conditions, not aspirations.

---

## 2. Executive Summary & Problem Statement

### 2.1 Problem Statement

Bench / recruiting coordinators serving US Corp-to-Corp (C2C) candidates currently perform the full outreach cycle manually:

| Pain Point | Operational Consequence |
|---|---|
| Manual sourcing on LinkedIn | Recruiter posts must be found, opened, and inspected one by one; fresh posts are missed or found late. |
| High spam / bench-marketer noise | Feeds are saturated with non-US, W2-only/full-time, bench-marketing, and otherwise irrelevant posts, wasting operator time. |
| Manual resume tailoring | Each job description (JD) requires hand-editing the candidate resume, with inconsistent formatting damage and slow turnaround. |
| Unorganized cold outreach | Emails are sent ad hoc with no de-duplication record, no consistent JD-based hooks, and no proof of what was sent to whom. |
| Missed follow-ups and replies | Without threaded follow-ups after a defined interval and without IMAP reply sync, warm leads go cold and replies are lost in an unmonitored inbox. |
| No measurable funnel visibility | There is no per-candidate record of leads found, filtered, sent, followed up, or replied to. |

### 2.2 Core Value Proposition

A CLI-driven, end-to-end automation pipeline that operates **on behalf of registered client candidates** under explicit human approval:

1. Finds fresh US C2C recruiter posts on LinkedIn (last 24 hours).
2. Applies strict US / non-bench / domain-mismatch filtering before any outreach.
3. Tailors each candidate's base DOCX resume with an LLM while preserving Word run-level formatting, then exports a locked PDF via Word COM.
4. Sends human-approved (`"SEND"`) cold outreach via Gmail SMTP with the tailored resume attached and JD-specific copy hooks.
5. Sends threaded follow-ups (`In-Reply-To` / `References`) after a configurable interval (default 7 days) when no reply is detected.
6. Syncs replies from Gmail IMAP so follow-ups stop and the funnel state stays current.
7. Reports the funnel in `recruiters.csv`, `email_sent_history.csv`, and a dark-themed `analytics_report.html`.

No email is sent without the operator explicitly typing `"SEND"` for the reviewed record/batch. The Admin/Team Lead is BCC'd on outreach; the registered client candidate is CC'd on applications and follow-ups.

---

## 3. Core Product Objectives & Measurable Success Metrics

### 3.1 The 7 Core Goals

| # | Core Goal | Delivered By | Requirement IDs |
|---|---|---|---|
| 1 | Targeted Scraping | Playwright Chromium, US C2C search (last 24h, `geoUrn=103644278`), three-dots clipboard post-URL interceptor | FR-1, FR-2 |
| 2 | Strict Filtering | `is_usa_job`, `matches_strict_filter` — US-only, non-bench, domain-mismatch classification | FR-3 |
| 3 | AI Resume Customization | Gemini/Groq/OpenRouter tailoring, run-level DOCX style preservation, Word COM PDF export, client-specific `*_customizer.py` hooks | FR-4 |
| 4 | Cold Outreach Dispatch | Gmail SMTP STARTTLS/SSL, dynamic JD hooks, 3-second delay, de-duplication against `email_sent_history.csv` | FR-5 |
| 5 | Threaded Follow-Ups | `In-Reply-To` / `References` threading after X days (default 7) | FR-6 |
| 6 | IMAP Reply Sync | IMAP SSL inbox read, reply detection, follow-up suppression | FR-7 |
| 7 | Analytics Reporting | `main.py` orchestration (interactive menu + Option 8 Automated Batch Mode), `analytics.py` → `analytics_report.html` | FR-8 |

### 3.2 Measurable Success Metrics (KPIs)

KPIs are measured from the flat CSV state (`recruiters.csv`, `email_sent_history.csv`) and `analytics_report.html`. Targets are v1.0 acceptance thresholds for a correctly configured candidate, not marketing claims.

| KPI | Definition | v1.0 Target | Source of Measure |
|---|---|---|---|
| Lead relevance precision | Approved `"SEND"` records ÷ records presented for review after strict filtering | ≥ 80% of presented records pass operator review without manual relevance rejection in a normal US C2C run | Operator review outcome recorded for `recruiters.csv` pending records |
| Filtering correctness — US/non-bench | Non-US, W2-only/full-time-only, and bench-marketing posts reaching the review queue | 0 reach `"SEND"` review; all are classified and excluded by FR-3 | `matches_strict_filter` outcome in `recruiters.csv` |
| Zero duplicate outreach per candidate | Second cold email to the same recruiter address for the same candidate | 0 duplicates (enforced against `email_sent_history.csv` in FR-5) | `email_sent_history.csv` unique `(candidate, recipient)` check |
| Resume format preservation | Tailored DOCX retains base resume fonts, bold/italic runs, tables, and layout; PDF generated from that DOCX | 100% of sent applications use a Word COM PDF exported from the style-preserved DOCX; no plain-text-rebuilt resumes | `resume_customizer.py` output + `lock_util.py` COM export record |
| Resume tailoring turnaround | Time from JD capture to PDF ready for review, per record | Median ≤ 120 seconds per record on the target Windows host (LLM latency excluded from operator handling time) | Run timestamps logged by `main.py` batch/interactive flow |
| Outreach dispatch integrity | Sent emails carrying the correct candidate PDF, JD hooks, BCC (Admin), and CC (candidate) | 100% of live sends; 0 sends without explicit `"SEND"` | `gmail_sender.py` log + `email_sent_history.csv` |
| Anti-throttling compliance | Inter-email delay during dispatch | ≥ 3 seconds between consecutive sends, every send | `gmail_sender.py` dispatch timing |
| Follow-up completion | Eligible unreplied records (≥ X days, default 7) receiving a threaded follow-up in the next run | ≥ 95% of eligible records followed up; 100% of follow-ups threaded (`In-Reply-To`/`References` present) | `followup_sender.py` + `email_sent_history.csv` |
| Reply detection accuracy | Replies present in IMAP inbox that suppress further follow-up for that thread | 100% of detected replies suppress follow-up; 0 follow-ups sent after a detected reply | `imap_reply_detector.py` sync outcome |
| Reply rate tracking | Replies ÷ cold outreach sent, per candidate, visible in analytics | Tracked and reported for every candidate every run (no minimum reply-rate guarantee; baseline established in v1.0) | `analytics.py` → `analytics_report.html` |
| Funnel visibility | Runs producing updated CSV state + `analytics_report.html` | 100% of completed runs (interactive or Option 8) refresh `analytics_report.html` | `analytics.py` output file timestamp |

---

## 4. Target Users & Personas

| Persona | Role in System | Key Actions | Receives |
|---|---|---|---|
| **Operator / Bench-or-Recruiting Coordinator** | Day-to-day driver of the system on the Windows host | Runs `main.py`; completes LinkedIn login/session refresh; reviews pending records in `recruiters.csv`; verifies tailored resume + JD hooks; types `"SEND"` to approve outreach; monitors replies via IMAP sync; runs Option 8 Automated Batch Mode | Live/Test send confirmations and run errors in the CLI |
| **Admin / Team Lead** | Supervisor and configuration owner | Configures `client_config.py` per candidate (target roles, base resume paths, send limits, follow-up interval); receives BCC on all outreach; reviews `analytics_report.html` and funnel KPIs; authorizes Test → Live switch (Section 9) | BCC on every cold application and follow-up; analytics report |
| **Registered Client Candidate** | The person on whose behalf outreach is performed (C2C) | Provides base DOCX/PDF resume and target role criteria (registered in `client_config.py`); available for interview follow-through outside this system | CC on applications and follow-ups sent for them |

### 4.1 Persona Constraints

- Only the Operator interacts with the CLI in v1.0; there is no candidate-facing or recruiter-facing UI.
- The Admin/Team Lead's BCC and the candidate's CC are system-enforced on dispatch (FR-5, FR-6), not optional operator choices.
- Candidate credentials are never handled by this system; Gmail App Password authentication is via `.env` (NFR-Security).

---

## 5. Scope Definition

### 5.1 In-Scope (MVP / v1.0)

| # | Capability | Contract / Detail |
|---|---|---|
| S-1 | CLI interactive menu & Option 8 Automated Batch Mode | `main.py` presents an interactive menu; Option 8 runs the end-to-end batch (scrape → filter → tailor → review gate → send → follow-up → IMAP sync → analytics) unattended except for the `"SEND"` gate |
| S-2 | Playwright Chromium US C2C scraping | Last 24 hours only; US geography `geoUrn=103644278`; C2C-focused query construction |
| S-3 | Three-dots clipboard post URL interceptor | Post URLs are captured via the post "three-dots" menu clipboard action rather than anchor scraping, so copied post URLs are reliable |
| S-4 | Strict US / non-bench / domain-mismatch filtering | `is_usa_job`, `matches_strict_filter` classify and exclude non-US, W2-only/full-time-only, bench-marketing, and domain-mismatched posts before review |
| S-5 | AI resume tailoring — Gemini/Groq/OpenRouter | `resume_customizer.py` with provider fallback (Gemini → Groq/OpenRouter); run-level DOCX style preservation; locked Word COM PDF export via `lock_util.py`; client-specific `*_customizer.py` hooks |
| S-6 | Gmail SMTP dispatch | STARTTLS on 587 with SSL-on-465 fallback; dynamic JD hooks in subject/body; tailored PDF attachment; 3-second inter-send delay; BCC Admin / CC candidate; daily send limits |
| S-7 | Threaded follow-ups | `followup_sender.py`; `In-Reply-To` / `References` headers; after X days (default 7, configurable per candidate in `client_config.py`) |
| S-8 | IMAP reply sync | IMAP SSL read-only inbox access; detected replies suppress follow-ups and update funnel state |
| S-9 | Flat CSV state | `recruiters.csv` (pending/filtered/sent pipeline state), `email_sent_history.csv` (send ledger and de-duplication source); runtime CSV header auto-migration |
| S-10 | Analytics reporting | `analytics.py` → dark-themed `analytics_report.html` with per-candidate funnel and reply-rate tracking |
| S-11 | LinkedIn session persistence | `linkedin_login.py` → local `session.json`; reused until expiry (FR-1) |

### 5.2 Out-of-Scope (Non-Goals)

| # | Non-Goal | Rationale / Boundary |
|---|---|---|
| O-1 | Non-US, full-time-only, or W2-only job scraping | v1.0 targets US C2C only; such posts are filtered out by FR-3, not served |
| O-2 | Bench-marketing outbound hotlists | The system serves registered client candidates' C2C applications; mass bench-marketing blasts are explicitly excluded |
| O-3 | Cloud SaaS multi-tenant web app | v1.0 is a local Windows client application for a single operator; no hosted UI, accounts, or tenancy |
| O-4 | Automated LinkedIn DMing / connection requests | LinkedIn is used for scraping/lead capture only; no automated messaging or network actions on LinkedIn |
| O-5 | Automatic sending without explicit human `"SEND"` confirmation | The `"SEND"` gate is a hard safety requirement (FR-5, FR-8); Option 8 does not bypass it |
| O-6 | Linux/macOS Word COM support | PDF export depends on Windows MS Word COM (`docx2pdf`); other platforms are unsupported in v1.0 |

---

## 6. Functional Requirements (FR-1 through FR-8)

### FR-1 — LinkedIn Authentication & Session Persistence

| Field | Detail |
|---|---|
| Module(s) | `linkedin_login.py` → `session.json` |
| Priority | P0 |
| Description | Establish and persist an authenticated LinkedIn browser session so scraping (FR-2) does not require re-login on every run. |

**Requirements**

- FR-1.1 `linkedin_login.py` launches Playwright Chromium, completes LinkedIn login (operator-assisted where LinkedIn presents checks), and saves storage state to local `session.json`.
- FR-1.2 Subsequent runs load `session.json` and verify the session is still authenticated before scraping.
- FR-1.3 Expired/invalid session is detected before scraping begins and the operator is prompted to re-run login; the run aborts gracefully rather than scraping unauthenticated.

**Acceptance Criteria**

- AC-1.1 After a successful `linkedin_login.py` run, `session.json` exists on disk and a fresh `main.py` process can load it without credentials.
- AC-1.2 With an expired/corrupt `session.json`, the system reports the expiry and does not attempt scraping; no partial records are written.
- AC-1.3 `session.json` is stored locally only and is never committed, emailed, or uploaded (see NFR-Security).

### FR-2 — Targeted LinkedIn Scraping & Email/URL Extraction

| Field | Detail |
|---|---|
| Module(s) | `linkedin_scraper.py` |
| Priority | P0 |
| Description | Scrape fresh US C2C recruiter posts from the last 24 hours and extract recruiter email and canonical post URL for each lead. |

**Requirements**

- FR-2.1 Use Playwright Chromium with the persisted `session.json` (FR-1).
- FR-2.2 Restrict search results to the last 24 hours and US geography (`geoUrn=103644278`), using C2C-oriented query terms from the candidate's `client_config.py` criteria.
- FR-2.3 Capture each post URL via the three-dots clipboard interceptor: open the post's "three-dots" menu, copy link, read clipboard, normalize to the canonical post URL.
- FR-2.4 Extract the recruiter email address from the post body where present; posts without an extractable email are retained in `recruiters.csv` with email marked missing and are not eligible for sending.
- FR-2.5 Persist every scraped lead (post URL, email, JD text, timestamp, candidate scope) to `recruiters.csv` before filtering, so filtering decisions are auditable.

**Acceptance Criteria**

- AC-2.1 A run returns only posts within the last 24 hours and the US geo filter; spot-check of 10 consecutive records shows no older/non-US posts.
- AC-2.2 ≥ 95% of presented posts carry a non-empty canonical post URL captured via the clipboard interceptor.
- AC-2.3 Every returned lead appears exactly once in `recruiters.csv` (re-runs do not duplicate the same post URL for the same candidate; see FR-5 de-duplication).

### FR-3 — Strict Filtering & Mismatch Classification

| Field | Detail |
|---|---|
| Module(s) | `is_usa_job`, `matches_strict_filter` (scraping/filter pipeline) |
| Priority | P0 |
| Description | Classify every scraped lead and admit only strict US C2C matches to the human review queue. |

**Requirements**

- FR-3.1 `is_usa_job` verifies the post is a US-based role (location/geo signals); non-US posts are classified excluded.
- FR-3.2 `matches_strict_filter` enforces, in order: US-only; C2C-eligible (excludes W2-only and full-time-only); non-bench-marketing; domain match against the candidate's target role criteria in `client_config.py`.
- FR-3.3 Every lead receives a persisted classification (`pending` / `filtered` + reason) in `recruiters.csv`; filtered leads never reach the `"SEND"` review queue.
- FR-3.4 Domain-mismatch classification is candidate-specific: the same post may pass for one registered candidate and be filtered for another.

**Acceptance Criteria**

- AC-3.1 A synthetic set containing one non-US post, one W2-only post, one bench-marketing post, and one domain-mismatched post results in all four classified `filtered` with reasons, and none presented for `"SEND"`.
- AC-3.2 A US C2C post matching the candidate's target domain passes both `is_usa_job` and `matches_strict_filter` and enters the pending review queue.
- AC-3.3 Filtering outcome and reason are readable from `recruiters.csv` after the run without re-running the classifier.

### FR-4 — AI Resume Customization & Style-Preserving PDF Conversion

| Field | Detail |
|---|---|
| Module(s) | `resume_customizer.py`, `lock_util.py`, `*_customizer.py` (client-specific hooks) |
| Priority | P0 |
| Description | Tailor the candidate's base DOCX resume to each JD with an LLM, preserving Word formatting at run level, then export a PDF through locked MS Word COM conversion. |

**Requirements**

- FR-4.1 `resume_customizer.py` sends the JD and the candidate's base resume text to the configured LLM provider with fallback order Gemini → Groq → OpenRouter on provider failure/quota error.
- FR-4.2 Tailoring edits resume content at **run level**: existing DOCX runs (font, size, bold/italic, styles, tables, layout) are preserved; the document is never rebuilt as plain text.
- FR-4.3 Client-specific `*_customizer.py` hooks (discovered per candidate registered in `client_config.py`) run after generic tailoring to apply candidate-specific adjustments, without breaking style preservation.
- FR-4.4 PDF conversion uses `docx2pdf` over MS Word COM, guarded by `lock_util.py`: a named mutex/lock serializes COM access; a hung `WINWORD.EXE` from a prior crashed run is recovered (terminated and lock released) before conversion proceeds.
- FR-4.5 Output PDF filenames are timestamped to prevent preview/attachment caching collisions, and non-ASCII characters are sanitized from attachment filenames.
- FR-4.6 Both the tailored DOCX and the exported PDF are written to the candidate's configured output location and linked to the `recruiters.csv` record before dispatch.

**Acceptance Criteria**

- AC-4.1 Given a formatted base DOCX (bold headings, italic lines, a table), the tailored DOCX retains those runs/styles when opened in Word; only wording targeted by the JD changes.
- AC-4.2 With the primary LLM provider forced to fail, tailoring completes via the next provider in the Gemini → Groq/OpenRouter fallback chain without operator intervention.
- AC-4.3 With a deliberately hung `WINWORD.EXE` present, the next conversion recovers (stale process cleared, lock released) and produces the PDF.
- AC-4.4 Two conversions of the same record in one run produce distinct timestamped PDF filenames; a filename containing non-ASCII characters is sanitized before attachment.

### FR-5 — Cold Outreach Dispatch & De-duplication

| Field | Detail |
|---|---|
| Module(s) | `gmail_sender.py`, `email_sent_history.csv` |
| Priority | P0 |
| Description | Send approved cold outreach emails via Gmail SMTP with the tailored PDF attached, JD-specific hooks, enforced BCC/CC, anti-throttling delay, and hard de-duplication. |

**Requirements**

- FR-5.1 **Human gate:** nothing is sent until the Operator reviews the pending record (tailored resume + drafted email with JD hooks) and explicitly types `"SEND"`. Any other input skips/aborts that record.
- FR-5.2 Dispatch via Gmail SMTP: STARTTLS on port 587 first; on failure fall back to SSL on port 465. Credentials come from `.env` (Gmail App Password).
- FR-5.3 Each email carries dynamic JD hooks (role, skills, requirements drawn from the specific post's JD), the FR-4 tailored PDF attachment, BCC to the Admin/Team Lead address from `client_config.py`, and CC to the registered candidate.
- FR-5.4 Enforce a minimum 3-second delay between consecutive sends and the per-candidate daily send limit configured in `client_config.py`.
- FR-5.5 **De-duplication:** before sending, check `email_sent_history.csv`; if the same recipient has already been emailed for the same candidate, skip and log the skip — zero duplicate outreach per candidate.
- FR-5.6 Every send (and every skip) is appended to `email_sent_history.csv`; the corresponding `recruiters.csv` record transitions to `sent` with timestamp.

**Acceptance Criteria**

- AC-5.1 In Test Mode with a valid pending record, withholding `"SEND"` sends nothing; typing `"SEND"` sends exactly one email with PDF attachment, BCC, and CC present.
- AC-5.2 Re-running dispatch for an already-sent `(candidate, recipient)` pair sends 0 additional emails and logs the de-duplication skip.
- AC-5.3 Forced STARTTLS failure falls back to SSL 465 and the email is delivered; both outcomes are logged.
- AC-5.4 Consecutive sends in one batch are each ≥ 3 seconds apart; sends stop at the configured daily limit.

### FR-6 — Threaded Follow-Up Automation

| Field | Detail |
|---|---|
| Module(s) | `followup_sender.py` |
| Priority | P1 |
| Description | Automatically follow up unreplied threads after a configurable interval, preserving email threading so replies stay in-context. |

**Requirements**

- FR-6.1 Identify eligible records: sent cold email, no detected reply (FR-7), and age ≥ X days where X defaults to 7 and is configurable per candidate in `client_config.py`.
- FR-6.2 Send follow-ups via the same Gmail SMTP path as FR-5 (including the `"SEND"` gate in interactive mode, daily limits, and 3-second delay), CC'ing the candidate and BCC'ing the Admin.
- FR-6.3 Every follow-up sets `In-Reply-To` to the original `Message-ID` and `References` to the thread chain, so the follow-up lands in the same Gmail thread.
- FR-6.4 Follow-ups attach the same tailored PDF as the original application unless the candidate configuration specifies otherwise.
- FR-6.5 Each follow-up is recorded in `email_sent_history.csv` linked to the original send; a thread receives at most one follow-up per configured interval cycle.

**Acceptance Criteria**

- AC-6.1 With X = 7, a cold email sent 6 days ago receives no follow-up; the same thread at 7 days receives exactly one.
- AC-6.2 The follow-up's raw headers contain `In-Reply-To` equal to the original `Message-ID` and a `References` header containing the original ID.
- AC-6.3 A thread with a detected reply (FR-7) receives no follow-up.

### FR-7 — IMAP Reply Detection & Sync

| Field | Detail |
|---|---|
| Module(s) | `imap_reply_detector.py` |
| Priority | P1 |
| Description | Poll the Gmail inbox over IMAP SSL and mark threads with recruiter replies, suppressing follow-ups and updating funnel state. |

**Requirements**

- FR-7.1 Connect via IMAP SSL using the `.env` Gmail App Password; access is read-only (no mail moves, deletes, or flag changes beyond read marking required for detection).
- FR-7.2 Match inbox replies to sent threads via `In-Reply-To`/`References`/subject-recipient correlation against `email_sent_history.csv`.
- FR-7.3 On a match, update the record state to `replied` in `recruiters.csv`/`email_sent_history.csv` so FR-6 suppresses any follow-up for that thread.
- FR-7.4 Sync runs as part of the `main.py` flow (interactive and Option 8) before follow-up selection, so same-run ordering is always: sync replies → then follow-ups.

**Acceptance Criteria**

- AC-7.1 A seeded inbox reply to a sent thread is detected on the next sync and the record state becomes `replied`.
- AC-7.2 After sync, FR-6 sends no follow-up to that thread in the same run.
- AC-7.3 IMAP failure (network/auth) is logged and the run continues without follow-up suppression changes; no inbox messages are altered.

### FR-8 — CLI Orchestration, Batch Mode & Analytics Reporting

| Field | Detail |
|---|---|
| Module(s) | `main.py`, `analytics.py` |
| Priority | P0 (orchestration & batch), P1 (analytics detail) |
| Description | Single entry point that drives the full pipeline interactively or as an unattended batch (Option 8), and renders the funnel report. |

**Requirements**

- FR-8.1 `main.py` presents an interactive CLI menu covering, at minimum: LinkedIn login/session check (FR-1), scrape (FR-2), filter/review queue (FR-3/FR-5 gate), resume tailoring (FR-4), dispatch (FR-5), follow-ups (FR-6), IMAP reply sync (FR-7), analytics (FR-8.3), and **Option 8 — Automated Batch Mode**.
- FR-8.2 Option 8 runs scrape → filter → tailor → IMAP sync → follow-up selection → analytics in sequence for all candidates registered in `client_config.py`, pausing only at the `"SEND"` gate(s); a failure in one candidate/record does not abort the batch.
- FR-8.3 `analytics.py` aggregates `recruiters.csv` + `email_sent_history.csv` into a dark-themed `analytics_report.html`: per-candidate leads scraped/filtered, resumes tailored, emails sent, follow-ups sent, replies detected, hits to daily limits, and reply rate.
- FR-8.4 At startup, `main.py` auto-migrates CSV headers: missing columns in `recruiters.csv`/`email_sent_history.csv` are added in place (existing data preserved) before any module reads them.
- FR-8.5 `main.py` supports an explicit Test Mode vs Live Mode switch (per candidate/run): Test Mode renders drafted emails and would-be attachments without dispatching; only Live Mode sends.

**Acceptance Criteria**

- AC-8.1 Launching `main.py` shows the interactive menu; Option 8 completes a full batch run for a configured candidate end-to-end (with `"SEND"` given) and refreshes `analytics_report.html`.
- AC-8.2 Deleting a column header from `recruiters.csv` and relaunching restores the header via auto-migration with all data rows intact.
- AC-8.3 `analytics_report.html` opens as a self-contained dark-themed page whose per-candidate counts reconcile with the CSVs (sent + replied + followed-up totals match).
- AC-8.4 In Test Mode, a full Option 8 run completes with 0 emails dispatched and a log line per suppressed send.

### 6.1 Requirement Traceability Summary

| Requirement | Module Anchor | Priority | Goals (Section 3.1) |
|---|---|---|---|
| FR-1 LinkedIn auth & session | `linkedin_login.py`, `session.json` | P0 | 1 |
| FR-2 Scraping & extraction | `linkedin_scraper.py` | P0 | 1 |
| FR-3 Strict filtering | `is_usa_job`, `matches_strict_filter` | P0 | 2 |
| FR-4 Resume customization & PDF | `resume_customizer.py`, `lock_util.py`, `*_customizer.py` | P0 | 3 |
| FR-5 Cold outreach & de-dup | `gmail_sender.py`, `email_sent_history.csv` | P0 | 4 |
| FR-6 Threaded follow-ups | `followup_sender.py` | P1 | 5 |
| FR-7 IMAP reply sync | `imap_reply_detector.py` | P1 | 6 |
| FR-8 CLI, batch & analytics | `main.py`, `analytics.py`, `analytics_report.html` | P0/P1 | 7 |

---

## 7. Non-Functional Requirements (NFRs)

### 7.1 Reliability & Fault Tolerance

| ID | Requirement |
|---|---|
| NFR-R1 | SMTP fallback: STARTTLS (587) failure retries over SSL (465) before the send is marked failed (FR-5.2). |
| NFR-R2 | LLM fallback: Gemini failure/quota retries via Groq, then OpenRouter (FR-4.1); no record is lost on provider failure. |
| NFR-R3 | Hung `WINWORD.EXE` recovery: stale Word processes and COM locks from crashed runs are cleared via `lock_util.py` before the next conversion (FR-4.4). |
| NFR-R4 | COM mutex locking: all Word COM conversions are serialized through one lock so concurrent batch records cannot corrupt each other's conversion. |
| NFR-R5 | Batch resilience: a per-record failure (scrape, LLM, COM, SMTP) is logged and skipped; remaining records and candidates continue (FR-8.2). |
| NFR-R6 | Idempotent state writes: re-running any stage does not duplicate `recruiters.csv` rows or `email_sent_history.csv` entries for the same event. |

### 7.2 Safety & Deliverability

| ID | Requirement |
|---|---|
| NFR-S1 | Minimum 3-second delay between consecutive sends (FR-5.4, FR-6.2). |
| NFR-S2 | Per-candidate daily send limit configured in `client_config.py` is enforced in both cold and follow-up dispatch; hitting the limit pauses sending for that candidate until the next day, without data loss. |
| NFR-S3 | Test vs Live mode is explicit and visible in the CLI before any dispatch; Test Mode never dispatches (FR-8.5). |
| NFR-S4 | The `"SEND"` human gate cannot be bypassed by configuration, CLI flags, or Option 8 (FR-5.1, O-5). |
| NFR-S5 | Admin BCC and candidate CC are applied by the sender code on every live email; they cannot be removed by the Operator at the prompt. |

### 7.3 Data Integrity

| ID | Requirement |
|---|---|
| NFR-D1 | Runtime CSV header auto-migration: `main.py` adds any missing headers to `recruiters.csv`/`email_sent_history.csv` at startup, preserving existing rows (FR-8.4). |
| NFR-D2 | Non-ASCII attachment filename sanitization: PDF/DOCX attachment names are stripped of non-ASCII characters before sending to avoid SMTP attachment corruption (FR-4.5). |
| NFR-D3 | Timestamped PDF filenames prevent preview/attachment caching collisions when the same resume is regenerated (FR-4.5). |
| NFR-D4 | Append-only send ledger: `email_sent_history.csv` is the system of record for de-duplication and reply correlation; entries are never silently edited or deleted by the application. |
| NFR-D5 | Classification auditability: every scraped lead retains its filter outcome and reason in `recruiters.csv` (FR-3.3). |

### 7.4 Security

| ID | Requirement |
|---|---|
| NFR-SEC1 | Gmail App Password is read from `.env` only; it is never hard-coded, logged, or written into CSVs/reports. |
| NFR-SEC2 | IMAP access is read-only for reply detection (FR-7.1); no destructive mailbox operations. |
| NFR-SEC3 | `session.json` (LinkedIn storage state) is local-only: stored beside the application, excluded from any sharing/commit, and treated as a credential-equivalent secret. |
| NFR-SEC4 | LLM provider keys are likewise read from `.env`; JD/resume text sent to providers is limited to what tailoring requires. |
| NFR-SEC5 | No candidate PII beyond what `client_config.py`, the CSV state, and the generated emails/reports require is persisted. |

---

## 8. Key Constraints, Assumptions & Risks

### 8.1 Constraints

| # | Constraint | Implication |
|---|---|---|
| C-1 | Windows 10/11 + licensed MS Word required for `docx2pdf` COM conversion | The application is Windows-only in v1.0 (O-6); hosts without licensed Word cannot convert resumes to PDF |
| C-2 | Python 3.10+ runtime | Dependencies (Playwright, `docx2pdf`, `python-docx`, SMTP/IMAP stdlib) must support 3.10+ |
| C-3 | LinkedIn DOM/UI is third-party and unstable | Selectors and the three-dots clipboard flow can break without notice (see Risks) |
| C-4 | Flat CSV state (`recruiters.csv`, `email_sent_history.csv`) | Single-operator local execution only; no concurrent writers (see Assumptions) |
| C-5 | Gmail App Password authentication | Requires a Google account with App Passwords enabled; OAuth is out of v1.0 scope |
| C-6 | LLM provider availability/quota (Gemini/Groq/OpenRouter) | Tailoring throughput depends on external quotas; fallback chain mitigates but does not eliminate risk |

### 8.2 Assumptions

| # | Assumption |
|---|---|
| A-1 | Single Operator runs the system locally; CSV files are never edited by two processes at once. Header auto-migration (NFR-D1) assumes no concurrent writer during migration. |
| A-2 | Each registered candidate has a base DOCX resume on the Windows host, reachable via the path configured in `client_config.py`, and target role criteria sufficient for FR-3 domain matching. |
| A-3 | Recruiter posts in scope are US C2C roles from the last 24 hours reachable under the Operator's LinkedIn session and geography filter (`geoUrn=103644278`). |
| A-4 | The sending Gmail account's inbox is the same mailbox monitored by IMAP reply sync, so replies arrive where FR-7 looks. |
| A-5 | Licensed MS Word is installed and activatable on the host, and `WINWORD.EXE` can be terminated/relaunched by the Operator's account for NFR-R3 recovery. |

### 8.3 Risks

| Risk | Impact | Likelihood | Mitigation |
|---|---|---|---|
| LinkedIn DOM/UI changes break scraping selectors or the three-dots clipboard flow | High — FR-2 stops producing leads | High | Keep selectors centralized in `linkedin_scraper.py`; clipboard interceptor degrades to a logged per-post failure (batch continues, NFR-R5); re-verify selectors after any LinkedIn UI change (Section 9) |
| LinkedIn session expiry / CAPTCHA / account check during login or scraping | High — run aborts (FR-1.3) | Medium | Operator-assisted re-login via `linkedin_login.py`; session-validity check before scraping; never retry login aggressively in batch mode |
| Hung `WINWORD.EXE` / COM lock contention blocks PDF conversion | Medium — FR-4 stalls | Medium | `lock_util.py` mutex + stale-process recovery (FR-4.4, NFR-R3/R4); serialized conversions |
| LLM provider outage or quota exhaustion (all of Gemini/Groq/OpenRouter) | Medium — tailoring paused | Medium | Three-provider fallback chain (FR-4.1); records remain `pending` in `recruiters.csv` for a later retry; Test Mode validates quotas before Live |
| Gmail sending limits / spam-flagging from volume or rapid sends | High — account restriction, missed outreach | Medium | 3-second delay (NFR-S1), per-candidate daily limits (NFR-S2), `"SEND"` gate (NFR-S4), Admin BCC visibility |
| Flat CSV corruption or concurrent-edit damage | Medium — de-dup/funnel state unreliable | Low (single-operator, A-1) | Header auto-migration (NFR-D1), append-only ledger (NFR-D4), idempotent writes (NFR-R6); enforce single-operator local execution |
| SMTP port 587 and 465 both unavailable | Medium — dispatch paused for the run | Low | NFR-R1 fallback covers single-port failure; failed sends stay `pending` and are retried next run, never marked sent |
| IMAP reply missed → follow-up sent after a reply | Low — minor candidate-experience harm | Low | Sync-before-follow-up ordering (FR-7.4); `In-Reply-To` correlation; reply state check in FR-6.1 |
| Non-ASCII filename / preview-cache attachment defects | Low — recruiter receives a broken attachment | Medium | Sanitization + timestamped filenames (FR-4.5, NFR-D2/D3); visual PDF check in Test Mode (Section 9) |

---

## 9. High-Level Release Readiness Criteria

A candidate may switch from **Test Mode to Live Mode** only when every P0 item below is verified for that candidate (Admin/Team Lead verifies; Operator executes). P1 items must be verified before the first unattended Option 8 batch cycle that relies on them.

### 9.1 Per-Candidate Live-Switch Checklist

| # | Criterion | Verification |
|---|---|---|
| R-1 | `client_config.py` entry complete: base DOCX path valid, target role criteria set, Admin BCC and candidate CC addresses correct, daily limit and follow-up interval (default 7 days) confirmed | Admin reviews config; Operator runs Test Mode configuration check with 0 errors |
| R-2 | LinkedIn session valid: `linkedin_login.py` run completed, `session.json` loads, FR-1 check passes | Fresh `main.py` start shows authenticated session |
| R-3 | Scraping proven: FR-2 run returns last-24h US C2C posts (`geoUrn=103644278`) with clipboard-captured post URLs in `recruiters.csv` | Spot-check ≥ 10 records: timestamps within 24h, US geo, non-empty canonical URLs |
| R-4 | Filtering proven: FR-3 excludes non-US / W2-only / bench / domain-mismatch; only strict matches reach review | Seeded or live negative examples classified `filtered` with reasons (AC-3.1) |
| R-5 | Resume tailoring proven: FR-4 DOCX preserves run-level formatting; Word COM PDF exports under `lock_util.py`; Word licenses verified on host | Open tailored DOCX + PDF in Word; confirm formatting and readable PDF |
| R-6 | Dispatch proven in Test Mode: FR-5 draft renders correct JD hooks, attachment, BCC, CC; withholding `"SEND"` sends nothing; typing `"SEND"` is the only dispatch path | Test Mode run with 0 live sends logged (AC-8.4) until Live is deliberately enabled |
| R-7 | De-duplication proven: re-dispatch of a sent `(candidate, recipient)` is skipped via `email_sent_history.csv` | AC-5.2 re-run sends 0 duplicates |
| R-8 | Follow-up + reply sync proven: IMAP SSL sync detects a reply and suppresses follow-up; an unreplied thread ≥ X days (default 7) gets a threaded follow-up with `In-Reply-To`/`References` | AC-6.1–AC-6.3, AC-7.1–AC-7.2 verified in Test Mode or against a seeded thread |
| R-9 | Analytics proven: `analytics.py` regenerates dark-themed `analytics_report.html` reconciling with the CSVs | Admin opens report; per-candidate sent/replied/follow-up counts match CSV totals (AC-8.3) |
| R-10 | Safety settings verified: 3-second delay active, daily limit set and enforced, `.env` holds Gmail App Password + LLM keys (never logged), `session.json` local-only | Config/` .env` review by Admin; timed Test dispatch confirms delay |
| R-11 | Fallbacks smoke-tested: SMTP 587→465 and LLM Gemini→Groq/OpenRouter paths exercised at least once (forced failure) | AC-5.3, AC-4.2 evidence in run log |
| R-12 | CSV integrity verified: `recruiters.csv` and `email_sent_history.csv` headers auto-migrate cleanly with data preserved | AC-8.2 header-deletion drill on a copy of the CSVs |

### 9.2 Live-Switch Rule

> Test Mode → Live Mode is a **per-candidate, Admin-authorized** switch recorded against the candidate's `client_config.py` entry. Until R-1 … R-12 pass, the candidate remains in Test Mode: full pipeline execution with zero dispatch. Re-verify R-2, R-3, and R-5 after any LinkedIn UI change, Word/host change, or candidate resume/config change.

---

*End of PRD v1.0 — `docs/01_PRD.md`*

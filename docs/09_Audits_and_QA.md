# Audits, Logging & QA Validation Checklist Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & QA Strategy

| Field | Detail |
|---|---|
| Document | `docs/09_Audits_and_QA.md` — Audits, Logging & QA Validation Checklist |
| Version | 1.0 (aligned to PRD §9, TRD §7, Database Schema, Backend Schema, Auth & Security, Governance v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/03_TRD.md`](03_TRD.md) · [`docs/04_Database_Schema.md`](04_Database_Schema.md) · [`docs/06_Auth_Security_Schema.md`](06_Auth_Security_Schema.md) · [`docs/08_Governance_Rules.md`](08_Governance_Rules.md) |
| Entry Criteria | PRD §9 checklist R-1…R-12 is the release gate; this document is its operating procedure |

### 1.1 QA Model for a Local Pipeline with Live External Dependencies

This system has no mockable service boundary of its own: every stage talks to a **live, variable external dependency** on the Operator's Windows host. QA is therefore stage-gated and evidence-based rather than suite-based:

| Dependency | Variability Risk | QA Approach (this document) |
|---|---|---|
| LinkedIn DOM (`linkedin_scraper.py`) | Selectors/two-dot menu break without notice; session expires | Test Mode dry-run scrape + visual spot-check of `recruiters.csv` (§5); failure playbook §3 |
| MS Word COM (`docx2pdf` under `lock_util.py`) | Hung `WINWORD.EXE`, license/host issues, formatting damage | Visual PDF audit of `scratch/` output vs `clients/` original (§5); playbook §3 |
| Gmail SMTP/IMAP (`gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py`) | Port blocks, App Password expiry, threading defects | Internal-test-address smoke verification, header inspection, read-only IMAP reply test (§5) |
| LLM APIs — Gemini / Groq / OpenRouter (`resume_customizer.py`) | Rate limits, malformed JSON, fabricated content | Fallback-chain log audit (§2) + Operator visual/truthfulness inspection at the `"SEND"` gate (GOV-5.1) |
| Flat CSV state (`recruiters.csv`, `email_sent_history.csv`) | Header drift, duplicate rows, enum/timestamp corruption | §4 invariant audits run before trusting any metric or dispatch decision |

### 1.2 How Test Mode Validates End-to-End Safely

- **Test Mode is the QA environment.** It executes the complete pipeline — scrape → filter → tailor → COM compile → draft render → follow-up selection → IMAP sync → analytics — with **zero production dispatches** and a log line per suppressed send (PRD AC-8.4, GOV-2.2).
- The single permitted live-transport check inside QA is the **internal test address** (§5.3): an Operator-controlled mailbox, never a recruiter address. Everything else is proven on rendered drafts, generated PDFs, CSV state, and logs.
- A candidate graduates Test → Live only when **every box in §5 is checked for that candidate** and the Admin/Team Lead authorizes the switch (PRD §9, GOV-2.2). Any config change (`client_config.py`) or new `*_customizer.py` re-enters Test Mode verification.

---

## 2. Audit Trail & Logging Strategy

### 2.1 Structured Event Log Standard

Every pipeline stage emits structured event lines (Rich console output, docs/05 §6.4 / docs/07) with this common field set — enough to reconstruct any run without opening a debugger:

```text
<timestamp>  <module>  stage=<stage>  candidate=<key>  record=<recruiter_email|post_url|message_id>  event=<name>  outcome=ok|skip|warn|error  detail=<stage fields below>
```

Rules (docs/05 §6.4, strict): log every failure **and** every skip with module + stage + candidate + record identity; log every fallback taken with its trigger; surface errors in persisted state, never swallow them silently.

### 2.2 Per-Stage Event Fields (locked)

| Stage | Events Must Carry |
|---|---|
| **Scrape** (`linkedin_scraper.py`) | Search `role`; geo filter `geoUrn=103644278` (+ last-24h window); cards scanned (of 6 passes); emails extracted (count + per-record address); records tagged `pending` vs `mismatched_role` (counts + reason); clipboard failures per post (TRD F-2) |
| **Customization** (`resume_customizer.py`, `lock_util.py`, hooks) | Source resume path resolved from `clients/`; active LLM provider used (Gemini / Groq / OpenRouter) + model; fallback triggers (HTTP status / timeout / validation rule V-1…V-6, docs/05 §4.3); JSON validation status (pass/provider rejected); COM PDF export duration + output path in `scratch/`; hung-WORD recovery taken (Y/N) |
| **Outreach** (`gmail_sender.py`) | De-duplication skips (`(candidate, recruiter_email)` hit in `email_sent_history.csv`); SMTP port used (`587` STARTTLS vs `465` SSL fallback); `Message-ID` captured on acceptance; CC candidate + BCC Admin targets (addresses are config values, not secrets); final status `sent`/`failed`; send timestamp; 3-second cooldown observed |
| **Follow-up & IMAP** (`followup_sender.py`, `imap_reply_detector.py`) | Eligible records scanned (predicates of docs/04 §5.3) and selected; `In-Reply-To`/`References` headers set (original `message_id`); IMAP `SINCE DD-Mon-YYYY` window start + derivation (oldest unreplied vs 30-day default); batch count (100/batch); matched `replied=1` updates (count + thread identity) |

### 2.3 Log Redaction Rule (absolute)

Never log, at any stage or verbosity:

- Any `.env` value: `LINKEDIN_PASSWORD`, `GMAIL_APP_PASSWORD`, `GEMINI_API_KEY`, `GROQ_API_KEY`, `OPENROUTER_API_KEY` (log the variable *name* or provider name only);
- Raw `session.json` contents or cookie values (§3 of docs/06 — the file is credential-equivalent);
- Email bodies, JD full text beyond the record identity already persisted in CSVs, or raw clipboard contents (docs/06 §6.3).

A log line that would need a secret to be intelligible is rewritten to name the variable/stage instead (docs/07 §2.3 pattern).

---

## 3. Failure Recovery & Resilience Playbooks

| Failure Scenario | Detection Signal | Automated Recovery | Manual Operator Action |
|---|---|---|---|
| **Hung Microsoft Word COM instance** (`WINWORD.EXE` lockup / `docx2pdf` hang) | Conversion exceeds timeout; stale `WINWORD.EXE` + `lock_util.py` lock present with no live conversion; `WARNING: Stale WINWORD.EXE detected…` (docs/07 §4) | `lock_util.py` mutex recovery: `taskkill /f /im winword.exe`, stale lock released, conversion retried once under the lock (TRD F-5, GOV-6.1/GOV-6.2) | If recovery repeats: close stray interactive Word windows, verify the Word license/install, re-run. Never kill Word outside the lock lifecycle |
| **LinkedIn session expiry / CAPTCHA / 2FA challenge** | Global-navigation check fails on `session.json` load; login stalls at a challenge page | Scrape halts **before any CSV write**; run aborts that flow with the expired-session message; no automated credential retries (TRD F-1) | Run Option 2 (`linkedin_login.py` headful): complete login + CAPTCHA/2FA by hand in the visible browser; confirm `session.json` refreshed, then re-run |
| **Three-dots clipboard URL interceptor failure** | Post-copy `readText()` empty after `writeText('')` clear; copied value fails LinkedIn-URL canonicalization | Per-post skip: lead persisted with empty `post_url`, failure logged, scrape loop continues to next card (TRD F-2) | Spot-check affected rows in `recruiters.csv`; if failures are systematic (all cards), LinkedIn DOM likely changed — re-verify selectors in `linkedin_scraper.py` before Live (PRD §9 R-3) |
| **LLM API failure / rate limit / malformed JSON** | HTTP 429/5xx, timeout, or docs/05 §4.3 validation failure (V-1…V-6) on the active provider | Provider fallback chain in order: Gemini (`gemini-2.0-flash`) → Groq (`llama-3.3-70b-versatile`) → OpenRouter (`meta-llama/llama-3.3-70b-instruct:free`); malformed output rejected wholesale, never partially applied (TRD F-3/F-4) | If all three fail: check/fix the three API keys + quotas in `.env` (names only in logs), then re-run — record stays `pending`. Repeated JSON failures → tighten prompt/JSON-only instruction before Live |
| **SMTP port 587 STARTTLS block/timeout** | `smtplib` connect/handshake exception on `smtp.gmail.com:587` | Automatic fallback to `smtp.gmail.com:465` SSL (implicit TLS), same message/attachment/routing (TRD F-6) | If 465 also fails: check network/firewall/proxy; record stays `pending` (never marked `sent`); re-run when reachable. Persistent 587-only failure → treat 465 as the working path and note it in the run log review (§6) |
| **Gmail attachment preview caching or `"noname"` issue** | Recruiter/test inbox shows generic `noname` attachment or a stale cached PDF | Prevention is automatic: non-ASCII stripped from attachment names + timestamped `CandidateName_Resume_<ts>.pdf` naming (docs/06 §6.1) — a cached/stale file can never be re-attached under the same name | On any report of a bad attachment: verify the sent name pattern in the log/`email_sent_history.csv` audit (§4), regenerate the PDF in `scratch/` (new timestamp), and re-verify visually (§5.2) before re-sending |
| **Corrupt or missing CSV headers** | Startup header check finds missing/duplicate/blank columns in `recruiters.csv` or `email_sent_history.csv` | Runtime auto-migration (docs/04 §6, GOV-7.1): file created with canonical header if missing; missing columns appended in canonical order with safe defaults; **existing rows preserved, never overwritten** | Confirm the `[FIXED]` startup lines (docs/07 §2.3); if a file is unmigratable, restore the pre-batch timestamped backup (docs/04 §7.3) — never hand-edit headers without relaunching so migration validates first |

---

## 4. Data Integrity & Schema Drift Audits

Run §4 before trusting analytics (§5.6), before any Live batch, and after any manual CSV touch. All checks are full-scan predicates over the two files (docs/04 §5); timestamps compare lexicographically as `YYYY-MM-DD HH:MM:SS`.

| # | Audit | Check (exact predicate / rule) | Pass Condition |
|---|---|---|---|
| D-1 | **Header verification** | `recruiters.csv` header == `recruiter_name,recruiter_email,role,post_url,job_description,email_sent_status,timestamp` (7 cols); `email_sent_history.csv` header == docs/04 §4 twelve columns, in order | Exact match, or auto-migration `[FIXED]` lines explain every addition (docs/04 §6) |
| D-2 | **UTF-8 multiline escaping** | Both files parse with a real CSV parser at `encoding="utf-8"`, `newline=""` (never line-splitting); every row parses to exactly 7 / 12 fields; multiline `job_description` values survive round-trip inside quotes (`QUOTE_MINIMAL`, docs/04 §7.1) | Zero parse errors; zero ragged-width rows |
| D-3 | **Duplicate check** | `email_sent_history.csv`: group by `(lower(trim(recruiter_email)), candidate)` — count must be **1** per group (scoped primary key, docs/04 §4); additionally no duplicate non-empty `message_id` among `sent` rows | 0 duplicate groups; 0 duplicate Message-IDs |
| D-4 | **Enum validity** | `recruiters.csv.email_sent_status ∈ {pending, sent, failed, mismatched_role}`; `email_sent_history.csv.email_sent_status ∈ {sent, failed}`; `replied ∈ {0, 1}`, `followup_count` a non-negative integer | 0 out-of-enum values anywhere |
| D-5 | **Timestamp format** | Every `timestamp`, and every non-empty `last_followup_at`, matches `YYYY-MM-DD HH:MM:SS` (regex `^\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}$`) and parses as a real local datetime | 0 malformed timestamps (empty allowed only where docs/04 permits: `last_followup_at` when `followup_count == 0`) |
| D-6 | **Orphaned follow-up check** | For every history row with `followup_count > 0`: `message_id` non-empty **and** `last_followup_at` a valid timestamp; conversely `followup_count == 0 ⇒ last_followup_at` empty; a `replied == 1` row must have `email_sent_status == "sent"` | 0 orphans in either direction |
| D-7 | **Cross-table integrity** | Every `email_sent_history.csv` row's `recruiter_email` exists in `recruiters.csv` (logical join, docs/04 §2); every `sent` history row has non-empty `subject` and `message_id`; dispatchable recruiters rows (`pending` at gate time) have non-empty `recruiter_email` | 0 orphan outreach rows; 0 sent rows missing subject/Message-ID |

Any D-check failure stops the line: fix the cause (restore backup / re-run migration / correct the producing stage per §3), re-run §4 until clean, and only then proceed to §5 or Live.

---

## 5. Pre-Live QA & Test Mode Validation Checklist

Checkbox-ready gate per candidate (GOV-2.2; Admin/Team Lead authorizes the Test → Live switch per PRD §9). **All boxes checked = Live may be authorized for that candidate.** Work top to bottom; a failed box returns to the named playbook (§3).

### 5.1 Environment & `.env` Validation

- [ ] `.env` loads at startup with **all required keys present by name** (docs/07 §2.3 check shows OK): `LINKEDIN_EMAIL`, `LINKEDIN_PASSWORD`, `GMAIL_EMAIL`, `GMAIL_APP_PASSWORD`, `GEMINI_API_KEY`, `GROQ_API_KEY`, `OPENROUTER_API_KEY` (+ model variables at locked defaults)
- [ ] `GMAIL_APP_PASSWORD` is a Google **App Password** (2-Step Verification enabled) — main Google password nowhere in `.env`
- [ ] `playwright install` completed post-`pip install -r requirements.txt`; Playwright Chromium launches headful (Option 2 probe) and headless
- [ ] Licensed MS Word verified on this host: a manual DOCX opens in Word and `WINWORD.EXE` is invocable by the Operator account (PRD A-5)
- [ ] `.gitignore` in place with the docs/06 §2.2 minimum set (`.env`, `session.json`, `clients/`, `scratch/`, `recruiters.csv`, `email_sent_history.csv`); no secret values in code or console history

### 5.2 LinkedIn Auth, Scraper Dry Run & Resume Visual Audit

- [ ] Option 2 completes headful login (incl. any CAPTCHA/2FA by hand); `session.json` written only after global-navigation detection; startup view shows `session.json OK`
- [ ] Test Mode scrape dry run: only last-24h, US (`geoUrn=103644278`) C2C posts harvested; spot-check ≥ 10 rows of `recruiters.csv` — canonical post URLs present, timestamps in-window
- [ ] US/bench/domain filtering verified: known-bad examples (non-US location, bench/hotlist phrasing, W2/full-time-only, wrong-domain role) all classified `mismatched_role`/filtered and **none** reach the pending review table
- [ ] Generated tailor PDF in `scratch/` visually inspected: fonts, bold/italic, tables, spacing and layout preserved vs the `clients/` original; original file in `clients/` byte-untouched (read-only rule GOV-5.2)
- [ ] Tailored content truthful: titles, employers, dates, and skills match the candidate's real history; JD keywords woven 2–3×/project, nothing fabricated (GOV-5.1)
- [ ] COM path exercised once under `lock_util.py`, including the hung-WORD recovery notice path (§3) or an equivalent forced-failure drill (PRD R-11)

### 5.3 Test Mode Outreach Verification

- [ ] Full Test Mode run for the candidate completes with **0 production dispatches**: every would-be send rendered + logged as suppressed (PRD AC-8.4); seeded already-sent `(candidate, recruiter_email)` pair is de-dup-skipped and logged
- [ ] Internal test-address smoke check (the only permitted live recipient is the Operator-controlled internal test address): subject/body contain the **top-3 JD keyword hooks** for that JD; **CC** = candidate, **BCC** = Admin/Team Lead both present; attachment opens as a clean PDF named `CandidateName_Resume_<timestamp>.pdf` (non-ASCII stripped, no `noname`, no stale-cache confusion)
- [ ] `email_sent_history.csv` records the smoke send with status `sent`, correct `subject`, and a captured unique `message_id`; the matching `recruiters.csv` lead shows `sent`
- [ ] Transport fallbacks smoke-tested: forced 587 failure delivers via 465 SSL with both outcomes logged; forced primary-LLM failure completes via Groq/OpenRouter with the switch logged (PRD R-11)

### 5.4 Follow-Up Threading Verification

- [ ] Eligibility proven: a thread aged `< X` days (default 7) receives nothing; the same thread at `≥ X` days with `followup_count == 0` and `replied == 0` receives exactly one follow-up
- [ ] Threading proven in Gmail: follow-up subject is `"Re: <original subject>"`, arrives **inside the original thread** (`In-Reply-To` = original `message_id`, `References` chain present — inspect raw headers on the test thread), resume re-attached
- [ ] Bookkeeping proven: history row shows `followup_count = 1` and `last_followup_at` set; original `timestamp` unchanged; a second cycle sends no further follow-up to that thread

### 5.5 IMAP Reply Sync Verification

- [ ] A reply sent from a test inbox to the smoke thread is detected on the next `check_replies()` scan: history row flips to `replied = 1`, scan log shows the `SINCE DD-Mon-YYYY` window + batch-of-100 fetch
- [ ] Read-only proven: the test reply and surrounding `INBOX` messages are unmoved, undeleted, and flag-unchanged after sync (EXAMINE + PEEK discipline, docs/06 §4.2)
- [ ] Suppression proven: after `replied = 1`, the thread is never selected by §5.4 eligibility again, including in the same run's follow-up pass (sync-before-follow-up ordering)

### 5.6 Analytics Dashboard Audit

- [ ] `analytics_report.html` regenerates and **opens offline** from `file://` (single file, no network requests — disable network / view source to confirm zero external refs)
- [ ] All six KPI cards + per-candidate table + funnel reconcile with the CSVs by the docs/04 §5.5 formulas (hand-check Total Sent and Reply Rate against `email_sent_history.csv` counts)
- [ ] Header shows the correct generation timestamp, date window, and filter summary; status badges are text-labeled, not color-only (docs/07 §6)

**Gate rule:** §5 complete for a candidate + PRD §9 R-1…R-12 satisfied → Admin/Team Lead authorizes that candidate's Test → Live switch. Any config/customizer change afterwards re-enters at §5.1 (GOV-2.2).

---

## 6. Post-Run Audit Routine

Quick recurring checks (Operator daily, Admin/Team Lead weekly):

| Cadence | Step | Action on Finding |
|---|---|---|
| **After every run** | Review `failed` sends (`email_sent_history.csv` + `failed` leads) and the run's error/warning lines (§2 fields) | Diagnose per §3 playbook (transport vs LLM vs COM); records stay retryable — fix cause, re-run, never hand-flip statuses without fixing the stage |
| **After every run** | Confirm the run summary reconciles: sent/skipped/failed counts vs ledger rows appended; de-dup skips logged; cooldown/daily-limit stops noted | Any mismatch → run §4 (D-3/D-7) before the next dispatch |
| **Weekly** | Inspect `mismatched_role` false positives: sample filtered `job_description`s against `CANDIDATE_ROLES`/`exclusion_keywords` | Genuine mismatches stay; systematic false positives → adjust roles/exclusions in `client_config.py` — which **re-enters Test Mode verification** (GOV-2.2) before Live resumes |
| **Weekly** | Check `scratch/` disk use: aged working DOCX/PDFs from completed threads | Delete only Operator-confirmed obsolete artifacts (sent + replied/expired threads); never delete `clients/` originals; keep what pending follow-ups still re-attach (GOV-7.3) |
| **Weekly** | Back up `recruiters.csv` + `email_sent_history.csv` to timestamped local copies (docs/04 §7.3 naming); reopen a backup copy to confirm it parses (D-2) | A backup that does not parse is not a backup — regenerate it before the next batch |
| **Weekly** | Re-run all §4 D-checks; review dashboard KPIs for anomalies (reply-rate collapse, follow-up spike, limit-hit clustering) | Anomalies → trace via §2 log fields to the stage; fix stage, not the metric |
| **Monthly / on incident** | Credential hygiene sweep: `.env` keys + Gmail App Password + `session.json` validity; `.gitignore` still covers all six paths; no secrets in logs/code (docs/06 §2.2) | Rotate per docs/06 §2.2 least-privilege rules; expired session → Option 2 re-auth (§3) |

---

*End of Audits, Logging & QA Validation Checklist v1.0 — `docs/09_Audits_and_QA.md` (baselines: `docs/03_TRD.md`, `docs/04_Database_Schema.md`, `docs/06_Auth_Security_Schema.md`, `docs/08_Governance_Rules.md`)*
# Governance Rules & Operational Policies Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Governance Scope

| Field | Detail |
|---|---|
| Document | `docs/08_Governance_Rules.md` — Governance Rules & Operational Policies |
| Version | 1.0 (aligned to PRD / Flow Structure / TRD / Database Schema / Backend Schema / Auth & Security / UI/UX v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md) · [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) · [`docs/04_Database_Schema.md`](04_Database_Schema.md) · [`docs/05_Backend_Schema.md`](05_Backend_Schema.md) · [`docs/06_Auth_Security_Schema.md`](06_Auth_Security_Schema.md) |
| Rule ID Scheme | `GOV-<section>.<n>` — every rule in §§2–7 carries one ID, collected in the §7.3 compliance summary |

### 1.1 Purpose

The PRD defines *what* the system does and the TRD/schema documents define *how*; this document defines **what is permitted** — the operational boundaries, compliance guardrails, and safety rules that govern automated C2C recruiter sourcing, AI resume tailoring, and Gmail cold outreach performed **only on behalf of registered client candidates** (docs/05 §2 `CLIENTS`).

Where a convenience default and a rule here conflict, the rule wins. Rules are enforceable at runtime (module-enforced), at the `"SEND"` gate (Operator-enforced), or by exclusion (config/state-enforced) — the §7.3 table states the mechanism and the violation action for each rule.

### 1.2 Governance Principles

| # | Principle | In One Line |
|---|---|---|
| P-1 | Human authority over automation | No email leaves the system without a human reviewing the exact records and typing `"SEND"` (GOV-2.1) |
| P-2 | Rate restraint | Throttling, daily caps, and a single follow-up cadence keep outreach human-paced (GOV-3.x) |
| P-3 | Relevance before volume | Only US C2C, non-bench, domain-matched leads may ever reach the dispatch queue (GOV-4.x) |
| P-4 | Truthfulness of tailored resumes | AI may rephrase and emphasize; it may never invent experience (GOV-5.1) |
| P-5 | Original-asset protection | Candidate originals in `clients/` are read-only; all derived work lives in `scratch/` (GOV-5.2) |
| P-6 | Single-writer integrity | One Operator, one `main.py` process, one COM lock at a time (GOV-6.x) |
| P-7 | Controlled change | Schema and candidate changes enter only through migration + onboarding validation (GOV-7.x) |

### 1.3 Scope Boundaries (non-goals are governance boundaries)

Out of scope per PRD §5.2, and therefore prohibited by policy, not merely unimplemented: non-US / full-time-only / W2-only scraping (O-1), bench-marketing outbound hotlists (O-2), cloud SaaS multi-tenant operation (O-3), automated LinkedIn DMing/connection requests (O-4), any sending without the `"SEND"` gate (O-5), and Linux/macOS operation (O-6). A rule violation discovered at runtime results in the **affected operation stopping with state preserved** (record stays `pending` / thread stays eligible / candidate excluded) and the failure logged — never a silent workaround.

---

## 2. Human-in-the-Loop Approval & Execution Modes

### GOV-2.1 — Explicit `"SEND"` Confirmation Gate

- **Rule:** In interactive mode (and at the Option 8 batch gate) **no outbound email is dispatched** until the Operator has inspected the pending records (docs/07 §3.4 table) and typed the exact uppercase string `SEND`. Any other input cancels that dispatch; lowercase or `yes` does not confirm (docs/07 §3.1).
- **Enforced by:** `main.py` prompt logic. `gmail_sender.py`/`followup_sender.py` dispatch only records handed to them post-gate (docs/05 §6.3 rule 4); no config key, CLI flag, or batch setting may bypass the gate (PRD NFR-S4).
- **Violation action:** dispatch does not occur; Operator returns to the menu. There is no retry loop and no partial send.

### GOV-2.2 — Test Mode vs. Live Mode Policy

- **Rule:** **Test Mode verification is mandatory** whenever (a) a new candidate is onboarded, (b) `client_config.py` is modified (profile, roles, or operational settings), or (c) a customizer script (`*_customizer.py`) is added or changed. Test Mode executes the full pipeline with **zero dispatches** and a log line per suppressed send (PRD AC-8.4).
- A candidate may switch Test → Live only after the PRD §9 readiness checklist (R-1…R-12) passes for that candidate and the Admin/Team Lead authorizes it; the switch is per-candidate (docs/05 §3.9).
- **Enforced by:** `main.py` mode selection (Test listed first, docs/07 §3.2) + Admin/Team Lead authorization. Mode is echoed on screen at every decision point — no hidden Live state (docs/07 A-6).
- **Violation action:** candidate/batch remains in Test Mode; Live dispatch is not offered until verification + authorization exist.

### GOV-2.3 — CC/BCC Transparency Rule

- **Rule:** Every outreach and follow-up email **must CC the registered client candidate** (`CLIENTS[candidate].email`) and **BCC the Admin/Team Lead**. The candidate sees everything sent in their name; the Admin holds an invisible audit copy of every dispatch (docs/06 §7.2).
- **Enforced by:** sender code in `gmail_sender.py` and `followup_sender.py` (docs/05 §3.5/§3.6) — system-applied, so the Operator cannot remove CC/BCC at the prompt (PRD NFR-S5).
- **Violation action:** a message cannot be composed/sent without the routing headers; dispatch returns `False` and is logged rather than sent unrouted.

---

## 3. Outreach Rate Limits & Anti-Spam Policies

### GOV-3.1 — Inter-Email Throttling (3-Second Rule)

- **Rule:** a mandatory **3-second sleep delay** between consecutive SMTP sends, enforced in `gmail_sender.py` (and on the shared SMTP path used by `followup_sender.py`). No send may follow the previous send by less than 3 seconds, including across the 587→465 fallback (TRD §5.2).
- **Violation action:** sending pauses until the delay elapses (visible countdown, docs/07 §3.3); the limit is a floor, never configurable downward.

### GOV-3.2 — Global Daily Send Limit

- **Rule:** operator-configured **daily caps are hard stops**, enforced during Option 8 Automated Batch Mode (global limit chosen at batch start, docs/07 §3.2) *and* per candidate from `client_config.py`. Hitting a cap pauses that candidate/batch until the next day — records stay `pending`, nothing is queued for burst catch-up (PRD NFR-S2).
- **Enforced by:** `main.py` (batch global limit) + `gmail_sender.py` (per-candidate limit).
- **Violation action:** dispatch stops at the cap with a logged limit-hit; remaining records carry over `pending` to a later run.

### GOV-3.3 — Follow-Up Cadence Rules (Anti-Harassment Cap)

- **Rule:** automated follow-ups (`followup_sender.py`) may be sent **strictly** to records satisfying **all** of: `email_sent_status == "sent"`, `followup_count == 0`, `replied == 0`, and the send is `>= X` days old (**default X = 7** days, per-candidate config). One follow-up per thread per cycle, maximum — after a follow-up, `followup_count` becomes `1` and the thread is never auto-followed again; a detected reply (`replied = 1` via `imap_reply_detector.py`, always synced first) permanently excludes the thread (docs/04 §5.3–§5.4).
- **Violation action:** ineligible threads are not selected; a pitch/SMTP failure leaves `followup_count` unchanged and logs the skip — the cap is enforced by state, not by operator memory.

### GOV-3.4 — De-Duplication Policy

- **Rule:** duplicate outreach to the same `recruiter_email` for the same `candidate` is **strictly prevented**: before every dispatch, `gmail_sender.py` checks `email_sent_history.csv` for an existing `(candidate, recruiter_email)` row with `email_sent_status == "sent"` (docs/04 §5.2) and skips + logs on a hit. A `failed` row does not block a genuine retry.
- **Violation action:** send is skipped, skip is logged, no duplicate thread row is created — zero duplicate outreach per candidate is a release-defining invariant (PRD KPI, docs/04 §5.2).

---

## 4. Scraping Scope, Geographic & Relevance Governance (`linkedin_scraper.py`)

### GOV-4.1 — US C2C Only Rule

- **Rule:** scraping is confined to **US C2C roles**: search geography `geoUrn=103644278`, **last-24-hours** date filter, sort-by-date, and the C2C query form `<Role> + C2C -hotlist -fulltime -"available consultants" -Bench` (TRD §3.2). `is_usa_job()` additionally rejects any post matching `NON_USA_INDICATORS` — e.g. `Pune`, `Noida`, `India`, `Canada` — and requires a US city/state signal or explicit US term (TRD §3.5).
- **Violation action:** non-US / out-of-window posts are classified out at scrape time and never reach the pending queue.

### GOV-4.2 — Bench-Marketing & Spam Exclusion

- **Rule:** posts containing bench-marketing solicitation phrasing are rejected: `"on my bench"`, `"candidate available"`, `"marketing my consultant"`, hotlist pitches, and **full-time-only** (and W2-only, PRD FR-3.2) listings. Matching is against these phrases and the query exclusion operators, case-insensitively, in `matches_strict_filter()` (docs/05 §3.2).
- **Violation action:** post is filtered at classification with its reason persisted in `recruiters.csv`; it is never presented at the `"SEND"` gate.

### GOV-4.3 — Domain Alignment Rule

- **Rule:** a lead whose engineering/recruiting domain does not match the candidate's target roles (`CANDIDATE_ROLES`, docs/05 §2.2) is flagged **`mismatched_role`** rather than queued — e.g. QA, Salesforce, or DevOps posts when targeting developer profiles. Domain judgment is candidate-specific: the same post may pass for one candidate and mismatch for another (PRD FR-3.4).
- **Violation action:** row persists as `mismatched_role` (non-actionable, auditable); only strict matches enter `pending` (docs/04 §5.1).

### GOV-4.4 — LinkedIn Session Etiquette

- **Rule:** scrolling is limited to **6 passes** (+ "See more" expansion, TRD §3.2); scraping reuses `session.json` **headlessly**; any login, CAPTCHA, or 2FA challenge is resolved **manually by the human** through Option 2 (`linkedin_login.py`, headful) — the automation never solves challenges or retries credentials aggressively (docs/06 §3.1, TRD F-1).
- **Violation action:** expired/invalid session aborts scraping before any write and prompts Option 2 re-authentication; no partial records are persisted (PRD FR-1.3).

---

## 5. AI Resume Tailoring & Truthfulness Governance (`resume_customizer.py`)

### GOV-5.1 — Context Preservation & Truthfulness Rule

- **Rule:** LLMs (Gemini `gemini-2.0-flash` → Groq `llama-3.3-70b-versatile` → OpenRouter `meta-llama/llama-3.3-70b-instruct:free`) may rephrase the Professional Summary and Skills and weave JD keywords **2–3 times per project**, but **must preserve the candidate's actual historical context** — real job titles, employers, dates, scope, and factual claims. **Fabrication is prohibited:** no invented roles, employers, degrees, dates, or skills the candidate does not hold (docs/05 §4.2 keyword/context contract).
- Machine validation (docs/05 §4.3, V-1…V-6: strict JSON, exact keys, paragraph count/order, skills shape) gates structure; the **Operator's inspection of the tailored PDF at the `"SEND"` gate is the final truthfulness check** — a tailored resume the Operator has not seen is never dispatched.
- **Violation action:** schema/context-invalid output is rejected wholesale and the next provider is tried; after all providers fail, the record returns `None`/stays `pending` and is logged — a fabricated-looking rewrite is discarded, not patched over.
- Applies equally to generic tailoring and to `*_customizer.py` hooks (docs/05 §5.2 editing rule).

### GOV-5.2 — Original Asset Protection

- **Rule:** base resumes inside `clients/` are **strictly read-only**. Every tailored DOCX/PDF output is written **exclusively to `scratch/`** with timestamped, sanitized filenames (docs/06 §6.2). No code path overwrites, moves, or deletes a `clients/` original.
- **Violation action:** a write targeting `clients/` (or resolving outside the allowed output area) is rejected before execution; the record fails safe as `pending`.

### GOV-5.3 — Formatting & Style Integrity

- **Rule:** rewrites are **run-level XML edits**: replace text inside existing runs only, preserving fonts, sizes, bold/italic, underline, colors, paragraph styles, alignment, continuous section boundaries, and layout; spacing cleanup after substitution (TRD §4.4). Rebuilding a resume as plain text is prohibited.
- **Violation action:** output that fails the docs/05 §4.3 validation (or visibly breaks formatting at Operator inspection) is not dispatched; the record retries or is abandoned per §6.2 of docs/05 — never sent in degraded form.

---

## 6. System Resource & Concurrency Governance

### GOV-6.1 — MS Word COM Mutex Rule

- **Rule:** **all** `docx2pdf` / MS Word COM calls execute **under `lock_util.py`'s file-based mutex** (docs/05 §3.4). Exactly one conversion owns COM at a time; the lock is released in a `finally` path so a failed conversion cannot wedge the next record.
- **Violation action:** an unlocked COM call is a contract breach — conversions are only ever invoked inside the mutex context manager; acquisition failure after recovery fails that one record (logged, `pending` retained), never the batch.

### GOV-6.2 — Hung Process Recovery Rule

- **Rule:** `taskkill /f /im winword.exe` is authorized **strictly** inside `lock_util.py` recovery: (a) pre-conversion cleanup when a stale `WINWORD.EXE` from a crashed run is detected under/before the lock, (b) recovery after a hung/timed-out locked conversion, and (c) post-conversion cleanup of a lock-owned hung process. It is never a general “kill Word” convenience and never runs outside the mutex lifecycle (TRD F-5).
- **Violation action:** any kill outside those three windows is prohibited; recovery failure → record fails safe (`pending`), batch continues, incident logged with stage context.

### GOV-6.3 — Single-Operator CSV Governance

- **Rule:** **simultaneous multi-instance writes are prohibited.** Exactly one `main.py` process may run against `recruiters.csv` / `email_sent_history.csv` at a time (single-operator local execution, PRD A-1/C-4). The CSVs have no locking — governance, not machinery, enforces this (docs/04 §7.4): the Operator closes external editors (Excel lock hazard), and all rewrites use the atomic temp-file + `os.replace` pattern.
- **Violation action:** a second instance or an open editor lock is an operator error to resolve before running; the system does not attempt concurrent-write merging.

---

## 7. Data Retention, Schema & Change Control Rules

### GOV-7.1 — CSV Schema Auto-Migration Rule

- **Rule:** schema evolution happens **only** through runtime auto-migration (docs/04 §6): at `main.py` startup, missing columns are **appended** in canonical order with safe defaults, existing rows are never dropped, reordered, or altered, and a missing file is created with the canonical header only. New columns enter the system in this order — schema document revision → canonical header constants → code — never as an ad-hoc per-module fix (docs/04 §6 rule 6).
- **Violation action:** an unmigratable/drifted file stops startup processing for that file with a named fix (restore from the pre-batch backup, docs/04 §7.3); data is never silently discarded to “make it fit”.

### GOV-7.2 — Client Onboarding Governance

- **Rule:** batch inclusion requires a **verified `CLIENTS` entry and `CANDIDATE_ROLES` entry** in `client_config.py` (docs/05 §2) **plus validated resume availability** — at least one existing path in `resume_candidates` under `clients/` (DOCX preferred over PDF). Startup validation (docs/07 §2.3) names any missing item; onboarding also triggers GOV-2.2 Test Mode verification and the PRD §9 (R-1…R-12) Live authorization before first dispatch.
- **Violation action:** an unverified/unresourced candidate is **excluded from the batch** with a named warning; other verified candidates proceed. No candidate is ever scraped or sent for “on assumptions”.

### GOV-7.3 (Retention) — Local Retention Rule

- **Rule:** `recruiters.csv` and the append-only `email_sent_history.csv` ledger are retained locally as the system of record — the ledger is **never silently edited or deleted** by the application (PRD NFR-D4); there is no automatic archival/purge in v1.0. `scratch/` tailored artifacts are retained for follow-up re-attachment (docs/05 §3.6); timestamped pre-batch CSV backups (docs/04 §7.3) are operator-managed local copies with the same sensitivity as the originals (docs/06 §7.1). `analytics_report.html` is derived output and may be deleted/regenerated freely (docs/04 §1.3).
- **Violation action:** any retention change (purge, export, sharing) is an explicit Operator/Admin act outside automation — outside the §2 gitignore/sensitivity rules it is prohibited.

### 7.3 Governance Compliance Summary

| Rule ID | Category | Enforced By (Module) | Hard Limit / Condition | Violation Action |
|---|---|---|---|---|
| GOV-2.1 | Human-in-the-loop | `main.py` (`"SEND"` gate) | Exact uppercase `SEND` after inspection; no bypass path | No dispatch; flow cancels to menu, nothing sent |
| GOV-2.2 | Execution modes | `main.py` + Admin/Team Lead | Test Mode mandatory on onboarding / `client_config.py` change / `*_customizer.py` change; Live only after PRD §9 R-1…R-12 + authorization | Candidate stays in Test Mode; Live not offered |
| GOV-2.3 | Transparency | `gmail_sender.py`, `followup_sender.py` | CC candidate + BCC Admin/Team Lead on every cold email and follow-up | Message not sent unrouted; dispatch fails + logs |
| GOV-3.1 | Rate limits | `gmail_sender.py` (shared SMTP path) | ≥ 3-second sleep between consecutive SMTP sends | Send waits out the cooldown; floor not configurable down |
| GOV-3.2 | Rate limits | `main.py` (Option 8 global) + `gmail_sender.py` (per-candidate) | Operator-configured daily caps are hard stops | Dispatch pauses at cap; records stay `pending` |
| GOV-3.3 | Follow-up cadence | `followup_sender.py` (+ `imap_reply_detector.py` sync-first) | Only `sent` + `followup_count == 0` + `replied == 0` + age ≥ X days (default 7); max one follow-up/thread/cycle | Thread not selected; failure leaves count unchanged, logged |
| GOV-3.4 | De-duplication | `gmail_sender.py` vs `email_sent_history.csv` | No second `sent` outreach to same `recruiter_email` for same `candidate` | Send skipped + logged; no duplicate thread row |
| GOV-4.1 | Scraping scope | `linkedin_scraper.py` (`is_usa_job`) | `geoUrn=103644278`, last 24h, C2C query; `NON_USA_INDICATORS` (Pune/Noida/India/Canada…) rejected | Post classified out at scrape; never queued |
| GOV-4.2 | Bench/spam exclusion | `linkedin_scraper.py` (`matches_strict_filter`) | Reject `"on my bench"`, `"candidate available"`, `"marketing my consultant"`, hotlists, full-time/W2-only | Filtered with reason persisted; never at SEND gate |
| GOV-4.3 | Domain alignment | `linkedin_scraper.py` (`matches_strict_filter`) | Non-target domains (QA/Salesforce/DevOps vs developer) → `mismatched_role` | Row persists non-actionable; never previewed for send |
| GOV-4.4 | Session etiquette | `linkedin_scraper.py`, `linkedin_login.py` | ≤ 6 scroll passes; headless `session.json` reuse; manual CAPTCHA/2FA via Option 2 only | Expired session aborts pre-write; prompt Option 2 |
| GOV-5.1 | AI truthfulness | `resume_customizer.py` (+ hooks), Operator at gate | Keywords 2–3×/project within real history; no invented roles/employers/dates/degrees/skills | Invalid/fabricated output rejected → next provider → `pending` |
| GOV-5.2 | Asset protection | `resume_customizer.py`, `gmail_sender.py` dispatch | `clients/` read-only; outputs exclusively to `scratch/` | Out-of-area write rejected; record fails safe |
| GOV-5.3 | Style integrity | `resume_customizer.py`, `*_customizer.py` | Run-level XML only; fonts/sizes/bold/italic/colors/layout preserved | Degraded output not dispatched; retry/abandon logged |
| GOV-6.1 | COM concurrency | `lock_util.py` | Every `docx2pdf`/COM call under file mutex, release in `finally` | Unlocked call prohibited; failed record logged, batch continues |
| GOV-6.2 | Hung-process recovery | `lock_util.py` only | `taskkill /f /im winword.exe` only pre/post locked-conversion recovery windows | Outside-window kill prohibited; failure → `pending` + log |
| GOV-6.3 | CSV concurrency | Operator discipline + `main.py` single instance | One process, no simultaneous writers; atomic temp+replace rewrites | Second instance/editor lock resolved before running |
| GOV-7.1 | Schema change | `main.py` startup migration | Append-only columns, safe defaults, rows preserved; doc → constants → code order | Unmigratable file stops that file; restore backup |
| GOV-7.2 | Client onboarding | `main.py` validation + Admin review | Verified `CLIENTS` + `CANDIDATE_ROLES` + resolvable `resume_candidates` before batch | Candidate excluded from batch with named warning |
| GOV-7.3 | Retention | Operator/Admin (application never auto-purges) | Ledger append-only; local timestamped backups; scratch kept for re-attachment | Retention changes are explicit acts under §2/docs06 rules |

---

*End of Governance Rules v1.0 — `docs/08_Governance_Rules.md` (baselines: `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`, `docs/04_Database_Schema.md`, `docs/05_Backend_Schema.md`, `docs/06_Auth_Security_Schema.md`)*
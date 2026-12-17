# Phased Implementation Plan

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Build Strategy

| Field | Detail |
|---|---|
| Document | `docs/10_Implementation_Plan.md` — Phased Implementation Plan |
| Version | 1.0 (aligned to docs/01–09 v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md) · [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) · [`docs/03_TRD.md`](03_TRD.md) · [`docs/04_Database_Schema.md`](04_Database_Schema.md) · [`docs/05_Backend_Schema.md`](05_Backend_Schema.md) · [`docs/06_Auth_Security_Schema.md`](06_Auth_Security_Schema.md) · [`docs/07_UI_UX_Design.md`](07_UI_UX_Design.md) · [`docs/08_Governance_Rules.md`](08_Governance_Rules.md) · [`docs/09_Audits_and_QA.md`](09_Audits_and_QA.md) |
| Target | Windows 10/11 + Python 3.10+ + licensed MS Word; single-day build sprint (§4) |

### 1.1 Build Strategy: Dependency-First Vertical Slices

Build in **dependency order, vertical-slice by vertical-slice**: each phase ends with a runnable, verifiable increment in **Test Mode** — a real file written, a real PDF produced, a real draft rendered — before the next phase starts. Polish (Rich banners, dashboard styling, batch conveniences) is deliberately deferred until the core loop *scrape → tailor → draft → (gated) send* runs reliably with zero production dispatches.

Rules of the build:

1. **No phase starts until the previous phase's exit criteria pass** (§2). The critical path is strictly linear: Phase 1 → 2 → 3 → 4 → 5.
2. **Contracts before code:** every phase implements to the locked specs (TRD values, docs/04 headers, docs/05 signatures, docs/08 GOV rules) — no improvising constants mid-build.
3. **Test Mode everywhere first:** every phase's verification runs in Test Mode; Live dispatch exists only after Phase 5 + the docs/09 §5 gate (GOV-2.2).
4. **Failures are built in, not bolted on:** logging fields (§2 of docs/09), D-1…D-7 audits, and each fallback (LLM chain, SMTP 465, COM recovery, clipboard skip) land *with* their phase, proven by its exit drill.

### 1.2 Milestone Gates at a Glance

| Gate | After Phase | Proof (one line) |
|---|---|---|
| **G1 Foundation** | 1 | Startup validation passes: `.env` names present, both CSVs at canonical headers, lock helper converts a sample DOCX→PDF |
| **G2 Leads** | 2 | Headless scrape inserts real `pending` + `mismatched_role` rows into `recruiters.csv` from a valid `session.json` |
| **G3 Tailored PDF** | 3 | One JD → validated LLM JSON → style-preserved PDF in `scratch/`, visually inspected, `clients/` original untouched |
| **G4 Dispatch (Test)** | 4 | Test Mode renders gated drafts with de-dup/ledger/threading proven; internal-test-address smoke received with correct headers |
| **G5 End-to-End** | 5 | Option 8 Test Mode completes all candidates unattended-except-gate; `analytics_report.html` reconciles with CSVs offline |
| **G-Live** | Rollout (§4.2) | docs/09 §5 all-checked per candidate + Admin authorization → first small-cap Live send |

---

## 2. Phase-by-Phase Roadmap (Phases 1–5)

### Phase 1 — Foundation, Config & Safe State Layer

| Aspect | Detail |
|---|---|
| **Objective** | A runnable skeleton with config, secrets, canonical state files, and the COM lock primitive — everything later phases attach to |
| **Target Files** | `requirements.txt`, `.env` (Operator-filled), `.gitignore`, `client_config.py`, `lock_util.py`, `clients/` + `scratch/` directories, `recruiters.csv` + `email_sent_history.csv` (created by migration helper) |
| **Deliverables** | (1) `requirements.txt` at TRD §2.1 floors (`playwright>=1.40.0`, `pandas>=2.0.0`, `python-dotenv>=1.0.0`, `beautifulsoup4>=4.12.0`, `rich>=13.0.0`, `pypdf>=3.17.0`, `python-docx>=1.0.0`, `pdf2docx>=0.5.6`, `docx2pdf>=0.1.8`, `requests>=2.31.0`) + `playwright install` completed; (2) `.env` with all TRD §2.2 variables (Gmail **App Password**, 2-Step required — docs/06 §2.1) and `.gitignore` six-entry minimum (docs/06 §2.2); (3) `client_config.py` per docs/05 §2 (`CLIENTS` 10-field records, `CANDIDATE_ROLES`, `JD_KEYWORDS` 60+, `NON_USA_INDICATORS`, bench phrases) with the first candidate(s) registered; (4) CSV auto-migration helpers (docs/04 §6): missing file → canonical header (7-col recruiters / 12-col history), missing columns appended with safe defaults, rows preserved, atomic temp+`os.replace` rewrites at `encoding="utf-8"`, `newline=""`; (5) `lock_util.py` file-mutex context manager + `taskkill /f /im winword.exe` hung-process recovery (docs/05 §3.4); (6) `clients/` + `scratch/` created, first base resume(s) placed and resolvable via `resume_candidates` |
| **Dependencies** | None (build entry point). Requires host prerequisites: Windows 10/11, Python 3.10+, licensed MS Word invocable (TRD §2.1) |
| **Exit Criteria (G1)** | Startup validation view (docs/07 §2.3) shows `.env` OK (names only), both CSVs at canonical headers, resume found; lock helper converts a sample DOCX→PDF under the mutex and recovers from a deliberately hung `WINWORD.EXE`; D-1/D-2/D-5 audits pass on fresh files |

### Phase 2 — LinkedIn Session & Scraper Engine

| Aspect | Detail |
|---|---|
| **Objective** | From authenticated session to classified, persisted leads — the pipeline's input edge |
| **Target Files** | `linkedin_login.py`, `linkedin_scraper.py`, `session.json` (runtime-generated) |
| **Deliverables** | (1) Headful login: prefill from `.env` + manual-entry fallback, Operator-completed CAPTCHA/2FA, global-navigation detection gates `storage_state` → `session.json` (docs/06 §3); (2) Query builder: `"<Role> + C2C -hotlist -fulltime -\"available consultants\" -Bench"`, last-24h, sort-by-date, `geoUrn=103644278` (TRD §3.2); (3) Harvest: **6 scroll passes** + "See more" expansion; (4) Three-dots clipboard interceptor: `button[aria-label*='control menu for post']` → "Copy link" → `navigator.clipboard.writeText('')` + `readText()` → strip query params; (5) Extraction: `mailto:` first, then regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` over text nodes, recruiter name from `/in/` slug; (6) Filters `is_usa_job()` (`NON_USA_INDICATORS` reject, US city/state pass) + `matches_strict_filter()` (C2C-only, bench phrases, domain match) → inserts into `recruiters.csv` as `pending` or `mismatched_role` with docs/09 §2 scrape log fields; expired session aborts pre-write |
| **Dependencies** | Phase 1 (config, CSV writer, `.env` LinkedIn keys); Playwright Chromium installed; Operator completes Option 2 login once manually |
| **Exit Criteria (G2)** | Headless reuse of `session.json` runs a real scrape: `recruiters.csv` gains rows (≥95% with canonical post URLs, spot-check 10/10 in-window US), known-bad examples classify `mismatched_role`, clipboard-empty cards logged-and-skipped without crashing the pass, docs/09 §5.2 boxes pass |

### Phase 3 — AI Resume Customization & PDF Compilation

| Aspect | Detail |
|---|---|
| **Objective** | JD + base resume → validated, style-preserved tailored PDF — entirely offline from dispatch |
| **Target Files** | `resume_customizer.py`, `*_customizer.py` dispatch (generic path first; `safi_customizer.py`/`tanuja_customizer.py` pattern proven with the first hook), outputs in `scratch/` |
| **Deliverables** | (1) Source resolution from `resume_candidates` (DOCX preferred; PDF-only → `pdf2docx` conversion); section extraction — Professional Summary, Project/Experience paragraphs, Technical Skills tables/bullets; (2) LLM chain Gemini (`gemini-2.0-flash`) → Groq (`llama-3.3-70b-versatile`) → OpenRouter (`meta-llama/llama-3.3-70b-instruct:free`) via `requests`, exact JSON contract `rewritten_summary`/`rewritten_paragraphs`/`rewritten_skills` (docs/05 §4.2) with V-1…V-6 validation and wholesale-reject fallback; (3) Run-level XML rewrite preserving font/size/bold/italic/underline/colors/styles/alignment/continuous section boundaries + spacing cleanup, keywords woven 2–3×/project with historical context intact (GOV-5.1); (4) Locked `docx2pdf` compilation into `scratch/` as `CandidateName_Resume_<timestamp>.pdf` (non-ASCII sanitized) under the Phase-1 mutex; (5) Pluggable hook dispatch contract `apply_customization(docx_path, candidate, job_description) -> str` (docs/05 §5) — generic path proven hook-free first, then one real candidate hook |
| **Dependencies** | Phase 1 (`lock_util.py`, config, `.env` LLM keys); Phase 2 not strictly required to *build* (a hand-seeded JD + resume suffices for exit proof) but required for end-to-end runs — schedule after Phase 2 |
| **Exit Criteria (G3)** | One real JD produces a schema-valid rewrite (forced primary-provider failure still completes via fallback, logged) → PDF in `scratch/` passes visual audit (fonts/bold/italic/tables/spacing preserved, GOV-5.3) and truthfulness read (GOV-5.1); `clients/` original byte-untouched; hung-WORD recovery drill passes |

### Phase 4 — Outreach Dispatch, Threaded Follow-Ups & IMAP Reply Sync

| Aspect | Detail |
|---|---|
| **Objective** | Gated, de-duplicated, threaded email — proven in Test Mode and to the internal test address only |
| **Target Files** | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` |
| **Deliverables** | (1) `gmail_sender.py`: dispatch entry `customize_resume()` (§5 of docs/05: resolve → generic tailoring → optional hook → locked compile); JD hook builder (top-3 of `JD_KEYWORDS` 60+); de-dup vs `email_sent_history.csv` (`(candidate, recruiter_email)` + `sent` blocks, docs/04 §5.2); SMTP `smtp.gmail.com:587` STARTTLS → `smtp.gmail.com:465` SSL fallback; sanitized timestamped PDF attachment (`CandidateName_Resume_<ts>.pdf`); **CC candidate + BCC Admin/Team Lead**; **3-second** inter-send delay; per-candidate + daily limits; ledger bookkeeping (`subject`, `message_id`, status, timestamp); (2) `followup_sender.py`: eligibility (`sent` + `followup_count == 0` + `replied == 0` + age ≥ X days, default 7), OpenRouter 1–2 sentence pitch, `"Re: "` subject + `In-Reply-To`/`References` from stored `message_id`, resume re-attachment, `followup_count`/`last_followup_at` update; (3) `imap_reply_detector.py`: `check_replies()` — oldest-unreplied anchor (default now−30d), `imap.gmail.com:993` SSL, `INBOX` EXAMINE read-only + PEEK, `SINCE DD-Mon-YYYY`, batch-100 headers via `email.message_from_bytes`, correlation → `replied = 1` |
| **Dependencies** | Phase 3 (tailored PDFs + dispatch contract); Phase 1 (config routing/limits, ledger helpers); Gmail App Password working (2-Step enabled) |
| **Exit Criteria (G4)** | Test Mode: full draft render, 0 production sends, de-dup skip proven on a seeded pair; internal-test-address smoke received with hooks/CC/BCC/clean attachment name and ledger `message_id`; forced 587 failure delivers via 465; follow-up threads in Gmail with headers intact (≤1/thread); test reply flips `replied = 1` and suppresses follow-up — docs/09 §5.3–§5.5 boxes pass |

### Phase 5 — CLI Orchestration, Automated Batch Mode & Analytics

| Aspect | Detail |
|---|---|
| **Objective** | The operator-facing system: safe interactive flow, unattended-except-gate batch, and the reconciled dashboard — then the Live gate |
| **Target Files** | `main.py`, `analytics.py`, `analytics_report.html` (generated) |
| **Deliverables** | (1) `main.py`: Rich startup validation (docs/07 §2.3), main menu (Option 2 login through Option 8 batch; remaining numbers assigned consistently in code), pending-record Rich table (§3.4 columns), **explicit `"SEND"` gate** in interactive + batch paths (GOV-2.1), live progress states (6-pass scrape, tailor/COM stages, 3s cooldown countdown, IMAP batch fetch), Option 8 **Automated Batch Mode** (Test/Live selector, global daily limit, session initialized once, iterate all `CLIENTS`, validate → scrape → filter already-contacted → customize → gate → send → log → IMAP sync → follow-ups → analytics; per-candidate/candidate failure isolation; Ctrl+C safe abort with summary); (2) `analytics.py`: docs/04 §5.5 aggregations → **self-contained dark-themed `analytics_report.html`** (inline CSS, zero external refs, docs/07 §5), regenerated every completed run; (3) Docs/09 logging + D-1…D-7 audits wired into startup/post-run paths |
| **Dependencies** | Phases 1–4 complete (all downstream modules callable per docs/05 contracts) |
| **Exit Criteria (G5 → G-Live)** | Option 8 in Test Mode completes ≥1 candidate end-to-end with 0 dispatches and full suppression logging; dashboard opens offline and hand-reconciles with CSVs; **then** docs/09 §5 all-checked per candidate + PRD §9 R-1…R-12 + Admin authorization opens the §4.2 rollout — no Live send before G-Live |

---

## 3. Dependency Graph & Critical Path

```mermaid
flowchart LR
    P1["Phase 1<br/>Foundation: config, .env, CSV helpers, lock_util"]
    P2["Phase 2<br/>LinkedIn login + scraper<br/>session.json -> recruiters.csv"]
    P3["Phase 3<br/>AI tailoring + locked PDF<br/>scratch/ PDFs"]
    P4["Phase 4<br/>Dispatch, follow-ups, IMAP sync"]
    P5["Phase 5<br/>main.py CLI + Option 8<br/>analytics.py dashboard"]
    P1 --> P2
    P1 --> P3
    P2 --> P4
    P3 --> P4
    P4 --> P5
    P1 --> P5
    EXT1["Playwright Chromium"]
    EXT2["MS Word COM via docx2pdf"]
    EXT3["Gemini / Groq / OpenRouter"]
    EXT4["Gmail SMTP 587/465 + IMAP 993"]
    EXT1 --> P2
    EXT2 --> P3
    EXT3 --> P3
    EXT3 --> P4
    EXT4 --> P4
```

**Critical path: P1 → P2 → P3 → P4 → P5** (no phase can be certified before its predecessor's gate). The two schedule risks sit on this path: **P2** (LinkedIn DOM/clipboard brittleness is discovered only against the live site) and **P3** (COM + LLM behavior only provable on the real host). P3's generic path does not hard-depend on P2's output (a seeded JD proves G3), which is the single permitted overlap if the day compresses — but G4/G5 still require both.

---

## 4. Time Allocation & Rollout Schedule

### 4.1 Single-Day Build Sprint (~12 hours)

| Phase | Estimated Hours | % Allocation | Verification Checkpoint (exit drill) |
|---|---|---|---|
| Phase 1 — Foundation | 1.5 h | 12.5% | **G1:** startup validation clean; sample DOCX→PDF under mutex; hung-WORD recovery drill; D-1/D-2/D-5 pass |
| Phase 2 — LinkedIn session & scraper | 3.5 h | 29.2% | **G2:** real headless scrape → `pending`/`mismatched_role` rows; filter proof on known-bad posts; clipboard-failure drill |
| Phase 3 — AI tailoring & PDF | 3.0 h | 25.0% | **G3:** forced-provider-fallback rewrite + visual PDF audit; original untouched; hook dispatch proven hook-free first |
| Phase 4 — Dispatch/follow-up/IMAP | 2.5 h | 20.8% | **G4:** Test Mode 0-send run; internal-address smoke (hooks/CC/BCC/attachment/`message_id`); forced 587→465; threading + `replied=1` proofs |
| Phase 5 — CLI, batch & analytics | 1.5 h | 12.5% | **G5:** Option 8 Test Mode all-candidates run; SEND-gate + abort drills; dashboard offline reconciliation hand-check |
| **Total** | **12.0 h** | **100%** | Any phase overrunning its box eats the *next* phase's polish, never its exit drill |

### 4.2 Test Mode → Live Mode Rollout Progression

| Step | Scope | Entry Condition | Exit / Next Step |
|---|---|---|---|
| **R-0 Test client + internal inbox** | One test candidate; all verification to the Operator-controlled internal test address only | Phases 1–5 gates G1–G5 pass | docs/09 §5 all-checked for the test candidate |
| **R-1 Single live candidate, small cap** | First real candidate, Live Mode, small daily cap (operator-set) | R-0 complete + PRD §9 R-1…R-12 + Admin authorization for that candidate (GOV-2.2) | First clean Live runs: ledger/dashboard reconcile; raise cap only after §6 post-run audits stay clean |
| **R-2 Multi-candidate Option 8 batch** | All verified candidates via Option 8 (global daily limit, per-candidate caps still apply) | Each candidate individually through R-1 | Steady state: post-run routine (docs/09 §6); any config/customizer change returns that candidate to R-0 Test verification |

No step is skipped by schedule pressure: the sprint ends at G5 + R-0 if the day runs out — Live (R-1) is a separate, authorized act, never an end-of-day shortcut.

---

## 5. Technical Risk Mitigation & Contingency Plan

| High-Risk Area | Early Detection Step | Rollback / Workaround |
|---|---|---|
| **MS Word COM lockups / hung `WINWORD.EXE`** | Phase 1 forced-hang drill: deliberately orphan a `WINWORD.EXE` + stale lock, prove `lock_util.py` recovery; again at G3 with a real tailored DOCX | Recovery is built-in (mutex + `taskkill` retry, TRD F-5). If conversion still fails: record stays `pending`, batch continues; day-level fallback order — fix license/host, else defer Phase 4 dispatch proof (drafts still render in Test Mode) and never attach a partial PDF |
| **LinkedIn DOM / clipboard changes** | Phase 2 first live scrape: watch per-card clipboard failures and empty-result rate; spot-check 10 rows (URLs, 24h window, US geo) | Selectors are centralized in `linkedin_scraper.py` for one-point repair; per-post failures degrade to logged skips (batch continues). If the three-dots flow is broken site-wide: stop at G2, repair selector/clipboard path against live DOM, re-run the exit drill — do not proceed to Phase 4 on an unproven scraper |
| **CAPTCHA / session expiry** | Option 2 probe at Phase 2 start and at G5 batch init (session validated once, up front) | Halt pre-write + prompt Option 2 manual login (TRD F-1) — this is procedure, not failure. Contingency is schedule: login/2FA time is Operator-bound and excluded from build estimates |
| **LLM malformed JSON / rate limits** | Phase 3 forced-failure drill per provider (docs/05 V-1…V-6 validation + chain logging); quota pre-check in Test Mode (PRD R-10/R-11) | Chain absorbs single-provider failure automatically. All-three down: records stay `pending`, retry later; day-level fallback — prove G3 with whichever provider is healthy and log the substitution, never relax V-validation to force a pass |
| **SMTP port blocks (587/465)** | Phase 4 forced-587-failure drill (delivers via 465); 3s-delay + daily-limit behavior visible in Test Mode render | Built-in 465 fallback (TRD F-6). Both ports down: nothing is marked `sent`, records retry next run; fix network/firewall as an Operator action — never weaken to plaintext (docs/06 §4.1) |
| **CSV schema drift** | Phase 1 header-drift drill (delete a column header from a *copy*, relaunch, confirm migration + D-checks); startup `[FIXED]` lines reviewed at every gate | Auto-migration restores headers with defaults, rows preserved (docs/04 §6). Unmigratable file: restore the timestamped pre-batch backup and re-run §4 audits — schema changes otherwise enter only via GOV-7.1 order (doc → constants → code) |

Overarching contingency: each phase's artifacts are additive files (CSV rows, `scratch/` PDFs, `session.json`) — rolling back a phase means stopping before its gate and reverting that phase's files, never editing state back by hand (GOV-7.3).

---

## 6. Client Onboarding Playbook (Post-MVP Extension)

For each **new** candidate after the MVP rollout (§4.2). Completing this playbook returns the system to Test Mode verification for that candidate (GOV-2.2) — onboarding never confers Live access by itself.

1. **Collect the profile record** — full name, email (CC target), phone, LinkedIn URL, location, relocation preference, work authorization, availability, experience summary (docs/05 §2.1 fields).
2. **Register in `CLIENTS`** — add the candidate record with exactly the docs/05 §2.1 fields; set operational settings alongside (daily send limit, follow-up interval X days default 7, Admin BCC address) per TRD §6.1.
3. **Register in `CANDIDATE_ROLES`** — `primary_role` (drives the scraper query + `recruiters.csv.role`), `search_roles` (all queried role strings), `exclusion_keywords` (candidate-specific rejects).
4. **Place the base resume** — copy the candidate's base DOCX (preferred) or PDF into `clients/`; list it first in `resume_candidates`. Confirm the startup validation view resolves it (missing resume = candidate excluded from batch until fixed, GOV-7.2).
5. **(Optional) Hook a dedicated customizer** — only when the resume uses custom tables/layouts the generic rewrite cannot address: create `<candidate>_customizer.py` in the project root (e.g. `safi_customizer.py`, `tanuja_customizer.py`), implementing `apply_customization(docx_path, candidate, job_description) -> str` inside the run-level preservation rules, and register the module mapping in `client_config.py` (docs/05 §5).
6. **Verify in Test Mode** — run the candidate through the full docs/09 §5 checklist (§5.1–§5.6 relevant boxes: scrape dry run, visual PDF audit vs the `clients/` original, Test Mode outreach render, threading/IMAP proofs on the internal test address, dashboard reconciliation). Record stays `pending` throughout — zero production sends.
7. **Authorize and ramp Live** — Admin/Team Lead confirms PRD §9 R-1…R-12 for this candidate and authorizes the Test → Live switch; first Live runs use a small daily cap (§4.2 R-1), then normal limits once post-run audits (docs/09 §6) stay clean.
8. **Any later change loops back** — editing the profile/roles/settings or the hook returns the candidate to step 6 before further Live dispatch (GOV-2.2).

---

*End of Phased Implementation Plan v1.0 — `docs/10_Implementation_Plan.md` (baselines: `docs/01_PRD.md` … `docs/09_Audits_and_QA.md`)*
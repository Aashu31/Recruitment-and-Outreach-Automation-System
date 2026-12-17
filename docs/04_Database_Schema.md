# Local Database Schema Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Storage Architecture

| Field | Detail |
|---|---|
| Document | `docs/04_Database_Schema.md` — Local Database Schema Specification |
| Version | 1.0 (aligned to PRD v1.0, Flow Structure v1.0, TRD v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md) · [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) · [`docs/03_TRD.md`](03_TRD.md) |
| Persistence Model | Flat-file CSV on the local Windows host — no database server |

### 1.1 The Flat-File CSV Persistence Model

All durable pipeline state lives in exactly two flat CSV files in the project root:

| File | Role | Granularity |
|---|---|---|
| `recruiters.csv` | Lead pipeline — what was scraped, how it was classified, whether it was sent | One row per scraped LinkedIn post/lead (7 columns, §3) |
| `email_sent_history.csv` | Outreach ledger — what was actually emailed, per candidate, plus thread/follow-up/reply state used for de-duplication, threading, and follow-up eligibility | One row per (candidate × recruiter) outreach thread (12 columns, §4) |

### 1.2 Why Flat CSV (and Its Limits)

- **Single-operator local execution:** one Operator runs `main.py` on one Windows host (PRD A-1). There is no concurrent writer, so a plain file with read-modify-write cycles is sufficient — no client/server database, locking service, or migration tooling is needed for v1.0.
- **Inspectability:** the Operator can open both CSVs in Excel/a text editor to audit leads, filter outcomes, and sends before approving dispatch — a deliberate safety property behind the `"SEND"` gate.
- **Zero administration:** no installed DB engine; `pandas`/stdlib `csv` read and write the files (TRD §2.1), and schema drift is handled by runtime header auto-migration (§6).
- **Limits (accepted for v1.0):** no transactions, no enforced indexes (§5 defines the logical "index" rules instead), no multi-process concurrency. Throughput is bounded by sequential CLI processing, which matches the 3-second SMTP delay and daily send limits.

### 1.3 Relationship to `session.json` and `analytics_report.html`

| File | Relationship to the CSV Schema |
|---|---|
| `session.json` | **Not data state.** It is the Playwright storage state (cookies/local storage) written by `linkedin_login.py` and reused headlessly by `linkedin_scraper.py` (TRD §3.1). It holds no lead/outreach rows and is never read or written by `analytics.py`; treat it as a local credential-equivalent, separate from the CSVs. |
| `analytics_report.html` | **Derived output, never a source of truth.** `analytics.py` aggregates `recruiters.csv` + `email_sent_history.csv` (§5) and renders the dark-themed report. It is regenerated every completed run and may be deleted/rebuilt at any time without losing state — the CSVs remain the only system of record (PRD NFR-D4). |

---

## 2. Schema Overview & Relationship Diagram

The two tables are linked logically — there are no enforced foreign keys in flat files:

- **Join key:** `recruiter_email` (present in both tables).
- **Logical scoping:** `candidate` (in `email_sent_history.csv`) and `role` (in both tables) scope every match: a history row belongs to a scraped lead only when recruiter email, candidate, and role agree. De-duplication, follow-up eligibility, and analytics are always evaluated within a candidate/role scope (§5).
- **Lifecycle:** `linkedin_scraper.py` inserts into `recruiters.csv` → `gmail_sender.py` creates/updates the matching `email_sent_history.csv` thread row on dispatch → `followup_sender.py` and `imap_reply_detector.py` update that history row (`followup_count`, `last_followup_at`, `replied`) → `analytics.py` reads both.

```mermaid
erDiagram
    RECRUITERS_CSV {
        string recruiter_name
        string recruiter_email
        string role
        string post_url
        string job_description
        string email_sent_status
        string timestamp
    }
    EMAIL_SENT_HISTORY_CSV {
        string recruiter_name
        string recruiter_email PK "scoped by candidate"
        string role
        string post_url
        string candidate
        string email_sent_status
        string timestamp
        string subject
        string message_id UK
        int followup_count
        string last_followup_at
        int replied
    }
    RECRUITERS_CSV ||--o{ EMAIL_SENT_HISTORY_CSV : "recruiter_email, scoped by candidate and role"
```

Reading the diagram: one scraped lead row (`recruiters.csv`) produces **zero or one** outreach-thread row per candidate in `email_sent_history.csv` — zero when the lead is filtered (`mismatched_role`), never approved (`pending` forever), or dispatch fails before a thread exists; one when outreach is attempted for a candidate. The same `recruiter_email` may legitimately appear once **per candidate** in history (the scoped primary key, §4), which is why `candidate` is part of every lookup (§5).

---

## 3. Table 1: Recruiters Database (`recruiters.csv`)

Canonical header (exact column order for a newly created file):

```csv
recruiter_name,recruiter_email,role,post_url,job_description,email_sent_status,timestamp
```

| Column Name | Data Type | Constraints / Nullable | Default | Format / Example | Description |
|---|---|---|---|---|---|
| `recruiter_name` | String | Nullable (empty when no `/in/` profile link was found on the post) | `""` (empty) at insert | `Sarah Mitchell` | Recruiter display name extracted from the `/in/` profile link on the post (TRD §3.4); used for salutation/copy |
| `recruiter_email` | String | Nullable at insert, but **required for dispatch** — rows with an empty email are persisted yet never eligible for sending (PRD FR-2.4) | `""` (empty) when extraction found none | `sarah.mitchell@tecksystems.com` | Recruiter email extracted via `mailto:` link first, else the regex `[a-zA-Z0-9._%+-]+@[a-zA-Z0-9.-]+\.[a-zA-Z]{2,}` over post text nodes (TRD §3.4); join key to `email_sent_history.csv` |
| `role` | String | Required (scraped under a candidate's target role) | Set from the active candidate's `CANDIDATE_ROLES` entry at scrape time | `Java Full Stack Developer` | Target role used for the search query and for resume resolution at tailoring time; part of the logical scoping key (§2) |
| `post_url` | String | Nullable (empty when the three-dots clipboard capture failed — TRD F-2); query parameters always stripped when present | `""` (empty) on capture failure | `https://www.linkedin.com/posts/sarah-mitchell_activity-7190000000000000000-abcd` | Cleaned canonical LinkedIn post URL from the three-dots clipboard interceptor (TRD §3.3) |
| `job_description` | String | Required for tailoring; may be empty only if the post body was unreadable (row is then not tailorable) | `""` (empty) | Raw post text, may contain commas/newlines (safely CSV-quoted, §7) | Raw LinkedIn post text exactly as scraped; source for strict filtering (`is_usa_job`, `matches_strict_filter`), LLM tailoring, and JD keyword hooking |
| `email_sent_status` | String (enum) | Required; one of `pending`, `sent`, `failed`, `mismatched_role` | `pending` at insert (see §5.1) | `pending` | Lead lifecycle state: `pending` = passed strict filtering, awaiting Operator review/`"SEND"`; `sent` = cold outreach accepted by SMTP; `failed` = dispatch attempted and failed (retryable next run); `mismatched_role` = filtered out at scrape classification (domain mismatch — TRD §3.5) |
| `timestamp` | String | Required; written by the system at insert | Current local time at insert | `2026-12-17 09:14:22` | ISO-style `YYYY-MM-DD HH:MM:SS` scrape/insert timestamp; lexical order equals chronological order, so `MIN/MAX` and age checks operate on the string directly |

### 3.1 Sample `recruiters.csv` (2 rows)

The second row shows the `mismatched_role` classification and a multiline `job_description` safely enclosed in CSV quotes (§7):

```csv
recruiter_name,recruiter_email,role,post_url,job_description,email_sent_status,timestamp
Sarah Mitchell,sarah.mitchell@tecksystems.com,Java Full Stack Developer,https://www.linkedin.com/posts/sarah-mitchell_activity-7190000000000000000-abcd,"Urgent C2C opening for a Java Full Stack Developer (Spring Boot + React), remote-USA, 12-month contract.
Skills: Java 17, Spring Boot, React, PostgreSQL. Send resumes to sarah.mitchell@tecksystems.com",pending,2026-12-17 09:14:22
David Chen,,QA Automation Engineer,,Need a QA Automation Engineer with Selenium and Cypress experience for a W2 contract in Pune. Bench consultants with profiles may apply.,mismatched_role,2026-12-17 09:15:03
```

---

## 4. Table 2: Outreach History Database (`email_sent_history.csv`)

Canonical header (exact column order for a newly created file):

```csv
recruiter_name,recruiter_email,role,post_url,candidate,email_sent_status,timestamp,subject,message_id,followup_count,last_followup_at,replied
```

| Column Name | Data Type | Constraints / Nullable | Default | Format / Example | Description |
|---|---|---|---|---|---|
| `recruiter_name` | String | Nullable (copied from the lead row; empty when unknown) | Copied from `recruiters.csv` at first dispatch | `Sarah Mitchell` | Recruiter display name carried over from the scraped lead |
| `recruiter_email` | String | **Primary key for de-duplication, scoped per candidate** — the pair `(candidate, recruiter_email)` is unique in this table: one thread row per candidate per recruiter | Set at first dispatch for the (candidate, recruiter) pair | `sarah.mitchell@tecksystems.com` | Recruiter address the email was sent to; primary de-duplication key in batch/outreach checks (§5.2) |
| `role` | String | Required | Copied from the lead's `role` at first dispatch | `Java Full Stack Developer` | Role the outreach was for; logical scoping with `candidate` (§2) and matches the `recruiters.csv` lead's role |
| `post_url` | String | Nullable (mirrors the lead row; empty when clipboard capture failed) | Copied from `recruiters.csv` at first dispatch | `https://www.linkedin.com/posts/sarah-mitchell_activity-7190000000000000000-abcd` | Cleaned LinkedIn post URL the outreach originated from |
| `candidate` | String | Required (registered client candidate name from `client_config.py` `CLIENTS`) | Set at first dispatch | `Safi` | Registered client candidate on whose behalf outreach was sent; part of the scoped primary key and of every eligibility/analytics filter |
| `email_sent_status` | String (enum) | Required; one of `sent`, `failed` | `sent` on SMTP acceptance; `failed` when a dispatch attempt was not accepted (retryable — `failed` rows do **not** block de-duplication, §5.2) | `sent` | Outcome of the cold dispatch for this thread. Only `sent` rows are follow-up-eligible or reply-tracked (§5.3–§5.4) |
| `timestamp` | String | Required; written once at first dispatch and **not** moved by follow-ups (follow-up time lives in `last_followup_at`) | Current local time at first dispatch | `2026-12-17 09:31:47` | ISO `YYYY-MM-DD HH:MM:SS` timestamp of the original cold send; the age basis for follow-up eligibility (`≥ X` days, §5.3) and the IMAP `SINCE` window anchor (§5.4) |
| `subject` | String | Nullable for `failed` rows that never composed; required on `sent` rows | Composed subject at dispatch | `Java Full Stack Developer - C2C | Safi - Spring Boot/React` | Sent email subject line, including the dynamic JD keyword hooks (TRD §5.1); follow-ups reuse it with the `"Re: "` prefix |
| `message_id` | String | Unique per sent email (unique constraint); empty on `failed` rows with no SMTP acceptance | SMTP-generated `Message-ID` at send | `<c41f2a6b9e0148d2a7b8c3d4e5f60718@mail.gmail.com>` | The sent message's `Message-ID`; stored so follow-ups can set `In-Reply-To`/`References` and IMAP correlation can match replies — same thread, never a new thread (TRD §5.3) |
| `followup_count` | Integer | Required, non-negative; `0` or `1` in normal operation (one follow-up per cycle, PRD FR-6.5) | `0` | `0` | Number of threaded follow-ups sent on this thread; incremented by `followup_sender.py` on each follow-up dispatch (§5.3) |
| `last_followup_at` | String | Nullable — empty string while `followup_count == 0` | `""` (empty) | `2026-12-24 10:02:11` | ISO `YYYY-MM-DD HH:MM:SS` timestamp of the most recent follow-up; empty when `followup_count` is `0` |
| `replied` | Integer (binary flag) | Required; only `0` or `1` | `0` | `1` | `0` = no reply detected, `1` = reply detected by IMAP sync. Set to `1` by `imap_reply_detector.py` (§5.4); once `1`, the thread is permanently ineligible for follow-up |

### 4.1 Sample `email_sent_history.csv` (2 rows)

Row 1: a cold send yesterday, no follow-up due yet, no reply. Row 2: a replied thread that already received its one follow-up before the reply arrived (note `replied = 1` now suppresses any further follow-up):

```csv
recruiter_name,recruiter_email,role,post_url,candidate,email_sent_status,timestamp,subject,message_id,followup_count,last_followup_at,replied
Sarah Mitchell,sarah.mitchell@tecksystems.com,Java Full Stack Developer,https://www.linkedin.com/posts/sarah-mitchell_activity-7190000000000000000-abcd,Safi,sent,2026-12-16 09:31:47,Java Full Stack Developer - C2C | Safi - Spring Boot/React,<c41f2a6b9e0148d2a7b8c3d4e5f60718@mail.gmail.com>,0,,0
Robert Hayes,robert.hayes@insightglobal.com,Data Engineer,https://www.linkedin.com/posts/robert-hayes_activity-7180000000000000000-efgh,Tanuja,sent,2026-12-08 11:05:19,Data Engineer - C2C | Tanuja - Spark/Databricks,<9a8d3c5b2f0147e0b6a5c4d3e2f10876@mail.gmail.com>,1,2026-12-15 10:02:11,1
```

---

## 5. Indexing, De-Duplication & Query Patterns

Flat files have no indexes; the rules below are the **logical index contracts** every module must implement as full-scan filters (via `pandas`) with exactly these predicates. All string comparisons on emails are case-insensitive on the trimmed value; all timestamps compare correctly as `YYYY-MM-DD HH:MM:SS` strings.

### 5.1 `linkedin_scraper.py` — Insert Pattern

| Aspect | Rule |
|---|---|
| Target table | `recruiters.csv` (append) |
| Status written | `pending` when the post passes `is_usa_job` **and** `matches_strict_filter`; `mismatched_role` when classified as a domain/role mismatch at scrape time (TRD §3.5) |
| Row content | `recruiter_name` (from `/in/` link, may be empty), `recruiter_email` (may be empty), `role` (active candidate role), `post_url` (cleaned, may be empty), `job_description` (raw post text), `email_sent_status` (above), `timestamp` (now) |
| Idempotency | Re-scraping the same post URL for the same role in a later run must not duplicate the lead row (PRD AC-2.3); already-contacted filtering happens again at dispatch (§5.2) |

### 5.2 `gmail_sender.py` — De-Duplication Rule (checked before every dispatch)

```text
already_contacted(candidate, recruiter_email) :=
    EXISTS row in email_sent_history.csv
    WHERE candidate == <active candidate>
      AND recruiter_email == <lead recruiter_email>   (trimmed, case-insensitive)
      AND email_sent_status == "sent"
```

- If `already_contacted` is true: **skip** the send, log the skip, append no new thread row — zero duplicate outreach per candidate (PRD FR-5.5). The scoped primary key is `(candidate, recruiter_email)`; the same recruiter may still receive outreach from a *different* candidate.
- `failed` history rows do **not** block a retry: a later run may dispatch again and update the row to `sent` with the new `timestamp`, `subject`, and `message_id`.
- On SMTP acceptance the module inserts/updates the thread row (`email_sent_status = sent`, `timestamp`, `subject`, `message_id`, `followup_count = 0`, `last_followup_at = ""`, `replied = 0`) and sets the matching `recruiters.csv` lead to `sent`.

### 5.3 `followup_sender.py` — Eligibility Selection

```text
eligible(row in email_sent_history.csv) :=
    row.email_sent_status == "sent"
AND row.followup_count == 0
AND row.replied == 0
AND row.timestamp <= (now - X days)      # X from client_config.py, default 7
```

Selected rows are processed with the `"Re: "` subject and `In-Reply-To`/`References` from `message_id` (TRD §5.3); each successful follow-up sets `followup_count = 1` and `last_followup_at = now` on that row. The original `timestamp` never moves, so eligibility ages from the cold send, not from the follow-up.

### 5.4 `imap_reply_detector.py` — Window Anchor & Reply Update

```text
window_start :=
    MIN(timestamp) over email_sent_history.csv
        WHERE email_sent_status == "sent" AND replied == 0
    # if that set is empty: window_start = now - 30 days   (default lookback)
```

- The IMAP `SINCE` date is derived from `window_start` (`SINCE DD-Mon-YYYY`, TRD §5.4), so the scan never needs to cover history older than the oldest still-unreplied thread.
- For each fetched reply correlated to a thread (by `In-Reply-To`/`References` → `message_id`, or sender+subject fallback):
  `UPDATE email_sent_history.csv SET replied = 1 WHERE candidate == <thread candidate> AND message_id == <matched id>`.
- Once `replied = 1`, §5.3 can never select the row again. IMAP failure leaves all rows untouched (PRD AC-7.3).

### 5.5 `analytics.py` — Aggregation Patterns

All counts are computed by filtering the two CSVs; candidate-scoped metrics filter `email_sent_history.csv.candidate` (and `recruiters.csv.role` where a role breakdown is shown):

| Metric | Definition (exact aggregation) |
|---|---|
| Leads scraped | `COUNT(recruiters.csv rows)` |
| Leads pending review | `COUNT(recruiters WHERE email_sent_status = 'pending')` |
| Leads filtered | `COUNT(recruiters WHERE email_sent_status = 'mismatched_role')` |
| Cold emails sent | `COUNT(email_sent_history WHERE email_sent_status = 'sent')` (per candidate via `candidate`, per role via `role`) |
| Dispatch failures | `COUNT(email_sent_history WHERE email_sent_status = 'failed')` |
| Follow-ups sent | `SUM(email_sent_history.followup_count)`; threads followed up = `COUNT(followup_count > 0)` |
| Replies detected | `COUNT(email_sent_history WHERE replied = 1)` |
| Reply rate | `replies_detected / cold_emails_sent` (per candidate; `0` when sent = 0) |
| Follow-up rate | `threads_followed_up / cold_emails_sent` (per candidate) |

Results render into the dark-themed `analytics_report.html` (PRD FR-8.3); the report is derived output only (§1.3).

---

## 6. Runtime Schema Auto-Migration & Drift Prevention

Executed by `main.py` at startup, **before** any module reads either CSV (PRD FR-8.4, NFR-D1). For each of `recruiters.csv` and `email_sent_history.csv`:

1. **File missing** → create it containing only the canonical header row (§3/§4) and no data rows.
2. **File exists** → open with `encoding="utf-8"`, `newline=""`; read the header row and compare against the canonical expected header set for that file.
3. **Missing columns** → append each missing column to the header (existing column order preserved; missing columns added in canonical order) and rewrite the file adding the column's **safe default** to every existing row:

   | Column | Safe default for pre-existing rows |
   |---|---|
   | `recruiter_name`, `recruiter_email`, `role`, `post_url`, `job_description`, `subject`, `message_id`, `last_followup_at` | `""` (empty string) |
   | `recruiters.csv.email_sent_status` | `pending` |
   | `email_sent_history.csv.email_sent_status` | `""` (empty — matches neither `sent` nor `failed`, so migrated rows are never accidentally follow-up-eligible) |
   | `followup_count`, `replied` | `0` |
   | `timestamp` | `""` (empty — age/window queries treat empty as "no send yet", never as eligible) |

4. **Duplicate or blank header names** in a drifted file are de-duplicated keeping the first occurrence's values; unrecognized *extra* columns are preserved as-is (forward-compatible) and ignored by current modules.
5. **No data loss:** migration rewrites through the atomic-safe path (§7.2) and never drops, reorders data rows, or alters existing cell values; unmigrated rows keep every value, gaining only defaults for brand-new columns.
6. **Drift prevention:** the canonical header lists in §3/§4 are the single definition of record, mirrored as expected-header constants checked at startup; any future column addition lands first in this document, then in the constants, then in code — never as an ad-hoc per-module header fix.

---

## 7. Data Integrity, Encoding & Concurrency Rules

### 7.1 Encoding & CSV Escaping

- **Encoding (locked):** both CSVs are read and written as UTF-8 text: `open(path, encoding="utf-8", newline="")`. The `csv` module (and `pandas` with `encoding="utf-8"`) handles quoting; hand-rolled `split(",")` parsing is prohibited.
- **Multiline fields:** `job_description` routinely contains commas and line breaks. The writer uses `csv.QUOTE_MINIMAL` semantics — a field containing a comma, quote, or newline is wrapped in double quotes, embedded quotes are doubled (`"` → `""`), and embedded newlines are preserved inside the quotes. Readers must therefore parse with a real CSV parser, never line-by-line splitting (§3.1 sample demonstrates the format).
- **Non-ASCII text** (recruiter names, JD text) round-trips losslessly under UTF-8; attachment *filenames* are sanitized separately at dispatch (TRD §5.2) — CSV cells are not sanitized.

### 7.2 Atomic-Safe Writes

Updates that rewrite a whole file (auto-migration §6, `followup_count`/`replied` updates §5.3–§5.4, status transitions §5.2) follow the same pattern:

1. Write the complete new content to a temporary file **in the same directory** (e.g. `<name>.csv.tmp`), flush, and close it.
2. `os.replace(<name>.csv.tmp, <name>.csv)` — an atomic rename on the same Windows volume, so a crash mid-write can never leave a half-written canonical CSV.
3. Append-only operations (`linkedin_scraper.py` inserts, first-dispatch thread creation) append through the `csv` writer and close/flush per batch of inserts, keeping the §5.2 ledger append-only in effect (PRD NFR-D4).

### 7.3 Backup Recommendations

- **Before every Option 8 batch run** (and before any manual spreadsheet edit), copy both CSVs to timestamped backups, e.g. `backups/recruiters_2026-12-17_091422.csv` and `backups/email_sent_history_2026-12-17_091422.csv` in a `backups/` folder beside the CSVs. Auto-migration (§6) is the one operation that rewrites history in bulk, so a pre-batch/pre-migration copy is the recovery path if a drifted file is ever misread.
- Backups are operator hygiene, not runtime code paths: no module reads a backup automatically.

### 7.4 Concurrency & File-Locking Limitations

- **Single-operator, single-process:** the system assumes exactly one `main.py` process at a time (PRD A-1, C-4). `lock_util.py`'s mutex serializes **Word COM conversions only** (TRD §4.5) — it is not a CSV lock and must not be treated as one.
- **No CSV-level locking exists.** CSVs have no transactional locking, unique-index enforcement, or foreign keys; the §5 predicates are enforced by application code in `gmail_sender.py`/`followup_sender.py`/`imap_reply_detector.py`, in the fixed same-run order: IMAP sync → follow-up selection → dispatch.
- **External editors are the main hazard:** opening `recruiters.csv`/`email_sent_history.csv` in Excel creates a Windows file lock and risks Excel re-saving with altered quoting/encoding. Rule: close both CSVs in any editor before starting `main.py`; if the Operator edits a CSV manually, re-launch so startup auto-migration (§6) validates headers first.
- **Crash safety boundary:** atomic replace (§7.2) protects the file *on disk*; it cannot protect an in-flight SMTP send. The de-duplication check (§5.2) plus `failed`-row retry semantics are the recovery contract — a crash between SMTP acceptance and the ledger write is resolved on the next run by re-checking history before any re-send.

---

*End of Local Database Schema v1.0 — `docs/04_Database_Schema.md` (baselines: `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`, `docs/03_TRD.md`)*

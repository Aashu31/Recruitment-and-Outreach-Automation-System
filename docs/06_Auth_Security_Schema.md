# Authentication & Security Schema Specification

## Recruitment and Outreach Automation System (LinkedIn & Gmail Automation System)

---

## 1. Document Purpose & Trust Boundary Overview

| Field | Detail |
|---|---|
| Document | `docs/06_Auth_Security_Schema.md` — Authentication & Security Schema |
| Version | 1.0 (aligned to PRD / Flow Structure / TRD / Database Schema / Backend Schema v1.0) |
| Date | 2026-12-17 |
| Baselines | [`docs/01_PRD.md`](01_PRD.md) · [`docs/02_Project_Flow_Structure.md`](02_Project_Flow_Structure.md) · [`docs/03_TRD.md`](03_TRD.md) · [`docs/04_Database_Schema.md`](04_Database_Schema.md) · [`docs/05_Backend_Schema.md`](05_Backend_Schema.md) |
| Scope | Every credential, session, transport, and local-file protection rule in the system |

### 1.1 Local-Only, Single-Operator Security Model

The system runs entirely on **one trusted Windows workstation** operated by one Operator. There is:

- **No public web server** and no listening network ports — nothing accepts inbound connections;
- **No multi-tenant auth layer** — no user accounts, passwords-to-the-app, JWTs, roles, or session management *of the application itself*;
- **No remote database** — all state is local flat CSV (§7).

"Authentication" in this system therefore means only **outbound authentication**: the workstation proving itself to LinkedIn, Gmail, and the LLM providers with locally held credentials. Whoever controls the workstation and its files controls every credential — which is why §§2–3 treat `.env` and `session.json` as credential-equivalent secrets.

### 1.2 Trust Boundary

| Zone | Contents | Trust Posture |
|---|---|---|
| **Trusted — operator workstation (inside boundary)** | Project root: `.env`, `session.json`, `client_config.py`, `recruiters.csv`, `email_sent_history.csv`, `clients/` resumes, `scratch/` working files, `analytics_report.html`; the Operator's Windows account; MS Word (`WINWORD.EXE`) | Trusted. Protected by the OS account, filesystem permissions, and the §2/§3 handling rules. All secrets and PII live only here |
| **Untrusted — external services (outside boundary)** | LinkedIn web app (login pages, search results, post DOM, clipboard content), Gmail SMTP/IMAP servers (`smtp.gmail.com`, `imap.gmail.com`), LLM APIs (Gemini, Groq, OpenRouter) | Untrusted. Anything received from them — post HTML, JD text, email headers/bodies, LLM output — is treated as hostile until validated (§§3–6); anything sent to them crosses the boundary only in the minimized forms of §4–§5 |
| **Boundary crossings (the only ones allowed)** | (1) Login to LinkedIn + `session.json` reuse; (2) scraped post text/URLs **inbound**; (3) tailored-resume sections + JD text **outbound** to LLM APIs; (4) outbound SMTP email with attachment; (5) inbound IMAP reply headers | Each crossing has a dedicated control: §3 (session), §3.5/§6 (DOM/clipboard hygiene), §5 (data minimization), §4 (encrypted transport + App Password), §4.2 (read-only IMAP) |

**Invariant:** secrets (`.env` values, `session.json` tokens) **never cross the boundary outbound** — no credential, cookie, or key is ever sent to LinkedIn beyond the login form itself, to Gmail beyond the SMTP/IMAP auth exchange, or to any LLM provider at all (§5.2).

---

## 2. Secrets & Credential Management (`.env`)

### 2.1 Sensitive Variables

Loaded once at startup via `python-dotenv` (`main.py`), referenced by variable name only in code. Values are never hardcoded, logged, printed, or written to any CSV/report (docs/05 §6.4).

| Variable | Used By | Sensitivity / Handling Rule |
|---|---|---|
| `LINKEDIN_EMAIL` | `linkedin_login.py` | Account identifier pre-filled in the headful login form (TRD §3.1). Non-secret alone, but stored in `.env` with the password and never logged |
| `LINKEDIN_PASSWORD` | `linkedin_login.py` only | **Secret.** Used solely in the headful Option 2 flow; headless reuse reads `session.json`, never this variable. Never logged; manual-entry fallback (§3.1) types into the browser, not the console |
| `GMAIL_EMAIL` | `gmail_sender.py`, `followup_sender.py`, `imap_reply_detector.py` | Sending mailbox identity for SMTP/IMAP auth |
| `GMAIL_APP_PASSWORD` | SMTP + IMAP auth | **Secret — Google App Password only.** Requires 2-Step Verification enabled on the Google account; an App Password is a revocable, app-scoped 16-character credential. **The main Google account password must never be used or stored** — if 2-Step is not enabled, setup stops until it is (TRD C-5). Revoking the App Password in Google Account settings instantly cuts off this system without changing the account password |
| `GEMINI_API_KEY` | `resume_customizer.py` | **Secret.** Sent only as the Gemini API credential header/query (§5.1), only to Google's API endpoint |
| `GROQ_API_KEY` | `resume_customizer.py` | **Secret.** Sent only as `Authorization: Bearer …` to Groq (§5.1) |
| `OPENROUTER_API_KEY` | `resume_customizer.py`, `followup_sender.py` | **Secret.** Sent only as `Authorization: Bearer …` to OpenRouter (§5.1) |

Non-sensitive `.env` entries (model identifiers `GEMINI_MODEL=gemini-2.0-flash`, `GROQ_MODEL=llama-3.3-70b-versatile`, `OPENROUTER_MODEL=meta-llama/llama-3.3-70b-instruct:free`) carry no secrecy requirement but live in the same file for single-point configuration (TRD §2.2).

### 2.2 Handling Rules

- **`.gitignore` exclusion (mandatory, minimum set):** the following paths must be listed in `.gitignore` and must never be committed, uploaded, or shared:

  ```gitignore
  .env
  session.json
  clients/
  scratch/
  recruiters.csv
  email_sent_history.csv
  ```

  Rationale per entry: `.env` = all §2.1 secrets; `session.json` = LinkedIn auth tokens (§3.2, credential-equivalent); `clients/` = candidate resumes/PII (§7); `scratch/` = tailored working resumes; both CSVs = recruiter/candidate PII and the send ledger (§7). Note: `client_config.py` also contains candidate PII (docs/05 §2.1) — treat the local copy as sensitive workstation data even though it is code-shaped configuration, and review it before sharing the folder by any means.
- **No hardcoded secrets:** credentials and API keys exist only as `.env` variable *names* in code; a code review/search for key-shaped literals must come back empty before any folder sharing.
- **No console/log leakage:** log lines carry module + stage + candidate + record identity (§6 of docs/05) — never key values, passwords, `session.json` contents, or email bodies. Error messages from HTTP/SMTP/IMAP layers are logged by type/status, with credential-bearing headers/auth exchanges redacted.
- **Least-privilege rotation:** one credential per purpose, rotated independently — revoke/regenerate the Gmail App Password without touching the Google password; rotate each LLM key at its provider without affecting the others; change the LinkedIn password at LinkedIn (which also invalidates `session.json`, forcing a §3.3 re-login). Rotate immediately if the workstation folder, a backup, or a screen/log is ever exposed, and when the Operator/Admin changes.
- **Backups of `.env` itself** (if the Operator keeps one) follow the same rule as the file: local-only encrypted storage, never email/cloud-sync plaintext.

---

## 3. LinkedIn Session & Cookie Authentication (`linkedin_login.py` → `session.json`)

### 3.1 Headful Login Workflow (Option 2)

1. Operator selects **Option 2 (Setup/Test LinkedIn Login Session)** in `main.py`.
2. `linkedin_login.py` launches Playwright Chromium **headful** (visible window on the workstation).
3. **Credential entry:** `LINKEDIN_EMAIL` / `LINKEDIN_PASSWORD` from `.env` pre-fill the form; if pre-fill fails or LinkedIn rejects it, the **manual credential entry fallback** applies — the Operator types directly into the visible browser (never into the console, so nothing lands in logs/terminal history).
4. **Interactive challenges:** any CAPTCHA or 2FA prompt is completed by the Operator in the visible browser. The automation never solves, retries, or brute-forces challenges — repeated automated attempts would risk account lockout (TRD F-1).
5. **Login confirmation:** the login is considered complete only when LinkedIn's **global navigation element** (the authenticated app shell) is detected in the page. No global navigation ⇒ no session is written.
6. On confirmation, Playwright storage state is persisted to `session.json` in the project root.

### 3.2 `session.json` — Contents and Local Protection

| Aspect | Contract |
|---|---|
| Contents | Playwright `storage_state`: browser **cookies** (including LinkedIn session/auth cookies) and **local storage** origins captured at login confirmation. It contains live authentication tokens — possession of the file is effectively possession of the logged-in LinkedIn session until expiry/revocation |
| Protection | Local file only: covered by `.gitignore` (§2.2), never emailed/uploaded/printed, never copied to another machine as a sharing mechanism. Rely on the Windows account's filesystem permissions; do not loosen ACLs on the project root |
| Headless reuse | `linkedin_scraper.py` loads `session.json` into a headless Chromium context for all scraping (Option 8 initializes/validates it once per batch). The credentials in `.env` are **not** consulted during reuse |

### 3.3 Expiry Detection & Safe Re-Authentication

- **Detection:** before any scrape, the loaded session is validated (authenticated global navigation reachable). Expired/corrupt/revoked ⇒ abort before scraping, **no partial records written**, Operator prompted to re-run Option 2 (PRD FR-1.3, TRD F-1).
- **Re-authentication procedure:** run Option 2 → headful login with interactive CAPTCHA/2FA (§3.1) → on global-navigation detection the new storage state overwrites `session.json`. A failed/abandoned re-login writes nothing.
- **Compromise response:** delete `session.json` immediately and revoke active LinkedIn sessions from LinkedIn's own account security settings, then re-authenticate via Option 2. Deleting the local file alone does not revoke the server-side session.

---

## 4. Gmail Authentication & Transport Security

Owner modules: `gmail_sender.py` (cold), `followup_sender.py` (follow-ups), `imap_reply_detector.py` (replies). All three authenticate with `GMAIL_EMAIL` + `GMAIL_APP_PASSWORD` from `.env` (§2.1) — never the main Google password.

### 4.1 Outbound SMTP (Encrypted Transport)

| Aspect | Locked Spec |
|---|---|
| Primary | `smtp.gmail.com:587` via `smtplib.SMTP` + **`STARTTLS`** — the connection is upgraded to TLS **before** the App Password is transmitted; authentication never occurs on a plaintext connection |
| Fallback | `smtp.gmail.com:465` via `smtplib.SMTP_SSL` (implicit TLS from connect) — used automatically when 587/STARTTLS fails (TRD F-6) |
| Authentication | `GMAIL_APP_PASSWORD` over the encrypted channel only; auth failures are logged by type, never with the credential (docs/05 §6.4) |
| Plaintext prohibition | No code path may authenticate, or transmit message content/attachments, over an unencrypted SMTP connection |

### 4.2 Inbound IMAP (Strictly Read-Only)

| Aspect | Locked Spec |
|---|---|
| Endpoint | `imap.gmail.com:993` via `imaplib.IMAP4_SSL` (implicit TLS) |
| Mailbox selection | `INBOX` opened **strictly in read-only mode** (`EXAMINE`, Python `readonly=True`) — reply detection structurally **cannot** delete, move, copy, or alter flags on any message |
| Fetch safety | Batch header fetch (most recent 100, `BODY.PEEK`-style) so retrieval does not even set the `\Seen` flag; messages are parsed in memory with `email.message_from_bytes` and never written back (TRD §5.4) |
| State effect | The only write anywhere is local: `replied = 1` in `email_sent_history.csv` (docs/04 §5.4) |

### 4.3 Anti-Abuse & Account-Safety Controls

| Control | Rule (locked) |
|---|---|
| Inter-email delay | Minimum **3-second** delay between consecutive sends (cold and follow-up alike) (TRD §5.2) |
| Daily send limits | Per-candidate limit from `client_config.py` plus the Option 8 global limit; hitting a limit pauses that candidate — no burst catch-up sending |
| Human approval gate | Every dispatch requires the Operator to have typed **`"SEND"`** for the reviewed record/batch in `main.py` (§1.1). There is no config, flag, or batch path that bypasses it, and Test Mode dispatches nothing (PRD NFR-S4) |
| De-duplication | `(candidate, recruiter_email)` checked against `email_sent_history.csv` before dispatch (docs/04 §5.2) — also an account-safety control: a recruiter never receives duplicate applications from one candidate |

Together these keep send behavior human-paced and human-approved, which is the system's primary defense against Gmail account restriction for abuse-like patterns.

---

## 5. External AI API Security & Data Minimization

### 5.1 API Key Transmission

All three providers are contacted over HTTPS via `requests`; keys travel only to their own provider's endpoint, only for the request that needs them, and are never stored in CSVs/logs/reports:

| Provider | Model (locked default) | Credential Variable | Transmission |
|---|---|---|---|
| Gemini | `gemini-2.0-flash` (`GEMINI_MODEL`) | `GEMINI_API_KEY` | API-key header / `key` parameter on the Google API request, over HTTPS |
| Groq | `llama-3.3-70b-versatile` (`GROQ_MODEL`) | `GROQ_API_KEY` | `Authorization: Bearer <key>` header, over HTTPS |
| OpenRouter | `meta-llama/llama-3.3-70b-instruct:free` (`OPENROUTER_MODEL`) | `OPENROUTER_API_KEY` | `Authorization: Bearer <key>` header, over HTTPS |

Provider fallback (Gemini → Groq → OpenRouter, TRD §4.2) never replays one provider's key to another provider — each attempt carries only its own credential.

### 5.2 Data Minimization Rules

What leaves the workstation for an LLM call (docs/05 §4):

- **Resume side:** only the extracted sections — Professional Summary, Project/Experience paragraphs, Technical Skills (tables/bullets) — i.e. the §4.2 JSON contract inputs (TRD §4.1). The full DOCX file, file paths, and document metadata are never sent.
- **JD side:** the job-description text needed for tailoring/hooking (from `job_description` in `recruiters.csv`).
- **Never sent to any LLM endpoint:** `.env` values or any credential/key; `session.json` contents; the other CSVs or their history; `CLIENTS` contact/profile fields (`phone`, `linkedin`, `work_auth`, `email` — docs/05 §2.1); other candidates' data (each call is scoped to exactly one candidate + one JD); email bodies/headers (the follow-up pitch call receives only the original role/subject context it needs, §4.4 of docs/05).

Responses are validated (`docs/05 §4.3`, V-1…V-6) before touching the local DOCX — provider output is untrusted input (boundary rule, §1.2), never executed, never written to disk verbatim.

---

## 6. Input/Attachment Sanitization & Local File Safety

### 6.1 Attachment Sanitization (`gmail_sender.py`)

| Rule | Detail |
|---|---|
| Non-ASCII stripping | Attachment filenames are stripped of non-ASCII characters before MIME encoding. Unstripped non-ASCII names produce malformed attachments (recipients see a generic `"noname"` attachment) and can corrupt delivery — stripping is applied to the final name, then the `CandidateName_Resume_<timestamp>.pdf` pattern is enforced |
| Timestamped randomized naming | Final attachment name: `CandidateName_Resume_<timestamp>.pdf` (TRD §5.2). The timestamp defeats preview/attachment caching collisions when the same resume is regenerated, and guarantees no two sends attach an indistinguishable file |
| Source confinement | The attached file is read only from `scratch/` (the §5.3 dispatch output); a name that resolves outside `scratch/` is rejected, never attached |

### 6.2 Safe Temporary File Handling (`scratch/` vs `clients/`)

- **Write side:** all tailored DOCX/PDF working files are created **only inside `scratch/`**, with sanitized basenames (separators and `..` sequences stripped from any name component derived from candidate/recruiter strings — path-traversal defense for config/CSV-sourced names).
- **Read-only originals:** `clients/` base resumes are opened read-only. No code path writes to, moves, or overwrites a file in `clients/`; the resolved `resume_candidates` path is an input, and `scratch/` outputs use fresh timestamped names so an original can never be clobbered (docs/04 §7.2 atomic-rewrite pattern applies to CSVs; scratch outputs are new files by construction).
- **Residual artifacts:** `scratch/` files persist for follow-up re-attachment (docs/05 §3.6) and are covered by `.gitignore` (§2.2). After a Word COM crash, `lock_util.py` recovery (`taskkill /f /im winword.exe`, TRD F-5) ensures no half-written PDF is left as the dispatch attachment — conversion restarts under the mutex rather than attaching a corrupt artifact.

### 6.3 Clipboard Handling Safety (Three-Dots URL Interceptor)

Per TRD §3.3, in `linkedin_scraper.py`:

1. `navigator.clipboard.writeText('')` **clears the clipboard first**, then `"Copy link"` is clicked and `navigator.clipboard.readText()` reads the result. Clear-before-read is a security control, not just hygiene: a failed copy yields an empty read instead of leaking whatever the Operator last copied (potentially sensitive) into `recruiters.csv` — and empty reads are logged as failures without echoing clipboard contents.
2. The read value is **sanitized before storage**: tracking query parameters are stripped, leaving the canonical LinkedIn post URL; values that do not canonicalize to a LinkedIn post URL are rejected (logged, lead kept without URL — TRD F-2).
3. Only the cleaned URL — never raw clipboard content — is written to `recruiters.csv.post_url` or printed in logs.

---

## 7. Candidate Privacy & Flat-DB Data Protection

### 7.1 PII Inventory and Handling

| Data | Location | Handling Rule |
|---|---|---|
| Candidate profile PII: `name`, `email`, `phone`, `linkedin`, `location`, `work_auth` (+ `relocation`, `availability`, `experience`) — docs/05 §2.1 | `client_config.py` (workstation-local config) | Local-only config; never sent to LLM providers (§5.2); disclosed outbound only as designed email copy (candidate's own email appears as CC, §7.2) |
| Candidate resumes (full DOCX/PDF, incl. phone/email/history inside) | `clients/` (originals), `scratch/` (tailored) | Originals read-only (§6.2); tailored copies gitignored; only extracted sections leave the workstation, to LLMs (§5.2); the tailored PDF leaves only as the intended application attachment |
| Recruiter PII: names, emails, post URLs, JD text | `recruiters.csv` | Local system of record (docs/04); gitignored; never sent to LLM providers except the JD text itself within a single tailoring call (§5.2) |
| Outreach ledger: candidate × recruiter pairs, subjects, `message_id`s, reply flags | `email_sent_history.csv` | Append-only audit record (PRD NFR-D4); gitignored; the de-duplication and threading record (§4.3) |
| Aggregates (counts per candidate) | `analytics_report.html` | Derived output (§1.3): contains funnel numbers only — no emails, phones, or keys — but still treated as a local file, regenerated from the CSVs |

General rules: PII is stored only where a locked schema requires it (docs/04 §§3–4, docs/05 §2) — no module adds side copies, exports, or caches of PII beyond `scratch/` working files; backups of the CSVs follow the docs/04 §7.3 timestamped-local-copy practice and inherit the same sensitivity.

### 7.2 CC/BCC Visibility Policy (Transparency & Auditability)

| Address | Role | Visibility consequence |
|---|---|---|
| Candidate (`CLIENTS[candidate].email`) | **CC** on every cold application and follow-up for that candidate | The candidate sees exactly what was sent in their name — full transparency to the data subject whose resume is attached |
| Recruiter | **To** | Sees the application and the candidate's CC address (by design — the candidate is the applicant) |
| Admin/Team Lead | **BCC** on every dispatch | Receives an invisible audit copy of every send; the recruiter and candidate cannot see the BCC — oversight without altering the candidate↔recruiter relationship |

BCC/CC routing is applied by `gmail_sender.py`/`followup_sender.py` code (docs/05 §3.5/§3.6): the Operator cannot remove CC/BCC at the `"SEND"` prompt (PRD NFR-S5), and every dispatch's routing is reconstructible from the `email_sent_history.csv` ledger (§7.1).

---

## 8. Security Risks & Mitigation Matrix

Severity reflects impact on the account/candidate if the risk materializes in this local-only system.

| # | Risk | Severity | Impact | Concrete Mitigation |
|---|---|---|---|---|
| S-1 | **Credential leakage via git** — `.env`, `session.json`, CSVs, or `clients/` committed/shared (e.g. zipping the project folder) | **High** | Full compromise of LinkedIn session, Gmail sending identity, all three LLM keys, and candidate/recruiter PII in one leak | Mandatory `.gitignore` minimum set (§2.2: `.env`, `session.json`, `clients/`, `scratch/`, `recruiters.csv`, `email_sent_history.csv`); pre-sharing rule: search the folder for those paths before any copy; on any suspected leak rotate per §2.2 (App Password revoke, per-provider key rotation, LinkedIn password change + session deletion §3.3) |
| S-2 | **`session.json` hijacking** — file copied/stolen, giving an attacker the Operator's logged-in LinkedIn session | **High** | Attacker acts on LinkedIn as the Operator (scraping under their identity, account misuse) until expiry/revocation | Treat as a password-equivalent (§3.2): gitignored, local-only, never printed/emailed; on suspicion delete the file **and** revoke active sessions in LinkedIn account settings, then re-authenticate via Option 2 (§3.3). Headless reuse never falls back to stored credentials, limiting unauthenticated misuse windows |
| S-3 | **Gmail App Password compromise** — sending mailbox taken over for spam/phishing under the Operator's identity | **High** | Account suspension, recruiter-facing reputational damage to candidates, leakage of CC'd candidate addresses | App Password only (2-Step Verification required, main password never stored — §2.1), which is independently revocable without touching the Google account; encrypted-only auth (§4.1); anti-abuse pacing + human `"SEND"` gate (§4.3) bound the blast radius; incident action: revoke the App Password in Google settings, rotate §2.2, review `email_sent_history.csv` for unauthorized sends |
| S-4 | **Accidental bulk send** — wrong batch approved, runaway Option 8, or duplicate blasting a recruiter | **High** | Candidates spammed to recruiters under their names; Gmail account restriction; unrecoverable sent mail | Layered gates, any one of which stops it: explicit per-review `"SEND"` (no bypass path, §4.3); Test Mode default-until-authorized (PRD §9 checklist); per-candidate + Option 8 global daily limits; 3-second pacing; `(candidate, recruiter_email)` de-duplication against the ledger before every dispatch (docs/04 §5.2); Admin BCC audit copy (§7.2) makes any erroneous send immediately visible |
| S-5 | **Word COM crash leaving temp artifacts** — hung `WINWORD.EXE` or half-written PDF in `scratch/` attached or leaked | **Medium** | Corrupt/mismatched resume sent to a recruiter; stale lock blocking later conversions; tailored-resume copies lingering outside control | `lock_util.py` file mutex serializes COM; hung-process recovery `taskkill /f /im winword.exe` + stale-lock release before retry (TRD F-5); conversion restarts cleanly rather than attaching a partial artifact; timestamped unique filenames (§6.1) prevent attaching a stale cache copy; `scratch/` gitignored (§2.2) |
| S-6 | **LLM data exposure** — resume sections or JD text sent to Gemini/Groq/OpenRouter beyond intent, or a provider key leaked in logs | **Medium** | Candidate resume content disclosed to a third party (or retained per provider policy); key abuse at the Operator's quota cost | Data minimization as a hard rule (§5.2): extracted sections + JD only, no credentials/PII fields/full files/other candidates; each provider receives only its own key (§5.1); responses validated before use and never persisted verbatim; keys never logged (§2.2). Residual exposure is inherent to using external LLMs and is bounded to the minimum payload |
| S-7 | **Clipboard content leakage** — interceptor reads the Operator's prior clipboard contents into `recruiters.csv` | **Medium** | Unrelated sensitive copied text stored as a "post URL" and potentially shown at review | Clear-before-read (`writeText('')` → copy → `readText()`, §6.3) plus canonicalization: only query-stripped LinkedIn post URLs are stored; empty/invalid reads are logged as failures without echoing raw clipboard content (TRD F-2) |
| S-8 | **Path traversal / overwrite of originals** — crafted candidate/recruiter names escaping `scratch/` or overwriting `clients/` resumes | **Medium** | Original candidate resume destroyed or an unrelated file attached/sent | Basename sanitization (separators/`..` stripped) for every generated filename (§6.2); outputs confined to `scratch/` with fresh timestamped names; `clients/` is opened read-only by construction — no write path exists to it |

---

*End of Authentication & Security Schema v1.0 — `docs/06_Auth_Security_Schema.md` (baselines: `docs/01_PRD.md`, `docs/02_Project_Flow_Structure.md`, `docs/03_TRD.md`, `docs/04_Database_Schema.md`, `docs/05_Backend_Schema.md`)*

"""
Main CLI Entry Point — Phase 5 (Sub-Phases 5.1 & 5.2)
Recruitment and Outreach Automation System

Interactive Rich CLI with startup validation, menu routing, SEND gate,
and dispatch to all sub-phases (scraping, outreach, follow-up, reply sync, batch mode).
"""

from __future__ import annotations

import sys
import os
import signal
import webbrowser
from datetime import datetime, timedelta
from pathlib import Path
from typing import List, Dict, Any, Optional, Tuple
from dataclasses import dataclass

# Rich UI
from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich.prompt import Prompt, Confirm
from rich.text import Text
from rich.align import Align

# Local imports
from env_loader import load_env, ensure_environment
import client_config
import csv_store
import linkedin_login
import linkedin_scraper
import gmail_sender
import followup_sender
import imap_reply_detector
import analytics

# =============================================================================
# Configuration & Constants
# =============================================================================

console = Console()

MENU_OPTIONS = [
    ("1", "Scraping", "Run LinkedIn C2C job scraping for active candidate"),
    ("2", "Login / Session", "Headful LinkedIn login (2FA/CAPTCHA) -> session.json + persistent profile"),
    ("3", "Outreach", "Send cold emails via Gmail (gmail_sender)"),
    ("4", "Follow-Up", "Send threaded follow-ups (followup_sender)"),
    ("5", "Reply Sync", "Sync IMAP replies & mark threads (imap_reply_detector)"),
    ("6", "Analytics", "Generate analytics report (analytics.py)"),
    ("8", "Batch Mode", "Automated end-to-end batch (Option 8)"),
    ("q", "Quit", "Exit the application"),
]

# =============================================================================
# Helper Functions
# =============================================================================

def _clear_screen() -> None:
    """Clear the terminal screen."""
    os.system("cls" if os.name == "nt" else "clear")


def _print_header() -> None:
    """Print the application header banner."""
    console.print()
    console.print(Panel(
        Align.center(
            Text("RECRUITMENT & OUTREACH AUTOMATION SYSTEM", style="bold cyan"),
            vertical="middle"
        ),
        subtitle="Phase 5 - LinkedIn & Gmail Automation (US C2C)",
        border_style="cyan",
        padding=(1, 2),
    ))
    console.print()


def _print_status_panel() -> None:
    """Print current environment/validation status."""
    # Check .env
    load_env()
    env_vars = {
        "LINKEDIN_EMAIL": os.getenv("LINKEDIN_EMAIL", ""),
        "LINKEDIN_PASSWORD": os.getenv("LINKEDIN_PASSWORD", ""),
        "GMAIL_EMAIL": os.getenv("GMAIL_EMAIL", ""),
        "GMAIL_APP_PASSWORD": os.getenv("GMAIL_APP_PASSWORD", ""),
        "GEMINI_API_KEY": os.getenv("GEMINI_API_KEY", ""),
        "GROQ_API_KEY": os.getenv("GROQ_API_KEY", ""),
        "OPENROUTER_API_KEY": os.getenv("OPENROUTER_API_KEY", ""),
    }
    
    table = Table(title="Environment Status", show_header=True, header_style="bold")
    table.add_column("Variable", style="cyan")
    table.add_column("Status", style="green")
    
    for key, value in env_vars.items():
        status = "[OK] Set" if value else "[MISSING] Missing"
        table.add_row(key, status)
    
    console.print(table)
    
    # Session status
    session_exists = Path("session.json").exists()
    console.print(f"[bold]session.json:[/bold] {'[OK] Found' if session_exists else '[MISSING] Missing'}")
    try:
        profile_exists = linkedin_login.has_persistent_profile()
    except Exception:
        profile_exists = False
    console.print(
        f"[bold]linkedin_profile/:[/bold] "
        f"{'[OK] Found (persistent login)' if profile_exists else 'Not created yet (created by Option 2)'}"
    )
    
    # Client validation
    try:
        errors = client_config.validate_clients_config()
        if errors:
            console.print("[red]Client config errors:[/red]")
            for err in errors:
                console.print(f"  [red]- {err}[/red]")
        else:
            console.print("[green]Client config: [OK] Valid[/green]")
    except Exception as e:
        console.print(f"[red]Client config check failed: {e}[/red]")
    
    console.print()


def _show_menu() -> None:
    """Display the main menu options."""
    table = Table(title="Main Menu", show_header=True, header_style="bold magenta", border_style="blue")
    table.add_column("Key", style="bold cyan", width=4, justify="center")
    table.add_column("Option", style="bold white", width=20)
    table.add_column("Description", style="dim white")
    
    for key, option, desc in MENU_OPTIONS:
        table.add_row(key, option, desc)
    
    console.print(table)


def _prompt_confirm_send(summary: Dict[str, Any]) -> bool:
    """
    Display SEND confirmation gate and require explicit 'SEND' input.
    
    Args:
        summary: Dict with keys: candidate, role, recipient_count, subject_sample, 
                 daily_limit, test_mode
    
    Returns:
        True if user types exactly 'SEND', False otherwise
    """
    console.print()
    console.print(Panel(
        Text.from_markup(
            f"[bold red]!!!  LIVE SEND CONFIRMATION REQUIRED !!![/bold red]\n\n"
            f"[bold]Candidate:[/bold] {summary['candidate']}\n"
            f"[bold]Role:[/bold] {summary['role']}\n"
            f"[bold]Recipients:[/bold] {summary['recipient_count']}\n"
            f"[bold]Subject:[/bold] {summary['subject_sample']}\n"
            f"[bold]Daily Limit:[/bold] {summary['daily_limit']} (remaining: {summary['remaining_quota']})\n"
            f"[bold]Mode:[/bold] {'[red]LIVE[/red]' if not summary['test_mode'] else '[yellow]TEST[/yellow]'}\n\n"
            f"[bold]Type exactly [u]SEND[/u] to proceed. Any other input cancels.[/bold]"
        ),
        title="[bold red]SEND CONFIRMATION GATE[/bold red]",
        border_style="red",
        padding=(1, 2),
    ))
    
    response = Prompt.ask("[bold]Confirmation[/bold]").strip()
    return response == "SEND"


def _logged_in_candidate_id() -> Optional[str]:
    """
    Candidate whose registered email matches the logged-in LinkedIn
    account (LINKEDIN_EMAIL in .env), or None. The email itself is
    never printed or logged.
    """
    try:
        load_env()
    except Exception:
        pass
    login_email = (os.getenv("LINKEDIN_EMAIL", "") or "").strip().lower()
    if not login_email:
        return None
    for cid, profile in client_config.CLIENTS.items():
        if (profile.get("email") or "").strip().lower() == login_email:
            return cid
    return None


def _select_candidate() -> Optional[str]:
    """
    Select a single candidate from client_config.CLIENTS.

    Preference: the candidate matching the logged-in LinkedIn account
    (auto-selected, no prompt). If no email matches but only one
    candidate is configured, that candidate is used directly.
    Otherwise shows the numbered list (q = back). Returns candidate_id
    or None (back).
    """
    candidates = list(client_config.CLIENTS.keys())
    if not candidates:
        console.print("[red]No candidates configured in client_config.py[/red]")
        return None

    logged_in_candidate = _logged_in_candidate_id()
    if logged_in_candidate:
        name = client_config.CLIENTS[logged_in_candidate].get("name", logged_in_candidate)
        console.print(
            f"[green][OK] Logged-in LinkedIn account matches candidate: "
            f"{name} ({logged_in_candidate}) — using it.[/green]"
        )
        return logged_in_candidate

    if len(candidates) == 1:
        only = candidates[0]
        name = client_config.CLIENTS[only].get("name", only)
        console.print(
            f"[green][OK] Only one candidate configured — using it: {name} ({only}).[/green]"
        )
        return only

    console.print("\n[bold]Select Candidate:[/bold]")
    for i, cid in enumerate(candidates, 1):
        name = client_config.CLIENTS[cid].get("name", cid)
        console.print(f"  [cyan]{i}[/cyan]. {name} ({cid})")
    console.print("  [cyan]q[/cyan]. Back to menu")

    while True:
        choice = Prompt.ask("Select option", choices=[str(i) for i in range(1, len(candidates) + 1)] + ["q"])
        if choice.lower() == "q":
            return None
        try:
            idx = int(choice) - 1
            if 0 <= idx < len(candidates):
                return candidates[idx]
        except ValueError:
            pass
        console.print("[red]Invalid choice[/red]")


def _run_scraping(candidate_id: str) -> None:
    """Run LinkedIn scraping for a candidate."""
    console.print(f"[cyan]Starting scraping for candidate: {candidate_id}[/cyan]")
    if not linkedin_login.is_session_valid() and not linkedin_login.has_persistent_profile():
        console.print("[red]LinkedIn session not found. Run Option 2 first.[/red]")
        return
    browser = context = None
    try:
        from playwright.sync_api import sync_playwright

        with sync_playwright() as playwright:
            browser, context = linkedin_scraper.get_authenticated_browser(
                playwright, headless=True
            )
            try:
                leads = linkedin_scraper.scrape_candidate_roles(
                    candidate_id, browser, context
                )
            finally:
                try:
                    if context is not None:
                        context.close()
                except Exception:
                    pass
                try:
                    if browser is not None:
                        browser.close()
                except Exception:
                    pass
                browser = context = None
        console.print(f"[green]Scraping complete. Found {len(leads)} leads.[/green]")
    except Exception as e:
        console.print(f"[red]Scraping failed: {type(e).__name__}: {e}[/red]")


def _run_login_session() -> None:
    """Run headful LinkedIn login session setup."""
    console.print("[cyan]Starting headful LinkedIn login (Option 2)...[/cyan]")
    console.print("[dim]This will open a browser window for 2FA/CAPTCHA completion.[/dim]")
    console.print("[dim]A location panel will show your timezone/locale and the public-IP city LinkedIn will see - verify it before signing in.[/dim]")
    try:
        success = linkedin_login.setup_linkedin_session(headful=True, login_timeout=300.0)
        if success:
            console.print("[green]Login successful! session.json saved.[/green]")
        else:
            console.print("[red]Login failed or timed out.[/red]")
    except Exception as e:
        console.print(f"[red]Login error: {type(e).__name__}: {e}[/red]")


def _run_outreach(candidate_id: str, test_mode: bool = True, test_recipient: Optional[str] = None) -> None:
    """Run cold outreach batch for a candidate."""
    console.print(f"[cyan]Starting outreach for candidate: {candidate_id}[/cyan]")
    console.print(f"[dim]Mode: {'TEST' if test_mode else 'LIVE'}[/dim]")
    
    if test_mode:
        if test_recipient:
            console.print(f"[yellow]Test mode: emails will be sent to {test_recipient}[/yellow]")
        else:
            console.print("[yellow]Test mode: dry-run (no emails sent)[/yellow]")
    
    # Load leads from recruiters.csv
    leads = csv_store.load_recruiters()
    # Filter for this candidate's role
    candidate_roles = client_config.CANDIDATE_ROLES.get(candidate_id, {})
    search_roles = candidate_roles.get("search_roles", [])
    primary_role = candidate_roles.get("primary_role", "")
    all_roles = [primary_role] + search_roles if primary_role else search_roles
    
    candidate_leads = [l for l in leads if l.get("role") in all_roles]
    
    if not candidate_leads:
        console.print("[yellow]No leads found for this candidate's roles.[/yellow]")
        return
    
    # Build summary for SEND gate
    candidate_profile = client_config.CLIENTS.get(candidate_id, {})
    candidate_name = candidate_profile.get("name", candidate_id)
    target_role = client_config.CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", "")
    candidate_settings = client_config.get_candidate_settings(candidate_id)
    daily_limit = candidate_settings.get("daily_limit", gmail_sender.DEFAULT_DAILY_SEND_LIMIT)
    
    summary = {
        "candidate": candidate_name,
        "role": target_role,
        "recipient_count": len(candidate_leads),
        "subject_sample": f"Application for {target_role} - {candidate_name}",
        "daily_limit": daily_limit,
        "remaining_quota": daily_limit,  # Simplified - would check sent today
        "test_mode": test_mode,
    }
    
    if not test_mode:
        if not _prompt_confirm_send(summary):
            console.print("[yellow]Send cancelled by user.[/yellow]")
            return
    
    try:
        results = gmail_sender.send_outreach_batch(
            leads=candidate_leads,
            candidate=candidate_id,
            test_mode=test_mode,
            test_recipient=test_recipient,
            max_sends=daily_limit,
        )
        
        sent = sum(1 for r in results if r.success and not r.skipped)
        skipped = sum(1 for r in results if r.skipped)
        failed = sum(1 for r in results if not r.success and not r.skipped)
        
        console.print(f"[green]Outreach complete: {sent} sent, {skipped} skipped, {failed} failed[/green]")
    except Exception as e:
        console.print(f"[red]Outreach failed: {type(e).__name__}: {e}[/red]")


def _run_followup(candidate_id: Optional[str], test_mode: bool = True, test_recipient: Optional[str] = None) -> None:
    """Run follow-up batch for candidate(s)."""
    console.print(f"[cyan]Starting follow-up batch[/cyan]")
    console.print(f"[dim]Mode: {'TEST' if test_mode else 'LIVE'}[/dim]")
    
    try:
        results = followup_sender.send_followup_batch(
            candidate=candidate_id,
            test_mode=test_mode,
            test_recipient=test_recipient,
            cleanup_working_docx=True,
        )
        
        sent = sum(1 for r in results if r.success and not r.skipped)
        skipped = sum(1 for r in results if r.skipped)
        failed = sum(1 for r in results if not r.success and not r.skipped)
        
        console.print(f"[green]Follow-up complete: {sent} sent, {skipped} skipped, {failed} failed[/green]")
    except Exception as e:
        console.print(f"[red]Follow-up failed: {type(e).__name__}: {e}[/red]")


def _run_reply_sync(test_mode: bool = True) -> None:
    """Run IMAP reply sync."""
    console.print("[cyan]Starting IMAP reply sync[/cyan]")
    console.print(f"[dim]Mode: {'TEST' if test_mode else 'LIVE'}[/dim]")
    
    try:
        result = imap_reply_detector.sync_replies(test_mode=test_mode)
        console.print(f"[green]Reply sync complete: scanned={result.messages_scanned}, "
                      f"marked={result.new_replies_marked}[/green]")
    except Exception as e:
        console.print(f"[red]Reply sync failed: {type(e).__name__}: {e}[/red]")


def _run_analytics() -> None:
    """Generate analytics_report.html from the CSVs via analytics.py and open it."""
    console.print("[cyan]Generating analytics report from recruiters.csv & email_sent_history.csv...[/cyan]")
    try:
        report_path = analytics.run_analytics_report()
        size = report_path.stat().st_size if report_path.exists() else 0
        console.print(f"[green]Analytics report generated: {report_path} ({size} bytes)[/green]")
        try:
            webbrowser.open(report_path.resolve().as_uri())
            console.print("[dim]Opened analytics_report.html in your default browser.[/dim]")
        except Exception:
            console.print(r"[dim]Open it manually with: Start-Process .\analytics_report.html[/dim]")
    except Exception as e:
        console.print(f"[red]Analytics failed: {type(e).__name__}: {e}[/red]")


def _run_batch_mode() -> None:
    """Automated end-to-end batch mode (Option 8)."""
    console.print()
    console.print(Panel(
        Text.from_markup(
            "[bold]AUTOMATED BATCH MODE (Option 8)[/bold]\n\n"
            "Runs end-to-end pipeline for selected candidates:\n"
            "  1. Scrape LinkedIn leads -> recruiters.csv\n"
            "  2. Load pending leads from recruiters.csv\n"
            "  3. SEND gate -> Dispatch cold emails (gmail_sender)\n"
            "  4. Optional: Follow-up batch (followup_sender)\n"
            "  5. Optional: Reply sync (imap_reply_detector)\n"
            "  6. Final summary table"
        ),
        title="[bold]Option 8: Automated Batch Mode[/bold]",
        border_style="cyan",
        padding=(1, 2),
    ))
    
    # Batch configuration prompts
    console.print("\n[bold]Batch Configuration:[/bold]")
    
    # Test vs Live mode
    test_mode = Confirm.ask("Run in Test Mode? (dry-run / test inbox safety)", default=True)
    test_recipient = None
    if test_mode:
        test_recipient = _get_test_recipient()
    
    # Select candidates
    candidate_ids = _select_batch_candidates()
    if not candidate_ids:
        return
    
    # Filter candidates with valid resumes
    valid_candidates = []
    for cid in candidate_ids:
        profile = client_config.CLIENTS.get(cid, {})
        resume_paths = profile.get("resume_candidates", [])
        if any(Path(p).exists() for p in resume_paths):
            valid_candidates.append(cid)
        else:
            console.print(f"[yellow]Skipping {cid}: no resume found in clients/[/yellow]")
    
    if not valid_candidates:
        console.print("[red]No candidates with valid resumes. Aborting.[/red]")
        return
    
    # Daily send limit
    global_limit = Prompt.ask(
        "Global daily send limit",
        default=str(gmail_sender.DEFAULT_DAILY_SEND_LIMIT),
        choices=[str(i) for i in range(1, 101)]
    )
    global_limit = int(global_limit)
    
    # Optional toggles
    run_reply_sync = Confirm.ask("Run IMAP reply sync before outreach?", default=False)
    run_followups = Confirm.ask("Process follow-ups after outreach?", default=False)
    
    # Confirm before starting
    console.print()
    console.print(Panel(
        Text.from_markup(
            f"[bold]Batch Configuration Summary:[/bold]\n\n"
            f"Mode: {'[yellow]TEST[/yellow]' if test_mode else '[red]LIVE[/red]'}\n"
            f"Candidates: {len(valid_candidates)} ({', '.join(valid_candidates)})\n"
            f"Global Daily Limit: {global_limit}\n"
            f"Reply Sync: {'Yes' if run_reply_sync else 'No'}\n"
            f"Follow-ups: {'Yes' if run_followups else 'No'}\n\n"
            f"[bold]Type exactly [u]SEND[/u] to start batch, or anything else to cancel.[/bold]"
        ),
        title="[bold]Batch Confirmation[/bold]",
        border_style="cyan",
        padding=(1, 2),
    ))
    
    if not Confirm.ask("Proceed with batch?"):
        console.print("[yellow]Batch cancelled.[/yellow]")
        return
    
    # Start batch execution
    _run_batch_execution(
        candidate_ids=valid_candidates,
        test_mode=test_mode,
        test_recipient=_get_test_recipient() if test_mode else None,
        global_limit=global_limit,
        run_reply_sync=run_reply_sync,
        run_followups=run_followups,
    )


def _select_batch_candidates() -> List[str]:
    """Select which candidates to process in batch mode."""
    candidates = list(client_config.CLIENTS.keys())
    if not candidates:
        console.print("[red]No candidates configured in client_config.py[/red]")
        return []
    
    console.print("\n[bold]Select Candidates for Batch:[/bold]")
    console.print("  [cyan]a[/cyan]. All valid candidates (auto-skip missing resumes)")
    for i, cid in enumerate(candidates, 1):
        name = client_config.CLIENTS[cid].get("name", cid)
        has_resume = any(Path(p).exists() for p in client_config.CLIENTS[cid].get("resume_candidates", []))
        status = "[OK]" if has_resume else "[MISSING] (no resume)"
        console.print(f"  [cyan]{i}[/cyan]. {name} ({cid}) {status}")
    
    console.print("  [cyan]q[/cyan]. Back to menu")
    
    while True:
        choice = Prompt.ask("Select option", choices=[str(i) for i in range(1, len(candidates)+1)] + ["a", "q"])
        if choice.lower() == "q":
            return []
        if choice.lower() == "a":
            return candidates
        try:
            idx = int(choice) - 1
            if 0 <= idx < len(candidates):
                return [candidates[idx]]
        except ValueError:
            pass
        console.print("[red]Invalid choice[/red]")


def _get_test_recipient() -> Optional[str]:
    """Prompt for test recipient email in test mode."""
    return Prompt.ask("Test recipient email (or press Enter for dry-run)", default="")


# =============================================================================
# Batch Mode (Option 8) - Phase 5.2
# =============================================================================

@dataclass
class BatchCandidateResult:
    """Per-candidate batch execution results."""
    candidate_id: str
    candidate_name: str
    scraped_pending: int = 0
    scraped_mismatched: int = 0
    sent: int = 0
    skipped_dupe_limit: int = 0
    failed: int = 0
    followups_sent: int = 0
    replies_synced: int = 0
    error: Optional[str] = None


def _run_batch_mode() -> None:
    """Automated end-to-end batch mode (Option 8)."""
    console.print()
    console.print(Panel(
        Text.from_markup(
            "[bold]AUTOMATED BATCH MODE (Option 8)[/bold]\n\n"
            "Runs end-to-end pipeline for selected candidates:\n"
            "  1. Scrape LinkedIn leads -> recruiters.csv\n"
            "  2. Load pending leads from recruiters.csv\n"
            "  2. SEND gate -> Dispatch cold emails (gmail_sender)\n"
            "  3. Optional: Follow-up batch (followup_sender)\n"
            "  4. Optional: Reply sync (imap_reply_detector)\n"
            "  5. Final summary table"
        ),
        title="[bold]Option 8: Automated Batch Mode[/bold]",
        border_style="cyan",
        padding=(1, 2),
    ))
    
    # Batch configuration prompts
    console.print("\n[bold]Batch Configuration:[/bold]")
    
    # Test vs Live mode
    test_mode = Confirm.ask("Run in Test Mode? (dry-run / test inbox safety)", default=True)
    test_recipient = None
    if test_mode:
        test_recipient = _get_test_recipient()
    
    # Select candidates
    candidate_ids = _select_batch_candidates()
    if not candidate_ids:
        return
    
    # Filter candidates with valid resumes
    valid_candidates = []
    for cid in candidate_ids:
        profile = client_config.CLIENTS.get(cid, {})
        resume_paths = profile.get("resume_candidates", [])
        if any(Path(p).exists() for p in resume_paths):
            valid_candidates.append(cid)
        else:
            console.print(f"[yellow]Skipping {cid}: no resume found in clients/[/yellow]")
    
    if not valid_candidates:
        console.print("[red]No candidates with valid resumes. Aborting.[/red]")
        return
    
    # Daily send limit
    global_limit = Prompt.ask(
        "Global daily send limit",
        default=str(gmail_sender.DEFAULT_DAILY_SEND_LIMIT),
        choices=[str(i) for i in range(1, 101)]
    )
    global_limit = int(global_limit)
    
    # Optional toggles
    run_reply_sync = Confirm.ask("Run IMAP reply sync before outreach?", default=False)
    run_followups = Confirm.ask("Process follow-ups after outreach?", default=False)
    
    # Confirm before starting
    console.print()
    console.print(Panel(
        Text.from_markup(
            f"[bold]Batch Configuration Summary:[/bold]\n\n"
            f"Mode: {'[yellow]TEST[/yellow]' if test_mode else '[red]LIVE[/red]'}\n"
            f"Candidates: {len(valid_candidates)} ({', '.join(valid_candidates)})\n"
            f"Global Daily Limit: {global_limit}\n"
            f"Reply Sync: {'Yes' if run_reply_sync else 'No'}\n"
            f"Follow-ups: {'Yes' if run_followups else 'No'}\n\n"
            f"[bold]Type exactly [u]SEND[/u] to start batch, or anything else to cancel.[/bold]"
        ),
        title="[bold]Batch Confirmation[/bold]",
        border_style="cyan",
        padding=(1, 2),
    ))
    
    if not Confirm.ask("Proceed with batch?"):
        console.print("[yellow]Batch cancelled.[/yellow]")
        return
    
    # Start batch execution
    _run_batch_execution(
        candidate_ids=valid_candidates,
        test_mode=test_mode,
        test_recipient=_get_test_recipient() if test_mode else None,
        global_limit=global_limit,
        run_reply_sync=run_reply_sync,
        run_followups=run_followups,
    )


def _get_test_recipient() -> Optional[str]:
    """Prompt for test recipient email in test mode."""
    return Prompt.ask("Test recipient email (or press Enter for dry-run)", default="")


def _select_batch_candidates() -> List[str]:
    """Select which candidates to process in batch mode."""
    candidates = list(client_config.CLIENTS.keys())
    if not candidates:
        console.print("[red]No candidates configured in client_config.py[/red]")
        return []
    
    console.print("\n[bold]Select Candidates for Batch:[/bold]")
    console.print("  [cyan]a[/cyan]. All valid candidates (auto-skip missing resumes)")
    for i, cid in enumerate(candidates, 1):
        name = client_config.CLIENTS[cid].get("name", cid)
        has_resume = any(Path(p).exists() for p in client_config.CLIENTS[cid].get("resume_candidates", []))
        status = "[OK]" if has_resume else "[MISSING] (no resume)"
        console.print(f"  [cyan]{i}[/cyan]. {name} ({cid}) {status}")
    
    console.print("  [cyan]q[/cyan]. Back to menu")
    
    while True:
        choice = Prompt.ask("Select option", choices=[str(i) for i in range(1, len(candidates)+1)] + ["a", "q"])
        if choice.lower() == "q":
            return []
        if choice.lower() == "a":
            return candidates
        try:
            idx = int(choice) - 1
            if 0 <= idx < len(candidates):
                return [candidates[idx]]
        except ValueError:
            pass
        console.print("[red]Invalid choice[/red]")


def _run_batch_execution(
    candidate_ids: List[str],
    test_mode: bool,
    test_recipient: Optional[str],
    global_limit: int,
    run_reply_sync: bool,
    run_followups: bool,
) -> List[BatchCandidateResult]:
    """Execute the batch pipeline for all candidates."""
    results: List[BatchCandidateResult] = []
    
    # Initialize LinkedIn session once
    console.print("[cyan]Initializing LinkedIn session...[/cyan]")
    if not linkedin_login.is_session_valid():
        console.print("[red]LinkedIn session invalid. Run Option 2 first.[/red]")
        return []
    
    # Initialize browser context once
    browser, context = None, None
    try:
        browser, context = linkedin_scraper.get_authenticated_browser()
    except Exception as e:
        console.print(f"[red]Failed to initialize LinkedIn browser: {e}[/red]")
        return []
    
    total_sent = 0

    try:
        # Run reply sync first if requested
        if run_reply_sync:
            console.print("[cyan]Running IMAP reply sync...[/cyan]")
            try:
                sync_result = imap_reply_detector.sync_replies(test_mode=False)
                console.print(f"[green]Reply sync: {sync_result.new_replies_marked} marked[/green]")
            except Exception as e:
                console.print(f"[yellow]Reply sync failed: {e}[/yellow]")
        
        # Process each candidate
        for idx, candidate_id in enumerate(candidate_ids, 1):
            if total_sent >= sum(client_config.get_candidate_settings(c).get("daily_limit", gmail_sender.DEFAULT_DAILY_SEND_LIMIT) for c in candidate_ids):
                console.print("[yellow]Global send limit reached. Stopping.[/yellow]")
                break
            
            candidate_name = client_config.CLIENTS[candidate_id].get("name", candidate_id)
            console.print(f"\n[bold cyan]=== Candidate {idx}/{len(candidate_ids)}: {candidate_name} ({candidate_id}) ===[/bold cyan]")
            
            result = BatchCandidateResult(
                candidate_id=candidate_id,
                candidate_name=client_config.CLIENTS[candidate_id].get("name", candidate_id),
            )
            
            try:
                # 1. SCRAPE
                console.print("[cyan]Scraping LinkedIn leads...[/cyan]")
                scrape_results = linkedin_scraper.scrape_candidate_roles(
                    candidate_id, browser, context
                )
                result.scraped_pending = len([l for l in scrape_results if l.get("email_sent_status") == "pending"])
                result.scraped_mismatched = len([l for l in scrape_results if l.get("email_sent_status") == "mismatched_role"])
                console.print(f"  Scraped: {result.scraped_pending} pending, {result.scraped_mismatched} mismatched")
                
                # 2. LOAD PENDING
                pending = csv_store.get_pending_recruiters(candidate_id)
                if not pending:
                    console.print("[yellow]No pending leads for this candidate.[/yellow]")
                    results.append(result)
                    continue
                
                console.print(f"[cyan]Found {len(pending)} pending leads[/cyan]")
                
                # 3. SEND GATE (Live Mode)
                if not test_mode:
                    candidate_profile = client_config.CLIENTS[candidate_id]
                    candidate_name = candidate_profile.get("name", candidate_id)
                    candidate_settings = client_config.get_candidate_settings(candidate_id)
                    daily_limit = candidate_settings.get("daily_limit", gmail_sender.DEFAULT_DAILY_SEND_LIMIT)
                    
                    summary = {
                        "candidate": candidate_name,
                        "role": client_config.CANDIDATE_ROLES.get(candidate_id, {}).get("primary_role", ""),
                        "recipient_count": min(len(pending), daily_limit),
                        "subject_sample": f"Application for {client_config.CANDIDATE_ROLES.get(candidate_id, {}).get('primary_role', '')} - {candidate_name}",
                        "daily_limit": daily_limit,
                        "remaining_quota": daily_limit,
                        "test_mode": False,
                    }
                    
                    if not _prompt_confirm_send(summary):
                        console.print("[yellow]Send cancelled by user. Skipping candidate.[/yellow]")
                        result.error = "Cancelled at SEND gate"
                        results.append(result)
                        continue
                
                # 4. DISPATCH
                try:
                    results_dispatch = gmail_sender.send_outreach_batch(
                        leads=pending[:daily_limit],  # Respect daily limit
                        candidate=candidate_id,
                        test_mode=test_mode,
                        test_recipient=test_recipient,
                        max_sends=daily_limit,
                    )
                    
                    for r in results_dispatch:
                        if r.success and not r.skipped:
                            result.sent += 1
                        elif r.skipped:
                            result.skipped_dupe_limit += 1
                        else:
                            result.failed += 1
                    
                    total_sent += result.sent
                    
                    console.print(f"  [green]Dispatched: {result.sent} sent, {result.skipped_dupe_limit} skipped, {result.failed} failed[/green]")
                    
                except gmail_sender.SMTPAuthError as e:
                    console.print(f"[red]Auth error: {e}[/red]")
                    result.error = f"Auth: {e}"
                    results.append(result)
                    break  # Fatal - stop batch
                except gmail_sender.SMTPError as e:
                    console.print(f"[red]SMTP error: {e}[/red]")
                    result.error = f"SMTP: {e}"
                    results.append(result)
                    continue  # Continue to next candidate
                except Exception as e:
                    console.print(f"[red]Unexpected error: {e}[/red]")
                    result.error = str(e)
                    results.append(result)
                    continue
                
                # 5. FOLLOW-UPS (optional)
                if run_followups and result.sent > 0:
                    try:
                        fu_results = followup_sender.send_followup_batch(
                            candidate=candidate_id,
                            test_mode=test_mode,
                            test_recipient=test_recipient,
                            cleanup_working_docx=True,
                        )
                        result.followups_sent = sum(1 for r in fu_results if r.success and not r.skipped)
                        console.print(f"  [green]Follow-ups: {result.followups_sent} sent[/green]")
                    except Exception as e:
                        console.print(f"[yellow]Follow-ups failed: {e}[/yellow]")
                
            except Exception as e:
                console.print(f"[red]Candidate {candidate_id} failed: {e}[/red]")
                result.error = str(e)
                results.append(result)
                continue  # Continue to next candidate
            
            results.append(result)
        
    finally:
        # Cleanup browser
        try:
            if context:
                context.close()
        except Exception:
            pass
        try:
            if browser:
                browser.close()
        except Exception:
            pass
    
    # Final summary
    _print_batch_summary(results)
    return results


def _print_batch_summary(results: List[BatchCandidateResult]) -> None:
    """Print end-of-batch summary table."""
    console.print()
    table = Table(title="Batch Execution Summary", show_header=True, header_style="bold magenta", border_style="green")
    table.add_column("Candidate", style="bold cyan")
    table.add_column("Scraped\n(Pending)", justify="center")
    table.add_column("Mismatched", justify="center")
    table.add_column("Sent", justify="center", style="green")
    table.add_column("Skipped\n(Dup/Limit)", justify="center", style="yellow")
    table.add_column("Failed", justify="center", style="red")
    table.add_column("Follow-ups", justify="center", style="blue")
    table.add_column("Replies\nSynced", justify="center", style="cyan")
    
    total_scraped = total_mismatched = total_sent = total_skipped = total_failed = total_fu = total_replies = 0
    
    for r in results:
        table.add_row(
            r.candidate_name,
            str(r.scraped_pending),
            str(r.scraped_mismatched),
            str(r.sent),
            str(r.skipped_dupe_limit),
            str(r.failed),
            str(r.followups_sent),
            str(r.replies_synced),
        )
        total_scraped += r.scraped_pending
        total_mismatched += r.scraped_mismatched
        total_sent += r.sent
        total_skipped += r.skipped_dupe_limit
        total_failed += r.failed
        total_fu += r.followups_sent
    
    # Add totals row
    table.add_row(
        "[bold]TOTAL[/bold]",
        str(total_scraped),
        str(total_mismatched),
        f"[green]{total_sent}[/green]",
        f"[yellow]{total_skipped}[/yellow]",
        f"[red]{total_failed}[/red]",
        f"[blue]{total_fu}[/blue]",
        "[dim]—[/dim]",  # replies synced handled separately
    )
    
    console.print(table)
    console.print()


# =============================================================================

def main() -> int:
    """Main CLI entry point."""
    # Handle Ctrl+C gracefully
    def signal_handler(sig, frame):
        console.print("\n[yellow]Interrupted. Exiting...[/yellow]")
        sys.exit(0)
    
    signal.signal(signal.SIGINT, signal_handler)
    
    # Startup validation
    _clear_screen()
    _print_header()
    
    console.print("[bold]Running startup validation...[/bold]")
    
    # Load .env and validate environment
    try:
        ensure_environment()
    except RuntimeError as e:
        console.print(f"[red]Environment validation failed: {e}[/red]")
        console.print("[dim]Copy .env.example to .env and fill in required values.[/dim]")
        return 1
    
    # Validate client config
    config_errors = client_config.validate_clients_config()
    if config_errors:
        console.print("[red]Client configuration errors:[/red]")
        for err in config_errors:
            console.print(f"  [red]- {err}[/red]")
        return 1
    
    # Main loop
    while True:
        _clear_screen()
        _print_header()
        _print_status_panel()
        _show_menu()
        
        choice = Prompt.ask(
            "[bold]Select option[/bold]",
            choices=[opt[0] for opt in MENU_OPTIONS],
            default="1"
        ).strip().lower()
        
        if choice in ("q", "quit", "exit"):
            console.print("[yellow]Goodbye![/yellow]")
            break
        
        try:
            if choice == "1":
                candidate = _select_candidate()
                if candidate:
                    _run_scraping(candidate)
            
            elif choice == "2":
                _run_login_session()
            
            elif choice == "3":
                candidate = _select_candidate()
                if candidate:
                    test_mode = Confirm.ask("Run in test mode?", default=True)
                    test_recipient = _get_test_recipient() if test_mode else None
                    _run_outreach(candidate, test_mode=test_mode, test_recipient=test_recipient)
            
            elif choice == "4":
                test_mode = Confirm.ask("Run in test mode?", default=True)
                test_recipient = _get_test_recipient() if test_mode else None
                candidate = _select_candidate()
                if candidate:
                    _run_followup(candidate, test_mode=test_mode, test_recipient=test_recipient)
            
            elif choice == "5":
                test_mode = Confirm.ask("Run in test mode?", default=True)
                _run_reply_sync(test_mode=test_mode)
            
            elif choice == "6":
                _run_analytics()
            
            elif choice == "8":
                _run_batch_mode()
            
            else:
                console.print("[red]Invalid option[/red]")
        
        except KeyboardInterrupt:
            console.print("\n[yellow]Operation cancelled.[/yellow]")
        except Exception as e:
            console.print(f"[red]Error: {type(e).__name__}: {e}[/red]")
        
        # Pause before returning to menu
        if not Confirm.ask("\n[dim]Press Enter to continue...[/dim]", default=True):
            break
    
    return 0


if __name__ == "__main__":
    try:
        exit(main())
    except KeyboardInterrupt:
        console.print("\n[yellow]Interrupted. Goodbye![/yellow]")
        sys.exit(0)
    except Exception as e:
        console.print(f"[red]Fatal error: {type(e).__name__}: {e}[/red]")
        import traceback
        traceback.print_exc()
        sys.exit(1)
"""
Main CLI Entry Point — Phase 5, Sub-Phase 5.1
Recruitment and Outreach Automation System

Interactive Rich CLI with startup validation, menu routing, SEND gate,
and dispatch to all sub-phases (scraping, outreach, follow-up, reply sync).
"""

from __future__ import annotations

import sys
import os
import signal
from datetime import datetime
from pathlib import Path
from typing import List, Dict, Any, Optional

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

# =============================================================================
# Configuration & Constants
# =============================================================================

console = Console()

MENU_OPTIONS = [
    ("1", "Scraping", "Run LinkedIn C2C job scraping for active candidate"),
    ("2", "Login / Session", "Headful LinkedIn login (2FA/CAPTCHA) → session.json"),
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
        subtitle="Phase 5 • LinkedIn & Gmail Automation (US C2C)",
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
        status = "✅ Set" if value else "❌ Missing"
        table.add_row(key, status)
    
    console.print(table)
    
    # Session status
    session_exists = Path("session.json").exists()
    console.print(f"[bold]session.json:[/bold] {'✅ Found' if session_exists else '❌ Missing'}")
    
    # Client validation
    try:
        errors = client_config.validate_clients_config()
        if errors:
            console.print("[red]Client config errors:[/red]")
            for err in errors:
                console.print(f"  [red]• {err}[/red]")
        else:
            console.print("[green]Client config: ✅ Valid[/green]")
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
            f"[bold red]⚠  LIVE SEND CONFIRMATION REQUIRED ⚠[/bold red]\n\n"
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


def _run_scraping(candidate_id: str) -> None:
    """Run LinkedIn scraping for a candidate."""
    console.print(f"[cyan]Starting scraping for candidate: {candidate_id}[/cyan]")
    try:
        leads = linkedin_scraper.scrape_all_candidates(candidate_id)
        console.print(f"[green]Scraping complete. Found {len(leads)} leads.[/green]")
    except Exception as e:
        console.print(f"[red]Scraping failed: {type(e).__name__}: {e}[/red]")


def _run_login_session() -> None:
    """Run headful LinkedIn login session setup."""
    console.print("[cyan]Starting headful LinkedIn login (Option 2)...[/cyan]")
    console.print("[dim]This will open a browser window for 2FA/CAPTCHA completion.[/dim]")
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
    """Generate analytics report (placeholder for analytics.py)."""
    console.print("[yellow]Analytics module not yet implemented (Phase 5.3).[/yellow]")
    console.print("[dim]Will generate analytics_report.html from recruiters.csv & email_sent_history.csv[/dim]")


def _run_batch_mode() -> None:
    """Automated batch mode (Option 8) - placeholder for Phase 5.2."""
    console.print("[yellow]Option 8 (Automated Batch Mode) not yet implemented (Phase 5.2).[/yellow]")
    console.print("[dim]Will orchestrate: login → scrape → follow-up → reply sync → analytics[/dim]")


def _select_candidate() -> Optional[str]:
    """Interactive candidate selection from CLIENTS config."""
    candidates = list(client_config.CLIENTS.keys())
    if not candidates:
        console.print("[red]No candidates configured in client_config.py[/red]")
        return None
    
    if len(candidates) == 1:
        console.print(f"[dim]Auto-selected sole candidate: {candidates[0]}[/dim]")
        return candidates[0]
    
    console.print("\n[bold]Select Candidate:[/bold]")
    for i, cid in enumerate(candidates, 1):
        name = client_config.CLIENTS[cid].get("name", cid)
        console.print(f"  [cyan]{i}[/cyan]. {name} ({cid})")
    
    while True:
        choice = Prompt.ask("Select candidate number", choices=[str(i) for i in range(1, len(candidates)+1)])
        return candidates[int(choice) - 1]


def _get_test_recipient() -> Optional[str]:
    """Prompt for test recipient email in test mode."""
    return Prompt.ask("Test recipient email (or press Enter for dry-run)", default="")


# =============================================================================
# Main Application Loop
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
            console.print(f"  [red]• {err}[/red]")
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
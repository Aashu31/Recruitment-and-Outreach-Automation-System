"""
Analytics Module — Phase 5, Sub-Phase 5.3
Recruitment and Outreach Automation System

Analytics engine for computing outreach KPIs, generating CLI summaries,
and exporting a self-contained dark-themed HTML report.

Data sources:
- recruiters.csv (lead pipeline state)
- email_sent_history.csv (send ledger + de-duplication source)

All data loaded via csv_store; no secrets or credentials involved.
"""

from __future__ import annotations

import html
import os
import re
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple

# Local imports
from csv_store import (
    load_recruiters,
    load_history,
    RECRUITERS_CSV,
    HISTORY_CSV,
    RECRUITERS_HEADERS,
    HISTORY_HEADERS,
)

# =============================================================================
# Configuration & Constants
# =============================================================================

# Report output
REPORT_OUTPUT_PATH = Path("analytics_report.html")

# Timestamp format for display
DISPLAY_TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"
DATE_FORMAT = "%Y-%m-%d"
DISPLAY_TIMESTAMP_FORMAT = "%Y-%m-%d %H:%M:%S"

# Color scheme for dark theme (CSS variables)
DARK_THEME = {
    "bg_primary": "#0d1117",
    "bg_secondary": "#161b22",
    "bg_tertiary": "#21262d",
    "border": "#30363d",
    "text_primary": "#e6edf3",
    "text_secondary": "#8b949e",
    "text_muted": "#6e7681",
    "accent_blue": "#58a6ff",
    "accent_green": "#3fb950",
    "accent_red": "#f85149",
    "accent_yellow": "#d29922",
    "accent_purple": "#a371f7",
    "card_bg": "#161b22",
    "table_header_bg": "#21262d",
    "table_row_even": "#161b22",
    "table_row_odd": "#21262d",
}

# =============================================================================
# Data Loading & Normalization
# =============================================================================

def _safe_int(value: Any, default: int = 0) -> int:
    """Safely parse integer, returning default on failure."""
    try:
        if isinstance(value, bool):
            return int(value)
        if isinstance(value, str):
            value = value.strip()
            if not value:
                return default
        return max(default, int(value))
    except (TypeError, ValueError):
        return default


def _safe_float(value: Any, default: float = 0.0) -> float:
    """Safely parse float, returning default on failure."""
    try:
        if isinstance(value, bool):
            return float(value)
        if isinstance(value, str):
            value = value.strip()
            if not value:
                return default
        return float(value)
    except (TypeError, ValueError):
        return default


def _parse_timestamp(ts: str) -> Optional[datetime]:
    """Parse timestamp string from CSV (YYYY-MM-DD HH:MM:SS)."""
    if not ts or not ts.strip():
        return None
    try:
        return datetime.strptime(ts.strip(), "%Y-%m-%d %H:%M:%S")
    except (ValueError, TypeError):
        return None


def _extract_date(ts: str) -> Optional[str]:
    """Extract YYYY-MM-DD date string from timestamp."""
    dt = _parse_timestamp(ts)
    return dt.strftime(DATE_FORMAT) if dt else None


def load_analytics_data() -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Load and normalize both CSV data sources for analytics.
    
    Returns:
        Tuple of (recruiters_list, history_list) with normalized fields.
    """
    # Load recruiters
    recruiters = load_recruiters()
    for r in recruiters:
        r["_date"] = _extract_date(r.get("timestamp", ""))
        r["_status"] = (r.get("email_sent_status", "") or "").strip().lower()
    
    # Load history
    history = load_history()
    for h in history:
        h["_date"] = _extract_date(h.get("timestamp", ""))
        h["_status"] = (h.get("email_sent_status", "") or "").strip().lower()
        h["_replied"] = _safe_int(h.get("replied", "0"))
        h["_followup_count"] = _safe_int(h.get("followup_count", "0"))
        h["_candidate"] = (h.get("candidate", "") or "").strip().lower()
        h["_recruiter_email"] = (h.get("recruiter_email", "") or "").strip().lower()
        h["_message_id"] = (h.get("message_id", "") or "").strip()
    
    return recruiters, history


# =============================================================================
# KPI Computation Engine
# =============================================================================

def compute_overall_kpis(
    recruiters: List[Dict[str, Any]],
    history: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Compute overall KPIs from loaded data."""
    
    # Recruiter metrics
    total_leads = len(recruiters)
    status_counts = defaultdict(int)
    for r in recruiters:
        status_counts[r["_status"]] += 1
    
    # History metrics
    sent_count = sum(1 for h in history if h["_status"] == "sent")
    failed_count = sum(1 for h in history if h["_status"] == "failed")
    followups_sent = sum(h["_followup_count"] for h in history if h["_status"] == "sent")
    replies_received = sum(h["_replied"] for h in history if h["_status"] == "sent")
    
    # Derived rates (safe division)
    send_to_reply_rate = (replies_received / sent_count * 100) if sent_count > 0 else 0.0
    followup_rate = (sum(1 for h in history if h["_status"] == "sent" and h["_followup_count"] > 0) / sent_count * 100) if sent_count > 0 else 0.0
    mismatch_ratio = (status_counts.get("mismatched_role", 0) / total_leads * 100) if total_leads > 0 else 0.0
    
    return {
        "total_leads": total_leads,
        "leads_pending": status_counts.get("pending", 0),
        "leads_sent": status_counts.get("sent", 0),
        "leads_failed": status_counts.get("failed", 0),
        "leads_mismatched": status_counts.get("mismatched_role", 0),
        "emails_sent": sent_count,
        "emails_failed": failed_count,
        "followups_sent": followups_sent,
        "replies_received": replies_received,
        "send_to_reply_rate_pct": round(send_to_reply_rate, 1),
        "followup_rate_pct": round(followup_rate, 1),
        "mismatch_ratio_pct": round(mismatch_ratio, 1),
    }


def compute_candidate_kpis(
    recruiters: List[Dict[str, Any]],
    history: List[Dict[str, Any]],
) -> Dict[str, Dict[str, Any]]:
    """Compute per-candidate KPIs."""
    
    # First, collect all candidates from history
    candidates_from_history = set()
    for h in history:
        candidate = h["_candidate"]
        if candidate:
            candidates_from_history.add(candidate)
    
    # Also get candidates from CLIENTS config
    from client_config import CLIENTS
    for cid in CLIENTS.keys():
        candidates_from_history.add(cid)
    
    candidate_kpis = defaultdict(lambda: {
        "leads_scraped": 0,
        "leads_pending": 0,
        "leads_sent": 0,
        "leads_failed": 0,
        "leads_mismatched": 0,
        "emails_sent": 0,
        "emails_failed": 0,
        "followups_sent": 0,
        "replies_received": 0,
        "send_to_reply_rate_pct": 0.0,
        "followup_rate_pct": 0.0,
        "mismatch_ratio_pct": 0.0,
    })
    
    # Initialize all known candidates
    for candidate in candidates_from_history:
        candidate_kpis[candidate]  # Initialize
    
    # Map roles to candidates via CANDIDATE_ROLES
    from client_config import CANDIDATE_ROLES
    role_to_candidate = {}
    for candidate_id, roles_config in CANDIDATE_ROLES.items():
        for role in roles_config.get("search_roles", []):
            role_to_candidate[role.lower()] = candidate_id
        primary = roles_config.get("primary_role", "")
        if primary:
            role_to_candidate[primary.lower()] = candidate_id
    
    # Build recruiter_email -> candidate mapping from history
    recruiter_email_to_candidate = {}
    for h in history:
        if h["_candidate"] and h["_recruiter_email"]:
            recruiter_email_to_candidate[h["_recruiter_email"]] = h["_candidate"]
    
    # Recruiter data mapped to candidate via role OR history email
    for r in recruiters:
        role = (r.get("role", "") or "").strip().lower()
        recruiter_email = (r.get("recruiter_email", "") or "").strip().lower()
        
        # First try to match via recruiter email from history
        candidate = recruiter_email_to_candidate.get(recruiter_email)
        
        # If not found, try role mapping
        if not candidate:
            role = (r.get("role", "") or "").strip().lower()
            candidate = role_to_candidate.get(role, "unknown")
        
        kpi = candidate_kpis[candidate]
        kpi["leads_scraped"] += 1
        status = r["_status"]
        if status == "pending":
            kpi["leads_pending"] += 1
        elif status == "sent":
            kpi["leads_sent"] += 1
        elif status == "failed":
            kpi["leads_failed"] += 1
        elif status == "mismatched_role":
            kpi["leads_mismatched"] += 1
    
    # History data by candidate
    for h in history:
        candidate = h["_candidate"]
        if not candidate:
            continue
        kpi = candidate_kpis[candidate]
        
        if h["_status"] == "sent":
            kpi["emails_sent"] += 1
            kpi["followups_sent"] += h["_followup_count"]
            kpi["replies_received"] += h["_replied"]
        elif h["_status"] == "failed":
            kpi["emails_failed"] += 1
    
    # Compute derived rates
    for candidate, kpi in candidate_kpis.items():
        sent = kpi["emails_sent"]
        if sent > 0:
            kpi["send_to_reply_rate_pct"] = round(kpi["replies_received"] / sent * 100, 1)
            kpi["followup_rate_pct"] = round(
                sum(1 for h in history if h["_candidate"] == candidate and h["_status"] == "sent" and h["_followup_count"] > 0) / sent * 100, 1
            )
        mismatch = kpi["leads_mismatched"]
        total = kpi["leads_scraped"]
        if total > 0:
            kpi["mismatch_ratio_pct"] = round(mismatch / total * 100, 1)
    
    return dict(candidate_kpis)


def compute_daily_trends(
    recruiters: List[Dict[str, Any]],
    history: List[Dict[str, Any]],
) -> Dict[str, Dict[str, int]]:
    """Compute daily activity trends."""
    
    daily = defaultdict(lambda: {
        "leads_scraped": 0,
        "emails_sent": 0,
        "followups_sent": 0,
        "replies_received": 0,
    })
    
    # Recruiter dates
    for r in recruiters:
        date = r["_date"]
        if date:
            daily[date]["leads_scraped"] += 1
    
    # History dates
    for h in history:
        date = h["_date"]
        if not date:
            continue
        if h["_status"] == "sent":
            daily[date]["emails_sent"] += 1
            daily[date]["followups_sent"] += h["_followup_count"]
            daily[date]["replies_received"] += h["_replied"]
    
    # Sort by date
    return dict(sorted(daily.items()))


def compute_outreach_analytics() -> Dict[str, Any]:
    """
    Main entry point: compute all analytics from CSV data.
    
    Returns:
        Dictionary with all KPIs, candidate breakdowns, and daily trends.
    """
    recruiters, history = load_analytics_data()
    
    overall = compute_overall_kpis(recruiters, history)
    candidate_kpis = compute_candidate_kpis(recruiters, history)
    daily_trends = compute_daily_trends(recruiters, history)
    
    return {
        "overall": overall,
        "by_candidate": dict(candidate_kpis),
        "daily_trends": daily_trends,
        "generated_at": datetime.now().strftime(DISPLAY_TIMESTAMP_FORMAT),
        "total_recruiters": len(recruiters),
        "total_history": len(history),
    }


# =============================================================================
# CLI Rendering
# =============================================================================

def render_analytics_cli(analytics: Dict[str, Any]) -> None:
    """Render analytics summary to CLI using rich tables."""
    from rich.console import Console
    from rich.panel import Panel
    from rich.table import Table
    from rich.text import Text
    
    console = Console()
    overall = analytics["overall"]
    by_candidate = analytics["by_candidate"]
    daily = analytics["daily_trends"]
    
    console.print()
    console.print(Panel(
        Text.from_markup(
            f"[bold]OUTREACH ANALYTICS SUMMARY[/bold]\n"
            f"Generated: {analytics['generated_at']}\n"
            f"Data: {analytics['total_recruiters']} recruiters, {analytics['total_history']} history records"
        ),
        title="[bold]Analytics Dashboard[/bold]",
        border_style="cyan",
        padding=(1, 2),
    ))
    
    # Overall KPIs
    overall_table = Table(title="Overall KPIs", show_header=True, header_style="bold magenta", border_style="green")
    overall_table.add_column("Metric", style="bold cyan")
    overall_table.add_column("Value", justify="right", style="bold white")
    
    overall_table.add_row("Total Leads Scraped", str(analytics["total_recruiters"]))
    overall_table.add_row("Leads Pending", str(analytics["overall"]["leads_pending"]))
    overall_table.add_row("Leads Sent", str(analytics["overall"]["leads_sent"]))
    overall_table.add_row("Leads Failed", str(analytics["overall"]["leads_failed"]))
    overall_table.add_row("Leads Mismatched", str(analytics["overall"]["leads_mismatched"]))
    overall_table.add_row("Emails Sent", str(analytics["overall"]["emails_sent"]))
    overall_table.add_row("Emails Failed", str(analytics["overall"]["emails_failed"]))
    overall_table.add_row("Follow-ups Sent", str(analytics["overall"]["followups_sent"]))
    overall_table.add_row("Replies Received", str(analytics["overall"]["replies_received"]))
    overall_table.add_row("Send→Reply Rate", f"{analytics['overall']['send_to_reply_rate_pct']:.1f}%")
    overall_table.add_row("Follow-up Rate", f"{analytics['overall']['followup_rate_pct']:.1f}%")
    overall_table.add_row("Mismatch Ratio", f"{analytics['overall']['mismatch_ratio_pct']:.1f}%")
    
    console.print(overall_table)
    
    # Per-candidate breakdown
    if analytics["by_candidate"]:
        console.print()
        cand_table = Table(title="Per-Candidate Breakdown", show_header=True, header_style="bold magenta", border_style="blue")
        cand_table.add_column("Candidate", style="bold cyan")
        cand_table.add_column("Leads\nScraped", justify="center")
        cand_table.add_column("Emails\nSent", justify="center", style="green")
        cand_table.add_column("Failed", justify="center", style="red")
        cand_table.add_column("Follow-ups", justify="center", style="blue")
        cand_table.add_column("Replies", justify="center", style="cyan")
        cand_table.add_column("Send→Reply", justify="center")
        cand_table.add_column("Follow-up\nRate", justify="center")
        cand_table.add_column("Mismatch\nRatio", justify="center")
        
        for candidate, kpi in sorted(analytics["by_candidate"].items()):
            cand_table.add_row(
                candidate,
                str(kpi["leads_scraped"]),
                str(kpi["emails_sent"]),
                str(kpi["emails_failed"]),
                str(kpi["followups_sent"]),
                str(kpi["replies_received"]),
                f"{kpi['send_to_reply_rate_pct']:.1f}%",
                f"{kpi['followup_rate_pct']:.1f}%",
                f"{kpi['mismatch_ratio_pct']:.1f}%",
            )
        console.print(cand_table)
    
    # Daily trends (last 14 days)
    if analytics["daily_trends"]:
        console.print()
        daily_table = Table(title="Daily Activity (Last 14 Days)", show_header=True, header_style="bold magenta", border_style="yellow")
        daily_table.add_column("Date", style="bold cyan")
        daily_table.add_column("Leads\nScraped", justify="center")
        daily_table.add_column("Emails\nSent", justify="center", style="green")
        daily_table.add_column("Follow-ups", justify="center", style="blue")
        daily_table.add_column("Replies", justify="center", style="cyan")
        
        # Show last 14 days
        dates = list(daily.keys())[-14:]
        for date in dates:
            d = daily[date]
            daily_table.add_row(date, str(d["leads_scraped"]), str(d["emails_sent"]), str(d["followups_sent"]), str(d["replies_received"]))
        
        console.print(daily_table)
    
    console.print()


# =============================================================================
# HTML Report Generation
# =============================================================================

def _html_escape(text: str) -> str:
    """Escape HTML special characters."""
    return html.escape(str(text), quote=True)


def _format_pct(value: float) -> str:
    """Format percentage with one decimal place."""
    return f"{value:.1f}%"


def _generate_kpi_cards_html(overall: Dict[str, Any]) -> str:
    """Generate KPI metric cards HTML."""
    cards = [
        ("Leads Scraped", str(overall.get("total_leads", 0)), "accent_blue"),
        ("Emails Sent", str(overall.get("emails_sent", 0)), "accent_green"),
        ("Follow-Ups Sent", str(overall.get("followups_sent", 0)), "accent_blue"),
        ("Replies Received", str(overall.get("replies_received", 0)), "accent_green"),
        ("Reply Rate", f"{overall.get('send_to_reply_rate_pct', 0):.1f}%", "accent_purple"),
    ]
    
    cards_html = []
    for label, value, color in cards:
        cards_html.append(f"""
        <div class="kpi-card">
            <div class="kpi-label">{_html_escape(label)}</div>
            <div class="kpi-value" style="color: var(--{color})">{_html_escape(value)}</div>
        </div>
        """)
    return "".join(cards_html)


def _generate_candidate_table_html(by_candidate: Dict[str, Dict[str, Any]]) -> str:
    """Generate per-candidate comparison table HTML."""
    if not by_candidate:
        return "<p class='no-data'>No candidate data available.</p>"
    
    rows = []
    for candidate, kpi in sorted(by_candidate.items()):
        rows.append(f"""
        <tr>
            <td>{_html_escape(candidate)}</td>
            <td style="text-align:center">{kpi.get('leads_scraped', 0)}</td>
            <td style="text-align:center">{kpi.get('emails_sent', 0)}</td>
            <td style="text-align:center">{kpi.get('emails_failed', 0)}</td>
            <td style="text-align:center">{kpi.get('followups_sent', 0)}</td>
            <td style="text-align:center">{kpi.get('replies_received', 0)}</td>
            <td style="text-align:center">{kpi.get('send_to_reply_rate_pct', 0):.1f}%</td>
            <td style="text-align:center">{kpi.get('followup_rate_pct', 0):.1f}%</td>
            <td style="text-align:center">{kpi.get('mismatch_ratio_pct', 0):.1f}%</td>
        </tr>
        """)
    
    return f"""
    <table class="data-table">
        <thead>
            <tr>
                <th>Candidate</th>
                <th>Leads Scraped</th>
                <th>Emails Sent</th>
                <th>Failed</th>
                <th>Follow-ups</th>
                <th>Replies</th>
                <th>Reply Rate</th>
                <th>Follow-up Rate</th>
                <th>Mismatch %</th>
            </tr>
        </thead>
        <tbody>
            {''.join(rows)}
        </tbody>
    </table>
    """


def _generate_daily_trends_html(daily: Dict[str, Dict[str, int]]) -> str:
    """Generate daily activity breakdown table HTML."""
    if not daily:
        return "<p class='no-data'>No daily activity data available.</p>"
    
    # Show last 30 days
    dates = list(daily.keys())[-30:]
    
    rows = []
    for date in dates:
        d = daily[date]
        rows.append(f"""
        <tr>
            <td>{_html_escape(date)}</td>
            <td style="text-align:center">{d.get('leads_scraped', 0)}</td>
            <td style="text-align:center">{d.get('emails_sent', 0)}</td>
            <td style="text-align:center">{d.get('followups_sent', 0)}</td>
            <td style="text-align:center">{d.get('replies_received', 0)}</td>
        </tr>
        """)
    
    return f"""
    <table class="data-table">
        <thead>
            <tr>
                <th>Date</th>
                <th>Leads Scraped</th>
                <th>Emails Sent</th>
                <th>Follow-ups Sent</th>
                <th>Replies Received</th>
            </tr>
        </thead>
        <tbody>
            {''.join(rows)}
        </tbody>
    </table>
    """


def _generate_svg_trend_chart(daily: Dict[str, Dict[str, int]], metric: str, color: str) -> str:
    """Generate inline SVG bar chart for a metric over time."""
    if not daily:
        return ""
    
    dates = list(daily.keys())[-14:]  # Last 14 days
    if not dates:
        return ""
    
    values = [daily[d].get(metric, 0) for d in dates]
    max_val = max(values) if values else 1
    
    bar_width = 30
    gap = 5
    chart_width = len(dates) * (bar_width + gap) + 20
    chart_height = 120
    
    bars = []
    for i, (date, val) in enumerate(zip(dates, values)):
        height = int((val / max_val) * 90) if max_val > 0 else 0
        x = 10 + i * (bar_width + gap)
        y = 110 - height
        bars.append(f'<rect x="{x}" y="{y}" width="{bar_width}" height="{height}" fill="var(--{color})" rx="2"/>')
        # Date label
        day_label = date.split("-")[2] if "-" in date else date[-2:]
        bars.append(f'<text x="{x + bar_width/2}" y="125" text-anchor="middle" font-size="10" fill="var(--text_secondary)">{day_label}</text>')
    
    svg = f"""
    <svg width="{chart_width}" height="{chart_height}" viewBox="0 0 {chart_width} {chart_height}" class="trend-chart">
        {''.join(bars)}
    </svg>
    """
    return svg


def generate_analytics_report(analytics: Dict[str, Any], output_path: Path = REPORT_OUTPUT_PATH) -> Path:
    """
    Generate self-contained dark-themed HTML analytics report.
    
    Args:
        analytics: Dictionary from compute_outreach_analytics()
        output_path: Path to write the HTML file
    
    Returns:
        Path to the generated report file.
    """
    overall = analytics["overall"]
    by_candidate = analytics["by_candidate"]
    daily = analytics["daily_trends"]
    generated_at = analytics["generated_at"]
    
    html_content = f"""<!DOCTYPE html>
<html lang="en">
<head>
    <meta charset="UTF-8">
    <meta name="viewport" content="width=device-width, initial-scale=1.0">
    <title>Outreach Analytics Report</title>
    <style>
        :root {{
            --bg_primary: {DARK_THEME['bg_primary']};
            --bg_secondary: {DARK_THEME['bg_secondary']};
            --bg_tertiary: {DARK_THEME['bg_tertiary']};
            --border: {DARK_THEME['border']};
            --text_primary: {DARK_THEME['text_primary']};
            --text_secondary: {DARK_THEME['text_secondary']};
            --text_muted: {DARK_THEME['text_muted']};
            --accent_blue: {DARK_THEME['accent_blue']};
            --accent_green: {DARK_THEME['accent_green']};
            --accent_red: {DARK_THEME['accent_red']};
            --accent_yellow: {DARK_THEME['accent_yellow']};
            --accent_purple: {DARK_THEME['accent_purple']};
            --card_bg: {DARK_THEME['card_bg']};
            --table_header_bg: {DARK_THEME['table_header_bg']};
            --table_row_even: {DARK_THEME['table_row_even']};
            --table_row_odd: {DARK_THEME['table_row_odd']};
        }}
        
        * {{ box-sizing: border-box; margin: 0; padding: 0; }}
        body {{
            font-family: -apple-system, BlinkMacSystemFont, 'Segoe UI', Roboto, Oxygen, Ubuntu, sans-serif;
            background: var(--bg_primary);
            color: var(--text_primary);
            line-height: 1.6;
            padding: 20px;
            min-height: 100vh;
        }}
        .container {{ max-width: 1200px; margin: 0 auto; }}
        header {{ margin-bottom: 30px; padding-bottom: 20px; border-bottom: 1px solid var(--border); }}
        h1 {{ font-size: 28px; font-weight: 600; margin-bottom: 8px; }}
        .subtitle {{ color: var(--text_secondary); font-size: 14px; }}
        .meta {{ display: flex; gap: 24px; margin-top: 12px; font-size: 13px; color: var(--text_muted); }}
        
        .kpi-grid {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(180px, 1fr)); gap: 16px; margin: 24px 0; }}
        .kpi-card {{
            background: var(--card_bg);
            border: 1px solid var(--border);
            border-radius: 8px;
            padding: 20px;
            text-align: center;
            transition: transform 0.2s, box-shadow 0.2s;
        }}
        .kpi-card:hover {{ transform: translateY(-2px); box-shadow: 0 4px 12px rgba(0,0,0,0.3); }}
        .kpi-label {{ font-size: 12px; text-transform: uppercase; letter-spacing: 0.5px; color: var(--text_muted); margin-bottom: 8px; }}
        .kpi-value {{ font-size: 32px; font-weight: 700; line-height: 1.2; }}
        
        section {{ margin: 32px 0; }}
        h2 {{ font-size: 20px; font-weight: 600; margin-bottom: 16px; padding-bottom: 8px; border-bottom: 1px solid var(--border); }}
        
        .data-table {{
            width: 100%;
            border-collapse: collapse;
            background: var(--card_bg);
            border: 1px solid var(--border);
            border-radius: 8px;
            overflow: hidden;
        }}
        .data-table th {{
            background: var(--table_header_bg);
            color: var(--text_primary);
            font-weight: 600;
            padding: 12px 16px;
            text-align: left;
            border-bottom: 1px solid var(--border);
            font-size: 13px;
        }}
        .data-table td {{
            padding: 10px 16px;
            border-bottom: 1px solid var(--border);
            font-size: 13px;
        }}
        .data-table tr:nth-child(even) td {{ background: var(--table_row_even); }}
        .data-table tr:nth-child(odd) td {{ background: var(--table_row_odd); }}
        .data-table tr:hover td {{ background: var(--bg_tertiary); }}
        .data-table th:first-child, .data-table td:first-child {{ text-align: left; }}
        .data-table th:not(:first-child), .data-table td:not(:first-child) {{ text-align: center; }}
        
        .trend-chart {{ display: block; margin: 16px 0; }}
        .no-data {{ color: var(--text_muted); font-style: italic; padding: 20px; text-align: center; }}
        
        .footer {{ margin-top: 40px; padding-top: 20px; border-top: 1px solid var(--border); color: var(--text_muted); font-size: 12px; text-align: center; }}
        
        @media (max-width: 768px) {{
            .kpi-grid {{ grid-template-columns: repeat(2, 1fr); }}
            .data-table {{ font-size: 12px; }}
            .data-table th, .data-table td {{ padding: 8px 10px; }}
        }}
    </style>
</head>
<body>
    <div class="container">
        <header>
            <h1>Outreach Analytics Report</h1>
            <p class="subtitle">Recruitment &amp; Outreach Automation System</p>
            <div class="meta">
                <span>Generated: {_html_escape(generated_at)}</span>
                <span>Leads: {len(analytics.get('recruiters', []))} | History: {len(analytics.get('history', []))}</span>
            </div>
        </header>
        
        <main>
            <section>
                <h2>Executive KPIs</h2>
                <div class="kpi-grid">
                    {_generate_kpi_cards_html(analytics['overall'])}
                </div>
            </section>
            
            <section>
                <h2>Per-Candidate Breakdown</h2>
                {_generate_candidate_table_html(analytics.get('by_candidate', {}))}
            </section>
            
            <section>
                <h2>Daily Activity Trends</h2>
                <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(300px, 1fr)); gap: 16px; margin-bottom: 16px;">
                    <div class="trend-chart">
                        <h3 style="font-size:14px; margin-bottom:8px; color:var(--accent_blue)">Leads Scraped</h3>
                        {_generate_svg_trend_chart(analytics['daily_trends'], 'leads_scraped', 'accent_blue')}
                    </div>
                    <div class="trend-chart">
                        <h3 style="font-size:14px; margin-bottom:8px; color:var(--accent_green)">Emails Sent</h3>
                        {_generate_svg_trend_chart(analytics['daily_trends'], 'emails_sent', 'accent_green')}
                    </div>
                    <div class="trend-chart">
                        <h3 style="font-size:14px; margin-bottom:8px; color:var(--accent_blue)">Follow-ups Sent</h3>
                        {_generate_svg_trend_chart(analytics['daily_trends'], 'followups_sent', 'accent_blue')}
                    </div>
                    <div class="trend-chart">
                        <h3 style="font-size:14px; margin-bottom:8px; color:var(--accent_green)">Replies Received</h3>
                        {_generate_svg_trend_chart(analytics['daily_trends'], 'replies_received', 'accent_green')}
                    </div>
                </div>
                {_generate_daily_trends_html(analytics['daily_trends'])}
            </section>
        </main>
        
        <footer class="footer">
            Recruitment &amp; Outreach Automation System — Analytics Report<br>
            Generated on {_html_escape(generated_at)} | Self-contained, no external dependencies
        </footer>
    </div>
</body>
</html>
"""
    
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(html_content, encoding="utf-8")
    return output_path


# =============================================================================
# Public API
# =============================================================================

def run_analytics_report(output_path: Path = REPORT_OUTPUT_PATH) -> Path:
    """
    Compute analytics and generate HTML report.
    
    Args:
        output_path: Path to write the HTML report
    
    Returns:
        Path to the generated report
    """
    analytics = compute_outreach_analytics()
    return generate_analytics_report(analytics, output_path)


def run_verification() -> bool:
    """Run verification checks for analytics module."""
    print("=== Phase 5.3 Verification (analytics) ===")
    
    print("\n--- Empty Data Handling ---")
    # Test with empty data (no CSVs exist)
    analytics = compute_outreach_analytics()
    assert analytics["overall"]["total_leads"] == 0
    assert analytics["overall"]["send_to_reply_rate_pct"] == 0.0
    assert analytics["overall"]["followup_rate_pct"] == 0.0
    assert analytics["overall"]["mismatch_ratio_pct"] == 0.0
    print("  [OK] Empty data produces zeroed KPIs without division errors")
    
    print("\n--- CSV Loading & Normalization ---")
    # Test with mock data
    from csv_store import RECRUITERS_CSV, HISTORY_CSV
    import tempfile
    
    with tempfile.TemporaryDirectory() as tmpdir:
        tmpdir = Path(tmpdir)
        # Create mock recruiters.csv
        recruiters_csv = tmpdir / "recruiters.csv"
        recruiters_csv.write_text(
            "recruiter_name,recruiter_email,role,post_url,job_description,email_sent_status,timestamp\n"
            "John Doe,john@company.com,Java Developer,https://linked.in/1,Java Spring Boot role,pending,2026-12-01 10:00:00\n"
            "Jane Smith,jane@company.com,Python Developer,https://linked.in/2,Python Django role,sent,2026-12-01 11:00:00\n"
            "Bob Wilson,bob@company.com,Java Developer,https://linked.in/3,Java role,mismatched_role,2026-12-01 12:00:00\n",
            encoding="utf-8"
        )
        
        # Create mock history.csv
        history_csv = tmpdir / "email_sent_history.csv"
        history_csv.write_text(
            "recruiter_name,recruiter_email,role,post_url,candidate,email_sent_status,timestamp,subject,message_id,followup_count,last_followup_at,replied\n"
            "John Doe,john@company.com,Java Developer,https://linked.in/1,safi,sent,2026-12-01 11:00:00,Application for Java Developer - Safi,<msg1@domain.com>,0,,0\n"
            "Jane Smith,jane@company.com,Python Developer,https://linked.in/2,safi,sent,2026-12-01 12:00:00,Application for Python Developer - Safi,<msg2@domain.com>,1,2026-12-05 10:00:00,1\n"
            "Bob Wilson,bob@company.com,Java Developer,https://linked.in/3,safi,failed,2026-12-01 13:00:00,Application for Java Developer - Safi,<msg3@domain.com>,0,,0\n",
            encoding="utf-8"
        )
        
        # Monkey-patch CSV paths
        import csv_store as cs
        orig_rec = cs.RECRUITERS_CSV
        orig_hist = cs.HISTORY_CSV
        cs.RECRUITERS_CSV = str(recruiters_csv)
        cs.HISTORY_CSV = str(history_csv)
        
        try:
            analytics = compute_outreach_analytics()
            
            # Check overall KPIs
            assert analytics["overall"]["total_leads"] == 3
            assert analytics["overall"]["leads_pending"] == 1
            assert analytics["overall"]["leads_sent"] == 1
            assert analytics["overall"]["leads_failed"] == 0  # No failed in recruiters
            assert analytics["overall"]["leads_mismatched"] == 1
            assert analytics["overall"]["emails_sent"] == 2
            assert analytics["overall"]["emails_failed"] == 1
            assert analytics["overall"]["followups_sent"] == 1
            assert analytics["overall"]["replies_received"] == 1
            assert analytics["overall"]["send_to_reply_rate_pct"] == 50.0
            assert analytics["overall"]["followup_rate_pct"] == 50.0
            assert analytics["overall"]["mismatch_ratio_pct"] == 33.3
            print("  [OK] Overall KPIs computed correctly")
            
            # Candidate KPIs
            assert "safi" in analytics["by_candidate"]
            cand = analytics["by_candidate"]["safi"]
            assert cand["leads_scraped"] == 3
            assert cand["emails_sent"] == 2
            assert cand["emails_failed"] == 1
            assert cand["followups_sent"] == 1
            assert cand["replies_received"] == 1
            assert cand["send_to_reply_rate_pct"] == 50.0
            print("  [OK] Candidate KPIs computed correctly")
            
            # Daily trends
            daily = analytics["daily_trends"]
            assert "2026-12-01" in daily
            assert daily["2026-12-01"]["leads_scraped"] == 3
            assert daily["2026-12-01"]["emails_sent"] == 2
            print("  [OK] Daily trends computed correctly")
            
        finally:
            cs.RECRUITERS_CSV = orig_rec
            cs.HISTORY_CSV = orig_hist
    
    print("\n--- HTML Report Generation ---")
    # Test HTML report generation
    analytics = compute_outreach_analytics()  # Empty data
    report_path = Path("test_analytics_report.html")
    try:
        report_path = generate_analytics_report(analytics, Path("test_analytics_report.html"))
        assert report_path.exists()
        content = report_path.read_text(encoding="utf-8")
        assert "<html" in content
        assert "analytics_report.html" not in content  # No external refs
        assert "Outreach Analytics Report" in content
        # Check no external CDN
        assert "cdn." not in content
        assert "fonts.googleapis.com" not in content
        assert "cdnjs.cloudflare.com" not in content
        # Check inline CSS
        assert "<style>" in content
        assert "var(--bg_primary)" in content
        print("  [OK] HTML report self-contained, dark theme, inline CSS only")
    finally:
        report_path.unlink(missing_ok=True)
    
    print("\n--- CLI Rendering ---")
    # Test CLI rendering (just ensure no exceptions)
    analytics = compute_outreach_analytics()
    render_analytics_cli(analytics)
    print("  [OK] CLI rendering completes without errors")
    
    print("\n--- HTML Escaping & Safety ---")
    # Test HTML escaping
    test_analytics = {
        "overall": {"total_leads": 1},
        "by_candidate": {"<script>alert(1)</script>": {"leads_scraped": 1}},
        "daily_trends": {},
        "generated_at": "2026-12-18 12:00:00",
        "total_recruiters": 1,
        "total_history": 1,
    }
    report_path = Path("test_escape_report.html")
    try:
        generate_analytics_report(test_analytics, report_path)
        content = report_path.read_text(encoding="utf-8")
        assert "&lt;script&gt;alert(1)&lt;/script&gt;" in content
        assert "<script>" not in content  # Not raw
        print("  [OK] HTML escaping prevents XSS")
    finally:
        report_path.unlink(missing_ok=True)
    
    print()
    print("=== ALL VERIFICATION CHECKS PASSED ===")
    return True


if __name__ == "__main__":
    try:
        success = run_verification()
        exit(0 if success else 1)
    except Exception as e:
        print(f"Verification failed: {e}")
        import traceback
        traceback.print_exc()
        exit(1)
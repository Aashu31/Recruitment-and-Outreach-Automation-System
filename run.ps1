<#
.SYNOPSIS
    Recruitment and Outreach Automation System - Windows Launch Helper
    Activates virtual environment and launches main.py with proper error handling.

.DESCRIPTION
    This script provides a convenient way to launch the application on Windows.
    It ensures the virtual environment is activated and runs python main.py.

.NOTES
    Run from the repository root. Run setup.ps1 first if .venv doesn't exist.
#>

param(
    [string[]]$Args
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location $scriptDir

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  Recruitment & Outreach Automation - Launcher" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# Check for .venv
$venvPath = Join-Path $scriptDir ".venv"
$activateScript = Join-Path $venvPath "Scripts\Activate.ps1"

if (-not (Test-Path $activateScript)) {
    Write-Error "Virtual environment not found at .venv"
    Write-Host "Run .\setup.ps1 first to create the environment." -ForegroundColor Yellow
    exit 1
}

# Activate virtual environment
. $activateScript
Write-Host "Activated .venv" -ForegroundColor Green

# Check for .env
$envFile = Join-Path $scriptDir ".env"
if (-not (Test-Path $envFile)) {
    Write-Warning ".env not found. Copy .env.example to .env and fill in credentials."
    Write-Host "Run .\setup.ps1 to create .env from template." -ForegroundColor Yellow
}

# Check for session.json (LinkedIn auth)
$sessionFile = Join-Path $scriptDir "session.json"
if (-not (Test-Path $sessionFile)) {
    Write-Host "Note: session.json not found. First run will need Option 2 (LinkedIn login)." -ForegroundColor Yellow
}

# Launch main.py
Write-Host "Launching main.py..." -ForegroundColor Cyan
Write-Host ""

try {
    python main.py @Args
} catch {
    Write-Error "Application exited with error: $_"
    exit 1
}

Write-Host ""
Write-Host "Application exited." -ForegroundColor Cyan
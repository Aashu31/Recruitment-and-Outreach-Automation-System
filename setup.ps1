<#
.SYNOPSIS
    Recruitment and Outreach Automation System - Windows Setup Helper
    Checks prerequisites, creates virtual environment, installs dependencies,
    and prepares the runtime environment.

.DESCRIPTION
    This script automates the one-time setup for the Recruitment and Outreach
    Automation System on Windows. It validates Python 3.10+, creates a virtual
    environment, installs pinned dependencies from requirements.txt, installs
    Playwright Chromium, and ensures required directories exist.

.NOTES
    Run from the repository root (where requirements.txt lives).
    Requires: Windows 10/11, Python 3.10+, licensed MS Word (for docx2pdf).
#>

param(
    [switch]$SkipPlaywright,
    [switch]$SkipVenv,
    [switch]$ForceRecreate
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Definition
Set-Location $scriptDir

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  Recruitment & Outreach Automation - Windows Setup Helper" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

# ------------------------------------------------------------
# 1. Check Python 3.10+ availability
# ------------------------------------------------------------
Write-Host "[1/7] Checking Python version..." -ForegroundColor Yellow
try {
    $pythonVersion = python --version 2>&1
    if ($LASTEXITCODE -ne 0) {
        throw "python command not found"
    }
    Write-Host "    Found: $pythonVersion" -ForegroundColor Green
    
    # Parse version
    if ($pythonVersion -match 'Python (\d+)\.(\d+)') {
        $major = [int]$matches[1]
        $minor = [int]$matches[2]
        if ($major -lt 3 -or ($major -eq 3 -and $minor -lt 10)) {
            Write-Error "Python 3.10+ required. Found: $pythonVersion"
            exit 1
        }
        Write-Host "    Version check passed (3.10+)" -ForegroundColor Green
    }
} catch {
    Write-Error "Python not found in PATH. Install Python 3.10+ from https://python.org"
    exit 1
}

# ------------------------------------------------------------
# 2. Check for licensed MS Word (required for docx2pdf COM)
# ------------------------------------------------------------
Write-Host "[2/7] Checking for Microsoft Word..." -ForegroundColor Yellow
try {
    $wordPath = (Get-ItemProperty "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE" -ErrorAction SilentlyContinue).'(Default)'
    if (-not $wordPath -or -not (Test-Path $wordPath)) {
        $wordPath = (Get-ItemProperty "HKCU:\SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\WINWORD.EXE" -ErrorAction SilentlyContinue).'(Default)'
    }
    if ($wordPath -and (Test-Path $wordPath)) {
        Write-Host "    Found: $wordPath" -ForegroundColor Green
    } else {
        Write-Warning "    Microsoft Word not detected in registry. docx2pdf requires licensed MS Word."
        Write-Warning "    PDF compilation will fail without it."
    }
} catch {
    Write-Warning "    Could not verify MS Word installation. docx2pdf may fail."
}

# ------------------------------------------------------------
# 3. Create/activate virtual environment
# ------------------------------------------------------------
Write-Host "[3/7] Setting up virtual environment (.venv)..." -ForegroundColor Yellow
$venvPath = Join-Path $scriptDir ".venv"

if ($ForceRecreate -and (Test-Path $venvPath)) {
    Write-Host "    Removing existing .venv (--ForceRecreate)..." -ForegroundColor Yellow
    Remove-Item $venvPath -Recurse -Force
}

if (-not $SkipVenv) {
    if (-not (Test-Path $venvPath)) {
        Write-Host "    Creating .venv..." -ForegroundColor Yellow
        python -m venv .venv
        Write-Host "    Created .venv" -ForegroundColor Green
    } else {
        Write-Host "    .venv already exists" -ForegroundColor Green
    }
    
    # Activate for subsequent commands
    $activateScript = Join-Path $venvPath "Scripts\Activate.ps1"
    if (Test-Path $activateScript) {
        . $activateScript
        Write-Host "    Activated .venv" -ForegroundColor Green
    } else {
        Write-Error "Failed to find activation script at $activateScript"
        exit 1
    }
} else {
    Write-Host "    Skipping venv creation (--SkipVenv)" -ForegroundColor Yellow
}

# ------------------------------------------------------------
# 4. Upgrade pip and install dependencies
# ------------------------------------------------------------
Write-Host "[4/7] Installing Python dependencies..." -ForegroundColor Yellow
python -m pip install --upgrade pip --quiet
Write-Host "    pip upgraded" -ForegroundColor Green

if (Test-Path "requirements.txt") {
    Write-Host "    Installing from requirements.txt..." -ForegroundColor Yellow
    python -m pip install -r requirements.txt
    Write-Host "    Dependencies installed" -ForegroundColor Green
} else {
    Write-Error "requirements.txt not found in $scriptDir"
    exit 1
}

# ------------------------------------------------------------
# 5. Install Playwright Chromium
# ------------------------------------------------------------
Write-Host "[5/7] Installing Playwright Chromium..." -ForegroundColor Yellow
if (-not $SkipPlaywright) {
    try {
        playwright install chromium
        Write-Host "    Playwright Chromium installed" -ForegroundColor Green
    } catch {
        Write-Error "Playwright install failed. Run manually: playwright install chromium"
        exit 1
    }
} else {
    Write-Host "    Skipping Playwright install (--SkipPlaywright)" -ForegroundColor Yellow
}

# ------------------------------------------------------------
# 6. Ensure required directories exist
# ------------------------------------------------------------
Write-Host "[6/7] Ensuring required directories exist..." -ForegroundColor Yellow
$dirs = @("clients", "scratch", "docs")
foreach ($dir in $dirs) {
    $dirPath = Join-Path $scriptDir $dir
    if (-not (Test-Path $dirPath)) {
        New-Item -ItemType Directory -Path $dirPath | Out-Null
        Write-Host "    Created: $dir" -ForegroundColor Green
    } else {
        Write-Host "    Exists: $dir" -ForegroundColor Green
    }
}

# ------------------------------------------------------------
# 7. Copy .env.example -> .env if .env doesn't exist
# ------------------------------------------------------------
Write-Host "[7/7] Checking .env configuration..." -ForegroundColor Yellow
$envExample = Join-Path $scriptDir ".env.example"
$envFile = Join-Path $scriptDir ".env"

if (Test-Path $envFile) {
    Write-Host "    .env already exists - preserving (never overwrites secrets)" -ForegroundColor Green
} elseif (Test-Path $envExample) {
    Copy-Item $envExample $envFile
    Write-Host "    Created .env from .env.example - EDIT IT NOW with your credentials" -ForegroundColor Yellow
} else {
    Write-Warning "    No .env.example found. Create .env manually with required variables:"
    Write-Warning "    LINKEDIN_EMAIL, LINKEDIN_PASSWORD, GMAIL_EMAIL, GMAIL_APP_PASSWORD, GEMINI_API_KEY, OPENROUTER_API_KEY, GROQ_API_KEY"
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  Setup Complete!" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Next steps:" -ForegroundColor White
Write-Host "  1. Edit .env with your credentials (never commit .env)" -ForegroundColor White
Write-Host "  2. Place candidate resume(s) in clients/ (e.g., clients/safi_resume.docx)" -ForegroundColor White
Write-Host "  3. Run: .\run.ps1  (or: python main.py)" -ForegroundColor White
Write-Host "  4. Select Option 2 for first-time LinkedIn login (2FA/CAPTCHA)" -ForegroundColor White
Write-Host ""
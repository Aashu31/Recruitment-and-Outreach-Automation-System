@echo off
REM Recruitment and Outreach Automation System - Windows Batch Launcher
REM Activates virtual environment and launches main.py

echo ============================================================
echo   Recruitment ^& Outreach Automation - Launcher (batch)
echo ============================================================
echo.

set SCRIPT_DIR=%~dp0
cd /d "%SCRIPT_DIR%"

REM Check for .venv
if not exist ".venv\Scripts\activate.bat" (
    echo ERROR: Virtual environment not found at .venv
    echo Run .\setup.ps1 first to create the environment.
    exit /b 1
)

REM Activate virtual environment
call .venv\Scripts\activate.bat
echo Activated .venv

REM Check for .env
if not exist ".env" (
    echo WARNING: .env not found. Copy .env.example to .env and fill in credentials.
    echo Run .\setup.ps1 to create .env from template.
)

REM Check for session.json (LinkedIn auth)
if not exist "session.json" (
    echo Note: session.json not found. First run will need Option 2 (LinkedIn login).
)

REM Launch main.py
echo Launching main.py...
echo.

python main.py %*

echo.
echo Application exited.
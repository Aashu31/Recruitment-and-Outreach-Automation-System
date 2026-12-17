"""
Environment Loader & Validation Module
Recruitment and Outreach Automation System
Loads .env, applies defaults, validates required variables.
Never prints secret values to stdout or logs.
"""

import os
from pathlib import Path
from typing import Dict, List, Tuple
from dotenv import load_dotenv


# Required variables for core functionality
REQUIRED_VARIABLES = [
    "GMAIL_EMAIL",
    "GMAIL_APP_PASSWORD",
    "GEMINI_API_KEY",
]

# Variables needed for LinkedIn login/scraping (required for Option 2 and scraping)
LINKEDIN_VARIABLES = [
    "LINKEDIN_EMAIL",
    "LINKEDIN_PASSWORD",
]

# Fallback provider keys (optional — only needed if primary/secondary fall back)
FALLBACK_VARIABLES = [
    "OPENROUTER_API_KEY",
    "GROQ_API_KEY",
]

# Model variables with locked defaults
MODEL_DEFAULTS = {
    "GEMINI_MODEL": "gemini-2.0-flash",
    "GROQ_MODEL": "llama-3.3-70b-versatile",
    "OPENROUTER_MODEL": "meta-llama/llama-3.3-70b-instruct:free",
}

ALL_VARIABLES = REQUIRED_VARIABLES + LINKEDIN_VARIABLES + FALLBACK_VARIABLES + list(MODEL_DEFAULTS.keys())


def load_env(env_path: str = None) -> None:
    """
    Load .env from project root (or explicit path).
    Does NOT override already-set process environment variables.
    """
    if env_path is None:
        env_path = Path(__file__).parent / ".env"
    load_dotenv(env_path, override=False)


def _is_set(key: str) -> bool:
    """True only when the variable exists and has non-whitespace content."""
    value = os.getenv(key)
    return bool(value and value.strip())


def get_env(key: str, default: str = None) -> str:
    """Get environment variable with optional default. Never logs the value."""
    value = os.getenv(key)
    return default if value is None or not value.strip() else value


def apply_model_defaults() -> Dict[str, str]:
    """Apply locked model defaults for any missing model variables. Returns applied defaults."""
    applied = {}
    for key, default in MODEL_DEFAULTS.items():
        if not _is_set(key):
            os.environ[key] = default
            applied[key] = default
    return applied


def validate_environment(require_linkedin: bool = True) -> Tuple[List[str], List[str]]:
    """
    Validate required environment variables.
    Returns (missing_required, warnings).
    - missing_required: variables that MUST be set before pipeline execution.
    - warnings: variables that are optional but recommended (e.g., fallback keys).
    Never prints or returns actual secret values.
    """
    missing_required = []
    warnings = []

    # Core required
    for var in REQUIRED_VARIABLES:
        if not _is_set(var):
            missing_required.append(var)

    # LinkedIn credentials (required for login & scraping)
    if require_linkedin:
        for var in LINKEDIN_VARIABLES:
            if not _is_set(var):
                missing_required.append(var)

    # Fallback keys (optional but recommended)
    for var in FALLBACK_VARIABLES:
        if not _is_set(var):
            warnings.append(f"{var} not set — fallback provider unavailable")

    # Model defaults already applied by apply_model_defaults()
    # No warning needed if model vars use defaults.

    return missing_required, warnings


def get_config_summary() -> Dict[str, str]:
    """
    Return a safe summary of loaded configuration for logging/debugging.
    Shows variable NAMES and whether they're set; NEVER values.
    """
    summary = {}
    for var in ALL_VARIABLES:
        summary[var] = "set" if _is_set(var) else "missing"
    return summary


def ensure_environment(require_linkedin: bool = True) -> Dict[str, str]:
    """
    Main entry point: load .env, apply defaults, validate.
    Returns config summary.
    Raises RuntimeError with clear message if required variables missing.
    """
    load_env()
    applied = apply_model_defaults()
    missing, warnings = validate_environment(require_linkedin=require_linkedin)

    if missing:
        raise RuntimeError(
            "Missing required environment variables: "
            + ", ".join(missing)
            + ". Copy .env.example to .env and fill in the values."
        )

    if warnings:
        # Log warnings without values
        for w in warnings:
            print(f"[ENV WARNING] {w}")

    return get_config_summary()


if __name__ == "__main__":
    # CLI test: python env_loader.py
    try:
        summary = ensure_environment()
        print("Environment validation passed:")
        for k, v in summary.items():
            print(f"  {k}: {v}")
    except RuntimeError as e:
        print(f"Environment validation failed: {e}")
        exit(1)
"""Central settings for NEXORA AI. Change values here, not inside the code."""
from pathlib import Path

BASE_DIR = Path(__file__).resolve().parent
UPLOAD_DIR = BASE_DIR / "uploads"      # files the user uploads
OUTPUT_DIR = BASE_DIR / "outputs"      # cleaned workbooks we generate

ALLOWED_EXTENSIONS = {".xlsx", ".csv"}
MAX_UPLOAD_MB = 10

# Column names ending in one of these words are treated as identifiers
# (order_id, phone, pincode...). We keep them as text and never add them up.
ID_HINTS = ("id", "no", "number", "phone", "mobile", "pin", "pincode", "zip", "code")

# Column names containing one of these words are treated as dates.
DATE_HINTS = ("date", "dob", "time", "created", "joined")

# Text columns we leave exactly as typed (no Title Case).
FREE_TEXT_HINTS = ("description", "notes", "note", "comment", "remarks", "address")

# --------------------------------------------------------------------------- #
# Phase 2 - AI agent settings
# --------------------------------------------------------------------------- #
import os

try:  # optional: lets you keep the key in a local ".env" file instead of typing it each time
    from dotenv import load_dotenv
    load_dotenv(BASE_DIR / ".env")   # real environment variables always win over .env
except ImportError:
    pass

DEFAULT_MODEL = "claude-haiku-5-5"   # small and cheap; planning needs very little
AGENT_TIMEOUT_SECONDS = 30
MAX_INSTRUCTION_CHARS = 500
MAX_PLAN_OPERATIONS = 8


def get_api_key():
    """The key lives ONLY in the ANTHROPIC_API_KEY environment variable - never in code or files we ship."""
    return os.environ.get("ANTHROPIC_API_KEY", "").strip()


def get_model():
    return os.environ.get("NEXORA_MODEL", "").strip() or DEFAULT_MODEL


def force_mock():
    """Set NEXORA_FORCE_MOCK=1 to use the built-in planner even if a key exists (demos, tests)."""
    return os.environ.get("NEXORA_FORCE_MOCK", "").strip().lower() in ("1", "true", "yes")

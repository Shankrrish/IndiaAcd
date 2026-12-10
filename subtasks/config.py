"""
Configuration module for IndiaAcdBot.
Resolves frozen vs script paths, loads config.txt and .env settings, and sets portal constants.
"""
import os
import sys

from dotenv import load_dotenv

if getattr(sys, "frozen", False):
    BASE_DIR = os.path.dirname(sys.executable)
else:
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

LOGS_DIR = os.path.join(BASE_DIR, "Logs")
SESSIONS_DIR = os.path.join(BASE_DIR, "sessions")
SCREENSHOTS_DIR = os.path.join(BASE_DIR, "screenshots")

for _folder in (LOGS_DIR, SESSIONS_DIR, SCREENSHOTS_DIR):
    os.makedirs(_folder, exist_ok=True)

CONFIG_TXT_PATH = os.path.join(BASE_DIR, "config.txt")
if os.path.exists(CONFIG_TXT_PATH):
    load_dotenv(CONFIG_TXT_PATH, override=False)

ENV_PATH = os.path.join(BASE_DIR, ".env")
if os.path.exists(ENV_PATH):
    load_dotenv(ENV_PATH, override=True)


def _as_bool(value: str, default: bool = False) -> bool:
    if value is None:
        return default
    return str(value).strip().lower() in ("true", "1", "yes", "on")


DEFAULT_EXCEL_PATH = os.getenv("EXCEL_INPUT_PATH", "").strip() or os.path.join(BASE_DIR, "UserInput.xlsx")
CHROMEDRIVER_PATH = os.getenv("CHROMEDRIVER_PATH", "").strip()
DEFAULT_HEADLESS = os.getenv("MODE", "visible").strip().lower() in ("background", "headless", "true", "1")
DEFAULT_IGNORE_COMPLETION = _as_bool(os.getenv("IGNORE_COMPLETION", "false"), default=False)

BASE_URL = (os.getenv("INDIAACD_BASE_URL", "https://iiiindia.in").strip() or "https://iiiindia.in").rstrip("/")
LOGIN_URL = f"{BASE_URL}/login/index.php"
LOGOUT_URL = f"{BASE_URL}/login/logout.php"
DASHBOARD_URL = f"{BASE_URL}/my"

DEFAULT_PAGE_TIMEOUT = int(os.getenv("DEFAULT_PAGE_TIMEOUT", "30") or "30")
DEFAULT_IMPLICIT_WAIT = int(os.getenv("DEFAULT_IMPLICIT_WAIT", "5") or "5")
REFRESH_INTERVAL_SECONDS = int(os.getenv("REFRESH_INTERVAL_SECONDS", "120") or "120")
LOOP_POLL_SECONDS = int(os.getenv("LOOP_POLL_SECONDS", "10") or "10")
MAX_LOGIN_RETRIES = int(os.getenv("MAX_LOGIN_RETRIES", "3") or "3")
RETRY_DELAY_SECONDS = int(os.getenv("RETRY_DELAY_SECONDS", "15") or "15")
MAX_CONCURRENT_SESSIONS = int(os.getenv("MAX_CONCURRENT_SESSIONS", "10") or "10")

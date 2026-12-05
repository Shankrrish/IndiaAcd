"""
Configuration module for IndiaAcdBot.
Resolves frozen vs script paths, loads .env settings, and sets portal constants.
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

load_dotenv(os.path.join(BASE_DIR, ".env"))

DEFAULT_EXCEL_PATH = os.getenv("EXCEL_INPUT_PATH") or os.path.join(BASE_DIR, "UserInput.xlsx")

BASE_URL = os.getenv("INDIAACD_BASE_URL", "https://iiiindia.in").rstrip("/")
LOGIN_URL = f"{BASE_URL}/login/index.php"
DASHBOARD_URL = f"{BASE_URL}/my"

DEFAULT_PAGE_TIMEOUT = int(os.getenv("DEFAULT_PAGE_TIMEOUT", "30"))
DEFAULT_IMPLICIT_WAIT = int(os.getenv("DEFAULT_IMPLICIT_WAIT", "5"))
REFRESH_INTERVAL_SECONDS = int(os.getenv("REFRESH_INTERVAL_SECONDS", "120"))
LOOP_POLL_SECONDS = int(os.getenv("LOOP_POLL_SECONDS", "10"))
MAX_LOGIN_RETRIES = int(os.getenv("MAX_LOGIN_RETRIES", "3"))
RETRY_DELAY_SECONDS = int(os.getenv("RETRY_DELAY_SECONDS", "15"))
MAX_CONCURRENT_SESSIONS = int(os.getenv("MAX_CONCURRENT_SESSIONS", "10"))

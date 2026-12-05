"""
IndiaAcdBot - Lightweight III India Academy Timer Automation.
Reads UserInput.xlsx, maintains per-user Chrome sessions, clicks REFRESH TIMER every
2 minutes until Required Hours are met, logs out cleanly, and deletes completed sessions.
"""
import argparse
import contextlib
import ctypes
import logging
import os
import sys

import pandas as pd

from subtasks.config import (
    DEFAULT_EXCEL_PATH,
    DEFAULT_HEADLESS,
    DEFAULT_IGNORE_COMPLETION,
    LOGS_DIR,
    LOOP_POLL_SECONDS,
    MAX_CONCURRENT_SESSIONS,
    REFRESH_INTERVAL_SECONDS,
)
from subtasks.monitor import graceful_shutdown, run_monitor_loop
from subtasks.reporting import ExcelReport, clean_candidate_frame, create_blank_template

_ES_CONTINUOUS = 0x80000000
_ES_SYSTEM_REQUIRED = 0x00000001
_ES_DISPLAY_REQUIRED = 0x00000002
_ES_AWAYMODE_REQUIRED = 0x00000040

logger = logging.getLogger(__name__)


def _set_keep_awake(enable: bool) -> None:
    """Prevent or restore Windows sleep during long monitoring runs."""
    try:
        flags = (
            _ES_CONTINUOUS | _ES_SYSTEM_REQUIRED | _ES_DISPLAY_REQUIRED | _ES_AWAYMODE_REQUIRED
            if enable
            else _ES_CONTINUOUS
        )
        ctypes.windll.kernel32.SetThreadExecutionState(flags)
    except Exception:
        pass


def setup_logging() -> None:
    log_path = os.path.join(LOGS_DIR, "automation.log")
    logging.basicConfig(
        level=logging.INFO,
        format="%(asctime)s [%(levelname)s] %(message)s",
        handlers=[
            logging.FileHandler(log_path, encoding="utf-8"),
            logging.StreamHandler(sys.stdout),
        ],
    )


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="IndiaAcdBot - III India Academy Timer Automation")
    parser.add_argument("--excel", default=DEFAULT_EXCEL_PATH, help="Path to UserInput.xlsx")
    mode_group = parser.add_mutually_exclusive_group()
    mode_group.add_argument(
        "--visible",
        dest="headless",
        action="store_false",
        help="Run with visible Chrome windows (default)",
    )
    mode_group.add_argument(
        "--background",
        "--headless",
        dest="headless",
        action="store_true",
        help="Run Chrome in background headless mode",
    )
    parser.set_defaults(headless=DEFAULT_HEADLESS, ignore_completion=DEFAULT_IGNORE_COMPLETION)
    parser.add_argument(
        "--refresh-interval",
        type=int,
        default=REFRESH_INTERVAL_SECONDS,
        help="Seconds between REFRESH TIMER clicks per user (default: 120)",
    )
    parser.add_argument(
        "--poll-seconds",
        type=int,
        default=LOOP_POLL_SECONDS,
        help="Seconds between round-robin session checks (default: 10)",
    )
    parser.add_argument(
        "--max-sessions",
        type=int,
        default=MAX_CONCURRENT_SESSIONS,
        help="Maximum concurrent Chrome sessions (default: 10)",
    )
    parser.add_argument(
        "--ignore-completion",
        action=argparse.BooleanOptionalAction,
        default=DEFAULT_IGNORE_COMPLETION,
        help="Keep refreshing even when Time Spent >= Required Hours (--no-ignore-completion to disable)",
    )
    return parser.parse_args()


def main() -> None:
    setup_logging()
    args = parse_args()

    logger.info("=" * 60)
    logger.info("IndiaAcdBot Started")
    logger.info("Workbook: %s", args.excel)
    logger.info(
        "Headless: %s | Ignore Completion: %s | Refresh Interval: %ss | Poll: %ss | Max Concurrent: %s",
        args.headless,
        args.ignore_completion,
        args.refresh_interval,
        args.poll_seconds,
        args.max_sessions,
    )
    logger.info("=" * 60)

    if not os.path.exists(args.excel):
        create_blank_template(args.excel)
        logger.warning("Created blank template at %s. Add candidate credentials and re-run.", args.excel)
        return

    _set_keep_awake(True)
    reporter = ExcelReport(args.excel)
    active_sessions: list = []

    try:
        raw_df = pd.read_excel(args.excel, sheet_name="Sheet1", engine="openpyxl", dtype=str, keep_default_na=False)
        df = clean_candidate_frame(raw_df)
        if df.empty:
            arch_count = 0
            with contextlib.suppress(Exception):
                arch_df = clean_candidate_frame(
                    pd.read_excel(args.excel, sheet_name="Archive", engine="openpyxl", dtype=str, keep_default_na=False)
                )
                arch_count = len(arch_df)
            if arch_count:
                logger.warning(
                    "No candidates found in Sheet1 of UserInput.xlsx (%d in Archive — move rows to Sheet1 to run them).",
                    arch_count,
                )
            else:
                logger.warning("No candidates found in Sheet1 of UserInput.xlsx.")
            return

        eligible = []
        seen_users: set[str] = set()
        for _, row in df.iterrows():
            username = str(row["Username"]).strip()
            user_key = username.lower()
            if user_key in seen_users:
                logger.warning("Skipping duplicate candidate row in Sheet1: %s", username)
                continue
            seen_users.add(user_key)
            status = str(row.get("Status", "")).strip().lower()
            if status == "completed" and not args.ignore_completion:
                logger.info("Skipping already completed candidate: %s", username)
                continue
            eligible.append(row.to_dict())

        if not eligible:
            logger.info("No eligible candidates to process.")
            return

        logger.info("Loaded %d eligible candidate(s). Starting monitoring...", len(eligible))
        run_monitor_loop(
            eligible,
            reporter,
            active_sessions=active_sessions,
            headless=args.headless,
            refresh_interval=args.refresh_interval,
            poll_seconds=args.poll_seconds,
            max_concurrent=args.max_sessions,
            ignore_completion=args.ignore_completion,
        )

    except KeyboardInterrupt:
        logger.info("Interrupted by user (Ctrl+C). Performing clean logout for active sessions...")
    except Exception:
        logger.exception("Fatal error during execution")
    finally:
        graceful_shutdown(active_sessions)
        _set_keep_awake(False)
        logger.info("IndiaAcdBot Finished.")


if __name__ == "__main__":
    try:
        main()
    finally:
        if getattr(sys, "frozen", False):
            input("\nPress Enter to exit...")

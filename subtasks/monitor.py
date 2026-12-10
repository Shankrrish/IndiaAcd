"""
Lightweight multi-session monitoring loop and retry queue for IndiaAcdBot.
"""
import contextlib
import logging
import time

from .config import (
    LOOP_POLL_SECONDS,
    MAX_CONCURRENT_SESSIONS,
    MAX_LOGIN_RETRIES,
    REFRESH_INTERVAL_SECONDS,
    RETRY_DELAY_SECONDS,
)
from .portal import (
    click_refresh_timer,
    create_driver,
    delete_all_sessions,
    delete_user_session,
    is_logged_out,
    kill_session_browsers,
    kill_user_browser,
    perform_clean_logout,
    perform_login,
    read_dashboard_timer,
    take_screenshot,
)
from .reporting import ExcelReport

logger = logging.getLogger(__name__)
_OPEN_DRIVERS: list = []
_ACTIVE_USERNAMES: set[str] = set()


def _metrics_to_report_kwargs(metrics: dict) -> dict:
    """Map parsed dashboard metrics to UserInput.xlsx column names."""
    kwargs = {
        "Time Spent": metrics.get("spent_display", ""),
        "Required Hours": metrics.get("required_display", ""),
        "Due Date": metrics.get("due_date", ""),
        "Progress (%)": f"{metrics.get('progress_pct', 0)}%",
    }
    if metrics.get("candidate_name"):
        kwargs["Candidate Name"] = metrics["candidate_name"]
    return kwargs


def _safe_quit(driver) -> None:
    if driver is None:
        return
    with contextlib.suppress(ValueError):
        _OPEN_DRIVERS.remove(driver)
    proc = getattr(getattr(driver, "service", None), "process", None)
    raw_pid = getattr(proc, "pid", None)
    pid = raw_pid if isinstance(raw_pid, int) and raw_pid > 0 else None
    with contextlib.suppress(Exception):
        driver.quit()
    with contextlib.suppress(Exception):
        if pid is not None and proc is not None and proc.poll() is None:
            kill_session_browsers(driver_pids=[pid])


def _handle_failure(
    user_row: dict,
    username: str,
    reason: str,
    reporter: ExcelReport,
    retry_delay: int = RETRY_DELAY_SECONDS,
    max_retries: int = MAX_LOGIN_RETRIES,
) -> dict | None:
    """Queue a retry when attempts remain, otherwise mark Login Failed and clean session."""
    retry_count = int(user_row.get("_retry_count", 0) or 0)
    attempt_num = retry_count + 1
    if attempt_num < max_retries:
        msg = f"Attempt {attempt_num}/{max_retries} failed: {reason}"
        logger.warning("[Monitor] %s -> %s; retrying in %ss.", username, msg, retry_delay)
        reporter.update_status(username, "Retry Pending", exception=msg)
        next_row = dict(user_row)
        next_row["_retry_count"] = attempt_num
        return {
            "retry_pending": True,
            "user_row": next_row,
            "username": username,
            "next_retry_at": time.monotonic() + retry_delay,
        }

    msg = f"Failed after {max_retries} attempts: {reason}"
    logger.error("[Monitor] %s -> %s", username, msg)
    reporter.update_status(username, "Login Failed", exception=msg)
    if username.strip().lower() not in _ACTIVE_USERNAMES:
        delete_user_session(username)
    return None


def initialize_session(
    user_row: dict,
    reporter: ExcelReport,
    headless: bool = False,
    retry_delay: int = RETRY_DELAY_SECONDS,
    max_retries: int = MAX_LOGIN_RETRIES,
    ignore_completion: bool = False,
) -> dict | None:
    """Open Chrome, authenticate candidate, and inspect Dashboard Course Overview."""
    username = str(user_row.get("Username", "")).strip()
    password = str(user_row.get("Password", "")).strip()
    if not password or password.lower() == "nan":
        logger.error("[Monitor] Missing Password for %s; marking Login Failed.", username)
        reporter.update_status(username, "Login Failed", exception="Missing Password in UserInput.xlsx")
        return None

    reporter.update_status(username, "In Progress")

    driver = None
    try:
        driver = create_driver(username, headless=headless)
        _OPEN_DRIVERS.append(driver)
        status, msg = perform_login(driver, username, password)
        if status != "success":
            _safe_quit(driver)
            return _handle_failure(user_row, username, msg, reporter, retry_delay=retry_delay, max_retries=max_retries)

        metrics = read_dashboard_timer(driver)
        if not metrics.get("valid"):
            take_screenshot(driver, username, "dashboard_parse_failed")
            _safe_quit(driver)
            return _handle_failure(
                user_row,
                username,
                "Course overview timer metrics not found on /my",
                reporter,
                retry_delay=retry_delay,
                max_retries=max_retries,
            )

        report_kwargs = _metrics_to_report_kwargs(metrics)
        if metrics["completed"] and not ignore_completion:
            logger.info(
                "[Monitor] %s already meets Required Hours (%s / %s). Logging out and archiving.",
                username,
                metrics["spent_display"],
                metrics["required_display"],
            )
            perform_clean_logout(driver)
            _safe_quit(driver)
            kill_user_browser(username)
            reporter.archive_user(username, final_status="Completed", **report_kwargs)
            delete_user_session(username)
            return None

        clean_row = dict(user_row)
        clean_row["_retry_count"] = 0
        reporter.update_status(username, "Refreshing", **report_kwargs)
        _ACTIVE_USERNAMES.add(username.lower())
        logger.info(
            "[Monitor] Active session started for %s: %s / %s (%s%%)",
            username,
            metrics["spent_display"],
            metrics["required_display"],
            metrics["progress_pct"],
        )
        return {
            "driver": driver,
            "user_row": clean_row,
            "username": username,
            "password": password,
            "last_refresh": time.monotonic(),
            "refresh_count": 0,
        }

    except Exception as exc:
        logger.exception("[Monitor] Unexpected error initializing %s", username)
        if driver is not None:
            take_screenshot(driver, username, "init_exception")
            _safe_quit(driver)
        return _handle_failure(user_row, username, str(exc), reporter, retry_delay=retry_delay, max_retries=max_retries)


def _complete_session(active_sessions: list, index: int, session: dict, reporter: ExcelReport, metrics: dict) -> None:
    """Logout cleanly, close Chrome, archive candidate, and delete Chrome session folder."""
    username = session["username"]
    driver = session["driver"]
    report_kwargs = _metrics_to_report_kwargs(metrics)
    logger.info(
        "[Monitor] %s reached target hours (%s / %s). Completing session.",
        username,
        metrics["spent_display"],
        metrics["required_display"],
    )
    perform_clean_logout(driver)
    _safe_quit(driver)
    kill_user_browser(username)
    active_sessions.pop(index)
    _ACTIVE_USERNAMES.discard(username.strip().lower())
    reporter.archive_user(username, final_status="Completed", **report_kwargs)
    delete_user_session(username)


def _recover_session(
    active_sessions: list,
    index: int,
    session: dict,
    retry_queue: list,
    reporter: ExcelReport,
    reason: str,
    retry_delay: int,
    max_retries: int,
    ignore_completion: bool,
) -> bool:
    """
    Attempt an immediate in-browser re-login whenever a refresh logs out or fails.
    Falls back to retry_queue (with reserved concurrency slot) if in-place login fails.
    """
    driver = session["driver"]
    username = session["username"]
    password = session["password"]
    logger.warning("[Monitor] Refresh/session recovery triggered for %s (%s); attempting automatic login...", username, reason)
    reporter.update_status(username, "In Progress", exception=f"Auto re-login ({reason})")

    try:
        _ = driver.current_url
        status, msg = perform_login(driver, username, password)
        if status == "success":
            metrics = read_dashboard_timer(driver)
            if metrics.get("valid"):
                session["user_row"]["_retry_count"] = 0
                session["last_refresh"] = time.monotonic()
                if metrics["completed"] and not ignore_completion:
                    _complete_session(active_sessions, index, session, reporter, metrics)
                else:
                    reporter.update_status(username, "Refreshing", **_metrics_to_report_kwargs(metrics))
                    logger.info(
                        "[Monitor] Automatic re-login succeeded for %s (%s / %s).",
                        username,
                        metrics["spent_display"],
                        metrics["required_display"],
                    )
                return True
            msg = "Course overview metrics unavailable after re-login"
    except Exception as exc:
        msg = str(exc)

    take_screenshot(driver, username, "relogin_failed")
    _safe_quit(driver)
    active_sessions.pop(index)
    _ACTIVE_USERNAMES.discard(username.strip().lower())
    retry_item = _handle_failure(
        session["user_row"],
        username,
        f"Auto re-login failed: {msg}",
        reporter,
        retry_delay=retry_delay,
        max_retries=max_retries,
    )
    if retry_item:
        retry_queue.append(retry_item)
    return False


def run_monitor_loop(
    candidates: list[dict],
    reporter: ExcelReport,
    active_sessions: list | None = None,
    headless: bool = False,
    refresh_interval: int = REFRESH_INTERVAL_SECONDS,
    poll_seconds: int = LOOP_POLL_SECONDS,
    max_concurrent: int = MAX_CONCURRENT_SESSIONS,
    retry_delay: int = RETRY_DELAY_SECONDS,
    max_retries: int = MAX_LOGIN_RETRIES,
    ignore_completion: bool = False,
) -> list:
    """
    Maintain concurrent Chrome sessions, click REFRESH TIMER every 2 minutes per user,
    retry login/session errors, and archive + delete sessions upon completion.
    """
    if active_sessions is None:
        active_sessions = []

    pending_queue = [dict(row) for row in candidates]
    retry_queue: list[dict] = []

    while pending_queue or retry_queue or active_sessions:
        now = time.monotonic()

        # 1. Process due retries when a concurrency slot is available
        for r_idx in range(len(retry_queue) - 1, -1, -1):
            if len(active_sessions) >= max_concurrent:
                break
            item = retry_queue[r_idx]
            if now < item["next_retry_at"]:
                continue
            retry_queue.pop(r_idx)
            result = initialize_session(
                item["user_row"],
                reporter,
                headless=headless,
                retry_delay=retry_delay,
                max_retries=max_retries,
                ignore_completion=ignore_completion,
            )
            if result and result.get("retry_pending"):
                retry_queue.append(result)
            elif result:
                active_sessions.append(result)

        # 2. Launch pending candidates up to max_concurrent (reserving slots for due/pending retries)
        while pending_queue and (len(active_sessions) + len(retry_queue)) < max_concurrent:
            next_row = pending_queue.pop(0)
            result = initialize_session(
                next_row,
                reporter,
                headless=headless,
                retry_delay=retry_delay,
                max_retries=max_retries,
                ignore_completion=ignore_completion,
            )
            if result and result.get("retry_pending"):
                retry_queue.append(result)
            elif result:
                active_sessions.append(result)

        # 3. Check each active session independently; refresh if its 2-minute interval elapsed
        for idx in range(len(active_sessions) - 1, -1, -1):
            session = active_sessions[idx]
            driver = session["driver"]
            username = session["username"]

            try:
                try:
                    _ = driver.current_url
                except Exception as exc:
                    logger.warning("[Monitor] Browser unresponsive for %s: %s", username, exc)
                    _safe_quit(driver)
                    active_sessions.pop(idx)
                    _ACTIVE_USERNAMES.discard(username.strip().lower())
                    retry_item = _handle_failure(
                        session["user_row"],
                        username,
                        "Browser closed or unresponsive",
                        reporter,
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                    )
                    if retry_item:
                        retry_queue.append(retry_item)
                    continue

                if is_logged_out(driver):
                    _recover_session(
                        active_sessions,
                        idx,
                        session,
                        retry_queue,
                        reporter,
                        reason="session logged out",
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                        ignore_completion=ignore_completion,
                    )
                    continue

                elapsed = time.monotonic() - session["last_refresh"]
                if elapsed < refresh_interval:
                    continue

                logger.info("[Monitor] Refreshing timer for %s (elapsed %.0fs)...", username, elapsed)
                try:
                    still_logged_in = click_refresh_timer(driver)
                except Exception as refresh_exc:
                    logger.warning("[Monitor] Refresh failed for %s: %s", username, refresh_exc)
                    _recover_session(
                        active_sessions,
                        idx,
                        session,
                        retry_queue,
                        reporter,
                        reason=f"refresh error: {refresh_exc}",
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                        ignore_completion=ignore_completion,
                    )
                    continue

                session["last_refresh"] = time.monotonic()
                session["refresh_count"] += 1

                if not still_logged_in or is_logged_out(driver):
                    _recover_session(
                        active_sessions,
                        idx,
                        session,
                        retry_queue,
                        reporter,
                        reason="logged out during refresh",
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                        ignore_completion=ignore_completion,
                    )
                    continue

                try:
                    metrics = read_dashboard_timer(driver)
                except Exception as read_exc:
                    logger.warning("[Monitor] Reading timer failed after refresh for %s: %s", username, read_exc)
                    _recover_session(
                        active_sessions,
                        idx,
                        session,
                        retry_queue,
                        reporter,
                        reason=f"dashboard read error: {read_exc}",
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                        ignore_completion=ignore_completion,
                    )
                    continue

                if metrics.get("logged_out") or is_logged_out(driver) or not metrics.get("valid"):
                    take_screenshot(driver, username, "refresh_invalid_or_logged_out")
                    _recover_session(
                        active_sessions,
                        idx,
                        session,
                        retry_queue,
                        reporter,
                        reason="logged out" if metrics.get("logged_out") else "timer metrics missing after refresh",
                        retry_delay=retry_delay,
                        max_retries=max_retries,
                        ignore_completion=ignore_completion,
                    )
                    continue

                if metrics["completed"] and not ignore_completion:
                    _complete_session(active_sessions, idx, session, reporter, metrics)
                else:
                    report_kwargs = _metrics_to_report_kwargs(metrics)
                    reporter.update_status(username, "Refreshing", **report_kwargs)
                    logger.info(
                        "[Monitor] %s (#%d): %s / %s (%s%%)",
                        username,
                        session["refresh_count"],
                        metrics["spent_display"],
                        metrics["required_display"],
                        metrics["progress_pct"],
                    )

            except Exception as exc:
                logger.exception("[Monitor] Error checking session for %s", username)
                take_screenshot(driver, username, "monitor_error")
                _safe_quit(driver)
                active_sessions.pop(idx)
                _ACTIVE_USERNAMES.discard(username.strip().lower())
                retry_item = _handle_failure(
                    session["user_row"],
                    username,
                    str(exc),
                    reporter,
                    retry_delay=retry_delay,
                    max_retries=max_retries,
                )
                if retry_item:
                    retry_queue.append(retry_item)

        if pending_queue or retry_queue or active_sessions:
            time.sleep(poll_seconds)

    logger.info("[Monitor] All candidates processed.")
    return active_sessions


def graceful_shutdown(active_sessions: list) -> None:
    """Click portal LOGOUT on all open browsers (including in-flight ones) and close them on exit."""
    seen: list = []
    for session in list(active_sessions):
        drv = session.get("driver")
        if drv is not None and drv not in seen:
            seen.append(drv)
    for drv in list(_OPEN_DRIVERS):
        if drv is not None and drv not in seen:
            seen.append(drv)

    driver_pids: list[int] = []
    for drv in seen:
        with contextlib.suppress(Exception, KeyboardInterrupt):
            proc = getattr(getattr(drv, "service", None), "process", None)
            if proc is not None and getattr(proc, "pid", None):
                driver_pids.append(int(proc.pid))
        with contextlib.suppress(Exception, KeyboardInterrupt):
            perform_clean_logout(drv, timeout=8)
        with contextlib.suppress(Exception, KeyboardInterrupt):
            _safe_quit(drv)

    with contextlib.suppress(Exception, KeyboardInterrupt):
        kill_session_browsers(driver_pids=driver_pids)
    with contextlib.suppress(Exception, KeyboardInterrupt):
        delete_all_sessions()

    active_sessions.clear()
    _OPEN_DRIVERS.clear()
    _ACTIVE_USERNAMES.clear()

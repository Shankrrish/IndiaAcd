"""
Pure Selenium & HTML parsing layer for III India Academy (iiiindia.in).
Handles browser lifecycle, authentication, dashboard timer parsing, refresh, logout,
and session directory cleanup. Never writes to Excel directly.
"""
import contextlib
import html as html_lib
import json
import logging
import os
import re
import shutil
import subprocess
import sys
import time

from selenium import webdriver
from selenium.common.exceptions import (
    ElementClickInterceptedException,
    NoSuchElementException,
    StaleElementReferenceException,
    TimeoutException,
    WebDriverException,
)
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.chrome.service import Service as ChromeService
from selenium.webdriver.common.by import By
from selenium.webdriver.support import expected_conditions as EC
from selenium.webdriver.support.ui import WebDriverWait

from .config import (
    BASE_DIR,
    CHROMEDRIVER_PATH,
    DASHBOARD_URL,
    DEFAULT_PAGE_TIMEOUT,
    LOGIN_URL,
    LOGOUT_URL,
    SCREENSHOTS_DIR,
    SESSIONS_DIR,
)

_HOURS_MIN_PAT = r"(?:(\d+)\s*Hours?)?\s*(?:and\s*)?(?:(\d+)\s*Min(?:ute)?s?)?"

logger = logging.getLogger(__name__)


def sanitize_session_name(username: str) -> str:
    """Return a filesystem-safe folder name for a candidate username."""
    cleaned = re.sub(r'[<>:"/\\|?*\s]+', "_", str(username).strip())
    return cleaned.strip("._") or "user"


def get_session_dir(username: str) -> str:
    """Return the Chrome user-data-dir path for a candidate."""
    return os.path.join(SESSIONS_DIR, sanitize_session_name(username))


def kill_user_browser(username: str) -> None:
    """Force-kill any lingering Chrome/Crashpad processes using a specific user's session folder."""
    if sys.platform != "win32":
        return
    session_dir = os.path.abspath(get_session_dir(username)).replace("'", "''")
    ps_script = (
        f"$t = '{session_dir}'; "
        "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe' OR Name='chrome_crashpad_handler.exe'\" | "
        "Where-Object { $_.CommandLine -and $_.CommandLine.IndexOf($t, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    with contextlib.suppress(Exception):
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=8,
            check=False,
        )


def delete_user_session(username: str, retries: int = 8, delay: float = 0.5) -> bool:
    """Delete a candidate's persistent Chrome profile directory, releasing any lingering locks."""
    session_dir = get_session_dir(username)
    if not os.path.exists(session_dir):
        return True

    for attempt in range(retries):
        try:
            shutil.rmtree(session_dir)
            logger.info("[Portal] Deleted Chrome session folder: %s", session_dir)
            return True
        except Exception as exc:
            if attempt == 1:
                kill_user_browser(username)
            if attempt < retries - 1:
                time.sleep(delay)
            else:
                logger.warning("[Portal] Could not delete session folder %s: %s", session_dir, exc)
    return False


def delete_all_sessions(sessions_dir: str | None = None, retries: int = 8, delay: float = 0.5) -> bool:
    """Delete all candidate Chrome profile folders inside sessions_dir (used on Ctrl+C shutdown)."""
    target_dir = sessions_dir or SESSIONS_DIR
    if not os.path.exists(target_dir):
        return True

    all_removed = True
    for entry in list(os.listdir(target_dir)):
        entry_path = os.path.join(target_dir, entry)
        removed = False
        for attempt in range(retries):
            try:
                if os.path.isdir(entry_path):
                    shutil.rmtree(entry_path)
                elif os.path.exists(entry_path):
                    os.remove(entry_path)
                removed = True
                break
            except Exception as exc:
                if attempt == 1:
                    kill_session_browsers(sessions_dir=target_dir)
                if attempt < retries - 1:
                    time.sleep(delay)
                else:
                    logger.warning("[Portal] Could not delete session path %s: %s", entry_path, exc)
        if not removed:
            all_removed = False

    if all_removed:
        logger.info("[Portal] Deleted all Chrome session folders in: %s", target_dir)
    return all_removed


def _clear_crash_restore_flag(session_dir: str) -> None:
    """Mark previous Chrome exit as clean in Preferences to suppress 'Restore pages?' popup."""
    prefs_path = os.path.join(session_dir, "Default", "Preferences")
    if not os.path.exists(prefs_path):
        return
    with contextlib.suppress(Exception):
        with open(prefs_path, encoding="utf-8") as fh:
            prefs = json.load(fh)
        profile = prefs.setdefault("profile", {})
        if profile.get("exit_type") != "Normal" or profile.get("exited_cleanly") is not True:
            profile["exit_type"] = "Normal"
            profile["exited_cleanly"] = True
            with open(prefs_path, "w", encoding="utf-8") as fh:
                json.dump(prefs, fh)


def kill_session_browsers(sessions_dir: str | None = None, driver_pids: list[int] | None = None) -> None:
    """Force-kill tracked chromedriver trees and Chrome processes under sessions_dir."""
    if sys.platform != "win32":
        return

    for pid in driver_pids or []:
        with contextlib.suppress(Exception):
            subprocess.run(
                ["taskkill", "/F", "/T", "/PID", str(int(pid))],
                stdout=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                timeout=5,
                check=False,
            )

    target = os.path.abspath(sessions_dir or SESSIONS_DIR).replace("'", "''")
    ps_script = (
        f"$t = '{target}'; "
        "Get-CimInstance Win32_Process -Filter \"Name='chrome.exe' OR Name='chrome_crashpad_handler.exe'\" | "
        "Where-Object { $_.CommandLine -and $_.CommandLine.IndexOf($t, [System.StringComparison]::OrdinalIgnoreCase) -ge 0 } | "
        "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
    )
    with contextlib.suppress(Exception):
        subprocess.run(
            ["powershell", "-NoProfile", "-Command", ps_script],
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            timeout=10,
            check=False,
        )


def _resolve_local_chromedriver() -> str | None:
    """Return an explicit local chromedriver.exe path if configured or placed in BASE_DIR."""
    candidates = [
        CHROMEDRIVER_PATH,
        os.path.join(BASE_DIR, "chromedriver.exe"),
        os.path.join(getattr(sys, "_MEIPASS", BASE_DIR), "chromedriver.exe"),
    ]
    for path in candidates:
        if path and os.path.isfile(path):
            return path
    return None


def create_driver(username: str, headless: bool = False) -> webdriver.Chrome:
    """Launch Chrome with an isolated per-user profile and headless-safe viewport."""
    options = Options()
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-notifications")
    options.add_argument("--disable-infobars")
    options.add_argument("--no-first-run")
    options.add_argument("--no-default-browser-check")
    options.add_argument("--disable-session-crashed-bubble")
    options.add_argument("--hide-crash-restore-bubble")
    options.add_argument("--window-size=1920,1080")

    if headless:
        options.add_argument("--headless=new")
    else:
        options.add_argument("--start-maximized")

    session_dir = get_session_dir(username)
    os.makedirs(session_dir, exist_ok=True)
    _clear_crash_restore_flag(session_dir)
    options.add_argument(f"user-data-dir={session_dir}")

    def _new_service(executable_path: str | None = None) -> ChromeService:
        svc = ChromeService(executable_path=executable_path) if executable_path else ChromeService()
        if hasattr(subprocess, "CREATE_NEW_PROCESS_GROUP"):
            svc.creation_flags = subprocess.CREATE_NEW_PROCESS_GROUP
        return svc

    explicit_driver = CHROMEDRIVER_PATH if CHROMEDRIVER_PATH and os.path.isfile(CHROMEDRIVER_PATH) else None
    if explicit_driver:
        driver = webdriver.Chrome(service=_new_service(explicit_driver), options=options)
    else:
        try:
            driver = webdriver.Chrome(service=_new_service(), options=options)
        except Exception as sm_exc:
            fallback_driver = _resolve_local_chromedriver()
            if not fallback_driver:
                raise
            logger.warning(
                "[Portal] Selenium Manager failed (%s); falling back to local chromedriver: %s",
                sm_exc,
                fallback_driver,
            )
            driver = webdriver.Chrome(service=_new_service(fallback_driver), options=options)

    driver.set_page_load_timeout(DEFAULT_PAGE_TIMEOUT)
    return driver


def take_screenshot(driver, username: str, tag: str) -> str:
    """Save a failure or diagnostic screenshot in screenshots/."""
    try:
        ts = time.strftime("%Y%m%d_%H%M%S")
        safe_user = sanitize_session_name(username)
        safe_tag = sanitize_session_name(tag)
        filepath = os.path.join(SCREENSHOTS_DIR, f"{safe_user}_{safe_tag}_{ts}.png")
        driver.save_screenshot(filepath)
        logger.info("[Portal] Saved screenshot: %s", filepath)
        return filepath
    except Exception as exc:
        logger.debug("[Portal] Screenshot failed for %s: %s", username, exc)
        return ""


def _find_first_visible(driver, locator: tuple[str, str]):
    """Return the first displayed and enabled element matching locator, or False."""
    for el in driver.find_elements(*locator):
        with contextlib.suppress(StaleElementReferenceException):
            if el.is_displayed() and el.is_enabled():
                return el
    return False


def safe_click(driver, locator: tuple[str, str], timeout: int = 15, max_retries: int = 3) -> bool:
    """Wait for the first visible matching element and click it with scroll + JS fallback."""
    for attempt in range(max_retries):
        try:
            element = WebDriverWait(driver, timeout).until(lambda d: _find_first_visible(d, locator))
            driver.execute_script("arguments[0].scrollIntoView({block: 'center'});", element)
            try:
                element.click()
            except (ElementClickInterceptedException, WebDriverException):
                driver.execute_script("arguments[0].click();", element)
            return True
        except (StaleElementReferenceException, TimeoutException, NoSuchElementException, WebDriverException) as exc:
            logger.debug("[Portal] safe_click attempt %d/%d failed for %s: %s", attempt + 1, max_retries, locator, exc)
            if attempt < max_retries - 1:
                time.sleep(1)
    return False


def _strip_html(fragment: str) -> str:
    """Convert an HTML fragment into normalized plain text."""
    text = re.sub(r"<(script|style)\b[^>]*>.*?</\1>", " ", fragment, flags=re.IGNORECASE | re.DOTALL)
    text = re.sub(r"<br\s*/?>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"</(?:p|div|li|tr|b|span|h\d)>", "\n", text, flags=re.IGNORECASE)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html_lib.unescape(text)
    lines = [" ".join(line.split()) for line in text.splitlines()]
    return "\n".join(line for line in lines if line)


def format_minutes_hm(total_minutes: int) -> str:
    """Format total minutes as 'Xh Ym'."""
    minutes = max(0, int(total_minutes))
    hours, rem = divmod(minutes, 60)
    return f"{hours}h {rem}m"


def _parse_hours_and_minutes(hours_str: str | None, mins_str: str | None) -> int | None:
    """Convert regex-captured hour and minute strings to total minutes."""
    if hours_str is None and mins_str is None:
        return None
    hours = int(hours_str) if hours_str else 0
    mins = int(mins_str) if mins_str else 0
    return hours * 60 + mins


def _extract_card_metrics(block_text: str) -> dict | None:
    """Extract required hours, spent time, and due date from one course block."""
    req_match = re.search(r"Required\s*hours\s*:\s*(\d+(?:\.\d+)?)", block_text, re.IGNORECASE)
    if not req_match:
        return None

    required_minutes = round(float(req_match.group(1)) * 60)

    spent_minutes = None
    spent_match = re.search(rf"Time\s*Spent\s*Hours\s*:\s*{_HOURS_MIN_PAT}", block_text, re.IGNORECASE)
    if spent_match:
        spent_minutes = _parse_hours_and_minutes(spent_match.group(1), spent_match.group(2))

    due_match = re.search(r"Due\s*Date\s*:\s*([^\n\r]+)", block_text, re.IGNORECASE)
    due_date = due_match.group(1).strip() if due_match else ""

    return {
        "required_minutes": required_minutes,
        "spent_minutes": spent_minutes,
        "due_date": due_date,
    }


def parse_dashboard_html(html: str) -> dict:
    """
    Parse candidate name, required hours, time spent, and due date from /my HTML.
    """
    plain = _strip_html(html or "")

    candidate_name = ""
    hi_match = re.search(r"\|\s*Hi\s+([^\n\r|]+)", plain, re.IGNORECASE)
    if hi_match:
        candidate_name = hi_match.group(1).strip()
    else:
        user_match = re.search(r'class=["\'][^"\']*usertext[^"\']*["\'][^>]*>(.*?)<', html or "", re.IGNORECASE | re.DOTALL)
        if user_match:
            candidate_name = _strip_html(user_match.group(1)).strip()

    # Check individual course overview blocks first (handles multiple cards cleanly)
    cards = []
    for seg in re.split(r'class=["\'][^"\']*categoryname[^"\']*["\']', html or "", flags=re.IGNORECASE)[1:]:
        card_text = _strip_html(seg[:2000])
        card = _extract_card_metrics(card_text)
        if card:
            cards.append(card)

    selected = None
    if cards:
        incomplete = [c for c in cards if c["spent_minutes"] is not None and c["spent_minutes"] < c["required_minutes"]]
        selected = incomplete[0] if incomplete else cards[0]
    else:
        selected = _extract_card_metrics(plain)

    required_minutes = selected["required_minutes"] if selected else 0
    spent_minutes = selected["spent_minutes"] if selected else None
    due_date = selected["due_date"] if selected else ""

    # Fallback to III Timer panel ("You have already spent : X Hours and Y Minutes")
    if spent_minutes is None:
        timer_match = re.search(rf"already\s*spent\s*:\s*{_HOURS_MIN_PAT}", plain, re.IGNORECASE)
        if timer_match:
            spent_minutes = _parse_hours_and_minutes(timer_match.group(1), timer_match.group(2))

    valid = required_minutes > 0 and spent_minutes is not None
    spent_val = spent_minutes if spent_minutes is not None else 0
    progress_pct = min(100, int((spent_val / required_minutes) * 100)) if required_minutes > 0 else 0
    completed = bool(valid and spent_val >= required_minutes)

    return {
        "valid": valid,
        "candidate_name": candidate_name,
        "required_minutes": required_minutes,
        "spent_minutes": spent_val,
        "required_display": format_minutes_hm(required_minutes) if required_minutes > 0 else "",
        "spent_display": format_minutes_hm(spent_val) if spent_minutes is not None else "",
        "due_date": due_date,
        "progress_pct": progress_pct,
        "completed": completed,
    }


_VISIBLE_LOGIN_XPATH = (
    "//button[@id='loginbtn']"
    " | //input[@id='username']"
    " | //a[contains(@href, 'login/index.php')]"
    " | //a[translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')='log in'"
    " or translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')='login']"
    " | //button[translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')='log in'"
    " or translate(normalize-space(.), 'ABCDEFGHIJKLMNOPQRSTUVWXYZ', 'abcdefghijklmnopqrstuvwxyz')='login']"
)


def is_logged_out(driver) -> bool:
    """Return True if logged out, on the login page, or a visible 'Log in' button/link is shown."""
    try:
        current_url = (driver.current_url or "").lower()
        if "logout.php" in current_url:
            return False
        if "login/index.php" in current_url or current_url.rstrip("/").endswith("/login"):
            return True
        if driver.find_elements(By.ID, "loginbtn") and driver.find_elements(By.ID, "username"):
            return True
        if _find_first_visible(driver, (By.XPATH, _VISIBLE_LOGIN_XPATH)):
            return True
    except Exception:
        return True
    return False


def perform_login(driver, username: str, password: str) -> tuple[str, str]:
    """
    Authenticate a candidate at https://iiiindia.in/login/index.php.

    Returns:
        ("success", message) | ("login_failed", reason) | ("error", reason)
    """
    try:
        logger.info("[Portal] Logging in candidate: %s", username)
        driver.get(LOGIN_URL)

        WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(
            lambda d: "/my" in (d.current_url or "").lower()
            or len(d.find_elements(By.ID, "username")) > 0
            or "already logged in" in (d.find_element(By.TAG_NAME, "body").text or "").lower()
        )

        current_url = (driver.current_url or "").lower()
        if "/my" in current_url and not driver.find_elements(By.ID, "username"):
            logger.info("[Portal] Existing session active for %s", username)
            return "success", "Session active"

        body_text = (driver.find_element(By.TAG_NAME, "body").text or "").lower()
        if "already logged in" in body_text and not driver.find_elements(By.ID, "username"):
            driver.get(DASHBOARD_URL)
            WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(lambda d: "/my" in (d.current_url or "").lower())
            return "success", "Session restored"

        user_el = WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(
            EC.visibility_of_element_located((By.ID, "username"))
        )
        pass_el = driver.find_element(By.ID, "password")

        user_el.clear()
        user_el.send_keys(str(username).strip())
        pass_el.clear()
        pass_el.send_keys(str(password).strip())

        if not safe_click(driver, (By.ID, "loginbtn"), timeout=10) and not safe_click(
            driver, (By.CSS_SELECTOR, "button[type='submit'], input[type='submit']"), timeout=10
        ):
            raise RuntimeError("Login submit button not clickable")

        WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(
            lambda d: "/login/" not in (d.current_url or "").lower()
            or len(d.find_elements(By.CSS_SELECTOR, ".alert-danger, #loginerrormessage, .loginerrors")) > 0
        )

        error_els = driver.find_elements(By.CSS_SELECTOR, ".alert-danger, #loginerrormessage, .loginerrors")
        visible_errors = [el.text.strip() for el in error_els if el.is_displayed() and el.text.strip()]
        if visible_errors:
            err_msg = " | ".join(visible_errors)
            logger.warning("[Portal] Login failed for %s: %s", username, err_msg)
            take_screenshot(driver, username, "login_failed")
            return "login_failed", err_msg

        if "/my" not in (driver.current_url or "").lower():
            driver.get(DASHBOARD_URL)

        if is_logged_out(driver):
            take_screenshot(driver, username, "login_redirected_back")
            return "login_failed", "Redirected back to login page"

        logger.info("[Portal] Login succeeded for %s", username)
        return "success", "Logged In"

    except Exception as exc:
        logger.exception("[Portal] Login error for %s", username)
        take_screenshot(driver, username, "login_error")
        return "error", str(exc)


def _wait_for_dashboard_metrics(driver) -> None:
    """Wait for Moodle Course overview AJAX block (Required hours) or detect logged-out state."""
    WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(
        lambda d: is_logged_out(d)
        or "required hours" in (d.page_source or "").lower()
        or len(d.find_elements(By.CSS_SELECTOR, "p.dashhourclass")) > 0
    )


def read_dashboard_timer(driver) -> dict:
    """Ensure browser is on /my, wait for Course overview AJAX, and parse metrics."""
    if is_logged_out(driver):
        return {"valid": False, "logged_out": True}
    if "/my" not in (driver.current_url or "").lower():
        driver.get(DASHBOARD_URL)
    _wait_for_dashboard_metrics(driver)
    if is_logged_out(driver):
        return {"valid": False, "logged_out": True}
    return parse_dashboard_html(driver.page_source)


def click_refresh_timer(driver) -> bool:
    """Click REFRESH TIMER on /my and wait for page reload (returning early if logged out)."""
    if is_logged_out(driver):
        return False

    if "/my" not in (driver.current_url or "").lower():
        driver.get(DASHBOARD_URL)
        _wait_for_dashboard_metrics(driver)
        if is_logged_out(driver):
            return False

    refresh_xpath = (
        "//a[contains(@class, 'btn-warning') and "
        "contains(translate(normalize-space(.), 'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'), 'REFRESH TIMER')]"
        " | //a[contains(translate(normalize-space(.), 'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'), 'REFRESH TIMER')]"
    )

    old_body = None
    with contextlib.suppress(Exception):
        old_body = driver.find_element(By.TAG_NAME, "body")

    clicked = safe_click(driver, (By.XPATH, refresh_xpath), timeout=10, max_retries=3)
    if not clicked:
        if is_logged_out(driver):
            return False
        logger.warning("[Portal] REFRESH TIMER button not found; reloading dashboard URL directly.")
        driver.get(DASHBOARD_URL)

    if old_body is not None:
        with contextlib.suppress(TimeoutException):
            WebDriverWait(driver, DEFAULT_PAGE_TIMEOUT).until(EC.staleness_of(old_body))

    _wait_for_dashboard_metrics(driver)
    return not is_logged_out(driver)


def _has_completed_logout(driver) -> bool:
    """Return True once Moodle has left /my and logout.php after completing logout redirect."""
    if is_logged_out(driver):
        return True
    try:
        current_url = (driver.current_url or "").lower()
        if not current_url or current_url.startswith("data:") or "logout.php" in current_url or "/my" in current_url:
            return False
        return len(driver.find_elements(By.CSS_SELECTOR, "form[action*='logout.php']")) == 0
    except Exception:
        return False


def perform_clean_logout(driver, timeout: int = 15) -> bool:
    """
    Execute III India Academy's 2-step Moodle logout:
      1. Click visible LOGOUT link (or navigate to /login/logout.php).
      2. Wait for the 'Do you really want to log out?' POST form and click Continue.
      3. Wait until the POST redirect completes on the server so training hours commit.
    """
    try:
        if is_logged_out(driver):
            return True

        confirm_xpath = (
            "//form[contains(@action, 'logout.php')]//button[@type='submit']"
            " | //form[contains(@action, 'logout.php')]//input[@type='submit']"
            " | //button[normalize-space()='Continue' or normalize-space()='Log out']"
            " | //input[@type='submit' and (@value='Continue' or @value='Log out')]"
        )

        # Step 1: Reach /login/logout.php (or trigger immediate logout if sesskey was present)
        if "logout.php" not in (driver.current_url or "").lower():
            logout_xpath = (
                "//a[contains(@href, 'logout.php')]"
                " | //a[contains(translate(normalize-space(.), 'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'), 'LOGOUT')]"
                " | //button[contains(translate(normalize-space(.), 'abcdefghijklmnopqrstuvwxyz', 'ABCDEFGHIJKLMNOPQRSTUVWXYZ'), 'LOGOUT')]"
            )
            old_body = None
            with contextlib.suppress(Exception):
                old_body = driver.find_element(By.TAG_NAME, "body")

            clicked = safe_click(driver, (By.XPATH, logout_xpath), timeout=min(timeout, 6), max_retries=2)
            if clicked and old_body is not None:
                with contextlib.suppress(TimeoutException):
                    WebDriverWait(driver, timeout).until(EC.staleness_of(old_body))

            if not clicked or (
                "logout.php" not in (driver.current_url or "").lower() and not _has_completed_logout(driver)
            ):
                logout_href = LOGOUT_URL
                for anchor in driver.find_elements(By.CSS_SELECTOR, "a[href*='logout.php']"):
                    href = (anchor.get_attribute("href") or "").strip()
                    if href:
                        logout_href = href
                        break
                logger.info("[Portal] Navigating directly to Moodle logout URL: %s", logout_href)
                driver.get(logout_href)

        # Step 2: Wait for either the Continue confirmation button or completed logout redirect
        WebDriverWait(driver, timeout).until(
            lambda d: bool(_find_first_visible(d, (By.XPATH, confirm_xpath))) or _has_completed_logout(d)
        )

        confirm_btn = _find_first_visible(driver, (By.XPATH, confirm_xpath))
        if confirm_btn:
            logger.info("[Portal] Confirming Moodle logout ('Continue' POST)...")
            clicked_confirm = safe_click(driver, (By.XPATH, confirm_xpath), timeout=min(timeout, 6), max_retries=2)
            if not clicked_confirm:
                driver.execute_script(
                    "const f = document.querySelector(\"form[action*='logout.php']\"); if (f) f.submit();"
                )
            with contextlib.suppress(TimeoutException):
                WebDriverWait(driver, timeout).until(EC.staleness_of(confirm_btn))

        # Step 3: Wait for POST response redirect so server commits training hours before Chrome closes
        WebDriverWait(driver, timeout).until(_has_completed_logout)
        logger.info("[Portal] Performed clean portal LOGOUT.")
        return True
    except Exception as exc:
        logger.warning("[Portal] Clean logout did not complete cleanly: %s", exc)
        return False

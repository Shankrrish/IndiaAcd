---
name: indiaacd-bot
description: >-
  Domain workflow, Moodle DOM selectors, error-recovery standards, reporting rules,
  and PyInstaller client-packaging runbook for IndiaAcdBot (iiiindia.in timer automation).
  Use when modifying login, dashboard timer scraping, 2-minute refresh loops, Excel/HTML
  reporting, or building the client executable package.
---

# IndiaAcdBot Runbook

Lightweight multi-user Selenium bot for **III India Academy** (`https://iiiindia.in`). Sessions stay on `/my` and click `REFRESH TIMER` every 2 minutes until `Time Spent >= Required Hours` (unless `IGNORE_COMPLETION=true`).

## 1. Architecture & Boundaries
- `subtasks/config.py`: Frozen `.exe` (`sys.frozen`) vs script paths, loads `config.txt` defaults + `.env` overrides (`MODE`, `IGNORE_COMPLETION`, `REFRESH_INTERVAL_SECONDS=120`, `MAX_LOGIN_RETRIES=3`).
- `subtasks/portal.py`: Pure Selenium & HTML parsing (`CREATE_NEW_PROCESS_GROUP` service isolation, crash-restore suppression). **Never writes to Excel.**
- `subtasks/monitor.py`: Manages per-user sessions, retry queue, 10s poll loop, duplicate-user guard (`_ACTIVE_USERNAMES`), and `graceful_shutdown`.
- `subtasks/reporting.py`: Thread-safe `ExcelReport` with in-memory DataFrame cache (`_sheet1_df`, `_archive_df`) for `UserInput.xlsx` and dark HTML dashboard (excluding `Password` and `Username`).

## 2. Browser & Scraping Standards
- Always pass `--window-size=1920,1080` (even in `--headless=new`) and reset `Default/Preferences` (`exit_type="Normal"`) to suppress Chrome crash-restore popups.
- Keep `driver.implicitly_wait` disabled (`0`); use explicit `WebDriverWait` exclusively.
- Wait specifically for `"required hours"` / `p.dashhourclass` in `_wait_for_dashboard_metrics()` (`III Timer` renders before Moodle's async `Course overview` AJAX finishes).
- In `safe_click()`, always select the **first displayed & enabled** element from `find_elements()` so Moodle's hidden dropdown anchors never block clicks.
- When clicking `REFRESH TIMER` (`a.btn.btn-warning` -> `/my`), wait for `EC.staleness_of(old_body)` before re-reading `Time Spent`.

## 3. Error Recovery & Data Safety
- Read Excel sheets with `dtype=str, keep_default_na=False` so numeric passwords stay exact strings and blank passwords fail fast (`Missing Password in UserInput.xlsx`).
- Deduplicate `Sheet1` rows by `username.lower()` in `main.py`.
- Queue any `login_failed` or transient `error` in `retry_queue` up to `MAX_LOGIN_RETRIES`.
- Retain `_sheet1_df` and `_archive_df` in memory when `UserInput.xlsx` hits `PermissionError` (open in Excel) so completed archivals flush cleanly once unlocked.

## 4. Completion, Re-Login, Logout & `Ctrl+C` Hygiene
1. `is_logged_out()` detects `/login/index.php`, `#username`/`#loginbtn`, and any visible `Log in` link/button (while excluding `logout.php`). If a refresh lands on a logged-out page, `_recover_logged_out_session()` re-authenticates in-place and resets `_retry_count = 0`.
2. `perform_clean_logout()` runs the 2-step Moodle logout (`LOGOUT` -> wait for `Continue` POST form -> submit & wait for server redirect).
3. When `spent_minutes >= required_minutes` (and not `ignore_completion`): `perform_clean_logout` -> `_safe_quit` -> `kill_user_browser` -> `archive_user` -> `delete_user_session` (8 retries with lock cleanup).
4. On `Ctrl+C`, `graceful_shutdown()` logs out open browsers, quits drivers, kills tracked `chromedriver.exe` trees (`taskkill /F /T /PID`) and `sessions/` Chrome/Crashpad processes, and calls `delete_all_sessions()` to empty `sessions/`.

## 5. Client Packaging & Verification
- `build.py` always creates `dist/IndiaAcdBot_Client_Package.zip` from a clean temporary staging directory (0-row `UserInput.xlsx` + default `config.txt`), while preserving existing local test files in `dist/Client_Package/` unless `--reset-package` is passed.
- Include `--hidden-import=openpyxl.cell._writer` in PyInstaller build args.
- See [portal_and_standards.md](./references/portal_and_standards.md) for exact DOM HTML, regexes, Excel columns, and test commands.

---
name: indiaacd-bot
description: >-
  Domain workflow, Moodle DOM selectors, error-recovery standards, reporting rules,
  and PyInstaller client-packaging runbook for IndiaAcdBot (iiiindia.in timer automation).
  Use when modifying login, dashboard timer scraping, 2-minute refresh loops, Excel/HTML
  reporting, or building the client executable package.
---

# IndiaAcdBot Runbook

Lightweight multi-user Selenium bot for **III India Academy** (`https://iiiindia.in`). There is no course/chapter navigation: sessions stay on `/my` and click `REFRESH TIMER` every 2 minutes until `Time Spent >= Required Hours`.

## 1. Architecture & Boundaries
- `subtasks/config.py`: Frozen `.exe` (`sys.frozen`) vs script paths, `.env` loader, URLs, intervals (`REFRESH_INTERVAL_SECONDS=120`, `MAX_LOGIN_RETRIES=3`).
- `subtasks/portal.py`: Pure Selenium & HTML parsing. Returns structured status/metrics; **never writes to Excel**.
- `subtasks/monitor.py`: Manages per-user sessions, retry queue, 10s poll loop, and `graceful_shutdown`.
- `subtasks/reporting.py`: Thread-safe `ExcelReport` for `UserInput.xlsx` (`Sheet1` + `Archive`) and dark HTML dashboard.

## 2. Browser & Scraping Standards
- Always pass `--window-size=1920,1080` (even in `--headless=new`) so Moodle does not collapse `LOGOUT` or user menu into a mobile drawer.
- Use `WebDriverWait` + `EC` for Moodle's async `Course overview` AJAX load (wait until `Required hours` or `already spent` appears).
- When clicking `REFRESH TIMER` (`a.btn.btn-warning` -> `/my`), capture the old DOM element and wait for `EC.staleness_of(old_el)` before re-reading `Time Spent` to avoid stale values.
- Use `safe_click()` (`scrollIntoView` + native `.click()` + JS `arguments[0].click()` fallback, 3 retries).

## 3. Error Recovery & Retry Policy
- Any login failure (`login_failed`) or exception (`error`) queues the user in `retry_queue` up to `MAX_LOGIN_RETRIES` (default `3`, `15s` delay).
- Isolate each candidate inside `try/except` with UTF-8 logging (`exc_info=True`) and `<safe_username>_<tag>_<timestamp>.png` failure screenshots in `screenshots/`.
- If `UserInput.xlsx` is locked open in Excel (`PermissionError`), log a warning, keep updating `UserInput_ExecutionStatus.html`, and retry saving on the next cycle.

## 4. Completion & Session Hygiene
1. When `spent_minutes >= required_minutes` (`required_minutes > 0`):
   - Click portal `LOGOUT` (`perform_clean_logout`) so server-side hours commit.
   - Quit Chrome (`driver.quit()`).
   - Archive row to `Archive` sheet (`Status = Completed`) and regenerate HTML dashboard.
   - Call `delete_user_session(username)` to remove `sessions/<safe_username>`.
2. On `Ctrl+C`, call `graceful_shutdown()` to click portal `LOGOUT` on all open browsers before exit.

## 5. Client Packaging & Verification
- Never copy root `UserInput.xlsx` or `.env` into `dist/Client_Package/`. Always generate a fresh blank `UserInput.xlsx` template, `.env.example`, `run.bat`, and `README.txt`.
- Include `--hidden-import=openpyxl.cell._writer` in PyInstaller build args.
- See [portal_and_standards.md](./references/portal_and_standards.md) for exact DOM HTML, regexes, Excel columns, and test commands.

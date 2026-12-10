# AGENTS.md

## Repo Summary
- **Main entrypoint:** `main.py`
- **Core package:** `subtasks/` (`config.py`, `portal.py`, `monitor.py`, `reporting.py`)
- **Packaging:** `build.py` (PyInstaller standalone `IndiaAcdBot.exe` + `dist/Client_Package/`)
- **Tests:** `tests/test_bot.py`

## Component Boundaries
- `subtasks/portal.py`: Pure Selenium & HTML parsing layer. Never reads/writes `UserInput.xlsx`.
- `subtasks/monitor.py`: Multi-session round-robin 2-minute refresh loop & login/error retry queue.
- `subtasks/reporting.py`: Thread-safe `UserInput.xlsx` (`Sheet1` + `Archive`) and live HTML dashboard (`UserInput_ExecutionStatus.html`).

## Non-Negotiable Rules
1. Never commit, overwrite, or run tests directly against root `UserInput.xlsx` or `.env`.
2. `build.py` must generate a fresh blank `UserInput.xlsx` template in `dist/Client_Package/` and never copy local credentials, `sessions/`, or `Logs/`.
3. Always click portal `LOGOUT` before closing Chrome (`driver.quit()`), so III India Academy saves training hours.
4. Delete `sessions/<safe_username>` after candidate completion (`Time Spent >= Required Hours`), final exhausted login failure, and delete all session folders in `sessions/` on `Ctrl+C` shutdown.
5. Keep `portal.py` using `WebDriverWait` + `EC.staleness_of` (no blind `time.sleep` for page loads) and `--window-size=1920,1080` for headless compatibility.

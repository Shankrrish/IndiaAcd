# IndiaAcdBot — III India Academy Timer Automation

Lightweight, standalone multi-user browser automation bot for **III India Academy** (`https://iiiindia.in`).

---

## Features

- **Multi-User Isolated Sessions:** Opens an isolated Chrome profile (`sessions/<username>`) per candidate so multiple trainees run concurrently without cookie collisions or stealing desktop mouse/keyboard focus.
- **2-Minute Dashboard Timer Loop:** Logs in at `https://iiiindia.in/login/index.php`, verifies **Course overview** (`Required hours`, `Time Spent Hours`, `Due Date`, `Candidate Name`) on `https://iiiindia.in/my`, and clicks **`REFRESH TIMER`** every **120 seconds** while `Time Spent < Required Hours`.
- **Automatic Retry & Post-Refresh Re-Login:** Immediately re-logs in inside the existing Chrome window whenever a refresh lands on a logged-out page or displays a visible `Log in` button, retries transient errors up to `MAX_LOGIN_RETRIES` (resetting retry count on success), suppresses Chrome `"Restore pages?"` crash bubbles, and saves diagnostic screenshots (`screenshots/`) on errors.
- **Clean Portal Logout & Session Cleanup:** Once `Time Spent >= Required Hours`, executes III India Academy's 2-step Moodle **`LOGOUT` → `Continue` POST**, archives the candidate to the `Archive` sheet, closes Chrome, and deletes `sessions/<username>`.
- **Safe `Ctrl+C` Shutdown:** Pressing `Ctrl+C` logs out active sessions, terminates only the bot's `chromedriver.exe` / `sessions/` Chrome trees (leaving personal Chrome windows untouched), and deletes all temporary `sessions/` profile folders.
- **Live Dark-Themed HTML Dashboard & Excel Sync:** Updates `UserInput.xlsx` (`Sheet1` + `Archive`) with an in-memory lock-resilient cache (no data loss even if `UserInput.xlsx` is open in Excel) and renders auto-refreshing `UserInput_ExecutionStatus.html` (hiding `Username` and `Password`).
- **Zero-Install Client Package:** Standalone `IndiaAcdBot.exe` bundles Python, libraries, and `selenium-manager.exe` (auto-ChromeDriver).

---

## Repository Structure

```text
IndiaAcd/
├── .agents/skills/
│   ├── indiaacd-bot/              # Domain workflow, DOM selectors & packaging skill
│   └── token-saver/               # Concise agent response skill
├── .github/workflows/
│   ├── ci.yml                     # Syntax, Ruff lint & unit tests (Win/Ubuntu, Py 3.11 & 3.12)
│   └── build-executable.yml       # Automated Windows .exe & Client_Package artifact build
├── subtasks/
│   ├── config.py                  # Frozen .exe vs script paths, config.txt & .env loader
│   ├── portal.py                  # Selenium browser factory, login, timer parser, refresh & logout
│   ├── monitor.py                 # Concurrent round-robin 2-min loop, retries & Ctrl+C shutdown
│   └── reporting.py               # Thread-safe Excel workbook & dark HTML status dashboard
├── tests/
│   └── test_bot.py                # Unit & integration test suite (17 tests)
├── AGENTS.md                      # Workspace architecture & safety rules
├── build.py                       # PyInstaller .exe & sanitized Client_Package.zip builder
├── config.txt                     # End-user editable configuration file with defaults
├── .env.example                   # Optional environment variable overrides
├── main.py                        # CLI entrypoint & Windows sleep prevention
├── pyproject.toml                 # Ruff linter configuration
└── requirements.txt               # Python dependencies
```

---

## Input File (`UserInput.xlsx`)

Place `UserInput.xlsx` in the application root directory (auto-generated as a blank template on first run if missing).

| Sheet | Purpose |
| :--- | :--- |
| **`Sheet1`** | Active/queued candidates (`Username` and `Password` required; remaining columns populated automatically). |
| **`Archive`** | Completed candidates (`Time Spent >= Required Hours`) moved automatically upon completion. |

**Columns:** `Username`, `Password`, `Status`, `Exception`, `Candidate Name`, `Time Spent`, `Required Hours`, `Due Date`, `Last Updated`, `Progress (%)`

---

## Configuration (`config.txt`)

Clients and operators can configure behavior before running `IndiaAcdBot.exe` or `main.py` by editing `config.txt`:

```ini
# Browser mode: visible (shows Chrome windows) or background (headless)
MODE=visible

# Keep refreshing even after Time Spent >= Required Hours (true/false)
IGNORE_COMPLETION=false

# Timing & intervals (in seconds)
REFRESH_INTERVAL_SECONDS=120
LOOP_POLL_SECONDS=10
DEFAULT_PAGE_TIMEOUT=30
DEFAULT_IMPLICIT_WAIT=5

# Login / session recovery retries & concurrency
MAX_LOGIN_RETRIES=3
RETRY_DELAY_SECONDS=15
MAX_CONCURRENT_SESSIONS=10

# Portal URL & optional workbook path override
INDIAACD_BASE_URL=https://iiiindia.in
EXCEL_INPUT_PATH=
```

---

## Usage

### 1. Client / Standalone Executable (`IndiaAcdBot_Client_Package.zip`)
No Python or ChromeDriver installation is needed (only **Windows 10/11 64-bit** with **Google Chrome** installed):
1. Extract `IndiaAcdBot_Client_Package.zip` to a folder.
2. Fill `Username` and `Password` in `UserInput.xlsx` (`Sheet1`).
3. *(Optional)* Adjust `config.txt`.
4. Double-click **`IndiaAcdBot.exe`** (or run `run.bat`).
   - *If Windows SmartScreen appears on first launch, click **More info → Run anyway**.*
5. Open `UserInput_ExecutionStatus.html` in any browser to monitor live progress (auto-refreshes every 60s).
6. Press **`Ctrl+C`** in the console window to log out active sessions and close bot Chrome windows cleanly.

### 2. Developer / Source Execution
```powershell
# Create virtual environment & install dependencies
python -m venv indiaacd_env
.\indiaacd_env\Scripts\python.exe -m pip install -r requirements.txt ruff

# Run with config.txt defaults
.\indiaacd_env\Scripts\python.exe main.py

# CLI overrides
.\indiaacd_env\Scripts\python.exe main.py --visible --ignore-completion
.\indiaacd_env\Scripts\python.exe main.py --background --no-ignore-completion --max-sessions 5
```

### CLI Flags (Override `config.txt`)
| Flag | Description |
| :--- | :--- |
| `--excel <path>` | Path to `UserInput.xlsx` |
| `--visible` | Run with visible Chrome windows |
| `--background` / `--headless` | Run Chrome in headless background mode (`1920x1080`) |
| `--ignore-completion` / `--no-ignore-completion` | Enable or disable refreshing past `Required Hours` |
| `--refresh-interval <sec>` | Seconds between `REFRESH TIMER` clicks per user (default: `120`) |
| `--poll-seconds <sec>` | Seconds between round-robin checks (default: `10`) |
| `--max-sessions <n>` | Maximum concurrent Chrome browsers (default: `10`) |

---

## Testing & Building

```powershell
# Syntax check, Ruff lint & unit tests
.\indiaacd_env\Scripts\python.exe -m compileall -q main.py build.py subtasks tests
.\indiaacd_env\Scripts\ruff.exe check .
.\indiaacd_env\Scripts\python.exe -m unittest discover -s tests -v

# Build standalone dist/IndiaAcdBot.exe & clean dist/IndiaAcdBot_Client_Package.zip
.\indiaacd_env\Scripts\python.exe build.py

# Optional: reset local dist/Client_Package/ to blank template & default config.txt
.\indiaacd_env\Scripts\python.exe build.py --reset-package
```

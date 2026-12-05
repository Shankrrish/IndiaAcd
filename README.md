# IndiaAcdBot

Lightweight multi-user automation bot for **III India Academy** (`https://iiiindia.in`).

## What It Does
1. Reads candidate credentials from `UserInput.xlsx` (`Sheet1`).
2. Opens an isolated Chrome profile (`sessions/<username>`) per candidate and logs in at `https://iiiindia.in/login/index.php` (automatically retrying on login failures or errors).
3. Parses **Course overview** (`Required hours`, `Time Spent Hours`, `Due Date`, and candidate name) on `https://iiiindia.in/my`.
4. While `Time Spent < Required Hours`, clicks **`REFRESH TIMER`** every **2 minutes** (`120s`) per active session.
5. Once `Time Spent >= Required Hours`, clicks portal **`LOGOUT`**, marks `Completed` (archiving to `Archive` sheet + `UserInput_ExecutionStatus.html`), closes Chrome, and deletes that candidate's `sessions/<username>` folder.

## Quick Start
```powershell
.\indiaacd_env\Scripts\python.exe main.py
```

### CLI Options
- `--excel <path>`: Workbook path (default: `UserInput.xlsx`)
- `--headless`: Run Chrome in headless mode (`1920x1080`)
- `--refresh-interval <sec>`: Seconds between `REFRESH TIMER` clicks (default: `120`)
- `--poll-seconds <sec>`: Loop check interval in seconds (default: `10`)
- `--max-sessions <n>`: Max concurrent Chrome browsers (default: `10`)

## Build Standalone Executable
```powershell
.\indiaacd_env\Scripts\python.exe build.py
```
Outputs `dist/IndiaAcdBot.exe` and `dist/IndiaAcdBot_Client_Package.zip` (with a fresh blank `UserInput.xlsx` template).

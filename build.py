"""
Build & Packaging Script for IndiaAcdBot.
Creates a standalone Windows .exe and sanitized Client_Package.zip via PyInstaller.
"""
import os
import shutil

import PyInstaller.__main__

from subtasks.reporting import create_blank_template

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
DIST_DIR = os.path.join(PROJECT_ROOT, "dist")
PACKAGE_DIR = os.path.join(DIST_DIR, "Client_Package")
EXE_NAME = "IndiaAcdBot"


def verify_environment() -> None:
    """Ensure required source files are present before building."""
    for rel in ("main.py", "requirements.txt", ".env.example", "config.txt"):
        path = os.path.join(PROJECT_ROOT, rel)
        if not os.path.exists(path):
            raise FileNotFoundError(f"Missing required file: {path}")


def build_executable() -> None:
    """Compile IndiaAcdBot.exe using PyInstaller."""
    args = [
        os.path.join(PROJECT_ROOT, "main.py"),
        f"--name={EXE_NAME}",
        "--onefile",
        "--console",
        "--clean",
        "--noconfirm",
        f"--paths={PROJECT_ROOT}",
        "--hidden-import=pandas",
        "--hidden-import=openpyxl",
        "--hidden-import=openpyxl.cell._writer",
        "--hidden-import=dotenv",
        "--hidden-import=selenium",
        "--hidden-import=selenium.webdriver",
        "--collect-submodules=selenium.webdriver",
        "--hidden-import=subtasks.config",
        "--hidden-import=subtasks.portal",
        "--hidden-import=subtasks.monitor",
        "--hidden-import=subtasks.reporting",
        f"--add-data={os.path.join(PROJECT_ROOT, 'subtasks')};subtasks",
    ]
    PyInstaller.__main__.run(args)


def create_client_package() -> None:
    """Assemble sanitized Client_Package directory and zip archive."""
    if os.path.exists(PACKAGE_DIR):
        shutil.rmtree(PACKAGE_DIR)
    os.makedirs(PACKAGE_DIR, exist_ok=True)

    built_exe = os.path.join(DIST_DIR, f"{EXE_NAME}.exe")
    if not os.path.exists(built_exe):
        raise FileNotFoundError(f"Expected built executable at: {built_exe}")
    shutil.copy2(built_exe, os.path.join(PACKAGE_DIR, f"{EXE_NAME}.exe"))

    # Always generate a fresh blank template so local credentials never leak into Client_Package
    create_blank_template(os.path.join(PACKAGE_DIR, "UserInput.xlsx"))
    shutil.copy2(os.path.join(PROJECT_ROOT, "config.txt"), os.path.join(PACKAGE_DIR, "config.txt"))
    shutil.copy2(os.path.join(PROJECT_ROOT, ".env.example"), os.path.join(PACKAGE_DIR, ".env.example"))

    os.makedirs(os.path.join(PACKAGE_DIR, "Logs"), exist_ok=True)
    os.makedirs(os.path.join(PACKAGE_DIR, "screenshots"), exist_ok=True)

    run_bat_path = os.path.join(PACKAGE_DIR, "run.bat")
    with open(run_bat_path, "w", encoding="utf-8") as fh:
        fh.write(f"@echo off\r\n\"{EXE_NAME}.exe\" %*\r\n")

    readme_path = os.path.join(PACKAGE_DIR, "README.txt")
    with open(readme_path, "w", encoding="utf-8") as fh:
        fh.write(
            f"""IndiaAcdBot - III India Academy Automation
==========================================

Instructions:
1. Open 'UserInput.xlsx' (Sheet1) and fill in candidate Username and Password columns.
2. (Optional) Edit 'config.txt' to set MODE (visible/background), IGNORE_COMPLETION, intervals, or retries.
3. Double-click '{EXE_NAME}.exe' or run 'run.bat' (CLI flags override config.txt).
4. The bot will automatically:
   - Log candidates into https://iiiindia.in/login/index.php (with automatic retries on failure)
   - Keep active sessions on /my and click REFRESH TIMER every 2 minutes
   - Update 'UserInput.xlsx' and generate live 'UserInput_ExecutionStatus.html'
   - Click portal LOGOUT, archive Completed candidates, and delete completed Chrome session folders
5. Logs and failure screenshots are stored in 'Logs' and 'screenshots'.

To Stop:
Press Ctrl+C in the console window so active sessions log out cleanly.
"""
        )

    zip_base = os.path.join(DIST_DIR, f"{EXE_NAME}_Client_Package")
    shutil.make_archive(zip_base, "zip", PACKAGE_DIR)
    print(f"Client Package Ready: {os.path.abspath(PACKAGE_DIR)}")
    print(f"Zip Archive Ready:    {zip_base}.zip")


if __name__ == "__main__":
    verify_environment()
    build_executable()
    create_client_package()

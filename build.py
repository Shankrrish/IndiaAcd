"""
Build & Packaging Script for IndiaAcdBot.
Creates a standalone Windows .exe, updates dist/Client_Package/ safely (preserving
existing local test UserInput.xlsx / config.txt unless --reset-package is passed),
and builds a sanitized dist/IndiaAcdBot_Client_Package.zip from a clean staging folder.
"""
import argparse
import os
import shutil
import tempfile

import PyInstaller.__main__

from subtasks.reporting import create_blank_template

PROJECT_ROOT = os.path.dirname(os.path.abspath(__file__))
DIST_DIR = os.path.join(PROJECT_ROOT, "dist")
PACKAGE_DIR = os.path.join(DIST_DIR, "Client_Package")
EXE_NAME = "IndiaAcdBot"

README_TEXT = f"""IndiaAcdBot - III India Academy Automation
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
Press Ctrl+C in the console window to log out active sessions, close bot Chrome windows, and delete session folders.
"""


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


def _populate_package_dir(target_dir: str, built_exe: str, preserve_user_files: bool = False) -> None:
    """Populate a Client_Package folder; optionally preserve existing UserInput.xlsx and config.txt."""
    os.makedirs(target_dir, exist_ok=True)
    shutil.copy2(built_exe, os.path.join(target_dir, f"{EXE_NAME}.exe"))
    shutil.copy2(os.path.join(PROJECT_ROOT, ".env.example"), os.path.join(target_dir, ".env.example"))

    excel_dst = os.path.join(target_dir, "UserInput.xlsx")
    if not (preserve_user_files and os.path.exists(excel_dst)):
        create_blank_template(excel_dst)

    config_dst = os.path.join(target_dir, "config.txt")
    if not (preserve_user_files and os.path.exists(config_dst)):
        shutil.copy2(os.path.join(PROJECT_ROOT, "config.txt"), config_dst)

    os.makedirs(os.path.join(target_dir, "Logs"), exist_ok=True)
    os.makedirs(os.path.join(target_dir, "screenshots"), exist_ok=True)

    run_bat_path = os.path.join(target_dir, "run.bat")
    with open(run_bat_path, "w", encoding="utf-8") as fh:
        fh.write(f'@echo off\r\n"{EXE_NAME}.exe" %*\r\n')

    readme_path = os.path.join(target_dir, "README.txt")
    with open(readme_path, "w", encoding="utf-8") as fh:
        fh.write(README_TEXT)


def create_client_package(reset_package: bool = False) -> None:
    """Update local dist/Client_Package safely and build a sanitized zip archive."""
    built_exe = os.path.join(DIST_DIR, f"{EXE_NAME}.exe")
    if not os.path.exists(built_exe):
        raise FileNotFoundError(f"Expected built executable at: {built_exe}")

    if reset_package and os.path.exists(PACKAGE_DIR):
        shutil.rmtree(PACKAGE_DIR)

    _populate_package_dir(PACKAGE_DIR, built_exe, preserve_user_files=not reset_package)

    # Always create the deliverable .zip from a clean temporary staging folder
    # so zero local credentials, logs, or sessions ever enter the archive.
    zip_base = os.path.join(DIST_DIR, f"{EXE_NAME}_Client_Package")
    with tempfile.TemporaryDirectory() as staging_root:
        clean_stage = os.path.join(staging_root, "Client_Package")
        _populate_package_dir(clean_stage, built_exe, preserve_user_files=False)
        shutil.make_archive(zip_base, "zip", clean_stage)

    print(f"Client Package Ready: {os.path.abspath(PACKAGE_DIR)}")
    print(f"Zip Archive Ready:    {zip_base}.zip")


def parse_build_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Build IndiaAcdBot.exe and Client Package")
    parser.add_argument(
        "--reset-package",
        action="store_true",
        help="Wipe dist/Client_Package and regenerate blank UserInput.xlsx and default config.txt",
    )
    return parser.parse_args()


if __name__ == "__main__":
    opts = parse_build_args()
    verify_environment()
    build_executable()
    create_client_package(reset_package=opts.reset_package)

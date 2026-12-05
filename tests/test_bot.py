"""Unit tests for IndiaAcdBot parsing, retry/session cleanup, and Excel/HTML reporting."""
import json
import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import pandas as pd

from subtasks import config, monitor, portal
from subtasks.reporting import REQUIRED_COLUMNS, ExcelReport, clean_candidate_frame

EXACT_COURSE_HTML = """
<div>| Hi KASALA AKHILESH ANAND TRIBHUVAN</div>
<div class="d-flex align-items-start">
  <div class="w-100 text-truncate">
    <div class="text-muted muted d-flex mb-1 flex-wrap">
      <span class="sr-only">Course category</span>
      <span class="categoryname text-truncate">
        <b> Required hours: 75</b>
        <p class="dashhourclass">
          <b>Time Spent Hours: 110 Hours 1 Min</b><br>
          <b>Due Date: 22 Jan 2027</b>
        </p>
      </span>
    </div>
    <a href="https://iiiindia.in/course/view.php?id=22" class="aalink coursename mr-2">
      <span class="multiline">Corporate Agent Composite</span>
    </a>
  </div>
</div>
<a class="btn btn-warning" href="https://iiiindia.in/my"> REFRESH TIMER </a>
"""


class TestDashboardParsing(unittest.TestCase):
    def test_exact_completed_html(self):
        parsed = portal.parse_dashboard_html(EXACT_COURSE_HTML)
        self.assertTrue(parsed["valid"])
        self.assertEqual(parsed["candidate_name"], "KASALA AKHILESH ANAND TRIBHUVAN")
        self.assertEqual(parsed["required_minutes"], 75 * 60)
        self.assertEqual(parsed["spent_minutes"], 110 * 60 + 1)
        self.assertEqual(parsed["due_date"], "22 Jan 2027")
        self.assertEqual(parsed["progress_pct"], 100)
        self.assertTrue(parsed["completed"])

    def test_incomplete_hours(self):
        html = """
        <span class="categoryname">
          <b>Required hours: 50</b>
          <p class="dashhourclass">
            <b>Time Spent Hours: 12 Hours 30 Min</b><br>
            <b>Due Date: 15 Mar 2027</b>
          </p>
        </span>
        """
        parsed = portal.parse_dashboard_html(html)
        self.assertTrue(parsed["valid"])
        self.assertEqual(parsed["required_minutes"], 3000)
        self.assertEqual(parsed["spent_minutes"], 750)
        self.assertEqual(parsed["progress_pct"], 25)
        self.assertFalse(parsed["completed"])

    def test_iii_timer_fallback(self):
        html = """
        <span class="categoryname"><b>Required hours: 20</b></span>
        <div>III Timer: You have already spent : 10 Hours and 5 Minutes</div>
        """
        parsed = portal.parse_dashboard_html(html)
        self.assertTrue(parsed["valid"])
        self.assertEqual(parsed["required_minutes"], 1200)
        self.assertEqual(parsed["spent_minutes"], 605)
        self.assertFalse(parsed["completed"])


class TestReportingAndFiltering(unittest.TestCase):
    def test_blank_rows_filtered_and_password_hidden(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            rows = [
                {"Username": "user1@example.com", "Password": "secret1", "Status": "Refreshing"},
                {"Username": "user2@example.com", "Password": "secret2", "Status": ""},
            ] + [{"Username": None, "Password": None, "Status": None} for _ in range(20)]
            pd.DataFrame(rows, columns=REQUIRED_COLUMNS).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            reporter.update_status(
                "user1@example.com",
                "Refreshing",
                **{"Candidate Name": "User One", "Time Spent": "10h 0m", "Progress (%)": "20%"},
            )

            saved_s1 = clean_candidate_frame(pd.read_excel(excel_path, sheet_name="Sheet1", engine="openpyxl"))
            self.assertEqual(len(saved_s1), 2)

            html_path = os.path.join(tmp, "UserInput_ExecutionStatus.html")
            with open(html_path, encoding="utf-8") as fh:
                html_text = fh.read()
            self.assertIn("User One", html_text)
            self.assertNotIn("user1@example.com", html_text)
            self.assertNotIn("secret1", html_text)
            self.assertNotIn("secret2", html_text)
            self.assertIn('<div class="label">Total Candidates</div><div class="value">2</div>', html_text)

    def test_permission_error_resilience(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            pd.DataFrame(
                [{"Username": "user1@example.com", "Password": "secret", "Status": ""}],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            with patch("subtasks.reporting.pd.ExcelWriter", side_effect=PermissionError("Locked")):
                reporter.update_status("user1@example.com", "Refreshing", **{"Time Spent": "5h 0m"})

            html_path = os.path.join(tmp, "UserInput_ExecutionStatus.html")
            self.assertTrue(os.path.exists(html_path))
            with open(html_path, encoding="utf-8") as fh:
                self.assertIn("5h 0m", fh.read())


class TestRetryAndCompletionLifecycle(unittest.TestCase):
    def test_login_failure_retries_and_deletes_session(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            sessions_dir = os.path.join(tmp, "sessions")
            os.makedirs(sessions_dir, exist_ok=True)
            user = "fail@example.com"
            pd.DataFrame(
                [{"Username": user, "Password": "bad", "Status": ""}],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            mock_driver = MagicMock()

            def fake_create_driver(username, headless=False):
                path = os.path.join(sessions_dir, portal.sanitize_session_name(username))
                os.makedirs(path, exist_ok=True)
                return mock_driver

            with (
                patch.object(portal, "SESSIONS_DIR", sessions_dir),
                patch.object(config, "SESSIONS_DIR", sessions_dir),
                patch("subtasks.monitor.create_driver", side_effect=fake_create_driver),
                patch("subtasks.monitor.perform_login", return_value=("login_failed", "Invalid login")) as mock_login,
            ):
                monitor.run_monitor_loop(
                    [{"Username": user, "Password": "bad"}],
                    reporter,
                    poll_seconds=0,
                    retry_delay=0,
                    max_retries=3,
                )

            self.assertEqual(mock_login.call_count, 3)
            self.assertFalse(os.path.exists(os.path.join(sessions_dir, portal.sanitize_session_name(user))))
            s1 = pd.read_excel(excel_path, sheet_name="Sheet1", engine="openpyxl")
            self.assertEqual(s1.iloc[0]["Status"], "Login Failed")

    def test_completion_logs_out_archives_and_deletes_session(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            sessions_dir = os.path.join(tmp, "sessions")
            os.makedirs(sessions_dir, exist_ok=True)
            user = "done@example.com"
            pd.DataFrame(
                [{"Username": user, "Password": "good", "Status": ""}],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            mock_driver = MagicMock()
            mock_driver.current_url = "https://iiiindia.in/my"

            def fake_create_driver(username, headless=False):
                path = os.path.join(sessions_dir, portal.sanitize_session_name(username))
                os.makedirs(path, exist_ok=True)
                return mock_driver

            incomplete_metrics = {
                "valid": True,
                "candidate_name": "TEST USER",
                "required_minutes": 4500,
                "spent_minutes": 4440,
                "required_display": "75h 0m",
                "spent_display": "74h 0m",
                "due_date": "22 Jan 2027",
                "progress_pct": 98,
                "completed": False,
            }
            complete_metrics = {
                **incomplete_metrics,
                "spent_minutes": 4501,
                "spent_display": "75h 1m",
                "progress_pct": 100,
                "completed": True,
            }

            with (
                patch.object(portal, "SESSIONS_DIR", sessions_dir),
                patch.object(config, "SESSIONS_DIR", sessions_dir),
                patch("subtasks.monitor.create_driver", side_effect=fake_create_driver),
                patch("subtasks.monitor.perform_login", return_value=("success", "Logged In")),
                patch("subtasks.monitor.is_logged_out", return_value=False),
                patch("subtasks.monitor.read_dashboard_timer", side_effect=[incomplete_metrics, complete_metrics]),
                patch("subtasks.monitor.click_refresh_timer", return_value=True) as mock_refresh,
                patch("subtasks.monitor.perform_clean_logout", return_value=True) as mock_logout,
            ):
                monitor.run_monitor_loop(
                    [{"Username": user, "Password": "good"}],
                    reporter,
                    refresh_interval=0,
                    poll_seconds=0,
                )

            mock_refresh.assert_called_once()
            mock_logout.assert_called_once_with(mock_driver)
            mock_driver.quit.assert_called_once()
            self.assertFalse(os.path.exists(os.path.join(sessions_dir, portal.sanitize_session_name(user))))

            s1 = clean_candidate_frame(pd.read_excel(excel_path, sheet_name="Sheet1", engine="openpyxl"))
            arch = clean_candidate_frame(pd.read_excel(excel_path, sheet_name="Archive", engine="openpyxl"))
            self.assertEqual(len(s1), 0)
            self.assertEqual(len(arch), 1)
            self.assertEqual(arch.iloc[0]["Status"], "Completed")
            self.assertEqual(arch.iloc[0]["Progress (%)"], "100%")


class TestConfigDefaults(unittest.TestCase):
    def test_config_txt_defaults_and_override(self):
        self.assertFalse(config.DEFAULT_HEADLESS)
        self.assertFalse(config.DEFAULT_IGNORE_COMPLETION)
        self.assertEqual(config.REFRESH_INTERVAL_SECONDS, 120)


class TestCrashRestoreAndShutdown(unittest.TestCase):
    def test_clear_crash_restore_flag_updates_preferences(self):
        with tempfile.TemporaryDirectory() as tmp:
            default_dir = os.path.join(tmp, "Default")
            os.makedirs(default_dir, exist_ok=True)
            prefs_path = os.path.join(default_dir, "Preferences")
            with open(prefs_path, "w", encoding="utf-8") as fh:
                json.dump({"profile": {"exit_type": "Crashed", "exited_cleanly": False}}, fh)

            portal._clear_crash_restore_flag(tmp)
            with open(prefs_path, encoding="utf-8") as fh:
                updated = json.load(fh)
            self.assertEqual(updated["profile"]["exit_type"], "Normal")
            self.assertTrue(updated["profile"]["exited_cleanly"])

    def test_graceful_shutdown_calls_logout_quit_and_session_kill(self):
        mock_driver = MagicMock()
        mock_driver.service.process.poll.return_value = None
        sessions = [{"driver": mock_driver, "username": "u@example.com"}]
        with (
            patch("subtasks.monitor.perform_clean_logout", return_value=True) as mock_logout,
            patch("subtasks.monitor.kill_session_browsers") as mock_kill,
        ):
            monitor.graceful_shutdown(sessions)

        mock_logout.assert_called_once_with(mock_driver, timeout=2)
        mock_driver.quit.assert_called_once()
        mock_driver.service.process.kill.assert_called_once()
        mock_kill.assert_called_once()
        self.assertEqual(sessions, [])


if __name__ == "__main__":
    unittest.main()

"""Unit tests for IndiaAcdBot parsing, retry/session cleanup, and Excel/HTML reporting."""
import json
import os
import sys
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import pandas as pd

import main as bot_main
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

    def test_permission_error_retains_archived_rows_until_unlocked(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            pd.DataFrame(
                [
                    {"Username": "u1@example.com", "Password": "p1", "Status": "Refreshing"},
                    {"Username": "u2@example.com", "Password": "p2", "Status": "Refreshing"},
                ],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            with patch("subtasks.reporting.pd.ExcelWriter", side_effect=PermissionError("Locked")):
                reporter.archive_user("u1@example.com", final_status="Completed")

            # Subsequent update once unlocked must flush the cached Archive + Sheet1 without losing u1
            reporter.update_status("u2@example.com", "Refreshing", **{"Time Spent": "1h 0m"})
            s1 = clean_candidate_frame(pd.read_excel(excel_path, sheet_name="Sheet1", engine="openpyxl", dtype=str, keep_default_na=False))
            arch = clean_candidate_frame(pd.read_excel(excel_path, sheet_name="Archive", engine="openpyxl", dtype=str, keep_default_na=False))
            self.assertEqual(list(s1["Username"]), ["u2@example.com"])
            self.assertEqual(list(arch["Username"]), ["u1@example.com"])
            self.assertEqual(arch.iloc[0]["Status"], "Completed")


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
                patch("subtasks.monitor.kill_user_browser"),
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

    def test_after_refresh_logged_out_triggers_immediate_in_place_relogin(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            sessions_dir = os.path.join(tmp, "sessions")
            os.makedirs(sessions_dir, exist_ok=True)
            user = "relogin@example.com"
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
                "candidate_name": "RELOGIN USER",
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
                "spent_minutes": 4505,
                "spent_display": "75h 5m",
                "progress_pct": 100,
                "completed": True,
            }

            with (
                patch.object(portal, "SESSIONS_DIR", sessions_dir),
                patch.object(config, "SESSIONS_DIR", sessions_dir),
                patch("subtasks.monitor.create_driver", side_effect=fake_create_driver) as mock_create,
                patch("subtasks.monitor.perform_login", return_value=("success", "Logged In")) as mock_login,
                patch("subtasks.monitor.is_logged_out", return_value=False),
                # Refresh returns False (simulating session logged out / Login button visible after refresh)
                patch("subtasks.monitor.click_refresh_timer", return_value=False),
                patch("subtasks.monitor.read_dashboard_timer", side_effect=[incomplete_metrics, complete_metrics]),
                patch("subtasks.monitor.perform_clean_logout", return_value=True) as mock_logout,
                patch("subtasks.monitor.kill_user_browser"),
            ):
                monitor.run_monitor_loop(
                    [{"Username": user, "Password": "good"}],
                    reporter,
                    refresh_interval=0,
                    poll_seconds=0,
                )

            # Browser created once; re-login happened in-place (2 total perform_login calls: initial + relogin)
            mock_create.assert_called_once()
            self.assertEqual(mock_login.call_count, 2)
            mock_logout.assert_called_once_with(mock_driver)
            self.assertFalse(os.path.exists(os.path.join(sessions_dir, portal.sanitize_session_name(user))))

    def test_refresh_exception_or_invalid_metrics_triggers_automatic_relogin(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            sessions_dir = os.path.join(tmp, "sessions")
            os.makedirs(sessions_dir, exist_ok=True)
            user = "err_refresh@example.com"
            pd.DataFrame(
                [{"Username": user, "Password": "good", "Status": ""}],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            mock_driver = MagicMock()
            mock_driver.current_url = "https://iiiindia.in/my"

            incomplete_metrics = {
                "valid": True,
                "candidate_name": "ERR USER",
                "required_minutes": 4500,
                "spent_minutes": 4440,
                "required_display": "75h 0m",
                "spent_display": "74h 0m",
                "due_date": "22 Jan 2027",
                "progress_pct": 98,
                "completed": False,
            }
            complete_metrics = {**incomplete_metrics, "spent_minutes": 4505, "spent_display": "75h 5m", "progress_pct": 100, "completed": True}

            with (
                patch.object(portal, "SESSIONS_DIR", sessions_dir),
                patch.object(config, "SESSIONS_DIR", sessions_dir),
                patch("subtasks.monitor.create_driver", return_value=mock_driver) as mock_create,
                patch("subtasks.monitor.perform_login", return_value=("success", "Logged In")) as mock_login,
                patch("subtasks.monitor.is_logged_out", return_value=False),
                # Simulate refresh throwing an exception (timeout/network failure during refresh)
                patch("subtasks.monitor.click_refresh_timer", side_effect=RuntimeError("Refresh timeout")),
                patch("subtasks.monitor.read_dashboard_timer", side_effect=[incomplete_metrics, complete_metrics]),
                patch("subtasks.monitor.perform_clean_logout", return_value=True),
                patch("subtasks.monitor.kill_user_browser"),
            ):
                monitor.run_monitor_loop(
                    [{"Username": user, "Password": "good"}],
                    reporter,
                    refresh_interval=0,
                    poll_seconds=0,
                )

            mock_create.assert_called_once()
            self.assertEqual(mock_login.call_count, 2)

    def test_retry_queue_reserves_slot_so_pending_candidates_do_not_starve_relogin(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            sessions_dir = os.path.join(tmp, "sessions")
            os.makedirs(sessions_dir, exist_ok=True)
            pd.DataFrame(
                [
                    {"Username": "u1@example.com", "Password": "p1", "Status": ""},
                    {"Username": "u2@example.com", "Password": "p2", "Status": ""},
                ],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            login_order = []

            def fake_login(drv, username, password):
                login_order.append(username)
                # u1 fails its 1st attempt, succeeds on its 2nd attempt before u2 starts
                if username == "u1@example.com" and login_order.count("u1@example.com") == 1:
                    return ("error", "Transient network drop")
                return ("success", "Logged In")

            complete_metrics = {
                "valid": True,
                "candidate_name": "DONE",
                "required_minutes": 4500,
                "spent_minutes": 4505,
                "required_display": "75h 0m",
                "spent_display": "75h 5m",
                "due_date": "22 Jan 2027",
                "progress_pct": 100,
                "completed": True,
            }

            with (
                patch.object(portal, "SESSIONS_DIR", sessions_dir),
                patch.object(config, "SESSIONS_DIR", sessions_dir),
                patch("subtasks.monitor.create_driver", return_value=MagicMock()),
                patch("subtasks.monitor.perform_login", side_effect=fake_login),
                patch("subtasks.monitor.read_dashboard_timer", return_value=complete_metrics),
                patch("subtasks.monitor.perform_clean_logout", return_value=True),
                patch("subtasks.monitor.kill_user_browser"),
            ):
                monitor.run_monitor_loop(
                    [{"Username": "u1@example.com", "Password": "p1"}, {"Username": "u2@example.com", "Password": "p2"}],
                    reporter,
                    max_concurrent=1,
                    retry_delay=1,
                    poll_seconds=1,
                )

            # u1 must finish retrying and re-login BEFORE u2 takes the single concurrency slot
            self.assertEqual(login_order, ["u1@example.com", "u1@example.com", "u2@example.com"])


class TestConfigAndMainFlow(unittest.TestCase):
    def test_config_txt_defaults_and_override(self):
        self.assertFalse(config.DEFAULT_HEADLESS)
        self.assertFalse(config.DEFAULT_IGNORE_COMPLETION)
        self.assertEqual(config.REFRESH_INTERVAL_SECONDS, 120)

    def test_cli_boolean_optional_action_override(self):
        with (
            patch.object(bot_main, "DEFAULT_IGNORE_COMPLETION", True),
            patch.object(sys, "argv", ["main.py", "--no-ignore-completion"]),
        ):
            self.assertFalse(bot_main.parse_args().ignore_completion)
        with (
            patch.object(bot_main, "DEFAULT_IGNORE_COMPLETION", True),
            patch.object(sys, "argv", ["main.py"]),
        ):
            self.assertTrue(bot_main.parse_args().ignore_completion)

    def test_main_ignore_completion_numeric_password_and_duplicate_dedup(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            df = pd.DataFrame(
                [
                    {"Username": "u1@example.com", "Password": 987654, "Status": "Completed"},
                    {"Username": "u1@example.com", "Password": 987654, "Status": ""},
                    {"Username": "u2@example.com", "Password": None, "Status": ""},
                ],
                columns=REQUIRED_COLUMNS,
            )
            df.to_excel(excel_path, sheet_name="Sheet1", index=False)

            captured = {}

            def fake_monitor(eligible, reporter, **kwargs):
                captured["eligible"] = eligible

            with (
                patch.object(sys, "argv", ["main.py", "--excel", excel_path, "--ignore-completion"]),
                patch("main.run_monitor_loop", side_effect=fake_monitor),
                patch("main.graceful_shutdown"),
            ):
                bot_main.main()

            self.assertEqual(len(captured["eligible"]), 2)
            self.assertEqual(captured["eligible"][0]["Username"], "u1@example.com")
            self.assertEqual(captured["eligible"][0]["Password"], "987654")
            self.assertEqual(captured["eligible"][1]["Username"], "u2@example.com")
            self.assertEqual(captured["eligible"][1]["Password"], "")

    def test_missing_password_fails_fast_without_launching_browser(self):
        with tempfile.TemporaryDirectory() as tmp:
            excel_path = os.path.join(tmp, "UserInput.xlsx")
            pd.DataFrame(
                [{"Username": "nopass@example.com", "Password": "", "Status": ""}],
                columns=REQUIRED_COLUMNS,
            ).to_excel(excel_path, sheet_name="Sheet1", index=False)

            reporter = ExcelReport(excel_path)
            with patch("subtasks.monitor.create_driver") as mock_create:
                res = monitor.initialize_session({"Username": "nopass@example.com", "Password": ""}, reporter)

            self.assertIsNone(res)
            mock_create.assert_not_called()
            s1 = pd.read_excel(excel_path, sheet_name="Sheet1", engine="openpyxl", dtype=str, keep_default_na=False)
            self.assertEqual(s1.iloc[0]["Status"], "Login Failed")
            self.assertIn("Missing Password", s1.iloc[0]["Exception"])


class TestPortalVisibilityAndShutdown(unittest.TestCase):
    def test_safe_click_skips_hidden_element_and_clicks_visible(self):
        hidden_el = MagicMock()
        hidden_el.is_displayed.return_value = False
        hidden_el.is_enabled.return_value = True

        visible_el = MagicMock()
        visible_el.is_displayed.return_value = True
        visible_el.is_enabled.return_value = True

        mock_driver = MagicMock()
        mock_driver.find_elements.return_value = [hidden_el, visible_el]

        ok = portal.safe_click(mock_driver, ("xpath", "//a"), timeout=1, max_retries=1)
        self.assertTrue(ok)
        hidden_el.click.assert_not_called()
        visible_el.click.assert_called_once()

    def test_is_logged_out_false_on_logout_confirm_page_and_true_when_login_btn_visible(self):
        mock_driver = MagicMock()
        mock_driver.current_url = "https://iiiindia.in/login/logout.php"
        mock_driver.find_elements.return_value = []
        self.assertFalse(portal.is_logged_out(mock_driver))

        mock_driver.current_url = "https://iiiindia.in/login/index.php"
        self.assertTrue(portal.is_logged_out(mock_driver))

        # Public homepage with visible 'Log in' link/button
        login_link = MagicMock()
        login_link.is_displayed.return_value = True
        login_link.is_enabled.return_value = True
        mock_driver.current_url = "https://iiiindia.in/"
        mock_driver.find_elements.side_effect = lambda by, sel: [] if sel in ("loginbtn", "username") else [login_link]
        self.assertTrue(portal.is_logged_out(mock_driver))

    def test_delete_all_sessions_removes_all_user_folders(self):
        with tempfile.TemporaryDirectory() as tmp:
            os.makedirs(os.path.join(tmp, "user_a", "Default"), exist_ok=True)
            os.makedirs(os.path.join(tmp, "user_b", "Default"), exist_ok=True)
            self.assertTrue(portal.delete_all_sessions(sessions_dir=tmp))
            self.assertEqual(os.listdir(tmp), [])

    def test_perform_clean_logout_two_step_continue_post(self):
        state = {"url": "https://iiiindia.in/my", "logged_out": False}
        confirm_btn = MagicMock()
        confirm_btn.is_displayed.return_value = True
        confirm_btn.is_enabled.return_value = True

        mock_driver = MagicMock()
        type(mock_driver).current_url = unittest.mock.PropertyMock(side_effect=lambda: state["url"])

        def fake_safe_click(drv, locator, timeout=6, max_retries=2):
            xpath = locator[1]
            if "LOGOUT" in xpath:
                state["url"] = "https://iiiindia.in/login/logout.php"
                return True
            if "Continue" in xpath:
                state["url"] = "https://iiiindia.in/"
                state["logged_out"] = True
                return True
            return False

        def fake_find_first_visible(drv, locator):
            if state["url"].endswith("logout.php") and not state["logged_out"]:
                return confirm_btn
            return False

        def fake_find_elements(by, sel):
            if sel in ("loginbtn", "username"):
                return []
            return [] if state["logged_out"] else [MagicMock()]

        mock_driver.find_elements.side_effect = fake_find_elements

        with (
            patch("subtasks.portal.safe_click", side_effect=fake_safe_click) as mock_click,
            patch("subtasks.portal._find_first_visible", side_effect=fake_find_first_visible),
            patch("subtasks.portal.EC.staleness_of", return_value=lambda d: True),
        ):
            ok = portal.perform_clean_logout(mock_driver, timeout=2)

        self.assertTrue(ok)
        self.assertEqual(mock_click.call_count, 2)
        self.assertEqual(state["url"], "https://iiiindia.in/")

    def test_perform_clean_logout_navigates_to_sesskey_href_fallback(self):
        anchor = MagicMock()
        anchor.get_attribute.return_value = "https://iiiindia.in/login/logout.php?sesskey=abc123"
        state = {"url": "https://iiiindia.in/my"}

        mock_driver = MagicMock()
        type(mock_driver).current_url = unittest.mock.PropertyMock(side_effect=lambda: state["url"])
        mock_driver.find_elements.side_effect = lambda by, sel: [] if sel in ("loginbtn", "username") else [anchor]
        mock_driver.get.side_effect = lambda url: state.update({"url": "https://iiiindia.in/login/index.php"})

        with (
            patch("subtasks.portal.safe_click", return_value=False),
            patch("subtasks.portal._find_first_visible", return_value=False),
        ):
            ok = portal.perform_clean_logout(mock_driver, timeout=1)

        self.assertTrue(ok)
        mock_driver.get.assert_called_once_with("https://iiiindia.in/login/logout.php?sesskey=abc123")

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

    def test_graceful_shutdown_passes_driver_pids_and_calls_kill_and_deletes_sessions(self):
        mock_driver = MagicMock()
        mock_driver.service.process.pid = 4321
        mock_driver.service.process.poll.return_value = 0
        sessions = [{"driver": mock_driver, "username": "u@example.com"}]
        with (
            patch("subtasks.monitor.perform_clean_logout", return_value=True) as mock_logout,
            patch("subtasks.monitor.kill_session_browsers") as mock_kill,
            patch("subtasks.monitor.delete_all_sessions") as mock_del_all,
        ):
            monitor.graceful_shutdown(sessions)

        mock_logout.assert_called_once_with(mock_driver, timeout=8)
        mock_driver.quit.assert_called_once()
        mock_kill.assert_called_once_with(driver_pids=[4321])
        mock_del_all.assert_called_once()
        self.assertEqual(sessions, [])

    def test_kill_session_browsers_uses_tree_kill_and_literal_indexof(self):
        with (
            patch.object(portal.sys, "platform", "win32"),
            patch("subtasks.portal.subprocess.run") as mock_run,
        ):
            portal.kill_session_browsers(sessions_dir=r"C:\Bots [Prod]\sessions", driver_pids=[999])

        self.assertEqual(mock_run.call_count, 2)
        self.assertEqual(mock_run.call_args_list[0].args[0], ["taskkill", "/F", "/T", "/PID", "999"])
        ps_cmd = mock_run.call_args_list[1].args[0][3]
        self.assertIn("IndexOf", ps_cmd)
        self.assertNotIn("-like", ps_cmd)


if __name__ == "__main__":
    unittest.main()

import json
import os
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, call, patch

import open_1c
from one_c_exports import BETA_URL, GAMMA_URL, ALPHA_URL
from report_companies import BETA, GAMMA, ALPHA

PERIOD = date(2026, 11, 23), date(2026, 12, 4)


def browser_context():
    context = Mock(pages=[])
    navigation = Mock()

    def new_page():
        page = Mock(url="about:blank")

        def navigate(url, **_):
            navigation(url)
            page.url = url

        page.goto.side_effect = navigate
        context.pages.append(page)
        return page

    context.new_page.side_effect = new_page
    new_page()
    return context, navigation


def export_file(directory, name):
    path = directory / name
    path.touch()
    return path


def cash_and_balance(page, first, last, directory):
    return export_file(directory, "source-cash.xlsx"), export_file(directory, "source-balance.xlsx")


@unittest.skipUnless(os.name == "nt", "Automatic collection is only available on Windows.")
class SelectionHostTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory()))
        self.enterContext(patch.dict(os.environ, LOCALAPPDATA=str(self.root)))
        self.enterContext(patch("open_1c.FROZEN", False))
        self.enterContext(patch("open_1c.sync_playwright", side_effect=AssertionError("Real browser requested")))
        self.alpha_export = Mock(side_effect=cash_and_balance)
        self.beta_export = Mock(side_effect=lambda page, first, last, directory: export_file(directory, "source-beta.xlsx"))
        self.gamma_export = Mock(side_effect=cash_and_balance)
        self.enterContext(patch("open_1c.run_path", return_value={
            "export_period": self.alpha_export,
            "export_beta_balance": self.beta_export,
            "export_gamma_period": self.gamma_export,
        }))

    def job_folder(self, name):
        staging = open_1c.browser_directory() / f"run-{name}"
        staging.mkdir()
        return staging

    def test_cold_start_opens_and_exports_beta_and_gamma_without_alpha_car(self):
        context, navigation = browser_context()
        staging = self.job_folder("cold")
        with patch("open_1c.sync_playwright"), patch("open_1c.launch_report_browser", return_value=context), \
                patch("open_1c.needs_login", return_value=False) as login, \
                patch("open_1c.start_browser_host", side_effect=AssertionError("Unexpected interactive login")):
            open_1c.export_in_background(*PERIOD, staging, companies=(BETA, GAMMA))

        self.assertEqual(navigation.call_args_list, [call(BETA_URL), call(GAMMA_URL)])
        _, beta, gamma = context.pages
        self.assertEqual(login.call_args_list, [call(beta, database_url=BETA_URL), call(gamma, database_url=GAMMA_URL)])
        self.alpha_export.assert_not_called()
        self.beta_export.assert_called_once_with(beta, *PERIOD, staging)
        self.gamma_export.assert_called_once_with(gamma, *PERIOD, staging / "gamma")
        context.close.assert_called_once_with()

    def test_existing_window_applies_each_request_and_checks_the_completed_companies(self):
        context, navigation = browser_context()
        marker = open_1c.browser_directory() / f"{open_1c.HOST_PREFIX}{'a' * 32}.active"
        marker.touch()
        pages = {}
        first = self.job_folder("first")
        second = self.job_folder("second")
        initial_page = context.pages[0]

        def answer(staging, running, progress):
            request = staging / marker.with_suffix(".json").name
            data = json.loads(request.read_text(encoding="utf-8"))
            self.assertEqual(data, {"dates": [day.isoformat() for day in PERIOD],
                                    "companies": [GAMMA] if staging == first else [ALPHA, GAMMA]})
            initial_page.wait_for_timeout.side_effect = [None, StopIteration]
            with self.assertRaises(StopIteration):
                open_1c.serve_window(context, marker, pages)
            self.assertFalse(request.exists())
            return json.loads((staging / "result.json").read_text(encoding="utf-8"))

        with patch("open_1c.host_is_running", side_effect=lambda path: path == marker), \
                patch("open_1c.wait_result", side_effect=answer) as result, \
                patch("open_1c.needs_login", return_value=False) as login:
            self.assertTrue(open_1c.request_existing_host(PERIOD, first, companies=(GAMMA,)))
            self.assertTrue(open_1c.request_existing_host(PERIOD, second, companies=(ALPHA, GAMMA)))
            result.side_effect = None
            result.return_value = {"error": None, "completed_companies": [ALPHA, GAMMA]}
            with self.assertRaisesRegex(RuntimeError, "не подтвердило выгрузку выбранных баз"):
                open_1c.request_existing_host(PERIOD, self.job_folder("mismatch"), companies=(GAMMA,))

        self.assertEqual(navigation.call_args_list, [call(GAMMA_URL), call(ALPHA_URL)])
        gamma, record = pages[GAMMA_URL], pages[ALPHA_URL]
        self.assertEqual(login.call_args_list, [call(gamma, database_url=GAMMA_URL),
                                                call(record, database_url=ALPHA_URL),
                                                call(gamma, database_url=GAMMA_URL)])
        self.beta_export.assert_not_called()
        self.alpha_export.assert_called_once_with(record, *PERIOD, second)
        self.assertEqual(self.gamma_export.call_args_list, [call(gamma, *PERIOD, first / "gamma"),
                                                             call(gamma, *PERIOD, second / "gamma")])

    def test_login_child_preserves_the_selection_through_command_line_and_window_job(self):
        cold, cold_navigation = browser_context()
        visible, visible_navigation = browser_context()
        staging = self.job_folder("login")

        def run_child(period, directory, *, companies):
            return int(open_1c.run_window_job(visible, {}, period, directory, companies=companies) is not None)

        def launch_child(args, **_):
            self.assertEqual(args[args.index("--host-companies") + 1:], [GAMMA])
            self.assertEqual(open_1c.main(args[2:]), 0)
            return Mock(poll=Mock(return_value=0))

        with patch("open_1c.sync_playwright"), patch("open_1c.launch_report_browser", return_value=cold), \
                patch("open_1c.needs_login", side_effect=[True, True, False]) as login, \
                patch("open_1c.subprocess.Popen", side_effect=launch_child) as child, \
                patch("open_1c.host_browser", side_effect=run_child) as host, \
                patch("open_1c.show_for_input") as show:
            open_1c.export_in_background(*PERIOD, staging, companies=(GAMMA,))

        self.assertEqual(cold_navigation.call_args_list, [call(GAMMA_URL)])
        self.assertEqual(visible_navigation.call_args_list, [call(GAMMA_URL)])
        cold_gamma, visible_gamma = cold.pages[-1], visible.pages[-1]
        self.assertEqual(login.call_args_list, [call(cold_gamma, database_url=GAMMA_URL),
                                                call(visible_gamma, database_url=GAMMA_URL),
                                                call(visible_gamma, database_url=GAMMA_URL, wait_for_user=True)])
        self.alpha_export.assert_not_called()
        self.beta_export.assert_not_called()
        self.gamma_export.assert_called_once_with(visible_gamma, *PERIOD, staging / "gamma")
        child.assert_called_once()
        host.assert_called_once_with(PERIOD, staging, companies=(GAMMA,))
        show.assert_called_once_with(visible_gamma)

    def test_running_v7_keeps_its_profile_and_receives_no_selected_request(self):
        previous = open_1c.browser_directory()
        old_marker = previous / f"host-v7-{'b' * 32}.active"
        old_marker.touch()
        old_profile = previous / "chrome-profile"
        old_profile.mkdir()
        old_session = old_profile / "session-test"
        old_session.write_text("existing session", encoding="utf-8")

        with patch("open_1c.host_is_running", side_effect=lambda path: path == old_marker):
            staging = self.job_folder("upgrade")
            self.assertEqual(staging.parent, previous.with_name("background-v8"))
            self.assertFalse(open_1c.request_existing_host(PERIOD, staging, companies=(GAMMA,)))

        self.assertEqual(list(staging.iterdir()), [])
        self.assertEqual(set(previous.iterdir()), {old_marker, old_profile})
        self.assertEqual(old_session.read_text(encoding="utf-8"), "existing session")

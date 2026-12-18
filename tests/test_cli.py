import os
import json
import subprocess
import sys
import time
import unittest
from concurrent.futures import ThreadPoolExecutor
from contextlib import ExitStack, chdir, redirect_stderr, redirect_stdout
from datetime import date
from hashlib import sha256
from io import StringIO
from importlib import util
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from threading import Barrier, Event
from unittest.mock import Mock, patch
from uuid import uuid4

from openpyxl import load_workbook

from chrome_support import requires_chrome
from open_1c import (
    EXPORT_SOURCE, HOST_PREFIX, ONE_C_URL, browser_directory, collect_period, export_in_background, generate_period,
    main, needs_login, publish_reports, report_page, report_period_label, request_existing_host, single_browser_run,
    start_browser_host, write_signal,
)
from one_c_exports import BETA_URL, GAMMA_URL


class DeliveryTests(unittest.TestCase):
    month = date(2026, 10, 1)

    def setUp(self):
        self.enterContext(patch("open_1c.RUN_MUTEX", rf"Local\fin_report.test.{uuid4().hex}"))

    def test_gui_and_console_save_beside_script_when_launched_elsewhere(self):
        script_dir = Path(__file__).resolve().parents[1]
        with TemporaryDirectory() as temp, chdir(temp):
            with patch("report_ui.run", return_value=0) as gui:
                self.assertEqual(main(["--gui"]), 0)
                gui.assert_called_once_with(script_dir)
            saved = Path(temp) / "комплект"
            saved.mkdir()
            files = [saved / f"{name}.xlsx" for name in ("Alpha", "Beta", "Gamma")]
            for path in files:
                path.touch()
            with patch("open_1c.collect_period", return_value=saved) as collect, redirect_stdout(StringIO()) as stdout:
                self.assertEqual(main(["--month", "2026-10"]), 0)
                for path in files:
                    self.assertIn(str(path), stdout.getvalue().splitlines())
                self.assertEqual(collect.call_args.args[-1], script_dir)
                self.assertEqual(main(["--month", "2026-10", "--output-dir", temp]), 0)
                self.assertEqual(collect.call_args.args[-1], Path(temp))

    def test_two_concurrent_publications_preserve_empty_and_full_folders(self):
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            occupied = folder / "Финансовый отчёт по ТС 10.2026 (на сверку)"
            occupied.mkdir()
            previous = folder / f"{occupied.name} (2)"
            previous.mkdir()
            previous_file = previous / "предыдущий отчёт.xlsx"
            previous_file.write_bytes(b"previous")
            drafts = [folder / "first.tmp", folder / "second.tmp"]
            for draft in drafts:
                draft.mkdir()
                (draft / "Alpha.xlsx").write_bytes(draft.name.encode())
                (draft / "Beta.xlsx").write_bytes(draft.name.encode())
            both_reached_rename = Barrier(len(drafts), timeout=5)
            real_rename = Path.rename

            def race_rename(draft, destination):
                if destination == folder / f"{occupied.name} (3)":
                    both_reached_rename.wait()
                return real_rename(draft, destination)

            with patch.object(Path, "rename", race_rename), ThreadPoolExecutor(max_workers=2) as pool:
                results = list(pool.map(lambda draft: publish_reports(draft, folder, "10.2026"), drafts))
            self.assertEqual(set(results), {folder / f"{occupied.name} ({number})" for number in (3, 4)})
            self.assertEqual(list(occupied.iterdir()), [])
            self.assertEqual(previous_file.read_bytes(), b"previous")
            for draft, result in zip(drafts, results):
                self.assertFalse(draft.exists())
                self.assertEqual({path.name: path.read_bytes() for path in result.iterdir()}, {
                    "Beta.xlsx": draft.name.encode(), "Alpha.xlsx": draft.name.encode(),
                })

    def test_saved_exports_accept_each_optional_source_independently_for_the_selected_period(self):
        from openpyxl import Workbook
        from test_cash_movements import HEADERS
        from test_financial_report import make_balance
        from test_one_c_exports import write_payout_files

        with TemporaryDirectory() as temp:
            folder = Path(temp)
            cash, balances, topups = (folder / name for name in ("касса.xlsx", "баланс.xlsx", "пополнения.xlsx"))
            wb = Workbook()
            wb.active.append(HEADERS)
            wb.active.append([None, "Прочее", None, "Компенсация", 1, None, "12.10.2026"])
            wb.save(cash)
            wb.close()
            make_balance(balances)
            wb = Workbook()
            wb.active.append(["Период:", "12.10.2026 — 14.10.2026"])
            wb.active.append(["Электронный кошелек", "Поступило на баланс", "Комиссия", None])
            wb.active.append([None, None, "Платежной системы", "Парка"])
            wb.active.append(["Итого", 100, 4.12, 11.25])
            wb.save(topups)
            wb.close()
            write_payout_files(folder, date(2026, 10, 14))
            qiwi = ["--qiwi", str(folder / "qiwi.xlsx")]
            receipts = ["--receipts", str(folder / "receipts.xlsx")]
            fees = ["--topups", str(topups)]
            cases = [
                ([], (None, None, None, None)),
                (fees, (None, -4.12, 11.25, None)),
                (qiwi, (1200.25, None, None, None)),
                (receipts, (None, None, None, 3200.30)),
                (fees + qiwi + receipts, (1200.25, -4.12, 11.25, 3200.30)),
            ]
            for index, (extra, expected) in enumerate(cases):
                output = folder / f"сборка-{index}"
                args = ["--date-from", "2026-10-12", "--date-to", "2026-10-14", "--cash", str(cash),
                        "--balances", str(balances), "--output-dir", str(output), *extra]
                self.assertEqual(main(args), 0)
                report_dir, = output.iterdir()
                path, = report_dir.iterdir()
                self.assertEqual(path.name, "Финансовый отчёт по ТС Alpha 12.10.2026 — 14.10.2026.xlsx")
                result = load_workbook(path, read_only=True)
                try:
                    self.assertEqual(result.active.title, "Отчет")
                    self.assertEqual(tuple(result.active[f"{column}2"].value for column in "QRST"), expected)
                finally:
                    result.close()
            saved_bytes = path.read_bytes()
            invalid = Workbook()
            invalid.active.append(["Таблица без колонки Описание"])
            invalid.save(folder / "receipts.xlsx")
            invalid.close()
            with redirect_stderr(StringIO()) as err:
                self.assertEqual(main(args), 1)
            self.assertIn("приходных кассовых ордеров", err.getvalue())
            self.assertEqual(list(output.iterdir()), [report_dir])
            self.assertEqual(path.read_bytes(), saved_bytes)

    def test_failure_in_second_book_does_not_publish_partial_set(self):
        def fail_after_write(draft, first, last, company, amounts, detail):
            draft.write_bytes(company.encode())
            if company == "Beta":
                raise ValueError("test")

        with TemporaryDirectory() as temp:
            folder = Path(temp)
            cash = folder / "cash.xlsx"
            balances = folder / "balances.xlsx"
            beta_balances = folder / "beta-balances.xlsx"
            cash.touch()
            balances.touch()
            beta_balances.touch()
            out = folder / "out"
            details = {"Alpha": None, "Beta": None}
            with patch("cash_movements.read_cash_period"), \
                    patch("report_amounts.prepare_reports", return_value=({}, details)), \
                    patch("company_report.write_company_report", side_effect=fail_after_write) as writer:
                with self.assertRaisesRegex(ValueError, "test"):
                    generate_period(cash, balances, self.month, date(2026, 10, 31), out,
                                    beta_balances_path=beta_balances)
                self.assertEqual([call.args[3] for call in writer.call_args_list], ["Alpha", "Beta"])
            self.assertEqual(list(out.iterdir()), [])

    def test_period_file_names_use_russian_dates(self):
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            for first, last, label in [
                (date(2026, 1, 1), date(2026, 1, 31), "01.2026"),
                (date(2026, 10, 30), date(2026, 11, 2), "30.10.2026 — 02.11.2026"),
                (date(2026, 11, 2), date(2026, 11, 2), "02.11.2026"),
            ]:
                draft = folder / "draft"
                draft.mkdir()
                (draft / "отчёт.xlsx").touch()
                path = publish_reports(draft, folder, report_period_label(first, last))
                self.assertEqual(path.name, f"Финансовый отчёт по ТС {label} (на сверку)")

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_background_browser_receives_same_period_as_excel(self):
        from test_gamma_report import write_beta_collection_fixture

        first, last = date(2026, 12, 27), date(2027, 1, 5)

        def export(first, last, folder, progress, *, companies):
            self.assertEqual(companies, ("Alpha", "Beta", "Gamma"))
            write_beta_collection_fixture(folder, first, last)

        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                patch("open_1c.export_in_background", side_effect=export) as capture, \
                patch("open_1c.generate_period") as write:
            out = Path(temp) / "output"
            self.assertEqual(collect_period(first, last, out), write.return_value)
            staging = capture.call_args.args[2]
            capture.assert_called_once_with(first, last, staging, None, companies=("Alpha", "Beta", "Gamma"))
            write.assert_called_once_with(staging / "cash.xlsx", staging / "balances.xlsx", first, last, out,
                                          topups_path=staging / "topups.xlsx", qiwi_path=staging / "qiwi.xlsx",
                                          receipts_path=staging / "receipts.xlsx", beta_balances_path=staging / "beta-balances.xlsx",
                                          gamma_dir=staging / "gamma", progress=None,
                                          beta_cash_path=staging / "beta-cash.xlsx",
                                          beta_source_issues=dict.fromkeys(("Q", "R", "S", "T"),
                                                                        "Нет отчёта в синтетической базе."))

    @unittest.skipUnless(os.name == "nt", "Сбор через Chrome предусмотрен на Windows")
    def test_deferred_cash_validation_rejects_last_out_of_period_row_before_publication(self):
        from openpyxl import Workbook
        from test_cash_movements import HEADERS
        from test_financial_report import make_balance
        from test_gamma_report import write_beta_collection_fixture
        from test_one_c_exports import TOPUP_ROWS, write_payout_files

        def export(first, last, folder, progress, *, companies):
            self.assertEqual(companies, ("Alpha", "Beta", "Gamma"))
            self.assertTrue((folder / "validate-cash-at-build").is_file())
            cash = Workbook()
            cash.active.append(HEADERS)
            for _ in range(100):
                cash.active.append([None, "Прочее", None, "Компенсация", 2, None, first])
            cash.active.append([None, "Прочее", None, "Компенсация", 2, None, date(2026, 11, 1)])
            cash.save(folder / "cash.xlsx")
            cash.close()
            make_balance(folder / "balances.xlsx")
            make_balance(folder / "beta-balances.xlsx")
            write_beta_collection_fixture(folder, first, last)
            topups = Workbook()
            for row in TOPUP_ROWS:
                topups.active.append(row)
            topups.save(folder / "topups.xlsx")
            topups.close()
            write_payout_files(folder, first)

            gamma = folder / "gamma"
            gamma.mkdir()
            # Весь комплект присутствует. Проверка должна остановиться на дате кассы Alpha.
            for name in ("cash.xlsx", "balances.xlsx", "topups.xlsx", "qiwi.xlsx", "receipts.xlsx"):
                (gamma / name).write_bytes((folder / name).read_bytes())

        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                patch("open_1c.export_in_background", side_effect=export):
            directory = Path(temp) / "reports"
            with self.assertRaisesRegex(ValueError, "строка 102: дата 01.11.2026 вне периода"):
                collect_period(self.month, date(2026, 10, 31), directory)
            self.assertFalse(list(directory.glob("Финансовый отчёт по ТС*")))
            self.assertFalse(list(browser_directory().glob("run-*")))

    def test_only_confirmed_login_opens_interactive_window_on_cold_start(self):
        period = self.month, self.month
        for login_database in (None, ONE_C_URL, BETA_URL, GAMMA_URL):
            with self.subTest(login_database=login_database), TemporaryDirectory() as temp, \
                    patch.dict(os.environ, LOCALAPPDATA=temp), patch("open_1c.sync_playwright"), \
                    patch("open_1c.launch_report_browser") as launch, patch("open_1c.report_page") as page, \
                    patch("open_1c.needs_login", side_effect=lambda page, **_: page.url == login_database), \
                    patch("open_1c.download_period") as download, \
                    patch("open_1c.start_browser_host") as open_window:
                folder = Path(temp)
                progress = Mock()
                alpha, beta, gamma = Mock(url=ONE_C_URL), Mock(url=BETA_URL), Mock(url=GAMMA_URL)
                page.side_effect = [alpha, beta, gamma]
                export_in_background(*period, folder, progress)
                self.assertTrue(launch.call_args.kwargs["headless"])
                launch.return_value.close.assert_called_once()
                if login_database:
                    open_window.assert_called_once_with(period, folder, progress=progress,
                                                       companies=("Alpha", "Beta", "Gamma"))
                    download.assert_not_called()
                    self.assertIn("вход", progress.call_args.args[0])
                else:
                    download.assert_called_once_with(alpha, beta, gamma, period, folder)
                    open_window.assert_not_called()

    def test_cold_download_delivers_stage_before_synchronous_export_returns(self):
        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                patch("open_1c.request_existing_host", return_value=False), \
                patch("open_1c.sync_playwright"), patch("open_1c.launch_report_browser"), \
                patch("open_1c.report_page"), patch("open_1c.needs_login", return_value=False):
            directory = Path(temp)
            delivered = Event()
            message = "Gamma. Касса: 1С готовит выгрузку…"

            def download(_alpha, _beta, _gamma, _period, staging):
                write_signal(staging / "progress.json", {"message": message})
                self.assertTrue(delivered.wait(3))

            def progress(text):
                if text == message:
                    delivered.set()

            with patch("open_1c.download_period", side_effect=download):
                export_in_background(self.month, self.month, directory, progress)

    def test_attached_host_and_login_child_forward_stage_changes_while_waiting(self):
        for mode in ("existing", "login"):
            with self.subTest(mode=mode), TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp):
                folder = Path(temp)
                marker = folder / f"{HOST_PREFIX}{uuid4().hex}.active"
                (folder / "login-needed").touch()
                (folder / "progress.json").write_text("{", encoding="utf-8")
                progress = Mock()
                stages = iter(["Касса", "Касса", "Баланс", None])

                def advance(_seconds):
                    message = next(stages)
                    if message is not None:
                        write_signal(folder / "progress.json", {"message": message})
                    else:
                        write_signal(folder / "result.json", {"error": None, "completed_companies": ["Alpha", "Beta", "Gamma"]})

                with patch("open_1c.active_host", return_value=marker), patch("open_1c.host_is_running", return_value=True), \
                        patch("open_1c.time.sleep", side_effect=advance), patch("open_1c.subprocess.Popen") as launch:
                    launch.return_value.poll.return_value = None
                    if mode == "existing":
                        self.assertTrue(request_existing_host((self.month, self.month), folder, progress))
                        launch.assert_not_called()
                    else:
                        start_browser_host((self.month, self.month), folder, progress=progress)
                messages = [entry.args[0] for entry in progress.call_args_list]
                self.assertEqual(len(messages), 3)
                self.assertIn("вход", messages[0])
                self.assertEqual(messages[1:], ["Касса", "Баланс"])

    def test_login_overlay_on_workspace_waits_for_user_and_ignores_foreign_frame(self):
        main_frame, overlay, other_site = Mock(), Mock(), Mock()
        main_frame.url = overlay.url = ONE_C_URL
        other_site.url = "https://example.invalid/login"
        page = Mock(url=ONE_C_URL, frames=[main_frame, other_site, overlay])
        main_frame.locator.side_effect = lambda selector: Mock(count=lambda: int("themesCell" in selector))
        password = Mock()
        password.count.side_effect = [1, 1, 0]
        overlay.locator.return_value = password
        self.assertTrue(needs_login(page))
        self.assertFalse(needs_login(page, wait_for_user=True))
        page.wait_for_timeout.assert_called_once()
        other_site.locator.assert_not_called()
        page.url = other_site.url
        with self.assertRaisesRegex(RuntimeError, "Alpha"):
            needs_login(page)

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_restored_host_marker_is_ignored_even_beside_a_live_marker(self):
        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                patch("open_1c.wait_result", return_value={"gamma_tab_open": True, "completed_companies": ["Alpha", "Beta", "Gamma"]}) as wait:
            directory = browser_directory()
            stale = directory / "host-00000000000000000000000000000000.active"
            stale.touch()
            with TemporaryDirectory(prefix="run-", dir=directory) as job:
                staging = Path(job)
                self.assertFalse(request_existing_host(None, staging))
                wait.assert_not_called()
                live = directory / f"{HOST_PREFIX}11111111111111111111111111111111.active"
                owner = os.open(live, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                try:
                    for period in (None, (self.month, self.month)):
                        self.assertTrue(request_existing_host(period, staging))
                        running = wait.call_args.args[1]
                        self.assertTrue(running())
                        self.assertEqual([p.name for p in staging.iterdir()], [live.with_suffix(".json").name])
                    self.assertFalse((directory / "chrome-profile-v2").exists())
                finally:
                    os.close(owner)
                self.assertFalse(running())
                live.touch()
                self.assertFalse(running())

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_occupied_finance_profile_without_a_usable_handler_blocks_duplicate_launch(self):
        unknown = "host-v999-" + "a" * 32 + ".active"
        legacy2 = "host-v2-" + "b" * 32 + ".active"
        legacy4 = "host-v4-" + "c" * 32 + ".active"
        for records in [("chrome-profile/lockfile",), (unknown, "chrome-profile/lockfile"),
                        (legacy2, legacy4, "chrome-profile/lockfile")]:
            with self.subTest(records=records), TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                    ExitStack() as stack:
                directory = browser_directory()
                for name in records:
                    record = directory / name
                    record.parent.mkdir(exist_ok=True)
                    owner = os.open(record, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                    stack.callback(os.close, owner)
                profiles_before = set(directory.iterdir())
                blocked = [stack.enter_context(patch("open_1c." + name, side_effect=AssertionError(name)))
                           for name in ("write_signal", "wait_result", "sync_playwright", "start_browser_host", "generate_period")]
                out = Path(temp) / "output"
                with self.assertRaisesRegex(RuntimeError, "рофиль финансового бота занят"):
                    collect_period(self.month, self.month, out)
                with self.assertRaisesRegex(RuntimeError, "рофиль финансового бота занят"):
                    export_in_background(self.month, self.month, directory)
                with redirect_stderr(StringIO()) as error:
                    self.assertEqual(main(["--open-only"]), 1)
                    self.assertIn("рофиль финансового бота занят", error.getvalue())
                for operation in blocked:
                    operation.assert_not_called()
                self.assertFalse(out.exists())
                self.assertEqual(set(directory.iterdir()), profiles_before)
                self.assertTrue(all((directory / name).exists() for name in records))

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_cold_collection_uses_finance_profile_while_older_profiles_remain_locked(self):
        from test_gamma_report import write_beta_collection_fixture

        def download(alpha, beta, gamma, period, folder):
            write_beta_collection_fixture(folder, *period)

        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), ExitStack() as stack:
            directory = browser_directory()
            default = directory / "chrome-profile"
            for older in (directory.parent / "chrome-profile", directory / "chrome-profile-v2"):
                older.mkdir()
                owner = os.open(older / "lockfile", os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                stack.callback(os.close, owner)
            playwright = stack.enter_context(patch("open_1c.sync_playwright")).return_value.__enter__.return_value
            stack.enter_context(patch("open_1c.report_page"))
            stack.enter_context(patch("open_1c.needs_login", return_value=False))
            capture = stack.enter_context(patch("open_1c.download_period", side_effect=download))
            generate = stack.enter_context(patch("open_1c.generate_period"))
            for exists, old_owner in ((False, False), (True, False), (True, True)):
                with self.subTest(existing_finance_profile=exists, old_owner=old_owner):
                    if exists:
                        default.mkdir(exist_ok=True)
                    if old_owner:
                        marker = directory / f"host-v4-{'a' * 32}.active"
                        handle = os.open(marker, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                        stack.callback(os.close, handle)
                    self.assertEqual(collect_period(self.month, self.month, Path(temp)), generate.return_value)
                    launch = playwright.chromium.launch_persistent_context
                    launch.assert_called_once()
                    self.assertEqual(launch.call_args.args[0], default)
                    self.assertTrue(launch.call_args.kwargs["headless"])
                    capture.assert_called_once()
                    launch.reset_mock()
                    capture.reset_mock()

    def test_restored_alpha_tab_is_reused_without_navigation(self):
        saved = Mock(url=ONE_C_URL)
        context = Mock(pages=[Mock(url="about:blank"), saved])
        self.assertIs(report_page(context), saved)
        saved.goto.assert_not_called()
        second = Mock(url=ONE_C_URL)
        context.pages.append(second)
        chosen = report_page(context)
        self.assertIn(chosen, (saved, second))
        self.assertIs(report_page(context), chosen)
        self.assertIs(report_page(context, second), second)
        saved.goto.assert_not_called()
        second.goto.assert_not_called()
        context.new_page.assert_not_called()

    def test_recovered_tab_does_not_overwrite_unsaved_blank_neighbour(self):
        closed_report = Mock(url=ONE_C_URL)
        neighbour = Mock(url="about:blank")
        context = Mock(pages=[neighbour])
        restored = report_page(context, closed_report)
        self.assertIs(restored, context.new_page.return_value)
        restored.goto.assert_called_once()
        neighbour.goto.assert_not_called()

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_old_finance_host_keeps_its_locked_profile_and_receives_no_requests(self):
        for frozen, old_name in ((False, "background"), (True, "standalone")):
            with self.subTest(frozen=frozen), TemporaryDirectory() as temp, \
                    patch.dict(os.environ, LOCALAPPDATA=temp), patch("open_1c.FROZEN", frozen), ExitStack() as stack:
                directory = browser_directory()
                old_directory = directory.with_name(old_name)
                profile = old_directory / "chrome-profile"
                profile.mkdir(parents=True)
                marker = old_directory / f"host-v5-{'a' * 32}.active"
                for path in (marker, profile / "lockfile"):
                    handle = os.open(path, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                    stack.callback(os.close, handle)
                write = stack.enter_context(patch("open_1c.write_signal"))
                stack.enter_context(patch("open_1c.wait_result", return_value={"completed_companies": ["Alpha", "Beta", "Gamma"]}))
                with TemporaryDirectory(prefix="run-", dir=directory) as staging_name:
                    staging = Path(staging_name)
                    period = self.month, self.month
                    self.assertFalse(request_existing_host(period, staging))
                    write.assert_not_called()
                    current = directory / f"{HOST_PREFIX}{'b' * 32}.active"
                    handle = os.open(current, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
                    stack.callback(os.close, handle)
                    self.assertTrue(request_existing_host(period, staging))
                    write.assert_called_once_with(staging / current.with_suffix(".json").name,
                                                  {"dates": [self.month.isoformat()] * 2,
                                                   "companies": ("Alpha", "Beta", "Gamma")})
                    self.assertEqual(set(old_directory.iterdir()), {profile, marker})
                    self.assertTrue((profile / "lockfile").is_file())

    def test_cli_rejects_reversed_dates_before_launching_browser(self):
        with patch("open_1c.collect_period") as collect:
            self.assertEqual(main(["--date-from", "2026-11-01", "--date-to", "2026-10-31"]), 1)
            collect.assert_not_called()

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_second_browser_capture_cannot_change_first_runs_period(self):
        with single_browser_run():
            with self.assertRaisesRegex(ValueError, "уже запущен"):
                with single_browser_run():
                    self.fail("second capture entered")
        with single_browser_run():
            pass

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    @requires_chrome(isolated=True)
    def test_finance_uses_its_own_session_while_vehicle_export_is_busy(self):
        import _winapi

        # Весь обмен с тестовым окном идёт локально. Внешняя страница не загружается.
        child_code = """
import sys
import os
from base64 import b64encode
from io import BytesIO
from pathlib import Path
from unittest.mock import patch
from openpyxl import load_workbook
from playwright.sync_api import BrowserType
repo = Path(sys.argv[2])
sys.path.append(str(repo))
from open_1c import host_browser
from one_c_exports import BETA_URL, GAMMA_URL, ALPHA_URL, matches_database
sys.path.insert(0, str(repo / "tests"))
from test_one_c_exports import HTML, TOPUP_ROWS, encoded_book
from test_qiwi_export import GAMMA_QIWI_ROWS, QIWI_ROWS
from test_cash_movements import HEADERS
from test_financial_report import make_balance
from payout_sources import GAMMA_QIWI_DEPARTMENTS, QIWI_BUYOUT_DEPARTMENTS, QIWI_RENT_DEPARTMENTS

folder = Path(sys.argv[1])
launch = BrowserType.launch_persistent_context
def balance_file(deposit, vehicle_row):
    base = BytesIO()
    make_balance(base)
    book = load_workbook(base)
    sheet = book.active
    sheet["M1"], sheet["M2"] = "Долг депозит", "Оплата Яндекс"
    for row in (3, vehicle_row, vehicle_row + 1):
        sheet[f"M{row}"] = deposit
        sheet[f"L{row}"].value += deposit
    result = BytesIO()
    book.save(result)
    book.close()
    return b64encode(result.getvalue()).decode("ascii")

def launch_fixture(browser, profile, **settings):
    assert Path(profile) == Path(os.environ["LOCALAPPDATA"]) / "fin_report" / "background-v6" / "chrome-profile"
    settings["headless"] = True
    context = launch(browser, profile, **settings)
    page = context.pages[0]
    files = {"cash": encoded_book([HEADERS, [None, "Прочее", None, "Компенсация", 12, None, "29.02.2024"]]),
             "balance": balance_file(17, 4),
             "topups": encoded_book(TOPUP_ROWS), "qiwi": encoded_book(QIWI_ROWS)}
    import json
    def body(exports, extra_script=""):
        return (HTML + "<script>window.files=" + json.dumps(exports) + ";" + extra_script +
                "setInterval(() => console.log('tick'), 120)</script>")
    def scoped_qiwi(departments, amount):
        labels = '; '.join(departments)
        return encoded_book([
            ["Отбор:", f'Подразделение В списке "{labels}"'], QIWI_ROWS[1],
            ["Итого", -amount, amount, 0],
        ])
    qiwi_by_scope = json.dumps({
        2: scoped_qiwi(QIWI_BUYOUT_DEPARTMENTS, 300.25),
        4: scoped_qiwi(QIWI_RENT_DEPARTMENTS, 900),
        6: files["qiwi"],
    })
    alpha_body = body(files, "const scopedQiwi = " + qiwi_by_scope + ";"
                          "Object.defineProperty(window.files, 'qiwi', "
                          "{get: () => scopedQiwi[window.qiwiSelected.length]});")
    beta_body = body({
        "cash": encoded_book([HEADERS, [None, "Прочее", None, "Компенсация", 7, None, "29.02.2024"]]),
        "balance": balance_file(27, 6),
    })
    gamma_body = body({
        "cash": encoded_book([HEADERS, [None, "Прочее", None, "Компенсация", 55, None, "29.02.2024"]]),
        "balance": balance_file(39, 8),
        "topups": encoded_book([*TOPUP_ROWS[:2], ["Кошелек Gamma", 1000, 800, 200, 130, 70],
                                ["Итого", 1000, 800, 200, 130, 70]]),
        "qiwi": encoded_book(GAMMA_QIWI_ROWS),
    }, "window.qiwiAvailableUnits = " + json.dumps(GAMMA_QIWI_DEPARTMENTS) + ";")
    draft = "<textarea id='draft'></textarea><script>setInterval(() => console.log('tick'), 120)</script>"
    def route_local(route):
        url = route.request.url
        if matches_database(url, BETA_URL):
            html = beta_body
        elif matches_database(url, ALPHA_URL):
            html = alpha_body
        elif matches_database(url, GAMMA_URL):
            html = gamma_body
        elif url == "https://work.test/draft":
            html = draft
        else:
            route.abort()
            return
        route.fulfill(content_type="text/html; charset=utf-8", body=html)
    context.route("**/*", route_local)
    first_report = {}
    def watch(tab):
        def tick(message):
            if tab.is_closed():
                return
            if (folder / "close-test-window").exists():
                tab.close()
            else:
                for database, url in (("alpha", ALPHA_URL), ("beta", BETA_URL), ("gamma", GAMMA_URL)):
                    if matches_database(tab.url, url):
                        if database not in first_report:
                            first_report[database] = tab
                            tab.on("close", lambda _, db=database: (folder / f"{db}-tab-closed").touch())
                        if first_report[database] is tab and (folder / f"close-{database}-tab").exists():
                            tab.close()
        tab.on("console", tick)
    context.on("page", watch)
    watch(page)
    page.goto("https://work.test/draft")
    page.locator("#draft").fill("unsaved draft")
    return context

with patch.object(BrowserType, "launch_persistent_context", launch_fixture):
    sys.exit(host_browser(None, folder))
"""
        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), ExitStack() as locks:
            folder = Path(temp)
            app = folder / "Documents" / "fin_report"
            app.mkdir(parents=True)
            script = app / "open_1c.py"
            copyfile(EXPORT_SOURCE.with_name(script.name), script)
            spec = util.spec_from_file_location("synthetic_finance_client", script)
            client = util.module_from_spec(spec)
            spec.loader.exec_module(client)
            self.assertEqual(client.DEFAULT_OUTPUT, app.resolve())
            locks.enter_context(patch.object(client, "RUN_MUTEX", rf"Local\fin_report.client-test.{uuid4().hex}"))

            # Файлы соседнего приложения заняты до конца обоих сборов.
            private = app.parent / "other-app" / ".private"
            for path in (private / "browser/lockfile", private / "downloads/export.lock",
                         folder / "fin_report/chrome-profile/lockfile", folder / "fin_report/background/chrome-profile/lockfile",
                         folder / "fin_report/background" / f"host-v5-{'a' * 32}.active"):
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_bytes(b"synthetic")
                handle = _winapi.CreateFile(str(path), _winapi.GENERIC_READ, 0, 0, _winapi.OPEN_EXISTING, 0, 0)
                locks.callback(_winapi.CloseHandle, handle)
            source = app / "one_c_exports.py"
            original = EXPORT_SOURCE.read_text(encoding="utf-8")
            edition = """
from shutil import copyfile, copytree

_original_export = export_period
_original_beta = export_beta_balance
_original_gamma = export_gamma_period
_cache = Path(__file__).parent / "fixture-exports"
_extras = "topups.xlsx", "qiwi.xlsx", "receipts.xlsx"

def export_fixture(export, cache, page, first, last, directory):
    pair = "fixture-cash.xlsx", "fixture-balances.xlsx"
    if cache.is_dir():
        result = tuple(directory / name for name in pair)
        for name in (*pair, *_extras):
            copyfile(cache / name, directory / name)
        if (cache / "alpha-qiwi-split").is_dir():
            copytree(cache / "alpha-qiwi-split", directory / "alpha-qiwi-split")
    else:
        result = export(page, first, last, directory)
        cache.mkdir(parents=True)
        for path, name in zip(result, pair, strict=True):
            copyfile(path, cache / name)
        for name in _extras:
            copyfile(directory / name, cache / name)
        if (directory / "alpha-qiwi-split").is_dir():
            copytree(directory / "alpha-qiwi-split", cache / "alpha-qiwi-split")
    return result

def export_period(page, first, last, directory):
    if (Path(__file__).parent / "fail-alpha").exists():
        raise ExportError("Alpha: проверочный сбой выгрузки")
    cache = _cache / "alpha"
    first_download = not cache.is_dir()
    result = export_fixture(_original_export, cache, page, first, last, directory)
    if first_download:
        assert set(page.evaluate("window.qiwiSelected")) == {"Аренда 1", "Аренда 2", "Выкуп", "Выкуп 2", "Аренда 3", "Аренда 4"}
    (Path(__file__).parent / "edition").write_text("revision-1", encoding="utf-8")
    (Path(__file__).parent / "tab").write_text(page.evaluate("window.sessionProof ||= crypto.randomUUID()"), encoding="utf-8")
    other = next(tab for tab in page.context.pages if tab.url == "https://work.test/draft")
    assert other.locator("#draft").input_value() == "unsaved draft"
    return result

def export_beta_balance(page, first, last, directory):
    if (Path(__file__).parent / "fail-beta").exists():
        raise ExportError("Beta: проверочный сбой выгрузки")
    cache = _cache / "fixture-beta.xlsx"
    if cache.is_file():
        result = directory / cache.name
        copyfile(cache, result)
        for name in ("beta-cash.xlsx", "beta-source-status.json"):
            copyfile(_cache / name, directory / name)
    else:
        result = _original_beta(page, first, last, directory)
        assert page.evaluate("window.savedBalanceDates") == ["01.02.2024  0:00:00", "29.02.2024 23:59:59"]
        copyfile(result, cache)
        for name in ("beta-cash.xlsx", "beta-source-status.json"):
            copyfile(directory / name, _cache / name)
    (Path(__file__).parent / "beta-tab").write_text(page.evaluate("window.sessionProof ||= crypto.randomUUID()"), encoding="utf-8")
    return result

def export_beta_extra_sources(page, first, last, directory, balances):
    status_path = directory / "beta-source-status.json"
    status = {name: {"status": "unverified", "reason": "Нет отчёта в синтетической базе."}
              for name in ("topups", "receipts", "qiwi")}
    status_path.write_text(json.dumps(status, ensure_ascii=False), encoding="utf-8")
    return status_path

def export_gamma_period(page, first, last, directory):
    assert directory.name == "gamma"
    if (Path(__file__).parent / "fail-gamma").exists():
        raise ExportError("Gamma: проверочный сбой выгрузки")
    cache = _cache / "gamma"
    first_download = not cache.is_dir()
    result = export_fixture(_original_gamma, cache, page, first, last, directory)
    if first_download:
        assert page.evaluate("window.savedBalanceDates") == ["01.02.2024  0:00:00", "29.02.2024 23:59:59"]
        assert page.evaluate("window.qiwiDates") == ["01.02.2024", "29.02.2024"]
    (Path(__file__).parent / "gamma-edition").write_text("revision-1", encoding="utf-8")
    (Path(__file__).parent / "gamma-tab").write_text(page.evaluate("window.sessionProof ||= crypto.randomUUID()"), encoding="utf-8")
    return result
"""
            source.write_text(original + edition, encoding="utf-8")
            before = source.stat()
            source_digest = sha256(source.read_bytes()).digest()
            with patch.object(client, "sync_playwright", side_effect=AssertionError("second finance browser")), \
                    patch.object(client, "start_browser_host", side_effect=AssertionError("second finance host")):
                child = subprocess.Popen(
                    [sys.executable, "-B", "-c", child_code, temp, str(EXPORT_SOURCE.parent)],
                    cwd=app,
                    env={**os.environ, "LOCALAPPDATA": temp},
                    creationflags=subprocess.CREATE_NO_WINDOW,
                )
                try:
                    result = folder / "result.json"
                    deadline = time.monotonic() + 20
                    while not result.exists() and child.poll() is None and time.monotonic() < deadline:
                        time.sleep(0.1)
                    self.assertIsNone(json.loads(result.read_text(encoding="utf-8"))["error"])
                    self.assertIsNone(child.poll())
                    marker, = client.browser_directory().glob("host-*.active")
                    self.assertEqual(client.main(["--open-only"]), 0)
                    with TemporaryDirectory(prefix="run-", dir=client.browser_directory()) as bad:
                        bad = Path(bad)
                        (bad / marker.with_suffix(".json").name).write_text("{}", encoding="utf-8")
                        for _ in range(50):
                            if (bad / "result.json").exists():
                                break
                            time.sleep(.1)
                        self.assertTrue(json.loads((bad / "result.json").read_text(encoding="utf-8"))["error"])
                    tab_files = {"alpha": "tab", "beta": "beta-tab", "gamma": "gamma-tab"}
                    tab_ids = []
                    for revision in ("revision-1", "revision-2"):
                        if revision == "revision-2":
                            source.write_text(original + edition.replace("revision-1", revision), encoding="utf-8")
                            os.utime(source, ns=(before.st_atime_ns, before.st_mtime_ns))
                            self.assertEqual(source.stat().st_size, before.st_size)
                            self.assertEqual(source.stat().st_mtime_ns, before.st_mtime_ns)
                            self.assertNotEqual(sha256(source.read_bytes()).digest(), source_digest)
                        stages = []
                        result = client.collect_period(date(2024, 2, 1), date(2024, 2, 29), folder / "reports",
                                                       progress=stages.append)
                        if revision == "revision-1":
                            self.assertTrue(any("Ожидание нового результата" in stage for stage in stages), stages)
                            self.assertTrue(any("Gamma" in stage and "Ожидание нового результата" in stage
                                                for stage in stages), stages)
                        expected = {
                            "Alpha": {"D2": 17, "Q2": 1200.25, "R2": -1234.25, "S2": 2468.50, "T2": 3200.30},
                            "Beta": {"N2": -7, "Q2": None},
                            "Gamma": {"D2": 39, "N2": -55, "Q2": 310, "R2": -70, "S2": 130, "T2": 3200.30},
                        }
                        self.assertEqual({path.name for path in result.iterdir()}, {
                            f"Финансовый отчёт по ТС {company} 02.2024.xlsx" for company in expected
                        })
                        for company, amounts in expected.items():
                            path = result / f"Финансовый отчёт по ТС {company} 02.2024.xlsx"
                            book = load_workbook(path)
                            try:
                                self.assertEqual(book.sheetnames, ["Аренда Фев.2024", "Выкуп Фев.2024", "Общ.А+В", "Отчет"])
                                self.assertEqual(book.active.title, "Отчет")
                                for address, amount in amounts.items():
                                    self.assertEqual(book.active[address].value, amount, f"{company} {address}")
                                if company == "Beta":
                                    self.assertIn("Нет отчёта в синтетической базе.", book.active["Q2"].comment.text)
                            finally:
                                book.close()
                        self.assertEqual((app / "edition").read_text(encoding="utf-8"), revision)
                        self.assertEqual((app / "gamma-edition").read_text(encoding="utf-8"), revision)
                        tab_ids.append({db: (app / name).read_text(encoding="utf-8") for db, name in tab_files.items()})
                    self.assertEqual(tab_ids[0], tab_ids[1])
                    self.assertEqual(len(set(tab_ids[0].values())), 3)
                    self.assertEqual(len(list((folder / "reports").iterdir())), 2)
                    self.assertIsNone(child.poll())
                    for database in ("Beta", "Gamma"):
                        failure = app / f"fail-{database.lower()}"
                        failure.touch()
                        try:
                            with self.assertRaisesRegex(RuntimeError, database):
                                client.collect_period(date(2024, 2, 1), date(2024, 2, 29), folder / "reports")
                        finally:
                            failure.unlink()
                        self.assertEqual(len(list((folder / "reports").iterdir())), 2)
                        self.assertFalse(list(client.browser_directory().glob("run-*")))
                    # Один и тот же Chrome меняет выбор. Отключённые экспортёры нарочно сломаны.
                    for selection, excluded in ((("Alpha",), ("beta", "gamma")),
                                                (("Beta", "Gamma"), ("alpha",))):
                        with ExitStack() as failures:
                            for name in excluded:
                                failure = app / f"fail-{name}"
                                failure.touch()
                                failures.callback(failure.unlink)
                            result = client.collect_period(date(2024, 2, 1), date(2024, 2, 29),
                                                           folder / "reports", companies=selection)
                            self.assertEqual({path.name for path in result.iterdir()}, {
                                f"Финансовый отчёт по ТС {company} 02.2024.xlsx" for company in selection
                            })
                    # Обычный следующий сбор восстанавливает закрытую вкладку в том же Chrome.
                    for database, changed_file in tab_files.items():
                        (folder / f"close-{database}-tab").touch()
                        for _ in range(50):
                            if (folder / f"{database}-tab-closed").exists():
                                break
                            time.sleep(.1)
                        self.assertTrue((folder / f"{database}-tab-closed").exists())
                        preserved = {name: (app / name).read_text(encoding="utf-8")
                                     for name in tab_files.values() if name != changed_file}
                        recovered = client.collect_period(date(2024, 2, 1), date(2024, 2, 29), folder / "reports")
                        self.assertEqual(len(list(recovered.glob("*.xlsx"))), 3)
                        self.assertNotEqual((app / changed_file).read_text(encoding="utf-8"), tab_ids[0][database])
                        for name, old_id in preserved.items():
                            self.assertEqual((app / name).read_text(encoding="utf-8"), old_id)
                    self.assertEqual(list(client.browser_directory().glob("host-*.active")), [marker])
                    self.assertIsNone(child.poll())
                finally:
                    (folder / "close-test-window").touch()
                    try:
                        child.wait(timeout=20)
                    except subprocess.TimeoutExpired:
                        child.kill()
                        child.wait(timeout=10)
                        raise
                self.assertEqual(child.returncode, 0)
                self.assertEqual(list(client.browser_directory().glob("host-*.active")), [])

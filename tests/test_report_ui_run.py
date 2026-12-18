import os
import threading
import time
import tkinter as tk
import unittest
from datetime import date
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, call, patch
from uuid import uuid4

from openpyxl import load_workbook

from open_1c import collect_period
from report_ui import ReportWindow, run, submit_report
from test_gamma_report import write_report_sources


class TkReportTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            if "display" in str(exc).lower():
                self.skipTest(str(exc))
            raise
        self.root.withdraw()
        self.addCleanup(self.root.destroy)
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.directory = Path(folder.name)
        self.restore = self.enterContext(patch.object(self.root, "deiconify"))
        self.topmost = self.enterContext(patch.object(self.root, "attributes"))
        self.raise_window = self.enterContext(patch.object(self.root, "lift"))

    def select_period(self, window):
        window.start_date.set("31.12.2025")
        window.end_date.set("01.01.2026")
        self.addCleanup(self.cancel_unpin, window)

    def cancel_unpin(self, window):
        if window.unpin_timer is not None:
            self.root.after_cancel(window.unpin_timer)

    def wait_for(self, condition):
        deadline = time.monotonic() + 5
        while not condition() and time.monotonic() < deadline:
            self.root.update()
            time.sleep(0.01)
        self.assertTrue(condition())


class ReportStartupTests(TkReportTests):
    def setUp(self):
        super().setUp()
        self.opener = self.enterContext(patch("open_1c.open_report_tabs"))
        self.collect = self.enterContext(patch("open_1c.collect_period"))
        self.saved = self.directory / "комплект отчётов"
        self.saved.mkdir()
        self.collect.return_value = self.saved

    def run_window(self, exercise):
        windows = []

        def capture_window(*args, **kwargs):
            window = ReportWindow(*args, **kwargs)
            self.select_period(window)
            windows.append(window)
            return window

        def mainloop():
            exercise(windows[0])

        with patch("report_ui.create_root", return_value=self.root), \
                patch("report_ui.ReportWindow", side_effect=capture_window), \
                patch.object(self.root, "mainloop", side_effect=mainloop):
            self.assertEqual(run(self.directory), 0)

    def test_no_database_is_opened_before_submit_and_only_checked_companies_are_sent(self):
        def exercise(window):
            self.root.update()
            self.opener.assert_not_called()
            self.collect.assert_not_called()
            self.assertEqual(window.companies.selected(), ("Alpha", "Beta", "Gamma"))
            window.companies.checks["Alpha"].invoke()
            window.button.invoke()
            self.wait_for(lambda: not window.busy)
            self.assertIn(str(self.saved), window.status.cget("text"))
            self.assert_collected_selected_period()
            self.assertEqual(self.collect.call_args.kwargs["companies"], ("Beta", "Gamma"))
            self.assertEqual(window.companies.selected(), ("Beta", "Gamma"))

            for check in window.companies.checks.values():
                check.invoke()
            window.button.invoke()
            self.wait_for(lambda: not window.busy)
            self.assertEqual(self.collect.call_count, 2)
            self.assertEqual(self.collect.call_args.kwargs["companies"], ("Alpha",))

        self.run_window(exercise)
        self.opener.assert_not_called()

    def test_empty_selection_blocks_click_and_enter_until_choice_and_dates_are_valid(self):
        def exercise(window):
            for check in window.companies.checks.values():
                check.invoke()
            self.assertTrue(window.button.instate(["disabled"]))
            self.assertIn("Выберите", window.companies.hint.cget("text"))
            window.button.invoke()
            window.enter(Mock(widget=window.start_field.entry))
            self.collect.assert_not_called()
            window.start_date.set("02.01.2026")
            window.companies.checks["Gamma"].invoke()
            self.assertTrue(window.button.instate(["disabled"]))
            self.assertEqual(window.companies.hint.cget("text"), "")
            window.start_date.set("31.12.2025")
            window.enter(Mock(widget=window.end_field.entry))
            self.wait_for(lambda: not window.busy)
            self.assert_collected_selected_period()
            self.assertEqual(self.collect.call_args.kwargs["companies"], ("Gamma",))

        self.run_window(exercise)
        self.opener.assert_not_called()

    def assert_collected_selected_period(self):
        self.assertEqual(self.collect.call_count, 1)
        self.assertEqual(self.collect.call_args.args, (date(2025, 12, 31), date(2026, 1, 1), self.directory))


class ReportRunTests(TkReportTests):
    def setUp(self):
        super().setUp()
        self.enterContext(patch("open_1c.RUN_MUTEX", rf"Local\fin_report.gui-test.{uuid4().hex}"))
        self.collect = Mock()
        self.window = ReportWindow(self.root, partial(submit_report, directory=self.directory, collect=self.collect))
        self.select_period(self.window)

    def test_progress_and_open_actual_file_after_one_background_run(self):
        release = threading.Event()
        self.addCleanup(release.set)
        saved = self.directory / "Финансовый отчёт (2)"
        thread_ids = []
        stage_clock = self.enterContext(patch("report_ui.monotonic", return_value=100.0))
        bind_status = self.enterContext(patch.object(self.window.status, "bind", wraps=self.window.status.bind))

        def collect(first, last, directory, *, progress, companies):
            thread_ids.append(threading.get_ident())
            progress("Сохраняю Excel…")
            if not release.wait(timeout=5):
                raise RuntimeError("Тест не получил индикатор сбора")
            saved.mkdir()
            return saved

        self.collect.side_effect = collect
        self.window.start()
        self.window.start()
        self.wait_for(lambda: self.window.status.cget("text") == "Сохраняю Excel…")
        self.assertTrue(self.window.busy)
        for check in self.window.companies.checks.values():
            self.assertTrue(check.instate(["disabled"]))
            check.invoke()
        self.assertEqual(self.window.companies.selected(), ("Alpha", "Beta", "Gamma"))
        self.assertEqual(self.collect.call_count, 1)
        self.assertEqual(self.collect.call_args.args, (date(2025, 12, 31), date(2026, 1, 1), self.directory))
        self.assertNotEqual(thread_ids[0], threading.get_ident())
        stage_clock.return_value += 8
        self.wait_for(lambda: self.window.status.cget("text") == "Сохраняю Excel… (8 с)")
        self.restore.assert_not_called()
        self.topmost.assert_not_called()
        self.raise_window.assert_not_called()
        release.set()
        self.wait_for(lambda: not self.window.busy)
        self.assertIn(str(saved), self.window.status.cget("text"))
        self.restore.assert_called_once_with()
        self.topmost.assert_called_once_with("-topmost", True)
        self.raise_window.assert_called_once_with()
        self.wait_for(lambda: self.window.unpin_timer is None)
        self.assertEqual(self.topmost.call_args_list, [call("-topmost", True), call("-topmost", False)])
        with patch("report_ui.os.startfile", create=True) as open_file:
            bindings = dict(args.args for args in bind_status.call_args_list)
            bindings["<Button-1>"](None)
            open_file.assert_called_once_with(saved)

    def test_error_allows_retry_for_same_dates(self):
        saved = self.directory / "комплект отчётов"
        saved.mkdir()
        self.collect.side_effect = [RuntimeError("Нет связи с 1С"), saved]
        self.window.button.invoke()
        self.wait_for(lambda: not self.window.busy)
        self.assertIn("Нет связи с 1С", self.window.status.cget("text"))
        self.window.companies.checks["Beta"].invoke()
        self.assertEqual(self.window.companies.selected(), ("Alpha", "Gamma"))
        self.assertTrue(self.window.button.instate(["!disabled"]))
        self.restore.assert_called_once_with()
        self.topmost.assert_called_once_with("-topmost", True)
        self.window.button.invoke()
        self.topmost.assert_called_with("-topmost", False)
        self.wait_for(lambda: not self.window.busy)
        self.assertIn(str(saved), self.window.status.cget("text"))
        self.assertEqual(self.collect.call_count, 2)
        self.assertEqual(self.collect.call_args.kwargs["companies"], ("Alpha", "Gamma"))

    @unittest.skipUnless(os.name == "nt", "Сбор через Chrome предусмотрен на Windows")
    def test_create_button_saves_three_books_in_one_folder_with_selected_dates(self):
        def export_fixture(first, last, folder, progress=None, *, companies):
            write_report_sources(folder, first, last)

        messages = []

        def collect(first, last, directory, *, progress, companies):
            def alpha_stage(text):
                messages.append(text)
                progress(text)

            return collect_period(first, last, directory, progress=alpha_stage, companies=companies)

        self.collect.side_effect = collect
        with patch.dict(os.environ, LOCALAPPDATA=str(self.directory), USERPROFILE=str(self.directory)), \
                patch("open_1c.export_in_background", side_effect=export_fixture):
            self.window.button.invoke()
            self.wait_for(lambda: not self.window.busy)
        period = "31.12.2025 — 01.01.2026"
        report_directory = self.directory / f"Финансовый отчёт по ТС {period} (на сверку)"
        self.assertTrue(report_directory.is_dir(), self.window.status.cget("text"))
        self.assertTrue(any("Gamma" in message for message in messages), messages)
        self.assertIn("Сохраняю готовые отчёты в выбранную папку…", messages)
        self.assertIn(str(report_directory.resolve()), self.window.status.cget("text"))
        expected = {"Alpha": {"D2": 117}, "Beta": {"N2": -8, "Q2": None}, "Gamma": {"D2": 81}}
        self.assertEqual({path.name for path in report_directory.iterdir()}, {
            f"Финансовый отчёт по ТС {company} {period}.xlsx" for company in expected
        })
        for company, amounts in expected.items():
            book = load_workbook(report_directory / f"Финансовый отчёт по ТС {company} {period}.xlsx")
            try:
                self.assertEqual(book.active.title, "Отчет")
                for address, amount in amounts.items():
                    self.assertEqual(book.active[address].value, amount, f"{company} {address}")
                if company == "Beta":
                    self.assertIn("Нет отчёта в синтетической базе.", book.active["Q2"].comment.text)
            finally:
                book.close()

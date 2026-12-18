import tkinter as tk
import unittest
from datetime import date
from unittest.mock import Mock, patch

from report_ui.report_window import ReportWindow


class ReportWindowTests(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as exc:
            if "display" in str(exc).lower():
                self.skipTest(f"Для проверки окна требуется дисплей: {exc}")
            raise
        self.root.withdraw()
        self.addCleanup(self.root.destroy)
        self.submit = Mock()
        self.window = ReportWindow(self.root, self.submit, preview=True)
        for method in ("deiconify", "attributes", "lift"):
            self.enterContext(patch.object(self.root, method))

    def tearDown(self):
        if self.window.unpin_timer is not None:
            self.root.after_cancel(self.window.unpin_timer)

    def enter_dates(self, first, last):
        for field, text in ((self.window.start_field, first), (self.window.end_field, last)):
            field.entry.delete(0, tk.END)
            field.entry.insert(0, text)

    def test_submit_preserves_inclusive_bounds(self):
        cases = [
            ("09.02.2026", "09.02.2026", date(2026, 2, 9), date(2026, 2, 9)),
            ("29.02.2024", "03.03.2024", date(2024, 2, 29), date(2024, 3, 3)),
            ("31.12.2025", "02.01.2026", date(2025, 12, 31), date(2026, 1, 2)),
        ]
        for start_text, end_text, first, last in cases:
            with self.subTest(start=start_text, end=end_text):
                self.enter_dates(start_text, end_text)
                self.window.button.invoke()
                self.submit.assert_called_once_with(self.window, first, last)
                self.window.finish("Готово")
                self.submit.reset_mock()

    def test_incomplete_impossible_or_reversed_dates_block_submission(self):
        for first, last in (("", "01.02.2026"), ("1.02.2026", "02.02.2026"),
                            ("28.02.2026", "29.02.2026"), ("31.04.2026", "01.05.2026"),
                            ("03.01.2026", "31.12.2025")):
            with self.subTest(first=first, last=last):
                self.enter_dates(first, last)
                self.assertTrue(self.window.button.instate(["disabled"]))
                self.window.button.invoke()
                self.submit.assert_not_called()

    def test_double_submit_and_editing_are_blocked_until_finish(self):
        self.enter_dates("02.01.2026", "07.01.2026")
        self.window.button.invoke()
        self.window.button.invoke()
        self.assertTrue(self.window.busy)
        for field in (self.window.start_field, self.window.end_field):
            self.assertEqual(field.entry.cget("state"), "disabled")
            self.assertEqual(field.calendar_button.cget("state"), "disabled")
        self.assertEqual(self.window.shortcut.cget("state"), "disabled")
        self.submit.assert_called_once_with(self.window, date(2026, 1, 2), date(2026, 1, 7))
        self.window.finish("Готово")
        self.assertEqual(self.window.status.cget("text"), "Готово")
        self.assertFalse(self.window.busy)
        self.assertEqual(self.window.shortcut.cget("state"), "normal")
        for field in (self.window.start_field, self.window.end_field):
            self.assertEqual(field.calendar_button.cget("state"), "normal")
        self.enter_dates("05.03.2026", "10.03.2026")
        self.window.button.invoke()
        self.assertEqual(self.submit.call_count, 2)
        self.submit.assert_called_with(self.window, date(2026, 3, 5), date(2026, 3, 10))

    def test_month_preset_covers_the_selected_february(self):
        self.enter_dates("12.06.2025", "14.06.2025")
        for year, last_day in (("2024", 29), ("2025", 28)):
            with self.subTest(year=year):
                self.window.shortcut.invoke()
                self.window.month_box.current(1)
                self.window.year_box.set(year)
                self.window.apply_button.invoke()
                self.assertEqual(self.window.start_field.entry.get(), f"01.02.{year}")
                self.assertEqual(self.window.end_field.entry.get(), f"{last_day}.02.{year}")
                self.assertFalse(self.window.preset.winfo_manager())
                self.submit.assert_not_called()

    def choose_november(self):
        self.enter_dates("01.10.2026", "31.10.2026")
        self.window.shortcut.invoke()
        self.window.month_box.current(10)
        self.window.month_box.event_generate("<<ComboboxSelected>>")

    def test_create_uses_changed_month_without_separate_apply(self):
        self.choose_november()
        self.window.button.invoke()
        self.submit.assert_called_once_with(self.window, date(2026, 11, 1), date(2026, 11, 30))

    def test_create_with_incomplete_preset_year_does_not_use_previous_dates(self):
        self.choose_november()
        self.window.year_box.set("20")
        self.window.button.invoke()
        self.submit.assert_not_called()
        self.assertFalse(self.window.busy)

    def test_manual_dates_after_month_selection_take_priority(self):
        self.choose_november()
        self.enter_dates("01.11.2026", "22.11.2026")
        self.window.button.invoke()
        self.submit.assert_called_once_with(self.window, date(2026, 11, 1), date(2026, 11, 22))

    def test_calendar_dates_after_month_selection_take_priority(self):
        self.choose_november()
        self.assertEqual(self.window.start_field.entry.get(), "01.11.2026")
        self.assertEqual(self.window.end_field.entry.get(), "30.11.2026")
        self.window.end_field.calendar_button.invoke()
        popup = self.window.end_field._popup
        self.assertEqual(popup.month, date(2026, 11, 1))
        popup.days[21].invoke()
        self.window.button.invoke()
        self.submit.assert_called_once_with(self.window, date(2026, 11, 1), date(2026, 11, 22))

    def test_open_and_close_month_picker_keeps_custom_dates(self):
        self.enter_dates("01.11.2026", "22.11.2026")
        self.window.shortcut.invoke()
        self.window.shortcut.invoke()
        self.window.button.invoke()
        self.submit.assert_called_once_with(self.window, date(2026, 11, 1), date(2026, 11, 22))

    def test_dismissing_invalid_preset_restores_range_hint_and_keeps_dates(self):
        self.enter_dates("27.10.0001", "29.10.0001")
        range_hint = self.window.period_label.cget("text")
        self.window.shortcut.invoke()
        self.assertEqual(self.window.year_box.get(), "0001")
        self.window.year_box.set("20")
        self.window.apply_button.invoke()
        self.assertTrue(self.window.preset.winfo_manager())
        self.assertNotEqual(self.window.period_label.cget("text"), range_hint)
        self.window.shortcut.invoke()
        self.assertFalse(self.window.preset.winfo_manager())
        self.assertEqual(self.window.period_label.cget("text"), range_hint)
        self.window.button.invoke()
        self.submit.assert_called_once_with(self.window, date(1, 10, 27), date(1, 10, 29))

    def test_calendar_changes_only_the_field_that_opened_it(self):
        self.enter_dates("12.10.2026", "15.11.2026")
        for field, day, expected in (
            (self.window.start_field, 10, ("10.10.2026", "15.11.2026")),
            (self.window.end_field, 21, ("10.10.2026", "21.11.2026")),
        ):
            with self.subTest(day=day):
                field.calendar_button.invoke()
                button = next(button for button in field._popup.days if int(button.cget("text")) == day)
                button.invoke()
                self.assertIsNone(field._popup)
                self.assertEqual((self.window.start_field.entry.get(), self.window.end_field.entry.get()),
                                 expected)
                self.submit.assert_not_called()

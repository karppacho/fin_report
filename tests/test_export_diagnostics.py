import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import MagicMock, patch

from openpyxl import Workbook
from playwright.sync_api import TimeoutError as BrowserTimeout

import one_c_exports as exports
from open_1c import generate_period


class ExportDiagnosticsTests(unittest.TestCase):
    day = date(2026, 11, 3)
    private = "Тестовые финансовые данные из формы"

    def test_calendar_timeout_reports_calendar_and_hides_browser_log(self):
        with TemporaryDirectory() as temp, patch.object(exports, "_workspace"), \
                patch.object(exports, "_open", return_value="form1"), patch.object(exports, "_check_filters"), \
                patch.object(exports, "_field") as open_command, patch.object(exports, "_id") as field, \
                patch.object(exports, "_choose_period", side_effect=BrowserTimeout(self.private)):
            open_command.return_value.count.return_value = 0
            field.return_value.input_value.return_value = "01.11.2026"
            with self.assertRaises(exports.ExportError) as error:
                exports.export_period(MagicMock(), self.day, self.day, Path(temp))
        self.assertIn("Выбор дат в календаре кассы", str(error.exception))
        self.assertIn("Истекло время ожидания", str(error.exception))
        self.assertNotIn(self.private, str(error.exception))

    def test_download_error_identifies_balance_and_removes_previous_cash(self):
        with TemporaryDirectory() as temp, patch.object(exports, "_workspace"), \
                patch.object(exports, "_open", return_value="form1"), patch.object(exports, "_check_filters"), \
                patch.object(exports, "_balance_dates"), patch.object(exports, "_report"), \
                patch.object(exports, "_title"), patch.object(exports, "_form", return_value="form2"), \
                patch.object(exports, "_id") as field, patch.object(exports, "_cash") as cash, \
                patch.object(exports, "_download", side_effect=OSError(self.private)):
            folder = Path(temp)
            cash.return_value = folder / "cash.xlsx"
            cash.return_value.touch()
            field.return_value.input_value.return_value = "Лист Excel 2007 (*.xlsx)"
            with self.assertRaises(exports.ExportError) as error:
                exports.export_period(MagicMock(), self.day, self.day, folder)
            self.assertEqual(list(folder.iterdir()), [])
        self.assertIn("скачивание файла баланса", str(error.exception))
        self.assertIn("прочитать или записать файл", str(error.exception))
        self.assertNotIn(self.private, str(error.exception))

    def test_bad_date_identifies_row_without_quoting_cell(self):
        with TemporaryDirectory() as temp:
            path = Path(temp) / "cash.xlsx"
            book = Workbook()
            book.active.append(["Дата операции"])
            book.active.append([self.private])
            book.save(path)
            book.close()
            with self.assertRaises(exports.ExportError) as error:
                exports._verify_cash(path, self.day, self.day)
        self.assertIn("строка 2: некорректная дата операции", str(error.exception))
        self.assertNotIn(self.private, str(error.exception))

    def test_deferred_validation_still_requires_a_date_column_and_a_movement(self):
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            (folder / "validate-cash-at-build").touch()
            path = folder / "cash.xlsx"
            for header, error in ((["Другая колонка"], "Дата операции"), (["Дата операции"], "нет движений")):
                with self.subTest(header=header):
                    book = Workbook()
                    book.active.append(header)
                    book.save(path)
                    book.close()
                    with self.assertRaisesRegex(exports.ExportError, error):
                        exports._verify_cash(path, self.day, self.day)

    def test_late_invalid_date_is_rejected_before_publication(self):
        for bad_date, message in (("04.11.2026", "вне периода"), (self.private, "некорректная дата")):
            with self.subTest(bad_date=bad_date), TemporaryDirectory() as temp:
                folder = Path(temp)
                cash, balance = folder / "cash.xlsx", folder / "balances.xlsx"
                book = Workbook()
                book.active.append(["ТС", "Раздел баланса", "Описание", "Группа", "Приход", "Расход", "Дата операции"])
                book.active.append(["ТС", "Прочее", None, "Тест", 1, None, self.day])
                book.active.append(["ТС", "Прочее", None, "Тест", 1, None, bad_date])
                book.save(cash)
                book.close()
                balance.touch()
                with self.assertRaisesRegex(exports.ExportError, "строка 3"):
                    exports._verify_cash(cash, self.day, self.day)
                (folder / "validate-cash-at-build").touch()
                exports._verify_cash(cash, self.day, self.day)
                with self.assertRaisesRegex(ValueError, f"строка 3:.*{message}") as failure:
                    generate_period(cash, balance, self.day, self.day, folder / "output")
                self.assertNotIn(self.private, str(failure.exception))
                self.assertFalse((folder / "output").exists())

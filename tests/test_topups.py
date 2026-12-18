import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

from cash_movements import CashSummary
from financial_report import build_report_period
from test_financial_report import make_balance
from topups import TopupFees, read_topup_fees


class TopupFeesTests(unittest.TestCase):
    first = date(2026, 10, 1)
    last = date(2026, 10, 31)

    def setUp(self):
        temp = self.enterContext(TemporaryDirectory())
        self.folder = Path(temp)
        self.path = self.folder / "пополнения.xlsx"

    def write_source(self, *, system="1 234,25", park=2468.50, period=True,
                     second_total=False, system_heading="Платёжной\nсистемы"):
        wb = Workbook()
        sheet = wb.active
        if period:
            sheet.append(["Период:", "01.10.2026 — 31.10.2026"])
        sheet.append(["Электронный кошелек", "Поступило на баланс", "Комиссия", None, None, "Иной раздел"])
        header = sheet.max_row
        sheet.merge_cells(start_row=header, start_column=3, end_row=header, end_column=5)
        sheet.append([None, None, system_heading, "Общая", "Парка", "Парка"])
        sheet.append(["Группа", 550, 30, 40, 10, 300])
        sheet.append(["Детализация", 550, 30, 40, 10, 300])
        sheet.append(["Итого", 900, system, 3702.75, park, 70000])
        if second_total:
            sheet.append(["Итого", 0, 0, 0, 0, 0])
        wb.save(self.path)
        wb.close()

    def test_total_uses_names_not_column_order_or_group_rows(self):
        self.write_source()
        fees = read_topup_fees(self.path, self.first, self.last)
        self.assertEqual(fees, TopupFees(park=Decimal("2468.50"), payment_system=Decimal("1234.25")))

    def test_payout_report_with_identical_fee_columns_is_rejected(self):
        self.write_source()
        wb = load_workbook(self.path)
        wb.active["B2"] = "Списано с баланса"
        wb.save(self.path)
        wb.close()
        with self.assertRaisesRegex(ValueError, "Поступило на баланс"):
            read_topup_fees(self.path, self.first, self.last)

    def test_period_mismatch_and_duplicate_or_missing_columns_and_totals_are_rejected(self):
        self.write_source()
        with self.assertRaisesRegex(ValueError, "Период"):
            read_topup_fees(self.path, self.first, date(2026, 10, 30))
        for fixture in ({"second_total": True}, {"system_heading": "Парка"},
                        {"system_heading": "Удержано"}, {"system": None}, {"park": "=1+2"}):
            with self.subTest(fixture=fixture):
                self.write_source(**fixture)
                with self.assertRaises(ValueError):
                    read_topup_fees(self.path, self.first, self.last)

    def test_no_printed_period_and_zero_fees(self):
        self.write_source(period=False, system=0, park=0)
        self.assertEqual(read_topup_fees(self.path, self.first, self.last),
                         TopupFees(park=Decimal(0), payment_system=Decimal(0)))

    def test_october_layout_without_filename_extension_or_printed_period(self):
        path = self.folder / "выгрузка"
        wb = Workbook()
        sheet = wb.active
        sheet.append(["Электронный кошелек", "Внесено", "Поступило на баланс", "Комиссия"])
        sheet.merge_cells("D1:F1")
        sheet.append([None, None, None, "Общая", "Парка", "Платежной\nсистемы"])
        sheet.append(["Итого", None, None, 3702.75, 2468.50, 1234.25])
        wb.save(path)
        wb.close()
        self.assertEqual(read_topup_fees(path, self.first, self.last),
                         TopupFees(park=Decimal("2468.50"), payment_system=Decimal("1234.25")))

    def test_workbook_marks_fees_pending_without_source_and_fills_both_when_supplied(self):
        self.write_source()
        actual = read_topup_fees(self.path, self.first, self.last)
        balance, output = self.folder / "баланс.xlsx", self.folder / "свод.xlsx"
        make_balance(balance)
        cash = CashSummary(Decimal(0), 0, Decimal(0), {})
        for fees, expected in ((None, [None, None]), (actual, [-1234.25, 2468.50])):
            with self.subTest(fees=fees):
                build_report_period(balance, cash, self.first, self.last, output, topup_fees=fees)
                wb = load_workbook(output)
                try:
                    sheet = wb["Лист1"]
                    self.assertEqual([sheet["R2"].value, sheet["S2"].value], expected)
                    for cell in (sheet["R2"], sheet["S2"]):
                        self.assertEqual(cell.style == "Сверить", fees is None)
                    self.assertIn("Q2:U2", sheet["V2"].value)
                finally:
                    wb.close()

from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook, load_workbook

from cash_movements import CashSummary, RentIssue, RentMovement, read_cash
from financial_report import META, build_report, build_report_period


def make_balance(path, remove_last_driver=False, count=3):
    wb = Workbook()
    ws = wb.active
    ws.append([*META, "Аренда", None, None, "Новая статья", "Итого оплачено"])
    ws.append([None] * len(META) + ["Начислено", "Оплата\nЯндекс", "Оплата новый канал", "Оплата банк", None])
    ws.append([f"Итого количество ТС {count}"] + [None] * 6 + [120, 75, 15, 3, 93])
    for division, values in [
        ("Аренда 2", [40, 25, 5, 1, 31]),
        ("Выкуп 2", [60, 40, 10, 2, 52]),
        ("Прокат", [20, 10, None, None, 10]),
    ]:
        row = ["ТС1", None, None, None, division, None, None, *values]
        ws.append(row)
        if division != "Прокат" or not remove_last_driver:
            row[5] = "=Имя"
            ws.append(row)
    wb.save(path)
    wb.close()


def add_element(path, omit=None, accrued=100):
    # Имена и переносы строк соответствуют двум уровням заголовка в 1С.
    columns = {
        "Оплата\nК": 5, "Оплата\nВнутреннее": 2, "Оплата\nН": 7,
        "Начислено": accrued, "Оплата\nВнутреннее перемещение": 3, "Оплата\nВнутренний": 4,
        "Оплата\nБезналичные": 1.25, "Оплата\nМобильное приложение": 6,
        "Оплата\nНаличные Аренда": 8, "Оплата\nПени": 9, "Оплата\nПрочее": 10,
        "Оплата\nКомпенсация": 23.50, "Оплата\nШтрафы": -3.75,
        "оплата\nТопливо": 300, "Остаток": 700,
    }
    if omit:
        del columns[omit]
    with path.open("rb") as source:
        wb = load_workbook(source)
    ws = wb.active
    ws["M1"] = "Баланс Element"
    for col, (name, amount) in enumerate(columns.items(), 13):
        ws.cell(2, col, name)
        # Третья группа (Прокат) отсутствует в отфильтрованной детализации.
        for row_number, multiplier in [(3, 4), (4, 1), (5, 1), (6, 1), (7, 1), (8, 2), (9, 2)]:
            ws.cell(row_number, col, amount * multiplier)
            if name.casefold().startswith("оплата\n"):
                ws.cell(row_number, 12).value += amount * multiplier
    wb.save(path)
    wb.close()


class ReportTests(TestCase):
    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.balance = Path(folder.name) / "баланс"
        self.output = Path(folder.name) / "отчёт.xlsx"
        self.cash = CashSummary(Decimal("-7.1"), 3, Decimal(40), {
            "ТС1 - 123": RentMovement(Decimal(90), Decimal(10)),
            "ТС1 - 456": RentMovement(Decimal(60), Decimal(20)),
            "": RentMovement(Decimal(0), Decimal(10)),
        })

    def generate(self):
        build_report(self.balance, self.cash, date(2024, 2, 1), self.output)

    def test_strict_report_still_rejects_an_incomplete_rent_reconciliation(self):
        make_balance(self.balance)
        self.cash.rent_issues.append(RentIssue(
            12345, date(2024, 2, 8), "ТС2", Decimal(12300), "приход аренды без пометки «сторно»"
        ))
        with self.assertRaisesRegex(ValueError, "строка 12345: приход аренды"):
            self.generate()
        self.assertFalse(self.output.exists())

    def test_beta_replaces_only_buyout_deposit_and_ignores_driver_subtotals(self):
        beta = self.output.with_name("Beta.xlsx")
        # Обе базы содержат одни и те же ТС. Суммы выкупа Alpha и аренды Beta
        # специально превышают ожидаемый итог, чтобы заметить двойной учёт.
        for heading in ("Долг депозит", "Долг по депозиту"):
            with self.subTest(heading=heading):
                self.add_section_columns(heading, [
                    ("Начислено", (900, 600, 300)),
                    ("Оплата карта", (999, 11, 300)),
                    ("Оплата банк", (350, 12, 100)),
                    ("Оплата\nЯндекс", (55, 13, 35)),
                    ("Оплата наличные", (340, 14, 30)),
                    ("Оплата внутреннее", (345, 7, 50)),
                    ("Остаток", (91, 660, 0)),
                ])
                self.balance.replace(beta)
                self.add_section_columns("Долг депозит", [("Оплата банк", (13.5, 800, 200))])
                build_report_period(self.balance, self.cash, date(2024, 2, 1), date(2024, 2, 29), self.output,
                                    beta_balances_path=beta)
                wb = load_workbook(self.output)
                try:
                    cell = wb["Лист1"]["D2"]
                    self.assertEqual(cell.value, 70.5)
                    self.assertIn("Alpha — 13,50", cell.comment.text)
                    self.assertIn("Beta — 57,00", cell.comment.text)
                    self.assertEqual(wb["Лист1"]["B2"].value, 80)
                    self.assertEqual(wb["Общ.А+В"]["M3"].value, 813.5)
                finally:
                    wb.close()

    def test_beta_with_both_deposit_headings_leaves_previous_report(self):
        beta = self.output.with_name("Beta.xlsx")
        self.add_section_columns("Долг депозит", [("Оплата карта", (999, 57, 300)), ("Оплата банк", (27, 38, 9))])
        with self.balance.open("rb") as source:
            wb = load_workbook(source)
        try:
            wb.active["N1"] = "Долг по депозиту"
            wb.save(beta)
        finally:
            wb.close()
        self.add_section_columns("Долг депозит", [("Оплата банк", (13.5, 800, 200))])
        self.generate()
        previous = self.output.read_bytes()

        with self.assertRaisesRegex(ValueError, "Beta.*Долг депозит.*Долг по депозиту"):
            build_report_period(self.balance, self.cash, date(2024, 2, 1), date(2024, 2, 29), self.output,
                                beta_balances_path=beta)

        self.assertEqual(self.output.read_bytes(), previous)

    def test_beta_with_no_buyout_group_or_unrecognized_deposit_stops_the_build(self):
        beta = self.output.with_name("Beta.xlsx")
        self.add_section_columns("Долг депозит", [("Оплата карта", (17, 0, 3))])
        with self.balance.open("rb") as source:
            wb = load_workbook(source)
        try:
            sheet = wb.active
            for row in (6, 7):
                sheet.cell(row, 5).value = "Другой офис"
            wb.save(beta)
            args = (self.balance, self.cash, date(2024, 2, 1), date(2024, 2, 29), self.output)
            with self.assertRaisesRegex(ValueError, "Beta.*Выкуп"):
                build_report_period(*args, beta_balances_path=beta)
            self.assertFalse(self.output.exists())
            make_balance(beta)
            with self.assertRaisesRegex(ValueError, "Beta"):
                build_report_period(*args, beta_balances_path=beta)
            self.assertFalse(self.output.exists())
        finally:
            wb.close()

    def add_section_columns(self, section, columns, vehicles=("ТС1", "ТС1", "ТС1")):
        make_balance(self.balance)
        with self.balance.open("rb") as stream:
            wb = load_workbook(stream)
        sheet = wb.active
        sheet["M1"] = section
        for row, vehicle in zip((4, 6, 8), vehicles, strict=True):
            sheet.cell(row, 1, vehicle)
            sheet.cell(row + 1, 1, vehicle)
        for col, (heading, amounts) in enumerate(columns, 13):
            sheet.cell(2, col, heading)
            # Аренда 2 и Выкуп 2 попадают в Общ.А+В, Прокат остаётся только в источнике.
            for row, amount in zip((4, 6, 8), amounts, strict=True):
                for index in (row, row + 1):  # Итог ТС и его единственный водитель.
                    sheet.cell(index, col, amount)
                    if heading.startswith("Оплата"):
                        sheet.cell(index, 12).value += amount
            sheet.cell(3, col, sum(amounts))
            if heading.startswith("Оплата"):
                sheet.cell(3, 12).value += sum(amounts)
        wb.save(self.balance)
        wb.close()

    def read_penalty_cash(self, rows, *, include_channel=True, division=None, driver=None):
        cash_path = self.output.with_name("касса.xlsx")
        workbook = Workbook()
        sheet = workbook.active
        header = ["ТС", "Раздел баланса", "Группа", "Описание", "Приход", "Расход", "Дата операции"]
        if include_channel:
            header.append("Способ оплаты")
        sheet.append([*header, "Подразделение", "Водитель"])
        for vehicle, section, group, description, incoming, outgoing, channel in rows:
            row = [vehicle, section, group, description, incoming, outgoing, date(2024, 2, 1)]
            if include_channel:
                row.append(channel)
            sheet.append([*row, division, driver])
        workbook.save(cash_path)
        workbook.close()
        self.cash.penalty_cancellations = read_cash(cash_path, date(2024, 2, 1)).penalty_cancellations

    def test_penalties_remove_only_marked_payments_in_selected_vehicle_totals(self):
        self.add_section_columns("Пени", [
            ("Начислено", (250, 350, 450)),
            ("Оплата Компенсация", (70, 21, 50)),
            ("Оплата Яндекс", (0, 99, 0)),
            ("Оплата Внутренний", (30, 0, 0)),
            ("Остаток", (100, 200, 300)),
        ], vehicles=("ТС1", "ТС2", "ТС3"))
        repeated = ("тс1 - 123", "Пени", "Пополнение баланса", "«ОТМЕНА ПЕНИ», отмена пени", 10, None, "Компенсация")
        self.read_penalty_cash([
            repeated,
            repeated,
            ("ТС1", "Пени", "Пополнение баланса", "Компенсация пени", 50, None, "Компенсация"),
            ("ТС2", "Пени", "Другое поступление", "Отмена пени", 20, None, "Яндекс"),
            ("ТС3", "Пени", "Пополнение баланса", "Отмена пени", 50, None, "Компенсация"),
            ("ТС3", "Пени", "Пополнение баланса", "Отмена пени", 50, None, None),
            ("ТС1", "Пени", "Пополнение баланса", "Отмена пени", 30, None, "Отсутствующий канал"),
            ("ТС1", "Пени", "Пополнение баланса", "Отмена пени", 30, None, "Яндекс"),
            ("ТС1", "Пени", "Пени", "Отмена пени", 30, None, "Внутренний"),
            ("ТС1", "Пени", "Пополнение баланса", "Отмена пени", None, 25, "Компенсация"),
            ("ТС1", "Штрафы", "Пополнение баланса", "Отмена пени", 20, None, "Компенсация"),
        ])
        self.generate()
        result = load_workbook(self.output)
        try:
            summary = result["Лист1"]
            cell = summary["I2"]
            self.assertEqual(cell.value, 180)
            self.assertIn("220,00 ₽", cell.comment.text)
            self.assertIn("40,00 ₽", cell.comment.text)
            self.assertEqual(summary["N2"].value, -7.1)
            self.assertEqual(result["Общ.А+В"]["N3"].value, 91)
        finally:
            result.close()

    def test_penalty_cancellation_in_excluded_division_cannot_reduce_other_payments(self):
        self.add_section_columns("Пени", [("Оплата Яндекс", (80, 90, 0))], vehicles=("ТС1", "ТС2", "ТС1"))
        self.read_penalty_cash([
            ("ТС1", "Пени", "Пополнение баланса", "Отмена пени", 25, None, "Яндекс"),
        ], division="Прокат")
        self.generate()
        result = load_workbook(self.output, read_only=True)
        try:
            self.assertEqual(result["Лист1"]["I2"].value, 170)
        finally:
            result.close()

    def test_penalty_cancellation_checks_the_driver_when_identified_in_cash(self):
        self.add_section_columns("Пени", [("Оплата Яндекс", (80, 90, 0))], vehicles=("ТС1", "ТС2", "ТС3"))
        for driver, expected in (("=Имя", 145), ("Другой водитель", None)):
            with self.subTest(driver=driver):
                self.read_penalty_cash([
                    ("ТС1", "Пени", "Пополнение баланса", "Отмена пени", 25, None, "Яндекс"),
                ], driver=driver)
                self.generate()
                result = load_workbook(self.output)
                try:
                    cell = result["Лист1"]["I2"]
                    self.assertEqual(cell.value, expected)
                    if expected is None:
                        self.assertIn("Водитель не найден", cell.comment.text)
                finally:
                    result.close()

    def test_penalty_conflicts_show_reason_and_leave_summary_for_review(self):
        cases = [
            (("ТС1", "ТС2", "ТС3"), "ТС1", None, 25, False, "способ оплаты"),
            (("ТС1", "ТС2", "ТС3"), None, "Яндекс", 25, True, "Не указано ТС"),
            (("ТС1", "ТС2", "ТС3"), "ТС1", "Яндекс", 81, True, "превышает оплаты ТС"),
            (("ТС1", "ТС2", "ТС1"), "ТС1", "Яндекс", 25, True, "внутри и вне отбора"),
        ]
        for vehicles, vehicle, channel, amount, include_channel, reason in cases:
            with self.subTest(reason=reason):
                self.add_section_columns("Пени", [("Оплата Яндекс", (80, 90, 100))], vehicles=vehicles)
                self.read_penalty_cash([
                    (vehicle, "Пени", "Пополнение баланса", "Отмена пени", amount, None, channel),
                ], include_channel=include_channel)
                self.generate()
                result = load_workbook(self.output)
                try:
                    summary = result["Лист1"]
                    cell = summary["I2"]
                    self.assertIsNone(cell.value)
                    self.assertEqual(cell.style, "Сверить")
                    self.assertIn(reason, cell.comment.text)
                    self.assertEqual(summary["B2"].value, 80)
                finally:
                    result.close()

    def test_misc_payments_exclude_only_osago_and_round_selected_vehicle_sum_once(self):
        for sign in (1, -1):
            with self.subTest(sign=sign):
                self.add_section_columns("Прочее", [
                    ("Остаток", (600, 900, 1200)),
                    ("Оплата\nОСАГО", (-10, -10, -10)),
                    ("Оплата\nОСАГО дополнительно", (sign * 0.25, sign, 100)),
                    ("Оплата Новый канал", (sign, sign * 0.25, 200)),
                    ("Начислено", (250, 350, 450)),
                ])
                self.generate()
                result = load_workbook(self.output)
                try:
                    cell = result["Лист1"]["J2"]
                    # Два включённых канала по ±1,25: только итог ±2,50 округляется до ±3.
                    self.assertEqual(cell.value, sign * 3)
                    self.assertNotEqual(cell.style, "Сверить")
                finally:
                    result.close()

    def test_misc_only_osago_is_zero_but_absent_payment_columns_need_review(self):
        for heading, expected in (("Оплата ОСАГО", 0), ("Остаток", None)):
            with self.subTest(heading=heading):
                self.add_section_columns("Прочее", [(heading, (10, 20, 30))])
                self.generate()
                result = load_workbook(self.output)
                try:
                    cell = result["Лист1"]["J2"]
                    self.assertEqual(cell.value, expected)
                    self.assertEqual(cell.style == "Сверить", expected is None)
                finally:
                    result.close()

    def test_repeated_vehicles_new_channels_and_incomplete_summary(self):
        make_balance(self.balance)
        self.generate()
        wb = load_workbook(self.output)
        self.addCleanup(wb.close)
        self.assertEqual(wb.sheetnames, ["Аренда Фев.2024", "Выкуп Фев.2024", "Общ.А+В", "Лист1"])
        combined = wb["Общ.А+В"]
        self.assertEqual(combined["A3"].value, "Итого количество ТС 2")
        self.assertEqual(combined["K1"].value, "Новая статья")
        self.assertEqual(combined["K3"].value, 3)
        self.assertEqual(combined.row_dimensions[5].outlineLevel, 1)
        self.assertEqual(combined["F5"].data_type, "s")
        summary = wb["Лист1"]
        self.assertEqual(summary["A2"].value.date(), date(2024, 2, 1))
        self.assertEqual(summary["A2"].number_format, "mm.yyyy")
        self.assertEqual(summary["B2"].value, 80)
        self.assertEqual(summary["N2"].value, -7.1)
        self.assertIsNone(summary["J2"].value)
        self.assertEqual(summary["J2"].style, "Сверить")
        self.assertIsNone(summary["M2"].value)
        self.assertEqual(summary["M2"].style, "Сверить")
        self.assertIn("включая 0", summary["M2"].comment.text)
        self.assertIn("Комиссия Яндекс", summary["A7"].value)
        self.assertEqual(summary["P2"].value, '=IF(COUNT(B2:O2)=14,SUM(B2:O2),"Требует сверки")')
        self.assertIn("COUNT(Q2:U2)", summary["V2"].value)
        self.assertEqual(summary["J13"].value, "Нет ТС в кассе")
        self.assertEqual([summary.cell(14, col).value for col in range(2, 11)],
                         [3, 2, 2, 150, 30, 120, 120, 0, "Совпадает"])

    def test_period_labels_use_both_selected_dates(self):
        make_balance(self.balance)
        last = date(2025, 1, 1)
        for first in (date(2024, 12, 31), last):
            with self.subTest(first=first):
                build_report_period(self.balance, self.cash, first, last, self.output)
                wb = load_workbook(self.output)
                try:
                    label = f"{first:%d.%m.%Y}–{last:%d.%m.%Y}"
                    self.assertEqual(wb.sheetnames, [f"Аренда {label}", f"Выкуп {label}", "Общ.А+В", "Лист1"])
                    self.assertTrue(all(len(name) <= 31 for name in wb.sheetnames))
                    sheet = wb["Лист1"]
                    self.assertEqual(sheet["A2"].value, label)
                    self.assertIn("за период", sheet["A9"].value)
                    self.assertIn("за период", sheet["J2"].comment.text)
                finally:
                    wb.close()

    def test_invalid_period_rejected_before_opening_files(self):
        with self.assertRaisesRegex(ValueError, "Начало периода"):
            build_report_period(self.balance, self.cash, date(2025, 1, 1), date(2024, 12, 31), self.output)
        self.assertFalse(self.output.exists())

    def test_driver_truncation_rejected(self):
        make_balance(self.balance, remove_last_driver=True)
        with self.assertRaisesRegex(ValueError, "водителей"):
            self.generate()
        self.assertFalse(self.output.exists())

    def test_balance_uses_all_xml_rows_despite_understated_sheet_dimension(self):
        make_balance(self.balance)
        with self.balance.open("rb") as stream:
            book = load_workbook(stream)
        sheet = book.active
        with patch.object(sheet, "calculate_dimension", return_value="A1:G2"):
            book.save(self.balance)
        book.close()
        self.generate()
        result = load_workbook(self.output)
        self.addCleanup(result.close)
        self.assertEqual(result["Лист1"]["B2"].value, 80)

    def test_element_source_totals_are_visible_for_reconciliation(self):
        make_balance(self.balance)
        self.cash.element_count = 4
        self.cash.element_income = Decimal("10.15")
        self.cash.element_expense = Decimal("12.30")
        self.generate()
        wb = load_workbook(self.output)
        self.addCleanup(wb.close)
        sheet = wb["Лист1"]
        self.assertIsNone(sheet["O2"].value)
        self.assertIn("отсутствует раздел", sheet["O2"].comment.text)
        self.assertEqual([sheet.cell(13, i).value for i in range(12, 16)], [4, 10.15, 12.3, -2.15])

    def test_element_uses_all_payment_channels_and_all_vehicle_totals_once(self):
        for accrued, expected in [(100, 1100), (375, 0), (400, -100)]:
            with self.subTest(accrued=accrued):
                make_balance(self.balance)
                add_element(self.balance, accrued=accrued)
                self.generate()
                wb = load_workbook(self.output)
                try:
                    sheet = wb["Лист1"]
                    self.assertEqual(sheet["O2"].value, expected)
                    self.assertNotEqual(sheet["O2"].style, "Сверить")
                    self.assertNotIn("Баланс Element", sheet["A7"].value)
                    self.assertIn("По всем ТС", sheet["O2"].comment.text)
                    self.assertIn("COUNT(B2:O2)", sheet["P2"].value)
                    self.assertEqual(sheet["B2"].value, 80)
                finally:
                    wb.close()

    def test_element_omitted_payment_contributes_zero_after_source_validation(self):
        for accrued, expected in [(40, 1308), (400, -132)]:
            with self.subTest(accrued=accrued):
                make_balance(self.balance)
                add_element(self.balance, omit="Оплата\nНаличные Аренда", accrued=accrued)
                self.generate()
                wb = load_workbook(self.output)
                try:
                    self.assertEqual(wb["Лист1"]["O2"].value, expected)
                finally:
                    wb.close()

    def test_missing_element_accrual_leaves_summary_for_review(self):
        make_balance(self.balance)
        add_element(self.balance, omit="Начислено")
        self.generate()
        wb = load_workbook(self.output)
        self.addCleanup(wb.close)
        sheet = wb["Лист1"]
        self.assertIsNone(sheet["O2"].value)
        self.assertEqual(sheet["O2"].style, "Сверить")
        self.assertIn("«Начислено»", sheet["O2"].comment.text)
        self.assertIn("Баланс Element", sheet["A7"].value)

    def test_element_duplicate_case_variants_cannot_double_payments_or_accruals(self):
        for duplicate in ["оплата К", "начислено"]:
            with self.subTest(duplicate=duplicate):
                make_balance(self.balance)
                add_element(self.balance)
                with self.balance.open("rb") as source:
                    wb = load_workbook(source)
                wb.active.cell(2, wb.active.max_column + 1, duplicate)
                wb.save(self.balance)
                wb.close()
                with self.assertRaisesRegex(ValueError, "повторяется колонка"):
                    self.generate()

    def test_unverified_compensation_is_editable_and_explained(self):
        make_balance(self.balance)
        self.cash.compensation = None
        self.generate()
        wb = load_workbook(self.output)
        self.addCleanup(wb.close)
        sheet = wb["Лист1"]
        self.assertIsNone(sheet["N2"].value)
        self.assertEqual(sheet["N2"].style, "Сверить")
        self.assertIn("расход", sheet["N2"].comment.text)
        self.assertIn("Компенсация", sheet["A7"].value)
        self.assertIn("40,00 ₽", sheet["A9"].value)

    def test_missing_payment_channel_rejected(self):
        make_balance(self.balance)
        with self.balance.open("rb") as stream:
            wb = load_workbook(stream)
        wb.active.delete_cols(10)
        wb.save(self.balance)
        wb.close()
        with self.assertRaisesRegex(ValueError, "Сумма каналов оплаты"):
            self.generate()
        self.assertFalse(self.output.exists())

    def test_vehicle_count_rejected(self):
        make_balance(self.balance, count=4)
        with self.assertRaisesRegex(ValueError, "Строк ТС 3"):
            self.generate()

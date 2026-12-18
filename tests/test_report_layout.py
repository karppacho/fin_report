from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import load_workbook

from report_layout import write_single_report


SOURCE_SECTIONS = ("Alpha", "Beta", "Gamma", "Детализация депозитов", "Сальдо в выгрузке по ТС")
DEPOSIT_RENT = "Оплаты по депозиту · аренда Alpha"
DEPOSIT_BUYOUT = "Долг по депозиту · оплаты выкупа Alpha"
BETA_DEPOSIT_TOTAL = "Оплаты по депозиту · аренда и выкуп Beta"
BETA_DEPOSIT_BUYOUT = "Оплаты по депозиту · выкуп Beta"
GAMMA_DEPOSIT = "Оплаты по депозиту · Gamma"


def source_row(sheet, section, label, *, occurrence=1):
    current = None
    labels = sheet.iter_rows(min_row=22, max_col=1, values_only=True)
    for row, (value,) in enumerate(labels, 22):
        if value in SOURCE_SECTIONS:
            current = value
        elif current == section and value == label:
            occurrence -= 1
            if occurrence == 0:
                return row
    raise AssertionError(f"В разделе «{section}» отсутствует нужная строка «{label}»")


class SingleReportLayoutTests(TestCase):
    def make_report(self, amounts, *, first=date(2027, 2, 1), last=date(2027, 2, 28), data_only=False):
        directory = TemporaryDirectory()
        self.addCleanup(directory.cleanup)
        path = Path(directory.name) / "report.xlsx"
        write_single_report(path, first, last, amounts)
        book = load_workbook(path, data_only=data_only)
        self.addCleanup(book.close)
        self.assertEqual(book.sheetnames, ["Отчет"])
        self.assertEqual(book.active.title, "Отчет")
        return book.active

    def test_base_headings_match_the_approved_report_columns(self):
        sheet = self.make_report({})
        common = ("Долг по депозиту", "Долг повреждения", "Накопления", "ОСАГО", "ОСГОП",
                  "Пени", "Прочее", "Рассрочка долга", "Штрафы")
        payout_start = ("Выплаты водителям", "Комиссия за пополнения")
        payout_end = ("Выплаты страховые", "Из рекламы", "Итог")
        standard = (None, "Аренда", "Выкуп", *common, "Комиссия Яндекс", "Компенсация",
                    "Баланс Element", "Итог", *payout_start, "Комиссия парка за пополнение", *payout_end)
        for row, headings in (
            (5, (None, None, "Общая", *common, "Комиссия парка с  Яндекс", "Компенсация",
                 "Баланс Element", "Итог", *payout_start,
                 "Комиссия парка за пополнение через Элемент", *payout_end)),
            (11, standard),
            (15, standard),
        ):
            with self.subTest(row=row):
                self.assertEqual(tuple(cell.value for cell in sheet[row]), headings)

    def test_keeps_approved_layout_and_lists_1c_sources(self):
        sheet = self.make_report({
            "alpha_total": {"Q": 750, "O": 69, "J": 31},
            "beta_total": {"D": 54},
            "beta_rent": {"D": 21},
            "beta_buyout": {"D": 33},
            "beta_source_issues": {"Q": "В форме Beta виден только отбор другого подразделения."},
            "gamma_total": {"Q": 0, "W": 29, "N": -6},
        })

        self.assertEqual((sheet["A4"].value, sheet["A10"].value, sheet["A14"].value), ("Alpha", "Beta", "Gamma"))
        self.assertEqual(sheet["A12"].value, "Всего Beta")
        self.assertEqual(sheet["A20"].value, "Источники и полнота отчёта")
        self.assertEqual(sheet["L23"].value, "Источник")
        self.assertEqual(sheet["E1"].value, "Февраль 2027   ·   ₽")
        self.assertEqual((sheet.max_column, sheet.freeze_panes), (22, "B1"))
        self.assertEqual(sheet["A4"].fill.fgColor.rgb, "FF205B51")
        self.assertIn("«К выплате»", sheet["Q16"].comment.text)
        self.assertEqual(sheet["A4"].font.name, "Calibri")
        self.assertEqual((sheet["Q8"].value, sheet["O8"].value, sheet["J8"].value), (750, 69, 31))
        self.assertEqual((sheet["Q16"].value, sheet["T16"].value, sheet["N16"].value), (0, None, -6))
        self.assertIsNone(sheet["Q6"].value)
        self.assertIsNone(sheet["Q7"].value)

        buyout = source_row(sheet, "Beta", BETA_DEPOSIT_BUYOUT)
        self.assertEqual(sheet[f"D{buyout}"].value, 33)
        self.assertIn("оплаты за период", sheet[f"L{buyout}"].value)
        beta_drivers = source_row(sheet, "Beta", "Выплаты водителям")
        self.assertEqual(sheet[f"F{beta_drivers}"].value, "В форме Beta виден только отбор другого подразделения.")
        gamma_drivers = source_row(sheet, "Gamma", "Выплаты водителям")
        self.assertEqual(sheet[f"D{gamma_drivers}"].value, 0)
        self.assertEqual(sheet[f"F{gamma_drivers}"].value, "Получено из 1С.")
        self.assertEqual(sheet["D12"].value, 54)
        beta_deposit = source_row(sheet, "Beta", BETA_DEPOSIT_TOTAL)
        self.assertEqual(sheet[f"D{beta_deposit}"].value, 54)
        self.assertIn("оплаты за период", sheet[f"L{beta_deposit}"].value)

    def test_deposit_payments_use_each_base_and_sum_confirmed_alpha_groups(self):
        amounts = {
            "alpha_total": {"B": 100, "C": 200, "D": 950},
            "alpha_rent": {"B": 90, "C": 40, "D": 50},
            "alpha_buyout": {"B": 10, "C": 160, "D": 900},
            "beta_buyout": {"D": 160},
            "beta_deposit_ending": {"buyout": 140},
            "gamma_total": {"D": 25},
        }
        sheet = self.make_report(amounts, first=date(2027, 2, 2), last=date(2027, 2, 22))
        self.assertIn("02.02.2027 — 22.02.2027", sheet["E1"].value)
        self.assertEqual((sheet["B6"].value, sheet["C6"].value, sheet["B7"].value, sheet["C7"].value),
                         (90, 100, 160, 200))
        self.assertEqual((sheet["B8"].value, sheet["C8"].value), (250, 300))
        self.assertIn("Прямые оплаты", sheet["B5"].comment.text)
        self.assertIn("перешедших между группами", sheet["C5"].comment.text)
        for label, amount in (("Аренда · прямые оплаты", 90), ("Выкуп · прямые оплаты", 160),
                              ("Аренда · общая", 100), ("Выкуп · общая", 200)):
            row = source_row(sheet, "Alpha", label)
            self.assertEqual(sheet[f"D{row}"].value, amount, label)
        debt_row = source_row(sheet, "Alpha", DEPOSIT_BUYOUT)
        beta_deposit = source_row(sheet, "Beta", BETA_DEPOSIT_TOTAL)
        for address in ("D12", f"D{beta_deposit}"):
            self.assertIsNone(sheet[address].value, address)
        for address, expected in {"D6": 50, "D7": 900, "D8": 950, "D16": 25, f"D{debt_row}": 900}.items():
            self.assertEqual(sheet[address].value, expected, address)
        for section, label, expected in (
            ("Alpha", DEPOSIT_RENT, 50),
            ("Beta", BETA_DEPOSIT_BUYOUT, 160),
            ("Детализация депозитов", "Долг по депозиту · выкуп Beta", 140),
            ("Детализация депозитов", "Оплаты по депозиту · выкуп Alpha", 900),
            ("Детализация депозитов", GAMMA_DEPOSIT, 25),
        ):
            row = source_row(sheet, section, label)
            self.assertEqual(sheet[f"D{row}"].value, expected, label)
        self.assertIn("без начислений и остатка", sheet[f"L{debt_row}"].value)

        sheet = self.make_report({
            **amounts,
            "alpha_deposit_ending": {"rent": Decimal("12.50"), "buyout": 88},
            "alpha_buyout": {**amounts["alpha_buyout"], "D": 0},
            "beta_total": {"D": 175},
            "beta_deposit_ending": {"rent": 10, "buyout": 140},
            "gamma_total": {"D": 0},
            "gamma_deposit_ending": {"total": 130},
            "beta_label": "Офис из выгрузки",
        })
        for address, expected in {"D6": 50, "D7": 0, "D8": 50, "D12": 175, "D16": 0,
                                  f"D{source_row(sheet, 'Alpha', DEPOSIT_BUYOUT)}": 0}.items():
            self.assertEqual(sheet[address].value, expected, address)
        self.assertEqual(sheet["A12"].value, "Офис из выгрузки")

        missing = self.make_report({**amounts, "alpha_buyout": {"D": None}})
        self.assertEqual(tuple(missing[f"D{row}"].value for row in (6, 7, 8)), (50, None, None))

    def test_alpha_direct_subtotal_requires_both_amounts_even_with_confirmed_overall_payments(self):
        sheet = self.make_report({
            "alpha_rent": {"B": 0},
            "alpha_total": {"B": 12, "C": 30},
        }, data_only=True)
        self.assertEqual(tuple(sheet[address].value for address in ("B6", "B7", "B8", "C8")), (0, None, None, 42))

    def test_income_totals_follow_the_numeric_articles_in_each_summary_row(self):
        sheet = self.make_report({
            "alpha_rent": {"B": 90, "D": 50, "M": 0},
            "alpha_buyout": {"C": 160, "D": 330},
            "alpha_total": {"B": 100, "C": 200, "M": 127},
            "beta_total": {"B": 30, "C": 70, "M": 0},
            "gamma_total": {"B": 40, "C": 80, "M": -9},
        })

        for row, direct, overall, deposit in ((6, 90, 100, 50), (7, 160, 200, 330), (8, 250, 300, 380)):
            with self.subTest(row=row):
                self.assertEqual(tuple(sheet[f"{column}{row}"].value for column in "BCD"), (direct, overall, deposit))
                articles = f"C{row}:O{row}"
                self.assertEqual(sheet[f"P{row}"].value, f'=IF(COUNT({articles})>0,ROUND(SUM({articles}),2),"")')
        for row in (12, 16):
            with self.subTest(row=row):
                articles = f"B{row}:O{row}"
                self.assertEqual(sheet[f"P{row}"].value, f'=IF(COUNT({articles})>0,ROUND(SUM({articles}),2),"")')

        self.assertEqual(sheet["M8"].value, '=IF(COUNT(M6:M7)>0,ROUND(SUM(M6:M7),2),"")')
        self.assertEqual(tuple(sheet[address].value for address in ("M6", "M7", "M12", "M16")), (0, None, 0, -9))

    def test_income_sources_and_partial_total_indicator_follow_the_summary(self):
        sheet = self.make_report({})
        for company, header, row in (("Alpha", 5, 8), ("Beta", 11, 12), ("Gamma", 15, 16)):
            commission_label = sheet[f"M{header}"].value
            for label, address in ((commission_label, f"M{row}"), ("Итог", f"P{row}")):
                with self.subTest(company=company, address=address):
                    source = source_row(sheet, company, label)
                    self.assertEqual(sheet[f"D{source}"].value, f'=IF(ISNUMBER({address}),{address},"")')
                    status = sheet[f"F{source}"]
                    self.assertEqual(status.data_type, "f")
                    if address == "M8":
                        self.assertIn("COUNT(M6:M7)=2", status.value)
                        self.assertIn("COUNT(M6:M7)=1", status.value)
                    else:
                        self.assertIn(f"ISNUMBER({address})", status.value)
                    if address.startswith("P"):
                        self.assertIn("Неполный итог", status.value)
                        if row == 8:
                            self.assertIn("COUNT(M6:M7)=2", status.value)

        for row, left in ((6, "C"), (7, "C"), (8, "C"), (12, "B"), (16, "B")):
            address = f"P{row}"
            with self.subTest(address=address):
                rule, = sheet.conditional_formatting[address]
                articles = f"{left}{row}:O{row}"
                complete = f"COUNT({articles})=COLUMNS({articles})"
                if row == 8:
                    complete = f"AND({complete},COUNT(M6:M7)=2)"
                self.assertEqual(rule.formula, [f"NOT({complete})"])
                formats = rule.dxf.numFmt.formatCode.split(";")
                self.assertEqual(len(formats), 3)
                for number_format in formats:
                    self.assertRegex(number_format, r'" *\*"|\\\*')

    def test_primary_amounts_have_values_before_excel_recalculates(self):
        complete = dict.fromkeys("BCDEFGHIJKLMNOQRSTU", 0)
        complete.update(B=100, C=200, Q=100, R=-3, S=7, T=8, U=55, W=23)
        sheet = self.make_report({
            "alpha_rent": {**complete, "D": 7},
            "alpha_buyout": {**complete, "D": 15},
            "alpha_deposit_ending": {"rent": 5},
            "beta_total": {**complete, "I": None},
            "beta_deposit_ending": {"total": 0},
            "gamma_total": {**complete, "D": 25, "U": None},
            "gamma_deposit_ending": {"total": 0},
        }, data_only=True)

        for address, expected in {"B6": 100, "B7": 200, "B8": 300, "C6": 200, "C7": 400, "C8": 600,
                                  "Q8": 200, "R12": -3,
                                  "Q16": 100, "R16": -3, "S16": 7, "T16": 8}.items():
            self.assertEqual(sheet[address].value, expected, address)
        advertising_row = source_row(sheet, "Alpha", "Из рекламы")
        payout_row = source_row(sheet, "Alpha", "Итог", occurrence=2)
        for address in ("U8", "U12", "U16", "V6", "V8", "V12", "V16",
                        f"D{advertising_row}", f"D{payout_row}"):
            self.assertIsNone(sheet[address].value, address)

    def test_advertising_has_one_input_per_base_and_linked_payouts(self):
        sheet = self.make_report({
            "alpha_rent": {"U": 1},
            "alpha_buyout": {"U": 2},
            "alpha_total": {"U": 3},
            "beta_total": {"U": 4},
            "gamma_total": {"U": 5},
        })

        validation = {str(rule.sqref): rule for rule in sheet.data_validations.dataValidation}
        self.assertEqual(set(validation), {"U8", "U12", "U16"})
        self.assertEqual(sheet.parent.calculation.calcMode, "auto")
        for address in ("U6", "U7"):
            self.assertIsNone(sheet[address].value)
            self.assertNotEqual(sheet[address].style, "entry_amount")
            self.assertIn("U8", sheet[address].comment.text)
        for company, row in (("Alpha", 8), ("Beta", 12), ("Gamma", 16)):
            address, total_address = f"U{row}", f"V{row}"
            primary = f"Q{row}:T{row}"
            self.assertIsNone(sheet[address].value)
            self.assertEqual(sheet[address].fill.fgColor.rgb, "FFFFF0CD")
            self.assertIn(address, sheet["A17"].value)
            self.assertIn("оставьте ячейку пустой", sheet[address].comment.text)
            rule = validation[address]
            self.assertTrue(rule.allowBlank)
            self.assertTrue(rule.showErrorMessage)
            self.assertEqual(rule.formula1, f"ISNUMBER({address})")
            articles = f"Q{row}:{address}"
            self.assertEqual(sheet[total_address].value,
                             f'=IF(COUNT({articles})=5,ROUND(SUM({articles}),2),"")')
            advertising = source_row(sheet, company, "Из рекламы")
            total = source_row(sheet, company, "Итог", occurrence=2)
            self.assertEqual(sheet[f"D{advertising}"].value, f'=IF(ISNUMBER({address}),{address},"")')
            self.assertIn("Ожидает ввода сотрудником", sheet[f"F{advertising}"].value)
            self.assertIn(f"сотрудник в {address}", sheet[f"L{advertising}"].value)
            self.assertEqual(sheet[f"D{total}"].value, f'=IF(ISNUMBER({total_address}),{total_address},"")')
            self.assertIn(f"ISNUMBER({address})", sheet[f"F{total}"].value)
            self.assertIn(f"COUNT({primary})=4", sheet[f"F{total}"].value)

    def test_payout_amounts_and_sources_follow_the_approved_order_for_each_base(self):
        payouts = {"Q": 82, "R": -3, "S": 11, "T": 28, "W": 7}
        sheet = self.make_report({key: payouts for key in ("alpha_total", "beta_total", "gamma_total")})
        for company, summary_row, park_label in (
            ("Alpha", 8, "Комиссия парка за пополнение через Элемент"),
            ("Beta", 12, "Комиссия парка за пополнение"),
            ("Gamma", 16, "Комиссия парка за пополнение"),
        ):
            rows = []
            for column, label, amount, source in (
                ("Q", "Выплаты водителям", 82, "QIWI"),
                ("R", "Комиссия за пополнения", -3, "комиссия платёжной системы"),
                ("S", park_label, 11, "комиссия парка"),
                ("T", "Выплаты страховые", 28, "Приходные кассовые ордера"),
            ):
                with self.subTest(company=company, column=column):
                    row = source_row(sheet, company, label)
                    self.assertEqual(sheet[f"{column}{summary_row}"].value, amount)
                    self.assertEqual(sheet[f"D{row}"].value, amount)
                    self.assertIn(source, sheet[f"L{row}"].value)
                    rows.append(row)
            rows.extend((source_row(sheet, company, "Из рекламы"), source_row(sheet, company, "Итог", occurrence=2)))
            self.assertEqual(rows, sorted(rows), company)
            park = source_row(sheet, company, "Комиссия парка с выплат водителям · справочно")
            self.assertEqual(sheet[f"D{park}"].value, 7)
            self.assertGreater(park, rows[-1])

    def test_alpha_qiwi_breakdown_and_unavailable_topup_split_are_not_mixed(self):
        sheet = self.make_report({
            "alpha_rent": {"Q": 60},
            "alpha_buyout": {"Q": 40},
            "alpha_total": {"Q": 100, "R": -20, "S": 50},
        })
        self.assertEqual(tuple(sheet[f"Q{row}"].value for row in (6, 7, 8)), (60, 40, 100))
        for name, amount in (("аренда", 60), ("выкуп", 40)):
            row = source_row(sheet, "Alpha", f"Выплаты водителям · {name}")
            self.assertEqual(sheet[f"D{row}"].value, amount)
        for address in ("R6", "S6", "R7", "S7"):
            self.assertIsNone(sheet[address].value)
            self.assertIn("не подтверждает", sheet[address].comment.text)

    def test_primary_deposit_balance_keeps_its_sign_and_is_separate_from_ending_debt(self):
        sheet = self.make_report({
            "alpha_deposit_balance": {"rent": -25},
            "beta_deposit_balance": {"rent": 10, "buyout": -30, "total": -20},
            "gamma_deposit_balance": {"total": 0},
            "gamma_total": {"D": 125},
        }, data_only=True)

        self.assertEqual(sheet["D16"].value, 125)
        detail = source_row(sheet, "Детализация депозитов", GAMMA_DEPOSIT)
        self.assertEqual(sheet[f"D{detail}"].value, 125)
        section = "Сальдо в выгрузке по ТС"
        for label, amount in (("Аренда Alpha", -25), ("Аренда Beta", 10), ("Выкуп Beta", -30),
                              ("Аренда и выкуп Beta", -20), ("Всего Gamma", 0)):
            row = source_row(sheet, section, label)
            self.assertEqual(sheet[f"D{row}"].value, amount, label)
            self.assertIn("01.02.2027 — 28.02.2027", sheet[f"L{row}"].value)
            self.assertIn("«Остаток»", sheet[f"L{row}"].value)
            self.assertEqual(sheet[f"F{row}"].value, "Сальдо со знаком из 1С.")
        for address in ("D6", "D7", "D8", "D12"):
            self.assertIsNone(sheet[address].value, address)

        missing = self.make_report({"beta_deposit_balance": {"buyout": 0}})
        buyout = source_row(missing, section, "Выкуп Beta")
        self.assertEqual(missing[f"D{buyout}"].value, 0)
        beta = source_row(missing, section, "Аренда и выкуп Beta")
        self.assertIsNone(missing[f"D{beta}"].value)
        self.assertEqual(missing[f"F{beta}"].value, "Сальдо не подтверждено выгрузкой.")

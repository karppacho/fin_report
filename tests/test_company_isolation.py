from datetime import date, datetime
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import load_workbook
from test_cash_movements import HEADERS, rent
from test_gamma_report import write_report_sources, write_rows
from test_report_amounts import write_balance

from financial_report import META
from open_1c import generate_period

FIRST, LAST = date(2024, 2, 1), date(2024, 2, 29)
SHARED_PLATE = "ТС общее"
DETAIL_SHEETS = ("Аренда Фев.2024", "Выкуп Фев.2024", "Общ.А+В")
SUMMARY_HEADERS = (
    "Период", "Аренда", "Выкуп", "Долг по депозиту", "Долг повреждения",
    "Накопления", "ОСАГО", "ОСГОП", "Пени", "Прочее", "Рассрочка долга", "Штрафы",
    "Комиссия Яндекс", "Компенсация", "Баланс Element", "Итог", "Выплаты водителям",
    "Комиссия за пополнения", "Комиссия парка за пополнение", "Выплаты страховые", "Из рекламы", "Итог",
)
RECONCILIATION_HEADERS = (
    "ТС", "Строк ТС в балансе", "Из них в отчёте", "Обозначений ТС в кассе",
    "Расход аренды", "Возврат сторно", "Расход минус сторно", "Начислено по балансу 1С",
    "Разница (баланс − касса)", "Результат",
)


def write_company_balance(path, company, division, scale):
    headers = [
        [*META, "Аренда", None, "Выкуп", "Долг депозит", "Баланс Element", None, "Итого оплачено"],
        [None] * len(META) + ["Начислено", "Оплата банк", "Оплата банк", "Оплата банк",
                            "Начислено", "Оплата банк", None],
    ]
    vehicles = [
        (SHARED_PLATE, division, "Водитель аренды", (30, 20, 0, 3, 10, 4, 27)),
        (f"ТС выкупа {company}", "Выкуп", "Водитель выкупа", (0, 0, 70, 5, 6, 9, 84)),
    ]
    rows = []
    for plate, group, driver, values in vehicles:
        amounts = [scale * value for value in values]
        rows.append([plate, None, None, None, group, None, None, *amounts])
        rows.append([plate, None, None, None, group, f"{driver} {company}", None, *amounts])
    totals = [scale * sum(amounts) for amounts in zip(*(row[3] for row in vehicles))]
    write_rows(path, [*headers, ["Итого количество ТС 2", *([None] * 6), *totals], *rows])


def write_company_cash(path, scale):
    write_rows(path, [
        HEADERS,
        rent(expense=35 * scale, when=FIRST, vehicle=SHARED_PLATE + " - 1"),
        rent("Сторно", income=5 * scale, expense=None, when=LAST, vehicle=SHARED_PLATE + " - 1"),
        [SHARED_PLATE, "Прочее", None, "Компенсация", 12 * scale, None, LAST],
        [SHARED_PLATE, "Баланс Element", "Пополнение", "Прочее", 90 * scale, None, LAST],
        [SHARED_PLATE, "Баланс Element", "Списание", "Прочее", None, 18 * scale, LAST],
    ])


class CompanyIsolationTests(TestCase):
    def test_partial_beta_import_does_not_invent_reconciliation_or_cash_totals(self):
        source = Path(self.enterContext(TemporaryDirectory()))
        write_report_sources(source, FIRST, LAST)
        balance = source / "beta-balances.xlsx"
        write_balance(balance, [("Долг депозит", "Оплата банк")], [("ТС1", "Выкуп 2", (61,))])
        for cash, reason in ((None, "кассы"), (source / "beta-cash.xlsx", "Начислено")):
            with self.subTest(cash=cash):
                result = generate_period(source / "cash.xlsx", source / "balances.xlsx", FIRST, LAST,
                                         source / "reports", beta_balances_path=balance, beta_cash_path=cash)
                book = load_workbook(result / "Финансовый отчёт по ТС Beta 02.2024.xlsx")
                try:
                    self.assertEqual(book[DETAIL_SHEETS[0]]["A3"].value, "Итого количество ТС 0")
                    self.assertEqual(book[DETAIL_SHEETS[1]]["A3"].value, "Итого количество ТС 1")
                    self.assertEqual(book.active["D2"].value, 61)
                    self.assertIn(reason, book.active["A4"].value)
                    self.assertIsNone(book.active["A7"].value)
                    self.assertIsNone(book.active["I2"].value)
                    self.assertEqual(book.active["L7"].value, None if cash is None else 0)
                finally:
                    book.close()

    def test_company_books_use_only_their_own_balances_drivers_and_cash(self):
        source = Path(self.enterContext(TemporaryDirectory()))
        write_report_sources(source, FIRST, LAST)
        companies = (
            ("Alpha", "Аренда 2", 1, source / "balances.xlsx", source / "cash.xlsx"),
            ("Beta", "Аренда", 10, source / "beta-balances.xlsx", source / "beta-cash.xlsx"),
            ("Gamma", "Прокат", 100, source / "gamma" / "balances.xlsx", source / "gamma" / "cash.xlsx"),
        )
        for company, division, scale, balance_path, cash_path in companies:
            write_company_balance(balance_path, company, division, scale)
            write_company_cash(cash_path, scale)

        result = generate_period(
            source / "cash.xlsx", source / "balances.xlsx", FIRST, LAST, source / "reports",
            beta_balances_path=source / "beta-balances.xlsx",
            beta_cash_path=source / "beta-cash.xlsx", gamma_dir=source / "gamma",
        )
        self.assertEqual(len(list(result.iterdir())), 3)
        for company, _, scale, _, _ in companies:
            with self.subTest(company=company):
                path = result / f"Финансовый отчёт по ТС {company} 02.2024.xlsx"
                with path.open("rb") as stream:
                    book = load_workbook(stream)
                try:
                    self.check_company_book(book, company, scale)
                finally:
                    book.close()

    def check_company_book(self, book, company, scale):
        self.assertEqual(book.sheetnames, [*DETAIL_SHEETS, "Отчет"])
        self.assertEqual(book.active.title, "Отчет")
        rent_vehicle = (SHARED_PLATE, None)
        rent_driver = (SHARED_PLATE, f"Водитель аренды {company}")
        buyout_plate = f"ТС выкупа {company}"
        buyout_vehicle = (buyout_plate, None)
        buyout_driver = (buyout_plate, f"Водитель выкупа {company}")
        for name, identities, money in (
            (DETAIL_SHEETS[0], [rent_vehicle, rent_driver], (30, 20, 0, 3, 10, 4, 27)),
            (DETAIL_SHEETS[1], [buyout_vehicle, buyout_driver], (0, 0, 70, 5, 6, 9, 84)),
            (DETAIL_SHEETS[2], [rent_vehicle, rent_driver, buyout_vehicle, buyout_driver], (30, 20, 70, 8, 16, 13, 111)),
        ):
            sheet = book[name]
            self.assertEqual(sheet.freeze_panes, "B4")
            self.assertEqual(sheet.row_dimensions[4].outlineLevel, 0)
            self.assertEqual(sheet.row_dimensions[5].outlineLevel, 1)
            self.assertEqual([(row[0], row[5]) for row in sheet.iter_rows(min_row=4, values_only=True)], identities)
            self.assertEqual(tuple(cell.value for cell in sheet["H3:N3"][0]), tuple(scale * value for value in money))

        report = book.active
        self.assertEqual(report.freeze_panes, "B3")
        self.assertSetEqual({str(r) for r in report.merged_cells.ranges}, {"A4:K4", "L5:O5"})
        self.assertIn("Сверка охватывает все подразделения", report["A4"].value)
        self.assertEqual(report.max_row, 7)
        self.assertEqual({str(rule.sqref) for rule in report.data_validations.dataValidation}, {"M2", "U2"})
        self.assertEqual(report.conditional_formatting["P2"][0].formula, ["COUNT(B2:O2)<14"])
        self.assertIn("*", report.conditional_formatting["P2"][0].dxf.numFmt.formatCode)
        self.assertEqual(tuple(cell.value for cell in report["A1:V1"][0]), SUMMARY_HEADERS)
        self.assertEqual(report["A2"].value, datetime.combine(FIRST, datetime.min.time()))
        self.assertEqual(report["A2"].number_format, "mm.yyyy")
        for address, amount in {"B2": 20, "C2": 70, "D2": 8, "N2": -12, "O2": -3}.items():
            self.assertEqual(report[address].value, scale * amount, address)
        for address in ("E2", "M2", "U2"):
            self.assertIsNone(report[address].value, address)
            self.assertIsNotNone(report[address].comment, address)
            self.assertTrue(report[address].comment.text.strip(), address)
        self.assertEqual(report["P2"].value, '=IF(COUNT(B2:O2)>0,ROUND(SUM(B2:O2),2),"")')
        self.assertEqual(report["V2"].value, '=IF(COUNT(Q2:U2)=5,ROUND(SUM(Q2:U2),2),"")')

        self.assertEqual(tuple(cell.value for cell in report["A6:J6"][0]), RECONCILIATION_HEADERS)
        self.assertEqual(tuple(cell.value for cell in report["A7:J7"][0]),
                         (SHARED_PLATE.upper(), 1, 1, 1, 35 * scale, 5 * scale, 30 * scale, 30 * scale, 0, "Совпадает"))
        self.assertEqual(report["L5"].value, "Движения кассы «Баланс Element» (справочно)")
        self.assertEqual(tuple(cell.value for cell in report["L6:O6"][0]),
                         ("Операций", "Приход", "Расход", "Сальдо (приход − расход)"))
        self.assertEqual(tuple(cell.value for cell in report["L7:O7"][0]), (2, 90 * scale, 18 * scale, 72 * scale))

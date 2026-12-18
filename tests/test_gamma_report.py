from datetime import date
from decimal import Decimal
import json
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase

from openpyxl import Workbook, load_workbook

from cash_movements import read_cash_period
from financial_report import META
from open_1c import collected_beta_sources, generate_period
from test_cash_movements import HEADERS, rent
from test_financial_report import make_balance
from test_one_c_exports import TOPUP_ROWS, write_payout_files
from test_qiwi_export import QIWI_ROWS


def write_rows(path, rows):
    book = Workbook()
    try:
        for row in rows:
            book.active.append(row)
        book.save(path)
    finally:
        book.close()


def write_deposit_balance(path, rent_deposit, buyout_deposit):
    make_balance(path)
    with path.open("rb") as source:
        balance = load_workbook(source)
    try:
        sheet = balance.active
        sheet["M1"] = "Долг депозит"
        sheet["M2"] = "Оплата банк"
        for row, amount in [(3, rent_deposit + buyout_deposit),
                            (4, rent_deposit), (5, rent_deposit),
                            (6, buyout_deposit), (7, buyout_deposit)]:
            sheet.cell(row, 13, amount)
            sheet.cell(row, 12).value += amount
        balance.save(path)
    finally:
        balance.close()


def write_gamma_balance(path, *, deposit_heading="Долг депозит"):
    sections = ["Аренда", None, "Выкуп", deposit_heading, "Пени", "Прочее", None,
                "Баланс Element", None, "Комиссия парка по Яндекс", "Комиссия парка с выплат", "Итого оплачено"]
    fields = ["Начислено", "Оплата банк", "Оплата банк", "Оплата банк", "Оплата банк",
              "Оплата банк", "Оплата ОСАГО", "Начислено", "Оплата банк", None, None, None]
    vehicles = [
        ("ТС1", "Аренда", (35, 36, 0, 11, 45, 2.4, 50, 5, 12, -6.5, 6)),
        ("ТС10", "Прокат", (25, 25, 0, 23, 9, 2.4, 50, 3, 7, 0, 2)),
        ("ТС2", "Выкуп", (0, 0, 55, 47, 10, 3.8, 50, 11, 4, -12.5, 4)),
        ("ТС100", "Другой офис", (600, 500, 700, 400, 300, 200, 100, 50, 71, -9, 50)),
    ]
    rows = []
    totals = [Decimal(0)] * len(sections)
    for vehicle, division, amounts in vehicles:
        paid = sum(Decimal(str(amounts[index])) for index in (1, 2, 3, 4, 5, 6, 8))
        money = [*amounts, paid]
        totals = [total + Decimal(str(amount)) for total, amount in zip(totals, money, strict=True)]
        rows.append([vehicle, None, None, None, division, None, None, *money])
        rows.append([vehicle, None, None, None, division, "Водитель", None, *money])
    total_row = [f"Итого количество ТС {len(vehicles)}", *([None] * (len(META) - 1)), *totals]
    write_rows(path, [[*META, *sections], [None] * len(META) + fields, total_row, *rows])


def write_beta_collection_fixture(folder, first, last):
    write_rows(folder / "beta-cash.xlsx", [
        HEADERS,
        [None, "Прочее", None, "Компенсация", 3, None, first],
        [None, "Прочее", None, "Компенсация", 5, None, last],
    ])
    status = {name: {"status": "unverified", "reason": "Нет отчёта в синтетической базе."}
              for name in ("topups", "receipts", "qiwi")}
    (folder / "beta-source-status.json").write_text(json.dumps(status, ensure_ascii=False), encoding="utf-8")


def write_report_sources(folder, first, last):
    """Заполнить тестовую папку выгрузками трёх баз для одного периода."""
    write_rows(folder / "cash.xlsx", [
        HEADERS,
        [None, "Прочее", None, "Компенсация", 5, None, first],
        [None, "Прочее", None, "Компенсация", 7, None, last],
    ])
    write_deposit_balance(folder / "balances.xlsx", 17, 100)
    write_deposit_balance(folder / "beta-balances.xlsx", 200, 27)
    write_beta_collection_fixture(folder, first, last)
    write_rows(folder / "topups.xlsx", TOPUP_ROWS)
    write_payout_files(folder, last)

    gamma = folder / "gamma"
    gamma.mkdir()
    cash = [HEADERS + ["Способ оплаты"]]
    for vehicle, charge, refund in [("ТС1 - 123", 40, 5), ("ТС10", 28, 3)]:
        cash.append(rent(expense=charge, vehicle=vehicle, when=first))
        cash.append(rent("Сторно", income=refund, expense=None, vehicle=vehicle, when=last))
    for vehicle, amount in [("ТС1 - 789", 5), ("ТС10", 3), ("ТС100", 30)]:
        cash.append([vehicle, "Пени", "Отмена пени", "Прочее", amount, None, last, "Банк"])
    cash.append([None, "Прочее", None, "Компенсация", 19, None, last])
    write_rows(gamma / "cash.xlsx", cash)
    write_gamma_balance(gamma / "balances.xlsx")
    write_rows(gamma / "topups.xlsx", [
        *TOPUP_ROWS[:2],
        ["Тестовый кошелёк Gamma", 100, 84.25, 15.75, 11.50, 4.25],
        ["Итого", 100, 84.25, 15.75, 11.50, 4.25],
    ])
    write_rows(gamma / "qiwi.xlsx", [
        ["Отбор:", 'Подразделение В списке "Аренда; Прокат; Выкуп"'],
        QIWI_ROWS[1],
        ["Итого", -650.25, 543.21, 107.04],
    ])
    write_rows(gamma / "receipts.xlsx", [
        ["Приходный кассовый ордер"],
        ["Дата", "Номер", "Сумма", "Описание"],
        [last, "001", 78.9, "Страховая выплата по ДТП. ТС1"],
        [last, "002", 400, "Другие поступления"],
    ])


class GammaReportTests(TestCase):
    companies = ("Alpha", "Beta", "Gamma")

    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.sources = Path(folder.name).resolve()
        self.output = self.sources / "reports"
        self.first = date(2025, 12, 31)
        self.last = date(2026, 1, 1)
        write_report_sources(self.sources, self.first, self.last)

    def generate_report(self, *, beta=True, gamma=True):
        beta_sources = {}
        if beta:
            beta_sources = {
                "beta_balances_path": self.sources / "beta-balances.xlsx",
                **collected_beta_sources(self.sources),
            }
        return generate_period(
            self.sources / "cash.xlsx", self.sources / "balances.xlsx", self.first, self.last, self.output,
            topups_path=self.sources / "topups.xlsx",
            qiwi_path=self.sources / "qiwi.xlsx", receipts_path=self.sources / "receipts.xlsx",
            **beta_sources,
            **({"gamma_dir": self.sources / "gamma"} if gamma else {}),
        )

    def report_path(self, folder, company):
        return folder / f"Финансовый отчёт по ТС {company} 31.12.2025 — 01.01.2026.xlsx"

    def open_report(self, folder, company):
        with self.report_path(folder, company).open("rb") as source:
            book = load_workbook(source)
        self.addCleanup(book.close)
        return book

    def summary_cells(self, sheet):
        return [[cell.value for cell in row] for row in sheet["A1:V2"]]

    def published_files(self, folder):
        return {path.name: path.read_bytes() for path in folder.glob("*.xlsx")}

    def check_review_rows(self, sheet, issues, *, after_row=6):
        self.assertRegex(sheet["A4"].value.lower(), rf"спорных операций\D+{len(issues)}\b")
        review_rows = [
            (row_number, values)
            for row_number, values in enumerate(
                sheet.iter_rows(min_row=7, max_col=10, values_only=True), start=7
            )
            if values[9] == "Проверить"
        ]
        self.assertEqual(len(review_rows), len(issues))
        for (row_number, values), (vehicle, when, source_row, amount, reason) in zip(review_rows, issues):
            with self.subTest(source_row=source_row):
                self.assertGreater(row_number, after_row)
                self.assertEqual(values[1:9], (None,) * 8)
                label = values[0]
                for fragment in (vehicle, when.strftime("%d.%m.%Y"), f"строка {source_row}", reason):
                    self.assertIn(fragment, label)
                self.assertRegex(label.replace(" ", "").replace("\xa0", "").replace("\u202f", ""),
                                 rf"(?<!\d){amount}(?:[.,]00)?(?!\d)")

    def test_gamma_uses_its_own_deposit_with_the_alternate_heading(self):
        write_gamma_balance(self.sources / "gamma" / "balances.xlsx", deposit_heading="Долг по депозиту")
        folder = self.generate_report()
        for company, amount in (("Alpha", 117), ("Beta", 227), ("Gamma", 81)):
            with self.subTest(company=company):
                self.assertEqual(self.open_report(folder, company)["Отчет"]["D2"].value, amount)

    def test_gamma_summary_does_not_depend_on_rent_reconciliation(self):
        baseline = self.generate_report()
        good = self.open_report(baseline, "Gamma")["Отчет"]
        self.assertEqual(good["A7"].value, "ТС1")
        path = self.sources / "gamma" / "cash.xlsx"
        with path.open("rb") as stream:
            cash = load_workbook(stream)
        try:
            first_issue_row = cash.active.max_row + 1
            cash.active.append(rent("Сторно", expense=100, when=self.first))
            cash.active.append(rent("Возврат", income=100, expense=None, when=self.last))
            cash.save(path)
            changed = self.generate_report()
            actual = self.open_report(changed, "Gamma")["Отчет"]
            self.assertEqual(self.summary_cells(actual), self.summary_cells(good))
            self.assertEqual([[cell.value for cell in row] for row in actual["A6:J8"]],
                             [[cell.value for cell in row] for row in good["A6:J8"]])
            self.check_review_rows(actual, [
                ("Тест", self.first, first_issue_row, 100, "сторно аренды проведено расходом"),
                ("Тест", self.last, first_issue_row + 1, 100, "приход аренды без пометки"),
            ], after_row=8)
            for company in ("Alpha", "Beta"):
                old = self.open_report(baseline, company)["Отчет"]
                new = self.open_report(changed, company)["Отчет"]
                self.assertEqual(list(new.values), list(old.values))

            cash.active.append(rent("Сторно", income=20, expense=30, when=self.last))
            cash.save(path)
            published = set(self.output.iterdir())
            with self.assertRaisesRegex(ValueError, "Gamma.*одновременно указаны приход и расход"):
                self.generate_report()
            self.assertEqual(set(self.output.iterdir()), published)
        finally:
            cash.close()

    def test_rent_receipt_does_not_change_alpha_or_beta_payments_or_reversals(self):
        baseline = self.generate_report()
        cases = (("Alpha", "cash.xlsx", 12300), ("Beta", "beta-cash.xlsx", 5600))
        reason = "приход аренды без пометки"
        for company, filename, amount in cases:
            with self.subTest(company=company):
                path = self.sources / filename
                with path.open("rb") as stream:
                    cash = load_workbook(stream)
                try:
                    cash.active.append(rent("Оплата наличными", income=amount, expense=None, when=self.last))
                    cash.save(path)
                finally:
                    cash.close()
                summary = read_cash_period(path, self.first, self.last, require_rent_reconciliation=False)
                self.assertIn(reason, summary.rent_reconciliation_issue)
                self.assertEqual((summary.storno_count, summary.storno_amount), (0, 0))
        changed = self.generate_report()
        for company, _, amount in cases:
            with self.subTest(company=company):
                old = self.open_report(baseline, company)["Отчет"]
                actual = self.open_report(changed, company)["Отчет"]
                self.assertEqual(self.summary_cells(actual), self.summary_cells(old))
                self.check_review_rows(actual, [("Тест", self.last, 4, amount, reason)])

    def test_confirmed_reversals_before_and_after_a_disputed_movement_are_preserved(self):
        path = self.sources / "gamma" / "cash.xlsx"
        rows = [
            HEADERS,
            rent(expense=44, vehicle="ТС1 - 111", when=self.first),
            rent(expense=29, vehicle="ТС10", when=self.first),
            rent("Сторно", income=3, expense=None, vehicle="ТС1 - 111", when=self.first),
            rent("Сторно", income=6, expense=None, vehicle="ТС1 - 111", when=self.last),
            rent("Сторно", income=4, expense=None, vehicle="ТС10", when=self.last),
        ]
        write_rows(path, rows)
        baseline = self.open_report(self.generate_report(), "Gamma")["Отчет"]
        rows.insert(4, rent("Возврат", income=90, expense=None, vehicle="ТС1 - 222", when=self.last))
        write_rows(path, rows)
        actual = self.open_report(self.generate_report(), "Gamma")["Отчет"]
        self.assertEqual(self.summary_cells(actual), self.summary_cells(baseline))
        self.assertEqual((baseline["A7"].value, baseline["I7"].value, baseline["J7"].value),
                         ("ТС1", 0, "Совпадает"))
        self.assertEqual(actual["A7"].value, "ТС1")
        self.assertEqual(actual["F7"].value, 9)
        self.assertIsNone(actual["I7"].value)
        self.assertEqual(actual["J7"].value, "Требует сверки")
        self.assertEqual(tuple(cell.value for cell in actual["A8:J8"][0]),
                         ("ТС10", 1, 1, 1, 29, 4, 25, 25, 0, "Совпадает"))
        self.check_review_rows(actual, [("ТС1", self.last, 5, 90, "приход аренды без пометки")], after_row=8)

    def test_each_call_publishes_only_the_supplied_companies_in_a_new_folder(self):
        for beta, gamma, companies in (
            (False, False, ("Alpha",)),
            (True, False, ("Alpha", "Beta")),
            (False, True, ("Alpha", "Gamma")),
            (True, True, self.companies),
        ):
            with self.subTest(beta=beta, gamma=gamma):
                folder = self.generate_report(beta=beta, gamma=gamma)
                self.assertEqual(folder.parent, self.output)
                self.assertEqual(set(folder.iterdir()), {self.report_path(folder, name) for name in companies})
                alpha = self.open_report(folder, "Alpha")["Отчет"]
                self.assertEqual(alpha["D2"].value, 117)

        saved = self.published_files(folder)
        again = self.generate_report()
        self.assertNotEqual(again, folder)
        self.assertEqual(self.published_files(folder), saved)

    def test_company_specific_payouts_and_missing_beta_sources(self):
        folder = self.generate_report()
        alpha = self.open_report(folder, "Alpha")["Отчет"]
        beta = self.open_report(folder, "Beta")["Отчет"]
        gamma = self.open_report(folder, "Gamma")["Отчет"]
        self.assertEqual([cell.value for cell in alpha["Q2:T2"][0]], [1200.25, -1234.25, 2468.50, 3200.30])
        self.assertEqual([cell.value for cell in gamma["Q2:T2"][0]], [543.21, -4.25, 11.50, 78.9])
        for cell in beta["Q2:T2"][0]:
            with self.subTest(cell=cell.coordinate):
                self.assertIsNone(cell.value)
                self.assertIsNotNone(cell.comment)
                self.assertIn("Нет отчёта в синтетической базе", cell.comment.text)
        for address, amount in {"B2": 61, "C2": 55, "I2": 56, "J2": 8.6, "N2": -19, "O2": 25}.items():
            with self.subTest(cell=address):
                self.assertEqual(gamma[address].value, amount)

    def test_invalid_gamma_source_leaves_existing_report_untouched(self):
        existing = self.generate_report()
        saved = self.published_files(existing)
        gamma = self.sources / "gamma"
        qiwi = gamma / "qiwi.xlsx"
        valid = qiwi.read_bytes()
        write_rows(qiwi, QIWI_ROWS)
        with self.assertRaisesRegex(ValueError, "QIWI"):
            self.generate_report()
        self.assertEqual(list(self.output.iterdir()), [existing])
        self.assertEqual(self.published_files(existing), saved)

        qiwi.write_bytes(valid)
        balance_path = gamma / "balances.xlsx"
        with balance_path.open("rb") as source:
            balance = load_workbook(source)
        try:
            balance.active["A3"] = "Итого количество ТС 99"
            balance.save(balance_path)
        finally:
            balance.close()
        with self.assertRaisesRegex(ValueError, "Gamma"):
            self.generate_report()
        self.assertEqual(list(self.output.iterdir()), [existing])
        self.assertEqual(self.published_files(existing), saved)

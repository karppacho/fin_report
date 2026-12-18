import unittest
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

from cash_movements import CashSummary
from financial_report import build_report_period
from payout_sources import GAMMA_QIWI_DEPARTMENTS, read_driver_payout, read_insurance_payout
from test_financial_report import make_balance


FIRST, LAST = date(2026, 10, 1), date(2026, 10, 31)
RECEIPTS = ["ЦФО", "Дата", "Номер", "Сумма", "Водитель", "ТС", "Контрагент", "Пользователь", "Описание"]
QIWI_RULE = 'Подразделение В списке "Аренда 1; Аренда 2; Выкуп; Выкуп 2; Аренда 3; Аренда 4"'


def receipt(number, amount, note, day=FIRST):
    return ["Подразделение", day, number, amount, None, None, "Получатель", None, note]


class PayoutSourceTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))
        self.source = self.folder / "выгрузка"

    def write(self, *rows):
        wb = Workbook()
        for row in rows:
            wb.active.append(row)
        wb.save(self.source)
        wb.close()
        return self.source

    def test_qiwi_grand_total_from_named_column_only(self):
        columns = [("Списано с баланса", 250, "1 270,55"),
                   ("К\nвыплате", 235, "1 235,33"), ("Комиссия", 15, 35.22)]
        for layout in (columns, columns[1:] + columns[:1], columns[-1:] + columns[:-1]):
            with self.subTest(layout=layout):
                headers, detail, totals = zip(*layout)
                self.write(["Отчет по выплатам через QIWI (Основной)"], ["Период:", "01.10.2026 — 31.10.2026"],
                           ["Отбор:", QIWI_RULE], ["Электронный кошелек", *headers],
                           ["Группа", *detail], ["Детализация", *detail], ["Итого", *totals])
                self.assertEqual(read_driver_payout(self.source, FIRST, LAST), Decimal("1235.33"))
        with self.assertRaisesRegex(ValueError, "период"):
            read_driver_payout(self.source, FIRST, FIRST)

    def test_qiwi_native_layout_checks_printed_filter_and_rejects_extra_conditions(self):
        header = ["Электронный кошелек", None, "К выплате", "Списано с баланса", "Комиссия"]
        rule = QIWI_RULE
        for setting, extra in ((rule, []), (rule.replace("; Аренда 4", ""), []), (rule, [[None, "Водитель Равно Тест"]])):
            with self.subTest(setting=setting, extra=extra):
                self.write(["Параметры:", None, "Период: 01.10.2026 - 31.10.2026"], ["Отбор:", None, setting],
                           *extra, [], header, ["Итого", None, 0, 200, 10])
                if setting == rule and not extra:
                    self.assertEqual(read_driver_payout(self.source, FIRST, LAST), Decimal(0))
                else:
                    with self.assertRaisesRegex(ValueError, "Отбор QIWI"):
                        read_driver_payout(self.source, FIRST, LAST)
        self.write(["Параметры:", "Период: 01.10.2026 - 31.10.2026"], header, ["Итого", None, 200, 145, 10])
        with self.assertRaisesRegex(ValueError, "Отбор QIWI"):
            read_driver_payout(self.source, FIRST, LAST)

    def test_qiwi_rejects_unrelated_or_ambiguous_excel(self):
        for rows in (
            [["Другой отчёт"], ["Название", "К выплате"], ["Итого", 200]],
            [["Отчет по пополнениям"], ["Номер QIWI", "К выплате"], ["Итого", 200]],
            [["Номер QIWI", "К выплате", "К выплате"], ["Итого", 30, 22]],
            [["Номер QIWI", "К выплате"], ["Итого", 10], ["Итого", 11]],
            [["Номер QIWI", "Списано с баланса", "К выплате"], ["Итого", 200, None]],
        ):
            with self.subTest(rows=rows):
                with self.assertRaises(ValueError):
                    read_driver_payout(self.write(["Отбор:", QIWI_RULE], *rows), FIRST, LAST)

    def test_gamma_qiwi_confirms_its_own_exact_set_of_departments(self):
        headers = ["Номер QIWI", "К выплате", "Списано с баланса"]
        period = ["Период:", "01.10.2026 — 31.10.2026"]
        rows = (headers, ["Итого", "1 234,50", 1250])
        prefix = "Подразделение В списке "
        self.write(period, ["Отбор:", prefix + '"Прокат; Аренда; Выкуп"'], *rows)
        self.assertEqual(
            read_driver_payout(self.source, FIRST, LAST, departments=GAMMA_QIWI_DEPARTMENTS),
            Decimal("1234.50"),
        )
        with self.assertRaisesRegex(ValueError, "шестью подразделениями"):
            read_driver_payout(self.source, FIRST, LAST)
        for rule in (QIWI_RULE, prefix + '"Аренда; Выкуп"', prefix + '"Аренда; Выкуп; Прокат; Выкуп"'):
            with self.subTest(rule=rule):
                self.write(period, ["Отбор:", rule], *rows)
                with self.assertRaisesRegex(ValueError, "Аренда, Прокат, Выкуп"):
                    read_driver_payout(self.source, FIRST, LAST, departments=GAMMA_QIWI_DEPARTMENTS)

    def test_qiwi_requires_payout_column_even_with_debit_total(self):
        for other in ("Комиссия", "Комиссия к выплате", "К выплате бонус"):
            with self.subTest(other=other):
                self.write(["Отбор:", QIWI_RULE], ["Номер QIWI", "Списано с баланса", other],
                           ["Итого", 200, 10])
                with self.assertRaisesRegex(ValueError, "не найдена колонка «К выплате»"):
                    read_driver_payout(self.source, FIRST, LAST)

    def test_pko_rejects_printed_restrictions_but_accepts_empty_filter_section(self):
        record = receipt("001", 100, "Страховая выплата по ДТП")
        for rule in ([["Отбор:", "ЦФО Равно Аренда 1"]], [["Отбор:"], [], [None, "ЦФО Равно Аренда 1"]]):
            with self.subTest(rule=rule):
                self.write(["Приходный кассовый ордер"], *rule, RECEIPTS, record)
                with self.assertRaisesRegex(ValueError, "дополнительный отбор"):
                    read_insurance_payout(self.source, FIRST, LAST)
        self.write(["Приходный кассовый ордер"], ["Отбор:"], [], RECEIPTS, record)
        self.assertEqual(read_insurance_payout(self.source, FIRST, LAST), 100)

    def test_pko_document_numbers_are_scoped_by_division(self):
        record = receipt("001", 100, "Страховая выплата по ДТП")
        another = list(record)
        another[0], another[3] = "Второе подразделение", 220
        self.write(RECEIPTS, record, another, record)
        self.assertEqual(read_insurance_payout(self.source, FIRST, LAST), 320)
        another[0] = record[0]
        self.write(RECEIPTS, record, another)
        with self.assertRaisesRegex(ValueError, "Противоречивый повтор"):
            read_insurance_payout(self.source, FIRST, LAST)

    def test_pko_phrase_in_description_unique_receipts_and_original_sign(self):
        first = receipt("001", "39 000,50", "ТС а000аа — СТРАХОВАЯ\n выплата\u00a0по ДТП за октябрь")
        last = receipt("002", -75, "страховая выплата по дтп ТС б000бб", datetime(2026, 10, 31, 23, 59, 59))
        other = receipt("003", 1000, "Страховая премия по договору")
        deleted = receipt("004", 300, "Страховая выплата по ДТП")
        self.write([*RECEIPTS, "Пометка удаления"], [*first, False], [*first, False], last, other,
                   [*deleted, True], ["Итого", None, None, 50000])
        self.assertEqual(read_insurance_payout(self.source, FIRST, LAST, expected_empty=False), Decimal("39225.50"))

    def test_pko_rejects_conflicts_wrong_date_and_another_document_type(self):
        for rows in (
            [RECEIPTS, receipt("001", 10, "Страховая выплата по ДТП"), receipt("001", 15, "Страховая выплата по ДТП")],
            [RECEIPTS, receipt("001", 10, "Текст", date(2026, 11, 1))],
            [["Расходный кассовый ордер"], RECEIPTS, receipt("001", 10, "Страховая выплата по ДТП")],
        ):
            with self.subTest(rows=rows):
                with self.assertRaises(ValueError):
                    read_insurance_payout(self.write(*rows), FIRST, LAST)

    def test_pko_zero_requires_recognized_table_and_matching_empty_state(self):
        for records in ([], [receipt("001", 10, "Страховка автомобиля")]):
            with self.subTest(rows=len(records)):
                self.write(RECEIPTS, *records)
                self.assertEqual(read_insurance_payout(self.source, FIRST, LAST, expected_empty=not records), Decimal(0))
                with self.assertRaisesRegex(ValueError, "Наличие ордеров"):
                    read_insurance_payout(self.source, FIRST, LAST, expected_empty=bool(records))
        with self.assertRaises(ValueError):
            read_insurance_payout(self.write(["Чужая таблица"]), FIRST, LAST)

    def test_pko_comment_does_not_override_document_description(self):
        phrase = "Страховая выплата по ДТП"
        self.write([*RECEIPTS, "Комментарий"], [*receipt("001", 100, "Другое основание"), phrase],
                   [*receipt("002", 20, f"Номер машины, {phrase}"), "Дополнение"])
        self.assertEqual(read_insurance_payout(self.source, FIRST, LAST), Decimal(20))

    def test_pko_rejects_missing_description_even_if_other_fields_contain_the_phrase(self):
        for substitute in ("Комментарий", "Основание"):
            with self.subTest(substitute=substitute):
                self.write(["Приходный кассовый ордер"], [*RECEIPTS[:-1], substitute],
                           receipt("001", 100, "Страховая выплата по ДТП"))
                with self.assertRaisesRegex(ValueError, "Описание"):
                    read_insurance_payout(self.source, FIRST, LAST)

    def test_workbook_uses_both_values_without_changing_their_sign_or_unset_state(self):
        balance = self.folder / "баланс.xlsx"
        make_balance(balance)
        cash = CashSummary(Decimal(0), 0, Decimal(0), {})
        output = self.folder / "отчёт.xlsx"
        for driver, insurance in ((None, None), (Decimal("1234567.89"), Decimal("2345678.91")),
                                  (Decimal("-1.25"), Decimal(0)), (Decimal(0), Decimal("-2.50"))):
            with self.subTest(driver=driver, insurance=insurance):
                build_report_period(balance, cash, FIRST, LAST, output, driver_payout=driver, insurance_payout=insurance)
                wb = load_workbook(output)
                try:
                    sheet = wb["Лист1"]
                    for address, amount in (("Q2", driver), ("T2", insurance)):
                        value = sheet[address].value
                        self.assertEqual(Decimal(str(value)) if value is not None else None, amount)
                        self.assertEqual(sheet[address].style == "Сверить", amount is None)
                    self.assertIn("Q2:U2", sheet["V2"].value)
                finally:
                    wb.close()

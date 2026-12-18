from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import patch

from openpyxl import Workbook

from cash_movements import PenaltyCancellation, RentMovement, normalize_vehicle, read_cash, read_cash_period


HEADERS = ["ТС", "Раздел баланса", "Описание", "Группа", "Приход", "Расход", "Дата операции"]
MONTH = date(2024, 2, 1)


def rent(description="Начисление", income=None, expense=100, vehicle="Тест - 00001", when=MONTH):
    return [vehicle, "Аренда", description, "Аренда автомобиля", income, expense, when]


class CashTests(TestCase):
    def read_rows(self, rows, header=HEADERS, period=None, *, require_rent_reconciliation=True):
        with TemporaryDirectory() as directory:
            path = Path(directory) / "выгрузка"
            workbook = Workbook(write_only=True)
            sheet = workbook.create_sheet()
            sheet.append(header)
            for row in rows:
                sheet.append(row)
            workbook.save(path)
            workbook.close()
            if period is None:
                return read_cash(path, MONTH)
            return read_cash_period(path, *period, require_rent_reconciliation=require_rent_reconciliation)

    def test_partial_rent_check_keeps_each_issue_separate_and_validates_later_rows(self):
        rows = [
            rent(expense=130),
            rent("сторно", 30, None),
            rent("Приход без основания", 12300, None, vehicle=None),
            rent("Сторно", expense="7,40", vehicle="ТС2", when="29.02.2024"),
            rent("сторно", 15, None),
        ]
        period = MONTH, date(2024, 2, 29)
        with self.assertRaisesRegex(ValueError, "строка 4: приход аренды"):
            self.read_rows(rows, period=period)
        result = self.read_rows(rows, period=period, require_rent_reconciliation=False)
        self.assertEqual((result.storno_count, result.storno_amount), (2, 45))
        self.assertEqual(result.rent_by_vehicle, {"Тест - 00001": RentMovement(Decimal(130), Decimal(45))})
        self.assertEqual([(i.line, i.day, i.vehicle, i.amount) for i in result.rent_issues], [
            (4, MONTH, "", Decimal(12300)), (5, period[1], "ТС2", Decimal("7.40")),
        ])
        for invalid in [rent(when="01.03.2024"), rent(expense=-1), rent(income=1, expense=2)]:
            with self.subTest(invalid=invalid), self.assertRaisesRegex(ValueError, "строка 7"):
                self.read_rows([*rows, invalid], period=period, require_rent_reconciliation=False)

    def test_charges_reversals_and_signed_compensation(self):
        rows = [
            rent(expense=100, when="29.02.2024"),
            rent("СТОРНО — простой", 60, None),
            rent("частичное сторно по другому основанию", 40, None),
            rent(vehicle=" Тест - 00002 ", expense=15),
            rent(vehicle=None, expense=8),
            ["Тест", "Другой раздел", "сторно", "Аренда автомобиля", 300, None, MONTH],
            ["Тест", "Аренда", "сторно", "Другое", 400, None, MONTH],
            [None, "Прочее", None, "Компенсация", "1 234,89", None, MONTH],
            [None, "Прочее", None, "Компенсация", None, 0, MONTH],
        ]
        summary = self.read_rows(rows)
        self.assertEqual((summary.storno_count, summary.storno_amount), (2, Decimal("100")))
        self.assertEqual(summary.compensation, Decimal("-1234.89"))
        self.assertEqual(summary.rent_by_vehicle, {
            "Тест - 00001": RentMovement(Decimal(100), Decimal(100)),
            "Тест - 00002": RentMovement(Decimal(15), Decimal(0)),
            "": RentMovement(Decimal(8), Decimal(0)),
        })
        self.assertEqual(normalize_vehicle(" Тест - 00001 "), normalize_vehicle("тест"))
        self.assertEqual(normalize_vehicle("Тест - номер"), "ТЕСТ - НОМЕР")

    def test_expense_requires_compensation_review_and_preserves_rent(self):
        incoming = [None, "Прочее", None, "Компенсация", 300, None, MONTH]
        outgoing = [None, "Прочее", None, "Компенсация", None, 20, MONTH]
        for rows in ([outgoing], [incoming, outgoing], [outgoing, incoming]):
            with self.subTest(rows=rows):
                summary = self.read_rows([*rows, rent("сторно", 100, None)])
                self.assertIsNone(summary.compensation)
                self.assertEqual(summary.storno_amount, Decimal(100))

    def test_element_uses_section_including_compensation_and_storno(self):
        rows = [
            [None, "Баланс Element", "", "Пополнение баланса", 190, None, MONTH],
            [None, "Баланс Element", "", "Компенсация", "30,25", None, MONTH],
            [None, "Баланс Element", "Сторно", "Пополнение баланса", None, "20,50", MONTH],
            [None, "Другой", "", "Баланс Element", 500, None, MONTH],
            [None, "Баланс Element архив", "", "Перевод", None, 700, MONTH],
        ]
        summary = self.read_rows(rows)
        self.assertEqual(summary.element_count, 3)
        self.assertEqual(summary.element_income, Decimal("220.25"))
        self.assertEqual(summary.element_expense, Decimal("20.50"))
        self.assertEqual(summary.compensation, Decimal("-30.25"))
        self.assertEqual(summary.storno_count, 0)

    def test_selects_penalty_cancellation_receipts_by_description(self):
        marked = [" Тест - 123 ", " пени ", "Причина: «ОТМЕНА Пени» (10), отмена пени.",
                  "Пополнение баланса", 10, None, MONTH, " Новый    Канал "]
        rows = [
            marked,
            marked,
            ["Тест", "Пени", "Отмена пени", "Другое поступление", 11, None, MONTH, "Яндекс"],
            ["Тест", "Пени", "Компенсация пени", "Пополнение баланса", 12, None, MONTH, "Яндекс"],
            ["Тест", "Пени", "Доотмена пени; отмена пени_архив", "Пополнение баланса", 13, None, MONTH, "Яндекс"],
            ["Тест", "Пени", "Не отмена пени", "Пополнение баланса", 13, None, MONTH, "Яндекс"],
            ["Тест", "Пени", "Комментарий: отмена пени не согласована", "Пополнение баланса", 13, None, MONTH, "Яндекс"],
            ["Тест", "Другое", "Отмена пени", "Пополнение баланса", 14, None, MONTH, "Яндекс"],
            ["Тест", "Пени", "Отмена пени", "Пени", 15, None, MONTH, "Внутренний"],
            ["Тест", "Пени", "Отмена пени", "Пополнение баланса", None, 16, MONTH, "Яндекс"],
        ]
        summary = self.read_rows(rows, [*HEADERS, "Способ оплаты"])
        self.assertEqual(summary.penalty_cancellations, [
            PenaltyCancellation(2, "ТЕСТ", "новый канал", Decimal(10)),
            PenaltyCancellation(3, "ТЕСТ", "новый канал", Decimal(10)),
            PenaltyCancellation(4, "ТЕСТ", "яндекс", Decimal(11)),
        ])

    def test_older_cash_format_preserves_cancellation_with_unknown_payment_method(self):
        self.assertFalse(self.read_rows([rent()]).penalty_cancellations)
        row = ["Тест", "Пени", "Отмена пени", "Пополнение баланса", 25, None, MONTH]
        summary = self.read_rows([row])
        self.assertEqual(summary.penalty_cancellations, [PenaltyCancellation(2, "ТЕСТ", "", Decimal(25))])

    def test_missing_trailing_fields(self):
        header = ["Дата операции", "Раздел баланса", "Группа", "Расход", "Приход", "ТС", "Описание"]
        row = [MONTH, "Аренда", "Аренда автомобиля", 125]
        summary = self.read_rows([row], header)
        self.assertEqual(summary.rent_by_vehicle, {"": RentMovement(Decimal(125), Decimal(0))})
        with self.assertRaisesRegex(ValueError, "строка 2: пустые приход и расход"):
            self.read_rows([row[:3]], header)

    def test_wrong_month_and_undated_rows(self):
        for when in ("01.03.2024", "29.02.2023", None):
            with self.subTest(when=when), self.assertRaisesRegex(ValueError, "строка 3"):
                self.read_rows([rent(), rent(when=when)])

    def test_inclusive_dates_across_new_year_and_single_day(self):
        first, last = date(2024, 12, 31), date(2025, 1, 1)
        for period, dates in [((first, last), [first, last]), ((last, last), [last])]:
            with self.subTest(period=period):
                summary = self.read_rows([rent(when=day) for day in dates], period=period)
                self.assertEqual(summary.rent_by_vehicle["Тест - 00001"].charges, 100 * len(dates))
        for outside in (date(2024, 12, 30), date(2025, 1, 2)):
            with self.subTest(outside=outside), self.assertRaisesRegex(ValueError, "строка 3:.*вне периода"):
                self.read_rows([rent(when=first), rent(when=outside)], period=(first, last))
        with self.assertRaisesRegex(ValueError, "Начало периода"):
            self.read_rows([], period=(last, first))

    def test_ordered_dates_include_last_second_and_validate_time(self):
        first, last = date(2024, 12, 31), date(2025, 1, 1)
        summary = self.read_rows([rent(when="01.01.2025 23:59:59")], period=(first, last))
        self.assertEqual(summary.rent_by_vehicle["Тест - 00001"].charges, 100)
        with self.assertRaisesRegex(ValueError, "вне периода"):
            self.read_rows([rent(when="02.01.2025 00:00:00")], period=(first, last))
        for incorrect in ("01.01.2025 24:00:00", "01.01.2025 23:59:60", "01.01.2025 текст"):
            with self.subTest(incorrect=incorrect), self.assertRaisesRegex(ValueError, "некорректная дата"):
                self.read_rows([rent(when=incorrect)], period=(first, last))

    def test_operations_after_declared_xml_dimension_are_checked_and_summed(self):
        first, last = date(2024, 12, 31), date(2025, 1, 1)
        with TemporaryDirectory() as directory:
            path = Path(directory) / "касса.xlsx"
            book = Workbook()
            self.addCleanup(book.close)
            sheet = book.active
            sheet.append(HEADERS)
            sheet.append(rent(when=first))
            sheet.append(rent(when=last))
            with patch.object(sheet, "calculate_dimension", return_value="A1:G2"):
                book.save(path)
                summary = read_cash_period(path, first, last)
                self.assertEqual(summary.rent_by_vehicle["Тест - 00001"].charges, 200)
                sheet["G3"] = date(2025, 1, 2)
                book.save(path)
                with self.assertRaisesRegex(ValueError, "строка 3:.*вне периода"):
                    read_cash_period(path, first, last)

    def test_bad_amounts_and_unconfirmed_rent_directions(self):
        bad_rows = [
            rent(expense="1,2,3"), rent(expense="1 23"), rent(expense=True),
            rent(expense=-10), rent(expense="=1+2"), rent(expense=None),
            rent(income=100), rent(income=10, expense=None), rent("сторно", expense=10),
        ]
        for row in bad_rows:
            with self.subTest(row=row), self.assertRaisesRegex(ValueError, "строка 2"):
                self.read_rows([row])

    def test_required_headers_and_empty_data(self):
        for header in ([*HEADERS, "ТС"], HEADERS[:-1]):
            with self.subTest(header=header), self.assertRaisesRegex(ValueError, "колонки"):
                self.read_rows([], header)
        with self.assertRaisesRegex(ValueError, "нет движений"):
            self.read_rows([])

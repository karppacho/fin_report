from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest import TestCase
from unittest.mock import call, patch

from openpyxl import Workbook

from cash_movements import CashSummary, PenaltyCancellation
from financial_report import META, ReportData, _read_balance
from report_amounts import (
    beta_qiwi_departments,
    calculate_report_amounts,
    prepare_reports,
)
from topups import TopupFees


def write_balance(path, columns, vehicles):
    workbook = Workbook()
    try:
        sheet = workbook.active
        sheet.append([*META, *(section for section, _ in columns), "Итого оплачено"])
        sheet.append([None] * len(META) + [heading or None for _, heading in columns])
        totals = [Decimal(0)] * (len(columns) + 1)
        rows = []
        for plate, division, values in vehicles:
            amounts = [Decimal(str(value)) for value in values]
            paid = sum(amount for (_, heading), amount in zip(columns, amounts, strict=True)
                       if heading.startswith("Оплата "))
            amounts.append(paid)
            totals = [total + amount for total, amount in zip(totals, amounts, strict=True)]
            rows.extend([[plate, None, None, None, division, driver, None, *amounts]
                         for driver in (None, "Водитель")])
        sheet.append([f"Итого количество ТС {len(vehicles)}", *([None] * (len(META) - 1)), *totals])
        for row in rows:
            sheet.append(row)
        workbook.save(path)
    finally:
        workbook.close()


class ReportAmountsTests(TestCase):
    first = date(2025, 2, 27)
    last = date(2025, 3, 5)

    def setUp(self):
        folder = TemporaryDirectory()
        self.addCleanup(folder.cleanup)
        self.paths = Path(folder.name)
        self.alpha = ReportData(self.paths / "alpha.xlsx", CashSummary(Decimal(-40), 0, Decimal(0), {}),
                                 TopupFees(Decimal(12), Decimal(5)), Decimal(44), Decimal(16))
        alpha_columns = [
            ("Аренда", "Начислено"), ("Аренда", "Оплата банк"), ("Выкуп", "Оплата банк"),
            ("Долг депозит", "Оплата банк"), ("Пени", "Оплата банк"),
            ("Прочее", "Оплата ОСАГО"), ("Прочее", "Оплата банк"),
            ("Баланс Element", "Начислено"), ("Баланс Element", "Оплата Компенсация"),
            ("Комиссия парка с выплат", ""), ("Комиссия парка по Яндекс", ""),
        ]
        write_balance(self.alpha.balances_path, alpha_columns, [
            ("ТС1", "Аренда 4", (100, 71, 8, 17, 40, 100, "2.40", 8, 11, 5, -42)),
            ("ТС1", "Выкуп", (200, 19, 89, 29, 30, 50, "3.40", 18, 13, 7, -75)),
            ("ТС9", "Другой офис", (0, 500, 700, 400, 300, 100, 200, 50, 71, 13, -20)),
        ])

    def calculate(self, **kwargs):
        return calculate_report_amounts(self.alpha, self.first, self.last, **kwargs)

    def assert_amounts(self, actual, expected):
        for column, value in expected.items():
            with self.subTest(column=column):
                self.assertEqual(actual.get(column), None if value is None else Decimal(str(value)))
                if value is not None:
                    self.assertIsInstance(actual[column], Decimal)

    def test_prepare_reports_reuses_each_verified_balance_for_its_own_detail_rows(self):
        beta = self.paths / "beta.xlsx"
        beta_cash = CashSummary(Decimal(0), 0, Decimal(0), {})
        gamma = ReportData(self.paths / "gamma.xlsx", CashSummary(Decimal(0), 0, Decimal(0), {}))
        columns = [("Аренда", "Начислено"), ("Долг депозит", "Оплата банк")]
        write_balance(beta, columns, [
            ("ТС1", "Аренда", (100, 19)),
            ("ТС2", "Выкуп 2", (0, 29)),
            ("ТС3", "Прокат", (0, 700)),
        ])
        write_balance(gamma.balances_path, columns, [
            ("ТС1", "Прокат", (200, 39)),
            ("ТС2", "Выкуп", (0, 49)),
            ("ТС3", "Выкуп 2", (0, 800)),
        ])
        kwargs = {"beta_balances_path": beta, "beta_cash": beta_cash, "gamma_data": gamma}
        with patch("report_amounts._read_balance", wraps=_read_balance) as read_balance:
            amounts, details = prepare_reports(self.alpha, self.first, self.last, **kwargs)
        self.assertEqual(read_balance.call_args_list, [
            call(self.alpha.balances_path), call(beta, beta_deposit=True), call(gamma.balances_path),
        ])
        self.assertEqual(list(details), ["Alpha", "Beta", "Gamma"])
        expected = (
            ("Alpha", self.alpha.cash, "Аренда 4", "Выкуп", "Другой офис"),
            ("Beta", beta_cash, "Аренда", "Выкуп 2", "Прокат"),
            ("Gamma", gamma.cash, "Прокат", "Выкуп", "Выкуп 2"),
        )
        for company, cash, rent, buyout, other in expected:
            with self.subTest(company=company):
                detail = details[company]
                self.assertIs(detail.cash, cash)
                self.assertIn(("Аренда", "Начислено"), detail.pairs)
                self.assertNotIn(detail.meta[4], detail.money)
                self.assertEqual([vehicle.total[detail.meta[4]] for vehicle in detail.vehicles], [rent, buyout, other])
                self.assertEqual(detail.rent, [detail.vehicles[0]])
                self.assertEqual(detail.buyout, [detail.vehicles[1]])
                self.assertEqual(detail.rent[0].drivers[0][detail.meta[5]], "Водитель")
                self.assertTrue({rent, buyout} <= detail.divisions)
                self.assertNotIn(other, detail.divisions)
        self.assert_amounts(amounts["alpha_total"], {"D": 46})
        self.assert_amounts(amounts["beta_total"], {"D": 48})
        self.assert_amounts(amounts["gamma_total"], {"D": 88})
        self.assertEqual(self.calculate(**kwargs), amounts)

    def test_prepare_reports_returns_only_requested_bases_and_preserves_partial_beta_import(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [("Долг депозит", "Оплата банк")], [("ТС1", "Выкуп 2", (61,))])

        _, alpha_only = prepare_reports(self.alpha, self.first, self.last)
        amounts, details = prepare_reports(self.alpha, self.first, self.last, beta_balances_path=beta)

        self.assertEqual(list(alpha_only), ["Alpha"])
        self.assertEqual(list(details), ["Alpha", "Beta"])
        self.assertIsNone(details["Beta"].cash)
        self.assertEqual(details["Beta"].rent, [])
        self.assertEqual(details["Beta"].buyout, details["Beta"].vehicles)
        self.assert_amounts(amounts["beta_total"], {"D": 61, "B": None, "I": None, "O": None})

    def test_prepare_reports_keeps_company_specific_penalty_issues(self):
        self.alpha.cash.penalty_cancellations = [PenaltyCancellation(2, "", "банк", Decimal(1))]
        gamma = ReportData(self.paths / "gamma.xlsx", CashSummary(Decimal(0), 0, Decimal(0), {}))
        write_balance(gamma.balances_path, [("Аренда", "Начислено")], [("ТС1", "Прокат", (15,))])

        amounts, _ = prepare_reports(self.alpha, self.first, self.last, gamma_data=gamma)

        self.assert_amounts(amounts["alpha_total"], {"I": None})
        self.assert_amounts(amounts["gamma_total"], {"I": None})
        self.assertIn("Не указано ТС", amounts["alpha_source_issues"]["I"])
        self.assertIn("отсутствуют колонки оплат", amounts["gamma_source_issues"]["I"])

    def test_alpha_uses_balance_compensation_and_places_payouts_only_in_total(self):
        self.alpha.cash.compensation = None
        self.alpha.cash.penalty_cancellations = [
            PenaltyCancellation(2, "ТС1", "банк", Decimal(8), "аренда 4"),
            PenaltyCancellation(3, "ТС1", "банк", Decimal(3), "выкуп"),
            PenaltyCancellation(4, "ТС9", "банк", Decimal(100), "другой офис"),
        ]
        result = self.calculate()
        self.assert_amounts(result["alpha_rent"], dict(B=71, C=8, D=17, I=32, J=2, N=-11, O=3, W=5))
        self.assert_amounts(result["alpha_buyout"], dict(B=19, C=89, D=29, I=27, J=3, N=-13, O=-5, W=7))
        self.assert_amounts(result["alpha_total"],
                            dict(B=90, C=97, D=46, I=59, J=6, N=-24, O=19, Q=44, R=-5, S=12, T=16, W=12))
        for row in ("alpha_rent", "alpha_buyout"):
            self.assert_amounts(result[row], dict(M=None, Q=None, R=None, S=None, T=None, U=None))
        self.assert_amounts(result["alpha_total"], dict(M=None, U=None))
        self.assertIn("Оплата Компенсация", result["alpha_compensation"]["source"])
        for row in ("beta_total", "beta_rent", "beta_buyout", "gamma_total"):
            self.assertEqual(result[row], {})
        self.assertEqual(result["alpha_deposit_balance"], {})

    def test_alpha_compensation_falls_back_to_cash_when_balance_channel_is_absent(self):
        write_balance(self.alpha.balances_path, [
            ("Аренда", "Начислено"), ("Аренда", "Оплата Компенсация"),
        ], [("ТС1", "Аренда 2", (0, 7)), ("ТС2", "Выкуп", (0, 3))])
        result = self.calculate()
        self.assert_amounts(result["alpha_total"], dict(N=-40))
        for row in ("alpha_rent", "alpha_buyout"):
            self.assert_amounts(result[row], dict(N=None))
        self.assertIn("Движение по кассе", result["alpha_compensation"]["source"])
        self.alpha.cash.compensation = None
        result = self.calculate()
        self.assert_amounts(result["alpha_total"], dict(N=None))
        self.assertIn("В кассе есть расход", result["alpha_compensation"]["missing"])

    def test_alpha_compensation_uses_zero_from_existing_balance_channel(self):
        write_balance(self.alpha.balances_path, [
            ("Аренда", "Начислено"), ("Баланс Element", "Оплата Компенсация"), ("Пени", "Оплата Компенсация"),
        ], [("ТС1", "Аренда 2", (0, 0, 7)), ("ТС2", "Выкуп", (0, 0, 3))])
        result = self.calculate()
        for row in ("alpha_rent", "alpha_buyout", "alpha_total"):
            self.assert_amounts(result[row], dict(N=0))

    def test_unallocated_penalty_stays_blank_in_both_groups(self):
        self.alpha.cash.penalty_cancellations = [PenaltyCancellation(2, "ТС1", "банк", Decimal(11))]
        result = self.calculate()
        self.assert_amounts(result["alpha_total"], dict(I=59))
        self.assert_amounts(result["alpha_rent"], dict(I=None))
        self.assert_amounts(result["alpha_buyout"], dict(I=None))

    def test_beta_uses_its_own_balance_for_each_article(self):
        beta = self.paths / "beta.xlsx"
        columns = [
            ("Аренда", "Начислено"), ("Аренда", "Оплата банк"), ("Выкуп", "Оплата банк"),
            ("Долг по депозиту", "Оплата банк"), ("Долг по повреждениям", "Оплата банк"),
            ("Накопление", "Оплата банк"), ("Пени", "Оплата банк"), ("Прочее", "Оплата банк"),
            ("Рассрочка долга", "Оплата банк"), ("Штрафы", "Оплата банк"),
            ("Баланс Element", "Начислено"), ("Баланс Element", "Оплата банк"),
            ("Комиссия парка с выплат", ""),
        ]
        write_balance(beta, columns, [
            ("ТС1", "Аренда", (95, 40, 3, 51, 24, 11, 7, 5, 19, 6, 8, 13, 2)),
            ("ТС2", "Выкуп 2", (90, 12, 49, 61, 8, 17, 3, 8, 16, 9, 17, 11, 5)),
        ])
        result = self.calculate(beta_balances_path=beta)
        self.assert_amounts(result["beta_total"], dict(B=52, C=52, D=112, E=32, F=28, G=None, H=None,
                                                     I=None, J=13, K=35, L=15, M=None, N=None, O=-1,
                                                     Q=None, R=None, S=None, T=None, U=None, W=7))
        self.assert_amounts(result["beta_rent"], dict(B=40, C=3, D=51, I=None, O=5))
        self.assert_amounts(result["beta_buyout"], dict(B=12, C=49, D=61, I=None, O=-6))
        self.assert_amounts(result["alpha_total"], dict(D=46, Q=44))

    def test_beta_legacy_deposit_only_balance_does_not_create_other_articles(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [("Долг депозит", "Оплата банк")], [("ТС1", "Выкуп 2", (61,))])
        result = self.calculate(beta_balances_path=beta)
        self.assert_amounts(result["beta_total"], dict(D=61, B=None, C=None, O=None, Q=None, W=None))

    def test_misc_payments_preserve_kopecks_in_beta_and_gamma(self):
        beta = self.paths / "beta.xlsx"
        gamma = self.paths / "gamma.xlsx"
        columns = [
            ("Аренда", "Начислено"), ("Долг депозит", "Оплата банк"),
            ("Прочее", "Оплата ОСАГО"), ("Прочее", "Оплата банк"),
        ]
        write_balance(beta, columns, [
            ("ТС1", "Аренда", (0, 1, 100, "5.45")),
            ("ТС2", "Выкуп", (0, 1, 200, "7.61")),
        ])
        write_balance(gamma, columns, [("ТС3", "Прокат", (0, 1, 300, "8.60"))])
        result = self.calculate(beta_balances_path=beta, gamma_data=ReportData(gamma, self.alpha.cash))

        self.assert_amounts(result["alpha_total"], dict(J=6))
        self.assert_amounts(result["beta_rent"], dict(J="5.45"))
        self.assert_amounts(result["beta_buyout"], dict(J="7.61"))
        self.assert_amounts(result["beta_total"], dict(J="13.06"))
        self.assert_amounts(result["gamma_total"], dict(J="8.60"))

    def test_beta_cash_applies_its_own_cancellations_and_compensation(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [
            ("Долг по депозиту", "Оплата банк"), ("Пени", "Оплата банк"),
        ], [
            ("ТС1", "Аренда", (51, 40)),
            ("ТС1", "Выкуп 2", (61, 30)),
            ("ТС9", "Другой офис", (100, 25)),
        ])
        cash = CashSummary(Decimal(-9), 0, Decimal(0), {})
        cash.penalty_cancellations = [
            PenaltyCancellation(2, "ТС1", "банк", Decimal(8), "аренда"),
            PenaltyCancellation(3, "ТС1", "банк", Decimal(3), "выкуп 2"),
            PenaltyCancellation(4, "ТС9", "банк", Decimal(10), "другой офис"),
        ]
        result = self.calculate(beta_balances_path=beta, beta_cash=cash)
        self.assert_amounts(result["beta_rent"], dict(I=32, N=None))
        self.assert_amounts(result["beta_buyout"], dict(I=27, N=None))
        self.assert_amounts(result["beta_total"], dict(I=59, N=-9))
        self.assert_amounts(result["alpha_total"], dict(I=70, N=-24))

        cash.penalty_cancellations = [PenaltyCancellation(2, "ТС1", "банк", Decimal(11))]
        result = self.calculate(beta_balances_path=beta, beta_cash=cash)
        self.assert_amounts(result["beta_rent"], dict(I=None))
        self.assert_amounts(result["beta_buyout"], dict(I=None))
        self.assert_amounts(result["beta_total"], dict(I=59, N=-9))
        self.assertNotIn("beta_source_issues", result)

        cash.penalty_cancellations = [PenaltyCancellation(2, "ТС1", "банк", Decimal(100))]
        cash.compensation = None
        result = self.calculate(beta_balances_path=beta, beta_cash=cash)
        self.assert_amounts(result["beta_total"], dict(I=None, N=None))
        self.assertIn("Сумма отмен превышает оплаты ТС", result["beta_source_issues"]["I"])
        self.assertIn("есть расход по группе «Компенсация»", result["beta_source_issues"]["N"])

    def test_beta_cash_does_not_make_penalties_available_without_payment_columns(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [("Долг депозит", "Оплата банк")], [("ТС1", "Выкуп 2", (61,))])
        cash = CashSummary(Decimal(0), 0, Decimal(0), {})
        result = self.calculate(beta_balances_path=beta, beta_cash=cash)
        self.assert_amounts(result["beta_total"], dict(I=None, N=0))
        self.assertEqual(result["beta_source_issues"]["I"],
                         "В разделе баланса «Пени» отсутствуют колонки оплат.")

    def test_beta_optional_payout_sources_can_apply_without_cash(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [("Долг по депозиту", "Оплата банк"), ("Пени", "Оплата банк")],
                      [("ТС1", "Выкуп 2", (61, 3))])
        result = self.calculate(
            beta_balances_path=beta,
            beta_topup_fees=TopupFees(Decimal(31), Decimal(19)),
            beta_driver_payout=Decimal(0),
            beta_insurance_payout=Decimal(16),
        )
        self.assert_amounts(result["beta_total"], dict(I=None, N=None, Q=0, R=-19, S=31, T=16))
        self.assert_amounts(result["beta_buyout"], dict(I=None, N=None, Q=None, R=None, S=None, T=None))

    def test_beta_checks_the_deposit_and_the_buyout_division(self):
        beta = self.paths / "beta.xlsx"
        write_balance(beta, [("Долг депозит", "Оплата банк")], [("ТС1", "Другой офис", (61,))])
        with self.assertRaisesRegex(ValueError, "Beta.*Выкуп"):
            self.calculate(beta_balances_path=beta)
        write_balance(beta, [("Аренда", "Начислено")], [("ТС1", "Выкуп", (61,))])
        with self.assertRaisesRegex(ValueError, "Beta.*депозит"):
            self.calculate(beta_balances_path=beta)

    def test_beta_qiwi_departments_use_only_relevant_divisions_present_in_balance(self):
        beta = self.paths / "beta.xlsx"
        columns = [("Долг депозит", "Оплата банк")]
        write_balance(beta, columns, [
            ("ТС1", "Аренда", (51,)),
            ("ТС2", "Выкуп 2", (61,)),
            ("ТС3", "Выкуп 2", (1,)),
            ("ТС4", "Другой офис", (100,)),
        ])
        self.assertEqual(beta_qiwi_departments(beta), ("Аренда", "Выкуп 2"))

        write_balance(beta, columns, [("ТС1", "Аренда", (51,))])
        with self.assertRaisesRegex(ValueError, "Beta.*Выкуп"):
            beta_qiwi_departments(beta)

    def test_deposit_balance_preserves_source_signs_and_stays_separate_from_payments(self):
        alpha_columns = [("Аренда", "Начислено"), ("Долг депозит", "Оплата банк"), ("Долг депозит", "Остаток")]
        columns = [(section.replace("Долг депозит", "Долг по депозиту"), heading)
                   for section, heading in alpha_columns]
        write_balance(self.alpha.balances_path, alpha_columns, [
            ("ТС1", "Аренда 4", (0, 3, -120)), ("ТС2", "Аренда 4", (0, 4, 20)),
            ("ТС3", "Выкуп", (0, 2, -30)), ("ТС4", "Другой офис", (0, 400, -1000)),
        ])
        beta = self.paths / "beta.xlsx"
        write_balance(beta, columns, [
            ("ТС1", "Аренда", (0, 6, 10)), ("ТС2", "Выкуп 2", (0, 7, -50)),
            ("ТС3", None, (0, 400, -1000)),
        ])
        gamma = ReportData(self.paths / "gamma.xlsx", self.alpha.cash)
        write_balance(gamma.balances_path, columns, [
            ("ТС1", "Аренда", (0, 8, 2)), ("ТС2", "Прокат", (0, 9, -10)),
            ("ТС3", "Выкуп", (0, 10, -70)),
        ])
        result = self.calculate(beta_balances_path=beta, gamma_data=gamma)
        self.assert_amounts(result["alpha_deposit_balance"], dict(rent=-100, buyout=-30, total=-130))
        self.assert_amounts(result["beta_deposit_balance"], dict(rent=10, buyout=-50, total=-40))
        self.assert_amounts(result["gamma_deposit_balance"], dict(rent=-8, buyout=-70, total=-78))
        for base, payments in (("alpha", 9), ("beta", 13), ("gamma", 27)):
            self.assert_amounts(result[f"{base}_total"], dict(D=payments))
            self.assertNotIn(f"{base}_deposit_ending", result)
        self.assertNotIn("alpha_deposit_debt", result)

    def test_alpha_buyout_deposit_sums_all_payment_channels_only_for_buyout_vehicles(self):
        columns = [
            ("Аренда", "Начислено"),
            ("Долг депозит", "Начислено"),
            ("Долг депозит", "Оплата баланс Element"),
            ("Долг депозит", "Оплата внутреннее"),
            ("Долг депозит", "Оплата мобильное приложение"),
            ("Долг депозит", "Оплата Н"),
            ("Долг депозит", "Оплата наличных аренда"),
            ("Долг депозит", "Оплата Яндекс"),
            ("Долг депозит", "Оплата новый канал"),
            ("Долг депозит", "Остаток"),
        ]
        write_balance(self.alpha.balances_path, columns, [
            ("ТС1", "Выкуп", (0, 900, 1, 2, 4, 8, 16, 32, -3, -300)),
            ("ТС2", "Выкуп 2", (0, 400, 0, 0, 0, 0, 0, 0, "0.75", -40)),
            ("ТС3", "Аренда 4", (0, 700, 500, 0, 0, 0, 0, 0, 0, 250)),
            ("ТС4", "Другой офис", (0, 800, 1000, 0, 0, 0, 0, 0, 0, -70)),
        ])
        result = self.calculate()
        self.assert_amounts(result["alpha_buyout"], {"D": "60.75"})
        self.assert_amounts(result["alpha_rent"], {"D": 500})
        self.assert_amounts(result["alpha_deposit_balance"], {"buyout": -340})

    def test_gamma_real_headings_and_its_own_source_values(self):
        columns = [
            ("Аренда", "Начислено"), ("Аренда", "Оплата банк"), ("Выкуп", "Оплата банк"),
            ("Долг по депозиту", "Оплата банк"), ("Долг по повреждениям", "Оплата банк"),
            ("Долг по штрафам", "Оплата банк"), ("Пени", "Оплата банк"), ("Комиссия парка с выплат", ""),
        ]
        gamma = ReportData(self.paths / "gamma.xlsx", CashSummary(Decimal(-60), 0, Decimal(0), {}),
                            TopupFees(Decimal(31), Decimal(19)), Decimal(29))
        gamma.cash.penalty_cancellations = [PenaltyCancellation(2, "ТС2", "банк", Decimal(3))]
        write_balance(gamma.balances_path, columns, [
            ("ТС1", "Аренда", (15, 5, 19, 2, 3, 4, 6, 50)),
            ("ТС2", "Прокат", (5, 12, 11, 7, 8, 9, 10, 250)),
            ("ТС3", "Выкуп", (9, 15, 20, 12, 13, 14, 16, 35)),
            ("ТС4", "Аренда 4", (9, 19, 20, 0, 90, 30, 7, 100)),
        ])
        result = self.calculate(gamma_data=gamma)
        self.assert_amounts(result["gamma_total"], dict(B=32, C=50, D=21, E=24, I=29, L=27, N=-60,
                                                         Q=29, R=-19, S=31, T=None, W=335))
        self.assert_amounts(result["alpha_total"], dict(D=46, Q=44))

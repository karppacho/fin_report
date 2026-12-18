import unittest
from contextlib import nullcontext
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, patch

from openpyxl import Workbook

import one_c_exports
import qiwi_export
from open_1c import collect_period, generate_period
from payout_sources import QIWI_DEPARTMENTS
from test_gamma_report import write_report_sources


FIRST, LAST = date(2026, 11, 1), date(2026, 11, 30)
RENT = ("Аренда 1", "Аренда 2", "Аренда 3", "Аренда 4")
BUYOUT = ("Выкуп", "Выкуп 2")


def write_qiwi(path, departments, amount, *, period="01.11.2026 — 30.11.2026"):
    workbook = Workbook()
    sheet = workbook.active
    if period is not None:
        sheet.append(["Параметры:", "Период: " + period])
    sheet.append(["Отбор:", 'Подразделение В списке "' + "; ".join(departments) + '"'])
    sheet.append(["Электронный кошелек", "К выплате", "Комиссия"])
    sheet.append(["Итого", amount, 7])
    workbook.save(path)
    workbook.close()


class AlphaQiwiSplitTests(unittest.TestCase):
    def setUp(self):
        self.folder = Path(self.enterContext(TemporaryDirectory()))

    def test_only_exact_groups_with_equal_total_are_published(self):
        write_report_sources(self.folder, FIRST, LAST)
        total, rent, buyout = (self.folder / name for name in ("qiwi.xlsx", "rent.xlsx", "buyout.xlsx"))
        write_qiwi(total, QIWI_DEPARTMENTS, "100,25")
        write_qiwi(rent, RENT, "100,25")
        write_qiwi(buyout, BUYOUT, 0)

        def amounts(*, has_buyout=True):
            def save(draft, _first, _last, _company, _amounts, _detail):
                draft.write_bytes(b"fixture")

            with patch("company_report.write_company_report", side_effect=save) as writer:
                generate_period(self.folder / "cash.xlsx", self.folder / "balances.xlsx", FIRST, LAST,
                                self.folder / "report", qiwi_path=total, qiwi_rent_path=rent,
                                qiwi_buyout_path=buyout if has_buyout else None)
            return writer.call_args.args[4]

        result = amounts()
        self.assertEqual(result["alpha_total"]["Q"], Decimal("100.25"))
        self.assertEqual(result["alpha_rent"]["Q"], Decimal("100.25"))
        self.assertEqual(result["alpha_buyout"]["Q"], Decimal(0))
        self.assertNotIn("alpha_qiwi_split_issue", result)

        for caption, departments, amount, period, has_buyout in (
            ("mismatch", BUYOUT, 1, "01.11.2026 — 30.11.2026", True),
            ("wrong scope", QIWI_DEPARTMENTS, 0, "01.11.2026 — 30.11.2026", True),
            ("wrong period", BUYOUT, 0, "02.11.2026 — 30.11.2026", True),
            ("missing period", BUYOUT, 0, None, True),
            ("missing file", BUYOUT, 0, "01.11.2026 — 30.11.2026", False),
        ):
            with self.subTest(caption=caption):
                write_qiwi(buyout, departments, amount, period=period)
                result = amounts(has_buyout=has_buyout)
                self.assertEqual(result["alpha_total"]["Q"], Decimal("100.25"))
                self.assertIsNone(result["alpha_rent"].get("Q"))
                self.assertIsNone(result["alpha_buyout"].get("Q"))
                self.assertTrue(result["alpha_qiwi_split_issue"]["reason"])

    def test_collection_preserves_full_qiwi_and_drops_stale_pair_on_group_failure(self):
        (self.folder / "export-alpha-qiwi-split").touch()
        order = []

        def fake_export(_page, _frame, directory, _first, _last, *, stage, departments):
            order.append(departments)
            if departments == BUYOUT and fail_buyout:
                raise one_c_exports.ExportError("test failure")
            (directory / "qiwi.xlsx").touch()

        def fake_topups(_page, _frame, directory, *_):
            (directory / "topups.xlsx").touch()

        def fake_receipts(_page, _frame, directory, *_, **_options):
            (directory / "receipts.xlsx").touch()

        with patch.object(one_c_exports, "_workspace"), patch.object(one_c_exports, "_cash"), \
                patch.object(one_c_exports, "_balance"), patch.object(one_c_exports, "_topups", side_effect=fake_topups), \
                patch.object(qiwi_export, "export_qiwi", side_effect=fake_export), \
                patch("receipts_export.export_receipts", side_effect=fake_receipts), \
                patch.object(one_c_exports, "_field", return_value=Mock(count=Mock(return_value=0))), \
                patch.object(one_c_exports, "_restore_alpha_qiwi_filter",
                             side_effect=one_c_exports.ExportError("test restore failure")):
            for fail_buyout in (False, True):
                with self.subTest(fail_buyout=fail_buyout):
                    order.clear()
                    one_c_exports.export_period(None, FIRST, LAST, self.folder)
                    self.assertEqual(order, [QIWI_DEPARTMENTS, RENT, BUYOUT])
                    self.assertTrue((self.folder / "qiwi.xlsx").is_file())
                    self.assertEqual((self.folder / "alpha-qiwi-split").is_dir(), not fail_buyout)

    def test_modal_recovery_only_uses_a_unique_cancel_in_current_report(self):
        frame = Mock()
        save_dialog = Mock(count=Mock(return_value=1))
        cancel = Mock(count=Mock(return_value=1))
        cancel.or_.return_value = cancel
        confirm = Mock(count=Mock(return_value=1))
        with patch.object(one_c_exports, "_title", return_value=Mock(count=Mock(return_value=1))) as title, \
                patch.object(one_c_exports, "_field", return_value=save_dialog), \
                patch.object(one_c_exports, "_form", side_effect=["form98", "form7"]) as form, \
                patch.object(one_c_exports, "_id", side_effect=[cancel, confirm]) as find_id, \
                patch.object(qiwi_export, "_quick_settings"), patch.object(qiwi_export, "_filters") as filters:
            one_c_exports._restore_alpha_qiwi_filter(frame, QIWI_DEPARTMENTS, cancel_new_dialog=True)
            self.assertEqual([call.args[-1] for call in find_id.call_args_list], ["form98_Cancel", "form98_OK"])
            cancel.click.assert_called_once_with(timeout=1000)
            self.assertEqual([call.kwargs["change"] for call in filters.call_args_list], [True, False])

            find_id.reset_mock()
            form.reset_mock()
            title.return_value.count.return_value = 0
            one_c_exports._restore_alpha_qiwi_filter(frame, QIWI_DEPARTMENTS, cancel_new_dialog=True)
            find_id.assert_not_called()
            form.assert_not_called()

    def test_collected_pair_can_omit_printed_period_but_cannot_contradict_it(self):
        downloads = self.folder / "job"
        downloads.mkdir()
        write_report_sources(downloads, FIRST, LAST)

        def fake_export(first, last, folder, _progress, *, companies):
            self.assertIn("Alpha", companies)
            self.assertEqual((first, last, folder), (FIRST, LAST, downloads))
            self.assertTrue((folder / "export-alpha-qiwi-split").is_file())
            write_qiwi(folder / "qiwi.xlsx", QIWI_DEPARTMENTS, "100,25", period=None)
            for group, departments, amount, period in (
                ("rent", RENT, 100, None),
                ("buyout", BUYOUT, "0,25", printed_buyout_period),
            ):
                group_path = folder / "alpha-qiwi-split" / group
                group_path.mkdir(parents=True, exist_ok=True)
                write_qiwi(group_path / "qiwi.xlsx", departments, amount, period=period)

        def save(draft, _first, _last, _company, _amounts, _detail):
            draft.write_bytes(b"fixture")

        with patch("open_1c.single_browser_run", side_effect=nullcontext), \
                patch("open_1c.staged_downloads", side_effect=lambda: nullcontext(downloads)), \
                patch("open_1c.export_in_background", side_effect=fake_export), \
                patch("company_report.write_company_report", side_effect=save) as writer:
            for printed_buyout_period in (None, "02.11.2026 — 30.11.2026"):
                with self.subTest(printed_buyout_period=printed_buyout_period):
                    writer.reset_mock()
                    collect_period(FIRST, LAST, self.folder / "report")
                    result, = (call.args[4] for call in writer.call_args_list if call.args[3] == "Alpha")
                    self.assertEqual(result["alpha_total"]["Q"], Decimal("100.25"))
                    if printed_buyout_period is None:
                        self.assertEqual(result["alpha_rent"]["Q"], Decimal(100))
                        self.assertEqual(result["alpha_buyout"]["Q"], Decimal("0.25"))
                    else:
                        self.assertIsNone(result["alpha_rent"].get("Q"))
                        self.assertIsNone(result["alpha_buyout"].get("Q"))
                        self.assertIn("период", result["alpha_qiwi_split_issue"]["reason"])


if __name__ == "__main__":
    unittest.main()

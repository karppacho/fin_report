import json
import unittest
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook, load_workbook

from open_1c import collected_beta_sources, generate_period
from test_gamma_report import write_report_sources


class SourceOnlyGenerationTests(unittest.TestCase):
    def test_adjacent_manual_books_or_old_settings_never_supply_figures(self):
        source = Path(self.enterContext(TemporaryDirectory()))
        first, last = date(2026, 11, 1), date(2026, 11, 30)
        write_report_sources(source, first, last)
        report_directory = source / "reports"

        def generate_values():
            directory = generate_period(source / "cash.xlsx", source / "balances.xlsx", first, last, report_directory,
                                        beta_balances_path=source / "beta-balances.xlsx", gamma_dir=source / "gamma")
            values = {}
            for path in sorted(directory.glob("*.xlsx")):
                book = load_workbook(path, read_only=True, data_only=True)
                try:
                    self.assertEqual(book.active.title, "Отчет")
                    values[path.name] = {sheet.title: list(sheet.values) for sheet in book}
                finally:
                    book.close()
            self.assertEqual(len(values), 3)
            return values

        baseline = generate_values()
        decoy = Workbook()
        decoy.active.title = "Отчет"
        decoy.active["I2"] = 987654321
        decoy.save(report_directory / "Ручной отчет Beta.xlsx")
        decoy.close()
        config = report_directory / "Ручные отчёты.json"
        config.write_text(json.dumps({"2026-11": {"beta": "Ручной отчет Beta.xlsx"}}), encoding="utf-8")
        self.assertEqual(generate_values(), baseline)
        config.write_text("invalid json", encoding="utf-8")
        self.assertEqual(generate_values(), baseline)
        for workbook in baseline.values():
            for rows in workbook.values():
                self.assertTrue(all(987654321 not in row for row in rows))

    def test_automatic_collection_checks_all_three_additional_beta_source_outcomes(self):
        folder = Path(self.enterContext(TemporaryDirectory()))
        info = {k: {"status": "unverified", "reason": "Недоступно в тестовой базе"} for k in ("topups", "qiwi", "receipts")}
        manifest = folder / "beta-source-status.json"
        info["receipts"] = {"status": "ready"}
        manifest.write_text(json.dumps(info), encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "receipts"):
            collected_beta_sources(folder)
        (folder / "beta-receipts.xlsx").touch()
        result = collected_beta_sources(folder)
        self.assertEqual(result["beta_receipts_path"], folder / "beta-receipts.xlsx")
        self.assertEqual(set(result["beta_source_issues"]), {"Q", "R", "S"})

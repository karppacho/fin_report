import os
import unittest
from datetime import date
from functools import partial
from itertools import combinations
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from unittest.mock import patch
from uuid import uuid4

from openpyxl import load_workbook
from test_gamma_report import write_report_sources

from open_1c import collect_period

COMPANIES = ("Alpha", "Beta", "Gamma")
FIRST, LAST = date(2025, 12, 31), date(2026, 1, 1)
COMMON_SOURCES = ("cash.xlsx", "balances.xlsx", "topups.xlsx", "qiwi.xlsx", "receipts.xlsx")
SOURCES_BY_COMPANY = {
    "Alpha": COMMON_SOURCES,
    "Beta": ("beta-cash.xlsx", "beta-balances.xlsx", "beta-source-status.json"),
    "Gamma": tuple(f"gamma/{name}" for name in COMMON_SOURCES),
}
FLAGS_BY_COMPANY = {
    "Alpha": ("export-alpha-qiwi-split",),
    "Beta": ("export-beta-cash", "export-beta-extras"),
    "Gamma": (),
}


@unittest.skipUnless(os.name == "nt", "Automatic collection is only available on Windows.")
class CompanySelectionTests(unittest.TestCase):
    def setUp(self):
        root = Path(self.enterContext(TemporaryDirectory()))
        self.local_app_data = root / "local-app-data"
        self.output = root / "reports"
        self.sources = root / "sources"
        self.sources.mkdir()
        write_report_sources(self.sources, FIRST, LAST)
        self.enterContext(patch.dict(os.environ, {"LOCALAPPDATA": str(self.local_app_data)}))
        self.enterContext(patch("open_1c.RUN_MUTEX", rf"Local\fin_report.selection-test.{uuid4().hex}"))

    def stage_sources(self, first, last, staging, progress=None, *, companies, missing=None):
        self.assertEqual((first, last), (FIRST, LAST))
        for company, flags in FLAGS_BY_COMPANY.items():
            for flag in flags:
                self.assertEqual((staging / flag).is_file(), company in companies, flag)
        for company in companies:
            for name in SOURCES_BY_COMPANY[company]:
                if name == missing:
                    continue
                target = staging / name
                target.parent.mkdir(parents=True, exist_ok=True)
                copyfile(self.sources / name, target)

    def read_reports(self, directory, companies):
        names = {f"Финансовый отчёт по ТС {company} 31.12.2025 — 01.01.2026.xlsx" for company in companies}
        files = {path.name: path for path in directory.iterdir()}
        self.assertEqual(files.keys(), names)
        reports = {}
        for name, path in files.items():
            book = load_workbook(path)
            try:
                self.assertEqual(book.active.title, "Отчет")
                self.assertEqual(len(book.worksheets), 4)
                reports[name] = {
                    sheet.title: tuple(
                        tuple((cell.value, cell.comment.text if cell.comment else None) for cell in row)
                        for row in sheet.iter_rows()
                    ) for sheet in book
                }
            finally:
                book.close()
        return reports

    def test_all_seven_selections_use_only_their_own_sources_and_match_the_full_set(self):
        with patch("open_1c.export_in_background", side_effect=self.stage_sources) as export:
            full_directory = collect_period(FIRST, LAST, self.output)
            self.assertEqual(export.call_args.kwargs["companies"], COMPANIES)
            full = self.read_reports(full_directory, COMPANIES)
            for count in range(1, len(COMPANIES) + 1):
                for companies in combinations(COMPANIES, count):
                    with self.subTest(companies=companies):
                        directory = collect_period(FIRST, LAST, self.output, companies=companies)
                        self.assertEqual(export.call_args.kwargs["companies"], companies)
                        selected = self.read_reports(directory, companies)
                        self.assertEqual(selected, {name: full[name] for name in selected})
            self.assertEqual(export.call_count, 8)

    def test_empty_duplicate_and_unknown_selections_fail_before_export(self):
        with patch("open_1c.export_in_background") as export:
            for companies in ((), ("Beta", "Beta"), ("Beta", "Unknown")):
                with self.subTest(companies=companies), self.assertRaises(ValueError):
                    collect_period(FIRST, LAST, self.output, companies=companies)
            export.assert_not_called()
        self.assertFalse(self.local_app_data.exists())
        self.assertFalse(self.output.exists())

    def test_missing_required_source_does_not_publish_any_selected_company(self):
        for company, missing, other in (
            ("Alpha", "balances.xlsx", "Beta"),
            ("Beta", "beta-cash.xlsx", "Gamma"),
            ("Gamma", "gamma/qiwi.xlsx", "Alpha"),
        ):
            with self.subTest(company=company, missing=missing):
                export_sources = partial(self.stage_sources, missing=missing)
                with patch("open_1c.export_in_background", side_effect=export_sources) as export:
                    with self.assertRaises(ValueError):
                        collect_period(FIRST, LAST, self.output, companies=(company, other))
                    export.assert_called_once()
                self.assertFalse(list(self.output.glob("*")))

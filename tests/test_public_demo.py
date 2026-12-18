import json
import re
import subprocess
import sys
import unittest
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from openpyxl import load_workbook

from demo import generate_demo, write_preview
from one_c_config import read_settings


class PublicDemoTests(unittest.TestCase):
    def setUp(self):
        self.root = Path(self.enterContext(TemporaryDirectory()))

    def test_site_contains_only_the_rendered_preview_and_its_linked_workbook(self):
        source = Path(__file__).resolve().parents[1]
        subprocess.run([sys.executable, source / "demo.py", "--site", "site"], cwd=self.root, check=True)
        site = self.root / "site"
        self.assertEqual({path.name for path in site.iterdir()}, {"index.html", "demo.xlsx"})
        page = (site / "index.html").read_text("utf-8")
        self.assertNotIn("{{", page)
        self.assertIn('href="demo.xlsx" download', page)
        self.assertIn("Content-Security-Policy", page)
        book = load_workbook(site / "demo.xlsx", read_only=True)
        try:
            self.assertEqual(book.active["J8"].value, "Расхождение")
        finally:
            book.close()

    def test_published_workbook_contains_only_generated_demo_content(self):
        sample = Path(__file__).resolve().parents[1] / "docs" / "demo.xlsx"
        with ZipFile(sample) as published, ZipFile(generate_demo(self.root)) as generated:
            self.assertEqual(published.namelist(), generated.namelist())
            for name in published.namelist():
                actual, expected = published.read(name), generated.read(name)
                if name == "docProps/core.xml":
                    timestamp = rb"\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z"
                    actual, expected = (re.sub(timestamp, b"", data) for data in (actual, expected))
                if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                    # Переносы в заголовках листов записываются как CRLF на Windows и LF на Linux.
                    actual, expected = (data.replace(b"\r\n", b"\n") for data in (actual, expected))
                # Не выводить содержимое чужой книги в журнал CI при несовпадении.
                self.assertTrue(actual == expected, f"Демо-книга отличается от сгенерированной в {name}")

    def test_synthetic_workbook_reproduces_the_documented_difference_offline(self):
        with patch("open_1c.sync_playwright", side_effect=AssertionError("Browser started")):
            path = generate_demo(self.root)
        book = load_workbook(path)
        try:
            self.assertEqual(len(book.sheetnames), 4)
            sheet = book.active
            self.assertEqual(sheet.title, "Отчет")
            self.assertEqual([sheet[cell].value for cell in ("B2", "C2", "M2", "U2")], [129500, 55000, None, None])
            self.assertEqual([sheet[cell].value for cell in ("Q2", "R2", "S2", "T2")], [42000, -600, 900, 7500])
            self.assertEqual([sheet[f"I{i}"].value for i in range(7, 10)], [0, 500, 0])
            self.assertEqual(sheet["J8"].value, "Расхождение")
            self.assertFalse(book._external_links)
        finally:
            book.close()
        preview = write_preview(path).read_text("utf-8")
        self.assertIn('"payments": 196750', preview)
        self.assertIn('"payouts": 49800', preview)
        self.assertNotIn("{{", preview)

    def test_local_aliases_are_optional(self):
        config = self.root / "one_c_local.json"
        self.assertEqual(read_settings(config), read_settings(None))
        config.write_text(json.dumps({"bases": {"Alpha": "db_01"}, "rent": ["A", "B", "C", "D"]}), "utf-8")
        bases, rent, buyout = read_settings(config)
        self.assertEqual(bases, {"Alpha": "db_01", "Beta": "Beta", "Gamma": "Gamma"})
        self.assertEqual(rent, ("A", "B", "C", "D"))
        self.assertEqual(buyout, ("Выкуп", "Выкуп 2"))

    def test_local_configuration_rejects_urls_duplicate_publications_and_ambiguous_units(self):
        config = self.root / "one_c_local.json"
        for data in ({"bases": {"Alpha": "https://example.invalid"}}, {"bases": {"Alpha": "beta"}},
                     {"bases": {"Alpha": "../db"}}, {"password": "synthetic"}, {"buyout": ["A", "a"]},
                     {"rent": ["A", "B", "C", "Выкуп"]}, {"buyout": ["Аренда", "Общий"]}):
            with self.subTest(data=data), self.assertRaises(ValueError):
                config.write_text(json.dumps(data), "utf-8")
                read_settings(config)

# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl==3.1.5", "playwright==1.65.2"]
# ///
"""Сформировать отчёт из пяти вымышленных выгрузок без открытия браузера."""

import argparse
import json
import os
from datetime import date
from pathlib import Path
from shutil import copyfile
from tempfile import TemporaryDirectory
from urllib.parse import quote

from openpyxl import Workbook, load_workbook


FIRST, LAST = date(2026, 11, 1), date(2026, 11, 30)


def save_table(path, rows):
    book = Workbook()
    try:
        for row in rows:
            book.active.append(row)
        book.save(path)
    finally:
        book.close()


def write_balance(path):
    from financial_report import META

    sections = ["Аренда", None, "Выкуп", "Долг депозит", "Долг повреждения", "Накопление",
                "ОСАГО", "ОСГОП", "Пени", "Прочее", "Рассрочка долга", "Штрафы", "Баланс Element", None]
    headers = ["Начислено", *(["Оплата банк"] * 11), "Начислено", "Оплата банк"]
    vehicles = [
        ("ТС 01", "Аренда 1", [48000, 48000, 0, 3000, 0, 500, 0, 0, 150, 0, 0, 0, 200, 300]),
        ("ТС 02", "Аренда 2", [42500, 42500, 0, 2000, 0, 0, 900, 0, 0, 150, 0, 500, 100, 100]),
        ("ТС 03", "Аренда 3", [39000, 39000, 0, 0, 0, 800, 0, 0, 0, 0, 0, 0, 200, 250]),
        ("ТС 04", "Выкуп", [0, 0, 55000, 5000, 300, 0, 0, 0, 0, 0, 0, 0, 100, 100]),
    ]
    rows = []
    for number, (vehicle, unit, amounts) in enumerate(vehicles, 1):
        paid = sum(amount for heading, amount in zip(headers, amounts, strict=True) if heading.startswith("Оплата"))
        for driver in (None, f"Водитель {number}"):
            rows.append([vehicle, None, None, None, unit, driver, None, *amounts, paid])
    totals = [sum(column) for column in zip(*(row[len(META):] for row in rows[::2]), strict=True)]
    save_table(path, [
        [*META, *sections, "Итого оплачено"],
        [None] * len(META) + headers + [None],
        [f"Итого количество ТС {len(vehicles)}", *([None] * (len(META) - 1)), *totals],
        *rows,
    ])


def generate_demo(output: Path) -> Path:
    from open_1c import generate_period

    with TemporaryDirectory() as folder:
        sources = Path(folder)
        write_balance(sources / "balances.xlsx")
        cash = [["ТС", "Раздел баланса", "Описание", "Группа", "Приход", "Расход", "Дата операции"]]
        # У второго автомобиля разница 500 ₽. Две другие строки должны сойтись.
        for vehicle, charge, refund in [("ТС 01", 50000, 2000), ("ТС 02", 45000, 3000), ("ТС 03", 40000, 1000)]:
            cash.append([vehicle, "Аренда", "Начисление", "Аренда автомобиля", None, charge, FIRST])
            cash.append([vehicle, "Аренда", "Сторно", "Аренда автомобиля", refund, None, LAST])
        cash.append(["ТС 04", "Прочее", None, "Компенсация", 1200, None, LAST])
        save_table(sources / "cash.xlsx", cash)
        save_table(sources / "topups.xlsx", [
            ["Электронный кошелек", "Внесено", "Поступило на баланс", "Комиссия", None, None],
            [None, None, None, "Общая", "Парка", "Платежной системы"],
            ["Демо", 60000, 58500, 1500, 900, 600],
            ["Итого", 60000, 58500, 1500, 900, 600],
        ])
        save_table(sources / "qiwi.xlsx", [
            ["Параметры:", "Период: 01.11.2026 — 30.11.2026"],
            ["Отбор:", 'Подразделение В списке "Аренда 1; Аренда 2; Аренда 3; Аренда 4; Выкуп; Выкуп 2"'],
            ["Номер QIWI", "Списано с баланса", "К выплате", "Комиссия"],
            ["Итого", -43000, 42000, 1000],
        ])
        save_table(sources / "receipts.xlsx", [
            ["Приходный кассовый ордер"],
            ["Дата", "Номер", "Сумма", "Описание"],
            [LAST, "001", 7500, "Страховая выплата по ДТП. ТС 04"],
        ])
        directory = generate_period(
            sources / "cash.xlsx", sources / "balances.xlsx", FIRST, LAST, output,
            topups_path=sources / "topups.xlsx", qiwi_path=sources / "qiwi.xlsx",
            receipts_path=sources / "receipts.xlsx",
        )
        report, = directory.glob("*.xlsx")
        return report


def write_preview(path: Path) -> Path:
    """Показать сверку и два итога из созданной демо-книги без сервера."""
    book = load_workbook(path, read_only=True)
    try:
        rows = list(book.active.values)
        data = {
            "payments": sum(value for value in rows[1][1:15] if value is not None),
            "payouts": sum(rows[1][16:20]),
            "vehicles": [[row[0], *row[4:10]] for row in rows[6:9]],
        }
    finally:
        book.close()
    template = Path(__file__).with_name("demo.html").read_text("utf-8")
    preview = path.with_name("index.html")
    payload = json.dumps(data, ensure_ascii=False).replace("<", r"\u003c")
    preview.write_text(template.replace("{{DATA}}", payload).replace("{{BOOK}}", quote(path.name)), "utf-8")
    return preview


def build_site(site: Path) -> Path:
    """Собрать только свежую демо-книгу и её предпросмотр для GitHub Pages."""
    with TemporaryDirectory() as folder:
        report = generate_demo(Path(folder))
        site.mkdir(parents=True, exist_ok=True)
        book = copyfile(report, site / "demo.xlsx")
        # Имя в ссылке определяется по пути скопированной книги.
        return write_preview(book)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--site", type=Path, metavar="DIR", help="папка для index.html и demo.xlsx")
    args = parser.parse_args()
    os.environ["FIN_REPORT_DEMO"] = "1"
    if args.site is not None:
        print(build_site(args.site))
    else:
        report = generate_demo(Path("demo-output"))
        print(report)
        print(write_preview(report))

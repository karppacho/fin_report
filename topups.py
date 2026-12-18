"""Комиссии из итоговой строки штатного отчёта 1С по пополнениям."""

import re
from dataclasses import dataclass
from datetime import date, datetime
from decimal import Decimal
from itertools import zip_longest
from pathlib import Path

from openpyxl import load_workbook

from cash_movements import validate_period


@dataclass(frozen=True)
class TopupFees:
    park: Decimal
    payment_system: Decimal


def _label(value):
    return " ".join(value.casefold().replace("ё", "е").split()) if isinstance(value, str) else ""


def _amount(value, heading):
    if isinstance(value, str) and re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:[.,]\d+)?", value.strip()):
        value = "".join(value.split()).replace(",", ".")
    elif type(value) not in (int, float, Decimal):
        raise ValueError(f"Отчёт по пополнениям: в строке «Итого» отсутствует числовая комиссия «{heading}».")
    result = Decimal(str(value))
    if not result.is_finite():
        raise ValueError(f"Отчёт по пополнениям: неверная комиссия «{heading}» в строке «Итого».")
    return result


def _check_period(row, first, last):
    dates = []
    for value in row:
        if isinstance(value, date):
            dates.append(value.date() if isinstance(value, datetime) else value)
        elif isinstance(value, str):
            for text in re.findall(r"\b(?:\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})\b", value):
                dates.append(datetime.strptime(text, "%d.%m.%Y").date() if "." in text else date.fromisoformat(text))
    if dates == [first, last] or first == last and dates == [first]:
        return
    raise ValueError("Период в отчёте по пополнениям не совпадает с выбранным или не распознан.")


def _fee_columns(groups, headings):
    labels = {_label(value) for row in (groups, headings) for value in row}
    if "поступило на баланс" not in labels or not labels.intersection({"внесено", "электронный кошелек"}):
        raise ValueError("Не распознана таблица пополнений. Нужны колонки «Поступило на баланс» "
                         "и «Внесено» или «Электронный кошелек».")
    columns = {}
    group = ""
    for index, (parent, child) in enumerate(zip_longest(groups, headings)):
        group = _label(parent) or group
        heading = _label(child)
        if group == "комиссия" and heading in ("парка", "платежной системы"):
            if heading in columns:
                raise ValueError(f"Отчёт по пополнениям: неоднозначная колонка комиссии «{heading}».")
            columns[heading] = index
    if len(columns) != 2:
        raise ValueError("Отчёт по пополнениям: нужны обе колонки «Парка» и «Платежной системы» раздела «Комиссия».")
    return columns


def read_topup_fees(path: Path, first: date, last: date) -> TopupFees:
    validate_period(first, last)
    with Path(path).open("rb") as source:
        book = load_workbook(source, read_only=True, data_only=False)
        try:
            if len(book.worksheets) != 1:
                raise ValueError("Отчёт по пополнениям: ожидается одна таблица с комиссиями.")
            sheet = book.worksheets[0]
            sheet.reset_dimensions()
            rows = iter(sheet.values)
            columns = None
            fees = None
            for row in rows:
                labels = [_label(value) for value in row]
                if any(re.match(r"^период(?:\s|:|$)", label) for label in labels):
                    _check_period(row, first, last)
                if "комиссия" in labels:
                    if columns is not None or labels.count("комиссия") != 1:
                        raise ValueError("Отчёт по пополнениям: неоднозначная таблица комиссий.")
                    columns = _fee_columns(row, next(rows, ()))
                elif columns is not None and _label(next((v for v in row if v is not None), None)) == "итого":
                    if fees is not None:
                        raise ValueError("Отчёт по пополнениям: найдено несколько строк «Итого».")
                    park, system = columns["парка"], columns["платежной системы"]
                    fees = TopupFees(_amount(row[park] if park < len(row) else None, "Парка"),
                                     _amount(row[system] if system < len(row) else None, "Платежной системы"))
            if columns is None or fees is None:
                raise ValueError("Отчёт по пополнениям: таблица комиссий или строка «Итого» не найдена.")
            return fees
        finally:
            book.close()

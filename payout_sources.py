"""Чтение итоговой выплаты QIWI и страховых выплат из журнала ПКО."""

import re
from contextlib import contextmanager
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook

from cash_movements import validate_period
from one_c_config import BUYOUT_UNITS, RENT_UNITS


QIWI_RENT_DEPARTMENTS = RENT_UNITS
QIWI_BUYOUT_DEPARTMENTS = BUYOUT_UNITS
QIWI_DEPARTMENTS = RENT_UNITS + BUYOUT_UNITS
GAMMA_QIWI_DEPARTMENTS = ("Аренда", "Прокат", "Выкуп")
QIWI_PAYOUT_COLUMN = "К выплате"


def _label(value):
    return " ".join(value.casefold().replace("ё", "е").split()) if isinstance(value, str) else ""


def _money(value, field):
    if isinstance(value, str) and re.fullmatch(r"[+-]?(?:\d+|\d{1,3}(?:[ \u00a0\u202f]\d{3})+)(?:[,.]\d+)?", value.strip()):
        value = "".join(value.split()).replace(",", ".")
    elif type(value) not in (int, float, Decimal):
        raise ValueError(f"В поле «{field}» ожидается сумма.")
    result = Decimal(str(value))
    if not result.is_finite():
        raise ValueError(f"Некорректная сумма в поле «{field}».")
    return result


def _day(value):
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, str):
        for fmt in ("%d.%m.%Y", "%d.%m.%Y %H:%M:%S", "%Y-%m-%d", "%Y-%m-%d %H:%M:%S"):
            try:
                return datetime.strptime(value.strip(), fmt).date()
            except ValueError:
                continue
    raise ValueError("Не распознана дата в выгрузке.")


def _check_printed_period(row, first, last):
    if not any(re.match(r"^период(?:\s|:|$)", _label(value)) for value in row):
        return False
    dates = []
    for value in row:
        if isinstance(value, date):
            dates.append(_day(value))
        elif isinstance(value, str):
            dates.extend(_day(text) for text in re.findall(r"\b(?:\d{2}\.\d{2}\.\d{4}|\d{4}-\d{2}-\d{2})\b", value))
    if dates != [first, last] and not (first == last and dates == [first]):
        raise ValueError("Указанный в выгрузке период не совпадает с выбранным.")
    return True


@contextmanager
def _rows(path):
    with Path(path).open("rb") as stream:
        book = load_workbook(stream, read_only=True, data_only=False)
        try:
            if len(book.worksheets) != 1:
                raise ValueError("Ожидается одна таблица штатной выгрузки 1С.")
            sheet = book.worksheets[0]
            sheet.reset_dimensions()
            yield sheet.values
        finally:
            book.close()


def read_driver_payout(
    path: Path, first: date, last: date, *, departments: tuple[str, ...] = QIWI_DEPARTMENTS,
    require_period: bool = False,
) -> Decimal:
    """Берёт итог колонки «К выплате» из отчёта QIWI, сохраняя знак суммы."""
    validate_period(first, last)
    payout_label = _label(QIWI_PAYOUT_COLUMN)
    title = False
    period_confirmed = False
    filters = None
    column = total = None
    with _rows(path) as rows:
        for row in rows:
            labels = [_label(value) for value in row]
            if column is None:
                period_confirmed = _check_printed_period(row, first, last) or period_confirmed
                if any(name.startswith("отчет по ") and "отчет по выплатам через qiwi" not in name for name in labels):
                    raise ValueError("В выгрузке открыт другой отчёт. Нужен отчёт по выплатам через QIWI.")
                title = title or any("отчет по выплатам через qiwi" in label for label in labels)
            if payout_label in labels:
                if column is not None or labels.count(payout_label) != 1:
                    raise ValueError(f"В отчёте QIWI неоднозначная колонка «{QIWI_PAYOUT_COLUMN}».")
                native_headers = {"электронный кошелек", "комиссия"}.issubset(labels)
                if not (title or native_headers or "номер qiwi" in labels):
                    raise ValueError("Не подтверждена таблица отчёта по выплатам через QIWI.")
                column = labels.index(payout_label)
                _check_qiwi_filters(filters or (), departments)
            elif column is None:
                metadata = " ".join(label for label in labels if label)
                if metadata.startswith("отбор:"):
                    if filters is not None:
                        raise ValueError("В отчёте QIWI неоднозначный отбор.")
                    filters = [metadata.removeprefix("отбор:").strip()]
                elif filters is not None and metadata:
                    filters.append(metadata)
            elif column is not None and _label(next((v for v in row if v is not None), None)) == "итого":
                if total is not None:
                    raise ValueError("В отчёте QIWI несколько строк «Итого».")
                total = _money(row[column] if column < len(row) else None, QIWI_PAYOUT_COLUMN)
    if column is None:
        raise ValueError(f"В отчёте QIWI не найдена колонка «{QIWI_PAYOUT_COLUMN}».")
    if total is None:
        raise ValueError(f"В отчёте QIWI не найдена строка «Итого» колонки «{QIWI_PAYOUT_COLUMN}».")
    if require_period and not period_confirmed:
        raise ValueError("В отчёте QIWI не напечатан выбранный период.")
    return total


def _check_qiwi_filters(lines, departments: tuple[str, ...]):
    text = " ".join(part for part in lines if part)
    match = re.fullmatch(r'подразделение в списке ["«]([^"»]+)["»]', text)
    values = [name.strip() for name in match[1].split(";")] if match else []
    divisions = {_label(name) for name in departments}
    if len(values) != len(divisions) or set(values) != divisions:
        expected = ("шестью подразделениями отчёта" if departments == QIWI_DEPARTMENTS
                    else f"подразделениями «{', '.join(departments)}»")
        raise ValueError(f"Отбор QIWI должен содержать только «Подразделение В списке» с {expected}.")


def read_insurance_payout(path: Path, first: date, last: date, *, expected_empty: bool | None = None) -> Decimal:
    """Суммирует подходящие приходные ордера по одному разу на документ."""
    validate_period(first, last)
    required = {"дата", "номер", "сумма"}
    columns = None
    references = {}
    title = False
    filter_section = False
    total = Decimal(0)
    with _rows(path) as rows:
        for line, row in enumerate(rows, 1):
            labels = [_label(value) for value in row]
            if columns is None:
                _check_printed_period(row, first, last)
            if required.issubset(labels):
                if columns is not None:
                    raise ValueError("В журнале ПКО несколько таблиц документов.")
                if "описание" not in labels:
                    raise ValueError("В журнале приходных кассовых ордеров отсутствует колонка «Описание».")
                standard_header = {"цфо", "контрагент", "тс"}.issubset(labels)
                if not (title or standard_header):
                    raise ValueError("Не подтверждены заголовки журнала приходных кассовых ордеров.")
                names = required | {"описание"} | set(labels).intersection({"организация", "цфо"})
                if any(labels.count(name) != 1 for name in names):
                    raise ValueError("Неоднозначные колонки журнала ПКО.")
                columns = {name: labels.index(name) for name in names}
                continue
            if columns is None:
                if any("расходный кассовый ордер" in label or "расходные кассовые ордера" in label for label in labels):
                    raise ValueError("Для страховых выплат нужны приходные кассовые ордера.")
                metadata = " ".join(str(value).strip() for value in row if value is not None and str(value).strip())
                marker = re.search(r"\bотбор\s*:\s*", metadata, re.I)
                if marker:
                    filter_section = True
                    metadata = metadata[marker.end():]
                if filter_section and metadata:
                    raise ValueError("В журнале ПКО указан дополнительный отбор. Нужен полный журнал за выбранный период.")
                title = title or any("приходный кассовый ордер" in label or "приходные кассовые ордера" in label
                                     for label in labels)
                continue
            first_value = next((v for v in row if v is not None), None)
            if first_value is None or _label(first_value) == "итого":
                continue
            row = row + (None,) * (max(columns.values()) + 1 - len(row))
            day = _day(row[columns["дата"]])
            if not first <= day <= last:
                raise ValueError(f"ПКО, строка {line}: дата вне выбранного периода.")
            number = row[columns["номер"]]
            if number is None or not str(number).strip():
                raise ValueError(f"ПКО, строка {line}: отсутствует номер документа.")
            organisation = _label(row[columns["организация"]]) if "организация" in columns else ""
            division = _label(row[columns["цфо"]]) if "цфо" in columns else ""
            key = (organisation, division, day.year, str(number).strip())
            amount = _money(row[columns["сумма"]], "Сумма")
            description = _label(row[columns["описание"]])
            signature = (day, amount, description)
            if key in references:
                if references[key] != signature:
                    raise ValueError(f"Противоречивый повтор приходного ордера в строке {line}.")
                continue
            references[key] = signature
            if "страховая выплата по дтп" in description:
                total += amount
    if columns is None:
        raise ValueError("Не найдена таблица журнала приходных кассовых ордеров.")
    if expected_empty is not None and (not references) != expected_empty:
        raise ValueError("Наличие ордеров в Excel не совпадает со списком ПКО в 1С.")
    return total

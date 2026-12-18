"""Отдельная книга с детализацией и сводом одной базы 1С."""

from datetime import date
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import Rule
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import BUILTIN_FORMATS_MAX_SIZE, NumberFormat
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from financial_report import (
    MONEY,
    RENT_NOTE,
    SUMMARY,
    _detail,
    _element_cash,
    _note,
    _period_fields,
    _period_header,
    _rent_headers,
    _rent_table,
    _styles,
    _value,
)
from report_amounts import CompanyDetail, ReportAmounts

_PREFIX = {"Alpha": "alpha", "Beta": "beta", "Gamma": "gamma"}
_CHECK_HEADER = 6


def _rubles(value):
    return f"{value:,.2f}".replace(",", " ").replace(".", ",") + " ₽"


def _article_notes(prefix: str, amounts: ReportAmounts, detail: CompanyDetail) -> dict[str, str]:
    """Сохранить расшифровки и причины пропусков рядом с соответствующими суммами."""
    total = amounts[f"{prefix}_total"]
    notes = {
        "D": "Оплаты по депозиту за период. Начисления и остаток в сумму не входят.",
        "I": "Из оплат по балансу исключены подтверждённые кассой отмены пеней.",
        "J": "Оплаты по разделу «Прочее» без канала «Оплата ОСАГО».",
        "N": "Приходы по группе «Компенсация» со знаком минус.",
        "O": "Все каналы оплаты раздела «Баланс Element» минус начисления по всем ТС базы.",
        "Q": "Ведомость QIWI, колонка «К выплате».",
        "R": "Комиссия платёжной системы по отчёту о пополнениях со знаком минус.",
        "S": "Комиссия парка по отчёту о пополнениях.",
        "T": "Приходные кассовые ордера по страховым выплатам.",
    }
    if detail.cash is None:
        notes["I"] = notes["N"] = "Для проверки этой статьи нужна касса за выбранный период."
    elif total["N"] is None:
        notes["N"] = "В кассе есть расход по группе «Компенсация». Сумма требует сверки."
    if prefix == "alpha":
        compensation = amounts["alpha_compensation"]
        notes["N"] = str(compensation.get("missing") or compensation["source"])
        notes["J"] += " Сумма округлена до рубля."
        if "alpha_qiwi_split_issue" in amounts:
            notes["Q"] += "\n" + str(amounts["alpha_qiwi_split_issue"]["reason"])
    for key in ("D", "Q"):
        rent = amounts.get(f"{prefix}_rent", {}).get(key)
        buyout = amounts.get(f"{prefix}_buyout", {}).get(key)
        if rent is not None and buyout is not None:
            notes[key] += f"\nАренда — {_rubles(rent)}. Выкуп — {_rubles(buyout)}."
    balance = amounts[f"{prefix}_deposit_balance"].get("total")
    if balance is not None:
        notes["D"] += f"\nСальдо на конец периода по данным 1С — {_rubles(balance)}."
    if total.get("W") is not None:
        notes["Q"] += f"\nКомиссия парка с выплат — {_rubles(total['W'])}. В итог не входит."
    for key, issue in amounts.get(f"{prefix}_source_issues", {}).items():
        if isinstance(issue, str) and issue:
            notes[key] = issue
    return notes


def _manual_entry(sheet, address, label, company):
    cell = sheet[address]
    cell.style = "Сверить"
    cell.number_format = MONEY
    cell.comment = Comment(
        f"{company}. Введите общую сумму за период со знаком. Подтверждённый ноль введите числом 0.",
        "Ввод сотрудника",
    )
    validation = DataValidation(type="custom", formula1=f"ISNUMBER({address})", allow_blank=True,
                                showInputMessage=True, showErrorMessage=True)
    validation.promptTitle = label
    validation.prompt = f"{company}. Введите сумму со знаком. Неизвестную сумму оставьте пустой."
    validation.errorTitle = "Введите число"
    validation.error = "Допустимы числовая сумма и пустая ячейка."
    sheet.add_data_validation(validation)
    validation.add(address)


def _totals(sheet):
    # B и C теперь две независимые статьи. Повторно складывать итог с прямыми оплатами нельзя.
    sheet["P2"] = '=IF(COUNT(B2:O2)>0,ROUND(SUM(B2:O2),2),"")'
    sheet["P2"].comment = Comment("Звёздочка означает, что сумма включает только заполненные статьи.", "Отчёт")
    marked = ";".join(f'{part}" *"' for part in MONEY.split(";"))
    format_id = BUILTIN_FORMATS_MAX_SIZE + sheet.parent._number_formats.add(marked)
    partial = DifferentialStyle(numFmt=NumberFormat(numFmtId=format_id, formatCode=marked))
    sheet.conditional_formatting.add("P2", Rule(type="expression", dxf=partial, formula=["COUNT(B2:O2)<14"]))
    sheet["V2"] = '=IF(COUNT(Q2:U2)=5,ROUND(SUM(Q2:U2),2),"")'
    sheet["V2"].comment = Comment("Итог появится после заполнения всех пяти статей Q2–U2.", "Отчёт")
    for address in ("P2", "V2"):
        sheet[address].number_format = MONEY


def _summary(sheet, period_value, company, amounts, detail):
    prefix = _PREFIX[company]
    total = amounts[f"{prefix}_total"]
    notes = _article_notes(prefix, amounts, detail)
    _period_header(sheet, period_value)
    for index, label in enumerate(SUMMARY, 2):
        key = get_column_letter(index)
        sheet.cell(1, index, label).style = "Заголовок"
        if key in ("P", "V"):
            continue
        if key in ("M", "U"):
            _manual_entry(sheet, key + "2", label, company)
            continue
        value = total[key]
        cell = sheet.cell(2, index, value)
        note = notes.get(key, "Оплаты по разделу баланса ТС за выбранный период.")
        if value is None:
            cell.style = "Сверить"
            note = f"Сумма не подтверждена. {note}"
        cell.number_format = MONEY
        cell.comment = Comment(note, company)
        cell.comment.width = 315
        cell.comment.height = 110
    _totals(sheet)


def _checks(sheet, detail: CompanyDetail):
    cash = detail.cash
    _element_cash(sheet, cash, header_row=_CHECK_HEADER)
    if cash is None:
        _note(sheet, 4, "Сверка аренды недоступна. Не передана выгрузка кассы за выбранный период.")
        _rent_headers(sheet, _CHECK_HEADER)
        return

    counts = _rent_table(sheet, detail.pairs, detail.meta, detail.vehicles, cash, detail.divisions,
                         header_row=_CHECK_HEADER)
    notes = []
    if ("Аренда", "Начислено") not in detail.pairs:
        notes.append("В балансе нет колонки «Начислено» раздела «Аренда».")
    if cash.rent_issues:
        notes.append(f"Подтверждённых сторно — {cash.storno_count}. Спорных операций — {len(cash.rent_issues)}. "
                     "Они указаны отдельно в конце списка и не включены в расчёт.")
        first_issue = _CHECK_HEADER + sum(counts.values()) + 1
        for row, issue in enumerate(cash.rent_issues, first_issue):
            # Сумма спорной операции — только часть текста, вне числовых колонок сверки.
            text = (f"{issue.vehicle or '(без ТС)'} · {issue.day:%d.%m.%Y} · Касса, строка {issue.line} · "
                    f"{_rubles(issue.amount)} · {issue.reason}")
            sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=9)
            _value(sheet, row, 1, text)
            sheet.cell(row, 10, "Проверить")
    _note(sheet, 4, " ".join(notes) or RENT_NOTE)


def write_company_report(output_path: Path, first: date, last: date, company: str,
                         amounts: ReportAmounts, detail: CompanyDetail) -> None:
    """Заполнить четыре листа из одного проверенного набора выгрузок."""
    period, period_value, _ = _period_fields(first, last)
    book = Workbook()
    try:
        _styles(book)
        book.properties.title = f"Финансовый отчёт по ТС {company}"
        book.calculation.calcMode = "auto"
        book.remove(book.worksheets[0])
        for title, vehicles in (
            (f"Аренда {period}", detail.rent),
            (f"Выкуп {period}", detail.buyout),
            ("Общ.А+В", detail.rent + detail.buyout),
        ):
            _detail(book.create_sheet(title), detail.pairs, detail.meta, detail.money, vehicles)
        report = book.create_sheet("Отчет")
        _summary(report, period_value, company, amounts, detail)
        _checks(report, detail)
        book.active = report
        book.save(output_path)
    finally:
        book.close()

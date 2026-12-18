"""Единый лист финансового отчёта по выгрузкам 1С."""

from __future__ import annotations

from calendar import monthrange
from decimal import Decimal, ROUND_HALF_UP

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import Rule
from openpyxl.styles import Alignment, Border, Font, NamedStyle, PatternFill, Side
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.styles.numbers import BUILTIN_FORMATS_MAX_SIZE, NumberFormat
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.page import PageMargins
from openpyxl.worksheet.datavalidation import DataValidation


# Буквы — ключи расчёта. Позиции на листе задаёт порядок в схеме компании.
DEPOSIT_AND_CHARGES = (
    ("D", "Долг по депозиту"),
    ("E", "Долг повреждения"),
    ("F", "Накопления"),
    ("G", "ОСАГО"),
    ("H", "ОСГОП"),
    ("I", "Пени"),
    ("J", "Прочее"),
    ("K", "Рассрочка долга"),
    ("L", "Штрафы"),
)
BALANCE_AND_INCOME_TOTAL = (
    ("N", "Компенсация"),
    ("O", "Баланс Element"),
    ("P", "Итог"),
)
RENT_AND_BUYOUT = (("B", "Аренда"), ("C", "Выкуп"))
YANDEX_PARK = ("M", "Комиссия парка с  Яндекс")
ELEMENT_PARK = ("S", "Комиссия парка за пополнение через Элемент")
PAYMENT_SYSTEM = ("R", "Комиссия за пополнения")
DRIVER_PAYOUT = ("Q", "Выплаты водителям")
DRIVER_PARK = ("W", "Комиссия парка с выплат водителям")
INSURANCE_ADS_AND_TOTAL = (("T", "Выплаты страховые"), ("U", "Из рекламы"), ("V", "Итог"))
STANDARD_ARTICLES = (
    *RENT_AND_BUYOUT, *DEPOSIT_AND_CHARGES, ("M", "Комиссия Яндекс"), *BALANCE_AND_INCOME_TOTAL,
    DRIVER_PAYOUT, PAYMENT_SYSTEM, ("S", "Комиссия парка за пополнение"), *INSURANCE_ADS_AND_TOTAL,
)
ARTICLES_BY_COMPANY = {
    "Alpha": (
        ("direct_payment", None), ("all_payments", "Общая"),
        *DEPOSIT_AND_CHARGES, YANDEX_PARK, *BALANCE_AND_INCOME_TOTAL,
        DRIVER_PAYOUT, PAYMENT_SYSTEM, ELEMENT_PARK, *INSURANCE_ADS_AND_TOTAL,
    ),
    "Beta": STANDARD_ARTICLES,
    "Gamma": STANDARD_ARTICLES,
}
ARTICLE_COLUMNS = {
    company: {key: get_column_letter(column) for column, (key, _) in enumerate(articles, 2)}
    for company, articles in ARTICLES_BY_COMPANY.items()
}
LAST_COLUMN = max(len(articles) + 1 for articles in ARTICLES_BY_COMPANY.values())
INCOME = "BCDEFGHIJKLMNO"
PAYOUT_KEYS = "QRSTU"
PAYOUT_INPUT_ROWS = {"Alpha": 8, "Beta": 12, "Gamma": 16}
MONTHS = (
    "Январь", "Февраль", "Март", "Апрель", "Май", "Июнь",
    "Июль", "Август", "Сентябрь", "Октябрь", "Ноябрь", "Декабрь",
)
MONEY = '#,##0.00;[Red](#,##0.00);0.00'
CENT = Decimal("0.01")


def _register_styles(book):
    def add(name, *, color="203A49", size=11, bold=False, fill=None, bottom=None,
            align="left", wrap=False, money=False):
        style = NamedStyle(name=name)
        style.font = Font(name="Calibri", size=size, bold=bold, color=f"FF{color}")
        style.alignment = Alignment(horizontal=align, vertical="center", indent=1, wrap_text=wrap)
        if fill:
            style.fill = PatternFill("solid", fgColor=f"FF{fill}")
        if bottom:
            style.border = Border(bottom=Side(style="thin", color=f"FF{bottom}"))
        if money:
            style.number_format = MONEY
        book.add_named_style(style)

    add("title", color="FFFFFF", size=20, bold=True, fill="183449")
    add("period", color="D6E7E8", size=15, bold=True, fill="183449", align="right")
    add("guide", color="456071")
    add("banner", color="FFFFFF", size=14, bold=True, fill="205B51")
    add("header", color="274F48", size=10, bold=True, fill="E4EFEC", bottom="BFD4CF", wrap=True)
    add("label", fill="FFFFFF", bottom="D5E3E3")
    add("amount", fill="FFFFFF", bottom="D5E3E3", align="right", money=True)
    add("total_label", fill="EFF5F4", bottom="D5E3E3", bold=True)
    add("total_amount", fill="EFF5F4", bottom="D5E3E3", bold=True, align="right", money=True)
    add("entry_amount", fill="FFF0CD", bottom="C98923", bold=True, align="right", money=True)
    add("check_text", bottom="D5E3E3", wrap=True)
    add("check_source", color="456071", size=10, bottom="D5E3E3", wrap=True)


def _cell(sheet, row, column, value, style):
    cell = sheet.cell(row, column, value)
    cell.style = style
    return cell


def _merged(sheet, row, start, end, value, style):
    sheet.merge_cells(start_row=row, start_column=start, end_row=row, end_column=end)
    return _cell(sheet, row, start, value, style)


def _guide(sheet, row, value, height):
    _merged(sheet, row, 1, 8, value, "guide")
    sheet.row_dimensions[row].height = height


def _banner(sheet, row, value):
    _merged(sheet, row, 1, 8, value, "banner")
    for column in range(9, LAST_COLUMN + 1):
        _cell(sheet, row, column, None, "banner")
    sheet.row_dimensions[row].height = 26.25


def _headers(sheet, row, company):
    labels = (None, *(label for _, label in ARTICLES_BY_COMPANY[company]))
    for column, label in enumerate(labels, 1):
        _cell(sheet, row, column, label, "header")
    sheet.row_dimensions[row].height = 48


def _data_row(sheet, row, company, label, values, *, total=False):
    label_cell = _cell(sheet, row, 1, label, "total_label" if total else "label")
    label_cell.data_type = "s"
    for column, (key, _) in enumerate(ARTICLES_BY_COMPANY[company], 2):
        # Рекламу вводят в новой книге; оба итога записываются формулами Excel.
        value = None if key in ("P", "U", "V") else values.get(key)
        _cell(sheet, row, column, value, "total_amount" if total else "amount")
    sheet.row_dimensions[row].height = 21.75


def _period_label(first, last):
    if first.day == 1 and (first.year, first.month) == (last.year, last.month):
        if last.day == monthrange(first.year, first.month)[1]:
            return f"{MONTHS[first.month - 1]} {first.year}   ·   ₽"
    return f"{first:%d.%m.%Y} — {last:%d.%m.%Y}   ·   ₽"


def _complete_sum(*values):
    if any(value is None for value in values):
        return None
    return sum(Decimal(str(value)) for value in values).quantize(CENT, rounding=ROUND_HALF_UP)


def _write_alpha(sheet, amounts):
    rent_source = amounts.get("alpha_rent", {})
    buyout_source = amounts.get("alpha_buyout", {})
    total = dict(amounts.get("alpha_total", {}))
    for key in INCOME + PAYOUT_KEYS + "W":
        if total.get(key) is None:
            total[key] = _complete_sum(rent_source.get(key), buyout_source.get(key))
    rent = dict(rent_source, direct_payment=rent_source.get("B"), all_payments=total.get("B"))
    buyout = dict(buyout_source, direct_payment=buyout_source.get("C"), all_payments=total.get("C"))
    total.update(
        D=_complete_sum(rent.get("D"), buyout.get("D")),
        direct_payment=_complete_sum(rent["direct_payment"], buyout["direct_payment"]),
        all_payments=_complete_sum(rent["all_payments"], buyout["all_payments"]),
    )

    company = "Alpha"
    _banner(sheet, 4, company)
    _headers(sheet, 5, company)
    _data_row(sheet, 6, company, "Аренда", rent)
    _data_row(sheet, 7, company, "Выкуп", buyout)
    _data_row(sheet, 8, company, "Всего Alpha", total, total=True)
    sheet["B5"].comment = Comment("Прямые оплаты: аренда в группе аренды, выкуп в группе выкупа.", "1С")
    sheet["C5"].comment = Comment("Все оплаты по статье строки, включая оплаты ТС, перешедших между группами.", "1С")
    sheet["D6"].comment = Comment("Оплаты по депозиту аренды Alpha за выбранный период.", "1С")
    sheet["D7"].comment = Comment(
        "Оплаты по разделу «Долг депозит» за период по подразделениям выкупа. "
        "Начислено и остаток не входят в сумму.",
        "1С",
    )
    sheet["D8"].comment = Comment("Сумма оплат по депозиту аренды (D6) и выкупа (D7) за период.", "1С")
    ad = ARTICLE_COLUMNS[company]["U"]
    for row, values in ((6, rent), (7, buyout)):
        sheet[f"{ad}{row}"].comment = Comment(f"Общую сумму «Из рекламы» для Alpha введите в {ad}8.", "Ввод сотрудника")
        for key in ("R", "S"):
            if values.get(key) is None:
                sheet[f"{ARTICLE_COLUMNS[company][key]}{row}"].comment = Comment(
                    "Выгрузка пополнений не подтверждает сумму по этой группе. См. общую строку 8.",
                    "Источники",
                )
    return rent, buyout, total


def _write_beta(sheet, amounts):
    total = amounts.get("beta_total", {})
    company = "Beta"
    _banner(sheet, 10, company)
    _headers(sheet, 11, company)
    _data_row(sheet, 12, company, amounts.get("beta_label") or "Всего Beta", total)
    sheet["D12"].comment = Comment("Оплаты по депозитам аренды и выкупа Beta за выбранный период.", "1С")
    return total


def _write_gamma(sheet, amounts):
    total = amounts.get("gamma_total", {})
    company = "Gamma"
    _banner(sheet, 14, company)
    _headers(sheet, 15, company)
    _data_row(sheet, 16, company, "Всего Gamma", total)
    sheet["D16"].comment = Comment("Оплаты по депозитам Gamma за выбранный период.", "1С")
    sheet["Q16"].comment = Comment("Ведомость QIWI · колонка «К выплате».", "1С")
    return total


def _payout_addresses(company):
    row = PAYOUT_INPUT_ROWS[company]
    return {key: f"{ARTICLE_COLUMNS[company][key]}{row}" for key in PAYOUT_KEYS + "V"}


def _write_payout_inputs(sheet):
    for company in PAYOUT_INPUT_ROWS:
        addresses = _payout_addresses(company)
        address = addresses["U"]
        sheet[address].style = "entry_amount"
        sheet[address].comment = Comment(
            f"Введите общую сумму «Из рекламы» для {company}. Если сумма неизвестна, оставьте ячейку пустой.",
            "Ввод сотрудника",
        )
        validation = DataValidation(type="custom", formula1=f"ISNUMBER({address})", allow_blank=True,
                                    showInputMessage=True, showErrorMessage=True)
        validation.promptTitle = "Из рекламы"
        validation.prompt = f"{company}: введите сумму. Неизвестную сумму оставьте пустой."
        validation.errorTitle = "Введите число"
        validation.error = "Допустимы числовая сумма и пустая ячейка."
        sheet.add_data_validation(validation)
        validation.add(address)
        cells = f"{addresses['Q']}:{address}"
        sheet[addresses["V"]] = f'=IF(COUNT({cells})={len(PAYOUT_KEYS)},ROUND(SUM({cells}),2),"")'


def _check_header(sheet, row, company):
    _banner(sheet, row, company)
    row += 1
    _merged(sheet, row, 1, 3, "Статья", "header")
    _merged(sheet, row, 4, 5, "Сумма, ₽", "header")
    _merged(sheet, row, 6, 11, "Статус", "header")
    _merged(sheet, row, 12, 18, "Источник", "header")
    sheet.row_dimensions[row].height = 30
    return row + 1


def _check_row(sheet, row, label, value, source, *, missing="Сумма неизвестна.", available="Получено из 1С."):
    _merged(sheet, row, 1, 3, label, "check_text")
    _merged(sheet, row, 4, 5, value, "amount")
    status = _merged(sheet, row, 6, 11, available if value is not None else missing, "check_text")
    status.data_type = "s"
    _merged(sheet, row, 12, 18, source, "check_source")
    sheet.row_dimensions[row].height = 27.75
    return row + 1


def _income_span(row):
    # В Alpha колонка «Общая» уже содержит прямые оплаты из B.
    return f"C{row}:O{row}" if row in (6, 7, 8) else f"B{row}:O{row}"


def _income_complete(row):
    span = _income_span(row)
    filled = f"COUNT({span})=COLUMNS({span})"
    if row == 8:
        return f"AND({filled},COUNT(M6:M7)=2)"
    return filled


def apply_income_formulas(sheet):
    """Записать формулы Яндекса и первого итога на едином листе «Отчет»."""
    sheet["M8"] = '=IF(COUNT(M6:M7)>0,ROUND(SUM(M6:M7),2),"")'
    sheet["M8"].comment = Comment("Сумма комиссий Яндекса по аренде (M6) и выкупу (M7).", "Отчёт")
    for row in (6, 7, 12, 16):
        sheet[f"M{row}"].comment = Comment("Введите комиссию Яндекса. Если комиссия нулевая, введите 0.", "Ввод сотрудника")

    # Условный числовой формат оставляет сумму числом для дальнейших расчётов.
    marked = ';'.join(f'{part}" *"' for part in MONEY.split(';'))
    format_id = BUILTIN_FORMATS_MAX_SIZE + sheet.parent._number_formats.add(marked)
    partial_style = DifferentialStyle(numFmt=NumberFormat(numFmtId=format_id, formatCode=marked))
    for row in (6, 7, 8, 12, 16):
        address = f"P{row}"
        span = _income_span(row)
        sheet[address] = f'=IF(COUNT({span})>0,ROUND(SUM({span}),2),"")'
        condition = f"NOT({_income_complete(row)})"
        sheet.conditional_formatting.add(address, Rule(type="expression", dxf=partial_style, formula=[condition]))
    sheet["A21"] = "Звёздочка (*) у итога после «Баланс Element» означает, что сумма включает только заполненные статьи."


def _write_income_check(sheet, row, company, key, label):
    summary = PAYOUT_INPUT_ROWS[company]
    cell = f"{key}{summary}"
    if key == "P":
        source = f"Сумма заполненных статей {_income_span(summary)}. Звёздочкой отмечен неполный итог."
        status = (f'=IF(ISNUMBER({cell}),IF({_income_complete(summary)},'
                  '"Рассчитано по полному набору статей.","Неполный итог по заполненным статьям."),"Нет числовых сумм.")')
    elif company == "Alpha":
        source = "Сотрудник вводит комиссию Яндекса отдельно для аренды в M6 и для выкупа в M7."
        status = ('=IF(COUNT(M6:M7)=2,"Введены обе суммы.",'
                  'IF(COUNT(M6:M7)=1,"Введена одна из двух сумм.","Ожидает ввода сотрудником."))')
    else:
        source = f"Сотрудник вводит комиссию Яндекса в {cell}."
        status = f'=IF(ISNUMBER({cell}),"Введено сотрудником.","Ожидает ввода сотрудником.")'
    _check_row(sheet, row, label, None, source)
    sheet[f"D{row}"] = f'=IF(ISNUMBER({cell}),{cell},"")'
    sheet[f"F{row}"] = status
    return row + 1


def _check_payout_input(sheet, row, company, key, label):
    addresses = _payout_addresses(company)
    entry = addresses["U"]
    if key == "U":
        _check_row(sheet, row, label, None, f"Сумму вводит сотрудник в {entry}.")
        sheet[f"D{row}"] = f'=IF(ISNUMBER({entry}),{entry},"")'
        sheet[f"F{row}"] = f'=IF(ISNUMBER({entry}),"Введено сотрудником.","Ожидает ввода сотрудником.")'
    else:
        total = addresses["V"]
        source = (
            f"Выплаты водителям, обе комиссии за пополнения, страховые и реклама ({entry}). "
            "Комиссия парка с выплат водителям — справочно."
        )
        _check_row(sheet, row, label, None, source)
        sheet[f"D{row}"] = f'=IF(ISNUMBER({total}),{total},"")'
        primary_cells = f"{addresses['Q']}:{addresses['T']}"
        sheet[f"F{row}"] = (
            f'=IF(ISNUMBER({total}),"Рассчитано по полному набору статей.",'
            f'IF(COUNT({primary_cells})={len(PAYOUT_KEYS) - 1},"Ожидает ввода суммы «Из рекламы».",'
            f'IF(ISNUMBER({entry}),"Не хватает сумм 1С.","Не хватает сумм 1С и суммы «Из рекламы».")))'
        )
    return row + 1


def _check_article(sheet, row, company, key, label, values, *, missing="Сумма неизвестна."):
    if key in ("M", "P"):
        return _write_income_check(sheet, row, company, key, label)
    if key in ("U", "V"):
        return _check_payout_input(sheet, row, company, key, label)
    source = {
        "I": "Баланс взаиморасчётов по ТС и движение по кассе для учёта отмен пеней.",
        "N": "Движения по кассе · компенсации.",
        "O": "Баланс взаиморасчётов по ТС · раздел «Баланс Element».",
        "Q": "Ведомость QIWI · колонка «К выплате».",
        "R": "Отчёт по пополнениям · комиссия платёжной системы, со знаком минус.",
        "S": "Отчёт по пополнениям · комиссия парка.",
        "T": "Приходные кассовые ордера · страховые выплаты по описанию.",
        "W": "Баланс взаиморасчётов по ТС · комиссия парка с выплат водителям.",
    }.get(key, "Баланс взаиморасчётов по ТС · оплаты за период.")
    return _check_row(sheet, row, label, values.get(key), f"{company} · {source}", missing=missing)


def _check_alpha(sheet, row, alpha, amounts):
    company = "Alpha"
    rent_values, buyout_values, total = alpha
    compensation = amounts.get("alpha_compensation", {})
    row = _check_header(sheet, row, company)
    for key, label in ARTICLES_BY_COMPANY[company]:
        if key == "direct_payment":
            for name, values in (("Аренда", rent_values), ("Выкуп", buyout_values)):
                row = _check_row(
                    sheet, row, f"{name} · прямые оплаты", values.get(key),
                    f"{company} · оплаты по статье в одноимённой группе ТС.",
                )
        elif key == "all_payments":
            for name, values in (("Аренда", rent_values), ("Выкуп", buyout_values)):
                row = _check_row(
                    sheet, row, f"{name} · общая", values.get(key),
                    f"{company} · все оплаты по статье с учётом переходов между группами ТС.",
                )
        elif key == "D":
            row = _check_row(
                sheet, row, "Оплаты по депозиту · аренда Alpha", rent_values.get("D"),
                "Alpha · баланс взаиморасчётов по ТС, оплаты за период.",
            )
            row = _check_row(
                sheet, row, "Долг по депозиту · оплаты выкупа Alpha", buyout_values.get("D"),
                "Alpha · «Долг депозит», оплаты за период без начислений и остатка.",
                missing="В выгрузке не подтверждены колонки оплаты по депозиту.",
            )
        elif key == "N" and compensation:
            row = _check_row(sheet, row, label, total.get(key), f"{company} · {compensation['source']}",
                             missing=compensation.get("missing", "Сумма неизвестна."))
        else:
            row = _check_article(sheet, row, company, key, label, total)
            if key == "Q":
                issue = amounts.get("alpha_qiwi_split_issue", {}).get("reason") or "Нет подтверждённой разбивки QIWI."
                for name, group in (("аренда", rent_values), ("выкуп", buyout_values)):
                    row = _check_article(sheet, row, company, key, f"{label} · {name}", group, missing=issue)
    return _check_article(sheet, row, company, "W", f"{DRIVER_PARK[1]} · справочно", total)


def _check_beta(sheet, row, total, amounts):
    company = "Beta"
    row = _check_header(sheet, row, company)
    issues = amounts.get("beta_source_issues", {})
    for key, label in ARTICLES_BY_COMPANY[company]:
        if key == "D":
            row = _check_row(
                sheet, row, "Оплаты по депозиту · аренда и выкуп Beta", total.get("D"),
                "Beta · баланс взаиморасчётов по ТС, оплаты за период.",
            )
            for group, name in (("rent", "аренда"), ("buyout", "выкуп")):
                payment = amounts.get(f"beta_{group}", {}).get("D")
                row = _check_row(
                    sheet, row, f"Оплаты по депозиту · {name} Beta", payment,
                    "Beta · баланс взаиморасчётов по ТС, оплаты за период.",
                )
        else:
            default = "Сумма неизвестна. Проверьте выгрузку кассы Beta." if key == "I" else "Сумма неизвестна."
            row = _check_article(sheet, row, company, key, label, total, missing=issues.get(key) or default)
    return _check_article(sheet, row, company, "W", f"{DRIVER_PARK[1]} · справочно", total)


def _check_gamma(sheet, row, total):
    company = "Gamma"
    row = _check_header(sheet, row, company)
    for key, label in ARTICLES_BY_COMPANY[company]:
        if key == "D":
            row = _check_row(
                sheet, row, "Оплаты по депозиту · Gamma", total.get("D"),
                "Gamma · баланс взаиморасчётов по ТС, оплаты за период.",
            )
        else:
            row = _check_article(sheet, row, company, key, label, total)
    return _check_article(sheet, row, company, "W", f"{DRIVER_PARK[1]} · справочно", total)


def _check_deposit_details(sheet, row, amounts):
    row = _check_header(sheet, row, "Детализация депозитов")
    for label, base, key, group in (
        ("Долг по депозиту · аренда Alpha", "Alpha", "alpha_deposit_ending", "rent"),
        ("Долг по депозиту · аренда Beta", "Beta", "beta_deposit_ending", "rent"),
        ("Долг по депозиту · выкуп Beta", "Beta", "beta_deposit_ending", "buyout"),
    ):
        row = _check_row(
            sheet, row, label, amounts.get(key, {}).get(group),
            f"{base} · остаток долга на конец периода.",
            missing="Остаток долга не подтверждён.",
        )
    for base, key in (
        ("Alpha", "alpha_buyout"), ("Beta", "beta_total"), ("Gamma", "gamma_total"),
    ):
        scope = "выкуп Alpha" if key == "alpha_buyout" else base
        row = _check_row(
            sheet, row, f"Оплаты по депозиту · {scope}", amounts.get(key, {}).get("D"),
            f"{base} · баланс взаиморасчётов по ТС, оплаты за период.",
        )
    return row


def _check_deposit_balances(sheet, row, first, last, amounts):
    row = _check_header(sheet, row, "Сальдо в выгрузке по ТС")
    for label, key, group in (
        ("Аренда Alpha", "alpha_deposit_balance", "rent"),
        ("Аренда Beta", "beta_deposit_balance", "rent"),
        ("Выкуп Beta", "beta_deposit_balance", "buyout"),
        ("Аренда и выкуп Beta", "beta_deposit_balance", "total"),
        ("Всего Gamma", "gamma_deposit_balance", "total"),
    ):
        row = _check_row(
            sheet, row, label, amounts.get(key, {}).get(group),
            f"Отчёт по разделам баланса по ТС за {first:%d.%m.%Y} — {last:%d.%m.%Y} · "
            "колонка «Остаток» в разделе долга по депозиту.",
            missing="Сальдо не подтверждено выгрузкой.",
            available="Сальдо со знаком из 1С.",
        )
    return row


def write_single_report(output_path, first, last, amounts):
    """Сохраняет отчёт за период из данных выгрузок 1С."""
    book = Workbook()
    _register_styles(book)
    book.properties.title = "Финансовый отчёт по ТС"
    book.calculation.calcMode = "auto"
    sheet = book.active
    sheet.title = "Отчет"
    sheet.sheet_view.showGridLines = False
    sheet.sheet_view.zoomScale = 75
    sheet.freeze_panes = "B1"
    sheet.sheet_properties.tabColor = "FF21594C"
    widths = {"A": 26.7109375, "E": 19.7109375, "Q": 20, "R": 18, "S": 22, "T": 17, "U": 17, "V": 17}
    for letter in map(get_column_letter, range(1, LAST_COLUMN + 1)):
        sheet.column_dimensions[letter].width = widths.get(letter, 18.7109375)

    _merged(sheet, 1, 1, 4, "Финансовый отчёт по ТС", "title")
    _merged(sheet, 1, 5, 8, _period_label(first, last), "period")
    for column in range(9, LAST_COLUMN + 1):
        _cell(sheet, 1, column, None, "title")
    sheet.row_dimensions[1].height = 39.75
    _guide(sheet, 2, "Пустая ячейка означает, что сумма неизвестна. Подтверждённое нулевое значение показано как 0.", 23.25)
    for row, height in ((3, 6.75), (9, 9), (13, 9), (19, 9)):
        sheet.row_dimensions[row].height = height

    alpha = _write_alpha(sheet, amounts)
    beta = _write_beta(sheet, amounts)
    gamma = _write_gamma(sheet, amounts)
    _write_payout_inputs(sheet)
    ad_entries = ", ".join(f"{_payout_addresses(company)['U']} ({company})" for company in PAYOUT_INPUT_ROWS)
    _guide(sheet, 17, f"«Из рекламы» заполняет сотрудник. Жёлтые ячейки {ad_entries}.", 21.75)
    _guide(sheet, 18, "D6, D7, D12 и D16 — оплаты по депозиту за период. Начисления и остаток в суммы не входят.", 21.75)

    _banner(sheet, 20, "Источники и полнота отчёта")
    _guide(sheet, 21, None, 21)
    apply_income_formulas(sheet)
    row = _check_alpha(sheet, 22, alpha, amounts)
    row = _check_beta(sheet, row, beta, amounts)
    row = _check_gamma(sheet, row, gamma)
    row = _check_deposit_details(sheet, row, amounts)
    row = _check_deposit_balances(sheet, row, first, last, amounts)

    sheet.sheet_properties.pageSetUpPr.fitToPage = True
    sheet.page_setup.orientation = sheet.ORIENTATION_LANDSCAPE
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A3
    sheet.page_setup.fitToWidth = 1
    sheet.page_setup.fitToHeight = 0
    sheet.page_margins = PageMargins(left=.25, right=.25, top=.35, bottom=.35, header=.3, footer=.3)
    sheet.print_area = f"A1:{get_column_letter(LAST_COLUMN)}{row - 1}"
    sheet.oddFooter.left.text = f"Финансовый отчёт · {first:%d.%m.%Y} — {last:%d.%m.%Y}"
    sheet.oddFooter.right.text = "&P / &N"
    book.save(output_path)

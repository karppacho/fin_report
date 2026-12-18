"""Построение ежемесячного отчёта из штатного баланса по ТС и движений кассы."""

from __future__ import annotations

import re
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from itertools import groupby, zip_longest
from pathlib import Path
from typing import TYPE_CHECKING
from zipfile import BadZipFile

from openpyxl import Workbook, load_workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Font, NamedStyle, PatternFill
from openpyxl.utils import get_column_letter

from cash_movements import month_bounds, normalize_vehicle, validate_period
from one_c_config import BUYOUT_UNITS, RENT_UNITS

if TYPE_CHECKING:
    from cash_movements import CashSummary
    from topups import TopupFees


RENT = set(RENT_UNITS)
BUYOUT = set(BUYOUT_UNITS)
GAMMA_RENT = {"Аренда", "Прокат"}
GAMMA_BUYOUT = {"Выкуп"}
MONTHS = ("Янв", "Фев", "Мар", "Апр", "Май", "Июн", "Июл", "Авг", "Сен", "Окт", "Ноя", "Дек")
META = ("ТС", "Марка\\модель", "Пробег", "Статус ТС", "Подразделение", "Водитель", "Выходной")
SUMMARY = (
    "Аренда", "Выкуп", "Долг по депозиту", "Долг повреждения", "Накопления", "ОСАГО",
    "ОСГОП", "Пени", "Прочее", "Рассрочка долга", "Штрафы", "Комиссия Яндекс",
    "Компенсация", "Баланс Element", "Итог", "Выплаты водителям", "Комиссия за пополнения",
    "Комиссия парка за пополнение", "Выплаты страховые", "Из рекламы", "Итог",
)
PAYMENT_SECTIONS = {
    "Аренда": "Аренда", "Выкуп": "Выкуп", "Долг по депозиту": "Долг депозит",
    "Долг повреждения": "Долг повреждения", "Накопления": "Накопление",
    "ОСАГО": "ОСАГО", "ОСГОП": "ОСГОП", "Пени": "Пени", "Прочее": "Прочее",
    "Рассрочка долга": "Рассрочка долга", "Штрафы": "Штрафы",
}
MONEY = '#,##0.00;[Red](#,##0.00);0.00'


def _label(value):
    return " ".join(str(value).split()) if value is not None else ""


def _amount(value, address):
    if value is None:
        return Decimal(0)
    if type(value) not in (int, float, Decimal):
        raise ValueError(f"В исходном балансе неверная сумма в ячейке {address}.")
    result = Decimal(str(value))
    if not result.is_finite():
        raise ValueError(f"В исходном балансе неконечная сумма в ячейке {address}.")
    return result


@dataclass
class Vehicle:
    total: tuple
    drivers: list[tuple] = field(default_factory=list)


@dataclass(frozen=True)
class ReportData:
    balances_path: Path
    cash: CashSummary
    topup_fees: TopupFees | None = None
    driver_payout: Decimal | None = None
    insurance_payout: Decimal | None = None


def _read_balance(path, *, beta_deposit=False):
    with path.open("rb") as stream:
        book = load_workbook(stream, read_only=True, data_only=False)
        try:
            if len(book.worksheets) != 1:
                raise ValueError("Ожидается штатная выгрузка баланса по ТС с одним листом.")
            sheet = book.active
            sheet.reset_dimensions()
            rows = sheet.values
            first, second = next(rows, ()), next(rows, ())
            pairs = []
            section = ""
            for main, sub in zip_longest(first, second):
                section = _label(main) or section
                pairs.append((section, _label(sub)))
            if (not all((name, "") in pairs for name in META)
                    or (not beta_deposit and ("Аренда", "Начислено") not in pairs)
                    or ("Итого оплачено", "") not in pairs or len(set(pairs)) != len(pairs)):
                raise ValueError("Не распознаны заголовки штатной выгрузки «Отчет по разделам баланса по ТС».")
            meta = [pairs.index((name, "")) for name in META]
            vehicle_col, division_col, driver_col = meta[0], meta[4], meta[5]
            money = [i for i in range(len(pairs)) if i not in meta]
            channels = {i for i, (_, sub) in enumerate(pairs) if sub.casefold().startswith("оплата ")}
            paid = pairs.index(("Итого оплачено", ""))
            # В XML конечные пустые ячейки часто отсутствуют. Ширину задают заголовки.
            data_rows = (row + (None,) * (len(pairs) - len(row)) for row in rows)
            totals = next(data_rows, ())
            title = _label(totals[vehicle_col]) if totals else ""
            count = re.fullmatch(r"Итого количество ТС\s+([\d ]+)", title)
            if not count:
                raise ValueError("В балансе нет строки «Итого количество ТС» с контрольным количеством.")
            vehicles = []
            sums = defaultdict(Decimal)
            for number, row in enumerate(data_rows, 4):
                if all(v is None for v in row):
                    continue
                if not _label(row[vehicle_col]):
                    raise ValueError(f"В строке {number} выгрузки баланса не указано ТС.")
                driver_row = bool(_label(row[driver_col]))
                if driver_row:
                    if not vehicles or any(row[i] != vehicles[-1].total[i] for i in (vehicle_col, division_col)):
                        raise ValueError(f"Строка водителя {number} находится вне группы своего ТС.")
                    vehicles[-1].drivers.append(row)
                else:
                    vehicles.append(Vehicle(row))
                payment_sum = Decimal(0)
                for i in money:
                    if row[i] is not None:
                        value = _amount(row[i], f"{get_column_letter(i + 1)}{number}")
                        if not driver_row:
                            sums[i] += value
                        if i in channels:
                            payment_sum += value
                if payment_sum != Decimal(str(row[paid] or 0)):
                    raise ValueError(f"Сумма каналов оплаты не совпадает с «Итого оплачено» в строке {number}. "
                                     "Проверьте полноту колонок выгрузки.")
            expected_count = int(count[1].replace(" ", ""))
            if not vehicles or len(vehicles) != expected_count:
                raise ValueError(f"Неполная выгрузка баланса. Строк ТС {len(vehicles)}, в итоге 1С {expected_count}.")
            for i in money:
                address = f"{get_column_letter(i + 1)}3"
                if sums[i] != _amount(totals[i], address):
                    raise ValueError(f"Сумма строк ТС расходится с итогом выгрузки в ячейке {address}.")
            # Итоги ТС и данные водителей в штатном отчёте — два уровня одних движений.
            # Проверка по группе также замечает обрезанные последние строки водителей.
            for group in vehicles:
                by_driver = defaultdict(Decimal)
                for row in group.drivers:
                    for i in money:
                        if row[i] is not None:
                            by_driver[i] += Decimal(str(row[i]))
                if any(Decimal(str(group.total[i] or 0)) != by_driver[i] for i in money):
                    raise ValueError("Строки водителей не воспроизводят итог своей группы ТС. Проверьте полноту выгрузки.")
            return pairs, meta, money, vehicles, sums
        finally:
            book.close()


def _styles(book):
    for name, bold, fill, color in [
        ("Заголовок", True, "244561", "FFFFFF"),
        ("ТС", True, "E4EEF3", "20384C"),
        ("Сверить", False, "FFF1C7", "704F08"),
    ]:
        style = NamedStyle(name=name)
        style.font = Font(name="Calibri", size=10, bold=bold, color=color)
        style.fill = PatternFill("solid", fgColor=fill)
        if name == "Заголовок":
            style.alignment = Alignment(wrap_text=True, horizontal="center", vertical="center")
        book.add_named_style(style)


def _value(sheet, row, col, value):
    cell = sheet.cell(row, col, value)
    if isinstance(value, str):
        cell.data_type = "s"
    return cell


def _detail(sheet, pairs, meta, money, vehicles):
    widths = dict(zip(META, (24, 27, 12, 22, 22, 36, 14)))
    for section, grouped in groupby(enumerate(pairs, 1), key=lambda entry: entry[1][0]):
        columns = list(grouped)
        start, end = columns[0][0], columns[-1][0]
        _value(sheet, 1, start, section)
        if end > start:
            sheet.merge_cells(start_row=1, start_column=start, end_row=1, end_column=end)
        elif not columns[0][1][1]:
            sheet.merge_cells(start_row=1, start_column=start, end_row=2, end_column=end)
        for col, (_, channel) in columns:
            sheet.cell(1, col).style = "Заголовок"
            if channel:
                _value(sheet, 2, col, channel.replace("Оплата ", "Оплата\n", 1)).style = "Заголовок"
            sheet.column_dimensions[get_column_letter(col)].width = widths.get(section, 19)
    sheet.row_dimensions[1].height = 30
    sheet.row_dimensions[2].height = 38
    sheet.freeze_panes = "B4"
    sheet.sheet_properties.outlinePr.summaryBelow = False
    sheet.cell(3, meta[0] + 1, f"Итого количество ТС {len(vehicles)}").style = "ТС"
    sums = defaultdict(Decimal)
    number = 4
    for group in vehicles:
        for j, row in enumerate([group.total, *group.drivers]):
            if j:
                sheet.row_dimensions[number].outlineLevel = 1
            for i, v in enumerate(row):
                if v is None:
                    continue
                cell = _value(sheet, number, i + 1, v)
                if not j:
                    cell.style = "ТС"
                if i not in meta:
                    cell.number_format = MONEY
                    if not j:
                        sums[i] += Decimal(str(v))
            number += 1
    for i in money:
        if i in sums:
            cell = sheet.cell(3, i + 1, sums[i])
            cell.style = "ТС"
            cell.number_format = MONEY
    return sums


def _note(sheet, row, text):
    sheet.merge_cells(start_row=row, start_column=1, end_row=row, end_column=11)
    cell = sheet.cell(row, 1, text)
    cell.alignment = Alignment(vertical="center", wrap_text=True)
    sheet.row_dimensions[row].height = 28


def _element_balance(pairs, source_totals):
    """Суммы всех ТС в штатной выгрузке уже сверены с её контрольной строкой."""
    columns = {}
    for i, (section, channel) in enumerate(pairs):
        if section.casefold() == "баланс element":
            key = channel.casefold()
            if key in columns:
                raise ValueError(f"В разделе «Баланс Element» повторяется колонка «{channel}».")
            columns[key] = i
    if not columns:
        return None, "В отчёте по ТС отсутствует раздел «Баланс Element»."
    if "начислено" not in columns:
        return None, "В разделе «Баланс Element» отсутствует колонка «Начислено»."
    accrued = source_totals.get(columns["начислено"], Decimal(0))
    # За короткий период 1С может вывести только использованные каналы оплаты.
    paid = sum((source_totals.get(i, Decimal(0)) for channel, i in columns.items()
                if channel.startswith("оплата ")), Decimal(0))
    note = ("По всем ТС выгрузки за выбранный период. Сумма всех колонок «Оплата» "
            "раздела «Баланс Element» минус «Начислено».")
    return paid - accrued, note


def _penalty_adjustment(pairs, meta, vehicles, cancellations, divisions):
    if not cancellations:
        return Decimal(0), ""

    section_name = PAYMENT_SECTIONS["Пени"]
    channels = defaultdict(list)
    for i, (section, name) in enumerate(pairs):
        if section == section_name and name.startswith("Оплата "):
            channels[name.removeprefix("Оплата ").casefold()].append(i)
    payment_columns = [i for columns in channels.values() for i in columns]
    all_selected = []
    selected_by_vehicle = defaultdict(list)
    excluded_divisions = defaultdict(set)
    for group in vehicles:
        row = group.total
        vehicle = normalize_vehicle(row[meta[0]])
        if row[meta[4]] in divisions:
            all_selected.append(group)
            selected_by_vehicle[vehicle].append(group)
        else:
            excluded_divisions[vehicle].add(_label(row[meta[4]]).casefold())

    def payment_sum(rows, columns):
        return sum((Decimal(str(row[i] or 0)) for row in rows for i in columns), Decimal(0))

    deductions = defaultdict(Decimal)
    total = Decimal(0)
    for movement in cancellations:
        prefix = f"Касса, строка {movement.line}, «Отмена пени». "
        groups = selected_by_vehicle.get(movement.vehicle, ()) if movement.vehicle else all_selected
        columns = channels.get(movement.channel, ()) if movement.channel else payment_columns
        if not any(group.total[i] for group in groups for i in columns):
            continue
        if not movement.vehicle:
            return Decimal(0), prefix + "Не указано ТС."

        key = (movement.vehicle, movement.channel)
        limits = [(key, payment_sum((group.total for group in groups), columns))]
        outside = excluded_divisions.get(movement.vehicle)
        if outside:
            in_division = [group for group in groups
                           if _label(group.total[meta[4]]).casefold() == movement.division]
            if movement.division and movement.division in outside and not in_division:
                continue
            if not in_division or movement.division in outside:
                return Decimal(0), prefix + "ТС есть внутри и вне отбора. Требуется уточнить подразделение."
            groups = in_division
            if not any(group.total[i] for group in groups for i in columns):
                continue
            key = (*key, movement.division)
            limits.append((key, payment_sum((group.total for group in groups), columns)))

        if not movement.channel:
            return Decimal(0), prefix + "Требуется однозначный способ оплаты."
        if movement.driver:
            drivers = [row for group in groups for row in group.drivers
                       if _label(row[meta[5]]).casefold() == movement.driver]
            if not drivers:
                return Decimal(0), prefix + "Водитель не найден в детализации ТС."
            if not any(row[i] for row in drivers for i in columns):
                continue
            limits.append(((*key, movement.driver), payment_sum(drivers, columns)))

        for scope, available in limits:
            deductions[scope] += movement.amount
            if deductions[scope] > available:
                return Decimal(0), prefix + "Сумма отмен превышает оплаты ТС этим способом в сопоставленных строках."
        total += movement.amount
    return total, ""


def _deposit_section(pairs):
    names = {section for section, _ in pairs if section in ("Долг депозит", "Долг по депозиту")}
    if len(names) > 1:
        raise ValueError("В балансе присутствуют оба раздела депозита: «Долг депозит» и «Долг по депозиту».")
    return next(iter(names), "Долг депозит")


def _deposit_payments(pairs, vehicles, source):
    deposit_section = _deposit_section(pairs)
    channels = [i for i, (section, heading) in enumerate(pairs)
                if section == deposit_section and heading.casefold().startswith("оплата ")]
    if not channels:
        raise ValueError(f"{source}: в разделе «{deposit_section}» отсутствуют колонки оплат.")
    return sum((Decimal(str(vehicle.total[i] or 0)) for vehicle in vehicles for i in channels), Decimal(0))


def _summary(sheet, period_value, period_unit, pairs, sums, cash, rent, buyout, element,
             topup_fees, driver_payout, insurance_payout, penalty_adjustment, deposits, *, gamma):
    pending = []
    payment_sections = {**PAYMENT_SECTIONS, "Долг по депозиту": _deposit_section(pairs)}
    for col, name in enumerate(SUMMARY, 2):
        sheet.cell(1, col, name).style = "Заголовок"
        cell = sheet.cell(2, col)
        cell.number_format = MONEY
        if name == "Итог":
            span, required = ("B2:O2", 14) if col == 16 else ("Q2:U2", 5)
            cell.value = f'=IF(COUNT({span})={required},SUM({span}),"Требует сверки")'
            continue
        if name == "Компенсация" and cash.compensation is not None:
            cell.value = cash.compensation
            continue
        if name == "Выплаты водителям" and driver_payout is not None:
            cell.value = driver_payout
            continue
        if name == "Выплаты страховые" and insurance_payout is not None:
            cell.value = insurance_payout
            continue
        if name == "Комиссия за пополнения" and topup_fees is not None:
            cell.value = -topup_fees.payment_system
            continue
        if name == "Комиссия парка за пополнение" and topup_fees is not None:
            cell.value = topup_fees.park
            continue
        if name == "Баланс Element" and element[0] is not None:
            cell.value, note = element
            cell.comment = Comment(note, "Отчёт")
            continue
        if name == "Долг по депозиту" and deposits is not None:
            rent_deposit, buyout_deposit = deposits
            cell.value = rent_deposit + buyout_deposit
            rent_text = f"{rent_deposit:,.2f}".replace(",", " ").replace(".", ",")
            buyout_text = f"{buyout_deposit:,.2f}".replace(",", " ").replace(".", ",")
            breakdown = (f"Аренда Alpha — {rent_text} ₽. Выкуп Beta — {buyout_text} ₽. "
                         "Оплаты по депозиту за период по итоговым строкам ТС. "
                         "Листы детализации содержат исходные данные Alpha.")
            cell.comment = Comment(breakdown, "Отчёт")
            continue
        payments = {channel: sums.get(i, 0) for i, (section, channel) in enumerate(pairs)
                    if section == payment_sections.get(name) and channel.startswith("Оплата ")}
        excluded, reason = penalty_adjustment if name == "Пени" else (Decimal(0), "")
        if payments and not reason:
            total = sum(payments.values(), Decimal(0))
            if name == "Долг по депозиту":
                note = ("Оплаты по депозитам аренды, проката и выкупа из баланса Gamma." if gamma else
                        "Импорт одной базы. Сумма включает аренду и выкуп Alpha. "
                        "Для общего отчёта укажите выгрузку Beta.")
                cell.comment = Comment(note, "Отчёт")
            if name == "Прочее":
                total = (total - payments.get("Оплата ОСАГО", 0)).quantize(Decimal(1), rounding=ROUND_HALF_UP)
                detail_name = "Gamma Общ.А+В" if gamma else "Общ.А+В"
                cell.comment = Comment(f"Сумма оплат раздела «Прочее» с листа «{detail_name}» без канала "
                                       "«Оплата ОСАГО», округлённая до целого рубля.", "Отчёт")
            elif name == "Пени" and excluded:
                base_amount = f"{total:.2f}".replace(".", ",")
                excluded_amount = f"{excluded:.2f}".replace(".", ",")
                cell.comment = Comment(f"Оплаты раздела «Пени» по выбранным ТС — {base_amount} ₽. "
                                       f"Исключены операции «Отмена пени» на {excluded_amount} ₽.", "Отчёт")
                total -= excluded
            cell.value = total
        else:
            pending.append(name)
            cell.style = "Сверить"
            cell.number_format = MONEY
            if name == "Компенсация":
                reason = "В кассе есть расход по группе «Компенсация». Правило его включения требует сверки."
            if name == "Баланс Element":
                reason = element[1]
            if reason:
                reason += " "
            cell.comment = Comment(reason + f"Введите подтверждённое значение за {period_unit}, включая 0.", "Отчёт")
    _period_header(sheet, period_value)
    _note(sheet, 4, "Предварительный свод. Отбор по текущему подразделению ТС требует сверки с составом управленческого отчёта.")
    rent_names, buyout_names = ("Аренда, Прокат", "Выкуп") if gamma else (", ".join(RENT_UNITS), ", ".join(BUYOUT_UNITS))
    _note(sheet, 5, f"Аренда — {rent_names} ({len(rent)} строк ТС). Выкуп — {buyout_names} ({len(buyout)} строк ТС).")
    compensation_note = ("Компенсация взята из приходов одноимённой группы кассы с обратным знаком."
                         if cash.compensation is not None else
                         "В кассе есть расход по компенсации. Введите подтверждённую сумму в N2 после сверки.")
    _note(sheet, 6, "Статьи оплат суммируют каналы «Оплата» своего раздела по итоговым строкам ТС. " + compensation_note)
    _note(sheet, 7, "Жёлтые ячейки предназначены для ввода подтверждённых сумм вручную: " + ", ".join(pending) + ".")
    _element_cash(sheet, cash, header_row=12)


def _period_header(sheet, period_value):
    sheet.row_dimensions[1].height = 46
    for col in range(1, len(SUMMARY) + 2):
        sheet.column_dimensions[get_column_letter(col)].width = 20 if col > 1 else 24
    sheet.cell(1, 1, "Период").style = "Заголовок"
    period_cell = sheet.cell(2, 1, period_value)
    if isinstance(period_value, date):
        period_cell.number_format = "mm.yyyy"
    sheet.freeze_panes = "B3"


def _element_cash(sheet, cash, *, header_row):
    sheet.merge_cells(start_row=header_row - 1, start_column=12, end_row=header_row - 1, end_column=15)
    sheet.cell(header_row - 1, 12, "Движения кассы «Баланс Element» (справочно)").style = "Заголовок"
    labels = ("Операций", "Приход", "Расход", "Сальдо (приход − расход)")
    for i, label in enumerate(labels, 12):
        sheet.cell(header_row, i, label).style = "Заголовок"
    if cash is None:
        return
    values = (cash.element_count, cash.element_income, cash.element_expense, cash.element_income - cash.element_expense)
    for i, value in enumerate(values, 12):
        cell = sheet.cell(header_row + 1, i, value)
        if i > 12:
            cell.number_format = MONEY


RENT_NOTE = ("Сверка охватывает все подразделения. По общему обозначению ТС сложены все его строки "
             "баланса и движения кассы, возврат учтён один раз. Суммы оплат в своде взяты из баланса.")


def _rent_headers(sheet, header_row):
    headers = ("ТС", "Строк ТС в балансе", "Из них в отчёте", "Обозначений ТС в кассе",
               "Расход аренды", "Возврат сторно", "Расход минус сторно", "Начислено по балансу 1С",
               "Разница (баланс − касса)", "Результат")
    for col, value in enumerate(headers, 1):
        sheet.cell(header_row, col, value).style = "Заголовок"
    sheet.row_dimensions[header_row].height = 32


def _rent_table(sheet, pairs, meta, vehicles, cash, divisions, *, header_row):
    _rent_headers(sheet, header_row)
    charge_heading = ("Аренда", "Начислено")
    rent_charge = pairs.index(charge_heading) if charge_heading in pairs else None
    disputed = {normalize_vehicle(issue.vehicle) for issue in cash.rent_issues}
    by_label = defaultdict(list)
    for group in vehicles:
        by_label[normalize_vehicle(group.total[meta[0]])].append(group.total)
    movements = defaultdict(list)
    for label, movement in cash.rent_by_vehicle.items():
        movements[normalize_vehicle(label)].append(movement)
    counts = defaultdict(int)
    number = header_row + 1
    for label, entries in sorted(movements.items()):
        refunds = sum(e.reversals for e in entries)
        if not refunds:
            continue
        charges = sum(e.charges for e in entries)
        rows = by_label.get(label, []) if label else []
        selected = sum(row[meta[4]] in divisions for row in rows)
        accrued = None
        if rows and rent_charge is not None:
            accrued = sum((Decimal(str(row[rent_charge] or 0)) for row in rows), Decimal(0))
        net = charges - refunds
        # У проблемного ТС видны подтверждённые операции, но итог сверки неполон.
        delta = accrued - net if accrued is not None and label not in disputed else None
        if label in disputed:
            state = "Требует сверки"
        elif not label:
            state = "Нет ТС в кассе"
        elif not rows:
            state = "Нет ТС в балансе"
        elif rent_charge is None:
            state = "Нет начислений"
        elif delta:
            state = "Расхождение"
        else:
            state = "Совпадает"
        counts[state] += 1
        values = (label or "(без ТС)", len(rows), selected, len(entries), charges, refunds, net, accrued, delta, state)
        for col, v in enumerate(values, 1):
            if v is not None:
                cell = _value(sheet, number, col, v)
                if 5 <= col <= 9:
                    cell.number_format = MONEY
        number += 1
    return counts


def _reconciliation(sheet, pairs, meta, vehicles, cash, period_unit, divisions):
    if cash.rent_reconciliation_issue:
        raise ValueError(cash.rent_reconciliation_issue)
    counts = _rent_table(sheet, pairs, meta, vehicles, cash, divisions, header_row=12)
    refund_text = f"{cash.storno_amount:,.2f}".replace(",", " ").replace(".", ",")
    _note(sheet, 9, f"Все сторно аренды за {period_unit} — {cash.storno_count} проводок на {refund_text} ₽. "
          f"По группам ТС с возвратом совпало: {counts['Совпадает']}, расхождений: {counts['Расхождение']}, "
          f"без пары: {counts['Нет ТС в кассе'] + counts['Нет ТС в балансе']}.")
    _note(sheet, 10, RENT_NOTE)


def build_report(balances_path: Path, cash: CashSummary, month: date, output_path: Path) -> None:
    build_report_period(balances_path, cash, *month_bounds(month), output_path)


def _write_report_sheets(book, data, period, period_value, period_unit, *, gamma, beta_balances_path=None):
    pairs, meta, money, vehicles, source_totals = _read_balance(Path(data.balances_path))
    rent_divisions, buyout_divisions = (GAMMA_RENT, GAMMA_BUYOUT) if gamma else (RENT, BUYOUT)
    divisions = rent_divisions | buyout_divisions
    element = _element_balance(pairs, source_totals)
    penalty_adjustment = _penalty_adjustment(pairs, meta, vehicles, data.cash.penalty_cancellations, divisions)
    rent = [group for group in vehicles if group.total[meta[4]] in rent_divisions]
    buyout = [group for group in vehicles if group.total[meta[4]] in buyout_divisions]
    if not rent and not buyout:
        raise ValueError("В штатной выгрузке нет строк ТС по подразделениям отчёта: " + ", ".join(sorted(divisions)))
    deposits = None
    if beta_balances_path is not None:
        try:
            beta_pairs, beta_meta, _, beta_vehicles, _ = _read_balance(Path(beta_balances_path), beta_deposit=True)
            beta_buyout = [vehicle for vehicle in beta_vehicles if vehicle.total[beta_meta[4]] in BUYOUT]
            if not beta_buyout:
                raise ValueError("В балансе нет подразделений выкупа: " + ", ".join(sorted(BUYOUT)) + ".")
            buyout_deposit = _deposit_payments(beta_pairs, beta_buyout, "Баланс по ТС")
        except ValueError as exc:
            raise ValueError(f"Beta. {exc}") from exc
        deposits = _deposit_payments(pairs, rent, "Alpha"), buyout_deposit
    rent_title = "Gamma Аренда" if gamma else f"Аренда {period}"
    buyout_title = "Gamma Выкуп" if gamma else f"Выкуп {period}"
    _detail(book.create_sheet(rent_title), pairs, meta, money, rent)
    _detail(book.create_sheet(buyout_title), pairs, meta, money, buyout)
    combined = book.create_sheet("Gamma Общ.А+В" if gamma else "Общ.А+В")
    totals = _detail(combined, pairs, meta, money, rent + buyout)
    summary = book.create_sheet("Свод Gamma" if gamma else "Лист1")
    _summary(summary, period_value, period_unit, pairs, totals, data.cash, rent, buyout, element, data.topup_fees,
             data.driver_payout, data.insurance_payout, penalty_adjustment, deposits, gamma=gamma)
    _reconciliation(summary, pairs, meta, vehicles, data.cash, period_unit, divisions)
    return summary


def _period_fields(first, last):
    validate_period(first, last)
    if (first, last) == month_bounds(first):
        return f"{MONTHS[first.month - 1]}.{first.year}", first, "месяц"
    period = f"{first:%d.%m.%Y}–{last:%d.%m.%Y}"
    return period, period, "период"


def build_report_period(balances_path: Path, cash: CashSummary, first: date, last: date, output_path: Path,
                        *, topup_fees: TopupFees | None = None, driver_payout: Decimal | None = None,
                        insurance_payout: Decimal | None = None, beta_balances_path: Path | None = None,
                        gamma_data: ReportData | None = None) -> None:
    """Записать отдельные своды и детализацию каждой базы после проверки исходников."""
    period, period_value, period_unit = _period_fields(first, last)
    book = Workbook()
    try:
        _styles(book)
        book.remove(book.active)
        alpha = ReportData(balances_path, cash, topup_fees, driver_payout, insurance_payout)
        summary = _write_report_sheets(book, alpha, period, period_value, period_unit, gamma=False,
                                       beta_balances_path=beta_balances_path)
        if gamma_data is not None:
            try:
                _write_report_sheets(book, gamma_data, period, period_value, period_unit, gamma=True)
            except (OSError, ValueError, BadZipFile) as exc:
                raise ValueError(f"Gamma. {exc}") from exc
        book.active = summary
        book.save(output_path)
    finally:
        book.close()

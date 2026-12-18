"""Учёт первичных проводок штатной выгрузки «Движение по кассе»."""

import calendar
import re
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook


@dataclass
class RentMovement:
    charges: Decimal = Decimal(0)
    reversals: Decimal = Decimal(0)


@dataclass(frozen=True)
class RentIssue:
    line: int
    day: date
    vehicle: str
    amount: Decimal
    reason: str

    @property
    def message(self) -> str:
        return f"Касса, строка {self.line}: {self.reason}, требуется сверка"


@dataclass(frozen=True)
class PenaltyCancellation:
    line: int
    vehicle: str
    channel: str
    amount: Decimal
    division: str = ""
    driver: str = ""


@dataclass
class CashSummary:
    compensation: Decimal | None
    storno_count: int
    storno_amount: Decimal
    rent_by_vehicle: dict[str, RentMovement]
    element_income: Decimal = Decimal(0)
    element_expense: Decimal = Decimal(0)
    element_count: int = 0
    penalty_cancellations: list[PenaltyCancellation] = field(default_factory=list)
    rent_issues: list[RentIssue] = field(default_factory=list)

    @property
    def rent_reconciliation_issue(self) -> str | None:
        """Первая ошибка для сценариев, требующих полной сверки."""
        return self.rent_issues[0].message if self.rent_issues else None


_HEADERS = (
    "Дата операции", "Раздел баланса", "Группа", "Приход", "Расход", "ТС", "Описание",
)
_PRICE = re.compile(r"[+-]?(?:[0-9]+|[0-9]{1,3}(?:[ \u00a0\u202f][0-9]{3})+)(?:[,.][0-9]{1,2})?")
_VEHICLE_SUFFIX = re.compile(r"\s+-\s+[0-9]+$")
_PENALTY_CANCELLATION = re.compile(
    r"""(?:^\s*|\b(?:основание|причина)\s*:\s*)[«"„“'—–-]*\s*отмена\s+пени\b""", re.IGNORECASE
)


def _label(value: object) -> str:
    return "" if value is None else str(value).strip()


def normalize_vehicle(value: object) -> str:
    """Ключ групповой сверки с балансом. Касса хранит исходные обозначения."""
    return _VEHICLE_SUFFIX.sub("", _label(value)).strip().upper()


def parse_cash_date(value: object, line: int) -> date:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    text = _label(value)
    for fmt in ("%d.%m.%Y", "%Y-%m-%d", "%d.%m.%Y %H:%M:%S"):
        try:
            return datetime.strptime(text, fmt).date()
        except ValueError:
            continue
    raise ValueError(f"Касса, строка {line}: некорректная дата операции.")


def _amount(value: object, column: str, line: int) -> Decimal:
    if value is None or isinstance(value, str) and not value.strip():
        return Decimal(0)
    if isinstance(value, (int, float, Decimal)) and not isinstance(value, bool):
        result = Decimal(str(value))
    elif isinstance(value, str) and _PRICE.fullmatch(value.strip()):
        result = Decimal("".join(value.split()).replace(",", "."))
    else:
        raise ValueError(f"Касса, строка {line}: некорректная сумма в колонке «{column}»")
    if not result.is_finite() or result < 0:
        raise ValueError(f"Касса, строка {line}: недопустимая сумма в колонке «{column}»")
    return result


def month_bounds(day: date) -> tuple[date, date]:
    last_day = calendar.monthrange(day.year, day.month)[1]
    return day.replace(day=1), day.replace(day=last_day)


def validate_period(first: date, last: date) -> None:
    if first > last:
        raise ValueError("Начало периода позже окончания.")


def read_cash(path: Path, month: date) -> CashSummary:
    return read_cash_period(path, *month_bounds(month))


def read_cash_period(path: Path, first: date, last: date, *, require_rent_reconciliation: bool = True) -> CashSummary:
    """Читает движения за период включительно. Компенсация равна приходу с обратным знаком.

    При наличии расхода по компенсации для суммы требуется ручная сверка.

    В аренде расход является начислением, приход с пометкой «сторно» — возвратом.
    Для других направлений проводок аренды требуется уточнение правила учёта.
    Если сверка необязательна, неоднозначное движение не классифицируется.
    Каждая спорная операция сохраняется отдельно. Дата и суммы проверяются для каждой строки.
    """
    validate_period(first, last)
    summary = CashSummary(Decimal(0), 0, Decimal(0), {})
    with Path(path).open("rb") as stream:
        workbook = load_workbook(stream, read_only=True, data_only=False)
        try:
            # Excel-файл штатной команды — одна таблица движений.
            if len(workbook.worksheets) != 1:
                raise ValueError("Касса: ожидается один лист с движениями")
            sheet = workbook.worksheets[0]
            sheet.reset_dimensions()
            rows = sheet.values
            header = [_label(v) for v in next(rows, ())]
            invalid = [name for name in _HEADERS if header.count(name) != 1]
            if invalid:
                raise ValueError("Касса: отсутствуют или повторяются колонки " + ", ".join(invalid))
            indices = [header.index(name) for name in _HEADERS]
            penalty_columns = [header.index(name) if header.count(name) == 1 else None
                               for name in ("Способ оплаты", "Подразделение", "Водитель")]
            seen_operation = False
            for line, row in enumerate(rows, 2):
                if all(value is None or value == "" for value in row):
                    continue
                when, section, group, income, expense, vehicle, description = (
                    row[i] if i < len(row) else None for i in indices
                )
                operation_date = parse_cash_date(when, line)
                if not first <= operation_date <= last:
                    raise ValueError(f"Касса, строка {line}: дата {operation_date:%d.%m.%Y} "
                                     f"вне периода {first:%d.%m.%Y} – {last:%d.%m.%Y}")
                if not (_label(income) or _label(expense)):
                    raise ValueError(f"Касса, строка {line}: пустые приход и расход")
                incoming = _amount(income, "Приход", line)
                outgoing = _amount(expense, "Расход", line)
                if incoming and outgoing:
                    raise ValueError(f"Касса, строка {line}: одновременно указаны приход и расход")
                seen_operation = True
                section_name = _label(section).casefold()
                group_name = _label(group).casefold()
                # Одноимённая группа «Пени» содержит начисления и их сторно.
                if (section_name == "пени" and group_name != "пени" and incoming
                        and _PENALTY_CANCELLATION.search(_label(description))):
                    channel, division, driver = (" ".join(_label(row[i]).split()).casefold()
                                                 if i is not None and i < len(row) else ""
                                                 for i in penalty_columns)
                    summary.penalty_cancellations.append(
                        PenaltyCancellation(line, normalize_vehicle(vehicle), channel, incoming, division, driver)
                    )
                if section_name == "баланс element":
                    summary.element_income += incoming
                    summary.element_expense += outgoing
                    summary.element_count += 1
                if group_name == "компенсация":
                    if outgoing:
                        summary.compensation = None
                    elif summary.compensation is not None:
                        summary.compensation -= incoming
                if (section_name, group_name) != ("аренда", "аренда автомобиля"):
                    continue
                reversal = "сторно" in _label(description).casefold()
                if (reversal and outgoing) or (not reversal and incoming):
                    reason = "сторно аренды проведено расходом" if reversal else "приход аренды без пометки «сторно»"
                    issue = RentIssue(line, operation_date, _label(vehicle), incoming or outgoing, reason)
                    if require_rent_reconciliation:
                        raise ValueError(issue.message)
                    summary.rent_issues.append(issue)
                    continue
                key = _label(vehicle)
                if key not in summary.rent_by_vehicle:
                    summary.rent_by_vehicle[key] = RentMovement()
                movement = summary.rent_by_vehicle[key]
                if reversal:
                    movement.reversals += incoming
                    summary.storno_count += 1
                    summary.storno_amount += incoming
                else:
                    movement.charges += outgoing
            if not seen_operation:
                raise ValueError("Касса: нет движений для проверки периода")
        finally:
            workbook.close()
    return summary

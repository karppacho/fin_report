"""Суммы статей свода по отдельным базам и подразделениям."""

from __future__ import annotations

from collections import defaultdict
from dataclasses import dataclass
from datetime import date
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path
from typing import TYPE_CHECKING
from zipfile import BadZipFile

from cash_movements import validate_period
from financial_report import (
    BUYOUT,
    GAMMA_BUYOUT,
    GAMMA_RENT,
    PAYMENT_SECTIONS,
    RENT,
    ReportData,
    Vehicle,
    _deposit_section,
    _element_balance,
    _penalty_adjustment,
    _read_balance,
)

if TYPE_CHECKING:
    from cash_movements import CashSummary
    from topups import TopupFees


# В сохранённых выгрузках Beta встречаются название фактического подразделения
# «Аренда» и названия из прежнего формата выгрузки.
BETA_RENT = RENT | {"Аренда"}

PAYMENT_ARTICLES = {
    "B": "Аренда", "C": "Выкуп", "D": "Долг по депозиту", "E": "Долг повреждения",
    "F": "Накопления", "G": "ОСАГО", "H": "ОСГОП", "I": "Пени", "J": "Прочее",
    "K": "Рассрочка долга", "L": "Штрафы",
}
SECTION_ALIASES = {
    "Долг повреждения": "Долг по повреждениям",
    "Штрафы": "Долг по штрафам",
}
PAYOUT_PARK_HEADINGS = {"Комиссия парка с выплат", "Комиссия парка с выплат водителям"}

AmountRow = dict[str, Decimal | str | None]
ReportAmounts = dict[str, AmountRow]


@dataclass(frozen=True)
class CompanyDetail:
    pairs: list[tuple[str, str]]
    meta: list[int]
    money: list[int]
    vehicles: list[Vehicle]
    rent: list[Vehicle]
    buyout: list[Vehicle]
    divisions: set[str]
    cash: CashSummary | None


def _article_columns(pairs):
    sections = defaultdict(dict)
    for column, (section, heading) in enumerate(pairs):
        if heading.casefold().startswith("оплата "):
            sections[section][heading] = column

    payment_sections = {**PAYMENT_SECTIONS, "Долг по депозиту": _deposit_section(pairs)}
    for name, alias in SECTION_ALIASES.items():
        section = payment_sections[name]
        if alias in sections:
            if section in sections:
                raise ValueError(f"В балансе присутствуют оба раздела с оплатой: «{section}» и «{alias}».")
            payment_sections[name] = alias
    return {article: sections.get(payment_sections[name], {}) for article, name in PAYMENT_ARTICLES.items()}


def _vehicle_totals(vehicles, columns):
    totals = defaultdict(Decimal)
    for vehicle in vehicles:
        for column in columns:
            value = vehicle.total[column]
            if value is not None:
                totals[column] += Decimal(str(value))
    return totals


def _deposit_balance(balance, rent_divisions, buyout_divisions) -> AmountRow:
    pairs, meta, _, vehicles, _ = balance
    heading = (_deposit_section(pairs), "Остаток")
    if heading not in pairs:
        return {}
    column = pairs.index(heading)
    by_division = defaultdict(Decimal)
    for vehicle in vehicles:
        if (value := vehicle.total[column]) is not None:
            by_division[vehicle.total[meta[4]]] += Decimal(str(value))
    rent = sum((by_division[division] for division in rent_divisions), Decimal(0))
    buyout = sum((by_division[division] for division in buyout_divisions), Decimal(0))
    return {"rent": rent, "buyout": buyout, "total": rent + buyout}


def _articles(columns, pairs, selected_totals, element_totals, *, penalty, misc_precision):
    amounts = {
        article: sum((selected_totals[column] for column in channels.values()), Decimal(0)) if channels else None
        for article, channels in columns.items()
    }
    if amounts["J"] is not None:
        osago = columns["J"].get("Оплата ОСАГО")
        misc_without_osago = amounts["J"] - selected_totals.get(osago, Decimal(0))
        amounts["J"] = misc_without_osago.quantize(misc_precision, rounding=ROUND_HALF_UP)
    if penalty is None:
        # Отдельная выгрузка баланса не подтверждает, какие оплаты нужно исключить по кассе.
        amounts["I"] = None
    elif amounts["I"] is not None:
        excluded, reason = penalty
        amounts["I"] = None if reason else amounts["I"] - excluded

    park_columns = [column for column, (section, heading) in enumerate(pairs)
                    if section in PAYOUT_PARK_HEADINGS and not heading]
    if len(park_columns) > 1:
        raise ValueError("В балансе указано несколько колонок комиссии парка с выплат водителям.")
    amounts.update(M=None, N=None, O=_element_balance(pairs, element_totals)[0], Q=None, R=None, S=None, T=None,
                   U=None, W=selected_totals[park_columns[0]] if park_columns else None)
    return amounts


def _base_rows(balance, rent_divisions, buyout_divisions, *, cash=None, split=False, beta=False,
               misc_precision=Decimal("0.01")):
    pairs, meta, money, vehicles, source_totals = balance
    cancellations = cash.penalty_cancellations if cash is not None else None
    divisions = rent_divisions | buyout_divisions
    rent = [vehicle for vehicle in vehicles if vehicle.total[meta[4]] in rent_divisions]
    buyout = [vehicle for vehicle in vehicles if vehicle.total[meta[4]] in buyout_divisions]
    if beta and not buyout:
        raise ValueError("В балансе нет подразделений выкупа: " + ", ".join(sorted(BUYOUT)) + ".")
    if not rent and not buyout:
        raise ValueError("В штатной выгрузке нет строк ТС по подразделениям отчёта: " + ", ".join(sorted(divisions)))

    columns = _article_columns(pairs)
    if beta and not columns["D"]:
        raise ValueError(f"В разделе «{_deposit_section(pairs)}» отсутствуют колонки оплат.")

    breakdown = {}
    if split:
        groups = (("rent", rent_divisions, rent), ("buyout", buyout_divisions, buyout))
        for name, group, group_vehicles in groups:
            totals = _vehicle_totals(group_vehicles, money)
            penalty = None if cancellations is None else _penalty_adjustment(pairs, meta, vehicles, cancellations, group)
            breakdown[name] = _articles(columns, pairs, totals, totals, penalty=penalty, misc_precision=misc_precision)

    selected_totals = _vehicle_totals(rent + buyout, money)
    penalty = None if cancellations is None else _penalty_adjustment(pairs, meta, vehicles, cancellations, divisions)
    total = _articles(columns, pairs, selected_totals, source_totals, penalty=penalty, misc_precision=misc_precision)
    penalty_issue = None
    if cash is not None:
        total["N"] = cash.compensation
        if not columns["I"]:
            penalty_issue = "В разделе баланса «Пени» отсутствуют колонки оплат."
        elif penalty is not None and penalty[1]:
            penalty_issue = penalty[1]
    detail = CompanyDetail(pairs, meta, money, vehicles, rent, buyout, divisions, cash)
    return total, breakdown, penalty_issue, detail


def _add_payouts(total, topup_fees, driver_payout, insurance_payout):
    total.update(Q=driver_payout, T=insurance_payout)
    if topup_fees is not None:
        total.update(R=-topup_fees.payment_system, S=topup_fees.park)


def _alpha_compensation(detail: CompanyDetail, groups, total) -> AmountRow:
    pairs = detail.pairs
    heading = ("Баланс Element", "Оплата Компенсация")
    if heading not in pairs:
        source = "Движение по кассе · приходы группы «Компенсация» со знаком минус."
        if detail.cash is None:
            return {"source": source, "missing": "Для старого формата баланса нужна выгрузка кассы Alpha."}
        if total["N"] is None:
            return {"source": source, "missing": "В кассе есть расход по группе «Компенсация». Требуется сверка."}
        return {"source": source}

    column = pairs.index(heading)
    for name, selected in (("rent", detail.rent), ("buyout", detail.buyout)):
        groups[name]["N"] = -_vehicle_totals(selected, (column,))[column]
    total["N"] = groups["rent"]["N"] + groups["buyout"]["N"]
    return {"source": "Баланс взаиморасчётов по ТС · «Баланс Element», канал «Оплата Компенсация» со знаком минус."}


def beta_qiwi_departments(path: Path) -> tuple[str, ...]:
    """Вернуть точные названия подразделений аренды и выкупа в балансе Beta."""
    try:
        _, meta, _, vehicles, _ = _read_balance(Path(path), beta_deposit=True)
        divisions = {vehicle.total[meta[4]] for vehicle in vehicles} & (BETA_RENT | BUYOUT)
        if not divisions & BUYOUT:
            raise ValueError("В балансе нет подразделений выкупа: " + ", ".join(sorted(BUYOUT)) + ".")
        return tuple(sorted(divisions))
    except (OSError, ValueError, BadZipFile) as exc:
        raise ValueError(f"Beta. {exc}") from exc


def prepare_reports(
    alpha: ReportData | None,
    first: date,
    last: date,
    *,
    beta_balances_path: Path | None = None,
    beta_cash: CashSummary | None = None,
    beta_topup_fees: TopupFees | None = None,
    beta_driver_payout: Decimal | None = None,
    beta_insurance_payout: Decimal | None = None,
    gamma_data: ReportData | None = None,
    alpha_qiwi_split: tuple[Decimal, Decimal] | None = None,
    alpha_qiwi_split_issue: str | None = None,
) -> tuple[ReportAmounts, dict[str, CompanyDetail]]:
    """Вернуть суммы свода и проверенные строки для детализации каждой базы."""
    validate_period(first, last)
    details: dict[str, CompanyDetail] = {}
    report: ReportAmounts = {"beta_total": {}, "gamma_total": {}, "beta_rent": {}, "beta_buyout": {}}
    if alpha is not None:
        alpha_balance = _read_balance(Path(alpha.balances_path))
        alpha_total, alpha_groups, alpha_penalty_issue, alpha_detail = _base_rows(
            alpha_balance, RENT, BUYOUT, cash=alpha.cash, split=True, misc_precision=Decimal(1)
        )
        details["Alpha"] = alpha_detail
        compensation = _alpha_compensation(alpha_detail, alpha_groups, alpha_total)
        _add_payouts(alpha_total, alpha.topup_fees, alpha.driver_payout, alpha.insurance_payout)
        report.update(alpha_rent=alpha_groups["rent"], alpha_buyout=alpha_groups["buyout"],
                      alpha_total=alpha_total, alpha_compensation=compensation,
                      alpha_deposit_balance=_deposit_balance(alpha_balance, RENT, BUYOUT))
        if alpha_penalty_issue:
            report["alpha_source_issues"] = {"I": alpha_penalty_issue}
        if alpha_qiwi_split is not None:
            rent_payout, buyout_payout = alpha_qiwi_split
            if rent_payout + buyout_payout == alpha.driver_payout:
                alpha_groups["rent"]["Q"] = rent_payout
                alpha_groups["buyout"]["Q"] = buyout_payout
            else:
                alpha_qiwi_split_issue = "Выплаты аренды и выкупа в сумме не совпали с общим итогом QIWI."
        if alpha_qiwi_split_issue:
            report["alpha_qiwi_split_issue"] = {"reason": alpha_qiwi_split_issue}
    if beta_balances_path is not None:
        try:
            beta_balance = _read_balance(Path(beta_balances_path), beta_deposit=True)
            total, groups, penalty_issue, detail = _base_rows(
                beta_balance, BETA_RENT, BUYOUT, cash=beta_cash, split=True, beta=True
            )
            details["Beta"] = detail
            _add_payouts(total, beta_topup_fees, beta_driver_payout, beta_insurance_payout)
            report.update(beta_total=total, beta_rent=groups["rent"], beta_buyout=groups["buyout"])
            report["beta_deposit_balance"] = _deposit_balance(beta_balance, BETA_RENT, BUYOUT)
            issues = {}
            if penalty_issue:
                issues["I"] = penalty_issue
            if beta_cash is not None and beta_cash.compensation is None:
                issues["N"] = "В движениях кассы есть расход по группе «Компенсация». Требуется правило его учёта."
            if issues:
                report["beta_source_issues"] = issues
        except (OSError, ValueError, BadZipFile) as exc:
            raise ValueError(f"Beta. {exc}") from exc
    if gamma_data is not None:
        try:
            gamma_balance = _read_balance(Path(gamma_data.balances_path))
            total, _, penalty_issue, detail = _base_rows(
                gamma_balance, GAMMA_RENT, GAMMA_BUYOUT, cash=gamma_data.cash
            )
            details["Gamma"] = detail
            _add_payouts(total, gamma_data.topup_fees, gamma_data.driver_payout, gamma_data.insurance_payout)
            report["gamma_total"] = total
            report["gamma_deposit_balance"] = _deposit_balance(gamma_balance, GAMMA_RENT, GAMMA_BUYOUT)
            if penalty_issue:
                report["gamma_source_issues"] = {"I": penalty_issue}
        except (OSError, ValueError, BadZipFile) as exc:
            raise ValueError(f"Gamma. {exc}") from exc
    return report, details


def calculate_report_amounts(
    alpha: ReportData,
    first: date,
    last: date,
    *,
    beta_balances_path: Path | None = None,
    beta_cash: CashSummary | None = None,
    beta_topup_fees: TopupFees | None = None,
    beta_driver_payout: Decimal | None = None,
    beta_insurance_payout: Decimal | None = None,
    gamma_data: ReportData | None = None,
    alpha_qiwi_split: tuple[Decimal, Decimal] | None = None,
    alpha_qiwi_split_issue: str | None = None,
) -> ReportAmounts:
    """Вернуть суммы по буквам колонок свода и причины пропусков."""
    amounts, _ = prepare_reports(
        alpha, first, last,
        beta_balances_path=beta_balances_path,
        beta_cash=beta_cash,
        beta_topup_fees=beta_topup_fees,
        beta_driver_payout=beta_driver_payout,
        beta_insurance_payout=beta_insurance_payout,
        gamma_data=gamma_data,
        alpha_qiwi_split=alpha_qiwi_split,
        alpha_qiwi_split_issue=alpha_qiwi_split_issue,
    )
    return amounts

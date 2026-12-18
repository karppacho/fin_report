# /// script
# requires-python = ">=3.12"
# dependencies = ["openpyxl==3.1.5", "playwright==1.65.2"]
# ///
"""Сбор финансового отчёта по ТС из Alpha, Beta и Gamma."""

import argparse
import errno
import json
import os
import re
import subprocess
import sys
import time
from contextlib import contextmanager, suppress
from datetime import date, timedelta
from functools import partial
from pathlib import Path
from runpy import run_path
from tempfile import TemporaryDirectory
from threading import Event, Thread
from uuid import uuid4
from xml.etree.ElementTree import ParseError
from zipfile import BadZipFile

from playwright.sync_api import Error as BrowserError
from playwright.sync_api import sync_playwright

from cash_movements import month_bounds, validate_period
from download_folders import (claim_initial_download_folder, clear_obsolete_downloads, delegate_download_folder,
                              download_folder, note_local_browser)
from one_c_config import ALPHA_URL as ONE_C_URL, database_name
from report_companies import ALPHA, BETA, COMPANIES, GAMMA, selected_companies


FROZEN = getattr(sys, "frozen", False)
DEFAULT_OUTPUT = Path(sys.executable if FROZEN else __file__).resolve().parent
EXPORT_SOURCE = Path(__file__).resolve().with_name("one_c_exports.py")
HOST_PREFIX = "host-v8-"
RUN_MUTEX = r"Local\fin_report.monthly-export"
MISSING_REPORT_TAB = "В окне финансового отчёта откройте рабочую вкладку Alpha и повторите сбор."


def parse_month(value: str) -> date:
    if re.fullmatch(r"[0-9]{4}-(0[1-9]|1[0-2])", value):
        try:
            return date.fromisoformat(value + "-01")
        except ValueError:
            pass
    raise ValueError("Укажите месяц в формате ГГГГ-ММ, например 2026-10.")


def choose_month() -> date:
    previous = date.today().replace(day=1) - timedelta(days=1)
    default = previous.strftime("%Y-%m")
    while True:
        value = input(f"Месяц отчёта в формате ГГГГ-ММ [Enter — {default}]: ").strip()
        try:
            return parse_month(value or default)
        except ValueError as exc:
            print(exc)


def report_period_label(first: date, last: date) -> str:
    if (first, last) == month_bounds(first):
        return f"{first:%m.%Y}"
    if first == last:
        return f"{first:%d.%m.%Y}"
    return f"{first:%d.%m.%Y} — {last:%d.%m.%Y}"


def publish_reports(draft: Path, directory: Path, period: str) -> Path:
    """Публикует готовый комплект одним переименованием каталога."""
    stem = f"Финансовый отчёт по ТС {period} (на сверку)"
    index = 1
    while True:
        suffix = "" if index == 1 else f" ({index})"
        destination = directory / f"{stem}{suffix}"
        # Windows rename rejects existing names. On POSIX, the check also
        # preserves empty directories; racing publications are always nonempty.
        if not os.path.lexists(destination):
            try:
                return draft.rename(destination)
            except OSError as exc:
                if exc.errno not in (errno.EEXIST, errno.ENOTEMPTY):
                    raise
        index += 1


def generate(cash_path: Path, balances_path: Path, month: date, directory: Path) -> Path:
    return generate_period(cash_path, balances_path, *month_bounds(month), directory)


def _read_report_data(cash_path, balances_path, first, last, *, topups_path, qiwi_path, receipts_path,
                      departments, progress):
    from cash_movements import read_cash_period
    from financial_report import ReportData
    from payout_sources import QIWI_PAYOUT_COLUMN, read_driver_payout, read_insurance_payout
    from topups import read_topup_fees

    if progress and topups_path is not None:
        progress("Проверяю комиссии в отчёте по пополнениям…")
    fees = read_topup_fees(topups_path, first, last) if topups_path is not None else None
    if progress:
        progress("Проверяю движения по кассе за выбранный период…")
    # Оплаты берём из баланса. Спорные движения кассы выводим отдельно в сверке.
    cash = read_cash_period(cash_path, first, last, require_rent_reconciliation=False)
    driver = insurance = None
    if qiwi_path is not None:
        if progress:
            progress(f"Проверяю итог «{QIWI_PAYOUT_COLUMN}» в отчёте QIWI…")
        driver = read_driver_payout(qiwi_path, first, last, departments=departments)
    if receipts_path is not None:
        if progress:
            progress("Суммирую страховые выплаты по описанию приходных ордеров…")
        insurance = read_insurance_payout(receipts_path, first, last)
    return ReportData(balances_path, cash, fees, driver, insurance)


def _read_alpha_qiwi_split(qiwi_path, rent_path, buyout_path, first, last, sources, driver_payout, *, require_period):
    from payout_sources import QIWI_BUYOUT_DEPARTMENTS, QIWI_RENT_DEPARTMENTS, read_driver_payout

    if qiwi_path is None:
        return None, None
    if rent_path is None or buyout_path is None:
        return None, "Нет двух первичных выгрузок QIWI с раздельными отборами аренды и выкупа."
    try:
        used = {path.resolve() for path in sources}
        if len({rent_path.resolve(), buyout_path.resolve()} - used) != 2:
            return None, "Для аренды и выкупа нужны две отдельные первичные выгрузки QIWI."
        if read_driver_payout(qiwi_path, first, last, require_period=require_period) != driver_payout:
            return None, "Общий итог QIWI изменился при повторной проверке периода."
        rent = read_driver_payout(rent_path, first, last, departments=QIWI_RENT_DEPARTMENTS,
                                  require_period=require_period)
        buyout = read_driver_payout(buyout_path, first, last, departments=QIWI_BUYOUT_DEPARTMENTS,
                                    require_period=require_period)
    except ValueError as exc:
        return None, f"Разрез QIWI не подтверждён: {exc}"
    except (OSError, BadZipFile, ParseError, KeyError):
        return None, "Не удалось прочитать первичные выгрузки QIWI для разреза аренды и выкупа."
    return (rent, buyout), None


def generate_period(cash_path: Path | None, balances_path: Path | None, first: date, last: date, directory: Path,
                    *, topups_path: Path | None = None, qiwi_path: Path | None = None,
                    qiwi_rent_path: Path | None = None, qiwi_buyout_path: Path | None = None,
                    receipts_path: Path | None = None, beta_balances_path: Path | None = None,
                    beta_cash_path: Path | None = None, beta_topups_path: Path | None = None,
                    beta_qiwi_path: Path | None = None, beta_receipts_path: Path | None = None,
                    beta_source_issues=None, gamma_dir: Path | None = None, progress=None,
                    _qiwi_period_verified_in_form: bool = False) -> Path:
    """Сформировать отчёты из выгрузок и вернуть каталог готового комплекта."""
    from company_report import write_company_report
    from payout_sources import QIWI_DEPARTMENTS
    from report_amounts import prepare_reports

    validate_period(first, last)
    if (cash_path is None) != (balances_path is None) or (
        cash_path is None and any((topups_path, qiwi_path, receipts_path, qiwi_rent_path, qiwi_buyout_path))
    ):
        raise ValueError("Для отчёта Alpha нужны касса и баланс по ТС.")
    if cash_path is None and beta_balances_path is None and gamma_dir is None:
        raise ValueError("Выберите хотя бы одну базу для выгрузки.")
    beta_sources = (beta_cash_path, beta_topups_path, beta_qiwi_path, beta_receipts_path)
    if any(beta_sources) and beta_balances_path is None:
        raise ValueError("Для дополнительных выгрузок Beta нужен баланс по ТС той же базы.")
    sources = [p for p in (cash_path, balances_path, topups_path, qiwi_path, receipts_path,
                           beta_balances_path, *beta_sources) if p is not None]
    if gamma_dir is not None:
        sources.extend(gamma_dir / name for name in ("cash.xlsx", "balances.xlsx", "topups.xlsx", "qiwi.xlsx", "receipts.xlsx"))
    if len({path.resolve() for path in sources}) != len(sources):
        raise ValueError("Для каждой базы и каждого отчёта 1С нужна своя выгрузка.")
    for path in sources:
        if not path.is_file():
            raise ValueError(f"Файл выгрузки не найден: {path}")

    directory = directory.resolve()
    primary = qiwi_split = qiwi_split_issue = None
    if cash_path is not None:
        primary = _read_report_data(cash_path, balances_path, first, last, topups_path=topups_path,
                                    qiwi_path=qiwi_path, receipts_path=receipts_path,
                                    departments=QIWI_DEPARTMENTS, progress=progress)
        qiwi_split, qiwi_split_issue = _read_alpha_qiwi_split(
            qiwi_path, qiwi_rent_path, qiwi_buyout_path, first, last, sources, primary.driver_payout,
            require_period=not _qiwi_period_verified_in_form,
        )
    gamma_data = None
    if gamma_dir is not None:
        from payout_sources import GAMMA_QIWI_DEPARTMENTS
        try:
            gamma_data = _read_report_data(
                gamma_dir / "cash.xlsx", gamma_dir / "balances.xlsx", first, last,
                topups_path=gamma_dir / "topups.xlsx", qiwi_path=gamma_dir / "qiwi.xlsx",
                receipts_path=gamma_dir / "receipts.xlsx", departments=GAMMA_QIWI_DEPARTMENTS,
                progress=(lambda message: progress(f"Gamma. {message}")) if progress else None,
            )
        except (OSError, ValueError, BadZipFile) as exc:
            raise ValueError(f"Gamma. {exc}") from exc
    beta_kwargs = {}
    if beta_balances_path is not None and any(beta_sources):
        if progress:
            progress("Beta. Проверяю выгрузки за выбранный период…")
        from cash_movements import read_cash_period
        from payout_sources import read_driver_payout, read_insurance_payout
        from topups import read_topup_fees
        try:
            if beta_cash_path:
                beta_kwargs["beta_cash"] = read_cash_period(beta_cash_path, first, last,
                                                            require_rent_reconciliation=False)
            if beta_topups_path:
                beta_kwargs["beta_topup_fees"] = read_topup_fees(beta_topups_path, first, last)
            if beta_qiwi_path:
                from report_amounts import beta_qiwi_departments
                departments = beta_qiwi_departments(beta_balances_path)
                beta_kwargs["beta_driver_payout"] = read_driver_payout(beta_qiwi_path, first, last, departments=departments)
            if beta_receipts_path:
                beta_kwargs["beta_insurance_payout"] = read_insurance_payout(beta_receipts_path, first, last)
        except (OSError, ValueError, BadZipFile) as exc:
            raise ValueError(f"Beta. {exc}") from exc
    directory.mkdir(parents=True, exist_ok=True)
    period = report_period_label(first, last)
    with TemporaryDirectory(prefix=".сборка-", dir=directory) as staging:
        draft = Path(staging) / "комплект"
        draft.mkdir()
        if progress:
            progress("Проверяю баланс по ТС и формирую книги Excel…")
        amounts, details = prepare_reports(primary, first, last, beta_balances_path=beta_balances_path,
                                           gamma_data=gamma_data, alpha_qiwi_split=qiwi_split,
                                           alpha_qiwi_split_issue=qiwi_split_issue, **beta_kwargs)
        if beta_source_issues:
            amounts.setdefault("beta_source_issues", {}).update(beta_source_issues)
        for company, detail in details.items():
            output_path = draft / f"Финансовый отчёт по ТС {company} {period}.xlsx"
            write_company_report(output_path, first, last, company, amounts, detail)
        if progress:
            progress("Сохраняю готовые отчёты в выбранную папку…")
        result = publish_reports(draft, directory, period)
    for company, detail in details.items():
        cash = detail.cash
        if cash is not None:
            amount = f"{cash.storno_amount:,.2f}".replace(",", " ").replace(".", ",")
            print(f"Сторно аренды {company} за период: {cash.storno_count}. Сумма возвратов: {amount} руб. "
                  f"Спорных операций: {len(cash.rent_issues)}.", flush=True)
    return result


@contextmanager
def single_browser_run():
    """Два процесса не должны одновременно менять месяц в одной форме 1С."""
    import ctypes
    from ctypes import wintypes

    kernel = ctypes.WinDLL("kernel32", use_last_error=True)
    kernel.CreateMutexW.argtypes = (wintypes.LPVOID, wintypes.BOOL, wintypes.LPCWSTR)
    kernel.CreateMutexW.restype = wintypes.HANDLE
    kernel.CloseHandle.argtypes = (wintypes.HANDLE,)
    kernel.CloseHandle.restype = wintypes.BOOL
    ctypes.set_last_error(0)
    handle = kernel.CreateMutexW(None, False, RUN_MUTEX)
    error = ctypes.get_last_error()
    if not handle:
        raise ctypes.WinError(error)
    try:
        if error == 183:  # ERROR_ALREADY_EXISTS
            raise ValueError("Сбор в этом окне 1С уже запущен. Дождитесь сохранения файла.")
        yield
    finally:
        kernel.CloseHandle(handle)


def collect_month(month: date, directory: Path) -> Path:
    return collect_period(*month_bounds(month), directory)


def collected_beta_sources(downloads: Path) -> dict:
    """Проверить комплект текущего задания, включая причины пропусков в Beta."""
    manifest = downloads / "beta-source-status.json"
    if not manifest.is_file():
        raise ValueError("Beta. Сеанс не передал результат сбора дополнительных отчётов.")
    info = json.loads(manifest.read_text(encoding="utf-8-sig"))
    articles = {"topups": ("R", "S"), "qiwi": ("Q",), "receipts": ("T",)}
    if not isinstance(info, dict) or set(info) != set(articles):
        raise ValueError("Beta. Неполные сведения о выгрузках пополнений, QIWI и ПКО.")
    result: dict = {"beta_cash_path": downloads / "beta-cash.xlsx"}
    issues = {}
    for source, keys in articles.items():
        state = info[source]
        path = downloads / f"beta-{source}.xlsx"
        if isinstance(state, dict) and state.get("status") == "ready" and path.is_file():
            result[f"beta_{source}_path"] = path
        elif (isinstance(state, dict) and state.get("status") == "unverified" and not path.exists()
              and isinstance(state.get("reason"), str) and state["reason"].strip()):
            issues.update(dict.fromkeys(keys, state["reason"]))
        else:
            raise ValueError(f"Beta. Состояние выгрузки {source} не соответствует полученным файлам.")
    result["beta_source_issues"] = issues
    return result


def collect_period(first: date, last: date, directory: Path, *, progress=None, companies=COMPANIES) -> Path:
    """Выгрузить только выбранные базы и опубликовать их книги вместе."""
    validate_period(first, last)
    companies = selected_companies(companies)
    if os.name != "nt":
        raise ValueError("Для сбора через Chrome используйте Windows или передайте готовые выгрузки.")
    with single_browser_run(), staged_downloads() as downloads:
        # read_cash_period проверит дату каждой операции до публикации книги.
        (downloads / "validate-cash-at-build").touch()
        if BETA in companies:
            (downloads / "export-beta-cash").touch()
            (downloads / "export-beta-extras").touch()
        if ALPHA in companies:
            (downloads / "export-alpha-qiwi-split").touch()
        export_in_background(first, last, downloads, progress, companies=companies)

        cash = balances = None
        sources = {}
        if ALPHA in companies:
            cash, balances = downloads / "cash.xlsx", downloads / "balances.xlsx"
            sources.update(topups_path=downloads / "topups.xlsx", qiwi_path=downloads / "qiwi.xlsx",
                           receipts_path=downloads / "receipts.xlsx")
            split_directory = downloads / "alpha-qiwi-split"
            rent_path = split_directory / "rent" / "qiwi.xlsx"
            buyout_path = split_directory / "buyout" / "qiwi.xlsx"
            if rent_path.is_file() and buyout_path.is_file():
                # Для этих двух файлов даты уже проверены на форме текущего задания.
                sources.update(qiwi_rent_path=rent_path, qiwi_buyout_path=buyout_path,
                               _qiwi_period_verified_in_form=True)
        if BETA in companies:
            sources.update(beta_balances_path=downloads / "beta-balances.xlsx", **collected_beta_sources(downloads))
        if GAMMA in companies:
            sources["gamma_dir"] = downloads / "gamma"
        return generate_period(cash, balances, first, last, directory, progress=progress, **sources)


def browser_directory() -> Path:
    root = Path(os.environ["LOCALAPPDATA"]) / "fin_report"
    prefix = "standalone" if FROZEN else "background"
    directory = root / f"{prefix}-v6"
    # Старое окно выгружает все базы. Сохраняем его сеанс и используем отдельный
    # профиль, только если он уже создан или старый обработчик ещё работает.
    separate = root / f"{prefix}-v8"
    if separate.is_dir() or any(host_is_running(marker) for marker in directory.glob("host-v7-*.active")):
        directory = separate
    directory.mkdir(parents=True, exist_ok=True)
    return directory


@contextmanager
def staged_downloads():
    directory = browser_directory()
    clear_obsolete_downloads(directory, host_is_running)
    with download_folder(directory, host_is_running) as staging:
        yield staging


def launch_report_browser(playwright, *, headless, downloads):
    return playwright.chromium.launch_persistent_context(
        browser_directory() / "chrome-profile", channel="chromium" if FROZEN else "chrome",
        headless=headless, no_viewport=True, downloads_path=downloads, artifacts_dir=downloads,
        chromium_sandbox=True, accept_downloads=True,
        args=["--no-first-run", "--no-default-browser-check"],
    )


def report_page(context, previous=None, *, database_url=ONE_C_URL):
    from one_c_exports import matches_database

    pages = context.pages
    if previous is not None and previous in pages and matches_database(previous.url, database_url):
        return previous
    for page in pages:
        if matches_database(page.url, database_url):
            return page
    fresh_window = database_url == ONE_C_URL and previous is None and len(pages) == 1 and pages[0].url == "about:blank"
    page = None
    try:
        page = pages[0] if fresh_window else context.new_page()
        page.goto(database_url, wait_until="domcontentloaded", timeout=60_000)
    except BrowserError as exc:
        if page is not None and not fresh_window:
            with suppress(BrowserError):
                page.close()
        raise RuntimeError(f"Не удалось открыть базу {database_name(database_url)} в Chrome финансового отчёта.") from exc
    return page


def needs_login(page, *, database_url=ONE_C_URL, wait_for_user=False) -> bool:
    from one_c_exports import matches_database

    name = database_name(database_url)
    deadline = time.monotonic() + (900 if wait_for_user else 60)
    while time.monotonic() < deadline:
        if not matches_database(page.url, database_url):
            if database_url == ONE_C_URL:
                raise RuntimeError(MISSING_REPORT_TAB)
            raise RuntimeError(f"Рабочая вкладка {name} недоступна. Проверьте доступ к базе и повторите сбор.")
        frames = [frame for frame in page.frames if matches_database(frame.url, database_url)]
        login = any(frame.locator('input[type="password"]:visible, #authWindow:visible').count() for frame in frames)
        if login:
            if not wait_for_user:
                return True
        elif any(frame.locator("#themesCell:visible, #favsCell:visible, #openedCell:visible").count()
                 for frame in frames):
            return False
        page.wait_for_timeout(250)
    if wait_for_user:
        raise RuntimeError(f"За 15 минут вход в {name} не подтверждён. Войдите в базу и повторите сбор.")
    raise RuntimeError(f"База {name} не показала рабочее место или форму входа. Проверьте доступ к базе.")


def download_period(alpha, beta, gamma, period: tuple[date, date], staging):
    if FROZEN:
        from one_c_exports import export_beta_balance, export_gamma_period, export_period
    else:
        # Живой сеанс запуска из исходников перечитывает код при каждом задании.
        try:
            exports = run_path(str(EXPORT_SOURCE))
            export_period = exports["export_period"]
            export_beta_balance = exports["export_beta_balance"]
            export_gamma_period = exports["export_gamma_period"]
        except (OSError, SyntaxError, ImportError, KeyError) as exc:
            raise RuntimeError("Не удалось загрузить модуль выгрузки. Проверьте обновление бота и повторите сбор.") from exc
    if alpha is not None:
        cash, balances = export_period(alpha, *period, staging)
        cash.rename(staging / "cash.xlsx")
        balances.rename(staging / "balances.xlsx")
    if beta is not None:
        beta_balance = export_beta_balance(beta, *period, staging)
        beta_balance.rename(staging / "beta-balances.xlsx")
    if gamma is not None:
        gamma_directory = staging / "gamma"
        gamma_directory.mkdir()
        if (staging / "validate-cash-at-build").is_file():
            (gamma_directory / "validate-cash-at-build").touch()
        gamma_cash, gamma_balances = export_gamma_period(gamma, *period, gamma_directory)
        gamma_cash.rename(gamma_directory / "cash.xlsx")
        gamma_balances.rename(gamma_directory / "balances.xlsx")


def read_progress(staging):
    try:
        data = json.loads((staging / "progress.json").read_text(encoding="utf-8"))
    except (OSError, ValueError):
        return None
    message = data.get("message") if isinstance(data, dict) else None
    return message if isinstance(message, str) and message.strip() else None


@contextmanager
def watch_headless_progress(staging, progress):
    """В фоновом Chrome Playwright занимает текущий поток до конца выгрузки."""
    if progress is None:
        yield
        return
    stopped = Event()

    def watch():
        previous = None
        while not stopped.is_set():
            message = read_progress(staging)
            if message and message != previous:
                progress(message)
                previous = message
            stopped.wait(0.2)

    reader = Thread(target=watch, name="report-browser-progress")
    reader.start()
    try:
        yield
    finally:
        stopped.set()
        reader.join()


def open_job_pages(context, previous, *, companies=COMPANIES, try_all=False):
    from one_c_exports import BETA_URL, GAMMA_URL

    opened = {}
    failures = []
    urls = {ALPHA: ONE_C_URL, BETA: BETA_URL, GAMMA: GAMMA_URL}
    for company in selected_companies(companies):
        database_url = urls[company]
        try:
            page = report_page(context, previous.get(database_url), database_url=database_url)
        except (BrowserError, RuntimeError) as exc:
            if not try_all:
                raise
            failures.append(str(exc) if isinstance(exc, RuntimeError) else
                            f"Не удалось открыть базу {database_name(database_url)} в Chrome финансового отчёта.")
        else:
            opened[database_url] = previous[database_url] = page
    return opened, failures


def export_in_background(first, last, staging, progress=None, *, companies=COMPANIES):
    from one_c_exports import BETA_URL, GAMMA_URL

    period = first, last
    companies = selected_companies(companies)
    if progress:
        progress("Получаю выгрузки из 1С в фоне…")
    if request_existing_host(period, staging, progress, companies=companies):
        return
    directory = browser_directory()
    note_local_browser(directory, staging)
    with download_folder(directory, host_is_running, browser=True) as downloads, sync_playwright() as playwright:
        context = launch_report_browser(playwright, headless=True, downloads=downloads)
        try:
            tabs, _ = open_job_pages(context, {}, companies=companies)
            if not any(needs_login(page, database_url=database_url) for database_url, page in tabs.items()):
                with watch_headless_progress(staging, progress):
                    download_period(tabs.get(ONE_C_URL), tabs.get(BETA_URL), tabs.get(GAMMA_URL), period, staging)
                return
        finally:
            context.close()
    # Видимый Chrome нужен только для ручного входа.
    if progress:
        progress("1С запросила вход. Войдите в открывшемся окне Chrome.")
    start_browser_host(period, staging, progress=progress, companies=companies)


def write_signal(path, value):
    draft = path.with_suffix(".tmp")
    draft.write_text(json.dumps(value, ensure_ascii=False), encoding="utf-8")
    draft.replace(path)


def wait_result(staging, running, progress=None):
    status = staging / "result.json"
    last_message = None
    while True:
        if progress:
            message = read_progress(staging)
            if not message and last_message is None and (staging / "login-needed").is_file():
                message = "1С запросила вход. Войдите в окне Chrome финансового отчёта."
            if message and last_message != message:
                progress(message)
                last_message = message
        if status.is_file():
            break
        if not running() and not status.is_file():
            raise RuntimeError("Окно финансового отчёта 1С закрылось до завершения операции.")
        time.sleep(0.25)
    result = json.loads(status.read_text(encoding="utf-8"))
    if result["error"]:
        raise RuntimeError(result["error"])
    return result


def host_is_running(marker):
    import _winapi

    # Живой хозяин удерживает DELETE-доступ (O_TEMPORARY). Открытие без
    # FILE_SHARE_DELETE различает этот случай и обычную копию метки из резервной копии.
    share_read_write = 0x1 | 0x2
    try:
        handle = _winapi.CreateFile(str(marker), _winapi.GENERIC_READ, share_read_write, 0, _winapi.OPEN_EXISTING, 0, 0)
    except FileNotFoundError:
        return False
    except PermissionError as exc:
        if exc.winerror == 32:  # ERROR_SHARING_VIOLATION
            return True
        raise
    _winapi.CloseHandle(handle)
    return False


def active_host(directory, *, starting=None):
    for marker in directory.glob(HOST_PREFIX + "*.active"):
        if marker != starting and host_is_running(marker):
            if starting is not None:
                raise RuntimeError("Окно финансового отчёта уже запускается. Повторите сбор.")
            return marker
    for prefix in ("host-v7-", "host-v6-"):
        for marker in directory.glob(prefix + "*.active"):
            if host_is_running(marker):
                if starting is not None:
                    require_collection_host(marker)
                return marker
    # Проверяем блокировку только профиля текущей версии.
    lock = directory / "chrome-profile" / "lockfile"
    if not host_is_running(lock):
        return None
    raise RuntimeError("Профиль финансового бота занят процессом Chrome без доступного подключения к боту.")


def require_collection_host(marker):
    if marker.name.startswith("host-v7-"):
        raise RuntimeError("Окно 1С запущено прежней версией без выбора баз. Повторите сбор в новой программе.")
    if not marker.name.startswith(HOST_PREFIX):
        raise RuntimeError("Окно 1С запущено прежней версией без поддержки сбора из Gamma. "
                           "Закройте прежнее финансовое окно Chrome и снова запустите программу.")


def confirm_host_result(period, result, companies):
    if period is None:
        if result.get("gamma_tab_open") is not True:
            raise RuntimeError("Окно 1С запущено прежней версией без поддержки вкладки Gamma. "
                               "Закройте прежнее финансовое окно Chrome и снова запустите программу.")
    elif result.get("completed_companies") != list(companies):
        raise RuntimeError(f"Окно 1С не подтвердило выгрузку выбранных баз ({', '.join(companies)}). Повторите сбор.")


def request_existing_host(period, staging, progress=None, *, companies=COMPANIES):
    companies = selected_companies(companies)
    directory = browser_directory()
    marker = active_host(directory)
    if marker is None:
        return False
    if period is not None:
        require_collection_host(marker)
    job_name = marker.with_suffix(".json").name
    request = {"dates": [day.isoformat() for day in period], "companies": companies} if period else None
    delegate_download_folder(directory, staging, marker)
    write_signal(staging / job_name, request)
    result = wait_result(staging, lambda: host_is_running(marker), progress)
    confirm_host_result(period, result, companies)
    return True


def start_browser_host(period: tuple[date, date] | None, staging: Path, *, progress=None, companies=COMPANIES) -> None:
    """Открывает отдельное окно для входа и сохраняет сеанс между сборами."""
    companies = selected_companies(companies)
    args = [sys.executable]
    if not FROZEN:
        args.append(str(Path(__file__).resolve()))
    args += ["--host-dir", str(staging)]
    if period is None:
        args.append("--open-only")
    else:
        first, last = period
        args += ["--date-from", first.isoformat(), "--date-to", last.isoformat(), "--host-companies", *companies]
    # Окну браузера нужна своя распакованная копия, чтобы пережить закрытие GUI.
    environment = {**os.environ, "PYINSTALLER_RESET_ENVIRONMENT": "1"} if FROZEN else None
    child = subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                             stderr=subprocess.DEVNULL, creationflags=subprocess.CREATE_NO_WINDOW,
                             env=environment)
    print("Открываю Chrome финансового отчёта. При запросе войдите в 1С в этом окне.", flush=True)
    result = wait_result(staging, lambda: child.poll() is None, progress)
    confirm_host_result(period, result, companies)


def show_for_input(page):
    # Только для ручного запуска или интерактивного входа.
    session = page.context.new_cdp_session(page)
    try:
        window = session.send("Browser.getWindowForTarget")
        if window["bounds"].get("windowState") == "minimized":
            session.send("Browser.setWindowBounds", {"windowId": window["windowId"], "bounds": {"windowState": "normal"}})
    finally:
        session.detach()
    page.bring_to_front()


def run_window_job(context, pages, period, staging, *, companies=COMPANIES):
    from one_c_exports import BETA_URL, GAMMA_URL

    problem = None
    opened = {}
    try:
        companies = selected_companies(companies)
        opened, failures = open_job_pages(context, pages, companies=companies, try_all=period is None)
        if period is None:
            problem = " ".join(failures) or None
            if opened:
                show_for_input(next(iter(opened.values())))
        else:
            for database_url, page in opened.items():
                if needs_login(page, database_url=database_url):
                    (staging / "login-needed").touch()
                    try:
                        write_signal(staging / "progress.json", {
                            "message": f"Войдите в {database_name(database_url)} в окне Chrome финансового отчёта.",
                        })
                    except OSError:
                        pass  # Сообщение о входе остаётся доступно через login-needed.
                    show_for_input(page)
                    needs_login(page, database_url=database_url, wait_for_user=True)
            download_period(opened.get(ONE_C_URL), opened.get(BETA_URL), opened.get(GAMMA_URL), period, staging)
    except Exception as exc:
        reason = str(exc) or "Не удалось завершить работу с окном 1С."
        problem = f"{problem} {reason}" if problem else reason
    finally:
        try:
            write_signal(staging / "result.json", {
                "error": problem,
                "both_tabs_open": period is None and ONE_C_URL in opened and BETA_URL in opened,
                "gamma_tab_open": period is None and GAMMA_URL in opened,
                "completed_companies": companies if problem is None and period is not None else [],
            })
        except FileNotFoundError:
            pass  # Отправитель закрылся вместе с временной папкой этого задания.
    return problem


def serve_window(context, marker, pages):
    while context.pages:
        waiting_page = context.pages[0]
        try:
            waiting_page.wait_for_timeout(250)
        except BrowserError:
            if waiting_page.is_closed():
                continue
            raise
        for request in marker.parent.glob("run-*/" + marker.with_suffix(".json").name):
            staging = request.parent
            try:
                value = json.loads(request.read_text(encoding="utf-8"))
                request.unlink()
                if value is None:
                    dates = None
                    companies = COMPANIES
                else:
                    if (not isinstance(value, dict) or set(value) != {"dates", "companies"}
                            or not isinstance(value["dates"], list)):
                        raise ValueError("Некорректное задание на выгрузку баз.")
                    companies = selected_companies(value["companies"])
                    first, last = map(date.fromisoformat, value["dates"])
                    validate_period(first, last)
                    dates = first, last
                run_window_job(context, pages, dates, staging, companies=companies)
            except FileNotFoundError:
                continue
            except (BrowserError, RuntimeError, ValueError, TypeError, OSError) as exc:
                try:
                    request.unlink(missing_ok=True)
                    write_signal(staging / "result.json", {"error": str(exc)})
                except OSError:
                    continue


def host_browser(period: tuple[date, date] | None, staging: Path, *, companies=COMPANIES) -> int:
    """Обслуживает своё окно через Playwright до его закрытия пользователем."""
    directory = browser_directory()
    marker = directory / f"{HOST_PREFIX}{uuid4().hex}.active"
    owner = None
    problem = None
    initial_job_reported = False
    try:
        with claim_initial_download_folder(directory, staging) as claimed:
            if not claimed:
                return 1
            # Windows удаляет эту метку и при аварийном завершении процесса.
            owner = os.open(marker, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
            delegate_download_folder(directory, staging, marker)
        active_host(directory, starting=marker)
        with download_folder(directory, host_is_running, browser=True) as downloads, sync_playwright() as playwright:
            context = launch_report_browser(playwright, headless=False, downloads=downloads)
            try:
                pages = {}
                problem = run_window_job(context, pages, period, staging, companies=companies)
                initial_job_reported = True
                serve_window(context, marker, pages)
            finally:
                context.close()
        return int(problem is not None)
    except Exception as exc:
        if initial_job_reported:
            return int(problem is not None)
        if isinstance(exc, BrowserError):
            if (staging / "result.json").is_file() or not staging.is_dir():
                return 0
            problem = "Не удалось открыть рабочую базу в профиле Chrome финансового отчёта."
        else:
            problem = str(exc)
        if owner is not None and staging.is_dir():
            write_signal(staging / "result.json", {"error": problem})
        return 1
    finally:
        if owner is not None:
            os.close(owner)


def open_report_tabs() -> None:
    if os.name != "nt":
        raise ValueError("Отдельное окно 1С открывается на Windows.")
    with single_browser_run(), staged_downloads() as staging:
        if not request_existing_host(None, staging):
            start_browser_host(None, staging)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--month", metavar="ГГГГ-ММ", help="месяц отчёта")
    parser.add_argument("--date-from", type=date.fromisoformat, metavar="ГГГГ-ММ-ДД", help="начало периода")
    parser.add_argument("--date-to", type=date.fromisoformat, metavar="ГГГГ-ММ-ДД", help="окончание периода включительно")
    parser.add_argument("--gui", action="store_true", help="показать окно выбора дат")
    parser.add_argument("--cash", type=Path, help="готовая выгрузка «Движение по кассе»")
    parser.add_argument("--balances", type=Path, help="готовая выгрузка «Отчет по разделам баланса по ТС»")
    parser.add_argument("--beta-balances", type=Path, help="баланс по ТС из Beta за тот же период")
    parser.add_argument("--beta-cash", type=Path, help="касса Beta за выбранные даты")
    parser.add_argument("--beta-topups", type=Path, help="отчёт по пополнениям Beta")
    parser.add_argument("--beta-qiwi", type=Path, help="выплаты водителям Beta через QIWI")
    parser.add_argument("--beta-receipts", type=Path, help="приходные кассовые ордера Beta")
    parser.add_argument("--gamma-dir", type=Path, help="папка пяти выгрузок Gamma для отдельного свода за те же даты")
    parser.add_argument("--topups", type=Path, help="готовая выгрузка «Отчет по пополнениям (Основной)»")
    parser.add_argument("--qiwi", type=Path, help="готовый отчёт по выплатам через QIWI в XLSX")
    parser.add_argument("--qiwi-rent", type=Path, help="отдельная выгрузка QIWI по аренде Alpha")
    parser.add_argument("--qiwi-buyout", type=Path, help="отдельная выгрузка QIWI по выкупу Alpha")
    parser.add_argument("--receipts", type=Path, help="список приходных кассовых ордеров в XLSX")
    parser.add_argument("--output-dir", type=Path, default=DEFAULT_OUTPUT, help="папка отчётов")
    parser.add_argument("--open-only", action="store_true", help="открыть вкладки Alpha, Beta и Gamma для входа")
    parser.add_argument("--host-dir", type=Path, help=argparse.SUPPRESS)
    parser.add_argument("--host-companies", nargs="+", choices=COMPANIES, help=argparse.SUPPRESS)
    args = parser.parse_args(argv)
    if args.host_companies and (not args.host_dir or not args.date_from):
        parser.error("Список баз окна 1С требует папку задания и период.")
    if bool(args.cash) != bool(args.balances):
        parser.error("Передайте оба файла: --cash и --balances.")
    if (args.qiwi_rent or args.qiwi_buyout) and not (args.qiwi and args.qiwi_rent and args.qiwi_buyout):
        parser.error("Для разреза выплат Alpha передайте вместе --qiwi, --qiwi-rent и --qiwi-buyout.")
    if any((args.beta_cash, args.beta_topups, args.beta_qiwi, args.beta_receipts)) and not args.beta_balances:
        parser.error("Для дополнительных выгрузок Beta передайте также --beta-balances.")
    if (args.topups or args.qiwi or args.receipts or args.beta_balances or args.gamma_dir) and not args.cash:
        parser.error("Для импорта дополнительных выгрузок передайте также --cash и --balances.")
    if bool(args.date_from) != bool(args.date_to):
        parser.error("Укажите обе даты: --date-from и --date-to.")
    if args.month and args.date_from:
        parser.error("Выберите один способ задания периода: --month или две даты.")
    if args.open_only and (args.month or args.date_from or args.cash):
        parser.error("Для --open-only период и выгрузки не нужны.")
    if args.gui and (args.open_only or args.month or args.date_from or args.cash or args.host_dir):
        parser.error("В режиме --gui период выбирается в окне.")
    try:
        if args.gui:
            from report_ui import run

            return run(args.output_dir)
        period = None
        if args.date_from:
            validate_period(args.date_from, args.date_to)
            period = args.date_from, args.date_to
        elif args.month:
            period = month_bounds(parse_month(args.month))
        if args.host_dir is not None:
            if period is not None and not args.host_companies:
                parser.error("В задании 1С отсутствует список баз.")
            return host_browser(period, args.host_dir, companies=selected_companies(args.host_companies or COMPANIES))
        if args.open_only:
            open_report_tabs()
            return 0
        if period is None:
            period = month_bounds(choose_month())
        progress = partial(print, flush=True)
        if args.cash:
            print(f"По ТС используется предоставленная выгрузка за {period[0]:%d.%m.%Y} — {period[1]:%d.%m.%Y}. "
                  "В ней 1С не печатает даты периода.", flush=True)
            result = generate_period(args.cash, args.balances, *period, args.output_dir,
                                     topups_path=args.topups, qiwi_path=args.qiwi,
                                     qiwi_rent_path=args.qiwi_rent, qiwi_buyout_path=args.qiwi_buyout,
                                     receipts_path=args.receipts, beta_balances_path=args.beta_balances,
                                     beta_cash_path=args.beta_cash, beta_topups_path=args.beta_topups,
                                     beta_qiwi_path=args.beta_qiwi, beta_receipts_path=args.beta_receipts,
                                     gamma_dir=args.gamma_dir, progress=progress)
        else:
            result = collect_period(*period, args.output_dir, progress=progress)
        print(f"Комплект отчётов сохранён в папку {result}", flush=True)
        for path in sorted(result.glob("*.xlsx")):
            print(path, flush=True)
        return 0
    except (KeyboardInterrupt, EOFError):
        print("Сбор отменён.", file=sys.stderr)
    except (OSError, ValueError, RuntimeError, BadZipFile) as exc:
        print(f"Сбор прерван. {exc}", file=sys.stderr)
    except BrowserError as exc:
        message = str(exc).splitlines()[0]
        print(f"Не удалось завершить работу с окном 1С. {message}", file=sys.stderr)
    return 1


if __name__ == "__main__":
    if FROZEN:
        # Драйвер Playwright читает этот параметр при запуске своего процесса.
        os.environ["PLAYWRIGHT_BROWSERS_PATH"] = "0"
    raise SystemExit(main(["--gui"] if FROZEN and len(sys.argv) == 1 else None))

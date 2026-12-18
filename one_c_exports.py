"""Выгружает источники финансового отчёта через формы веб-клиента 1С."""

import calendar
import json
import re
from contextlib import contextmanager, suppress
from contextvars import ContextVar
from datetime import date, datetime, timedelta
from functools import partial
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
from urllib.parse import urlsplit
from uuid import uuid4

from openpyxl import load_workbook
from playwright.sync_api import Error as BrowserError
from playwright.sync_api import Download, Frame, Locator, Page, TimeoutError as BrowserTimeout, expect

from cash_movements import parse_cash_date
from one_c_config import ALPHA_URL, BETA_URL, GAMMA_URL, database_name

_CASH = "Движение по кассе"
_BALANCE = "Отчет по разделам баланса по ТС"
_TOPUPS = "Отчет по пополнениям (Основной)"
_TOPUP_COMMAND = re.compile(r"^Отчет по пополнениям(?: \(Основной\))?$")
_ACTION = 12_000
_BUILD = 240_000
_DOWNLOAD = 300_000
_DOWNLOAD_CLEANUP_ERROR = "Не удалось удалить временный файл скачивания Chrome."
_PROGRESS_PATH: ContextVar[Path | None] = ContextVar("export_progress_path", default=None)
_PROGRESS_DATABASE: ContextVar[str | None] = ContextVar("export_progress_database", default=None)
_CASH_FIELDS = ("Аккаунт", "Подразделение", "Статус", "Группа", "Организация",
                "Тип", "СпособОплаты", "Водитель", "Пользователь")


class ExportError(RuntimeError):
    """Не удалось подтвердить штатную выгрузку за запрошенный период."""


def _stage(report: str, action: str) -> str:
    path = _PROGRESS_PATH.get()
    if path is not None:
        database = _PROGRESS_DATABASE.get()
        if database is not None and report != database:
            report = f"{report} ({database})"
        draft = path.with_suffix(".tmp")
        try:
            draft.write_text(json.dumps({"message": f"«{report}». {action}…"}, ensure_ascii=False), encoding="utf-8")
            for attempt in range(3):
                try:
                    draft.replace(path)
                    break
                except PermissionError:
                    if attempt < 2:
                        sleep(0.01)  # Короткий конфликт с читающим файл клиентом Windows.
        except OSError:
            pass  # Недоступное сообщение состояния не должно прервать выгрузку.
        finally:
            with suppress(OSError):
                draft.unlink(missing_ok=True)
    return action


def _step_error(report: str, action: str, exc: Exception) -> ExportError:
    if isinstance(exc, ExportError):
        reason = str(exc)
    elif isinstance(exc, (BrowserTimeout, TimeoutError)):
        reason = "Истекло время ожидания ответа."
    elif isinstance(exc, AssertionError):
        reason = "Форма 1С не подтвердила ожидаемое значение."
    elif isinstance(exc, BrowserError):
        reason = "Chrome не выполнил действие в форме 1С."
    elif isinstance(exc, OSError):
        reason = "Не удалось прочитать или записать файл."
    else:
        reason = "Действие не завершилось."
    details = " ".join((reason, *getattr(exc, "__notes__", ())))
    return ExportError(f"«{report}». {action}. {details}")


def matches_database(url: str, database_url: str) -> bool:
    """Проверить публикацию базы независимо от страницы входа и локали 1С."""
    try:
        actual = urlsplit(url)
        expected = urlsplit(database_url)
    except ValueError:
        return False
    database_path = expected.path.casefold().rstrip("/").removesuffix("/ru")
    actual_path = actual.path.casefold()
    return (
        bool(database_path)
        and (actual.scheme, actual.netloc.casefold()) == (expected.scheme, expected.netloc.casefold())
        and (actual_path == database_path or actual_path.startswith(database_path + "/"))
    )


def _alpha(url: str) -> bool:
    return matches_database(url, ALPHA_URL)


def _workspace(page: Page, database_url: str = ALPHA_URL) -> Frame:
    name = database_name(database_url)
    deadline = monotonic() + 15 * 60
    while monotonic() < deadline:
        if not matches_database(page.url, database_url):
            raise ExportError(f"Откройте рабочую вкладку {name} и повторите запуск.")
        for frame in page.frames:
            if matches_database(frame.url, database_url) and frame.locator(
                "#themesCell:visible, #favsCell:visible, #openedCell:visible"
            ).count():
                return frame
        page.wait_for_timeout(350)
    raise ExportError(f"За 15 минут рабочее окно {name} не открылось. "
                      "Войдите в базу и повторите запуск.")


def _id(frame: Frame, name: str) -> Locator:
    return frame.locator(f'[id="{name}"]:visible')


def _field(frame: Frame, suffix: str) -> Locator:
    return frame.locator(f'[id^="form"][id$="_{suffix}"]:visible')


def _form(frame: Frame, marker: str) -> str:
    element = _field(frame, marker)
    element.wait_for(timeout=_ACTION)
    match = re.fullmatch(r"(form\d+)_" + re.escape(marker), element.get_attribute("id") or "")
    if not match:
        raise ExportError("Не удалось определить открытую форму 1С.")
    return match[1]


def _captioned_header(frame: Frame, name: str) -> Locator:
    caption = frame.get_by_text(name, exact=True).or_(frame.get_by_title(name, exact=True)).or_(
        frame.locator(f'[aria-label="{name}"]')
    )
    return frame.locator('[id^="VW_page"][id$="headerTopLine"]:visible').filter(has=caption)


def _title(frame: Frame, name: str) -> Locator:
    titles = frame.locator('[id^="VW_page"][id$="headerTopLine_title"]:visible')
    return titles.filter(has_text=re.compile(r"^\s*" + re.escape(name) + r"\s*$", re.I)).or_(
        frame.locator(f'[id^="VW_page"][id$="headerTopLine_title"][title="{name}"]:visible')
    ).or_(_captioned_header(frame, name).locator('[id$="headerTopLine_title"]'))


def _close_section_panel(frame: Frame) -> None:
    close = _id(frame, "funcPanel_cmd_panelClose")
    if close.count():
        close.click(timeout=_ACTION)
        close.wait_for(state="hidden", timeout=_ACTION)


def _open(frame: Frame, name: str, marker: str, *, command_name=None) -> str:
    title = _title(frame, name)
    if title.count() == 1 and _field(frame, marker).count() == 1:
        _close_section_panel(frame)
        return _form(frame, marker)
    command_name = command_name or name
    opened = frame.locator('#openedCell, #openedCell_cont').get_by_text(command_name, exact=True).filter(visible=True)
    if opened.count():
        # Подпись может поглотить нажатие. Адресуем click самой команде вкладки.
        command = opened.locator('xpath=ancestor-or-self::*[starts-with(@id,"openedCell_cmd_")][1]')
        if command.count() != 1 or not re.fullmatch(
            r"openedCell_cmd_[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}",
            command.get_attribute("id") or "", re.I,
        ):
            raise ExportError(f"Не удалось определить вкладку «{name}».")
        _close_section_panel(frame)
        command.evaluate("tab => tab.click()")
    else:
        _open_from_menu(frame, name, command_name)
    title.wait_for(state="attached", timeout=_ACTION)
    return _form(frame, marker)


def _open_from_menu(frame: Frame, name: str, command_name) -> None:
    def link(area: str, text) -> Locator:
        return frame.locator(area).get_by_text(text, exact=True).filter(visible=True)

    command = link("#funcPanel, .functionItem", command_name)
    if command.count() == 1:
        command.click(timeout=_ACTION)
        return
    _close_section_panel(frame)
    fav = link("#favsCell", command_name)
    if fav.count() == 0 and name == _CASH:
        toggle = frame.locator("#favsCell:visible")
        if toggle.count() == 1:
            toggle.click(timeout=4000)
            try:
                fav.wait_for(timeout=1800)
            except BrowserError:
                # В некоторых профилях команда ещё не добавлена в избранное.
                if fav.count() == 0:
                    toggle.click(timeout=4000)
    if fav.count() == 1:
        fav.click(timeout=_ACTION)
    else:
        section = "Банк и касса" if name in (_CASH, _TOPUPS) else "Отчеты"
        entry = link("#themesCell", section)
        if not entry.count():
            entry = link("#themesCellLimiter", section)
        try:
            entry.click(timeout=_ACTION)
        except BrowserTimeout as exc:
            raise ExportError(f"Не удалось открыть раздел «{section}» для «{name}».") from exc
        try:
            command.click(timeout=_ACTION)
        except BrowserTimeout as exc:
            raise ExportError(f"В разделе «{section}» не удалось выбрать команду «{name}».") from exc


def _number_date(day: date) -> str:
    return day.strftime("%d.%m.%Y")


def _edit_date(field: Locator, day: date) -> None:
    value = _number_date(day)
    if field.input_value().strip() == value:
        return
    field.click(timeout=_ACTION)
    field.press("ControlOrMeta+a")
    field.press_sequentially(value, delay=35)
    field.press("Tab", timeout=_ACTION)
    if field.input_value().strip() != value:
        # Тонкий клиент может применять маску даты по отдельным нажатиям клавиш.
        field.click()
        field.press("ControlOrMeta+a")
        field.press_sequentially(day.strftime("%d%m%Y"), delay=40)
        field.press("Tab")
    expect(field).to_have_value(re.compile(r"^\s*" + re.escape(value) + r"\s*$"), timeout=3000)


_MONTH_LABELS = (
    "Янв(?:арь)?", "Фев(?:р(?:аль)?)?", "Мар(?:т)?", "Апр(?:ель)?",
    "Май", "Июн(?:ь)?", "Июл(?:ь)?", "Авг(?:уст)?",
    "Сен(?:т(?:ябрь)?)?", "Окт(?:ябрь)?", "Ноя(?:брь)?", "Дек(?:абрь)?",
)


def _select_grid_month(grid: Locator, day: date) -> bool:
    year_label = re.compile(r"^\s*(\d{4})(?:\s*г\.?)?\s*$")
    month_label = re.compile(r"^\s*" + _MONTH_LABELS[day.month - 1] + r"\.?\s*$", re.I)
    # В штатной сетке после заголовка года идут его месяцы, далее начинается следующий год.
    entries = grid.get_by_text(year_label).or_(grid.get_by_text(month_label)).filter(visible=True)
    current_year = None
    targets = []
    for entry in entries.all():
        label = entry.inner_text().strip()
        year = year_label.fullmatch(label)
        if year:
            current_year = int(year[1])
        elif current_year == day.year and month_label.fullmatch(label):
            targets.append(entry)
    if not targets:
        return False
    if len(targets) != 1:
        raise ExportError("В календаре 1С неоднозначно определился запрошенный месяц.")
    targets[0].click(timeout=_ACTION)
    return True


def _choose_period(frame: Frame, trigger: Locator, first: date, last: date, *, readback=False) -> None:
    trigger.click(timeout=_ACTION)
    begin = _field(frame, "DateBegin_i0")
    grid = _field(frame, "PeriodValue_div")
    switch = _field(frame, "SwitchText").or_(
        frame.get_by_text("Показать произвольный период", exact=True).filter(visible=True)
    )
    begin.or_(switch).or_(grid).first.wait_for(timeout=_ACTION)
    whole_month = first.day == 1 and last == first.replace(day=calendar.monthrange(first.year, first.month)[1])
    selected = not readback and whole_month and grid.count() == 1 and _select_grid_month(grid, first)
    if not begin.is_visible() or (not readback and not selected and not begin.is_editable()):
        switch.first.click(timeout=_ACTION)
    prefix = _form(frame, "DateBegin_i0")
    fields = [(_id(frame, prefix + "_DateBegin_i0"), first), (_id(frame, prefix + "_DateEnd_i0"), last)]
    if not selected and not readback:
        for field, day in fields:
            _edit_date(field, day)
    for field, day in fields:
        try:
            expect(field).to_have_value(re.compile(r"^\s*" + re.escape(_number_date(day)) + r"\s*$"), timeout=3500)
        except AssertionError as exc:
            raise ExportError("Календарь 1С не подтвердил начало и конец выбранного периода.") from exc
    _id(frame, prefix + "_Select").click(timeout=_ACTION)
    begin.wait_for(state="hidden", timeout=_ACTION)


def _check_filters(frame: Frame, prefix: str, cash: bool) -> None:
    search = "ФормаКоманднаяПанельСписокСтрокаПоиска"
    fields = ([f"Отбор_{label}" for label in _CASH_FIELDS] + [search] if cash else
              [f"КомпоновщикНастроекПользовательскиеНастройкиЭлемент{i}Значение" for i in range(3)])
    for name in fields:
        node = _id(frame, f"{prefix}_{name}_i0")
        if node.count() and node.input_value().strip():
            raise ExportError("В форме установлен дополнительный отбор или поиск. Очистите его и повторите выгрузку.")
    option = ("Отбор_РучнаяКорректировка" if cash else
              "КомпоновщикНастроекПользовательскиеНастройкиЭлемент3Использование")
    box = frame.locator(f'[id="{prefix}_{option}"], [id="{prefix}_{option}_i0"]')
    state = _checkbox_state(box)
    if state == "unknown":
        raise ExportError("Не удалось подтвердить форму без дополнительного отбора.")
    if state == "checked":
        raise ExportError("Включён дополнительный отбор. Снимите его перед выгрузкой полного отчёта.")
    search_chips = frame.locator(f'[id="{prefix}_СписокСостояниеПросмотра"] .trainItem:visible')
    if cash and search_chips.count():
        raise ExportError("У списка кассы есть дополнительный отбор. Снимите его перед выгрузкой.")


def _checkbox_state(box: Locator) -> str:
    return box.evaluate_all("""roots => {
        const selector = '.checkbox, input[type=checkbox], [aria-checked]';
        const boxes = roots.flatMap(root => [root, ...root.querySelectorAll(selector)])
                           .filter(node => node.matches(selector));
        const active = ':checked, :indeterminate, [aria-checked=true], [aria-checked=mixed], .checkbox.select, .checkbox.selected';
        if (boxes.some(node => node.matches(active))) return 'checked';
        const clear = 'input[type=checkbox], .checkbox, [aria-checked=false]';
        return boxes.some(node => node.matches(clear)) ? 'clear' : 'unknown';
    }""")


def _delete_browser_download(item: Download) -> None:
    browser_path = item.path()
    with suppress(BrowserError):
        item.delete()
    # Playwright может не удалить файл или не сообщить об ошибке удаления.
    browser_path.unlink(missing_ok=True)


def _remove_failed_copy(path: Path, error: Exception) -> None:
    try:
        path.unlink(missing_ok=True)
    except OSError:
        error.add_note("Не удалось удалить рабочую копию выгрузки.")


def _download(page: Page, confirm: Locator, directory: Path, label: str) -> Path:
    item = None
    path = None

    def remember_download(download: Download) -> bool:
        # Событие может прийти до того, как завершится вызов click.
        nonlocal item
        item = download
        return True

    try:
        try:
            with page.expect_download(predicate=remember_download, timeout=_DOWNLOAD) as event:
                confirm.click(timeout=_ACTION)
        except BrowserTimeout as exc:
            if item is not None:
                raise ExportError("Chrome начал скачивание XLSX, но не завершил подтверждение вовремя.") from exc
            raise ExportError("1С не начала скачивание XLSX после подтверждения. "
                              "Проверьте сообщения 1С и разрешение на скачивание в Chrome.") from exc
        item = event.value
        if Path(item.suggested_filename).suffix.lower() != ".xlsx":
            raise ExportError("1С предложила файл другого типа. Для выгрузки выберите книгу Excel (*.xlsx).")
        path = directory / f"{label}-{uuid4().hex}.xlsx"
        item.save_as(path)
    except Exception as exc:
        if item is not None:
            try:
                item.cancel()
                if item.failure() is None:
                    _delete_browser_download(item)
            except Exception:
                exc.add_note(_DOWNLOAD_CLEANUP_ERROR)
        if path is not None:
            _remove_failed_copy(path, exc)
        raise
    try:
        _delete_browser_download(item)
    except (BrowserError, OSError) as exc:
        error = ExportError(_DOWNLOAD_CLEANUP_ERROR)
        _remove_failed_copy(path, error)
        raise error from exc
    return path


def _verify_cash(path: Path, first: date, last: date) -> None:
    with path.open("rb") as source:
        book = load_workbook(source, read_only=True, data_only=True)
        try:
            validate_at_build = (path.parent / "validate-cash-at-build").is_file()
            _verify_cash_rows(book.worksheets[0], first, last, validate_at_build=validate_at_build)
        finally:
            book.close()


def _verify_cash_rows(sheet, first: date, last: date, *, validate_at_build: bool = False) -> None:
    sheet.reset_dimensions()
    rows = sheet.values
    try:
        header = next(rows, ())
        headings = [str(value).strip().casefold() for value in header]
        if "дата операции" not in headings:
            raise ExportError("В выгрузке кассы отсутствует колонка «Дата операции». Проверьте выбранные поля Excel.")
        column = headings.index("дата операции")
        for line, row in enumerate(rows, 2):
            if not any(value is not None and value != "" for value in row):
                continue
            value = row[column] if len(row) > column else None
            try:
                day = parse_cash_date(value, line)
            except ValueError:
                raise ExportError(f"Касса, строка {line}: некорректная дата операции.") from None
            if not first <= day <= last:
                raise ExportError(f"Касса, строка {line}: дата за пределами выбранного периода. "
                                  "Проверьте период списка.")
            if validate_at_build:
                # Этот клиент проверит каждую строку в read_cash_period до сохранения отчёта.
                return
        if validate_at_build:
            raise ExportError("В выгрузке кассы нет движений для проверки периода.")
    finally:
        rows.close()


def _cash_export_button(frame: Frame) -> Locator:
    caption = "Выберите поля к выгрузке"
    form = _form(frame, "ФормаОк")
    button = _id(frame, form + "_ФормаОк")
    # У команды «ОК» такое же имя в других формах. Сверяем заголовок её собственного окна.
    dialog = button.locator(
        'xpath=ancestor::*[@role="dialog" or contains(concat(" ",normalize-space(@class)," ")," IWeb ")][1]'
    )
    if not dialog.count():
        dialog = button.locator("xpath=parent::*[not(self::body or self::html)]")
    if dialog.locator('[id^="VW_page"][id$="headerTopLine"]:visible').count():
        heading = dialog.locator(_captioned_header(frame, caption))
    else:
        heading = dialog.get_by_role("heading", name=caption, exact=True).or_(
            dialog.get_by_text(caption, exact=True).filter(visible=True)
        )
    try:
        heading.first.wait_for(timeout=_ACTION)
    except BrowserTimeout as exc:
        raise ExportError("Не удалось подтвердить заголовок окна выбора полей кассы.") from exc
    return button


def _cash(
    page: Page, frame: Frame, directory: Path, first: date, last: date, *, database_url: str | None = None,
) -> Path:
    stage = partial(_stage, _CASH)
    action = stage("Открытие формы кассы")
    path = None
    try:
        # При повторе 1С может оставить список подсказок поверх следующей формы.
        dropdown = frame.locator("#editDropDown.cloudDD:visible").filter(has=frame.locator(".eddList"))
        if dropdown.is_visible():
            action = stage("Закрытие открытого списка подсказок перед переходом к кассе")
            dropdown.press("Escape", timeout=_ACTION)
            dropdown.wait_for(state="hidden", timeout=_ACTION)
            action = stage("Открытие формы кассы")
        marker = "Отбор_ДатаОперации_i0"
        confirm = None
        if _field(frame, "ФормаОк").count():
            action = stage("Проверка уже открытого окна выбора полей кассы")
            confirm = _cash_export_button(frame)
            if _title(frame, _CASH).count() != 1 or _field(frame, marker).count() != 1:
                raise ExportError("Не удалось подтвердить, что окно выбора полей открыто из кассы.")
            prefix = _form(frame, marker)
        else:
            prefix = _open(frame, _CASH, marker)
        action = stage("Проверка отборов и поиска в списке операций")
        _check_filters(frame, prefix, cash=True)
        action = stage("Чтение поля «Дата операции»")
        period = _id(frame, prefix + "_Отбор_ДатаОперации_i0")
        end = r"\s*[-–—]\s*" + re.escape(_number_date(last))
        if first == last:
            end = "(?:" + end + ")?"
        dates = re.compile(r"^\s*" + re.escape(_number_date(first)) + end + r"\s*$")
        if not dates.fullmatch(period.input_value()):
            if confirm is not None:
                action = stage("Закрытие окна выбора полей за предыдущий период")
                confirm.press("Escape", timeout=_ACTION)
                confirm.wait_for(state="hidden", timeout=_ACTION)
                confirm = None
            list_id = prefix + "_Список"
            key = "__fin_report_" + uuid4().hex
            action = stage("Подготовка к обновлению списка кассы")
            frame.evaluate(_WATCH_RESULT, [list_id, key])
            try:
                action = stage("Выбор дат в календаре кассы")
                _choose_period(frame, _id(frame, prefix + "_Отбор_ДатаОперации_CB"), first, last)
                action = stage("Ожидание обновления списка кассы после выбора дат")
                frame.wait_for_function("key => window[key]?.rendered", arg=key, polling=250, timeout=_BUILD)
            finally:
                frame.evaluate("key => {window[key]?.observer.disconnect(); delete window[key]}", key)
        action = stage("Проверка периода и списка перед выгрузкой")
        expect(period).to_have_value(dates, timeout=_ACTION)
        if database_url is not None:
            _check_database_source(page, frame, database_url)
            _check_filters(frame, prefix, cash=True)
        if confirm is None:
            _id(frame, prefix + "_Список").wait_for(timeout=_ACTION)
            action = stage("Нажатие «Сохранить в Excel»")
            _id(frame, prefix + "_ФормаСохранитьВExcel").click(timeout=_ACTION)
            action = stage("Ожидание окна «Выберите поля к выгрузке»")
            confirm = _cash_export_button(frame)
        action = stage("Подтверждение выгрузки и скачивание файла кассы")
        path = _download(page, confirm, directory, "cash")
        action = stage("Проверка дат операций в скачанном XLSX")
        if database_url is not None:
            _check_database_source(page, frame, database_url)
        _verify_cash(path, first, last)
        return path
    except Exception as exc:
        if path is not None:
            path.unlink(missing_ok=True)
        report_name = f"{_CASH} (Beta)" if database_url == BETA_URL else _CASH
        raise _step_error(report_name, action, exc) from None

# Следим за содержимым табличного документа с момента нажатия «Сформировать».
# Веб-клиент может заменить весь элемент или отрисовать новые ячейки внутри него.
_WATCH_RESULT = """([id, key]) => {
    const belongs = (n) => n && (n.id === id || n.parentElement?.closest('[id="' + id + '"]'));
    const includes = (n) => belongs(n) || n.querySelector?.('[id="' + id + '"]');
    const observer = new MutationObserver(records => {
        if (records.some(m => belongs(m.target) || [...m.addedNodes].some(includes))) {
            window[key].rendered = true;
        }
    });
    window[key] = {observer, rendered: false};
    observer.observe(document.body, {childList: true, characterData: true, subtree: true});
}"""


_WATCH_REPORT = r"""([id, key, changedPattern, totalPattern, columns, detailColumns]) => {
    const changedRow = new RegExp(changedPattern, 'i');
    const total = new RegExp(totalPattern, 'i');
    const required = columns.map(pattern => new RegExp(pattern, 'i'));
    const detailHeaders = detailColumns && [...required, ...detailColumns.map(p => new RegExp(p, 'i'))];
    const totalLabel = new RegExp('^\\s*(?:' + changedPattern + ')(?:[\\s:—-]*\\d[\\d\\s]*)?\\s*[:.]?\\s*$', 'i');
    const waiting = /отч[её]т\s+не\s+сформирован/i;
    const named = '[aria-label], [title], [alt]';
    const name = el => [el.getAttribute('aria-label'), el.title, el.getAttribute('alt')].join(' ');
    const text = node => node.innerText ?? node.textContent ?? '';
    function labels(node) {
        if (node.nodeType !== 1) return '';
        const values = [name(node)];
        for (const element of node.querySelectorAll(named)) values.push(name(element));
        return values.join(' ');
    }
    function hasNewTotal(node) {
        return changedRow.test(text(node)) || changedRow.test(labels(node));
    }
    function number(value) {
        const normal = (value ?? '').replace(/[\s\u2212]/g, c => c === '\u2212' ? '-' : '').replace(',', '.');
        const match = /^([+-]?)(\d+)(?:\.(\d+))?₽?$/.exec(normal);
        if (!match) return null;
        const whole = match[2].replace(/^0+(?=\d)/, '');
        const fraction = (match[3] ?? '').replace(/0+$/, '');
        return (match[1] === '-' && (whole !== '0' || fraction) ? '-' : '') + whole + '.' + fraction;
    }
    function totalCell(node) {
        let element = node.nodeType === 1 ? node : node.parentElement;
        while (element) {
            const coordinate = [...element.classList].map(c => /^(R\d+)C\d+$/.exec(c)).find(Boolean);
            if (coordinate) {
                const row = element.closest('.' + coordinate[1]);
                return [element, row?.querySelector('.' + coordinate[1] + 'C0')];
            }
            if (element.matches('th, td, [role="cell"], [role="rowheader"], [role="gridcell"]')) {
                const row = element.closest('tr, [role="row"]');
                return [element, row?.querySelector('th, td, [role="cell"], [role="rowheader"], [role="gridcell"]')];
            }
            element = element.parentElement;
        }
        return [];
    }
    function changedAmount(record) {
        let before, after;
        if (record.type === 'childList') {
            if (record.removedNodes.length !== 1 || record.addedNodes.length !== 1) return false;
            const old = record.removedNodes[0], next = record.addedNodes[0];
            if (old.childElementCount || next.childElementCount) return false;
            before = old.textContent;
            after = next.textContent;
        } else {
            before = record.oldValue;
            after = record.type === 'characterData' ? record.target.data : record.target.getAttribute(record.attributeName);
        }
        const a = number(before), b = number(after);
        if (a === null || b === null || a === b) return false;
        const [cell, label] = totalCell(record.target);
        if (!label || cell === label || !cell.getClientRects().length) return false;
        const cellText = text(cell).trim();
        if (cellText && number(cellText) !== b) return false;
        return totalLabel.test(text(label)) || [label, ...label.querySelectorAll(named)].some(el =>
            ['aria-label','title','alt'].some(attr => totalLabel.test(el.getAttribute(attr) ?? '')));
    }
    let root = document.getElementById(id);
    let fresh = false;
    let dirty = false;
    let complete = false;
    // При развёрнутой детализации 1С рисует на экране только часть строк.
    // При формировании она заменяет документы шапки и тела, сохраняя сами iframe.
    let previousDocs;
    const button = detailHeaders && document.getElementById(id.replace(/_Результат$/, '_ФормаСформировать'));
    function rememberDocs() {
        previousDocs = new WeakSet();
        for (const frame of document.getElementById(id)?.querySelectorAll('iframe') ?? []) {
            if (frame.contentDocument) previousDocs.add(frame.contentDocument);
        }
    }
    button?.addEventListener('click', rememberDocs, {capture: true, once: true});
    function freshDetail(result) {
        if (!previousDocs || !result.matches('.moxelContainer')) return false;
        const headers = [];
        let hasData = false;
        for (const frame of result.querySelectorAll('.moxelTopFixedDiv > iframe, .moxelDiv > iframe')) {
            const doc = frame.contentDocument;
            if (!doc?.body || previousDocs.has(doc) || !frame.checkVisibility({visibilityProperty: true})) continue;
            const heading = frame.parentElement.classList.contains('moxelTopFixedDiv');
            if (!heading && hasData) continue;
            let amounts = 0;
            for (const cell of doc.body.querySelectorAll('div[class^="R"]')) {
                if (!/^R\d+C\d+$/.test(cell.className) || !cell.checkVisibility({visibilityProperty: true})) continue;
                const value = text(cell).trim();
                if (heading) {
                    headers.push(value);
                } else if (/[.,]\d{2}(?:\s*₽)?$/.test(value) && number(value) !== null) {
                    amounts++;
                    if (amounts >= 2) {
                        hasData = true;
                        break;
                    }
                }
            }
        }
        const caption = headers.join(' ');
        return hasData && detailHeaders.every(pattern => pattern.test(caption));
    }
    const observed = new WeakSet();
    const observer = new MutationObserver(records => {
        const result = document.getElementById(id);
        if (!result) return;
        for (const record of records) {
            const doc = record.target.ownerDocument;
            const frame = doc && doc !== document ? doc.defaultView?.frameElement : null;
            const inside = result.contains(record.target) || (frame && result.contains(frame) && frame.contentDocument === doc);
            if (inside) dirty = true;
            if (fresh && dirty) break;
            if (record.type === 'attributes' && !['aria-label', 'title', 'alt'].includes(record.attributeName)) continue;
            if (inside && changedAmount(record)) { fresh = dirty = true; break; }
            if (!inside && record.type !== 'childList') continue;
            if (record.type === 'attributes') {
                const value = record.target.getAttribute(record.attributeName) ?? '';
                if (value !== record.oldValue && changedRow.test(value)) fresh = dirty = true;
                continue;
            }
            const nodes = record.type === 'childList' ? record.addedNodes : [record.target];
            for (const node of nodes) {
                const scope = inside ? node : node.contains(result) ? result : null;
                if (scope?.isConnected && hasNewTotal(scope)) {
                    fresh = dirty = true;
                    break;
                }
            }
        }
    });
    const options = {childList: true, characterData: true, characterDataOldValue: true, subtree: true,
                     attributes: true, attributeOldValue: true, attributeFilter: ['aria-label','title','alt','hidden','style','class']};
    observer.observe(document.body, options);
    function ready(initial = false) {
        const result = document.getElementById(id);
        if (!result) return false;
        if (result !== root) {
            root = result;
            fresh = hasNewTotal(result);
            dirty = true;
            complete = false;
        }
        const roots = [result];
        const frames = result.matches('iframe') ? [result] : result.getElementsByTagName('iframe');
        for (const iframe of frames) {
            const doc = iframe.contentDocument;
            if (!doc?.body) continue;
            const visible = iframe.getClientRects().length > 0;
            if (!observed.has(doc)) {
                // Пустой iframe загрузчика рядом со старым отчётом не содержит нового итога.
                if (!initial && visible && hasNewTotal(doc.body)) fresh = dirty = true;
                if (previousDocs && !previousDocs.has(doc)) dirty = true;
                observer.observe(doc, options);
                observed.add(doc);
            }
            if (visible) roots.push(doc.body);
        }
        if (!result.getClientRects().length) return false;
        if (!dirty || (!fresh && !previousDocs)) return complete;
        dirty = false;
        const detailed = freshDetail(result);
        if (!fresh && !detailed) {
            complete = false;
            return false;
        }
        const matches = value => total.test(value) && required.every(pattern => pattern.test(value));
        const visible = roots.map(text).join(' ');
        const pendingLabel = '[aria-label*="не сформирован"], [title*="не сформирован"], [alt*="не сформирован"]';
        const pending = waiting.test(visible) || roots.some(root => [...root.querySelectorAll(pendingLabel)].some(
            el => el.checkVisibility({visibilityProperty: true}) && waiting.test(name(el))));
        complete = !pending && (detailed || matches(visible) || matches(visible + ' ' + roots.map(labels).join(' ')));
        return complete;
    }
    ready(true);
    window[key] = {observer, ready, stop() {
        observer.disconnect();
        button?.removeEventListener('click', rememberDocs, true);
    }};
}"""


def _report(frame: Frame, prefix: str, *, topups=False, progress_name: str | None = None) -> None:
    result_id = prefix + "_Результат"
    key = "__fin_report_" + uuid4().hex
    if topups:
        changed = total = "Итого"
        columns = ["Комиссия", "Парка", r"Плат[её]жной\s+системы"]
        name = "отчёта по пополнениям"
    else:
        changed = r"Итого\s+количество\s+ТС"
        total = changed + r"[\s:—-]*\d"
        columns = ["Начислено", "Оплата"]
        name = "отчёта по разделам баланса по ТС"
    detail_columns = (["Внесено", r"Поступило\s+на\s+баланс"] if topups
                      else ["Подразделение", "Пробег"])
    frame.evaluate(_WATCH_REPORT, [result_id, key, changed, total, columns, detail_columns])
    try:
        _id(frame, prefix + "_ФормаСформировать").click(timeout=_ACTION)
        _stage(progress_name or (_TOPUPS if topups else _BALANCE),
               "Ожидание нового результата после нажатия «Сформировать»")
        frame.wait_for_function("key => window[key]?.ready()", arg=key, polling=300, timeout=_BUILD)
    except BrowserTimeout as exc:
        raise ExportError(f"1С не показала новый результат {name}. "
                          "Проверьте, завершается ли «Сформировать» за выбранный период.") from exc
    finally:
        frame.evaluate("key => {window[key]?.stop(); delete window[key]}", key)


def _balance_dates(frame: Frame, prefix: str, first: date, last: date, *, change: bool) -> None:
    begin = _id(frame, prefix + "_ДатаНачала_i0")
    end = _id(frame, prefix + "_ДатаОкончания_i0")
    start_pattern = re.compile(r"^\s*" + re.escape(_number_date(first)) + r"(?:\s+0?0:00:00)?\s*$")
    end_pattern = re.compile(r"^\s*" + re.escape(_number_date(last)) + r"(?:\s+23:59:59)?\s*$")
    if change and not (start_pattern.fullmatch(begin.input_value().strip())
                       and end_pattern.fullmatch(end.input_value().strip())):
        _choose_period(frame, _id(frame, prefix + "_ВыбратьПериод"), first, last)
    expect(begin).to_have_value(start_pattern, timeout=_ACTION)
    expect(end).to_have_value(end_pattern, timeout=_ACTION)


def _xlsx_confirm(frame: Frame) -> Locator:
    dialog = _form(frame, "FileType_i0")
    type_field = _id(frame, dialog + "_FileType_i0")
    xlsx = re.compile(r"Лист\s+Excel\s*2007.*\(\*\.xlsx\)", re.IGNORECASE)
    if not xlsx.search(type_field.input_value()):
        _id(frame, dialog + "_FileType_DLB").click(timeout=_ACTION)
        frame.get_by_text(xlsx).filter(visible=True).click(timeout=_ACTION)
        expect(type_field).to_have_value(xlsx, timeout=_ACTION)
    return _id(frame, dialog + "_OK")


def _check_database_source(page: Page, frame: Frame, database_url: str, *, form: str = "форма") -> None:
    if (frame.is_detached() or not matches_database(page.url, database_url)
            or not matches_database(frame.url, database_url)):
        raise ExportError(f"Не удалось подтвердить, что вкладка и {form} остались в выбранной базе.")


def _balance(
    page: Page, frame: Frame, directory: Path, first: date, last: date, *, database_url: str | None = None,
) -> Path:
    report_name = f"{_BALANCE} (Beta)" if database_url == BETA_URL else _BALANCE
    progress_name = _BALANCE if _PROGRESS_DATABASE.get() == "Beta" else report_name
    stage = partial(_stage, progress_name)
    action = stage("Открытие формы отчёта по ТС")
    path = None
    try:
        prefix = _open(frame, _BALANCE, "ДатаОкончания_i0")
        window = _title(frame, _BALANCE).get_attribute("id").removesuffix("headerTopLine_title")
        action = stage("Проверка отборов перед формированием баланса")
        _check_filters(frame, prefix, cash=False)
        action = stage("Установка и проверка дат баланса")
        _balance_dates(frame, prefix, first, last, change=True)
        action = stage("Формирование баланса и ожидание результата")
        _report(frame, prefix, progress_name=progress_name)
        action = stage("Повторная проверка дат и отборов сформированного баланса")
        _balance_dates(frame, prefix, first, last, change=False)
        _check_filters(frame, prefix, cash=False)
        action = stage("Нажатие «Сохранить» в отчёте по ТС")
        _id(frame, window + "headerTopLine_cmd_SaveButton").click(timeout=_ACTION)
        action = stage("Выбор формата «Лист Excel (*.xlsx)»")
        confirm = _xlsx_confirm(frame)
        action = stage("Подтверждение выгрузки и скачивание файла баланса")
        if database_url is not None:
            _check_database_source(page, frame, database_url, form="форма баланса")
        path = _download(page, confirm, directory, "balances")
        action = stage("Проверка содержимого скачанного XLSX баланса")
        if database_url is not None:
            _check_database_source(page, frame, database_url, form="форма баланса")
        with path.open("rb") as source:
            book = load_workbook(source, read_only=True, data_only=True)
            try:
                sheet = book.worksheets[0]
                first_cell = str(sheet["A1"].value or "").strip()
                total = str(sheet["A3"].value or "").strip().casefold()
                if first_cell != "ТС" or not total.startswith("итого количество тс"):
                    raise ExportError("Содержимое нового XLSX не соответствует отчёту по разделам баланса по ТС.")
            finally:
                book.close()
        return path
    except Exception as exc:
        if path is not None:
            _remove_failed_copy(path, exc)
        raise _step_error(report_name, action, exc) from None


def _check_topup_filters(frame: Frame, prefix: str) -> None:
    settings = prefix + "_КомпоновщикНастроекПользовательскиеНастройкиЭлемент"
    # В основном варианте первый параметр задаёт период, следующие пять — отборы.
    for index in range(1, 6):
        option = frame.locator(f'[id="{settings}{index}Использование"]')
        if option.count() != 1 or _checkbox_state(option) != "clear":
            raise ExportError("Не удалось подтвердить пять отключённых отборов отчёта по пополнениям.")
    other = frame.locator(f'[id^="{settings}"][id$="Использование"]').all()
    known = {f"{settings}{index}Использование" for index in range(6)}
    if any(box.get_attribute("id") not in known and _checkbox_state(box) != "clear" for box in other):
        raise ExportError("В форме пополнений присутствует дополнительный отбор.")
    period_option = frame.locator(f'[id="{settings}0Использование"]')
    if period_option.count() and _checkbox_state(period_option) != "checked":
        raise ExportError("Не подтверждено использование периода в отчёте по пополнениям.")


def _topup_display_period(text: str, today: date) -> tuple[date, date] | None:
    if text.strip().casefold() == "прошлый месяц":
        # По разные стороны линии перемены дат местная дата и дата на сервере
        # могут отличаться на два дня. На границе месяцев читаем сам календарь.
        if today.day <= 2 or today.day >= calendar.monthrange(today.year, today.month)[1] - 1:
            return None
        end = today.replace(day=1) - timedelta(days=1)
        return end.replace(day=1), end
    numeric = r"(\d{2}\.\d{2}\.\d{4})"
    match = re.fullmatch(r"(?:с\s+)?" + numeric + r"(?:\s*[-–—]\s*|\s+по\s+)" + numeric, text.strip(), re.I)
    if match:
        return tuple(datetime.strptime(value, "%d.%m.%Y").date() for value in match.groups())
    return None


def _topups(page: Page, frame: Frame, directory: Path, first: date, last: date) -> None:
    stage = partial(_stage, _TOPUPS)
    action = stage("Открытие основного варианта отчёта по пополнениям")
    path = None
    try:
        marker = "КомпоновщикНастроекПользовательскиеНастройкиЭлемент0Значение"
        prefix = _open(frame, _TOPUPS, marker + "_i0", command_name=_TOPUP_COMMAND)
        action = stage("Проверка отборов по пополнениям")
        _check_topup_filters(frame, prefix)
        action = stage("Установка и проверка периода пополнений")
        trigger = _id(frame, f"{prefix}_{marker}_CB")
        period = _id(frame, f"{prefix}_{marker}_i0")
        display = period.input_value().strip()
        requested = first, last
        if _topup_display_period(display, date.today()) != requested:
            try:
                _choose_period(frame, trigger, first, last)
                _choose_period(frame, trigger, first, last, readback=True)
            except BrowserTimeout:
                raise ExportError("Не удалось прочитать обе даты в календаре отчёта по пополнениям.") from None
            display = period.input_value().strip()
            if not display or _topup_display_period(display, date.today()) not in (None, requested):
                raise ExportError("Поле периода пополнений не подтвердило выбранные даты.")
        action = stage("Формирование отчёта по пополнениям и ожидание нового итога")
        _report(frame, prefix, topups=True)
        action = stage("Проверка периода и отборов сформированного отчёта по пополнениям")
        if period.input_value().strip() != display:
            raise ExportError("Во время формирования изменился период пополнений.")
        _check_topup_filters(frame, prefix)
        action = stage("Выбор формата XLSX для отчёта по пополнениям")
        window = _title(frame, _TOPUPS).get_attribute("id").removesuffix("headerTopLine_title")
        _id(frame, window + "headerTopLine_cmd_SaveButton").click(timeout=_ACTION)
        confirm = _xlsx_confirm(frame)
        action = stage("Скачивание отчёта по пополнениям")
        path = _download(page, confirm, directory, "topups")
        action = stage("Проверка итоговых комиссий в скачанном XLSX")
        from topups import read_topup_fees

        try:
            read_topup_fees(path, first, last)
        except ValueError as exc:
            if str(exc).startswith(("Отчёт по пополнениям:", "Период в отчёте по пополнениям")):
                raise ExportError(str(exc)) from None
            raise
        path.replace(directory / "topups.xlsx")
    except Exception as exc:
        if path is not None:
            path.unlink(missing_ok=True)
        raise _step_error(_TOPUPS, action, exc) from None


def export_month(page: Page, month: date, directory: Path) -> tuple[Path, Path]:
    first = month.replace(day=1)
    last = month.replace(day=calendar.monthrange(month.year, month.month)[1])
    return export_period(page, first, last, directory)


def export_period(page: Page, first: date, last: date, directory: Path) -> tuple[Path, Path]:
    """Собрать пять таблиц, сохранив договорённость о двух возвращаемых путях."""
    if last < first:
        raise ExportError("Дата окончания периода раньше даты начала.")
    path = directory / "progress.json"
    token = _PROGRESS_PATH.set(path)
    try:
        return _collect_books(page, first, last, directory)
    finally:
        _PROGRESS_PATH.reset(token)
        with suppress(OSError):
            path.unlink(missing_ok=True)


def export_gamma_period(page: Page, first: date, last: date, directory: Path) -> tuple[Path, Path]:
    """Собрать пять источников Gamma в переданную подпапку текущего задания."""
    import one_c_exports

    if last < first:
        raise ExportError("Дата окончания периода Gamma раньше даты начала.")
    path = directory.parent / "progress.json"
    token = _PROGRESS_PATH.set(path)
    database_token = _PROGRESS_DATABASE.set("Gamma")
    try:
        return _collect_books(page, first, last, directory, database_url=GAMMA_URL)
    except (ExportError, one_c_exports.ExportError) as exc:
        details = " ".join((str(exc), *getattr(exc, "__notes__", ())))
        raise ExportError(f"Gamma. {details}") from None
    except Exception as exc:
        raise _step_error("Gamma", "Сохранение источников отчёта", exc) from None
    finally:
        _PROGRESS_DATABASE.reset(database_token)
        _PROGRESS_PATH.reset(token)
        with suppress(OSError):
            path.unlink(missing_ok=True)


@contextmanager
def _beta_workspace(page: Page, directory: Path, path: Path):
    token = _PROGRESS_PATH.set(path)
    database_token = _PROGRESS_DATABASE.set("Beta")
    try:
        action = "Подготовка папки для выгрузок"
        try:
            directory.mkdir(parents=True, exist_ok=True)
            action = _stage("Beta", "Ожидание рабочего места после входа в 1С")
            frame = _workspace(page, BETA_URL)
        except Exception as exc:
            raise _step_error("Beta", action, exc) from None
        yield frame
    finally:
        _PROGRESS_DATABASE.reset(database_token)
        _PROGRESS_PATH.reset(token)
        with suppress(OSError):
            path.unlink(missing_ok=True)


def export_beta_period(page: Page, first: date, last: date, directory: Path) -> tuple[Path, Path]:
    """Скачать кассу и баланс Beta в подпапку текущего задания."""
    if last < first:
        raise ExportError("Дата окончания периода Beta раньше даты начала.")
    working_directory = directory / "beta"
    with _beta_workspace(page, working_directory, directory / "progress.json") as frame:
        cash = _cash(page, frame, working_directory, first, last, database_url=BETA_URL)
        try:
            _check_database_source(page, frame, BETA_URL)
            balances = _balance(page, frame, working_directory, first, last, database_url=BETA_URL)
        except Exception as exc:
            _remove_failed_copy(cash, exc)
            raise
    return cash, balances


def export_beta_extra_sources(page: Page, first: date, last: date, directory: Path, balances: Path) -> Path:
    """Скачать подтверждённые дополнительные источники и записать результат по каждой форме."""
    import one_c_exports
    import qiwi_export
    import receipts_export
    import report_amounts

    if last < first:
        raise ExportError("Дата окончания периода Beta раньше даты начала.")
    if __name__ == "<run_path>":
        from importlib import reload

        reload(report_amounts)

    working_directory = directory / "beta"
    status_path = directory / "beta-source-status.json"
    exported = []
    try:
        with (_beta_workspace(page, working_directory, directory / "progress.json") as frame,
              TemporaryDirectory(dir=working_directory) as work):
            extra = Path(work)
            status = {}

            def collect(name, export):
                _check_database_source(page, frame, BETA_URL)
                try:
                    export()
                    if not (extra / f"{name}.xlsx").is_file():
                        raise ExportError("После выгрузки не найдена проверенная книга XLSX.")
                except (ExportError, one_c_exports.ExportError) as exc:
                    reason = " ".join((str(exc), *getattr(exc, "__notes__", ())))
                    status[name] = {"status": "unverified", "reason": reason}
                else:
                    status[name] = {"status": "ready"}
                _check_database_source(page, frame, BETA_URL)

            def export_qiwi():
                try:
                    departments = report_amounts.beta_qiwi_departments(balances)
                except ValueError as exc:
                    raise ExportError(str(exc)) from None
                if not departments:
                    raise ExportError("В балансе Beta не подтверждены подразделения для отбора QIWI.")
                qiwi_export.export_qiwi(page, frame, extra, first, last, stage=_stage, departments=departments)

            collect("topups", partial(_topups, page, frame, extra, first, last))
            collect("receipts", partial(receipts_export.export_receipts, page, frame, extra, first, last, stage=_stage))
            collect("qiwi", export_qiwi)
            for name, result in status.items():
                if result["status"] == "ready":
                    target = directory / f"beta-{name}.xlsx"
                    (extra / f"{name}.xlsx").replace(target)
                    exported.append(target)
            draft = extra / status_path.name
            draft.write_text(json.dumps(status, ensure_ascii=False), encoding="utf-8")
            draft.replace(status_path)
    except Exception as exc:
        for path in exported:
            _remove_failed_copy(path, exc)
        details = " ".join((str(exc), *getattr(exc, "__notes__", ())))
        raise ExportError(f"Beta. Сохранение дополнительных источников. {details}") from None
    return status_path


def export_beta_balance(page: Page, first: date, last: date, directory: Path) -> Path:
    """Сохранить прежнее возвращаемое значение для клиентов выгрузки баланса Beta."""
    if last < first:
        raise ExportError("Дата окончания периода Beta раньше даты начала.")
    # Работающий host-v7 загружает эту функцию для каждого задания из исходника.
    # Маркер клиента запрашивает кассу даже у хоста со старой сигнатурой.
    staging = directory.parent if directory.name == "beta" else directory
    extra_sources = (staging / "export-beta-extras").is_file()
    if extra_sources or (staging / "export-beta-cash").is_file():
        cash, balances = export_beta_period(page, first, last, staging)
        try:
            if extra_sources:
                export_beta_extra_sources(page, first, last, staging, balances)
            cash.replace(staging / "beta-cash.xlsx")
        except Exception as exc:
            _remove_failed_copy(cash, exc)
            _remove_failed_copy(balances, exc)
            if isinstance(exc, OSError):
                raise _step_error("Beta", "Сохранение файла кассы", exc) from None
            raise
        return balances
    working_directory = directory / "beta"
    with _beta_workspace(page, working_directory, directory / "progress.json") as frame:
        return _balance(page, frame, working_directory, first, last, database_url=BETA_URL)


def _restore_alpha_qiwi_filter(frame, departments, *, cancel_new_dialog):
    import qiwi_export

    if _title(frame, qiwi_export.TITLE).count() != 1:
        return
    if cancel_new_dialog and _field(frame, "FileType_i0").count() == 1:
        dialog = _form(frame, "FileType_i0")
        cancel = _id(frame, dialog + "_Cancel").or_(
            frame.locator(f'[id^="{dialog}_"]:visible').and_(
                frame.get_by_role("button", name="Отмена", exact=True),
            ),
        )
        if _id(frame, dialog + "_OK").count() == 1 and cancel.count() == 1:
            cancel.click(timeout=1000)
    if _field(frame, "ФормаСформировать").count() == 1:
        prefix = _form(frame, "ФормаСформировать")
        settings = qiwi_export._quick_settings(frame, prefix)
        qiwi_export._filters(frame, settings, departments, change=True)
        qiwi_export._filters(frame, settings, departments, change=False)


def _collect_alpha_qiwi_split(page, frame, extra, target, first, last):
    import one_c_exports
    import payout_sources
    import qiwi_export

    if target.exists():
        target.replace(extra / "previous-alpha-qiwi-split")
    staged = extra / target.name
    had_save_dialog = True
    try:
        had_save_dialog = _field(frame, "FileType_i0").count() != 0
        if had_save_dialog:
            return
        for group, departments in (
            ("rent", payout_sources.QIWI_RENT_DEPARTMENTS),
            ("buyout", payout_sources.QIWI_BUYOUT_DEPARTMENTS),
        ):
            group_directory = staged / group
            group_directory.mkdir(parents=True)
            qiwi_export.export_qiwi(page, frame, group_directory, first, last,
                                    stage=_stage, departments=departments)
        staged.replace(target)
    except (one_c_exports.ExportError, BrowserError, OSError):
        # Неподтверждённый разрез не заменяет общую выгрузку.
        pass
    finally:
        # Общий отчёт уже сохранён. По возможности возвращаем полный отбор формы,
        # даже если у одной из дополнительных выгрузок не получилось скачать XLSX.
        if not had_save_dialog:
            with suppress(ExportError, one_c_exports.ExportError, BrowserError):
                _restore_alpha_qiwi_filter(frame, payout_sources.QIWI_DEPARTMENTS, cancel_new_dialog=True)


def _collect_books(
    page: Page, first: date, last: date, directory: Path, *, database_url: str | None = None,
) -> tuple[Path, Path]:
    database = "Gamma" if database_url == GAMMA_URL else "Alpha"
    action = "Подготовка папки для выгрузок"
    try:
        directory.mkdir(parents=True, exist_ok=True)
        action = _stage(database, "Ожидание рабочего места после входа в 1С")
        frame = _workspace(page, database_url) if database_url is not None else _workspace(page)
    except Exception as exc:
        raise _step_error(database, action, exc) from None

    def check_database() -> None:
        if database_url is not None:
            _check_database_source(page, frame, database_url)

    cash = balances = None
    try:
        check_database()
        cash = _cash(page, frame, directory, first, last, database_url=database_url)
        check_database()
        balances = _balance(page, frame, directory, first, last, database_url=database_url)
        check_database()
        # Владелец окна выполняет этот файл заново для каждого задания. Загружаем
        # ту же редакцию общих функций и для двух дополнительных форм.
        import one_c_exports
        import payout_sources
        import qiwi_export
        import receipts_export
        if __name__ == "<run_path>":
            from importlib import reload
            reload(one_c_exports)
            reload(payout_sources)
            reload(qiwi_export)
            reload(receipts_export)
        with TemporaryDirectory(dir=directory) as temp:
            extra = Path(temp)
            _topups(page, frame, extra, first, last)
            check_database()
            departments = (payout_sources.GAMMA_QIWI_DEPARTMENTS if database_url == GAMMA_URL
                           else payout_sources.QIWI_DEPARTMENTS)
            qiwi_export.export_qiwi(page, frame, extra, first, last, stage=_stage, departments=departments)
            check_database()
            receipts_export.export_receipts(page, frame, extra, first, last, stage=_stage)
            check_database()
            for name in ("topups.xlsx", "qiwi.xlsx", "receipts.xlsx"):
                (extra / name).replace(directory / name)
            if database == "Alpha" and (directory / "export-alpha-qiwi-split").is_file():
                _collect_alpha_qiwi_split(page, frame, extra, directory / "alpha-qiwi-split", first, last)
        return cash, balances
    except Exception as exc:
        if cash is not None:
            _remove_failed_copy(cash, exc)
        if balances is not None:
            _remove_failed_copy(balances, exc)
        raise

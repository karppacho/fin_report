"""Чтение журнала приходных кассовых ордеров веб-клиента Alpha."""

import re
from contextlib import contextmanager
from datetime import date
from pathlib import Path
from time import monotonic
from uuid import uuid4

from openpyxl import Workbook
from playwright.sync_api import Frame, Page, expect

import one_c_exports as web


TITLE = "Приходный кассовый ордер"


def _open_journal(frame: Frame) -> str:
    marker = "Список"
    title = web._title(frame, TITLE)
    if not title.count():
        shortcuts = frame.locator("#openedCell, #favsCell").get_by_text(TITLE, exact=True).filter(visible=True)
        if shortcuts.count():
            web._open(frame, TITLE, marker)
        else:
            section = frame.locator("#themesCell, #themesCellLimiter").get_by_text(
                "Банк и касса", exact=True
            ).filter(visible=True)
            section.click(timeout=web._ACTION)
            frame.locator("#funcPanel").get_by_text(TITLE, exact=True).filter(visible=True).click(timeout=web._ACTION)
    title.wait_for(state="attached", timeout=web._ACTION)
    grid = frame.locator('[id^="form"][id$="_Список"].grid:visible')
    grid.wait_for(timeout=web._ACTION)
    match = re.fullmatch(r"(form\d+)_Список", grid.get_attribute("id") or "")
    if not match:
        raise web.ExportError("Не удалось подтвердить таблицу журнала.")
    columns = grid.locator(".gridHead:not(.gridFoot) .gridBox[colindex]").all_inner_texts()
    if not {"Дата", "Номер", "Сумма", "Описание"}.issubset(text.strip() for text in columns):
        raise web.ExportError("В таблице журнала не найдены колонки даты, номера, суммы и описания.")
    return match[1]


def _set_period(frame: Frame, prefix: str, first: date, last: date, *, change=True) -> None:
    date1, date2 = map(re.escape, (web._number_date(first), web._number_date(last)))
    end = r"\s*[-–—]\s*" + date2
    expected = re.compile("^" + date1 + ("(?:" + end + ")?" if first == last else end) + "$")
    filters = web._id(frame, prefix + "_СписокСостояниеПросмотра").locator(".trainItem:visible")
    if change and (filters.count() != 1 or not expected.fullmatch(filters.inner_text().strip())):
        trigger = web._id(frame, prefix + "_СписокУстановитьИнтервал")
        if not trigger.count():
            web._id(frame, prefix + "_ФормаКоманднаяПанельСписокУправлениеПоиском").click(timeout=web._ACTION)
        with _grid_refresh(frame, prefix):
            web._choose_period(frame, trigger, first, last)
    # Период — единственный действующий отбор. Дополнительный чип может
    # относиться к ЦФО, организации или другому ограничению списка.
    expect(filters).to_have_count(1, timeout=web._ACTION)
    expect(filters).to_have_text(expected, timeout=web._ACTION)


@contextmanager
def _grid_refresh(frame: Frame, prefix: str):
    # Надпись периода/поиска может смениться до прихода строк с сервера.
    key = "__fin_report_" + uuid4().hex
    frame.evaluate("""([id, key]) => {
        const selector = '[id="' + id + '"] .gridBody';
        const observer = new MutationObserver(records => {
            for (const change of records) {
                const el = change.target.nodeType === 1 ? change.target : change.target.parentElement;
                const updated = [...change.addedNodes, ...change.removedNodes].some(n =>
                    n.matches?.(selector) || n.querySelector?.(selector) || n.id === id);
                if (el?.closest(selector) || updated) {
                    window[key].ready = true;
                    break;
                }
            }
        });
        window[key] = {observer, ready:false};
        observer.observe(document.body, {subtree:true, characterData:true, childList:true});
    }""", [prefix + "_Список", key])
    try:
        yield
        frame.wait_for_function("key => window[key]?.ready", arg=key, polling=100, timeout=web._ACTION)
    finally:
        frame.evaluate("key => {window[key]?.observer.disconnect(); delete window[key]}", key)


def _clear_search(frame: Frame, prefix: str, *, change=True) -> None:
    search = prefix + "_ФормаКоманднаяПанельСписокСтрокаПоиска"
    field = web._id(frame, search + "_i0")
    clear = web._id(frame, search + "_CLR")
    hint = field.locator("xpath=ancestor::label[1]").locator(".inputHint:visible").filter(
        has_text=re.compile(r"^\s*Поиск\s*\(Ctrl\+F\)\s*$", re.I)
    )
    # Введённый текст и реально применённый поиск в 1С могут различаться.
    # Только штатная команда очистки снимает уже действующий запрос.
    if change and clear.count():
        if field.input_value() == "" and hint.count():
            clear.click(timeout=web._ACTION)
        else:
            with _grid_refresh(frame, prefix):
                clear.click(timeout=web._ACTION)
    if change:
        field.evaluate("e => e.blur()")
    expect(field).to_have_value("", timeout=web._ACTION)
    # Разные версии формы скрывают CLR либо сохраняют его рядом с подсказкой.
    no_clear = frame.locator(f'body:not(:has([id="{search}_CLR"]:visible))')
    expect(hint.or_(no_clear).first).to_be_visible(timeout=web._ACTION)


# Одна выборка DOM на страницу. Виртуальная таблица 1С использует colindex,
# а крайние страницы определяются по состоянию её штатных кнопок прокрутки.
_PAGE = """(grid) => {
    const visible = e => e?.checkVisibility({checkOpacity: true, checkVisibilityCSS: true})
        && e.getClientRects().length > 0;
    const text = e => (e?.innerText ?? '').trim();
    const nav = document.getElementById('vertButtonScroll_' + grid.id);
    const turn = title => nav?.querySelector('.turn[title="' + title + '"]');
    const first = turn('В начало'), next = turn('Следующая страница');
    const head = grid.querySelector(':scope > .gridContent > .gridHead:not(.gridFoot)');
    const body = grid.querySelector(':scope > .gridContent > .gridBody');
    if (![first, next, head, body].every(visible) || grid.matches('[aria-busy=true]')) return null;
    const headings = [...head.querySelectorAll('.gridBox[colindex]')];
    const columns = ['Дата', 'Номер', 'Сумма', 'Описание', 'ЦФО'];
    const indices = columns.map(name => {
        const matches = headings.filter(e => text(e) === name);
        return matches.length === 1 ? matches[0].getAttribute('colindex') : null;
    });
    if (indices.includes(null) || new Set(indices).size !== indices.length)
        return {error: 'Не удалось определить колонки приходных ордеров.'};
    const children = [...body.children];
    // На действительно пустой дате штатный gridLineEmpty не содержит текста
    // и может иметь нулевую высоту. Проверяем сам маркер внутри активного тела.
    const empty = children.filter(e => e.classList.contains('gridLineEmpty')
        && getComputedStyle(e).display !== 'none' && getComputedStyle(e).visibility !== 'hidden');
    const lines = children.filter(e => !empty.includes(e) && visible(e));
    const records = lines.filter(e => e.classList.contains('gridLine'));
    const start = first.classList.contains('disabled'), end = next.classList.contains('disabled');
    if (lines.length !== records.length || empty.length > 1) return null;
    if (!records.length && !(start && end && empty.length === 1)) return null;
    if (records.length && empty.length) return null;
    const rows = [];
    for (const line of records) {
        const values = [];
        for (const index of indices) {
            const cells = line.querySelectorAll(':scope > .gridBox[colindex="' + index + '"]');
            if (cells.length !== 1)
                return {error: 'В строке журнала не удалось прочитать все требуемые колонки.'};
            values.push(text(cells[0]));
        }
        if (!values[0] || !values[1]) return null;
        rows.push(values);
    }
    return {start, end, columns, rows};
}"""


def _page(frame, prefix, previous=None, *, beginning=False):
    grid = web._id(frame, prefix + "_Список")
    deadline = monotonic() + web._ACTION / 1000
    while monotonic() < deadline:
        snapshot = grid.evaluate(_PAGE)
        if snapshot:
            if "error" in snapshot:
                raise web.ExportError(snapshot["error"])
            if (not beginning or snapshot["start"]) and (previous is None or snapshot["rows"] != previous):
                return snapshot
        frame.page.wait_for_timeout(120)
    raise web.ExportError("Не подтверждена загрузка новой страницы журнала и её границы.")


def _journal_rows(frame, prefix):
    nav = web._id(frame, "vertButtonScroll_" + prefix + "_Список")
    current = _page(frame, prefix)
    if not current["start"]:
        nav.locator('.turn[title="В начало"]').click(timeout=web._ACTION)
        current = _page(frame, prefix, current["rows"], beginning=True)
    columns = current["columns"]
    identity = [columns.index(name) for name in ("Дата", "Номер", "ЦФО")]
    records, previous, known = [], [], set()
    while True:
        rows = current["rows"]
        if columns != current["columns"]:
            raise web.ExportError("Во время просмотра изменился набор колонок журнала.")
        # На последней странице 1С может повторить хвост предыдущей.
        overlap = next((size for size in range(min(len(previous), len(rows)), 0, -1)
                        if previous[-size:] == rows[:size]), 0)
        if previous and (not rows or overlap == len(rows)):
            raise web.ExportError("Не подтвердилось продолжение списка ордеров.")
        for row in rows[overlap:]:
            key = tuple(row[index].strip().casefold() for index in identity)
            if key in known:
                raise web.ExportError("Страницы журнала изменились или содержат повтор номера и даты ордера.")
            records.append(row)
            known.add(key)
        if current["end"]:
            return columns, records
        previous = rows
        nav.locator('.turn[title="Следующая страница"]').click(timeout=web._ACTION)
        current = _page(frame, prefix, previous)


def _write_journal(path, columns, rows, first, last):
    book = Workbook()
    try:
        sheet = book.active
        sheet.title = TITLE
        sheet.append([TITLE])
        sheet.append(["Период", first, last])
        sheet.append(columns)
        for number, row in enumerate(rows, 4):
            # Свободное описание и номера из веб-формы являются текстом.
            for column, value in enumerate(row, 1):
                sheet.cell(number, column, value).data_type = "s"
        book.save(path)
    finally:
        book.close()


def export_receipts(page: Page, frame: Frame, directory: Path, first: date, last: date, *, stage=None) -> None:
    from payout_sources import read_insurance_payout

    stage = stage or web._stage
    action = stage(TITLE, "Открытие списка приходных кассовых ордеров")
    path = None
    try:
        if first > last:
            raise web.ExportError("Дата окончания периода раньше даты начала.")
        prefix = _open_journal(frame)
        action = stage(TITLE, "Установка и проверка периода журнала")
        _set_period(frame, prefix, first, last)
        action = stage(TITLE, "Снятие поиска в журнале перед проверкой всех ордеров")
        _clear_search(frame, prefix)
        action = stage(TITLE, "Чтение всех страниц журнала приходных ордеров за период")
        columns, rows = _journal_rows(frame, prefix)
        action = stage(TITLE, "Повторная проверка периода и запись списка ордеров")
        _set_period(frame, prefix, first, last, change=False)
        _clear_search(frame, prefix, change=False)
        path = directory / f"receipts-{uuid4().hex}.xlsx"
        _write_journal(path, columns, rows, first, last)
        action = stage(TITLE, "Проверка дат и страховых выплат в выгрузке ордеров")
        read_insurance_payout(path, first, last, expected_empty=not rows)
        path.replace(directory / "receipts.xlsx")
    except Exception as exc:
        if path is not None:
            path.unlink(missing_ok=True)
        raise web._step_error(TITLE, action, exc) from None

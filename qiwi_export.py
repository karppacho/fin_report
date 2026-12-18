"""Выгрузка основного отчёта по выплатам через QIWI из веб-клиента 1С."""

import re
from datetime import date
from pathlib import Path
from uuid import uuid4

from playwright.sync_api import Frame, Locator, Page, TimeoutError as BrowserTimeout, expect

import one_c_exports as web
from payout_sources import QIWI_DEPARTMENTS as DEPARTMENTS
from payout_sources import QIWI_PAYOUT_COLUMN, read_driver_payout


TITLE = "Отчет по выплатам через QIWI (Основной)"
COMMAND = re.compile(r"^Отч[её]т по выплатам через QIWI(?: \(Основной\))?$", re.I)
FILTERS = ("Водитель", "Электронный кошелек", "Подразделение", "Подразделение ТС", "Номер qiwi", "Источник")
_VALUE_CHIPS = '.chipsItem[title]:not(.chipsMore):not([data-btn="more"])'


def _department_names(values) -> list[str]:
    return [" ".join(name.split()) for name in values]


def _quick_settings(frame: Frame, prefix: str) -> Locator:
    grid = web._id(frame, prefix + "_КомпоновщикНастроекПользовательскиеНастройки")
    if not grid.locator(".gridBody .gridLine:visible").count():
        web._id(frame, prefix + "_ГруппаПользовательскиеНастройки#titleBtn").click(timeout=web._ACTION)
    grid.locator(".gridBody .gridLine:visible").first.wait_for(timeout=web._ACTION)
    return grid


def _row(frame: Frame, grid: Locator, title: str) -> Locator:
    label = frame.locator('.gridBox[colindex="1"]').filter(has_text=re.compile(r"^\s*" + re.escape(title) + r"\s*$", re.I))
    row = grid.locator(".gridBody .gridLine").filter(has=label)
    if row.count() != 1:
        raise web.ExportError(f"Не удалось определить строку «{title}» в быстрых настройках.")
    return row


def _checked(row: Locator, *, enabled: bool, change: bool) -> bool:
    box = row.locator('.gridBox[colindex="0"] .checkbox')
    if box.count() == 1:
        if ("select" in (box.get_attribute("class") or "").split()) == enabled:
            return False
        if change:
            box.click(timeout=web._ACTION)
            selected = row.locator('.gridBox[colindex="0"] .checkbox.select')
            selected.wait_for(state="attached" if enabled else "detached", timeout=web._ACTION)
            if box.count() == 1 and ("select" in (box.get_attribute("class") or "").split()) == enabled:
                return True
    raise web.ExportError("Быстрые настройки не подтвердили состояние отбора.")


def _departments(row: Locator) -> list[str]:
    # 1С даёт кнопке «+5 / Показать еще» тот же класс, что и выбранным значениям.
    return row.locator('.gridBox[colindex="3"]').locator(_VALUE_CHIPS).evaluate_all(
        "chips => chips.map(chip => chip.title)"
    )


def _choice(frame: Frame, name: str) -> Locator:
    popup = frame.locator("#editDropDown.cloudDD .eddList li .eddText").filter(
        has_text=re.compile(r"^\s*" + re.escape(name) + r"\s*$")
    )
    accessible = frame.locator('[role="listbox"], [role="menu"]').get_by_text(name, exact=True)
    return popup.or_(accessible).filter(visible=True)


def _set_list_mode(frame: Frame, grid: Locator, row: Locator) -> None:
    choice = _choice(frame, "В списке")
    dropdown = web._id(frame, grid.get_attribute("id") + "ВидСравнения_DLB")
    editing_comparison = dropdown.is_visible() and row.evaluate("el => el.classList.contains('select')")
    if not editing_comparison:
        row.locator('.gridBox[colindex="2"]').dblclick(timeout=web._ACTION)
    if not choice.is_visible():
        try:
            choice.wait_for(timeout=600)
        except BrowserTimeout:
            if not frame.locator("#editDropDown.cloudDD:visible").count():
                dropdown.click(timeout=web._ACTION)
    choice.click(timeout=web._ACTION)
    row.locator('.gridBox[colindex="1"]').click(timeout=web._ACTION)


def _finish_edit(frame: Frame, field: Locator, row: Locator) -> None:
    popup = frame.locator("#editDropDown.cloudDD:visible")
    if popup.is_visible():
        field.press("Escape", timeout=web._ACTION)
        popup.wait_for(state="hidden", timeout=web._ACTION)
    if field.is_visible():
        row.locator('.gridBox[colindex="1"]').click(timeout=web._ACTION)
        field.wait_for(state="hidden", timeout=web._ACTION)


def _check_departments(
    frame: Frame, grid: Locator, row: Locator, departments: tuple[str, ...], *, editing: bool, change: bool,
) -> bool:
    value = row.locator('.gridBox[colindex="3"]')
    name = grid.get_attribute("id") + "Значение"
    field = web._id(frame, name + "_i0")
    menu = frame.locator("#editDropDown.cloudDD:visible")
    items = menu.locator(".eddList li:has(.checkbox)")

    def open_menu():
        if not field.is_visible():
            value.dblclick(position={"x": 4, "y": 5}, timeout=web._ACTION)
        try:
            # После двойного щелчка поверхность списка появляется раньше его строк.
            items.first.wait_for(timeout=600)
        except BrowserTimeout:
            if not menu.is_visible():
                web._id(frame, name + "_DLB").click(timeout=web._ACTION)
        items.first.wait_for(timeout=web._ACTION)

    if editing:
        # Поисковый запрос с прошлого запуска ограничивает список подсказок.
        if field.input_value() and field.is_editable():
            field.fill("", timeout=web._ACTION)
        _finish_edit(frame, field, row)
    existing = _department_names(_departments(row))
    more = value.locator('.chipsMore:visible, [data-btn="more"]:visible')
    if more.count():
        count = re.fullmatch(r"\s*\+\s*(\d+)\s*", more.inner_text())
        if not count:
            raise web.ExportError("Не удалось прочитать число скрытых подразделений.")
        total = value.locator(_VALUE_CHIPS + ":visible").count() + int(count[1])
        if len(existing) != total:
            # В компактной ячейке 1С может вообще не создавать скрытые чипы.
            open_menu()
            checked = _department_names(items.locator(".checkbox.select + .eddText").all_text_contents())
            if len(checked) != total or not set(existing).issubset(checked):
                _finish_edit(frame, field, row)
                raise web.ExportError("Список с флажками не подтвердил полный состав свёрнутого отбора подразделений.")
            existing = checked
    if len(existing) != len(set(existing)):
        raise web.ExportError("В настройке подразделений обнаружены одинаковые названия.")
    if sorted(existing) == sorted(departments):
        _finish_edit(frame, field, row)
        return False
    if not change:
        _finish_edit(frame, field, row)
        expected = ("шестью подразделениями финансового отчёта" if departments == DEPARTMENTS
                    else f"подразделениями «{', '.join(departments)}»")
        raise web.ExportError(f"Список подразделений не совпадает с {expected}.")
    extra = [unit for unit in existing if unit not in departments]
    missing = [unit for unit in departments if unit not in existing]
    for unit in extra + missing:
        open_menu()
        exact_name = r"\s+".join(re.escape(word) for word in unit.split())
        text = frame.locator(".eddText").filter(has_text=re.compile(r"^\s*" + exact_name + r"\s*$"))
        item = items.filter(has=text)
        if not item.count():
            field.press("Escape", timeout=web._ACTION)
            menu.wait_for(state="hidden", timeout=web._ACTION)
            field.fill("", timeout=web._ACTION)
            field.press_sequentially(unit, delay=25, timeout=web._ACTION)
        try:
            item.first.wait_for(timeout=web._ACTION)
        except BrowserTimeout:
            raise web.ExportError(f"В списке отбора не найдено подразделение «{unit}».") from None
        if item.count() != 1 or item.locator(".checkbox").count() != 1:
            raise web.ExportError(f"В списке нет однозначного выбора подразделения «{unit}».")
        if bool(item.locator(".checkbox.select").count()) != (unit in departments):
            item.click(timeout=web._ACTION)
            menu.wait_for(state="hidden", timeout=web._ACTION)
    _finish_edit(frame, field, row)
    return True


def _other_filters(frame: Frame, grid: Locator, *, dynamic: bool) -> list[str]:
    known = {name.casefold() for name in FILTERS}
    if not dynamic:
        labels = frame.locator('.gridBox[colindex="1"]').filter(has_text=re.compile(r"\S"))
        filter_rows = grid.locator(".gridBody .gridLine").filter(has=labels)
        if filter_rows.count() != len(FILTERS) + 1:
            raise web.ExportError("Состав быстрых настроек выплат изменился. Не удалось подтвердить все отборы.")
        return [name for name in FILTERS if name != "Подразделение"]
    _row(frame, grid, "Период")  # Вариант формы может отличаться, но период обязателен.
    found = []
    for row in grid.locator(".gridBody .gridLine").all():
        label = " ".join(row.locator('.gridBox[colindex="1"]').all_inner_texts()).strip()
        key = label.casefold()
        if key in {"период", "подразделение"}:
            continue
        if key in known:
            found.append(label)
            continue
        checkbox = row.locator('.gridBox[colindex="0"]')
        # У незнакомых строк безопасно принять только явно отключённый отбор.
        if web._checkbox_state(checkbox) != "clear":
            raise web.ExportError(
                f"Не удалось подтвердить отключение дополнительного отбора «{label or 'без названия'}»."
            )
    return found


def _filters(frame: Frame, grid: Locator, departments: tuple[str, ...], *, change: bool) -> bool:
    other_filters = _other_filters(frame, grid, dynamic=departments != DEPARTMENTS)
    row = _row(frame, grid, "Подразделение")
    comparison = row.locator('.gridBox[colindex="2"]')
    editor = web._id(frame, grid.get_attribute("id") + "Значение_i0")
    editing = (editor.is_visible() and row.evaluate("el => el.classList.contains('select')")
               and comparison.inner_text().strip() == "В списке")
    if change and editor.is_visible() and not editing:
        _finish_edit(frame, editor, row)
    changed = _checked(row, enabled=True, change=change)
    if comparison.inner_text().strip() != "В списке" and change:
        _set_list_mode(frame, grid, row)
        expect(comparison).to_have_text("В списке", timeout=web._ACTION)
        changed = True
    if comparison.inner_text().strip() != "В списке":
        raise web.ExportError("Для подразделения не подтверждено сравнение «В списке».")
    if _check_departments(frame, grid, row, departments, editing=editing, change=change):
        changed = True
    for name in other_filters:
        if _checked(_row(frame, grid, name), enabled=False, change=change):
            changed = True
    return changed


def _period(frame: Frame, grid: Locator, first: date, last: date) -> str:
    row = _row(frame, grid, "Период")
    _checked(row, enabled=True, change=True)
    field = row.locator('.gridBox[colindex="3"]')
    caption = field.inner_text().strip()
    if web._topup_display_period(caption, date.today()) == (first, last):
        return caption
    trigger = web._id(frame, grid.get_attribute("id") + "Значение_CB")
    for readback in (False, True):
        if not trigger.is_visible():
            field.dblclick(timeout=web._ACTION)
        web._choose_period(frame, trigger, first, last, readback=readback)
    # Зафиксировать редактирование ячейки, чтобы прочитать именно значение таблицы.
    row.locator('.gridBox[colindex="1"]').click(timeout=web._ACTION)
    caption = field.inner_text().strip()
    if not caption or web._topup_display_period(caption, date.today()) not in (None, (first, last)):
        raise web.ExportError("Поле периода не подтвердило выбранные даты.")
    return caption


def _generate(frame: Frame, prefix: str, stage) -> None:
    key = "__fin_report_" + uuid4().hex
    frame.evaluate(web._WATCH_REPORT, [
        prefix + "_Результат", key, "Итого", "Итого", [r"К\s+выплате"], ["Комиссия"],
    ])
    try:
        web._id(frame, prefix + "_ФормаСформировать").click(timeout=web._ACTION)
        stage(TITLE, f"Ожидание нового итога «{QIWI_PAYOUT_COLUMN}» после нажатия «Сформировать»")
        frame.wait_for_function("key => window[key]?.ready()", arg=key, polling=300, timeout=web._BUILD)
    except BrowserTimeout:
        raise web.ExportError(f"1С не показала новый итог с колонкой «{QIWI_PAYOUT_COLUMN}».") from None
    finally:
        frame.evaluate("key => {window[key]?.stop(); delete window[key]}", key)


def export_qiwi(
    page: Page, frame: Frame, directory: Path, first: date, last: date, *,
    stage=None, departments: tuple[str, ...] = DEPARTMENTS,
) -> None:
    stage = stage or web._stage
    action = stage(TITLE, "Открытие основного отчёта по выплатам через QIWI")
    path = None
    try:
        prefix = web._open(frame, TITLE, "ФормаСформировать", command_name=COMMAND)
        action = stage(TITLE, "Открытие быстрых настроек выплат")
        settings = _quick_settings(frame, prefix)
        description = "шести подразделений" if departments == DEPARTMENTS else "подразделений"
        action = stage(TITLE, f"Установка и проверка {description} для выплат")
        if _filters(frame, settings, departments, change=True):
            _filters(frame, settings, departments, change=False)
        action = stage(TITLE, "Установка и проверка периода выплат")
        caption = _period(frame, settings, first, last)
        action = stage(TITLE, "Формирование отчёта по выплатам через QIWI")
        _generate(frame, prefix, stage)
        action = stage(TITLE, "Проверка периода и отборов сформированного отчёта")
        period = _row(frame, settings, "Период")
        _checked(period, enabled=True, change=False)
        if period.locator('.gridBox[colindex="3"]').inner_text().strip() != caption:
            raise web.ExportError("Во время формирования изменился период выплат.")
        _filters(frame, settings, departments, change=False)
        action = stage(TITLE, "Выбор формата XLSX для отчёта по выплатам")
        window = web._title(frame, TITLE).get_attribute("id").removesuffix("headerTopLine_title")
        web._id(frame, window + "headerTopLine_cmd_SaveButton").click(timeout=web._ACTION)
        confirm = web._xlsx_confirm(frame)
        action = stage(TITLE, "Скачивание отчёта по выплатам через QIWI")
        path = web._download(page, confirm, directory, "qiwi")
        action = stage(TITLE, f"Проверка итога «{QIWI_PAYOUT_COLUMN}» в XLSX")
        try:
            read_driver_payout(path, first, last, departments=departments)
        except ValueError as exc:
            message = f"Скачанная книга не подтвердила итог «{QIWI_PAYOUT_COLUMN}» за выбранный период."
            if departments != DEPARTMENTS:
                message += f" {exc}"
            raise web.ExportError(message) from None
        path.replace(directory / "qiwi.xlsx")
    except Exception as exc:
        if path is not None:
            path.unlink(missing_ok=True)
        raise web._step_error(TITLE, action, exc) from None

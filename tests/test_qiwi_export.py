import tempfile
import unittest
from datetime import date
from pathlib import Path
from unittest.mock import patch

from playwright.sync_api import sync_playwright

import one_c_exports as web
import qiwi_export as qiwi
from chrome_support import requires_chrome
from payout_sources import GAMMA_QIWI_DEPARTMENTS


QIWI_ROWS = [
    ["Отбор:", 'Подразделение В списке "Аренда 1; Аренда 2; Выкуп; Выкуп 2; Аренда 3; Аренда 4"'],
    ["Номер QIWI", "Списано с баланса", "К выплате", "Комиссия"],
    ["Итого", -1234.50, 1200.25, 34.25],
]
GAMMA_QIWI_ROWS = [
    ["Отбор:", 'Подразделение В списке "Аренда; Прокат; Выкуп"'],
    QIWI_ROWS[1],
    ["Итого", -322, 310, 12],
]


# Сценарий дополняет тестовый веб-клиент в test_one_c_exports. Используется также
# в сквозной проверке финансового браузера с единым профилем.
QIWI_SCRIPT = r"""
function installQiwi() {
    const button = document.createElement('button');
    button.textContent = 'Отчет по выплатам через QIWI';
    button.onclick = showQiwi;
    funcPanel.append(button);
}
function showQiwi() {
    which = 'qiwi';
    window.qiwiDates ??= ['01.10.2026', '31.10.2026'];
    ui.innerHTML = '<h3 id="VW_page2headerTopLine_title">Отчет по выплатам через QIWI (Основной)</h3>' +
        '<button id="form77_ГруппаПользовательскиеНастройки#titleBtn" ' +
        'onclick="document.getElementById(\'form77_КомпоновщикНастроекПользовательскиеНастройки\').hidden = false">Быстрые настройки</button>' +
        '<div id="form77_КомпоновщикНастроекПользовательскиеНастройки" hidden><div class="gridBody"></div></div>' +
        '<button id="form77_ФормаСформировать" onclick="buildQiwi()">Сформировать</button>' +
        '<div id="form77_Результат">Прежний результат</div>' +
        '<button id="VW_page2headerTopLine_cmd_SaveButton" onclick="balanceDialog()">Сохранить</button>';
    renderQiwiSettings();
    funcPanel.hidden = true;
}
const qiwiUnits = ['Аренда 1', 'Аренда 2', 'Выкуп', 'Выкуп 2', 'Аренда 3', 'Аренда 4'];
function renderQiwiSettings() {
    const body = document.querySelector('#form77_КомпоновщикНастроекПользовательскиеНастройки .gridBody');
    const standardFilters = ['Период', 'Водитель', 'Электронный кошелек', 'Подразделение', 'Подразделение ТС', 'Номер qiwi', 'Источник'];
    for (const name of (window.qiwiFilterNames ?? standardFilters)) {
        const row = document.createElement('div');
        row.className = 'gridLine';
        body.append(row);
        const active = ['Период', 'Подразделение'].includes(name);
        row.innerHTML = '<div class="gridBox" colindex="0"><button check="true" class="checkbox zoomI' +
            (active ? ' select' : '') + '" onclick="this.classList.toggle(\'select\')">☐</button></div>' +
            '<div class="gridBox" colindex="1"></div>' + (name === 'Период' ? '' : '<div class="gridBox" colindex="2"></div>') +
            '<div class="gridBox" colindex="3"></div>';
        row.querySelector('[colindex="1"]').textContent = name;
        const cell = row.querySelector('[colindex="3"]');
        if (name === 'Период') {
            cell.id = 'qiwiPeriod';
            cell.textContent = qiwiDates.join(' — ');
            cell.ondblclick = () => {
                cell.innerHTML = '<button id="form77_КомпоновщикНастроекПользовательскиеНастройкиЗначение_CB" ' +
                    'onclick="pickQiwiDates()">…</button>';
            };
        } else if (name === 'Подразделение') {
            const comparison = row.querySelector('[colindex="2"]');
            const editor = 'form77_КомпоновщикНастроекПользовательскиеНастройки';
            comparison.textContent = window.qiwiMode || 'В списке';
            comparison.ondblclick = () => {
                window.qiwiComparisonEdits = (window.qiwiComparisonEdits || 0) + 1;
                row.classList.add('select', 'eActivityBack');
                const dropdown = document.createElement('button');
                dropdown.id = editor + 'ВидСравнения_DLB';
                dropdown.setAttribute('aria-label', 'Выбрать сравнение');
                comparison.append(dropdown);
                const menu = () => qiwiMenu(['В списке'], option => {
                    window.qiwiMode = comparison.textContent = option;
                });
                dropdown.onclick = () => {
                    window.qiwiModeArrowClicks = (window.qiwiModeArrowClicks || 0) + 1;
                    if (document.querySelector('#editDropDown')) dialog.replaceChildren();
                    else menu();
                };
                if (window.qiwiAutoPopupDelay !== undefined) {
                    setTimeout(() => {
                        if (dropdown.isConnected) menu();
                    }, window.qiwiAutoPopupDelay);
                }
            };
            window.qiwiSelected ??= [...(window.qiwiAvailableUnits ?? qiwiUnits)];
            const renderValue = (editing = false) => {
                cell.replaceChildren();
                const chipLimit = editing ? 1 : 2;
                const chipValues = window.qiwiNativeSuggestions
                    ? qiwiSelected.filter((value, index) => index === 0 || value === 'Выкуп')
                    : qiwiSelected;
                for (const value of chipValues) {
                    const chip = document.createElement('span');
                    chip.title = chip.textContent = value;
                    chip.className = 'chipsItem';
                    if (window.qiwiNativeSuggestions && cell.childElementCount >= chipLimit) chip.hidden = true;
                    cell.append(chip);
                }
                const remaining = qiwiSelected.length - Math.min(chipLimit, chipValues.length);
                if (window.qiwiNativeSuggestions && remaining > 0) {
                    const more = document.createElement('div');
                    more.id = editor + 'Значение_multipleValues_more';
                    more.className = 'chipsItem chipsMore flex-0-0-auto pointer';
                    more.dataset.btn = 'more';
                    more.dataset.limit = String(chipLimit);
                    more.title = 'Показать еще';
                    const count = document.createElement('span');
                    count.id = editor + 'Значение_multipleValues_count';
                    count.className = 'chipsTitle';
                    count.textContent = '+' + remaining;
                    more.append(count);
                    cell.append(more);
                }
                if (!cell.childNodes.length) cell.append(document.createElement('br'));
            };
            renderValue();
            cell.ondblclick = () => {
                if (document.getElementById(editor + 'Значение_i0')) {
                    window.qiwiRepeatDblclick = true;
                    return;
                }
                row.classList.add('select', 'eActivityBack');
                if (window.qiwiNativeSuggestions) renderValue(true);
                const inputs = document.createElement('div');
                inputs.id = 'qiwiEditor';
                body.parentElement.append(inputs);
                inputs.innerHTML = '<input id="' + editor + 'Значение_i0"><button id="' + editor + 'Значение_DLB">▾</button>';
                const input = inputs.querySelector('input');
                const pick = unit => {
                    const selected = qiwiSelected.includes(unit);
                    window.qiwiSelected = selected ? qiwiSelected.filter(value => value !== unit) : [...qiwiSelected, unit];
                    (window.qiwiToggled ??= []).push(unit);
                    inputs.remove();
                    renderValue();
                };
                const all = () => [...new Set([...(window.qiwiAvailableUnits ?? qiwiUnits), ...qiwiSelected])]
                    .filter(unit => unit !== window.qiwiOmittedUnit);
                const menu = choices => {
                    if (window.duplicateOption && choices.includes('Аренда 2')) choices.push('Аренда 2');
                    qiwiMenu(choices, pick, qiwiSelected);
                };
                if (window.qiwiOpenSuggestions) {
                    if (window.qiwiNativeSuggestions) {
                        input.value = window.qiwiDepartmentQuery ?? '';
                    } else input.readOnly = true;
                    menu(all().filter(unit => qiwiSelected.includes(unit) || unit.startsWith(input.value)));
                }
                inputs.querySelector('button').onclick = () => {
                    (window.qiwiListOpens ??= []).push(true);
                    setTimeout(() => menu(all()), 100);
                };
                input.oninput = () => {
                    (window.qiwiSearchInputs ??= []).push(input.value);
                    if (window.qiwiNativeSuggestions) window.qiwiDepartmentQuery = input.value;
                    menu(all().filter(unit => unit.startsWith(input.value)));
                };
                input.onkeydown = event => { if(event.key === 'Escape') dialog.replaceChildren() };
            };
            row.querySelector('[colindex="1"]').onclick = () => {
                document.getElementById('qiwiEditor')?.remove();
                renderValue();
            };
        }
    }
}
function qiwiMenu(entries, select, selected) {
    dialog.innerHTML = '<div class="cloudDD" id="editDropDown"><ul class="eddList"></ul></div>';
    if (selected || window.qiwiNativeComparison) {
        const surface = document.createElement('div');
        surface.className = 'surface';
        surface.style = 'position:fixed;inset:0;z-index:99';
        dialog.prepend(surface);
        dialog.querySelector('#editDropDown').style = 'position:fixed;top:5px;right:5px;background:white;z-index:100';
    }
    for (const entry of entries) {
        const item = document.createElement('li');
        if (selected) {
            const box = document.createElement('div');
            box.className = 'checkbox zoomI' + (selected.includes(entry) ? ' select' : '');
            item.append(box);
        }
        const label = document.createElement('span');
        label.className = 'eddText dots';
        label.textContent = window.qiwiPadDepartment === entry ? '\u00a0' + entry + '\u00a0' : entry;
        item.append(label);
        item.onclick = () => {select(entry); dialog.replaceChildren()};
        dialog.querySelector('ul').append(item);
    }
    if (window.qiwiNativeSuggestions && selected) {
        const hint = document.createElement('li');
        hint.innerHTML = '<span class="eddText dots">Нажмите +(создать)</span>';
        dialog.querySelector('ul').append(hint);
    }
}
function pickQiwiDates() {
    dialog.innerHTML = '<input id="form7_DateBegin_i0"><input id="form7_DateEnd_i0">' +
        '<button id="form7_Select" onclick="saveQiwiDates()">Выбрать</button>';
    [form7_DateBegin_i0.value, form7_DateEnd_i0.value] = qiwiDates;
}
function saveQiwiDates() {
    window.qiwiDates = [form7_DateBegin_i0.value, form7_DateEnd_i0.value];
    (window.qiwiSelections ??= []).push([...qiwiDates]);
    qiwiPeriod.textContent = qiwiDates.join(' — ');
    dialog.innerHTML = '';
}
function buildQiwi() {
    window.qiwiBuilt = true;
    window.qiwiBuiltDepartments = [...qiwiSelected];
    form77_Результат.innerHTML = '<table><tr><th>Номер QIWI</th><th>Списано с баланса</th><th>К выплате</th><th>Комиссия</th></tr>' +
        '<tr><td>Итого</td><td>-1234,50</td><td>1200,25</td><td>34,25</td></tr></table>';
}
installQiwi();
"""


@requires_chrome()
class QiwiExport(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.driver = sync_playwright().start()
        cls.addClassCleanup(cls.driver.stop)
        cls.browser = cls.driver.chromium.launch(channel="chrome", headless=True)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.context = self.browser.new_context(accept_downloads=True)
        self.addCleanup(self.context.close)
        self.page = self.context.new_page()
        self.page.route("**/*", lambda route: route.abort())
        self.frame = self.page.main_frame
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.directory = Path(tmp.name)

    def fixture(self, rows=None):
        from test_one_c_exports import HTML, encoded_book

        self.page.set_content(HTML if "function showQiwi()" in HTML else HTML.replace("</script>", QIWI_SCRIPT + "\n</script>"))
        self.page.evaluate("data => window.files = {qiwi: data}", encoded_book(QIWI_ROWS if rows is None else rows))

    def collect(self, **options):
        stages = []

        def stage(report, action):
            stages.append((report, action))
            return action

        qiwi.export_qiwi(
            self.page, self.frame, self.directory, date(2026, 10, 1), date(2026, 10, 31), stage=stage, **options,
        )
        return stages

    def test_uses_six_preselected_departments_and_validates_download(self):
        self.fixture()
        stages = self.collect()
        self.assertEqual([path.name for path in self.directory.iterdir()], ["qiwi.xlsx"])
        self.assertTrue(self.page.evaluate("qiwiBuilt"))
        self.assertTrue(all(report == qiwi.TITLE for report, action in stages))
        self.assertTrue(any("Скачивание" in action for report, action in stages))
        self.assertTrue(any("Проверка итога «К выплате»" in action for report, action in stages))

    def test_failed_book_keeps_previous_export_and_retry_replaces_it(self):
        from test_one_c_exports import encoded_book

        self.fixture([QIWI_ROWS[0], ["Номер QIWI", "Списано с баланса"], ["Итого", -1234.50]])
        saved = self.directory / "qiwi.xlsx"
        saved.write_bytes(b"prior")
        with self.assertRaisesRegex(web.ExportError, "Скачанная книга.*«К выплате»"):
            self.collect()
        self.assertEqual(list(self.directory.iterdir()), [saved])
        self.assertEqual(saved.read_bytes(), b"prior")
        self.page.evaluate("data => window.files.qiwi = data", encoded_book(QIWI_ROWS))
        self.collect()
        self.assertTrue(saved.read_bytes().startswith(b"PK"))

    def test_disables_other_filters_and_enables_department(self):
        self.fixture()
        self.page.evaluate("""() => {
            showQiwi();
            document.querySelectorAll('.checkbox').forEach(box => box.classList.toggle('select'));
        }""")
        self.collect()
        enabled = self.page.locator('.gridLine:has(.checkbox.select) [colindex="1"]').all_inner_texts()
        self.assertEqual(enabled, ["Период", "Подразделение"])

    def test_rejects_filters_changed_during_generation(self):
        self.fixture()
        self.page.evaluate("""() => {
            const build = buildQiwi;
            window.buildQiwi = function () {
                build();
                const chip = document.querySelector('.chipsItem[title="Выкуп 2"]');
                chip.title = 'Выкуп';
            };
        }""")
        with self.assertRaisesRegex(web.ExportError, "обнаружены одинаковые названия"):
            self.collect()
        self.assertFalse(list(self.directory.iterdir()))

    def test_rebuilds_wrong_mode_and_list_selecting_exact_names(self):
        self.fixture()
        self.page.evaluate("() => {window.qiwiMode='Равно'; window.qiwiSelected=['Другое', 'Выкуп 2']}")
        self.collect()
        self.assertCountEqual(self.page.evaluate("qiwiSelected"), qiwi.DEPARTMENTS)
        self.assertEqual(self.page.evaluate("qiwiMode"), "В списке")
        self.assertEqual(self.page.evaluate("qiwiModeArrowClicks"), 1)

    def test_uses_comparison_popup_opened_by_double_click(self):
        self.fixture()
        self.page.evaluate("() => {window.qiwiMode='Равно'; window.qiwiAutoPopupDelay=220}")
        self.collect()
        self.assertEqual(self.page.evaluate("qiwiMode"), "В списке")
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiModeArrowClicks)"))

    def test_gamma_resumes_active_comparison_with_native_popup(self):
        self.fixture(GAMMA_QIWI_ROWS)
        self.page.evaluate("""units => {
            window.qiwiAvailableUnits = units;
            window.qiwiMode = 'Равно';
            window.qiwiAutoPopupDelay = 0;
            window.qiwiNativeComparison = true;
            showQiwi();
            document.getElementById('form77_ГруппаПользовательскиеНастройки#titleBtn').click();
        }""", GAMMA_QIWI_DEPARTMENTS)
        self.page.get_by_text("Равно", exact=True).dblclick()
        self.page.locator("#editDropDown.cloudDD").get_by_text("В списке", exact=True).wait_for()

        self.collect(departments=GAMMA_QIWI_DEPARTMENTS)

        self.assertEqual(self.page.evaluate("qiwiMode"), "В списке")
        self.assertEqual(self.page.evaluate("qiwiComparisonEdits"), 1)
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiModeArrowClicks)"))
        self.assertCountEqual(self.page.evaluate("qiwiBuiltDepartments"), GAMMA_QIWI_DEPARTMENTS)
        self.assertEqual([path.name for path in self.directory.iterdir()], ["qiwi.xlsx"])

    def test_selects_exact_departments_in_already_open_list_without_typing(self):
        self.fixture()
        self.page.evaluate("() => {window.qiwiSelected=['Аренда 2']; window.qiwiOpenSuggestions=true}")
        self.collect()
        self.assertCountEqual(self.page.evaluate("qiwiSelected"), qiwi.DEPARTMENTS)

    def native_department_editor(self, *, editing=False, replace_business=False, incomplete_popup=False):
        self.fixture()
        self.page.evaluate("""([editing, replaceBusiness, incompletePopup]) => {
            window.qiwiNativeSuggestions = true;
            window.qiwiOpenSuggestions = editing;
            window.qiwiSelected = ['Аренда 2', 'Аренда 1', 'Выкуп', 'Выкуп 2', 'Аренда 3', 'Аренда 4'];
            if (replaceBusiness) qiwiSelected[1] = 'Аренда';
            if (incompletePopup) {
                window.qiwiOmittedUnit = 'Аренда';
                qiwiSelected.push(qiwiOmittedUnit);
            }
            showQiwi();
            document.getElementById('form77_ГруппаПользовательскиеНастройки#titleBtn').click();
            if (editing) {
                window.qiwiDepartmentQuery = 'ь ещеПоказать еще';
                const row = [...document.querySelectorAll('.gridLine')].find(row =>
                    row.querySelector('[colindex="1"]').textContent === 'Подразделение');
                row.querySelector('[colindex="3"]').dispatchEvent(new MouseEvent('dblclick'));
            }
        }""", [editing, replace_business, incomplete_popup])

    def assert_native_department_export(self, toggled):
        self.collect()
        self.assertCountEqual(self.page.evaluate("qiwiBuiltDepartments"), qiwi.DEPARTMENTS)
        self.assertCountEqual(self.page.evaluate("window.qiwiToggled ?? []"), toggled)
        self.assertEqual(self.page.evaluate("(window.qiwiSearchInputs ?? []).filter(Boolean)"), [])
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiDepartmentQuery)"))
        self.assertEqual(self.page.locator("#qiwiEditor, #editDropDown").count(), 0)
        self.assertEqual([path.name for path in self.directory.iterdir()], ["qiwi.xlsx"])

    def test_native_more_chip_is_not_a_department_or_a_search_term(self):
        self.native_department_editor()
        self.assertEqual(self.page.locator('.chipsItem:visible').all_inner_texts(), ['Аренда 2', 'Выкуп', '+4'])
        self.assertEqual(self.page.locator('.chipsItem:not(.chipsMore)').evaluate_all(
            'chips => chips.map(chip => chip.title)'), ['Аренда 2', 'Выкуп'])
        self.page.evaluate("() => {window.qiwiPadDepartment = 'Выкуп'}")
        self.assert_native_department_export([])

    def test_native_editor_resumes_with_stale_search_and_correct_departments(self):
        self.native_department_editor(editing=True)
        self.assertEqual(self.page.locator('.chipsItem:visible').all_inner_texts(), ['Аренда 2', '+5'])
        self.assertEqual(self.page.locator('#qiwiEditor input').input_value(), 'ь ещеПоказать еще')
        self.assertTrue(self.page.get_by_text('Нажмите +(создать)', exact=True).is_visible())
        self.assert_native_department_export([])

    def test_native_editor_replaces_only_the_unexpected_department(self):
        self.native_department_editor(editing=True, replace_business=True)
        self.assert_native_department_export(["Аренда", "Аренда 1"])

    def test_native_editor_rejects_an_incomplete_popup_when_the_counter_includes_an_extra_department(self):
        self.native_department_editor(editing=True, incomplete_popup=True)
        self.assertCountEqual(self.page.evaluate("qiwiSelected"), [*qiwi.DEPARTMENTS, "Аренда"])
        self.assertEqual(self.page.locator('.chipsMore').inner_text(), '+6')
        selected = self.page.locator('#editDropDown .checkbox.select + .eddText')
        self.assertCountEqual(selected.all_inner_texts(), qiwi.DEPARTMENTS)
        with self.assertRaisesRegex(web.ExportError, "Список с флажками не подтвердил полный состав"):
            self.collect()
        self.assertEqual(self.page.evaluate("window.qiwiToggled ?? []"), [])
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiBuilt)"))
        self.assertEqual(list(self.directory.iterdir()), [])

    def start_in_editor(self, *, popup, extra=False):
        self.fixture()
        self.page.evaluate("""([popup, extra]) => {
            window.qiwiOpenSuggestions = popup;
            window.qiwiSelected = qiwiUnits.filter(v => v !== 'Аренда 1');
            if (extra) qiwiSelected.push('Аренда');
            showQiwi();
            document.getElementById('form77_ГруппаПользовательскиеНастройки#titleBtn').click();
            const row = [...document.querySelectorAll('.gridLine')].find(r => r.querySelector('[colindex="1"]').textContent === 'Подразделение');
            row.querySelector('[colindex="3"]').dispatchEvent(new MouseEvent('dblclick'));
        }""", [popup, extra])

    def test_resumes_active_editor_with_open_popup_and_removes_only_extra(self):
        self.start_in_editor(popup=True, extra=True)
        self.collect()
        self.assertEqual(self.page.evaluate("qiwiToggled"), ["Аренда", "Аренда 1"])
        self.assertCountEqual(self.page.evaluate("qiwiSelected"), qiwi.DEPARTMENTS)
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiRepeatDblclick)"))

    def test_resumes_active_editor_with_hidden_popup(self):
        self.start_in_editor(popup=False)
        self.collect()
        self.assertEqual(self.page.evaluate("qiwiListOpens.length"), 1)
        self.assertEqual(self.page.evaluate("qiwiToggled"), ["Аренда 1"])
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiRepeatDblclick)"))

    def test_rejects_ambiguous_department_suggestions_before_build(self):
        self.fixture()
        self.page.evaluate("() => {window.duplicateOption=true; window.qiwiSelected=['Аренда 1']}")
        with self.assertRaises(web.ExportError):
            self.collect()
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiBuilt)"))
        self.assertFalse(list(self.directory.iterdir()))

    def test_unknown_active_filter_prevents_generation(self):
        self.fixture()
        self.page.evaluate("""() => {
            showQiwi();
            const body = document.querySelector('.gridBody');
            const extra = body.querySelector('.gridLine').cloneNode(true);
            extra.querySelector('[colindex="1"]').textContent = 'Дополнительное условие';
            body.append(extra);
        }""")
        with self.assertRaisesRegex(web.ExportError, "все отборы"):
            self.collect()
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiBuilt)"))

    def test_gamma_selects_three_departments_in_a_different_form(self):
        self.fixture(GAMMA_QIWI_ROWS)
        self.page.evaluate("""units => {
            window.qiwiAvailableUnits = units;
            window.qiwiSelected = ['Выкуп', 'Стороннее'];
            window.qiwiFilterNames = ['Подразделение', 'Другой параметр', 'Период', 'Источник'];
        }""", GAMMA_QIWI_DEPARTMENTS)

        self.collect(departments=GAMMA_QIWI_DEPARTMENTS)

        self.assertCountEqual(self.page.evaluate("qiwiSelected"), GAMMA_QIWI_DEPARTMENTS)
        self.assertEqual(self.page.evaluate("qiwiToggled"), ["Стороннее", "Аренда", "Прокат"])
        self.assertEqual([path.name for path in self.directory.iterdir()], ["qiwi.xlsx"])

    def test_gamma_rejects_an_unknown_hidden_enabled_filter_before_generation(self):
        self.fixture(GAMMA_QIWI_ROWS)
        self.page.evaluate("""units => {
            window.qiwiAvailableUnits = units;
            window.qiwiFilterNames = ['Период', 'Подразделение', 'Другой параметр'];
            showQiwi();
            const unknown = Array.from(document.querySelectorAll('.gridLine')).at(-1);
            unknown.querySelector('.checkbox').classList.add('select');
            unknown.hidden = true;
        }""", GAMMA_QIWI_DEPARTMENTS)

        with self.assertRaisesRegex(web.ExportError, "отключение дополнительного отбора «Другой параметр»"):
            self.collect(departments=GAMMA_QIWI_DEPARTMENTS)
        self.assertFalse(self.page.evaluate("Boolean(window.qiwiBuilt)"))
        self.assertFalse(list(self.directory.iterdir()))

    def test_waits_for_fresh_total_and_payout_column(self):
        self.page.set_content("""
            <button id="form1_ФормаСформировать" onclick="refresh()">Сформировать</button>
            <div id="form1_Результат"><b>К выплате</b><p>Итого 99</p></div>
            <script>function refresh() {
                const result = document.getElementById('form1_Результат');
                function render(header, total) {
                    result.innerHTML = '<b>' + header + '</b><p>Итого ' + total + '</p>';
                }
                setTimeout(() => render('Списано с баланса', 111), 100);
                setTimeout(() => render('К<br>выплате', 144), 700);
            }</script>""")
        stages = []
        qiwi._generate(self.frame, "form1", lambda *args: stages.append(args))
        self.assertEqual(self.page.locator("p").inner_text(), "Итого 144")
        self.assertEqual(self.page.locator("b").inner_text().split(), ["К", "выплате"])
        self.assertEqual(stages[0][0], qiwi.TITLE)

    def test_cached_payout_is_never_downloaded(self):
        self.page.set_content("""
            <button id="form1_ФормаСформировать">Сформировать</button>
            <div id="form1_Результат"><b>К выплате</b><p>Итого 99</p></div>""")
        with patch.object(web, "_BUILD", 500), self.assertRaisesRegex(web.ExportError, "новый итог"):
            qiwi._generate(self.frame, "form1", lambda *args: None)
        self.assertFalse(list(self.directory.iterdir()))

    def test_arbitrary_period_read_back_from_calendar(self):
        self.fixture()
        qiwi.export_qiwi(self.page, self.frame, self.directory, date(2024, 2, 28), date(2024, 3, 1))
        self.assertEqual(self.page.evaluate("qiwiSelections"), [["28.02.2024", "01.03.2024"]] * 2)
        self.assertTrue((self.directory / "qiwi.xlsx").is_file())

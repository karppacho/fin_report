import base64
import io
import json
import tempfile
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from runpy import run_path
from unittest.mock import patch
from urllib.parse import urlsplit

from openpyxl import Workbook, load_workbook
from playwright.sync_api import sync_playwright

import one_c_exports as exports
import qiwi_export
import receipts_export
import report_amounts
from chrome_support import requires_chrome
from one_c_config import ORIGIN, read_origin
from payout_sources import GAMMA_QIWI_DEPARTMENTS, read_driver_payout
from test_qiwi_export import GAMMA_QIWI_ROWS, QIWI_ROWS, QIWI_SCRIPT
from test_receipts_export import with_receipts_fixture
from test_report_amounts import write_balance


def encoded_book(rows):
    wb = Workbook()
    for row in rows:
        wb.active.append(row)
    buf = io.BytesIO()
    wb.save(buf)
    wb.close()
    return base64.b64encode(buf.getvalue()).decode()


def write_payout_files(folder, day):
    receipts = [
        ["Приходный кассовый ордер"],
        ["Дата", "Номер", "Сумма", "Описание"],
        [day, "001", 3200.30, "ТС №123 — Страховая выплата по ДТП"],
        [day, "002", 50, "Другие поступления"],
    ]
    for name, rows in (("qiwi.xlsx", QIWI_ROWS), ("receipts.xlsx", receipts)):
        wb = Workbook()
        for row in rows:
            wb.active.append(row)
        wb.save(folder / name)
        wb.close()


TOPUP_ROWS = [
    ["Электронный кошелек", "Внесено", "Поступило на баланс", "Комиссия", None, None],
    [None, None, None, "Общая", "Парка", "Платежной системы"],
    ["Тестовый кошелек", 1000000, 996297.25, 3702.75, 2468.50, 1234.25],
    ["Итого", 1000000, 996297.25, 3702.75, 2468.50, 1234.25],
]


# Каждый год содержит одинаковую кнопку «Фев». Значения полей дат переводятся
# в выбранный период самим календарём, даже если редакторы скрыты по умолчанию.
GRID = """() => {
    window.clickedYears = [];
    window.pick = () => {
        periodFields();
        for (const input of dialog.querySelectorAll('input')) {
            input.hidden = true;
            input.readOnly = true;
        }
        const switcher = document.createElement('button');
        switcher.id = 'form7_SwitchText';
        switcher.innerText = 'Показать произвольный период';
        switcher.onclick = () => dialog.querySelectorAll('input').forEach(e => {
            e.hidden = false;
            e.readOnly = false;
        });
        dialog.append(switcher);
        const grid = document.createElement('div');
        grid.id = 'form7_PeriodValue_div';
        dialog.append(grid);
        for (const year of [2023, 2024, 2025]) {
            const heading = document.createElement('b');
            heading.textContent = String(year);
            grid.append(heading);
            for (const name of ['Янв', 'Фев', 'Мар']) {
                const button = document.createElement('button');
                button.textContent = name;
                button.onclick = () => {
                    window.clickedYears.push([year, name]);
                    form7_DateBegin_i0.value = '01.02.' + year;
                    form7_DateEnd_i0.value = (year === 2024 && !window.wrongEnd ? '29':'28') + '.02.' + year;
                };
                grid.append(button);
            }
        }
    };
}"""


# Статический ответ Playwright на навигацию. Все клики и загрузки выполняются в изолированном Chrome.
HTML = """<!doctype html><meta charset=utf-8>
<div id=favsCell><button onclick="showCash()">Движение по кассе</button></div>
<div id=themesCell>
    <button id=themesCell_theme_0 class=themeBox onclick="openSection(this.textContent)">Отчеты</button>
    <button id=themesCell_theme_1 class=themeBox onclick="openSection(this.textContent)">Банк и касса</button>
</div>
<div id=funcPanel class=panel hidden>
    <button id=funcPanel_cmd_panelClose title="Закрыть" onclick="funcPanel.hidden=true">Закрыть</button>
    <div id=cmd_0_1 class=functionItem onclick="showBalance()"><span id=cmd_0_1_txt class="functionItemBox hover-line">Отчет по разделам баланса по ТС</span></div>
    <div id=cmd_0_2 class=functionItem><span id=cmd_0_2_txt class="functionItemBox hover-line">Отчет по пополнениям через терминал</span></div>
    <div id=cmd_0_3 class=functionItem><span id=cmd_0_3_txt class="functionItemBox hover-line">Отчет по списаниям повреждений и депозитов/пополнениям</span></div>
    <div id=cmd_0_16 class=functionItem data-section="Банк и касса" onclick="showTopups()"><span id=cmd_0_16_txt class="functionItemBox hover-line">Отчет по пополнениям</span></div>
</div>
<main id=page2></main><div id=dialog></div>
<script>
const ui = document.getElementById('page2');
let which;
window.reportMenuActions = [];
function openSection(section) {
    reportMenuActions.push(section);
    if (!funcPanel.hidden && funcPanel.dataset.section === section) {
        funcPanel.hidden = true;
        return;
    }
    funcPanel.dataset.section = section;
    for (const tab of themesCell.children) tab.classList.toggle('select', tab.textContent === section);
    for (const command of funcPanel.querySelectorAll(':scope > :not(#funcPanel_cmd_panelClose)')) {
        command.hidden = (command.dataset.section || 'Отчеты') !== section;
    }
    funcPanel.hidden = false;
}
funcPanel.addEventListener('click', event => {
    const command = event.target.closest('.functionItem,button:not(#funcPanel_cmd_panelClose)');
    if (command) reportMenuActions.push(command.textContent.trim());
}, true);
function showCash() {
    which = 'cash';
    ui.innerHTML = `<h3 id="VW_page2headerTopLine_title">Движение по кассе</h3>
    <input id="form48_Отбор_ДатаОперации_i0" value="01.10.2026 - 31.10.2026">
    <span id="form48_Отбор_РучнаяКорректировка" class="checkbox"></span>
    <button id="form48_Отбор_ДатаОперации_CB" onclick="pick()">Выбрать период</button>
    <div id="form48_Список">Октябрь</div>
    <button id="form48_ФормаСохранитьВExcel" onclick="cashDialog()">Сохранить в Excel</button>`;
}
function showBalance() {
    which = 'balance';
    ui.innerHTML = `<h3 id="VW_page2headerTopLine_title">Отчет по разделам баланса по ТС</h3>
    <input id="form11_ДатаНачала_i0" value="01.10.2026  0:00:00">
    <input id="form11_ДатаОкончания_i0" value="31.10.2026 23:59:59">
    <input id="form11_КомпоновщикНастроекПользовательскиеНастройкиЭлемент3Использование_i0" type="checkbox">
    <button id="form11_ВыбратьПериод" onclick="pick()">Выбрать период</button>
    <button id="form11_ФормаСформировать" onclick="refresh()">Сформировать</button>
    <div id="form11_Результат">Прежний результат</div>
    <button id="VW_page2headerTopLine_cmd_SaveButton" onclick="balanceDialog()">Сохранить</button>`;
    funcPanel.hidden = true;
}
function showTopups() {
    which = 'topups';
    const setting = 'form22_КомпоновщикНастроекПользовательскиеНастройкиЭлемент';
    const filters = Array.from({length: 5}, (_, n) => {
        const id = setting + (n + 1);
        return '<span class="checkbox zoomI" id="' + id + 'Использование"></span><input id="' + id + 'Значение_i0">';
    }).join('');
    ui.innerHTML = '<h3 id="VW_page2headerTopLine_title">Отчет по пополнениям (Основной)</h3>' +
        '<input id="' + setting + '0Значение_i0" value="Прошлый месяц">' +
        '<button id="' + setting + '0Значение_CB" onclick="pick()">…</button>' + filters +
        '<button id="form22_ФормаСформировать" onclick="refreshTopups()">Сформировать</button>' +
        '<div id="form22_Результат">Прежний результат</div>' +
        '<button id="VW_page2headerTopLine_cmd_SaveButton" onclick="balanceDialog()">Сохранить</button>';
    window.topupDates = ['01.10.2026', '31.10.2026'];
    if (window.topupCaption) document.getElementById(setting + '0Значение_i0').value = window.topupCaption;
    window.topupsBuilt = false;
    if (window.topupFilter) document.getElementById(setting + '5Использование').classList.add('selected');
    funcPanel.hidden = true;
}
function refreshTopups() {
    form22_Результат.innerText = 'Формирование';
    setTimeout(() => {
        form22_Результат.innerHTML = '<table><tr><th>Комиссия</th><th>Парка</th><th>Платежной системы</th></tr>' +
            '<tr><td>Итого</td><td>2 468,50</td><td>1 234,25</td></tr></table>';
        window.topupsBuilt = true;
    }, 150);
}
function refresh() {
    if (window.keepOld) return;
    form11_Результат.innerText = 'Отчет не сформирован ...';
    setTimeout(() => {
        const html = '<table><tr><td>Начислено</td><td>Оплата</td></tr><tr><td>Итого количество ТС 2&nbsp;607</td></tr></table>';
        if (window.framedResult) {
            const iframe = document.createElement('iframe');
            iframe.srcdoc = html;
            form11_Результат.replaceChildren(iframe);
        } else {
            form11_Результат.innerHTML = html;
        }
        window.finished = true;
    }, 650);
}
function pick() {
    dialog.innerHTML = '<button id="form7_SwitchText" onclick="periodFields()">Показать произвольный период</button>';
}
function periodFields() {
    dialog.innerHTML = '<input id="form7_DateBegin_i0"><input id="form7_DateEnd_i0"><button id="form7_Select" onclick="applyDates()">Выбрать</button>';
    if (which === 'topups') {
        [form7_DateBegin_i0.value, form7_DateEnd_i0.value] = window.topupDates;
    }
}
function applyDates(){
    const a = form7_DateBegin_i0.value;
    const b = form7_DateEnd_i0.value;
    (window.appliedDates ??= []).push([which, a, b]);
    if(which === 'cash'){
        form48_Отбор_ДатаОперации_i0.value = a === b && window.compactDay ? a : a + ' - ' + b;
        setTimeout(() => form48_Список.innerText = 'Выбранный период', 150);
    } else if (which === 'topups') {
        window.topupDates = [a, window.wrongSavedTopupEnd ? '01.01.2000' : b];
        document.getElementById('form22_КомпоновщикНастроекПользовательскиеНастройкиЭлемент0Значение_i0').value = a + ' — ' + b;
    } else {
        form11_ДатаНачала_i0.value = a + '  0:00:00';
        form11_ДатаОкончания_i0.value = b + (window.wrongTime ? ' 12:00:00' : ' 23:59:59');
    }
    dialog.innerHTML = '';
}
function cashDialog(){
    dialog.innerHTML = '<h3>Выберите поля к выгрузке</h3><button id=form72_ФормаОк onclick="downloadBook()">ОК</button>';
}
function balanceDialog(){
    window.savedBeforeReady = !window.finished;
    dialog.innerHTML = `<input id="form98_FileType_i0" value="PDF">
        <button id="form98_FileType_DLB" onclick="choices.hidden=false">Тип</button>
        <button id="choices" hidden onclick="form98_FileType_i0.value=this.innerText;this.hidden=true">Лист Excel2007-2010 (*.xlsx)</button>
        <button id="form98_OK" onclick="downloadBook()">OK</button>`;
}
function downloadBook(){
    if (which === 'balance') window.savedBalanceDates = [form11_ДатаНачала_i0.value, form11_ДатаОкончания_i0.value];
    if (which === 'topups') window.savedTopupsAfterBuild = window.topupsBuilt;
    const a=document.createElement('a');
    a.href='data:application/octet-stream;base64,'+window.files[which];
    a.download=which+'.xlsx'; a.click();
    dialog.innerHTML='';
}
</script>"""

HTML = with_receipts_fixture(HTML.replace("</script>", QIWI_SCRIPT + "\n</script>"))


class DatabaseUrls(unittest.TestCase):
    def test_local_origin_is_optional_and_cannot_contain_credentials_or_paths(self):
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "one_c_origin.txt"
            self.assertEqual(read_origin(path), "https://one-c.example.invalid:8443")
            path.write_text("https://server.example.test:8443/\n", encoding="utf-8-sig")
            self.assertEqual(read_origin(path), "https://server.example.test:8443")
            for bad in ("http://server.test", "https://user@example.test", "https://server.test/db",
                        "https://server.test?key=value", "https://server.test:99999", ""):
                path.write_text(bad, encoding="utf-8")
                with self.subTest(bad=bad), self.assertRaises(ValueError):
                    read_origin(path)

    def test_database_urls_match_entry_and_language_paths(self):
        for root, target in (("Alpha", exports.ALPHA_URL), ("Beta", exports.BETA_URL),
                             ("Gamma", exports.GAMMA_URL)):
            for suffix in ("", "/", "/ru/", "/ru/?lang=ru#e1cib"):
                with self.subTest(root=root, suffix=suffix):
                    self.assertTrue(exports.matches_database(f"{ORIGIN}/{root}{suffix}", target))

    def test_database_urls_reject_other_bases_and_origins(self):
        host = urlsplit(ORIGIN)
        other_port = 9443 if host.port != 9443 else 8443
        for url in (exports.ALPHA_URL, f"{ORIGIN}/Beta-other/",
                    f"{ORIGIN}/other/Beta/", f"https://{host.hostname}:{other_port}/Beta/",
                    f"http://{host.netloc}/Beta/", "https://other.example.invalid/Beta/"):
            with self.subTest(url=url):
                self.assertFalse(exports.matches_database(url, exports.BETA_URL))


@requires_chrome()
class WebExports(unittest.TestCase):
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
        self.page.route("**/*", lambda route: route.fulfill(body=HTML, content_type="text/html; charset=utf-8"))
        self.page.goto(exports.ALPHA_URL)
        files = {"cash": encoded_book([["Дата операции"], ["01.02.2024"], ["29.02.2024"]]),
                 "balance": encoded_book([["ТС"], [], ["Итого количество ТС 2"]]),
                 "topups": encoded_book(TOPUP_ROWS), "qiwi": encoded_book(QIWI_ROWS)}
        self.page.evaluate("f => window.files = f", files)
        tmp = tempfile.TemporaryDirectory()
        self.addCleanup(tmp.cleanup)
        self.directory = Path(tmp.name)

    def test_five_exports_for_leap_february_keep_two_path_contract(self):
        cash, balances = exports.export_month(self.page, date(2024, 2, 11), self.directory)
        self.assertEqual(set(self.directory.iterdir()), {cash, balances, self.directory / "topups.xlsx",
                                                       self.directory / "qiwi.xlsx", self.directory / "receipts.xlsx"})
        self.assertTrue(self.page.evaluate("savedTopupsAfterBuild"))
        self.assertIs(self.page.evaluate("savedBeforeReady"), False)
        self.assertEqual(self.page.evaluate("savedBalanceDates[1]"), "29.02.2024 23:59:59")

    def gamma_fixture(self):
        gamma = self.context.new_page()
        workspace_url = exports.GAMMA_URL + "?fixture"
        entry = (f'<iframe src="{exports.ALPHA_URL}"></iframe>'
                 f'<iframe src="{workspace_url}"></iframe>')
        gamma.route("**/*", lambda route: route.fulfill(
            body=entry if route.request.url == exports.GAMMA_URL else HTML,
            content_type="text/html; charset=utf-8",
        ))
        gamma.goto(exports.GAMMA_URL)
        frame = gamma.frame(url=workspace_url)
        files = {
            "cash": encoded_book([["Дата операции"], ["28.02.2024"]]),
            "balance": encoded_book([["ТС"], [], ["Итого количество ТС 3"]]),
            "topups": encoded_book(TOPUP_ROWS),
            "qiwi": encoded_book(GAMMA_QIWI_ROWS),
        }
        frame.evaluate("([files, departments]) => {window.files = files; window.qiwiAvailableUnits = departments}",
                       [files, GAMMA_QIWI_DEPARTMENTS])
        return gamma, frame

    def test_gamma_collects_five_sources_from_its_own_frame_with_shared_progress(self):
        gamma, frame = self.gamma_fixture()
        folder = self.directory / "gamma"
        status = self.directory / "progress.json"
        messages = []
        original_stage = exports._stage

        def observed(report, action):
            result = original_stage(report, action)
            messages.append(json.loads(status.read_text(encoding="utf-8"))["message"])
            return result

        first, last = date(2024, 2, 1), date(2024, 2, 29)
        with patch.object(exports, "_stage", side_effect=observed):
            cash, balance = exports.export_gamma_period(gamma, first, last, folder)
        self.assertEqual(set(folder.iterdir()), {cash, balance, folder / "topups.xlsx", folder / "qiwi.xlsx",
                                                 folder / "receipts.xlsx"})
        self.assertEqual(read_driver_payout(folder / "qiwi.xlsx", first, last, departments=GAMMA_QIWI_DEPARTMENTS), 310)
        self.assertEqual(frame.evaluate("savedBalanceDates[1]"), "29.02.2024 23:59:59")
        self.assertEqual(frame.evaluate("qiwiDates"), ["01.02.2024", "29.02.2024"])
        self.assertEqual(gamma.frame(url=exports.ALPHA_URL).evaluate("reportMenuActions"), [])
        self.assertEqual(self.page.evaluate("reportMenuActions"), [])
        self.assertTrue(all("Gamma" in message for message in messages), messages)
        self.assertFalse(status.exists())

    def test_gamma_rejects_another_database_before_opening_forms(self):
        day = date(2024, 2, 1)
        folder = self.directory / "gamma"
        with self.assertRaisesRegex(exports.ExportError, "Gamma.*рабочую вкладку Gamma"):
            exports.export_gamma_period(self.page, day, day, folder)
        self.assertEqual(self.page.evaluate("reportMenuActions"), [])
        self.assertFalse(list(folder.iterdir()))
        self.assertFalse((self.directory / "progress.json").exists())

    def test_gamma_discards_staged_exports_if_tab_changes_database_after_qiwi(self):
        gamma, _ = self.gamma_fixture()
        folder = self.directory / "gamma"
        original_download = exports._download

        def change_database_after_download(page, confirm, directory, label):
            path = original_download(page, confirm, directory, label)
            if label == "qiwi":
                page.evaluate("url => history.replaceState(null, '', url)", exports.ALPHA_URL)
            return path

        with patch.object(exports, "_download", side_effect=change_database_after_download):
            with self.assertRaisesRegex(exports.ExportError, "Gamma.*остались в выбранной базе"):
                exports.export_gamma_period(gamma, date(2024, 2, 1), date(2024, 2, 29), folder)
        self.assertFalse(list(folder.iterdir()))
        self.assertFalse((self.directory / "progress.json").exists())

    def test_gamma_loaded_from_source_preserves_specific_qiwi_filter_error(self):
        gamma, frame = self.gamma_fixture()
        frame.evaluate("book => window.files.qiwi = book", encoded_book(QIWI_ROWS))
        folder = self.directory / "gamma"
        from_source = run_path(str(Path(exports.__file__)))
        with self.assertRaisesRegex(from_source["ExportError"], "Gamma.*Отбор QIWI.*Аренда, Прокат, Выкуп"):
            from_source["export_gamma_period"](gamma, date(2024, 2, 1), date(2024, 2, 29), folder)
        self.assertFalse(list(folder.iterdir()))
        self.assertFalse((self.directory / "progress.json").exists())

    def beta_fixture(self):
        beta = self.context.new_page()
        workspace_url = exports.BETA_URL + "ru/"
        entry = (f'<iframe src="{exports.ALPHA_URL}"></iframe>'
                 f'<iframe src="{workspace_url}"></iframe>')
        beta.route("**/*", lambda route: route.fulfill(
            body=entry if route.request.url == exports.BETA_URL else HTML,
            content_type="text/html; charset=utf-8",
        ))
        beta.goto(exports.BETA_URL)
        frame = beta.frame(url=workspace_url)
        files = {
            "cash": encoded_book([["Дата операции"], ["28.02.2024"]]),
            "balance": encoded_book([["ТС"], [], ["Итого количество ТС 3"]]),
            "topups": encoded_book(TOPUP_ROWS),
        }
        frame.evaluate("files => window.files = files", files)
        return beta, frame

    def test_beta_balance_uses_its_own_workspace_and_download_folder(self):
        beta, frame = self.beta_fixture()
        alpha = self.directory / "balances.xlsx"
        alpha.write_bytes(b"alpha")
        status = self.directory / "progress.json"
        messages = []
        original_stage = exports._stage

        def observed(report, action):
            result = original_stage(report, action)
            messages.append(json.loads(status.read_text(encoding="utf-8"))["message"])
            return result

        first, last = date(2024, 2, 1), date(2024, 2, 29)
        with patch.object(exports, "_stage", side_effect=observed):
            balance = exports.export_beta_balance(beta, first, last, self.directory)
        self.assertEqual(balance.parent, self.directory / "beta")
        with balance.open("rb") as source:
            workbook = load_workbook(source, read_only=True)
            try:
                self.assertEqual(workbook.active["A3"].value, "Итого количество ТС 3")
            finally:
                workbook.close()
        self.assertEqual(frame.evaluate("savedBalanceDates"), ["01.02.2024  0:00:00", "29.02.2024 23:59:59"])
        self.assertEqual(beta.frame(url=exports.ALPHA_URL).evaluate("reportMenuActions"), [])
        self.assertEqual(self.page.evaluate("reportMenuActions"), [])
        self.assertEqual(alpha.read_bytes(), b"alpha")
        self.assertTrue(all("Beta" in message for message in messages), messages)
        self.assertTrue(any("Ожидание нового результата" in message for message in messages), messages)
        self.assertFalse(status.exists())

        frame.evaluate("book => window.files.balance = book", encoded_book([["Чужой отчёт"]]))
        with self.assertRaisesRegex(exports.ExportError, "Beta.*не соответствует"):
            exports.export_beta_balance(beta, first, last, self.directory)
        self.assertEqual(list(balance.parent.iterdir()), [balance])
        self.assertEqual(alpha.read_bytes(), b"alpha")
        self.assertFalse(status.exists())

    def test_beta_period_exports_two_verified_books_from_its_own_workspace(self):
        beta, _ = self.beta_fixture()
        first, last = date(2024, 2, 1), date(2024, 2, 29)
        cash, balance = exports.export_beta_period(beta, first, last, self.directory)
        self.assertEqual(set((self.directory / "beta").iterdir()), {cash, balance})
        with cash.open("rb") as source:
            workbook = load_workbook(source, read_only=True)
            try:
                self.assertEqual(workbook.active["A2"].value, "28.02.2024")
            finally:
                workbook.close()
        self.assertEqual(beta.frame(url=exports.ALPHA_URL).evaluate("reportMenuActions"), [])
        self.assertFalse((self.directory / "progress.json").exists())

    def test_hot_loaded_balance_api_delivers_cash_to_staging_for_both_old_host_paths(self):
        from_source = run_path(str(Path(exports.__file__)))
        first, last = date(2024, 2, 1), date(2024, 2, 29)
        for nested in (False, True):
            with self.subTest(nested=nested):
                beta, _ = self.beta_fixture()
                staging = self.directory / str(nested)
                staging.mkdir()
                (staging / "export-beta-cash").touch()
                balance = from_source["export_beta_balance"](
                    beta, first, last, staging / "beta" if nested else staging,
                )
                self.assertTrue(balance.is_file())
                self.assertTrue((staging / "beta-cash.xlsx").is_file())
                self.assertEqual(list((staging / "beta").iterdir()), [balance])
                self.assertFalse((staging / "progress.json").exists())

    def test_beta_period_removes_cash_when_balance_fails_verification(self):
        beta, frame = self.beta_fixture()
        frame.evaluate("book => window.files.balance = book", encoded_book([["Чужой отчёт"]]))
        (self.directory / "export-beta-cash").touch()
        with self.assertRaisesRegex(exports.ExportError, "Beta.*не соответствует"):
            exports.export_beta_balance(beta, date(2024, 2, 1), date(2024, 2, 29), self.directory)
        self.assertFalse(list(self.directory.rglob("*.xlsx")))

    def test_hot_loaded_beta_extra_sources_use_real_balance_departments(self):
        beta, frame = self.beta_fixture()
        departments = ("Аренда", "Выкуп 2")
        qiwi_rows = [
            ["Отбор:", 'Подразделение В списке "Аренда; Выкуп 2"'],
            QIWI_ROWS[1],
            QIWI_ROWS[2],
        ]
        fixture_balance = self.directory / "fixture.xlsx"
        write_balance(fixture_balance, [("Долг депозит", "Оплата банк")], [
            ("ТС1", "Аренда", (100,)), ("ТС2", "Выкуп 2", (20,)), ("ТС3", "Другой офис", (80,)),
        ])
        frame.evaluate("""([qiwi, balance, units]) => {
            window.files.qiwi = qiwi;
            window.files.balance = balance;
            window.qiwiAvailableUnits = units;
        }""", [encoded_book(qiwi_rows), base64.b64encode(fixture_balance.read_bytes()).decode(),
               [*departments, "Другой офис"]])
        (self.directory / "export-beta-extras").touch()
        first, last = date(2024, 2, 1), date(2024, 2, 29)
        from_source = run_path(str(Path(exports.__file__)))
        balance = from_source["export_beta_balance"](beta, first, last, self.directory)
        self.assertTrue(balance.is_file())
        status_path = self.directory / "beta-source-status.json"
        status = json.loads(status_path.read_text(encoding="utf-8"))
        self.assertEqual(status, {name: {"status": "ready"} for name in ("topups", "receipts", "qiwi")})
        self.assertEqual({path.name for path in self.directory.glob("beta-*.xlsx")},
                         {"beta-cash.xlsx", "beta-topups.xlsx", "beta-receipts.xlsx", "beta-qiwi.xlsx"})
        self.assertEqual(
            read_driver_payout(self.directory / "beta-qiwi.xlsx", first, last, departments=departments),
            Decimal("1200.25"),
        )
        self.assertEqual(frame.evaluate("qiwiDates"), ["01.02.2024", "29.02.2024"])

    def test_beta_extra_sources_report_failed_verification_and_keep_other_sources(self):
        beta, frame = self.beta_fixture()
        first, last = date(2024, 2, 1), date(2024, 2, 29)
        _, balance = exports.export_beta_period(beta, first, last, self.directory)

        def malformed_topups(_page, _frame, folder, _first, _last):
            (folder / "topups.xlsx").write_bytes(b"partial")
            raise exports.ExportError("Книга пополнений не подтвердила даты.")

        with patch.object(exports, "_topups", side_effect=malformed_topups), patch.object(
            report_amounts, "beta_qiwi_departments", side_effect=ValueError("В балансе нет подразделений."),
        ):
            status_path = exports.export_beta_extra_sources(beta, first, last, self.directory, balance)
        status = json.loads(status_path.read_text(encoding="utf-8"))
        self.assertEqual(status, {
            "topups": {"status": "unverified", "reason": "Книга пополнений не подтвердила даты."},
            "receipts": {"status": "ready"},
            "qiwi": {"status": "unverified", "reason": "В балансе нет подразделений."},
        })
        self.assertEqual({path.name for path in self.directory.glob("beta-*.xlsx")}, {"beta-receipts.xlsx"})
        self.assertNotIn("Отчет по выплатам через QIWI", frame.evaluate("reportMenuActions"))

    def test_beta_balance_rejects_alpha_tab_before_opening_forms(self):
        day = date(2024, 2, 1)
        with self.assertRaisesRegex(exports.ExportError, "Beta"):
            exports.export_beta_balance(self.page, day, day, self.directory)
        self.assertEqual(self.page.evaluate("reportMenuActions"), [])
        self.assertFalse((self.directory / "progress.json").exists())

    def test_beta_balance_discards_download_if_tab_changes_database(self):
        self.page.goto(exports.BETA_URL)
        self.page.evaluate("book => window.files = {balance: book}",
                           encoded_book([["ТС"], [], ["Итого количество ТС 1"]]))
        original_download = exports._download

        def change_database_after_download(page, *args):
            balance = original_download(page, *args)
            page.evaluate("url => history.replaceState(null, '', url)", exports.ALPHA_URL)
            return balance

        day = date(2024, 2, 1)
        with patch.object(exports, "_download", side_effect=change_database_after_download):
            with self.assertRaisesRegex(exports.ExportError, "Beta.*остались в выбранной базе"):
                exports.export_beta_balance(self.page, day, day, self.directory)
        self.assertEqual(list(self.directory.rglob("*.xlsx")), [])
        self.assertFalse((self.directory / "progress.json").exists())

    def test_closed_topups_tab_uses_exact_command_in_bank_and_cash(self):
        command = "Отчет по пополнениям"
        for initial in (None, "Банк и касса", "Отчеты"):
            with self.subTest(initial=initial):
                self.page.reload()
                if initial is not None:
                    self.page.locator("#themesCell").get_by_text(initial, exact=True).click()
                self.page.evaluate("reportMenuActions.length = 0")
                marker = "КомпоновщикНастроекПользовательскиеНастройкиЭлемент0Значение_i0"
                with patch.object(exports, "_ACTION", 1500):
                    form = exports._open(self.page.main_frame, exports._TOPUPS, marker,
                                         command_name=exports._TOPUP_COMMAND)
                self.assertEqual(form, "form22")
                expected = [command] if initial == "Банк и касса" else ["Банк и касса", command]
                self.assertEqual(self.page.evaluate("reportMenuActions"), expected)

    def test_open_topups_form_is_accessible_after_dismissing_another_section(self):
        self.page.evaluate("showTopups()")
        self.page.locator("#themesCell").get_by_text("Отчеты", exact=True).click()
        marker = "КомпоновщикНастроекПользовательскиеНастройкиЭлемент0Значение_i0"
        form = exports._open(self.page.main_frame, exports._TOPUPS, marker,
                             command_name=exports._TOPUP_COMMAND)
        self.assertEqual(form, "form22")
        self.assertFalse(self.page.locator("#funcPanel").is_visible())
        self.assertEqual(self.page.evaluate("reportMenuActions"), ["Отчеты"])

    def test_live_status_is_readable_at_each_report_stage_and_resets_for_retry(self):
        status = self.directory / "progress.json"
        stages = []
        original = exports._stage

        def observed(report, action):
            result = original(report, action)
            self.assertEqual(json.loads(status.read_text(encoding="utf-8")), {"message": f"«{report}». {action}…"})
            self.assertFalse(status.with_suffix(".tmp").exists())
            stages.append((report, action))
            return result

        with patch.object(exports, "_stage", side_effect=observed):
            with patch.object(exports, "_workspace", side_effect=exports.ExportError("Тестовый повтор")):
                with self.assertRaisesRegex(exports.ExportError, "Тестовый повтор"):
                    exports.export_month(self.page, date(2024, 2, 1), self.directory)
            self.assertFalse(status.exists())
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertFalse(status.exists())
        for report in (exports._CASH, exports._BALANCE, exports._TOPUPS, qiwi_export.TITLE, receipts_export.TITLE):
            actions = [action.casefold() for name, action in stages if name == report]
            extraction = "чтение всех страниц" if report == receipts_export.TITLE else "скачивание"
            for step in ("открытие", extraction, "проверка"):
                self.assertTrue(any(step in action for action in actions), actions)
            if report in (exports._BALANCE, exports._TOPUPS):
                self.assertTrue(any("ожидание нового результата" in action for action in actions), actions)
            if report == qiwi_export.TITLE:
                self.assertTrue(any("ожидание нового итога" in action for action in actions), actions)

    def test_ready_does_not_scan_old_table_or_accept_a_loading_frame(self):
        self.page.evaluate("""() => {
            const result = document.createElement('div');
            result.id = 'probe';
            result.innerHTML = '<h3>Итого количество ТС 100. Начислено Оплата</h3>' +
                '<span aria-label="ячейка">100</span>'.repeat(3200);
            document.body.append(result);
            window.largeReads = 0;
            const getter = Object.getOwnPropertyDescriptor(HTMLElement.prototype, 'innerText').get;
            Object.defineProperty(result, 'innerText', {get() { largeReads++; return getter.call(this); }});
            const query = result.querySelectorAll.bind(result);
            result.querySelectorAll = selector => { if (selector.includes('aria-label')) largeReads++; return query(selector); };
        }""")
        self.page.evaluate(exports._WATCH_REPORT, ["probe", "watch", r"Итого\s+количество\s+ТС",
                           r"Итого\s+количество\s+ТС\s+\d", ["Начислено", "Оплата"]])
        try:
            self.assertFalse(self.page.evaluate("Array.from({length:12}, () => watch.ready()).some(Boolean)"))
            self.assertEqual(self.page.evaluate("largeReads"), 0)
            self.page.evaluate("""() => {
                const f = document.createElement('iframe');
                f.srcdoc = '<p>Загрузка</p>'; probe.append(f);
                document.body.setAttribute('aria-label', 'статус страницы');
            }""")
            self.page.frame_locator("#probe iframe").get_by_text("Загрузка").wait_for()
            self.assertFalse(self.page.evaluate("watch.ready()"))
            self.page.evaluate("probe.innerText = 'Отчет не сформирован. Итого количество ТС 100. Начислено Оплата'")
            self.assertFalse(self.page.evaluate("watch.ready()"))
            self.page.evaluate("""probe.innerHTML = '<b aria-label="Итого количество ТС 101"></b>' +
                '<b title="Начислено"></b><b aria-label="Оплата"></b>'""")
            self.assertTrue(self.page.evaluate("watch.ready()"))
        finally:
            self.page.evaluate("watch.observer.disconnect()")

    def test_only_a_changed_value_in_the_total_row_refreshes_the_report(self):
        layouts = [
            '<div class="R701"><span class="R701C0">Кошелёк</span><span class="R701C1" id="detail">15</span></div>'
            '<div class="R702"><span class="R702C0" aria-label="Итого"></span><span class="R702C1" id="fee">1 000,00</span></div>',
            '<table><tr><th>Кошелёк</th><td id="detail">15</td></tr>'
            '<tr><th>Итого</th><td id="fee">1 000,00</td></tr></table>',
        ]
        for layout in layouts:
            with self.subTest(layout=layout[:15]):
                self.page.evaluate("""rows => {
                    document.getElementById('probe')?.remove();
                    const result = document.createElement('div'); result.id='probe';
                    result.innerHTML = '<h3>Комиссия Парка Платежной системы</h3>' + rows +
                        '<span id="pending" aria-label="Отчет не сформирован">⌛</span>';
                    document.body.append(result);
                }""", layout)
                self.page.evaluate(exports._WATCH_REPORT, ["probe", "watch", "Итого", "Итого",
                                   ["Комиссия", "Парка", "Платежной системы"]])
                try:
                    self.page.evaluate("detail.textContent='20'; fee.classList.add('selected'); fee.textContent='1000.0'")
                    self.page.evaluate("pending.hidden = true")
                    self.assertFalse(self.page.evaluate("watch.ready()"))
                    self.page.evaluate("pending.hidden = false; fee.firstChild.data = '1 001,20'")
                    self.assertFalse(self.page.evaluate("watch.ready()"))
                    self.page.evaluate("pending.hidden = true")
                    self.assertTrue(self.page.evaluate("watch.ready()"))
                finally:
                    self.page.evaluate("watch.observer.disconnect()")

    def test_topup_filters_stop_before_building(self):
        self.page.evaluate("window.topupFilter = true")
        with self.assertRaisesRegex(exports.ExportError, "отборов"):
            exports._topups(self.page, self.page.main_frame, self.directory, date(2024, 2, 1), date(2024, 2, 29))
        self.assertFalse(self.page.evaluate("topupsBuilt"))
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_topup_calendar_must_reopen_with_the_saved_dates(self):
        self.page.evaluate("window.wrongSavedTopupEnd = true")
        with self.assertRaisesRegex(exports.ExportError, "Календарь 1С"):
            exports._topups(self.page, self.page.main_frame, self.directory, date(2024, 2, 28), date(2024, 3, 2))
        self.assertFalse(self.page.evaluate("topupsBuilt"))
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_matching_previous_month_or_numeric_caption_keeps_existing_period(self):
        class November(date):
            @classmethod
            def today(cls):
                return cls(2026, 11, 15)

        for caption, first, last in (("Прошлый месяц", date(2026, 10, 1), date(2026, 10, 31)),
                                     ("28.02.2024 — 02.03.2024", date(2024, 2, 28), date(2024, 3, 2))):
            with self.subTest(caption=caption), patch.object(exports, "date", November), \
                    patch.object(exports, "_choose_period", side_effect=AssertionError("unexpected calendar")):
                self.page.evaluate("text => {window.topupCaption = text; showTopups()}", caption)
                exports._topups(self.page, self.page.main_frame, self.directory, first, last)
                self.assertTrue((self.directory / "topups.xlsx").is_file())
        self.assertIsNone(exports._topup_display_period("Прошлый месяц", date(2026, 11, 1)))
        self.assertIsNone(exports._topup_display_period("Прошлый месяц", date(2026, 11, 30)))

    def test_bad_topup_download_preserves_previous_book_and_removes_new_exports(self):
        previous = self.directory / "topups.xlsx"
        previous.write_bytes(b"previous")
        self.page.evaluate("file => window.files.topups = file", encoded_book(TOPUP_ROWS[:-1]))
        with self.assertRaisesRegex(exports.ExportError, "Итого"):
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(list(self.directory.iterdir()), [previous])
        self.assertEqual(previous.read_bytes(), b"previous")

    def test_failure_at_last_source_preserves_all_previous_extra_exports(self):
        previous = {name: name.encode() for name in ("topups.xlsx", "qiwi.xlsx", "receipts.xlsx")}
        for name, contents in previous.items():
            (self.directory / name).write_bytes(contents)

        def fail_after_receipts_started(_page, _frame, folder, _first, _last, *, stage):
            self.assertTrue((folder / "qiwi.xlsx").is_file())
            (folder / "receipts.xlsx").write_bytes(b"partial")
            raise exports.ExportError("Прервано чтение журнала")

        with patch.object(receipts_export, "export_receipts", side_effect=fail_after_receipts_started):
            with self.assertRaisesRegex(exports.ExportError, "Прервано чтение журнала"):
                exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual({path.name: path.read_bytes() for path in self.directory.iterdir()}, previous)

    def install_cash_dialog(self):
        self.page.evaluate("""() => {
            showCash();
            window.openedDialogs = window.cancelledDialogs = window.confirmedDialogs = 0;
            window.cashDialog = () => {
                openedDialogs++;
                const title = document.getElementById('VW_page2headerTopLine_title');
                if (title && !title.hidden) {
                    const header = document.createElement('div');
                    header.id = 'VW_page2headerTopLine';
                    title.replaceWith(header);
                    header.append(title, document.createTextNode('Движение по кассе'));
                    title.hidden = true;
                }
                dialog.innerHTML = `<div class="fullSize IWeb" style="position:fixed;inset:0;background:white">
                    <div id="VW_page1ps1headerTopLine">
                        <div id="VW_page1ps1headerTopLine_title" hidden>Выберите поля к выгрузке</div>
                        <span role="heading" aria-label="Выберите поля к выгрузке">&#9776;</span>
                    </div>
                    <div id="form4_mainGroup"><button id="form4_ФормаОк">ОК</button></div></div>`;
                document.getElementById('form4_ФормаОк').onclick = () => {confirmedDialogs++; downloadBook();};
            };
            dialog.addEventListener('keydown', e => {
                if (e.key === 'Escape') {cancelledDialogs++; dialog.replaceChildren();}
            });
        }""")

    def test_cash_retry_closes_only_the_leftover_qiwi_dropdown(self):
        self.install_cash_dialog()
        self.page.evaluate("file => window.files.cash = file", encoded_book([["Дата операции"], ["31.10.2026"]]))
        popup = """<div id="staleQiwiLayer" style="position:fixed;inset:0;z-index:1000">
            <div id="editDropDown" class="cloudDD" tabindex="-1">
                <ul class="eddList"><li>Не найдено</li></ul>
            </div>
        </div>"""
        self.page.evaluate("""popup => {
            showQiwi();
            document.body.insertAdjacentHTML('beforeend', popup);
            showCash();
            window.cashListBeforeEscape = document.getElementById('form48_Список');
            window.dropdownEscapes = 0;
            document.addEventListener('keydown', event => {
                if (event.key === 'Escape') {
                    dropdownEscapes++;
                    document.getElementById('staleQiwiLayer')?.remove();
                }
            });
        }""", popup)
        other = self.context.new_page()
        other.set_content('<input id="work" value="рабочий текст">' + popup)
        other.evaluate("""() => document.addEventListener('keydown', event => {
            if (event.key === 'Escape') document.getElementById('staleQiwiLayer')?.remove();
        })""")
        other.bring_to_front()

        # Фоновая вкладка может получить следующий кадр с задержкой.
        # Здесь проверяется выбор вкладки, поэтому используется штатное время ожидания.
        cash = exports._cash(self.page, self.page.main_frame, self.directory, date(2026, 10, 1), date(2026, 10, 31))

        self.assertEqual(list(self.directory.iterdir()), [cash])
        self.assertEqual(cash.suffix, ".xlsx")
        self.assertEqual(self.page.evaluate("[dropdownEscapes, openedDialogs, confirmedDialogs, cancelledDialogs]"),
                         [1, 1, 1, 0])
        self.assertTrue(self.page.evaluate("cashListBeforeEscape === document.getElementById('form48_Список')"))
        self.assertEqual(self.page.locator("#editDropDown").count(), 0)
        self.assertTrue(other.locator("#editDropDown").is_visible())
        self.assertEqual(other.locator("#work").input_value(), "рабочий текст")

    def test_october_cash_download_recognises_modal_caption_and_reuses_open_dialog(self):
        self.install_cash_dialog()
        self.page.evaluate("file => window.files.cash = file", encoded_book([["Дата операции"], ["31.10.2026"]]))
        for already_open in (False, True):
            with self.subTest(already_open=already_open):
                self.page.evaluate("showCash(); openedDialogs = confirmedDialogs = cancelledDialogs = 0")
                if already_open:
                    self.page.evaluate("cashDialog()")
                cash, balance = exports.export_month(self.page, date(2026, 10, 1), self.directory)
                self.assertTrue(cash.is_file() and balance.is_file())
                self.assertEqual(self.page.evaluate("[openedDialogs,confirmedDialogs,cancelledDialogs]"), [1, 1, 0])

    def test_cash_retry_changes_period_before_confirming_a_fresh_export(self):
        self.install_cash_dialog()
        self.page.evaluate("cashDialog()")
        cash, balance = exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertTrue(cash.is_file() and balance.is_file())
        self.assertEqual(self.page.evaluate("[openedDialogs,confirmedDialogs,cancelledDialogs]"), [2, 1, 1])
        self.assertEqual(self.page.evaluate("appliedDates[0]"), ["cash", "01.02.2024", "29.02.2024"])

    def test_unrelated_dialog_is_neither_confirmed_nor_dismissed(self):
        self.install_cash_dialog()
        self.page.evaluate("""() => {
            cashDialog();
            document.getElementById('VW_page1ps1headerTopLine').textContent = 'Другая команда';
            const otherTitle = document.createElement('h3');
            otherTitle.textContent = 'Выберите поля к выгрузке';
            ui.append(otherTitle);
        }""")
        with patch.object(exports, "_ACTION", 500), self.assertRaises(exports.ExportError):
            exports.export_month(self.page, date(2026, 10, 1), self.directory)
        self.assertEqual(self.page.evaluate("[confirmedDialogs,cancelledDialogs]"), [0, 0])
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_pending_cash_export_checks_filters_before_confirmation(self):
        self.install_cash_dialog()
        self.page.evaluate("""() => {
            cashDialog();
            document.getElementById('form48_Отбор_РучнаяКорректировка').classList.add('selected');
        }""")
        with self.assertRaisesRegex(exports.ExportError, "отбор"):
            exports.export_month(self.page, date(2026, 10, 1), self.directory)
        self.assertEqual(self.page.evaluate("[confirmedDialogs,cancelledDialogs]"), [0, 0])

    def test_reuses_background_report_tabs_and_confirms_each_active_form(self):
        # Подпись вкладки не обрабатывает клик. Срабатывает сама команда 1С.
        self.page.evaluate("""() => {
            showBalance();
            ui.insertAdjacentHTML('beforeend', '<input id="form11_Отбор_ДатаОперации_i0">');
            const opened = document.createElement('div');
            opened.id = 'openedCell';
            document.body.append(opened);
            window.activated = [];
            for (const [title, id, action] of [
                ['Движение по кассе', 'ca110011', showCash],
                ['Отчет по разделам баланса по ТС', 'ba110011', showBalance],
            ]) {
                const tab = document.createElement('button');
                tab.id = 'openedCell_cmd_' + id + '-1111-2222-3333-444444444444';
                tab.onclick = () => { activated.push(title); action(); };
                const label = document.createElement('span');
                label.textContent = title;
                label.onclick = event => event.stopPropagation();
                tab.append(label);
                opened.append(tab);
            }
        }""")
        other = self.context.new_page()
        other.set_content('<input id="work" value="рабочий текст" autofocus>')
        other.bring_to_front()
        cash, balances = exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertTrue(cash.is_file() and balances.is_file())
        self.assertEqual(self.page.evaluate("activated"), [exports._CASH, exports._BALANCE])
        self.assertEqual(other.locator("#work").input_value(), "рабочий текст")

    def test_active_or_unrecognised_filter_stops_export(self):
        self.page.evaluate("showCash()")
        option = self.page.locator("#form48_Отбор_РучнаяКорректировка")
        for css in ("checkbox selected", "unknown"):
            with self.subTest(css=css):
                option.evaluate("(e, css) => e.className = css", css)
                with self.assertRaisesRegex(exports.ExportError, "отбор"):
                    exports.export_month(self.page, date(2024, 2, 1), self.directory)
                self.assertEqual(list(self.directory.iterdir()), [])

    def test_grid_chooses_february_under_requested_year_in_both_forms(self):
        self.page.evaluate("window.framedResult = true")
        self.page.evaluate(GRID)
        cash, balances = exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(self.page.evaluate("clickedYears"), [[2024, "Фев"]] * 3)
        self.assertTrue(cash.is_file() and balances.is_file())
        self.assertIs(self.page.evaluate("savedBeforeReady"), False)

    def test_grid_does_not_apply_unconfirmed_end_date(self):
        self.page.evaluate(GRID)
        self.page.evaluate("window.wrongEnd = true")
        with self.assertRaisesRegex(exports.ExportError, "Календарь 1С"):
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(self.page.locator('#form48_Отбор_ДатаОперации_i0').input_value(),
                         "01.10.2026 - 31.10.2026")
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_cross_month_period_uses_exact_fields_despite_month_grid(self):
        self.page.evaluate(GRID)
        self.page.evaluate("f => window.files.cash = f", encoded_book([
            ["Дата операции"], ["28.02.2024"], ["02.03.2024 23:59:59"]
        ]))
        cash, balances = exports.export_period(self.page, date(2024, 2, 28), date(2024, 3, 2), self.directory)
        self.assertEqual(self.page.evaluate("clickedYears"), [])
        self.assertEqual(self.page.evaluate("appliedDates"), [
            [name, "28.02.2024", "02.03.2024"] for name in ("cash", "balance", "topups", "topups")
        ])
        self.assertEqual(self.page.evaluate("savedBalanceDates"), ["28.02.2024  0:00:00", "02.03.2024 23:59:59"])
        self.assertEqual(self.page.evaluate("topupDates"), ["28.02.2024", "02.03.2024"])
        self.assertTrue(cash.is_file() and balances.is_file())

    def test_same_day_accepts_both_cash_date_formats(self):
        self.page.evaluate(GRID)
        self.page.evaluate("f => window.files.cash = f", encoded_book([["Дата операции"], ["29.02.2024"]]))
        day = date(2024, 2, 29)
        for compact in (True, False):
            with self.subTest(compact=compact):
                self.page.evaluate("value => window.compactDay = value", compact)
                cash, balances = exports.export_period(self.page, day, day, self.directory / str(compact))
                self.assertTrue(cash.is_file() and balances.is_file())
                self.assertEqual(self.page.evaluate("appliedDates.slice(-4)"), [
                    [name, "29.02.2024", "29.02.2024"] for name in ("cash", "balance", "topups", "topups")
                ])
                self.assertEqual(self.page.evaluate("clickedYears"), [])

    def test_balance_with_incomplete_last_day_rejected(self):
        self.page.evaluate("window.wrongTime = true")
        with patch.object(exports, "_ACTION", 1500), self.assertRaisesRegex(exports.ExportError, "баланса"):
            exports.export_period(self.page, date(2024, 1, 31), date(2024, 2, 29), self.directory)
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_reversed_period_rejected_before_opening_forms(self):
        with self.assertRaisesRegex(exports.ExportError, "раньше"):
            exports.export_period(self.page, date(2024, 3, 1), date(2024, 2, 29), self.directory)
        self.assertEqual(self.page.locator("#page2").inner_text(), "")

    def test_cash_with_date_from_previous_month_rejected(self):
        self.page.evaluate("f => window.files.cash = f", encoded_book([["Дата операции"], ["31.01.2024"]]))
        with self.assertRaisesRegex(exports.ExportError, "за пределами выбранного периода"):
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_cash_with_invalid_time_rejected_at_source_row(self):
        self.page.evaluate("f => window.files.cash = f", encoded_book([
            ["Дата операции"], ["01.02.2024 00:00:00"], ["29.02.2024 24:11:00"],
        ]))
        with self.assertRaisesRegex(exports.ExportError, "строка 3: некорректная дата"):
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_existing_report_without_new_render_is_rejected(self):
        self.page.evaluate("window.keepOld = true")
        with patch.object(exports, "_BUILD", 1500), self.assertRaisesRegex(exports.ExportError, "баланса"):
            exports.export_month(self.page, date(2024, 2, 1), self.directory)
        self.assertEqual(list(self.directory.iterdir()), [])


if __name__ == "__main__":
    unittest.main()

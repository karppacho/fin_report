import json
import unittest
from datetime import date
from decimal import Decimal
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch

from playwright.sync_api import sync_playwright
from openpyxl import load_workbook

import receipts_export as receipts
from chrome_support import requires_chrome
from payout_sources import read_insurance_payout


JOURNAL = """
<header id="VW_page7headerTopLine_title">Приходный кассовый ордер</header>
<input id="form46_ФормаКоманднаяПанельСписокСтрокаПоиска_i0" oninput="this.nextElementSibling.hidden=!this.value">
<button id="form46_ФормаКоманднаяПанельСписокСтрокаПоиска_CLR" hidden
    onclick="this.previousElementSibling.value=''; this.hidden=true; window.cleared=true; draw(pageNo)">Очистить</button>
<button id="form46_ФормаКоманднаяПанельСписокУправлениеПоиском" onclick="searchMenu.hidden=false">Поиск</button>
<div id="searchMenu" hidden>
  <button id="form46_СписокУстановитьИнтервал" onclick="picker.hidden=false; searchMenu.hidden=true">Установить период</button>
</div>
<div hidden><button id="form46_СписокУстановитьИнтервал" onclick="throw Error()">Другая копия команды</button></div>
<div id="picker" hidden>
  <input id="form6_DateBegin_i0"><input id="form6_DateEnd_i0">
  <button id="form6_Select" onclick="applyPeriod()">Выбрать</button>
</div>
<div id="form46_СписокСостояниеПросмотра"><span class="trainItem" id="period">01.09.2026 - 30.09.2026</span></div>
<div class="grid" id="form46_Список"><div class="gridContent">
  <div class="gridHead"><div class="gridLine">
    <div class="gridBox" colindex=0>ЦФО</div><div class="gridBox" colindex=1>Дата</div><div class="gridBox" colindex=2>Номер</div>
    <div class="gridBox" colindex=3>Сумма</div><div class="gridBox" colindex=8>Описание</div>
  </div></div>
  <div class="gridBody" id="rows"></div>
</div></div>
<div id="vertButtonScroll_form46_Список">
  <button class="turn" title="В начало" id="start" onclick="draw(0)">Начало</button>
  <button class="turn" title="Следующая страница" id="next" onclick="draw(pageNo+1)">Далее</button>
</div>
<script>
function applyPeriod(){
  period.innerText = form6_DateBegin_i0.value + ' - ' + form6_DateEnd_i0.value;
  picker.hidden = true;
  draw(pageNo);
}
const a = ['ЦФО', '03.10.2026', '0001', '1 200,30', 'Страховая выплата по ДТП 123'];
const b = ['ЦФО', '04.10.2026', '0002', '100,00', 'Прочие услуги'];
const c = ['ЦФО', '05.10.2026', '0003', '2 000', 'Дополнение: страховая выплата по ДТП, номер 234'];
window.pages = [[a,b], [b,c]];
var pageNo;
function draw(n){
    pageNo=n; start.classList.toggle('disabled', n===0);
    next.classList.toggle('disabled', n===pages.length-1);
    rows.replaceChildren();
    for (const record of pages[n]) {
        const row = document.createElement('div'); row.className='gridLine';
        for (const [i,index] of [0,1,2,3,8].entries()){
            const cell = document.createElement('div'); cell.className='gridBox';
            cell.setAttribute('colindex',index); cell.textContent=record[i]; row.append(cell);
        }
        rows.append(row);
    }
    if (!pages[n].length) rows.innerHTML='<div class="gridLineEmpty" style="height:0"></div>';
}
draw(1);
</script>
"""

# Дополнение к общей HTML-фикстуре Alpha. Другие формы остаются активными
# до захода в журнал. На каждый запрошенный период модель даёт те же тестовые суммы.
def with_receipts_fixture(html):
    markup, script = JOURNAL.split("<script>")
    script = script.split("</script>")[0].replace(
        "picker.hidden = true;",
        """picker.hidden = true;
        for (const records of pages) for (const item of records) item[1] = form6_DateBegin_i0.value;"""
    ).replace("pageNo=n;", "window.pageNo=pageNo=n;")
    script = "(() => {" + script + "; window.applyPeriod=applyPeriod; window.draw=draw; })();"
    return html + """<script>
    (() => {
        const button = document.createElement('button');
        button.textContent = 'Приходный кассовый ордер';
        button.onclick = () => {
            document.getElementById('page2').innerHTML = MARKUP;
            const setup = document.createElement('script');
            setup.textContent = LOGIC;
            document.body.append(setup);
        };
        document.getElementById('favsCell').append(button);
    })();
    </script>""".replace("MARKUP", json.dumps(markup)).replace("LOGIC", json.dumps(script))


@requires_chrome()
class ReceiptExports(unittest.TestCase):
    first, last = date(2026, 10, 2), date(2026, 10, 10)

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
        self.page.set_content(JOURNAL)
        self.frame = self.page.main_frame

    def test_real_period_command_uses_visible_copy_and_both_dates(self):
        self.assertEqual(receipts._open_journal(self.frame), "form46")
        receipts._set_period(self.frame, "form46", self.first, self.last)
        self.assertEqual(self.page.locator("#period").inner_text(), "02.10.2026 - 10.10.2026")

    def test_returns_to_first_page_and_collects_complete_journal_once(self):
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            receipts.export_receipts(self.page, self.frame, folder, self.first, self.last)
            book = load_workbook(folder / "receipts.xlsx", read_only=True)
            try:
                records = list(book.active.values)[3:]
                self.assertEqual([row[1] for row in records], ["0001", "0002", "0003"])
            finally:
                book.close()
            self.assertEqual(read_insurance_payout(folder / "receipts.xlsx", self.first, self.last), Decimal("3200.30"))

    def test_report_from_favorites_clears_an_unrelated_search_with_1c_command(self):
        self.page.goto("about:blank")
        self.page.set_content(with_receipts_fixture('<div id="favsCell"></div><main id="page2"></main>'))
        first, last = date(2024, 2, 1), date(2024, 2, 29)
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            prefix = receipts._open_journal(self.frame)
            field = self.frame.locator(f'input[id="{prefix}_ФормаКоманднаяПанельСписокСтрокаПоиска_i0"]')
            field.fill("старый запрос")
            receipts.export_receipts(self.page, self.frame, folder, first, last)
            self.assertEqual(field.input_value(), "")
            self.assertIs(self.page.evaluate("window.cleared"), True)
            self.assertEqual(read_insurance_payout(folder / "receipts.xlsx", first, last), Decimal("3200.30"))

    def test_clears_stale_applied_search_even_after_user_erases_input_text(self):
        clear = self.page.locator('[id$="_CLR"]')
        clear.evaluate("""e => {
            e.hidden=false;
            const full=pages;
            pages=[[full[0][0]]]; draw(0);
            e.onclick=()=>{ e.hidden=true; pages=full; draw(0); };
        }""")
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            receipts.export_receipts(self.page, self.frame, folder, self.first, self.last)
            self.assertEqual(read_insurance_payout(folder / "receipts.xlsx", self.first, self.last), Decimal("3200.30"))

    def test_empty_search_with_permanent_clear_and_visible_hint_needs_no_refresh(self):
        self.page.locator("header").evaluate("""header => {
            const tab = document.createElement('span');
            tab.className = 'openedItemTitle'; tab.textContent = 'Другая вкладка';
            const {x, y, width, height} = header.getBoundingClientRect();
            Object.assign(tab.style, {position:'fixed', left:x+'px', top:y+'px', width:width+'px', height:height+'px'});
            document.body.append(tab);
        }""")
        self.page.locator('[id$="_CLR"]').evaluate("""e => {
            const field = e.previousElementSibling;
            const label = document.createElement('label');
            label.className = 'field fieldNoBorder';
            field.before(label); label.append(field);
            const hint = document.createElement('span');
            hint.className = 'inputHint'; hint.textContent = 'Поиск (Ctrl+F)';
            label.append(hint, e);
            e.hidden = false; e.onclick = () => {window.cleared=true; field.focus();};
        }""")
        with TemporaryDirectory() as temp:
            receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertIs(self.page.evaluate("window.cleared"), True)
            self.assertFalse(self.page.evaluate("document.activeElement.matches('input')"))
            self.assertEqual(read_insurance_payout(Path(temp) / "receipts.xlsx", self.first, self.last), Decimal("3200.30"))

    def test_active_search_with_permanent_clear_requires_new_results_and_hint(self):
        self.page.locator('[id$="_CLR"]').evaluate("""e => {
            const full = pages; pages = [[a]]; draw(0);
            const field = e.previousElementSibling;
            const label = document.createElement('label');
            field.before(label); label.append(field);
            const hint = document.createElement('span');
            hint.className = 'inputHint'; hint.hidden = true; hint.textContent = 'Поиск (Ctrl+F)';
            label.append(hint, e);
            field.value='старый запрос'; e.hidden=false;
            e.onclick=()=>{field.value=''; hint.hidden=false; pages=full; draw(0);};
        }""")
        with TemporaryDirectory() as temp:
            receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertEqual(read_insurance_payout(Path(temp) / "receipts.xlsx", self.first, self.last), Decimal("3200.30"))

    def test_same_number_on_same_day_is_unique_within_division(self):
        self.page.evaluate("""() => {
            const second = [...a];
            second[0] = 'Другое ЦФО'; second[3] = '30';
            pages = [[a, second]]; draw(0);
        }""")
        with TemporaryDirectory() as temp:
            receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertEqual(read_insurance_payout(Path(temp) / "receipts.xlsx", self.first, self.last), Decimal("1230.30"))
        self.page.evaluate("pages[0][1][0] = a[0]; draw(0)")
        with TemporaryDirectory() as temp, self.assertRaisesRegex(receipts.web.ExportError, "повтор"):
            receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)

    def test_empty_period_requires_an_explicit_empty_grid_with_both_boundaries(self):
        self.page.evaluate("pages=[[]]; draw(0)")
        with TemporaryDirectory() as temp:
            folder = Path(temp)
            receipts.export_receipts(self.page, self.frame, folder, self.first, self.last)
            self.assertEqual(read_insurance_payout(folder / "receipts.xlsx", self.first, self.last), Decimal(0))
            (folder / "receipts.xlsx").unlink()
            self.page.locator("#rows").evaluate("e=>e.replaceChildren()")
            with patch.object(receipts.web, "_ACTION", 500), self.assertRaisesRegex(receipts.web.ExportError, "границы"):
                receipts.export_receipts(self.page, self.frame, folder, self.first, self.last)
            self.assertFalse(list(folder.iterdir()))

    def test_cannot_publish_partial_journal_if_next_does_not_advance(self):
        self.page.evaluate("draw(0); next.onclick=()=>{}")
        with TemporaryDirectory() as temp, patch.object(receipts.web, "_ACTION", 700):
            with self.assertRaisesRegex(receipts.web.ExportError, "страницы журнала"):
                receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertFalse(list(Path(temp).iterdir()))

    def test_date_label_change_without_grid_refresh_cannot_publish_old_subset(self):
        self.page.evaluate("""() => {
            window.applyPeriod = () => {
                period.innerText = form6_DateBegin_i0.value + ' - ' + form6_DateEnd_i0.value;
                picker.hidden = true;
            };
        }""")
        with TemporaryDirectory() as temp, patch.object(receipts.web, "_ACTION", 800):
            with self.assertRaisesRegex(receipts.web.ExportError, "периода журнала"):
                receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertFalse(list(Path(temp).iterdir()))

    def test_extra_filter_cannot_be_interpreted_as_empty_journal(self):
        self.page.evaluate("""() => {
          const extra = document.createElement('span');
          extra.className = 'trainItem'; extra.textContent = 'ЦФО: другое';
          period.after(extra);
        }""")
        with TemporaryDirectory() as temp, patch.object(receipts.web, "_ACTION", 800):
            with self.assertRaisesRegex(receipts.web.ExportError, "периода журнала"):
                receipts.export_receipts(self.page, self.frame, Path(temp), self.first, self.last)
            self.assertEqual(list(Path(temp).iterdir()), [])

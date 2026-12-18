import unittest
from unittest.mock import patch

from playwright.sync_api import sync_playwright

import one_c_exports as web
import qiwi_export
from chrome_support import requires_chrome


def row(*values):
    cells = "".join(f'<div class="R3C{i}">{value}</div>' for i, value in enumerate(values))
    return f'<div class="R3">{cells}</div>'


TOPUPS = row("Внесено", "Поступило<br>на баланс", "Комиссия", "Парка", "Платежной<br>системы")
QIWI = row("Комиссия", "К<br>выплате")
MONEY = row("Кошелёк", "3 200,00", "25,18")


@requires_chrome()
class DetailedReportWait(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.playwright = sync_playwright().start()
        cls.addClassCleanup(cls.playwright.stop)
        cls.browser = cls.playwright.chromium.launch(channel="chrome", headless=True)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        self.page = self.browser.new_page()
        self.addCleanup(self.page.close)
        self.page.set_content("""
            <button id="form1_ФормаСформировать">Сформировать</button>
            <div class="moxelContainer" id="form1_Результат">
                <div class="moxelTopFixedDiv"><iframe id="head"></iframe></div>
                <div class="moxelDiv"><iframe id="data"></iframe></div>
                <div class="moxelDiv" hidden><iframe id="hiddenData"></iframe></div>
            </div>""")
        self.replace("head", TOPUPS)
        self.replace("data", MONEY)
        self.replace("hiddenData", MONEY)

    def replace(self, name, content):
        self.page.locator("#" + name).evaluate("""(frame, content) => new Promise(resolve => {
            frame.addEventListener('load', () => resolve(true), {once: true});
            frame.srcdoc = content;
        })""", content)

    def watch(self):
        self.page.evaluate(web._WATCH_REPORT, ["form1_Результат", "watch", "Итого", "Итого",
                           ["Комиссия", "Парка", r"Плат[её]жной\s+системы"], ["Внесено", r"Поступило\s+на\s+баланс"]])

    def ready(self):
        return self.page.evaluate("watch.ready()")

    def test_requires_new_header_and_new_monetary_document_after_the_click(self):
        self.watch()
        self.replace("head", TOPUPS)
        self.replace("data", MONEY)
        self.assertFalse(self.ready())
        self.page.get_by_role("button").click()
        self.assertFalse(self.ready())
        self.replace("data", MONEY)
        self.assertFalse(self.ready(), "Числа перерисованы, но шапка всё ещё от прежнего отчёта")
        self.replace("head", TOPUPS)
        self.assertTrue(self.ready())

    def test_unrelated_mutations_empty_frame_and_visibility_do_not_release_old_report(self):
        self.watch()
        self.page.get_by_role("button").click()
        self.page.evaluate("""() => {
            document.body.appendChild(document.createElement('div')).innerText = '2 000,00';
            document.querySelector('.moxelContainer').append(document.createElement('iframe'));
            hiddenData.parentElement.hidden = false;
            data.parentElement.hidden = true;
        }""")
        self.assertFalse(self.ready())
        self.replace("head", TOPUPS)
        self.assertFalse(self.ready(), "Ранее скрытая денежная часть не пересоздана")

    def test_rejects_foreign_headers_missing_amounts_and_pending_report(self):
        self.watch()
        self.page.get_by_role("button").click()
        self.replace("head", QIWI)
        self.replace("data", MONEY)
        self.assertFalse(self.ready())
        self.replace("head", TOPUPS)
        self.replace("data", row("1", "2", "25,18"))
        self.assertFalse(self.ready())
        self.page.evaluate("form1_Результат.appendChild(document.createElement('p')).innerText = 'Отчет не сформирован'")
        self.replace("data", MONEY)
        self.assertFalse(self.ready())
        self.page.locator(".moxelContainer p").evaluate("e => e.remove()")
        self.assertTrue(self.ready())

    def test_generation_accepts_detailed_topups_and_qiwi_with_identical_new_documents(self):
        for header, report in ((TOPUPS, "topups"), (QIWI, "qiwi")):
            with self.subTest(report=report):
                self.replace("head", header)
                self.page.get_by_role("button").evaluate("""(button, src) => {
                    button.onclick = () => { head.srcdoc = src; data.srcdoc = data.srcdoc; };
                }""", header)
                with patch.object(web, "_BUILD", 2000):
                    if report == "topups":
                        web._report(self.page.main_frame, "form1", topups=True)
                    else:
                        qiwi_export._generate(self.page.main_frame, "form1", lambda *args: None)

    def test_qiwi_requires_payout_header_in_new_detailed_report(self):
        self.replace("head", QIWI)
        self.page.get_by_role("button").evaluate("""(button, src) => {
            button.onclick = () => { head.srcdoc = src; data.srcdoc = data.srcdoc; };
        }""", row("Списано с баланса", "Комиссия"))
        with patch.object(web, "_BUILD", 750), self.assertRaisesRegex(web.ExportError, "«К выплате»"):
            qiwi_export._generate(self.page.main_frame, "form1", lambda *args: None)

    def test_expanded_balance_requires_a_new_balance_header_and_new_amounts(self):
        balance = row("ТС", "Пробег", "Подразделение", "Начислено", "Оплата Element")
        for header, valid in ((TOPUPS, False), (balance, True)):
            with self.subTest(valid=valid):
                self.replace("head", balance)
                self.page.get_by_role("button").evaluate("""(button, header) => {
                    button.onclick = () => { head.srcdoc = header; data.srcdoc = data.srcdoc; };
                }""", header)
                with patch.object(web, "_BUILD", 1800):
                    if valid:
                        web._report(self.page.main_frame, "form1")
                    else:
                        with self.assertRaises(web.ExportError):
                            web._report(self.page.main_frame, "form1")

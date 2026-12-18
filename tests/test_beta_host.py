import json
import os
import unittest
from contextlib import contextmanager
from datetime import date
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import Mock, call, patch

from playwright.sync_api import sync_playwright

from chrome_support import requires_chrome
from one_c_exports import BETA_URL, GAMMA_URL, ALPHA_URL
from open_1c import (HOST_PREFIX, browser_directory, export_in_background, launch_report_browser, report_page, request_existing_host,
                     run_window_job, show_for_input)


LOGIN_PAGE = """
<form id="authWindow">
  <input type="password" aria-label="Пароль">
  <button type="submit">Войти</button>
</form>
<main id="themesCell" hidden>Рабочее место</main>
<script>
  const form = document.getElementById("authWindow");
  const workspace = document.getElementById("themesCell");
  function showWorkspace() {
    form.hidden = true;
    workspace.hidden = false;
  }
  if (document.cookie.includes("fixture_session=active")) showWorkspace();
  form.addEventListener("submit", event => {
    event.preventDefault();
    document.cookie = "fixture_session=active; Secure; Path=" + location.pathname;
    showWorkspace();
  });
</script>
"""


@contextmanager
def isolated_chrome():
    with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), sync_playwright() as playwright:
        root = Path(temp)
        downloads = root / "downloads"
        downloads.mkdir()
        context = launch_report_browser(playwright, headless=True, downloads=downloads)
        try:
            yield context, root
        finally:
            context.close()


class BetaHostTests(unittest.TestCase):
    period = date(2026, 11, 23), date(2026, 12, 4)

    def test_old_host_cannot_confirm_opening_gamma(self):
        for result in ({"error": None}, {"error": None, "both_tabs_open": True}):
            with self.subTest(result=result), TemporaryDirectory() as temp:
                staging = Path(temp)
                (staging / "result.json").write_text(json.dumps(result), encoding="utf-8")
                with patch("open_1c.browser_directory", return_value=staging), \
                        patch("open_1c.active_host", return_value=staging / "host-v6-old.active"), \
                        patch("open_1c.delegate_download_folder"):
                    with self.assertRaisesRegex(RuntimeError, "прежней версией"):
                        request_existing_host(None, staging)

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    def test_old_gamma_open_only_host_keeps_its_window_and_receives_no_collection_job(self):
        with TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                patch("open_1c.delegate_download_folder"):
            directory = browser_directory()
            marker = directory / f"host-v6-{'a' * 32}.active"
            owner = os.open(marker, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
            try:
                staging = directory / "run-test"
                staging.mkdir()
                job = staging / marker.with_suffix(".json").name
                with self.assertRaisesRegex(RuntimeError, "прежней версией.*Gamma"):
                    request_existing_host(self.period, staging)
                self.assertFalse(job.exists())
                self.assertTrue(marker.exists())

                result = {"error": None, "both_tabs_open": True, "gamma_tab_open": True}
                (staging / "result.json").write_text(json.dumps(result), encoding="utf-8")
                self.assertTrue(request_existing_host(None, staging))
                self.assertIsNone(json.loads(job.read_text(encoding="utf-8")))
            finally:
                os.close(owner)

    def test_active_host_must_confirm_all_gamma_exports_before_collection_finishes(self):
        with TemporaryDirectory() as temp:
            staging = Path(temp)
            marker = staging / f"{HOST_PREFIX}{'a' * 32}.active"
            (staging / "result.json").write_text('{"error": null}', encoding="utf-8")
            with patch("open_1c.browser_directory", return_value=staging), \
                    patch("open_1c.active_host", return_value=marker), patch("open_1c.delegate_download_folder"):
                with self.assertRaisesRegex(RuntimeError, "не подтвердило.*Gamma"):
                    request_existing_host(self.period, staging)

    def test_open_only_opens_three_tabs_and_shows_alpha_without_login_or_collection(self):
        alpha, beta, gamma = Mock(url=ALPHA_URL), Mock(url=BETA_URL), Mock(url=GAMMA_URL)
        context = Mock(pages=[alpha])
        context.new_page.side_effect = [beta, gamma]
        pages = {}
        with TemporaryDirectory() as temp, patch("open_1c.show_for_input") as show, \
                patch("open_1c.needs_login") as login, patch("open_1c.download_period") as download:
            staging = Path(temp)
            self.assertIsNone(run_window_job(context, pages, None, staging))
            self.assertEqual(pages, {ALPHA_URL: alpha, BETA_URL: beta, GAMMA_URL: gamma})
            result = json.loads((staging / "result.json").read_text(encoding="utf-8"))
            self.assertIsNone(result["error"])
            self.assertIs(result["both_tabs_open"], True)
            self.assertIs(result["gamma_tab_open"], True)
        show.assert_called_once_with(alpha)
        self.assertEqual(context.new_page.call_count, 2)
        alpha.goto.assert_not_called()
        beta.goto.assert_called_once_with(BETA_URL, wait_until="domcontentloaded", timeout=60_000)
        gamma.goto.assert_called_once_with(GAMMA_URL, wait_until="domcontentloaded", timeout=60_000)
        login.assert_not_called()
        download.assert_not_called()

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    @requires_chrome(isolated=True)
    def test_open_only_reuses_three_tabs_in_one_chrome_window_across_login_orders(self):
        draft_url = "https://work.test/unsaved"
        databases = (ALPHA_URL, BETA_URL, GAMMA_URL)
        for offset in range(len(databases)):
            order = databases[offset:] + databases[:offset]
            with self.subTest(first_login=order[0]), isolated_chrome() as (context, root), \
                    patch("open_1c.show_for_input", wraps=show_for_input) as show, \
                    patch("open_1c.needs_login", side_effect=AssertionError("unexpected login wait")) as login, \
                    patch("open_1c.download_period", side_effect=AssertionError("unexpected collection")) as download:
                navigations = []

                def intercept(route):
                    url = route.request.url
                    if url in databases:
                        html = LOGIN_PAGE
                    elif url == draft_url:
                        html = '<textarea aria-label="Черновик"></textarea>'
                    else:
                        route.abort()
                        return
                    navigations.append(url)
                    route.fulfill(body=html, content_type="text/html; charset=utf-8")

                context.route("**/*", intercept)
                draft = context.pages[0]
                draft.goto(draft_url)
                draft.get_by_role("textbox").fill("Несохранённый черновик")
                pages = {}

                def open_job(label):
                    staging = root / label
                    staging.mkdir()
                    self.assertIsNone(run_window_job(context, pages, None, staging))
                    result_path = staging / "result.json"
                    self.assertEqual(set(staging.iterdir()), {result_path})
                    result = json.loads(result_path.read_text(encoding="utf-8"))
                    self.assertIsNone(result["error"])
                    self.assertIs(result["both_tabs_open"], True)
                    self.assertIs(result["gamma_tab_open"], True)
                    self.assertEqual(sorted(page.url for page in context.pages), sorted((*databases, draft_url)))
                    self.assertEqual(draft.get_by_role("textbox").input_value(), "Несохранённый черновик")
                    window_ids = set()
                    for tab in context.pages:
                        session = context.new_cdp_session(tab)
                        try:
                            window_ids.add(session.send("Browser.getWindowForTarget")["windowId"])
                        finally:
                            session.detach()
                    self.assertEqual(len(window_ids), 1)

                open_job("first-open")
                original = pages.copy()
                expected_navigations = [draft_url, *databases]
                self.assertEqual(navigations, expected_navigations)

                open_job("repeat-before-login")
                self.assertEqual(pages, original)
                self.assertEqual(navigations, expected_navigations)
                for url in order:
                    self.assertTrue(original[url].locator("#authWindow").is_visible())
                    original[url].locator('input[type="password"]').fill("synthetic")
                    original[url].get_by_role("button", name="Войти").click()
                    self.assertTrue(original[url].locator("#themesCell").is_visible())

                open_job("repeat-open")
                self.assertEqual(pages, original)
                self.assertEqual(navigations, expected_navigations)

                original[order[0]].close()
                open_job("recover-tab")
                self.assertIsNot(pages[order[0]], original[order[0]])
                for url in order[1:]:
                    self.assertIs(pages[url], original[url])
                self.assertEqual(navigations, [*expected_navigations, order[0]])
                self.assertTrue(all(pages[url].locator("#themesCell").is_visible() for url in order))
                self.assertEqual(show.call_args_list, [call(original[ALPHA_URL])] * 3 +
                                 [call(pages[ALPHA_URL])])
                login.assert_not_called()
                download.assert_not_called()

    @unittest.skipUnless(os.name == "nt", "Windows Chrome")
    @requires_chrome(isolated=True)
    def test_open_only_retries_unavailable_gamma_without_reopening_other_tabs(self):
        with isolated_chrome() as (context, root), patch("open_1c.needs_login") as login, \
                patch("open_1c.download_period") as download:
            gamma_available = False

            def intercept(route):
                url = route.request.url
                if url in (ALPHA_URL, BETA_URL) or (url == GAMMA_URL and gamma_available):
                    route.fulfill(body=LOGIN_PAGE, content_type="text/html; charset=utf-8")
                else:
                    route.abort()

            context.route("**/*", intercept)
            pages = {}
            failed = root / "failed-open"
            failed.mkdir()
            run_window_job(context, pages, None, failed)
            result = json.loads((failed / "result.json").read_text(encoding="utf-8"))
            self.assertRegex(result["error"], "(?i)gamma")
            self.assertFalse(result.get("gamma_tab_open"))
            alpha = pages[ALPHA_URL]
            beta = pages[BETA_URL]
            alpha.locator('input[type="password"]').fill("synthetic")
            alpha.get_by_role("button", name="Войти").click()
            beta.locator('input[type="password"]').fill("Незавершённый вход")

            gamma_available = True
            retried = root / "retry-open"
            retried.mkdir()
            self.assertIsNone(run_window_job(context, pages, None, retried))
            result = json.loads((retried / "result.json").read_text(encoding="utf-8"))
            self.assertIs(result["both_tabs_open"], True)
            self.assertIs(result["gamma_tab_open"], True)
            self.assertEqual(set(context.pages), {alpha, beta, pages[GAMMA_URL]})
            self.assertIs(pages[ALPHA_URL], alpha)
            self.assertIs(pages[BETA_URL], beta)
            self.assertTrue(alpha.locator("#themesCell").is_visible())
            self.assertEqual(beta.locator('input[type="password"]').input_value(), "Незавершённый вход")
            self.assertTrue(pages[GAMMA_URL].locator("#authWindow").is_visible())
            login.assert_not_called()
            download.assert_not_called()

    def test_open_only_attempts_gamma_when_both_earlier_bases_are_unavailable(self):
        context = Mock()
        pages = {}
        database_tabs = {url: Mock(url=url) for url in (ALPHA_URL, BETA_URL, GAMMA_URL)}
        unavailable = {ALPHA_URL, BETA_URL}

        def find_tab(_context, previous, *, database_url):
            if database_url in unavailable:
                raise RuntimeError(f"Недоступна база {database_url}")
            return previous or database_tabs[database_url]

        with TemporaryDirectory() as temp, patch("open_1c.show_for_input") as show, \
                patch("open_1c.report_page", side_effect=find_tab) as report:
            staging = Path(temp)
            problem = run_window_job(context, pages, None, staging)
            self.assertIn("Alpha", problem)
            self.assertIn("Beta", problem)
            result = json.loads((staging / "result.json").read_text(encoding="utf-8"))
            self.assertIs(result["both_tabs_open"], False)
            self.assertIs(result["gamma_tab_open"], True)
            self.assertEqual(pages, {GAMMA_URL: database_tabs[GAMMA_URL]})

            unavailable.clear()
            self.assertIsNone(run_window_job(context, pages, None, staging))
            self.assertEqual(pages, database_tabs)
            self.assertEqual(report.call_args_list[-1],
                             call(context, database_tabs[GAMMA_URL], database_url=GAMMA_URL))
        self.assertEqual(show.call_args_list, [call(database_tabs[GAMMA_URL]), call(database_tabs[ALPHA_URL])])

    def test_beta_recovery_does_not_navigate_alpha_or_neighbouring_tabs(self):
        alpha = Mock(url=ALPHA_URL)
        unrelated = Mock(url="about:blank")
        previous = Mock(url="https://work.test/unsaved")
        similar_url = Mock(url=BETA_URL.rstrip("/") + "-test/")
        context = Mock(pages=[alpha, unrelated, previous, similar_url])
        selected = report_page(context, previous, database_url=BETA_URL)
        self.assertIs(selected, context.new_page.return_value)
        selected.goto.assert_called_once_with(BETA_URL, wait_until="domcontentloaded", timeout=60_000)
        for neighbour in context.pages:
            neighbour.goto.assert_not_called()

    def test_waits_for_all_three_logins_in_order_before_exporting(self):
        alpha, beta, gamma = Mock(url=ALPHA_URL), Mock(url=BETA_URL), Mock(url=GAMMA_URL)
        context = Mock(pages=[alpha, beta, gamma])
        pages = {}
        with TemporaryDirectory() as temp, patch("open_1c.show_for_input") as show, \
                patch("open_1c.needs_login", side_effect=[True, False] * 3) as login, \
                patch("open_1c.download_period") as download:
            staging = Path(temp)
            self.assertIsNone(run_window_job(context, pages, self.period, staging))
            self.assertEqual(pages, {ALPHA_URL: alpha, BETA_URL: beta, GAMMA_URL: gamma})
            self.assertTrue((staging / "login-needed").is_file())
            self.assertIn("Gamma", json.loads((staging / "progress.json").read_text(encoding="utf-8"))["message"])
            self.assertEqual(json.loads((staging / "result.json").read_text(encoding="utf-8"))["completed_companies"],
                             ["Alpha", "Beta", "Gamma"])
        self.assertEqual(show.call_args_list, [call(alpha), call(beta), call(gamma)])
        self.assertEqual(login.call_args_list, [
            call(alpha, database_url=ALPHA_URL),
            call(alpha, database_url=ALPHA_URL, wait_for_user=True),
            call(beta, database_url=BETA_URL),
            call(beta, database_url=BETA_URL, wait_for_user=True),
            call(gamma, database_url=GAMMA_URL),
            call(gamma, database_url=GAMMA_URL, wait_for_user=True),
        ])
        download.assert_called_once_with(alpha, beta, gamma, self.period, staging)

    def test_cold_database_access_failure_prevents_collection_and_interactive_retry(self):
        alpha, beta, gamma = Mock(url=ALPHA_URL), Mock(url=BETA_URL), Mock(url=GAMMA_URL)
        for checked, database in ((1, "Beta"), (2, "Gamma")):
            with self.subTest(database=database), TemporaryDirectory() as temp, patch.dict(os.environ, LOCALAPPDATA=temp), \
                    patch("open_1c.request_existing_host", return_value=False), patch("open_1c.sync_playwright"), \
                    patch("open_1c.launch_report_browser") as launch, \
                    patch("open_1c.report_page", side_effect=[alpha, beta, gamma]), \
                    patch("open_1c.needs_login", side_effect=[False] * checked + [RuntimeError(database)]), \
                    patch("open_1c.download_period") as download, patch("open_1c.start_browser_host") as show:
                with self.assertRaisesRegex(RuntimeError, database):
                    export_in_background(*self.period, Path(temp))
            launch.return_value.close.assert_called_once()
            download.assert_not_called()
            show.assert_not_called()

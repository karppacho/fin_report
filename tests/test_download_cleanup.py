import tempfile
import unittest
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from threading import Event, Thread
from unittest.mock import patch

from playwright.sync_api import Download, Error as BrowserError, sync_playwright

import one_c_exports as exports
from chrome_support import requires_chrome


@requires_chrome()
class BrowserDownloadCleanup(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        temporary = tempfile.TemporaryDirectory()
        cls.addClassCleanup(temporary.cleanup)
        cls.browser_files = Path(temporary.name)
        driver = sync_playwright().start()
        cls.addClassCleanup(driver.stop)
        cls.browser = driver.chromium.launch(channel="chrome", headless=True, downloads_path=cls.browser_files)
        cls.addClassCleanup(cls.browser.close)

    def setUp(self):
        context = self.browser.new_context(accept_downloads=True)
        self.addCleanup(context.close)
        self.page = context.new_page()
        self.page.set_content('''
            <a id="xlsx" href="data:application/octet-stream,workbook" download="report.XLSX">Export</a>
            <a id="wrong" href="data:application/octet-stream,text" download="report.txt">Wrong type</a>
            <a id="foreign" href="data:application/octet-stream,unrelated" download="other.txt">Other</a>
        ''')
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.directory = Path(temporary.name)

    def test_removes_browser_copy_after_save_error_and_retry_in_same_context(self):
        with self.page.expect_download() as unrelated:
            self.page.locator("#foreign").click()
        foreign = unrelated.value.path()
        before = set(self.browser_files.iterdir())
        self.assertIn(foreign, before)
        confirm = self.page.locator("#xlsx")

        first = exports._download(self.page, confirm, self.directory, "report")
        self.assertEqual(first.read_bytes(), b"workbook")
        self.assertEqual(set(self.browser_files.iterdir()), before)

        blocked_directory = self.directory / "blocked"
        blocked_directory.write_bytes(b"existing file")
        with self.assertRaisesRegex(BrowserError, "Download.save_as"):
            exports._download(self.page, confirm, blocked_directory, "report")
        self.assertEqual(blocked_directory.read_bytes(), b"existing file")
        self.assertEqual(set(self.browser_files.iterdir()), before)

        second = exports._download(self.page, confirm, self.directory, "report")
        self.assertNotEqual(second, first)
        self.assertEqual(second.read_bytes(), first.read_bytes())
        self.assertEqual(foreign.read_bytes(), b"unrelated")
        self.assertEqual(set(self.browser_files.iterdir()), before)

    def test_removes_completed_wrong_type(self):
        before = set(self.browser_files.iterdir())
        completed_paths = []
        cancel = Download.cancel

        def finish_before_cancel(download):
            completed_paths.append(download.path())
            cancel(download)

        with patch.object(Download, "cancel", finish_before_cancel):
            with self.assertRaisesRegex(exports.ExportError, "файл другого типа"):
                exports._download(self.page, self.page.locator("#wrong"), self.directory, "report")
        self.assertEqual(len(completed_paths), 1)
        self.assertFalse(completed_paths[0].exists())
        self.assertEqual(set(self.browser_files.iterdir()), before)
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_cancels_unfinished_wrong_type(self):
        finish_response = Event()

        class SlowDownload(BaseHTTPRequestHandler):
            def do_GET(self):
                self.send_response(200)
                self.send_header("Content-Type", "application/octet-stream")
                self.send_header("Content-Disposition", 'attachment; filename="slow.txt"')
                self.send_header("Content-Length", "1048576")
                self.end_headers()
                self.wfile.write(b"a" * 1024)
                self.wfile.flush()
                finish_response.wait(timeout=10)

            def log_message(self, format, *args):
                pass

        canceled = []
        original_cancel = Download.cancel

        def capture_cancellation(download):
            original_cancel(download)
            canceled.append(download)

        before = set(self.browser_files.iterdir())
        with ThreadingHTTPServer(("127.0.0.1", 0), SlowDownload) as server:
            serving = Thread(target=server.serve_forever, daemon=True)
            serving.start()
            try:
                self.page.locator("#wrong").evaluate(
                    "(link, port) => link.href = `http://127.0.0.1:${port}/slow`", server.server_port
                )
                with patch.object(exports, "_DOWNLOAD", 5000), patch.object(Download, "cancel", capture_cancellation):
                    with self.assertRaisesRegex(exports.ExportError, "файл другого типа"):
                        exports._download(self.page, self.page.locator("#wrong"), self.directory, "report")
                self.assertEqual(len(canceled), 1)
                self.assertEqual(canceled[0].failure(), "canceled")
                self.assertEqual(set(self.browser_files.iterdir()), before)
            finally:
                finish_response.set()
                server.shutdown()
                serving.join()

    def test_removes_browser_copy_when_confirmation_times_out_after_download(self):
        page = self.page
        paths = []
        original_error = exports.BrowserTimeout("confirmation timed out")

        class LateTimeout:
            def click(self, *, timeout):
                with page.expect_download() as started:
                    page.locator("#xlsx").click(timeout=timeout)
                paths.append(started.value.path())
                raise original_error

        with self.assertRaisesRegex(exports.ExportError, "Chrome начал скачивание.*не завершил подтверждение") as caught:
            exports._download(self.page, LateTimeout(), self.directory, "report")
        self.assertIs(caught.exception.__cause__, original_error)
        self.assertFalse(paths[0].exists())
        self.assertEqual(list(self.directory.iterdir()), [])

    def test_confirmation_timeout_before_download_reports_no_download(self):
        confirm = self.page.locator("#missing")
        with patch.object(exports, "_ACTION", 100):
            with self.assertRaisesRegex(exports.ExportError, "1С не начала скачивание XLSX"):
                exports._download(self.page, confirm, self.directory, "report")

    def test_reports_cleanup_error_without_replacing_save_error(self):
        save_error = OSError("save failed")
        browser_copy = None
        unlink = Path.unlink

        def fail_after_partial_copy(download, destination):
            nonlocal browser_copy
            browser_copy = download.path()
            destination.write_bytes(b"partial")
            raise save_error

        def lock_browser_copy(path, *, missing_ok=False):
            if path == browser_copy:
                raise PermissionError("browser copy locked")
            unlink(path, missing_ok=missing_ok)

        with (
            patch.object(Download, "save_as", fail_after_partial_copy),
            patch.object(Download, "delete", side_effect=BrowserError("cleanup failed")),
            patch.object(Path, "unlink", lock_browser_copy),
            self.assertRaises(OSError) as caught,
        ):
            exports._download(self.page, self.page.locator("#xlsx"), self.directory, "report")
        self.assertIs(caught.exception, save_error)
        self.assertEqual(list(self.directory.iterdir()), [])
        self.assertTrue(browser_copy.is_file())
        message = str(exports._step_error("Тест", "Скачивание", caught.exception))
        self.assertIn("Не удалось прочитать или записать файл.", message)
        self.assertIn("Не удалось удалить временный файл скачивания Chrome.", message)

    def test_removes_exact_browser_copy_when_playwright_cannot(self):
        before = set(self.browser_files.iterdir())
        for error in (None, BrowserError("cleanup failed")):
            with self.subTest(error=error), patch.object(Download, "delete", return_value=None, side_effect=error):
                path = exports._download(self.page, self.page.locator("#xlsx"), self.directory, "report")
                self.assertEqual(path.read_bytes(), b"workbook")
                self.assertEqual(set(self.browser_files.iterdir()), before)

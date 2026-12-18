import json
import os
import stat
import subprocess
import sys
import tempfile
import time
import unittest
from contextlib import contextmanager, nullcontext
from pathlib import Path
from unittest.mock import Mock, patch
from uuid import uuid4

import open_1c
from download_folders import claim_initial_download_folder, clear_obsolete_downloads, download_folder


WORKER = """
import sys
from pathlib import Path
from threading import Event
from contextlib import nullcontext
import open_1c
from download_folders import delegate_download_folder, download_folder

mode, ready, mutex, borrower = sys.argv[1:]
open_1c.RUN_MUTEX = mutex
root = open_1c.browser_directory()
with open_1c.single_browser_run() if mode == 'run' else nullcontext():
    folders = (open_1c.staged_downloads() if mode == 'run'
               else download_folder(root, open_1c.host_is_running, browser=True))
    with folders as folder:
        if borrower:
            delegate_download_folder(root, folder, root / borrower)
        (folder / 'incomplete.xlsx').write_bytes(b'test export')
        open_1c.write_signal(Path(ready), str(folder))
        Event().wait()
"""


@unittest.skipUnless(os.name == "nt", "Windows file leases")
class DownloadFolderTests(unittest.TestCase):
    def setUp(self):
        self.home = Path(self.enterContext(tempfile.TemporaryDirectory()))
        self.enterContext(patch.dict(os.environ, LOCALAPPDATA=str(self.home)))
        self.mutex = rf"Local\fin_report.download-folder-test.{uuid4().hex}"
        self.enterContext(patch.object(open_1c, "RUN_MUTEX", self.mutex))
        self.root = open_1c.browser_directory()

    @contextmanager
    def worker(self, mode, borrower=None):
        ready = self.home / f"{uuid4().hex}.ready"
        # Kill the actual interpreter rather than the Windows venv redirector.
        child = subprocess.Popen(
            [sys._base_executable, "-B", "-c", WORKER, mode, str(ready), self.mutex, borrower or ""],
            env={**os.environ, "PYTHONPATH": os.pathsep.join(sys.path)},
            stdout=subprocess.DEVNULL, stderr=subprocess.PIPE, creationflags=subprocess.CREATE_NO_WINDOW,
        )
        try:
            deadline = time.monotonic() + 10
            while not ready.is_file() and child.poll() is None and time.monotonic() < deadline:
                time.sleep(0.03)
            self.assertTrue(ready.is_file(), f"Worker did not start, exit code {child.poll()}")
            yield Path(json.loads(ready.read_text(encoding="utf-8")))
        finally:
            if child.poll() is None:
                child.kill()
            child.wait(timeout=5)
            child.stderr.close()

    @contextmanager
    def running_marker(self, path):
        path.parent.mkdir(parents=True, exist_ok=True)
        handle = os.open(path, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
        try:
            yield
        finally:
            os.close(handle)

    def sweep(self):
        with open_1c.single_browser_run():
            clear_obsolete_downloads(self.root, open_1c.host_is_running)

    def test_next_frontend_reclaims_hard_killed_unborrowed_run_and_keeps_neighbors(self):
        older = self.root / "run-old-version"
        unmarked = self.root / f"run-fin-downloads-{uuid4().hex}"
        downloads = self.home / "Downloads"
        profile = self.root / "chrome-profile"
        for directory in (older, unmarked, downloads, profile, self.home / "output"):
            directory.mkdir()
        protected = [older / "cash.xlsx", unmarked / "cash.xlsx", downloads / "user.xlsx",
                     profile / "session", self.home / "output" / "report.xlsx"]
        for index, path in enumerate(protected):
            path.write_bytes(bytes([index]))
        with self.worker("run") as aborted:
            self.assertTrue((aborted / "incomplete.xlsx").is_file())
            with self.assertRaisesRegex(ValueError, "уже запущен"):
                self.sweep()
        with open_1c.single_browser_run(), open_1c.staged_downloads() as new_folder:
            self.assertFalse(aborted.exists())
            self.assertTrue(new_folder.is_dir())
        self.assertFalse(new_folder.exists())
        self.assertEqual([path.read_bytes() for path in protected], [bytes([index]) for index in range(len(protected))])

    def test_killed_frontend_leaves_files_to_live_legacy_host_until_its_result(self):
        host = self.root / f"host-v4-{uuid4().hex}.active"
        with self.running_marker(host):
            with self.worker("run", host.name) as aborted:
                pass
            self.sweep()
            self.assertTrue((aborted / "incomplete.xlsx").is_file())
            (aborted / "late.xlsx").write_bytes(b"the surviving host can still write")
            open_1c.write_signal(aborted / "result.json", {"error": "Клиент прервал ожидание"})
            self.sweep()
            self.assertFalse(aborted.exists())
            self.assertTrue(open_1c.host_is_running(host))

    def test_startup_claim_keeps_live_writer_and_rejects_late_start_for_reclaimed_folder(self):
        with self.worker("run") as aborted:
            pass
        with claim_initial_download_folder(self.root, aborted) as claimed:
            self.assertTrue(claimed)
            self.sweep()
            self.assertTrue(aborted.is_dir())
        self.sweep()
        self.assertFalse(aborted.exists())
        with claim_initial_download_folder(self.root, aborted) as claimed:
            self.assertFalse(claimed)

    def test_killed_browser_owner_does_not_remove_downloads_until_chrome_releases_its_profile(self):
        lockfile = self.root / "chrome-profile" / "lockfile"
        with self.worker("browser") as aborted:
            self.sweep()
            self.assertTrue((aborted / "incomplete.xlsx").is_file())
        with self.running_marker(lockfile):
            self.sweep()
            self.assertTrue((aborted / "incomplete.xlsx").is_file())
        self.sweep()
        self.assertFalse(aborted.exists())
        self.assertTrue(lockfile.parent.is_dir())

    def test_cleanup_retries_after_filesystem_error(self):
        with self.worker("run") as aborted:
            pass
        with patch("download_folders.shutil.rmtree", side_effect=PermissionError("file still held")):
            self.sweep()
        self.assertTrue((aborted / "incomplete.xlsx").is_file())
        self.sweep()
        self.assertFalse(aborted.exists())

    def test_cleanup_skips_junctions_in_owned_tree_and_a_redirected_root(self):
        target = self.home / "outside"
        target.mkdir()
        protected = target / "user.xlsx"
        protected.write_bytes(b"untouched")

        def junction(path, link_target):
            subprocess.run(
                ["powershell", "-NoProfile", "-NonInteractive", "-Command",
                 "$ErrorActionPreference = 'Stop'\n"
                 "New-Item -ItemType Junction -Path $env:FIN_TEST_JUNCTION -Target $env:FIN_TEST_TARGET | Out-Null"],
                env={**os.environ, "FIN_TEST_JUNCTION": str(path), "FIN_TEST_TARGET": str(link_target)},
                check=True, creationflags=subprocess.CREATE_NO_WINDOW,
            )
            self.assertTrue(path.lstat().st_file_attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT)

        with self.worker("run") as aborted:
            pass
        alias = self.home / "redirected"
        junction(alias, self.root)
        clear_obsolete_downloads(alias, open_1c.host_is_running)
        self.assertTrue(aborted.is_dir())
        nested = aborted / "junction"
        junction(nested, target)
        self.sweep()
        self.assertEqual(protected.read_bytes(), b"untouched")
        self.assertTrue((aborted / "incomplete.xlsx").is_file())
        nested.rmdir()
        self.sweep()
        self.assertFalse(aborted.exists())

    def test_host_does_not_replace_initial_result_after_window_failure(self):
        for failure in (OSError("serve failed"), RuntimeError("close failed")):
            with self.subTest(failure=failure), download_folder(self.root, open_1c.host_is_running) as folder:
                context = Mock()
                serve = Mock()
                if isinstance(failure, OSError):
                    serve.side_effect = failure
                else:
                    context.close.side_effect = failure
                with patch.object(open_1c, "sync_playwright", return_value=nullcontext()), \
                        patch.object(open_1c, "launch_report_browser", return_value=context) as launch, \
                        patch.object(open_1c, "report_page"), patch.object(open_1c, "show_for_input"), \
                        patch.object(open_1c, "serve_window", serve):
                    self.assertEqual(open_1c.host_browser(None, folder), 0)
                    self.assertEqual(json.loads((folder / "result.json").read_text(encoding="utf-8")),
                                     {"error": None, "both_tabs_open": True, "gamma_tab_open": True,
                                      "completed_companies": []})
                    raw = launch.call_args.kwargs["downloads"]
                    self.assertEqual(raw.parent, self.root)
                    self.assertFalse(raw.exists())
            self.assertFalse(folder.exists())

"""Проверка канала Chrome в том же окружении, что и у браузерных тестов."""

import os
import unittest
from contextlib import ExitStack
from functools import cache
from tempfile import TemporaryDirectory
from unittest.mock import patch

from playwright.sync_api import Error, sync_playwright


@cache
def _chrome_available(isolated: bool) -> bool:
    with ExitStack() as stack:
        if isolated:
            # Драйвер наследует LOCALAPPDATA при старте. Временный профиль
            # скрывает Chrome, установленный только для текущего пользователя.
            folder = stack.enter_context(TemporaryDirectory())
            stack.enter_context(patch.dict(os.environ, LOCALAPPDATA=folder))
        driver = stack.enter_context(sync_playwright())
        try:
            browser = driver.chromium.launch(channel="chrome", headless=True)
        except Error as exc:
            if "Chromium distribution 'chrome' is not found" not in str(exc):
                raise
            return False
        browser.close()
        return True


def requires_chrome(*, isolated: bool = False):
    # В CI запускается сам тест, чтобы ошибка Playwright завершила проверку.
    required = os.environ.get("FIN_REPORT_REQUIRE_CHROME") == "1"
    return unittest.skipUnless(
        required or _chrome_available(isolated and os.name == "nt"),
        "Chrome не установлен: браузерные проверки пропущены",
    )

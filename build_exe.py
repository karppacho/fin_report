# /// script
# requires-python = "==3.12.*"
# dependencies = ["openpyxl==3.1.5", "playwright==1.65.2", "pyinstaller==6.22.3"]
# ///
"""Build the standalone Windows report application and its Chromium browser."""

import os
import platform
import subprocess
import sys
from pathlib import Path
from tempfile import TemporaryDirectory


VERSION = "3.1.0"
NAME = "Финансовый отчёт по ТС"


def main() -> None:
    if sys.platform != "win32" or platform.machine().upper() != "AMD64" or sys.maxsize <= 2**32:
        raise SystemExit("Сборку нужно запускать в 64-разрядном Python на Windows x64.")

    root = Path(__file__).resolve().parent
    dist = root / "dist" / VERSION
    if (dist / f"{NAME}.exe").exists():
        raise SystemExit(f"Сборка {VERSION} уже существует. Для следующей сборки обновите VERSION.")
    environment = {**os.environ, "PLAYWRIGHT_BROWSERS_PATH": "0"}
    subprocess.run([sys.executable, "-m", "playwright", "install", "--no-shell", "chromium"],
                   env=environment, check=True)
    with TemporaryDirectory(prefix="fin-otchet-build-") as temp:
        build = Path(temp)
        version_file = build / "version.txt"
        windows_version = tuple(map(int, VERSION.split("."))) + (0,)
        version_file.write_text(
            f"VSVersionInfo(ffi=FixedFileInfo(filevers={windows_version}, prodvers={windows_version}, "
            "mask=0x3f, flags=0, OS=0x40004, fileType=1, subtype=0, date=(0, 0)), "
            "kids=[StringFileInfo([StringTable('041904b0', ["
            f"StringStruct('FileDescription', {NAME!r}), StringStruct('ProductName', {NAME!r}), "
            f"StringStruct('FileVersion', {VERSION!r}), StringStruct('ProductVersion', {VERSION!r})"
            "])]), VarFileInfo([VarStruct('Translation', [1049, 1200])])])",
            encoding="utf-8",
        )
        subprocess.run([
            sys.executable, "-m", "PyInstaller", "--noconfirm", "--onefile", "--windowed", "--noupx",
            "--name", NAME, "--version-file", str(version_file),
            "--workpath", str(build / "work"), "--specpath", str(build),
            "--distpath", str(dist), str(root / "open_1c.py"),
        ], cwd=root, check=True)


if __name__ == "__main__":
    main()

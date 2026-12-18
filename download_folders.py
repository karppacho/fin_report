"""Temporary downloads owned by the finance bot's Windows processes."""

import os
import re
import shutil
import stat
from contextlib import contextmanager, nullcontext, suppress
from pathlib import Path
from uuid import uuid4


_FOLDER = re.compile(r"(?:run|browser)-fin-downloads-[0-9a-f]{32}")
_HOST = re.compile(r"host-(?:v[0-9]+-)?[0-9a-f]{32}\.active")
_BORROWER = ".borrowed-by-"
_LOCAL_BROWSER = ".local-browser"


def _is_reparse_point(info):
    attributes = getattr(info, "st_file_attributes", 0)
    return stat.S_ISLNK(info.st_mode) or bool(attributes & stat.FILE_ATTRIBUTE_REPARSE_POINT)


def _plain_path(path, kind):
    info = path.lstat()
    return kind(info.st_mode) and not _is_reparse_point(info)


def _safe_root(root):
    # Windows short names resolve to a different spelling of the same plain path.
    return root.is_absolute() and all(_plain_path(path, stat.S_ISDIR) for path in (root, *root.parents))


def _marker(folder):
    return folder.with_name(f".{folder.name}.owned")


def _managed_name(root, folder):
    return folder.parent == root and _FOLDER.fullmatch(folder.name) is not None


def _owned(root, folder):
    if not _managed_name(root, folder) or not _safe_root(root):
        return False
    marker = _marker(folder)
    try:
        return _plain_path(marker, stat.S_ISREG) and marker.read_bytes() == folder.name.encode("ascii")
    except FileNotFoundError:
        return False


@contextmanager
def _lease(folder):
    mark = folder.with_name(f".{folder.name}.lease")
    try:
        handle = os.open(mark, os.O_CREAT | os.O_EXCL | os.O_TEMPORARY | os.O_RDONLY)
    except (FileExistsError, PermissionError):
        yield False
        return
    try:
        yield True
    finally:
        os.close(handle)


def _reraise(error):
    raise error


def _has_reparse_entries(folder):
    for location, directories, files in os.walk(folder, onerror=_reraise):
        if any(_is_reparse_point((Path(location) / name).lstat()) for name in (*directories, *files)):
            return True
    return False


def _remove_inactive(root, folder, host_is_running):
    # A permission error or busy browser leaves the ownership record for the next run.
    with suppress(OSError):
        if not _owned(root, folder):
            return
        with _lease(folder) as acquired:
            if not acquired or not _owned(root, folder):
                return
            try:
                safe_directory = _plain_path(folder, stat.S_ISDIR)
            except FileNotFoundError:
                _marker(folder).unlink()
                return
            if not safe_directory or folder.resolve(strict=True).parent != root.resolve(strict=True):
                return
            borrowers = list(folder.glob(_BORROWER + "*"))
            finished = (folder / "result.json").is_file()
            browser_in_use = folder.name.startswith("browser-") or (
                not finished and (borrowers or (folder / _LOCAL_BROWSER).is_file())
            )
            # Chrome and its driver can outlive the Python process that started them.
            if browser_in_use and host_is_running(root / "chrome-profile" / "lockfile"):
                return
            if not finished:
                for flag in borrowers:
                    host = flag.name.removeprefix(_BORROWER)
                    if not _HOST.fullmatch(host) or host_is_running(root / host):
                        return
            if _has_reparse_entries(folder):
                return
            # Retire host records before removal so an interrupted cleanup is still retryable.
            for flag in borrowers:
                flag.unlink()
            shutil.rmtree(folder)
            _marker(folder).unlink()


def clear_obsolete_downloads(root, host_is_running):
    """Called by the frontend while it holds the report's single-run mutex."""
    with suppress(OSError):
        if _safe_root(root):
            for marker in root.glob(".*-fin-downloads-*.owned"):
                folder = root / marker.name.removeprefix(".").removesuffix(".owned")
                _remove_inactive(root, folder, host_is_running)


@contextmanager
def download_folder(root, host_is_running, *, browser=False):
    if not _safe_root(root):
        raise OSError("Не удалось безопасно открыть папку временных выгрузок финансового отчёта.")
    prefix = "browser" if browser else "run"
    folder = root / f"{prefix}-fin-downloads-{uuid4().hex}"
    try:
        # An orphaned host can finish starting while a new frontend is scanning.
        with _lease(folder) if browser else nullcontext(True) as acquired:
            if not acquired:
                raise OSError("Папка загрузок браузера уже занята.")
            folder.mkdir()
            with _marker(folder).open("xb") as marker:
                marker.write(folder.name.encode("ascii"))
            yield folder
    finally:
        _remove_inactive(root, folder, host_is_running)


def delegate_download_folder(root, folder, host):
    if _owned(root, folder):
        # Record the holder before a legacy host can read the job or create a file.
        with suppress(FileExistsError):
            (folder / (_BORROWER + host.name)).open("xb").close()


def note_local_browser(root, folder):
    if _owned(root, folder):
        with suppress(FileExistsError):
            (folder / _LOCAL_BROWSER).open("xb").close()


@contextmanager
def claim_initial_download_folder(root, folder):
    if not _managed_name(root, folder):
        yield folder.is_dir()
    elif not _safe_root(root):
        yield False
    else:
        with _lease(folder) as acquired:
            try:
                ready = acquired and _owned(root, folder) and _plain_path(folder, stat.S_ISDIR)
            except FileNotFoundError:
                ready = False
            yield ready

"""Barriers that keep big files from exhausting the PC's memory.

Three guards, used wherever a whole file is read or a large result is built:

* ``ensure_memory`` – refuse a job (with a plain message) when the estimated memory it
  needs is more than the memory that is free now, keeping a reserve for Windows and other
  programs. A refused job never starts, so nothing is half-done.
* ``check_workbook_archive`` – an .xlsx/.xlsm is a ZIP; refuse ones that unpack to an
  unreasonable size (corrupt or "ZIP bomb" files) before any parser touches them.
* ``heavy_job`` – only one large read/clean/run at a time in this app process (two browser
  tabs, or two people sharing the PC, would otherwise double the peak memory). A second
  job waits for the first, then fails with a "busy" message if it waits too long.

Memory factors were measured on this app's own readers (Dec 2026, Python 3.13, pandas 2.3):
a CSV needs ~9x its size to read into a table and ~15x for a full audit run; an Excel sheet
~2x its unpacked XML size. The estimates round those up.
"""
from __future__ import annotations

import contextlib
import gc
import io
import logging
import os
import threading
import zipfile
from pathlib import Path

from .files import InputFileError

log = logging.getLogger(__name__)

GB = 1024 ** 3
MB = 1024 ** 2

CSV_READ_FACTOR = 10          # bytes of memory per byte of CSV, read into a table
CSV_RUN_FACTOR = 16           # ... for a full audit / enrichment run on it
XML_READ_FACTOR = 3           # per byte of unpacked worksheet XML (xlsx / xlsm)
XLS_READ_FACTOR = 10          # per byte of an old .xls file
MAX_UNPACKED_WORKBOOK = 3 * GB  # a real export this big would not fit in memory anyway
MAX_PACK_RATIO = 200          # unpacked / packed; real exports are ~5-30
RESERVE_MIN = 1 * GB          # always left free for Windows, Outlook, Excel...
RESERVE_SHARE = 0.10          # ...or 10% of the PC's memory, whichever is more
BUSY_WAIT_SECONDS = 90


class ResourceLimitError(InputFileError):
    """A job was refused before it started, to protect the PC (message is safe to show)."""


# ---- free memory ----

def _windows_memory() -> tuple[int, int] | None:
    import ctypes

    class MemoryStatus(ctypes.Structure):
        _fields_ = [("dwLength", ctypes.c_ulong), ("dwMemoryLoad", ctypes.c_ulong),
                    ("ullTotalPhys", ctypes.c_ulonglong), ("ullAvailPhys", ctypes.c_ulonglong),
                    ("ullTotalPageFile", ctypes.c_ulonglong), ("ullAvailPageFile", ctypes.c_ulonglong),
                    ("ullTotalVirtual", ctypes.c_ulonglong), ("ullAvailVirtual", ctypes.c_ulonglong),
                    ("ullAvailExtendedVirtual", ctypes.c_ulonglong)]

    status = MemoryStatus()
    status.dwLength = ctypes.sizeof(MemoryStatus)
    if not ctypes.windll.kernel32.GlobalMemoryStatusEx(ctypes.byref(status)):  # type: ignore[attr-defined]
        return None
    return int(status.ullAvailPhys), int(status.ullTotalPhys)


def _linux_memory() -> tuple[int, int] | None:
    values = {}
    with open("/proc/meminfo", encoding="ascii") as handle:
        for line in handle:
            key, _, rest = line.partition(":")
            values[key] = int(rest.split()[0]) * 1024
    return values["MemAvailable"], values["MemTotal"]


def memory_status() -> tuple[int, int] | None:
    """(available bytes, total bytes) of physical memory, or None when it cannot be read."""
    try:
        import psutil
        vm = psutil.virtual_memory()
        return int(vm.available), int(vm.total)
    except Exception:  # psutil missing or failing: fall back to the OS directly
        pass
    try:
        return _windows_memory() if os.name == "nt" else _linux_memory()
    except Exception:
        return None


def reserve_bytes(total: int) -> int:
    return max(RESERVE_MIN, int(total * RESERVE_SHARE))


def _gb(value: int) -> str:
    return f"{value / GB:.1f} GB"


def headroom(needed: int) -> tuple[bool, int | None]:
    """(fits now, usable bytes) for a size check shown before a job starts; (True, None) when unknown."""
    status = memory_status()
    if status is None:
        return True, None
    usable = status[0] - reserve_bytes(status[1])
    return needed <= usable, max(usable, 0)


def ensure_memory(needed: int, what: str, status: tuple[int, int] | None = None) -> None:
    """Raise ResourceLimitError when ``needed`` bytes would not fit in free memory (minus a reserve).

    Does nothing when the free memory cannot be read (never blocks on unknowns).
    """
    measured = status is None
    status = memory_status() if measured else status
    if status is None or needed <= 0:
        return
    available, total = status
    usable = available - reserve_bytes(total)
    if needed <= usable:
        return
    gc.collect()  # released results may not have been returned yet; measure once more
    fresh = memory_status() if measured else None
    if fresh is not None:
        available, total = fresh
        usable = available - reserve_bytes(total)
        if needed <= usable:
            return
    log.warning("Refused %s: needs ~%s, usable %s", what, _gb(needed), _gb(max(usable, 0)))
    raise ResourceLimitError(
        f"{what} needs about {_gb(needed)} of memory and only {_gb(max(usable, 0))} can be used safely right now "
        f"({_gb(available)} free, {_gb(reserve_bytes(total))} kept for Windows and other programs). "
        "Nothing was changed. Close other programs (Excel, browsers) and try again, or make the file smaller: "
        "in File Fresh keep only the columns and rows you need, or export a shorter date range.")


# ---- estimates ----

def _suffix(name: str) -> str:
    return Path(str(name)).suffix.lower()


def check_workbook_archive(name: str, data: bytes) -> int:
    """Unpacked size of an .xlsx/.xlsm (0 for other types); refuses ZIP bombs and oversized sheets."""
    if _suffix(name) not in (".xlsx", ".xlsm"):
        return 0
    try:
        with zipfile.ZipFile(io.BytesIO(data)) as archive:  # BytesIO shares the bytes (no copy)
            unpacked = sum(info.file_size for info in archive.infolist())
    except zipfile.BadZipFile:
        return 0  # the reader reports "not a readable Excel workbook" with its usual wording
    safe = Path(str(name)).name
    if unpacked > MAX_UNPACKED_WORKBOOK:
        raise ResourceLimitError(f"{safe}: this workbook unpacks to {_gb(unpacked)}, more than can be opened safely "
                                 f"({_gb(MAX_UNPACKED_WORKBOOK)} limit). Export it as CSV, or a shorter date range.")
    if data and unpacked / len(data) > MAX_PACK_RATIO:
        raise ResourceLimitError(f"{safe}: this workbook unpacks to {unpacked / len(data):,.0f}× its size, "
                                 "which real exports never do. The file may be damaged; export it again.")
    return unpacked


def estimate_read_bytes(name: str, data: bytes, full_run: bool = False) -> int:
    """Memory needed to read the whole file into a table (``full_run``: plus audit/enrichment work)."""
    suffix = _suffix(name)
    if suffix in (".xlsx", ".xlsm"):
        unpacked = check_workbook_archive(name, data)
        return int(unpacked * XML_READ_FACTOR * (1.6 if full_run else 1))
    if suffix == ".xls":
        return len(data) * XLS_READ_FACTOR
    return len(data) * (CSV_RUN_FACTOR if full_run else CSV_READ_FACTOR)


def ensure_can_read(upload, full_run: bool = False, what: str | None = None) -> None:
    """Refuse before reading ``upload`` (anything with ``name`` + ``getvalue()``) if it would not fit."""
    if getattr(upload, "_rows", None) is not None:
        return  # already parsed: no new read
    data = upload.getvalue()
    name = Path(str(getattr(upload, "name", "upload"))).name
    ensure_memory(estimate_read_bytes(name, data, full_run), what or f"Reading {name}")


# ---- one heavy job at a time ----

_slot = threading.BoundedSemaphore(1)
_local = threading.local()


@contextlib.contextmanager
def heavy_job(what: str, wait: float = BUSY_WAIT_SECONDS):
    """Run a big read/clean/run alone in this process. Re-entrant within one thread.

    Frees memory (garbage collection) when the job ends, so the next one starts clean.
    """
    depth = getattr(_local, "depth", 0)
    if depth:
        _local.depth = depth + 1
        try:
            yield
        finally:
            _local.depth -= 1
        return
    if not _slot.acquire(timeout=wait):
        raise ResourceLimitError(f"{what}: another large file is still being processed in this app "
                                 "(another tab or person). Try again in a minute.")
    _local.depth = 1
    try:
        yield
    finally:
        _local.depth = 0
        _slot.release()
        gc.collect()

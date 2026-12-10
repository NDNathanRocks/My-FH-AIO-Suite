"""Find the newest matching export in the user's Downloads folder.

Each export slot (an audit source such as ``time_summary_current_pay_period``)
has a saved file-name start, e.g. ``Time_Summary_by_Pay_Code``. MySchedule
exports are named ``<Data view name>_<yyyymmddHHMMSS>.csv``, so the newest file
whose name starts with that text is picked automatically.

Settings (folder, prefixes, age limit) live in a small JSON file in the user's
profile, never in the repo. Only file names and the folder path are stored.
"""
from __future__ import annotations

import json
import os
import re
import sys
import tempfile
from dataclasses import asdict, dataclass, field
from datetime import datetime, timedelta
from pathlib import Path

from .config import UPLOAD_TYPES

# Defaults taken from MySchedule export names (<view>_<timestamp>.csv).
DEFAULT_PREFIXES: dict[str, str] = {
    "schedule_full_cpp": "Schedule_Summary__Full",
    "schedule_shift_wr_cpp": "Schedule_Summary__Shift_with_Work_Rules",
    "tor_details_cpp": "Scheduling__Time_Off_Requests__Details",
    "time_summary_current_pay_period": "Time_Summary_by_Pay_Code",
    "time_summary_calendar_month": "Time_Summary_by_Pay_Code",
    "accrual_negative_cpp": "Accrual_Details__Negative_Balance",
    "schedule_by_paycode_cpp": "Schedule_Summary__By_Paycode",
    "schedule_audit": "Audit__Schedule__by_Employee",
}
SETTINGS_ENV = "AUDIT_PREPPER_SETTINGS"
_TIMESTAMP_TAIL = re.compile(r"[\s_-]*\d{8,14}$")
_COPY_TAIL = re.compile(r"\s*\(\d+\)$")
_PARTIAL_SUFFIXES = (".crdownload", ".part", ".partial", ".tmp", ".download")


@dataclass
class FinderSettings:
    folder: str = ""
    enabled: bool = True
    max_age_days: int = 7   # rolling window: 1 = the last 24 hours, not "today"
    today_only: bool = False  # only files downloaded today (since midnight); overrides max_age_days
    prefixes: dict[str, str] = field(default_factory=lambda: dict(DEFAULT_PREFIXES))

    def prefix_for(self, slot: str) -> str:
        return (self.prefixes.get(slot) or "").strip()


@dataclass(frozen=True)
class Candidate:
    path: Path
    modified: datetime
    size: int

    @property
    def name(self) -> str:
        return self.path.name


def default_downloads_folder() -> Path:
    """The user's Downloads folder (honours a relocated folder on Windows)."""
    if sys.platform == "win32":
        try:
            import winreg
            key = r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders"
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key) as handle:
                value, _ = winreg.QueryValueEx(handle, "{374DE290-123F-4565-9164-39C4925E467B}")
            return Path(os.path.expandvars(value))
        except OSError:
            pass
    return Path.home() / "Downloads"


def settings_path() -> Path:
    override = os.environ.get(SETTINGS_ENV)
    if override:
        return Path(override)
    if sys.platform == "win32" and os.environ.get("APPDATA"):
        return Path(os.environ["APPDATA"]) / "AuditPrepper" / "settings.json"
    return Path.home() / ".audit_prepper" / "settings.json"


def load_settings(path: Path | None = None) -> FinderSettings:
    """Saved settings merged over the defaults; a missing or broken file gives defaults."""
    path = path or settings_path()
    settings = FinderSettings()
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except (OSError, ValueError):
        data = {}
    if isinstance(data, dict):
        settings.folder = str(data.get("folder") or "")
        settings.enabled = bool(data.get("enabled", True))
        settings.today_only = bool(data.get("today_only", False))
        try:
            settings.max_age_days = max(0, int(data.get("max_age_days", settings.max_age_days)))
        except (TypeError, ValueError):
            pass
        if isinstance(data.get("prefixes"), dict):
            settings.prefixes.update({str(k): str(v) for k, v in data["prefixes"].items()})
    return settings


def save_settings(settings: FinderSettings, path: Path | None = None) -> Path:
    """Write atomically (temp file + replace) so a crash never leaves half a file."""
    path = path or settings_path()
    path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp = tempfile.mkstemp(prefix=".settings-", suffix=".json", dir=path.parent)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as handle:
            json.dump(asdict(settings), handle, indent=2)
        os.replace(tmp, path)
    except BaseException:
        Path(tmp).unlink(missing_ok=True)
        raise
    return path


def folder_of(settings: FinderSettings) -> Path:
    return Path(os.path.expandvars(os.path.expanduser(settings.folder))) if settings.folder.strip() else default_downloads_folder()


def _norm(text: str) -> str:
    return re.sub(r"[^0-9a-z]+", "", text.casefold())


def suggest_prefix(file_name: str) -> str:
    """``Time_Summary_by_Pay_Code_20261204114121 (1).csv`` -> ``Time_Summary_by_Pay_Code``."""
    stem = Path(file_name).stem
    stem = _COPY_TAIL.sub("", stem)
    return _TIMESTAMP_TAIL.sub("", stem).strip(" _-") or stem


def matches_prefix(file_name: str, prefix: str) -> bool:
    """Case, space, underscore and punctuation-insensitive 'starts with'."""
    wanted = _norm(prefix)
    return bool(wanted) and _norm(Path(file_name).stem).startswith(wanted)


def find_matches(folder: Path, prefix: str, max_age_days: int = 7, now: datetime | None = None,
                 limit: int = 8, types=UPLOAD_TYPES, today_only: bool = False) -> list[Candidate]:
    """Matching export files in ``folder`` (not subfolders), newest first.

    ``max_age_days`` <= 0 means no age limit; it is a rolling window (1 = last 24 hours).
    ``today_only`` keeps only files modified since midnight today and ignores ``max_age_days``. Unfinished browser downloads,
    Office lock files (``~$...``) and empty files are ignored.
    """
    if not _norm(prefix):
        return []
    now = now or datetime.now()
    if today_only:
        oldest = datetime.combine(now.date(), datetime.min.time())
    else:
        oldest = now - timedelta(days=max_age_days) if max_age_days > 0 else None
    found: list[Candidate] = []
    try:
        entries = list(os.scandir(folder))
    except OSError:
        return []
    for entry in entries:
        name = entry.name
        lower = name.lower()
        if name.startswith(("~$", ".")) or lower.endswith(_PARTIAL_SUFFIXES):
            continue
        if Path(lower).suffix.lstrip(".") not in types or not matches_prefix(name, prefix):
            continue
        try:
            if not entry.is_file():
                continue
            stat = entry.stat()
        except OSError:
            continue
        modified = datetime.fromtimestamp(stat.st_mtime)
        if stat.st_size == 0 or (oldest and modified < oldest):
            continue
        found.append(Candidate(Path(entry.path), modified, stat.st_size))
    found.sort(key=lambda c: (c.modified, c.name), reverse=True)
    return found[:limit]


def describe_age(modified: datetime, now: datetime | None = None) -> str:
    """'today 11:43 AM', 'yesterday 4:05 PM' or 'Dec 2 9:15 AM'."""
    now = now or datetime.now()
    clock = modified.strftime("%I:%M %p").lstrip("0")
    days = (now.date() - modified.date()).days
    if days == 0:
        return f"today {clock}"
    if days == 1:
        return f"yesterday {clock}"
    return f"{modified.strftime('%b')} {modified.day} {clock}"


def age_limit_text(settings: FinderSettings) -> str:
    """Human description of the active age limit, for captions."""
    if settings.today_only:
        return " downloaded today"
    return f" from the last {settings.max_age_days} day(s)" if settings.max_age_days > 0 else ""

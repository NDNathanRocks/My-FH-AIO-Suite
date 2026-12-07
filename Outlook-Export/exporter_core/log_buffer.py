"""In-memory run log for the Home tab console: classification, filtering, counts.

Pure Python (no Tk) so it is testable anywhere. The GUI keeps every line of the
current run here (bounded) and redraws the console from it when the filter changes.
"""
from __future__ import annotations

from collections import deque
from dataclasses import dataclass
from datetime import datetime

FILTERS = {
    "All messages": ("INFO", "SUCCESS", "WARNING", "ERROR"),
    "Warnings and errors": ("WARNING", "ERROR"),
    "Errors only": ("ERROR",),
}
MAX_LINES = 50_000  # whole-run history kept for filtering / copying


@dataclass(frozen=True)
class LogLine:
    tag: str      # INFO | SUCCESS | WARNING | ERROR (also the Tk text tag)
    text: str     # what the console shows
    time: str     # HH:MM:SS when received


def classify(level: str, message: str) -> str:
    level = (level or "").upper()
    if level in ("ERROR", "CRITICAL"):
        return "ERROR"
    if level == "WARNING":
        return "WARNING"
    return "SUCCESS" if "EXPORTED" in message else "INFO"


def display_text(message: str) -> str:
    """Drop the 'timestamp | level |' prefix the file log uses; keep the message."""
    return message.split(" | ", 2)[-1]


class LogBuffer:
    def __init__(self, max_lines: int = MAX_LINES):
        self.lines: deque[LogLine] = deque(maxlen=max_lines)
        self.dropped = 0
        self.counts = {"INFO": 0, "SUCCESS": 0, "WARNING": 0, "ERROR": 0}

    def add(self, level: str, message: str, now: datetime | None = None) -> LogLine:
        line = LogLine(classify(level, message), display_text(message), (now or datetime.now()).strftime("%H:%M:%S"))
        if len(self.lines) == self.lines.maxlen:
            self.dropped += 1
        self.lines.append(line)
        self.counts[line.tag] += 1
        return line

    def clear(self) -> None:
        self.lines.clear()
        self.dropped = 0
        self.counts = dict.fromkeys(self.counts, 0)

    @staticmethod
    def shows(line: LogLine, filter_name: str) -> bool:
        return line.tag in FILTERS.get(filter_name, FILTERS["All messages"])

    def visible(self, filter_name: str) -> list[LogLine]:
        return [line for line in self.lines if self.shows(line, filter_name)]

    def summary(self) -> str:
        parts = [f"{self.counts['ERROR']:,} error(s)", f"{self.counts['WARNING']:,} warning(s)",
                 f"{self.counts['SUCCESS']:,} exported"]
        if self.dropped:
            parts.append(f"oldest {self.dropped:,} line(s) trimmed from view; full log is in the Logs folder")
        return " · ".join(parts)

    def as_text(self, filter_name: str = "All messages") -> str:
        return "\n".join(f"{line.time}  {line.tag:<7}  {line.text}" for line in self.visible(filter_name))

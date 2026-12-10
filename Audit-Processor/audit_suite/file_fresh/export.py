"""Export cleaned tables as XLSX / CSV, singly or zipped, and raw Excel -> CSV conversion."""
from __future__ import annotations

import csv
import io
import re
import zipfile
from datetime import date, datetime, time
from pathlib import Path

import pandas as pd

from ..common.excel import styled_sheets_bytes
from ..common.files import MemoryUpload

_NUMERIC_RE = re.compile(r"^[+-]?\d[\d,]*\.?\d*%?$")


def _csv_safe(value):
    """Prefix text Excel would run as a formula (=, @, or +/- that is not a plain number)."""
    if isinstance(value, str) and value[:1] in ("=", "@", "+", "-") and not _NUMERIC_RE.match(value.strip()):
        return "'" + value
    return value


def csv_cell(value) -> str:
    """How one cell is written to CSV: dates without a midnight time, 7.0 as 7, blanks empty."""
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return ""
    if isinstance(value, (datetime, pd.Timestamp)):
        return value.strftime("%Y-%m-%d") if value.time() == time(0) else value.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(value, date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    return str(_csv_safe(value) if isinstance(value, str) else value)


def plain_text_rows(frame: pd.DataFrame) -> list[list[str]]:
    """Header + rows as text, exactly as a CSV reader would give them back (blank -> "").

    For tables that came from CSV files (every cell already text). No formula-safety
    prefix: this is for handing data to another tool, not for opening in Excel.
    """
    def text(value) -> str:
        return "" if value is None or (not isinstance(value, str) and pd.isna(value)) else str(value)
    return [[str(c) for c in frame.columns]] + [[text(v) for v in row] for row in frame.itertuples(index=False, name=None)]


def plain_csv(rows: list[list[str]]) -> bytes:
    """Comma-separated UTF-8 CSV of already-text rows (see plain_text_rows)."""
    buf = io.StringIO(newline="")
    csv.writer(buf).writerows(rows)
    return buf.getvalue().encode("utf-8")


def fresh_name(source_name: str, fmt: str, suffix: str = " - Fresh") -> str:
    stem = re.sub(r"[^\w .()-]+", "_", Path(source_name).stem).strip() or "file"
    return f"{stem}{suffix}.{fmt}"


def to_xlsx(frame: pd.DataFrame, sheet: str = "Cleaned Data") -> bytes:
    return styled_sheets_bytes({sheet[:31]: frame})


def _write_csv(rows, header=None) -> bytes:
    buf = io.StringIO(newline="")
    writer = csv.writer(buf)
    if header is not None:
        writer.writerow([csv_cell(h) for h in header])
    for row in rows:
        writer.writerow([csv_cell(v) for v in row])
    return buf.getvalue().encode("utf-8-sig")


def to_csv(frame: pd.DataFrame) -> bytes:
    return _write_csv(frame.itertuples(index=False, name=None), header=list(frame.columns))


def render(frame: pd.DataFrame, fmt: str) -> bytes:
    if fmt not in ("xlsx", "csv"):
        raise ValueError(f"Unsupported export format: {fmt}")
    return to_xlsx(frame) if fmt == "xlsx" else to_csv(frame)


def convert_to_csv(upload: MemoryUpload, sheet: str | None = None) -> bytes:
    """Whole sheet straight to CSV (no header detection or cleaning), streamed row by row."""
    from .table import iter_rows, read_head
    width = max((len(r) for r in read_head(upload, sheet)), default=0)  # keep the CSV rectangular
    return _write_csv(r + [None] * (width - len(r)) if len(r) < width else r for r in iter_rows(upload, sheet))


def zip_files(files: dict[str, bytes]) -> bytes:
    """ZIP of {file name: bytes}; duplicate names get ' (2)' suffixes."""
    buf, used = io.BytesIO(), {}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in files.items():
            used[name] = used.get(name, 0) + 1
            final = name if used[name] == 1 else f"{Path(name).stem} ({used[name]}){Path(name).suffix}"
            zf.writestr(final, data)
    return buf.getvalue()

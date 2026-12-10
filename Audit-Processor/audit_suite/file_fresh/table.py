"""Reading sheets (preview head or full, streamed), guessing the header row, building a table.

Large files: everything interactive works on ``read_head`` (the first rows only);
the full sheet is read only when the user exports or hands the file off.
"""
from __future__ import annotations

import csv
import io
import re
from datetime import date, datetime, time
from pathlib import Path
from typing import Iterator

import pandas as pd

from ..common.files import InputFileError, MemoryUpload
from ..common.text import clean_text

SCAN_ROWS = 50
HEAD_ROWS = 1000
CSV_SHEET = "CSV Data"
_NUMBER_RE = re.compile(r"^[\s$€£+-]*\d[\d,]*\.?\d*%?\s*$")
_ENCODINGS = ("utf-8-sig", "cp1252", "latin1")


def _suffix(upload: MemoryUpload) -> str:
    return Path(upload.name).suffix.lower()


# ---- CSV ----

def _csv_text(upload: MemoryUpload) -> str:
    for encoding in _ENCODINGS:
        try:
            return upload.data.decode(encoding)
        except UnicodeDecodeError:
            continue
    raise InputFileError(f"{upload.name}: the CSV could not be decoded.")


def _csv_reader(text: str):
    try:
        delimiter = csv.Sniffer().sniff(text[:8192], delimiters=",;\t|").delimiter
    except csv.Error:
        delimiter = ","
    return csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)


# ---- Excel ----

def _open_xlsx(upload: MemoryUpload):
    from openpyxl import load_workbook
    try:
        return load_workbook(io.BytesIO(upload.data), read_only=True, data_only=True)
    except Exception as exc:
        raise InputFileError(f"{upload.name}: not a readable Excel workbook ({exc}).") from exc


def _open_xls(upload: MemoryUpload):
    import xlrd
    try:
        return xlrd.open_workbook(file_contents=upload.data, on_demand=True)
    except Exception as exc:
        raise InputFileError(f"{upload.name}: not a readable .xls workbook ({exc}).") from exc


def _xls_value(cell, datemode):
    import xlrd
    if cell.ctype == xlrd.XL_CELL_DATE:
        try:
            return xlrd.xldate.xldate_as_datetime(cell.value, datemode)
        except Exception:
            return cell.value
    if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
        return None
    if cell.ctype == xlrd.XL_CELL_NUMBER and float(cell.value).is_integer():
        return int(cell.value)
    return cell.value


def sheet_names(upload: MemoryUpload) -> list[str]:
    """Worksheet names (CSV has exactly one pseudo-sheet). Cheap: no cell data is read."""
    suffix = _suffix(upload)
    if suffix == ".csv":
        return [CSV_SHEET]
    if suffix == ".xls":
        return _open_xls(upload).sheet_names()
    wb = _open_xlsx(upload)
    try:
        return list(wb.sheetnames)
    finally:
        wb.close()


def _rstrip(row: list) -> list:
    """Drop trailing empty cells (Excel often reports a far wider used range)."""
    end = len(row)
    while end and (row[end - 1] is None or row[end - 1] == ""):
        end -= 1
    return row[:end]


def iter_rows(upload: MemoryUpload, sheet: str | None = None, limit: int | None = None) -> Iterator[list[object]]:
    """Stream rows of one sheet as lists (stops after ``limit`` rows when given)."""
    suffix = _suffix(upload)
    count = 0
    if suffix == ".csv":
        for row in _csv_reader(_csv_text(upload)):
            if limit is not None and count >= limit:
                return
            count += 1
            yield row
        return
    if suffix == ".xls":
        book = _open_xls(upload)
        ws = book.sheet_by_name(sheet) if sheet else book.sheet_by_index(0)
        stop = ws.nrows if limit is None else min(ws.nrows, limit)
        for r in range(stop):
            yield _rstrip([_xls_value(c, book.datemode) for c in ws.row(r)])
        return
    if suffix not in (".xlsx", ".xlsm"):
        raise InputFileError(f"{upload.name}: unsupported file type.")
    wb = _open_xlsx(upload)
    try:
        ws = wb[sheet] if sheet else wb.worksheets[0]
        for row in ws.iter_rows(values_only=True, max_row=limit):
            yield _rstrip(list(row))
    except KeyError as exc:
        raise InputFileError(f"{upload.name}: no sheet named '{sheet}'.") from exc
    finally:
        wb.close()


def read_head(upload: MemoryUpload, sheet: str | None = None, rows: int = HEAD_ROWS) -> list[list[object]]:
    """First ``rows`` rows only: fast, whatever the file size."""
    return list(iter_rows(upload, sheet, limit=rows))


def read_sheet_raw(upload: MemoryUpload, sheet: str | None = None) -> list[list[object]]:
    """Every row of one sheet (refused up front if it would not fit in free memory)."""
    from ..common.resources import ensure_can_read
    ensure_can_read(upload, what=f"Reading all of {upload.name}")
    return list(iter_rows(upload, sheet))


def estimate_rows(upload: MemoryUpload, sheet: str | None = None) -> int | None:
    """Approximate total row count without reading cells (None when unknown)."""
    suffix = _suffix(upload)
    if suffix == ".csv":
        return upload.data.count(b"\n") + (0 if upload.data.endswith(b"\n") else 1)
    if suffix == ".xls":
        book = _open_xls(upload)
        return (book.sheet_by_name(sheet) if sheet else book.sheet_by_index(0)).nrows
    wb = _open_xlsx(upload)
    try:
        return (wb[sheet] if sheet else wb.worksheets[0]).max_row
    except Exception:
        return None
    finally:
        wb.close()


# ---- header detection ----

def _is_text_cell(value) -> bool:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return False
    if isinstance(value, (datetime, date, time, pd.Timestamp, int, float, bool)):
        return False
    text = str(value).strip()
    return bool(text) and not _NUMBER_RE.match(text)


def score_header_rows(raw: list[list[object]], scan: int = SCAN_ROWS) -> list[tuple[int, float]]:
    """Score each of the first ``scan`` rows as a potential header (higher = likelier)."""
    rows = raw[:scan]
    fill = [sum(1 for v in row if clean_text(v)) for row in raw[:scan + 4]]
    scores = []
    for i, row in enumerate(rows):
        texts = [clean_text(v) for v in row if _is_text_cell(v)]
        filled = fill[i]
        if filled == 0 or not texts:
            scores.append((i, 0.0))
            continue
        unique_ratio = len({t.casefold() for t in texts}) / len(texts)
        text_ratio = len(texts) / filled
        below = [f for f in fill[i + 1:] if f > 0][:3]  # next non-blank rows
        support = (sum(1 for f in below if f >= 0.6 * filled) / len(below)) if below else 0.0
        scores.append((i, round(len(texts) * unique_ratio * text_ratio * (0.25 + 0.75 * support), 3)))
    return scores


def guess_header_row(raw: list[list[object]], scan: int = SCAN_ROWS) -> tuple[int, str]:
    """Return (0-based header row, confidence 'high'|'low').

    Ties go to the earliest row; a later row that repeats the winner's text
    (a page-break header) is not counted as a competing candidate.
    """
    scores = score_header_rows(raw, scan)
    if not scores or max(s for _, s in scores) <= 0:
        return 0, "low"
    best_idx, best_score = sorted(scores, key=lambda s: (-s[1], s[0]))[0]
    best_text = [clean_text(v).casefold() for v in raw[best_idx]]
    rivals = [s for i, s in scores if i != best_idx and [clean_text(v).casefold() for v in raw[i]] != best_text]
    runner = max(rivals, default=0.0)
    return best_idx, "high" if best_score >= 2 and runner < 0.85 * best_score else "low"


def build_table(raw: list[list[object]], header_row: int) -> pd.DataFrame:
    """Build a frame using ``header_row`` as the header.

    A column with data but no header is kept (named ``Column N``); repeated
    header names get ``(2)``, ``(3)``... suffixes. ``frame.attrs`` records
    ``header_row``, ``duplicate_headers`` and ``source_rows``.
    """
    if not raw or header_row < 0 or header_row >= len(raw):
        raise InputFileError("That row is outside the file.")
    body_rows = raw[header_row + 1:]
    width = max([len(raw[header_row])] + [len(r) for r in body_rows])
    header = [clean_text(v) for v in raw[header_row]] + [""] * (width - len(raw[header_row]))
    names, seen, duplicated = [], {}, []
    for i, h in enumerate(header):
        base = h or f"Column {i + 1}"
        seen[base] = seen.get(base, 0) + 1
        if seen[base] > 1:
            duplicated.append(base)
        names.append(base if seen[base] == 1 else f"{base} ({seen[base]})")
    data = [list(r) + [None] * (width - len(r)) if len(r) < width else list(r) for r in body_rows]
    frame = pd.DataFrame(data, columns=names, dtype=object)
    frame.attrs.update(header_row=header_row, duplicate_headers=sorted(set(duplicated)), source_rows=len(frame))
    return frame


def read_table(upload: MemoryUpload, sheet: str | None, header_row: int) -> pd.DataFrame:
    """Full table from ``header_row`` (reads the whole sheet)."""
    return build_table(read_sheet_raw(upload, sheet), header_row)

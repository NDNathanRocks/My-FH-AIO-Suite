"""Reading raw sheets, guessing the header row, and building a table from it."""
from __future__ import annotations

import io
import re
from datetime import date, datetime
from pathlib import Path

import pandas as pd

from ..common.files import InputFileError, MemoryUpload, read_raw
from ..common.text import clean_text

SCAN_ROWS = 50
_NUMBER_RE = re.compile(r"^[\s$€£+-]*\d[\d,]*\.?\d*%?\s*$")


def sheet_names(upload: MemoryUpload) -> list[str]:
    """Worksheet names (CSV has exactly one pseudo-sheet)."""
    suffix = Path(upload.name).suffix.lower()
    if suffix == ".csv":
        return ["CSV Data"]
    engine = "xlrd" if suffix == ".xls" else "openpyxl"
    try:
        return pd.ExcelFile(io.BytesIO(upload.data), engine=engine).sheet_names
    except Exception as exc:
        raise InputFileError(f"{upload.name}: not a readable Excel workbook ({exc}).") from exc


def read_sheet_raw(upload: MemoryUpload, sheet: str | None = None) -> list[list[object]]:
    """Raw rows of one worksheet with no header interpretation."""
    suffix = Path(upload.name).suffix.lower()
    if suffix == ".csv" or sheet is None or sheet == sheet_names(upload)[0]:
        return read_raw(upload)
    engine = "xlrd" if suffix == ".xls" else "openpyxl"
    try:
        return pd.read_excel(io.BytesIO(upload.data), sheet_name=sheet, header=None, dtype=object, engine=engine).values.tolist()
    except Exception as exc:
        raise InputFileError(f"{upload.name}: could not read sheet '{sheet}' ({exc}).") from exc


def _is_text_cell(value) -> bool:
    if value is None or (not isinstance(value, str) and pd.isna(value)):
        return False
    if isinstance(value, (datetime, date, pd.Timestamp, int, float, bool)):
        return False
    text = str(value).strip()
    return bool(text) and not _NUMBER_RE.match(text)


def score_header_rows(raw: list[list[object]], scan: int = SCAN_ROWS) -> list[tuple[int, float]]:
    """Score each of the first ``scan`` rows as a potential header (higher = likelier)."""
    rows = raw[:scan]
    fill = [sum(1 for v in row if clean_text(v)) for row in rows]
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
        score = len(texts) * unique_ratio * text_ratio * (0.25 + 0.75 * support)
        scores.append((i, round(score, 3)))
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

    Unlike the audit readers, a column with data but no header is kept (named
    ``Column N``); repeated header names get ``(2)``, ``(3)``... suffixes.
    ``frame.attrs`` records ``header_row``, ``duplicate_headers`` and ``source_rows``.
    """
    if not raw or header_row < 0 or header_row >= len(raw):
        raise InputFileError("That row is outside the file.")
    body_rows = raw[header_row + 1:]
    width = max([len(raw[header_row])] + [len(r) for r in body_rows] or [0])
    header = [clean_text(v) for v in raw[header_row]] + [""] * (width - len(raw[header_row]))
    names, seen, duplicated = [], {}, []
    for i, h in enumerate(header):
        base = h or f"Column {i + 1}"
        seen[base] = seen.get(base, 0) + 1
        if seen[base] > 1:
            duplicated.append(base)
        names.append(base if seen[base] == 1 else f"{base} ({seen[base]})")
    data = [list(r) + [None] * (width - len(r)) for r in body_rows]
    frame = pd.DataFrame(data, columns=names, dtype=object)
    frame.attrs.update(header_row=header_row, duplicate_headers=sorted(set(duplicated)), source_rows=len(frame))
    return frame

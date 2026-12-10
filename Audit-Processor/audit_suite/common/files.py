"""Shared upload validation and table reading for every tool.

Uploads are held in memory only (``MemoryUpload``); nothing is written to disk.
"""
from __future__ import annotations

import csv
import io
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path

import pandas as pd

from ..config import COMBINED_ID_COLUMNS, FILE_FRESH_MAX_UPLOAD_BYTES, MAX_UPLOAD_BYTES, UPLOAD_TYPES
from .text import clean_text, employee_key, normalize_header

# Standard ID columns that may instead be supplied by an "Employee Number & Name" column.
ID_COLUMNS = ("EE ID", "Employee ID", "EmployeeNumber", "Employee Number")
_ID_NORM = {normalize_header(c) for c in ID_COLUMNS}
_COMBINED_NORM = [normalize_header(c) for c in COMBINED_ID_COLUMNS]


def _has_required(required_norm: set, row_norm: set) -> bool:
    """All required headers present; a missing ID column counts as present when a combined
    'Employee Number & Name' column is there (the ID is derived from it in require_columns)."""
    missing = required_norm - row_norm
    return all(m in _ID_NORM for m in missing) and (not missing or any(c in row_norm for c in _COMBINED_NORM))


class InputFileError(ValueError):
    """A user-facing problem with an uploaded file (message is safe to display)."""


EXCEL_SUFFIXES = (".xlsx", ".xlsm", ".xls")


@dataclass(frozen=True)
class MemoryUpload:
    """Upload snapshot that survives Streamlit widget cleanup between stages.

    An Excel upload is parsed once (``read_raw``) and the parsed rows are kept on the
    object with their original cell types (dates, numbers), so later reads (column
    pickers, every audit sharing the export, the run) are as fast as a CSV without the
    type loss of a real CSV conversion. The rows live only as long as the upload.
    """
    name: str
    data: bytes
    _rows: object = field(default=None, compare=False, repr=False)

    def remember_rows(self, rows) -> None:
        object.__setattr__(self, "_rows", rows)

    def is_excel(self) -> bool:
        return Path(self.name).suffix.lower() in EXCEL_SUFFIXES

    def getvalue(self) -> bytes:
        return self.data

    def stream(self) -> io.BytesIO:
        buf = io.BytesIO(self.data)
        buf.name = self.name  # type: ignore[attr-defined]
        return buf


def validate_upload(name: str, data: bytes, allowed=UPLOAD_TYPES, max_bytes: int = MAX_UPLOAD_BYTES) -> MemoryUpload:
    """Return a MemoryUpload or raise InputFileError with an actionable message."""
    safe_name = re.split(r"[\\/]", str(name or "upload"))[-1] or "upload"  # strip any client-supplied path
    suffix = Path(safe_name).suffix.lower().lstrip(".")
    if suffix not in allowed:
        raise InputFileError(f"{safe_name}: unsupported file type. Upload {', '.join(t.upper() for t in allowed)}.")
    if not data:
        raise InputFileError(f"{safe_name}: the file is empty.")
    if len(data) > max_bytes:
        hint = ""
        if max_bytes < FILE_FRESH_MAX_UPLOAD_BYTES:
            hint = (f" Open File Fresh (takes files up to {FILE_FRESH_MAX_UPLOAD_BYTES // (1024 * 1024)} MB), keep only the "
                    "columns/rows you need, then use 'Continue in another tool' to send the smaller table here.")
        raise InputFileError(f"{safe_name}: exceeds the {max_bytes // (1024 * 1024)} MB limit.{hint}")
    from .resources import check_workbook_archive
    check_workbook_archive(safe_name, data)  # reads only the ZIP directory: refuses ZIP bombs up front
    return MemoryUpload(safe_name, bytes(data))


def _read_excel(data: bytes, engine: str, name: str) -> list[list[object]]:
    try:
        return pd.read_excel(io.BytesIO(data), header=None, dtype=object, engine=engine).values.tolist()
    except (zipfile.BadZipFile, KeyError) as exc:
        raise InputFileError(f"{name}: not a readable Excel workbook (corrupt, password-protected, or a different format renamed to .{engine == 'xlrd' and 'xls' or 'xlsx'}).") from exc
    except ImportError as exc:
        raise InputFileError(f"{name}: reading this format needs an extra package ({exc}). Re-run the install step.") from exc
    except ValueError as exc:
        raise InputFileError(f"{name}: could not be read as Excel ({exc}).") from exc


def read_raw(uploaded_file) -> list[list[object]]:
    """Read the first worksheet / CSV into raw rows (no header detection).

    Excel rows are cached on a ``MemoryUpload`` after the first parse; each call gets
    its own copy so callers can never change the cached rows.
    """
    cached = getattr(uploaded_file, "_rows", None)
    if cached is not None:
        return [list(row) for row in cached]
    data = uploaded_file.getvalue()
    name = Path(uploaded_file.name).name
    suffix = Path(name).suffix.lower()
    if not data:
        raise InputFileError(f"{name}: the file is empty.")
    from .resources import ensure_can_read
    ensure_can_read(uploaded_file, full_run=True)  # refuse before parsing if the run would not fit in memory
    if suffix == ".csv":
        last_error = None
        for encoding in ("utf-8-sig", "utf-8", "cp1252", "latin1"):
            try:
                text = data.decode(encoding)
            except UnicodeDecodeError as exc:
                last_error = exc
                continue
            try:
                delimiter = csv.Sniffer().sniff(text[:8192], delimiters=",;\t|").delimiter
            except csv.Error:
                delimiter = ","
            rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=delimiter))
            if not rows:
                raise InputFileError(f"{name}: the CSV is empty.")
            return rows
        raise InputFileError(f"{name}: the CSV could not be decoded. Last error: {last_error}")
    if suffix in EXCEL_SUFFIXES:
        rows = _read_excel(data, "xlrd" if suffix == ".xls" else "openpyxl", name)
        remember = getattr(uploaded_file, "remember_rows", None)
        if remember is not None:
            remember(rows)
            return [list(row) for row in rows]
        return rows
    raise InputFileError(f"{name}: unsupported file type. Upload CSV, XLSX, XLSM, or XLS.")


def locate_table(raw_rows, expected_columns, required_columns=None) -> pd.DataFrame:
    """Find the header row (within the first 50 rows) that holds the required columns."""
    expected_norm = {normalize_header(c) for c in expected_columns}
    required_norm = {normalize_header(c) for c in (required_columns or expected_columns)}
    candidates = []
    for index, row in enumerate(raw_rows[:50]):
        row_norm = {normalize_header(v) for v in row if clean_text(v)}
        candidates.append((_has_required(required_norm, row_norm), len(expected_norm & row_norm), index))
    has_required, _, header_index = max(candidates, default=(False, 0, -1))
    if not has_required:
        raise InputFileError("Could not identify the table header. Required columns: " + ", ".join(required_columns or expected_columns))
    return table_from_header(raw_rows, header_index)


def table_from_header(raw_rows, header_index: int) -> pd.DataFrame:
    """Build a frame from ``header_index``. Fully blank rows are dropped and counted
    in ``frame.attrs['blank_rows_skipped']`` so callers can report them."""
    headers = [clean_text(v) for v in raw_rows[header_index]]
    while headers and not headers[-1]:
        headers.pop()
    if not headers:
        raise InputFileError("The uploaded file does not contain a usable header row.")
    seen, unique_headers = {}, []
    for i, header in enumerate(headers):
        base = header or f"Unnamed Column {i + 1}"
        seen[base] = seen.get(base, 0) + 1
        unique_headers.append(base if seen[base] == 1 else f"{base} ({seen[base]})")
    width = len(unique_headers)
    body = [list(row[:width]) + [None] * max(0, width - len(row)) for row in raw_rows[header_index + 1:]]
    full = pd.DataFrame(body, columns=unique_headers)
    frame = full.dropna(how="all")
    blank_rows = len(full) - len(frame)
    frame = frame.loc[:, ~frame.columns.astype(str).str.startswith("Unnamed Column")].reset_index(drop=True)
    frame.attrs["source_rows"] = len(full)
    frame.attrs["blank_rows_skipped"] = int(blank_rows)
    return frame


def detect_existing_table(raw) -> pd.DataFrame:
    """Header heuristic for already-filtered tables: widest early row, preferring EE ID headers."""
    best_index, best_score = -1, -1
    for index, row in enumerate(raw[:50]):
        values = [clean_text(v) for v in row if clean_text(v)]
        normalized = {normalize_header(v) for v in values}
        preferred = {"ee id", "employee id", *_COMBINED_NORM}
        score = len(values) + (1000 if normalized & preferred else 0)
        if score > best_score:
            best_index, best_score = index, score
    if best_index < 0:
        raise InputFileError("Could not find a table header in the uploaded file.")
    return table_from_header(raw, best_index)


def require_columns(frame: pd.DataFrame, columns) -> pd.DataFrame:
    lookup = {normalize_header(c): c for c in frame.columns}
    missing = [c for c in columns if normalize_header(c) not in lookup]
    combined = next((lookup[c] for c in _COMBINED_NORM if c in lookup), None)
    derived = [c for c in missing if normalize_header(c) in _ID_NORM] if combined else []
    if derived:
        # e.g. no "EE ID" but "Employee Number & Name" = "123456 - SMITH,JOHN": add "EE ID" = 123456
        # just before it; the original column is kept unchanged.
        attrs = dict(frame.attrs)
        frame = frame.copy()
        position = list(frame.columns).index(combined)
        for column in derived:
            frame.insert(position, column, frame[combined].map(employee_key))
            position += 1
        frame.attrs.update(attrs)
        frame.attrs["id_notes"] = [f"{', '.join(derived)} taken from the first digits of '{combined}' "
                                   "(the file has no separate ID column)."]
        lookup = {normalize_header(c): c for c in frame.columns}
        missing = [c for c in columns if normalize_header(c) not in lookup]
    if missing:
        raise InputFileError("Missing required column(s): " + ", ".join(missing))
    renamed = frame.rename(columns={lookup[normalize_header(c)]: c for c in columns})
    renamed.attrs.update(frame.attrs)
    return renamed


def read_table(uploaded_file, expected_columns, required_columns) -> pd.DataFrame:
    """read_raw + locate_table + require_columns, the standard audit-source read."""
    return require_columns(locate_table(read_raw(uploaded_file), expected_columns, required_columns), required_columns)


def prepare_upload(upload: MemoryUpload) -> MemoryUpload:
    """Convert an Excel upload once, right away (no-op for CSV or already-converted files).

    A file that cannot be parsed is left as-is, so the same error is reported where it
    always was (column pickers / run).
    """
    if upload is not None and upload.is_excel() and upload._rows is None:
        try:
            read_raw(upload)
        except InputFileError:
            pass
    return upload

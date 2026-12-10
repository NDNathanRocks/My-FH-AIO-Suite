"""Workbook writers shared by all tools. Output is built in memory."""
from __future__ import annotations

import io
from copy import copy
from datetime import date, datetime, time

import numpy as np
import pandas as pd
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.table import Table, TableStyleInfo

from ..config import DATE_FMT
from .text import clean_text

XLSX_MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
EXCEL_MAX_ROWS = 1_048_576
CELL_BYTES = 400            # memory per cell while openpyxl builds a workbook in normal mode (measured ~250)
STREAM_ABOVE_CELLS = 200_000  # bigger plain sheets are streamed: memory stays flat whatever the size


def _check_rows(rows: int, what: str) -> None:
    if rows > EXCEL_MAX_ROWS:
        raise ValueError(f"{what} has {rows - 1:,} rows; one Excel sheet holds at most {EXCEL_MAX_ROWS - 1:,}. "
                         "Use CSV, or filter the rows first.")


def visible_columns(frame: pd.DataFrame) -> pd.DataFrame:
    """Drop internal helper columns (prefixed with ``_``)."""
    return frame.drop(columns=[c for c in frame.columns if str(c).startswith("_")], errors="ignore")


def audit_workbook_bytes(frame: pd.DataFrame, audit_name: str, source_name: str) -> bytes:
    """Single-sheet 'Audit Results' workbook.

    Run notes (fallbacks, duplicates, unmatched counts) are intentionally NOT
    written to the workbook; the UI shows them and offers a separate run report.
    """
    safe_frame = visible_columns(frame).copy()
    for column in safe_frame.columns:
        # Keep text that looks like a formula as text (prevents formula injection).
        safe_frame[column] = safe_frame[column].map(lambda v: "'" + v if isinstance(v, str) and v.startswith("=") else v)
    width_cols = len(safe_frame.columns)
    rows = len(safe_frame)
    _check_rows(rows + 5, "The audit result")
    from .resources import ensure_memory
    ensure_memory(rows * max(width_cols, 1) * CELL_BYTES, "Building the audit workbook")
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
        safe_frame.to_excel(writer, sheet_name="Audit Results", index=False, startrow=4)
        ws = writer.book["Audit Results"]
        ws.sheet_view.showGridLines = False
        ws.freeze_panes = "A6"
        ws["A1"], ws["A2"], ws["A3"] = audit_name, f"Processed: {date.today():{DATE_FMT}}", f"Source: {source_name} | Findings: {rows:,}"
        ws["A1"].font, ws["A1"].fill = Font(size=16, bold=True, color="FFFFFF"), PatternFill("solid", fgColor="17365D")
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max(1, width_cols))
        for cell in ws[5]:
            cell.fill, cell.font = PatternFill("solid", fgColor="1F4E78"), Font(color="FFFFFF", bold=True)
        if rows and width_cols:
            table = Table(displayName="AuditResultsTable", ref=f"A5:{get_column_letter(width_cols)}{5 + rows}")
            table.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            ws.add_table(table)
        elif width_cols:
            ws["A6"] = "No findings matched the audit rules."
        # Same look as before, built once per column/finding kind and copied to each cell
        # (creating style objects per cell took ~95% of the run time on large results).
        thin = Side(style="thin", color="D9E1F2")
        finding_col = list(safe_frame.columns).index("Audit Finding") + 1 if rows and width_cols and "Audit Finding" in safe_frame.columns else None
        match_fill, match_font = PatternFill("solid", fgColor="E2F0D9"), Font(color="375623")
        issue_fill, issue_font = PatternFill("solid", fgColor="FCE4D6"), Font(color="9C0006")
        for col_idx, name in enumerate(safe_frame.columns, 1):
            values = [str(name)] + [clean_text(v) for v in safe_frame.iloc[:, col_idx - 1].head(250)]
            width = min(max(max(map(len, values)) + 2, 12), 42)
            ws.column_dimensions[get_column_letter(col_idx)].width = width
            alignment, border = Alignment(vertical="top", wrap_text=width >= 30), Border(bottom=thin)
            prepared = {}  # (finding kind, cell's own style e.g. a date format) -> finished StyleArray
            for row in range(6, 6 + rows):
                cell = ws.cell(row, col_idx)
                kind = (None if col_idx != finding_col else clean_text(cell.value) == "Hours Match",
                        tuple(cell._style) if cell._style is not None else None)
                if kind not in prepared:
                    if kind[0] is not None:
                        cell.fill, cell.font = (match_fill, match_font) if kind[0] else (issue_fill, issue_font)
                    cell.alignment, cell.border = alignment, border
                    prepared[kind] = copy(cell._style)
                else:
                    cell._style = copy(prepared[kind])
        ws.auto_filter.ref = None
    return output.getvalue()


def styled_sheets_bytes(sheets: dict[str, pd.DataFrame], header_color: str = "0F766E",
                        stream_above: int = STREAM_ABOVE_CELLS) -> bytes:
    """Plain multi-sheet workbook with bold coloured headers, filters and frozen top row.

    String values starting with '=' are stored as text, never as formulas. Sheets with more
    than ``stream_above`` cells in total are written row by row (same look, flat memory).
    """
    for name, frame in sheets.items():
        _check_rows(len(frame) + 1, f"Sheet '{name}'")
    if sum(len(f) * max(len(f.columns), 1) for f in sheets.values()) > stream_above:
        return _streamed_sheets_bytes(sheets, header_color)
    bio = io.BytesIO()
    with pd.ExcelWriter(bio, engine="openpyxl") as writer:
        for name, frame in sheets.items():
            frame.to_excel(writer, sheet_name=name, index=False)
        for ws in writer.book.worksheets:
            for row in ws.iter_rows(min_row=2):
                for cell in row:
                    if cell.data_type == "f":
                        cell.data_type = "s"
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for cell in ws[1]:
                cell.font = Font(bold=True, color="FFFFFF")
                cell.fill = PatternFill("solid", fgColor=header_color)
            for i, col in enumerate(ws.columns, 1):
                width = max((len(str(c.value)) if c.value is not None else 0 for c in list(col)[:250]), default=0) + 2
                ws.column_dimensions[get_column_letter(i)].width = min(max(width, 12), 55)
    return bio.getvalue()


# ---- streamed writer for big plain sheets (same output as styled_sheets_bytes) ----

_DATETIME_FMT, _DATE_FMT = "YYYY-MM-DD HH:MM:SS", "YYYY-MM-DD"  # what pandas' Excel writer uses


def _excel_value(value):
    """(value, number format or None, write as text) the way pandas' openpyxl writer would."""
    if value is None:
        return None, None, False
    if isinstance(value, str):
        return value, None, value.startswith("=")
    if isinstance(value, (bool, np.bool_)):
        return bool(value), None, False
    if isinstance(value, pd.Timestamp):
        return (None, None, False) if pd.isna(value) else (value.to_pydatetime(), _DATETIME_FMT, False)
    if isinstance(value, datetime):
        return value, _DATETIME_FMT, False
    if isinstance(value, date):
        return datetime(value.year, value.month, value.day), _DATE_FMT, False
    if isinstance(value, time):
        return value, None, False
    if isinstance(value, np.integer):
        return int(value), None, False
    if isinstance(value, (float, np.floating)):
        return (None, None, False) if np.isnan(value) else (float(value), None, False)
    try:
        if pd.isna(value):
            return None, None, False
    except (TypeError, ValueError):
        pass
    return value, None, False


def _streamed_sheets_bytes(sheets: dict[str, pd.DataFrame], header_color: str) -> bytes:
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    wb = Workbook(write_only=True)
    header_font, header_fill = Font(bold=True, color="FFFFFF"), PatternFill("solid", fgColor=header_color)
    side = Side(style="thin")
    header_border, header_align = Border(left=side, right=side, top=side, bottom=side), Alignment(horizontal="center", vertical="top")
    for name, frame in sheets.items():
        ws = wb.create_sheet(name)
        columns = list(frame.columns)
        width = len(columns)
        ws.freeze_panes = "A2"
        if width:
            ws.auto_filter.ref = f"A1:{get_column_letter(width)}{len(frame) + 1}"
        head = frame.head(249)
        for i, column in enumerate(columns, 1):
            shown = [str(column)] + [str(v) for v in (_excel_value(x)[0] for x in head.iloc[:, i - 1]) if v is not None]
            ws.column_dimensions[get_column_letter(i)].width = min(max(max(map(len, shown)) + 2, 12), 55)
        header = []
        for column in columns:
            cell = WriteOnlyCell(ws, value=str(column))
            cell.font, cell.fill, cell.border, cell.alignment = header_font, header_fill, header_border, header_align
            header.append(cell)
        ws.append(header)
        for row in frame.itertuples(index=False, name=None):
            out = []
            for raw in row:
                value, fmt, as_text = _excel_value(raw)
                if fmt is None and not as_text:
                    out.append(value)
                    continue
                cell = WriteOnlyCell(ws, value=value)
                if as_text:
                    cell.data_type = "s"
                if fmt:
                    cell.number_format = fmt
                out.append(cell)
            ws.append(out)
    bio = io.BytesIO()
    wb.save(bio)
    return bio.getvalue()

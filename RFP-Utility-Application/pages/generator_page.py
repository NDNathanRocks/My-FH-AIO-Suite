# generator_page.py

from __future__ import annotations

import os
import csv
import re
import shutil
import tempfile
from typing import Dict, Tuple, Optional, List, Set

import pandas as pd
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import column_index_from_string
from openpyxl.worksheet.worksheet import Worksheet

from PySide6.QtWidgets import (
    QWidget, QVBoxLayout, QHBoxLayout,
    QToolBar, QApplication,
    QLabel, QLineEdit, QPushButton,
    QComboBox, QCheckBox,
    QProgressBar, QMessageBox,
    QDialog, QTextBrowser, QFileDialog,
    QSizePolicy, QToolButton
)
from PySide6.QtGui import (
    QAction, QPalette, QColor, QDesktopServices, QKeySequence, QShortcut, QGuiApplication
)
from PySide6.QtCore import Qt, QUrl, QTimer, QThread, QObject, Signal

from utils.csv_utils import EditCSVDialog
from utils.paths_config import DEFAULT_RFPS_FOLDER, DEFAULT_INVOICE_TRACKER
from utils.app_utils import (
    get_tracker_path, get_company_csv_path,
    get_template_path, load_config, save_config_merge,
    process_csv_and_fill_pdfs,
    _force_excel_recalc, run_excel_recalc_subprocess, refresh_common_paths, ensure_tracker_closed_interactive,
    save_workbook_safe,
)
from utils.logging_utils import get_logger, new_run_id, log_timing

logger = get_logger(__name__)

# ──────────────────────────────────────────────────────────────────────────────
# Constants
# ──────────────────────────────────────────────────────────────────────────────
EXCLUDED_SHEETS: Tuple[str, ...] = ("Summary", "Vendor Credits")
HEADER_ROW_INDEX: int = 3  # 1‑based header row index in tracker sheets

# ──────────────────────────────────────────────────────────────────────────────
# Helpers (pure / testable)
# ──────────────────────────────────────────────────────────────────────────────

def _header_map(ws: Worksheet, header_row: int = HEADER_ROW_INDEX) -> Dict[str, str]:
    """Map header text → column letter for the specified header row."""
    return {
        (cell.value or "").strip(): get_column_letter(cell.column)
        for cell in ws[header_row]
        if cell.value and str(cell.value).strip()
    }


def _read_payee_info(csv_path: str) -> Dict[str, Dict[str, str]]:
    """Return mapping CompanyName → full CSV row (keys trimmed)."""
    info: Dict[str, Dict[str, str]] = {}
    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        for row in csv.DictReader(f):
            clean = {str(k).strip(): (str(v).strip() if v is not None else "") for k, v in row.items()}
            key = clean.get("CompanyName") or clean.get("Company Name")
            if key:
                info[key] = clean
    return info


def _find_vendor_sheet(
    tracker_path: str,
    vendor_id: str,
    *,
    preferred_sheet: str = "",
    run_id: str = "-",
) -> Optional[str]:
    """Find the first sheet that contains vendor_id in column 'Vendor ID'."""

    def _norm_sheet_key(name: str) -> str:
        return re.sub(r"[^a-z0-9]+", "", str(name or "").lower())

    wb = load_workbook(tracker_path, data_only=True, read_only=True)  # read_only mode
    try:
        vendor_sheets = [s for s in wb.sheetnames if s not in EXCLUDED_SHEETS]
        ordered_sheets = list(vendor_sheets)

        if preferred_sheet:
            pref_norm = _norm_sheet_key(preferred_sheet)
            exact = [s for s in vendor_sheets if _norm_sheet_key(s) == pref_norm]
            contains = [
                s
                for s in vendor_sheets
                if s not in exact and (pref_norm in _norm_sheet_key(s) or _norm_sheet_key(s) in pref_norm)
            ]
            ordered_sheets = exact + contains + [s for s in vendor_sheets if s not in exact and s not in contains]

        for name in ordered_sheets:
            ws = wb[name]
            hdr = _header_map(ws)
            col_vid = hdr.get("Vendor ID")
            if not col_vid:
                logger.debug(
                    "Generator vendor-sheet scan skip | sheet=%s | reason=missing_vendor_id_column",
                    name,
                    extra={"run_id": run_id},
                )
                continue

            try:
                vid_col_idx = column_index_from_string(col_vid)
            except Exception:
                logger.warning(
                    "Generator vendor-sheet scan skip | sheet=%s | reason=invalid_vendor_id_column | column=%s",
                    name,
                    col_vid,
                    extra={"run_id": run_id},
                )
                continue

            scanned_rows = 0
            blank_streak = 0
            for values in ws.iter_rows(
                min_row=HEADER_ROW_INDEX + 1,
                min_col=vid_col_idx,
                max_col=vid_col_idx,
                values_only=True,
            ):
                scanned_rows += 1
                current_vid = str((values[0] if values else "") or "").strip()

                if not current_vid:
                    blank_streak += 1
                    # Avoid scanning huge formatted tails in some sheets.
                    if scanned_rows >= 5000 and blank_streak >= 5000:
                        logger.debug(
                            "Generator vendor-sheet scan early-stop | sheet=%s | reason=blank_tail | scanned_rows=%s",
                            name,
                            scanned_rows,
                            extra={"run_id": run_id},
                        )
                        break
                else:
                    blank_streak = 0

                if current_vid == vendor_id:
                    row_num = HEADER_ROW_INDEX + scanned_rows
                    logger.info(
                        "Generator vendor-sheet matched | vendor_id=%s | sheet=%s | row=%s | scanned_rows=%s",
                        vendor_id,
                        name,
                        row_num,
                        scanned_rows,
                        extra={"run_id": run_id},
                    )
                    return name

        logger.warning(
            "Generator vendor-sheet not found | vendor_id=%s | sheets_scanned=%s | preferred_sheet=%s",
            vendor_id,
            len(ordered_sheets),
            preferred_sheet,
            extra={"run_id": run_id},
        )
        return None
    finally:
        wb.close()


def _norm_sheet_key(name: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", str(name or "").lower())


def _ordered_vendor_sheets(vendor_sheets: List[str], preferred_sheet: str) -> List[str]:
    """Same search order as _find_vendor_sheet: exact name, then partial name match, then the rest."""
    if not preferred_sheet:
        return list(vendor_sheets)
    pref_norm = _norm_sheet_key(preferred_sheet)
    exact = [s for s in vendor_sheets if _norm_sheet_key(s) == pref_norm]
    contains = [
        s for s in vendor_sheets
        if s not in exact and (pref_norm in _norm_sheet_key(s) or _norm_sheet_key(s) in pref_norm)
    ]
    return exact + contains + [s for s in vendor_sheets if s not in exact and s not in contains]


def _sheet_vendor_ids(ws) -> Optional[Set[str]]:
    """All Vendor IDs on a sheet (None if it has no Vendor ID column). Same scan rules as _find_vendor_sheet."""
    col_vid = _header_map(ws).get("Vendor ID")
    if not col_vid:
        return None
    try:
        vid_col_idx = column_index_from_string(col_vid)
    except Exception:
        return None
    found: Set[str] = set()
    scanned_rows = blank_streak = 0
    for values in ws.iter_rows(min_row=HEADER_ROW_INDEX + 1, min_col=vid_col_idx, max_col=vid_col_idx, values_only=True):
        scanned_rows += 1
        current_vid = str((values[0] if values else "") or "").strip()
        if not current_vid:
            blank_streak += 1
            if scanned_rows >= 5000 and blank_streak >= 5000:
                break
        else:
            blank_streak = 0
            found.add(current_vid)
    return found


def _map_vendor_sheets(tracker_path: str, agencies: Dict[str, str], *, run_id: str = "-") -> Dict[str, Optional[str]]:
    """{agency: vendor_id} -> {agency: sheet or None}, opening the tracker once.

    Gives the same sheet as calling _find_vendor_sheet(vendor_id, preferred_sheet=agency) per agency.
    """
    wb = load_workbook(tracker_path, data_only=True, read_only=True)
    try:
        vendor_sheets = [s for s in wb.sheetnames if s not in EXCLUDED_SHEETS]
        ids_cache: Dict[str, Optional[Set[str]]] = {}
        result: Dict[str, Optional[str]] = {}
        for agency, vid in agencies.items():
            result[agency] = None
            for name in _ordered_vendor_sheets(vendor_sheets, agency):
                if name not in ids_cache:
                    ids_cache[name] = _sheet_vendor_ids(wb[name])
                ids = ids_cache[name]
                if ids is not None and vid in ids:
                    result[agency] = name
                    break
        logger.info("Generator vendor-sheet map | %s", result, extra={"run_id": run_id})
        return result
    finally:
        wb.close()


def _dump_sheet_to_temp_csv(tracker_path: str, sheet_name: str, *, run_id: str = "-") -> str:
    """Read the sheet as all-text and write a temp CSV preserving two blank rows + header."""
    return _dump_sheets_to_temp_csv(tracker_path, [sheet_name], run_id=run_id)[sheet_name]


def _dump_sheets_to_temp_csv(tracker_path: str, sheet_names: List[str], *, run_id: str = "-") -> Dict[str, str]:
    """_dump_sheet_to_temp_csv for several sheets, parsing the workbook once.

    Caller deletes the returned temp files (they contain invoice data).
    """
    # Use ExcelFile as a context manager so the underlying openpyxl ZipFile
    # is explicitly closed before we return (prevents Windows file-lock leaks).
    paths: Dict[str, str] = {}
    try:
        with pd.ExcelFile(tracker_path, engine="openpyxl") as xf:
            for sheet_name in sheet_names:
                df = pd.read_excel(
                    xf,
                    sheet_name=sheet_name,
                    header=HEADER_ROW_INDEX - 1,  # 0-based header row
                    dtype=str,
                )
                logger.info(
                    "Generator sheet dumped to CSV source | sheet=%s | rows=%s | cols=%s | headers=%s",
                    sheet_name,
                    len(df),
                    len(df.columns),
                    [str(c) for c in df.columns[:8]],
                    extra={"run_id": run_id},
                )
                paths[sheet_name] = _write_tracker_csv(df)
                del df
    except Exception:
        for path in paths.values():
            try:
                os.unlink(path)
            except OSError:
                pass
        raise
    return paths


def _write_tracker_csv(df: pd.DataFrame) -> str:
    tf = tempfile.NamedTemporaryFile(delete=False, suffix=".csv", mode='w', newline='', encoding='utf-8')
    try:
        writer = csv.writer(tf)
        writer.writerow([])
        writer.writerow([])
        writer.writerow(df.columns.tolist())
        for _, row in df.iterrows():
            vals = [(row[col] if pd.notna(row[col]) else "") for col in df.columns]
            writer.writerow(vals)
        return tf.name
    finally:
        tf.close()


def _pick_col_letter_case_insensitive(hdr: Dict[str, str], *aliases: str) -> Optional[str]:
    if not hdr:
        return None
    for a in aliases:
        if a in hdr:
            return hdr[a]
    lower = {str(k).strip().lower(): v for k, v in hdr.items()}
    for a in aliases:
        col = lower.get(str(a).strip().lower())
        if col:
            return col
    return None


def _formula_cache_health(
    tracker_path: str,
    sheet_name: str,
    *,
    only_new: bool = False,
    run_id: str = "-",
) -> Dict[str, object]:
    """Check whether formula cells in PDF-relevant columns have cached values available.

    When only_new is True, check only rows where "RFP Prepared (Y/N)" == "N".
    """
    return _formula_cache_health_many(tracker_path, [sheet_name], only_new=only_new, run_id=run_id)[sheet_name]


def _formula_cache_health_many(
    tracker_path: str,
    sheet_names: List[str],
    *,
    only_new: bool = False,
    run_id: str = "-",
) -> Dict[str, Dict[str, object]]:
    """_formula_cache_health for several sheets, opening the workbook once."""
    wb_formula = load_workbook(tracker_path, data_only=False, read_only=True)
    wb_values = load_workbook(tracker_path, data_only=True, read_only=True)
    try:
        results: Dict[str, Dict[str, object]] = {}
        for sheet_name in sheet_names:
            if sheet_name not in wb_formula.sheetnames or sheet_name not in wb_values.sheetnames:
                results[sheet_name] = {
                    "sheet": sheet_name,
                    "formula_cells": 0,
                    "missing_cached": 0,
                    "sample_missing": [],
                    "columns_checked": [],
                }
                continue
            results[sheet_name] = _sheet_cache_health(
                wb_formula[sheet_name], wb_values[sheet_name], sheet_name, only_new, run_id)
        return results
    finally:
        try:
            wb_formula.close()
        except Exception:
            pass
        try:
            wb_values.close()
        except Exception:
            pass


def _sheet_cache_health(ws_f, ws_v, sheet_name: str, only_new: bool, run_id: str) -> Dict[str, object]:
    """Cache check for one sheet (ws_f: formulas, ws_v: cached values, both read-only)."""
    hdr = _header_map(ws_f)

    inv_col = _pick_col_letter_case_insensitive(hdr, "Invoice #", "Invoice Number", "Invoice#")
    target_cols = {
        "GST Subtotals": _pick_col_letter_case_insensitive(hdr, "GST Subtotals", "GST Subtotal"),
        "Overall Invoice Bill Totals": _pick_col_letter_case_insensitive(hdr, "Overall Invoice Bill Totals", "Overall Invoice Bill Totals "),
        "Services Subtotal": _pick_col_letter_case_insensitive(hdr, "Services Subtotal", "Services Subtotals"),
        "Travel/Accom Reimbursements": _pick_col_letter_case_insensitive(hdr, "Travel/Accom Reimbursements"),
    }
    target_cols = {k: v for k, v in target_cols.items() if v}
    rfp_col = _pick_col_letter_case_insensitive(hdr, "RFP Prepared (Y/N)", "RFP Prepared", "RFP Prepared Y/N")

    formula_cells = 0
    missing_cached = 0
    sample_missing: List[Dict[str, str]] = []
    rows_checked = 0
    rows_skipped = 0

    # Stream both workbooks row by row. (Random access like ws["E10"] on a read-only
    # worksheet re-reads the sheet from the top each time, which made this check take
    # minutes on large trackers and made "Only new RFPs" look frozen.)
    idx = lambda letter: column_index_from_string(letter) - 1 if letter else None  # noqa: E731
    inv_i, rfp_i = idx(inv_col), idx(rfp_col)
    target_idx = {name: idx(letter) for name, letter in target_cols.items()}
    width = max([i for i in [inv_i, rfp_i, *target_idx.values()] if i is not None], default=0) + 1

    def _cell(row, i):
        return row[i] if i is not None and i < len(row) else None

    rows_f = ws_f.iter_rows(min_row=HEADER_ROW_INDEX + 1, max_col=width, values_only=True)
    rows_v = ws_v.iter_rows(min_row=HEADER_ROW_INDEX + 1, max_col=width, values_only=True)
    for r, (row_f, row_v) in enumerate(zip(rows_f, rows_v), start=HEADER_ROW_INDEX + 1):
        if only_new and rfp_col:
            rfp_state = str(_cell(row_f, rfp_i) or "").strip().upper()
            if rfp_state != "N":
                rows_skipped += 1
                continue

        rows_checked += 1
        inv = str(_cell(row_f, inv_i) or "").strip() if inv_col else ""
        for col_name, col_i in target_idx.items():
            formula_raw = _cell(row_f, col_i)
            if isinstance(formula_raw, str) and formula_raw.startswith("="):
                formula_cells += 1
                cached_val = _cell(row_v, col_i)
                if cached_val is None or str(cached_val).strip() == "":
                    missing_cached += 1
                    if len(sample_missing) < 10:
                        sample_missing.append({
                            "row": str(r),
                            "invoice": inv,
                            "column": col_name,
                            "formula": formula_raw,
                        })

    logger.info(
        "Generator formula cache health | sheet=%s | only_new=%s | rfp_col=%s | rows_checked=%s | rows_skipped=%s | formula_cells=%s | missing_cached=%s | columns_checked=%s",
        sheet_name,
        only_new,
        rfp_col or "",
        rows_checked,
        rows_skipped,
        formula_cells,
        missing_cached,
        list(target_cols.keys()),
        extra={"run_id": run_id},
    )
    if sample_missing:
        logger.warning(
            "Generator formula cache missing sample | sheet=%s | sample=%s",
            sheet_name,
            sample_missing,
            extra={"run_id": run_id},
        )

    return {
        "sheet": sheet_name,
        "only_new": only_new,
        "rows_checked": rows_checked,
        "rows_skipped": rows_skipped,
        "formula_cells": formula_cells,
        "missing_cached": missing_cached,
        "sample_missing": sample_missing,
        "columns_checked": list(target_cols.keys()),
    }


def _get_new_row_numbers(tracker_path: str, sheet_name: str, *, run_id: str = "-") -> List[int]:
    """Return 1-based Excel row numbers where RFP Prepared (Y/N) == 'N'."""
    return _get_new_rows_by_sheet(tracker_path, [sheet_name], run_id=run_id)[sheet_name]


def _get_new_rows_by_sheet(tracker_path: str, sheet_names: List[str], *, run_id: str = "-") -> Dict[str, List[int]]:
    """Row numbers marked 'N' in "RFP Prepared (Y/N)" for each sheet (workbook opened once)."""
    wb = load_workbook(tracker_path, data_only=True, read_only=True)
    try:
        result: Dict[str, List[int]] = {}
        for sheet_name in sheet_names:
            result[sheet_name] = []
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            hdr = _header_map(ws)
            rfp_col = _pick_col_letter_case_insensitive(hdr, "RFP Prepared (Y/N)", "RFP Prepared", "RFP Prepared Y/N")
            if not rfp_col:
                logger.warning(
                    "Generator new-row scan: RFP Prepared column not found | sheet=%s",
                    sheet_name,
                    extra={"run_id": run_id},
                )
                continue
            rfp_col_idx = column_index_from_string(rfp_col)
            new_rows = [
                r for r, values in enumerate(
                    ws.iter_rows(min_row=HEADER_ROW_INDEX + 1, min_col=rfp_col_idx, max_col=rfp_col_idx, values_only=True),
                    start=HEADER_ROW_INDEX + 1,
                )
                if values and str(values[0] or "").strip().upper() == "N"
            ]
            result[sheet_name] = new_rows
            logger.info(
                "Generator new-row scan | sheet=%s | new_rows=%s",
                sheet_name,
                new_rows,
                extra={"run_id": run_id},
            )
        return result
    finally:
        wb.close()


def _default_output_for_company(company: str) -> str:
    return os.path.join(DEFAULT_RFPS_FOLDER, company)

# ──────────────────────────────────────────────────────────────────────────────
# Tracker update helpers for "RFP Prepared (Y/N)"
# ──────────────────────────────────────────────────────────────────────────────

def _strict_cell_key(v) -> str:
    """
    Strict key for invoice comparison:
      - preserve case and all characters (spaces, '_' and '-' included)
      - trim only outer whitespace
      - coerce whole-number floats like 6058.0 to '6058'
    """
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        return str(int(v)).strip()
    return str(v).strip()

def _normalize_invoice_strict(s: str) -> str:
    """(Kept name for compatibility) Strict key: trim only; no uppercasing/normalization."""
    return _strict_cell_key(s)

def _scan_generated_invoices_from_folder(out_dir: str) -> Set[str]:
    """
    Recursively scan for generated PDFs and extract invoice numbers.
    Accepts either:
      - '... RFP <INV> - ... .pdf'   (captures <INV> up to ' - ')
      - '<INV> - ... .pdf'          (captures <INV> up to ' - ')
    <INV> may include letters/digits/spaces/_/-
    """
    invs: Set[str] = set()
    # RFP … <INV> - …
    pat_rfp   = re.compile(r'(?i)\bRFP\b\s+(.+?)\s-\s')
    # <INV> - …
    pat_plain = re.compile(r'^\s*([A-Za-z0-9 _-]+?)\s+-\s+')

    try:
        for root, _, files in os.walk(out_dir):
            for fn in files:
                if not fn.lower().endswith(".pdf"):
                    continue
                base = os.path.splitext(fn)[0]
                m = pat_rfp.search(base) or pat_plain.search(base)
                if m:
                    invs.add(_normalize_invoice_strict(m.group(1)))
    except Exception:
        pass

    return invs

def _update_tracker_rfp_prepared(tracker_path: str, sheet_name: str, invoice_numbers: Set[str], skip_update: bool = False, *, run_id: str = "-") -> Tuple[int, int, List[str], Optional[pd.DataFrame]]:
    """
    Update tracker with RFP Prepared = Y for given invoices.
    
    Args:
        tracker_path: Path to tracker Excel
        sheet_name: Sheet name to update
        invoice_numbers: Set of invoice numbers that were generated
        skip_update: If True, don't write to tracker; return DataFrame instead
        
    Returns:
        (updated_count, total_count, not_found_list, skipped_dataframe)
    """
    if not invoice_numbers:
        logger.info("Generator tracker update skipped | reason=no_generated_invoices", extra={"run_id": run_id})
        return 0, 0, [], None
    return _update_tracker_rfp_prepared_many(tracker_path, {sheet_name: invoice_numbers}, skip_update, run_id=run_id)[sheet_name]


def _update_tracker_rfp_prepared_many(
    tracker_path: str,
    invoices_by_sheet: Dict[str, Set[str]],
    skip_update: bool = False,
    *,
    run_id: str = "-",
) -> Dict[str, Tuple[int, int, List[str], Optional[pd.DataFrame]]]:
    """_update_tracker_rfp_prepared for several sheets with ONE open and ONE save of the tracker."""
    results: Dict[str, Tuple[int, int, List[str], Optional[pd.DataFrame]]] = {}
    todo = {sheet: invs for sheet, invs in invoices_by_sheet.items() if invs}
    for sheet, invs in invoices_by_sheet.items():
        if not invs:
            results[sheet] = (0, 0, [], None)
    if not todo:
        return results

    # Use read_only+data_only for preview; full open for write (data_only=True on a saved
    # workbook strips Table metadata and causes Excel to repair table1.xml on next open).
    wb = load_workbook(tracker_path, read_only=skip_update, data_only=skip_update)
    try:
        changed = False
        for sheet_name, invoice_numbers in todo.items():
            if sheet_name not in wb.sheetnames:
                logger.warning(
                    "Generator tracker update failed | reason=sheet_not_found | sheet=%s",
                    sheet_name,
                    extra={"run_id": run_id},
                )
                results[sheet_name] = (0, len(invoice_numbers), sorted(list(invoice_numbers)), None)
                continue
            ok, results[sheet_name] = _mark_rfp_prepared(wb[sheet_name], sheet_name, invoice_numbers, skip_update, run_id)
            changed = changed or ok

        # Only save if not skipping update (and a sheet was actually processed, as before)
        if not skip_update and changed:
            save_workbook_safe(wb, tracker_path)  # saves, closes, gc, then os.replace
            wb = None  # already closed inside save_workbook_safe
        return results
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def _mark_rfp_prepared(ws, sheet_name: str, invoice_numbers: Set[str], skip_update: bool, run_id: str):
    """Set RFP Prepared = Y (or collect preview rows) on one sheet. Returns (processed, result)."""

    hdr_map = _find_col_letter_from_row(ws[HEADER_ROW_INDEX])
    inv_col = _get_hdr_col(hdr_map, "Invoice #", "Invoice#", "Invoice Number")
    rfp_col = _get_hdr_col(hdr_map, "RFP Prepared (Y/N)", "RFP Prepared", "RFP Prepared Y/N")
    if not inv_col or not rfp_col:
        logger.warning(
            "Generator tracker update failed | reason=missing_required_columns | invoice_col=%s | rfp_col=%s",
            inv_col,
            rfp_col,
            extra={"run_id": run_id},
        )
        return False, (0, len(invoice_numbers), sorted(list(invoice_numbers)), None)

    # Build strict index (trim only; preserve case/symbols; coerce 6058.0 -> '6058').
    # One streaming pass (fast in read-only mode too); later duplicates win, as before.
    wanted = {_normalize_invoice_strict(inv) for inv in invoice_numbers}
    inv_i = column_index_from_string(inv_col) - 1
    headers = {i: str(v or "").strip() for i, v in enumerate(next(ws.iter_rows(min_row=HEADER_ROW_INDEX, max_row=HEADER_ROW_INDEX, values_only=True), ()), start=1)}
    index: Dict[str, int] = {}
    row_values: Dict[int, tuple] = {}
    for r, values in enumerate(ws.iter_rows(min_row=HEADER_ROW_INDEX + 1, values_only=True), start=HEADER_ROW_INDEX + 1):
        key = _normalize_invoice_strict(values[inv_i] if inv_i < len(values) else None)
        if key:
            index[key] = r
            if skip_update and key in wanted:
                row_values[r] = values

    updated = 0
    not_found: List[str] = []
    skipped_rows: List[Dict[str, any]] = []

    for inv in sorted(invoice_numbers):
        row = index.get(_normalize_invoice_strict(inv))
        if row:
            try:
                if skip_update:
                    # Collect row data for export: every column that has a header
                    row_data = {}
                    for col_idx, value in enumerate(row_values.get(row, ()), start=1):
                        header = headers.get(col_idx, "")
                        if header:
                            row_data[header] = value
                    skipped_rows.append(row_data)
                else:
                    ws[f"{rfp_col}{row}"].value = "Y"
                updated += 1
            except Exception:
                not_found.append(inv)
        else:
            not_found.append(inv)

    logger.info(
        "Generator tracker update result | sheet=%s | requested=%s | updated=%s | not_found=%s | skip_update=%s",
        sheet_name,
        len(invoice_numbers),
        updated,
        len(not_found),
        skip_update,
        extra={"run_id": run_id},
    )

    skipped_df = pd.DataFrame(skipped_rows) if skipped_rows else None
    return True, (updated, len(invoice_numbers), not_found, skipped_df)


def _norm_hdr_key(s: str) -> str:
    """Lowercase header key, remove whitespace/punct except '#', to match variants."""
    return re.sub(r'[^a-z0-9#]+', '', str(s).lower())

def _find_col_letter_from_row(row_cells) -> Dict[str, str]:
    """Return normalized header -> column letter for the given header row."""
    mapping: Dict[str, str] = {}
    for cell in row_cells:
        if cell.value and str(cell.value).strip():
            mapping[_norm_hdr_key(cell.value)] = get_column_letter(cell.column)
    return mapping

def _get_hdr_col(hmap: Dict[str, str], *aliases: str) -> Optional[str]:
    """Try multiple alias strings for a header; return the first matching column letter."""
    for a in aliases:
        col = hmap.get(_norm_hdr_key(a))
        if col:
            return col
    return None

# ──────────────────────────────────────────────────────────────────────────────
# Worker Thread for Generation (prevents UI freeze on large sheets)
# ──────────────────────────────────────────────────────────────────────────────

class GenerationWorker(QObject):
    """Worker for RFP generation. Runs in background thread to prevent UI freeze."""
    progress = Signal(int, int)  # (current_index, total)
    status = Signal(str)         # status message
    error = Signal(str)          # error message
    finished = Signal(dict)      # completion data: {out_dir, generated_count, sheet, generated_invoices}

    def __init__(self, tracker_path: str, template_path: str, company: str, selected_vid: str,
                 payee_info: dict, output_dir: str, only_new: bool, skip_update: bool, run_id: str):
        super().__init__()
        self.tracker_path = tracker_path
        self.template_path = template_path
        self.company = company
        self.selected_vid = selected_vid
        self.payee_info = payee_info
        self.output_dir = output_dir
        self.only_new = only_new
        self.skip_update = skip_update
        self.run_id = run_id
        self.invoice_csv = None
        self.recalc_copy_path = None

    def run(self):
        """Main worker thread logic. Emits signals for progress and completion."""
        tracker_for_read = self.tracker_path
        generated_invoices: Set[str] = set()
        total = 0
        out = None

        try:
            # Step 1: Locate vendor sheet
            self.status.emit("Locating vendor sheet…")
            with log_timing(logger, "Worker locate vendor sheet", run_id=self.run_id):
                sheet = _find_vendor_sheet(
                    self.tracker_path,
                    self.selected_vid,
                    preferred_sheet=self.company,
                    run_id=self.run_id,
                )
            if not sheet:
                self.error.emit(f"No sheet found for VendorID {self.selected_vid}")
                return

            # Step 2: Recalculate formula cells.
            # For new-only generation: always recalc the specific new rows so formula
            # values are guaranteed fresh regardless of cached state. Fast (~5-6 rows).
            # For full generation: check formula cache health first; only recalc if needed.
            if self.only_new:
                self.status.emit("Locating new invoice rows…")
                with log_timing(logger, "Worker locate new rows", run_id=self.run_id):
                    target_rows = _get_new_row_numbers(self.tracker_path, sheet, run_id=self.run_id)

                if target_rows:
                    self.status.emit("Refreshing target rows…")
                    fd, self.recalc_copy_path = tempfile.mkstemp(suffix=".~gen_recalc.xlsx")
                    os.close(fd)
                    os.unlink(self.recalc_copy_path)
                    shutil.copy2(self.tracker_path, self.recalc_copy_path)
                    tracker_for_read = self.recalc_copy_path

                    with log_timing(logger, "Worker Excel row recalc (only_new)", run_id=self.run_id):
                        # Run recalc in a separate process to avoid blocking the GUI
                        run_excel_recalc_subprocess(tracker_for_read, sheet_name=sheet, refresh_external=False,
                                                    row_numbers=target_rows)
                    logger.info(
                        "Worker targeted recalc complete | sheet=%s | rows=%s",
                        sheet, target_rows,
                        extra={"run_id": self.run_id},
                    )

                    with log_timing(logger, "Worker verify cache after targeted recalc", run_id=self.run_id):
                        cache_after_targeted = _formula_cache_health(
                            tracker_for_read,
                            sheet,
                            only_new=True,
                            run_id=self.run_id,
                        )

                    if int(cache_after_targeted.get("missing_cached", 0)) > 0:
                        logger.warning(
                            "Worker targeted recalc incomplete; escalating to sheet recalc | sheet=%s | missing_cached=%s",
                            sheet,
                            cache_after_targeted.get("missing_cached", 0),
                            extra={"run_id": self.run_id},
                        )
                        self.status.emit("Refreshing target sheet formulas…")
                        with log_timing(logger, "Worker Excel sheet recalc fallback (only_new)", run_id=self.run_id):
                            run_excel_recalc_subprocess(tracker_for_read, sheet_name=sheet, refresh_external=False)

                        with log_timing(logger, "Worker verify cache after sheet recalc", run_id=self.run_id):
                            cache_after_sheet = _formula_cache_health(
                                tracker_for_read,
                                sheet,
                                only_new=True,
                                run_id=self.run_id,
                            )

                        if int(cache_after_sheet.get("missing_cached", 0)) > 0:
                            logger.warning(
                                "Worker sheet recalc incomplete; escalating to full refresh | sheet=%s | missing_cached=%s",
                                sheet,
                                cache_after_sheet.get("missing_cached", 0),
                                extra={"run_id": self.run_id},
                            )
                            self.status.emit("Performing full refresh fallback…")
                            with log_timing(logger, "Worker Excel full recalc fallback (only_new)", run_id=self.run_id):
                                run_excel_recalc_subprocess(tracker_for_read, refresh_external=True)
                else:
                    logger.warning(
                        "Worker new-row scan returned none; forcing full sheet recalc fallback | sheet=%s | tracker=%s",
                        sheet,
                        self.tracker_path,
                        extra={"run_id": self.run_id},
                    )
                    fd, self.recalc_copy_path = tempfile.mkstemp(suffix=".~gen_recalc.xlsx")
                    os.close(fd)
                    os.unlink(self.recalc_copy_path)
                    shutil.copy2(self.tracker_path, self.recalc_copy_path)
                    tracker_for_read = self.recalc_copy_path

                    self.status.emit("Refreshing tracker formulas…")
                    with log_timing(logger, "Worker Excel full recalc fallback (no_new_rows)", run_id=self.run_id):
                        run_excel_recalc_subprocess(tracker_for_read, sheet_name=sheet, refresh_external=True)

                    with log_timing(logger, "Worker verify cache after full recalc fallback", run_id=self.run_id):
                        cache_after_fallback = _formula_cache_health(
                            tracker_for_read,
                            sheet,
                            only_new=True,
                            run_id=self.run_id,
                        )

                    logger.info(
                        "Worker fallback recalc complete | sheet=%s | missing_cached=%s",
                        sheet,
                        cache_after_fallback.get("missing_cached", 0),
                        extra={"run_id": self.run_id},
                    )
            else:
                self.status.emit("Checking formula cache…")
                with log_timing(logger, "Worker formula cache check", run_id=self.run_id):
                    cache_health = _formula_cache_health(
                        self.tracker_path,
                        sheet,
                        only_new=False,
                        run_id=self.run_id,
                    )

                if int(cache_health.get("missing_cached", 0)) > 0:
                    logger.warning(
                        "Worker formula cache refresh required | sheet=%s | missing=%s",
                        sheet,
                        cache_health.get("missing_cached", 0),
                        extra={"run_id": self.run_id},
                    )
                    self.status.emit("Refreshing tracker calculations…")
                    fd, self.recalc_copy_path = tempfile.mkstemp(suffix=".~gen_recalc.xlsx")
                    os.close(fd)
                    os.unlink(self.recalc_copy_path)
                    shutil.copy2(self.tracker_path, self.recalc_copy_path)
                    tracker_for_read = self.recalc_copy_path

                    with log_timing(logger, "Worker Excel full recalc", run_id=self.run_id):
                        _force_excel_recalc(tracker_for_read, refresh_external=True)

            # Step 3: Prepare CSV
            self.status.emit("Preparing invoice CSV…")
            with log_timing(logger, "Worker dump sheet to CSV", run_id=self.run_id):
                self.invoice_csv = _dump_sheet_to_temp_csv(tracker_for_read, sheet, run_id=self.run_id)

            # Step 4: Generate PDFs
            self.status.emit("Processing…")
            out = self.output_dir
            os.makedirs(out, exist_ok=True)

            with log_timing(logger, "Worker build PDFs", run_id=self.run_id):
                for tick in process_csv_and_fill_pdfs(
                    self.invoice_csv, self.template_path, out, self.company,
                    self.payee_info,
                    only_new=self.only_new,
                    run_id=self.run_id,
                ):
                    inv = None
                    if isinstance(tick, tuple):
                        if len(tick) >= 2:
                            i, total = tick[0], tick[1]
                            if len(tick) >= 3:
                                inv = tick[2]
                        else:
                            i = tick[0]; total = max(total, i)
                    elif isinstance(tick, dict):
                        i = tick.get("i") or tick.get("index") or 0
                        total = tick.get("total") or total
                        inv = tick.get("invoice") or tick.get("Invoice #")
                    else:
                        try:
                            i = int(tick)
                        except Exception:
                            i = 0

                    self.progress.emit(int(i), int(total) if total else 0)

                    if inv:
                        generated_invoices.add(_normalize_invoice_strict(inv))

            if not generated_invoices:
                generated_invoices = _scan_generated_invoices_from_folder(out)

            # Signal completion
            self.finished.emit({
                "out_dir": out,
                "generated_count": total,
                "sheet": sheet,
                "generated_invoices": generated_invoices,
            })

        except Exception as e:
            logger.exception("Worker error", extra={"run_id": self.run_id})
            self.error.emit(str(e))

        finally:
            # Cleanup temp recalc copy and the temp tracker CSV (contains invoice data)
            for temp_path in (self.recalc_copy_path, self.invoice_csv):
                if temp_path and os.path.exists(temp_path):
                    try:
                        os.unlink(temp_path)
                    except OSError:
                        pass

def _tick_values(tick, total: int) -> Tuple[int, int, Optional[str]]:
    """(index, total, invoice) from one progress tick of process_csv_and_fill_pdfs (same rules as GenerationWorker)."""
    inv = None
    if isinstance(tick, tuple):
        if len(tick) >= 2:
            i, total = tick[0], tick[1]
            if len(tick) >= 3:
                inv = tick[2]
        else:
            i = tick[0]
            total = max(total, i)
    elif isinstance(tick, dict):
        i = tick.get("i") or tick.get("index") or 0
        total = tick.get("total") or total
        inv = tick.get("invoice") or tick.get("Invoice #")
    else:
        try:
            i = int(tick)
        except Exception:
            i = 0
    return int(i), int(total) if total else 0, inv


def _pick_agencies_for_sheets(sheet_map: Dict[str, Optional[str]]) -> Tuple[Dict[str, str], Dict[str, str]]:
    """Choose ONE agency per tracker sheet.

    Returns ({agency: sheet} to generate, {agency: reason} skipped). When several agencies
    resolve to the same sheet, the one whose name matches the sheet name wins; if none
    matches, all are skipped (generating would create the same RFPs under several payees).
    """
    chosen: Dict[str, str] = {}
    skipped: Dict[str, str] = {}
    by_sheet: Dict[str, List[str]] = {}
    for agency, sheet in sheet_map.items():
        if sheet:
            by_sheet.setdefault(sheet, []).append(agency)
    for sheet, agencies in by_sheet.items():
        if len(agencies) == 1:
            chosen[agencies[0]] = sheet
            continue
        exact = [a for a in agencies if _norm_sheet_key(a) == _norm_sheet_key(sheet)]
        if len(exact) == 1:
            chosen[exact[0]] = sheet
            for a in agencies:
                if a != exact[0]:
                    skipped[a] = f"Uses the same sheet '{sheet}' as {exact[0]}; generate it from Advanced if needed."
        else:
            for a in agencies:
                others = ", ".join(x for x in agencies if x != a)
                skipped[a] = f"Shares sheet '{sheet}' with {others}; use Advanced (one agency at a time)."
    return chosen, skipped


class AllAgenciesWorker(QObject):
    """New RFPs for every agency in one run.

    Same per-agency output as GenerationWorker with "Only new RFPs" (same folders, file
    names, PDF fields and tracker Y updates), but the tracker is read once, Excel refreshes
    the new rows of ALL sheets in one session, and the tracker is saved once at the end.
    """
    progress = Signal(int, int)
    status = Signal(str)
    error = Signal(str)
    finished = Signal(dict)

    def __init__(self, tracker_path: str, template_path: str, payee_info: Dict[str, Dict[str, str]],
                 output_base: Optional[str], skip_update: bool, run_id: str):
        super().__init__()
        self.tracker_path = tracker_path
        self.template_path = template_path
        self.payee_info = payee_info
        self.output_base = output_base
        self.skip_update = skip_update
        self.run_id = run_id
        self.recalc_copy_path: Optional[str] = None
        self.csv_paths: Dict[str, str] = {}

    def _out_dir(self, agency: str) -> str:
        return os.path.join(self.output_base, agency) if self.output_base else _default_output_for_company(agency)

    def _refresh_formulas(self, targets: Dict[str, List[int]]) -> str:
        """Recalc a temp copy (never the real tracker); same escalation as the single-agency run."""
        fd, self.recalc_copy_path = tempfile.mkstemp(suffix=".~gen_recalc.xlsx")
        os.close(fd)
        os.unlink(self.recalc_copy_path)
        shutil.copy2(self.tracker_path, self.recalc_copy_path)
        copy = self.recalc_copy_path
        sheets = list(targets)

        self.status.emit(f"Refreshing new rows on {len(sheets)} sheet(s) (one Excel session)…")
        with log_timing(logger, "All-agencies Excel targeted recalc", run_id=self.run_id):
            run_excel_recalc_subprocess(copy, refresh_external=False, targets=targets)
        health = _formula_cache_health_many(copy, sheets, only_new=True, run_id=self.run_id)
        bad = [s for s in sheets if int(health[s].get("missing_cached", 0)) > 0]
        if bad:
            logger.warning("All-agencies targeted recalc incomplete; sheet recalc | sheets=%s", bad, extra={"run_id": self.run_id})
            self.status.emit(f"Refreshing {len(bad)} sheet(s) fully…")
            with log_timing(logger, "All-agencies Excel sheet recalc fallback", run_id=self.run_id):
                run_excel_recalc_subprocess(copy, refresh_external=False, targets={s: None for s in bad})
            health = _formula_cache_health_many(copy, bad, only_new=True, run_id=self.run_id)
            bad = [s for s in bad if int(health[s].get("missing_cached", 0)) > 0]
            if bad:
                logger.warning("All-agencies sheet recalc incomplete; full refresh | sheets=%s", bad, extra={"run_id": self.run_id})
                self.status.emit("Performing full refresh fallback…")
                with log_timing(logger, "All-agencies Excel full recalc fallback", run_id=self.run_id):
                    run_excel_recalc_subprocess(copy, refresh_external=True)
        return copy

    def run(self):
        results: List[Dict[str, object]] = []
        try:
            agencies = {name: str(row.get("VendorID", "") or "").strip() for name, row in self.payee_info.items()}
            for name in sorted(a for a, vid in agencies.items() if not vid):
                results.append({"agency": name, "status": "skipped", "message": "No VendorID in Company CSV."})
            agencies = {a: vid for a, vid in agencies.items() if vid}

            self.status.emit(f"Finding tracker sheets for {len(agencies)} agencies…")
            with log_timing(logger, "All-agencies map vendor sheets", run_id=self.run_id):
                sheet_map = _map_vendor_sheets(self.tracker_path, agencies, run_id=self.run_id)
            for name in sorted(a for a, sh in sheet_map.items() if not sh):
                results.append({"agency": name, "status": "skipped", "message": f"No sheet found for VendorID {agencies[name]}."})
            chosen, shared = _pick_agencies_for_sheets(sheet_map)
            for name in sorted(shared):
                results.append({"agency": name, "sheet": sheet_map[name], "status": "skipped", "message": shared[name]})

            self.status.emit("Locating new invoice rows…")
            new_rows = _get_new_rows_by_sheet(self.tracker_path, sorted(set(chosen.values())), run_id=self.run_id)
            todo = {a: sh for a, sh in sorted(chosen.items(), key=lambda kv: kv[0].casefold()) if new_rows.get(sh)}
            for name in sorted(set(chosen) - set(todo), key=str.casefold):
                results.append({"agency": name, "sheet": chosen[name], "status": "no_new", "message": "No new RFPs."})

            if not todo:
                self.finished.emit({"results": results, "generated_total": 0, "tracker_error": None,
                                    "output_base": self.output_base})
                return

            tracker_for_read = self._refresh_formulas({sh: new_rows[sh] for sh in todo.values()})

            self.status.emit("Preparing invoice data…")
            with log_timing(logger, "All-agencies dump sheets to CSV", run_id=self.run_id):
                self.csv_paths = _dump_sheets_to_temp_csv(tracker_for_read, sorted(set(todo.values())), run_id=self.run_id)

            generated_by_sheet: Dict[str, Set[str]] = {}
            generated_total = 0
            n = len(todo)
            for k, (agency, sheet) in enumerate(todo.items(), start=1):
                out = self._out_dir(agency)
                entry: Dict[str, object] = {"agency": agency, "sheet": sheet, "out_dir": out}
                invoices: Set[str] = set()
                count = 0
                self.status.emit(f"Agency {k}/{n}: {agency}…")
                try:
                    os.makedirs(out, exist_ok=True)
                    with log_timing(logger, f"All-agencies build PDFs | {agency}", run_id=self.run_id):
                        for tick in process_csv_and_fill_pdfs(
                            self.csv_paths[sheet], self.template_path, out, agency,
                            self.payee_info[agency], only_new=True, run_id=self.run_id,
                        ):
                            i, count, inv = _tick_values(tick, count)
                            self.progress.emit(i, count)
                            self.status.emit(f"Agency {k}/{n}: {agency} – {i}/{count}")
                            if inv:
                                invoices.add(_normalize_invoice_strict(inv))
                    entry.update(status="generated", count=count, message=f"{count} RFP(s) generated.")
                    generated_total += count
                except Exception as e:
                    logger.exception("All-agencies generation failed | agency=%s | sheet=%s", agency, sheet,
                                     extra={"run_id": self.run_id})
                    entry.update(status="error", count=count, message=str(e))
                    generated_total += count  # PDFs already written still count
                if invoices:
                    generated_by_sheet[sheet] = invoices
                entry["invoices"] = invoices
                results.append(entry)

            tracker_error = None
            if generated_by_sheet:
                self.status.emit("Exporting rows that would be updated…" if self.skip_update
                                 else "Updating tracker (RFP Prepared = Y)…")
                try:
                    updates = _update_tracker_rfp_prepared_many(self.tracker_path, generated_by_sheet,
                                                                self.skip_update, run_id=self.run_id)
                    for entry in results:
                        sheet = entry.get("sheet")
                        if not entry.get("invoices") or sheet not in updates:
                            continue
                        updated, wanted, not_found, preview = updates[sheet]
                        entry.update(updated=updated, wanted=wanted, not_found=list(not_found))
                        if self.skip_update and preview is not None and not preview.empty:
                            path = os.path.join(entry["out_dir"], f"Tracker_Update_Preview_{entry['agency']}.xlsx")
                            preview.to_excel(path, index=False, engine="openpyxl")
                            entry["preview"] = path
                except Exception as e:
                    logger.exception("All-agencies tracker update failed", extra={"run_id": self.run_id})
                    tracker_error = str(e)

            self.finished.emit({"results": results, "generated_total": generated_total,
                                "tracker_error": tracker_error, "output_base": self.output_base})
        except Exception as e:
            logger.exception("All-agencies worker error", extra={"run_id": self.run_id})
            self.error.emit(str(e))
        finally:
            for temp_path in [self.recalc_copy_path, *self.csv_paths.values()]:
                if temp_path and os.path.exists(temp_path):
                    try:
                        os.unlink(temp_path)
                    except OSError:
                        pass


def _all_agencies_summary_html(result: dict, skip_update: bool) -> str:
    """Readable per-agency summary for the end-of-run dialog."""
    import html
    rows = result.get("results", [])
    order = {"error": 0, "generated": 1, "skipped": 2, "no_new": 3}
    label = {"generated": "✅ Generated", "no_new": "— No new", "skipped": "⚠️ Skipped", "error": "❌ Error"}
    gen_n = sum(1 for r in rows if r.get("status") == "generated")
    parts = [f"<p><b>{int(result.get('generated_total', 0))} RFP(s)</b> generated for {gen_n} agenc{'y' if gen_n == 1 else 'ies'}.</p>"]
    if result.get("tracker_error"):
        parts.append(f"<p style='color:#c0392b'><b>Tracker was NOT updated:</b> {html.escape(result['tracker_error'])}<br>"
                     "Close the tracker in Excel and set RFP Prepared = Y for the generated invoices, "
                     "or run the agency again from Advanced.</p>")
    parts.append("<table cellspacing='0' cellpadding='4' border='1' style='border-collapse:collapse'>"
                 "<tr><th align='left'>Agency</th><th align='left'>Result</th><th align='left'>Details</th></tr>")
    for r in sorted(rows, key=lambda r: (order.get(r.get("status"), 9), str(r.get("agency", "")).casefold())):
        detail = html.escape(str(r.get("message", "")))
        if r.get("invoices") and not result.get("tracker_error"):
            if skip_update:
                detail += f"<br>Tracker preview: {int(r.get('updated', 0))} row(s) would be set to Y."
            else:
                detail += f"<br>Tracker: {int(r.get('updated', 0))}/{int(r.get('wanted', 0))} set to Y."
            if r.get("not_found"):
                detail += f"<br>Not found in '{html.escape(str(r.get('sheet')))}': {html.escape(', '.join(r['not_found']))}"
        parts.append(f"<tr><td>{html.escape(str(r.get('agency', '')))}</td>"
                     f"<td>{label.get(r.get('status'), r.get('status'))}</td><td>{detail}</td></tr>")
    parts.append("</table>")
    return "".join(parts)


# ──────────────────────────────────────────────────────────────────────────────
# UI Class
# ──────────────────────────────────────────────────────────────────────────────

class GeneratorPage(QWidget):
    """RFP Generator page.
    Allows selecting a company, generating RFPs from the tracker,
    and updating the tracker with "RFP Prepared (Y/N)".
    """

    def __init__(self, controller):
        super().__init__()
        self.ctrl = controller

        # Runtime state
        self.invoice_csv: str = ""
        self.selected_vid: str = ""
        # Read rfp_count directly from the latest config
        self.rfp_count: int = int(load_config().get("rfp_count", 0))

        # Paths (filled on first show; initialize empty to avoid stale values)
        self.tracker_file: str = ""
        self.company_csv: str = ""
        self.template: str = ""

        # Track last-loaded CSV to reload dropdown only when it changes
        self._last_company_csv_loaded: str = ""

        # Worker thread for generation (prevents UI freeze)
        self._generation_thread: Optional[QThread] = None
        self._generation_worker: Optional[GenerationWorker] = None

        # UI setup
        self._apply_palette()
        self._apply_style()
        self._build_ui()

        # First-time refresh (also happens every time page is shown)
        self._refresh_paths_from_config()

        # ESC → Back
        esc = QShortcut(QKeySequence(Qt.Key_Escape), self)
        esc.activated.connect(self._on_back)

        # Initial load of company list
        if os.path.isfile(self.company_csv):
            try:
                self._load_payee_info_into_ui()
            except Exception:
                QMessageBox.warning(self, "Error", "Invalid Company CSV.")
        self._check_ready()

    # ────────────────────────── UI construction ──────────────────────────
    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(50, 40, 50, 40)
        root.setSpacing(20)

        # Toolbar (Back)
        toolbar = QToolBar()
        back_act = QAction("← Back", self)
        back_act.triggered.connect(self._on_back)
        toolbar.addAction(back_act)
        root.addWidget(toolbar)

        # Title
        title = QLabel("🤖 RFP Generator")
        title.setAlignment(Qt.AlignHCenter)
        title.setStyleSheet("font-size:32px; font-weight:bold; color:#3498db;")
        root.addWidget(title)

        # Counter
        self.lbl_counter = QLabel(f"Total RFPs generated: {self.rfp_count}")
        self.lbl_counter.setAlignment(Qt.AlignHCenter)
        root.addWidget(self.lbl_counter)

        # Settings
        box = QWidget(); bl = QVBoxLayout(box); bl.setSpacing(15)
        # Template
        tpl_row = QHBoxLayout()
        tpl_row.addWidget(QLabel("Template PDF:"))
        self.tpl_le = QLineEdit(os.path.basename(self.template)); self.tpl_le.setReadOnly(True)
        tpl_row.addWidget(self.tpl_le)
        bl.addLayout(tpl_row)

        # Company CSV
        csv_row = QHBoxLayout()
        csv_row.addWidget(QLabel("Company CSV:"))
        self.csv_le = QLineEdit(os.path.basename(self.company_csv)); self.csv_le.setReadOnly(True)
        csv_row.addWidget(self.csv_le)
        btn_edit = QPushButton("Edit…"); btn_edit.clicked.connect(self.on_edit_payee)
        csv_row.addWidget(btn_edit)
        bl.addLayout(csv_row)
        root.addWidget(box)

        # Tracker selector
        track_box = QWidget(); tl = QHBoxLayout(track_box)
        tl.addWidget(QLabel("Tracker Excel:"))
        self.track_le = QLineEdit(self.tracker_file); self.track_le.setReadOnly(True)
        tl.addWidget(self.track_le)
        root.addWidget(track_box)

        # Main action: new RFPs for every agency in one run (one Excel refresh, one tracker save)
        all_box = QWidget(); al = QHBoxLayout(all_box)
        self.btn_generate_all = QPushButton("Generate New RFPs – All Agencies")
        self.btn_generate_all.setToolTip(
            "Creates RFPs for every row marked 'N' on every agency sheet.\n"
            "Excel refreshes the tracker once for all agencies, so this is much faster than one at a time."
        )
        self.btn_generate_all.setEnabled(False)
        self.btn_generate_all.clicked.connect(self.generate_all)
        al.addWidget(self.btn_generate_all)
        self.chk_skip_tracker = QCheckBox("Skip tracker update"); self.chk_skip_tracker.setChecked(False)
        self.chk_skip_tracker.setToolTip("Preview only: export the rows that would be set to Y instead of updating the tracker.")
        al.addWidget(self.chk_skip_tracker)
        al.addStretch(1)
        root.addWidget(all_box)

        # Advanced: the original one-agency-at-a-time flow (unchanged)
        self.btn_advanced = QToolButton()
        self.btn_advanced.setText("Advanced: one agency at a time")
        self.btn_advanced.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.btn_advanced.setArrowType(Qt.RightArrow)
        self.btn_advanced.setCheckable(True)
        self.btn_advanced.toggled.connect(self._toggle_advanced)
        root.addWidget(self.btn_advanced)

        self.advanced_box = QWidget(); adv = QVBoxLayout(self.advanced_box); adv.setContentsMargins(20, 0, 0, 0)
        inv_box = QWidget(); il = QHBoxLayout(inv_box); il.setContentsMargins(0, 0, 0, 0)
        self.chk_only_new = QCheckBox("Only new RFPs"); self.chk_only_new.setChecked(True)
        il.addWidget(self.chk_only_new)
        il.addStretch(1)
        adv.addWidget(inv_box)

        # Company dropdown + Generate
        proc_box = QWidget(); pl = QHBoxLayout(proc_box); pl.setContentsMargins(0, 0, 0, 0)
        pl.addWidget(QLabel("Agency Name:"))
        self.cb_company = QComboBox(); pl.addWidget(self.cb_company)
        self.btn_generate = QPushButton("Generate RFPs"); self.btn_generate.setEnabled(False)
        self.btn_generate.clicked.connect(self.generate)
        pl.addWidget(self.btn_generate)
        adv.addWidget(proc_box)
        self.advanced_box.setVisible(False)
        root.addWidget(self.advanced_box)

        # Progress + status
        self.progress = QProgressBar(); root.addWidget(self.progress)
        self.lbl_status = QLabel(""); root.addWidget(self.lbl_status)

    def _toggle_advanced(self, shown: bool) -> None:
        self.advanced_box.setVisible(shown)
        self.btn_advanced.setArrowType(Qt.DownArrow if shown else Qt.RightArrow)

    # ────────────────────────── Styling / palette ──────────────────────────
    def _apply_palette(self) -> None:
        pal = QPalette()
        pal.setColor(QPalette.Window, QColor(245, 245, 245))
        pal.setColor(QPalette.WindowText, QColor(33, 33, 33))
        pal.setColor(QPalette.Button, QColor(238, 238, 238))
        pal.setColor(QPalette.ButtonText, QColor(33, 33, 33))
        pal.setColor(QPalette.Highlight, QColor(52, 152, 219))
        pal.setColor(QPalette.HighlightedText, QColor(255, 255, 255))
        self.setPalette(pal)

    def _apply_style(self) -> None:
        self.setStyleSheet(
            """
            QPushButton { background:#2980b9; color:white; border:none; border-radius:6px;
                          padding:8px 16px; font-size:14px; }
            QPushButton:disabled { background:#bdc3c7; color:#7f8c7f; }
            QPushButton:hover:enabled { background:#3498db; }
            QLineEdit, QComboBox { border:1px solid #bdc3c7; border-radius:4px; padding:4px; }
            QCheckBox { spacing:4px; font-size:13px; }
            """
        )

    # ────────────────────────── Busy helpers ──────────────────────────
    def _set_controls_enabled(self, enabled: bool) -> None:
        for w in [self.btn_generate, self.btn_generate_all, self.cb_company, self.chk_only_new, self.chk_skip_tracker,
                  self.tpl_le, self.csv_le, self.track_le]:
            if w is not None:
                w.setEnabled(enabled)

    def _begin_busy(self, msg: str) -> None:
        self.lbl_status.setText(msg)
        QGuiApplication.setOverrideCursor(Qt.WaitCursor)
        self._set_controls_enabled(False)
        QGuiApplication.processEvents()

    def _update_busy(self, msg: str) -> None:
        self.lbl_status.setText(msg)
        QGuiApplication.processEvents()

    def _end_busy(self) -> None:
        self.lbl_status.clear()
        if QGuiApplication.overrideCursor() is not None:
            QGuiApplication.restoreOverrideCursor()
        self._set_controls_enabled(True)
        self._check_ready()  # keep Generate disabled until a company/tracker is valid
        QGuiApplication.processEvents()

    # ────────────────────────── Data / parsing ──────────────────────────
    def _load_payee_info_into_ui(self) -> None:
        self.payee_info = _read_payee_info(self.company_csv)
        agency_names = sorted(
            {name for name in self.payee_info.keys() if str(name).strip()},
            key=lambda name: str(name).casefold(),
        )
        self.cb_company.blockSignals(True)
        self.cb_company.clear()
        self.cb_company.addItem("Select an Agency…")
        self.cb_company.addItems(agency_names)
        self.cb_company.blockSignals(False)
        # Wire signals (idempotent)
        try:
            self.cb_company.currentTextChanged.disconnect(self._on_company_changed)
        except Exception:
            pass
        try:
            self.cb_company.currentTextChanged.disconnect(self._check_ready)
        except Exception:
            pass
        self.cb_company.currentTextChanged.connect(self._on_company_changed)
        self.cb_company.currentTextChanged.connect(self._check_ready)

    # ────────────────────────── Selectors ──────────────────────────
    def on_edit_payee(self) -> None:
        dlg = EditCSVDialog(self.company_csv, self)
        if dlg.exec():
            try:
                self._load_payee_info_into_ui()
            except Exception:
                QMessageBox.warning(self, "Error", "Invalid Company CSV.")

    # ────────────────────────── Readiness ──────────────────────────
    def _check_ready(self) -> None:
        """Enable Generate once template, company, and VendorID exist."""
        ok = (
            os.path.isfile(self.template)
            and os.path.isfile(self.company_csv)
            and bool(self.cb_company.currentText())
            and bool(self.selected_vid)
        )
        self.btn_generate.setEnabled(ok)
        self.btn_generate_all.setEnabled(
            os.path.isfile(self.template)
            and os.path.isfile(self.company_csv)
            and bool(getattr(self, "payee_info", None))
        )

    def _on_company_changed(self, company: str) -> None:
        """Store selected company's VendorID."""
        self.selected_vid = self.payee_info.get(company, {}).get("VendorID", "").strip()
        self._check_ready()

    def _on_back(self) -> None:
        """Return to the home view (wired to toolbar Back + Esc)."""
        self.ctrl.show_home()

    def showEvent(self, e):
        super().showEvent(e)
        # Every time the page becomes visible, re-pull paths from the config file
        self._refresh_paths_from_config()

    def _refresh_paths_from_config(self) -> None:
        """Pull latest paths from disk and refresh UI + dependent data."""
        refresh_common_paths(self)   # sets: tracker_file, company_csv, template and line-edits

        # If company CSV changed, reload companies
        if self.company_csv and os.path.isfile(self.company_csv):
            if self.company_csv != self._last_company_csv_loaded:
                try:
                    self._load_payee_info_into_ui()
                    self._last_company_csv_loaded = self.company_csv
                except Exception:
                    QMessageBox.warning(self, "Error", "Invalid Company CSV.")

        self._check_ready()

    # ────────────────────────── Generate flow ──────────────────────────
    def _generation_running(self) -> bool:
        return bool(self._generation_thread is not None and self._generation_thread.isRunning())

    def _cleanup_generation_thread(self) -> None:
        """Stop the (already finished) worker thread and free it so nothing lingers between runs."""
        thread, worker = self._generation_thread, getattr(self, "_generation_worker", None)
        self._generation_thread, self._generation_worker = None, None
        if thread is not None:
            thread.quit()
            thread.wait(5000)
            thread.deleteLater()
        if worker is not None:
            worker.deleteLater()

    def generate(self) -> None:
        """Start RFP generation in a background thread to prevent UI freeze."""
        if self._generation_running():
            QMessageBox.information(self, "Already running", "RFPs are still being generated. Please wait for that run to finish.")
            return
        run_id = new_run_id()
        self._run_id = run_id
        comp = self.cb_company.currentText()
        
        logger.info(
            "RFP generation started | company=%s | vendor_id=%s | only_new=%s | skip_tracker_update=%s | tracker=%s | template=%s",
            comp,
            self.selected_vid,
            self.chk_only_new.isChecked(),
            self.chk_skip_tracker.isChecked(),
            self.tracker_file,
            self.template,
            extra={"run_id": run_id},
        )
        
        # Validation
        if not comp or comp == "Select an Agency…":
            QMessageBox.warning(self, "Missing Company", "Please select a company.")
            return

        if not os.path.isfile(self.tracker_file):
            QMessageBox.warning(self, "Missing Tracker Excel", "Please select a valid Invoices Tracker Excel file.")
            return

        # Ask user for output folder before starting worker
        default_out = _default_output_for_company(comp)
        if QMessageBox.question(
            self, "Use Default Folder?", f"Save to:\n{default_out}", QMessageBox.Yes | QMessageBox.No
        ) == QMessageBox.Yes:
            out = default_out
        else:
            out_dir = QFileDialog.getExistingDirectory(self, "Select Output Folder")
            if not out_dir:
                return
            out = os.path.join(out_dir, comp)
        
        # One generation at a time. (quit()/wait() cannot interrupt a running worker; it only
        # froze the window until the previous run finished.)
        if self._generation_running():
            QMessageBox.information(self, "Already running", "RFPs are still being generated. Please wait for that run to finish.")
            return

        # Create worker and thread
        self._generation_worker = GenerationWorker(
            tracker_path=self.tracker_file,
            template_path=self.template,
            company=comp,
            selected_vid=self.selected_vid,
            payee_info=self.payee_info[comp],
            output_dir=out,
            only_new=self.chk_only_new.isChecked(),
            skip_update=self.chk_skip_tracker.isChecked(),
            run_id=run_id,
        )
        
        self._generation_thread = QThread()
        self._generation_worker.moveToThread(self._generation_thread)

        # Connect signals
        self._generation_worker.status.connect(self._on_generation_status)
        self._generation_worker.progress.connect(self._on_generation_progress)
        self._generation_worker.error.connect(self._on_generation_error)
        self._generation_worker.finished.connect(self._on_generation_finished)
        self._generation_thread.started.connect(self._generation_worker.run)

        # Start UI busy state and thread
        self._begin_busy("Locating vendor sheet…")
        self._generation_thread.start()

    def generate_all(self) -> None:
        """New RFPs for every agency in one background run."""
        if self._generation_running():
            QMessageBox.information(self, "Already running", "RFPs are still being generated. Please wait for that run to finish.")
            return
        if not os.path.isfile(self.tracker_file):
            QMessageBox.warning(self, "Missing Tracker Excel", "Please select a valid Invoices Tracker Excel file.")
            return
        if not getattr(self, "payee_info", None):
            QMessageBox.warning(self, "Missing Company CSV", "No agencies found in the Company CSV.")
            return

        default_hint = os.path.join(DEFAULT_RFPS_FOLDER, "<Agency>")
        if QMessageBox.question(
            self, "Use Default Folders?", f"Save each agency's RFPs to:\n{default_hint}", QMessageBox.Yes | QMessageBox.No
        ) == QMessageBox.Yes:
            output_base = None
        else:
            output_base = QFileDialog.getExistingDirectory(self, "Select Output Folder (one sub-folder per agency)")
            if not output_base:
                return
        if self._generation_running():
            return

        run_id = new_run_id()
        self._run_id = run_id
        self._all_skip_update = self.chk_skip_tracker.isChecked()
        logger.info(
            "RFP generation started (all agencies, new only) | agencies=%s | skip_tracker_update=%s | tracker=%s | template=%s",
            len(self.payee_info), self._all_skip_update, self.tracker_file, self.template,
            extra={"run_id": run_id},
        )
        self._generation_worker = AllAgenciesWorker(
            tracker_path=self.tracker_file,
            template_path=self.template,
            payee_info=dict(self.payee_info),
            output_base=output_base,
            skip_update=self._all_skip_update,
            run_id=run_id,
        )
        self._generation_thread = QThread()
        self._generation_worker.moveToThread(self._generation_thread)
        self._generation_worker.status.connect(self._on_generation_status)
        self._generation_worker.progress.connect(self._on_all_progress)
        self._generation_worker.error.connect(self._on_generation_error)
        self._generation_worker.finished.connect(self._on_all_finished)
        self._generation_thread.started.connect(self._generation_worker.run)
        self._begin_busy("Finding agency sheets…")
        self._generation_thread.start()

    def _on_all_progress(self, i: int, total: int) -> None:
        # Status text is set by the worker (it includes the agency name).
        self.progress.setMaximum(total if total else 0)
        self.progress.setValue(i)

    def _on_all_finished(self, result: dict) -> None:
        run_id = self._run_id
        self._run_id = "-"
        self._cleanup_generation_thread()
        self._end_busy()
        try:
            total = int(result.get("generated_total", 0) or 0)
            logger.info("RFP generation finished (all agencies) | generated_total=%s | tracker_error=%s | results=%s",
                        total, result.get("tracker_error"),
                        [(r.get("agency"), r.get("status"), r.get("count", 0)) for r in result.get("results", [])],
                        extra={"run_id": run_id})
            if total:
                try:
                    self.rfp_count += total
                    save_config_merge({"rfp_count": self.rfp_count})
                    self.lbl_counter.setText(f"Total RFPs generated: {self.rfp_count}")
                except Exception:
                    pass
            self.lbl_status.setText(f"{total} RFP(s) generated across all agencies.")

            dlg = QDialog(self)
            dlg.setWindowTitle("All agencies – summary")
            dlg.resize(760, 480)
            lay = QVBoxLayout(dlg)
            view = QTextBrowser(); view.setHtml(_all_agencies_summary_html(result, self._all_skip_update))
            lay.addWidget(view)
            btns = QHBoxLayout(); btns.addStretch(1)
            folder = result.get("output_base") or DEFAULT_RFPS_FOLDER
            if total and os.path.isdir(folder):
                b_open = QPushButton("Open RFP folder")
                b_open.clicked.connect(lambda: QDesktopServices.openUrl(QUrl.fromLocalFile(folder)))
                btns.addWidget(b_open)
            b_close = QPushButton("Close"); b_close.clicked.connect(dlg.accept); btns.addWidget(b_close)
            lay.addLayout(btns)
            dlg.exec()
        except Exception as e:
            logger.exception("All-agencies completion handler error", extra={"run_id": run_id})
            QMessageBox.critical(self, "Error", str(e))

    def _on_generation_status(self, msg: str) -> None:
        """Update status message from worker."""
        self._update_busy(msg)

    def _on_generation_progress(self, i: int, total: int) -> None:
        """Update progress bar from worker."""
        self.progress.setMaximum(total if total else 0)
        self.progress.setValue(i)
        self.lbl_status.setText(f"{i}/{total}" if total else f"{i}")

    def _on_generation_error(self, error_msg: str) -> None:
        """Handle error from worker."""
        logger.error("Generation worker error | msg=%s", error_msg, extra={"run_id": self._run_id})
        self._cleanup_generation_thread()
        self._end_busy()
        QMessageBox.critical(self, "Error", error_msg)

    def _on_generation_finished(self, result: dict) -> None:
        """Handle successful completion from worker."""
        try:
            out = result.get("out_dir", "")
            total = result.get("generated_count", 0)
            sheet = result.get("sheet", "")
            generated_invoices = result.get("generated_invoices", set())
            skip_update = self.chk_skip_tracker.isChecked()

            QMessageBox.information(self, "Done", f"RFPs saved to {out}")
            QDesktopServices.openUrl(QUrl.fromLocalFile(out))

            # Update counter
            try:
                self.rfp_count += int(total)
                save_config_merge({"rfp_count": self.rfp_count})
                self.lbl_counter.setText(f"Total RFPs generated: {self.rfp_count}")
            except Exception:
                pass

            # Update tracker if invoices generated
            if generated_invoices:
                if skip_update:
                    self._update_busy("Exporting rows that would be updated…")
                else:
                    self._update_busy("Updating tracker (RFP Prepared = Y)…")
                    
                updated, wanted, not_found, skipped_df = _update_tracker_rfp_prepared(
                    tracker_path=self.tracker_file,
                    sheet_name=sheet,
                    invoice_numbers=generated_invoices,
                    skip_update=skip_update,
                    run_id=self._run_id,
                )
                
                if skip_update:
                    if skipped_df is not None and not skipped_df.empty:
                        export_path = os.path.join(out, f"Tracker_Update_Preview_{self.cb_company.currentText()}.xlsx")
                        skipped_df.to_excel(export_path, index=False, engine='openpyxl')
                        self.lbl_status.setText(f"Preview: {updated} rows would be updated.")
                        QMessageBox.information(
                            self, "Tracker Update Skipped",
                            f"{updated} row(s) would have been updated.\n\n"
                            f"Preview exported to:\n{export_path}"
                        )
                    else:
                        self.lbl_status.setText("No rows found to update in tracker")
                else:
                    self.lbl_status.setText(f"Tracker updated: {updated}/{wanted} rows set to Y")
                    if not_found:
                        logger.warning(
                            "Generator tracker invoice mismatch | sheet=%s | not_found_count=%s",
                            sheet,
                            len(not_found),
                            extra={"run_id": self._run_id},
                        )
                        QMessageBox.information(
                            self, "Tracker Notice",
                            f"{len(not_found)} invoice(s) not found in '{sheet}'."
                        )

        except Exception as e:
            logger.exception("Generation completion handler error", extra={"run_id": self._run_id})
            QMessageBox.critical(self, "Error", str(e))
        finally:
            logger.info("RFP generation finished", extra={"run_id": self._run_id})
            self._run_id = "-"
            self._end_busy()
            
            self._cleanup_generation_thread()
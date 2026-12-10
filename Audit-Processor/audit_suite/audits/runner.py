"""Run audits with per-tool error isolation and explicit counts."""
from __future__ import annotations

import csv
import io
import logging
import time
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from typing import Callable, Optional

import pandas as pd

from ..common.excel import audit_workbook_bytes
from ..common.files import InputFileError, detect_existing_table, read_raw, read_table
from ..common.text import clean_text, employee_key, safe_filename
from ..config import (DATE_FMT, EMPLOYEE_ID_ALIASES, EMPLOYEE_DETAILS_EXPECTED, EMPLOYEE_DETAILS_REQUIRED,
                      TIME_SUMMARY_EXPECTED, TIME_SUMMARY_REQUIRED)
from ..portfolio import add_location_portfolio
from .leave_cascade import audit_leave_cascade
from .registry import AuditDefinition

log = logging.getLogger(__name__)


def output_filename(title: str) -> str:
    return f"[SUS] Audit - {safe_filename(title)} {date.today():{DATE_FMT}}.xlsx"


@dataclass
class ToolRun:
    """Outcome of one audit/tool. ``status`` is success, warning or failed."""
    key: str
    name: str
    status: str = "success"
    rows_read: int = 0
    blank_rows_skipped: int = 0
    findings: int = 0
    notes: list[str] = field(default_factory=list)
    error: Optional[str] = None
    result: Optional[pd.DataFrame] = None
    payload: Optional[bytes] = None
    filename: Optional[str] = None
    audit: Optional[AuditDefinition] = None
    seconds: float = 0.0
    source_files: list[str] = field(default_factory=list)
    # Extra reference workbooks (Unprocessed TORs: PCs / Managers / Sustainment): (label, file name, bytes, rows)
    extra_files: list[tuple[str, str, bytes, int]] = field(default_factory=list)

    def employees_flagged(self) -> Optional[int]:
        if self.result is None or self.result.empty:
            return 0 if self.result is not None else None
        columns = [self.audit.employee_id_column] if self.audit is not None else []
        columns += ["EE ID", *EMPLOYEE_ID_ALIASES]
        column = next((c for c in columns if c and c in self.result.columns), None)
        if column is None:
            return None
        keys = self.result[column].map(employee_key)
        return int(keys[keys.ne("")].nunique())

    def finding_breakdown(self) -> str:
        if self.result is None or self.result.empty or "Audit Finding" not in self.result.columns:
            return ""
        counts = self.result["Audit Finding"].map(clean_text).value_counts()
        return "; ".join(f"{name}: {count:,}" for name, count in counts.items())

    def portfolio_counts(self) -> tuple[Optional[int], Optional[int]]:
        if self.result is None or "Portfolio Description" not in self.result.columns:
            return None, None
        unmatched = int(self.result["Portfolio Description"].eq("No Matched Portfolio").sum())
        return len(self.result) - unmatched, unmatched

    def as_report_row(self) -> dict:
        matched, unmatched = self.portfolio_counts()
        employees = self.employees_flagged()
        return {
            "Audit": self.name,
            "Result": STATUS_TEXT.get(self.status, self.status),
            "Source file(s)": "; ".join(self.source_files),
            "Rows read": self.rows_read,
            "Blank rows skipped": self.blank_rows_skipped,
            "Findings": self.findings,
            "Employees flagged": "" if employees is None else employees,
            "Findings by type": self.finding_breakdown(),
            "Portfolio matched": "" if matched is None else matched,
            "No matched portfolio": "" if unmatched is None else unmatched,
            "Excel file": self.filename or "",
            "Run time (sec)": round(self.seconds, 1),
            "Notes": "\n".join(f"{i}) {note}" for i, note in enumerate(self.notes, 1)),
            "Error": self.error or "",
        }


STATUS_TEXT = {"success": "Succeeded", "warning": "Completed with warnings", "failed": "Failed"}


def _apply_portfolio(result, id_column, schedule_audit, supervisor, portfolio_match):
    match = portfolio_match or {}
    return add_location_portfolio(result, match.get("id_column", id_column), schedule_audit, supervisor,
                                  match.get("date_column"), match.get("allow_employee_fallback", True))


def _add_id_notes(result, *tables):
    """Say so in the run notes when an EE ID was read from an 'Employee Number & Name' column."""
    notes = [n for t in tables for n in t.attrs.get("id_notes", [])]
    if notes:
        result.attrs["summary_messages"] = list(result.attrs.get("summary_messages", [])) + notes


def process_audit(audit, uploaded_file, schedule_audit=None, supervisor=None, audit_options=None, portfolio_match=None):
    """Single-source audit. Returns (result, workbook bytes, filename)."""
    table = read_table(uploaded_file, audit.expected_columns, audit.required_columns)
    result = audit.processor(table, **(audit_options or {}))
    result.attrs.setdefault("rows_read", len(table))
    result.attrs.setdefault("blank_rows_skipped", table.attrs.get("blank_rows_skipped", 0))
    _add_id_notes(result, table)
    if schedule_audit is not None and supervisor is not None:
        attrs = dict(result.attrs)
        result = _apply_portfolio(result, audit.employee_id_column, schedule_audit, supervisor, portfolio_match)
        result.attrs = {**attrs, **result.attrs}
    return result, audit_workbook_bytes(result, audit.name, audit.source_name), output_filename(audit.name)


def process_leave_cascade(audit, schedule_upload, time_upload, schedule_audit=None, supervisor=None, portfolio_match=None):
    if time_upload is None:
        raise InputFileError("Time Summary by Pay Code is required for this audit. Return to Step 2.")
    schedule_table = read_table(schedule_upload, audit.expected_columns, audit.required_columns)
    time_table = read_table(time_upload, TIME_SUMMARY_EXPECTED, TIME_SUMMARY_REQUIRED)
    result = audit_leave_cascade(schedule_table, time_table)
    result.attrs["rows_read"] = len(schedule_table)
    result.attrs["blank_rows_skipped"] = schedule_table.attrs.get("blank_rows_skipped", 0) + time_table.attrs.get("blank_rows_skipped", 0)
    _add_id_notes(result, schedule_table, time_table)
    if schedule_audit is not None and supervisor is not None:
        attrs = dict(result.attrs)
        result = _apply_portfolio(result, "EE ID", schedule_audit, supervisor, portfolio_match)
        result.attrs = {**attrs, "summary_messages": result.attrs.get("summary_messages", [])}
    return result, audit_workbook_bytes(result, audit.name, audit.source_name), output_filename(audit.name)


def process_portfolio_only(uploaded_file, schedule_audit, supervisor, id_column,
                           date_column, allow_employee_fallback, output_name):
    frame = detect_existing_table(read_raw(uploaded_file))
    if id_column not in frame.columns:
        raise InputFileError(f"The selected match column '{id_column}' was not found.")
    rows_read, blank = len(frame), frame.attrs.get("blank_rows_skipped", 0)
    result = add_location_portfolio(frame, id_column, schedule_audit, supervisor, date_column, allow_employee_fallback)
    result.attrs.update({"rows_read": rows_read, "blank_rows_skipped": blank})
    title = clean_text(output_name) or "Portfolio Enriched Audit"
    return result, audit_workbook_bytes(result, title, uploaded_file.name), output_filename(title)


def read_employee_details(uploaded_file) -> pd.DataFrame:
    details = read_table(uploaded_file, EMPLOYEE_DETAILS_EXPECTED, EMPLOYEE_DETAILS_REQUIRED)
    details["_key"] = details["EmployeeNumber"].map(employee_key)
    return details


def run_tool(key: str, name: str, fn: Callable[[], tuple], audit=None) -> ToolRun:
    """Execute one tool; any exception becomes a failed ToolRun instead of stopping the queue."""
    run = ToolRun(key=key, name=name, audit=audit)
    started = time.perf_counter()
    try:
        result, payload, filename = fn()
    except InputFileError as exc:
        run.status, run.error = "failed", str(exc)
        run.seconds = time.perf_counter() - started
        return run
    except Exception as exc:  # isolate unexpected failures from other tools
        log.exception("Tool failed: %s", key)
        run.status, run.error = "failed", f"{type(exc).__name__}: {exc}"
        run.seconds = time.perf_counter() - started
        return run
    run.seconds = time.perf_counter() - started
    run.result, run.payload, run.filename = result, payload, filename
    run.findings = len(result)
    run.rows_read = int(result.attrs.get("rows_read", 0))
    run.blank_rows_skipped = int(result.attrs.get("blank_rows_skipped", 0))
    run.notes = list(result.attrs.get("summary_messages", []))
    if run.blank_rows_skipped:
        run.notes.append(f"{run.blank_rows_skipped} fully blank source row(s) skipped.")
    if "Portfolio Description" in result.columns and result["Portfolio Description"].eq("No Matched Portfolio").any():
        run.status = "warning"
    if audit is not None and audit.key == "unprocessed_tors":
        _add_tor_split_files(run)
    return run


def _add_tor_split_files(run: ToolRun) -> None:
    """PCs / Managers / Sustainment workbooks next to the full TOR file. A failure here never fails the audit."""
    from .tor_splits import SPLITS, split_unprocessed_tors
    try:
        split = split_unprocessed_tors(run.result)
        for key, label in SPLITS:
            if key in split.frames:
                title = f"{run.audit.name} - {label}"
                rows = split.frames[key]
                run.extra_files.append((label, output_filename(title),
                                        audit_workbook_bytes(rows, title, run.audit.source_name), len(rows)))
        run.notes.extend(split.notes)
    except Exception as exc:  # the full audit file is still correct and downloadable
        log.exception("TOR split files failed")
        run.extra_files.clear()
        run.notes.append(f"Split files (PCs / Managers / Sustainment) could not be made: {type(exc).__name__}: {exc}")
        run.status = "warning"


def run_report_frame(runs: list[ToolRun]) -> pd.DataFrame:
    return pd.DataFrame([r.as_report_row() for r in runs])


def run_report_csv(runs: list[ToolRun], generated_at: Optional[datetime] = None) -> bytes:
    """Readable CSV: a summary block (totals) followed by one row per audit with counts and numbered notes."""
    generated_at = generated_at or datetime.now()
    count = {s: sum(r.status == s for r in runs) for s in STATUS_TEXT}
    buffer = io.StringIO()
    writer = csv.writer(buffer)
    writer.writerow(["MySchedule Pro Audits - Run Report"])
    writer.writerow(["Generated", f"{generated_at:%d %b %Y %H:%M}"])
    writer.writerow(["Audits run", len(runs)])
    writer.writerow(["Succeeded", count["success"]])
    writer.writerow(["Completed with warnings", count["warning"]])
    writer.writerow(["Failed", count["failed"]])
    writer.writerow(["Total findings", sum(r.findings for r in runs if r.status != "failed")])
    writer.writerow(["Total rows read", sum(r.rows_read for r in runs)])
    failed = [r.name for r in runs if r.status == "failed"]
    if failed:
        writer.writerow(["Not included (failed)", "; ".join(failed)])
    writer.writerow([])
    frame = run_report_frame(runs)
    writer.writerow(["#", *frame.columns])
    for i, row in enumerate(frame.itertuples(index=False), 1):
        writer.writerow([i, *row])
    return buffer.getvalue().encode("utf-8-sig")


def report_filename(generated_at: datetime) -> str:
    return f"Audit run report {generated_at:%Y-%m-%d %H%M}.csv"


def all_results_zip(runs: list[ToolRun], generated_at: Optional[datetime] = None) -> bytes:
    """Every successful audit workbook plus the run report, in one ZIP."""
    generated_at = generated_at or datetime.now()
    buffer = io.BytesIO()
    used: set[str] = set()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as zf:
        for run in runs:
            if run.status == "failed" or not run.payload or not run.filename:
                continue
            name, n = run.filename, 2
            while name.casefold() in used:
                stem, dot, ext = run.filename.rpartition(".")
                name = f"{stem} ({n}).{ext}" if dot else f"{run.filename} ({n})"
                n += 1
            used.add(name.casefold())
            zf.writestr(name, run.payload)
            for _label, extra_name, extra_bytes, _rows in run.extra_files:
                if extra_name.casefold() not in used:
                    used.add(extra_name.casefold())
                    zf.writestr(extra_name, extra_bytes)
        zf.writestr(report_filename(generated_at), run_report_csv(runs, generated_at))
    return buffer.getvalue()

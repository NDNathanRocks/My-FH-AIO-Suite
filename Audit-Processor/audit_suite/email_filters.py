"""Rows held back from audit emails (the audit workbook itself is never filtered).

- Unprocessed TORs: rows whose Subtype Name is In Charge or Preceptorship are kept separate and never emailed,
  and Pending (En attente) TORs whose Start Date is after today are not emailed yet.
- CTO/OTO/STO cascade: only 'Hours Mismatched' rows are emailed ('Hours Match' rows stay in the Excel file).
"""
from __future__ import annotations

from datetime import date
from typing import Optional

import pandas as pd

from .common.text import clean_text, normalize_header

EXCLUDED_SUBTYPES = ("In Charge", "Preceptorship")
PENDING_STATUSES = ("Pending", "En attente")
START_DATE_ALIASES = ("Start Date", "Request Start Date", "Start Date Time", "Time Off Start Date")
SUBTYPE_ALIASES = ("Subtype Name", "Subtype", "Sub Type Name", "Sub-type Name")


def find_column(frame: pd.DataFrame, aliases) -> Optional[str]:
    lookup = {normalize_header(c): c for c in frame.columns}
    return next((lookup[normalize_header(a)] for a in aliases if normalize_header(a) in lookup), None)


def _norm(value) -> str:
    from .audits.rules import _status_key
    return _status_key(value)


def in_charge_or_preceptorship(frame: pd.DataFrame) -> pd.Series:
    """True for TOR rows whose Subtype Name is In Charge or Preceptorship (all False without the column)."""
    subtype_col = find_column(frame, SUBTYPE_ALIASES)
    if subtype_col is None:
        return pd.Series(False, index=frame.index)
    excluded = [_norm(s) for s in EXCLUDED_SUBTYPES]
    return frame[subtype_col].map(_norm).map(lambda v: any(x in v for x in excluded))


def future_pending(frame: pd.DataFrame, today: date) -> pd.Series:
    """True for Pending / En attente TORs whose Start Date is after ``today``."""
    start_col = find_column(frame, START_DATE_ALIASES)
    if start_col is None or "Status" not in frame:
        return pd.Series(False, index=frame.index)
    pending = frame["Status"].map(_norm).isin({_norm(s) for s in PENDING_STATUSES})
    start = pd.to_datetime(frame[start_col].map(clean_text), errors="coerce", dayfirst=True, format="mixed").dt.date
    return pending & start.map(lambda d: d is not None and not pd.isna(d) and d > today)


def email_rows(audit_key: str, frame: pd.DataFrame, today: Optional[date] = None) -> tuple[pd.DataFrame, list[str]]:
    """(rows that may be emailed, notes explaining what was held back)."""
    today = today or date.today()
    keep = pd.Series(True, index=frame.index)
    notes: list[str] = []

    subtype_col = find_column(frame, SUBTYPE_ALIASES) if audit_key == "unprocessed_tors" else None
    if subtype_col:
        held = in_charge_or_preceptorship(frame)
        if held.any():
            notes.append(f"{int(held.sum()):,} In Charge / Preceptorship row(s) kept separate (not emailed).")
        keep &= ~held

    if audit_key == "unprocessed_tors" and "Status" in frame:
        start_col = find_column(frame, START_DATE_ALIASES)
        pending = frame["Status"].map(_norm).isin({_norm(s) for s in PENDING_STATUSES})
        if start_col is None:
            if pending.any():
                notes.append("No Start Date column found, so future-dated Pending TORs could not be removed.")
        else:
            future = future_pending(frame, today)
            if future.any():
                notes.append(f"{int((future & keep).sum()):,} Pending TOR(s) starting after {today:%d %b %Y} not emailed.")
            keep &= ~future
    if audit_key == "leave_cascade" and "Audit Finding" in frame:
        matched = frame["Audit Finding"].map(_norm).eq(_norm("Hours Match"))
        if matched.any():
            notes.append(f"{int(matched.sum()):,} Hours Match row(s) not emailed (kept in the Excel file).")
        keep &= ~matched
    rows = frame.loc[keep].copy()
    rows.attrs.update(frame.attrs)
    return rows, notes

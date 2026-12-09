"""CTO/OTO/STO leave cascading to LOA (two-source audit).

Matching NCO paycode hours are allocated oldest-first per leave type; LOA hours
explicitly scheduled are removed from the LOA estimate; the remaining
estimated cascaded LOA is distributed chronologically across shortages.
"""
from __future__ import annotations

import re

import pandas as pd

from ..common.text import clean_text, employee_key, minutes_to_hhmm, parse_date_value, time_to_minutes

CODE_MAP = {"CTO": "96.1-NCO CTO", "OTO": "96.2-NCO OTO", "STO": "98.1-NCO STO"}
RESULT_COLUMNS = ["Audit Finding", "EE ID", "Last Name", "First Name", "Start Date", "Duration (Hrs)",
                  "Actual Total Hrs (Include Corrections)", "Pay Code Name (Schedules)", "Pay Code Name (Timecards)",
                  "Worker Type", "Labour Agreement", "Estimated Cascaded to LOA", "Unreconciled Leave Shortage",
                  "Employee LOA Total", "Scheduled LOA Hours Removed", "Leave Type", "_estimated_minutes"]
_LEAVE_RE = re.compile(r"\b(STO|CTO|OTO)\s+Leave\b", re.I)
_LEAVE_FILTER_RE = re.compile(r"\b(?:STO|CTO|OTO)\s+Leave\b", re.I)
# 'LOA' as a word ('101.1-LOA Sick'), so pay codes such as 'Float' are not counted as LOA.
_LOA_RE = re.compile(r"(?<![a-z])LOA(?![a-z])", re.I)
# NCO codes matched by number ('96.1-NCO CTO', '96.1 - NCO CTO'), not exact text.
_CODE_NUMBER_RE = {leave_type: re.compile(r"^\s*" + re.escape(code.split("-")[0]) + r"(?![\d])")
                   for leave_type, code in CODE_MAP.items()}


def _first_nonblank_by_ee(ts: pd.DataFrame, column: str) -> dict:
    """First non-blank value of *column* per employee, in file order (blank when the column is missing)."""
    if column not in ts:
        return {}
    values = ts[column].map(clean_text)
    keep = values.ne("")
    return values[keep].groupby(ts.loc[keep, "_ee"], sort=False).first().to_dict()


def audit_leave_cascade(schedule: pd.DataFrame, time_summary: pd.DataFrame) -> pd.DataFrame:
    schedule = schedule.copy()
    time_summary = time_summary.copy()
    schedule["_ee"] = schedule["EE ID"].map(employee_key)
    schedule["_date"] = schedule["Start Date"].map(parse_date_value)
    schedule["_minutes"] = schedule["Duration (Hrs)"].map(time_to_minutes)
    schedule["_pc"] = schedule["Pay Code Name"].map(clean_text)
    time_summary["_ee"] = time_summary["EE ID"].map(employee_key)
    time_summary["_minutes"] = time_summary["Actual Total Hrs (Include Corrections)"].map(time_to_minutes)
    time_summary["_pc"] = time_summary["Pay Code Name"].map(clean_text)
    leaves = schedule[schedule["_pc"].str.contains(_LEAVE_FILTER_RE, na=False)].copy()
    leaves["Leave Type"] = leaves["_pc"].str.extract(_LEAVE_RE, expand=False).str.upper()
    ts_is_loa = time_summary["_pc"].str.contains(_LOA_RE, na=False)
    loa_employees = set(time_summary.loc[ts_is_loa, "_ee"])
    leaves = leaves[leaves["_ee"].isin(loa_employees)].sort_values(["_ee", "_date"], kind="stable")
    # A blank/unreadable Duration used to crash the whole audit (NaN); count it as 0:00 and say so.
    unreadable = int(leaves["_minutes"].isna().sum())
    leaves["_minutes"] = pd.to_numeric(leaves["_minutes"], errors="coerce").fillna(0.0)

    # Per-employee totals computed once (previously re-filtered the whole Time Summary for
    # every employee, which took minutes on a full all-locations export). Same sums.
    ts_minutes = pd.to_numeric(time_summary["_minutes"], errors="coerce").fillna(0.0)
    sched_minutes = pd.to_numeric(schedule["_minutes"], errors="coerce").fillna(0.0)
    code_totals = {leave_type: ts_minutes[time_summary["_pc"].str.contains(pattern, na=False)].groupby(time_summary["_ee"]).sum().to_dict()
                   for leave_type, pattern in _CODE_NUMBER_RE.items()}
    loa_totals = ts_minutes[ts_is_loa].groupby(time_summary.loc[ts_is_loa, "_ee"]).sum().to_dict()
    sched_is_loa = schedule["_pc"].str.contains(_LOA_RE, na=False)
    sched_loa_totals = sched_minutes[sched_is_loa].groupby(schedule.loc[sched_is_loa, "_ee"]).sum().to_dict()
    worker_types = _first_nonblank_by_ee(time_summary, "Worker Type")
    agreements = _first_nonblank_by_ee(time_summary, "Labour Agreement")

    rows, summaries = [], []
    for ee, group in leaves.groupby("_ee", sort=False):
        available = {leave_type: float(code_totals[leave_type].get(ee, 0.0)) for leave_type in CODE_MAP}
        total_loa = float(loa_totals.get(ee, 0.0))
        scheduled_loa = float(sched_loa_totals.get(ee, 0.0))
        cascade_pool = max(0.0, total_loa - scheduled_loa)
        staged = []
        for idx, row in group.iterrows():
            leave_type = row["Leave Type"]
            scheduled = float(row["_minutes"] or 0)
            matched = min(scheduled, available[leave_type])
            available[leave_type] -= matched
            staged.append((idx, row, matched, max(0.0, scheduled - matched)))
        worker_type, agreement = worker_types.get(ee, ""), agreements.get(ee, "")
        for _idx, row, matched, shortage in staged:
            estimated = min(shortage, cascade_pool)
            cascade_pool -= estimated
            rows.append({
                "Audit Finding": "Hours Match" if shortage <= 0 else "Hours Mismatched",
                "EE ID": row["EE ID"], "Last Name": row.get("Last Name", ""), "First Name": row.get("First Name", ""),
                "Start Date": row["Start Date"], "Duration (Hrs)": minutes_to_hhmm(row["_minutes"]),
                "Actual Total Hrs (Include Corrections)": minutes_to_hhmm(matched),
                "Pay Code Name (Schedules)": row["Pay Code Name"], "Pay Code Name (Timecards)": CODE_MAP[row["Leave Type"]],
                "Worker Type": worker_type, "Labour Agreement": agreement,
                "Estimated Cascaded to LOA": minutes_to_hhmm(estimated), "Unreconciled Leave Shortage": minutes_to_hhmm(max(0, shortage - estimated)),
                "Employee LOA Total": minutes_to_hhmm(total_loa), "Scheduled LOA Hours Removed": minutes_to_hhmm(scheduled_loa),
                "Leave Type": row["Leave Type"], "_estimated_minutes": estimated,
            })
        if cascade_pool > 0:
            summaries.append(f"EE {ee}: {minutes_to_hhmm(cascade_pool)} LOA hours remained after chronological shortage allocation.")
    result = pd.DataFrame(rows) if rows else pd.DataFrame(columns=RESULT_COLUMNS)
    if unreadable:
        summaries.insert(0, f"{unreadable} CTO/OTO/STO leave row(s) had a blank or unreadable Duration (Hrs) and were counted as 0:00.")
    result.attrs["summary_messages"] = summaries
    return result

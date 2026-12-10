"""Audit definitions: source export, required columns, email text and rule."""
from __future__ import annotations

from dataclasses import dataclass
from typing import Callable, Optional

import pandas as pd

from . import rules
from .email_templates import (BODIES, PORTFOLIO_ONLY_BODY, PORTFOLIO_ONLY_SUMMARY, SUBJECTS,
                              SUMMARIES)
from .steps import STEPS

KRONOS = "https://fraserhealthaut.prd.mykronos.com/ia#/dataView/"
CPP = "All home locations · Current pay period"


@dataclass(frozen=True)
class AuditDefinition:
    key: str
    name: str
    source_key: str
    source_name: str
    source_url: str
    export_settings: str
    expected_columns: tuple[str, ...]
    required_columns: tuple[str, ...]
    employee_id_column: str
    email_subject: Optional[str]
    email_body_html: Optional[str]
    steps: tuple[str, ...]
    processor: Optional[Callable[..., pd.DataFrame]]
    extra_sources: tuple[str, ...] = ()
    email_filters: bool = True   # False: pre-filtered file, emailed as-is (standard recipient rules only)
    email_summary: str = ""      # one-liner for the combined email (built-in audits use SUMMARIES)


AUDITS: dict[str, AuditDefinition] = {a.key: a for a in (
    AuditDefinition(
        "43_843", "43 - 843 coding while on GRTW", "schedule_full_cpp", "Schedule Summary - Full", KRONOS + "658", CPP,
        ("Work Rule", "EE ID", "Pay Code Name", "Date", "Start Date Time"), ("Work Rule", "EE ID", "Pay Code Name"), "EE ID",
        SUBJECTS["43_843"], BODIES["43_843"],
        STEPS["43_843"],
        rules.audit_43_843),
    AuditDefinition(
        "grtw_mismatch", "GRTW Shifts without a valid GRTW LCT or WR", "schedule_shift_wr_cpp", "Schedule Summary - Shift with Work Rules", KRONOS + "7913", CPP,
        ("Employee ID", "Work Rule", "Labour Category", "Start Date Time"), ("Employee ID", "Work Rule", "Labour Category"), "Employee ID",
        SUBJECTS["grtw_mismatch"], BODIES["grtw_mismatch"],
        STEPS["grtw_mismatch"],
        rules.audit_grtw_mismatch),
    AuditDefinition(
        "ot_swapped_lct", "OT Work rule and swapped in LCT", "schedule_shift_wr_cpp", "Schedule Summary - Shift with Work Rules", KRONOS + "7913", CPP,
        ("Employee ID", "Work Rule", "Labour Category", "Start Date Time", "End Date Time"), ("Employee ID", "Work Rule", "Labour Category"), "Employee ID",
        SUBJECTS["ot_swapped_lct"], BODIES["ot_swapped_lct"],
        STEPS["ot_swapped_lct"],
        rules.audit_ot_swapped_lct),
    AuditDefinition(
        "unprocessed_tors", "Unprocessed TORs", "tor_details_cpp", "Scheduling - Time Off Requests - Details", KRONOS + "661", CPP,
        ("EE ID", "Status", "Creation Date", "Time-off Request ID"), ("EE ID", "Status"), "EE ID",  # Creation Date optional
        SUBJECTS["unprocessed_tors"], BODIES["unprocessed_tors"],
        STEPS["unprocessed_tors"],
        rules.audit_unprocessed_tors),
    AuditDefinition(
        "casuals_loa", "Casuals with LOA 1##.1 paycodes", "time_summary_current_pay_period", "Time Summary by Pay Code", KRONOS + "3358", CPP,
        ("EE ID", "Pay Code Name", "Worker Type"), ("EE ID", "Pay Code Name", "Worker Type"), "EE ID",
        SUBJECTS["casuals_loa"], BODIES["casuals_loa"],
        STEPS["casuals_loa"],
        rules.audit_casuals_loa),
    AuditDefinition(
        "negative_accrual", "Negative Hours Accrual Bank", "accrual_negative_cpp", "Accrual Details - Negative Balance", KRONOS + "4306", CPP,
        ("EE ID", "Available Balance", "Accrual Code"), ("EE ID", "Available Balance", "Accrual Code"), "EE ID",
        SUBJECTS["negative_accrual"], BODIES["negative_accrual"],
        STEPS["negative_accrual"],
        rules.audit_negative_accrual),
    AuditDefinition(
        "nba_oc_72", "NBA OC > 72 hours", "time_summary_calendar_month", "Time Summary by Pay Code", KRONOS + "3358", "All home locations · Calendar month",
        ("EE ID", "Actual Total Hrs (Include Corrections)", "Pay Code Name"), ("EE ID", "Actual Total Hrs (Include Corrections)", "Pay Code Name"), "EE ID",
        SUBJECTS["nba_oc_72"], BODIES["nba_oc_72"],
        STEPS["nba_oc_72"],
        rules.audit_nba_oc_72),
    AuditDefinition(
        "leave_cascade", "CTO, OTO, and STO Leave Cascading to LOA", "schedule_by_paycode_cpp", "Schedule Summary - By Paycode", KRONOS + "4808", CPP,
        ("EE ID", "Last Name", "First Name", "Start Date", "Duration (Hrs)", "Pay Code Name"), ("EE ID", "Start Date", "Duration (Hrs)", "Pay Code Name"), "EE ID",
        SUBJECTS["leave_cascade"], BODIES["leave_cascade"],
        STEPS["leave_cascade"],
        None, extra_sources=("time_summary_current_pay_period",)),
)}

# Display metadata for sources that are only ever an extra source.
SOURCE_LABELS = {
    "time_summary_current_pay_period": ("Time Summary by Pay Code", KRONOS + "3358", CPP),
}


def email_summary(audit) -> str:
    """The one-liner describing what recipients should action for this audit."""
    return clean_summary(getattr(audit, "email_summary", "")) or SUMMARIES.get(audit.key, "")


def clean_summary(text) -> str:
    return " ".join(str(text or "").split())


def portfolio_only_audit(key: str, name: str, source_name: str, id_column: str,
                         subject: str = "", summary: str = "") -> AuditDefinition:
    """Audit-like definition for a pre-filtered file enriched with PC Portfolio details.

    No audit rules and no email-only filters; it can be emailed alone or in the combined email.
    """
    name = clean_summary(name) or "Portfolio Enriched Audit"
    summary = clean_summary(summary) or PORTFOLIO_ONLY_SUMMARY.format(name=name)
    return AuditDefinition(
        key, name, key, source_name, "", "Pre-filtered file", (), (), id_column,
        clean_summary(subject) or f"Action Required - {name}", PORTFOLIO_ONLY_BODY.format(summary=summary),
        ("Pre-filtered file: no audit rules or email filters are applied.",), None,
        email_filters=False, email_summary=summary)

"""Outlook draft creation (Windows + classic Outlook + pywin32 only).

Attachments are written to a private temp folder, attached, and deleted as
soon as Outlook has saved the draft, so no HR data is left on disk.
"""
from __future__ import annotations

import html
import re
import tempfile
import time
from datetime import date
from pathlib import Path

import pandas as pd

from .common.excel import audit_workbook_bytes
from .common.text import clean_text, natural_duration, safe_filename, unique_casefold
from .config import (COORDINATOR_EMAILS, COORDINATOR_LEADERS, DATE_FMT, EMAIL_RE, HELP_EMAIL, LEADER_EMAILS,
                     TEMP_MAX_AGE_SECONDS, TEMP_SUBDIR)

# Who audit emails go to. "pc": Portfolio Email contacts (original behaviour).
# "coordinators": the rows' Staffing coordinators (To) with their leaders copied (CC).
RECIPIENT_MODES = {"pc": "Portfolio contacts (PCs)", "coordinators": "Coordinators and Leaders"}
NO_PORTFOLIO = "No Matched Portfolio"


# Internal reference columns: kept in the downloadable workbooks, never sent to email recipients.
EMAIL_HIDDEN_COLUMNS = ("Matched WFM Dept Path", "Portfolio Match Note")


def attachment_bytes(frame, audit) -> bytes:
    """Workbook for an email attachment: the audit rows without EMAIL_HIDDEN_COLUMNS."""
    return audit_workbook_bytes(frame.drop(columns=list(EMAIL_HIDDEN_COLUMNS), errors="ignore"),
                                audit.name, audit.source_name)


def extract_emails(value) -> list[str]:
    """Extract real email patterns, ignoring labels and handling space-separated addresses."""
    return [match.group(0) for match in EMAIL_RE.finditer(clean_text(value))]


def coordinator_name(value) -> str:
    text = clean_text(value)
    return text.split("-", 1)[1].strip() if "-" in text else text


def coordinator_recipient(value):
    name = coordinator_name(value)
    key = name.casefold()
    if not name or key in {"vcy", "sustainment team"}:
        return None
    return COORDINATOR_EMAILS.get(key, name)


def _excluded_coordinator(frame) -> pd.Series:
    """True for rows with a blank or Sustainment Team coordinator (never emailed)."""
    clean = frame["Coordinator Name"].map(coordinator_name).str.casefold()
    return frame["Coordinator Name"].map(clean_text).eq("") | clean.isin({"sustainment team", "vcy"})


def _portfolio_found(frame) -> pd.Series:
    if "Portfolio Description" not in frame:
        return pd.Series(True, index=frame.index)
    desc = frame["Portfolio Description"].map(clean_text)
    return desc.ne("") & desc.str.casefold().ne(NO_PORTFOLIO.casefold())


def coordinators_and_leaders(coordinator_values) -> tuple[list[str], list[str]]:
    """(coordinator emails, leader emails) for these Coordinator Name values.

    Leaders of the coordinators present are copied, plus every leader who has no coordinator
    in COORDINATOR_LEADERS. Unknown coordinators are passed through by name (Outlook resolves them).
    """
    coordinators, leaders = [], []
    for value in coordinator_values:
        recipient = coordinator_recipient(value)
        if not recipient:
            continue
        coordinators.append(recipient)
        leader = COORDINATOR_LEADERS.get(coordinator_name(value).casefold())
        if leader:
            leaders.append(LEADER_EMAILS[leader])
    mapped = set(COORDINATOR_LEADERS.values())
    leaders += [email for key, email in LEADER_EMAILS.items() if key not in mapped]
    return unique_casefold(coordinators), unique_casefold(leaders)


def pc_email_mask(frame) -> pd.Series:
    """Rows a PC email may include: a real Portfolio Email (not the help line) and a coordinator
    that is not blank or Sustainment Team."""
    if "Portfolio Email" not in frame or "Coordinator Name" not in frame:
        raise ValueError("The audit result is missing Portfolio Email or Coordinator Name.")
    eligible_by_row = [any(e.casefold() != HELP_EMAIL.casefold() for e in extract_emails(value))
                       for value in frame["Portfolio Email"]]
    coordinator_clean = frame["Coordinator Name"].map(coordinator_name).str.casefold()
    coordinator_not_excluded = frame["Coordinator Name"].map(clean_text).ne("") & coordinator_clean.ne("sustainment team")
    return pd.Series(eligible_by_row, index=frame.index) & coordinator_not_excluded


def email_details(frame, mode: str = "pc"):
    """Return (to, cc, attachment rows) following the standard recipient rules.

    Rows with a blank/Sustainment Team coordinator are never included. In "coordinators"
    mode rows with no matched portfolio are left out too, To = their coordinators and
    CC = help line + leaders.
    """
    if mode == "coordinators":
        if "Coordinator Name" not in frame:
            raise ValueError("The audit result is missing Coordinator Name (add PC Portfolio details).")
        mask = ~_excluded_coordinator(frame) & _portfolio_found(frame)
        rows = frame.loc[mask]
        to_values, leaders = coordinators_and_leaders(rows["Coordinator Name"])
        return to_values, unique_casefold([HELP_EMAIL] + leaders), rows.copy().reset_index(drop=True)
    mask = pc_email_mask(frame)
    # Only people whose rows are in the attachment are emailed (Sustainment/blank-coordinator rows'
    # portfolio emails used to be added to To even though their rows were left out).
    to_values = unique_casefold(e for value in frame.loc[mask, "Portfolio Email"] for e in extract_emails(value)
                                if e.casefold() != HELP_EMAIL.casefold())
    cc_values = unique_casefold([HELP_EMAIL] + [r for r in frame.loc[mask, "Coordinator Name"].map(coordinator_recipient) if r])
    return to_values, cc_values, frame.loc[mask].copy().reset_index(drop=True)


def email_body_for(audit, attachment_frame, source_frame=None) -> str:
    """Render the audit's template (``audits/email_templates.py``) to HTML."""
    from .audits.email_templates import NEGATIVE_ACCRUAL_NON_CASCADING, to_html, tor_phrase
    text = audit.email_body_html or ""
    if audit.key == "unprocessed_tors":  # no creation-date cutoff any more, so no "more than N days" wording
        text = text.format(tor_phrase=tor_phrase(len(attachment_frame)))
    if audit.key == "negative_accrual" and "Accrual Code" in attachment_frame and \
            attachment_frame["Accrual Code"].fillna("").astype(str).str.contains(r"\d", regex=True).any():
        closing = "Please reply with your findings once the review is complete."
        text = text.replace(closing, NEGATIVE_ACCRUAL_NON_CASCADING + "\n\n" + closing) if closing in text \
            else text + "\n\n" + NEGATIVE_ACCRUAL_NON_CASCADING
    return to_html(text)


def temp_dir() -> Path:
    """Private temp folder; stale files from crashed sessions are purged on each use."""
    folder = Path(tempfile.gettempdir()) / TEMP_SUBDIR
    folder.mkdir(exist_ok=True)
    cutoff = time.time() - TEMP_MAX_AGE_SECONDS
    for item in folder.glob("*.xlsx"):
        try:
            if item.stat().st_mtime < cutoff:
                item.unlink()
        except OSError:
            pass
    return folder


def _outlook():
    try:
        import pythoncom
        import win32com.client
    except ImportError as exc:
        raise RuntimeError("Outlook draft creation requires Windows, classic Outlook, and pywin32.") from exc
    return pythoncom, win32com.client


def _create_draft(subject, to, cc, body_html, attachments):
    """attachments: [(file name, bytes)]; temp copies are deleted once Outlook has saved the draft."""
    pythoncom, client = _outlook()
    folder = temp_dir()
    paths = []
    for attachment_name, attachment_data in attachments:
        path = folder / attachment_name
        path.write_bytes(attachment_data)
        paths.append(path)
    pythoncom.CoInitialize()
    try:
        mail = client.Dispatch("Outlook.Application").CreateItem(0)
        mail.Display(False)
        time.sleep(.35)  # let Outlook insert the user's signature
        existing = mail.HTMLBody or "<html><body></body></html>"
        body_match = re.search(r"<body[^>]*>", existing, re.I)
        styled = '<div style="font-family:Arial,sans-serif;font-size:11pt;line-height:1.25;">' + body_html + '</div><div style="height:11pt;line-height:11pt;">&nbsp;</div>'
        mail.HTMLBody = existing[:body_match.end()] + styled + existing[body_match.end():] if body_match else styled + existing
        mail.SentOnBehalfOfName = HELP_EMAIL
        mail.To = to
        mail.CC = cc
        mail.Subject = subject
        for path in paths:
            mail.Attachments.Add(str(path.resolve()))
        mail.Save()
        mail.GetInspector.Activate()
    finally:
        pythoncom.CoUninitialize()
        for path in paths:
            try:
                path.unlink()
            except OSError:
                pass


def audit_email(audit, frame, mode: str = "pc", today=None):
    """Everything one audit contributes to an email: (to, cc, attachment rows, notes).

    Rows held back from email (In Charge / Preceptorship, future-dated Pending TORs) are
    removed first, so they are neither attached nor counted, and do not add recipients.
    """
    from .email_filters import email_rows
    if getattr(audit, "email_filters", True):
        rows, notes = email_rows(audit.key, frame, today)
    else:  # pre-filtered file (PC Portfolio Enrichment): emailed as-is
        rows, notes = frame, []
    to_values, cc_values, attachment_frame = email_details(rows, mode)
    attachment_frame.attrs.update(frame.attrs)
    return to_values, cc_values, attachment_frame, notes


def create_outlook_draft(audit, frame, mode: str = "pc", today=None) -> int:
    to_values, cc_values, attachment_frame, _notes = audit_email(audit, frame, mode, today)
    if not to_values:
        raise ValueError("No eligible coordinator recipients were found." if mode == "coordinators"
                         else "No eligible Portfolio Email recipients were found.")
    if attachment_frame.empty:
        raise ValueError("No rows remain for the email attachment after exclusions.")
    name = f"Audit - {safe_filename(audit.name)} {date.today():{DATE_FMT}}.xlsx"
    _create_draft(audit.email_subject, "; ".join(to_values), "; ".join(cc_values), email_body_for(audit, attachment_frame, frame),
                  [(name, attachment_bytes(attachment_frame, audit))])
    return len(attachment_frame)


def combined_email(items, mode: str = "pc", today=None) -> dict:
    """One email for several audits. items: [(audit, result frame)].

    Returns {to, cc, subject, body, attachments: [(name, bytes)], parts: [(audit, rows, notes)]}.
    Audits with no emailable rows are left out (and listed in parts with 0 rows).
    """
    from .audits.email_templates import to_html
    to_all, cc_all, attachments, parts, sections, sent = [], [], [], [], [], []
    for audit, frame in items:
        to_values, cc_values, rows, notes = audit_email(audit, frame, mode, today)
        parts.append((audit, len(rows), notes))
        if rows.empty or not to_values:
            continue
        sent.append((audit, len(rows)))
        to_all += to_values
        cc_all += cc_values
        name, n = f"Audit - {safe_filename(audit.name)} {date.today():{DATE_FMT}}", 2
        while any(a.casefold() == f"{name}.xlsx".casefold() for a, _b in attachments):  # same-named files
            name, n = f"Audit - {safe_filename(audit.name)} ({n}) {date.today():{DATE_FMT}}", n + 1
        attachments.append((f"{name}.xlsx", attachment_bytes(rows, audit)))
        body = email_body_for(audit, rows, frame)
        body = re.sub(r"^\s*<p>\s*Hello,?\s*</p>", "", body, flags=re.I)  # one greeting for the whole email
        sections.append(f"<p><strong><u>{html.escape(audit.name)}</u></strong> ({len(rows):,} row{'s' if len(rows) != 1 else ''})</p>{body}")
    from .audits.registry import email_summary
    # Each included audit with a one-line "what to action" summary, so recipients know what each file needs.
    listing = "".join(
        f"<li><strong>{html.escape(a.name)}</strong> ({n:,} row{'s' if n != 1 else ''})"
        + (f": {html.escape(email_summary(a))}" if email_summary(a) else "") + "</li>"
        for a, n in sent)
    included = [a for a, _n in sent]
    intro = to_html("Hello,") + f"<p>Please find attached the following audit{'s' if len(included) != 1 else ''} for your review:</p><ul>{listing}</ul>"
    subject = (included[0].email_subject if len(included) == 1 and included[0].email_subject
               else f"Action Required - MySchedule Audits ({len(included)}) {date.today():%d %b %Y}")
    return {"to": unique_casefold(to_all), "cc": unique_casefold([HELP_EMAIL] + cc_all), "subject": subject,
            "body": intro + "".join(sections), "attachments": attachments, "parts": parts}


def create_combined_draft(items, mode: str = "pc") -> dict:
    email = combined_email(items, mode)
    if not email["attachments"] or not email["to"]:
        raise ValueError("None of the selected audits has rows to email for these recipients.")
    _create_draft(email["subject"], "; ".join(email["to"]), "; ".join(email["cc"]), email["body"], email["attachments"])
    return email


def leave_employee_email(selected_rows, mode: str = "pc") -> tuple[str, str, list[str]]:
    """Return (subject, html body, cc emails) for the employee leave draft.

    CC: the rows' portfolio contacts ("pc") or their coordinators and leaders ("coordinators").
    """
    leave_types = unique_casefold(selected_rows["Leave Type"])
    subject_type = leave_types[0] if len(leave_types) == 1 else "Leave"
    bullets = "".join(
        f"<li>{row['Leave Type']} Leave on {clean_text(row['Start Date'])}: approximately {natural_duration(row.get('_estimated_minutes', 0))} cascaded to LOA.</li>"
        for _, row in selected_rows.iterrows())
    first = selected_rows.iloc[0]
    employee_name = " ".join(filter(None, [clean_text(first.get("First Name")), clean_text(first.get("Last Name"))]))
    body = (f"<p>Hello {employee_name},</p><p>During a recent audit, we noticed the following leave occurrence(s) may have cascaded to a Leave of Absence (LOA):</p><ul>{bullets}</ul>"
            "<p>If you would prefer your leave not to cascade to LOA in the future, please ensure that you have enough corresponding leave hours banked before submitting the request.</p>"
            "<p>Please note that you cannot bank these hours in the same pay period in which you are using the leave, as the hours are not yet available at the time the leave is processed.</p>"
            "<p>If you have any questions, please feel free to reach out.</p>")
    if mode == "coordinators" and "Coordinator Name" in selected_rows:
        rows = selected_rows.loc[~_excluded_coordinator(selected_rows) & _portfolio_found(selected_rows)]
        coordinators, leaders = coordinators_and_leaders(rows["Coordinator Name"])
        cc_emails = unique_casefold(coordinators + leaders)
    else:
        cc_emails = unique_casefold(
            email for value in selected_rows.get("Portfolio Email", pd.Series(dtype=object)) for email in extract_emails(value)
            if email.casefold() != HELP_EMAIL.casefold())
    return f"Action Required - {subject_type} Leave Adjustment", body, cc_emails


def create_leave_employee_draft(audit, selected_rows, employee_email, mode: str = "pc") -> int:
    subject, body, portfolio_emails = leave_employee_email(selected_rows, mode)
    name = f"Audit - {safe_filename(audit.name)} selected rows {date.today():{DATE_FMT}}.xlsx"
    _create_draft(subject, clean_text(employee_email), "; ".join(unique_casefold([HELP_EMAIL] + portfolio_emails)), body,
                  [(name, attachment_bytes(selected_rows, audit))])
    return len(selected_rows)

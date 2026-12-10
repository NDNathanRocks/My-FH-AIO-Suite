"""Email-only filters (In Charge / Preceptorship, future Pending TORs) and the combined email."""
import io
from datetime import date

import openpyxl
import pandas as pd

from audit_suite import outlook_drafts
from audit_suite.audits import AUDITS
from audit_suite.email_filters import email_rows
from test_email_templates import outlook  # noqa: F401  (fixture)

TODAY = date(2026, 12, 9)


def tors():
    return pd.DataFrame({
        "Audit Finding": ["f"] * 8,
        "EE ID": list("12345678"),
        "Status": ["Pending", "Pending", "Pending", "Submitted", "En attente", "Pending", "Suspended", "Pending"],
        "Start Date": ["09/12/2026", "10/12/2026", "05/01/2027", "20/12/2026", "11/12/2026", "", "15/12/2026", "01/12/2026"],
        "Subtype Name": ["Vacation", "Vacation", "Vacation", "In Charge", "Vacation", "Vacation", "Preceptorship", "Sick"],
        "Portfolio Email": [f"pc{i}@x.org" for i in range(8)],
        "Coordinator Name": ["Coordinator 1 - Heather Whitworth"] * 8,
        "Portfolio Description": ["P"] * 8,
    })


def test_future_pending_tors_and_subtypes_are_not_emailed():
    rows, notes = email_rows("unprocessed_tors", tors(), TODAY)
    # kept: pending starting today (1), pending with no start date (6), pending in the past (8)
    assert list(rows["EE ID"]) == ["1", "6", "8"]
    assert any("2 In Charge / Preceptorship" in n for n in notes)
    assert any("3 Pending TOR(s) starting after 09 Dec 2026" in n for n in notes)


def test_subtype_and_date_filters_apply_only_to_unprocessed_tors():
    rows, notes = email_rows("ot_swapped_lct", tors(), TODAY)
    assert len(rows) == 8 and not notes  # In Charge / Preceptorship is a TOR-only rule


def test_no_start_date_column_is_reported():
    frame = tors().drop(columns=["Start Date"])
    rows, notes = email_rows("unprocessed_tors", frame, TODAY)
    assert len(rows) == 6 and any("No Start Date column" in n for n in notes)


def test_audit_workbook_is_not_filtered_only_the_email(outlook):  # noqa: F811
    frame = tors()
    frame.attrs["cutoff_date"] = date(2026, 12, 6)
    count = outlook_drafts.create_outlook_draft(AUDITS["unprocessed_tors"], frame, today=TODAY)  # pinned: was date-dependent
    ws = openpyxl.load_workbook(io.BytesIO(outlook[0].attachments[0])).active
    values = [[c.value for c in row] for row in ws.iter_rows()]
    header = next(i for i, row in enumerate(values) if "Subtype Name" in row)
    data = [dict(zip(values[header], row)) for row in values[header + 1:] if any(row)]
    assert count == len(data) == 3 and {row["Subtype Name"] for row in data} <= {"Vacation", "Sick"}
    assert "pc3@x.org" not in outlook[0].To  # In Charge row's contact is not emailed
    assert len(frame) == 8


def _ot_rows():
    return pd.DataFrame({"Audit Finding": ["OT"] * 2, "Employee ID": ["9", "10"], "Portfolio Email": ["ot@x.org", ""],
                         "Coordinator Name": ["Coordinator 5 - Ekjot Mahli", "Sustainment Team"],
                         "Portfolio Description": ["P5", "PS"]})


def test_combined_email_merges_recipients_and_attachments(outlook):  # noqa: F811
    items = [(AUDITS["unprocessed_tors"], tors()), (AUDITS["ot_swapped_lct"], _ot_rows())]
    email = outlook_drafts.combined_email(items, "coordinators", today=TODAY)
    assert email["to"] == ["Heather.Whitworth@fraserhealth.ca", "ekjot.malhi@fraserhealth.ca"]
    assert "Nathan.Tiessen@fraserhealth.ca" in email["cc"] and "chris.spurr@fraserhealth.ca" in email["cc"]
    assert len(email["attachments"]) == 2 and email["subject"].startswith("Action Required - MySchedule Audits (2)")
    assert email["body"].count("Hello") == 1 and "Unprocessed TORs" in email["body"] and AUDITS["ot_swapped_lct"].name in email["body"]

    made = outlook_drafts.create_combined_draft(items, "pc")
    draft = outlook[-1]
    assert len(draft.attachments) == 2 and draft.To == "; ".join(made["to"])
    assert "ot@x.org" in draft.To and draft.Subject == made["subject"]


def test_combined_email_skips_audits_with_nothing_to_send(outlook):  # noqa: F811
    empty = _ot_rows().iloc[[1]]  # only a Sustainment row
    email = outlook_drafts.combined_email([(AUDITS["unprocessed_tors"], tors()), (AUDITS["ot_swapped_lct"], empty)], "pc", TODAY)
    assert len(email["attachments"]) == 1 and email["subject"] == AUDITS["unprocessed_tors"].email_subject
    assert [n for _, n, _ in email["parts"]] == [3, 0]

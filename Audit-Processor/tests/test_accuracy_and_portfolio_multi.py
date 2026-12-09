"""Audit accuracy fixes, combined-email summaries and multi-file PC Portfolio Enrichment."""
import datetime as dt

import pandas as pd
import pytest

import fixtures as fx
from golden_runner import upload
from audit_suite import outlook_drafts
from audit_suite.audits import AUDITS, rules
from audit_suite.audits.email_templates import SUMMARIES
from audit_suite.audits.leave_cascade import audit_leave_cascade
from audit_suite.audits.registry import email_summary, portfolio_only_audit
from audit_suite.common.text import time_to_minutes
from test_email_templates import outlook  # noqa: F401  (fixture)


# ---- accuracy ----

@pytest.mark.parametrize("value, minutes", [
    ("-3:00", -180), ("=-2:00", -120), ("- 2:00", -120), ("7:30", 450), ("1:00:30", 60.5),
    ("-3", -180), ("7.5", 450), ("-0.25", -15), ("1,234:00", 74040), ("(1:30)", -90),
    (7.5, 450), (dt.time(7, 30), 450), (dt.timedelta(hours=2), 120), ("", None), ("abc", None), (None, None),
])
def test_time_to_minutes_reads_kronos_and_excel_values(value, minutes):
    assert time_to_minutes(value) == minutes


def test_43_843_only_counts_stat_codes_43_and_843():
    frame = pd.DataFrame({"Work Rule": ["GRTW"] * 5, "EE ID": list("12345"), "Date": [""] * 5, "Start Date Time": [""] * 5,
                          "Pay Code Name": ["43-Stat Holiday", "843-Stat Worked", "143.1-LOA Sick", "1043-Other", "430 Misc"]})
    assert sorted(rules.audit_43_843(frame)["EE ID"]) == ["1", "2"]


def test_ot_work_rule_is_a_word_not_letters():
    rules_ = ["OT 1.5", "OT2", "Day Off Swap", "Rotating Days", "Hotel", "Float Pool"]
    frame = pd.DataFrame({"Employee ID": [str(i) for i in range(6)], "Work Rule": rules_, "Labour Category": ["5.2 Swap"] * 6,
                          "Start Date Time": [""] * 6, "End Date Time": [""] * 6})
    assert list(rules.audit_ot_swapped_lct(frame)["Work Rule"]) == ["OT 1.5", "OT2", "Day Off Swap"]


def test_non_casual_worker_type_is_not_casual():
    frame = pd.DataFrame({"EE ID": list("123"), "Pay Code Name": ["101.1-LOA"] * 3,
                          "Worker Type": ["Casual", "Non-Casual", "Regular Casual"]})
    assert list(rules.audit_casuals_loa(frame)["EE ID"]) == ["1", "3"]


def test_negative_accrual_reads_decimal_and_reports_unreadable():
    frame = pd.DataFrame({"EE ID": list("1234"), "Available Balance": ["-3", "(1:30)", "oops", "-1:00"],
                          "Accrual Code": ["Vacation", "Stat", "Vacation", "Sick"]})
    result = rules.audit_negative_accrual(frame)
    assert list(result["EE ID"]) == ["1", "2"]  # most negative first; Sick skipped
    assert result.attrs["summary_messages"] == ["1 row(s) had an unreadable Available Balance and were not evaluated."]


def test_nba_codes_matched_by_number():
    frame = pd.DataFrame({"EE ID": ["1", "1"], "Pay Code Name": ["521 - NBA OC Less 72", "522-NBA OC Grtr 72"],
                          "Actual Total Hrs (Include Corrections)": ["10:00", "5:00"]})
    assert len(rules.audit_nba_oc_72(frame)) == 2  # 522 used before 72 h on 521


def test_leave_cascade_ignores_float_and_matches_spaced_nco_code():
    schedule = pd.DataFrame({"EE ID": ["1"], "Last Name": ["A"], "First Name": ["B"], "Start Date": ["01/10/2026"],
                             "Duration (Hrs)": ["7:30"], "Pay Code Name": ["CTO Leave"]})
    time_summary = pd.DataFrame({"EE ID": ["1", "1"], "Pay Code Name": ["96.1 - NCO CTO", "Float Premium"],
                                 "Actual Total Hrs (Include Corrections)": ["7:30", "7:30"]})
    assert audit_leave_cascade(schedule, time_summary).empty  # Float is not LOA, so no LOA employee
    time_summary.loc[1, "Pay Code Name"] = "101.1-LOA Sick"
    result = audit_leave_cascade(schedule, time_summary)
    assert list(result["Audit Finding"]) == ["Hours Match"]  # '96.1 - NCO CTO' covers the leave


def test_every_audit_has_steps_and_a_summary():
    for key, audit in AUDITS.items():
        assert len(audit.steps) >= 4, key
        if key != "leave_cascade":
            assert email_summary(audit) == SUMMARIES[key] and len(SUMMARIES[key]) < 220


# ---- combined email summaries + pre-filtered files ----

def _frame(ee, coordinator, subtype="In Charge"):
    return pd.DataFrame({"EE ID": [ee], "Subtype Name": [subtype], "Portfolio Email": [f"pc{ee}@x.org"],
                         "Coordinator Name": [coordinator], "Portfolio Description": ["P"]})


def test_portfolio_only_audit_is_emailed_as_is_with_its_own_summary():
    audit = portfolio_only_audit("portfolio_only_a", "Late Swaps", "late.xlsx", "EE ID", "", "Fix the late swaps.")
    assert audit.email_subject == "Action Required - Late Swaps" and not audit.email_filters
    to, _cc, rows, notes = outlook_drafts.audit_email(audit, _frame("1", "Coordinator 1 - Heather Whitworth"))
    assert len(rows) == 1 and not notes and to == ["pc1@x.org"]  # In Charge kept: file is pre-filtered
    blank = portfolio_only_audit("portfolio_only_b", "", "x.csv", "EE ID")
    assert blank.name == "Portfolio Enriched Audit" and "complete any required corrections" in email_summary(blank)


def test_combined_email_lists_each_audit_with_what_to_action():
    late = portfolio_only_audit("portfolio_only_a", "Late Swaps", "late.xlsx", "EE ID", "", "Fix the <late> swaps.")
    tor = _frame("2", "Coordinator 6 - Rashika Nand", "Vacation")
    tor["Status"] = ["Submitted"]
    email = outlook_drafts.combined_email([(AUDITS["unprocessed_tors"], tor), (late, _frame("1", "Sustainment Team")),
                                           (late, _frame("3", "Coordinator 1 - Heather Whitworth"))], "coordinators")
    body = email["body"]
    assert "<li><strong>Unprocessed TORs</strong> (1 row): " + SUMMARIES["unprocessed_tors"].split("/")[0] in body
    assert body.count("<li>") == 2 and "Fix the &lt;late&gt; swaps." in body  # user text is escaped
    names = [n for n, _ in email["attachments"]]
    assert len(names) == 2 and len(set(names)) == 2


# ---- UI: several filtered files in one run ----

def _app():
    from test_ui_apptest import _app as app
    return app()


def _mem(key, spec):
    from audit_suite.common.files import validate_upload
    up = upload(key, spec)
    return validate_upload(up.name, up.data)


def test_default_output_name():
    from audit_suite.ui.audits_page import default_output_name
    assert default_output_name("[SUS] Audit - Late Swaps 2026-12-01.xlsx") == "Late Swaps"
    assert default_output_name("Missed_Punches_2026-12-01_0930.csv") == "Missed Punches"


def test_multiple_filtered_files_run_together_and_join_the_combined_email():
    pytest.importorskip("streamlit")
    files = {"a1": _mem("f1", fx.EXISTING_FILTERED), "b2": _mem("f2", fx.EXISTING_FILTERED)}
    at = _app()
    at.session_state["workflow_stage"] = 2
    at.session_state["chosen_audits"] = []
    at.session_state["chosen_portfolio_only"] = True
    at.session_state["upload_cache"] = {"portfolio_only_files": dict(files), "schedule_audit": _mem("sa", fx.SCHEDULE_AUDIT),
                                        "supervisor_portfolio": _mem("sp", fx.SUPERVISOR)}
    at.run()
    assert not at.exception
    at.text_input(key="po_a1_name").set_value("Late Swaps").run()
    at.text_area(key="po_b2_summary").set_value("Please fix the missed punches.").run()
    next(b for b in at.button if b.label == "Review & run →").click().run()
    assert not at.exception
    specs = at.session_state["run_config"]["tool_files"]
    assert [s["name"] for s in specs][0] == "Late Swaps" and all(s["id"] == "Employee Number" for s in specs)
    assert specs[0]["subject"] == "Action Required - Late Swaps"

    next(b for b in at.button if b.label == "Run selected items").click().run()
    assert not at.exception
    runs = at.session_state["audit_results"]
    assert len(runs) == 2 and all(r.status != "failed" for r in runs)
    assert runs[1].audit.email_summary == "Please fix the missed punches."
    assert sum(b.label.startswith("Create and open Outlook email draft") for b in at.button) == 2
    next(b for b in at.button if b.key == "combined_open").click().run()
    assert set(at.multiselect(key="combined_audits").value) == {r.key for r in runs}
    assert not at.exception


def test_file_fresh_handoff_joins_the_file_list():
    pytest.importorskip("streamlit")
    at = _app()
    at.session_state["workflow_stage"] = 2
    at.session_state["chosen_audits"] = []
    at.session_state["chosen_portfolio_only"] = True
    at.session_state["upload_cache"] = {"portfolio_only_source": _mem("ff", fx.EXISTING_FILTERED)}
    at.run()
    assert not at.exception
    assert len(at.session_state["upload_cache"]["portfolio_only_files"]) == 1
    assert any(b.label == "Remove" for b in at.button)


# ---- owner rules (Dec 2026) ----

def test_casuals_skip_131_1_loa_vac_grtr_20_only():
    frame = pd.DataFrame({"EE ID": list("1234"), "Worker Type": ["Casual"] * 4,
                          "Pay Code Name": ["131.1-LOA Vac Grtr 20", "131.1 - loa vac grtr 20", "131.1-LOA Other", "101.1-LOA"]})
    assert list(rules.audit_casuals_loa(frame)["EE ID"]) == ["3", "4"]


def _cascade_rows():
    return pd.DataFrame({"Audit Finding": ["Hours Match", "Hours Mismatched", "Hours Mismatched"], "EE ID": ["1", "2", "3"],
                         "Subtype Name": ["In Charge"] * 3, "Portfolio Email": ["a@x.org", "b@x.org", "c@x.org"],
                         "Coordinator Name": ["Coordinator 1 - Heather Whitworth"] * 3, "Portfolio Description": ["P"] * 3,
                         "_estimated_minutes": [0, 60, 30]})


@pytest.mark.parametrize("mode", ["pc", "coordinators"])
def test_leave_cascade_emails_only_hours_mismatched(mode):
    audit = AUDITS["leave_cascade"]
    frame = _cascade_rows()
    to, _cc, rows, notes = outlook_drafts.audit_email(audit, frame, mode)
    assert list(rows["EE ID"]) == ["2", "3"] and len(frame) == 3  # In Charge not filtered outside TORs
    assert notes == ["1 Hours Match row(s) not emailed (kept in the Excel file)."]
    if mode == "pc":
        assert "a@x.org" not in to
    email = outlook_drafts.combined_email([(audit, frame), (AUDITS["ot_swapped_lct"], _frame("9", "Coordinator 6 - Rashika Nand"))], mode)
    assert "CTO, OTO, and STO Leave Cascading to LOA</strong> (2 rows)" in email["body"]
    assert len(email["attachments"]) == 2


def test_leave_cascade_has_portfolio_email_wording():
    audit = AUDITS["leave_cascade"]
    assert audit.email_subject == "Action Required - CTO, OTO and STO Leave Cascading to LOA"
    assert "cascaded to a Leave of Absence" in outlook_drafts.email_body_for(audit, _cascade_rows())

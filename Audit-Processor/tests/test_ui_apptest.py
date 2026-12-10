"""Smoke-test the Streamlit pages with AppTest (no browser)."""
from pathlib import Path

import pytest

pytest.importorskip("streamlit")
from streamlit.testing.v1 import AppTest  # noqa: E402

import fixtures as fx  # noqa: E402
from golden_runner import upload  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
PAGE_SCRIPT = """
import sys
sys.path.insert(0, {root!r})
from audit_suite.ui import audits_page
audits_page.page()
"""


def _app():
    return AppTest.from_string(PAGE_SCRIPT.format(root=str(ROOT)), default_timeout=60)


def _mem(key, spec):
    from audit_suite.common.files import validate_upload
    up = upload(key, spec)
    return validate_upload(up.name, up.data)


def test_entry_point_renders_home():
    at = AppTest.from_file(str(ROOT / "audit_app.py"), default_timeout=60).run()
    assert not at.exception
    assert any("HR Data Toolbox" in m.value for m in at.markdown)


def test_stage_one_lists_all_audits():
    at = _app().run()
    assert not at.exception
    labels = [c.label for c in at.checkbox]
    assert "Negative Hours Accrual Bank" in labels and "PC Portfolio Enrichment Only" in labels


def test_full_run_mixed_success_and_failure():
    at = _app()
    at.session_state["workflow_stage"] = 3
    at.session_state["chosen_audits"] = ["negative_accrual", "casuals_loa", "leave_cascade"]
    at.session_state["chosen_portfolio_only"] = False
    at.session_state["upload_cache"] = {
        "accrual_negative_cpp": _mem("acc", fx.ACCRUAL),
        "time_summary_current_pay_period": _mem("ts", fx.TIME_SUMMARY),
        "schedule_by_paycode_cpp": _mem("bad", (["Nope"], [["1"]])),  # wrong file -> must fail alone
        "schedule_audit": _mem("sa", fx.SCHEDULE_AUDIT),
        "supervisor_portfolio": _mem("sp", fx.SUPERVISOR),
    }
    at.session_state["run_config"] = {
        "selected": ["negative_accrual", "casuals_loa", "leave_cascade"], "tool": False,
        "portfolio_choices": {"negative_accrual": True, "casuals_loa": False, "leave_cascade": False},
        "options": {"negative_accrual": {"portfolio_id_column": "EE ID", "portfolio_date_column": None, "portfolio_employee_fallback": True}},
        "employee_details_enabled": False,
    }
    at.run()
    run_btn = next(b for b in at.button if b.label == "Run selected items")
    run_btn.click().run()
    assert not at.exception
    runs = at.session_state["audit_results"]
    assert [r.status for r in runs] == ["warning", "success", "failed"]
    assert runs[0].findings == 2 and runs[1].findings == 1
    assert "Required columns" in runs[2].error
    assert at.session_state["audit_running"] is False
    downloads = [b for b in at.get("download_button")]
    assert downloads, "expected download buttons"


def test_ot_audit_offers_outlook_draft_button():
    at = _app()
    at.session_state["workflow_stage"] = 3
    at.session_state["chosen_audits"] = ["ot_swapped_lct"]
    at.session_state["chosen_portfolio_only"] = False
    at.session_state["upload_cache"] = {"schedule_shift_wr_cpp": _mem("s", fx.SCHEDULE_SHIFT_WR),
                                        "schedule_audit": _mem("sa", fx.SCHEDULE_AUDIT), "supervisor_portfolio": _mem("sp", fx.SUPERVISOR)}
    at.session_state["run_config"] = {"selected": ["ot_swapped_lct"], "tool": False, "portfolio_choices": {"ot_swapped_lct": True},
                                      "options": {"ot_swapped_lct": {"portfolio_id_column": "Employee ID"}}, "employee_details_enabled": False}
    at.run()
    next(b for b in at.button if b.label == "Run selected items").click().run()
    assert not at.exception
    assert any(b.label.startswith("Create and open Outlook email draft") for b in at.button)


def _leave_cascade_app(details=True):
    at = _app()
    at.session_state["workflow_stage"] = 3
    at.session_state["chosen_audits"] = ["leave_cascade", "unprocessed_tors"]
    at.session_state["chosen_portfolio_only"] = False
    cache = {"schedule_by_paycode_cpp": _mem("s", fx.SCHEDULE_BY_PAYCODE),
             "time_summary_current_pay_period": _mem("ts", fx.TIME_SUMMARY),
             "tor_details_cpp": _mem("tor", fx.TOR_DETAILS),
             "schedule_audit": _mem("sa", fx.SCHEDULE_AUDIT), "supervisor_portfolio": _mem("sp", fx.SUPERVISOR)}
    if details:
        cache["employee_details"] = _mem("ed", (["EmployeeNumber", "Email", "Employee Name"], [["6001", "tia@example.org", "Tia"]]))
    at.session_state["upload_cache"] = cache
    at.session_state["run_config"] = {"selected": ["leave_cascade", "unprocessed_tors"], "tool": False,
                                      "portfolio_choices": {"leave_cascade": True, "unprocessed_tors": False},
                                      "options": {"leave_cascade": {"portfolio_id_column": "EE ID"}, "unprocessed_tors": {}},
                                      "employee_details_enabled": details}
    at.run()
    next(b for b in at.button if b.label == "Run selected items").click().run()
    assert not at.exception
    return at


def test_leave_cascade_card_has_download_and_employee_email_picker(monkeypatch):
    at = _leave_cascade_app()
    labels = [b.label for b in at.get("download_button")]
    assert labels.count("Download full Excel audit file") == 2
    assert any(label.startswith("⬇ Download all audits") for label in labels)
    pick = at.selectbox(key="leave_email_pick")
    assert pick.options and "6001" in pick.options[0]  # only employees with estimated LOA are offered
    pick.set_value("6001").run()
    assert not at.exception
    rows = at.multiselect(key="leave_email_rows_6001")
    assert rows.value, "cascaded occurrences are pre-selected"
    assert any("tia@example.org" in c.value for c in at.caption)
    assert any(b.label == "Create employee Outlook draft" and not b.disabled for b in at.button)


def test_download_all_zip_and_detailed_report():
    import csv
    import io
    import zipfile
    from datetime import datetime
    from audit_suite.audits.runner import all_results_zip, run_report_csv
    at = _leave_cascade_app()
    runs = at.session_state["audit_results"]
    when = datetime(2026, 12, 9, 14, 30)
    with zipfile.ZipFile(io.BytesIO(all_results_zip(runs, when))) as zf:
        names = sorted(zf.namelist())
    # 2 audit workbooks + the Unprocessed TORs Managers split (no portfolio here, so no PCs / Sustainment split)
    assert len([n for n in names if n.endswith(".xlsx")]) == 3
    assert any(n.startswith("[SUS] Audit - Unprocessed TORs - Managers ") for n in names)
    assert "Audit run report 2026-12-09 1430.csv" in names
    rows = list(csv.reader(io.StringIO(run_report_csv(runs, when).decode("utf-8-sig"))))
    summary = {r[0]: r[1] for r in rows if len(r) == 2}
    assert summary["Audits run"] == "2" and summary["Generated"] == "09 Dec 2026 14:30"
    header = next(r for r in rows if r and r[0] == "#")
    for col in ("Audit", "Result", "Source file(s)", "Findings", "Employees flagged", "Findings by type",
                "Portfolio matched", "No matched portfolio", "Excel file", "Notes"):
        assert col in header
    leave = dict(zip(header, next(r for r in rows if r and r[0] == "1")))
    assert leave["Audit"].startswith("CTO, OTO") and leave["Result"] == "Completed with warnings"
    assert "Hours Mismatched" in leave["Findings by type"] and leave["Notes"].startswith("1) ")


def test_recipient_switch_previews_coordinators_and_leaders():
    at = _app()
    at.session_state["workflow_stage"] = 3
    at.session_state["chosen_audits"] = ["ot_swapped_lct"]
    at.session_state["chosen_portfolio_only"] = False
    at.session_state["upload_cache"] = {"schedule_shift_wr_cpp": _mem("s", fx.SCHEDULE_SHIFT_WR),
                                        "schedule_audit": _mem("sa", fx.SCHEDULE_AUDIT), "supervisor_portfolio": _mem("sp", fx.SUPERVISOR)}
    at.session_state["run_config"] = {"selected": ["ot_swapped_lct"], "tool": False, "portfolio_choices": {"ot_swapped_lct": True},
                                      "options": {"ot_swapped_lct": {"portfolio_id_column": "Employee ID"}}, "employee_details_enabled": False}
    at.run()
    next(b for b in at.button if b.label == "Run selected items").click().run()
    assert any(c.value.startswith("**To:**") and "no matched portfolio" not in c.value for c in at.caption)
    at.radio(key="email_recipient_mode").set_value("coordinators").run()
    assert not at.exception
    assert any(b.label == "Create and open Outlook email draft (Coordinators and Leaders)" for b in at.button)
    preview = next(c.value for c in at.caption if c.value.startswith("**To:**"))
    assert "jessica.bonnici@fraserhealth.ca" in preview and "no matched portfolio" in preview


def test_combined_email_panel():
    import pandas as pd
    from audit_suite.audits import AUDITS
    from audit_suite.audits.runner import ToolRun

    def run(key, frame):
        audit = AUDITS[key]
        return ToolRun(key=key, name=audit.name, result=frame, payload=b"x", filename=f"{key}.xlsx", audit=audit,
                       findings=len(frame))
    base = {"Audit Finding": ["f"], "Portfolio Description": ["P"]}
    runs = [run("unprocessed_tors", pd.DataFrame({**base, "EE ID": ["1"], "Status": ["Submitted"], "Portfolio Email": ["a@x.org"],
                                                   "Coordinator Name": ["Coordinator 1 - Heather Whitworth"]})),
            run("ot_swapped_lct", pd.DataFrame({**base, "Employee ID": ["2"], "Portfolio Email": ["b@x.org"],
                                                 "Coordinator Name": ["Coordinator 6 - Rashika Nand"]}))]
    at = _app()
    at.session_state["workflow_stage"] = 3
    at.session_state["chosen_audits"] = ["unprocessed_tors", "ot_swapped_lct"]
    at.session_state["run_config"] = {"selected": ["unprocessed_tors", "ot_swapped_lct"], "tool": False, "portfolio_choices": {},
                                      "options": {}, "employee_details_enabled": False}
    at.session_state["audit_results"] = runs
    at.run()
    next(b for b in at.button if b.key == "combined_open").click().run()
    assert at.multiselect(key="combined_audits").value == ["unprocessed_tors", "ot_swapped_lct"]
    at.radio(key="combined_mode").set_value("coordinators").run()
    assert not at.exception
    preview = next(c.value for c in at.caption if c.value.startswith("**Subject:**"))
    assert "Heather.Whitworth@fraserhealth.ca; Rashika.Nand@fraserhealth.ca" in preview and "Attachments: 2" in preview
    assert not next(b for b in at.button if b.key == "combined_create").disabled

"""Owner requests, Dec 10 2026 (PLAN.md Stage 14).

1. Run notes collapsed after a run.
2. Auto-find "Only today's exports" (the day limit is a rolling 24 h window, so 1 != today).
3. Excel uploads parsed once, cell types kept (same results as a fresh parse).
4. "Employee Number & Name" ("123456 - SMITH,JOHN") accepted as the employee ID.
5. Unprocessed TORs PCs / Managers / Sustainment split files.
"""
import io
import os
import zipfile
from datetime import date, datetime, timedelta

import pandas as pd
import pytest

import fixtures as fx
from audit_suite import downloads, outlook_drafts
from audit_suite.audits import AUDITS
from audit_suite.audits.runner import all_results_zip, process_audit, run_tool
from audit_suite.audits.tor_splits import split_unprocessed_tors
from audit_suite.common import files
from audit_suite.common.files import MemoryUpload, prepare_upload, read_raw, read_table
from audit_suite.common.text import employee_key
from audit_suite.portfolio import add_location_portfolio, prepare_schedule_audit, prepare_supervisor_portfolio

TODAY = date(2026, 12, 9)


# ---- 2. Auto-find: today only ----

def _touch(folder, name, when: datetime):
    path = folder / name
    path.write_bytes(b"x")
    os.utime(path, (when.timestamp(), when.timestamp()))


def test_today_only_excludes_yesterday_that_one_day_limit_includes(tmp_path):
    now = datetime(2026, 12, 10, 9, 0)
    _touch(tmp_path, "Time_Summary_by_Pay_Code_today.csv", now - timedelta(hours=1))        # 08:00 today
    _touch(tmp_path, "Time_Summary_by_Pay_Code_midnight.csv", datetime(2026, 12, 10, 0, 0))  # first minute of today
    _touch(tmp_path, "Time_Summary_by_Pay_Code_yday.csv", datetime(2026, 12, 9, 22, 0))     # 11 h ago, yesterday
    rolling = downloads.find_matches(tmp_path, "Time_Summary_by_Pay_Code", max_age_days=1, now=now)
    today = downloads.find_matches(tmp_path, "Time_Summary_by_Pay_Code", max_age_days=1, now=now, today_only=True)
    assert len(rolling) == 3  # "1 day" = last 24 hours, so yesterday 22:00 is included
    assert [c.name for c in today] == ["Time_Summary_by_Pay_Code_today.csv", "Time_Summary_by_Pay_Code_midnight.csv"]
    # today_only ignores the day limit (even 0 = any age)
    assert len(downloads.find_matches(tmp_path, "Time_Summary_by_Pay_Code", max_age_days=0, now=now, today_only=True)) == 2


def test_today_only_setting_round_trip_and_old_settings_default_off(tmp_path):
    path = tmp_path / "settings.json"
    path.write_text('{"folder": "", "enabled": true, "max_age_days": 3}', encoding="utf-8")  # saved by the old version
    old = downloads.load_settings(path)
    assert old.today_only is False and old.max_age_days == 3
    old.today_only = True
    downloads.save_settings(old, path)
    assert downloads.load_settings(path).today_only is True
    assert downloads.age_limit_text(old) == " downloaded today"


# ---- 3. Excel parsed once, types kept ----

def _xlsx():
    return fx.xlsx_bytes(*fx.SCHEDULE_FULL)


def test_excel_is_parsed_once_and_each_read_gets_its_own_copy(monkeypatch):
    calls = []
    real = files._read_excel
    monkeypatch.setattr(files, "_read_excel", lambda *a: calls.append(1) or real(*a))
    upload = prepare_upload(MemoryUpload("s.xlsx", _xlsx()))
    first = read_raw(upload)
    first[3][0] = "CHANGED"
    second = read_raw(upload)
    read_table(upload, AUDITS["43_843"].expected_columns, AUDITS["43_843"].required_columns)
    assert len(calls) == 1
    assert second[3][0] != "CHANGED"  # the cached rows cannot be changed by a caller
    assert upload == MemoryUpload("s.xlsx", _xlsx())  # cache is not part of equality


def test_cached_excel_gives_identical_audit_results_and_workbook():
    from openpyxl import Workbook
    wb = Workbook()
    ws = wb.active
    ws.append(["EE ID", "Status", "Creation Date", "Time-off Request ID", "Hours"])
    ws.append([3001, "Submitted", datetime(2026, 10, 1), "T1", 7.5])  # real date and number cells
    ws.append([3002, "Pending", datetime(2026, 11, 20), "T2", 12])
    buf = io.BytesIO()
    wb.save(buf)
    audit = AUDITS["unprocessed_tors"]
    opts = {"cutoff_date": date(2026, 11, 1), "today": TODAY}
    fresh = process_audit(audit, MemoryUpload("t.xlsx", buf.getvalue()), audit_options=opts)
    converted = prepare_upload(MemoryUpload("t.xlsx", buf.getvalue()))
    process_audit(audit, converted, audit_options=opts)               # first use
    again = process_audit(audit, converted, audit_options=opts)       # reuses the parsed rows
    pd.testing.assert_frame_equal(fresh[0], again[0])
    assert isinstance(again[0].loc[0, "Creation Date"], datetime)    # types kept (not text, unlike a CSV)
    assert again[0].loc[0, "Hours"] == 7.5


def test_prepare_upload_leaves_corrupt_and_csv_files_alone():
    bad = prepare_upload(MemoryUpload("bad.xlsx", b"not a zip"))
    with pytest.raises(files.InputFileError):  # same error, reported where it always was
        read_raw(bad)
    csv = prepare_upload(MemoryUpload("a.csv", b"EE ID\n1\n"))
    assert csv._rows is None


# ---- 4. "Employee Number & Name" ----

@pytest.mark.parametrize("value, key", [
    ("123456 - SMITH,JOHN", "123456"), ("123456-SMITH,JOHN", "123456"), (" 012345 – DOE, JANE", "012345"),
    ("123456", "123456"), ("123456.0", "123456"), (12.0, "12"), (None, ""), ("123-4", "123-4"), ("-5", "-5"),
    ("SMITH,JOHN", "SMITH,JOHN"),
])
def test_employee_key_takes_id_before_the_name(value, key):
    assert employee_key(value) == key


def _combined(spec, id_column):
    header, rows = spec
    i = header.index(id_column)
    header = header[:i] + ["Employee Number & Name"] + header[i + 1:]
    rows = [r[:i] + [f"{employee_key(r[i])} - DOE,JANE" if employee_key(r[i]) else ""] + r[i + 1:] for r in rows]
    return header, rows


@pytest.mark.parametrize("key", ["43_843", "grtw_mismatch", "unprocessed_tors", "nba_oc_72", "casuals_loa"])
def test_built_in_audits_accept_employee_number_and_name(key):
    audit = AUDITS[key]
    spec = fx.SOURCES[audit.source_key]
    opts = {"cutoff_date": date(2026, 11, 1), "today": TODAY} if key == "unprocessed_tors" else {}
    normal = process_audit(audit, MemoryUpload("n.csv", fx.csv_bytes(*spec)), audit_options=opts)[0]
    combined = process_audit(audit, MemoryUpload("c.csv", fx.csv_bytes(*_combined(spec, audit.employee_id_column))),
                             audit_options=opts)[0]
    assert len(combined) == len(normal)
    assert list(combined[audit.employee_id_column].map(employee_key)) == list(normal[audit.employee_id_column].map(employee_key))
    assert list(combined["Audit Finding"]) == list(normal["Audit Finding"])
    assert combined["Employee Number & Name"].str.endswith(" - DOE,JANE").all()  # original column kept
    assert any("first digits of 'Employee Number & Name'" in n for n in combined.attrs["summary_messages"])


def test_real_id_column_wins_over_combined_column():
    header, rows = fx.SOURCES["tor_details_cpp"]
    frame = read_table(MemoryUpload("t.csv", fx.csv_bytes(header + ["Employee Number & Name"], [r + ["999 - X,Y"] for r in rows])),
                       AUDITS["unprocessed_tors"].expected_columns, AUDITS["unprocessed_tors"].required_columns)
    assert list(frame["EE ID"]) == [r[0] for r in rows] and "id_notes" not in frame.attrs


def test_portfolio_enrichment_matches_on_employee_number_and_name():
    sa = prepare_schedule_audit(MemoryUpload("sa.csv", fx.csv_bytes(*fx.SCHEDULE_AUDIT)))
    sp = prepare_supervisor_portfolio(MemoryUpload("sp.csv", fx.csv_bytes(*fx.SUPERVISOR)))
    plain = pd.DataFrame({"Employee Number": ["1001", "1003", "9999"], "Shift Date": ["01/10/2026 07:00", "03/10/2026", "01/10/2026"]})
    named = plain.rename(columns={"Employee Number": "Employee Number & Name"})
    named["Employee Number & Name"] = named["Employee Number & Name"] + " - SMITH,JOHN"
    a = add_location_portfolio(plain, "Employee Number", sa, sp, "Shift Date")
    b = add_location_portfolio(named, "Employee Number & Name", sa, sp, "Shift Date")
    cols = ["Portfolio Description", "Portfolio Email", "Coordinator Name", "Matched WFM Dept Path", "Portfolio Match Note"]
    pd.testing.assert_frame_equal(a[cols], b[cols])
    assert a["Portfolio Description"].ne("No Matched Portfolio").sum() == 2


def test_portfolio_only_auto_detects_employee_number_and_name():
    from audit_suite.common.text import best_column_match
    from audit_suite.config import EMPLOYEE_ID_ALIASES
    assert best_column_match(["Shift Date", "Employee Number & Name"], EMPLOYEE_ID_ALIASES) == "Employee Number & Name"
    assert best_column_match(["EE ID", "Employee Number & Name"], EMPLOYEE_ID_ALIASES) == "EE ID"


# ---- 5. Unprocessed TORs split files ----

def tor_result():
    return pd.DataFrame({
        "Audit Finding": ["f"] * 9,
        "EE ID": list("123456789"),
        "Status": ["Pending", "Pending", "Submitted", "Submitted", "Submitted", "Submitted", "Pending", "Submitted", "Submitted"],
        "Start Date": ["01/12/2026", "05/01/2099", "20/12/2026", "20/12/2026", "", "", "06/01/2099", "", ""],
        "Subtype Name": ["Vacation", "Vacation", "In Charge", "Vacation", "Vacation", "Vacation", "Preceptorship", "Vacation", "Sick"],
        "Portfolio Description": ["P1", "P1", "P1", "No Matched Portfolio", "Sustainment", "Unassigned", "P2", "", "P3"],
        "Portfolio Email": ["pc1@x.org", "pc1@x.org", "pc1@x.org", "", "sus@x.org", "mySchedulehelpline@fraserhealth.ca",
                            "pc2@x.org", "", "pc3@x.org"],
        "Coordinator Name": ["Coordinator 1 - Heather Whitworth"] * 4 + ["Sustainment Team", "Coordinator 1 - Heather Whitworth",
                             "Coordinator 2 - Patrice Fugah", "", "Coordinator 2 - Patrice Fugah"],
    })


def test_tor_split_partitions_rows_and_pc_file_equals_pc_email_attachment():
    frame = tor_result()
    split = split_unprocessed_tors(frame, TODAY)
    ids = {k: list(v["EE ID"]) for k, v in split.frames.items()}
    assert ids["pcs"] == ["1", "9"]
    assert ids["managers"] == ["3", "7"]                   # In Charge / Preceptorship, even future-dated (7)
    assert ids["sustainment"] == ["4", "5", "6", "8"]      # no portfolio, Sustainment, help-line only, blank
    # 2 = future-dated Pending, not In Charge: only in the full file
    assert sorted(sum(ids.values(), []) + ["2"]) == list("123456789")
    attachment = outlook_drafts.audit_email(AUDITS["unprocessed_tors"], frame, "pc", TODAY)[2]
    pd.testing.assert_frame_equal(split.frames["pcs"], attachment)
    assert any("1 Pending TOR(s) starting after 09 Dec 2026 are only in the full file" in n for n in split.notes)
    assert split.notes[0] == "Split files: PCs 2, Managers 2, Sustainment 4 row(s)."
    assert len(frame) == 9  # the full result is never changed


def test_tor_split_without_portfolio_makes_managers_only():
    frame = tor_result().drop(columns=["Portfolio Description", "Portfolio Email", "Coordinator Name"])
    split = split_unprocessed_tors(frame, TODAY)
    assert list(split.frames) == ["managers"] and len(split.frames["managers"]) == 2
    assert any("need PC Portfolio details" in n for n in split.notes)


def test_runner_adds_tor_split_files_and_zip_includes_them():
    frame = tor_result()
    audit = AUDITS["unprocessed_tors"]
    full = b"full-workbook"
    run = run_tool(audit.key, audit.name, lambda: (frame, full, "[SUS] Audit - Unprocessed TORs 2026-12-10.xlsx"), audit)
    assert run.status != "failed" and run.payload == full and run.findings == 9  # full file and counts unchanged
    # uses the real today; the future-dated rows start in 2099, so this never goes stale
    assert [(label, rows) for label, _n, _b, rows in run.extra_files] == [("PCs", 2), ("Managers", 2), ("Sustainment", 4)]
    names = [n for _l, n, _b, _r in run.extra_files]
    assert names[0].startswith("[SUS] Audit - Unprocessed TORs - PCs ") and names[0].endswith(".xlsx")
    with zipfile.ZipFile(io.BytesIO(all_results_zip([run], datetime(2026, 12, 10, 9)))) as zf:
        zipped = zf.namelist()
    assert "[SUS] Audit - Unprocessed TORs 2026-12-10.xlsx" in zipped and all(n in zipped for n in names)


def test_other_audits_get_no_split_files():
    audit = AUDITS["ot_swapped_lct"]
    run = run_tool(audit.key, audit.name, lambda: (tor_result(), b"x", "x.xlsx"), audit)
    assert run.extra_files == []


# ---- 1. Run notes collapsed ----

def test_run_notes_are_collapsed_after_a_run():
    pytest.importorskip("streamlit")
    from test_ui_apptest import _leave_cascade_app
    at = _leave_cascade_app()
    notes = [e for e in at.expander if e.label.startswith("Run notes")]
    assert notes and all(not e.proto.expanded for e in notes)
    labels = [b.label for b in at.get("download_button")]
    assert any(label.startswith("⬇ Managers") for label in labels)


# ---- Stage 15: no creation-date cutoff for Unprocessed TORs ----

def test_tor_created_today_is_flagged_and_old_cutoff_option_is_ignored():
    from audit_suite.audits.rules import TOR_FINDING, audit_unprocessed_tors
    frame = pd.DataFrame({"EE ID": ["1", "2", "3"], "Status": ["Submitted", "Approved", "En attente"],
                          "Creation Date": ["09/12/2026", "01/12/2026", "01/12/2026"]})
    result = audit_unprocessed_tors(frame, today=TODAY, cutoff_date=date(2026, 12, 6))  # old option: ignored
    assert list(result["EE ID"]) == ["3", "1"]                    # oldest first; Approved never flagged
    assert list(result["Days Since Creation"]) == [8, 0]
    assert set(result["Audit Finding"]) == {TOR_FINDING}


def test_tor_export_without_creation_date_still_runs():
    header, rows = fx.TOR_DETAILS
    i = header.index("Creation Date")
    spec = ([h for h in header if h != "Creation Date"], [r[:i] + r[i + 1:] for r in rows])
    result = process_audit(AUDITS["unprocessed_tors"], MemoryUpload("t.csv", fx.csv_bytes(*spec)))[0]
    assert list(result["EE ID"]) == ["3001", "3002", "3004"] and "Days Since Creation" not in result
    assert any("No Creation Date column" in n for n in result.attrs["summary_messages"])

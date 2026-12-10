"""File Fresh owner requests (Dec 2026): 500 MB limit, CSV hand-off to audits, row filters,
column arrange/rename tools. Before/after notes: PLAN.md Stage 16."""
import csv
import io
import types
from pathlib import Path

import pandas as pd
import pytest

import fixtures as fx
from golden_runner import frame_record, upload
from audit_suite.audits import AUDITS
from audit_suite.audits.runner import process_audit
from audit_suite.common.files import InputFileError, MemoryUpload, read_raw, validate_upload
from audit_suite.config import FILE_FRESH_MAX_UPLOAD_BYTES, MAX_UPLOAD_BYTES
from audit_suite.file_fresh import cleaning, handoff, table
from audit_suite.portfolio import prepare_schedule_audit, prepare_supervisor_portfolio

ROOT = Path(__file__).resolve().parents[1]


# ---- upload limits ----

def test_limits_file_fresh_500_mb_audits_and_hr_200_mb():
    assert MAX_UPLOAD_BYTES == 200 * 1024 * 1024 and FILE_FRESH_MAX_UPLOAD_BYTES == 500 * 1024 * 1024
    config = (ROOT / ".streamlit" / "config.toml").read_text()
    server_mb = int(next(line.split("=")[1] for line in config.splitlines() if line.strip().startswith("maxUploadSize")))
    assert server_mb * 1024 * 1024 >= FILE_FRESH_MAX_UPLOAD_BYTES  # the server must let File Fresh uploads through


def test_too_big_for_audits_points_to_file_fresh():
    with pytest.raises(InputFileError, match=r"exceeds the 0 MB limit\. Open File Fresh \(takes files up to 500 MB\)"):
        validate_upload("big.csv", b"x" * 11, max_bytes=10)


def test_file_fresh_own_limit_message_does_not_point_to_itself(monkeypatch):
    monkeypatch.setattr("audit_suite.common.files.FILE_FRESH_MAX_UPLOAD_BYTES", 10)
    with pytest.raises(InputFileError) as exc:
        validate_upload("big.csv", b"x" * 11, max_bytes=10)
    assert "File Fresh" not in str(exc.value)


# ---- hand-off to audits: CSV stays CSV ----

def _through_file_fresh(name: str, data: bytes, recipe=None):
    up = MemoryUpload(name, data)
    raw = table.read_head(up)
    header, _ = table.guess_header_row(raw)
    return cleaning.apply_recipe(table.read_table(up, None, header), recipe or cleaning.Recipe())[0]


@pytest.mark.parametrize("key", [k for k in AUDITS if k != "leave_cascade"])
def test_csv_handoff_gives_same_audit_results_as_direct_upload(key):
    audit = AUDITS[key]
    direct = upload(audit.source_key, fx.SOURCES[audit.source_key])
    # A recipe that changes nothing, so this checks the hand-off itself (trimming etc. change values on purpose).
    keep_as_is = cleaning.Recipe(trim_spaces=False, drop_blank_rows=False, drop_blank_columns=False, drop_repeated_headers=False)
    frame = _through_file_fresh(direct.name, direct.data, keep_as_is)
    cache: dict = {}
    sent = handoff.to_audit_slot(cache, audit.source_key, "x - Fresh.xlsx", frame, text_source=True)
    assert sent.name == "x - Fresh.csv" and cache[audit.source_key] is sent
    sched = prepare_schedule_audit(upload("sa", fx.SCHEDULE_AUDIT))
    sup = prepare_supervisor_portfolio(upload("sp", fx.SUPERVISOR))
    for args in ((None, None, {}, None),
                 (sched, sup, {}, {"id_column": audit.employee_id_column, "date_column": None, "allow_employee_fallback": True})):
        want = process_audit(audit, direct, *args)[0]
        got = process_audit(audit, sent, *args)[0]
        assert frame_record(got) == frame_record(want)


def test_csv_handoff_keeps_text_exactly_and_reads_back_the_same():
    frame = pd.DataFrame({"EE ID": ["001", "2"], "Hours": ["-3:00", "=-1:15"], "Note": ['say "hi", ok', None]})
    sent = handoff.as_upload("t.csv", frame, text_source=True)
    want = [["EE ID", "Hours", "Note"], ["001", "-3:00", 'say "hi", ok'], ["2", "=-1:15", ""]]
    assert read_raw(sent) == want  # rows attached: no second parse
    assert list(csv.reader(io.StringIO(sent.data.decode("utf-8")))) == want  # and the bytes say the same (no "'" prefix)


def test_excel_handoff_stays_xlsx_and_refuses_more_rows_than_excel_holds(monkeypatch):
    frame = pd.DataFrame({"EE ID": ["1", "2", "3"]})
    assert handoff.as_upload("t.csv", frame, text_source=False).name == "t.xlsx"
    monkeypatch.setattr(handoff, "EXCEL_MAX_DATA_ROWS", 2)
    with pytest.raises(ValueError, match="more than one Excel sheet holds"):
        handoff.as_upload("t.xlsx", frame, text_source=False)
    assert handoff.as_upload("t.xlsx", frame, text_source=True).name == "t.csv"  # CSV has no such limit


def test_hr_handoff_uses_csv_only_when_too_big_for_excel(monkeypatch):
    frame = pd.DataFrame({"EE ID": ["1", "2", "3"], "Name": ["A", "B", "C"]})
    state: dict = {}
    assert handoff.to_hr_working_file(state, "w.csv", frame).name == "w.xlsx"
    monkeypatch.setattr(handoff, "EXCEL_MAX_DATA_ROWS", 2)
    big = handoff.to_hr_working_file(state, "w.csv", frame)
    assert big.name == "w.csv" and state[handoff.HR_SESSION_KEY] is big
    from audit_suite.hr_toolbox import load
    assert list(load(big.stream())["Name"]) == ["A", "B", "C"]


# ---- row filters ----

FRAME = pd.DataFrame({"Status": ["Pending", " pending ", "Approved", None, "Cancelled", "Submitted"],
                      "Site": ["A", "B", "A", "B", "A", "C"], "Empty": [None] * 6})


def _run(*rules, **kw):
    return cleaning.apply_recipe(FRAME, cleaning.Recipe(row_filters=list(rules), **kw))


def test_keep_rows_any_of_ignores_case_and_spaces():
    out, report = _run({"column": "status", "action": "keep", "match": "any_of", "values": ["PENDING", "submitted"]})
    assert list(out["Status"]) == ["Pending", "pending", "Submitted"]
    assert report.rows_filtered == 3 and "3 row(s) removed by row filters" in report.lines()


def test_remove_rows_contains_and_blank_run_in_order():
    out, report = _run({"column": "Status", "action": "remove", "match": "blank"},
                       {"column": "Status", "action": "remove", "match": "contains", "values": ["pend", "CANC"]})
    assert list(out["Status"]) == ["Approved", "Submitted"] and report.rows_filtered == 4


def test_filter_on_column_removed_as_blank_still_applies():
    keep_blank, _ = _run({"column": "Empty", "action": "keep", "match": "blank"})
    assert len(keep_blank) == 6
    drop_blank, report = _run({"column": "Empty", "action": "remove", "match": "blank"})
    assert drop_blank.empty and report.rows_filtered == 6 and not report.missing_columns
    keep_value, _ = _run({"column": "Empty", "action": "keep", "match": "any_of", "values": ["x"]})
    assert keep_value.empty


def test_filter_on_missing_column_is_reported_not_applied():
    out, report = _run({"column": "Nope", "action": "keep", "match": "any_of", "values": ["x"]})
    assert len(out) == 6 and report.missing_columns == ["Nope"]


def test_filter_sees_values_after_find_and_replace_and_before_renames():
    out, _ = _run({"column": "Site", "action": "keep", "match": "any_of", "values": ["Site C"]},
                  replacements=[{"column": "Site", "find": "C", "replace": "Site C", "whole_cell": True}],
                  renames={"Site": "Location"})
    assert list(out["Location"]) == ["Site C"]


def test_filter_matches_numbers_and_dates_as_shown():
    frame = pd.DataFrame({"N": [7, 8, 7.0], "D": list(pd.to_datetime(["2026-12-10", "2026-12-11", "2026-12-10"]).to_pydatetime())},
                         dtype=object)  # File Fresh tables are object columns with Excel's cell types
    rule = {"column": "N", "action": "keep", "match": "any_of", "values": [cleaning.display_value(7)]}
    assert cleaning.display_value(7.0) == "7" and cleaning.display_value(7.5) == "7.5"
    assert len(cleaning.apply_row_filters(frame, [rule])[0]) == 2  # 7 and 7.0 both show (and match) as "7"
    rule = {"column": "D", "action": "keep", "match": "any_of", "values": [cleaning.display_value(frame["D"][0])]}
    assert len(cleaning.apply_row_filters(frame, [rule])[0]) == 2


def test_recipe_json_round_trip_and_old_recipes_still_load():
    rule = {"column": "Status", "action": "keep", "match": "any_of", "values": ["Pending"]}
    recipe = cleaning.Recipe(row_filters=[rule])
    assert cleaning.Recipe.from_json(recipe.to_json()).row_filters == [rule]
    old = '{"version": 1, "columns": ["A"], "renames": {}, "trim_spaces": true}'  # saved before row filters existed
    assert cleaning.Recipe.from_json(old).row_filters == []


def test_filter_label_reads_plainly():
    assert cleaning.filter_label({"column": "Status", "action": "keep", "match": "any_of", "values": ["A", "B"]}) == \
        "Keep only rows where **Status** is any of “A”, “B”"
    assert cleaning.filter_label({"column": "S", "action": "remove", "match": "blank", "values": []}) == "Remove rows where **S** is blank"


# ---- column arrange / rename tools (callbacks, with a stand-in session state) ----

@pytest.fixture
def page(monkeypatch):
    from audit_suite.ui import file_fresh_page
    fake = types.SimpleNamespace(session_state={"ff_recipe": cleaning.Recipe(), "k": ["C", "A", "B", "D"]})
    monkeypatch.setattr(file_fresh_page, "st", fake)
    return file_fresh_page, fake.session_state


def test_move_selected_to_top_and_bottom_keeps_their_order(page):
    ff, state = page
    ff._move("k", ["D", "A"], "top")
    assert state["k"] == ["A", "D", "C", "B"]
    ff._move("k", ["A", "C"], "bottom")
    assert state["k"] == ["D", "B", "A", "C"]


def test_sort_and_reset_to_file_order(page):
    ff, state = page
    ff._sort_keep("k", ["A", "B", "C", "D", "E"], "az")
    assert state["k"] == ["A", "B", "C", "D"]
    ff._sort_keep("k", [], "za")
    assert state["k"] == ["D", "C", "B", "A"]
    ff._sort_keep("k", ["B", "D", "A", "C"], "file")
    assert state["k"] == ["B", "D", "A", "C"]


def test_bulk_find_replace_in_names(page):
    ff, state = page
    state["ff_recipe"].renames = {"Employee Name": "Employee Full Name", "Other": "Gone?"}
    state.update(ff_rn_find="employee ", ff_rn_repl="EE ")
    ff._find_replace_names(["Employee ID", "Employee Name", "Hours"])
    assert state["ff_recipe"].renames == {"Employee ID": "EE ID", "Employee Name": "EE Full Name", "Other": "Gone?"}
    assert state["ff_rn_msg"] == ("success", "Renamed 2 column(s).") and state["ff_rn_ver"] == 1


def test_paste_names_needs_one_line_per_column(page):
    ff, state = page
    state["ff_rn_paste"] = "First\nSecond"
    ff._paste_names(["A", "B", "C"])
    assert state["ff_rn_msg"][0] == "error" and state["ff_recipe"].renames == {}
    state["ff_rn_paste"] = "First\n\nC\n"  # blank line = keep the name; same name = no rename
    ff._paste_names(["A", "B", "C"])
    assert state["ff_recipe"].renames == {"A": "First"}
    ff._clear_renames(["A"])
    assert state["ff_recipe"].renames == {}


# ---- the page itself (AppTest) ----

def _ui_app(stage):
    from test_file_fresh_ui import CSV_A, _app
    return _app({"a.csv": CSV_A}, stage)


def test_clean_stage_adds_a_row_filter_with_live_counts():
    pytest.importorskip("streamlit")
    at = _ui_app(4)
    assert not at.exception
    at.selectbox(key="ff_rf_column").set_value("Name").run()
    values = next(m for m in at.multiselect if m.label == "Values")
    assert set(values.options) == {"Ann", "Bo", "bo"}  # from the preview, most common first
    values.set_value(["Ann"]).run()
    assert any("would keep 1 of 3 row(s)" in c.value for c in at.caption)
    next(b for b in at.button if b.label == "Add filter").click().run()
    assert not at.exception
    assert at.session_state["ff_recipe"].row_filters == [{"column": "Name", "action": "keep", "match": "any_of", "values": ["Ann"]}]
    assert {m.label: m.value for m in at.metric}["Rows out"] == "1"
    assert any("Row filters (1 active)" in e.label for e in at.expander)


def test_clean_stage_refuses_an_empty_value_filter():
    pytest.importorskip("streamlit")
    at = _ui_app(4)
    next(b for b in at.button if b.label == "Add filter").click().run()
    assert any("at least one value" in e.value for e in at.error)
    assert at.session_state["ff_recipe"].row_filters == []


def test_columns_stage_move_to_top_and_bulk_rename():
    pytest.importorskip("streamlit")
    at = _ui_app(3)
    assert not at.exception
    next(m for m in at.multiselect if m.label == "Select columns to move").set_value(["Hours"]).run()
    next(b for b in at.button if b.label == "⤒ Move to top").click().run()
    assert not at.exception
    assert at.session_state["ff_keep_a.csv_0"] == ["Hours", "EE ID", "Name"]
    assert at.session_state["ff_recipe"].columns == ["Hours", "EE ID", "Name"]
    at.text_area(key="ff_rn_paste").set_value("Hrs\nEmployee\nName").run()  # same name = no rename
    next(b for b in at.button if b.label == "Apply pasted names").click().run()
    assert not at.exception
    assert at.session_state["ff_recipe"].renames == {"Hours": "Hrs", "EE ID": "Employee"}

"""Downloads auto-find: prefix matching, newest pick, settings round trip, audits page wiring."""
import os
import time
from datetime import datetime, timedelta
from pathlib import Path

import pytest

from audit_suite import downloads

ROOT = Path(__file__).resolve().parents[1]


def _touch(folder: Path, name: str, minutes_ago: float = 0, data: bytes = b"EE ID,Available Balance,Accrual Code\n1,-2,VAC\n") -> Path:
    path = folder / name
    path.write_bytes(data)
    stamp = time.time() - minutes_ago * 60
    os.utime(path, (stamp, stamp))
    return path


@pytest.mark.parametrize("name, prefix", [
    ("Time_Summary_by_Pay_Code_20261204114121.csv", "Time_Summary_by_Pay_Code"),
    ("Time_Summary_by_Pay_Code_20261204114121 (1).csv", "time summary by pay code"),
    ("Accrual_Details__Negative_Balance_20261204113346.csv", "Accrual Details - Negative Balance"),
])
def test_matches_prefix_ignores_case_spacing_and_punctuation(name, prefix):
    assert downloads.matches_prefix(name, prefix)


def test_prefix_does_not_cross_match_other_exports():
    assert not downloads.matches_prefix("Schedule_Summary__By_Paycode_20261204112521.csv", "Schedule_Summary__Full")
    assert not downloads.matches_prefix("anything.csv", "")


def test_suggest_prefix_strips_timestamp_and_copy_number():
    assert downloads.suggest_prefix("Time_Summary_by_Pay_Code_20261204114121 (1).csv") == "Time_Summary_by_Pay_Code"
    assert downloads.suggest_prefix("Audit__Schedule__by_Employee_20261204111026.csv") == "Audit__Schedule__by_Employee"
    assert downloads.suggest_prefix("Report.xlsx") == "Report"


def test_find_matches_newest_first_and_filters(tmp_path):
    _touch(tmp_path, "Time_Summary_by_Pay_Code_20261204112350.csv", minutes_ago=20)
    _touch(tmp_path, "Time_Summary_by_Pay_Code_20261204114121.csv", minutes_ago=2)
    _touch(tmp_path, "Time_Summary_by_Pay_Code_old.csv", minutes_ago=60 * 24 * 30)  # too old
    _touch(tmp_path, "Time_Summary_by_Pay_Code_x.csv.crdownload")                  # unfinished download
    _touch(tmp_path, "~$Time_Summary_by_Pay_Code.xlsx")                            # Excel lock file
    _touch(tmp_path, "Time_Summary_by_Pay_Code_empty.csv", data=b"")
    _touch(tmp_path, "Time_Summary_by_Pay_Code_notes.pdf")
    (tmp_path / "Time_Summary_by_Pay_Code_dir.csv").mkdir()
    found = downloads.find_matches(tmp_path, "Time_Summary_by_Pay_Code", max_age_days=7)
    assert [c.name for c in found] == ["Time_Summary_by_Pay_Code_20261204114121.csv", "Time_Summary_by_Pay_Code_20261204112350.csv"]
    assert len(downloads.find_matches(tmp_path, "Time_Summary_by_Pay_Code", max_age_days=0)) == 3


def test_find_matches_missing_folder_is_empty(tmp_path):
    assert downloads.find_matches(tmp_path / "nope", "x") == []


def test_settings_round_trip_and_defaults(tmp_path):
    path = tmp_path / "s" / "settings.json"
    settings = downloads.load_settings(path)
    assert settings.prefix_for("accrual_negative_cpp") == "Accrual_Details__Negative_Balance"
    settings.prefixes["supervisor_portfolio"] = "Supervisor-Portfolio"
    settings.max_age_days = 3
    downloads.save_settings(settings, path)
    again = downloads.load_settings(path)
    assert again.prefix_for("supervisor_portfolio") == "Supervisor-Portfolio" and again.max_age_days == 3
    assert again.prefix_for("schedule_audit") == "Audit__Schedule__by_Employee"  # defaults kept
    path.write_text("{broken", encoding="utf-8")
    assert downloads.load_settings(path).enabled is True


def test_describe_age():
    now = datetime(2026, 12, 4, 15, 0)
    assert downloads.describe_age(datetime(2026, 12, 4, 11, 43), now) == "today 11:43 AM"
    assert downloads.describe_age(now - timedelta(days=1), now) == "yesterday 3:00 PM"
    assert downloads.describe_age(datetime(2026, 12, 1, 9, 5), now) == "Dec 1 9:05 AM"


def test_every_myschedule_audit_source_has_a_default_prefix():
    from audit_suite.audits.registry import AUDITS
    for audit in AUDITS.values():
        assert downloads.DEFAULT_PREFIXES.get(audit.source_key), audit.source_key


# ---- audits page wiring ----

pytest.importorskip("streamlit")
from streamlit.testing.v1 import AppTest  # noqa: E402

PAGE = """
import sys
sys.path.insert(0, {root!r})
import streamlit as st
from audit_suite.ui import audits_page
st.session_state.setdefault("workflow_stage", 2)
st.session_state.setdefault("chosen_audits", {audits!r})
st.session_state.setdefault("chosen_portfolio_only", False)
audits_page.page()
"""


def _page(audits):
    return AppTest.from_string(PAGE.format(root=str(ROOT), audits=audits), default_timeout=60)


def test_audit_upload_auto_picks_newest_download(_isolated_downloads):
    _touch(_isolated_downloads, "Accrual_Details__Negative_Balance_20261204100000.csv", minutes_ago=90)
    _touch(_isolated_downloads, "Accrual_Details__Negative_Balance_20261204113346.csv", minutes_ago=5)
    at = _page(["negative_accrual"]).run()
    assert not at.exception
    assert any("Ready · Accrual_Details__Negative_Balance_20261204113346.csv (auto-picked" in s.value for s in at.success)
    assert at.session_state["upload_cache"]["accrual_negative_cpp"].name.endswith("113346.csv")


def test_audit_upload_user_can_pick_older_download(_isolated_downloads):
    _touch(_isolated_downloads, "Accrual_Details__Negative_Balance_20261204100000.csv", minutes_ago=90)
    _touch(_isolated_downloads, "Accrual_Details__Negative_Balance_20261204113346.csv", minutes_ago=5)
    at = _page(["negative_accrual"]).run()
    box = next(s for s in at.selectbox if s.label == "From Downloads")
    box.select(box.options[1]).run()
    assert at.session_state["upload_cache"]["accrual_negative_cpp"].name.endswith("100000.csv")
    at.run()  # stays on the hand-picked file
    assert at.session_state["upload_cache"]["accrual_negative_cpp"].name.endswith("100000.csv")


def test_shared_prefix_slots_get_different_files(_isolated_downloads):
    _touch(_isolated_downloads, "Time_Summary_by_Pay_Code_20261204112350.csv", minutes_ago=20)
    _touch(_isolated_downloads, "Time_Summary_by_Pay_Code_20261204114121.csv", minutes_ago=2)
    at = _page(["casuals_loa", "nba_oc_72"]).run()
    assert not at.exception
    cache = at.session_state["upload_cache"]
    names = {cache["time_summary_current_pay_period"].name, cache["time_summary_calendar_month"].name}
    assert len(names) == 2
    assert any("same file name start" in w.value for w in at.warning)


def test_no_match_explains_and_page_still_works(_isolated_downloads):
    at = _page(["negative_accrual"]).run()
    assert not at.exception
    assert any("No 'Accrual_Details__Negative_Balance…' file" in c.value for c in at.caption)

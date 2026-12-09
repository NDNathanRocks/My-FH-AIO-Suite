"""Leave cascade speed-up (same results), open TOR statuses (EN/FR)."""
import random
import sys
import time
from datetime import date
from pathlib import Path

import pandas as pd
import pytest

from audit_suite.audits import rules
from audit_suite.audits.leave_cascade import audit_leave_cascade

sys.path.insert(0, str(Path(__file__).parent / "reference"))
from leave_cascade_v1 import audit_leave_cascade as reference_leave_cascade  # noqa: E402


def _cascade_data(n_emp, seed=7, durations=("7:30", "3:45", "11:15")):
    rnd = random.Random(seed)
    sched, ts = [], []
    for e in range(n_emp):
        ee = rnd.choice([str(100000 + e), f"00{100000 + e}", 100000 + e])  # id formats employee_key must unify
        for d in range(1, 15):
            pc = rnd.choice(["CTO Leave", "STO Leave", "OTO Leave", "sto leave", "Regular Shift", "LOA Unpaid", "Vacation"])
            sched.append([ee, f"L{e}", f"F{e}", f"{d:02d}/11/2026", rnd.choice(durations), pc])
        for pc in ["96.1-NCO CTO", "98.1-NCO STO", "96.2-nco oto", "105.1-LOA Unpaid", "1.1-Regular", "110.1-LOA Paid"]:
            ts.append([ee, rnd.choice(["", "Regular"]), rnd.choice(["", "BCNU", "HSA"]),
                       rnd.choice(["0:00", "7:30", "3:45", "22:30", ""]), pc])
    schedule = pd.DataFrame(sched, columns=["EE ID", "Last Name", "First Name", "Start Date", "Duration (Hrs)", "Pay Code Name"])
    time_summary = pd.DataFrame(ts, columns=["EE ID", "Worker Type", "Labour Agreement",
                                             "Actual Total Hrs (Include Corrections)", "Pay Code Name"])
    return schedule, time_summary


@pytest.mark.parametrize("seed", [1, 2, 3])
def test_leave_cascade_matches_previous_version(seed):
    schedule, ts = _cascade_data(120, seed)
    new, old = audit_leave_cascade(schedule, ts), reference_leave_cascade(schedule, ts)
    assert len(new) > 50
    pd.testing.assert_frame_equal(new, old)
    assert new.attrs["summary_messages"] == old.attrs["summary_messages"]


def test_leave_cascade_is_fast_on_large_exports():
    schedule, ts = _cascade_data(4000)  # ~56k schedule rows, 24k time summary rows
    start = time.perf_counter()
    result = audit_leave_cascade(schedule, ts)
    assert time.perf_counter() - start < 60
    assert len(result) > 1000


def test_leave_cascade_blank_duration_no_longer_crashes():
    schedule, ts = _cascade_data(60, 5, durations=("7:30", "", "bad"))
    # The old version stopped the whole audit with "cannot convert float NaN to integer".
    result = audit_leave_cascade(schedule, ts)
    assert len(result) and "counted as 0:00" in result.attrs["summary_messages"][0]


@pytest.mark.parametrize("status, flagged", [
    ("Submitted", True), ("Pending", True), ("Soumis", True), ("En attente", True), ("en  attente ", True),
    ("Suspended", True), ("Supprimé", True), ("SUPPRIME", True),
    ("Refused", False), ("Refusé", False), ("Approved", False), ("", False), (None, False),
])
def test_unprocessed_tor_statuses(status, flagged):
    frame = pd.DataFrame({"EE ID": ["1"], "Status": [status], "Creation Date": ["01/10/2026"], "Time-off Request ID": ["T"]})
    result = rules.audit_unprocessed_tors(frame, cutoff_date=date(2026, 10, 10), today=date(2026, 10, 20))
    assert len(result) == int(flagged)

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
    ("Suspended", True), ("Suspendu", True), ("SUSPENDU", True), ("Supprimé", False), ("Supprime", False),
    ("Refused", False), ("Refusé", False), ("Approved", False), ("", False), (None, False),
])
def test_unprocessed_tor_statuses(status, flagged):
    frame = pd.DataFrame({"EE ID": ["1"], "Status": [status], "Creation Date": ["01/10/2026"], "Time-off Request ID": ["T"]})
    result = rules.audit_unprocessed_tors(frame, cutoff_date=date(2026, 10, 10), today=date(2026, 10, 20))
    assert len(result) == int(flagged)


# ─────────────── "Coordinators and Leaders" recipients ───────────────

from audit_suite import outlook_drafts as od  # noqa: E402
from audit_suite.config import HELP_EMAIL  # noqa: E402

ALWAYS_LEADERS = ["jessica.bonnici@fraserhealth.ca", "leisa.goddard@fraserhealth.ca", "Zai.Sachedina@fraserhealth.ca",
                  "rachelle.tambeau@fraserhealth.ca", "Corina.Vogt@fraserhealth.ca"]


def _audit_rows():
    return pd.DataFrame({
        "EE ID": ["1", "2", "3", "4", "5", "6", "7"],
        "Coordinator Name": ["Coordinator 1 - Heather Whitworth", "Coordinator 5 - Ekjot Mahli", "Coordinator 7 & 8 - Jennifer Hill",
                             "Sustainment Team", "", "Coordinator 2 - Patrice Fugah", "Coordinator 6 - Rashika Nand"],
        "Portfolio Description": ["P1", "P5", "P7", "PS", "PB", "No Matched Portfolio", "P6"],
        "Portfolio Email": ["pc1@x.org", "pc5@x.org", "pc7@x.org", "pcs@x.org", "pcb@x.org", "", f"pc6@x.org; {HELP_EMAIL}"],
    })


def test_coordinators_and_leaders_mode():
    to, cc, rows = od.email_details(_audit_rows(), "coordinators")
    assert to == ["Heather.Whitworth@fraserhealth.ca", "ekjot.malhi@fraserhealth.ca", "jennifer.hill1@fraserhealth.ca",
                  "Rashika.Nand@fraserhealth.ca"]
    assert cc[0] == HELP_EMAIL
    assert set(cc[1:]) == {"Nathan.Tiessen@fraserhealth.ca", "chris.spurr@fraserhealth.ca", "Nikki.Piecha@fraserhealth.ca",
                           "Andrew.Mochrie@fraserhealth.ca", *ALWAYS_LEADERS}
    assert list(rows["EE ID"]) == ["1", "2", "3", "7"]  # no Sustainment, blank or no-portfolio rows


def test_leader_copied_only_when_their_coordinator_has_rows():
    frame = _audit_rows().iloc[[0]]  # Heather Whitworth only
    _, cc, _ = od.email_details(frame, "coordinators")
    assert "Nathan.Tiessen@fraserhealth.ca" in cc and "chris.spurr@fraserhealth.ca" not in cc
    assert all(email in cc for email in ALWAYS_LEADERS)


def test_pc_mode_unchanged():
    to, cc, rows = od.email_details(_audit_rows(), "pc")
    assert to == ["pc1@x.org", "pc5@x.org", "pc7@x.org", "pc6@x.org"]
    assert "Nathan.Tiessen@fraserhealth.ca" not in cc
    assert list(rows["EE ID"]) == ["1", "2", "3", "7"]


def test_leave_employee_draft_cc_follows_mode():
    rows = _audit_rows().iloc[[0, 3]].assign(**{"Leave Type": "CTO", "Start Date": "01/12/2026", "_estimated_minutes": 60,
                                                 "First Name": "A", "Last Name": "B"})
    assert od.leave_employee_email(rows, "pc")[2] == ["pc1@x.org", "pcs@x.org"]
    cc = od.leave_employee_email(rows, "coordinators")[2]
    assert cc[:2] == ["Heather.Whitworth@fraserhealth.ca", "Nathan.Tiessen@fraserhealth.ca"]

"""The refactored package must reproduce the legacy audit_app.py findings.

``golden/audit_legacy.json`` was produced from the pre-refactor single-file
app (commit 5d09770) with ``golden_runner.run_all``. The only intended
difference is that workbooks no longer contain an 'Audit Summary' sheet.
"""
import json
from pathlib import Path
from types import SimpleNamespace

import golden_runner as g

from audit_suite.audits import AUDITS
from audit_suite.audits.leave_cascade import audit_leave_cascade
from audit_suite.audits.runner import process_audit, process_portfolio_only
from audit_suite.common.files import locate_table, read_raw, require_columns
from audit_suite.common.text import employee_key, safe_filename, time_to_minutes
from audit_suite.outlook_drafts import email_details
from audit_suite.portfolio import add_location_portfolio, prepare_schedule_audit, prepare_supervisor_portfolio

GOLDEN = json.loads((Path(__file__).parent / "golden" / "audit_legacy.json").read_text())

ADAPTER = SimpleNamespace(
    AUDITS=AUDITS, process_audit=process_audit, process_portfolio_only=process_portfolio_only,
    read_raw=read_raw, locate_table=locate_table, require_columns=require_columns,
    read_schedule_audit=prepare_schedule_audit, read_supervisor_portfolio=prepare_supervisor_portfolio,
    email_details=email_details, audit_leave_cascade=audit_leave_cascade,
    add_location_portfolio=add_location_portfolio, employee_key=employee_key,
    time_to_minutes=time_to_minutes, safe_filename=safe_filename)


def _strip_new_notes(case: dict) -> dict:
    return case


def test_same_case_keys():
    assert set(g.run_all(ADAPTER)) == set(GOLDEN)


# Intentional change (owner, Dec 2026, PLAN Stage 15): Unprocessed TORs no longer has a creation-date cutoff.
# The legacy golden (cutoff 10 Oct 2026) flagged 3001 and 3004; now 3002 (Pending, created 20 Oct) is flagged
# too, listed last (oldest first), and the finding text no longer names a date. Everything else must match.
OLD_TOR_FINDING = "Unprocessed TOR created before 10 Oct 2026"
NEW_TOR_ROW_ID = "3002"


def _check_tor_without_cutoff(key, rows_got, rows_expected, id_index):
    from audit_suite.audits.rules import TOR_FINDING
    header = []
    if rows_expected and rows_expected[0] and rows_expected[0][0] == "Audit Finding":  # sheet rows carry a header
        header, rows_expected, rows_got = [rows_expected[0]], rows_expected[1:], rows_got[1:]
    old = [[TOR_FINDING if v == OLD_TOR_FINDING else v for v in row] for row in rows_expected]
    assert [r for r in rows_got if r[id_index] != NEW_TOR_ROW_ID] == old, key
    assert [r[id_index] for r in rows_got][-1] == NEW_TOR_ROW_ID and len(rows_got) == len(old) + 1, key
    return header


def test_findings_identical_to_legacy():
    current = json.loads(g.dumps(g.run_all(ADAPTER)))
    for key, expected in GOLDEN.items():
        got = current[key]
        if key.startswith("unprocessed_tors|") and "frame" in expected:
            id_index = expected["frame"]["columns"].index("EE ID")
            assert got["frame"]["columns"] == expected["frame"]["columns"], key
            _check_tor_without_cutoff(key, got["frame"]["rows"], expected["frame"]["rows"], id_index)
            if "sheet" in expected:
                sheet_id = expected["sheet"]["rows"][0].index("EE ID")
                assert got["sheet"]["rows"][0] == expected["sheet"]["rows"][0], key
                _check_tor_without_cutoff(key, got["sheet"]["rows"], expected["sheet"]["rows"], sheet_id)
                assert got["sheet"]["rows"][-1][1] == "14", key  # Days Since Creation: 3 Nov - 20 Oct
            continue  # portfolio summary counts include the extra row; the row values are checked above
        if isinstance(expected, dict) and "sheet" in expected:
            assert expected["sheet"]["sheets"] == ["Audit Results", "Audit Summary"]
            assert got["sheet"]["sheets"] == ["Audit Results"], key  # intentional change
            assert got["sheet"]["rows"] == expected["sheet"]["rows"], key
            assert got["sheet"]["title"] == expected["sheet"]["title"], key
            expected = {k: v for k, v in expected.items() if k != "sheet"}
            got = {k: v for k, v in got.items() if k != "sheet"}
        assert got == expected, key

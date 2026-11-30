"""File Fresh Streamlit flow via AppTest (uploads are seeded into session state)."""
from pathlib import Path

import pytest

pytest.importorskip("streamlit")
from streamlit.testing.v1 import AppTest  # noqa: E402

from audit_suite.common.files import MemoryUpload  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
SCRIPT = """
import sys
sys.path.insert(0, {root!r})
import streamlit as st
from audit_suite.ui import file_fresh_page
st.session_state.setdefault("_pages", {{}})
file_fresh_page.page()
"""

CSV_A = b"Weekly Report,,\nRun by,HR,\n,,\nEE ID,Name,Hours\n1,  Ann ,7\n,,\n2,Bo,8\n2,bo,8\n"
CSV_B = b"Report,,\n,,\nEE ID,Name,Hours\n3,Cy,6\n"


def _app(files: dict[str, bytes], stage: int):
    at = AppTest.from_string(SCRIPT.format(root=str(ROOT)), default_timeout=60)
    at.session_state["ff_uploads"] = {n: MemoryUpload(n, d) for n, d in files.items()}
    at.session_state["ff_files"] = {n: {"sheet": "CSV Data", "confirmed": False, "completed": False} for n in files}
    at.session_state["ff_stage"] = stage
    return at.run()


def _texts(at):
    return " ".join([m.value for m in at.markdown] + [c.value for c in at.caption] + [s.value for s in at.success] + [w.value for w in at.warning])


def test_empty_page_prompts_for_upload():
    at = AppTest.from_string(SCRIPT.format(root=str(ROOT)), default_timeout=60).run()
    assert not at.exception and any("Upload a file" in i.value for i in at.info)


def test_confirm_stage_highlights_guessed_header():
    at = _app({"a.csv": CSV_A}, 2)
    assert not at.exception
    assert any("starts at row 4" in s.value for s in at.success)
    assert at.number_input[0].value == 4


def test_changing_header_row_updates_preview_and_confirms():
    at = _app({"a.csv": CSV_A}, 2)
    at.number_input[0].set_value(1).run()
    assert not at.exception
    assert at.session_state["ff_files"]["a.csv"]["confirmed"] is True
    assert "Weekly Report" in _texts(at)


def test_clean_stage_reports_and_suggests():
    at = _app({"a.csv": CSV_A}, 4)
    assert not at.exception
    metrics = {m.label: m.value for m in at.metric}
    assert metrics["Rows in"] == "4" and metrics["Rows out"] == "3"
    assert "extra spaces" in _texts(at) and "blank row" in _texts(at)
    next(c for c in at.checkbox if c.label == "Remove duplicate rows").check().run()
    assert {m.label: m.value for m in at.metric}["Rows out"] == "2"


def test_columns_stage_untouched_keeps_every_column():
    at = _app({"a.csv": CSV_A}, 3)
    assert not at.exception
    assert at.session_state["ff_recipe"].columns is None  # untouched = keep everything


def test_export_stage_offers_download_and_quick_combine():
    at = _app({"a.csv": CSV_A, "b.csv": CSV_B}, 5)
    assert not at.exception
    labels = [d.proto.label for d in at.get("download_button")]
    assert "Download" in labels and "Download all (ZIP)" in labels
    assert any("Combined - Fresh.xlsx" in l for l in labels)


def test_export_stage_explains_when_files_cannot_combine():
    at = _app({"a.csv": CSV_A, "b.csv": b"X,Y\n1,2\n"}, 5)
    assert not at.exception
    assert any("can't be merged" in i.value for i in at.info)


HANDOFF_SCRIPT = """
import sys
sys.path.insert(0, {root!r})
import pandas as pd
import streamlit as st
from audit_suite.audits.registry import AUDITS
from audit_suite.file_fresh import handoff
from audit_suite.ui import audits_page, file_fresh_page
audit = AUDITS["negative_accrual"]
if "done" not in st.session_state:
    st.session_state["done"] = True
    target = next(t for t in handoff.audit_targets() if t.slot == audit.source_key)
    file_fresh_page._hand_to_audits(target, "Neg - Fresh.xlsx", pd.DataFrame({{c: ["1"] for c in audit.required_columns}}), [])
audits_page.page()
"""


def test_handoff_to_audit_lands_on_upload_step_with_file_ready():
    at = AppTest.from_string(HANDOFF_SCRIPT.format(root=str(ROOT)), default_timeout=60).run()
    assert not at.exception
    assert at.session_state["workflow_stage"] == 2
    assert at.session_state["chosen_audits"] == ["negative_accrual"]
    assert any("Ready · Neg - Fresh.xlsx" in s.value for s in at.success)


def test_handoff_to_audit_slot_names_file_xlsx():
    from audit_suite.audits.registry import AUDITS
    from audit_suite.file_fresh import handoff
    import pandas as pd
    audit = AUDITS["negative_accrual"]
    cache: dict = {}
    handoff.to_audit_slot(cache, audit.source_key, "x.csv", pd.DataFrame({c: ["1"] for c in audit.required_columns}))
    assert cache[audit.source_key].name == "x.xlsx"


def test_hr_page_uses_handed_off_working_file():
    import pandas as pd
    from audit_suite.file_fresh import handoff
    script = """
import sys
sys.path.insert(0, %r)
import pandas as pd
import streamlit as st
from audit_suite.file_fresh import handoff
from audit_suite.ui import hr_page
if "done" not in st.session_state:
    st.session_state["done"] = True
    handoff.to_hr_working_file(st.session_state, "w.csv", pd.DataFrame({"EE ID": ["1"], "Name": ["A"]}))
hr_page.page()
""" % str(ROOT)
    at = AppTest.from_string(script, default_timeout=60).run()
    assert not at.exception
    assert any("Using the cleaned file from File Fresh: w.xlsx" in i.value for i in at.info)

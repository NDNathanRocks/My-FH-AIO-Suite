"""Production hardening (Dec 2026): memory guards, one heavy job at a time, ZIP-bomb check,
streamed Excel writing, faster audit workbook styling. Before/after: PLAN.md Stage 17."""
import datetime as dt
import io
import threading
import time
import zipfile

import numpy as np
import openpyxl
import pandas as pd
import pytest

from audit_suite.common import excel, resources
from audit_suite.common.files import InputFileError, MemoryUpload, read_raw, validate_upload
from audit_suite.common.resources import ResourceLimitError

GB = resources.GB


# ---- memory check ----

def test_memory_check_refuses_with_a_plain_message_and_passes_when_it_fits():
    status = (4 * GB, 16 * GB)  # 4 GB free; reserve = max(1 GB, 1.6 GB) -> 2.4 GB usable
    resources.ensure_memory(2 * GB, "Small job", status)
    with pytest.raises(ResourceLimitError) as exc:
        resources.ensure_memory(3 * GB, "Reading big.csv", status)
    text = str(exc.value)
    assert text.startswith("Reading big.csv needs about 3.0 GB") and "2.4 GB can be used safely" in text
    assert "Nothing was changed" in text and "File Fresh" in text
    assert isinstance(exc.value, InputFileError)  # every page already shows these as messages


def test_memory_check_never_blocks_when_memory_cannot_be_read(monkeypatch):
    monkeypatch.setattr(resources, "memory_status", lambda: None)
    resources.ensure_memory(10 ** 15, "Anything")


def test_memory_status_reads_this_machine():
    available, total = resources.memory_status()
    assert 0 < available <= total


def test_estimates_follow_the_measured_factors():
    assert resources.estimate_read_bytes("a.csv", b"x" * 1000) == 10_000
    assert resources.estimate_read_bytes("a.csv", b"x" * 1000, full_run=True) == 16_000
    assert resources.estimate_read_bytes("a.xls", b"x" * 1000) == 10_000
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/worksheets/sheet1.xml", "a" * 5000)
    assert resources.estimate_read_bytes("a.xlsx", buf.getvalue()) == 15_000


def _tight_memory(monkeypatch, free=2 * GB):
    monkeypatch.setattr(resources, "memory_status", lambda: (free, 8 * GB))


def test_audit_read_is_refused_before_parsing(monkeypatch):
    _tight_memory(monkeypatch)
    monkeypatch.setattr(resources, "CSV_RUN_FACTOR", 10 ** 9)  # pretend the file is huge
    with pytest.raises(ResourceLimitError):
        read_raw(MemoryUpload("tor.csv", b"EE ID,Status\n1,Pending\n"))


def test_already_parsed_upload_needs_no_new_check(monkeypatch):
    up = MemoryUpload("tor.csv", b"EE ID,Status\n1,Pending\n")
    up.remember_rows([["EE ID", "Status"], ["1", "Pending"]])
    _tight_memory(monkeypatch, free=0)
    assert read_raw(up)[1] == ["1", "Pending"]


def test_file_fresh_full_read_and_hr_load_are_guarded(monkeypatch):
    from audit_suite.file_fresh import table
    from audit_suite.hr_toolbox import load
    _tight_memory(monkeypatch)
    monkeypatch.setattr(resources, "CSV_READ_FACTOR", 10 ** 9)
    monkeypatch.setattr(resources, "CSV_RUN_FACTOR", 10 ** 9)
    up = MemoryUpload("a.csv", b"A,B\n1,2\n")
    assert table.read_head(up)[1] == ["1", "2"]  # previews stay available
    with pytest.raises(ResourceLimitError):
        table.read_table(up, None, 0)
    with pytest.raises(ResourceLimitError):
        load(up.stream())


# ---- ZIP bombs / oversized workbooks ----

def _zip(size: int) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        z.writestr("xl/worksheets/sheet1.xml", b"\0" * size)
    return buf.getvalue()


def test_zip_bomb_workbook_is_refused_at_upload():
    with pytest.raises(ResourceLimitError, match="may be damaged"):
        validate_upload("bomb.xlsx", _zip(20 * 1024 * 1024))  # ~1000x packing


def test_oversized_workbook_is_refused_at_upload(monkeypatch):
    monkeypatch.setattr(resources, "MAX_UNPACKED_WORKBOOK", 1000)
    with pytest.raises(ResourceLimitError, match="unpacks to"):
        validate_upload("big.xlsx", _zip(5000))


def test_real_workbooks_and_non_zip_files_pass_the_archive_check():
    wb = openpyxl.Workbook()
    wb.active.append(["EE ID", "Status"])
    buf = io.BytesIO()
    wb.save(buf)
    assert validate_upload("ok.xlsx", buf.getvalue()).name == "ok.xlsx"
    assert validate_upload("ok.csv", b"A\n1\n").name == "ok.csv"
    assert validate_upload("broken.xlsx", b"not a zip").name == "broken.xlsx"  # reader reports it later, as before


# ---- one heavy job at a time ----

def test_heavy_jobs_run_one_at_a_time_and_a_waiting_one_gives_up_with_a_message():
    started, release, errors = threading.Event(), threading.Event(), []

    def first():
        with resources.heavy_job("First"):
            started.set()
            release.wait(5)

    t = threading.Thread(target=first)
    t.start()
    started.wait(5)
    try:
        with pytest.raises(ResourceLimitError, match="another large file is still being processed"):
            with resources.heavy_job("Second", wait=0.2):
                errors.append("ran")
    finally:
        release.set()
        t.join(5)
    assert not errors
    with resources.heavy_job("Third", wait=1):  # free again
        pass


def test_heavy_job_is_reentrant_in_one_thread_and_released_on_error():
    with resources.heavy_job("Outer", wait=0.2):
        with resources.heavy_job("Inner", wait=0.2):
            pass
    with pytest.raises(RuntimeError):
        with resources.heavy_job("Fails", wait=0.2):
            raise RuntimeError("boom")
    with resources.heavy_job("After failure", wait=0.2):
        pass


# ---- Excel writing ----

def _sample_frame(rows=40):
    base = pd.DataFrame({
        "Text": ["x", "=1+1", None, "7", "@a", "-3:00"] * (rows // 6 + 1),
        "Num": [1, 2.5, np.nan, 4, 0, -1.25] * (rows // 6 + 1),
        "When": [dt.datetime(2026, 1, 2, 3, 4), dt.date(2026, 1, 2), pd.NaT, pd.Timestamp("2026-01-05"), None, dt.datetime(2026, 12, 10)] * (rows // 6 + 1),
        "Flag": [True, False, None, 1, np.True_, "no"] * (rows // 6 + 1),
        "Long header name for width": ["a" * 70, "b", "c", "d", "e", "f"] * (rows // 6 + 1),
    }).head(rows)
    base["When"] = base["When"].astype(object)
    return base


def _cells(data: bytes):
    wb = openpyxl.load_workbook(io.BytesIO(data))
    out = {}
    for ws in wb.worksheets:
        out[ws.title] = {
            "cells": [[(c.value, c.data_type if c.value is not None else None, c.number_format if c.value is not None else None)
                       for c in row] for row in ws.iter_rows()],
            "header": [(c.font.b, c.font.color.rgb, c.fill.fgColor.rgb, c.border.left.style, c.border.bottom.style,
                        c.alignment.horizontal, c.alignment.vertical) for c in ws[1]],
            "freeze": ws.freeze_panes, "filter": ws.auto_filter.ref,
            "widths": {k: v.width for k, v in ws.column_dimensions.items() if k <= "Z"},
        }
    return out


def test_streamed_workbook_matches_the_normal_writer():
    sheets = {"Data": _sample_frame(), "Second": pd.DataFrame({"A": ["1", "2"], "B": [3, 4]})}
    normal = excel.styled_sheets_bytes(sheets, stream_above=10 ** 9)
    streamed = excel.styled_sheets_bytes(sheets, stream_above=0)
    assert _cells(streamed) == _cells(normal)
    ws = openpyxl.load_workbook(io.BytesIO(streamed))["Data"]
    assert ws["A3"].value == "=1+1" and ws["A3"].data_type == "s"  # never a live formula


def test_big_sheets_are_streamed_and_too_many_rows_are_refused(monkeypatch):
    calls = []
    real = excel._streamed_sheets_bytes
    monkeypatch.setattr(excel, "_streamed_sheets_bytes", lambda *a: calls.append(1) or real(*a))
    excel.styled_sheets_bytes({"S": pd.DataFrame({"A": range(10), "B": range(10)})}, stream_above=5)
    assert calls == [1]
    monkeypatch.setattr(excel, "EXCEL_MAX_ROWS", 5)
    with pytest.raises(ValueError, match="one Excel sheet holds at most 4"):
        excel.styled_sheets_bytes({"S": pd.DataFrame({"A": range(5)})})
    with pytest.raises(ValueError, match="Use CSV"):
        excel.audit_workbook_bytes(pd.DataFrame({"A": range(1)}), "Audit", "src.csv")


def test_audit_workbook_styles_unchanged_after_speed_up():
    frame = pd.DataFrame({
        "Audit Finding": ["Hours Match", "Hours Mismatched", "x", None] * 3,
        "EE ID": ["1", "2", "=3", "4"] * 3,
        "When": [dt.datetime(2026, 1, 1), "text", None, dt.date(2026, 2, 2)] * 3,
        "Long text column": ["a" * 40, "b", "c", 1.5] * 3,
        "_hidden": [1, 2, 3, 4] * 3,
    })
    ws = openpyxl.load_workbook(io.BytesIO(excel.audit_workbook_bytes(frame, "Name", "src.csv")))["Audit Results"]
    assert [c.value for c in ws[5]] == ["Audit Finding", "EE ID", "When", "Long text column"]
    for row in range(6, 18):
        finding = ws.cell(row, 1)
        hours_match = finding.value == "Hours Match"
        assert finding.fill.fgColor.rgb == ("00E2F0D9" if hours_match else "00FCE4D6")
        assert finding.font.color.rgb == ("00375623" if hours_match else "009C0006")
        for col in range(1, 5):
            cell = ws.cell(row, col)
            assert cell.border.bottom.style == "thin" and cell.border.bottom.color.rgb == "00D9E1F2"
            assert cell.alignment.vertical == "top" and bool(cell.alignment.wrap_text) == (col == 4)
            if col > 1:
                assert cell.fill.fgColor.rgb in (None, "00000000")  # only the finding column is coloured
    when = [ws.cell(r, 3) for r in range(6, 18)]
    assert {c.number_format for c in when if isinstance(c.value, dt.datetime)} <= {"YYYY-MM-DD HH:MM:SS", "YYYY-MM-DD"}
    assert {c.number_format for c in when if isinstance(c.value, str)} == {"General"}  # a date format never leaks to text
    assert ws["B8"].value == "'=3"


def test_audit_workbook_memory_is_checked(monkeypatch):
    monkeypatch.setattr(resources, "memory_status", lambda: (1 * GB, 8 * GB))
    with pytest.raises(ResourceLimitError, match="Building the audit workbook"):
        excel.audit_workbook_bytes(pd.DataFrame({"A": range(10)}), "Audit", "src.csv")


def test_file_fresh_xlsx_export_of_a_big_table_uses_flat_memory():
    from audit_suite.file_fresh import export
    frame = pd.DataFrame({f"C{i}": [f"value {j}" for j in range(20_000)] for i in range(12)})  # 240k cells -> streamed
    started = time.perf_counter()
    data = export.to_xlsx(frame)
    assert time.perf_counter() - started < 60
    ws = openpyxl.load_workbook(io.BytesIO(data), read_only=True)["Cleaned Data"]
    rows = list(ws.iter_rows(values_only=True))
    assert len(rows) == 20_001 and rows[1][0] == "value 0" and rows[-1][-1] == "value 19999"


# ---- page-level barriers ----

def test_refused_file_fresh_download_is_explained_on_the_page(monkeypatch):
    from audit_suite.ui import file_fresh_page as ff

    def refuse():
        raise ResourceLimitError("needs about 9.0 GB")
    build = ff._guarded("Exporting big.csv", refuse)
    with pytest.raises(ResourceLimitError):
        build()
    assert ff._REFUSALS.pop("") == "Exporting big.csv stopped: needs about 9.0 GB"
    assert ff._guarded("Exporting ok.csv", lambda: b"data")() == b"data" and "" not in ff._REFUSALS


APP_SCRIPT = """
import sys
sys.path.insert(0, {root!r})
import streamlit as st
from audit_suite.common.files import MemoryUpload
from audit_suite.ui import hr_page
calls = st.session_state.setdefault("calls", [])
real_load = getattr(hr_page, "_real_load", hr_page.load)
hr_page._real_load = real_load  # wrap the real reader once, not once per page run
def counting_load(stream, sheet=None):
    calls.append(sheet)
    return real_load(stream, sheet)
hr_page.load = counting_load
up = st.session_state.setdefault("up", MemoryUpload("w.csv", b"EE ID,Name\\n1,A\\n"))
_, frame = hr_page._open(up, "Sheet", "sheet_key")
st.write(f"rows={{len(frame)}}")
if st.button("drop"):
    hr_page._forget_other_files([])
"""


@pytest.fixture
def restore_hr_load():
    from audit_suite.ui import hr_page
    original = hr_page.load
    yield
    hr_page.load = original
    hr_page.__dict__.pop("_real_load", None)


def test_hr_reads_each_file_once_and_forgets_removed_files(restore_hr_load):
    from pathlib import Path
    from streamlit.testing.v1 import AppTest
    at = AppTest.from_string(APP_SCRIPT.format(root=str(Path(__file__).resolve().parents[1])), default_timeout=60).run()
    assert not at.exception and "rows=1" in at.markdown[0].value
    at.run()
    at.run()
    assert at.session_state["calls"] == ["CSV Data"]  # three page runs, one read
    at.button[0].click().run()  # forgets it at the end of this run ...
    at.run()                    # ... so the next run reads it again
    assert at.session_state["calls"] == ["CSV Data", "CSV Data"]


def test_remove_all_files_also_empties_the_upload_box():
    from pathlib import Path
    from streamlit.testing.v1 import AppTest
    script = """
import sys
sys.path.insert(0, %r)
import streamlit as st
from audit_suite.ui import file_fresh_page
st.session_state.setdefault("_pages", {})
file_fresh_page.page()
""" % str(Path(__file__).resolve().parents[1])
    at = AppTest.from_string(script, default_timeout=60)
    at.session_state["ff_uploads"] = {"a.csv": MemoryUpload("a.csv", b"A,B\n1,2\n")}
    at.session_state["ff_files"] = {"a.csv": {"sheet": "CSV Data", "confirmed": False, "completed": False}}
    at.run()
    assert not at.exception
    next(b for b in at.button if b.label == "Remove all files").click().run()
    assert not at.exception and at.session_state["ff_upload_gen"] == 1  # new upload box key: its files are gone
    assert "ff_uploads" not in at.session_state or not at.session_state["ff_uploads"]


def test_memory_status_works_without_psutil(monkeypatch):
    import sys
    monkeypatch.setitem(sys.modules, "psutil", None)  # import fails -> OS fallback
    available, total = resources.memory_status()
    assert 0 < available <= total


def test_screen_tables_are_capped_but_small_ones_are_untouched(monkeypatch):
    from audit_suite.ui import common
    shown = []
    monkeypatch.setattr(common.st, "caption", shown.append)
    monkeypatch.setattr(common, "SCREEN_ROWS", 3)
    small = pd.DataFrame({"A": range(3)})
    assert common.screen_rows(small) is small and not shown
    big = common.screen_rows(pd.DataFrame({"A": range(10)}), "findings")
    assert len(big) == 3 and shown == ["Showing the first 3 of 10 findings. The download has all of them."]

"""Home-tab run log: buffer logic everywhere; the real Tk console when a display is available."""
import importlib
import os
import sys
import types
from datetime import datetime

import pytest

from exporter_core.log_buffer import LogBuffer, classify, display_text


def test_classify_and_prefix():
    assert classify("ERROR", "x") == "ERROR" and classify("critical", "x") == "ERROR"
    assert classify("WARNING", "x") == "WARNING"
    assert classify("INFO", "EXPORTED | a.msg") == "SUCCESS" and classify("INFO", "scan") == "INFO"
    assert display_text("2026-12-07 10:00:00 | INFO | Scanning Inbox | more") == "Scanning Inbox | more"


def test_buffer_filters_counts_and_copy_text():
    buf = LogBuffer()
    now = datetime(2026, 12, 7, 9, 5, 1)
    for level, msg in (("INFO", "start"), ("WARNING", "slow"), ("ERROR", "boom"), ("INFO", "EXPORTED a")):
        buf.add(level, msg, now)
    assert [l.text for l in buf.visible("Warnings and errors")] == ["slow", "boom"]
    assert [l.text for l in buf.visible("Errors only")] == ["boom"]
    assert buf.summary().startswith("1 error(s) · 1 warning(s) · 1 exported")
    assert buf.as_text("Errors only") == "09:05:01  ERROR    boom"
    buf.clear()
    assert buf.visible("All messages") == [] and buf.counts["ERROR"] == 0


def test_buffer_is_bounded_and_says_so():
    buf = LogBuffer(max_lines=3)
    for i in range(5):
        buf.add("INFO", f"m{i}")
    assert [l.text for l in buf.lines] == ["m2", "m3", "m4"]
    assert "2 line(s) trimmed" in buf.summary()


def _real_tk():
    try:
        import tkinter
        if not hasattr(tkinter, "TkVersion"):
            return None
        root = tkinter.Tk()
        root.destroy()
        return tkinter
    except Exception:
        return None


@pytest.fixture
def app(tmp_path, monkeypatch):
    if _real_tk() is None:
        pytest.skip("needs Tk and a display")
    monkeypatch.setitem(sys.modules, "pythoncom", types.SimpleNamespace())
    mod = importlib.import_module("inbox_email_exporter_v1_5_2")
    for name, value in {"HERE": tmp_path, "CONFIG_PATH": tmp_path / "config.json", "DB_PATH": tmp_path / "outlook_export.db",
                        "LOG_DIR": tmp_path / "logs", "BACKUP_DIR": tmp_path / "backup"}.items():
        monkeypatch.setattr(mod, name, value)
    window = mod.App()
    window.update()
    yield window
    window.destroy()


def _feed(app, n=300):
    for i in range(n):
        level = "ERROR" if i == 40 else "WARNING" if i == 200 else "INFO"
        app.append_log(level, f"2026 | {level} | line {i}")
    app.update()


def test_console_has_scrollbar_and_follows_latest(app):
    scrollbars = [w for w in app.console.master.winfo_children() if w.winfo_class() == "TScrollbar"]
    assert scrollbars, "console needs a vertical scrollbar"
    _feed(app)
    assert app.console_at_bottom() and app.follow_log.get()
    assert "1 error(s) · 1 warning(s)" in app.log_summary.cget("text")


def test_scrolling_up_mid_run_is_not_pulled_back_down(app):
    _feed(app)
    app.console.yview_moveto(0.1)
    app.sync_follow()  # what a wheel/drag event triggers
    top = app.console.yview()[0]
    _feed(app, 50)  # more lines arrive while the user is reading
    assert not app.follow_log.get()
    assert abs(app.console.yview()[0] - top) < 0.05
    app.console.yview_moveto(1.0)
    app.sync_follow()
    assert app.follow_log.get()


def test_filter_next_error_and_copy(app):
    _feed(app)
    app.log_filter.set("Errors only")
    app.redraw_console()
    assert app.console.get("1.0", "end").strip().endswith("line 40")
    app.log_filter.set("All messages")
    app.redraw_console()
    app.jump_to("ERROR")
    app.update()
    focus = app.console.tag_ranges("FOCUS")
    assert focus and "line 40" in app.console.get(focus[0], focus[1])
    app.copy_log()
    assert "ERROR    line 40" in app.clipboard_get()

"""Regression tests for the "multiple instances" and "Only new RFPs" fixes.

Excel COM cannot run here, so COM objects and child processes are faked. The real
behaviour still needs one check on the Windows PC (see README "Validating on Windows").
"""
import subprocess
import sys
import time
from pathlib import Path

import openpyxl
import pandas as pd
import pytest

from utils import app_utils as au

ROOT = Path(__file__).resolve().parents[1]
# Child processes have no conftest: stub the Windows-only COM modules there too.
COM_STUB = ("import sys, types\n"
            "for _n in ('win32com', 'win32com.client', 'pythoncom'):\n"
            "    sys.modules.setdefault(_n, types.ModuleType(_n))\n"
            "sys.modules['win32com'].client = sys.modules['win32com.client']\n")
HEADERS = [None, "Vendor ID", "Site", "Unit", "Invoice #", "Overall Invoice Bill Totals", "GST Subtotals",
           "Services Subtotal", "Travel/Accom Reimbursements", "RFP Prepared (Y/N)", "Merged (Y/N)"]


def tracker(path, rows, sheet="Goodwill"):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = sheet
    ws["A1"] = "tracker"
    ws.append([])
    ws.append(HEADERS)
    for r in rows:
        ws.append(r)
    wb.save(path)
    return str(path)


def data_row(i, rfp="N"):
    n = 4 + i
    return [None, "1", "RMH", "ICU", f"INV-{i}", f"=G{n}+H{n}", 5, 100, None, rfp, "N"]


# ─────────────────────────── recalc: never relaunch the app window ───────────────────────────

def test_recalc_command_from_source_runs_the_worker_script(monkeypatch):
    monkeypatch.delattr(sys, "frozen", raising=False)
    cmd = au._recalc_command("C:/t.xlsx", "Goodwill", False, [4, 7])
    assert cmd[0] == sys.executable and cmd[1].endswith("recalc_subprocess.py")
    assert cmd[2:] == ["--path", "C:/t.xlsx", "--sheet", "Goodwill", "--refresh-external", "0", "--rows", "4,7"]


def test_recalc_command_when_packaged_passes_worker_flag(monkeypatch):
    """The packaged exe used to be started with no flag, which opened a second app window."""
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    cmd = au._recalc_command("C:/t.xlsx")
    assert cmd[:2] == [sys.executable, au.RECALC_WORKER_FLAG]
    assert cmd[2:] == ["--path", "C:/t.xlsx", "--refresh-external", "1"]


def test_main_recalc_worker_flag_runs_only_the_recalc(tmp_path):
    """main.py --recalc-worker must exit before any Qt/window code runs."""
    probe = tmp_path / "probe.py"
    probe.write_text(
        COM_STUB +
        "import runpy, sys\n"
        f"sys.path.insert(0, {str(ROOT)!r})\n"
        "import utils.app_utils as au\n"
        "au._force_excel_recalc = lambda path, **kw: print('RECALC', path, kw['sheet_name'], kw['row_numbers'])\n"
        "sys.argv = ['main.py', '--recalc-worker', '--path', 'X.xlsx', '--sheet', 'S', '--rows', '4,5']\n"
        f"runpy.run_path({str(ROOT / 'main.py')!r}, run_name='__main__')\n"
    )
    res = subprocess.run([sys.executable, str(probe)], capture_output=True, text=True, timeout=60)
    assert res.returncode == 0, res.stderr
    assert "RECALC X.xlsx S [4, 5]" in res.stdout
    assert "PySide6" not in res.stderr


def test_worker_script_imports_from_source(tmp_path):
    """recalc_subprocess.py used to fail to import utils.app_utils, so every recalc fell back in-process."""
    res = subprocess.run([sys.executable, str(ROOT / "utils" / "recalc_subprocess.py"), "--help"],
                         capture_output=True, text=True, timeout=60)
    assert res.returncode == 0
    code = (COM_STUB + "import runpy\n"
            f"runpy.run_path({str(ROOT / 'utils' / 'recalc_subprocess.py')!r})\n"
            "from utils.app_utils import _force_excel_recalc\nprint('IMPORT_OK')\n")
    res = subprocess.run([sys.executable, "-c", code], capture_output=True, text=True, timeout=60, cwd=str(tmp_path))
    assert "IMPORT_OK" in res.stdout, res.stderr


def test_pid_from_output():
    assert au._pid_from_output("noise\nEXCEL_PID=1234\n") == 1234
    assert au._pid_from_output("EXCEL_PID=abc") is None
    assert au._pid_from_output(None) is None


class FakePopen:
    behaviour = "ok"
    calls = []

    def __init__(self, cmd, **kw):
        FakePopen.calls.append((cmd, kw))
        self.returncode = 0 if self.behaviour == "ok" else 1
        self.killed = False
        self._first = True

    def communicate(self, timeout=None):
        if self.behaviour == "timeout" and self._first:
            self._first = False
            raise subprocess.TimeoutExpired("cmd", timeout)
        return "EXCEL_PID=4321\n", "boom" if self.behaviour == "fail" else ""

    def kill(self):
        self.killed = True


@pytest.fixture
def fake_recalc(monkeypatch):
    FakePopen.calls = []
    in_process, killed = [], []
    monkeypatch.setattr(au.subprocess, "Popen", FakePopen)
    monkeypatch.setattr(au, "_force_excel_recalc", lambda *a, **k: in_process.append((a, k)))
    monkeypatch.setattr(au, "_kill_excel_pid", lambda pid, **k: killed.append(pid))
    return in_process, killed


def test_recalc_subprocess_success_has_no_fallback(fake_recalc):
    FakePopen.behaviour = "ok"
    in_process, killed = fake_recalc
    au.run_excel_recalc_subprocess("t.xlsx", "S", False, [4])
    assert in_process == [] and killed == []
    cmd, kw = FakePopen.calls[0]
    assert kw["creationflags"] == getattr(subprocess, "CREATE_NO_WINDOW", 0)


def test_recalc_subprocess_timeout_stops_worker_and_its_excel_without_retry(fake_recalc):
    FakePopen.behaviour = "timeout"
    in_process, killed = fake_recalc
    au.run_excel_recalc_subprocess("t.xlsx", timeout=1)
    assert in_process == []  # a hung Excel must not be retried inside the app
    assert killed == [4321]


def test_recalc_subprocess_failure_cleans_up_then_falls_back(fake_recalc):
    FakePopen.behaviour = "fail"
    in_process, killed = fake_recalc
    au.run_excel_recalc_subprocess("t.xlsx", "S", True, None)
    assert killed == [4321]
    assert in_process == [(("t.xlsx",), {"sheet_name": "S", "refresh_external": True, "row_numbers": None})]


class FakeExcel:
    def __init__(self, fail_open=False):
        self.Hwnd = 1
        self.quit_called = False
        self.fail_open = fail_open
        self.wb = FakeWorkbook()
        self.Workbooks = self

    def Open(self, path):
        if self.fail_open:
            raise RuntimeError("cannot open")
        return self.wb

    def Calculate(self):
        pass

    def CalculateUntilAsyncQueriesDone(self):
        pass

    def Quit(self):
        self.quit_called = True


class FakeWorkbook:
    def __init__(self):
        self.saved = self.closed = False

    def Save(self):
        self.saved = True

    def Close(self, SaveChanges=False):
        self.closed = True

    def RefreshAll(self):
        pass


@pytest.mark.parametrize("fail_open", [False, True])
def test_force_recalc_uses_private_excel_and_always_shuts_it_down(monkeypatch, fail_open):
    excel = FakeExcel(fail_open)
    used, killed, started = [], [], []
    monkeypatch.setattr(au.win32com.client, "DispatchEx", lambda prog: used.append(prog) or excel, raising=False)
    monkeypatch.setattr(au.win32com.client, "Dispatch", lambda prog: pytest.fail("must not attach to the user's Excel"), raising=False)
    monkeypatch.setattr(au, "_excel_pid", lambda e: 999)
    monkeypatch.setattr(au, "_kill_excel_pid", lambda pid, **k: killed.append(pid))
    if fail_open:
        with pytest.raises(RuntimeError):
            au._force_excel_recalc("t.xlsx", refresh_external=False, on_started=started.append)
    else:
        au._force_excel_recalc("t.xlsx", refresh_external=False, on_started=started.append)
        assert excel.wb.saved and excel.wb.closed
    assert used == ["Excel.Application"] and started == [999]
    assert excel.quit_called and killed == [999]


def test_kill_excel_pid_never_touches_other_programs(monkeypatch):
    class Proc:
        killed = False

        def __init__(self, pid):
            pass

        def name(self):
            return "notepad.exe"

        def wait(self, timeout=None):
            raise au.psutil.TimeoutExpired(timeout)

        def kill(self):
            Proc.killed = True

    monkeypatch.setattr(au.psutil, "Process", Proc)
    au._kill_excel_pid(123, wait_seconds=0)
    assert not Proc.killed
    au._kill_excel_pid(None)


# ─────────────────────────── "Only new RFPs": speed + same results ───────────────────────────

pytest.importorskip("PySide6")
from pages import generator_page as gen  # noqa: E402


def test_formula_cache_health_results(tmp_path):
    rows = [data_row(0, "N"), data_row(1, "Y"), data_row(2, "N")]
    path = tracker(tmp_path / "T.xlsx", rows)  # openpyxl writes formulas without cached values
    all_rows = gen._formula_cache_health(path, "Goodwill")
    only_new = gen._formula_cache_health(path, "Goodwill", only_new=True)
    assert all_rows["formula_cells"] == 3 and all_rows["missing_cached"] == 3
    assert only_new["formula_cells"] == 2 and only_new["missing_cached"] == 2
    assert [s["invoice"] for s in only_new["sample_missing"]] == ["INV-0", "INV-2"]
    assert only_new["sample_missing"][0] == {"row": "4", "invoice": "INV-0", "column": "Overall Invoice Bill Totals",
                                             "formula": "=G4+H4"}
    assert gen._formula_cache_health(path, "Missing")["formula_cells"] == 0


def test_formula_cache_health_is_fast_on_a_large_tracker(tmp_path):
    """Took ~200 s for 3,000 rows (each cell re-read the sheet); now a single pass."""
    path = tracker(tmp_path / "T.xlsx", [data_row(i, "Y" if i % 3 else "N") for i in range(3000)])
    start = time.perf_counter()
    res = gen._formula_cache_health(path, "Goodwill", only_new=True)
    assert time.perf_counter() - start < 20
    assert res["formula_cells"] == 1000


def test_tracker_update_and_preview_agree_on_large_tracker(tmp_path):
    rows = [data_row(i) for i in range(1500)] + [data_row(7)]  # duplicate INV-7: last row wins
    wanted = {"INV-3", "INV-7", "INV-1499", "NOPE"}
    path = tracker(tmp_path / "T.xlsx", rows)
    start = time.perf_counter()
    upd, total, missing, df = gen._update_tracker_rfp_prepared(path, "Goodwill", wanted, skip_update=True)
    assert time.perf_counter() - start < 20
    assert (upd, missing) == (3, ["NOPE"])
    assert sorted(df["Invoice #"]) == ["INV-1499", "INV-3", "INV-7"]
    assert openpyxl.load_workbook(path)["Goodwill"]["J4"].value == "N"  # preview writes nothing

    upd2, total2, missing2, df2 = gen._update_tracker_rfp_prepared(path, "Goodwill", wanted)
    assert (upd2, total2, missing2, df2) == (upd, total, missing, None)
    ws = openpyxl.load_workbook(path)["Goodwill"]
    marked = [r for r in range(4, ws.max_row + 1) if ws[f"J{r}"].value == "Y"]
    assert marked == [4 + 3, 4 + 1499, 4 + 1500]


def _merger():
    from pages.merger_page import MergerPage
    names = ["_update_tracker_merges", "_read_company_map", "_sheet_by_company", "_header_map_row3",
             "_norm_invoice_value", "_strict_invoice_key"]
    cls = type("M", (), {n: vars(MergerPage)[n] for n in names if n in vars(MergerPage)})
    cls._log = lambda self, msg: None
    return cls()


@pytest.mark.parametrize("skip", [True, False])
def test_merger_tracker_update_and_preview(tmp_path, skip):
    path = tracker(tmp_path / "T.xlsx", [data_row(i) for i in range(50)])
    csv = tmp_path / "c.csv"
    pd.DataFrame({"Payable To": ["Goodwill Inc"], "CompanyName": ["Goodwill"]}).to_csv(csv, index=False)
    recs = [{"Agency Name": "Goodwill Inc", "Invoice Number": n} for n in ("INV-2", "INV-40", "NOPE")]
    upd, missing, df = _merger()._update_tracker_merges(path, str(csv), recs, skip_update=skip)
    assert upd == 2 and [m["Invoice Number"] for m in missing] == ["NOPE"]
    ws = openpyxl.load_workbook(path)["Goodwill"]
    if skip:
        assert list(df["Invoice #"]) == ["INV-2", "INV-40"] and list(df["Site"]) == ["RMH", "RMH"]
        assert ws["K6"].value == "N"
    else:
        assert df is None and ws["K6"].value == "Y" and ws["K44"].value == "Y" and ws["K5"].value == "N"


# ─────────────────────────── one generation at a time ───────────────────────────

class FakeThread:
    def __init__(self, running):
        self.running = running
        self.calls = []

    def isRunning(self):
        return self.running

    def quit(self):
        self.calls.append("quit")

    def wait(self, ms):
        self.calls.append("wait")
        return True

    def deleteLater(self):
        self.calls.append("deleteLater")


def test_generate_refuses_while_a_run_is_in_progress(monkeypatch):
    page = type("P", (), {"_generation_running": gen.GeneratorPage._generation_running})()
    page._generation_thread = FakeThread(True)
    shown = []
    monkeypatch.setattr(gen.QMessageBox, "information", lambda *a: shown.append(a[1]))
    monkeypatch.setattr(gen, "new_run_id", lambda: pytest.fail("a second run must not start"))
    gen.GeneratorPage.generate(page)
    assert shown == ["Already running"]


def test_cleanup_releases_finished_thread_and_worker():
    page = type("P", (), {})()
    thread, worker = FakeThread(False), FakeThread(False)
    page._generation_thread, page._generation_worker = thread, worker
    gen.GeneratorPage._cleanup_generation_thread(page)
    assert page._generation_thread is None and page._generation_worker is None
    assert thread.calls == ["quit", "wait", "deleteLater"] and worker.calls == ["deleteLater"]
    page._generation_thread = None
    assert gen.GeneratorPage._generation_running(page) is False


# ─────────────────────────── all agencies: several sheets in one Excel session ───────────────────────────

def test_recalc_targets_go_to_worker_via_temp_file_and_are_cleaned_up(monkeypatch):
    import json
    seen = {}

    class P(FakePopen):
        behaviour = "ok"

        def __init__(self, cmd, **kw):
            super().__init__(cmd, **kw)
            path = cmd[cmd.index("--targets-file") + 1]
            with open(path, encoding="utf-8") as f:
                seen["targets"] = json.load(f)
            seen["path"] = path

    monkeypatch.setattr(au.subprocess, "Popen", P)
    au.run_excel_recalc_subprocess("t.xlsx", refresh_external=False, targets={"Goodwill": [4, 6], "Nurse Co": None})
    assert seen["targets"] == {"Goodwill": [4, 6], "Nurse Co": None}
    assert not Path(seen["path"]).exists()


def test_recalc_targets_fallback_in_process(monkeypatch):
    FakePopen.behaviour = "fail"
    got = []
    monkeypatch.setattr(au.subprocess, "Popen", FakePopen)
    monkeypatch.setattr(au, "_force_excel_recalc", lambda path, **kw: got.append(kw))
    monkeypatch.setattr(au, "_kill_excel_pid", lambda pid, **k: None)
    au.run_excel_recalc_subprocess("t.xlsx", refresh_external=False, targets={"S": [5]})
    assert got == [{"sheet_name": None, "refresh_external": False, "row_numbers": None, "targets": {"S": [5]}}]


def test_worker_script_reads_targets_file(tmp_path, monkeypatch):
    import json
    from utils import recalc_subprocess as rs
    got = []
    monkeypatch.setattr(au, "_force_excel_recalc", lambda path, **kw: got.append((path, kw.get("targets"))))
    f = tmp_path / "t.json"
    f.write_text(json.dumps({"A": [4], "B": None}))
    assert rs.main(["--path", "X.xlsx", "--targets-file", str(f)]) == 0
    assert got == [("X.xlsx", {"A": [4], "B": None})]


def test_force_recalc_targets_calculates_each_sheet_in_one_session(monkeypatch):
    excel = FakeExcel()
    sheets = {}

    class Sheet:
        def __init__(self, name):
            self.name, self.calls = name, []

        def Rows(self, spec):
            sheet = self
            return type("R", (), {"Calculate": lambda _self: sheet.calls.append(spec)})()

        def Calculate(self):
            self.calls.append("ALL")

    excel.wb.Worksheets = lambda name: sheets.setdefault(name, Sheet(name))
    opened = []
    monkeypatch.setattr(au.win32com.client, "DispatchEx", lambda prog: opened.append(prog) or excel, raising=False)
    monkeypatch.setattr(au, "_excel_pid", lambda e: None)
    monkeypatch.setattr(au.time, "sleep", lambda s: None)
    au._force_excel_recalc("t.xlsx", refresh_external=False, targets={"Goodwill": [4, 6], "Nurse Co": None})
    assert opened == ["Excel.Application"]
    assert sheets["Goodwill"].calls == ["4:4", "6:6"] and sheets["Nurse Co"].calls == ["ALL"]
    assert excel.wb.saved and excel.wb.closed and excel.quit_called

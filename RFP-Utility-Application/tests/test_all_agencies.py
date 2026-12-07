"""'Generate New RFPs – All Agencies' must give exactly what running each agency
one at a time with "Only new RFPs" gives (PDF names, PDF fields, tracker cells),
with one Excel session and one tracker save."""
import csv
import shutil
from pathlib import Path

import openpyxl
import pytest

pytest.importorskip("PySide6")
pymupdf = pytest.importorskip("pymupdf")
from pages import generator_page as gen  # noqa: E402

ROOT = Path(__file__).resolve().parents[1]
TEMPLATE = ROOT / "utils" / "RFP Template.pdf"
pytestmark = pytest.mark.skipif(not TEMPLATE.exists(), reason="template missing")

HEADERS = [None, "Vendor ID", "Site", "Unit", "Invoice #", "Date Invoice Due", "Overall Invoice Bill Totals",
           "GST Subtotals", "Services Subtotal", "Travel/Accom Reimbursements", "Agency Personnel Name",
           "Cost Centre", "Manager Name", "RFP Prepared (Y/N)", "Merged (Y/N)"]
PAYEE_COLS = ["CompanyName", "VendorID", "Payable To", "Street Address", "City", "Province", "Country", "Postal Code"]


def row(vid, inv, rfp="N", unit="ICU"):
    return [None, vid, "RMH", unit, inv, "2026-10-15", "$1,100.00", "50.00", "1,000.00", None,
            "Pat Example", "12345", "Dr Manager", rfp, "N"]


def build(tmp_path):
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    sheets = {
        "Summary": [row("111", "SUMMARY-1")],
        "Goodwill": [row("111", "G-1"), row("111", "G-2", rfp="Y"), row("111", "G-3", unit="ER")],
        "Select Med": [row("222", "S-1", rfp="Y")],                    # nothing new
        "Nurse Co": [row("333", "N-1"), row("333", "N/2")],
        "Shared": [row("444", "X-1")],                                 # two agencies, neither named "Shared"
    }
    for name, rows in sheets.items():
        ws = wb.create_sheet(name)
        ws["A1"] = f"{name} tracker"
        ws.append([])
        ws.append(HEADERS)
        for r in rows:
            ws.append(r)
    tracker = tmp_path / "Tracker.xlsx"
    wb.save(tracker)

    company_csv = tmp_path / "companies.csv"
    with open(company_csv, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        w.writerow(PAYEE_COLS)
        for name, vid in [("Goodwill", "111"), ("Select Med", "222"), ("Nurse Co", "333"),
                          ("Shared A", "444"), ("Shared B", "444"), ("Ghost Agency", "999"), ("No Vid", "")]:
            w.writerow([name, vid, f"{name} Inc.", "1 Test St", "Surrey", "BC", "Canada", "V0V 0V0"])
    return tracker, gen._read_payee_info(str(company_csv))


def pdfs(folder):
    out = {}
    for p in sorted(Path(folder).rglob("*.pdf")):
        doc = pymupdf.open(p)
        try:
            out[str(p.relative_to(folder))] = {w.field_name: w.field_value for pg in doc for w in (pg.widgets() or [])}
        finally:
            doc.close()
    return out


def cells(path):
    wb = openpyxl.load_workbook(path)
    return {(ws.title, c.coordinate): c.value for ws in wb for r in ws.iter_rows() for c in r}


def run_worker(worker):
    got = {}
    worker.finished.connect(lambda d: got.setdefault("done", d))
    worker.error.connect(lambda e: got.setdefault("error", e))
    worker.run()
    return got


@pytest.fixture
def recalc_calls(monkeypatch):
    calls = []
    monkeypatch.setattr(gen, "run_excel_recalc_subprocess", lambda path, **kw: calls.append(kw))
    monkeypatch.setattr(gen, "_force_excel_recalc", lambda path, **kw: calls.append(kw))
    return calls


def test_all_agencies_matches_one_at_a_time(tmp_path, recalc_calls, monkeypatch):
    tracker, payee = build(tmp_path)
    single_tracker = tmp_path / "single" / "Tracker.xlsx"
    single_tracker.parent.mkdir()
    shutil.copy2(tracker, single_tracker)

    # ── one at a time (existing flow: worker, then the page's tracker update)
    for agency in ("Goodwill", "Nurse Co"):
        res = run_worker(gen.GenerationWorker(str(single_tracker), str(TEMPLATE), agency, payee[agency]["VendorID"],
                                              payee[agency], str(tmp_path / "single_out" / agency), True, False, "t"))
        done = res["done"]
        gen._update_tracker_rfp_prepared(str(single_tracker), done["sheet"], done["generated_invoices"])
    single_recalcs = len(recalc_calls)
    recalc_calls.clear()

    # ── all at once
    saves = []
    real_save = gen.save_workbook_safe
    monkeypatch.setattr(gen, "save_workbook_safe", lambda wb, p: saves.append(p) or real_save(wb, p))
    res = run_worker(gen.AllAgenciesWorker(str(tracker), str(TEMPLATE), payee, str(tmp_path / "all_out"), False, "t"))
    assert "error" not in res
    done = res["done"]

    assert pdfs(tmp_path / "all_out") == pdfs(tmp_path / "single_out")
    assert sorted(pdfs(tmp_path / "all_out")) == [
        "Goodwill/Goodwill RFP G-1 - RMH ICU.pdf", "Goodwill/Goodwill RFP G-3 - RMH ER.pdf",
        "Nurse Co/Nurse Co RFP N-1 - RMH ICU.pdf", "Nurse Co/Nurse Co RFP N2 - RMH ICU.pdf"]
    assert cells(tracker) == cells(single_tracker)
    assert openpyxl.load_workbook(tracker)["Goodwill"]["N6"].value == "Y"

    # one Excel session for every sheet with new rows (vs one per agency), one tracker save
    assert single_recalcs == 2
    assert recalc_calls == [{"refresh_external": False, "targets": {"Goodwill": [4, 6], "Nurse Co": [4, 5]}}]
    assert saves == [str(tracker)]

    status = {r["agency"]: (r["status"], r.get("count")) for r in done["results"]}
    assert status == {"Goodwill": ("generated", 2), "Nurse Co": ("generated", 2), "Select Med": ("no_new", None),
                      "Shared A": ("skipped", None), "Shared B": ("skipped", None),
                      "Ghost Agency": ("skipped", None), "No Vid": ("skipped", None)}
    assert done["generated_total"] == 4 and done["tracker_error"] is None
    html = gen._all_agencies_summary_html(done, skip_update=False)
    assert "4 RFP(s)" in html and "Shares sheet &#x27;Shared&#x27;" in html and "2/2 set to Y" in html
    assert not list(Path(gen.tempfile.gettempdir()).glob("*.~gen_recalc.xlsx"))


def test_all_agencies_skip_tracker_update_writes_previews_only(tmp_path, recalc_calls):
    tracker, payee = build(tmp_path)
    before = cells(tracker)
    done = run_worker(gen.AllAgenciesWorker(str(tracker), str(TEMPLATE), payee, str(tmp_path / "out"), True, "t"))["done"]
    assert cells(tracker) == before
    previews = sorted(p.name for p in (tmp_path / "out").rglob("Tracker_Update_Preview_*.xlsx"))
    assert previews == ["Tracker_Update_Preview_Goodwill.xlsx", "Tracker_Update_Preview_Nurse Co.xlsx"]
    assert "would be set to Y" in gen._all_agencies_summary_html(done, skip_update=True)


def test_nothing_new_anywhere_skips_excel(tmp_path, recalc_calls):
    tracker, payee = build(tmp_path)
    wb = openpyxl.load_workbook(tracker)
    for ws in wb:
        for r in range(4, ws.max_row + 1):
            ws[f"N{r}"] = "Y"
    wb.save(tracker)
    done = run_worker(gen.AllAgenciesWorker(str(tracker), str(TEMPLATE), payee, str(tmp_path / "out"), False, "t"))["done"]
    assert recalc_calls == [] and done["generated_total"] == 0
    assert not (tmp_path / "out").exists()


def test_one_agency_failing_does_not_stop_the_others(tmp_path, recalc_calls, monkeypatch):
    tracker, payee = build(tmp_path)
    real = gen.process_csv_and_fill_pdfs

    def flaky(csv_path, tmpl, out, company, *a, **k):
        if company == "Goodwill":
            raise ValueError("bad row")
        return real(csv_path, tmpl, out, company, *a, **k)

    monkeypatch.setattr(gen, "process_csv_and_fill_pdfs", flaky)
    done = run_worker(gen.AllAgenciesWorker(str(tracker), str(TEMPLATE), payee, str(tmp_path / "out"), False, "t"))["done"]
    status = {r["agency"]: r["status"] for r in done["results"]}
    assert status["Goodwill"] == "error" and status["Nurse Co"] == "generated"
    ws = openpyxl.load_workbook(tracker)
    assert ws["Goodwill"]["N4"].value == "N" and ws["Nurse Co"]["N4"].value == "Y"


def test_escalates_only_sheets_still_missing_values(tmp_path, monkeypatch):
    tracker, payee = build(tmp_path)
    calls = []
    monkeypatch.setattr(gen, "run_excel_recalc_subprocess", lambda path, **kw: calls.append(kw))
    health = iter([{"Goodwill": {"missing_cached": 0}, "Nurse Co": {"missing_cached": 2}},
                   {"Nurse Co": {"missing_cached": 1}}])
    monkeypatch.setattr(gen, "_formula_cache_health_many", lambda *a, **k: next(health))
    run_worker(gen.AllAgenciesWorker(str(tracker), str(TEMPLATE), payee, str(tmp_path / "out"), True, "t"))
    assert calls == [{"refresh_external": False, "targets": {"Goodwill": [4, 6], "Nurse Co": [4, 5]}},
                     {"refresh_external": False, "targets": {"Nurse Co": None}},
                     {"refresh_external": True}]


def test_vendor_sheet_map_matches_single_lookup(tmp_path):
    tracker, payee = build(tmp_path)
    agencies = {a: r["VendorID"] for a, r in payee.items() if r["VendorID"]}
    mapped = gen._map_vendor_sheets(str(tracker), agencies)
    for agency, vid in agencies.items():
        assert mapped[agency] == gen._find_vendor_sheet(str(tracker), vid, preferred_sheet=agency), agency


def test_pick_agencies_for_shared_sheets():
    chosen, skipped = gen._pick_agencies_for_sheets({"Goodwill": "Goodwill", "Goodwill West": "Goodwill",
                                                     "A": "Shared", "B": "Shared", "Solo": "Solo Sheet", "None": None})
    assert chosen == {"Goodwill": "Goodwill", "Solo": "Solo Sheet"}
    assert set(skipped) == {"Goodwill West", "A", "B"}


def test_page_layout_all_agencies_is_main_and_single_is_advanced(tmp_path, monkeypatch):
    from PySide6.QtWidgets import QApplication
    app = QApplication.instance() or QApplication([])
    tracker, payee = build(tmp_path)
    page = gen.GeneratorPage(type("C", (), {"show_home": lambda self: None})())
    page.payee_info, page.template, page.company_csv = payee, str(TEMPLATE), str(tracker)
    page._check_ready()
    assert page.btn_generate_all.isEnabled()
    assert page.advanced_box.isHidden() and page.chk_only_new.isChecked()
    page.btn_advanced.setChecked(True)
    assert not page.advanced_box.isHidden()
    page._set_controls_enabled(False)
    assert not page.btn_generate_all.isEnabled()
    page.deleteLater()
    app.processEvents()

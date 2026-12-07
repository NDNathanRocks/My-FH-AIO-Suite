"""File Fresh core logic: header detection, cleaning recipe, combine, export, handoff."""
import io
import zipfile
from datetime import datetime

import pandas as pd
import pytest

from audit_suite.common.files import InputFileError, MemoryUpload
from audit_suite.file_fresh import cleaning, combine, export, handoff, table

MESSY = [
    ["Pay Period Report", None, None, None],
    ["Generated 2026-01-05", None, None, None],
    [None, None, None, None],
    ["EE ID", "Name", "Hours", "Shift Date"],
    ["1001", "  Ann   Lee ", 7.5, "2026-01-01"],
    [None, None, None, None],
    ["1002", "Bo Chan", 8, "2026-01-02"],
    ["EE ID", "Name", "Hours", "Shift Date"],  # repeated header (page break)
    ["1002", "bo chan", 8, "2026-01-02"],  # duplicate of row above (case/space)
    ["1003", "Cy Dunn", 6, "n/a"],
]


def test_guess_header_skips_title_rows():
    row, confidence = table.guess_header_row(MESSY)
    assert row == 3 and confidence == "high"


def test_guess_header_plain_file_is_row_zero():
    raw = [["A", "B"], ["1", "2"], ["3", "4"], ["5", "6"]]
    assert table.guess_header_row(raw) == (0, "high")


def test_guess_header_all_numbers_is_low_confidence():
    assert table.guess_header_row([[1, 2], [3, 4]])[1] == "low"
    assert table.guess_header_row([])[1] == "low"


def test_build_table_keeps_headerless_data_column_and_renames_repeats():
    raw = [["A", "A", None], ["1", "2", "x"], ["3", "4", None]]
    frame = table.build_table(raw, 0)
    assert list(frame.columns) == ["A", "A (2)", "Column 3"]
    assert frame.attrs["duplicate_headers"] == ["A"]
    assert frame.loc[0, "Column 3"] == "x"


def test_build_table_rejects_row_out_of_range():
    with pytest.raises(InputFileError):
        table.build_table([["A"]], 5)


def test_recipe_cleans_messy_table_and_reports():
    frame = table.build_table(MESSY, 3)
    out, rep = cleaning.apply_recipe(frame, cleaning.Recipe(drop_duplicates=True))
    assert list(out["EE ID"]) == ["1001", "1002", "1003"]
    assert out.loc[0, "Name"] == "Ann Lee"
    assert (rep.blank_rows_removed, rep.repeated_headers_removed, rep.duplicates_removed) == (1, 1, 1)
    assert rep.rows_in == 6 and rep.rows_out == 3
    assert len(frame) == 6  # input untouched


def test_recipe_select_reorder_rename_and_missing_columns():
    frame = table.build_table(MESSY, 3)
    recipe = cleaning.Recipe(columns=["hours", "EE ID", "Nope"], renames={"Hours": "Hrs"})
    out, rep = cleaning.apply_recipe(frame, recipe)
    assert list(out.columns) == ["Hrs", "EE ID"]
    assert rep.missing_columns == ["Nope"]


def test_recipe_replacements_whole_cell_and_contains():
    frame = pd.DataFrame({"D": ["n/a", "N/A ", "ok n/a"], "X": [1, 2, 3]}, dtype=object)
    out, rep = cleaning.apply_recipe(frame, cleaning.Recipe(replacements=[{"column": "D", "find": "n/a", "replace": "", "whole_cell": True}]))
    assert list(out["D"]) == ["", "", "ok n/a"] and rep.cells_replaced == 2
    out, rep = cleaning.apply_recipe(frame, cleaning.Recipe(replacements=[{"column": "d", "find": "n/a", "replace": "-", "whole_cell": False}]))
    assert list(out["D"]) == ["-", "-", "ok -"] and rep.cells_replaced == 3


def test_recipe_duplicates_on_subset_and_blank_columns():
    frame = pd.DataFrame({"ID": ["1", "1", "2"], "Note": ["a", "b", "c"], "Empty": [None, "", " "]}, dtype=object)
    out, rep = cleaning.apply_recipe(frame, cleaning.Recipe(drop_duplicates=True, duplicate_columns=["ID"]))
    assert list(out["ID"]) == ["1", "2"] and rep.blank_columns_removed == ["Empty"]


def test_recipe_json_round_trip_and_rejects_garbage():
    recipe = cleaning.Recipe(columns=["A"], renames={"A": "B"}, drop_duplicates=True)
    assert cleaning.Recipe.from_json(recipe.to_json()) == recipe
    for bad in ("not json", "[]", '{"version": 99}'):
        with pytest.raises(ValueError):
            cleaning.Recipe.from_json(bad)


def test_suggestions_flag_expected_issues():
    notes = " ".join(cleaning.suggestions(table.build_table(MESSY, 3)))
    assert "blank row" in notes and "repeat the header" in notes and "extra spaces" in notes
    assert "'Shift Date'" in notes and "not dates" in notes
    clean = pd.DataFrame({"A": ["x", "y", "z"], "B": ["1", "2", "3"]}, dtype=object)
    assert cleaning.suggestions(clean) == []


def test_suggestions_mixed_real_and_text_dates():
    frame = pd.DataFrame({"D": [datetime(2026, 1, 1), "2026-01-02", "2026-01-03"]}, dtype=object)
    assert any("mixes date formats" in n for n in cleaning.suggestions(frame))


def test_combine_matching_columns_ignores_case_and_order():
    a = pd.DataFrame({"EE ID": ["1"], "Hours": ["2"]})
    b = pd.DataFrame({"hours": ["3"], "ee id": ["4"]})
    out = combine.combine({"a.csv": a, "b.csv": b})
    assert list(out.columns) == ["EE ID", "Hours", "Source File"]
    assert list(out["EE ID"]) == ["1", "4"] and list(out["Source File"]) == ["a.csv", "b.csv"]


def test_combine_refuses_mismatched_columns():
    ok, why = combine.can_combine({"a": pd.DataFrame({"A": [1]}), "b": pd.DataFrame({"A": [1], "B": [2]})})
    assert not ok and "b does not match a" in why and "extra b" in why
    with pytest.raises(ValueError):
        combine.combine({"a": pd.DataFrame({"A": [1]}), "b": pd.DataFrame({"C": [1]})})


def test_export_xlsx_csv_and_formula_safety():
    frame = pd.DataFrame({"A": ["=1+1", "-5", "ok"], "B": [1, 2, 3]})
    csv_text = export.to_csv(frame).decode("utf-8-sig")
    assert "'=1+1" in csv_text and "\n-5," in csv_text
    wb = pd.read_excel(io.BytesIO(export.to_xlsx(frame)), dtype=object)
    assert list(wb["A"]) == ["=1+1", "-5", "ok"]
    with pytest.raises(ValueError):
        export.render(frame, "pdf")


def test_zip_files_and_names():
    data = export.zip_files({"a - Fresh.csv": b"1", "a - Fresh.csv ": b"2"})
    assert len(zipfile.ZipFile(io.BytesIO(data)).namelist()) == 2
    dup = export.zip_files({"x.csv": b"1"})
    assert zipfile.ZipFile(io.BytesIO(dup)).namelist() == ["x.csv"]
    assert export.fresh_name("Weekly/Report 1.xlsx", "csv") == "Report 1 - Fresh.csv"


def test_sheet_reading_xlsx_and_csv():
    bio = io.BytesIO()
    with pd.ExcelWriter(bio) as w:
        pd.DataFrame([["a", "b"], [1, 2]]).to_excel(w, sheet_name="One", index=False, header=False)
        pd.DataFrame([["c", "d"], [3, 4]]).to_excel(w, sheet_name="Two", index=False, header=False)
    up = MemoryUpload("book.xlsx", bio.getvalue())
    assert table.sheet_names(up) == ["One", "Two"]
    assert table.read_sheet_raw(up, "Two")[0] == ["c", "d"]
    assert table.read_sheet_raw(up, None)[0] == ["a", "b"]
    csv_up = MemoryUpload("x.csv", b"A,B\n1,2\n")
    assert table.sheet_names(csv_up) == ["CSV Data"] and table.read_sheet_raw(csv_up, "CSV Data")[1] == ["1", "2"]
    with pytest.raises(InputFileError):
        table.sheet_names(MemoryUpload("bad.xlsx", b"nope"))


def test_handoff_to_audit_slot_is_readable_by_audit_reader():
    from audit_suite.audits.registry import AUDITS
    from audit_suite.common.files import read_table
    audit = AUDITS["negative_accrual"]
    frame = pd.DataFrame({c: ["1"] for c in audit.required_columns})
    cache: dict = {}
    upload = handoff.to_audit_slot(cache, audit.source_key, "Neg - Fresh.xlsx", frame)
    assert cache[audit.source_key] is upload and upload.name.endswith(".xlsx")
    got = read_table(upload, audit.expected_columns, audit.required_columns)
    assert list(got[audit.required_columns[0]]) == ["1"]


def test_handoff_targets_cover_every_audit_source():
    from audit_suite.audits.registry import AUDITS
    targets = handoff.audit_targets()
    assert {a.source_key for a in AUDITS.values()} <= {t.slot for t in targets}


# ---- large-file behaviour ----

def _xlsx(rows, sheet="Data") -> bytes:
    bio = io.BytesIO()
    with pd.ExcelWriter(bio) as w:
        pd.DataFrame(rows).to_excel(w, sheet_name=sheet, index=False, header=False)
    return bio.getvalue()


def test_read_head_only_reads_first_rows_and_estimates_total():
    body = "".join(f"{i},x{i}\n" for i in range(5000))
    csv_up = MemoryUpload("big.csv", ("A,B\n" + body).encode())
    assert len(table.read_head(csv_up, None, rows=100)) == 100
    assert table.estimate_rows(csv_up) == 5001
    xl = MemoryUpload("big.xlsx", _xlsx([["A", "B"]] + [[i, f"x{i}"] for i in range(3000)]))
    head = table.read_head(xl, None, rows=50)
    assert len(head) == 50 and head[0] == ["A", "B"] and head[1] == [0, "x0"]
    assert table.estimate_rows(xl) == 3001


def test_excel_rows_drop_trailing_empty_cells():
    xl = MemoryUpload("w.xlsx", _xlsx([["A", "B", None, None], [1, None, None, None]]))
    assert table.read_sheet_raw(xl) == [["A", "B"], [1]]


def test_full_read_matches_preview_header_logic():
    xl = MemoryUpload("m.xlsx", _xlsx([["Title", None], [None, None], ["EE ID", "Hours"], ["1", 7.5], ["2", 8]]))
    head = table.read_head(xl)
    row, _ = table.guess_header_row(head)
    frame = table.read_table(xl, None, row)
    assert list(frame.columns) == ["EE ID", "Hours"] and len(frame) == 2


def test_convert_excel_to_csv_formats_cells():
    rows = [["Name", "When", "Qty", "Formula"], ["Ann", datetime(2026, 1, 2), 3.0, "@SUM(A1)"],
            ["Bo", datetime(2026, 1, 2, 9, 30), 2.5, None]]
    up = MemoryUpload("conv.xlsx", _xlsx(rows))
    text = export.convert_to_csv(up).decode("utf-8-sig").splitlines()
    assert text[0] == "Name,When,Qty,Formula"
    assert text[1] == "Ann,2026-01-02,3,'@SUM(A1)"
    assert text[2] == "Bo,2026-01-02 09:30:00,2.5,"


def test_convert_picks_requested_sheet():
    bio = io.BytesIO()
    with pd.ExcelWriter(bio) as w:
        pd.DataFrame([["a"]]).to_excel(w, sheet_name="One", index=False, header=False)
        pd.DataFrame([["b"]]).to_excel(w, sheet_name="Two", index=False, header=False)
    up = MemoryUpload("two.xlsx", bio.getvalue())
    assert export.convert_to_csv(up, "Two").decode("utf-8-sig").strip() == "b"


def test_column_profile_reports_fill_and_example():
    frame = pd.DataFrame({"A": ["x", None, "", "y"], "B": [None, None, None, None]}, dtype=object)
    prof = cleaning.column_profile(frame).set_index("Column")
    assert prof.loc["A", "Filled"] == 50 and prof.loc["A", "Example"] == "x"
    assert prof.loc["B", "Filled"] == 0


def test_recipe_cleanup_only_touches_kept_columns_and_handles_mixed_types():
    frame = pd.DataFrame({"Keep": [" a ", "a", None], "Drop": ["x", "y", "z"],
                          "When": [datetime(2026, 1, 1), "2026-01-01", None]}, dtype=object)
    out, rep = cleaning.apply_recipe(frame, cleaning.Recipe(columns=["Keep", "When"], drop_duplicates=True))
    assert list(out.columns) == ["Keep", "When"]
    assert rep.cells_trimmed == 1 and rep.blank_rows_removed == 1
    assert len(out) == 2  # datetime vs text date are different values


def test_large_preview_is_fast():
    import time as _t
    body = "".join(f"{i}," + ",".join(f"v{j}" for j in range(40)) + "\n" for i in range(60_000))
    up = MemoryUpload("wide.csv", ("ID," + ",".join(f"C{j}" for j in range(40)) + "\n" + body).encode())
    start = _t.perf_counter()
    head = table.read_head(up)
    frame = table.build_table(head, table.guess_header_row(head)[0])
    cleaning.apply_recipe(frame, cleaning.Recipe())
    assert _t.perf_counter() - start < 5  # whole-file reading would be far slower; preview stays interactive
    assert len(frame) == table.HEAD_ROWS - 1

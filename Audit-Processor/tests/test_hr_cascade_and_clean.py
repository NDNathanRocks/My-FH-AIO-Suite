"""HR Data Toolbox (PLAN Stage 16): clean download, separate match report, cascade matching."""
import io

import openpyxl
import pandas as pd
import pytest

from audit_suite.hr_toolbox import engine
from audit_suite.hr_toolbox.engine import cascade_ref

WORKING = pd.DataFrame({"EE ID": ["1", "2", "3", "4"], "Shift": ["D", "N", "D", "E"]})
FILE_B = pd.DataFrame({"Employee": ["1", "2", "3"], "Email": ["a@x.org", "B@X.org ", "c@x.org"], "Site": ["S1", "S2", "S3"]})
FILE_C = pd.DataFrame({"Work Email": ["a@x.org", "b@x.org"], "Manager Name": ["Mgr A", "Mgr B"]})


def lookup(name, data, input_keys, keys, fields, mode="standardized"):
    return {"name": name, "data": data, "input_keys": input_keys, "keys": keys, "match_mode": mode,
            "fields": [{"source": f, "output": f} if isinstance(f, str) else f for f in fields]}


def chain(c_first=False):
    b = lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email"])
    if c_first:  # C is uploaded first and cascades from B (index 1)
        return [lookup("C.xlsx", FILE_C, [cascade_ref(1, "Email")], ["Work Email"], ["Manager Name"]), b]
    return [b, lookup("C.xlsx", FILE_C, [cascade_ref(0, "Email")], ["Work Email"], ["Manager Name"])]


def sheet_rows(data, sheet="Enriched Data"):
    ws = openpyxl.load_workbook(io.BytesIO(data))[sheet]
    return [[c.value for c in row] for row in ws.iter_rows()]


# ---- clean download + report ----

def test_download_is_original_columns_plus_added_columns_only():
    res = engine.process(WORKING, [lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email", "Site"])])
    rows = sheet_rows(res.output)
    assert rows[0] == ["EE ID", "Shift", "Email", "Site"]          # no Match Status / Lookup Status
    assert rows[4] == ["4", "E", None, None]                        # unmatched rows kept, added cells blank
    assert openpyxl.load_workbook(io.BytesIO(res.output)).sheetnames == ["Enriched Data"]
    assert list(res.clean.columns) == rows[0]
    # match information still available for the page and the separate report
    assert "Match Status - B.xlsx" in res.enriched and "Lookup Status" in res.enriched


def test_old_include_reports_flag_no_longer_changes_the_download():
    a = engine.process(WORKING, [lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email"])], include_reports=True)
    assert openpyxl.load_workbook(io.BytesIO(a.output)).sheetnames == ["Enriched Data"]


def test_match_report_has_status_detail_and_stats():
    res = engine.process(WORKING, [lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email"])])
    book = openpyxl.load_workbook(io.BytesIO(res.report_bytes()))
    assert book.sheetnames == ["Match Detail", "Unmatched Records", "Duplicate Lookup Keys", "Run Summary", "Lookup File Results"]
    detail = sheet_rows(res.report_bytes(), "Match Detail")
    assert detail[0] == ["EE ID", "Shift", "Match Status - B.xlsx", "Email", "Lookup Status"]
    assert [r[2] for r in detail[1:]] == ["Exact", "Exact", "Exact", "Not found"]


def test_working_file_lookup_status_column_is_never_overwritten():
    working = WORKING.assign(**{"Lookup Status": ["keep"] * 4})
    res = engine.process(working, [lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email"])])
    assert list(res.clean["Lookup Status"]) == ["keep"] * 4


# ---- cascade ----

def test_cascade_ee_id_to_email_to_manager():
    res = engine.process(WORKING, chain())
    assert list(res.clean.columns) == ["EE ID", "Shift", "Email", "Manager Name"]
    # 2's email has different case/trailing space in B: still an exact match (exact ignores case by default);
    # 3 has no manager in C; 4 is not in B, so it cannot cascade
    assert list(res.clean["Manager Name"].fillna("-")) == ["Mgr A", "Mgr B", "-", "-"]
    assert list(res.enriched["Match Status - C.xlsx"]) == ["Exact", "Exact", "Not found", "Not found"]
    results = res.file_results.set_index("Lookup File")
    assert results.loc["C.xlsx", "Cascade From"] == "Email (from B.xlsx)"
    assert len(res.enriched) == len(WORKING)


def test_cascade_works_whatever_the_upload_order():
    a, b = engine.process(WORKING, chain()), engine.process(WORKING, chain(c_first=True))
    pd.testing.assert_frame_equal(a.clean, b.clean)
    assert list(b.file_results["Lookup File"]) == ["B.xlsx", "C.xlsx"]  # B runs first because C needs it


def test_cascade_follows_a_renamed_output_column():
    working = WORKING.assign(Email="old")  # B's 'Email' becomes 'Email (Lookup)'
    res = engine.process(working, chain())
    assert "Email (Lookup)" in res.clean and list(res.clean["Email"]) == ["old"] * 4
    assert list(res.clean["Manager Name"].fillna("-")) == ["Mgr A", "Mgr B", "-", "-"]


def test_three_level_cascade():
    d = pd.DataFrame({"Name": ["Mgr A"], "Phone": ["555"]})
    lookups = chain() + [lookup("D.csv", d, [cascade_ref(1, "Manager Name")], ["Name"], ["Phone"])]
    res = engine.process(WORKING, lookups)
    assert list(res.clean["Phone"].fillna("-")) == ["555", "-", "-", "-"]


def test_cascade_with_composite_key_mixing_working_and_added_columns():
    c = FILE_C.assign(Shift=["D", "N"])
    lookups = [chain()[0], lookup("C.xlsx", c, [cascade_ref(0, "Email"), "Shift"], ["Work Email", "Shift"], ["Manager Name"])]
    res = engine.process(WORKING, lookups)
    assert list(res.clean["Manager Name"].fillna("-")) == ["Mgr A", "Mgr B", "-", "-"]


def test_cascade_reports_keys_with_several_values():
    b = pd.concat([FILE_B, pd.DataFrame({"Employee": ["1"], "Email": ["z@x.org"], "Site": ["S9"]})], ignore_index=True)
    lookups = [lookup("B.xlsx", b, ["EE ID"], ["Employee"], ["Email"]),
               lookup("C.xlsx", FILE_C, [cascade_ref(0, "Email")], ["Work Email"], ["Manager Name"])]
    res = engine.process(WORKING, lookups)
    assert res.clean.loc[0, "Email"] == "a@x.org, z@x.org"
    assert res.cascade_multi_value_rows == 1
    assert res.file_results.set_index("Lookup File").loc["C.xlsx", "Cascade Keys With Several Values"] == 1


@pytest.mark.parametrize("lookups, message", [
    ([lookup("B", FILE_B, [cascade_ref(1, "Manager Name")], ["Email"], ["Site"]),
      lookup("C", FILE_C, [cascade_ref(0, "Site")], ["Work Email"], ["Manager Name"])], "Circular cascade"),
    ([lookup("B", FILE_B, [cascade_ref(0, "Email")], ["Employee"], ["Email"])], "must come from another lookup"),
    ([lookup("B", FILE_B, ["EE ID"], ["Employee"], ["Site"]),
      lookup("C", FILE_C, [cascade_ref(0, "Email")], ["Work Email"], ["Manager Name"])], "is not added by B"),
    ([lookup("C", FILE_C, [cascade_ref(5, "Email")], ["Work Email"], ["Manager Name"])], "must come from another lookup"),
])
def test_cascade_mistakes_are_explained(lookups, message):
    with pytest.raises(ValueError, match=message):
        engine.process(WORKING, lookups)


def test_lookups_without_cascade_keep_upload_order_and_results():
    b = lookup("B.xlsx", FILE_B, ["EE ID"], ["Employee"], ["Email"])
    site = lookup("S.xlsx", FILE_B, ["EE ID"], ["Employee"], [{"source": "Site", "output": "Site"}])
    res = engine.process(WORKING, [site, b])
    assert list(res.clean.columns) == ["EE ID", "Shift", "Site", "Email"]
    assert engine.processing_order([site, b]) == [0, 1]

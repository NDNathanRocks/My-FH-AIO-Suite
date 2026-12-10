"""Audit rules. Each takes the located source table and returns finding rows,
with an ``Audit Finding`` column first. Rules never modify the input frame."""
from __future__ import annotations

import unicodedata

from datetime import date

import pandas as pd

from ..common.text import clean_text, contains, employee_key, sort_if_present, time_to_minutes


STAT_CODE_RE = r"(?<![\d.])8?43(?![\d])"
OT_WORK_RULE_RE = r"(?i)(?<![a-z])OT(?![a-z])"  # OT as its own word ('OT 1.5', 'OT2'), not 'Rotating'/'Hotel'
CASUAL_LOA_EXCEPTION_RE = r"(?i)\s*131\.1\s*-\s*LOA\s+Vac\s+Grtr\s+20\s*"
CASUAL_RE = r"(?i)(?<!non-)(?<!non )\bCasual\b"


def audit_43_843(frame, **_):
    grtw = contains(frame["Work Rule"], "GRTW")
    # Stat holiday codes 43 / 843 only; '143.1' (LOA) or '1043' used to match a plain "contains 43".
    code43 = frame["Pay Code Name"].fillna("").astype(str).str.contains(STAT_CODE_RE, regex=True)
    ids = frame["EE ID"].map(employee_key)
    matched_ids = set(ids[grtw]) & set(ids[code43])
    evidence = ids.isin(matched_ids) & (grtw | code43)
    result = frame.loc[evidence].copy()
    result.insert(0, "Audit Finding", "")
    result.loc[grtw[evidence].values, "Audit Finding"] = "GRTW work rule evidence"
    for idx in result.index[code43[evidence].values]:
        result.at[idx, "Audit Finding"] = " | ".join(filter(None, [result.at[idx, "Audit Finding"], "Pay code containing 43 evidence"]))
    return sort_if_present(result, ("EE ID", "Date", "Start Date Time")).reset_index(drop=True)


def audit_grtw_mismatch(frame, **_):
    wr, lc = contains(frame["Work Rule"], "GRTW"), contains(frame["Labour Category"], "GRTW")
    mismatch = wr ^ lc
    result = frame.loc[mismatch].copy()
    finding = pd.Series(index=frame.index, dtype=object)
    finding.loc[wr & ~lc] = "GRTW Work Rule, but Labour Category is not GRTW"
    finding.loc[lc & ~wr] = "GRTW Labour Category, but Work Rule is not GRTW"
    result.insert(0, "Audit Finding", finding.loc[mismatch].values)
    return sort_if_present(result, ("Employee ID", "Start Date Time")).reset_index(drop=True)


def audit_ot_swapped_lct(frame, **_):
    wr = frame["Work Rule"].fillna("").astype(str)
    work_rule_match = wr.str.contains(OT_WORK_RULE_RE, regex=True) | wr.str.contains("Day Off", case=False, regex=False)
    lct_match = contains(frame["Labour Category"], "5.2")
    result = frame.loc[work_rule_match & lct_match].copy()
    result.insert(0, "Audit Finding", "OT/Day Off Work Rule with Labour Category containing 5.2")
    return sort_if_present(result, ("Employee ID", "Start Date Time")).reset_index(drop=True)


# TOR statuses still waiting on action, in English and French (as shown in the MySchedule export filter).
# Owner's selection: En attente, Pending, Soumis, Submitted, Suspended, Suspendu (not Refusé/Refused/Supprimé (deleted)/blank).
TOR_OPEN_STATUSES = ("Submitted", "Pending", "Soumis", "En attente", "Suspended", "Suspendu")


def _status_key(value) -> str:
    """Case-, accent- and space-insensitive status ('Supprimé' == 'supprime', ' En  attente ' == 'en attente')."""
    text = unicodedata.normalize("NFKD", str(value or ""))
    text = "".join(ch for ch in text if not unicodedata.combining(ch))
    return " ".join(text.split()).casefold()


_TOR_OPEN_KEYS = {_status_key(s) for s in TOR_OPEN_STATUSES}


TOR_FINDING = "Unprocessed TOR (open status)"


def audit_unprocessed_tors(frame, today=None, cutoff_date=None, **_):
    """Every TOR still in an open status, whatever its Creation Date (owner request, Dec 2026:
    the former 'created before cutoff' rule, default 3 days, was removed).

    ``cutoff_date`` is accepted and ignored so older callers / saved settings keep working.
    Creation Date is optional: when present it gives 'Days Since Creation' (blank when the date is
    blank or unreadable) and the oldest-first order; those rows are still flagged.
    """
    today = today or date.today()
    matched = frame["Status"].fillna("").map(_status_key).isin(_TOR_OPEN_KEYS)
    result = frame.loc[matched].copy()
    result.insert(0, "Audit Finding", TOR_FINDING)
    notes = []
    if "Creation Date" in frame:
        raw = frame["Creation Date"].map(clean_text)
        created = pd.to_datetime(raw, errors="coerce", dayfirst=True, format="mixed")
        if not result.empty:
            days = (pd.Timestamp(today) - created.loc[matched].dt.normalize()).dt.days
            # object column: whole days, and an empty cell (not NaN / 10.0) when the date is unreadable
            result.insert(1, "Days Since Creation", pd.Series([None if pd.isna(d) else int(d) for d in days],
                                                              index=result.index, dtype=object))
            result["_sort"] = created.loc[matched].values
            result = result.sort_values("_sort", kind="stable", na_position="last").drop(columns="_sort")
        undated = int((matched & created.isna()).sum())
        if undated:
            notes.append(f"{undated} flagged TOR(s) have a blank or unreadable Creation Date "
                         "(Days Since Creation left blank; listed last).")
    else:
        notes.append("No Creation Date column: Days Since Creation not added; TORs listed in file order.")
    result = result.reset_index(drop=True)
    if notes:
        result.attrs["summary_messages"] = notes
    return result


def audit_casuals_loa(frame, **_):
    casual = frame["Worker Type"].fillna("").astype(str).str.contains(CASUAL_RE, regex=True)
    codes = frame["Pay Code Name"].fillna("").astype(str)
    paycode = codes.str.contains(r"(?<!\d)1\d{2}\.1(?!\d)", regex=True)
    # Owner's only exception: 131.1-LOA Vac Grtr 20 is allowed for casuals, never flagged.
    exception = codes.str.fullmatch(CASUAL_LOA_EXCEPTION_RE)
    result = frame.loc[casual & paycode & ~exception].copy()
    result.insert(0, "Audit Finding", "Casual worker with LOA 1##.1 pay code")
    return sort_if_present(result, ("EE ID", "Pay Code Name")).reset_index(drop=True)


def audit_negative_accrual(frame, **_):
    frame = frame.copy().map(lambda v: v.replace("=", "") if isinstance(v, str) else v)
    minutes = frame["Available Balance"].map(time_to_minutes)
    matched = frame["Accrual Code"].fillna("").astype(str).str.strip().str.casefold().ne("sick") & minutes.fillna(0).lt(0)
    result = frame.loc[matched].copy()
    result.insert(0, "Audit Finding", "Non-Sick accrual code with negative available balance")
    result.insert(1, "Negative Balance (Minutes)", minutes.loc[matched].round().astype(int).values)
    unreadable = int((minutes.isna() & frame["Available Balance"].map(clean_text).ne("")).sum())
    if unreadable:
        result.attrs["summary_messages"] = [f"{unreadable} row(s) had an unreadable Available Balance and were not evaluated."]
    if not result.empty:
        result["_sort"] = minutes.loc[matched].values
        result = result.sort_values(["_sort"] + [c for c in ("EE ID", "Accrual Code") if c in result], kind="stable").drop(columns="_sort")
    return result.reset_index(drop=True)


def _empty_nba(frame):
    result = frame.iloc[0:0].copy()
    result.insert(0, "Audit Finding", pd.Series(dtype=object))
    result.insert(1, "Employee 521 Total Hours", pd.Series(dtype=float))
    result.insert(2, "Employee 522 Total Hours", pd.Series(dtype=float))
    return result


def audit_nba_oc_72(frame, **_):
    """Evaluate the two NBA codes together by employee and include both as evidence."""
    work = frame.copy()
    work["_employee"] = work["EE ID"].map(employee_key)
    work["_minutes"] = work["Actual Total Hrs (Include Corrections)"].map(time_to_minutes)
    code = work["Pay Code Name"].fillna("").astype(str).str.strip().str.casefold()
    # By code number, so '521 - NBA OC Less 72' or a renamed description still counts.
    work["_is_521"] = code.str.match(r"521(?!\d)")
    work["_is_522"] = code.str.match(r"522(?!\d)")
    target = work["_is_521"] | work["_is_522"]
    valid = work[target & work["_minutes"].notna()].copy()
    if valid.empty:
        return _empty_nba(frame)

    totals_521 = valid.loc[valid["_is_521"]].groupby("_employee")["_minutes"].sum()
    totals_522 = valid.loc[valid["_is_522"]].groupby("_employee")["_minutes"].sum()
    findings = {}
    for employee in set(valid["_employee"]):
        less_minutes = float(totals_521.get(employee, 0.0))
        greater_minutes = float(totals_522.get(employee, 0.0))
        issues = []
        if less_minutes > 72 * 60:
            issues.append("521-NBA OC Less 72 total exceeds 72 hours")
        if greater_minutes > 0 and less_minutes < 72 * 60:
            issues.append("522-NBA OC Grtr 72 used before 72 hours were recorded to 521")
        if issues:
            findings[employee] = " | ".join(issues)

    evidence = valid[valid["_employee"].isin(findings)].copy()
    if evidence.empty:
        return _empty_nba(frame)
    result = frame.loc[evidence.index].copy()
    result.insert(0, "Audit Finding", evidence["_employee"].map(findings).values)
    result.insert(1, "Employee 521 Total Hours", evidence["_employee"].map(lambda e: round(float(totals_521.get(e, 0)) / 60, 2)).values)
    result.insert(2, "Employee 522 Total Hours", evidence["_employee"].map(lambda e: round(float(totals_522.get(e, 0)) / 60, 2)).values)
    result = sort_if_present(result, ("EE ID", "Pay Code Name")).reset_index(drop=True)
    skipped = int((target & work["_minutes"].isna()).sum())
    if skipped:
        result.attrs["summary_messages"] = [f"{skipped} 521/522 row(s) had unreadable hours and were excluded from totals."]
    return result

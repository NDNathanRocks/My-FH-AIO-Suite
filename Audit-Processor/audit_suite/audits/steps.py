"""Step-by-step instructions shown under each audit's "Steps" expander (keep in sync with rules.py)."""
from __future__ import annotations

_UPLOAD = "Upload it in Step 2, or let auto-find pick the newest export from Downloads."
_PC = ("Keep 'Add PC Portfolio details' ticked and upload Audit - Schedule - by Employee and the "
       "Supervisor-Portfolio report (needed for emails).")
_EMAIL = ("Review the results and download the Excel file. Then create the Outlook draft (PCs, or Coordinators "
          "and Leaders) or add the audit to 'Email several audits together'. Emails never include "
          "Sustainment Team / blank-coordinator / no-portfolio rows.")

STEPS = {
    "43_843": (
        "Export Schedule Summary - Full (all home locations, current pay period).", _UPLOAD, _PC,
        "The app finds employees who have a GRTW Work Rule AND a stat holiday pay code 43 or 843 "
        "(e.g. 43-Stat Holiday, 843-Stat Worked) in the pay period.",
        "Both kinds of rows are kept as evidence for those employees. Codes that only contain the digits 43 "
        "(143.1, 1043) are not counted.",
        _EMAIL),
    "grtw_mismatch": (
        "Export Schedule Summary - Shift with Work Rules (all home locations, current pay period).", _UPLOAD, _PC,
        "The app keeps shifts where only one of Work Rule or Labour Category contains GRTW.",
        "Each row says which side is missing GRTW.",
        _EMAIL),
    "ot_swapped_lct": (
        "Export Schedule Summary - Shift with Work Rules (all home locations, current pay period).", _UPLOAD, _PC,
        "The app keeps shifts whose Work Rule has OT as its own word (OT 1.5, OT2) or contains Day Off, "
        "AND whose Labour Category contains 5.2 (swapped LCT).",
        "Work rules that only contain the letters 'ot' (Rotating, Hotel) are not treated as OT.",
        _EMAIL),
    "unprocessed_tors": (
        "Export Scheduling - Time Off Requests - Details (all home locations, current pay period).", _UPLOAD, _PC,
        "Every request still in an open status is flagged, however recently it was created (no date cutoff). "
        "Days Since Creation is added and the oldest requests are listed first.",
        "Open statuses kept (English and French): Submitted, Pending, Suspended, Soumis, En attente, Suspendu. "
        "Refused, Refusé, Supprimé (deleted) and blank are ignored.",
        "Emails only: In Charge / Preceptorship rows and Pending / En attente TORs that start after today "
        "are left out of the email (the Excel file still lists them).",
        _EMAIL),
    "casuals_loa": (
        "Export Time Summary by Pay Code (all home locations, current pay period).", _UPLOAD, _PC,
        "The app keeps Casual workers (not Non-Casual) coded to an LOA pay code 1##.1 (e.g. 101.1); "
        "casuals should use the matching .2 code. 131.1-LOA Vac Grtr 20 is the one exception and is never flagged.",
        _EMAIL),
    "negative_accrual": (
        "Export Accrual Details - Negative Balance (all home locations, current pay period).", _UPLOAD, _PC,
        "The app removes '=' signs and reads Available Balance (H:MM, decimal hours or (H:MM)).",
        "The Sick accrual code is skipped; negative balances are kept, most negative first. "
        "Unreadable balances are counted in the run notes.",
        _EMAIL),
    "nba_oc_72": (
        "Export Time Summary by Pay Code (all home locations, the complete calendar month).", _UPLOAD, _PC,
        "The app totals 521 (NBA OC Less 72) and 522 (NBA OC Grtr 72) hours per employee.",
        "Flagged: a 521 total above 72 hours, or 522 hours used while 521 is under 72 hours. "
        "Both codes' rows are kept for each flagged employee.",
        _EMAIL),
    "leave_cascade": (
        "Export Schedule Summary - By Paycode AND Time Summary by Pay Code (both: all home locations, current pay period).",
        "Upload both in Step 2 (auto-find can pick them). Optional: Employee Details, to fill in employee emails.", _PC,
        "The app takes employees with CTO, OTO or STO Leave scheduled and at least one LOA timecard pay code.",
        "Leave hours are matched oldest-first to 96.1-NCO CTO, 96.2-NCO OTO or 98.1-NCO STO. Scheduled LOA hours "
        "are removed and the rest is estimated as cascaded to LOA, in date order.",
        "Review the results and download the Excel file (it keeps every row, including Hours Match).",
        "Emails send only Hours Mismatched rows: the PC / Coordinators and Leaders draft, 'Email several audits "
        "together', and the per-employee drafts under Employee emails (pick an employee, tick the occurrences).",
        "Emails never include Sustainment Team / blank-coordinator / no-portfolio rows."),
}

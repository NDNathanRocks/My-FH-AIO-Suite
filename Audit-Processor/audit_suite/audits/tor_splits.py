"""Unprocessed TORs: extra reference files split by who actions the rows.

The full audit workbook is unchanged; these are additional downloads (owner request, Dec 2026):

- **PCs**: exactly the rows attached to the PC email (In Charge / Preceptorship removed, future-dated
  Pending TORs removed, and only rows with a real Portfolio Email and a coordinator that is not
  blank or Sustainment Team). Built with the same functions as the email, so they cannot drift.
- **Managers**: every row whose Subtype Name is In Charge or Preceptorship (these rows are only here).
- **Sustainment**: every other row not in the PC file, e.g. Unassigned / No Matched Portfolio /
  Sustainment Team / blank Portfolio Description, or no usable Portfolio Email.
- Future-dated Pending TORs (not In Charge / Preceptorship) are in none of the three files: they
  stay only in the full workbook, and the run notes give their count.

So PCs + Managers + Sustainment + future-dated Pending = every row of the full audit.
"""
from __future__ import annotations

from dataclasses import dataclass
from datetime import date
from typing import Optional

import pandas as pd

from ..email_filters import SUBTYPE_ALIASES, find_column, future_pending, in_charge_or_preceptorship
from ..outlook_drafts import pc_email_mask

SPLITS = (("pcs", "PCs"), ("managers", "Managers"), ("sustainment", "Sustainment"))


@dataclass
class TorSplit:
    frames: dict[str, pd.DataFrame]   # key -> rows (only the splits that could be built)
    notes: list[str]


def split_unprocessed_tors(frame: pd.DataFrame, today: Optional[date] = None) -> TorSplit:
    today = today or date.today()
    manager = in_charge_or_preceptorship(frame)
    frames: dict[str, pd.DataFrame] = {"managers": frame.loc[manager]}
    notes: list[str] = []
    if find_column(frame, SUBTYPE_ALIASES) is None:
        notes.append("Split files: no Subtype Name column found, so the Managers file is empty.")
    has_portfolio = all(c in frame.columns for c in ("Portfolio Email", "Coordinator Name"))
    if not has_portfolio:
        notes.append("Split files: only the Managers file was made (PCs / Sustainment need PC Portfolio details).")
    else:
        future = future_pending(frame, today) & ~manager
        pc = ~manager & ~future & pc_email_mask(frame)
        frames["pcs"] = frame.loc[pc]
        frames["sustainment"] = frame.loc[~manager & ~future & ~pc]
        if future.any():
            notes.append(f"{int(future.sum()):,} Pending TOR(s) starting after {today:%d %b %Y} are only in the full "
                         "file (not in the PCs, Managers or Sustainment files).")
    counts = ", ".join(f"{label} {len(frames[key]):,}" for key, label in SPLITS if key in frames)
    notes.insert(0, f"Split files: {counts} row(s).")
    for key in frames:
        frames[key] = frames[key].copy().reset_index(drop=True)
        frames[key].attrs.update(frame.attrs)
    return TorSplit(frames, notes)

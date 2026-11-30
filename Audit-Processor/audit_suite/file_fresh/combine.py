"""Quick Combine: stack tables whose columns line up."""
from __future__ import annotations

import pandas as pd

from ..common.text import normalize_header

SOURCE_COLUMN = "Source File"


def column_signature(frame: pd.DataFrame) -> tuple[str, ...]:
    return tuple(sorted(normalize_header(c) for c in frame.columns))


def can_combine(frames: dict[str, pd.DataFrame]) -> tuple[bool, str]:
    """True when every table has the same set of columns (order and case ignored)."""
    if len(frames) < 2:
        return False, "Need at least two files."
    sigs = {name: column_signature(f) for name, f in frames.items()}
    first_name, first = next(iter(sigs.items()))
    for name, sig in sigs.items():
        if sig != first:
            missing = sorted(set(first) - set(sig))
            extra = sorted(set(sig) - set(first))
            detail = "; ".join(p for p in (f"missing {', '.join(missing)}" if missing else "", f"extra {', '.join(extra)}" if extra else "") if p)
            return False, f"{name} does not match {first_name} ({detail or 'different column set'})."
    return True, ""


def combine(frames: dict[str, pd.DataFrame], add_source: bool = True) -> pd.DataFrame:
    """Stack frames using the first file's column names/order. Raises ValueError if they differ."""
    ok, why = can_combine(frames)
    if not ok:
        raise ValueError(why)
    items = list(frames.items())
    template = list(items[0][1].columns)
    lookup = {normalize_header(c): c for c in template}
    parts = []
    for name, frame in items:
        part = frame.rename(columns={c: lookup[normalize_header(c)] for c in frame.columns})[template].copy()
        if add_source:
            part[SOURCE_COLUMN] = name
        parts.append(part)
    return pd.concat(parts, ignore_index=True)

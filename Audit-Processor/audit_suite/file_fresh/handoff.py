"""One-click handoff: place a cleaned table where another tool expects its upload."""
from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

from ..audits.registry import AUDITS
from ..common.files import MemoryUpload
from .export import plain_csv, plain_text_rows, to_xlsx

EXCEL_MAX_DATA_ROWS = 1_048_575  # Excel sheet rows minus the header

HR_SESSION_KEY = "ff_handoff_hr"


@dataclass(frozen=True)
class AuditTarget:
    slot: str            # key in session "upload_cache" the audit page reads
    label: str           # shown to the user
    audit_keys: tuple[str, ...]  # audits to pre-select (empty for the portfolio-only tool)


def audit_targets() -> list[AuditTarget]:
    """One entry per distinct audit source export, plus the portfolio-only tool."""
    by_slot: dict[str, list[str]] = {}
    names: dict[str, str] = {}
    for key, audit in AUDITS.items():
        by_slot.setdefault(audit.source_key, []).append(key)
        names[audit.source_key] = audit.source_name
    targets = [AuditTarget(slot, f"{names[slot]} → " + ", ".join(AUDITS[k].name for k in keys), tuple(keys))
               for slot, keys in by_slot.items()]
    targets.append(AuditTarget("portfolio_only_source", "PC Portfolio Enrichment Only → existing filtered table", ()))
    return targets


def _renamed(name: str, ext: str) -> str:
    stem = name.rsplit(".", 1)[0] if "." in name else name
    return name if name.lower().endswith(f".{ext}") else f"{stem}.{ext}"


def as_upload(name: str, frame: pd.DataFrame, text_source: bool) -> MemoryUpload:
    """The cleaned table as an upload another tool can read.

    ``text_source`` (every source file was CSV, so every cell is text): a plain CSV whose
    parsed rows are attached, so the tool reads exactly these rows with no second parse.
    That is fast and has no Excel row limit. Otherwise an .xlsx, so dates and numbers keep
    their Excel types exactly as with a direct Excel upload.
    """
    if text_source:
        rows = plain_text_rows(frame)
        upload = MemoryUpload(_renamed(name, "csv"), plain_csv(rows))
        upload.remember_rows(rows)
        return upload
    if len(frame) > EXCEL_MAX_DATA_ROWS:
        raise ValueError(f"{len(frame):,} rows is more than one Excel sheet holds ({EXCEL_MAX_DATA_ROWS:,}). "
                         "Add a row filter in Quick clean, or send the files one at a time.")
    return MemoryUpload(_renamed(name, "xlsx"), to_xlsx(frame))


def to_audit_slot(cache: dict, slot: str, name: str, frame: pd.DataFrame, text_source: bool = False) -> MemoryUpload:
    """Store the cleaned table (header on row 1) as the audit upload for ``slot``."""
    upload = as_upload(name, frame, text_source)
    cache[slot] = upload
    return upload


def to_hr_working_file(state: dict, name: str, frame: pd.DataFrame) -> MemoryUpload:
    """Store the cleaned table as the HR Data Toolbox working file.

    Always .xlsx (as before) unless the table is too big for one Excel sheet; then CSV.
    """
    if len(frame) > EXCEL_MAX_DATA_ROWS:
        upload = MemoryUpload(_renamed(name, "csv"), plain_csv(plain_text_rows(frame)))
    else:
        upload = MemoryUpload(_renamed(name, "xlsx"), to_xlsx(frame))
    state[HR_SESSION_KEY] = upload
    return upload

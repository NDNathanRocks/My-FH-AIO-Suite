"""One-click handoff: place a cleaned table where another tool expects its upload."""
from __future__ import annotations

from dataclasses import dataclass

import pandas as pd

from ..audits.registry import AUDITS
from ..common.files import MemoryUpload
from .export import to_xlsx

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


def to_audit_slot(cache: dict, slot: str, name: str, frame: pd.DataFrame) -> MemoryUpload:
    """Store the cleaned table (header on row 1) as the audit upload for ``slot``."""
    upload = MemoryUpload(name if name.lower().endswith(".xlsx") else name.rsplit(".", 1)[0] + ".xlsx", to_xlsx(frame))
    cache[slot] = upload
    return upload


def to_hr_working_file(state: dict, name: str, frame: pd.DataFrame) -> MemoryUpload:
    """Store the cleaned table as the HR Data Toolbox working file."""
    upload = MemoryUpload(name if name.lower().endswith(".xlsx") else name.rsplit(".", 1)[0] + ".xlsx", to_xlsx(frame))
    state[HR_SESSION_KEY] = upload
    return upload

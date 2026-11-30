"""Export cleaned tables as XLSX / CSV, singly or zipped."""
from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pandas as pd

from ..common.excel import styled_sheets_bytes


_NUMERIC_RE = re.compile(r"^[+-]?\d[\d,]*\.?\d*%?$")


def _csv_safe(value):
    """Prefix text Excel would run as a formula (=, @, or +/- that is not a plain number)."""
    if isinstance(value, str) and value[:1] in ("=", "@", "+", "-") and not _NUMERIC_RE.match(value.strip()):
        return "'" + value
    return value


def fresh_name(source_name: str, fmt: str) -> str:
    stem = re.sub(r"[^\w .()-]+", "_", Path(source_name).stem).strip() or "file"
    return f"{stem} - Fresh.{fmt}"


def to_xlsx(frame: pd.DataFrame, sheet: str = "Cleaned Data") -> bytes:
    return styled_sheets_bytes({sheet[:31]: frame})


def to_csv(frame: pd.DataFrame) -> bytes:
    return frame.apply(lambda col: col.map(_csv_safe)).to_csv(index=False).encode("utf-8-sig")


def render(frame: pd.DataFrame, fmt: str) -> bytes:
    if fmt not in ("xlsx", "csv"):
        raise ValueError(f"Unsupported export format: {fmt}")
    return to_xlsx(frame) if fmt == "xlsx" else to_csv(frame)


def zip_files(files: dict[str, bytes]) -> bytes:
    """ZIP of {file name: bytes}; duplicate names get ' (2)' suffixes."""
    buf, used = io.BytesIO(), {}
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as zf:
        for name, data in files.items():
            used[name] = used.get(name, 0) + 1
            final = name if used[name] == 1 else f"{Path(name).stem} ({used[name]}){Path(name).suffix}"
            zf.writestr(final, data)
    return buf.getvalue()

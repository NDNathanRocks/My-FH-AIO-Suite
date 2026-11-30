"""Cleanup recipe: column choice/order/rename, blanks, spaces, duplicates, find & replace."""
from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import date, datetime

import pandas as pd

from ..common.text import clean_text, normalize_header

RECIPE_VERSION = 1
_DATE_RE = re.compile(r"^\s*\d{1,4}[-/.]\d{1,2}[-/.]\d{1,4}(?:[ T]\d{1,2}:\d{2}(?::\d{2})?(?:\s?[AaPp][Mm])?)?\s*$")


@dataclass
class Recipe:
    """What to do to a table. ``columns=None`` keeps every column in file order."""
    columns: list[str] | None = None
    renames: dict[str, str] = field(default_factory=dict)
    trim_spaces: bool = True
    drop_blank_rows: bool = True
    drop_blank_columns: bool = True
    drop_repeated_headers: bool = True
    drop_duplicates: bool = False
    duplicate_columns: list[str] | None = None  # None = compare every kept column
    replacements: list[dict] = field(default_factory=list)  # {"column","find","replace","whole_cell"}

    def to_json(self) -> str:
        return json.dumps({"version": RECIPE_VERSION, **asdict(self)}, indent=2)

    @classmethod
    def from_json(cls, text: str | bytes) -> "Recipe":
        try:
            data = json.loads(text)
        except (ValueError, TypeError) as exc:
            raise ValueError(f"Not a valid recipe file: {exc}") from exc
        if not isinstance(data, dict) or data.get("version") != RECIPE_VERSION:
            raise ValueError("Not a File Fresh recipe (unsupported or missing version).")
        known = {k: v for k, v in data.items() if k in cls.__dataclass_fields__}
        return cls(**known)


@dataclass
class CleanReport:
    rows_in: int = 0
    rows_out: int = 0
    blank_rows_removed: int = 0
    repeated_headers_removed: int = 0
    duplicates_removed: int = 0
    cells_trimmed: int = 0
    cells_replaced: int = 0
    blank_columns_removed: list[str] = field(default_factory=list)
    missing_columns: list[str] = field(default_factory=list)  # recipe columns the file lacks

    def lines(self) -> list[str]:
        out = [f"{self.rows_in:,} row(s) in → {self.rows_out:,} out"]
        for label, n in (("blank row(s) removed", self.blank_rows_removed),
                         ("repeated header row(s) removed", self.repeated_headers_removed),
                         ("duplicate row(s) removed", self.duplicates_removed),
                         ("cell(s) trimmed", self.cells_trimmed), ("cell(s) replaced", self.cells_replaced)):
            if n:
                out.append(f"{n:,} {label}")
        if self.blank_columns_removed:
            out.append("blank column(s) removed: " + ", ".join(self.blank_columns_removed))
        if self.missing_columns:
            out.append("recipe column(s) not in this file: " + ", ".join(self.missing_columns))
        return out


def _blank(value) -> bool:
    return not clean_text(value)


def _blank_mask(frame: pd.DataFrame) -> pd.Series:
    if frame.empty or not len(frame.columns):
        return pd.Series(False, index=frame.index)
    return frame.apply(lambda col: col.map(_blank)).all(axis=1)


def _resolve(frame: pd.DataFrame, names: list[str]) -> tuple[list[str], list[str]]:
    """Match recipe names to frame columns case/space-insensitively. -> (found, missing)."""
    lookup = {normalize_header(c): c for c in frame.columns}
    found, missing = [], []
    for name in names:
        actual = lookup.get(normalize_header(name))
        (found if actual is not None else missing).append(actual if actual is not None else name)
    return found, missing


def apply_recipe(frame: pd.DataFrame, recipe: Recipe) -> tuple[pd.DataFrame, CleanReport]:
    """Return (cleaned frame, report). The input frame is never modified."""
    report = CleanReport(rows_in=len(frame))
    out = frame.copy()

    if recipe.drop_repeated_headers and len(out):
        header = [normalize_header(c) for c in out.columns]
        base = [normalize_header(re.sub(r" \(\d+\)$", "", str(c))) for c in out.columns]
        repeated = out.apply(lambda r: [normalize_header(v) for v in r] in (header, base), axis=1)
        report.repeated_headers_removed = int(repeated.sum())
        out = out[~repeated]

    if recipe.trim_spaces:
        def trim(value):
            if isinstance(value, str):
                cleaned = re.sub(r"[ \t ]+", " ", value).strip()
                if cleaned != value:
                    report.cells_trimmed += 1
                return cleaned
            return value
        out = out.apply(lambda col: col.map(trim))

    if recipe.drop_blank_rows:
        mask = _blank_mask(out)
        report.blank_rows_removed = int(mask.sum())
        out = out[~mask]

    if recipe.drop_blank_columns:
        blank_cols = [c for c in out.columns if out[c].map(_blank).all()]
        report.blank_columns_removed = [str(c) for c in blank_cols]
        out = out.drop(columns=blank_cols)

    if recipe.columns is not None:
        found, report.missing_columns = _resolve(out, recipe.columns)
        out = out[found]

    for rule in recipe.replacements:
        cols, _ = _resolve(out, [rule.get("column", "")])
        find = rule.get("find", "")
        if not cols or find == "":
            continue
        col, repl = cols[0], rule.get("replace", "")
        if rule.get("whole_cell", True):
            hit = out[col].map(lambda v: isinstance(v, str) and v.strip().casefold() == find.strip().casefold())
            out[col] = out[col].where(~hit, repl)
        else:
            pattern = re.compile(re.escape(find), re.IGNORECASE)
            hit = out[col].map(lambda v: isinstance(v, str) and bool(pattern.search(v)))
            out[col] = out[col].map(lambda v: pattern.sub(lambda _m: repl, v) if isinstance(v, str) else v)
        report.cells_replaced += int(hit.sum())

    if recipe.drop_duplicates and len(out):
        subset, _ = _resolve(out, recipe.duplicate_columns) if recipe.duplicate_columns else (None, [])
        key = out[subset or list(out.columns)].apply(
            lambda col: col.map(lambda v: normalize_header(v) if isinstance(v, str) else ("" if pd.isna(v) else v)))
        dup = key.astype(str).duplicated(keep="first")
        report.duplicates_removed = int(dup.sum())
        out = out[~dup]

    out = out.rename(columns={c: recipe.renames[c] for c in out.columns if recipe.renames.get(c, "").strip()})
    out = out.loc[:, ~out.columns.duplicated()] if out.columns.duplicated().any() else out
    out = out.reset_index(drop=True)
    report.rows_out = len(out)
    out.attrs.update(frame.attrs)
    return out, report


def unique_names(names: list[str]) -> list[str]:
    """Make column names unique (used after user renames)."""
    seen, result = {}, []
    for n in names:
        seen[n] = seen.get(n, 0) + 1
        result.append(n if seen[n] == 1 else f"{n} ({seen[n]})")
    return result


# ---- Smart suggestions ----

def _date_like(value) -> bool:
    return isinstance(value, (datetime, date, pd.Timestamp)) or (isinstance(value, str) and bool(_DATE_RE.match(value)))


def suggestions(frame: pd.DataFrame) -> list[str]:
    """Plain-language issues worth a look. Empty list = nothing to flag."""
    notes: list[str] = []
    dup_headers = frame.attrs.get("duplicate_headers") or []
    if dup_headers:
        notes.append("Repeated column name(s): " + ", ".join(dup_headers) + " (renamed with (2), (3)…).")
    blank_cols = [str(c) for c in frame.columns if frame[c].map(_blank).all()]
    if blank_cols:
        notes.append(f"{len(blank_cols)} blank column(s): " + ", ".join(blank_cols[:6]) + ("…" if len(blank_cols) > 6 else "") + ".")
    blank_rows = int(_blank_mask(frame).sum())
    if blank_rows:
        notes.append(f"{blank_rows:,} blank row(s).")
    header = [normalize_header(re.sub(r" \(\d+\)$", "", str(c))) for c in frame.columns]
    if len(frame):
        repeats = int(frame.apply(lambda r: [normalize_header(v) for v in r] == header, axis=1).sum())
        if repeats:
            notes.append(f"{repeats:,} row(s) repeat the header inside the data.")
    spaced = int(sum(frame[c].map(lambda v: isinstance(v, str) and (v != v.strip() or "  " in v)).sum() for c in frame.columns))
    if spaced:
        notes.append(f"{spaced:,} cell(s) with extra spaces.")
    for col in frame.columns:
        values = [v for v in frame[col] if not _blank(v)]
        if len(values) < 3:
            continue
        dates = sum(1 for v in values if _date_like(v))
        if dates >= 0.6 * len(values) and dates < len(values):
            notes.append(f"'{col}' looks like a date column but {len(values) - dates:,} value(s) are not dates.")
        elif dates == len(values):
            kinds = {"real date" if not isinstance(v, str) else "text date" for v in values}
            seps = {re.sub(r"\d+", "#", v.strip()) for v in values if isinstance(v, str)}
            if len(kinds) > 1 or len(seps) > 1:
                notes.append(f"'{col}' mixes date formats ({'real dates and text' if len(kinds) > 1 else ', '.join(sorted(seps)[:3])}).")
    dup_rows = int(frame.astype(str).duplicated().sum()) if len(frame) else 0
    if dup_rows:
        notes.append(f"{dup_rows:,} exact duplicate row(s).")
    return notes

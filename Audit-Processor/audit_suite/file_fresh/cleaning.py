"""Cleanup recipe: column choice/order/rename, blanks, spaces, duplicates, find & replace."""
from __future__ import annotations

import json
import re
from dataclasses import asdict, dataclass, field
from datetime import date, datetime

import numpy as np
import pandas as pd
import pyarrow as pa
import pyarrow.compute as pc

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


def _arrow_strings(col: pd.Series):
    """Arrow string array (nulls for NA) when every cell is text/NA, else None."""
    try:
        return pa.array(col.to_numpy(dtype=object), type=pa.string(), from_pandas=True)
    except (pa.ArrowTypeError, pa.ArrowInvalid, TypeError):
        return None


def _unique_text(col: pd.Series):
    """Factorise a mixed-type column so text work runs once per distinct value.

    Returns (codes, original uniques, arrow text of uniques); code -1 means blank/NA.
    """
    codes, uniques = pd.factorize(col, use_na_sentinel=True)
    texts = pa.array([u if isinstance(u, str) else str(u) for u in uniques], pa.string())
    return codes, uniques, texts


def _take(values: np.ndarray, codes: np.ndarray, fill):
    """values[codes] with ``fill`` where code is -1."""
    if not len(values):
        return np.full(len(codes), fill, dtype=object)
    out = values[np.where(codes >= 0, codes, 0)].astype(object)
    out[codes < 0] = fill
    return out


def _np(arr) -> np.ndarray:
    return arr.to_numpy(zero_copy_only=False)


def _blank_series(col: pd.Series) -> pd.Series:
    """Vectorised blank test: None/NaN or whitespace-only text."""
    arr = _arrow_strings(col)
    if arr is not None:
        blank = pc.fill_null(pc.equal(pc.utf8_trim_whitespace(arr), ""), True)
        return pd.Series(_np(blank).astype(bool), index=col.index)
    codes, _, texts = _unique_text(col)
    blank_u = _np(pc.equal(pc.utf8_trim_whitespace(texts), "")).astype(bool)
    return pd.Series(_take(blank_u, codes, True).astype(bool), index=col.index)


def _collapse(arr, pattern: str, probe: str):
    """Regex-collapse runs of whitespace only when some cell needs it (the regex is the slow part)."""
    if pc.any(pc.match_substring_regex(arr, probe)).as_py():
        return pc.replace_substring_regex(arr, pattern, " ")
    return arr


def _normalize_arrow(arr):
    return pc.utf8_lower(pc.utf8_trim_whitespace(_collapse(arr, r"\s+", r"\s\s|[^\S ]")))


def _norm_series(col: pd.Series) -> pd.Series:
    """normalize_header() for a whole column (blank -> "")."""
    arr = _arrow_strings(col)
    if arr is not None:
        return pd.Series(_np(pc.fill_null(_normalize_arrow(arr), "")).astype(object), index=col.index)
    codes, _, texts = _unique_text(col)
    return pd.Series(_take(_np(_normalize_arrow(texts)), codes, ""), index=col.index)


def _trim_arrow(arr):
    return pc.utf8_trim_whitespace(_collapse(arr, "[ \t\u00a0]+", "  |[\t\u00a0]"))


def _trim_column(col: pd.Series) -> tuple[pd.Series, int]:
    """Collapse runs of spaces/tabs/nbsp and strip text cells. -> (new column, cells changed)."""
    arr = _arrow_strings(col)
    if arr is not None:
        trimmed = _trim_arrow(arr)
        changed = _np(pc.fill_null(pc.not_equal(trimmed, arr), False)).astype(bool)
        if not changed.any():
            return col, 0
        values = col.to_numpy(dtype=object, copy=True)
        values[changed] = _np(trimmed).astype(object)[changed]
        return pd.Series(values, index=col.index, dtype=object, name=col.name), int(changed.sum())
    codes, uniques, texts = _unique_text(col)
    if not len(uniques):
        return col, 0
    is_str = np.array([isinstance(u, str) for u in uniques], dtype=bool)
    trimmed = _np(_trim_arrow(texts))
    changed_u = is_str & (trimmed != _np(texts))
    changed = _take(changed_u, codes, False).astype(bool)
    if not changed.any():
        return col, 0
    values = col.to_numpy(dtype=object, copy=True)
    values[changed] = _take(trimmed.astype(object), codes, None)[changed]
    return pd.Series(values, index=col.index, dtype=object, name=col.name), int(changed.sum())


def _blank_mask(frame: pd.DataFrame) -> pd.Series:
    if frame.empty or not len(frame.columns):
        return pd.Series(False, index=frame.index)
    mask = pd.Series(True, index=frame.index)
    for c in frame.columns:
        mask &= _blank_series(frame[c])
    return mask


def _str_mask(col: pd.Series) -> pd.Series:
    return col.map(lambda v: isinstance(v, str)).astype(bool)


def _resolve(frame: pd.DataFrame, names: list[str]) -> tuple[list[str], list[str]]:
    """Match recipe names to frame columns case/space-insensitively. -> (found, missing)."""
    lookup = {normalize_header(c): c for c in frame.columns}
    found, missing = [], []
    for name in names:
        actual = lookup.get(normalize_header(name))
        (found if actual is not None else missing).append(actual if actual is not None else name)
    return found, missing


def apply_recipe(frame: pd.DataFrame, recipe: Recipe) -> tuple[pd.DataFrame, CleanReport]:
    """Return (cleaned frame, report). The input frame is never modified.

    The column choice is applied first, so every later step only touches kept
    columns (much faster on wide files); a row whose only data was in dropped
    columns therefore counts as blank.
    """
    report = CleanReport(rows_in=len(frame))
    if recipe.columns is not None:
        found, report.missing_columns = _resolve(frame, recipe.columns)
        out = frame[found].copy()
    else:
        out = frame.copy()

    if recipe.drop_repeated_headers and len(out) and len(out.columns):
        repeated = pd.Series(True, index=out.index)
        for c in out.columns:
            values = _norm_series(out[c])
            name, base = normalize_header(c), normalize_header(re.sub(r" \(\d+\)$", "", str(c)))
            repeated &= values.eq(name) | values.eq(base)
        report.repeated_headers_removed = int(repeated.sum())
        out = out[~repeated]

    if recipe.trim_spaces:
        for c in out.columns:
            out[c], changed = _trim_column(out[c])
            report.cells_trimmed += changed

    if recipe.drop_blank_rows:
        mask = _blank_mask(out)
        report.blank_rows_removed = int(mask.sum())
        out = out[~mask]

    if recipe.drop_blank_columns:
        blank_cols = [c for c in out.columns if _blank_series(out[c]).all()]
        report.blank_columns_removed = [str(c) for c in blank_cols]
        out = out.drop(columns=blank_cols)

    for rule in recipe.replacements:
        cols, _ = _resolve(out, [rule.get("column", "")])
        find = rule.get("find", "")
        if not cols or find == "":
            continue
        col, repl = cols[0], rule.get("replace", "")
        mask = _str_mask(out[col])
        texts = out.loc[mask, col].astype(str)
        if rule.get("whole_cell", True):
            hit = texts.str.strip().str.casefold().eq(find.strip().casefold())
            out.loc[hit.index[hit], col] = repl
        else:
            pattern = re.compile(re.escape(find), re.IGNORECASE)
            hit = texts.str.contains(pattern, regex=True)
            out.loc[hit.index[hit], col] = texts[hit].str.replace(pattern, lambda _m: repl, regex=True)
        report.cells_replaced += int(hit.sum())

    if recipe.drop_duplicates and len(out) and len(out.columns):
        subset = _resolve(out, recipe.duplicate_columns)[0] if recipe.duplicate_columns else []
        key = pd.DataFrame({c: _norm_series(out[c]) for c in (subset or list(out.columns))})
        dup = key.duplicated(keep="first")
        report.duplicates_removed = int(dup.sum())
        out = out[~dup]

    out = out.rename(columns={c: recipe.renames[c] for c in out.columns if recipe.renames.get(c, "").strip()})
    out = out.loc[:, ~out.columns.duplicated()] if out.columns.duplicated().any() else out
    out = out.reset_index(drop=True)
    report.rows_out = len(out)
    out.attrs.update(frame.attrs)
    return out, report


def column_profile(frame: pd.DataFrame) -> pd.DataFrame:
    """One row per column: how full it is and an example value (for shortlisting)."""
    rows = []
    total = max(len(frame), 1)
    for c in frame.columns:
        col = frame[c]
        filled = ~_blank_series(col)
        sample = next((clean_text(v) for v in col[filled].head(1)), "")
        rows.append({"Column": str(c), "Filled": round(100 * int(filled.sum()) / total), "Example": sample[:60]})
    return pd.DataFrame(rows, columns=["Column", "Filled", "Example"])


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

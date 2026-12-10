"""File Fresh page: Upload → Confirm Table → Choose Columns → Quick Clean → Export.

Built for big exports: every interactive step works on the first rows of each
file (``table.HEAD_ROWS``). The whole file is read and cleaned only when a
download is clicked or the table is sent to another tool.
"""
from __future__ import annotations

import dataclasses
import hashlib
import re
from functools import lru_cache

import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from ..audits.registry import AUDITS
from ..common.excel import EXCEL_MAX_ROWS, XLSX_MIME
from ..common.files import InputFileError, MemoryUpload, validate_upload
from ..common.resources import GB, estimate_read_bytes, headroom, heavy_job
from ..config import FILE_FRESH_MAX_UPLOAD_BYTES, FILE_FRESH_SESSION_MAX_BYTES
from ..file_fresh import cleaning, combine, export, handoff, table
from .common import apply_styles, clear_uploaded_data, hero

try:  # optional add-on: drag & drop column ordering (the built-in tools work without it)
    from streamlit_sortables import sort_items
except ImportError:  # pragma: no cover - depends on the install
    sort_items = None

STEPS = ("1. Upload", "2. Confirm table", "3. Choose columns", "4. Quick clean", "5. Export")
UPLOAD_TYPES = ("csv", "xlsx", "xlsm", "xls")
PREVIEW_ROWS = 200
BIG_FILE_ROWS = 100_000
READY, REVIEW, DONE = "Ready", "Needs Review", "Completed"
STATE_KEYS = ("ff_stage", "ff_uploads", "ff_files", "ff_recipe", "ff_gen", "ff_recipe_id", "ff_setup_file",
              "ff_handoff_hr", "ff_pending_order", "ff_col_search", "ff_file_ids")
STATE_PREFIXES = ("ff_hdr_", "ff_pick_", "ff_cols_", "ff_sheet_", "ff_keep_", "ff_rf_", "ff_sort_", "ff_move_", "ff_rn_")


def clear_file_fresh_data() -> None:
    """Forget every File Fresh upload, recipe and result for this browser session."""
    for key in list(st.session_state):
        if key in STATE_KEYS or str(key).startswith(STATE_PREFIXES):
            st.session_state.pop(key, None)
    # A new key empties the upload box too; otherwise its files would be taken in again on the next click.
    st.session_state["ff_upload_gen"] = st.session_state.get("ff_upload_gen", 0) + 1
    _full_clean.cache_clear()


# ---- cached work: previews (small) via st.cache_data; arguments starting with "_" are not hashed ----

@st.cache_data(show_spinner=False, max_entries=24, ttl=3600)
def _sheets(digest: str, _upload: MemoryUpload) -> list[str]:
    return table.sheet_names(_upload)


@st.cache_data(show_spinner=False, max_entries=24, ttl=3600)
def _head(digest: str, sheet: str | None, _upload: MemoryUpload) -> list[list[object]]:
    return table.read_head(_upload, sheet)


@st.cache_data(show_spinner=False, max_entries=24, ttl=3600)
def _row_estimate(digest: str, sheet: str | None, _upload: MemoryUpload) -> int | None:
    return table.estimate_rows(_upload, sheet)


@st.cache_data(show_spinner=False, max_entries=48, ttl=3600)
def _preview(digest: str, sheet: str | None, header_row: int, recipe_json: str, _upload: MemoryUpload):
    original = table.build_table(_head(digest, sheet, _upload), header_row)
    out, report = cleaning.apply_recipe(original, cleaning.Recipe.from_json(recipe_json))
    left = out.copy()
    left.attrs["duplicate_headers"] = []  # already renamed; not a remaining issue
    return original, out, report, cleaning.suggestions(original), cleaning.suggestions(left)


@lru_cache(maxsize=1)
def _full_clean(upload: MemoryUpload, sheet: str | None, header_row: int, recipe_json: str):
    """Whole file, cleaned. Plain LRU (not st.cache_data) so download callbacks can use it off-thread.

    Keeps only the latest full table (one big table in memory at a time), and runs as the
    app's one heavy job so two tabs never read two big files at once.
    """
    with heavy_job(f"Cleaning {upload.name}"):
        return cleaning.apply_recipe(table.read_table(upload, sheet, header_row), cleaning.Recipe.from_json(recipe_json))


# ---- downloads built on click: one heavy job at a time, refusals explained on the page ----

_REFUSALS: dict[str, str] = {}  # browser session id -> why its last download was refused


def _session_id() -> str:
    from streamlit.runtime.scriptrunner import get_script_run_ctx
    ctx = get_script_run_ctx()
    return ctx.session_id if ctx else ""


def _guarded(what: str, build):
    """Download data built as the app's one heavy job (read + clean + write, then memory freed).

    A refused or failed build makes the browser say "Failed to generate file"; the reason is
    kept and shown on the page (``_show_refusal``) so the user knows what to change.
    """
    session = _session_id()

    def run():
        try:
            with heavy_job(what):
                return build()
        except (InputFileError, ValueError) as exc:
            _REFUSALS[session] = f"{what} stopped: {exc}"
            raise
        except MemoryError:
            _REFUSALS[session] = f"{what} ran out of memory. Nothing was saved; make the file smaller in File Fresh and try again."
            raise
    return run


def _show_refusal() -> None:
    message = _REFUSALS.pop(_session_id(), None)
    if message:
        st.error(message)


def _memory_hint(name: str) -> None:
    """Warn before a full-file job that probably will not fit in free memory right now."""
    try:
        needed = estimate_read_bytes(name, _uploads()[name].data)
    except InputFileError:
        return
    fits, usable = headroom(needed)
    if not fits:
        st.warning(f"{name} needs about {needed / GB:.1f} GB to process and about {usable / GB:.1f} GB can be used right now. "
                   "Close other programs first, or keep fewer columns / add row filters.")


# ---- state helpers ----

def _recipe() -> cleaning.Recipe:
    return st.session_state.setdefault("ff_recipe", cleaning.Recipe())


def _files() -> dict[str, dict]:
    return st.session_state.setdefault("ff_files", {})


def _uploads() -> dict[str, MemoryUpload]:
    return st.session_state.setdefault("ff_uploads", {})


def _digest(name: str) -> str:
    info = _files()[name]
    if "digest" not in info:
        info["digest"] = hashlib.sha1(_uploads()[name].data).hexdigest()
    return info["digest"]


def _go(stage: int) -> None:
    st.session_state["ff_stage"] = stage


def _sheet_of(name: str) -> str | None:
    return _files()[name].get("sheet")


def _head_of(name: str) -> list[list[object]]:
    return _head(_digest(name), _sheet_of(name), _uploads()[name])


def _rows_of(name: str) -> int | None:
    return _row_estimate(_digest(name), _sheet_of(name), _uploads()[name])


def _header_state(name: str):
    """(preview rows, 0-based header row, guessed row, confidence) for a file."""
    raw, sheet = _head_of(name), _sheet_of(name)
    guess, confidence = table.guess_header_row(raw)
    chosen = st.session_state.get(f"ff_hdr_{name}_{sheet}", guess + 1) - 1
    return raw, min(max(chosen, 0), max(len(raw) - 1, 0)), guess, confidence


def _header_row(name: str) -> int:
    return _header_state(name)[1]


def _result(name: str):
    """Preview (first rows only): original, cleaned, report, notes before, notes left."""
    return _preview(_digest(name), _sheet_of(name), _header_row(name), _recipe().to_json(), _uploads()[name])


def _full_job(name: str):
    """Arguments for _full_clean, captured now so a download callback needs no session state."""
    return _uploads()[name], _sheet_of(name), _header_row(name), _recipe().to_json()


def _status(name: str) -> str:
    info = _files()[name]
    if info.get("completed"):
        return DONE
    try:
        _, _, _, confidence = _header_state(name)
        if confidence == "low" and not info.get("confirmed"):
            return REVIEW
        return REVIEW if _result(name)[4] else READY
    except (InputFileError, ValueError):
        return REVIEW


def _is_partial(name: str) -> bool:
    rows = _rows_of(name)
    return rows is None or rows > len(_head_of(name))


def _rows_text(name: str) -> str:
    rows = _rows_of(name)
    return "?" if rows is None else f"{rows:,}"


def _show(frame: pd.DataFrame, **kwargs) -> None:
    shown = frame.copy()
    for column in shown.columns:
        shown[column] = shown[column].map(lambda v: "" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)).astype("string")
    st.dataframe(shown, width="stretch", hide_index=True, **kwargs)


def _pills(stage: int) -> None:
    cols = st.columns(len(STEPS), gap=None)
    for number, (col, label) in enumerate(zip(cols, STEPS), 1):
        state = "active" if number == stage else "done" if number < stage else "upcoming"
        col.markdown(f'<div class="step-pill {state}">{label}</div>', unsafe_allow_html=True)


def _nav(stage: int, can_next: bool = True, next_label: str = "Next →") -> None:
    back, _, nxt = st.columns([1, 4, 1.4])
    if stage > 1 and back.button("← Back", key=f"ff_back_{stage}", width="stretch"):
        _go(stage - 1)
        st.rerun()
    if stage < len(STEPS) and nxt.button(next_label, key=f"ff_next_{stage}", type="primary", disabled=not can_next, width="stretch"):
        _go(stage + 1)
        st.rerun()


# ---- stage 1: upload (+ quick Excel → CSV) ----

def _converter(upload: MemoryUpload, sheet: str | None):
    return _guarded(f"Converting {upload.name}", lambda: export.convert_to_csv(upload, sheet))


def _zip_converter(jobs: list[tuple[str, MemoryUpload, str | None]]):
    return _guarded("Converting files to CSV", lambda: export.zip_files({out: export.convert_to_csv(up, sh) for out, up, sh in jobs}))


def _quick_convert(names: list[str]) -> None:
    excel = [n for n in names if not n.lower().endswith(".csv")]
    if not excel:
        return
    with st.expander(f"Quick convert Excel → CSV ({len(excel)} file{'s' if len(excel) > 1 else ''})"):
        st.caption("Converts the whole sheet exactly as it is: no header detection, no cleaning. "
                   "The CSV is built when you click Download.")
        jobs = []
        for name in excel:
            out = export.fresh_name(name, "csv", suffix="")
            jobs.append((out, _uploads()[name], _sheet_of(name)))
            a, b = st.columns([4, 1.4], vertical_alignment="center")
            a.write(f"**{name}** · sheet *{_sheet_of(name)}* · ≈{_rows_text(name)} rows")
            b.download_button("Download CSV", _converter(_uploads()[name], _sheet_of(name)), out, "text/csv",
                              key=f"ff_conv_{name}", width="stretch")
        if len(jobs) > 1:
            st.download_button("Download all as CSV (ZIP)", _zip_converter(jobs), "Converted CSV files.zip", "application/zip",
                               key="ff_conv_all")


def _size_kwargs(limit_mb: int) -> dict:
    """Per-widget upload limit (newer Streamlit); older versions use server.maxUploadSize alone."""
    import inspect
    return {"max_upload_size": limit_mb} if "max_upload_size" in inspect.signature(st.file_uploader).parameters else {}


def _stage_upload() -> None:
    limit_mb = FILE_FRESH_MAX_UPLOAD_BYTES // (1024 * 1024)
    uploaded = st.file_uploader(f"Drop one or more Excel / CSV files (up to {limit_mb} MB each)", type=list(UPLOAD_TYPES),
                                accept_multiple_files=True, key=f"ff_uploader_{st.session_state.get('ff_upload_gen', 0)}",
                                **_size_kwargs(limit_mb))
    seen = st.session_state.setdefault("ff_file_ids", set())
    for item in uploaded or []:
        if getattr(item, "file_id", None) in seen:
            continue  # already taken in: no new copy of a big file on every click
        try:
            upload = validate_upload(item.name, item.getvalue(), max_bytes=FILE_FRESH_MAX_UPLOAD_BYTES)
        except InputFileError as exc:
            st.error(str(exc))
            continue
        existing = _uploads().get(upload.name)
        held = sum(len(u.data) for n, u in _uploads().items() if n != upload.name)
        if held + len(upload.data) > FILE_FRESH_SESSION_MAX_BYTES:
            st.error(f"{upload.name}: File Fresh already holds {held / 1_048_576:,.0f} MB of files; together they would pass "
                     f"the {FILE_FRESH_SESSION_MAX_BYTES // 1_048_576:,} MB working limit that keeps this PC responsive. "
                     "Export or send the files you have finished, then click Remove all files.")
            continue
        if existing is None or existing.data != upload.data:
            _uploads()[upload.name] = upload
            _files()[upload.name] = {"sheet": None, "confirmed": False, "completed": False}
        if getattr(item, "file_id", None):
            seen.add(item.file_id)
    if not _uploads():
        st.info("Upload a file to find its table, pick columns, tidy it up and export it. Big files are fine: "
                "the steps work on a preview of the first rows and the full file is processed when you download.")
        return
    rows = []
    for name in list(_uploads()):
        try:
            sheets = _sheets(_digest(name), _uploads()[name])
            if _files()[name]["sheet"] not in sheets:
                _files()[name]["sheet"] = sheets[0]
            rows.append({"File": name, "Sheet": _sheet_of(name), "Size": f"{len(_uploads()[name].data) / 1_048_576:,.1f} MB",
                         "Rows (approx.)": _rows_text(name), "Header row": _header_row(name) + 1, "Status": _status(name)})
        except (InputFileError, ValueError) as exc:
            st.error(f"{name}: {exc}")
            _uploads().pop(name, None)
            _files().pop(name, None)
    if rows:
        _show(pd.DataFrame(rows))
    _show_refusal()
    _quick_convert(list(_uploads()))
    if st.button("Remove all files"):
        clear_file_fresh_data()
        st.rerun()
    _nav(1, can_next=bool(_uploads()), next_label="Confirm tables →")


# ---- stage 2: confirm table ----

def _pick_header(name: str, sheet: str | None, pick_key: str) -> None:
    rows = st.session_state[pick_key].selection.rows
    if rows:
        st.session_state[f"ff_hdr_{name}_{sheet}"] = rows[0] + 1
        _files()[name]["confirmed"] = True


def _confirm_on_change(name: str) -> None:
    _files()[name]["confirmed"] = True


def _file_picker(label: str, key: str) -> str:
    names = list(_uploads())
    return st.selectbox(label, names, key=key, format_func=lambda n: f"{n}  ·  {_status(n)}") if len(names) > 1 else names[0]


def _stage_confirm() -> None:
    name = _file_picker("File", "ff_confirm_file")
    sheets = _sheets(_digest(name), _uploads()[name])
    if len(sheets) > 1:
        _files()[name]["sheet"] = st.selectbox("Worksheet", sheets, index=sheets.index(_sheet_of(name)), key=f"ff_sheet_{name}")
    sheet = _sheet_of(name)
    raw, header_row, guess, confidence = _header_state(name)
    if confidence == "high":
        st.success(f"Table starts at row {guess + 1} (highlighted). Click a different row if that's wrong.")
    else:
        st.warning("I'm not sure where the table starts. Click the header row in the preview.")
    scan = raw[:table.SCAN_ROWS]
    width = min(max((len(r) for r in scan), default=1), 60)
    preview = pd.DataFrame([[("" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)) for v in r[:width]] + [""] * (width - len(r[:width])) for r in scan],
                           columns=[get_column_letter(i + 1) for i in range(width)])
    preview.insert(0, "Row", range(1, len(scan) + 1))
    styled = preview.style.apply(lambda _row: ["background-color:#DCEBF6;font-weight:700" if _row["Row"] == header_row + 1 else "" for _ in _row], axis=1)
    pick_key = f"ff_pick_{name}_{sheet}"
    st.dataframe(styled, width="stretch", hide_index=True, key=pick_key, on_select=lambda: _pick_header(name, sheet, pick_key),
                 selection_mode="single-row", height=330)
    st.caption(f"Showing the first {len(scan)} rows" + (f" and {width} columns" if width == 60 else "") + f" of ≈{_rows_text(name)}.")
    hdr_key = f"ff_hdr_{name}_{sheet}"
    st.session_state.setdefault(hdr_key, guess + 1)
    st.number_input("Header row number", min_value=1, max_value=max(min(len(raw), table.SCAN_ROWS), 1), step=1, key=hdr_key,
                    on_change=_confirm_on_change, args=(name,), help="Same as clicking the row above.")
    try:
        frame = table.build_table(raw, header_row)
        st.caption(f"{len(frame.columns)} column(s): " + ", ".join(map(str, frame.columns[:12])) + ("…" if len(frame.columns) > 12 else ""))
    except InputFileError as exc:
        st.error(str(exc))
    if not _files()[name].get("confirmed") and st.button("Looks right ✓", key=f"ff_ok_{name}"):
        _files()[name]["confirmed"] = True
        st.rerun()
    _nav(2)


# ---- stage 3: choose columns (built for wide files) ----

def _set_keep(keep_key: str, columns: list[str]) -> None:
    st.session_state[keep_key] = list(columns)


def _add_keep(keep_key: str, columns: list[str]) -> None:
    current = list(st.session_state.get(keep_key, []))
    st.session_state[keep_key] = current + [c for c in columns if c not in current]


def _drop_keep(keep_key: str, columns: list[str]) -> None:
    st.session_state[keep_key] = [c for c in st.session_state.get(keep_key, []) if c not in set(columns)]


def _move(keep_key: str, picked: list[str], where: str) -> None:
    current = list(st.session_state.get(keep_key, []))
    chosen = [c for c in current if c in set(picked)]
    rest = [c for c in current if c not in set(picked)]
    st.session_state[keep_key] = chosen + rest if where == "top" else rest + chosen


def _sort_keep(keep_key: str, columns: list[str], how: str) -> None:
    current = list(st.session_state.get(keep_key, []))
    if how == "file":
        position = {c: i for i, c in enumerate(columns)}
        st.session_state[keep_key] = sorted(current, key=lambda c: position.get(c, len(position)))
    else:
        st.session_state[keep_key] = sorted(current, key=lambda c: c.casefold(), reverse=how == "za")


def _bump_renames() -> None:
    st.session_state["ff_rn_ver"] = st.session_state.get("ff_rn_ver", 0) + 1


def _find_replace_names(kept: list[str]) -> None:
    find, repl = st.session_state.get("ff_rn_find", ""), st.session_state.get("ff_rn_repl", "")
    if not find:
        st.session_state["ff_rn_msg"] = ("error", "Type the text to find in the column names.")
        return
    renames = dict(_recipe().renames)
    changed = 0
    for col in kept:
        name = renames.get(col) or col
        new = re.sub(re.escape(find), lambda _m: repl, name, flags=re.IGNORECASE).strip()
        if new and new != name:
            renames[col] = new
            changed += 1
    _recipe().renames = {c: n for c, n in renames.items() if n and n != c}
    st.session_state["ff_rn_msg"] = ("success", f"Renamed {changed} column(s).") if changed else ("info", f"No kept column name contains “{find}”.")
    _bump_renames()


def _paste_names(kept: list[str]) -> None:
    lines = [ln.strip() for ln in st.session_state.get("ff_rn_paste", "").splitlines()]
    while len(lines) > len(kept) and not lines[-1]:  # ignore extra empty lines at the end
        lines.pop()
    if len(lines) != len(kept):
        st.session_state["ff_rn_msg"] = ("error", f"Paste exactly {len(kept)} line(s), one per kept column in the current order "
                                                  f"(got {len(lines)}). Leave a line empty to keep that column's name.")
        return
    renames = {c: n for c, n in _recipe().renames.items() if c not in kept}
    renames.update({c: n for c, n in zip(kept, lines) if n and n != c})
    _recipe().renames = renames
    st.session_state["ff_rn_msg"] = ("success", f"Applied {sum(1 for n in lines if n)} name(s) from the list.")
    _bump_renames()


def _clear_renames(kept: list[str]) -> None:
    _recipe().renames = {c: n for c, n in _recipe().renames.items() if c not in kept}
    _bump_renames()


def _arrange(keep_key: str, kept: list[str], columns: list[str], gen: int) -> tuple[list[str], dict[str, str]]:
    """Order + rename tools for the kept columns. -> (final order, renames {original: new name})."""
    recipe = _recipe()
    lookup = {cleaning.normalize_header(k): v for k, v in recipe.renames.items()}
    current = {c: lookup.get(cleaning.normalize_header(c), "") for c in kept}
    order_tab, rename_tab = st.tabs(["↕ Order", "✎ Rename"])
    with order_tab:
        if sort_items is not None:
            labels = {(f"{c}  →  {current[c]}" if current[c] else c): c for c in kept}
            st.caption("Drag the columns into the order you want (left to right = first to last in the file).")
            dragged = sort_items(list(labels), key="ff_sort_" + hashlib.sha1("|".join(kept).encode()).hexdigest()[:12])
            new_order = [labels[d] for d in dragged if d in labels]
            if len(new_order) == len(kept) and new_order != kept:
                st.session_state["ff_pending_order"] = (keep_key, new_order)
                st.rerun()
        else:
            st.caption("Tip: install `streamlit-sortables` for drag & drop. Meanwhile use the tools below or the Order numbers in the Rename tab.")
        picked = st.multiselect("Select columns to move", kept, key=f"ff_move_{gen}", placeholder="Pick one or more columns…")
        b = st.columns(5)
        b[0].button("⤒ Move to top", on_click=_move, args=(keep_key, picked, "top"), disabled=not picked, width="stretch")
        b[1].button("⤓ Move to bottom", on_click=_move, args=(keep_key, picked, "bottom"), disabled=not picked, width="stretch")
        b[2].button("Sort A → Z", on_click=_sort_keep, args=(keep_key, columns, "az"), width="stretch")
        b[3].button("Sort Z → A", on_click=_sort_keep, args=(keep_key, columns, "za"), width="stretch")
        b[4].button("Reset to file order", on_click=_sort_keep, args=(keep_key, columns, "file"), width="stretch")
    with rename_tab:
        grid = pd.DataFrame({"Order": range(1, len(kept) + 1), "Column": kept, "Rename to": [current[c] for c in kept]})
        signature = hashlib.sha1(("|".join(kept) + f"#{st.session_state.get('ff_rn_ver', 0)}").encode()).hexdigest()[:12]
        edited = st.data_editor(grid, key=f"ff_cols_{gen}_{signature}", hide_index=True, width="stretch", disabled=["Column"], num_rows="fixed",
                                column_config={"Order": st.column_config.NumberColumn(min_value=1, step=1, help="Lower numbers come first"),
                                               "Rename to": st.column_config.TextColumn(help="Leave empty to keep the original name")})
        with st.popover("Bulk rename…"):
            st.markdown("**Find & replace in names**")
            f1, f2 = st.columns(2)
            f1.text_input("Find", key="ff_rn_find", placeholder="e.g. Employee ")
            f2.text_input("Replace with", key="ff_rn_repl", placeholder="e.g. EE ")
            st.button("Replace in all kept names", on_click=_find_replace_names, args=(kept,), key="ff_rn_apply")
            st.markdown("**Paste a list of names**")
            st.text_area(f"One name per line, {len(kept)} line(s), in the current column order", key="ff_rn_paste",
                         placeholder="\n".join(kept[:3]) + ("\n…" if len(kept) > 3 else ""), height=150)
            st.button("Apply pasted names", on_click=_paste_names, args=(kept,), key="ff_rn_paste_apply")
            st.button("Clear all renames", on_click=_clear_renames, args=(kept,), key="ff_rn_clear")
        msg = st.session_state.pop("ff_rn_msg", None)
        if msg:
            getattr(st, msg[0])(msg[1])
    final = list(edited.sort_values("Order", kind="stable")["Column"])
    if final != kept:  # Order numbers changed: show the new order everywhere
        st.session_state["ff_pending_order"] = (keep_key, final)
        st.rerun()
    renames = {c: r.strip() for c, r in zip(edited["Column"], edited["Rename to"]) if isinstance(r, str) and r.strip() and r.strip() != c}
    return final, renames


def _load_recipe(gen: int) -> None:
    with st.expander("Saved recipes"):
        loaded = st.file_uploader("Load a recipe (.json)", type=["json"], key="ff_recipe_upload")
        if loaded is not None and st.session_state.get("ff_recipe_id") != loaded.file_id:
            try:
                st.session_state["ff_recipe"] = cleaning.Recipe.from_json(loaded.getvalue())
                st.session_state["ff_recipe_id"] = loaded.file_id
                st.session_state["ff_gen"] = gen + 1
                st.rerun()
            except ValueError as exc:
                st.error(str(exc))
        st.download_button("Save this recipe", _recipe().to_json(), "File Fresh recipe.json", "application/json", key="ff_save_recipe_cols")


def _stage_columns() -> None:
    gen = st.session_state.get("ff_gen", 0)
    _load_recipe(gen)
    names = list(_uploads())
    setup = st.selectbox("Set up columns using", names, key="ff_setup_file") if len(names) > 1 else names[0]
    if len(names) > 1:
        st.caption("Your choices become a recipe that is applied to every file with matching column names.")
    original = _result(setup)[0]
    columns = [str(c) for c in original.columns]
    recipe = _recipe()

    keep_key = f"ff_keep_{setup}_{gen}"
    pending = st.session_state.pop("ff_pending_order", None)
    if pending and pending[0] == keep_key:
        st.session_state[keep_key] = pending[1]  # order changed in the grid below on the last run
    if keep_key not in st.session_state:
        st.session_state[keep_key] = cleaning._resolve(original, recipe.columns)[0] if recipe.columns is not None else list(columns)

    profile = cleaning.column_profile(original)
    query = st.text_input("Find columns", key="ff_col_search", placeholder="Type part of a column name or an example value…")
    if query:
        q = query.casefold()
        profile = profile[profile["Column"].str.casefold().str.contains(q, regex=False) | profile["Example"].str.casefold().str.contains(q, regex=False)]
    matches = list(profile["Column"])
    with_data = list(cleaning.column_profile(original).query("Filled > 0")["Column"])

    b = st.columns(5)
    b[0].button("Select all", on_click=_set_keep, args=(keep_key, columns), width="stretch")
    b[1].button("Deselect all", on_click=_set_keep, args=(keep_key, []), width="stretch")
    b[2].button(f"Add {len(matches)} found" if query else "Add found", on_click=_add_keep, args=(keep_key, matches), disabled=not query, width="stretch")
    b[3].button(f"Remove {len(matches)} found" if query else "Remove found", on_click=_drop_keep, args=(keep_key, matches), disabled=not query, width="stretch")
    b[4].button("Drop empty columns", on_click=_set_keep, args=(keep_key, [c for c in st.session_state[keep_key] if c in with_data] or with_data),
                width="stretch", help="Drops columns that are empty in the preview.")

    kept_now = set(st.session_state[keep_key])
    shown = profile.assign(Keep=profile["Column"].isin(kept_now))[["Keep", "Column", "Filled", "Example"]]
    st.dataframe(shown, width="stretch", hide_index=True, height=min(38 + 35 * max(len(shown), 1), 300),
                 column_config={"Keep": st.column_config.CheckboxColumn(width="small"),
                                "Filled": st.column_config.ProgressColumn("Filled (preview)", format="%d%%", min_value=0, max_value=100, width="small")})
    st.caption(f"{len(matches)} of {len(columns)} column(s) shown · {len(kept_now)} kept · tick boxes are read-only: use the buttons or the list below")

    kept = st.multiselect("Columns to keep (in this order)", columns, key=keep_key, placeholder="Pick the columns you need…")

    renames: dict[str, str] = {}
    final = list(kept)
    if kept:
        with st.expander(f"Arrange & rename the {len(kept)} kept column(s)", expanded=len(kept) <= 30):
            final, renames = _arrange(keep_key, list(kept), columns, gen)
    recipe.columns = None if (final == columns and not renames) else final
    recipe.renames = renames

    final_names = [renames.get(c, c) for c in final]
    problem = ""
    if not final:
        problem = "Keep at least one column."
    elif len({n.casefold() for n in final_names}) != len(final_names):
        problem = "Two columns would end up with the same name. Rename one of them."
    if problem:
        st.error(problem)
    _nav(3, can_next=not problem)


# ---- stage 4: quick clean ----

FILTER_MATCH_LABELS = {"any_of": "is any of", "contains": "contains", "blank": "is blank"}


def _value_options(frame: pd.DataFrame, column: str, limit: int = 300) -> list[str]:
    """Distinct values in the preview, most common first (for the row-filter picker)."""
    if column not in frame.columns:
        return []
    values = frame[column].map(cleaning.display_value)
    return [v for v in values[values != ""].value_counts().index[:limit]]


def _values_key(column: str) -> str:
    return "ff_rf_values_" + hashlib.sha1(column.encode()).hexdigest()[:10]  # per column: old picks never leak across


def _add_filter(column: str) -> None:
    state = st.session_state
    values = [v for v in state.get(_values_key(column), []) if str(v).strip()]
    match = state.get("ff_rf_match", "any_of")
    if match != "blank" and not values:
        state["ff_rf_error"] = "Pick or type at least one value."
        return
    _recipe().row_filters.append({"column": column, "action": state.get("ff_rf_action", "keep"), "match": match,
                                  "values": [] if match == "blank" else values})
    state[_values_key(column)] = []


def _row_filters(original: pd.DataFrame, kept_cols: list[str]) -> None:
    recipe = _recipe()
    title = f"Row filters ({len(recipe.row_filters)} active)" if recipe.row_filters else "Row filters"
    with st.expander(title, expanded=bool(recipe.row_filters)):
        st.caption("Keep or remove rows by what a column holds. Text compares ignore upper/lower case and extra spaces. "
                   "Filters run in order, after find & replace, on the whole file when you export.")
        for i, rule in enumerate(list(recipe.row_filters)):
            a, b, c = st.columns([7, 1, 1], vertical_alignment="center")
            mask = cleaning.filter_mask(original, rule)
            hits = "column not in this file" if mask is None else f"{int(mask.sum()):,} matching row(s) in preview"
            a.markdown(f"{i + 1}. {cleaning.filter_label(rule)}  \n:gray[{hits}]")
            if b.button("↑", key=f"ff_rf_up_{i}", disabled=i == 0, help="Run this filter earlier"):
                recipe.row_filters[i - 1], recipe.row_filters[i] = recipe.row_filters[i], recipe.row_filters[i - 1]
                st.rerun()
            if c.button("✕", key=f"ff_rf_rm_{i}", help="Remove this filter"):
                recipe.row_filters.pop(i)
                st.rerun()
        if not kept_cols:
            return
        c1, c2, c3 = st.columns([2, 1.2, 1.4])
        column = c1.selectbox("Column", kept_cols, key="ff_rf_column")
        c2.selectbox("Rows to", ["keep", "remove"], key="ff_rf_action",
                     format_func=lambda a: "Keep only rows" if a == "keep" else "Remove rows")
        match = c3.selectbox("Where the column", list(FILTER_MATCH_LABELS), key="ff_rf_match", format_func=FILTER_MATCH_LABELS.get)
        if match != "blank":
            options = _value_options(original, column)
            st.multiselect("Values" if match == "any_of" else "Text to look for", options, key=_values_key(column), accept_new_options=True,
                           placeholder="Pick from the preview or type a value and press Enter…",
                           help="Values listed come from the preview rows; type any other value and press Enter.")
        draft = {"column": column, "action": st.session_state.get("ff_rf_action", "keep"), "match": match,
                 "values": st.session_state.get(_values_key(column), [])}
        # Count on the preview as the new filter would see it: cleaned and filtered so far, original names.
        base = cleaning.apply_recipe(original, dataclasses.replace(recipe, renames={}, drop_duplicates=False))[0]
        mask = cleaning.filter_mask(base, draft)
        if mask is not None:
            kept = int(mask.sum()) if draft["action"] == "keep" else len(base) - int(mask.sum())
            st.caption(f"Preview: this filter would keep {kept:,} of {len(base):,} row(s).")
        st.button("Add filter", key="ff_rf_add", on_click=_add_filter, args=(column,), type="primary")
        error = st.session_state.pop("ff_rf_error", None)
        if error:
            st.error(error)

def _stage_clean() -> None:
    recipe = _recipe()
    name = _file_picker("Preview file", "ff_clean_file")
    original, first_clean, _, before_notes, _ = _result(name)  # original table + notes do not depend on the cleaning options
    kept_cols = [str(c) for c in (cleaning._resolve(original, recipe.columns)[0] if recipe.columns is not None else original.columns)]
    left, right = st.columns([1, 1], gap="large")
    with left:
        st.markdown("**Tidy up**")
        recipe.trim_spaces = st.checkbox("Trim extra spaces", value=recipe.trim_spaces)
        recipe.drop_blank_rows = st.checkbox("Remove blank rows", value=recipe.drop_blank_rows)
        recipe.drop_blank_columns = st.checkbox("Remove blank columns", value=recipe.drop_blank_columns)
        recipe.drop_repeated_headers = st.checkbox("Remove repeated header rows", value=recipe.drop_repeated_headers)
        recipe.drop_duplicates = st.checkbox("Remove duplicate rows", value=recipe.drop_duplicates)
        if recipe.drop_duplicates:
            current = [c for c in (cleaning._resolve(original, recipe.duplicate_columns)[0] if recipe.duplicate_columns else []) if c in kept_cols]
            chosen = st.multiselect("Only compare these columns (empty = whole row)", kept_cols, default=current)
            recipe.duplicate_columns = chosen or None
    with right:
        st.markdown("**Smart suggestions**")
        if before_notes:
            for note in before_notes:
                st.markdown(f"- {note}")
        else:
            st.success("Nothing to flag in the preview.")
    with st.expander("Quick fixes (find & replace)"):
        for i, rule in enumerate(list(recipe.replacements)):
            a, b = st.columns([6, 1], vertical_alignment="center")
            mode = "whole cell" if rule.get("whole_cell", True) else "anywhere in cell"
            a.write(f"**{rule['column']}**: “{rule['find']}” → “{rule['replace']}” ({mode})")
            if b.button("Remove", key=f"ff_rm_{i}"):
                recipe.replacements.pop(i)
                st.rerun()
        with st.form("ff_replace_form", clear_on_submit=True):
            c1, c2, c3, c4 = st.columns(4)
            column = c1.selectbox("Column", kept_cols)
            find, repl = c2.text_input("Find"), c3.text_input("Replace with")
            whole = c4.checkbox("Whole cell only", value=True)
            if st.form_submit_button("Add fix") and find:
                recipe.replacements.append({"column": column, "find": find, "replace": repl, "whole_cell": whole})
                st.rerun()
    _row_filters(original, kept_cols)
    _, cleaned, report, _, _ = _result(name)  # after the controls above have updated the recipe
    st.markdown("---")
    if _is_partial(name):
        st.caption(f"Preview of the first {report.rows_in:,} data rows (file ≈{_rows_text(name)} rows). "
                   "The whole file is cleaned with these settings when you download.")
    cols = st.columns(4)
    cols[0].metric("Rows in", f"{report.rows_in:,}")
    cols[1].metric("Rows out", f"{report.rows_out:,}")
    cols[2].metric("Rows removed", f"{report.rows_in - report.rows_out:,}")
    cols[3].metric("Cells changed", f"{report.cells_trimmed + report.cells_replaced:,}")
    for line in report.lines()[1:]:
        st.caption("• " + line)
    after_tab, before_tab = st.tabs(["After (cleaned)", "Before (original)"])
    with after_tab:
        _show(cleaned.head(PREVIEW_ROWS))
    with before_tab:
        _show(original.head(PREVIEW_ROWS))
    st.caption(f"Showing up to {PREVIEW_ROWS} rows.")
    _nav(4, next_label="Export →")


# ---- stage 5: export + handoff (full file is processed only here, on click) ----

def _mark_completed(names: list[str]) -> None:
    for name in names:
        if name in _files():
            _files()[name]["completed"] = True




def _file_bytes(job, fmt: str):
    return _guarded(f"Exporting {job[0].name}", lambda: export.render(_full_clean(*job)[0], fmt))


def _zip_bytes(jobs: dict[str, tuple], fmt: str):
    return _guarded("Exporting the files", lambda: export.zip_files({out: export.render(_full_clean(*job)[0], fmt) for out, job in jobs.items()}))


def _combined_frame(jobs: dict[str, tuple], add_source: bool) -> pd.DataFrame:
    with heavy_job("Combining the files"):
        return combine.combine({name: _full_clean(*job)[0] for name, job in jobs.items()}, add_source=add_source)


def _combined_bytes(jobs: dict[str, tuple], add_source: bool, fmt: str):
    return _guarded("Exporting the combined file", lambda: export.render(_combined_frame(jobs, add_source), fmt))


def _hand_to_audits(target: handoff.AuditTarget, name: str, frame: pd.DataFrame, source_names: list[str],
                    text_source: bool = False) -> None:
    signature = list(target.audit_keys) + ([] if target.audit_keys else ["__portfolio_only__"])
    if st.session_state.get("chosen_signature") != signature:
        clear_uploaded_data()  # audit uploads only; File Fresh state is kept
    for key in AUDITS:
        st.session_state[f"select_{key}"] = key in target.audit_keys
    st.session_state["select_portfolio_only"] = not target.audit_keys
    handoff.to_audit_slot(st.session_state.setdefault("upload_cache", {}), target.slot, name, frame, text_source)
    st.session_state.update({"chosen_audits": list(target.audit_keys), "chosen_portfolio_only": not target.audit_keys,
                             "chosen_signature": signature, "workflow_stage": 2})
    _mark_completed(source_names)


def _stage_export() -> None:
    _show_refusal()
    names = list(_uploads())
    big = any((_rows_of(n) or 0) > BIG_FILE_ROWS for n in names)
    fmt = st.radio("Format", ["csv", "xlsx"] if big else ["xlsx", "csv"], horizontal=True,
                   format_func=lambda f: "Excel (.xlsx)" if f == "xlsx" else "CSV (.csv)")
    if big and fmt == "xlsx":
        st.info("Large file: Excel output can take a while. CSV is much faster and opens in Excel too.")
    mime = XLSX_MIME if fmt == "xlsx" else "text/csv"
    jobs: dict[str, tuple] = {}
    st.markdown("**Your files**")
    st.caption("Each file is read in full and cleaned when you click Download.")
    for name in names:
        try:
            original, cleaned, report, _, _ = _result(name)
        except (InputFileError, ValueError) as exc:
            st.error(f"{name}: {exc}")
            continue
        jobs[name] = _full_job(name)
        out_name = export.fresh_name(name, fmt)
        a, b, c = st.columns([4, 3, 1.6], vertical_alignment="center")
        a.write(f"**{out_name}**")
        size = f"≈{_rows_text(name)} rows in" if _is_partial(name) else f"{report.rows_out:,} row(s)"
        b.caption(f"{_status(name)} · {size} · {len(cleaned.columns)} column(s)" + (f" · missing: {', '.join(report.missing_columns)}" if report.missing_columns else ""))
        c.download_button("Download", _file_bytes(jobs[name], fmt), out_name, mime, key=f"ff_dl_{name}",
                          on_click=_mark_completed, args=([name],), width="stretch")
        _memory_hint(name)
        if fmt == "xlsx" and (_rows_of(name) or 0) > EXCEL_MAX_ROWS:
            st.warning(f"{name} has more rows than one Excel sheet holds ({EXCEL_MAX_ROWS - 1:,}). Choose CSV, or add row filters.")
    if len(jobs) > 1:
        st.download_button("Download all (ZIP)", _zip_bytes({export.fresh_name(n, fmt): j for n, j in jobs.items()}, fmt),
                           "File Fresh - cleaned files.zip", "application/zip", on_click=_mark_completed, args=(list(jobs),), type="primary")
    previews = {n: _result(n)[1] for n in jobs}
    can_join = False
    add_source = True
    if len(jobs) > 1:
        can_join, why = combine.can_combine(previews)
        with st.expander("Quick Combine", expanded=can_join):
            if not can_join:
                st.info("These files can't be merged yet: " + why)
            else:
                add_source = st.checkbox("Add a 'Source File' column", value=True)
                label = f"Combined - Fresh.{fmt}"
                st.caption("All files are stacked into one table using the first file's column order.")
                st.download_button(f"Download {label}", _combined_bytes(jobs, add_source, fmt), label, mime, key="ff_dl_combined",
                                   on_click=_mark_completed, args=(list(jobs),))
    with st.expander("Continue in another tool"):
        sources = list(jobs) + (["Combined"] if can_join else [])
        source = st.selectbox("Send", sources, key="ff_handoff_source")
        send_name = "Combined - Fresh.xlsx" if source == "Combined" else export.fresh_name(source, "xlsx")
        source_names = list(jobs) if source == "Combined" else [source]
        targets = handoff.audit_targets()
        choice = st.selectbox("To", ["HR Data Toolbox (working file)"] + [t.label for t in targets], key="ff_handoff_target")
        text_source = all(n.lower().endswith(".csv") for n in source_names)
        if st.button("Send and open", type="primary"):
            try:
                with heavy_job("Sending the cleaned table"), st.spinner("Cleaning the full file…"):
                    frame = _combined_frame(jobs, add_source) if source == "Combined" else _full_clean(*jobs[source])[0]
                    if choice.startswith("HR Data Toolbox"):
                        handoff.to_hr_working_file(st.session_state, send_name, frame)
                        _mark_completed(source_names)
                        page_key = "hr"
                    else:
                        _hand_to_audits(next(t for t in targets if t.label == choice), send_name, frame, source_names, text_source)
                        page_key = "audits"
                    del frame
                    _full_clean.cache_clear()  # the other tool now holds its own copy; free this one
                st.switch_page(st.session_state["_pages"][page_key])
            except (InputFileError, ValueError) as exc:
                st.error(str(exc))
        st.caption("The cleaned table is passed in memory; nothing is written to disk. "
                   + ("CSV files go to the audits as CSV (fast, no Excel row limit)." if text_source
                      else "Excel files go across as Excel so dates and numbers keep their types."))
    st.download_button("Save this recipe for next time", _recipe().to_json(), "File Fresh recipe.json", "application/json", key="ff_save_recipe_export")
    _nav(5)


def page() -> None:
    apply_styles()
    hero("✨ File Fresh", "Find the table, keep what you need, tidy it up, export. Files stay in this browser session's memory.")
    stage = st.session_state.get("ff_stage", 1)
    if stage > 1 and not _uploads():
        stage = st.session_state["ff_stage"] = 1
    _pills(stage)
    {1: _stage_upload, 2: _stage_confirm, 3: _stage_columns, 4: _stage_clean, 5: _stage_export}[stage]()

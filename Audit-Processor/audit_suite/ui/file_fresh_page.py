"""File Fresh page: Upload → Confirm Table → Choose Columns → Quick Clean → Export."""
from __future__ import annotations


import pandas as pd
import streamlit as st
from openpyxl.utils import get_column_letter

from ..audits.registry import AUDITS
from ..common.excel import XLSX_MIME
from ..common.files import InputFileError, MemoryUpload, validate_upload
from ..file_fresh import cleaning, combine, export, handoff, table
from .common import apply_styles, clear_uploaded_data, hero

STEPS = ("1. Upload", "2. Confirm table", "3. Choose columns", "4. Quick clean", "5. Export")
UPLOAD_TYPES = ("csv", "xlsx", "xlsm", "xls")
PREVIEW_ROWS = 200
READY, REVIEW, DONE = "Ready", "Needs Review", "Completed"
STATE_KEYS = ("ff_stage", "ff_uploads", "ff_files", "ff_recipe", "ff_gen", "ff_recipe_id", "ff_setup_file",
              "ff_handoff_hr", "ff_handoff_msg")


def clear_file_fresh_data() -> None:
    """Forget every File Fresh upload, recipe and result for this browser session."""
    for key in list(st.session_state):
        if key in STATE_KEYS or str(key).startswith(("ff_hdr_", "ff_pick_", "ff_cols_", "ff_sheet_")):
            st.session_state.pop(key, None)


# ---- cached heavy work (in memory only; ttl matches the rest of the app) ----

@st.cache_data(show_spinner=False, max_entries=12, ttl=3600)
def _sheets(name: str, data: bytes) -> list[str]:
    return table.sheet_names(MemoryUpload(name, data))


@st.cache_data(show_spinner=False, max_entries=12, ttl=3600)
def _raw(name: str, data: bytes, sheet: str | None) -> list[list[object]]:
    return table.read_sheet_raw(MemoryUpload(name, data), sheet)


@st.cache_data(show_spinner=False, max_entries=24, ttl=3600)
def _cleaned(name: str, data: bytes, sheet: str | None, header_row: int, recipe_json: str):
    raw = _raw(name, data, sheet)
    original = table.build_table(raw, header_row)
    out, report = cleaning.apply_recipe(original, cleaning.Recipe.from_json(recipe_json))
    left = out.copy()
    left.attrs["duplicate_headers"] = []  # already renamed; not a remaining issue
    return original, out, report, cleaning.suggestions(original), cleaning.suggestions(left)


@st.cache_data(show_spinner=False, max_entries=24, ttl=3600)
def _export_bytes(name: str, data: bytes, sheet: str | None, header_row: int, recipe_json: str, fmt: str) -> bytes:
    return export.render(_cleaned(name, data, sheet, header_row, recipe_json)[1], fmt)


# ---- state helpers ----

def _recipe() -> cleaning.Recipe:
    return st.session_state.setdefault("ff_recipe", cleaning.Recipe())


def _files() -> dict[str, dict]:
    return st.session_state.setdefault("ff_files", {})


def _uploads() -> dict[str, MemoryUpload]:
    return st.session_state.setdefault("ff_uploads", {})


def _go(stage: int) -> None:
    st.session_state["ff_stage"] = stage


def _sheet_of(name: str) -> str | None:
    return _files()[name].get("sheet")


def _header_state(name: str):
    """(raw rows, 0-based header row, guessed row, confidence) for a file."""
    upload, sheet = _uploads()[name], _sheet_of(name)
    raw = _raw(name, upload.data, sheet)
    guess, confidence = table.guess_header_row(raw)
    chosen = st.session_state.get(f"ff_hdr_{name}_{sheet}", guess + 1) - 1
    return raw, min(max(chosen, 0), max(len(raw) - 1, 0)), guess, confidence


def _result(name: str):
    upload, sheet = _uploads()[name], _sheet_of(name)
    _, header_row, _, _ = _header_state(name)
    return _cleaned(name, upload.data, sheet, header_row, _recipe().to_json())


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


# ---- stage 1: upload ----

def _stage_upload() -> None:
    uploaded = st.file_uploader("Drop one or more Excel / CSV files", type=list(UPLOAD_TYPES), accept_multiple_files=True, key="ff_uploader")
    for item in uploaded or []:
        try:
            upload = validate_upload(item.name, item.getvalue())
        except InputFileError as exc:
            st.error(str(exc))
            continue
        existing = _uploads().get(upload.name)
        if existing is None or existing.data != upload.data:
            _uploads()[upload.name] = upload
            _files()[upload.name] = {"sheet": None, "confirmed": False, "completed": False}
    if not _uploads():
        st.info("Upload a file to find its table, pick columns, tidy it up and export it.")
        return
    rows = []
    for name in list(_uploads()):
        try:
            sheets = _sheets(name, _uploads()[name].data)
            if _files()[name]["sheet"] not in sheets:
                _files()[name]["sheet"] = sheets[0]
            raw, header_row, _, _ = _header_state(name)
            rows.append({"File": name, "Sheet": _sheet_of(name), "Header row": header_row + 1, "Rows": max(len(raw) - header_row - 1, 0), "Status": _status(name)})
        except (InputFileError, ValueError) as exc:
            st.error(f"{name}: {exc}")
            _uploads().pop(name, None)
            _files().pop(name, None)
    if rows:
        _show(pd.DataFrame(rows))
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
    sheets = _sheets(name, _uploads()[name].data)
    if len(sheets) > 1:
        _files()[name]["sheet"] = st.selectbox("Worksheet", sheets, index=sheets.index(_sheet_of(name)), key=f"ff_sheet_{name}")
    sheet = _sheet_of(name)
    raw, header_row, guess, confidence = _header_state(name)
    if confidence == "high":
        st.success(f"Table starts at row {guess + 1} (highlighted). Click a different row if that's wrong.")
    else:
        st.warning("I'm not sure where the table starts. Click the header row in the preview.")
    scan = raw[:table.SCAN_ROWS]
    width = max((len(r) for r in scan), default=1)
    preview = pd.DataFrame([[("" if v is None or (not isinstance(v, str) and pd.isna(v)) else str(v)) for v in r] + [""] * (width - len(r)) for r in scan],
                           columns=[get_column_letter(i + 1) for i in range(width)])
    preview.insert(0, "Row", range(1, len(scan) + 1))
    styled = preview.style.apply(lambda _row: ["background-color:#DCEBF6;font-weight:700" if _row["Row"] == header_row + 1 else "" for _ in _row], axis=1)
    pick_key = f"ff_pick_{name}_{sheet}"
    st.dataframe(styled, width="stretch", hide_index=True, key=pick_key, on_select=lambda: _pick_header(name, sheet, pick_key),
                 selection_mode="single-row", height=330)
    hdr_key = f"ff_hdr_{name}_{sheet}"
    st.session_state.setdefault(hdr_key, guess + 1)
    st.number_input("Header row number", min_value=1, max_value=max(len(raw), 1), step=1, key=hdr_key,
                    on_change=_confirm_on_change, args=(name,), help="Same as clicking the row above.")
    try:
        frame = table.build_table(raw, header_row)
        st.caption(f"{len(frame):,} data row(s) · {len(frame.columns)} column(s): " + ", ".join(map(str, frame.columns[:12])) + ("…" if len(frame.columns) > 12 else ""))
    except InputFileError as exc:
        st.error(str(exc))
    if not _files()[name].get("confirmed") and st.button("Looks right ✓", key=f"ff_ok_{name}"):
        _files()[name]["confirmed"] = True
        st.rerun()
    _nav(2)


# ---- stage 3: choose columns ----

def _columns_editor_df(setup: str) -> pd.DataFrame:
    """Starting grid for the setup file, honouring a loaded recipe."""
    _, header_row, _, _ = _header_state(setup)
    columns = [str(c) for c in table.build_table(_raw(setup, _uploads()[setup].data, _sheet_of(setup)), header_row).columns]
    recipe = _recipe()
    ordered, keep = columns, {c: True for c in columns}
    if recipe.columns is not None:
        wanted, _ = cleaning._resolve(pd.DataFrame(columns=columns), recipe.columns)
        ordered = wanted + [c for c in columns if c not in wanted]
        keep = {c: c in wanted for c in columns}
    rename_lookup = {cleaning.normalize_header(k): v for k, v in recipe.renames.items()}
    return pd.DataFrame({"Keep": [keep[c] for c in ordered], "Order": list(range(1, len(ordered) + 1)), "Column": ordered,
                         "Rename to": [rename_lookup.get(cleaning.normalize_header(c), "") for c in ordered]})


def _stage_columns() -> None:
    names = list(_uploads())
    setup = st.selectbox("Set up columns using", names, key="ff_setup_file") if len(names) > 1 else names[0]
    if len(names) > 1:
        st.caption("Your choices become a recipe that is applied to every file with matching column names.")
    gen = st.session_state.get("ff_gen", 0)
    editor_key = f"ff_cols_{setup}_{gen}"
    grid_key = f"{editor_key}_grid"
    if grid_key not in st.session_state:
        st.session_state[grid_key] = _columns_editor_df(setup)
    edited = st.data_editor(
        st.session_state[grid_key], key=editor_key, hide_index=True, width="stretch", disabled=["Column"], num_rows="fixed",
        column_config={"Keep": st.column_config.CheckboxColumn(help="Untick to leave this column out"),
                       "Order": st.column_config.NumberColumn(min_value=1, step=1, help="Lower numbers come first"),
                       "Rename to": st.column_config.TextColumn(help="Leave empty to keep the original name")})
    kept = edited[edited["Keep"]].sort_values("Order", kind="stable")
    original_order = list(st.session_state[grid_key]["Column"])
    all_in_order = list(kept["Column"]) == original_order  # every column kept, same order
    renames = {c: r.strip() for c, r in zip(edited["Column"], edited["Rename to"]) if isinstance(r, str) and r.strip() and r.strip() != c}
    recipe = _recipe()
    recipe.columns = None if (all_in_order and not renames) else list(kept["Column"])
    recipe.renames = renames
    final_names = [renames.get(c, c) for c in kept["Column"]]
    problem = ""
    if not len(kept):
        problem = "Keep at least one column."
    elif len({n.casefold() for n in final_names}) != len(final_names):
        problem = "Two columns would end up with the same name. Rename one of them."
    if problem:
        st.error(problem)
    else:
        st.caption(f"{len(kept)} of {len(edited)} column(s) kept: " + ", ".join(final_names[:10]) + ("…" if len(final_names) > 10 else ""))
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
        st.download_button("Save this recipe", recipe.to_json(), "File Fresh recipe.json", "application/json", key="ff_save_recipe_cols")
    _nav(3, can_next=not problem)


# ---- stage 4: quick clean ----

def _stage_clean() -> None:
    recipe = _recipe()
    name = _file_picker("Preview file", "ff_clean_file")
    original, _, _, before_notes, _ = _result(name)  # original table + notes do not depend on the recipe
    left, right = st.columns([1, 1], gap="large")
    with left:
        st.markdown("**Tidy up**")
        recipe.trim_spaces = st.checkbox("Trim extra spaces", value=recipe.trim_spaces)
        recipe.drop_blank_rows = st.checkbox("Remove blank rows", value=recipe.drop_blank_rows)
        recipe.drop_blank_columns = st.checkbox("Remove blank columns", value=recipe.drop_blank_columns)
        recipe.drop_repeated_headers = st.checkbox("Remove repeated header rows", value=recipe.drop_repeated_headers)
        recipe.drop_duplicates = st.checkbox("Remove duplicate rows", value=recipe.drop_duplicates)
        if recipe.drop_duplicates:
            options = [str(c) for c in original.columns]
            current = cleaning._resolve(original, recipe.duplicate_columns)[0] if recipe.duplicate_columns else []
            chosen = st.multiselect("Only compare these columns (empty = whole row)", options, default=current)
            recipe.duplicate_columns = chosen or None
    with right:
        st.markdown("**Smart suggestions**")
        if before_notes:
            for note in before_notes:
                st.markdown(f"- {note}")
        else:
            st.success("Nothing to flag in this file.")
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
            column = c1.selectbox("Column", [str(c) for c in original.columns])
            find, repl = c2.text_input("Find"), c3.text_input("Replace with")
            whole = c4.checkbox("Whole cell only", value=True)
            if st.form_submit_button("Add fix") and find:
                recipe.replacements.append({"column": column, "find": find, "replace": repl, "whole_cell": whole})
                st.rerun()
    _, cleaned, report, _, _ = _result(name)  # after the controls above have updated the recipe
    st.markdown("---")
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


# ---- stage 5: export + handoff ----

def _mark_completed(names: list[str]) -> None:
    for name in names:
        if name in _files():
            _files()[name]["completed"] = True


def _hand_to_audits(target: handoff.AuditTarget, name: str, frame: pd.DataFrame, source_names: list[str]) -> None:
    signature = list(target.audit_keys) + ([] if target.audit_keys else ["__portfolio_only__"])
    if st.session_state.get("chosen_signature") != signature:
        clear_uploaded_data()  # audit uploads only; File Fresh state is kept
    for key in AUDITS:
        st.session_state[f"select_{key}"] = key in target.audit_keys
    st.session_state["select_portfolio_only"] = not target.audit_keys
    handoff.to_audit_slot(st.session_state.setdefault("upload_cache", {}), target.slot, name, frame)
    st.session_state.update({"chosen_audits": list(target.audit_keys), "chosen_portfolio_only": not target.audit_keys,
                             "chosen_signature": signature, "workflow_stage": 2})
    _mark_completed(source_names)


def _stage_export() -> None:
    names = list(_uploads())
    fmt = st.radio("Format", ["xlsx", "csv"], horizontal=True, format_func=lambda f: "Excel (.xlsx)" if f == "xlsx" else "CSV (.csv)")
    mime = XLSX_MIME if fmt == "xlsx" else "text/csv"
    recipe_json = _recipe().to_json()
    outputs: dict[str, bytes] = {}
    frames: dict[str, pd.DataFrame] = {}
    for name in names:
        try:
            _, header_row, _, _ = _header_state(name)
            data, sheet = _uploads()[name].data, _sheet_of(name)
            frames[name] = _result(name)[1]
            outputs[export.fresh_name(name, fmt)] = _export_bytes(name, data, sheet, header_row, recipe_json, fmt)
        except (InputFileError, ValueError) as exc:
            st.error(f"{name}: {exc}")
    st.markdown("**Your files**")
    for (out_name, payload), name in zip(outputs.items(), frames):
        report = _result(name)[2]
        a, b, c = st.columns([4, 3, 1.6], vertical_alignment="center")
        a.write(f"**{out_name}**")
        b.caption(f"{_status(name)} · {report.rows_out:,} row(s) × {len(frames[name].columns)} column(s)" + (f" · missing: {', '.join(report.missing_columns)}" if report.missing_columns else ""))
        c.download_button("Download", payload, out_name, mime, key=f"ff_dl_{name}", on_click=_mark_completed, args=([name],), width="stretch")
    if len(outputs) > 1:
        st.download_button("Download all (ZIP)", export.zip_files(outputs), "File Fresh - cleaned files.zip", "application/zip",
                           on_click=_mark_completed, args=(list(frames),), type="primary")
    combined = None
    if len(frames) > 1:
        ok, why = combine.can_combine(frames)
        with st.expander("Quick Combine", expanded=ok):
            if not ok:
                st.info("These files can't be merged yet: " + why)
            else:
                add_source = st.checkbox("Add a 'Source File' column", value=True)
                combined = combine.combine(frames, add_source=add_source)
                st.caption(f"{len(combined):,} row(s) from {len(frames)} file(s).")
                label = f"Combined - Fresh.{fmt}"
                st.download_button(f"Download {label}", export.render(combined, fmt), label, mime, key="ff_dl_combined",
                                   on_click=_mark_completed, args=(list(frames),))
    with st.expander("Continue in another tool"):
        sources = dict(frames)
        if combined is not None:
            sources["Combined"] = combined
        source = st.selectbox("Send", list(sources), key="ff_handoff_source")
        send_name = "Combined - Fresh.xlsx" if source == "Combined" else export.fresh_name(source, "xlsx")
        source_names = list(frames) if source == "Combined" else [source]
        targets = handoff.audit_targets()
        choice = st.selectbox("To", ["HR Data Toolbox (working file)"] + [t.label for t in targets], key="ff_handoff_target")
        if st.button("Send and open", type="primary"):
            if choice.startswith("HR Data Toolbox"):
                handoff.to_hr_working_file(st.session_state, send_name, sources[source])
                _mark_completed(source_names)
                st.switch_page(st.session_state["_pages"]["hr"])
            else:
                _hand_to_audits(next(t for t in targets if t.label == choice), send_name, sources[source], source_names)
                st.switch_page(st.session_state["_pages"]["audits"])
        st.caption("The cleaned table is passed in memory; nothing is written to disk.")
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

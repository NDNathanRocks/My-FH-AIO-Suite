"""HR Data Toolbox page (ported from HR Data Toolbox Web v1.3).

Stage 16 (Dec 2026): the download holds only the working file's columns plus the added columns;
match information is on the page and in a separate match report. Lookups can cascade: a lookup's
identifier can be a column another lookup adds (EE ID -> Email from File B -> Manager from File C).
"""
from __future__ import annotations

import html
import json
from datetime import datetime

import streamlit as st

from ..common.excel import XLSX_MIME
from ..common.files import InputFileError, MemoryUpload, validate_upload
from ..common.resources import ensure_memory, heavy_job
from ..config import FILE_FRESH_MAX_UPLOAD_BYTES, MAX_UPLOAD_BYTES
from ..file_fresh.handoff import HR_SESSION_KEY
from ..hr_toolbox import load, process, sheets
from ..hr_toolbox.engine import cascade_ref, is_cascade, processing_order
from .common import apply_styles, counts_row, hero, screen_rows

HR_TYPES = ("xlsx", "xlsm", "xls", "csv")
MATCH_LABELS = {"Exact + standardized": "standardized", "Exact only": "exact", "Exact + standardized + soft contains": "soft"}
CONFLICT_LABELS = {"Create a separate column": "separate", "Use first nonblank value": "first_nonblank", "Combine values": "combine"}
DUPLICATE_LABELS = {"List all matching values": "list", "Use first match": "first", "Use last match": "last", "Stop and report": "error"}
CASCADE_MARK = "🔗 "

CAPABILITIES = (
    ("🗂️", "Many lookup files", "Enrich one working file from any number of Excel/CSV lookups in a single run."),
    ("🔗", "Cascade matching", "Chain lookups: EE ID → Email (File B) → Manager (File C). Use any column another lookup adds."),
    ("🎯", "Per-lookup keys", "Each lookup has its own identifier, including composite keys (EE ID + Date)."),
    ("🧠", "Smart matching", "Exact, standardized (spaces, case, 7.0 = 7, dates) or soft contains (012345 ↔ 012345 - PC RMH)."),
    ("🧮", "Duplicates handled", "List all values, first, last or stop - with counts of duplicate keys per file."),
    ("📄", "Clean download", "Your original columns + the added ones. Match details stay on screen and in a separate report."),
)

HR_CSS = """
<style>
.hr-caps{display:grid;grid-template-columns:repeat(auto-fit,minmax(230px,1fr));gap:.6rem;margin:.2rem 0 1rem}
.hr-cap{padding:.7rem .85rem;border:1px solid #D7E1E8;border-radius:12px;background:#fff;box-shadow:0 2px 8px rgba(25,60,86,.05)}
.hr-cap.new{border-color:#7FB3D5;background:linear-gradient(120deg,#F2F8FD,#FFFFFF)}
.hr-cap b{color:#1E3040;font-size:.92rem}.hr-cap p{margin:.25rem 0 0;color:#586B79;font-size:.8rem;line-height:1.3}
.hr-badge{display:inline-block;margin-left:.35rem;padding:0 .4rem;border-radius:8px;background:#194762;color:#fff;font-size:.65rem;vertical-align:middle}
.hr-flow{display:flex;flex-wrap:wrap;align-items:center;gap:.35rem;padding:.6rem .75rem;margin:.25rem 0;border:1px solid #D7E1E8;border-radius:10px;background:#F7FAFC}
.hr-node{padding:.25rem .6rem;border-radius:8px;background:#fff;border:1px solid #C9D7E2;font-size:.82rem;color:#1E3040}
.hr-node.work{background:#EAF7F1;border-color:#A8D5BF}.hr-node.add{background:#FFF8EC;border-color:#EBCB95}
.hr-arrow{color:#586B79;font-size:.78rem}
</style>
"""


def display_frame(frame, **kwargs):
    preview = frame.copy()
    for column in preview.columns:
        if preview[column].dtype == "object":
            preview[column] = preview[column].astype("string").fillna("")  # blanks, not "None"
    st.dataframe(preview, width="stretch", hide_index=True, **kwargs)


def _stream(uploaded):
    # A table handed over from File Fresh was already accepted there (500 MB limit).
    limit = FILE_FRESH_MAX_UPLOAD_BYTES if isinstance(uploaded, MemoryUpload) else MAX_UPLOAD_BYTES
    return validate_upload(uploaded.name, uploaded.getvalue(), allowed=HR_TYPES, max_bytes=limit).stream()


def _run_memory(working, lookup_specs) -> int:
    """Rough peak memory of an enrichment: copies of the working table plus key work per lookup."""
    size = int(working.memory_usage(deep=True).sum())
    return 4 * size + sum(2 * int(s["data"].memory_usage(deep=True).sum()) for s in lookup_specs)


def _file_key(uploaded) -> str:
    """Stable id of one uploaded file for this session (new upload = new id)."""
    file_id = getattr(uploaded, "file_id", None)
    return str(file_id) if file_id else f"mem:{id(uploaded)}:{len(uploaded.getvalue())}"


def _open(uploaded, sheet_label: str, sheet_key: str):
    """(sheet names, table) for an upload, read once per file + sheet and kept for this session.

    Without this every click re-read every file (seconds per rerun on big files).
    """
    cache = st.session_state.setdefault("hr_frames", {})
    key = _file_key(uploaded)
    if (key, None) not in cache:
        cache[(key, None)] = sheets(_stream(uploaded))
    names = cache[(key, None)]
    sheet = st.selectbox(sheet_label, names, key=sheet_key)
    if (key, sheet) not in cache:
        with st.spinner(f"Reading {uploaded.name}…"):
            cache[(key, sheet)] = load(_stream(uploaded), sheet)
    return names, cache[(key, sheet)]


def _forget_other_files(uploads) -> None:
    """Drop cached tables of files that are no longer uploaded (frees their memory)."""
    keep = {_file_key(u) for u in uploads if u is not None}
    cache = st.session_state.get("hr_frames", {})
    for cached in [k for k in cache if k[0] not in keep]:
        del cache[cached]


def _capabilities():
    cards = "".join(
        f'<div class="hr-cap{" new" if title == "Cascade matching" else ""}"><b>{icon} {title}</b>'
        f'{"<span class=hr-badge>NEW</span>" if title == "Cascade matching" else ""}<p>{html.escape(text)}</p></div>'
        for icon, title, text in CAPABILITIES)
    st.markdown(f'<div class="hr-caps">{cards}</div>', unsafe_allow_html=True)


def _planned_outputs(lookup_files) -> dict[int, list[str]]:
    """Output column names each lookup will add, read from the widgets' current state.

    Widget values are already in session_state when the script starts, so a lookup further down
    the page can still offer them as cascade identifiers above it.
    """
    planned = {}
    for j, _ in enumerate(lookup_files):
        outputs = []
        for k, field in enumerate(st.session_state.get(f"hr_fields_{j}", []) or []):
            name = str(st.session_state.get(f"hr_output_{j}_{k}", field) or field).strip() or field
            if name not in outputs:
                outputs.append(name)
        planned[j] = outputs
    return planned


def _cascade_options(index, lookup_files, planned) -> dict[str, dict]:
    """{label: cascade ref} for columns other lookups add."""
    options = {}
    for j, outputs in planned.items():
        if j == index:
            continue
        for output in outputs:
            options[f"{CASCADE_MARK}{output} · from {j + 1}. {lookup_files[j].name}"] = cascade_ref(j, output)
    return options


def _keep_valid(key, options):
    """Drop stale choices (e.g. a cascade column removed from another lookup) before the widget renders."""
    if key in st.session_state:
        st.session_state[key] = [v for v in st.session_state[key] if v in options]


def _default_lookup_column(working_label, ref, columns, key_index):
    target = ref["output"] if ref else working_label
    folded = {c.casefold(): c for c in columns}
    if target in columns:
        return columns.index(target)
    if target.casefold() in folded:
        return columns.index(folded[target.casefold()])
    return min(key_index, max(len(columns) - 1, 0))


def _lookup_config(index, uploaded, working_columns, cascade):
    with st.expander(f"{index + 1}. {uploaded.name}", expanded=True):
        try:
            _, frame = _open(uploaded, "Worksheet", f"hr_sheet_{index}")
            sheet = st.session_state.get(f"hr_sheet_{index}")
        except InputFileError as exc:
            st.error(str(exc))
            return None, None
        except Exception as exc:
            st.error(f"Could not open {uploaded.name}: {exc}")
            return None, None
        columns = list(frame.columns)
        st.caption(f"{len(frame):,} row(s) · {len(columns)} column(s)")
        options = working_columns + list(cascade)
        key_widget = f"hr_input_keys_{index}"
        _keep_valid(key_widget, options)
        input_labels = st.multiselect(
            "Working-file identifier field(s) for this lookup", options,
            default=[working_columns[min(index, len(working_columns) - 1)]] if working_columns else [],
            key=key_widget,
            help="Usually one field. Select multiple fields only when this lookup needs a composite key. "
                 f"Options starting with {CASCADE_MARK.strip()} are columns another lookup adds (cascade match).")
        if not cascade and index > 0:
            st.caption(f"{CASCADE_MARK}Tip: once another lookup adds a field (e.g. Email), it appears here so this "
                       "file can match on it.")
        input_keys = [cascade.get(label, label) for label in input_labels]
        selected_keys = []
        if input_labels:
            st.caption("Map each selected identifier to the corresponding lookup-file field.")
            key_cols = st.columns(min(len(input_labels), 3))
            for key_index, label in enumerate(input_labels):
                ref = cascade.get(label)
                shown = f"{CASCADE_MARK}{ref['output']}" if ref else label
                with key_cols[key_index % len(key_cols)]:
                    selected_keys.append(st.selectbox(f"{shown} maps to", columns,
                                                      index=_default_lookup_column(label, ref, columns, key_index),
                                                      key=f"hr_key_{index}_{key_index}"))
        match_label = st.selectbox("Match method", list(MATCH_LABELS), key=f"hr_match_mode_{index}",
                                   help="Soft contains lets 012345 match 012345 - PC RMH after lowercasing and removing whitespace.")
        match_mode = MATCH_LABELS[match_label]
        if match_mode == "soft":
            st.warning("Soft matching can produce more than one possible key. Review the match status on the page "
                       "or in the match report.")
        available = [c for c in columns if c not in selected_keys]
        _keep_valid(f"hr_fields_{index}", available)
        chosen = st.multiselect("Fields to add", available, key=f"hr_fields_{index}")
        field_specs = []
        for field_index, field in enumerate(chosen):
            a, b, c = st.columns([2, 2, 2])
            a.text_input("Source field", field, disabled=True, key=f"hr_source_{index}_{field_index}")
            output_name = b.text_input("Output column", field, key=f"hr_output_{index}_{field_index}")
            conflict = c.selectbox("If output already exists", list(CONFLICT_LABELS), key=f"hr_conflict_{index}_{field_index}")
            field_specs.append({"source": field, "output": output_name, "conflict": CONFLICT_LABELS[conflict]})
    spec = {"name": uploaded.name, "data": frame, "input_keys": input_keys, "keys": selected_keys, "fields": field_specs, "match_mode": match_mode}
    profile = {"file": uploaded.name, "sheet": sheet, "working_keys": input_keys, "lookup_keys": selected_keys,
               "match_mode": match_mode, "fields": field_specs}
    return spec, profile


def _flow(specs, positions):
    """One line per lookup, in the order they will run: identifier → file → added fields."""
    try:
        order = processing_order(specs)
    except ValueError as exc:
        st.error(str(exc))
        return False
    lines = []
    for i in order:
        spec = specs[i]
        keys = []
        for key in spec["input_keys"]:
            if is_cascade(key):
                origin = positions[key["lookup"]] if key["lookup"] < len(positions) else "?"
                keys.append(f'<span class="hr-node add">{CASCADE_MARK}{html.escape(key["output"])} <small>(from {origin})</small></span>')
            else:
                keys.append(f'<span class="hr-node work">{html.escape(str(key))}</span>')
        adds = ", ".join(html.escape(f["output"] or f["source"]) for f in spec["fields"]) or "—"
        lines.append(f'<div class="hr-flow">{" + ".join(keys) or "<i>no identifier</i>"}'
                     f'<span class="hr-arrow">→ matched in</span><span class="hr-node"><b>{html.escape(spec["name"])}</b></span>'
                     f'<span class="hr-arrow">→ adds</span><span class="hr-node add">{adds}</span></div>')
    st.markdown("".join(lines), unsafe_allow_html=True)
    return True


def _start():
    st.session_state["hr_running"] = True


def page():
    apply_styles()
    st.markdown(HR_CSS, unsafe_allow_html=True)
    hero("🧰 HR Data Toolbox", "Local multi-file matching with cascade lookups. Output is always Excel.")
    _capabilities()
    working_file = st.file_uploader("Working file", type=list(HR_TYPES), key="hr_working")
    handed_off = st.session_state.get(HR_SESSION_KEY)
    if working_file is None and handed_off is not None:
        working_file = handed_off
        info, clear = st.columns([5, 1], vertical_alignment="center")
        info.info(f"Using the cleaned file from File Fresh: {handed_off.name}. Upload a file above to use a different one.")
        if clear.button("Discard", key="hr_discard_handoff"):
            st.session_state.pop(HR_SESSION_KEY, None)
            st.rerun()
    lookup_files = st.file_uploader("Lookup files", type=list(HR_TYPES), accept_multiple_files=True, key="hr_lookups")
    if not working_file or not lookup_files:
        st.info("Upload one working file and at least one lookup file to continue.")
        return
    _forget_other_files([working_file, *lookup_files])
    try:
        _, working = _open(working_file, "Working-file worksheet", "hr_working_sheet")
        working_sheet = st.session_state.get("hr_working_sheet")
    except Exception as exc:
        st.error(f"Could not open the working file: {exc}")
        return
    working_columns = list(working.columns)
    st.caption(f"Working file: {len(working):,} row(s) · {len(working_columns)} column(s)")

    st.markdown("### Lookup configuration")
    st.caption("Choose the identifier for every lookup: a working-file column, or (cascade) a column another lookup adds. "
               "For example File B matches EE ID and adds Email; File C then matches that Email and adds Manager Name.")
    planned = _planned_outputs(lookup_files)
    lookup_specs, profile_lookups, positions, unreadable = [], [], [], 0
    for index, uploaded in enumerate(lookup_files):
        spec, profile = _lookup_config(index, uploaded, working_columns, _cascade_options(index, lookup_files, planned))
        if spec is None:
            unreadable += 1
            continue
        lookup_specs.append(spec)
        profile_lookups.append(profile)
        positions.append(index)
    # cascade refs point at upload positions; re-index them to the readable specs' positions
    to_spec = {pos: n for n, pos in enumerate(positions)}
    for spec in lookup_specs:
        spec["input_keys"] = [dict(k, lookup=to_spec.get(k["lookup"], -1)) if is_cascade(k) else k for k in spec["input_keys"]]
    labels = [f"{pos + 1}. {lookup_files[pos].name}" for pos in positions]

    st.markdown("#### Match flow")
    flow_ok = _flow(lookup_specs, labels) if lookup_specs else False

    with st.expander("Duplicate and output options"):
        case_sensitive = st.checkbox("Case-sensitive exact matching", value=False, key="hr_case")
        duplicate_policy = DUPLICATE_LABELS[st.selectbox("When a lookup contains duplicate identifier matches", list(DUPLICATE_LABELS), key="hr_dup")]
        unique_only = st.checkbox("Keep unique duplicate values only", value=True, disabled=duplicate_policy != "list", key="hr_unique")
        delimiter_label = st.selectbox("List delimiter", ["Comma", "Semicolon", "Space", "New line", "Custom"], disabled=duplicate_policy != "list", key="hr_delim")
        delimiter = {"Comma": ", ", "Semicolon": "; ", "Space": " ", "New line": "\n"}.get(delimiter_label, "")
        if delimiter_label == "Custom":
            delimiter = st.text_input("Custom delimiter", value=" | ", key="hr_custom_delim")
        st.caption("The download is your working file's columns plus the added columns. Match status and statistics "
                   "are shown below after the run and in the separate match report.")

    profile = json.dumps({"working_sheet": working_sheet, "lookups": profile_lookups, "case_sensitive": case_sensitive,
                          "duplicate_policy": duplicate_policy, "unique_only": unique_only, "delimiter": delimiter}, indent=2)
    st.download_button("Download mapping profile", profile, "hr_toolbox_profile.json", "application/json")

    ready = bool(lookup_specs) and not unreadable and flow_ok and all(
        s["input_keys"] and len(s["input_keys"]) == len(s["keys"]) and s["fields"] for s in lookup_specs)
    running = st.session_state.get("hr_running", False)
    st.button("Run enrichment", type="primary", width="stretch", disabled=not ready or running, on_click=_start)
    if unreadable:
        st.caption(f"{unreadable} lookup file(s) could not be opened. Remove or replace them to continue.")
    elif not ready:
        st.caption("For every lookup, select its identifier, map it to a lookup field, and select at least one field to add.")
    if running:
        try:
            st.session_state.pop("hr_result", None)
            bar = st.progress(0.0, text="Starting…")

            def progress(done, total, text):
                bar.progress(min(done / max(total, 1), 1.0), text=text)
            with heavy_job("HR enrichment"):
                ensure_memory(_run_memory(working, lookup_specs), "This enrichment")
                st.session_state["hr_result"] = process(working, lookup_specs, case_sensitive=case_sensitive, duplicate_policy=duplicate_policy,
                                                        delimiter=delimiter, unique_only=unique_only, progress=progress)
            bar.progress(1.0, text="Done")
        except Exception as exc:
            st.error(f"Enrichment failed; no workbook was produced. {exc}")
        finally:
            st.session_state["hr_running"] = False

    result = st.session_state.get("hr_result")
    if result is None:
        return
    _results(result)


def _results(result):
    st.success(f"Completed: {result.matched:,} of {len(result.enriched):,} working rows matched at least one lookup.")
    counts_row([("Rows processed", len(result.enriched)), ("Matched", result.matched), ("Not found", result.unmatched_count),
                ("Soft matches", result.soft_matches), ("Duplicate keys", result.duplicate_keys)])
    if result.blank_key_rows:
        st.warning(f"{result.blank_key_rows:,} lookup row(s) had a blank identifier and could not be matched.")
    if result.cascade_multi_value_rows:
        st.warning(f"{result.cascade_multi_value_rows:,} row(s) reached a cascade step with several values from an earlier "
                   "lookup (duplicate matches listed together), so they usually cannot match the next file. Choose "
                   "'Use first match' / 'Use last match' for duplicates or the soft contains match method to follow them.")
    stamp = f"{datetime.now():%Y-%m-%d_%H%M}"
    main, report = st.columns([3, 2])
    main.download_button("⬇ Download enriched Excel workbook", result.output, f"HR_Enriched_{stamp}.xlsx", XLSX_MIME,
                         type="primary", width="stretch", key="hr_download", on_click="ignore",
                         help="Your working file's columns plus the added columns (no match-status columns).")
    report.download_button("Download match report (Excel)", result.report_bytes, f"HR_Match_Report_{stamp}.xlsx", XLSX_MIME,
                           width="stretch", key="hr_download_report", on_click="ignore",  # no rerun: keeps the on-demand report valid
                           help="Per-row match status, unmatched rows, duplicate keys, run summary and per-file results.")
    st.markdown("#### Per lookup file")
    display_frame(result.file_results)
    preview, status, t_unmatched, t_dupes = st.tabs(["Download preview", "Match status per row", "Unmatched", "Duplicates"])
    with preview:
        st.caption("First 200 rows of the download.")
        display_frame(result.clean.head(200))
    with status:
        st.caption("First 200 rows with each file's match result (Exact, Standardized, Soft match, Not found).")
        display_frame(result.enriched.head(200))
    with t_unmatched:
        display_frame(screen_rows(result.unmatched, "unmatched rows"))
    with t_dupes:
        if len(result.duplicates):
            display_frame(screen_rows(result.duplicates, "duplicate rows"))
        else:
            st.caption("No duplicate lookup identifiers.")

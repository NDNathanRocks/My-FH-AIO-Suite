"""Three-stage audit workflow: select audits -> upload & configure -> review & run."""
from __future__ import annotations

import random
from datetime import datetime

import streamlit as st

from ..audits import AUDITS
from ..audits.registry import SOURCE_LABELS, portfolio_only_audit
from ..audits.runner import (all_results_zip, process_audit, process_leave_cascade, process_portfolio_only,
                             read_employee_details, report_filename, run_report_csv, run_tool)
from ..common.excel import XLSX_MIME, visible_columns
from ..common.files import detect_existing_table, read_raw
from ..common.text import available_date_columns, best_column_match, clean_text, employee_key
from ..config import (DATE_COLUMN_ALIASES, EMPLOYEE_DETAILS_URL, EMPLOYEE_ID_ALIASES, NO_DATE_OPTION,
                      SCHEDULE_AUDIT_URL, SUPERVISOR_PORTFOLIO_URL)
from ..outlook_drafts import (RECIPIENT_MODES, audit_email, combined_email, create_combined_draft,
                              create_leave_employee_draft, create_outlook_draft, leave_employee_email)
from ..common.files import InputFileError, prepare_upload, validate_upload
from ..common.resources import ResourceLimitError, heavy_job
from .common import (apply_styles, screen_rows, cached_upload, clear_uploaded_data, counts_row, finder_settings_panel, hero,
                     schedule_audit_table, supervisor_table, upload_widget)

STATUS_ICON = {"success": "✅", "warning": "⚠️", "failed": "❌"}


@st.cache_data(show_spinner=False, max_entries=8, ttl=3600)
def _existing_table(name: str, data: bytes, _upload=None):
    from ..common.files import MemoryUpload
    # ``_upload`` (not hashed) reuses an Excel file's once-converted rows instead of parsing it again.
    return detect_existing_table(read_raw(_upload or MemoryUpload(name, data)))


def read_existing_table(upload):
    return _existing_table(upload.name, upload.getvalue(), upload)


def selected_audit_keys():
    return [key for key in AUDITS if st.session_state.get(f"select_{key}", False)]


def source_groups_for(selected):
    groups = {}
    for key in selected:
        groups.setdefault(AUDITS[key].source_key, []).append(key)
        for extra in AUDITS[key].extra_sources:
            groups.setdefault(extra, []).append(key)
    return groups


def progress_nav(active_stage):
    cols = st.columns(3, gap=None)
    for number, (col, label) in enumerate(zip(cols, ("1. Select Audits", "2. Upload & Configure", "3. Review & Run")), 1):
        state = "active" if number == active_stage else "done" if number < active_stage else "upcoming"
        col.markdown(f'<div class="step-pill {state}">{label}</div>', unsafe_allow_html=True)


def audit_selector():
    top_left, top_right = st.columns([4, 2], vertical_alignment="center")
    top_left.markdown("### Choose audits to run")
    with top_right:
        c1, c2 = st.columns(2)
        if c1.button("Select all", width="stretch"):
            for key in AUDITS:
                st.session_state[f"select_{key}"] = True
            st.session_state["select_portfolio_only"] = False
            st.rerun()
        if c2.button("Clear", width="stretch"):
            for key in AUDITS:
                st.session_state[f"select_{key}"] = False
            st.session_state["select_portfolio_only"] = False
            st.rerun()
    cols = st.columns(2, gap="medium")
    for index, (key, audit) in enumerate(AUDITS.items()):
        with cols[index % 2].container(border=True, height=124, key=f"audit_card_{key}"):
            st.checkbox(audit.name, key=f"select_{key}")
            st.caption(f"{audit.source_name} · {audit.export_settings}")
    st.markdown("#### Optional tool")
    with st.container(border=True):
        st.checkbox("PC Portfolio Enrichment Only", key="select_portfolio_only")
        st.caption("Add portfolio details to one or more already-filtered tables (no audit rules), "
                   "then email them alone or in the combined email.")
    return selected_audit_keys(), bool(st.session_state.get("select_portfolio_only", False))


def upload_tile(source_key, audit_keys):
    audit = AUDITS[audit_keys[0]]
    name, url, settings = (audit.source_name, audit.source_url, audit.export_settings)
    if source_key != audit.source_key:
        name, url, settings = SOURCE_LABELS.get(source_key, (source_key, "", ""))
    with st.container(border=True, key=f"source_card_{source_key}"):
        st.markdown(f"#### {name}")
        st.caption(settings)
        if url:
            st.markdown(f"[Open export ↗]({url})")
        st.markdown("**Used by:** " + " · ".join(AUDITS[key].name for key in audit_keys))
        return upload_widget(f"Upload {name}", source_key, f"upload_{source_key}", auto_find=True)


def portfolio_column_pickers(columns, default_id, key_prefix, id_label):
    detected_id = best_column_match(columns, EMPLOYEE_ID_ALIASES) or default_id
    id_index = columns.index(detected_id) if detected_id in columns else None
    id_col = st.selectbox(id_label, columns, index=id_index, placeholder="Choose employee identifier", key=f"{key_prefix}id")
    date_options = [NO_DATE_OPTION] + available_date_columns(columns, DATE_COLUMN_ALIASES)
    detected_date = best_column_match(columns, DATE_COLUMN_ALIASES)
    date_index = date_options.index(detected_date) if detected_date in date_options else 0
    chosen_date = st.selectbox("Shift/date column for portfolio matching", date_options, index=date_index, key=f"{key_prefix}date",
                               help="The best match is selected automatically. Confirm it, choose another column, or choose No date column.")
    fallback = st.checkbox("Allow EE ID-only fallback", value=True, key=f"{key_prefix}ee_fallback")
    return id_col, (None if chosen_date == NO_DATE_OPTION else chosen_date), fallback, detected_id


NOTES_SHOWN = 25  # more notes are in the run report; thousands of lines froze the page


def render_results(runs):
    if not runs:
        st.info("Run the selected audits to see results here.")
        return
    totals = {"success": 0, "warning": 0, "failed": 0}
    for run in runs:
        totals[run.status] += 1
    counts_row([("Tools run", len(runs)), ("Succeeded", totals["success"]), ("With warnings", totals["warning"]), ("Failed", totals["failed"])])
    if totals["failed"]:
        st.error(f"{totals['failed']} tool(s) failed. Their results are not included; other tools completed normally.")
    generated_at = st.session_state.get("audit_results_at") or datetime.now()
    zip_col, report_col = st.columns([3, 2])
    zip_col.download_button(
        f"⬇ Download all audits ({sum(r.status != 'failed' for r in runs)} Excel files + run report, ZIP)",
        lambda: all_results_zip(runs, generated_at), f"MySchedule Pro Audits {generated_at:%Y-%m-%d %H%M}.zip",
        "application/zip", key="download_all_audits", type="primary", width="stretch", on_click="ignore",
        disabled=not any(r.status != "failed" for r in runs))
    report_col.download_button("Download run report (CSV)", lambda: run_report_csv(runs, generated_at),
                               report_filename(generated_at), "text/csv", key="download_run_report", width="stretch",
                               on_click="ignore")  # no rerun, so the other on-demand download stays valid
    st.radio("Send audit emails to", list(RECIPIENT_MODES), format_func=RECIPIENT_MODES.get, horizontal=True,
             key="email_recipient_mode",
             help="Portfolio contacts: To = Portfolio Emails. Coordinators and Leaders: To = the rows' coordinators, "
                  "CC = help line + their leaders (and leaders without assigned coordinators). Sustainment Team, "
                  "blank coordinator and no-matched-portfolio rows are never included.")
    _combined_email_panel(runs)
    for run in runs:
        with st.container(border=True, key=f"result_card_{run.key}"):
            try:
                _result_card(run)
            except Exception as exc:  # one card must never hide the rest of the page
                st.error(f"This result could not be displayed: {type(exc).__name__}: {exc}")
                if run.payload:
                    st.download_button("Download full Excel audit file", run.payload, run.filename, XLSX_MIME,
                                       key=f"download_fallback_{run.key}", width="stretch")


def _result_card(run):
    audit = run.audit
    st.markdown(f"### {STATUS_ICON[run.status]} {run.name}")
    if run.error:
        st.error(run.error)
        return
    counts_row([("Rows read", run.rows_read), ("Findings", run.findings), ("Blank rows skipped", run.blank_rows_skipped)])
    result = run.result
    # Actions first, so they are always reachable even on very large results.
    st.download_button("Download full Excel audit file", run.payload, run.filename, XLSX_MIME, key=f"download_{run.key}", width="stretch")
    if run.extra_files:  # Unprocessed TORs: PCs / Managers / Sustainment reference files (full file above is unchanged)
        st.caption("Split files for reference and stats (also in the Download all ZIP). Details in the run notes.")
        for col, (label, name, data, rows) in zip(st.columns(len(run.extra_files)), run.extra_files):
            col.download_button(f"⬇ {label} ({rows:,} row{'s' if rows != 1 else ''})", data, name, XLSX_MIME,
                                key=f"download_{run.key}_{label}", width="stretch")
    # Portfolio-wide draft (the leave cascade also has per-employee drafts below; only Hours Mismatched rows are emailed).
    if (audit is not None and audit.email_subject
            and all(c in result.columns for c in ("Portfolio Email", "Coordinator Name"))):
        mode = _email_mode()
        if st.button(f"Create and open Outlook email draft ({RECIPIENT_MODES[mode]})", key=f"email_{run.key}", width="stretch"):
            try:
                st.success(f"Outlook draft created with {create_outlook_draft(audit, result, mode):,} attachment row(s).")
            except Exception as exc:
                st.error(str(exc))
        _recipient_preview(result, mode, audit)
    if run.notes:
        # Collapsed by default (owner request) so several long result cards stay easy to scroll.
        with st.expander(f"Run notes ({len(run.notes)})", expanded=False):
            for note in run.notes[:NOTES_SHOWN]:
                st.write("• " + note)
            if len(run.notes) > NOTES_SHOWN:
                st.caption(f"…and {len(run.notes) - NOTES_SHOWN:,} more. All notes are in the run report.")
    if len(result):
        if audit is not None and audit.key == "leave_cascade":
            _leave_email_tools(audit, result)
        st.dataframe(visible_columns(screen_rows(result, "findings")), width="stretch", hide_index=True, height=330)
    else:
        st.success("No findings matched the audit rules.")


def _email_mode() -> str:
    mode = st.session_state.get("email_recipient_mode", "pc")
    return mode if mode in RECIPIENT_MODES else "pc"


def _recipient_preview(result, mode, audit=None):
    try:
        if audit is not None:
            to_values, cc_values, rows, notes = audit_email(audit, result, mode)
        else:  # pragma: no cover - kept for callers without an audit
            from ..outlook_drafts import email_details
            (to_values, cc_values, rows), notes = email_details(result, mode), []
    except Exception as exc:
        st.caption(f"Recipients: {exc}")
        return
    held = "".join(f"  \n{note}" for note in notes)
    st.caption(f"**To:** {'; '.join(to_values) or '(none)'}  \n**CC:** {'; '.join(cc_values)}  \n"
               f"Attachment rows: {len(rows):,} of {len(result):,} (Sustainment Team, blank coordinator"
               f"{' and no matched portfolio' if mode == 'coordinators' else ''} rows left out){held}")


def _emailable_runs(runs):
    """Audits that can go in a portfolio/coordinator email."""
    return [r for r in runs if r.status != "failed" and r.audit is not None and r.audit.email_subject
            and r.result is not None and len(r.result)
            and all(c in r.result.columns for c in ("Portfolio Email", "Coordinator Name"))]


def _combined_email_panel(runs):
    eligible = _emailable_runs(runs)
    if len(eligible) < 2:
        return
    if st.button("✉️ Email several audits together", key="combined_open", width="stretch"):
        st.session_state["combined_panel"] = not st.session_state.get("combined_panel", False)
    if not st.session_state.get("combined_panel"):
        return
    with st.container(border=True, key="combined_email_panel"):
        st.markdown("#### ✉️ One email for several audits")
        by_key = {r.key: r for r in eligible}
        chosen = st.multiselect("Audits to include", list(by_key), default=list(by_key), format_func=lambda k: by_key[k].name,
                                key="combined_audits")
        mode = st.radio("Send to", list(RECIPIENT_MODES), format_func=RECIPIENT_MODES.get, horizontal=True,
                        index=list(RECIPIENT_MODES).index(_email_mode()), key="combined_mode")
        if not chosen:
            st.info("Choose at least one audit.")
            return
        try:
            email = combined_email([(by_key[k].audit, by_key[k].result) for k in chosen], mode)
        except Exception as exc:
            st.error(str(exc))
            return
        lines = []
        for audit, count, notes in email["parts"]:
            line = f"• **{audit.name}**: {count:,} row(s) attached" if count else f"• **{audit.name}**: nothing to email (left out)"
            lines += [line] + [f"  – {note}" for note in notes]
        st.markdown("  \n".join(lines))
        st.caption(f"**Subject:** {email['subject']}  \n**To:** {'; '.join(email['to']) or '(none)'}  \n"
                   f"**CC:** {'; '.join(email['cc'])}  \nAttachments: {len(email['attachments'])} Excel file(s)")
        if st.button("Create combined Outlook draft", type="primary", key="combined_create",
                     disabled=not (email["attachments"] and email["to"]), width="stretch"):
            try:
                made = create_combined_draft([(by_key[k].audit, by_key[k].result) for k in chosen], mode)
                st.success(f"Outlook draft created with {len(made['attachments'])} audit attachment(s).")
            except Exception as exc:
                st.error(str(exc))


def _leave_minutes(result):
    import pandas as pd
    return pd.to_numeric(result.get("_estimated_minutes", 0), errors="coerce").fillna(0)


def _leave_email_tools(audit, result):
    """Employee-facing drafts: pick an employee whose leave cascaded to LOA, tick occurrences, create the draft."""
    import pandas as pd
    st.markdown("#### ✉️ Employee emails")
    keys = result["EE ID"].map(employee_key)
    minutes = _leave_minutes(result)
    cascaded = keys[minutes.gt(0)]
    show_all = st.toggle("Include employees with no estimated LOA", key="leave_email_all",
                         help="By default only employees with leave that cascaded to LOA are listed.")
    pool = keys if show_all else cascaded
    order = list(dict.fromkeys(pool[pool.ne("")]))
    if not order:
        st.info("No leave cascaded to LOA in this run, so there are no employee emails to send."
                if not show_all else "No employees in the results.")
        return
    names = {}
    for key, (_, row) in zip(keys, result.iterrows()):
        if key in order and key not in names:
            total = int(minutes[keys.eq(key)].sum())
            name = " ".join(filter(None, [clean_text(row.get("First Name")), clean_text(row.get("Last Name"))]))
            names[key] = f"{clean_text(row['EE ID'])} · {name or 'Name not in file'} · {total // 60}:{total % 60:02d} est. LOA"
    st.caption(f"{len(cascaded.unique()):,} employee(s) with leave estimated to have cascaded to LOA.")
    ee = st.selectbox("Employee (type to search by EE ID or name)", order, index=None, format_func=names.get,
                      placeholder="Choose an employee", key="leave_email_pick")
    if not ee:
        return
    # Only Hours Mismatched occurrences are emailed; Hours Match rows stay in the Excel file.
    matches = result[keys.eq(ee) & result["Audit Finding"].ne("Hours Match")]
    if matches.empty:
        st.info("This employee's leave all matched their banked hours (Hours Match), so there is nothing to email.")
        return
    labels = {idx: f"{clean_text(row['Start Date'])} · {row['Leave Type']} · {row['Estimated Cascaded to LOA']} estimated LOA"
              for idx, row in matches.iterrows()}
    default = [idx for idx in labels if minutes.loc[idx] > 0]
    chosen = st.multiselect("Leave occurrences to include", list(labels), default=default, format_func=labels.get,
                            key=f"leave_email_rows_{ee}")
    details = st.session_state.get("employee_details_data")
    employee_email = ""
    if isinstance(details, pd.DataFrame):
        found = details[details["_key"] == ee]
        if not found.empty:
            employee_email = clean_text(found.iloc[0]["Email"])
    mode = _email_mode()
    cc = leave_employee_email(result.loc[chosen], mode)[2] if chosen else []
    st.caption(f"Employee email: {employee_email or 'Blank - complete manually in Outlook (add Employee Details in Step 2 to fill it)'}  \n"
               f"CC ({RECIPIENT_MODES[mode]}): help line{'; ' + '; '.join(cc) if cc else ''}")
    if st.button("Create employee Outlook draft", disabled=not chosen, key="leave_email_create"):
        try:
            st.success(f"Draft created with {create_leave_employee_draft(audit, result.loc[chosen], employee_email, mode)} selected row(s).")
        except Exception as exc:
            st.error(str(exc))


# ---- PC Portfolio Enrichment Only: several pre-filtered files in one run ----

PORTFOLIO_FILES = "portfolio_only_files"  # upload_cache entry: {file id: MemoryUpload}


def _file_id(upload) -> str:
    import hashlib
    return hashlib.sha1(upload.name.encode() + b"\0" + upload.data).hexdigest()[:10]


def _portfolio_files() -> dict:
    """Loaded filtered files (in-memory only). A File Fresh hand-off ('portfolio_only_source') is added too."""
    cache = st.session_state.setdefault("upload_cache", {})
    files = cache.setdefault(PORTFOLIO_FILES, {})
    handed = cache.pop("portfolio_only_source", None)
    if handed is not None:
        files.setdefault(_file_id(handed), handed)
    return files


def _portfolio_file_uploader():
    files = _portfolio_files()
    picked = st.file_uploader("Upload existing filtered audit files", type=["csv", "xlsx", "xlsm", "xls"],
                              accept_multiple_files=True, key="upload_portfolio_only_multi", label_visibility="collapsed")
    removed = st.session_state.setdefault("po_removed", set())  # removed here but still in the upload box
    in_box = set()
    for upload in picked or []:
        try:
            memory = validate_upload(upload.name, upload.getvalue())
        except InputFileError as exc:
            st.error(f"{upload.name}: {exc}")
            continue
        file_id = _file_id(memory)
        in_box.add(file_id)
        if file_id not in removed and file_id not in files:
            files[file_id] = prepare_upload(memory)  # Excel converted once; the loaded copy is kept
    removed &= in_box
    if not files:
        return
    for file_id, upload in list(files.items()):
        left, right = st.columns([5, 1], vertical_alignment="center")
        left.success(f"Ready · {upload.name}")
        if right.button("Remove", key=f"po_remove_{file_id}", width="stretch"):
            files.pop(file_id, None)
            removed.add(file_id)
            st.rerun()


def default_output_name(file_name: str) -> str:
    """'[SUS] Audit - Late Swaps 2026-12-01.xlsx' -> 'Late Swaps'."""
    import re
    stem = file_name.rsplit(".", 1)[0]
    stem = re.sub(r"^\s*\[SUS\]\s*", "", stem)
    stem = re.sub(r"^\s*Audit\s*-\s*", "", stem, flags=re.I)
    stem = re.sub(r"[\s_-]*\d{4}-\d{2}-\d{2}([ _]?\d{4,6})?$", "", stem)
    return " ".join(stem.replace("_", " ").split()) or "Portfolio Enriched Audit"


def _portfolio_file_settings() -> list[dict]:
    """Per file: output/email name, match columns, email subject and the 'what to action' line."""
    files = _portfolio_files()
    if not files:
        st.info("Upload the filtered file(s) to choose their settings.")
        return []
    specs = []
    for n, (file_id, upload) in enumerate(files.items(), 1):
        with st.expander(f"{n}. {upload.name}", expanded=len(files) <= 2):
            spec = {"file_id": file_id}
            spec["name"] = st.text_input("Audit name (Excel file and email)", value=default_output_name(upload.name),
                                         key=f"po_{file_id}_name")
            try:
                preview = read_existing_table(upload)
                id_col, date_col, fallback, detected = portfolio_column_pickers(
                    list(preview.columns), None, f"po_{file_id}_", "Employee identifier column for Schedule Audit matching")
                spec.update({"id": id_col, "date": date_col, "fallback": fallback})
                if detected is None and not id_col:
                    st.warning("No standard employee ID column was detected. Select the correct column before continuing.")
                st.caption(f"{len(preview):,} row(s) detected")
            except Exception as exc:
                st.error(f"Could not read the table: {exc}")
            spec["subject"] = st.text_input("Email subject", value=f"Action Required - {spec['name']}",
                                            key=f"po_{file_id}_subject_{spec['name']}")
            spec["summary"] = st.text_area(
                "What should recipients action? (1-2 lines, shown in the email)", key=f"po_{file_id}_summary", height=68,
                placeholder="e.g. Shifts with a late swap. Please review and correct the swap coding.",
                help="Leave blank for: 'Please review the flagged entries … and complete any required corrections.'")
            specs.append(spec)
    return specs


def _stage_one():
    st.markdown('<div class="section-head blue"><strong>STEP 1 · Select audits</strong><br><small>Choose only the audits or optional tool needed for this run.</small></div>', unsafe_allow_html=True)
    selected, tool_selected = audit_selector()
    count = len(selected) + int(tool_selected)
    left, right = st.columns([4, 1])
    left.markdown(f'<div class="summary-bar">{count} item(s) selected</div>', unsafe_allow_html=True)
    if right.button("Continue to uploads →", type="primary", disabled=not count, width="stretch"):
        signature = list(selected) + (["__portfolio_only__"] if tool_selected else [])
        if st.session_state.get("chosen_signature") != signature:
            clear_uploaded_data()
        st.session_state.update({"chosen_audits": list(selected), "chosen_portfolio_only": tool_selected,
                                 "chosen_signature": signature, "workflow_stage": 2})
        st.rerun()


def _stage_two(selected, tool_selected):
    groups = source_groups_for(selected)
    options = {key: {} for key in selected}
    portfolio_choices = {}
    st.markdown('<div class="section-head mint"><strong>STEP 2 · Upload and configure</strong><br><small>Recent exports are picked from Downloads automatically; upload a file to use a different one.</small></div>', unsafe_allow_html=True)
    finder_settings_panel()
    upload_cols = st.columns(2, gap="medium")
    group_items = list(groups.items())
    for i, (source_key, audit_keys) in enumerate(group_items):
        with upload_cols[i % 2]:
            upload_tile(source_key, audit_keys)
    if tool_selected:
        with upload_cols[len(group_items) % 2].container(border=True, key="portfolio_only_uploads"):
            st.markdown("#### Existing filtered audit files")
            st.caption("Upload one or more already-filtered tables (CSV or Excel). They are processed together in one run.")
            _portfolio_file_uploader()

    st.markdown("#### PC Portfolio and audit options")
    option_cols = st.columns(2, gap="medium")
    for i, key in enumerate(selected):
        audit = AUDITS[key]
        with option_cols[i % 2].container(border=True):
            st.markdown(f"#### {audit.name}")
            portfolio_choices[key] = st.checkbox("Add PC Portfolio details", value=True, key=f"portfolio_{key}")
            if portfolio_choices[key] and cached_upload(audit.source_key):
                try:
                    columns = list(read_existing_table(cached_upload(audit.source_key)).columns)
                    id_col, date_col, fallback, _ = portfolio_column_pickers(columns, audit.employee_id_column, f"portfolio_{key}_",
                                                                             "Employee identifier column for portfolio matching")
                    options[key].update({"portfolio_id_column": id_col, "portfolio_date_column": date_col, "portfolio_employee_fallback": fallback})
                except Exception as exc:
                    st.error(f"Could not inspect source columns: {exc}")
            if key == "unprocessed_tors":
                st.caption("Flags every TOR still Submitted, Pending, Suspended, Suspendu, Soumis or En attente "
                           "(no creation-date cutoff).")
            with st.expander("Steps"):
                for n, step in enumerate(audit.steps, 1):
                    st.write(f"{n}. {step}")
    tool_files = []
    if tool_selected:
        with option_cols[len(selected) % 2].container(border=True):
            st.markdown("#### PC Portfolio Enrichment Only")
            st.caption("Pre-filtered files: no audit rules or email filters. Standard recipient rules still apply "
                       "(Sustainment Team, blank coordinator and no-portfolio rows are not emailed).")
            tool_files = _portfolio_file_settings()

    needs_portfolio = tool_selected or any(portfolio_choices.values())
    if needs_portfolio:
        portfolio_cols = st.columns(2, gap="medium")
        with portfolio_cols[0].container(border=True):
            st.markdown("#### Audit - Schedule - by Employee")
            st.caption("All home locations · Current pay period")
            st.markdown(f"[Open export ↗]({SCHEDULE_AUDIT_URL})")
            upload_widget("Upload Schedule Audit", "schedule_audit", "schedule_audit_upload", auto_find=True)
        with portfolio_cols[1].container(border=True):
            st.markdown("#### Supervisor-Portfolio-Department Report")
            st.caption("Used to match the cleaned WFM department path")
            st.markdown(f"[Open report ↗]({SUPERVISOR_PORTFOLIO_URL})")
            upload_widget("Upload Supervisor Portfolio report", "supervisor_portfolio", "supervisor_portfolio_upload", auto_find=True)

    employee_details_enabled = False
    if "leave_cascade" in selected:
        employee_details_enabled = st.checkbox("Add Employee Details for employee-facing email drafts", value=True, key="employee_details_enabled")
        if employee_details_enabled:
            with st.container(border=True):
                st.markdown("#### Employee Details")
                st.caption("Optional, default enabled · Matches EE ID to EmployeeNumber for employee email")
                st.markdown(f"[Open report ↗]({EMPLOYEE_DETAILS_URL})")
                upload_widget("Upload Employee Details", "employee_details", "employee_details_upload", auto_find=True)

    missing = [k for k in groups if not cached_upload(k)]
    if tool_selected and (not tool_files or not all(f.get("id") for f in tool_files)):
        missing.append("existing filtered audit file(s) + identifier column")
    if needs_portfolio and not (cached_upload("schedule_audit") and cached_upload("supervisor_portfolio")):
        missing.append("Schedule Audit and Supervisor-Portfolio report")
    if employee_details_enabled and not cached_upload("employee_details"):
        missing.append("Employee Details")
    back, summary, next_col = st.columns([1, 3, 1.4], vertical_alignment="center")
    if back.button("← Back", width="stretch"):
        st.session_state["workflow_stage"] = 1
        st.rerun()
    text = f"{len(selected) + len(tool_files)} item(s) ready for review" if not missing else "Still needed: " + "; ".join(missing)
    summary.markdown(f'<div class="summary-bar">{text}</div>', unsafe_allow_html=True)
    if next_col.button("Review & run →", type="primary", disabled=bool(missing), width="stretch"):
        st.session_state["run_config"] = {
            "selected": selected, "tool": tool_selected, "portfolio_choices": portfolio_choices, "options": options,
            "tool_files": tool_files,
            "employee_details_enabled": employee_details_enabled,
        }
        st.session_state["workflow_stage"] = 3
        st.rerun()


def _run_queue(config):
    selected, tool_selected = config["selected"], config["tool"]
    portfolio_choices, options = config["portfolio_choices"], config["options"]
    status, progress = st.status("Processing queue", expanded=True), st.progress(0.0)
    needs_portfolio = tool_selected or any(portfolio_choices.values())
    schedule_audit = supervisor = portfolio_error = None
    if needs_portfolio:
        try:
            sa, sp = cached_upload("schedule_audit"), cached_upload("supervisor_portfolio")
            if not sa or not sp:
                raise ValueError("Schedule Audit or Supervisor-Portfolio report is missing. Return to Step 2.")
            status.write("Reading Schedule Audit and Supervisor-Portfolio report…")
            schedule_audit, supervisor = schedule_audit_table(sa.name, sa.data, sa), supervisor_table(sp.name, sp.data, sp)
        except Exception as exc:
            portfolio_error = f"Portfolio reference files could not be read: {exc}"
            status.write(f"❌ {portfolio_error}")
    employee_details = None
    if config.get("employee_details_enabled") and cached_upload("employee_details"):
        try:
            employee_details = read_employee_details(cached_upload("employee_details"))
        except Exception as exc:
            status.write(f"⚠ Employee Details could not be read: {exc}")
    st.session_state["employee_details_data"] = employee_details

    runs, total = [], max(1, len(selected) + (len(config.get("tool_files", [])) if tool_selected else 0))

    def portfolio_args(key):
        if not portfolio_choices.get(key):
            return None, None, None
        if portfolio_error:
            raise ValueError(portfolio_error)
        opt = options.get(key, {})
        return schedule_audit, supervisor, {"id_column": opt.get("portfolio_id_column", AUDITS[key].employee_id_column),
                                            "date_column": opt.get("portfolio_date_column"),
                                            "allow_employee_fallback": opt.get("portfolio_employee_fallback", True)}

    for done, key in enumerate(selected, 1):
        audit = AUDITS[key]
        status.write(f"Running {audit.name}…")

        def job(key=key, audit=audit):
            sa, sp, match = portfolio_args(key)
            upload = cached_upload(audit.source_key)
            if not upload:
                raise ValueError("Required source file is missing. Return to Step 2.")
            if key == "leave_cascade":
                return process_leave_cascade(audit, upload, cached_upload("time_summary_current_pay_period"), sa, sp, match)
            audit_options = {k: v for k, v in options.get(key, {}).items() if not k.startswith("portfolio_")}
            return process_audit(audit, upload, sa, sp, audit_options, match)

        run = run_tool(key, audit.name, job, audit)
        run.source_files = [u.name for u in (cached_upload(audit.source_key),
                                             *(cached_upload(x) for x in audit.extra_sources)) if u]
        runs.append(run)
        st.session_state["audit_results"] = list(runs)  # finished audits survive an interrupted run
        status.write(f"{STATUS_ICON[run.status]} {audit.name}: " + (run.error or f"{run.findings:,} finding(s) from {run.rows_read:,} row(s)"))
        progress.progress(done / total)
    files = _portfolio_files()
    for done, spec in enumerate(config.get("tool_files", []) if tool_selected else [], len(selected) + 1):
        upload = files.get(spec["file_id"])
        name = spec.get("name") or "Portfolio Enriched Audit"
        status.write(f"Adding portfolio details to {name}…")

        def tool_job(spec=spec, upload=upload, name=name):
            if portfolio_error:
                raise ValueError(portfolio_error)
            if upload is None:
                raise ValueError("The filtered file is no longer loaded. Return to Step 2.")
            return process_portfolio_only(upload, schedule_audit, supervisor, spec["id"], spec.get("date"),
                                          spec.get("fallback", True), name)

        audit = portfolio_only_audit(f"portfolio_only_{spec['file_id']}", name, upload.name if upload else "",
                                     spec["id"], spec.get("subject", ""), spec.get("summary", ""))
        run = run_tool(audit.key, audit.name, tool_job, audit)
        run.source_files = [upload.name] if upload else []
        runs.append(run)
        st.session_state["audit_results"] = list(runs)
        status.write(f"{STATUS_ICON[run.status]} {name}: " + (run.error or f"{run.findings:,} row(s)"))
        progress.progress(min(1.0, done / total))
    failed = sum(r.status == "failed" for r in runs)
    status.update(label="Queue complete" if not failed else f"Queue finished · {failed} failed",
                  state="complete" if not failed else "error", expanded=bool(failed))
    return runs


def _start_run():
    st.session_state["audit_running"] = True


def _stage_three():
    config = st.session_state.get("run_config")
    if not config:
        st.session_state["workflow_stage"] = 2
        st.rerun()
    selected, tool_selected = config["selected"], config["tool"]
    st.markdown('<div class="section-head peach"><strong>STEP 3 · Review and run</strong><br><small>Confirm the queue, process audits, and download results.</small></div>', unsafe_allow_html=True)
    with st.container(border=True):
        if selected:
            st.write("**Audits:** " + " · ".join(AUDITS[k].name for k in selected))
        if tool_selected:
            names = [f.get("name") or "Portfolio Enriched Audit" for f in config.get("tool_files", [])]
            st.write(f"**PC Portfolio Enrichment Only ({len(names)} file(s)):** " + " · ".join(names))
    running = st.session_state.get("audit_running", False)
    back, run_col = st.columns([1, 2])
    if back.button("← Edit uploads", width="stretch", disabled=running):
        st.session_state["workflow_stage"] = 2
        st.rerun()
    run_col.button("Run selected items", type="primary", width="stretch", disabled=running, on_click=_start_run)
    if running:
        try:
            st.session_state.pop("audit_results", None)
            st.session_state["audit_results_at"] = datetime.now()
            with heavy_job("Running the audits"):
                st.session_state["audit_results"] = _run_queue(config)
        except ResourceLimitError as exc:
            st.error(str(exc))
        finally:
            st.session_state["audit_running"] = False
    render_results(st.session_state.get("audit_results", []))


def page():
    apply_styles()
    taglines = ["Upload once, audit systematically.", "Less sorting. More reviewing.", "One guided path from export to action."]
    hero("📋 MySchedule Pro Audits", random.choice(taglines))
    stage = st.session_state.get("workflow_stage", 1)
    progress_nav(stage)
    if stage == 1:
        _stage_one()
        return
    selected = [k for k in st.session_state.get("chosen_audits", []) if k in AUDITS]
    tool_selected = bool(st.session_state.get("chosen_portfolio_only", False))
    if not selected and not tool_selected:
        st.session_state["workflow_stage"] = 1
        st.rerun()
    if stage == 2:
        _stage_two(selected, tool_selected)
    else:
        _stage_three()

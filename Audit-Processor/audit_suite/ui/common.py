"""Streamlit helpers shared by every page: upload cache, styles, result widgets."""
from __future__ import annotations

import contextlib

import streamlit as st

from .. import downloads
from ..common.files import InputFileError, MemoryUpload, prepare_upload, validate_upload
from ..portfolio import prepare_schedule_audit, prepare_supervisor_portfolio

CSS = """
<style>
html,body,.stApp,button,input,label,p,div{font-family:'Segoe UI',Arial,sans-serif}
.stApp{background:linear-gradient(135deg,#FBF8F3 0%,#F7FAFC 45%,#F5F8FC 100%)}
.block-container{max-width:1180px;padding-top:1.2rem;padding-bottom:3rem}
.hero{padding:.95rem 1.15rem;margin-bottom:.7rem;border:1px solid #D5E1EA;border-radius:14px;background:linear-gradient(110deg,#FFF8EC,#EDF6FC);box-shadow:0 5px 18px rgba(25,60,86,.07)}
.hero-title{font-size:1.72rem;font-weight:800;color:#1E3040}.hero-sub{font-size:.82rem;color:#586B79}
.step-pill{padding:.55rem;text-align:center;font-size:.82rem;font-weight:700;border:1px solid #D5DEE6;background:#F1F4F7;color:#667683}
.step-pill.active{background:#DCEBF6;color:#194762}.step-pill.done{background:#E8F4EE;color:#2E6650}
.section-head{margin:1rem 0 .7rem;padding:.8rem 1rem;border:1px solid #D8E2E9;border-radius:11px}.blue{background:#EAF4FB}.mint{background:#EAF7F1}.peach{background:#FFF2E7}
div[data-testid="stVerticalBlockBorderWrapper"]{border-color:#D7E1E8!important;border-radius:12px!important;background:rgba(255,255,255,.88)}
div[data-testid="stFileUploaderDropzone"]{padding:.55rem .7rem!important;min-height:0!important;background:#F3F7FA}
.stButton button{border-radius:9px;font-weight:700}
.summary-bar{padding:.7rem;border:1px solid #D9E3EA;border-radius:10px;background:white;color:#516472}
</style>
"""


def apply_styles():
    st.markdown(CSS, unsafe_allow_html=True)


def hero(title: str, subtitle: str):
    st.markdown(f'<div class="hero"><div class="hero-title">{title}</div><div class="hero-sub">{subtitle}</div></div>', unsafe_allow_html=True)


# ---- On-screen tables ----

SCREEN_ROWS = 20_000  # rows sent to the browser per table; the downloads always hold every row


def screen_rows(frame, label: str = "rows"):
    """The first SCREEN_ROWS rows of ``frame``, with a caption when it was cut.

    A grid of hundreds of thousands of rows can pass Streamlit's 200 MB message limit or
    freeze the browser tab; nobody reviews that many rows on screen.
    """
    if len(frame) <= SCREEN_ROWS:
        return frame
    st.caption(f"Showing the first {SCREEN_ROWS:,} of {len(frame):,} {label}. The download has all of them.")
    return frame.head(SCREEN_ROWS)


# ---- In-memory upload cache (never written to disk) ----

def cache_upload(cache_key: str, uploaded_file) -> MemoryUpload | None:
    cache = st.session_state.setdefault("upload_cache", {})
    seen = st.session_state.setdefault("upload_file_ids", {})
    file_id = getattr(uploaded_file, "file_id", None)
    if uploaded_file is not None and file_id and seen.get(cache_key) == file_id and cache.get(cache_key) is not None:
        return cache[cache_key]  # same file still in the box: no new copy of its bytes on every click
    if uploaded_file is not None:
        upload = validate_upload(uploaded_file.name, uploaded_file.getvalue())
        current = cache.get(cache_key)
        # Keep the existing snapshot (and its once-converted Excel rows) while the same file stays in the box.
        if not (isinstance(current, MemoryUpload) and current == upload):
            with st.spinner(f"Converting {upload.name} for fast processing…") if upload.is_excel() else contextlib.nullcontext():
                cache[cache_key] = prepare_upload(upload)
        if file_id:
            seen[cache_key] = file_id
    return cache.get(cache_key)



def cached_upload(cache_key: str) -> MemoryUpload | None:
    return st.session_state.get("upload_cache", {}).get(cache_key)


def clear_uploaded_data(include_file_fresh: bool = False) -> None:
    """Forget every upload, parsed table and result held for this browser session.

    File Fresh work is kept unless ``include_file_fresh`` (it hands data to the audits,
    and the audits page clears its own uploads when the selection changes).
    """
    for key in ("upload_cache", "upload_origin", "auto_manual_pick", "run_config", "audit_results", "employee_details_data", "hr_result", "hr_frames",
                "upload_file_ids"):
        st.session_state.pop(key, None)
    if include_file_fresh:
        from .file_fresh_page import clear_file_fresh_data
        clear_file_fresh_data()
    st.cache_data.clear()


def _origins() -> dict[str, str]:
    return st.session_state.setdefault("upload_origin", {})


def finder_settings() -> downloads.FinderSettings:
    if "finder_settings" not in st.session_state:
        st.session_state["finder_settings"] = downloads.load_settings()
    return st.session_state["finder_settings"]


def save_finder_settings(settings: downloads.FinderSettings) -> None:
    try:
        downloads.save_settings(settings)
        st.session_state["finder_settings"] = settings
    except OSError as exc:
        st.error(f"Could not save the auto-find settings: {exc}")


def _load_download(cache_key: str, candidate: downloads.Candidate) -> MemoryUpload | None:
    try:
        upload = prepare_upload(validate_upload(candidate.name, candidate.path.read_bytes()))
    except (OSError, InputFileError) as exc:
        st.warning(f"Could not read {candidate.name} from Downloads: {exc}")
        return None
    st.session_state.setdefault("upload_cache", {})[cache_key] = upload
    _origins()[cache_key] = f"downloads|{candidate.path}|{candidate.modified.timestamp()}"
    return upload


def _prefix_editor(cache_key: str, saved: MemoryUpload | None) -> None:
    settings = finder_settings()
    current = settings.prefix_for(cache_key)
    with st.popover("⚙ Auto-find", help="Which Downloads file to pick for this export"):
        st.caption("Newest file in Downloads whose name starts with:")
        value = st.text_input("File name starts with", value=current, key=f"prefix_{cache_key}",
                              placeholder="e.g. Time_Summary_by_Pay_Code", label_visibility="collapsed")
        a, b = st.columns(2)
        if a.button("Save", key=f"prefix_save_{cache_key}", width="stretch"):
            settings.prefixes[cache_key] = value.strip()
            save_finder_settings(settings)
            _origins().pop(cache_key, None)
            st.session_state.get("upload_cache", {}).pop(cache_key, None)
            st.rerun()
        if saved is not None:
            suggestion = downloads.suggest_prefix(saved.name)
            if suggestion and suggestion != current and b.button("Use current file", key=f"prefix_learn_{cache_key}", width="stretch",
                                                                help=f"Remember '{suggestion}'"):
                settings.prefixes[cache_key] = suggestion
                save_finder_settings(settings)
                st.rerun()


def _origin_path(origin: str) -> str:
    return origin.split("|")[1] if origin.startswith("downloads|") else ""


def _mark_manual_pick(cache_key: str) -> None:
    st.session_state.setdefault("auto_manual_pick", {})[cache_key] = True


def _auto_find(cache_key: str, saved: MemoryUpload | None) -> MemoryUpload | None:
    """Use the newest matching Downloads file; a file chosen by hand stays chosen.

    When two exports share a name start (e.g. both Time Summary slots), a slot
    prefers a file that another slot is not already using.
    """
    settings = finder_settings()
    origin = _origins().get(cache_key, "")
    prefix = settings.prefix_for(cache_key)
    if not settings.enabled:
        return saved
    if saved is not None and origin == "upload":
        st.caption("Using the file you uploaded.")
        return saved
    if not prefix:
        st.caption("Auto-find is off for this export: set the file name start with ⚙ Auto-find.")
        return saved
    folder = downloads.folder_of(settings)
    matches = downloads.find_matches(folder, prefix, settings.max_age_days, today_only=settings.today_only)
    if not matches:
        age = downloads.age_limit_text(settings)
        st.caption(f"No '{prefix}…' file in {folder}{age}. Export it, then press R to refresh, or upload it here.")
        return saved
    labels = [f"{c.name}  ·  {downloads.describe_age(c.modified)}" for c in matches]
    keys = [f"downloads|{c.path}|{c.modified.timestamp()}" for c in matches]
    pick_key = f"auto_pick_{cache_key}"
    manual = st.session_state.get("auto_manual_pick", {}).get(cache_key, False)
    if manual and st.session_state.get(pick_key) in labels:
        pass  # keep the file the user chose
    elif manual and origin in keys:
        st.session_state[pick_key] = labels[keys.index(origin)]
    else:  # automatic: newest file that no other export slot is using
        taken = {_origin_path(o) for k, o in _origins().items() if k != cache_key}
        best = next((i for i, c in enumerate(matches) if str(c.path) not in taken), 0)
        st.session_state[pick_key] = labels[best]
        if best > 0 or str(matches[best].path) in taken:
            st.warning("Another export uses the same file name start. Check this is the right file.")
    choice = st.selectbox("From Downloads", labels, key=pick_key, on_change=_mark_manual_pick, args=(cache_key,),
                          help=f"Files in {folder} starting with '{prefix}', newest first.")
    candidate = matches[labels.index(choice)]
    if origin != keys[labels.index(choice)] or saved is None:
        saved = _load_download(cache_key, candidate) or saved
    return saved


def upload_widget(label: str, cache_key: str, widget_key: str, types=("csv", "xlsx", "xlsm", "xls"), auto_find: bool = False):
    """Upload box backed by the in-memory cache.

    With ``auto_find`` the newest matching file in Downloads is used when nothing
    was uploaded; uploading a file always wins.
    """
    widget = st.file_uploader(label, type=list(types), key=widget_key, label_visibility="collapsed")
    try:
        saved = cache_upload(cache_key, widget)
    except InputFileError as exc:
        st.error(str(exc))
        return None
    if widget is not None:
        _origins()[cache_key] = "upload"
    if auto_find:
        if widget is None:
            saved = _auto_find(cache_key, saved)
        _prefix_editor(cache_key, saved)
    if saved:
        source = " (auto-picked from Downloads)" if _origins().get(cache_key, "").startswith("downloads|") else ""
        st.success(f"Ready · {saved.name}{source}")
    return saved


def finder_settings_panel() -> None:
    """Folder / on-off / age limit for Downloads auto-find."""
    settings = finder_settings()
    with st.expander("📂 Auto-find exports in Downloads"):
        st.caption("Each export is matched by the start of its file name (MySchedule names files "
                   "`<Data view>_<date-time>.csv`). The newest match is used unless you upload a file.")
        enabled = st.toggle("Auto-find downloaded exports", value=settings.enabled, key="finder_enabled")
        folder = st.text_input("Downloads folder", value=settings.folder, placeholder=str(downloads.default_downloads_folder()),
                               key="finder_folder", help="Leave empty to use your Downloads folder.")
        today_only = st.toggle("Only today's exports", value=settings.today_only, key="finder_today_only",
                               help="Only files downloaded today (since midnight). Overrides the day limit below.")
        days = st.number_input("Only files downloaded in the last N days (0 = any age)", min_value=0, max_value=365,
                               value=settings.max_age_days, step=1, key="finder_days", disabled=today_only,
                               help="A rolling window counted back from now: 1 = the last 24 hours (can include "
                                    "yesterday's files). Use 'Only today's exports' for today only.")
        if st.button("Save auto-find settings", key="finder_save"):
            settings.enabled, settings.folder, settings.max_age_days = enabled, folder.strip(), int(days)
            settings.today_only = bool(today_only)
            save_finder_settings(settings)
            for key in [k for k, v in _origins().items() if v.startswith("downloads|")]:
                _origins().pop(key, None)
                st.session_state.get("upload_cache", {}).pop(key, None)
            st.rerun()
        shown = downloads.folder_of(settings)
        if not shown.is_dir():
            st.warning(f"Folder not found: {shown}")


# Parsed reference tables are cached in memory for an hour at most.
@st.cache_data(show_spinner=False, max_entries=6, ttl=3600)
def schedule_audit_table(name: str, data: bytes, _upload: MemoryUpload | None = None):
    # ``_upload`` is not hashed; it lets an already-converted Excel file skip a second parse.
    return prepare_schedule_audit(_upload or MemoryUpload(name, data))


@st.cache_data(show_spinner=False, max_entries=6, ttl=3600)
def supervisor_table(name: str, data: bytes, _upload: MemoryUpload | None = None):
    return prepare_supervisor_portfolio(_upload or MemoryUpload(name, data))


def counts_row(items: list[tuple[str, int | str]]):
    cols = st.columns(len(items))
    for col, (label, value) in zip(cols, items):
        col.metric(label, f"{value:,}" if isinstance(value, int) else value)

# PLAN

Source of truth: `PROMPT.MD`. Status legend: [x] done · [~] partial · [ ] open · [?] needs owner decision.

## Project boundaries

| Project | Stack | Entry point | Sensitivity |
|---|---|---|---|
| `Audit-Processor` | Streamlit web app | `streamlit run audit_app.py` | Merge target for HR Data Toolbox. No Audit Summary sheet in output. |
| ~~`HR Data Toolbox Web v1.3`~~ | — | — | Removed (D2); lives on as the Audit-Processor HR page. |
| `Outlook-Export` | Tkinter + Outlook COM (Windows) | `inbox_email_exporter_v1_5_2.py` / `dist\InboxEmailExporter.exe` | Existing DB (6,108 records) + export folders must be preserved. |
| `RFP-Utility-Application` | PySide6 desktop (Windows) | `python main.py` | Daily workflow; outputs/filenames/columns must not change. |
| `Macro-Vision` | customtkinter + pynput (Windows) | `vision_suite_pro_updated.py` | Standalone; low priority. |

## Active task list

- [x] Stage 0 – Inspect repo, PLAN.md, CLAUDE.md, root `.gitignore`.
- [x] Stage 1 – Audit-Processor: modular package, tests, remove Audit Summary sheet, merge HR toolbox.
- [x] Stage 2 – Outlook-Export: core module, manifest + reconciliation + retry, safe migration, tests.
- [x] Stage 3 – RFP: regression tests for transformations, safe fixes only.
- [x] Stage 4 – Macro-Vision + per-project READMEs + final validation sweep.
- [x] Stage 10 – Audits: "Send audit emails to" switch (PCs / Coordinators and Leaders) with org-chart coordinator→leader map; To/CC preview per email. Sustainment/blank rows' contacts no longer added to To (owner rule). TOR status Supprimé (deleted) replaced by Suspendu.
- [x] Stage 11 – Audits: "Email several audits together" combined Outlook draft (merged To/CC, one attachment per audit). Email-only filters: In Charge/Preceptorship subtypes never emailed; future-dated Pending/En attente TORs not emailed. Workbook downloads unchanged.
- [x] Stage 12 – Audits: accuracy fixes (43/843 exact codes, OT as a word, Non-Casual, NBA/NCO by code number, LOA as a word, wider hours parsing, unreadable-balance note); Steps rewritten per audit (`audits/steps.py`); combined email lists each audit with a what-to-action line; PC Portfolio Enrichment takes several filtered files in one run, each with its own email and selectable in the combined email.
- [x] Stage 16 – Owner requests (Dec 10 2026, batch 3). **Before:** suite 194 passed / 0 failed. (a) Every Outlook attachment (single, combined, employee drafts) carried `Matched WFM Dept Path` and `Portfolio Match Note`. (b) One 200 MB upload limit for every page (`server.maxUploadSize = 200`, `MAX_UPLOAD_BYTES`); a 218 MB CSV (505k × 60) reads in ~9 s, cleans in ~8 s, ~3 GB peak RAM; File Fresh → audits hand-off always wrote XLSX (very slow at this size, fails beyond 1,048,576 rows); no row filters in recipes. (c) Column reorder = typing Order numbers in a grid. (d) HR download held `Match Status - <file>` columns + `Lookup Status`; report sheets only via a checkbox. (e) HR lookups could only key on the working file's own columns (no cascade). **Plan (owner-approved):** strip the two columns from attachments only; File Fresh limit 500 MB (others stay 200 MB), CSV→CSV hand-off, row filters in recipes; drag-and-drop column order (`streamlit-sortables`, falls back to built-in tools) + bulk tools + bulk rename; HR clean download + separate match-report download + stats on page; cascade matching. **After:** suite 238 passed / 0 failed (new: `test_hr_cascade_and_clean.py` 15, `test_file_fresh_dec10.py` 28, attachment test in `test_email_templates.py`; `test_hr_engine.py` unicode test now expects the clean 2-column download). Golden parity unchanged. (a) `outlook_drafts.attachment_bytes` drops `EMAIL_HIDDEN_COLUMNS` for every attachment; downloads and the TOR split files keep them. (b) `server.maxUploadSize = 500`; File Fresh uploader/validation 500 MB (`FILE_FRESH_MAX_UPLOAD_BYTES`); audits + HR still check 200 MB and the message now points to File Fresh. Hand-off: CSV sources → plain CSV with the parsed rows attached (no formula prefix, no re-parse; per-audit test proves results equal a direct CSV upload); Excel sources → XLSX as before (refused with a hint above 1,048,575 rows); HR → XLSX unless too big (CSV). Measured on a 226 MB / 600k-row TOR CSV: upload accepted, read 7.1 s, clean + Status filter 1.7 s (→ 200k rows), hand-off 0.3 s (6 MB CSV) vs the old XLSX write. Row filters (`Recipe.row_filters`, keep/remove × any of/contains/blank, run after find & replace, before duplicates/renames; recipe JSON stays version 1, older recipes load). Found while testing: 7 and 7.0 compared as "7" but displayed as "7.0"; whole floats now show/compare as integers (same as CSV export). (c) Arrange & rename: drag & drop (`streamlit-sortables`, optional import), move selected top/bottom, sort A→Z/Z→A, reset to file order, Order numbers, bulk rename (find & replace in names, paste list). (d)(e) HR clean download, match report button, page stats, capabilities summary, cascade (`engine.processing_order`, cycle/missing checks). Browser-checked with Playwright: HR refuses the 226 MB file with the File Fresh hint; File Fresh takes it, drag reorders, bulk rename, filter preview "keeps 332 of 996", Send and open → audits page "Ready · tor_big - Fresh.csv"; HR cascade EE ID→Email→Manager download correct. **Validate on Windows:** pip install the new requirement, one big-file File Fresh → audit run, one Outlook draft to confirm the attachment columns.
- [x] Stage 15 – Owner request: remove the Unprocessed TORs creation-date cutoff. **Before:** only open-status TORs created before a cutoff (default today − 3 days, Step 2 date picker) were flagged; newer TORs and TORs with a blank/unreadable Creation Date were silently not flagged; Creation Date was a required column; Audit Finding = "Unprocessed TOR created before <date>"; the email said "…for more than three (3) days…". Suite 192 passed / 0 failed. **After:** every open-status TOR is flagged (`rules.audit_unprocessed_tors`; `cutoff_date` accepted and ignored so old callers/settings still work); Creation Date optional (required = EE ID, Status); Days Since Creation kept (blank for blank/unreadable dates, listed last, counted in notes); finding text "Unprocessed TOR (open status)"; date picker replaced by a caption; email "…that have remained in Submitted/Pending status and have not yet been actioned." (no day count); Steps and summary line updated. Unchanged: open-status list, email-only filters (In Charge/Preceptorship, future-dated Pending), recipient rules, split files, file names. Parity test: TOR cases must equal the legacy rows (finding text aside) plus only the newly flagged 3002; all other audits identical. Suite 194 passed / 0 failed.
- [x] Stage 14 – Owner requests (Dec 10 2026). **Before:** suite 163 passed / 1 failed (`test_audit_workbook_is_not_filtered_only_the_email` – date-dependent: `create_outlook_draft` used the real today, so on Dec 10 a TOR starting Dec 10 was no longer "future"). Auto-find "N days" = rolling N×24 h (1 ≠ "today"). Excel uploads were parsed 2–3× per run (column pickers, each audit sharing the export); a 30k-row xlsx takes ~2.4 s per parse vs ~0.1 s for CSV. Run notes opened automatically on warning cards. **Plan (owner-approved):** (1) run notes collapsed; (2) "Only today's exports" auto-find option; (3) parse each Excel upload once, keeping cell types (literal CSV rejected: would turn dates/numbers in output workbooks into text); (4) "Employee Number & Name" (`123456 - SMITH,JOHN`) accepted as the employee ID everywhere; (5) Unprocessed TORs PC / Manager / Sustainment split files (Manager = In Charge/Preceptorship only; future-dated Pending only in the full file; splits also in the ZIP). **After:** suite 192 passed / 0 failed (28 new in `tests/test_owner_requests_dec10.py`; the date-dependent test now pins today via a new optional `today` on `create_outlook_draft`; ZIP test expects the TOR Managers split). Golden parity (79 cases) unchanged. Playwright run of the real app: XLSX TOR export with only *Employee Number & Name* → converted once on upload, ID column auto-picked, portfolio matched, notes collapsed, PCs/Managers/Sustainment downloads correct. Changed: `downloads.py` (`today_only`), `common/files.py` (parse-once cache on `MemoryUpload`, `prepare_upload`, combined-ID fallback), `common/text.py` (`employee_key`), `config.py` (`COMBINED_ID_COLUMNS`), `email_filters.py` / `outlook_drafts.py` (same rules exposed as masks: `in_charge_or_preceptorship`, `future_pending`, `pc_email_mask`), new `audits/tor_splits.py`, `audits/runner.py` (`extra_files`, ID note), UI pages. **Validate on Windows:** one real run with an XLSX export, with *Only today's exports* on, and compare the TOR PCs file with the PC Outlook draft attachment.
- [x] Stage 13 – Owner rules: In Charge/Preceptorship email filter limited to Unprocessed TORs; casuals audit never flags 131.1-LOA Vac Grtr 20; CTO/OTO/STO cascade gets PC/Coordinator and combined emails that send only Hours Mismatched rows (employee drafts too).
- [x] Stage 9 – Audits: CTO/OTO/STO cascade fixed (crash on blank Duration; per-employee scans made it take minutes on full exports; downloads/actions moved to the top of each card; one card can no longer hide the others; visible Employee emails picker). Download all audits (ZIP) + detailed run report CSV. Unprocessed TORs: EN/FR open statuses (Submitted, Pending, Suspended + Soumis, En attente, Suspendu). Tests `tests/test_audit_fixes.py`, new AppTests.
- [x] Stage 8 – RFP "Generate New RFPs – All Agencies" as the main option; one Excel session and one tracker save for all agencies; same per-agency output as single-agency "Only new" (equivalence test `tests/test_all_agencies.py`). One-agency flow moved to an Advanced section, unchanged. Owner request.
- [x] Stage 7 – Outlook-Export run log: scrollbar, follow-latest, filter, next error/warning, copy (`exporter_core/log_buffer.py`). RFP reliability: bugs 23–28 (duplicate app windows, orphan/hijacked Excel, slow "Only new RFPs"); tests `tests/test_reliability_fixes.py`.
- [x] Stage 6 – File Fresh for large files (preview-first, on-click full processing, Arrow-vectorised cleaning, Excel→CSV quick convert, column shortlist tools); Kronos audits renamed **MySchedule Pro Audits** with Downloads auto-find per export (`audit_suite/downloads.py`, tests `test_downloads.py`).
- [x] Stage 5 – Audit-Processor: **File Fresh** page (core cleanup, recipes, batch/combine, audit + HR handoff). Tests: `test_file_fresh.py`, `test_file_fresh_ui.py`; browser-checked with Playwright (upload → pick header → clean → ZIP → HR handoff).

## Feature-parity checklist (HR Data Toolbox → Audit-Processor)

Evidence: `test_hr_parity.py` (54 combos vs original engine), `test_parity_audits.py` (79 golden cases vs legacy audit_app), Playwright browser run of both pages.

| Feature (source) | Location now | Parity |
|---|---|---|
| Working + N lookup files, CSV/XLSX/XLSM (HR) | `ui/hr_page.py`, `hr_toolbox/engine.py` (+XLS) | [x] |
| Per-lookup working identifier, composite keys (HR) | engine `process` | [x] |
| Match modes exact / standardized / soft contains, per-file Match Status (HR) | engine | [x] |
| Duplicate policy list/first/last/error, unique-only, delimiters (HR) | engine | [x] |
| Output naming + conflict separate/first-nonblank/combine (HR) | engine | [x] |
| Optional report sheets, mapping-profile JSON download (HR) | engine / hr_page | [x] |
| All 8 audits + Portfolio-only tool, 3-step flow (Audit) | `audits/`, `ui/audits_page.py` | [x] |
| PC Portfolio fallbacks, Employee Details, Outlook drafts (Audit) | `portfolio.py`, `outlook_drafts.py` | [x] (drafts mocked) |
| Audit Summary sheet (Audit) | **removed by request**; notes on screen + run report CSV | intentional |

Differences: shared header styling, formula-like text kept as text, per-tool isolation/counts, temp attachments deleted after use.

## Bug / risk register

| # | Project · location | Problem | Sev | Impact | Fix | Compat risk | Status |
|---|---|---|---|---|---|---|---|
| 2 | Audit · `excel_bytes` | Excel table ref/merge counted hidden `_` columns (CTO/OTO/STO audit) → table wider than header; Excel may "repair" file | High | Corrupt-looking workbook | Size from visible columns | None | [x] tested |
| 3 | Audit · Outlook drafts | Attachment xlsx with HR data left in `%TEMP%` forever | Med | HR data retention | Delete after `Save()`, purge >24 h | None | [x] |
| 4 | HR · engine output | Text cells starting `=` written as live formulas | Med | Formula injection / broken cells | Store as text | Cell shows literal text | [x] |
| 5 | Audit · runner | One audit exception could leave misleading partial state; no counts | Med | Misleading success | Per-tool `ToolRun` status + counts + run report | None | [x] |
| 6 | Audit · TOR/NBA | Unparseable dates/hours silently excluded | Low | Silent row loss | Reported in run notes | None | [x] |
| 7 | Audit · Streamlit | Usage telemetry sent to data.streamlit.io | Low | Privacy | `gatherUsageStats=false` | None | [x] |
| 8 | Outlook · snapshot | Unreadable item recorded without any identity | High | Failed email untraceable | Folder + index + subject (if readable) in attempts, reports | None | [x] |
| 9 | Outlook · History | Commit every 100 items: crash loses ≤99 records → orphan files, re-export | High | Duplicate/untracked files | Commit per item; resume adopts valid existing file | Slightly slower writes | [x] tested |
| 10 | Outlook · save | `shutil.move` straight to final name: a network drop leaves truncated `.msg` with real name | High | Corrupt file looks exported | Copy to `.partial-*` then atomic rename; header verify | None | [x] tested |
| 11 | Outlook · duplicates | "Already exported" never checked the file exists | High | Silent missing backups | Stat+header check per duplicate; Retry Missing | None | [x] tested |
| 12 | Outlook · `upgrade_v1_5_2_database_fix.py` | Re-running regenerates and overwrites the exporter from v1.5.1 | Med | Code loss | Removed (obsolete; in git history) | None | [x] |
| 13 | Outlook · backups | `shutil.copy2` of a live DB can copy mid-transaction | Med | Unusable backup | SQLite backup API + integrity check | Backups now in `backup\` | [x] |
| 14 | Outlook · empty subject naming | (found during refactor) must stay "No Subject" | — | Name drift | Parity test vs v1.5.2 functions | None | [x] |
| 15 | Outlook · `InboxEmailExporter.spec` | Hard-coded `C:/Users/ndsouza/...` path | Low | Build only on one PC | Spec is regenerated by `build_v1_5_2.py`; now untracked | None | [x] |
| 16 | RFP · `app_utils.process_csv_and_fill_pdfs` | "No N rows, use blank RFP cells" fallback references `invoice_col_name` before assignment → `UnboundLocalError` | High | Generation fails with cryptic error for that tracker state | Move column-name resolution above the filter (see D3) | Fix would start generating RFPs for blank rows | [x] owner decision |
| 17 | RFP · generator "Skip tracker update" | Read-only `EmptyCell` has no `.column` → every row "not found", no preview file | High | Option silently does nothing | Use cell position | None (normal mode unchanged) | [x] tested |
| 18 | RFP · generator | Temp tracker CSV (invoice data) never deleted from `%TEMP%` | Med | Data retention | Delete in worker `finally` | None | [x] |
| 19 | RFP · merger `_merge_files` | Wrote merged PDF straight to final name; failure leaves truncated PDF | Med | Corrupt merged invoice | Temp name + `os.replace` | None | [x] tested |
| 20 | RFP · `requirements.txt` | Pillow, psutil, pywin32 imported but not listed | Med | Fresh install fails to start | Added (ranged) | None | [x] |
| 21 | RFP · end marker | With a leading blank column, the "Total" check reads the Unit column, not Site | Low? | Possible extra RFP for a Total row | See D4 | Business rule unknown | [x] owner decision |
| 22 | RFP · `check_page.build_ha_lookup` | Blank `Last Issued Check Num` becomes text `"nan"` | Med | `nan` may be written as Remittance ID | See D5 | Changes tracker values | [x] owner decision |
| 23 | RFP · recalc when packaged | `run_excel_recalc_subprocess` ran `[sys.executable, script]`; in the .exe `sys.executable` is MyAgencyPro itself, so every recalc opened a **second app window** and waited up to 600 s | High | "Multiple instances" during Generate; "Only new RFPs" appeared to hang | Exe is started with `--recalc-worker` (main.py runs only the recalc, no window); no console window (`CREATE_NO_WINDOW`) | None (same recalc, same tracker) | [x] tested |
| 24 | RFP · `utils/recalc_subprocess.py` | Run from source, it could not import `utils.app_utils` (wrong `sys.path`), so the recalc always failed and fell back into the app process | Med | UI freeze; doubled time | Adds project root to `sys.path` | None | [x] tested |
| 25 | RFP · `_force_excel_recalc` | `Dispatch` attached to the user's open Excel, then `Quit()` closed it; failures left hidden `EXCEL.EXE` processes; it lowered the priority of *every* Excel | High | Lost user work / orphan Excel instances | Private `DispatchEx` instance, always closed + quit in `finally`, its own pid killed only if it lingers; timeout stops worker and its Excel, no blind retry | None | [x] tested (fakes) |
| 26 | RFP · generator "Only new RFPs" | `_formula_cache_health` read read-only cells by address (each lookup re-parses the sheet): 3,000 rows ≈ 200 s, called up to 3× per run | High | "Only new" looked broken → staff used "all" | Single streaming pass (<1 s); same results | None | [x] tested |
| 27 | RFP · tracker index (generator + merger preview) | Same per-cell read-only access when building the invoice index / preview rows | Med | Slow "Skip tracker update" previews | Single `iter_rows` pass; later duplicates still win | None | [x] tested |
| 28 | RFP · generator thread | A second Generate quit()/wait()ed a running worker (freezes UI, cannot stop it); error path never freed the thread | Med | Overlapping runs, stuck thread | "Already running" message; thread/worker freed on finish and on error | None | [x] tested |
| 1 | Repo root | DBs, logs, audit xlsx, build/, dist/*.exe, `__pycache__` are tracked in Git | High | HR/email metadata in history | Untracked + ignored (D1) | `git pull` deletes local copies (owner confirmed backups) | [x] D1 |

## Decisions (all resolved by owner)

- **D1 – done.** DBs, backups, logs, build/dist, `.spec`, `__pycache__` and Macro-Vision save/log files untracked (`git rm --cached`, files kept on disk) and git-ignored. Other clones lose these files on `git pull` — owner confirmed backups exist.
- **D2 – done.** `HR Data Toolbox Web v1.3/` removed; recover from git history if ever needed.
- **D3 – done (report none).** No `N` rows + blank RFP cells → "No new RFPs to generate…" message; nothing generated.
- **D4 – done.** Vendor sheets put `Total` under Notes (Excel B) and the count under Invoice #. The old check read the Invoice # cell, so without the blank padding rows the footer would have produced an RFP for invoice "4" (proven by test). Now any `Total` left of Invoice # ends the sheet.
- **D5 – done.** Blank HA check numbers are empty, never `nan`.

## Known issues

- Fixed: `test_findings_identical_to_legacy` was date-dependent; the golden runner now pins "today" to the day the golden file was recorded.

## Remaining limitations / target-machine validation

- File Fresh: first worksheet is the default; other sheets are selectable. Dates are not reformatted (flagged only). Recipes match columns by name (case/space-insensitive), so renamed source columns need a fresh recipe.

- RFP all agencies: on Windows, run "Generate New RFPs – All Agencies" on a copy of the real tracker first and compare a few PDFs and the RFP Prepared column with a one-agency run.
- RFP (bugs 23–25): on Windows, run "Only new RFPs" once from the packaged exe and confirm no second MyAgencyPro window opens and no `EXCEL.EXE` stays in Task Manager afterwards; also with your own Excel workbook open (it must stay open).
- Outlook COM, Excel COM, Outlook drafts and the Tk/PySide6 GUIs on Windows were not run here (logic tested with fakes; RFP pages smoke-launched offscreen). Steps: `Outlook-Export/README.md` → "Validate on the target Windows PC"; Audit drafts: create one draft per audit type.
- `Outlook-Export/dist/InboxEmailExporter.exe` is the old v1.5.2 build. It stays compatible with the migrated DB (v1.5.2 only uses `exports`), but rebuild with `py build_v1_5_2.py` to get reconciliation/retry.
- Macro-Vision: no automated tests (needs a desktop session); syntax-checked only.
- No dependency vulnerability scanner was available offline; dependencies are pinned/ranged per project.

## Completed work

**Follow-up (after merge to main).** Outlook-Export: backward-compatibility tests on copies of the production DB and all backups (v1.5.1 and part-migrated v1.5.2 schemas) and both config files: historical rows unchanged, no re-export, old exe can still write. Audit-Processor: Outlook draft added for "OT Work rule and swapped in LCT"; all email wording updated per owner and moved to `audits/email_templates.py`; TOR email counts TORs and days from the cutoff.

**Owner decisions D1–D5.** Applied as above; RFP tests now 55 passing (no xfail), including the real AdvancedHome layout with and without padding rows.

**Stage 4 – Sweep.** Added Macro-Vision README. Ran all suites (Audit 89, Outlook 44, RFP 52 + 1 documented xfail), `py_compile` on every tracked script, ruff (pyflakes) on changed code, and searches for secrets (none), machine paths and TODOs (only in already-tracked artifacts → D1).

**Stage 3 – RFP regression coverage.** Added 53 characterization tests on the pinned dependency versions: invoice-number extraction, currency/filename helpers, real-template PDF field filling and names, tracker update (only the Y/N cell changes, formulas kept), HA lookup, merger naming/merge. Also an offscreen launch of all 9 pages. Fixed only behaviour-preserving issues (17–20); three items need your decision (D3–D5). No output names, columns or mappings changed.

**Stage 2 – Outlook-Export reconciliation.** Moved logic into `exporter_core/` (naming, database, engine, reconcile, reports, COM adapter) behind a fake-able `MailSource`. Added additive v2 schema (manifest, attempt history, runs) with pre-migration backup and `rollback-schema`; Validate / Retry Failed / Retry Missing; per-run Excel/CSV/JSON + reconciliation report; maintenance CLI. Validated by 44 tests covering every PROMPT scenario (incl. migration of a copy of the real 6,108-record DB, interrupted run + safe resume, naming parity with v1.5.2) and the GUI `execute()` path with fake COM. Real Outlook/exe validation steps are in `Outlook-Export/README.md` (not runnable here).

**Stage 1 – Audit-Processor merge.** Split the 1,255-line `audit_app.py` into `audit_suite/` (rules, portfolio, Excel, files, Outlook, runner, UI) and merged the HR Data Toolbox as a page. Removed the Audit Summary sheet per request (notes now on screen + run-report CSV). Validated by 89 pytest tests (legacy golden parity, HR engine parity, edge cases, AppTest) and a Playwright run of both pages. Original HR folder kept for rollback (D2).

**Stage 0.** Inspected all five projects, recorded boundaries and risks, added root `CLAUDE.md` and `.gitignore` (ignore rules only; no tracked file removed). Validated with `git status` (no tracked files changed).

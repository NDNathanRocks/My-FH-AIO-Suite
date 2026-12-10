# Audit Prepper (with HR Data Toolbox)

One local Streamlit app with four pages:

- **Home** – pick a tool; clear all uploaded data.
- **File Fresh** – the front door, built for big exports (**up to 500 MB per file**; the steps use a preview of the first 1,000 rows; the full file is read and cleaned only when you download or hand it off): upload one or many messy Excel/CSV files, confirm where the table starts (click the header row), shortlist columns from wide files (search, Select all / Deselect all, add/remove search matches, drop empty columns, fill % and example per column), then **arrange & rename** them (drag & drop in the *Order* tab, or select columns and *Move to top / bottom*, *Sort A → Z / Z → A*, *Reset to file order*; *Rename* tab: type new names, or *Bulk rename…* with find & replace in names or a pasted list of names, one per line). Quick-clean (blank rows/columns, extra spaces, repeated headers, duplicates, find & replace, **row filters**: keep only / remove rows where a column *is any of* some values, *contains* some text, or *is blank*; values are picked from the preview or typed; case and extra spaces are ignored; each filter shows how many preview rows it keeps before you add it), then export XLSX/CSV (single, ZIP, or Quick Combine) or send the result straight to an audit or the HR Data Toolbox. Cleanup choices (row filters included) can be saved and reloaded as a recipe (`.json`; recipes saved before row filters still load). **Quick convert** turns any Excel sheet into CSV as-is (no cleaning). Drag & drop needs the optional `streamlit-sortables` package (in `requirements.txt`); without it the page shows the other tools only.
- **MySchedule Pro Audits** – guided 3-step flow (select → upload & configure → review & run) for: 43/843 on GRTW, GRTW shift mismatch, OT work rule with 5.2 LCT, Unprocessed TORs, Casuals with LOA 1##.1, Negative accrual bank, NBA OC > 72 h, CTO/OTO/STO cascade to LOA, and PC Portfolio Enrichment Only. Optional Outlook drafts.
- **HR Data Toolbox** – enrich a working Excel/CSV file from any number of lookup files (merged from the former `HR Data Toolbox Web v1.3` app, removed in favour of this page; same matching rules). A summary of what it can do sits at the top of the page.
  - **Download** = the working file's original columns + the added columns only. Match details are on the page (metrics, per-lookup table, *Match status per row*, *Unmatched*, *Duplicates* tabs) and in a separate **Download match report (Excel)** button (Match Detail, Unmatched Records, Duplicate Lookup Keys, Run Summary, Lookup File Results). This replaces the old *Include statistics and data-quality sheets* checkbox.
  - **Cascade matching**: a lookup can match on a column that an earlier lookup adds, e.g. working file `EE ID` → File B adds `Email` → File C matches on that `Email` and adds `Manager Name`. In the lookup's *Working-file identifier* pick the 🔗 option (`🔗 Email · from 1. FileB.xlsx`). Lookups run in dependency order whatever the upload order; the *Match flow* line shows the order, and circular or broken chains are explained and block the run. Rows where the earlier lookup found nothing stay blank in the later one; if the earlier lookup joined several values into one cell, the page warns and counts those rows.

## Setup and run

```bash
python -m pip install -r requirements.txt
streamlit run audit_app.py
```

Windows: run `install.bat` once, then `run.bat`. Outlook drafts need Windows, classic Outlook and `pywin32`.

## Auto-find exports in Downloads (MySchedule Pro Audits)

Each export tile picks the newest file in your Downloads folder whose name starts with the export's saved name start (MySchedule names files `<Data view>_<yyyymmddHHMMSS>.csv`, e.g. `Time_Summary_by_Pay_Code_20261204114121.csv`). Defaults cover every MySchedule export; Power BI reports (Supervisor Portfolio, Employee Details) have none until you set one.

- **From Downloads** lists recent matches, newest first; pick an older one and it stays picked. Uploading a file always wins.
- **⚙ Auto-find** on each tile edits the name start, or *Use current file* learns it from the file in use.
- Both Time Summary slots share a name start: the second slot takes the next-newest match and shows a warning so you can confirm which is which.
- **📂 Auto-find exports in Downloads** (top of step 2): on/off, folder (blank = your Downloads, including a redirected/OneDrive one), and an age limit (default 7 days). The day limit is a rolling window counted back from now: **1 = the last 24 hours** (so at 9 AM it still includes files from 9 AM yesterday). Turn on **Only today's exports** to use only files downloaded today (since midnight); it overrides the day limit.
- Settings: `%APPDATA%\AuditPrepper\settings.json` (Windows) or `~/.audit_prepper/settings.json`; only folder, name starts, age limit and the today-only switch are stored (older settings files load with today-only off). Unfinished downloads (`.crdownload`), Office lock files (`~$`) and empty files are ignored. Files are read into memory; nothing is written to Downloads.

## Inputs and outputs

- Inputs: CSV, XLSX, XLSM, XLS exports (≤200 MB each for audits and the HR Data Toolbox; ≤500 MB in File Fresh). A bigger file gets a message pointing to File Fresh: keep only the columns/rows you need there, then *Continue in another tool*. From File Fresh, CSV files reach the audits as CSV (fast, no Excel row limit; results identical to uploading the CSV directly, tested per audit); Excel files still go across as Excel so dates and numbers keep their types (more than 1,048,575 rows from Excel sources is refused with a hint to filter). The HR hand-off stays Excel unless the table is too big for one sheet (then CSV). The header row is detected within the first 50 rows; column names match case- and whitespace-insensitively. See `AUDIT_SPEC_TEMPLATE.md` to request a new audit.
- **Excel files are converted once, on upload.** Reading Excel is the slow part (a 30,000-row XLSX takes ~2.4 s to read vs ~0.1 s as CSV), and an export used to be read 2–3 times per run (column pickers, each audit that shares it, the run). Now each Excel upload (or Downloads auto-pick) is read once into an in-memory table that keeps real dates and numbers, and every later step reuses it, so runs are as fast as with CSV. It is deliberately **not** a CSV text conversion: that would turn dates and numbers in the output workbooks into text and change how numeric columns sort. Audit results and workbooks are identical to before (tested). A corrupt Excel file reports the same error as before, at the same step.
- **Employee Number & Name** columns (`123456 - SMITH,JOHN`): the employee ID is the digits before the dash. It works in every audit and in PC Portfolio Enrichment Only. The column is auto-picked as the identifier when a file has no EE ID / Employee ID column. If a built-in audit's export has no EE ID / Employee ID column but has *Employee Number & Name*, an `EE ID` (or `Employee ID`) column with the extracted number is added just before it (the original column is kept) and the run notes say so. When a real ID column exists it is always used. Plain IDs are unchanged.
- After a run: **Download all audits** gives one ZIP with every audit workbook plus the run report. The **run report CSV** opens in Excel with a summary (date, audits run, succeeded/warnings/failed, total findings) followed by one row per audit: source file, rows read, findings, employees flagged, findings by type, portfolio matched/unmatched, Excel file name, run time and numbered notes.
- **Unprocessed TORs split files** (next to the full download; also in the Download all ZIP), for reference and stats. The full workbook is unchanged.
  - *PCs*: exactly the PC email attachment (no In Charge / Preceptorship, no future-dated Pending TORs, only rows with a real Portfolio Email and a coordinator that is not blank or Sustainment Team).
  - *Managers*: every In Charge / Preceptorship row (these rows are only in this file).
  - *Sustainment*: every other row not in the PC file (Unassigned, No Matched Portfolio, Sustainment / Sustainment Team, blank Portfolio Description, no usable Portfolio Email).
  - Pending / En attente TORs starting after today (not In Charge / Preceptorship) are only in the full file; the run notes give the count and the rows per file. PCs + Managers + Sustainment + those = every row.
  - Without PC Portfolio details only the Managers file is made. Files: `[SUS] Audit - Unprocessed TORs - PCs|Managers|Sustainment YYYY-MM-DD.xlsx`. Logic: `audit_suite/audits/tor_splits.py`.
- Run notes on each result card start collapsed (click *Run notes* to open); they are also in the run report CSV.
- Unprocessed TORs flags **every** request whose Status is **Submitted, Pending, Suspended, Suspendu, Soumis or En attente**, however recently it was created (the former 3-day creation-date cutoff and its date picker were removed, Dec 2026) (English and French; case and accents ignored). Refused/Refusé, Supprimé (deleted) and blank are not flagged. The list is `TOR_OPEN_STATUSES` in `audit_suite/audits/rules.py`. Audit Finding: *Unprocessed TOR (open status)*. Creation Date is optional: when present it gives *Days Since Creation* and the oldest-first order; TORs with a blank or unreadable Creation Date are still flagged, listed last with a blank Days Since Creation, and counted in the run notes.
- CTO/OTO/STO cascade: the **Employee emails** section lists employees whose leave is estimated to have cascaded to LOA (searchable by EE ID or name), lists only Hours Mismatched occurrences (pre-selecting those with estimated LOA) and fills the employee email from Employee Details.
- Audit output: `[SUS] Audit - <audit name> YYYY-MM-DD.xlsx` with a single **Audit Results** sheet. Run notes (portfolio fallbacks, duplicate department paths, unmatched rows, skipped blank rows) are shown on screen and in the downloadable **run report CSV**, not in the workbook.
- HR output: `HR_Enriched_YYYY-MM-DD_HHMM.xlsx` (`Enriched Data`, plus optional report sheets). Text starting with `=` is stored as text, never as a formula.

## Outlook drafts

Available for every audit once PC Portfolio details are added (the CTO/OTO/STO cascade also has per-employee drafts). Subject and wording live in `audit_suite/audits/email_templates.py` (plain text; blank line = new paragraph). The Unprocessed TORs email fills in the TOR count ("…that have remained in Submitted/Pending status and have not yet been actioned"; no day count since there is no cutoff). Standard rules: sent on behalf of `mySchedulehelpline@fraserhealth.ca`; rows with a blank coordinator, Sustainment Team or no Portfolio Email are left out of the attachment **and** their contacts are not emailed; the attachment is a filtered copy and the full workbook is unchanged. **Email attachments leave out `Matched WFM Dept Path` and `Portfolio Match Note`** (single, combined and employee drafts); downloads keep them.

**Send audit emails to** (switch above the results, applies to every audit email, including the CTO/OTO/STO employee drafts' CC):
- *Portfolio contacts (PCs)*: To = unique Portfolio Emails (help-line address removed); CC = help line + the rows' coordinators.
- *Coordinators and Leaders*: rows with no matched portfolio are also left out. To = the rows' coordinators. CC = help line + each coordinator's leader + every leader not assigned coordinators (Bonnici, Goddard, Sachedina, Tambeau, Vogt).
- Contacts and the coordinator → leader map are in `audit_suite/config.py` (`COORDINATOR_EMAILS`, `LEADER_EMAILS`, `COORDINATOR_LEADERS`); update them there when the org chart changes. Each email button shows the To/CC it will use.

**Email-only filters** (the downloaded workbooks stay complete; only the email attachment and its recipients are filtered, and each email button says what was held back):
- Unprocessed TORs: rows whose *Subtype Name* is **In Charge** or **Preceptorship** are kept separate and never emailed.
- CTO/OTO/STO cascade: only **Hours Mismatched** rows are emailed (PC, Coordinators and Leaders, combined and employee drafts); Hours Match rows stay in the Excel file.
- Unprocessed TORs: **Pending / En attente** TORs whose *Start Date* is after today are not emailed (on the 9th, Pending TORs starting on the 10th or later are left out). Submitted, Soumis, Suspended and Suspendu are unaffected.
- Column names are matched loosely (case, spacing and punctuation ignored). If a Start Date or Subtype column cannot be found, a note says so and that filter is skipped.

**Email several audits together**: with two or more emailable audit results, the *Email several audits together* button opens a panel. Pick the audits and the recipient mode; it shows the rows each audit adds, the merged To/CC and the subject, then *Create combined Outlook draft* builds one email with one greeting, a list of the included audits with a one-line "what to action" summary each (`SUMMARIES` in `audits/email_templates.py`), a section per audit and one Excel attachment per audit. Audits with nothing left to send are skipped.

**PC Portfolio Enrichment Only (several files)**: upload one or more already-filtered tables in Step 2; they are enriched together in one run. Per file you set the audit name (used for the Excel file and email; defaults to the file name without `[SUS] Audit -` and the date), the employee ID / date match columns, the email subject and a 1-2 line "what to action" text. Each file gets its own result card with an Outlook draft button (PCs or Coordinators and Leaders) and can be picked in *Email several audits together*. These files are pre-filtered, so no audit rules or email-only filters are applied; the standard recipient rules (no Sustainment Team, blank coordinator or no-portfolio rows) still apply. A table sent from File Fresh joins the file list.

**Audit accuracy rules** (see each audit's *Steps*, kept in `audits/steps.py`): 43/843 counts only stat codes 43 and 843 (not 143.1 or 1043); OT work rules match OT as its own word (not Rotating/Hotel); Non-Casual is not Casual, and 131.1-LOA Vac Grtr 20 is never flagged in the casuals audit; NBA and NCO codes are matched by code number (521, 522, 96.1, 96.2, 98.1) so spacing differences don't matter; LOA is matched as a word (not Float); hours/balances accept H:MM, decimal hours, (H:MM) and Excel number/time cells, and unreadable balances are counted in the run notes.

## Reliability

- Each audit runs in isolation: a failing audit is reported as failed and the others still finish. Per tool: rows read, findings, blank rows skipped; overall: succeeded / with warnings / failed.
- Run buttons are disabled while a run is in progress.

## Big files: limits and safety barriers

The app runs on one PC, so every step that reads a whole file, or builds a big result, is protected so it cannot exhaust memory and freeze or crash Windows (`audit_suite/common/resources.py`):

| Barrier | Where | What the user sees |
|---|---|---|
| Upload size: 200 MB per file for audits / HR, 500 MB in File Fresh; File Fresh holds at most 1 GB of files per browser session | every upload box | message pointing to File Fresh / asking to remove finished files |
| **Memory check before every full read** (estimate: CSV ~10× its size to read, ~16× for an audit/enrichment run; Excel ~3× its unpacked sheet XML) against free memory minus a reserve (1 GB or 10 % of RAM, whichever is more) | audit reads, File Fresh full clean / export / hand-off, HR file loading and HR run, audit workbook building | "needs about X GB, only Y GB can be used safely… Nothing was changed" with what to do; the job never starts half-way |
| Excel archive check (refuses workbooks that unpack to > 3 GB or > 200× their size: damaged or "ZIP bomb" files) | every upload, before any parser runs | "the file may be damaged; export it again" |
| **One heavy job at a time** (audit run, File Fresh full clean / conversion / export / hand-off, HR run). A second tab or person waits up to 90 s, then gets a "busy, try again" message. Memory is released after each job. | whole app process | spinner, then a message if still busy |
| Excel row limit (1,048,575 data rows) checked before writing | all Excel outputs | "use CSV or filter the rows first" (File Fresh warns before you click) |
| Big plain workbooks (> 200,000 cells: File Fresh Excel export, HR download) are **streamed** row by row: same look, memory stays flat whatever the size | Excel writing | nothing (faster) |
| Only one full File Fresh table kept in memory, freed after a hand-off; HR tables read once per file and sheet and kept only while the file is uploaded; uploads are not re-copied on every click | caches | nothing (faster) |

A refused File Fresh download shows "Failed to generate file" in the browser; the reason appears on the page at the next click. If free memory cannot be read (very unusual), the checks step aside rather than block work. Measured on a 600k-row, 226 MB TOR CSV (4-core, 16 GB Linux test machine): File Fresh read 7 s, clean + filter 2 s, hand-off 0.3 s; an audit on 100k rows 12 s (was 36 s: per-cell style objects in the audit workbook are now built once and reused, the workbook is identical).

## Temporary data policy

Uploads stay in the browser session's memory and are never written to disk. Parsed reference tables are cached in memory for ≤1 hour. Outlook attachments are written to `%TEMP%\AuditPrepper`, deleted once Outlook saves the draft; anything older than 24 h there is purged on next use. **Clear all uploaded data now** (Home) empties everything immediately. Streamlit usage telemetry is disabled in `.streamlit/config.toml`.

## Layout

```
audit_app.py              entry point (page wiring only)
audit_suite/config.py     constants, URLs, coordinator map
audit_suite/common/       text helpers, upload validation/reading, Excel writers
audit_suite/audits/       rules, leave cascade, registry, runner
audit_suite/portfolio.py  PC Portfolio matching
audit_suite/outlook_drafts.py, audit_suite/hr_toolbox/engine.py
audit_suite/file_fresh/   File Fresh logic: table (header guess), cleaning (recipe), combine, export, handoff
audit_suite/ui/           Streamlit pages
tests/                    pytest, synthetic fixtures only
```

## Tests

```bash
python -m pip install -r requirements-dev.txt
python -m pytest tests
```

`tests/golden/audit_legacy.json` holds findings produced by the pre-refactor app; `test_parity_audits.py` proves the refactor matches them. `test_hr_parity.py` compared the merged HR engine with the original v1.3 engine before that folder was removed; it now skips (restore the folder from git history to re-run it).

## Limitations

- Source formulas are read as cached values (outputs are new workbooks).
- Outlook draft creation is mocked in tests; verify on the target PC by creating one draft per audit type.
- A semicolon-delimited CSV with title rows above the header may be misread (unchanged from before); export as comma CSV or XLSX.

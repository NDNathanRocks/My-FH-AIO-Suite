"""Static configuration shared by the audit tools."""
from __future__ import annotations

import re

APP_TITLE = "Audit Prepper"
DATE_FMT = "%Y-%m-%d"
HELP_EMAIL = "mySchedulehelpline@fraserhealth.ca"
MAX_UPLOAD_BYTES = 200 * 1024 * 1024  # audits + HR Data Toolbox, per file
# File Fresh takes bigger exports so they can be trimmed before an audit/HR run.
# .streamlit/config.toml server.maxUploadSize must be at least this (in MB).
FILE_FRESH_MAX_UPLOAD_BYTES = 500 * 1024 * 1024
# All files File Fresh holds at once in one browser session (each is kept in memory).
FILE_FRESH_SESSION_MAX_BYTES = 1024 * 1024 * 1024
UPLOAD_TYPES = ("csv", "xlsx", "xlsm", "xls")
EMAIL_RE = re.compile(r"[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}", re.IGNORECASE)

# Intentionally a soft map: if a coordinator is absent, Outlook receives the cleaned name.
# Keys are the name after "Coordinator N - " in the Supervisor-Portfolio report, casefolded.
COORDINATOR_EMAILS = {
    "heather whitworth": "Heather.Whitworth@fraserhealth.ca",
    "patrice fugah": "patrice.fugah2@fraserhealth.ca",
    "praveena gopal": "Praveena.Gopal@fraserhealth.ca",
    "rachelle tambeau": "rachelle.tambeau@fraserhealth.ca",
    "ekjot mahli": "ekjot.malhi@fraserhealth.ca",  # spelled "Mahli" in the report
    "ekjot malhi": "ekjot.malhi@fraserhealth.ca",
    "rashika nand": "Rashika.Nand@fraserhealth.ca",
    "jennifer hill": "jennifer.hill1@fraserhealth.ca",
    "sandy ardawa": "sandy.ardawa@fraserhealth.ca",
    "benjamin mash": "Benjamin.Mash@fraserhealth.ca",
}

# Staffing Services leaders (for "Coordinators and Leaders" emails).
LEADER_EMAILS = {
    "jessica bonnici": "jessica.bonnici@fraserhealth.ca",
    "leisa goddard": "leisa.goddard@fraserhealth.ca",
    "andrew mochrie": "Andrew.Mochrie@fraserhealth.ca",
    "nikki piecha": "Nikki.Piecha@fraserhealth.ca",
    "zai sachedina": "Zai.Sachedina@fraserhealth.ca",
    "chris spurr": "chris.spurr@fraserhealth.ca",
    "rachelle tambeau": "rachelle.tambeau@fraserhealth.ca",
    "nathan tiessen": "Nathan.Tiessen@fraserhealth.ca",
    "corina vogt": "Corina.Vogt@fraserhealth.ca",
}

# Coordinator -> leader (org chart, Dec 2026). A leader is copied only when one of their
# coordinators has rows in the email; leaders not in this map are always copied.
COORDINATOR_LEADERS = {
    "heather whitworth": "nathan tiessen",
    "patrice fugah": "nathan tiessen",
    "praveena gopal": "nathan tiessen",
    "rachelle tambeau": "chris spurr",  # Coordinator 4: unassigned, was Rachelle Tambeau
    "ekjot mahli": "chris spurr",
    "ekjot malhi": "chris spurr",
    "sandy ardawa": "chris spurr",
    "rashika nand": "andrew mochrie",  # until further notice
    "jennifer hill": "nikki piecha",  # Coordinator 7 & 8, starting Dec 15
}

SCHEDULE_AUDIT_URL = "https://fraserhealthaut.prd.mykronos.com/ia#/dataView/1708"
SUPERVISOR_PORTFOLIO_URL = "https://app.powerbi.com/groups/me/reports/a99ac431-f485-4899-8a9c-9821fe7951a3/227eea054fdff4092823?ctid=31f660a5-192a-4db3-92ba-ca424f1b259e&experience=power-bi&clientSideAuth=0"
EMPLOYEE_DETAILS_URL = "https://app.powerbi.com/groups/me/reports/b68931ac-cc8c-4093-a0a5-04db175577b8/48704422ffb5fa4db8e2?ctid=31f660a5-192a-4db3-92ba-ca424f1b259e&experience=power-bi"

SCHEDULE_AUDIT_COLUMNS = ("EE ID", "Shift Date", "Shift Start Time", "Scheduled Transfer Location",
                          "Primary location (path)", "Schedule Audit Edit Date", "Schedule Audit Edit Time")
SUPERVISOR_COLUMNS = ("Coordinator Name", "Portfolio Description", "Portfolio Email", "WFM Dept Path")
EMPLOYEE_DETAILS_EXPECTED = ("EmployeeNumber", "Email", "Employee Name")
EMPLOYEE_DETAILS_REQUIRED = ("EmployeeNumber", "Email")
TIME_SUMMARY_EXPECTED = ("EE ID", "Last Name", "First Name", "Actual Total Hrs (Include Corrections)",
                         "Pay Code Name", "Worker Type", "Labour Agreement")
TIME_SUMMARY_REQUIRED = ("EE ID", "Actual Total Hrs (Include Corrections)", "Pay Code Name")

DATE_COLUMN_ALIASES = ("Start Date Time", "Shift Date Time", "Start Date", "Shift Date",
                       "Date", "Work Date", "Workdate")
# Columns holding "ID - LAST,FIRST" (e.g. "123456 - SMITH,JOHN"); employee_key() takes the leading ID.
COMBINED_ID_COLUMNS = ("Employee Number & Name", "Employee Number and Name", "Employee Number & Employee Name")
EMPLOYEE_ID_ALIASES = ("EE ID", "Employee ID", "EmployeeNumber", "Employee Number", *COMBINED_ID_COLUMNS)
NO_DATE_OPTION = "No date column - use EE ID-only fallback"

# Outlook draft attachments are written here and deleted as soon as Outlook has
# copied them into the draft. Anything older than this is purged on next use.
TEMP_SUBDIR = "AuditPrepper"
TEMP_MAX_AGE_SECONDS = 24 * 3600

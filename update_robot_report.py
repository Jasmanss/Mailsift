"""Robot Data Collection - Outlook email parser and Excel report builder.

Reads the GB and ASRS robot data collection emails from the Outlook
inbox, parses the numbers, and rebuilds 'Robot Data Collection.xlsx' with
shift-level logs and Daily / Weekly / Monthly summaries. Rows already in
the workbook are kept even if the source email is later deleted from the
inbox.

Site-specific values (sender names, shared-drive path) live in
config.json next to this script - copy config.example.json to start.

Run:  python update_robot_report.py   (or double-click 'Update Robot Report.bat')
"""

import datetime as dt
import json
import os
import re
import sys
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

BASE = Path(__file__).resolve().parent
XLSX = BASE / "Robot Data Collection.xlsx"
LOG_FILE = BASE / "run_log.txt"
CONFIG_FILE = BASE / "config.json"

# In "--auto" runs, skip if the report was refreshed more recently than this.
STALE_AFTER_HOURS = 3


def load_config():
    if not CONFIG_FILE.exists():
        sys.exit(f"Missing {CONFIG_FILE.name}: copy config.example.json to "
                 f"config.json and fill in your sender names and share path.")
    with open(CONFIG_FILE, encoding="utf-8") as f:
        return json.load(f)


CONFIG = load_config()

# Emails are matched by sender: a message counts if its sender name or
# address contains one of these strings.
GB_SENDER = CONFIG["gb_sender"]
ASRS_SENDER = CONFIG["asrs_sender"]

# Team copy on a shared drive. Use a UNC path (\\server\share\...) rather
# than a mapped letter like Z:, because a scheduled task does not always
# see mapped drive letters. Published read-only so nobody edits a file
# that is overwritten on every refresh. Leave empty to stop publishing.
PUBLISH_DIR = Path(CONFIG["publish_dir"]) if CONFIG.get("publish_dir") else None

# Where to send a heads-up when the team copy cannot be updated. Leave
# empty to disable. Throttled so one ongoing problem sends one message
# per ALERT_EVERY_HOURS, not one per run.
ALERT_EMAIL = CONFIG.get("alert_email", "")
ALERT_EVERY_HOURS = 24


def log_line(msg):
    print(msg)
    with open(LOG_FILE, "a", encoding="utf-8") as f:
        f.write(msg + "\n")

# screws per unit, used for aggregate failure-rate formulas
# (matches the rates reported in the ASRS emails: NOK / (units x screws))
DB_SCREWS = 4
DC_SCREWS = 12

# Visible columns: the raw numbers, then the Big/Small math columns.
# Hidden columns (kept so the math columns stay live formulas, not
# hardcoded numbers): GB1/GB2 Fail % as reported in the email, and the
# individual 8" screw positions (needed to split big vs small).
GB_HEADERS = (
    ["Date", "Time", "Shift",
     '8" Parts', '8" NOK', '12" Parts', '12" NOK', '14" Parts', '14" NOK',
     "GB Big Screw Total", "GB Big Screw NOK",
     "GB Small Screw Total", "GB Small Screw NOK",
     "GB1 Fail %", "GB2 Fail %"]
    + [f'8" S{i}' for i in range(1, 11)]
    + ["Week Start", "Report ID"]
)
GB_FORMULA_COLS = {"GB Big Screw Total", "GB Big Screw NOK",
                    "GB Small Screw Total", "GB Small Screw NOK"}
GB_HIDDEN_HEADERS = (["GB1 Fail %", "GB2 Fail %"]
                     + [f'8" S{i}' for i in range(1, 11)] + ["Week Start"])


def col_for(header, headers=GB_HEADERS):
    return get_column_letter(headers.index(header) + 1)


# Big screws: 8" positions 7-10 only. Small screws: 8" positions 1-6, plus
# all of 12" (4 positions, already covered by the "12\" NOK" total) and all
# of 14" (2 positions, covered by "14\" NOK").
GB_BIG_SCREW_COLS = [col_for(f'8" S{i}') for i in range(7, 11)]
GB_SMALL_SCREW_COLS_8 = [col_for(f'8" S{i}') for i in range(1, 7)]

GB_LOG_FORMULAS = {
    "GB Big Screw Total": f"={col_for('8\" Parts')}{{r}}*4",
    "GB Big Screw NOK": "=" + "+".join(f"{c}{{r}}" for c in GB_BIG_SCREW_COLS),
    "GB Small Screw Total": (
        f"=({col_for('8\" Parts')}{{r}}*6)+({col_for('12\" Parts')}{{r}}*4)"
        f"+({col_for('14\" Parts')}{{r}}*2)"),
    "GB Small Screw NOK": (
        "=" + "+".join(f"{c}{{r}}" for c in GB_SMALL_SCREW_COLS_8)
        + f"+{col_for('12\" NOK')}{{r}}+{col_for('14\" NOK')}{{r}}"),
}

ASRS_HEADERS = (
    ["Date", "Time", "Shift",
     "Rework DT (min)", "HotPick DT (min)",
     "DB IPs", "DB NOK", "DB Fail %",
     "DC IPs", "DC NOK", "DC1 Fail %", "DC2 Fail %", "DC Fail %"]
    + [f"DB S{i}" for i in range(1, 5)]
    + [f"DC S{i}" for i in range(1, 13)]
    + ["Week Start", "Report ID"]
)
ASRS_HIDDEN_HEADERS = ["Week Start"]

SUMMARY_HEADERS = [
    "8\" Parts", "8\" NOK", "12\" Parts", "12\" NOK", "14\" Parts", "14\" NOK",
    "GB Big Screw Total", "GB Big Screw NOK",
    "GB Small Screw Total", "GB Small Screw NOK",
    "Rework DT (min)", "HotPick DT (min)",
    "DB IPs", "DB NOK", "DB Fail %",
    "DC IPs", "DC NOK", "DC Fail %",
    "GB Parts", "GB NOK", "GB Fail %",
    "GB Big Screw Fail %", "GB Small Screw Fail %",
]
SUMMARY_HIDDEN_HEADERS = ["GB Parts", "GB NOK", "GB Fail %",
                          "GB Big Screw Fail %", "GB Small Screw Fail %",
                          "DB Fail %", "DC Fail %",
                          "Rework DT (min)", "HotPick DT (min)"]

HEADER_FILL = PatternFill("solid", fgColor="1F4E79")
HEADER_FONT = Font(name="Arial", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="Arial", size=10)


# ---------------------------------------------------------------- parsing

def parse_header(body):
    # The crew name printed in the email body is always 'A' (source system
    # bug), so the shift is derived from the report time instead:
    # 06:01 = C shift, 14:01 = A shift, 22:01 = B shift.
    # A production day runs C -> A -> B: it starts with the C shift
    # clocking in at 10:00 PM the evening before and ends with B at
    # 9:59 PM. Every report therefore counts toward the date its email
    # arrives - the 06:01 C email OPENS that day (e.g. the C shift
    # clocking in Sunday 10 PM is Monday's shift).
    m = re.search(r"(\S+)\s+Crew Downtime Report:\s*"
                  r"(\d{4}-\d{2}-\d{2}) (\d{2}:\d{2})(:\d{2})(\.\d+)?", body)
    if not m:
        return None
    _, date_s, hhmm, ss, frac = m.groups()
    report_id = f"{date_s} {hhmm}{ss}{frac or ''}"
    hour = int(hhmm[:2])
    if 12 <= hour < 18:
        shift = "A"
    elif hour >= 18:
        shift = "B"
    else:
        shift = "C"
    return {
        "Shift": shift,
        "Date": dt.date.fromisoformat(date_s),
        "Time": hhmm,
        "Report ID": report_id,
    }


def parse_gb(body, warn):
    row = parse_header(body)
    if row is None:
        warn.append("GB email skipped: no 'Crew Downtime Report' header")
        return None
    for size in ("8", "12", "14"):
        block = re.search(rf"{size} Inch:(.*?){size} Inch total NOK:\s*(\d+)",
                          body, re.S | re.I)
        parts = re.search(rf"{size} Inch Total Parts:\s*(\d+)", body, re.I)
        row[f'{size}" Parts'] = int(parts.group(1)) if parts else 0
        row[f'{size}" NOK'] = int(block.group(2)) if block else 0
        if not block or not parts:
            warn.append(f"{row['Report ID']}: GB {size}\" section incomplete")
        if size == "8":
            screws = {}
            if block:
                for s, lh, rh, tot in re.findall(
                        r"Screw\s*(\d+):\s*(\d+)\s+(\d+)\s+(\d+)", block.group(1)):
                    screws[int(s)] = int(tot)
            for i in range(1, 11):
                row[f'8" S{i}'] = screws.get(i, 0)
    for gb in ("GB1", "GB2"):
        m = re.search(rf"{gb} Failure Rate:\s*([\d.]+)\s*%", body)
        row[f"{gb} Fail %"] = float(m.group(1)) / 100 if m else None
    return row


def parse_asrs(body, warn):
    row = parse_header(body)
    if row is None:
        warn.append("ASRS email skipped: no 'Crew Downtime Report' header")
        return None

    def num(pattern, cast=int, default=0):
        m = re.search(pattern, body, re.I)
        if m is None:
            warn.append(f"{row['Report ID']}: ASRS pattern not found: {pattern}")
            return default
        return cast(m.group(1))

    row["Rework DT (min)"] = num(r"Total Rework Downtime:\s*(\d+)\s*mins")
    row["HotPick DT (min)"] = num(r"HotPick Total Downtime:\s*(\d+)\s*mins")

    for robot, n_screws in (("DB", DB_SCREWS), ("DC", DC_SCREWS)):
        block = re.search(
            rf"{robot} Robot Screw Failures:(.*?){robot} Total IPs Completed:\s*(\d+)",
            body, re.S | re.I)
        screws = {}
        if block:
            for s, v in re.findall(r"Screw\s*(\d+):\s*(\d+)", block.group(1)):
                screws[int(s)] = int(v)
            row[f"{robot} IPs"] = int(block.group(2))
        else:
            warn.append(f"{row['Report ID']}: ASRS {robot} section incomplete")
            row[f"{robot} IPs"] = 0
        for i in range(1, n_screws + 1):
            row[f"{robot} S{i}"] = screws.get(i, 0)
        row[f"{robot} NOK"] = num(rf"{robot} Total NOK Screws:\s*(\d+)")

    pct = lambda p: (lambda m: float(m.group(1)) / 100 if m else None)(
        re.search(p, body))
    row["DB Fail %"] = pct(r"DB NOK Failure Rate:\s*([\d.]+)\s*%")
    row["DC1 Fail %"] = pct(r"DC1 NOK Failure Rate:\s*([\d.]+)\s*%")
    row["DC2 Fail %"] = pct(r"DC2 NOK Failure Rate:\s*([\d.]+)\s*%")
    row["DC Fail %"] = pct(r"\bDC NOK Failure Rate:\s*([\d.]+)\s*%")
    return row


# ---------------------------------------------------------------- outlook

def fetch_emails():
    import subprocess
    import time
    import win32com.client
    tasks = subprocess.run(["tasklist", "/FI", "IMAGENAME eq OUTLOOK.EXE"],
                           capture_output=True, text=True)
    outlook_was_running = "OUTLOOK.EXE" in tasks.stdout
    outlook = win32com.client.Dispatch("Outlook.Application")
    ns = outlook.GetNamespace("MAPI")
    if not outlook_was_running:
        # Outlook was just started by this script - likely a catch-up run
        # right after boot. Give it a minute to download mail that arrived
        # while the laptop was off, otherwise the run only sees old mail.
        print("  Outlook was not running - waiting 60s for mail sync...")
        try:
            ns.SendAndReceive(False)
        except Exception:
            pass
        time.sleep(60)
    found = {"GB": [], "ASRS": []}
    # Scan the Inbox AND every folder beneath it, so an Outlook rule that
    # files the reports into a subfolder does not silently starve the
    # report - which would look exactly like "no new emails today".
    for folder in walk_folders(ns.GetDefaultFolder(6)):
        for item in folder.Items:
            try:
                if item.Class != 43:  # MailItem
                    continue
                sender = f"{item.SenderName} {item.SenderEmailAddress}"
                body = item.Body
            except Exception:
                continue
            if GB_SENDER.lower() in sender.lower():
                found["GB"].append(body)
            elif ASRS_SENDER.lower() in sender.lower():
                found["ASRS"].append(body)
    return found


def walk_folders(folder):
    yield folder
    try:
        subfolders = list(folder.Folders)
    except Exception:
        return
    for sub in subfolders:
        yield from walk_folders(sub)


# ------------------------------------------------------- existing workbook

def read_existing(kind_headers):
    """Return {sheet_name: {report_id: row_dict}} from the current workbook."""
    existing = {name: {} for name in kind_headers}
    if not XLSX.exists():
        return existing
    wb = openpyxl.load_workbook(XLSX, read_only=True)
    for name, (headers, formula_cols) in kind_headers.items():
        if name not in wb.sheetnames:
            continue
        ws = wb[name]
        rows = ws.iter_rows(values_only=True)
        try:
            file_headers = list(next(rows))
        except StopIteration:
            continue
        for values in rows:
            row = {}
            for h, v in zip(file_headers, values):
                if h in headers and h not in formula_cols:
                    row[h] = v
            rid = row.get("Report ID")
            if rid:
                if isinstance(row.get("Date"), dt.datetime):
                    row["Date"] = row["Date"].date()
                if isinstance(row.get("Time"), dt.time):
                    row["Time"] = row["Time"].strftime("%H:%M")
                existing[name][str(rid)] = row
    wb.close()
    return existing


# ---------------------------------------------------------------- writing

def style_header(ws, n_cols):
    for c in range(1, n_cols + 1):
        cell = ws.cell(row=1, column=c)
        cell.font = HEADER_FONT
        cell.fill = HEADER_FILL
        cell.alignment = Alignment(horizontal="center", vertical="center",
                                   wrap_text=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:{get_column_letter(n_cols)}1"


def hide_columns(ws, headers, names, offset=0):
    """Hide the given columns and return their letters. openpyxl's own
    hidden flag is set here for good measure, but real Excel silently
    un-hides all but the first column of a contiguous hidden run when it
    resaves the file via COM - so the letters returned here get
    re-applied through the same COM session that does the final save
    (see recalc_with_excel)."""
    cols = [get_column_letter(offset + headers.index(h) + 1) for h in names]
    for col in cols:
        ws.column_dimensions[col].hidden = True
    return cols


def set_widths(ws, widths):
    for col, w in widths.items():
        ws.column_dimensions[col].width = w


def write_log(ws, headers, rows, formulas, formats):
    ws.append(headers)
    style_header(ws, len(headers))
    for i, row in enumerate(rows, start=2):
        for j, h in enumerate(headers, start=1):
            cell = ws.cell(row=i, column=j)
            cell.font = BODY_FONT
            if h in formulas:
                cell.value = formulas[h].format(r=i)
            else:
                cell.value = row.get(h)
            if h in formats:
                cell.number_format = formats[h]
    widths = {"A": 11, "B": 7, "C": 6}
    widths[get_column_letter(len(headers))] = 24
    set_widths(ws, widths)


LOG_FORMATS = {"Date": "yyyy-mm-dd", "Week Start": "yyyy-mm-dd"}
for _h in GB_HEADERS + ASRS_HEADERS:
    if _h.endswith("%"):
        LOG_FORMATS[_h] = "0.00%"
    elif _h not in ("Date", "Time", "Shift", "Report ID", "Week Start"):
        LOG_FORMATS[_h] = "#,##0"


def sumif(sheet, col, crit):
    return f"SUMIFS('{sheet}'!${col}:${col},{crit})"


def summary_formulas(row, crit_gb, crit_asrs):
    """Build the summary formulas for one row.

    crit_gb / crit_asrs: SUMIFS criteria referencing 'GB Log'/'ASRS Log'
    column A, as a format string receiving the row number, e.g.
    "'GB Log'!$A:$A,$A{r}" for an exact date match.
    """

    f = {}
    for h, col in [('8" Parts', "D"), ('8" NOK', "E"), ('12" Parts', "F"),
                   ('12" NOK', "G"), ('14" Parts', "H"), ('14" NOK', "I")]:
        f[h] = "=" + sumif("GB Log", col, crit_gb)
    for h, col in [("Rework DT (min)", "D"), ("HotPick DT (min)", "E"),
                   ("DB IPs", "F"), ("DB NOK", "G"),
                   ("DC IPs", "I"), ("DC NOK", "J")]:
        f[h] = "=" + sumif("ASRS Log", col, crit_asrs)
    r = row
    # cell positions inside the summary sheet (offset = first data column)
    return f, r


def write_summary(ws, key_headers, key_rows, crit_gb, crit_asrs):
    """key_headers: leading columns (e.g. Date/Day); key_rows: list of dicts
    holding the static key values. Aggregates are SUMIFS formulas."""
    headers = key_headers + SUMMARY_HEADERS
    ws.append(headers)
    style_header(ws, len(headers))
    off = len(key_headers)  # number of leading key columns
    col_of = {h: get_column_letter(off + i + 1)
              for i, h in enumerate(SUMMARY_HEADERS)}
    for i, key in enumerate(key_rows, start=2):
        for j, h in enumerate(key_headers, start=1):
            cell = ws.cell(row=i, column=j)
            cell.font = BODY_FONT
            cell.value = key[h]
            if h in ("Date", "Week Start", "Month"):
                cell.number_format = "yyyy-mm-dd" if h != "Month" else "mmm yyyy"
        cg = crit_gb.format(r=i)
        ca = crit_asrs.format(r=i)
        f, _ = summary_formulas(i, cg, ca)
        c = col_of
        f["GB Parts"] = f"={c['8\" Parts']}{i}+{c['12\" Parts']}{i}+{c['14\" Parts']}{i}"
        f["GB NOK"] = f"={c['8\" NOK']}{i}+{c['12\" NOK']}{i}+{c['14\" NOK']}{i}"
        ops = (f"{c['8\" Parts']}{i}*10+{c['12\" Parts']}{i}*4"
               f"+{c['14\" Parts']}{i}*2")
        f["GB Fail %"] = f"=IF({ops}=0,0,{c['GB NOK']}{i}/({ops}))"

        # Big/Small totals are already live formulas on each GB Log row -
        # just sum those columns across the matching date range.
        f["GB Big Screw Total"] = "=" + sumif(
            "GB Log", col_for("GB Big Screw Total"), cg)
        f["GB Big Screw NOK"] = "=" + sumif(
            "GB Log", col_for("GB Big Screw NOK"), cg)
        f["GB Small Screw Total"] = "=" + sumif(
            "GB Log", col_for("GB Small Screw Total"), cg)
        f["GB Small Screw NOK"] = "=" + sumif(
            "GB Log", col_for("GB Small Screw NOK"), cg)
        f["GB Big Screw Fail %"] = (
            f"=IF({c['GB Big Screw Total']}{i}=0,0,"
            f"{c['GB Big Screw NOK']}{i}/{c['GB Big Screw Total']}{i})")
        f["GB Small Screw Fail %"] = (
            f"=IF({c['GB Small Screw Total']}{i}=0,0,"
            f"{c['GB Small Screw NOK']}{i}/{c['GB Small Screw Total']}{i})")

        f["DB Fail %"] = (f"=IF({c['DB IPs']}{i}=0,0,"
                          f"{c['DB NOK']}{i}/({c['DB IPs']}{i}*{DB_SCREWS}))")
        f["DC Fail %"] = (f"=IF({c['DC IPs']}{i}=0,0,"
                          f"{c['DC NOK']}{i}/({c['DC IPs']}{i}*{DC_SCREWS}))")
        for h in SUMMARY_HEADERS:
            cell = ws.cell(row=i, column=off + SUMMARY_HEADERS.index(h) + 1)
            cell.font = BODY_FONT
            cell.value = f[h]
            cell.number_format = "0.00%" if h.endswith("%") else "#,##0"
    set_widths(ws, {get_column_letter(k + 1): (12 if k == 0 else 15)
                    for k in range(off)})
    return hide_columns(ws, headers, SUMMARY_HIDDEN_HEADERS)


def write_info(ws):
    lines = [
        ("Robot Data Collection - auto-generated report", True),
        ("", False),
        (f"Source: Outlook inbox emails from senders matching "
         f"'{GB_SENDER}' and '{ASRS_SENDER}'", False),
        ("Refresh: double-click 'Update Robot Report.bat' (or run "
         "'python update_robot_report.py') with this workbook CLOSED.", False),
        ("", False),
        ("Sheets", True),
        ("  GB Log / ASRS Log - one row per shift report email (raw numbers "
         "as reported in the email).", False),
        ("  Daily / Weekly / Monthly - roll-ups. Weeks run Sunday 10:00 PM "
         "to the next Sunday 9:59 PM (shift order C, A, B): the Sunday-night "
         "C shift opens the week, the following Sunday's B shift closes it.", False),
        ("", False),
        ("Assumptions", True),
        ("  Shifts: 06:01 email = C shift, 14:01 = A shift, 22:01 = B shift. "
         "The crew name printed inside the email is always 'A' "
         "(source system bug), so the shift is derived from the report time.", False),
        ("  Production day runs C -> A -> B: it starts with the C shift "
         "clocking in at 10:00 PM the evening before and ends with the B "
         "shift at 9:59 PM. Every report counts toward the date its email "
         "arrives - e.g. the C shift clocking in Sunday 10 PM reports "
         "Monday 6:01 AM and is Monday's shift.", False),
        ("  Aggregate Fail % = NOK screws / (units x screws per unit); "
         "screws per unit: 8\"=10, 12\"=4, 14\"=2, DB=4, DC=12. "
         "This matches the failure rates printed in the ASRS emails.", False),
        ("  GB Big Screw = 8\" screw positions 7-10 only (Total = 8\" Parts x 4). "
         "GB Small Screw = 8\" positions 1-6, plus all of 12\" (x4) and all of "
         "14\" (x2).", False),
        ("", False),
        ("Notes", True),
        ("  Log sheets are rebuilt on every refresh - do not type into them; "
         "rows are kept even after the source email is deleted from the inbox.", False),
        ("  Only the Inbox folder is scanned.", False),
        ("  Some columns are hidden by default (right-click column headers > "
         "Unhide to see them): GB1/GB2 Fail % and individual 8\" screw "
         "positions in GB Log; the combined GB Parts/NOK/Fail % and Big/Small "
         "Fail % in Daily/Weekly/Monthly. These still power the visible "
         "formulas - nothing is deleted, just tucked out of the way.", False),
        ("  Check 'run_log.txt' in this folder for a history of every refresh, "
         "including any parsing warnings from the silent 7 AM run.", False),
    ]
    for i, (text, bold) in enumerate(lines, start=1):
        cell = ws.cell(row=i, column=1, value=text)
        cell.font = Font(name="Arial", size=10, bold=bold)
    ws.column_dimensions["A"].width = 110


def manager_week_start(prod_date):
    """Weeks run Sunday 10:00 PM -> next Sunday 9:59 PM and are labeled
    by that starting Sunday. Since a production day runs C -> A -> B
    (10 PM to 9:59 PM), a week holds production days Monday through
    Sunday: Monday's C shift clocks in on the label Sunday at 10 PM."""
    return prod_date - dt.timedelta(days=prod_date.weekday() + 1)


def build_workbook(gb_rows, asrs_rows):
    wb = openpyxl.Workbook()
    hidden = {}

    for r in gb_rows + asrs_rows:
        r["Week Start"] = manager_week_start(r["Date"])

    ws = wb.active
    ws.title = "Daily"
    dates = sorted({r["Date"] for r in gb_rows} | {r["Date"] for r in asrs_rows})
    hidden["Daily"] = write_summary(
        ws, ["Date", "Day"],
        [{"Date": d, "Day": f'=TEXT(A{i},"ddd")'} for i, d in enumerate(dates, 2)],
        "'GB Log'!$A:$A,$A{r}", "'ASRS Log'!$A:$A,$A{r}")

    ws = wb.create_sheet("Weekly")
    weeks = sorted({r["Week Start"] for r in gb_rows}
                   | {r["Week Start"] for r in asrs_rows})
    gb_wk = col_for("Week Start")
    as_wk = col_for("Week Start", ASRS_HEADERS)
    hidden["Weekly"] = write_summary(
        ws, ["Week Start", "Week"],
        [{"Week Start": d,
          "Week": f"{d:%b %d} - {d + dt.timedelta(days=7):%b %d}"}
         for d in weeks],
        f"'GB Log'!${gb_wk}:${gb_wk},$A{{r}}",
        f"'ASRS Log'!${as_wk}:${as_wk},$A{{r}}")

    ws = wb.create_sheet("Monthly")
    months = sorted({d.replace(day=1) for d in dates})
    hidden["Monthly"] = write_summary(
        ws, ["Month"],
        [{"Month": d} for d in months],
        "'GB Log'!$A:$A,\">=\"&$A{r},'GB Log'!$A:$A,\"<\"&EDATE($A{r},1)",
        "'ASRS Log'!$A:$A,\">=\"&$A{r},'ASRS Log'!$A:$A,\"<\"&EDATE($A{r},1)")

    gb_ws = wb.create_sheet("GB Log")
    write_log(gb_ws, GB_HEADERS, gb_rows, GB_LOG_FORMULAS, LOG_FORMATS)
    hidden["GB Log"] = hide_columns(gb_ws, GB_HEADERS, GB_HIDDEN_HEADERS)
    asrs_ws = wb.create_sheet("ASRS Log")
    write_log(asrs_ws, ASRS_HEADERS, asrs_rows, {}, LOG_FORMATS)
    hidden["ASRS Log"] = hide_columns(asrs_ws, ASRS_HEADERS, ASRS_HIDDEN_HEADERS)
    write_info(wb.create_sheet("Info"))
    return wb, hidden


def recalc_with_excel(hidden):
    import win32com.client
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.DisplayAlerts = False
    try:
        wb = excel.Workbooks.Open(str(XLSX))
        excel.CalculateFullRebuild()
        # Re-apply hidden columns through this same COM session right
        # before saving - Excel silently un-hides all but the first
        # column of a contiguous hidden run if it merely resaves
        # openpyxl-authored hidden flags without touching them itself.
        for sheet_name, cols in hidden.items():
            sheet = wb.Sheets(sheet_name)
            for col in cols:
                sheet.Columns(col).Hidden = True
        wb.Save()
        wb.Close(False)
    finally:
        excel.Quit()


SETUP_KIT = ["update_robot_report.py", "Setup.ps1", "Setup.bat",
             "Update Robot Report.bat", "test_parse_email.py",
             "config.json", "config.example.json"]


def sync_setup_backup(warn):
    """Keep the off-laptop recovery copy current.

    Lives in a hidden '_setup' subfolder of the share so the team only
    sees the workbook. Without this the backup silently goes stale the
    first time the script is edited - which is exactly when a rebuild
    would restore the wrong version."""
    import shutil
    backup = PUBLISH_DIR / "_setup"
    try:
        backup.mkdir(exist_ok=True)
        for name in SETUP_KIT:
            src = BASE / name
            if not src.exists():
                continue
            dst = backup / name
            if (not dst.exists()
                    or src.stat().st_mtime > dst.stat().st_mtime + 1
                    or src.stat().st_size != dst.stat().st_size):
                shutil.copy2(src, dst)
    except Exception as exc:
        warn.append(f"could not refresh setup backup: {exc}")


ALERT_STATE = BASE / "alert_state.json"


def send_alert(subject, body):
    """Email the configured address when something needs attention.

    Throttled to one message per ALERT_EVERY_HOURS per subject, so a
    problem that persists for weeks (an expired password, say) does not
    produce a message on every single run."""
    if not ALERT_EMAIL:
        return
    now = dt.datetime.now()
    try:
        state = json.loads(ALERT_STATE.read_text()) if ALERT_STATE.exists() else {}
    except Exception:
        state = {}
    last = state.get(subject)
    if last:
        try:
            if now - dt.datetime.fromisoformat(last) < dt.timedelta(
                    hours=ALERT_EVERY_HOURS):
                return
        except ValueError:
            pass
    try:
        import win32com.client
        mail = win32com.client.Dispatch("Outlook.Application").CreateItem(0)
        mail.To = ALERT_EMAIL
        mail.Subject = f"Robot report: {subject}"
        mail.Body = body
        mail.Send()
        state[subject] = now.isoformat()
        ALERT_STATE.write_text(json.dumps(state, indent=2))
        print(f"  alert emailed to {ALERT_EMAIL}")
    except Exception as exc:
        print(f"  could not send alert email: {exc}")


def share_reachable(timeout=3.0):
    """Is the file server up?

    Touching a path on an unreachable server can block for minutes on SMB
    timeouts, stalling the whole refresh - so probe the host's SMB port
    with a short timeout first. Off the corporate network or VPN this
    fails fast instead of hanging."""
    if PUBLISH_DIR is None:
        return False
    host = PUBLISH_DIR.as_posix().lstrip("/").split("/")[0]
    if not host:
        return False
    import socket
    try:
        with socket.create_connection((host, 445), timeout=timeout):
            return True
    except OSError:
        return False


def publish_to_share(warn):
    """Copy the finished report to the shared drive, read-only.

    The destination is cleared of its read-only flag first, otherwise the
    overwrite is refused. A failure here is logged but never fatal - the
    local report is already correct, and the next run retries."""
    if PUBLISH_DIR is None:
        return None
    import shutil
    import stat
    dest = PUBLISH_DIR / XLSX.name
    try:
        if not share_reachable():
            warn.append("file server not reachable (off network or VPN?) - "
                        "team copy not updated; local report is current")
            return None
        if not PUBLISH_DIR.exists():
            warn.append(f"share reachable but folder missing: {PUBLISH_DIR}")
            return None
        if dest.exists():
            os.chmod(dest, stat.S_IWRITE)
        shutil.copy2(XLSX, dest)
        os.chmod(dest, stat.S_IREAD)
        sync_setup_backup(warn)
        return dest
    except PermissionError:
        warn.append(f"could not update team copy (open by someone?): {dest}")
    except Exception as exc:
        warn.append(f"could not update team copy: {exc}")
    return None


def verify():
    wb = openpyxl.load_workbook(XLSX, data_only=True)
    problems = []
    for name in ("Daily", "Weekly", "Monthly", "GB Log", "ASRS Log"):
        for row in wb[name].iter_rows(min_row=2, values_only=True):
            for v in row:
                if isinstance(v, str) and v.startswith("#"):
                    problems.append(f"{name}: formula error {v}")
    daily = wb["Daily"]
    last = daily.max_row
    hdr = [c.value for c in daily[1]]
    row = dict(zip(hdr, [c.value for c in daily[last]]))
    latest = {h: row.get(h) for h in
              ("Date", "GB Parts", "GB NOK", "GB Big Screw NOK",
               "GB Small Screw NOK", "DB IPs", "DB NOK")}
    wb.close()
    return problems, latest


# ------------------------------------------------------------------ main

def main():
    warn = []
    # "--auto" is used by the unlock trigger, which can fire many times a
    # day. Only do the work if the report is actually stale, so unlocking
    # the laptop repeatedly does not re-run a refresh that just happened.
    if "--auto" in sys.argv and XLSX.exists():
        age = dt.datetime.now() - dt.datetime.fromtimestamp(XLSX.stat().st_mtime)
        if age < dt.timedelta(hours=STALE_AFTER_HOURS):
            print(f"Report is {age.seconds // 3600}h old - skipping.")
            return
    log_line(f"\n=== Run {dt.datetime.now():%Y-%m-%d %H:%M:%S} ===")
    print("Reading Outlook inbox...")
    emails = fetch_emails()
    print(f"  found {len(emails['GB'])} GB emails, "
          f"{len(emails['ASRS'])} ASRS emails")

    kind_headers = {"GB Log": (GB_HEADERS, GB_FORMULA_COLS),
                    "ASRS Log": (ASRS_HEADERS, set())}
    existing = read_existing(kind_headers)
    n_gb_old = len(existing["GB Log"])
    n_asrs_old = len(existing["ASRS Log"])

    for body in emails["GB"]:
        row = parse_gb(body, warn)
        if row:
            existing["GB Log"][row["Report ID"]] = row
    for body in emails["ASRS"]:
        row = parse_asrs(body, warn)
        if row:
            existing["ASRS Log"][row["Report ID"]] = row

    gb_rows = sorted(existing["GB Log"].values(), key=lambda r: str(r["Report ID"]))
    asrs_rows = sorted(existing["ASRS Log"].values(), key=lambda r: str(r["Report ID"]))
    print(f"  GB Log: {len(gb_rows)} rows ({len(gb_rows) - n_gb_old} new), "
          f"ASRS Log: {len(asrs_rows)} rows ({len(asrs_rows) - n_asrs_old} new)")

    wb, hidden = build_workbook(gb_rows, asrs_rows)
    try:
        wb.save(XLSX)
    except PermissionError:
        log_line("ERROR: could not save - close 'Robot Data Collection.xlsx' "
                  "in Excel and run again.")
        sys.exit(1)

    print("Recalculating in Excel...")
    recalc_with_excel(hidden)
    problems, latest = verify()

    # Only publish a report that verified clean - never push a broken
    # file to the team.
    published = None
    if not problems:
        print("Publishing team copy...")
        published = publish_to_share(warn)
        if published is None and PUBLISH_DIR is not None:
            send_alert(
                "team copy not updating",
                "The robot report refreshed fine on your laptop, but the "
                "copy on the shared drive could not be updated - so your "
                "team is looking at stale numbers.\n\n"
                f"Target: {PUBLISH_DIR}\n"
                f"Reason: {warn[-1] if warn else 'unknown'}\n\n"
                "Most common cause: your Windows password expired, so the "
                "file server rejects the connection. Press Ctrl+Alt+Del and "
                "change your password, then run 'Update Robot Report.bat'.\n\n"
                "Your local report and the emails are unaffected; nothing "
                "is lost. This alert repeats at most once a day.")

    for w in warn:
        log_line(f"  WARNING: {w}")
    if problems:
        for p in problems[:20]:
            log_line(f"  FORMULA ERROR: {p}")
        sys.exit(1)
    if published:
        log_line(f"  team copy updated (read-only): {published}")
    if latest and latest["Date"]:
        log_line(f"OK: latest day {latest['Date']:%Y-%m-%d} - "
                  f"GB parts={latest['GB Parts']} NOK={latest['GB NOK']} "
                  f"(big NOK={latest['GB Big Screw NOK']} "
                  f"small NOK={latest['GB Small Screw NOK']}), "
                  f"DB IPs={latest['DB IPs']} NOK={latest['DB NOK']}")
    if not warn and (not latest or not latest["Date"]):
        log_line("OK: no rows yet")
    print(f"\nDone: {XLSX}")


if __name__ == "__main__":
    main()

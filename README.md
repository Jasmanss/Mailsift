# Mailsift

Sifts the numbers out of the automated robot data-collection emails a
production line sends after every shift, and turns them into an Excel
workbook with shift-level logs and daily, weekly, and monthly summaries —
refreshed automatically every morning.

Built because a no-code flow tested against hand-written emails kept
breaking on the real system emails. This parses the real format with
regular expressions that ignore the irregular spacing those reports use.

## What it does

- Reads the robot report emails straight from the desktop Outlook inbox,
  matching them by sender
- Pulls every number out of each report: parts run and NOK counts per part
  size, per-screw failure counts, IPs completed, reported failure rates
- Rebuilds `Robot Data Collection.xlsx` with:
  - **GB Log / ASRS Log**: one row per shift report
  - **Daily / Weekly / Monthly**: roll-ups as live `SUMIFS` formulas
- Publishes a read-only copy to a shared drive for the team (optional)
- Keeps a copy of the scripts in a hidden `_setup` folder on that share,
  so the automation can be rebuilt after a laptop reset
- Writes a line per run to `run_log.txt`: `OK`, or a warning naming the
  exact report and field that failed to parse

Rows already logged are kept even if the source email is later deleted,
and reports are de-duplicated by their timestamp, so re-running is always
safe.

## How the numbers roll up

**Shifts are derived from the report time.** The crew name printed in the
emails can't be trusted, so the 06:01 report is C shift, 14:01 is A, and
22:01 is B.

**A production day runs C → A → B.** It starts when C shift clocks in at
10:00 PM the evening before and ends with B shift at 9:59 PM. Every report
counts toward the date its email arrives.

**A week runs Sunday 10:00 PM → the next Sunday 9:59 PM.** That's production
days Monday through Sunday, labeled by the starting Sunday.

**Big vs. small screws.** Big screws are 8" positions 7–10 (total = 8" parts
× 4). Small screws are 8" positions 1–6 plus every 12" and 14" position
(total = 8" × 6 + 12" × 4 + 14" × 2).

The workbook shows the raw numbers and the math columns. Supporting columns
(per-screw detail, reported percentages, downtime minutes) are hidden
rather than deleted, so the formulas stay live.

## Requirements

- Windows with desktop **Outlook** signed in to a mailbox that receives the
  reports, and **Excel** (used to calculate the formulas before saving)
- Python 3 with `openpyxl` and `pywin32`

## Setup

1. Copy `config.example.json` to `config.json` and fill in:
   - `gb_sender` / `asrs_sender`: text that appears in each report's
     sender name or address
   - `publish_dir`: UNC path for the team's read-only copy, or `""` to skip
     publishing. Use `\\server\share\...` rather than a mapped letter like
     `Z:`, because scheduled tasks don't always see mapped drives.
2. Double-click `Setup.bat`. It checks Python, installs missing packages,
   registers the scheduled task, and runs a full backfill from the inbox.

`Setup.bat` is safe to re-run. It also works as a repair if the daily
refresh ever stops.

## Scheduling

The Windows scheduled task **Robot Report Update** has two triggers:

- **Daily at 7:00 AM**
- **About 2 minutes after the laptop is unlocked.** On Modern Standby
  laptops the 7 AM wake timer often doesn't fire while asleep, so this
  catches the refresh up when you open the machine.

Both run with `--auto`, which skips the refresh if the workbook was updated
within the last 3 hours. Frequent unlocks therefore don't cause repeat runs.
Anything missed while the machine was off is picked up on the next run,
because every run re-reads all reports still in the inbox.

## Files

| File | Purpose |
|---|---|
| `update_robot_report.py` | Main script: read, parse, build, publish |
| `Update Robot Report.bat` | Manual refresh (always runs, no `--auto`) |
| `test_parse_email.py` | Parses your newest email and prints what it extracted, without touching the workbook |
| `Setup.ps1` / `Setup.bat` | One-click install / repair |
| `config.example.json` | Template for `config.json` |

`config.json`, the workbook, and the run log are deliberately not in this
repo.

## Things to avoid

- Leaving the workbook open in Excel when a refresh runs, since the save
  will fail. The team's shared copy is read-only for this reason.
- Typing into the workbook. It's rebuilt from scratch on every refresh.
- Outlook rules that move report emails out of the Inbox, which is the
  only folder scanned.

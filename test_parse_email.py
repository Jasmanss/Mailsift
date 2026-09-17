"""Safe sandbox for testing the parser against your own test email.

Reads the MOST RECENT email in your inbox (regardless of sender), runs it
through the same GB/ASRS parsing logic as update_robot_report.py, and prints
what would be extracted. Does NOT write to Robot Data Collection.xlsx.

Run:  python test_parse_email.py
"""

import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import update_robot_report as bot


def main():
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    inbox = outlook.GetNamespace("MAPI").GetDefaultFolder(6)
    items = inbox.Items
    items.Sort("[ReceivedTime]", True)

    latest = None
    for item in items:
        if getattr(item, "Class", None) == 43:  # MailItem
            latest = item
            break

    if latest is None:
        print("No emails found in inbox.")
        return

    print(f"Testing against: \"{latest.Subject}\" from {latest.SenderName}, "
          f"received {latest.ReceivedTime}\n")
    body = latest.Body

    warn = []
    gb = bot.parse_gb(body, warn)
    warn2 = []
    asrs = bot.parse_asrs(body, warn2)

    if gb is None and asrs is None:
        print("Could not parse this as a GB or ASRS report.")
        print("(No 'Crew Downtime Report:' header line found in the body -"
              " make sure your test email includes that exact line.)")
        return

    if gb:
        print("=== Parsed as GB report ===")
        for k, v in gb.items():
            print(f"  {k}: {v}")
        for w in warn:
            print(f"  WARNING: {w}")
    if asrs:
        print("\n=== Parsed as ASRS report ===")
        for k, v in asrs.items():
            print(f"  {k}: {v}")
        for w in warn2:
            print(f"  WARNING: {w}")

    print("\n(Nothing was written to Robot Data Collection.xlsx - "
          "this was a read-only test.)")


if __name__ == "__main__":
    main()

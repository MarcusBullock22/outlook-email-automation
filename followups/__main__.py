"""Review overdue data sources before creating Outlook messages."""

import argparse
from pathlib import Path

import pandas as pd

from .selection import overdue_groups


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbook", type=Path)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--draft", action="store_true")
    mode.add_argument("--send", action="store_true")
    args = parser.parse_args()
    records = pd.read_excel(args.workbook)
    today = pd.Timestamp.today().normalize()
    groups = overdue_groups(records, today)
    print(f"{len(groups)} recipients with overdue sources")
    if not len(groups) or not (args.draft or args.send):
        return

    import win32com.client

    report = args.workbook.with_suffix(".report.xlsx")
    if report.exists():
        parser.error("Review and move the existing report first.")
    outlook = win32com.client.Dispatch("Outlook.Application")
    for email, rows in groups:
        mail = outlook.CreateItem(0)
        mail.To = email
        mail.Subject = "Annual data source review"
        sources = "\n".join(rows["Data Source"].unique())
        mail.Body = f"Hello,\n\nPlease review these data sources and confirm any changes.\n\n{sources}\n\nThank you."
        if args.send:
            mail.Send()
        else:
            mail.Save()
        records.loc[rows.index, "EmailSent" if args.send else "DraftCreated"] = today
        records.to_excel(report, index=False)


if __name__ == "__main__":
    main()

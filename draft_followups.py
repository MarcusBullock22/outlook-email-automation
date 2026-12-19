"""Review overdue data sources before creating Outlook messages."""
import argparse
from pathlib import Path

import pandas as pd


def overdue_groups(frame, today):
    cutoff = pd.Timestamp(today) - pd.DateOffset(years=1)
    updated = pd.to_datetime(frame["Updated Date"], errors="coerce")
    sent = pd.to_datetime(frame.get("EmailSent", pd.Series(pd.NaT, index=frame.index)), errors="coerce")
    rows = frame[updated.le(cutoff) & (sent.isna() | sent.lt(updated))].copy()
    rows["Email"] = rows["Email"].astype("string").str.strip().str.lower()
    rows["Data Source"] = rows["Data Source"].astype("string").str.strip()
    valid = rows["Email"].str.fullmatch(r"[^@;,\s]+@[^@;,\s]+") & rows["Data Source"].ne("")
    return rows[valid].groupby("Email")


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

# Outlook email automation

Group records at least one calendar year old into one follow-up per email address. The first worksheet must include Email, Updated Date and Data Source. An optional EmailSent date suppresses reminders already sent since the last update.

Install with `python -m pip install -r requirements.txt`. Run `python draft_followups.py records.xlsx` to count recipients without opening Outlook. On Windows with classic Outlook, add `--draft` to save drafts or `--send` to send immediately.

Review drafts before sending. The source workbook stays intact. Each completed group updates records.report.xlsx. Reconcile the report before repeating a run, particularly after an interruption. Only the first worksheet is exported. Keep recipient data out of Git.

[Original source](https://github.com/MarcusBullock22/Python/tree/70e2b76dd9da0da7d90f86ea507f0b6caaca1157/Auto%20Emailer)

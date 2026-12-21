# Outlook follow-up automation

This utility groups records that are at least a calendar year old into one follow-up per email address. An optional `EmailSent` date suppresses reminders sent since the most recent update.

## Local run

The first worksheet of `records.xlsx` requires `Email`, `Updated Date` and `Data Source`. In a Python virtual environment, the default command counts recipients without opening Outlook.

```sh
python -m pip install -r dependencies/requirements.txt
python -m followups records.xlsx
```

## Delivery modes

| Option | Effect |
| --- | --- |
| No flag | Reports the recipient count |
| `--draft` | Saves drafts in classic Outlook on Windows |
| `--send` | Sends immediately through classic Outlook on Windows |

The source workbook remains unchanged. Each completed group updates `records.report.xlsx`, which includes only the first worksheet. Repeating a delivery from an unchanged source can duplicate messages.

## Code organization

[Selection](followups/selection.py) groups eligible rows without accessing Outlook. The [command](followups/__main__.py) handles Excel input, preview, drafts and delivery.

Run `python -m unittest discover` from the repository root for [offline tests](tests/).

import pandas as pd


def overdue_groups(frame, today):
    cutoff = pd.Timestamp(today) - pd.DateOffset(years=1)
    updated = pd.to_datetime(frame["Updated Date"], errors="coerce")
    sent = pd.to_datetime(
        frame.get("EmailSent", pd.Series(pd.NaT, index=frame.index)), errors="coerce"
    )
    rows = frame[updated.le(cutoff) & (sent.isna() | sent.lt(updated))].copy()
    rows["Email"] = rows["Email"].astype("string").str.strip().str.lower()
    rows["Data Source"] = rows["Data Source"].astype("string").str.strip()
    valid = rows["Email"].str.fullmatch(r"[^@;,\s]+@[^@;,\s]+") & rows[
        "Data Source"
    ].ne("")
    return rows[valid].groupby("Email")

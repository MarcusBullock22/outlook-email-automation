from unittest import TestCase

import pandas as pd

from followups.selection import overdue_groups


class SelectionTests(TestCase):
    def test_only_unsent_overdue_records(self):
        rows = pd.DataFrame(
            {
                "Updated Date": ["2020-01-01", "2020-01-01", "2025-12-01"],
                "EmailSent": [None, "2021-01-01", None],
                "Email": [" A@example.org "] * 3,
                "Data Source": ["old", "sent", "new"],
            }
        )
        groups = overdue_groups(rows, "2026-01-01")
        self.assertEqual(
            groups.get_group("a@example.org")["Data Source"].tolist(), ["old"]
        )

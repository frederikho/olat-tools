"""Participant list writer. Invented data only, no network.
Run:  ~/.venvs/olat/bin/python -m unittest discover -s tests
"""
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from olat import members  # noqa: E402

USERS = {
    7: {"key": 7, "login": "zz", "firstName": "Zora", "lastName": "Zeta", "email": "z@example.org",
        "properties": [{"name": "institutionalUserIdentifier", "value": "111"}], "_sources": ["Kurs", "Eintrag"]},
    3: {"key": 3, "login": "aa", "firstName": "Anna", "lastName": "Alpha", "email": "a@example.org", "properties": [], "_sources": ["Gruppen"]},
}


class MembersTest(unittest.TestCase):
    def test_sorted_rows_with_homepage_link_and_properties(self):
        path, header = members.write_xlsx("Fake Course 2026/27", USERS, out_dir=Path(tempfile.mkdtemp()))
        self.assertEqual(header, members.BASE_COLUMNS + ["institutionalUserIdentifier"])
        self.assertIn("Fake_Course_2026_27", path.name)
        rows = list(openpyxl.load_workbook(path).active.iter_rows(min_row=2, values_only=True))
        self.assertEqual([r[0] for r in rows], ["Alpha", "Zeta"])
        self.assertEqual(rows[1][4], "https://olat.vcrp.de/url/Identity/7")
        self.assertEqual((rows[1][5], rows[1][6]), ("Kurs, Eintrag", "111"))
        self.assertEqual(rows[0][6], None)


if __name__ == "__main__":
    unittest.main()

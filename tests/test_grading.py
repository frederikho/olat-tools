"""Grading workbook: the instructor's columns must survive every rebuild. Invented data only.
Run:  ~/.venvs/olat/bin/python -m unittest discover -s tests
"""
import json
import sys
import tempfile
import unittest
from pathlib import Path

import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from olat import grading  # noqa: E402

TITLES = ["Introduction", "Question 1 (1 Point)", "Question 2 (2 Points)"]
U1, U2 = "https://example.org/u/1", "https://example.org/u/2"


def make_anon(path, attempts=((1, U1, "x", "my essay"), (2, U2, None, "other essay"))):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Resultate"
    ws.append([None, None, None, TITLES[0], None, None, TITLES[1], None, None, None, TITLES[2], None, None])
    ws.append(["Laufnummer", "Homepage", "Datum", "1_C0", "Kommentar", "Dauer (s)", "2_C0", "2_C1", "Kommentar", "Dauer (s)",
               "3_U1", "Kommentar", "Dauer (s)"])
    for nr, hp, c1, essay in attempts:
        ws.append([nr, hp, "2026-11-30", "x", None, 10, None, c1, None, 5, essay, None, 50])
    wb.save(path)


def make_assessment(path, q2_points=1.5):
    path.write_text(json.dumps({"test": "Fake test", "assessed_on": "2026-12-06", "attempts": {
        U1: {TITLES[1]: {"points": 1, "comment": "correct"}, TITLES[2]: {"points": q2_points, "comment": "ok"}},
        U2: {TITLES[1]: {"points": 0, "comment": "no answer"}}}}), encoding="utf-8")


def grading_rows(path):
    ws = openpyxl.load_workbook(path)[grading.GRADING]
    return [list(r) for r in ws.iter_rows(min_row=2, values_only=True)]


class GradingTest(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp())
        self.anon, self.ass, self.out = self.tmp / "a.xlsx", self.tmp / "ass.json", self.tmp / "g" / "grading.xlsx"
        make_anon(self.anon)
        make_assessment(self.ass)

    def test_build_lists_every_attempt_and_scored_question(self):
        info = grading.build(self.anon, self.ass, self.out)
        rows = grading_rows(self.out)
        self.assertEqual(len(rows), 6)                                   # 2 attempts x (2 questions + total row); intro has 0 points
        self.assertEqual(rows[0][:7], [1, U1, TITLES[1], 1, "Option B", 1, "correct"])
        self.assertEqual(rows[1][4], "my essay")
        self.assertEqual(rows[2][2:4], [grading.TOTAL, "=SUM(D2:D3)"])
        self.assertEqual((rows[2][5], rows[2][9]), ("=SUM(F2:F3)", "=SUM(J2:J3)"))
        self.assertEqual(rows[4][5], None)                               # U2 / Q2 not assessed
        self.assertEqual(info["not_assessed"], 1)
        self.assertTrue(rows[0][9].startswith("=IF(H2"))

    def test_instructor_columns_survive_rebuild_and_claude_columns_update(self):
        grading.build(self.anon, self.ass, self.out)
        wb = openpyxl.load_workbook(self.out)
        ws = wb[grading.GRADING]
        ws["H3"], ws["I3"] = 2, "full marks, good argument"              # U1 / Q2
        wb.save(self.out)
        make_assessment(self.ass, q2_points=1.0)                         # Claude changes its mind
        info = grading.build(self.anon, self.ass, self.out)
        rows = grading_rows(self.out)
        self.assertEqual(rows[1][5:9], [1.0, "ok", 2, "full marks, good argument"])
        self.assertEqual(info["kept_edits"], 1)
        self.assertEqual(len(info["claude_changed_under_your_points"]), 1)
        self.assertTrue(list((self.out.parent / "backups").glob("*.xlsx")))

    def test_edits_of_a_vanished_attempt_are_kept_in_orphan_sheet(self):
        grading.build(self.anon, self.ass, self.out)
        wb = openpyxl.load_workbook(self.out)
        wb[grading.GRADING]["H6"] = 1                                     # U2 / Q2 (row 4 = total of U1)
        wb.save(self.out)
        make_anon(self.anon, attempts=((1, U1, "x", "my essay"),))
        info = grading.build(self.anon, self.ass, self.out)
        self.assertEqual(info["orphaned_edits"], 1)
        orphan = list(openpyxl.load_workbook(self.out)[grading.ORPHANS].iter_rows(min_row=2, values_only=True))
        self.assertEqual((orphan[0][1], orphan[0][7]), (U2, 1))

    def test_partial_and_zero_points_are_coloured_in_both_sheets(self):
        grading.build(self.anon, self.ass, self.out)
        wb = openpyxl.load_workbook(self.out)
        ranges = {str(r.sqref) for r in wb[grading.GRADING].conditional_formatting}
        self.assertEqual(ranges, {"F2:F7", "J2:J7"})
        ov_rules = list(wb[grading.OVERVIEW].conditional_formatting)
        self.assertEqual(len(ov_rules), 1)
        self.assertEqual(len(ov_rules[0].rules), 2)                       # red for 0, orange for partial

    def test_open_file_is_refused(self):
        grading.build(self.anon, self.ass, self.out)
        (self.out.parent / f".~lock.{self.out.name}#").write_text("x")
        with self.assertRaises(grading.GradingError):
            grading.build(self.anon, self.ass, self.out)


if __name__ == "__main__":
    unittest.main()

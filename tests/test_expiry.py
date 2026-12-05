"""Tests for expiry_report.py.

Expected numbers were worked out by hand from tests/fixture_stock.csv
(report date 2026-12-06), not with the script's own code:
  EXPIRED          : P001/B1 (10 x 0.50 = 5.00), C300/S0 (0 units)        -> 2 batches, 10 units, RM 5.00
  0-30 days        : P001/B2 50.00 (14 d), A010/X9 36.00 (30 d), C300/S1 55.20 (0 d) -> 3, 138, RM 141.20
  31-90 days       : A010/X10 48.00 (31 d), V200/V1 28.20 (90 d)          -> 2, 52, RM 76.20
  OK               : P001/B3 90.00 (177 d), V200/V2 11.75 (91 d)          -> 2, 205, RM 101.75
  Problems         : 6 rows (duplicate p001/b2, 2 bad dates, negative qty, text qty, bad cost)
"""
import os
import subprocess
import sys
import tempfile
import unittest
from datetime import date
from decimal import Decimal

from openpyxl import load_workbook

HERE = os.path.dirname(os.path.abspath(__file__))
ROOT = os.path.dirname(HERE)
sys.path.insert(0, ROOT)
import expiry_report as er  # noqa: E402

FIXTURE = os.path.join(HERE, "fixture_stock.csv")
TODAY = date(2026, 12, 6)


def run_cli(*args):
    return subprocess.run([sys.executable, os.path.join(ROOT, "expiry_report.py"), *args],
                          capture_output=True, text=True)


class TestStatus(unittest.TestCase):
    def test_boundaries(self):
        self.assertEqual(er.status_for(-1), "EXPIRED")
        self.assertEqual(er.status_for(0), "EXPIRES IN 0-30 DAYS")
        self.assertEqual(er.status_for(30), "EXPIRES IN 0-30 DAYS")
        self.assertEqual(er.status_for(31), "EXPIRES IN 31-90 DAYS")
        self.assertEqual(er.status_for(90), "EXPIRES IN 31-90 DAYS")
        self.assertEqual(er.status_for(91), "OK")


class TestFixture(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.good, cls.problems = er.analyse(er.load_rows(FIXTURE), TODAY)
        cls.by_batch = {(g["sku"], g["batch"]): g for g in cls.good}

    def test_counts(self):
        self.assertEqual(len(self.good), 9)
        self.assertEqual(len(self.problems), 6)

    def test_days_left_hand_values(self):
        expected = {("P001", "B1"): -5, ("P001", "B2"): 14, ("P001", "B3"): 177,
                    ("A010", "X9"): 30, ("A010", "X10"): 31, ("V200", "V1"): 90,
                    ("V200", "V2"): 91, ("C300", "S1"): 0, ("C300", "S0"): -1}
        for key, days in expected.items():
            self.assertEqual(self.by_batch[key]["days_left"], days, key)

    def test_summary(self):
        s = er.summarise(self.good)
        self.assertEqual((s["EXPIRED"]["batches"], s["EXPIRED"]["units"], s["EXPIRED"]["value_rm"]),
                         (2, 10, Decimal("5.00")))
        self.assertEqual((s["EXPIRES IN 0-30 DAYS"]["batches"], s["EXPIRES IN 0-30 DAYS"]["units"],
                          s["EXPIRES IN 0-30 DAYS"]["value_rm"]), (3, 138, Decimal("141.20")))
        self.assertEqual((s["EXPIRES IN 31-90 DAYS"]["batches"], s["EXPIRES IN 31-90 DAYS"]["units"],
                          s["EXPIRES IN 31-90 DAYS"]["value_rm"]), (2, 52, Decimal("76.20")))
        self.assertEqual((s["OK"]["batches"], s["OK"]["units"], s["OK"]["value_rm"]),
                         (2, 205, Decimal("101.75")))

    def test_problem_reasons(self):
        lines = {p["line"]: p["reason"] for p in self.problems}
        self.assertEqual(sorted(lines), [11, 12, 13, 14, 15, 16])
        self.assertIn("duplicate", lines[11])
        self.assertIn("bad expiry_date", lines[12])
        self.assertIn("bad expiry_date", lines[13])
        self.assertIn("negative", lines[14])
        self.assertIn("whole number", lines[15])
        self.assertIn("unit_cost_rm", lines[16])

    def test_sell_first(self):
        picks = {g["sku"]: g["batch"] for g in er.sell_first(self.good)}
        self.assertEqual(picks, {"A010": "X9", "C300": "S1", "P001": "B2", "V200": "V1"})


class TestCliAndExcel(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.TemporaryDirectory()
        self.out = os.path.join(self.tmp.name, "r.xlsx")

    def tearDown(self):
        self.tmp.cleanup()

    def write(self, name, text):
        p = os.path.join(self.tmp.name, name)
        with open(p, "w", encoding="utf-8") as f:
            f.write(text)
        return p

    def test_excel_content(self):
        r = run_cli(FIXTURE, self.out, "--date", "2026-12-06")
        self.assertEqual(r.returncode, 0, r.stderr)
        wb = load_workbook(self.out)
        self.assertEqual(wb.sheetnames, ["Summary", "Action list", "Sell first", "All stock", "Problems"])
        summ = {row[0]: row[1:] for row in wb["Summary"].iter_rows(min_row=4, max_row=8, values_only=True)}
        self.assertEqual(summ["EXPIRED"], (2, 10, 5.0))
        self.assertEqual(summ["EXPIRES IN 0-30 DAYS"], (3, 138, 141.2))
        self.assertEqual(summ["EXPIRES IN 31-90 DAYS"], (2, 52, 76.2))
        self.assertEqual(summ["OK"], (2, 205, 101.75))
        self.assertEqual(summ["Rows with problems (not counted)"][0], 6)
        action_batches = [r[2] for r in wb["Action list"].iter_rows(min_row=2, values_only=True)]
        self.assertEqual(action_batches, ["B1", "S0", "S1", "B2", "X9", "X10", "V1"])
        self.assertEqual(wb["All stock"].max_row, 10)   # header + 9
        self.assertEqual(wb["Problems"].max_row, 7)     # header + 6

    def test_empty_file(self):
        r = run_cli(self.write("e.csv", ""), self.out)
        self.assertEqual(r.returncode, 2)
        self.assertIn("empty", r.stderr)
        self.assertFalse(os.path.exists(self.out))

    def test_header_only(self):
        r = run_cli(self.write("h.csv", "sku,product,batch,expiry_date,qty,unit_cost_rm\n"), self.out)
        self.assertEqual(r.returncode, 2)
        self.assertIn("no rows", r.stderr)

    def test_missing_column(self):
        r = run_cli(self.write("m.csv", "sku,product,batch,qty,unit_cost_rm\nA,B,C,1,1\n"), self.out)
        self.assertEqual(r.returncode, 2)
        self.assertIn("expiry_date", r.stderr)

    def test_missing_file(self):
        r = run_cli(os.path.join(self.tmp.name, "nope.csv"), self.out)
        self.assertEqual(r.returncode, 2)
        self.assertIn("not found", r.stderr)

    def test_bad_report_date(self):
        r = run_cli(FIXTURE, self.out, "--date", "6/12/2026")
        self.assertEqual(r.returncode, 2)

    def test_column_names_with_spaces_and_caps(self):
        p = self.write("c.csv", " SKU , Product ,Batch,Expiry_Date,QTY,Unit_Cost_RM\nZ1,Test,T1,2026-12-10,4,2.50\n")
        r = run_cli(p, self.out, "--date", "2026-12-06")
        self.assertEqual(r.returncode, 0, r.stderr)
        summ = {row[0]: row[1:] for row in load_workbook(self.out)["Summary"].iter_rows(min_row=4, max_row=7, values_only=True)}
        self.assertEqual(summ["EXPIRES IN 0-30 DAYS"], (1, 4, 10.0))


    def write_bytes(self, name, data):
        p = os.path.join(self.tmp.name, name)
        with open(p, "wb") as f:
            f.write(data)
        return p

    def summary_of(self):
        return {row[0]: row[1:] for row in load_workbook(self.out)["Summary"].iter_rows(min_row=4, max_row=8, values_only=True)}

    def test_infinite_cost_is_a_problem_row(self):
        # 2027-01-01 is 26 days after the report date: 0-30 days, 3 x 2.00 = 6.00
        p = self.write("i.csv", "sku,product,batch,expiry_date,qty,unit_cost_rm\nA,X,B1,2027-01-01,2,Infinity\nA,X,B2,2027-01-01,3,2.00\n")
        r = run_cli(p, self.out, "--date", "2026-12-06")
        self.assertEqual(r.returncode, 0, r.stderr)
        summ = self.summary_of()
        self.assertEqual(summ["EXPIRES IN 0-30 DAYS"], (1, 3, 6.0))
        self.assertEqual(summ["Rows with problems (not counted)"][0], 1)

    def test_excel_utf8_with_bom(self):
        p = self.write_bytes("b.csv", b"\xef\xbb\xbfsku,product,batch,expiry_date,qty,unit_cost_rm\nA,X,B1,2027-01-01,2,1.50\n")
        r = run_cli(p, self.out, "--date", "2026-12-06")
        self.assertEqual(r.returncode, 0, r.stderr)
        self.assertEqual(self.summary_of()["EXPIRES IN 0-30 DAYS"], (1, 2, 3.0))

    def test_old_excel_windows_encoding(self):
        p = self.write_bytes("w.csv", b"sku,product,batch,expiry_date,qty,unit_cost_rm\nA,Caf\xe9 tea,B1,2027-01-01,2,1.50\n")
        r = run_cli(p, self.out, "--date", "2026-12-06")
        self.assertEqual(r.returncode, 0, r.stderr)
        rows = list(load_workbook(self.out)["All stock"].iter_rows(min_row=2, values_only=True))
        self.assertEqual(rows[0][1], "Café tea")


if __name__ == "__main__":
    unittest.main(verbosity=2)

"""Tests of lib/livebook.py: what lights up, what a cell takes, what a chart
reads. Needs LibreOffice. Run: evals/tests/run.sh livebook"""
import datetime as dt
import os
import sys
import tempfile
import unittest

import xlsxwriter

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "lib"))
import livebook  # noqa: E402


def make(path):
    wb = xlsxwriter.Workbook(path)
    ws, lists = wb.add_worksheet("My data"), wb.add_worksheet("Lists")
    red = wb.add_format({"bg_color": "#FF0000", "bold": True})
    blue = wb.add_format({"bg_color": "#0000FF"})
    ws.write_row("A1", ["Name", "Units", "Day", "Code"])
    for i, (n, u, d, k) in enumerate([("Ann", 5, 1, "E"), ("Bo", 9, 2, "L"), ("Cy", 12, 3, "E"), ("Di", 2, 4, "Late")]):
        ws.write_row(i + 1, 0, [n, u])
        ws.write_datetime(i + 1, 2, dt.datetime(2026, 1, d), wb.add_format({"num_format": "yyyy-mm-dd"}))
        ws.write(i + 1, 3, k)
    ws.write_formula("B6", "=SUM(B2:B5)")
    lists.write_column("A1", ["Codes", "E", "L"])
    lists.add_table("A1:A3", {"name": "Codes", "columns": [{"header": "Codes"}]})
    wb.define_name("Limit", "=Lists!$C$1")
    lists.write("C1", 8)
    ws.conditional_format("B2:B5", {"type": "cell", "criteria": ">=", "value": "=Limit", "format": red, "stop_if_true": True})
    ws.conditional_format("A2:D5", {"type": "formula", "criteria": '=$D2="E"', "format": blue})
    ws.conditional_format("D2:D5", {"type": "text", "criteria": "containing", "value": "Late", "format": red})
    ws.conditional_format("C2:C5", {"type": "data_bar", "data_bar_2010": True})
    ws.conditional_format("F2:F5", {"type": "top", "value": 1, "format": red})
    for i, v in enumerate([1, 7, 3, 7]):
        ws.write(i + 1, 5, v)
    ws.data_validation("D2:D5", {"validate": "list", "source": "=Lists!$A$2:$A$3"})
    ws.data_validation("E2:E5", {"validate": "list", "source": ["Yes", "No"]})
    ws.data_validation("B2:B5", {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 20})
    ws.data_validation("A2:A5", {"validate": "custom", "value": "=LEN(A2)>=2"})
    ws.data_validation("C2:C5", {"validate": "date", "criteria": ">=", "value": dt.date(2026, 1, 1)})
    ch = wb.add_chart({"type": "line"})
    ch.add_series({"name": "='My data'!$B$1", "categories": "='My data'!$A$2:$A$5", "values": "='My data'!$B$2:$B$5"})
    ch.set_title({"name": "Units"})
    ws.insert_chart("H4", ch)
    ws.write_comment("A3", "Bo is new")
    wb.close()


class Livebook(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.dir = tempfile.TemporaryDirectory()
        p = os.path.join(cls.dir.name, "t.xlsx")
        make(p)
        cls.b = livebook.Book(p)

    @classmethod
    def tearDownClass(cls):
        cls.dir.cleanup()

    def test_probe(self):
        self.assertEqual(self.b.lo("My data")["B6"], 28)
        self.assertEqual(self.b.probe({"My data!B2": 105})("My data")["B6"], 128)
        self.assertEqual(self.b.lo("My data").row_of("A", "Cy"), 4)
        self.assertEqual(self.b.lo("My data").col_of(1, "Day"), "C")

    def test_lit(self):
        want = {"B4": ["FF0000"], "B2": ["0000FF"], "D5": ["FF0000"], "C5": ["dataBar"],  # B4: Limit, and it stops the blue one
                "F2": [], "F3": ["FF0000"], "F4": [], "F5": ["FF0000"]}
        got = self.b.lit("My data", want)
        self.assertEqual({a: [s if isinstance(s, str) else s["fill"] for s in v] for a, v in got.items()}, want)
        self.assertEqual([s["fill"] for s in self.b.lit("My data", ["B2"], changes={"Lists!C1": 5})["B2"]], ["FF0000"])

    def test_allows(self):
        day, before = dt.date(2026, 2, 1), dt.date(2025, 2, 1)
        got = self.b.allows("My data", ["D3", "E3", "B3", "A3", "C3", "H9"], ["E", "yes", "Bo", 3, 3.5, 21, day, before])
        taken = {a: [t for t, ok in v.items() if ok] for a, v in got.items()}
        self.assertEqual(taken["D3"], ["E"])
        self.assertEqual(taken["E3"], ["yes"])
        self.assertEqual(taken["B3"], [3])
        self.assertEqual(taken["C3"], [day])
        self.assertNotIn("E", taken["A3"])
        self.assertIn("Bo", taken["A3"])
        self.assertEqual(len(taken["H9"]), 8)

    def test_package(self):
        ch, = self.b.charts()
        self.assertEqual((ch["title"], ch["kinds"], ch["row"], ch["sheet"]), ("Units", ["lineChart"], 3, "My data"))
        self.assertEqual(ch["series"][0]["vals"], [f"My data!B{r}" for r in range(2, 6)])
        self.assertIn(ch["part"], self.b.z.namelist())
        self.assertIn("Bo is new", self.b.notes("My data")["A3"])
        self.assertEqual(self.b.tables()["Codes"]["ref"], "A1:A3")
        self.assertEqual(self.b.ref_cells("Codes[Codes]"), ["Lists!A2", "Lists!A3"])
        self.assertEqual(self.b.ref_cells("Limit"), ["Lists!C1"])
        self.assertEqual(self.b.look("My data", "C2")["format"], "yyyy-mm-dd")


if __name__ == "__main__":
    unittest.main()

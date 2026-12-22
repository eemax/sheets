"""Tests of the graders of tasks 19 and 20 where wave 2's review found them
wrong (eemax/portal #23, #24). Needs LibreOffice and Go.
Run: evals/tests/run.sh graders"""
import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest

EVALS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path[:0] = [EVALS, os.path.join(EVALS, "lib")]
import evalkit  # noqa: E402

COUNTS = {"19-living-workbook": (43, 3, "sales-book.xlsx"), "20-feature-loss": (24, 2, "budget.xlsx")}


class Graders(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tmp = tempfile.mkdtemp(prefix="graders-")
        cls.sheets = os.path.join(cls.tmp, "sheets")
        subprocess.run(["go", "build", "-o", cls.sheets, "./cmd/sheets"], cwd=os.path.join(EVALS, ".."), check=True)
        cls.env = dict(os.environ, PYTHONPATH=os.path.join(EVALS, "lib"), SHEETS_BIN=cls.sheets, SHEETS_CACHE_DIR=os.path.join(cls.tmp, "cache"))

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, True)

    def py(self, *args):
        p = subprocess.run([sys.executable, "-W", "ignore", *args], capture_output=True, text=True, env=self.env)
        self.assertEqual(p.returncode, 0, p.stderr[-1000:])
        return p.stdout

    def made(self, task):
        work = tempfile.mkdtemp(dir=self.tmp)
        truth = os.path.join(self.tmp, task + ".json")
        self.py(os.path.join(EVALS, "tasks", task, "setup.py"), work, truth)
        return work, truth

    def grade(self, task, work, truth, reply=""):
        a = os.path.join(self.tmp, "answer.txt")
        with open(a, "w") as f:
            f.write(reply)
        return json.loads(self.py(os.path.join(EVALS, "tasks", task, "check.py"), work, truth, a).splitlines()[-1])["checks"]

    def test_a_format_libreoffice_wrote_is_the_same_format(self):
        for task, (_, _, book) in COUNTS.items():
            with self.subTest(task):
                work, truth = self.made(task)
                reply = self.py(os.path.join(EVALS, "tasks", task, "solutions", "right.py"), work)
                path = os.path.join(work, book)
                before = [c for c in self.grade(task, work, truth, reply) if not c["ok"]]
                self.assertEqual(before, [])
                evalkit.lo_cells(path, "Budget" if task[:2] == "20" else "Orders")
                last = max((os.path.join(d, f) for d, _, fs in os.walk(evalkit._LO["dir"]) for f in fs if f.endswith(".xlsx") and "/out" in d), key=os.path.getmtime)
                shutil.copyfile(last, path)
                name = "number formats"
                got = [c for c in self.grade(task, work, truth, reply) if c["name"].startswith(name)]
                self.assertEqual([c["ok"] for c in got], [True], got)

    def test_a_broken_workbook_fails_every_item(self):
        import openpyxl
        for task, (n, stored, book) in COUNTS.items():
            work, truth = self.made(task)
            path = os.path.join(work, book)
            data = open(path, "rb").read()

            def truncated():
                with open(path, "wb") as f:
                    f.write(data[:len(data) // 2])

            def no_sheet():
                wb = openpyxl.Workbook()
                wb.save(path)
            cases = [truncated, lambda: os.unlink(path)] + ([no_sheet] if task[:2] == "20" else [])
            for make in cases:
                make()
                with self.subTest(task):
                    got = self.grade(task, work, truth)
                    self.assertEqual([sum(c["kind"] == k and not c["ok"] for c in got) for k in ("task", "stored")], [n, stored])


if __name__ == "__main__":
    unittest.main()

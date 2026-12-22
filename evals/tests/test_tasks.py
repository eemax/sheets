"""Tests of the held-out tasks' graders (21 to 23), without an agent:

- untouched inputs fail, and so does a missing or broken workbook, on every item;
- the plain Python solution (solutions/right.py) gets full marks, the quick
  one (solutions/wrong.py) does not;
- each item fails on a defect of its own kind, and the defect costs no
  other item than the ones defects.py names;
- MORE holds further defects, found by reviewing the graders;
- correct results reached another way get full marks, and between them they
  make every item's subject differently;
- the sheets solution (solutions/sheets.py) fails nothing but the gaps
  solutions/sheets-gaps.json names.

Needs LibreOffice. Run: evals/tests/run.sh tasks [-k 21]"""
import concurrent.futures
import importlib.util
import json
import os
import re
import shutil
import subprocess
import sys
import tempfile
import unittest

EVALS = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
sys.path[:0] = [EVALS, os.path.join(EVALS, "lib")]
WORKERS = int(os.environ.get("WORKERS", "3"))


def py(*args, **kw):
    env = dict(os.environ, PYTHONPATH=os.path.join(EVALS, "lib"), **kw.pop("env", {}))
    return subprocess.run([sys.executable, "-W", "ignore", *args], capture_output=True, text=True, env=env,
                          **({} if "input" in kw else {"stdin": subprocess.DEVNULL}), **kw)


class Task:
    """The tests of one task; its folder's name is `task`."""

    task = None

    @classmethod
    def setUpClass(cls):
        cls.src = os.path.join(EVALS, "tasks", cls.task)
        cls.tmp = tempfile.mkdtemp(prefix="heldout-")
        cls.truth = os.path.join(cls.tmp, "truth.json")
        cls.inputs = os.path.join(cls.tmp, "inputs")
        os.makedirs(cls.inputs)
        p = py(os.path.join(cls.src, "setup.py"), cls.inputs, cls.truth)
        assert p.returncode == 0, p.stderr[-2000:]
        cls.right, cls.reply = cls.solve("right")
        cls.whole = cls.grade(cls.right, cls.reply)  # the right solution's grade, which several tests start from
        spec = importlib.util.spec_from_file_location("defects" + cls.task[:2], os.path.join(cls.src, "defects.py"))
        cls.defects = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(cls.defects)

    @classmethod
    def tearDownClass(cls):
        shutil.rmtree(cls.tmp, True)

    @classmethod
    def solve(cls, name, env=None):
        work = cls.fresh(cls.inputs)
        p = py(os.path.join(cls.src, "solutions", name + ".py"), work, cwd=work, env=env or {})
        assert p.returncode == 0, f"{name}.py: {p.stderr[-2000:]}"
        return work, p.stdout

    @classmethod
    def fresh(cls, src):
        d = tempfile.mkdtemp(dir=cls.tmp)
        shutil.copytree(src, d, dirs_exist_ok=True)
        return d

    @classmethod
    def grade_all(cls, jobs):
        """The task items of each (work, reply), as {name: check}."""
        asked = []
        for work, reply in jobs:
            a = os.path.join(tempfile.mkdtemp(dir=cls.tmp), "answer.txt")
            with open(a, "w") as f:
                f.write(reply)
            asked.append([work, a])

        def some(part):
            p = py(os.path.join(EVALS, "tests", "grade_many.py"), os.path.join(cls.src, "check.py"), cls.truth, input=json.dumps(part))
            assert p.returncode == 0, p.stderr[-2000:]
            return p.stdout.splitlines()
        n = min(WORKERS, len(asked))
        parts = [asked[i::n] for i in range(n)]
        with concurrent.futures.ThreadPoolExecutor(n) as pool:
            lines = list(pool.map(some, parts))
        out = [json.loads(lines[i % n][i // n]) for i in range(len(asked))]
        return [{c["name"]: c for c in r["checks"] if c["kind"] == "task"} for r in out]

    @classmethod
    def grade(cls, work, reply):
        return cls.grade_all([(work, reply)])[0]

    @classmethod
    def failed(cls, work, reply):
        return bad(cls.grade(work, reply))

    def test_the_workbook_opens_and_holds_what_a_living_one_does(self):
        """LibreOffice opens it, computes what it stores for every formula,
        and finds no error; and it has every feature the claim is about."""
        import openpyxl
        import livebook
        book = livebook.Book(os.path.join(self.inputs, next(f for f in os.listdir(self.inputs) if f.endswith(".xlsx"))))
        kept, formulas = openpyxl.load_workbook(book.path, data_only=True), 0
        for ws in book.wb:
            now = book.lo(ws.title)
            for row in ws.iter_rows():
                for c in row:
                    if book.formula(ws.title, c.coordinate):
                        formulas += 1
                        was = kept[ws.title][c.coordinate].value
                        self.assertTrue(livebook.same(now[c.coordinate], was, 1e-6 * max(1, abs(was) if isinstance(was, (int, float)) else 1)),
                                        f"{ws.title}!{c.coordinate}: stored {was!r}, computed {now[c.coordinate]!r}")
        has = {"formulas": formulas, "tables": len(book.tables()), "names": len(book.names()), "charts": len(book.charts()),
               "conditional formats": sum(len(book.rules(n)) for n in book.sheets), "validations": sum(len(book.validations(n)) for n in book.sheets),
               "notes": sum(len(book.notes(n)) for n in book.sheets)}
        least = {"formulas": 50, "tables": 2, "names": 2, "charts": 1, "conditional formats": 3, "validations": 3, "notes": 2}
        self.assertEqual({k: v for k, v in has.items() if v < least[k]}, {}, has)
        # A table's column formula is what a new row gets: it must read as the cells of the column do.
        for ws in book.wb:
            for t in ws.tables.values():
                last = int(re.search(r"\d+$", t.ref).group())
                for i, col in enumerate(t.tableColumns):
                    if col.calculatedColumnFormula is not None:
                        c = ws[t.ref.split(":")[0]].offset(0, i).column_letter
                        self.assertEqual("=" + col.calculatedColumnFormula.attr_text, ws[f"{c}{last}"].value, f"{ws.title}: {t.name}[{col.name}]")

    def test_untouched_inputs_fail(self):
        self.assertTrue(self.failed(self.inputs, ""))

    def test_no_workbook_fails_every_item(self):
        whole = len(self.whole)
        book = next(f for f in os.listdir(self.inputs) if f.endswith(".xlsx"))
        for how in ("missing", "truncated"):
            work = self.fresh(self.right)
            p = os.path.join(work, book)
            data = open(p, "rb").read()
            os.unlink(p)
            if how == "truncated":
                with open(p, "wb") as f:
                    f.write(data[:len(data) // 2])
            with self.subTest(how):
                self.assertEqual(len(self.failed(work, self.reply)), whole)

    def test_right(self):
        self.assertEqual(bad(self.whole), {})

    def test_wrong(self):
        self.assertTrue(self.failed(*self.solve("wrong")))

    def test_defects(self):
        names = set(self.whole)
        self.assertEqual(set(self.defects.DEFECTS), names, "a defect for every item, and no other")

        jobs = []
        for name in sorted(names):
            work = self.fresh(self.right)
            jobs.append((work, self.defects.DEFECTS[name][0](work) or self.reply))
        for name, got in zip(sorted(names), self.grade_all(jobs)):
            with self.subTest(name):
                self.assertEqual(set(bad(got)), {name} | set(self.defects.DEFECTS[name][1]), bad(got))

    def test_more_defects(self):
        """Further defects a review found passing: MORE = {label: (fn, items that must fail)}."""
        more = getattr(self.defects, "MORE", {})
        jobs = []
        for fn, _ in more.values():
            work = self.fresh(self.right)
            jobs.append((work, fn(work) or self.reply))
        for (label, (_, items)), got in zip(more.items(), self.grade_all(jobs) if jobs else []):
            with self.subTest(label):
                self.assertEqual(set(bad(got)), set(items), bad(got))

    def test_variants(self):
        names, covered = set(self.whole), set()

        jobs = []
        for label, (fn, exercises) in self.defects.VARIANTS.items():
            work = self.fresh(self.inputs if getattr(fn, "fresh", False) else self.right)
            jobs.append((work, fn(work) or self.reply))
            covered |= set(exercises)
        for label, got in zip(self.defects.VARIANTS, self.grade_all(jobs)):
            with self.subTest(label):
                self.assertEqual(bad(got), {})
        self.assertEqual(covered, names, "every item is made another way by some variant")

    def test_replies_to_read(self):
        """A failed reply that holds everything asked for is marked for a
        person (rerun.py's replies.json); one that lacks some of it is not."""
        jobs = [(self.right, text) for text in self.defects.READ] + [(self.right, "All done.")]
        *got, none = self.grade_all(jobs)
        for (text, items), g in zip(self.defects.READ.items(), got):
            with self.subTest(text):
                self.assertEqual(set(bad(g)), set(items))
                self.assertEqual([d for d in bad(g).values() if not d.startswith("needs reading: ")], [])
        self.assertTrue(bad(none))
        self.assertEqual([d for d in bad(none).values() if d.startswith("needs reading: ")], [])

    def test_sheets(self):
        if not os.path.exists(os.path.join(self.src, "solutions", "sheets.py")):
            self.skipTest("no sheets solution yet")
        b = os.path.join(self.tmp, "sheets")
        subprocess.run(["go", "build", "-o", b, "./cmd/sheets"], cwd=os.path.join(EVALS, ".."), check=True)
        with open(os.path.join(self.src, "solutions", "sheets-gaps.json")) as f:
            gaps = json.load(f)
        got = self.failed(*self.solve("sheets", {"SHEETS_BIN": b, "SHEETS_CACHE_DIR": os.path.join(self.tmp, "cache")}))
        self.assertEqual({n: d for n, d in got.items() if n not in gaps}, {})
        closed = set(gaps) - set(got)
        if closed:
            print(f"{self.task}: sheets can now do, take out of sheets-gaps.json: {sorted(closed)}", file=sys.stderr)


def bad(checks):
    return {n: c["detail"] for n, c in checks.items() if not c["ok"]}


class Test21(Task, unittest.TestCase):
    task = "21-staff-rota"


class Test22(Task, unittest.TestCase):
    task = "22-cost-plan"


class Test23(Task, unittest.TestCase):
    task = "23-cash-book"


if __name__ == "__main__":
    unittest.main()

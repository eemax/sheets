"""Grade many results with one task's check.py in one process, for
test_tasks.py: `grade_many.py CHECK TRUTH < [[work, answer file], …]` prints
one line of JSON per result. The grader runs from scratch for each one, as
rerun.py runs it. What they share is Python and LibreOffice's starts: a first
pass only opens each workbook, to learn which changed copies its grader
needs, and all of them are recalculated together."""
import contextlib
import glob
import io
import json
import os
import runpy
import sys

import evalkit
import livebook

AT_ONCE = 40  # workbooks per LibreOffice start


def grade(work, answer):
    sys.argv = [check, work, truth, answer]
    out = io.StringIO()
    with contextlib.redirect_stdout(out):
        try:
            runpy.run_path(check, run_name="__main__")
        except SystemExit:
            pass
    return out.getvalue().strip().splitlines()[-1:]


def look_ahead(jobs):
    """Fill livebook's probes with what each grader's setup asks for."""
    made, real = {}, (livebook.grade, livebook.Book.warm)

    def collect(book, probes):
        for changes in probes:
            key = (evalkit._lo_key(book.path), repr(sorted(changes.items(), key=str)))
            if key not in made:
                try:
                    made[key] = (book, book._changed(changes))
                except Exception:
                    pass  # its item will say what is wrong

    def setup_only(items, setup):
        with contextlib.suppress(Exception):
            setup()
    livebook.grade, livebook.Book.warm = setup_only, collect
    try:
        for work, answer in jobs:
            grade(work, answer)
    finally:
        livebook.grade, livebook.Book.warm = real
    todo = list(made.items())
    for i in range(0, len(todo), AT_ONCE):
        part = todo[i:i + AT_ONCE]
        kept = dict(evalkit._LO["cache"])
        evalkit.lo_warm([p for _, (_, p) in part])
        for (_, changes), (book, p) in part:
            with contextlib.suppress(RuntimeError):
                book._probes[changes] = {s: livebook._Grid(evalkit.lo_cells(p, s)) for s in book.sheets}
            os.unlink(p)
        evalkit._LO["cache"].clear()  # the copies are done with
        evalkit._LO["cache"].update(kept)


check, truth = sys.argv[1:3]
jobs = json.load(sys.stdin)
evalkit.lo_warm([p for work, _ in jobs for p in glob.glob(work + "/*.xlsx")])
look_ahead(jobs)
for work, answer in jobs:
    print(*grade(work, answer), flush=True)

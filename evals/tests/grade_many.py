"""Grade many results with one task's check.py in one process, for
test_tasks.py: `grade_many.py CHECK TRUTH < [[work, answer file], …]` prints
one line of JSON per result. The grader runs from scratch for each one; what
they share is Python, a LibreOffice profile and one start to recalculate all
the workbooks as they stand."""
import contextlib
import glob
import io
import json
import runpy
import sys

import evalkit

check, truth = sys.argv[1:3]
jobs = json.load(sys.stdin)
evalkit.lo_warm([p for work, _ in jobs for p in glob.glob(work + "/*.xlsx")])
for work, answer in jobs:
    sys.argv = [check, work, truth, answer]
    out = io.StringIO()
    kept = dict(evalkit._LO["cache"])
    with contextlib.redirect_stdout(out):
        try:
            runpy.run_path(check, run_name="__main__")
        except SystemExit:
            pass
    evalkit._LO["cache"].clear()  # the changed copies of this one are done with
    evalkit._LO["cache"].update(kept)
    print(out.getvalue().strip().splitlines()[-1], flush=True)

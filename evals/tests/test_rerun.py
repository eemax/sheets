"""Tests of rerun.py's counting and of ssb.py's hanging check, without an
agent or LibreOffice. Run: evals/tests/run.sh rerun"""
import json
import os
import subprocess
import sys
import tempfile
import unittest
from unittest import mock

sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), ".."))
import rerun  # noqa: E402
import ssb  # noqa: E402

R = ("r01", "21-staff-rota", "sheets")


def result(*ok, error=False, detail="", silent=False):
    return {"checks": [{"name": f"item {i}", "ok": o, "kind": "task", "detail": detail} for i, o in enumerate(ok)],
            "meta": {"cost_usd": 0.5, "turns": 4, "seconds": 60, "error": error}, "passed": all(ok), "silent": silent, "claim": "success"}


class Plan(unittest.TestCase):
    def test_counted(self):
        runs = rerun.plan("counted")
        self.assertEqual((len(runs), len(set(runs))), (108, 108))
        for a in rerun.ARMS:
            self.assertEqual(sum(r[2] == a and r[1] in rerun.NEW for r in runs), 30)
            self.assertEqual(sum(r[2] == a and r[1] in rerun.OLD for r in runs), 6)
        self.assertEqual(runs, rerun.plan("counted"))

    def test_pilot_is_python_on_the_new_tasks(self):
        self.assertEqual(sorted({r[1:] for r in rerun.plan("pilot")}), [(t, "python") for t in rerun.NEW])
        self.assertEqual(len(rerun.plan("pilot")), 6)


class Tally(unittest.TestCase):
    def setUp(self):
        t = tempfile.TemporaryDirectory()
        self.addCleanup(t.cleanup)
        self.out = t.name
        self.work = os.path.join(self.out, *R, "work")
        os.makedirs(self.work)
        with open(os.path.join(self.work, "rota.xlsx"), "w") as f:
            f.write("inputs")
        with open(os.path.join(self.out, *R, "inputs.json"), "w") as f:
            json.dump(rerun.books(os.path.join(self.out, *R)), f)

    def test_defects_are_failed_items(self):
        rows, crashed = rerun.tally(self.out, {R: result(True, False, False)})
        self.assertEqual((rows[R]["defects"], rows[R]["items"], crashed), (2, 3, []))

    def test_stopped_before_saving_is_every_item(self):
        rows, _ = rerun.tally(self.out, {R: result(True, True, False, error=True)})
        self.assertEqual((rows[R]["defects"], rows[R]["whole"]), (3, True))

    def test_stopped_after_saving_is_graded(self):
        with open(os.path.join(self.work, "rota.xlsx"), "w") as f:
            f.write("changed")
        rows, _ = rerun.tally(self.out, {R: result(True, True, False, error=True)})
        self.assertEqual(rows[R]["defects"], 1)

    def test_a_crashed_grader_is_no_defect(self):
        res = result(False)
        res["checks"][0]["name"] = "check ran"
        self.assertEqual(rerun.tally(self.out, {R: res}), ({}, [R]))

    def test_readings_are_kept(self):
        rows, _ = rerun.tally(self.out, {R: result(True, False)})
        got = rerun.readings(self.out, rows)
        got["/".join(R)]["causes"]["item 1"] = "a short total"
        with open(os.path.join(self.out, "causes.json"), "w") as f:
            json.dump(got, f)
        self.assertEqual(rerun.readings(self.out, rows)["/".join(R)]["causes"], {"item 1": "a short total"})

    def test_a_plan_limit_is_not_the_agents_doing(self):
        d = os.path.join(self.out, *R)
        for reply, meta, ended in [("You've hit your session limit · resets 3pm", {"turns": 9, "error": True}, False),
                                   ("Done.", {"turns": 9, "error": False}, True), ("", {"turns": 9, "error": True}, True),
                                   ("stopped after 2400 s", {"turns": None, "error": True}, True)]:
            with open(os.path.join(d, "answer.txt"), "w") as f:
                f.write(reply)
            with open(os.path.join(d, "meta.json"), "w") as f:
                json.dump(meta, f)
            self.assertEqual(rerun.done(self.out, R), ended, reply)


class Section(unittest.TestCase):
    def test_verdict_items_and_causes(self):
        rows, read = {}, {}
        for i in range(1, 11):
            for t in rerun.NEW:
                for a in rerun.ARMS:
                    bad = {"sheets": i == 1, "python": True, "skill-lo": i <= 9}[a]
                    r = (f"r{i:02d}", t, a)
                    failed = ["the total"] if bad else []
                    rows[r] = dict(defects=len(failed), items=30, failed=failed, whole=False, stored=(2, 2), silent=bad, claim="success", cost=0.3, turns=5,
                                   seconds=50, error=False, details={})
                    if bad:
                        read["/".join(r)] = {"silent": True, "causes": {"the total": "short sum" if t == rerun.NEW[0] else None}}
        text = "\n".join(rerun.section("", "New", rerun.NEW, rows, read, True))
        self.assertIn("**Verdict: pass.** sheets has 3 defects in 900 items", text)
        self.assertIn("the best Python arm is skill-lo with 27 in 900", text)
        self.assertIn("**This sample can decide it:**", text)
        self.assertIn("| 21 | the total | 1/10 | 10/10 | 9/10 |", text)
        self.assertIn("| short sum | 1 | 10 | 9 |", text)
        self.assertIn("| 3 | 1 (2 unread) |", text)


class HangingCheck(unittest.TestCase):
    """eemax/portal #27: one hang is that task's error, and the rest is graded."""

    def test_derive(self):
        with tempfile.TemporaryDirectory() as out:
            for i in ("1", "2"):
                os.makedirs(os.path.join(out, i, "python", "work"))
                for f in ("meta.json", "work/workbook.xlsx"):
                    with open(os.path.join(out, i, "python", f), "w") as h:
                        h.write("{}")
            real = subprocess.run

            def fake(cmd, **kw):
                if cmd[0] == "git":
                    return real(cmd, **kw)
                if "/1/" in cmd[-1]:
                    raise subprocess.TimeoutExpired(cmd, kw["timeout"])
                return subprocess.CompletedProcess(cmd, 0, '{"ok": true}', "")
            with mock.patch.object(ssb.subprocess, "run", fake):
                ssb.derive(out, [{"id": "1"}, {"id": "2"}], ["python+check"], "bin")
            one, two = (json.load(open(os.path.join(out, i, "python+check", "check.json"))) for i in ("1", "2"))
            self.assertIn("stopped after 600 s", one["fix"]["error"])
            self.assertEqual(two["fix"], {"ok": True})


if __name__ == "__main__":
    unittest.main()

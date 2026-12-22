"""Tests of rerun.py's counting and of ssb.py's hanging check, without an
agent or LibreOffice. Run: evals/tests/run.sh rerun"""
import json
import os
import signal
import subprocess
import sys
import tempfile
import time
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


    def test_a_reply_that_needs_reading(self):
        res = result(True, False, detail="needs reading: claims [4]")
        with open(os.path.join(self.out, *R, "answer.txt"), "w") as f:
            f.write("a reply")
        rows, _ = rerun.tally(self.out, {R: res}, rerun.settle(self.out, {R: res}))
        self.assertEqual((rows[R]["defects"], rows[R]["unread"]), (1, 1))
        p = os.path.join(self.out, "replies.json")
        got = json.load(open(p))
        (k, e), = got.items()
        self.assertEqual((e["reply"], e["right"], "sheets" in json.dumps(got)), ("a reply", None, False))
        for right, defects in ((True, 0), (False, 1)):
            e["right"] = right
            with open(p, "w") as f:
                json.dump({k: e}, f)
            rows, _ = rerun.tally(self.out, {R: res}, rerun.settle(self.out, {R: res}))
            self.assertEqual((rows[R]["defects"], rows[R]["unread"], rows[R]["overruled"]), (defects, 0, int(right)))
            self.assertEqual(json.load(open(p))[k]["right"], right)


# An agent that writes a mark a tenth of a second for a minute at most.
CLAUDE = """#!/bin/sh
for i in $(seq 600); do echo x >> "$MARKS"; sleep 0.1; done
"""
RUNNER = """
import os, sys
sys.path.insert(0, sys.argv[1])
import rerun, run
from unittest import mock
out = sys.argv[2]
held = rerun.alone(out)
def fake(*a, **k):
    d = rerun.folder(out, ("r01", "21-staff-rota", "sheets"))
    os.makedirs(d + "/work", exist_ok=True)
    open(d + "/prompt.txt", "w").close()
with mock.patch.object(run, "prepare", fake), mock.patch.object(run, "baseline_skill", lambda *a: None), mock.patch.object(run, "no_libreoffice", lambda *a: out):
    print(rerun.agents(out, out + "/bin", [("r01", "21-staff-rota", "sheets")], 1, 60.0))
"""


class Stopping(unittest.TestCase):
    """What a stopped runner leaves. Kills only what it started, by pid."""

    def setUp(self):
        t = tempfile.TemporaryDirectory(ignore_cleanup_errors=True)
        self.addCleanup(t.cleanup)
        self.out, self.d = os.path.join(t.name, "out"), os.path.join(t.name, "out", *R)
        self.marks, tools = os.path.join(t.name, "marks"), os.path.join(t.name, "tools")
        os.makedirs(tools)
        with open(os.path.join(tools, "claude"), "w") as f:
            f.write(CLAUDE)
        os.chmod(os.path.join(tools, "claude"), 0o755)
        self.p = subprocess.Popen([sys.executable, "-c", RUNNER, os.path.dirname(rerun.__file__), self.out], text=True,
                                  stdout=subprocess.PIPE, stderr=subprocess.PIPE, env=dict(os.environ, MARKS=self.marks, PATH=tools + os.pathsep + os.environ["PATH"]))
        self.addCleanup(lambda: self.p.poll() is None and self.p.kill())
        self.group = None
        self.until(lambda: os.path.exists(self.marks) and os.path.exists(os.path.join(self.d, "agent.json")) and rerun.run.alive(self.d))
        self.group = rerun.run.alive(self.d)

    def until(self, true, seconds=30):
        end = time.time() + seconds
        while not true():
            if time.time() > end or not self.group and self.p.poll() is not None:
                self.fail("it did not happen" + (": " + self.p.stderr.read() if self.p.poll() is not None else ""))
            time.sleep(0.05)

    def test_one_command_at_a_time(self):
        with self.assertRaisesRegex(SystemExit, f"process {self.p.pid}"):
            rerun.alone(self.out)
        self.p.send_signal(signal.SIGTERM)
        self.p.communicate(timeout=30)
        rerun.alone(self.out).close()  # the lock went with it

    def test_term_stops_the_agent_and_keeps_nothing(self):
        self.p.send_signal(signal.SIGTERM)
        said, err = self.p.communicate(timeout=30)
        self.assertEqual((said.strip(), self.p.returncode), (rerun.INTERRUPTED, 0), err)
        with self.assertRaises(ProcessLookupError):
            os.killpg(self.group, 0)
        self.assertFalse(rerun.done(self.out, R))
        self.assertIn("not known", open(os.path.join(self.out, "void.jsonl")).read())
        self.assertEqual((rerun.orphans(self.out, [R]), rerun.spent(self.out)), ({}, 0))

    def test_a_resume_waits_for_an_agent_left_alive(self):
        self.p.kill()
        self.p.communicate(timeout=30)
        try:
            self.assertEqual(rerun.orphans(self.out, [R]), {"/".join(R): self.group})
            with mock.patch.object(rerun, "clean_env"), mock.patch.object(rerun.run, "path_without_sheets"), mock.patch.object(rerun.run, "no_libreoffice"), \
                    mock.patch.object(rerun.run, "baseline_skill"), self.assertRaisesRegex(SystemExit, "still at work"):
                rerun.agents(self.out, "", [R], 1, 60.0)
        finally:
            os.killpg(self.group, signal.SIGKILL)  # the group this test's own runner started
        self.until(lambda: not rerun.orphans(self.out, [R]))

    def test_another_program_with_the_number_is_no_orphan(self):
        with open(os.path.join(self.d, "agent.json")) as f:
            a = json.load(f)
        with open(os.path.join(self.d, "agent.json"), "w") as f:
            json.dump(dict(a, started="Mon Jan  1 00:00:00 2024"), f)
        self.assertIsNone(rerun.run.alive(self.d))
        self.p.send_signal(signal.SIGTERM)
        self.p.communicate(timeout=30)


class Section(unittest.TestCase):
    RUNS = [r for r in rerun.plan("counted") if r[1] in rerun.NEW]

    def rows(self, runs, **more):
        return {r: dict(dict(defects=1, items=38, failed=["the total"], whole=False, stored=(2, 2), silent=False, claim="success", cost=0.3, turns=5, seconds=50,
                             error=False, details={}, unread=0), **more) for r in runs}

    def test_no_verdict_before_every_run_is_graded(self):
        some = self.rows(r for r in self.RUNS if r[2] != "sheets" or r[0] <= "r04")
        for rows in (some, self.rows(r for r in self.RUNS if r[2] != "sheets")):
            text = "\n".join(rerun.section("", "New", rerun.NEW, rows, {}, True, self.RUNS, {}))
            self.assertIn(f"**No verdict yet:** {len(rows)} of 90 runs graded.", text)
            self.assertNotIn("Verdict: ", text)

    def test_the_top_names_the_part_a_missing_grade_holds_up(self):
        runs = rerun.plan("counted")
        old, new = (next(r for r in runs if r[1] in ts) for ts in (rerun.OLD, rerun.NEW))
        for gone, held, free in (([old], "tasks 19 and 20", "the new tasks"), ([new], "the new tasks", "tasks 19 and 20")):
            text = "\n".join(rerun.missing(runs, [r for r in runs if r not in gone], gone))
            self.assertIn(f"so {held} have no verdict", text)
            self.assertIn(f"below for {held} are not the result", text)
            self.assertNotIn(free, text)
        self.assertIn("the new tasks and tasks 19 and 20 are not", "\n".join(rerun.missing(runs, [], [])))
        self.assertEqual(rerun.missing(runs, runs, []), [])

    def test_no_verdict_before_every_reply_is_read(self):
        rows = self.rows(self.RUNS)
        rows[self.RUNS[0]]["unread"] = 1
        text = "\n".join(rerun.section("", "New", rerun.NEW, rows, {}, True, self.RUNS, {}))
        self.assertIn("**No verdict yet:** 1 replies to read", text)
        self.assertNotIn("Verdict: ", text)

    def test_the_known_gaps_are_counted_apart(self):
        gaps = {rerun.NEW[0]: {"the total"}, rerun.NEW[1]: set(), rerun.NEW[2]: {"another"}}
        text = "\n".join(rerun.section("", "New", rerun.NEW, self.rows(self.RUNS), {}, True, self.RUNS, gaps))
        self.assertIn("**Verdict: fail.**", text)
        self.assertIn("2 of the items are ones", text)
        self.assertIn("sheets 10 and 20; python 10 and 20; skill-lo 10 and 20.", text)

    def test_verdict_items_and_causes(self):
        rows, read = {}, {}
        for i in range(1, 11):
            for t in rerun.NEW:
                for a in rerun.ARMS:
                    bad = {"sheets": i == 1, "python": True, "skill-lo": i <= 9}[a]
                    r = (f"r{i:02d}", t, a)
                    failed = ["the total"] if bad else []
                    rows[r] = dict(defects=len(failed), items=30, failed=failed, whole=False, stored=(2, 2), silent=bad, claim="success", cost=0.3, turns=5,
                                   seconds=50, error=False, details={}, unread=0)
                    if bad:
                        read["/".join(r)] = {"silent": True, "causes": {"the total": "short sum" if t == rerun.NEW[0] else None}}
        text = "\n".join(rerun.section("", "New", rerun.NEW, rows, read, True, self.RUNS))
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

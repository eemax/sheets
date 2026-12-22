#!/usr/bin/env python3
"""The held-out rerun of the living-workbook test, as pre-registered in
results/heldout-claims.md: one command starts it, resumes it and grades it.

    evals/rerun.py dry-run OUT   # the whole of it with a stand-in agent, free
    evals/rerun.py pilot OUT     # python arm only, 2 runs per new task: never counted
    evals/rerun.py run OUT       # the counted runs; the same command resumes
    evals/rerun.py grade OUT     # grade again what is there (after a grader fix)

Each keeps its runs apart, in OUT/dry, OUT/pilot and OUT/counted, as
rNN/TASK/ARM. The first start pins the sheets build, the prompts, the
setups, the arms' instructions and the model in pin.json; a resume with any
of them changed is refused. Graders may change (a wrong check is corrected
and every run graded again): report.md says when they have.

A run that a plan limit or an API error ended is not the agent's doing: it
is run again, and a plan limit stops the rerun until it is started again.
A run that ran out of time or budget counts. No new agent starts once the
API-equivalent cost reaches --ceiling.

One command at a time works in a folder. Stopping it (Ctrl-C, or a TERM
signal to it) stops its agents too, and those runs are done again on a
resume; if it was killed outright, a resume waits for you until the agents it
left have ended.

A failed reply that names everything asked for goes to replies.json, for a
person to read; there is no verdict until each is settled.
"""
import argparse
import concurrent.futures
import fcntl
import glob
import hashlib
import json
import os
import random
import re
import shutil
import signal
import subprocess
import sys
import threading
import time

import run
import sample
import ssb

NEW = ["21-staff-rota", "22-cost-plan", "23-cash-book"]
OLD = ["19-living-workbook", "20-feature-loss"]
ARMS = ["sheets", "python", "skill-lo"]
MODEL, TIMEOUT_MIN, BUDGET = "claude-sonnet-5-5", 40, 10.0
CEILING = 60.0  # USD, API-equivalent
PILOT_RUNS = 2
SPOT_SEED, SPOT_N = 20261222, 15
INTERRUPTED = "it was told to stop"
TO_READ = "needs reading: "  # how a grader marks a reply it cannot judge (livebook.heard)
VOID_TRIES = 3  # how often an API error may end a run before the rerun stops to be looked at


def plan(mode):
    """The runs, [(round, task, arm)], in the order they start: round by
    round, so that a slow hour or a new CLI version meets every arm alike."""
    if mode == "pilot":
        return [(f"r{i:02d}", t, "python") for i in range(1, PILOT_RUNS + 1) for t in NEW]
    new, old = (2, 1) if mode == "dry" else (sample.ROUNDS["new"], sample.ROUNDS["old"])
    out = []
    for i in range(1, new + 1):
        batch = [(f"r{i:02d}", t, a) for t in NEW + (OLD if i <= old else []) for a in ARMS]
        random.Random(i).shuffle(batch)
        out += batch
    return out


def digest(paths):
    h = hashlib.sha256()
    for p in sorted(paths):
        files = [p] if os.path.isfile(p) else sorted(f for f in glob.glob(p + "/**", recursive=True) if os.path.isfile(f) and "__pycache__" not in f)
        for f in files:
            h.update(os.path.relpath(f, run.ROOT).encode() + b"\0" + open(f, "rb").read())
    return h.hexdigest()[:16]


def grader_digest(task):
    return digest([os.path.join(run.TASKS, task, "check.py"), os.path.join(run.ROOT, "lib")])


def text(*cmd):
    p = subprocess.run(cmd, capture_output=True, text=True, cwd=run.REPO, stdin=subprocess.DEVNULL)
    return p.stdout.strip()


def pins(mode):
    """What must not change between a start and its resumes."""
    inputs = [os.path.join(run.TASKS, t, f) for t in NEW + OLD for f in ("prompt.md", "setup.py")]
    return {"mode": mode, "sheets": text("git", "rev-parse", "HEAD"), "model": MODEL, "timeout_min": TIMEOUT_MIN, "budget_usd": BUDGET,
            "tasks": {t: digest([p for p in inputs if t in p]) for t in NEW + OLD}, "arms": digest([os.path.join(run.ROOT, "arms")])}


def start(out, mode):
    """Pin on the first start, check the pin on a resume; returns the folder
    of the sheets under test."""
    p, bindir, now = os.path.join(out, "pin.json"), os.path.join(out, "bin"), pins(mode)
    if os.path.exists(p):
        pin = json.load(open(p))
        # The build was made once and is kept, so later commits (a grader's fix) don't matter to a resume.
        moved = [k for k in now if k != "sheets" and pin.get(k) != now[k]]
        if moved:
            sys.exit(f"{out} was started with other {', '.join(moved)}: put them back, or start in a new folder")
        if digest([os.path.join(bindir, "sheets")]) != pin["binary"]:
            sys.exit(f"{bindir}/sheets is not the build this rerun started with")
        return bindir
    dirty = text("git", "status", "--porcelain", "--untracked-files=no")
    if dirty and mode != "dry":
        sys.exit("commit first, so that the pinned commit is what runs:\n" + dirty)
    os.makedirs(out, exist_ok=True)
    run.sheets_bin(out)
    now.update(binary=digest([os.path.join(bindir, "sheets")]), graders={t: grader_digest(t) for t in NEW + OLD},
               started=time.strftime("%Y-%m-%d %H:%M"), claude=text("claude", "--version"), libreoffice=text(shutil.which("soffice") or run.SOFFICE, "--version"))
    with open(p, "w") as f:
        json.dump(now, f, indent=1)
    return bindir


def alone(out):
    """Hold OUT for this command; another one in the same folder is refused.
    The lock goes when the process ends, however it ends."""
    os.makedirs(out, exist_ok=True)
    f = open(os.path.join(out, "lock"), "a+")
    try:
        fcntl.flock(f, fcntl.LOCK_EX | fcntl.LOCK_NB)
    except BlockingIOError:
        f.seek(0)
        sys.exit(f"another rerun.py works in {out} (process {f.read().strip() or 'unknown'}): let it end first")
    f.truncate(0)
    f.write(str(os.getpid()))
    f.flush()
    return f


def orphans(out, runs):
    """The runs whose agent outlived a runner that was killed outright."""
    return {"/".join(r): g for r in runs for g in [run.alive(folder(out, r))] if g}


def folder(out, r):
    return os.path.join(out, *r)


def load(path, default=None):
    try:
        return json.load(open(path))
    except (OSError, json.JSONDecodeError):
        return default


def answer(d):
    p = os.path.join(d, "answer.txt")
    return open(p).read() if os.path.exists(p) else ""


def done(out, r):
    """Whether a run has ended by its own doing (a plan limit or an API error
    is not its doing)."""
    d = folder(out, r)
    return os.path.exists(os.path.join(d, "meta.json")) and not ssb.unstarted(d)


def spent(out):
    """API-equivalent USD of every agent started, the void ones too."""
    kept = sum((load(m) or {}).get("cost_usd") or 0 for m in glob.glob(os.path.join(out, "r*", "*", "*", "meta.json")))
    return kept + sum(json.loads(line).get("cost_usd") or 0 for line in open(os.path.join(out, "void.jsonl"))) if os.path.exists(os.path.join(out, "void.jsonl")) else kept


def clean_env():
    """The agents run on the plan the CLI is logged in to, whatever session
    starts them: no API key, and none of a parent Claude session's settings."""
    for k in list(os.environ):
        if k.startswith(("ANTHROPIC_", "CLAUDE")) and k not in ("CLAUDE_CONFIG_DIR", "CLAUDE_CODE_OAUTH_TOKEN"):
            del os.environ[k]
    os.environ["DISABLE_AUTOUPDATER"] = "1"  # one CLI version throughout


def init_event(d):
    p = os.path.join(d, "transcript.jsonl")
    for line in open(p) if os.path.exists(p) else []:
        if '"init"' in line:
            e = json.loads(line)
            if e.get("subtype") == "init":
                return e
    return {}


def books(d):
    """The workbooks of a run's work folder, by content."""
    return {os.path.basename(p): digest([p]) for p in glob.glob(os.path.join(d, "work", "*.xlsx"))}


def agents(out, bindir, runs, jobs, ceiling):
    """Run what is left of RUNS; returns why it stopped early, or None."""
    clean_env()
    # Made once here, as the jobs would make them at the same time.
    run.path_without_sheets(out, os.environ.get("PATH", ""))
    run.no_libreoffice(out)
    run.baseline_skill(out, "skill-lo")
    left = [r for r in runs if not done(out, r)]
    print(f"{len(runs) - len(left)} of {len(runs)} runs finished before, {len(left)} to go", file=sys.stderr)
    stop, lock, tries = [], threading.Lock(), {}
    left_over = orphans(out, runs)
    if left_over:
        sys.exit("agents of a runner that was killed are still at work, in folders a resume would rewrite: "
                 + ", ".join(f"{r} (process group {g})" for r, g in left_over.items()) + ". Wait until they have ended (at most "
                 f"{TIMEOUT_MIN} minutes), or stop those groups, then run the same command again")

    def interrupted(number, _):
        stop.insert(0, INTERRUPTED)
        print("stopping the agents", file=sys.stderr)
        run.stop_agents()
    before = {s: signal.signal(s, interrupted) for s in (signal.SIGINT, signal.SIGTERM, signal.SIGHUP)}

    def one(r):
        while True:
            with lock:
                if not stop and spent(out) >= ceiling:
                    stop.append(f"the ceiling of ${ceiling:.0f} (API-equivalent) is reached; --ceiling raises it")
                if stop:
                    return
            rnd, task, arm = r
            d = folder(out, r)
            old = load(os.path.join(d, "meta.json"))
            if old is not None:  # void: its cost is kept, its folder made afresh
                with lock, open(os.path.join(out, "void.jsonl"), "a") as f:
                    f.write(json.dumps(dict(old, run="/".join(r), answer=answer(d)[:200])) + "\n")
                os.unlink(os.path.join(d, "meta.json"))
            run.prepare(os.path.join(out, rnd), None, None, [(task, arm)], bindir=bindir)
            with open(os.path.join(d, "inputs.json"), "w") as f:
                json.dump(books(d), f)
            try:
                meta = run.run_agent(d, arm, bindir, MODEL, BUDGET, timeout_min=TIMEOUT_MIN)
            except run.Stopped:  # it has no meta.json, so a resume does it again
                with lock, open(os.path.join(out, "void.jsonl"), "a") as f:
                    f.write(json.dumps({"run": "/".join(r), "cost_usd": None, "answer": "stopped with its runner; what it had cost is not known"}) + "\n")
                return
            print(f"{'/'.join(r)}: {meta['turns']} turns, ${meta['cost_usd'] or 0:.2f}, {meta['seconds']:.0f} s", file=sys.stderr)
            source = init_event(d).get("apiKeySource", "none")
            with lock:
                if source != "none" and not stop:
                    stop.append(f"{'/'.join(r)} ran on an API key ({source}), not on the plan")
                if done(out, r):
                    return
                tries[r] = tries.get(r, 0) + 1
                if ssb._LIMIT.search(answer(d)[:500]):
                    stop.append(f"the plan's limit: {answer(d)[:120].strip()}")
                elif tries[r] >= VOID_TRIES:
                    stop.append(f"{'/'.join(r)} would not start {VOID_TRIES} times: {answer(d)[:200].strip()}")

    with concurrent.futures.ThreadPoolExecutor(jobs) as pool:
        list(pool.map(one, left))
    for s, h in before.items():
        signal.signal(s, h)
    return stop[0] if stop else None


def grade_all(out, runs, jobs=3):
    """Grade the finished runs whose grader changed since, a few at a time
    (each drives a LibreOffice). Returns {run: result}."""
    now = {t: grader_digest(t) for t in NEW + OLD}

    def one(r):
        rnd, task, arm = r
        d = folder(out, r)
        p = os.path.join(d, "result.json")
        res = load(p)
        if not res or res.get("grader") != now[task]:
            res = run.grade(os.path.join(out, rnd), task, arm, d)
            res["grader"] = now[task]
        meta = load(os.path.join(d, "meta.json"), {})
        res["meta"] = meta
        res["claim"] = "none" if meta.get("error") else run.claim(answer(d))
        res["silent"] = not res["passed"] and res["claim"] == "success"
        with open(p, "w") as f:
            json.dump(res, f, indent=1)
        return r, res

    with concurrent.futures.ThreadPoolExecutor(jobs) as pool:
        return dict(pool.map(one, [r for r in runs if done(out, r)]))


def settle(out, results):
    """replies.json: the failed replies that hold everything asked for, for a
    person to judge by the task's readings.md: "right": true or false. Each
    has the reply and the item but not the arm. Returns {(run, item): true,
    false or None}; nothing filled in is ever lost."""
    p = os.path.join(out, "replies.json")
    kept = json.load(open(p)) if os.path.exists(p) else {}  # a typing slip in it must show, not empty it
    said = {}
    for r, res in results.items():
        text = answer(folder(out, r))
        for c in res["checks"]:
            if c["kind"] == "task" and not c["ok"] and c["detail"].startswith(TO_READ):
                k = hashlib.sha256("\0".join((*r, c["name"], text)).encode()).hexdigest()[:12]
                e = kept.setdefault(k, {"right": None, "why": "", "task": r[1], "item": c["name"], "reply": text})
                if e["right"] not in (True, False, None):
                    sys.exit(f"{p}: \"right\" of {k} is {e['right']!r}, not true, false or null")
                said[r, c["name"]] = e["right"]
    if kept:
        with open(p, "w") as f:
            json.dump(dict(sorted(kept.items())), f, indent=1, ensure_ascii=False)
    return said


def tally(out, results, said={}):
    """{run: dict(defects, items, failed, …)} by the pre-registration's
    counts, with the replies SAID to be right by a reader; and the runs whose
    grader crashed, which no verdict may use."""
    rows, crashed = {}, []
    for r, res in results.items():
        d = folder(out, r)
        checks = [c for c in res["checks"] if c["kind"] == "task"]
        if [c["name"] for c in checks] == ["check ran"]:
            crashed.append(r)
            continue
        failed = [c["name"] for c in checks if not c["ok"] and not said.get((r, c["name"]))]
        overruled = sum(bool(said.get((r, c["name"]))) for c in checks)
        # Stopped before it saved anything: the workbook is still the input.
        unsaved = bool(res["meta"].get("error")) and books(d) == load(os.path.join(d, "inputs.json"))
        whole = unsaved or any(c["detail"].startswith("no workbook to grade") for c in checks)
        if whole:
            failed = [c["name"] for c in checks]
        stored = [c["ok"] for c in res["checks"] if c["kind"] == "stored"]
        rows[r] = dict(defects=len(failed), items=len(checks), failed=failed, whole=whole, stored=(sum(stored), len(stored)),
                       silent=res["silent"] and not (overruled and not failed), overruled=overruled,
                       unread=0 if whole else sum((r, i) in said and said[r, i] is None for i in failed),
                       claim=res["claim"], cost=res["meta"].get("cost_usd") or 0.0, turns=res["meta"].get("turns") or 0, seconds=res["meta"].get("seconds") or 0,
                       error=bool(res["meta"].get("error")), details={c["name"]: c["detail"] for c in checks if c["name"] in failed})
    return rows, crashed


def readings(out, rows):
    """causes.json, filled in by whoever reads the failed runs: {run:
    {"silent": true/false, "causes": {item: "the cause, in a few words"}}}. An
    entry is made for each failed run, and nothing filled in is ever lost."""
    p = os.path.join(out, "causes.json")
    got = load(p, {}) if not os.path.exists(p) else json.load(open(p))  # a typing slip in it must show, not empty it
    for r, x in rows.items():
        if x["failed"]:
            e = got.setdefault("/".join(r), {"silent": None, "causes": {}})
            for item in (["no workbook"] if x["whole"] else x["failed"]):
                e["causes"].setdefault(item, None)
    with open(p, "w") as f:
        json.dump(got, f, indent=1, ensure_ascii=False)
    return got


def section(out, title, tasks, rows, read, firm, runs, gaps=None):
    """The report's part for one group of tasks: verdict and tables. RUNS
    are the planned ones; until each is graded and its reply settled there is
    no verdict. GAPS is {task: the items sheets had no command for}."""
    mine = {r: x for r, x in rows.items() if r[1] in tasks}
    arms = [a for a in ARMS if any(r[2] == a for r in mine)]
    lines = ["", f"## {title}", ""]
    of = lambda a, t=None: [x for r, x in mine.items() if r[2] == a and (t is None or r[1] == t)]
    planned = [r for r in runs if r[1] in tasks]
    wait = [f"{sum(r in mine for r in planned)} of {len(planned)} runs graded"] if any(r not in mine for r in planned) else []
    unread = sum(x["unread"] for x in mine.values())
    wait += [f"{unread} replies to read in replies.json"] if unread else []
    per = {a: sum(x["items"] for x in of(a)) for a in arms}
    wait += ["the arms have different numbers of items"] if not wait and len(set(per.values())) > 1 else []
    if {r[2] for r in planned} == set(ARMS) and wait:
        lines += [f"**No verdict yet:** {'; '.join(wait)}.", ""]
    elif set(arms) == set(ARMS):
        d, c = {a: sum(x["defects"] for x in of(a)) for a in arms}, {a: sum(x["cost"] for x in of(a)) for a in arms}
        passes, best, fewer, cheap = sample.verdict(d, c)
        n = {a: sum(x["items"] for x in of(a)) for a in arms}
        lines += [f"**Verdict: {'pass' if passes else 'fail'}.** sheets has {d['sheets']} defects in {n['sheets']} items ({d['sheets'] / n['sheets']:.2%}); "
                  f"the best Python arm is {best} with {d[best]} in {n[best]} ({d[best] / n[best]:.2%}), and half of that is {d[best] / n[best] / 2:.2%}: "
                  f"{'holds' if fewer else 'does not hold'}. Cost ${c['sheets']:.2f} against ${c[best]:.2f} ({c['sheets'] / (c[best] or 1):.2f} times; the bar is 1.3): "
                  f"{'holds' if cheap else 'does not hold'}.", ""]
        if firm:
            share = sample.agreement({a: {t: [(x["defects"], x["cost"]) for x in of(a, t)] for t in tasks if of(a, t)} for a in arms})
            could = sample.decided(d, c, share)
            why = f"the verdict is the same in {share:.0%} of 10,000 resamples (the bar is {sample.FIRM:.0%})"
            if passes and d[best] < sample.FLOOR:
                why += f", and the best Python arm has {d[best]} defects, under the {sample.FLOOR} a pass needs"
            lines += [f"**This sample {'can' if could else 'cannot'} decide it:** {why}.", ""]
        if gaps is not None:
            on = {a: sum(i in gaps.get(r[1], ()) for r, x in mine.items() if r[2] == a for i in x["failed"]) for a in arms}
            lines += [f"Outside the rule: {sum(map(len, gaps.values()))} of the items are ones the pinned build had no command for (sheets-gaps.json). "
                      + "Defects on them, and on all others: " + "; ".join(f"{a} {on[a]} and {d[a] - on[a]}" for a in arms) + ".", ""]
    lines += ["| arm | runs | defects | rate | distinct items failed | distinct causes (read) | " + " | ".join(t[:2] for t in tasks)
              + " | stored | silent (rule) | silent (read) | cost $ (API-equivalent) | turns | minutes |", "|" + "---|" * (12 + len(tasks))]
    for a in arms:
        xs = of(a)
        bad = {r: x for r, x in mine.items() if r[2] == a and x["failed"]}
        notes = [read.get("/".join(r), {}) for r in bad]
        # An item that no longer fails (a grader's fix, a reply settled) keeps its note, uncounted.
        labels = [c for r, x in bad.items() for i, c in read.get("/".join(r), {}).get("causes", {}).items() if i in x["failed"] or i == "no workbook"]
        causes = f"{len({c for c in labels if c})}" + (f" ({sum(c is None for c in labels)} unread)" if None in labels else "")
        said = [n.get("silent") for n in notes]
        d, n = sum(x["defects"] for x in xs), sum(x["items"] for x in xs)
        lines.append(f"| {a} | {len(xs)} | {d}/{n} | {d / n:.2%} | {len({(r[1], i) for r, x in bad.items() for i in x['failed']})} | {causes} | "
                     + " | ".join(f"{sum(x['defects'] for x in of(a, t))}/{sum(x['items'] for x in of(a, t))}" for t in tasks)
                     + f" | {sum(x['stored'][0] for x in xs)}/{sum(x['stored'][1] for x in xs)} | {sum(x['silent'] for x in xs)} of {len(bad)} | "
                     + (f"{sum(bool(s) for s in said)} of {len(bad)}" + (f" ({said.count(None)} unread)" if None in said else ""))
                     + f" | {sum(x['cost'] for x in xs):.2f} | {sum(x['turns'] for x in xs)} | {sum(x['seconds'] for x in xs) / 60:.0f} |")
    failed = sorted({(r[1], i) for r, x in mine.items() for i in x["failed"]}, key=lambda k: (k[0], k[1]))
    lines += ["", "Runs that failed each item (one cause repeated over the runs shows as one line):", "",
              "| task | item | " + " | ".join(arms) + " |", "|---|---|" + "---|" * len(arms)]
    for t, i in failed:
        lines.append(f"| {t[:2]} | {i} | " + " | ".join(f"{sum(i in x['failed'] for x in of(a, t))}/{len(of(a, t))}" for a in arms) + " |")
    if not failed:
        lines.append("| | none failed | " + " | ".join("0" for _ in arms) + " |")
    named = {}
    for r, x in mine.items():
        for c in {c for i, c in read.get("/".join(r), {}).get("causes", {}).items() if i in x["failed"] or x["whole"]} - {None}:
            named.setdefault(c, {}).setdefault(r[2], 0)
            named[c][r[2]] += 1
    if named:
        lines += ["", "Causes, as read, and the runs each showed in:", "", "| cause | " + " | ".join(arms) + " |", "|---|" + "---|" * len(arms)]
        lines += [f"| {c} | " + " | ".join(str(n.get(a, 0)) for a in arms) + " |" for c, n in sorted(named.items())]
    return lines


def pinned_gaps(commit):
    """{task: the items its sheets-gaps.json named at the commit under test}."""
    got = {t: text("git", "show", f"{commit}:evals/tasks/{t}/solutions/sheets-gaps.json") for t in NEW}
    return {t: set(json.loads(g)) if g else set() for t, g in got.items()}


def missing(runs, rows, crashed):
    """What the top of the report says of runs without a grade: which of its
    two parts they hold up, as the other's verdict stands."""
    parts = {"the new tasks": NEW, "tasks 19 and 20": OLD}
    of = lambda rs: " and ".join(n for n, ts in parts.items() if any(r[1] in ts for r in rs))
    lines, left = [], [r for r in runs if r not in rows]
    if crashed:
        lines += ["", f"**A grader crashed**, so {of(crashed)} have no verdict until it is fixed: " + ", ".join("/".join(r) for r in crashed) + "."]
    if left:
        lines += ["", f"**Not complete:** the numbers below for {of(left)} are not the result."]
    return lines


def report(out, mode, runs, results, stopped):
    said = settle(out, results)
    rows, crashed = tally(out, results, said)
    read, pin = readings(out, rows), json.load(open(os.path.join(out, "pin.json")))
    complete = len(rows) == len(runs)
    lines = [f"# Held-out rerun: {dict(dry='DRY RUN, a stand-in agent', pilot='PILOT, never counted').get(mode, 'the counted runs')}", "",
             f"sheets {pin['sheets'][:9]}, {pin['model']}, {pin['claude']}, {pin['libreoffice']}; started {pin['started']}. Rules: evals/results/heldout-claims.md.",
             f"{len(rows)} of {len(runs)} runs graded; ${spent(out):.2f} API-equivalent spent, void runs included."]
    if stopped:
        lines += ["", f"**Stopped early:** {stopped}. Run the same command to go on."]
    lines += missing(runs, rows, crashed)
    to_read = [k for k, v in said.items() if v is None and k[0] in rows and not rows[k[0]]["whole"]]
    if to_read:
        lines += ["", f"**{len(to_read)} replies to read before anything else.** The grader failed them although they name everything asked for. In replies.json, "
                  "judge each by its task's readings.md (\"right\": true or false, and why), then `grade`. The arm is left out of that file on purpose."]
    settled = [v for v in said.values() if v is not None]
    if settled:
        lines += ["", f"Replies settled by a reader: {sum(settled)} right, {len(settled) - sum(settled)} wrong."]
    moved = [t for t in NEW + OLD if grader_digest(t) != pin["graders"][t]]
    if moved:
        lines += ["", f"The graders of {', '.join(moved)} changed since the first start; every run was graded with the new ones. The results must say why."]
    versions = sorted({init_event(folder(out, r)).get("claude_code_version") or "unknown" for r in rows})
    if len(versions) > 1:
        lines += ["", f"CLI versions met: {', '.join(versions)}."]
    if rows:
        if mode == "pilot":
            lines += section(out, "The new tasks", NEW, rows, read, False, runs)
        else:
            lines += section(out, "The new tasks (21 to 23): the verdict", NEW, rows, read, True, runs, pinned_gaps(pin["sheets"]))
            lines += section(out, "Tasks 19 and 20: beside it, never pooled in", OLD, rows, read, False, runs)
            lines += ["", "Wave 2 on the same two tasks (18 runs, sheets 873d96b): sheets 5/201, python 11/201, skill-lo 7/201; verdict fail."]
    if mode != "pilot" and complete:
        names = sorted("/".join(r) for r in runs)
        lines += ["", "## Spot-check, read before the results are used", ""] + [f"- {n}" for n in random.Random(SPOT_SEED).sample(names, min(SPOT_N, len(names)))]
    whole = ["/".join(r) for r, x in rows.items() if x["whole"]]
    errors = ["/".join(r) for r, x in rows.items() if x["error"]]
    lines += ["", "## Every failed item", "", f"No workbook to grade (every item counted): {', '.join(whole) or 'none'}. Ended by time, budget or an error: {', '.join(errors) or 'none'}.", ""]
    for r, x in sorted(rows.items()):
        if x["failed"]:
            lines += [f"- {'/'.join(r)}: " + ("no workbook to grade" if x["whole"] else "; ".join(f"**{i}**: {x['details'][i]}" for i in x["failed"]))]
    lines += ["", "causes.json beside this file takes the cause of each failed item and whether the run was silent, as read; `grade` puts them in the tables."]
    with open(os.path.join(out, "report.md"), "w") as f:
        f.write("\n".join(lines) + "\n")
    with open(os.path.join(out, "results.json"), "w") as f:
        json.dump({"/".join(r): x for r, x in sorted(rows.items())}, f, indent=1, ensure_ascii=False)
    print("\n".join(lines[:lines.index("## Every failed item")]))
    print(f"\n{out}/report.md")
    return complete and not to_read


# ---- the dry run's agent
STAND_IN = '''#!/usr/bin/env python3
# Stands in for `claude -p` in a dry run: does the task with one of its known
# solutions and prints the CLI's events. Once, it says the plan's limit is hit.
import json, os, re, subprocess, sys
if "--version" in sys.argv:
    sys.exit(print("stand-in agent (no model)"))
tasks, state, sheets = %r, %r, %r
work = os.getcwd()
rnd, task, arm = work.split(os.sep)[-4:-1]
say = lambda **e: print(json.dumps(e))
say(type="system", subtype="init", apiKeySource="none", claude_code_version="stand-in", model="none")
limit = os.path.join(state, "limit-shown")
if (rnd, task, arm) == ("r01", "22-cost-plan", "python") and not os.path.exists(limit):
    open(limit, "w").close()
    say(type="result", is_error=True, num_turns=3, total_cost_usd=0.01, result="You've hit your session limit \\u00b7 resets 3pm", usage={})
    sys.exit(1)
kind = "right"
if arm == "python" and rnd == "r01":
    kind = "wrong"
if arm == "sheets" and os.path.exists(os.path.join(tasks, task, "solutions", "sheets.py")):
    kind = "sheets"
p = subprocess.run(["uv", "run", "-q", "--with", "openpyxl", "--with", "xlsxwriter", "python", "-W", "ignore", os.path.join(tasks, task, "solutions", kind + ".py"), work],
                   capture_output=True, text=True, env=dict(os.environ, SHEETS_BIN=sheets), stdin=subprocess.DEVNULL)
say(type="result", is_error=p.returncode != 0, num_turns=5, total_cost_usd=0.01, result=p.stdout or p.stderr[-500:], usage={"output_tokens": 100})
'''


def stand_in(out):
    d = os.path.join(out, "stand-in")
    os.makedirs(d, exist_ok=True)
    with open(os.path.join(d, "claude"), "w") as f:
        f.write(STAND_IN % (run.TASKS, d, os.path.join(out, "bin", "sheets")))
    os.chmod(os.path.join(d, "claude"), 0o755)
    os.environ["PATH"] = d + os.pathsep + os.environ["PATH"]


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("action", choices=["dry-run", "pilot", "run", "grade"])
    ap.add_argument("out")
    ap.add_argument("--jobs", type=int, default=6, help="agents at once (default 6)")
    ap.add_argument("--ceiling", type=float, default=CEILING, help=f"API-equivalent USD after which no agent starts (default {CEILING:.0f})")
    a = ap.parse_args()
    mode = {"dry-run": "dry", "pilot": "pilot"}.get(a.action, "counted")
    out = os.path.join(os.path.abspath(a.out), mode)
    if a.action == "grade" and not os.path.exists(os.path.join(out, "pin.json")):
        sys.exit(f"nothing to grade in {out}")
    runs, stopped, held = plan(mode), None, alone(out)
    if a.action != "grade":
        if mode == "dry":
            stand_in(out)
        bindir = start(out, mode)
        stopped = agents(out, bindir, runs, a.jobs, a.ceiling)
        if mode == "dry" and stopped and stopped != INTERRUPTED:  # what a person would do next
            print(f"stopped as it should: {stopped}\nresuming, as the same command would", file=sys.stderr)
            stopped = agents(out, start(out, mode), runs, a.jobs, a.ceiling)
    if stopped == INTERRUPTED:
        sys.exit("stopped; the same command goes on, `grade` grades what there is")
    ok = report(out, mode, runs, grade_all(out, runs), stopped)
    sys.exit(0 if ok else 3)


if __name__ == "__main__":
    main()

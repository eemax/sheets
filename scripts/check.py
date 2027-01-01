"""Run Go's package queue one mode at a time. See docs/checks.md."""

from collections import defaultdict
from datetime import datetime
import fcntl
import json
import os
from pathlib import Path
import re
import signal
import subprocess
import sys
import tempfile
import time


# Time, memory, or a real deadline in the test. One package at a time.
TIMED = {
    ".": """
        TestHistoryMemory TestTimeIsOfWhoAsks TestEndedKeepsResults
        TestWhyAtOnce TestWithinAtOnce TestLeftOutStaysOut
        TestSettleLeavesOutForGood TestTypedBesideArraysIsQuick""",
    "./cmd/sheets": "TestDamagedFiles TestNoEditIsLost TestBusy TestScriptDeadline",
    "./internal/cli": """
        TestAgainstCausesWholeGrid TestAgainstCausesWholeGridSort
        TestAgainstCausesAddedRunsFast TestAgainstCausesSortRunsFast
        TestCheckAgainstLarge TestLostFeaturesMany TestChangeLarge
        TestGrowthOfCommands TestGrowthOfBatchLines TestGrowthOfBatchFormulas
        TestBatchCalculationTime TestGrowthOfCSVImports
        TestGrowthOfCheckAgainstSort TestGrowthOfChartAdds TestGrowthOfBatchInserts
        TestGrowthOfRemovingDuplicates TestScriptNativeTimeout TestGrowthOfWideWrites
        TestGrowthWithNotes TestGrowthOfRuleReport TestGrowthCarryingRows TestBatchCostsItsParts""",
    "./internal/engine": "TestLongTexts TestRunawaysStop TestRunawaysTogether TestCostsAreCounted",
    "./internal/fuzz": "TestFuzz TestEditsDeterministic TestHangIsAFinding TestSlowEditIsNoHang",
    "./internal/grid": "TestFoldedAwayOfManyGroups",
    "./internal/query": "TestQueryEnds",
    "./internal/render": "TestRenderHostileCharts",
    "./internal/xlsx": """
        TestGroupManyLines TestSightLarge TestPaintStripes TestReadsAreListed
        TestFormatSparseSheet TestWarming""",
}

# Repeat the readers and edits that divide their work on a single processor.
PIECES = """
    TestBegin.* TestParted TestAtOnce TestSharedAtOnce TestRowsKeptOnOneProcessor
    TestWorkbookInParts TestAgainstPlain TestReadInPieces TestReadPiecesUneven
    TestLooksRead TestReadUncut TestSightBesideCells TestBrokenRowsInPieces
    TestListsAsPlainly TestInParts"""

# The command scripts pass the setting through to another process. StreamFrom
# is the one production reader, and the guard holds both spellings to zero.
STREAM = "TestScripts TestStreamingByDefault TestWholeAtOnce"


def match(names):
    return "^(" + "|".join(names.split()) + ")$"


def stamp(event):
    # Go writes RFC3339 with a variable number of decimal places.
    s = event["Time"].replace("Z", "+00:00")
    s = re.sub(r"\.(\d+)", lambda m: "." + m[1][:6].ljust(6, "0"), s)
    return datetime.fromisoformat(s).timestamp()


def summarize(label, events, slow, expect=()):
    missing = set(expect)
    output, started, active = defaultdict(list), {}, defaultdict(float)
    failed, passed = set(), 0
    for line in events:
        try:
            e = json.loads(line)
        except ValueError:
            print(line.decode(errors="replace"), end="")
            continue
        pkg, test, action = e.get("Package"), e.get("Test"), e["Action"]
        key = pkg, test
        if action == "build-output":
            print(e["Output"], end="")
        elif action == "output":
            if e["Output"].startswith("-test.shuffle "):
                print(pkg, e["Output"], end="")
            else:
                output[key].append(e["Output"])
        elif test and "/" not in test and action in ("run", "cont", "pause"):
            missing.discard(test)
            # Go's Elapsed leaves out time spent waiting for parallel children.
            # Include it, but not the parent's own wait for a parallel slot.
            if action == "pause":
                active[key] += stamp(e) - started.pop(key)
            else:
                started[key] = stamp(e)
        elif action in ("pass", "skip", "fail"):
            lines = output.pop(key, [])
            if test:
                if key in started:
                    slow.append((active.pop(key, 0) + stamp(e) - started.pop(key), label, pkg, test))
                if action == "pass":
                    passed += 1
                elif action == "fail":
                    failed.add(key)
                    print("".join(lines), end="")
            elif action == "fail" and not any(p == pkg for p, _ in failed):
                # A panic, timeout or build failure outside a finished test.
                for k in list(output):
                    if k[0] == pkg:
                        print("".join(output.pop(k)[-200:]), end="")
                print("".join(lines), end="")
                failed.add((pkg, "(the package)"))
            else:
                print("".join(l for l in lines if l.startswith(("ok", "FAIL", "?")))
                      or f"{action} {pkg}\n", end="", flush=True)
    for name in missing:
        failed.add(("missing", name))
    for pkg, name in sorted(failed):
        print(f"FAILED {label} {pkg} {name}")
    return passed, len(failed)


# Run the most expensive sweeps as separate test binaries. Each of these
# packages gets jobs for everything else, including future tests.
SWEEPS = {
    "./internal/cli": [
        "TestThinAsFile",
        "TestFinishSafe TestEveryCommandSaysWhatIsOutOfSight",
        "TestColourStaysOnItsBar",
        "TestExcelEdits TestLinesOfABatch",
        "TestEverySaveOpens TestStylesLeftOutOfEveryCommand TestRecordsGoWithTheirRules TestThinChains",
        "TestFollowPlaces TestFollowPlacesRespelled TestFollowPlacesBareTags "
        "TestFollowAsExcel TestFollowNothingMoved TestFollowRarePlaces",
        "TestEveryEditReportsMissingUndo TestCalcChainExcelsBooks TestScriptNoArguments",
        "TestSharedEditorAsSeparate TestBatchInsertsAsSeparate TestChartRunAsSeparate",
    ],
    ".": [
        "TestHistories",
        "TestLinesAsOne TestTyped TestAgainEither",
        "TestWithinEndsAll TestFaultsAreErrors TestAtOnce TestJudgeEvery",
    ],
    "./internal/xlsx": [
        "TestFilterMatchesFull TestSortMatchesFull",
        "TestBringEverySheet",
        "TestThinAsks",
    ],
    "./cmd/sheets": [
        "TestScriptsBothEditors",
        "TestScriptsHeld",
    ],
}


def ordinary(packages):
    jobs, rest = [], []
    for pkg, sweeps in SWEEPS.items():
        without = " ".join([TIMED[pkg], *sweeps])
        # Even without the named sweeps, these packages can time out
        # under the detector on a busy machine. Partition by top-level
        # name and leave the complement (including examples) in the
        # original job. A subtest always stays with its parent.
        if pkg in ("./internal/cli", "./internal/xlsx"):
            for group in ("Test[A-E].*", "Test[F-P].*"):
                jobs.append((["-run", match(group), "-skip", match(without), pkg], []))
                without += " " + group
        jobs.append((["-skip", match(without), pkg], []))
    for pkg, sweeps in SWEEPS.items():
        for names in sweeps:
            jobs.append((["-run", match(names), pkg], names.split()))
    for pkg in packages:
        if pkg in SWEEPS:
            continue
        if pkg in TIMED:
            jobs.append((["-skip", match(TIMED[pkg]), pkg], []))
        else:
            rest.append(pkg)
    if rest:
        jobs.append((rest, []))
    # The command scripts run hundreds of child processes, especially slow
    # under the detector. Start them alongside the longest workbook tests.
    jobs.sort(key=lambda job: job[0][-1] != "./cmd/sheets" and "TestAtOnce" not in job[1])
    return jobs


def whole_sweeps(jobs):
    # In the complete detector run these workbook sweeps can exceed the
    # package timeout. Use complementary file selectors at the workbook
    # level. Go still runs every subtest within each selected workbook.
    by_file = {"TestThinAsFile": (".*/", "a-c"), "TestHistories": ("books/", "a-c"),
               "TestBringEverySheet": ("", "a-m"),
               "TestScriptsBothEditors": ("", "f")}  # full, and streaming
    for args, tests in jobs:
        if len(tests) == 1 and tests[0] in by_file:
            prefix, letters = by_file[tests[0]]
            for invert in ("", "^"):
                yield ["-run", f"^{tests[0]}$/{prefix}^[{invert}{letters}]", args[-1]], tests
        else:
            yield args, tests


def rotation_dir(owner):
    # For portal check --at, ask the checkout the archive represents.
    try:
        common = subprocess.check_output(
            ["git", "-C", owner, "rev-parse", "--git-common-dir"],
            text=True, stderr=subprocess.DEVNULL)
    except (FileNotFoundError, subprocess.CalledProcessError):
        store = os.environ.get("PORTAL_CHECK_STORE")
        return Path(store) / "sheets-race" if store else Path(".sheets-race")
    return owner / common.rstrip("\n") / "sheets-race"


def reserve():
    # Hold the directory's mutex only while assigning work. Each outstanding
    # seed has its own lock until the runner exits. Even SIGKILL frees the
    # lock and leaves the ticket for the same checkout to retry.
    owner = Path(os.environ.get("PORTAL_CHECK_OWNER") or ".").resolve()
    directory = rotation_dir(owner)
    directory.mkdir(exist_ok=True)
    with (directory / "lock").open("a") as mutex:
        fcntl.flock(mutex, fcntl.LOCK_EX)
        cursor = directory / "next"
        new = int(cursor.read_text()) if cursor.exists() else 0
        mine, orphaned = [], []
        for pending in directory.iterdir():
            if not pending.name.isdecimal():
                continue
            seed = int(pending.name)
            who = pending.read_bytes()
            if who == os.fsencode(owner):
                mine.append(seed)
            elif not who or not os.path.exists(who):  # old empty ticket or removed checkout
                orphaned.append(seed)
        for seed in sorted(mine) + sorted(orphaned):
            ticket = (directory / str(seed)).open("r+b")
            try:
                fcntl.flock(ticket, fcntl.LOCK_EX | fcntl.LOCK_NB)
            except BlockingIOError:
                ticket.close()
                continue
            break
        else:
            # A runner can die after creating its ticket but before advancing
            # next. Never reuse that seed while its ticket exists.
            seed = new
            while (directory / str(seed)).exists():
                seed += 1
            ticket = (directory / str(seed)).open("x+b")
            fcntl.flock(ticket, fcntl.LOCK_EX)
        if seed not in mine:
            ticket.write(os.fsencode(owner))
            ticket.truncate()
            ticket.flush()
        if seed >= new:
            tmp = directory / "next.tmp"
            tmp.write_text(str(seed + 1))
            tmp.replace(cursor)
        return ticket


def main(mode):
    if mode != "full":
        return run(mode, None)
    given = os.environ.get("SHEETS_RACE_SEED")
    if given:
        if not given.isascii() or not given.isdigit() or int(given) > sys.maxsize:
            sys.exit("SHEETS_RACE_SEED must be a nonnegative integer")
        return run(mode, given)
    with reserve() as ticket:
        pending = Path(ticket.name)
        result = run(mode, pending.name)
        if result == 0:
            # Serialize removal with enumeration so nobody can open a
            # stale ticket between listing the directory and taking its lock.
            with (pending.parent / "lock").open("a") as mutex:
                fcntl.flock(mutex, fcntl.LOCK_EX)
                pending.unlink()
        return result


def run(mode, seed):
    start = time.monotonic()
    cores = int(os.environ.get("PORTAL_TEST_CORES") or os.environ.get("GOMAXPROCS")
                or max(2, (os.cpu_count() or 1)//4))
    slow, total, ok = [], 0, True
    flags = ["-count=1", "-timeout=30m"] if mode != "fast" else []
    env = dict(os.environ, GOMAXPROCS=str(cores))
    env.pop("SHEETS_RACE_SEED", None)
    env.pop("SHEETS_WHOLE_RACE", None)
    if seed is not None:
        print(f"Race sample (replay with SHEETS_RACE_SEED={seed} scripts/check.sh full)", flush=True)
    subprocess.run(["go", "vet", "./..."], check=True, env=env)
    dirs = subprocess.check_output(["go", "list", "-f", "{{.Dir}}", "./..."], text=True, env=env)
    packages = [os.path.relpath(d) for d in dirs.splitlines()]
    jobs = ordinary(["./" + p if p != "." else p for p in packages])

    def stage(label, jobs, workers=1, procs=cores):
        nonlocal total, ok
        print(f"== {label} ({workers} slots, GOMAXPROCS={procs})", flush=True)
        child = dict(env, GOMAXPROCS=str(procs))
        if label == "stream":
            child["SHEETS_STREAM"] = "always"
        cmd = ["go", "test", "-json", "-p", "1", *flags]
        if label.startswith("race"):
            cmd.append("-race")
            if seed is not None:
                child["SHEETS_RACE_SEED"] = seed
            else:
                child["SHEETS_WHOLE_RACE"] = "1"
        # Never let a full output pipe hold up another package. Read each
        # job's events together, including diagnostics on a nonzero exit.
        queue, live = list(jobs), {}
        passed, failed = 0, 0
        try:
            while queue or live:
                while queue and len(live) < workers:
                    args, expect = queue.pop(0)
                    log = tempfile.TemporaryFile()
                    p = subprocess.Popen(cmd + args, env=child, stdout=log, start_new_session=True)
                    live[p] = log, expect
                done = next((p for p in live if p.poll() is not None), None)
                if done is None:
                    time.sleep(0.1)
                    continue
                log, expect = live.pop(done)
                with log:
                    log.seek(0)
                    n, failures = summarize(label, log, slow, expect)
                passed += n
                failed += failures or int(done.returncode != 0)
        finally:
            for p, (log, _) in live.items():
                if p.poll() is None:
                    os.killpg(p.pid, signal.SIGTERM)
                log.close()
        total += passed
        ok = ok and failed == 0
        print(f"{label}: {passed} passed, {failed} failed", flush=True)

    # One job per available core. A job gets a second thread for work
    # inside the package, including tests that exercise concurrent edits.
    if mode != "race":
        stage("plain", jobs, cores, min(cores, 2))
        pieces = [(["-run", match(PIECES), p], []) for p in
                  (".", "./internal/xlsx", "./internal/filter", "./internal/delim")]
        stage("one-processor", pieces, min(cores, len(pieces)), 1)
    if mode == "full":
        stream = ["-run", match(STREAM), "./cmd/...", "./internal/xlsx", "./internal/cli"]
        stage("stream", [(stream, STREAM.split())])
    if mode != "fast":
        stage("race", whole_sweeps(jobs) if mode == "race" else jobs, cores, min(cores, 2))
    limits = " ".join(TIMED.values())
    timed = [(["-run", match(limits), *TIMED], limits.split())]
    if mode != "race":
        stage("plain-timed", timed)
    if mode != "fast":
        stage("race-timed", timed)

    print("Slowest tests including their subtests")
    for seconds, label, pkg, test in sorted(slow, reverse=True)[:10]:
        print(f"  {seconds:7.2f}s  {label}  {pkg}  {test}")
    print(f"check {mode} took {time.monotonic()-start:.1f}s")
    print(f"check: {total} tests passed" if ok else "check: failures above")
    return 0 if ok else 1


if __name__ == "__main__":
    signal.signal(signal.SIGTERM, lambda *_: sys.exit(143))
    sys.exit(main(sys.argv[1]))

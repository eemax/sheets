"""Run Go's package queue one mode at a time. See docs/checks.md."""

from collections import defaultdict
from datetime import datetime
import json
import os
import re
import signal
import subprocess
import sys
import time


# Time, memory, or a real deadline in the test. One package at a time.
TIMED = {
    ".": """
        TestHistoryMemory TestTimeIsOfWhoAsks TestEndedKeepsResults
        TestWhyAtOnce TestWithinAtOnce TestLeftOutStaysOut
        TestSettleLeavesOutForGood TestTypedBesideArraysIsQuick""",
    "./cmd/sheets": "TestDamagedFiles TestNoEditIsLost TestBusy",
    "./internal/cli": """
        TestAgainstCausesWholeGrid TestAgainstCausesWholeGridSort
        TestAgainstCausesAddedRunsFast TestAgainstCausesSortRunsFast
        TestCheckAgainstLarge TestLostFeaturesMany TestChangeLarge
        TestGrowthOfCommands TestGrowthOfBatchLines TestGrowthOfCSVImports
        TestGrowthWithNotes TestBatchCostsItsParts""",
    "./internal/engine": "TestLongTexts TestRunawaysStop TestRunawaysTogether TestCostsAreCounted",
    "./internal/fuzz": "TestFuzz TestEditsDeterministic TestHangIsAFinding TestSlowEditIsNoHang",
    "./internal/grid": "TestFoldedAwayOfManyGroups",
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
                      or f"{action} {pkg}\n", end="")
    for name in missing:
        failed.add(("missing", name))
    for pkg, name in sorted(failed):
        print(f"FAILED {label} {pkg} {name}")
    print(f"{label}: {passed} passed, {len(failed)} failed", flush=True)
    return passed, not failed


def main(mode):
    start = time.monotonic()
    cores = int(os.environ.get("PORTAL_TEST_CORES") or os.environ.get("GOMAXPROCS")
                or max(2, (os.cpu_count() or 1)//4))
    # Many tests use just one thread. Divide the request across
    # packages, keeping at least two threads for concurrent code.
    jobs = (cores + 1) // 2
    slow, total, ok = [], 0, True
    flags = ["-count=1", "-timeout=30m"] if mode == "full" else []

    def stage(label, *args, procs=cores, packages=1, stream=False, expect=()):
        nonlocal total, ok
        env = dict(os.environ, GOMAXPROCS=str(procs))
        if stream:
            env["SHEETS_STREAM"] = "always"
        cmd = ["go", "test", "-json", "-p", str(packages), *flags, *args]
        print(f"== {label} ({packages} packages, {procs} processors each)", flush=True)
        with subprocess.Popen(cmd, env=env, stdout=subprocess.PIPE, start_new_session=True) as p:
            try:
                n, good = summarize(label, p.stdout, slow, expect)
                total += n
                ok = p.wait() == 0 and good and ok
            except BaseException:
                os.killpg(p.pid, signal.SIGTERM)
                raise

    subprocess.run(["go", "vet", "./..."], check=True, env=dict(os.environ, GOMAXPROCS=str(cores)))
    limits = " ".join(TIMED.values())
    timed = match(limits)
    # Start long packages first. Go deduplicates the packages matched again by ./...
    def ordinary(label, *args):
        stage(label, *args, "-skip", timed, "./internal/cli", ".", "./internal/xlsx", "./...",
              packages=jobs, procs=min(cores, 2))

    ordinary("plain")
    stage("one-processor", "-run", match(PIECES), ".", "./internal/xlsx",
          "./internal/filter", "./internal/delim", procs=1, packages=min(cores, 4))
    if mode == "full":
        stage("stream", "-run", match(STREAM), "./cmd/...", "./internal/xlsx", "./internal/cli",
              stream=True, expect=STREAM.split())
        ordinary("race", "-race")
    stage("plain-timed", "-run", timed, *TIMED, expect=limits.split())
    if mode == "full":
        stage("race-timed", "-race", "-run", timed, *TIMED, expect=limits.split())

    print("Slowest tests including their subtests")
    for seconds, label, pkg, test in sorted(slow, reverse=True)[:10]:
        print(f"  {seconds:7.2f}s  {label}  {pkg}  {test}")
    print(f"check {mode} took {time.monotonic()-start:.1f}s")
    print(f"check: {total} tests passed" if ok else "check: failures above")
    return 0 if ok else 1


if __name__ == "__main__":
    signal.signal(signal.SIGTERM, lambda *_: sys.exit(143))
    sys.exit(main(sys.argv[1]))

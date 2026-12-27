#!/bin/bash
# sheets' checks for `portal check` (.portal-checks.yaml): `scripts/check.sh fast|full`.
# The last line is the total that `count:` reads: tests passed, subtests included, summed over
# every `go test` the mode runs.
set -euo pipefail
cd "$(dirname "$0")/.."
mode=${1:-full}

stream_pkgs="./cmd/... ./internal/xlsx/... ./internal/cli/..."

# The tests that hold a limit of time or memory. `full` runs them after the
# rest, one stage and one package at a time: beside three other stages they
# measure the machine, not sheets, and one of them over its limit costs the
# whole check. Every one still runs in every stage it belongs to. A new test
# with a limit is added here; a name no package has does no harm.
timed="TestAgainstCausesWholeGrid|TestAgainstCausesWholeGridSort|TestAgainstCausesAddedRunsFast|TestAgainstCausesSortRunsFast"
timed="$timed|TestCheckAgainstLarge|TestLostFeaturesMany|TestChangeLarge"
timed="$timed|TestGroupManyLines|TestTypedAsExcel|TestLongTexts|TestFoldedAwayOfManyGroups"
timed="$timed|TestSightLarge|TestPaintStripes|TestDamagedFiles|TestFuzz|TestEditsDeterministic|TestHangIsAFinding|TestSlowEditIsNoHang"
timed="$timed|TestRunawaysStop|TestRunawaysTogether|TestCostsAreCounted"
timed="$timed|TestTypedNamesAndTables|TestFormatSparseSheet|TestWhyAtOnce|TestWarming|TestWithinAtOnce|TestLeftOutStaysOut|TestSettleLeavesOutForGood|TestTypedBesideArraysIsQuick|TestGrowthOfCommands|TestGrowthOfBatchLines|TestGrowthOfCSVImports|TestGrowthWithNotes|TestBatchCostsItsParts" # 5 s for the work beside to end
timed="$timed|TestGrowthOfWideWrites"
timed="^($timed)\$"

# The tests of what is done in pieces, side by side: they run once more on one processor
# (a small container), where work beside is done in turn and a large sheet once lost
# rows. A new test over pieces is added here.
pieces="TestBegin.*|TestParted|TestAtOnce|TestSharedAtOnce|TestRowsKeptOnOneProcessor|TestWorkbookInParts|TestAgainstPlain"
pieces="$pieces|TestReadInPieces|TestReadPiecesUneven|TestLooksRead|TestReadUncut|TestSightBesideCells|TestBrokenRowsInPieces"
pieces="^($pieces|TestListsAsPlainly|TestInParts)\$"
# start_one <go test args…>: that stage. Only the tests have one processor, not go's own work.
start_one() { start one-processor -exec "env GOMAXPROCS=1" -run "$pieces" "$@" . ./internal/xlsx ./internal/filter ./internal/delim; }

# -json for an exact count; the summary prints each package's line and a failing test's output.
summarize() {
  python3 -I -c '
import json, sys
label = sys.argv[1]
out, passed, failed = {}, 0, []
for line in sys.stdin:
    try:
        e = json.loads(line)
    except ValueError:
        print(line, end="")  # build errors arrive as plain text
        continue
    key = (e.get("Package"), e.get("Test"))
    a = e.get("Action")
    if a == "output":
        out.setdefault(key, []).append(e.get("Output", ""))
    elif a in ("pass", "fail", "skip"):
        if e.get("Test"):
            if a == "pass":
                passed += 1
            elif a == "fail":
                failed.append(key)
                sys.stdout.write("".join(out.get(key, [])))
            out.pop(key, None)
        else:
            text = out.pop(key, [])
            summary = [l for l in text if l.startswith(("ok", "FAIL", "?", "---"))]
            if a == "fail" and not any(k[0] == key[0] for k in failed):
                # a package failing outside a test (a panic, a build, its time limit)
                for k in [k for k in out if k[0] == key[0]]:
                    sys.stdout.write("".join(out.pop(k)[-200:]))
                sys.stdout.write("".join(text))
                failed.append((key[0], "(the package)"))
            else:
                sys.stdout.write("".join(summary) or f"{a} {key[0]}\n")
for k in failed:
    print(f"FAILED {label} {k[0]} {k[1]}")
print(f"{label}: {passed} passed, {len(failed)} failed")
sys.exit(1 if failed else 0)
' "$1"
}

total=0
rc=0
work=$(mktemp -d)
pids=()
labels=()
# A stage still running when this ends (an interrupt, a timeout) is stopped.
stop() {
  local p
  for p in "${pids[@]:-}"; do
    # (set -e is on here: a stage that has ended is no error)
    if [ -n "$p" ]; then
      pkill -P "$p" 2>/dev/null || true
      kill "$p" 2>/dev/null || true
    fi
  done
  rm -rf "$work"
}
trap stop EXIT
trap 'exit 130' INT TERM
# start <label> <go test args…>: one go test in the background, its output kept
# for show, in the order the stages were started. The stages share no state
# (go's build cache takes concurrent builds, each test works in temp dirs), and
# the longest of them, not their sum, is the wall time: check full took 125 to
# 137 s with the stages one after the other (57 s plain, 4 s stream, 66 s
# -race), the 110 s bar's reason (fuzzer-long's audit, f3.3).
start() {
  local label=$1; shift
  room
  echo "== $label: go test $*"
  (
    set +e
    go test -json "$@" | summarize "$label" > "$work/$label.out"
    # Of go test and of the summary: one that fails without a failing test counts too.
    echo $((PIPESTATUS[0] | PIPESTATUS[1])) > "$work/$label.rc"
  ) &
  pids+=($!)
  labels+=("$label")
}
# room: with SHEETS_CHECK_STAGES=n, no more than n stages run at a time (all, by default). On a
# machine shared with other work: SHEETS_CHECK_STAGES=1 GOMAXPROCS=3 GOFLAGS=-p=1 keeps to 3 cores.
room() {
  [ -n "${SHEETS_CHECK_STAGES:-}" ] || return 0
  while [ "$(jobs -pr | wc -l)" -ge "$SHEETS_CHECK_STAGES" ]; do sleep 1; done
}
# show: wait for the stages, print each one's output in the order started, and
# count its tests.
show() {
  local i label n
  for i in "${!pids[@]}"; do
    label=${labels[$i]}
    wait "${pids[$i]}" || true
    cat "$work/$label.out"
    n=$(tail -1 "$work/$label.out" | sed -n 's/^.*: \([0-9]*\) passed.*/\1/p')
    total=$((total + ${n:-0}))
    [ "$(cat "$work/$label.rc")" = "0" ] || rc=1
  done
  pids=()
  labels=()
}

case $mode in
  fast)    # go's own test cache stays on: a working loop reruns only what changed
    go vet ./...
    start plain ./...
    start_one
    show
    ;;
  full)    # AGENTS.md's checks before calling work done, on every package
    go vet ./...
    start plain -skip "$timed" -count=1 -timeout 30m ./...
    start_one -count=1 -timeout 30m
    SHEETS_STREAM=always start stream -skip "$timed" -count=1 -timeout 30m $stream_pkgs
    # internal/cli is the longest under -race and goes test by test: in three
    # parts of about the same length (TestFinish… and TestFollow…; TestExcelEdits,
    # TestEverySaveOpens, TestStylesLeftOut… and TestRecords…), the last all that the
    # others are not. On a busy machine each takes four times as long, and has 30 minutes.
    first='^TestF' second='^Test[ERS]'
    # The package at the root goes one by one too, 17 minutes alone: in two halves.
    half='^Test[A-H]'
    start race -race -skip "$timed" -count=1 -timeout 30m $(go list ./... | grep -v -e '/internal/cli$' -e '/sheets$') ./cmd/sheets
    start race-root-1 -race -run "$half" -skip "$timed" -count=1 -timeout 30m .
    start race-root-2 -race -skip "$half|$timed" -count=1 -timeout 30m .
    start race-cli-1 -race -run "$first" -skip "$timed" -count=1 -timeout 30m ./internal/cli
    start race-cli-2 -race -run "$second" -skip "$timed" -count=1 -timeout 30m ./internal/cli
    start race-cli-3 -race -skip "$first|$second|$timed" -count=1 -timeout 30m ./internal/cli
    show
    # Those with a limit, on their own (see timed).
    start plain-timed -p 1 -run "$timed" -count=1 -timeout 30m ./...
    show
    SHEETS_STREAM=always start stream-timed -p 1 -run "$timed" -count=1 -timeout 30m $stream_pkgs
    show
    start race-timed -race -p 1 -run "$timed" -count=1 -timeout 30m ./...
    show
    ;;
  *) echo "usage: scripts/check.sh fast|full" >&2; exit 2 ;;
esac

if [ "$rc" -eq 0 ]; then
  echo "check: $total tests passed"
else
  echo "check: failures above"
fi
exit $rc

#!/bin/bash
# faults.sh [SEED]: a panic in any function, in the middle of edits of a held workbook.
# Something has to say so where it changed anything, the workbook held has to be as it
# was, and the same edit made again has to give what it always does. In a copy of the
# code, which goes afterwards; about a minute, on two processors (SECS=300 for longer).
set -euo pipefail
cd "$(dirname "$0")/.."
seed=${1:-1}
tmp=$(mktemp -d); trap 'rm -rf "$tmp"' EXIT
git ls-files -z --cached --others --exclude-standard -- '*.go' '*.md' go.mod go.sum internal skills | grep -zv '/testdata/' | sort -zu |
  xargs -0 tar cf - 2>/dev/null | tar xf - -C "$tmp"
go build -o "$tmp/put" ./scripts/faults
cp scripts/faults/anywhere_test.go.txt "$tmp/anywhere.txt"
cd "$tmp"
rm -f ./*_test.go; mv anywhere.txt anywhere_test.go
./put . internal/xlsx internal/cli internal/grid internal/formula internal/engine internal/filter internal/series internal/delim internal/book
go test -c -vet=off -o faults.test .
export GOMAXPROCS=${GOMAXPROCS:-1}
one() { BOOK=$1 ROWS=$2 SEED=$3 ./faults.test -test.v -test.run TestFaultAnywhere -test.timeout 2h > "out.$1.$2" 2>&1; }
pids=()
one B.xlsx 40 "$seed" & pids+=($!)
one B.xlsx 2500 "$((seed + 1))" & pids+=($!)
one B.csv 40 "$((seed + 2))" & pids+=($!)
bad=0; for p in "${pids[@]}"; do wait "$p" || bad=1; done
for f in out.*; do
  if grep -qE '^(panic|fatal)' "$f"; then grep -A40 -E '^(panic|fatal)' "$f"; fi
  grep -E '^ |^---' "$f" | head -40
done
exit $bad

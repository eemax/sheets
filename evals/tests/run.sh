#!/bin/bash
# The eval code's own tests. `evals/tests/run.sh` runs every file, a few at
# once (JOBS, default 3: they drive LibreOffice, each with its own profile),
# and prints each one's output as it ends. `run.sh tasks -k rota` runs
# test_tasks.py alone with unittest's options.
set -euo pipefail
cd "$(dirname "$0")/.."
export PYTHONPATH=lib
py() { uv run -q --with openpyxl --with xlsxwriter python -W ignore "$@"; }
if [ $# -gt 0 ]; then
  name=$1; shift
  py -m unittest "tests/test_$name.py" "$@"
  exit
fi
py -m doctest run.py lib/evalkit.py
one() {
  echo "== $1: running, its output comes when it ends" >&2
  out=$(uv run -q --with openpyxl --with xlsxwriter python -W ignore -m unittest "$1" 2>&1) && rc=0 || rc=$?
  printf '== %s\n%s\n' "$1" "$out"
  exit $rc
}
export -f one
printf '%s\0' tests/test_*.py | xargs -0 -n 1 -P "${JOBS:-3}" bash -c 'one "$0"'
echo "eval tests: all passed"

#!/bin/bash
# The Excel oracle (docs/excel-oracle.md): scripts/oracle.sh ask book.xlsx
# Builds it first, then runs only it with the Graph app's secret, which
# comes from sec (scope ms-graph) and goes nowhere else.
set -euo pipefail
root=$(cd "$(dirname "$0")/.." && pwd)
bin=$(mktemp -d)
trap 'rm -rf "$bin"' EXIT
(cd "$root" && go build -o "$bin/oracle" ./scripts/oracle)
# Which tenant to ask: ids, kept out of this public repo.
env=${ORACLE_ENV:-$HOME/sheets-evals/excel/tenant.env}
if [ -f "$env" ]; then set -a; . "$env"; set +a; fi
case "${1:-}" in
  compare | desktop | product | book | follow-book | "") "$bin/oracle" "$@" ;; # no network: no secret
  try | record-edits | record-typed | record-follow) cd "$root" && "$bin/oracle" "$@" ;;
  loads)
    cd "$root"
    case " $* " in *" --web "*) sec run ms-graph -- "$bin/oracle" "$@" ;; *) "$bin/oracle" "$@" ;; esac ;;
  record)
    cd "$root"
    case " $* " in *" --from-raw "* | *" -from-raw "*) "$bin/oracle" "$@"; exit ;; esac # asks nothing: no secret
    sec run ms-graph -- "$bin/oracle" "$@" ;;
  *) sec run ms-graph -- "$bin/oracle" "$@" ;;
esac

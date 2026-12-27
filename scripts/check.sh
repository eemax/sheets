#!/bin/bash
# portal reads the final count, including subtests, across all stages.
set -eu
cd "$(dirname "$0")/.."
case ${1:-full} in
  fast|full) exec python3 -I scripts/check.py "${1:-full}" ;;
  *) echo "usage: scripts/check.sh fast|full" >&2; exit 2 ;;
esac

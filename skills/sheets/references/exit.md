# Exit status

0 on success. 1 on errors (a message goes to stderr, or `{"error": ...}`
with `--json`), when `fmt --check` finds changes, when `check` or `lint`
finds problems at `--fail-on` level, when `check --against` finds values
unexplained, features lost or cells it cannot compare, and when `diff --exit-code` finds
differences. 3 when the file was busy or another program changed it meanwhile:
nothing was saved, run the command again. On disks with file locking,
commands on one file wait up to a minute (`SHEETS_WAIT=300` for 300 seconds).

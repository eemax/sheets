# The Excel oracle

`scripts/oracle.sh` asks real Excel what a workbook's formulas give, and holds
sheets to its answers. What it found is in [excel-findings.md](excel-findings.md).
The tests never ask Excel: they read its recorded answers, so `portal check`
needs no network, no Excel and no secret.

## Refresh everything

Once a month's subscription is bought, about 20 minutes, nearly all waiting:

| | Command, from the repo's root | Takes | Graph calls |
|---|---|---|---|
| 1 | `scripts/oracle.sh plant` | 20 s | 27 |
| 2 | `scripts/oracle.sh check-cases` (only after changing the case lists) | 15 s | 52, more for each bad formula |
| 3 | `scripts/oracle.sh record` | 17 s | 34 |
| 4 | `scripts/oracle.sh record-edits` | 1.5 min | 0 |
| 5 | `go test ./scripts/oracle/... ./internal/engine ./internal/cli -run 'Excel\|Record\|Plant'` | 20 s | 0 |
| 6 | `scripts/excel-check.sh /tmp/pack && scripts/oracle.sh desktop --out <dir> /tmp/pack` | 3 min | 0 |
| 7 | `uv run --with openpyxl python evals/excel_pack.py <dir>` | 10 s | 0 |
| 8 | `scripts/oracle.sh fetch --out <dir> --match '*golden*.xlsx' ~/sheets-evals/data/ssb` | 10 min | 3,600 |
| 9 | `scripts/oracle.sh compare --in <dir>` | 1.5 min | 0 |
| 10 | `scripts/oracle.sh clean` | 2 s | 2 |

- **Step 1 first, always.** It plants a wrong value, a broken file and a missing
  prefix, and fails unless Excel gives each away.
- **Step 5 shows what changed.** A new difference is not in `known.txt`: explain
  it in the findings page, then list it. A line that no longer differs is to be
  removed. Commit the recorded files as they come (`git diff` shows what Excel
  now says otherwise); they carry a sum, and a test makes them again from the raw
  answers in `scripts/oracle/testdata/recorded`, so an edit by hand fails.
- **Keep raw output** in `~/sheets-evals/excel/`, where `record` puts its own.

## Setting up

- **For Graph (steps 1 to 3, 8, 10):** Microsoft 365 Business Standard, one
  user, one month, on the tenant it had before: the app `sheets-oracle` and its
  permission (Files.ReadWrite.All, application) stay with the tenant. If it was
  deleted: a new tenant, an app with that permission and admin consent, and its
  ids in the file below. A personal plan has no workbook API.
- **The secret** is in sec, scope `ms-graph`, as `MSGRAPH_CLIENT_SECRET`; an
  expired one is made again in Entra and put there. `oracle.sh` alone runs with
  it, and no command prints it.
- **The tenant's ids** are not secrets, but this repo is public:
  `~/sheets-evals/excel/tenant.env` holds `ORACLE_TENANT`, `ORACLE_CLIENT` and
  `ORACLE_USER` (whose OneDrive takes the uploads, in `sheets-oracle/oracle`).
  `ORACLE_ENV` names another file.
- **For desktop Excel (steps 3, 4, 6):** Excel for Mac, signed in, with no
  workbook open. macOS asks once whether the terminal may control it: allow it.

## The commands

- `ask <book.xlsx>`: one workbook, compared formula by formula.
- `fetch --out <dir> <files, folders>`: many, kept as JSON. It goes on where it
  stopped. `compare --in <dir>` then compares them as often as you like.
- `product`: the recorded cases through sheets' own files, not the engine alone.
- `desktop --out <dir> <files>`: does Excel open each without a repair, what it
  saves, and a PDF. A good and a broken file go first and last: were either
  judged wrongly, nothing it says counts.
- `book <out.xlsx>`: the lists' data sheet, to try a finding's formula on.

**A comparison is made twice:** with every stored result taken out, so that
sheets computes them all as `check --fix` would; then, for a difference, with
Excel's answers in every other cell, which tells a formula's own difference from
one that "follows" a cell it reads. Numbers agree at 15 significant digits, or
within 1 part in 10^12 ("close", counted apart); everything else exactly.

## Adding a case or an edit

- **A formula:** a line in `internal/engine/testdata/excel/cases/<family>.txt`
  (`=` plain, `~=` a dynamic array; its data is `data.txt`), then steps 2, 3, 5.
  Every function the engine registers needs a case, or a test fails.
- **An edit:** a file in `internal/cli/testdata/excel-edits/cases/`, the edit
  written as AppleScript (`excel:`) and as sheets' commands (`sheets:`), then
  `record-edits <name>`.

## Traps

- **One formula Excel cannot load spoils the whole case workbook** ("corrupt").
  `check-cases` finds it by halving.
- **Desktop Excel can open a file for minutes** (whole columns in array
  formulas). `desktop` gives up on it after 40 s and says blocked, while Excel
  goes on: wait until it is done, and close the workbook. Nothing else is asked
  meanwhile.
- **A file outside Excel's own container** makes macOS ask for access, which
  blocks every later call. The oracle copies files in and out.
- **AppleScript's `replace`** and `formula` use the old formula language: write
  `formula version using formula2` and `formula2` for dynamic arrays.
- **Names like T1 are cell addresses:** Excel calls a table so named corrupt.
- **Graph now and then hangs on an upload.** The client asks again after 25 s,
  and waits as long as `Retry-After` says when refused.

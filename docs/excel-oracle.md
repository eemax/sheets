# The Excel oracle

`scripts/oracle.sh` asks real Excel what a workbook's formulas give, and holds
sheets to its answers. What it found is in [excel-findings.md](excel-findings.md).
The tests never ask Excel: they read its recorded answers, so `portal check`
needs no network, no Excel and no secret.

## Refresh everything

Once a month's subscription is bought, about 20 minutes, and 15 more for eval C
(steps 11 to 13), nearly all waiting:

| | Command, from the repo's root | Takes | Graph calls |
|---|---|---|---|
| 1 | `scripts/oracle.sh plant` | 20 s | 27 |
| 2 | `scripts/oracle.sh check-cases` (only after changing the case lists) | 15 s | 52, more for each bad formula |
| 3 | `scripts/oracle.sh record` | 17 s | 34 |
| 4 | `scripts/oracle.sh record-edits` | 1.5 min | 0 |
| 4b | `scripts/oracle.sh record-typed` (`--new`: only the formulas not typed yet) | 15 min | 0 |
| 5 | `scripts/oracle.sh refusals` | 1.5 min | 123 |
| 6 | `go test ./scripts/oracle/... ./internal/engine ./internal/cli -run 'Excel\|Record\|Plant'` | 20 s | 0 |
| 7 | `scripts/excel-check.sh /tmp/pack && scripts/oracle.sh desktop --out <dir> /tmp/pack` | 3 min | 0 |
| 8 | `uv run --with openpyxl python evals/excel_pack.py <dir>` | 10 s | 0 |
| 9 | `scripts/oracle.sh fetch --out <dir> --match '*golden*.xlsx' ~/sheets-evals/data/ssb` | 10 min | 3,600 |
| 10 | `scripts/oracle.sh compare --in <dir>` | 1.5 min | 0 |
| 11 | `scripts/oracle.sh fetch --out <answers> --match workbook.xlsx ~/sheets-evals/wave2/c` | 7 min | 2,439 |
| 12 | `uv run --with openpyxl python evals/excel_grade.py ~/sheets-evals/wave2/c --data ~/sheets-evals/data/ssb/spreadsheetbench_verified_400 --answers <step 11's dir> --golden <step 9's dir>` | 1.5 to 3.5 min | 0 |
| 13 | `scripts/oracle.sh desktop --timeout 10m --out <dir> ~/sheets-evals/wave2/c/45896/python-hint/work/workbook.xlsx` | 7 min | 0 |
| 14 | `scripts/oracle.sh clean` | 2 s | 2 |

- **Step 1 first, always.** It plants a wrong value, a broken file and a missing
  prefix, and fails unless Excel gives each away.
- **Step 6 shows what changed.** A new difference is not in `known.txt`: explain
  it in the findings page, then list it. A line that no longer differs is to be
  removed. `ORACLE_KNOWN=<file>` with `go test` writes the whole list as it is now
  (its head says how). Commit the recorded files as they come (`git diff` shows what Excel
  now says otherwise); they carry a sum, and a test makes them again from the raw
  answers in `scripts/oracle/testdata/recorded`, so an edit by hand fails.
- **Steps 11 to 13 grade eval C again** (SpreadsheetBench, 270 workbooks). Step
  13 is the one the web never answers: Excel shows nothing for minutes, then its
  answers are to be compared with the golden file's by eye. Leave these out when
  only sheets changed: eval C's workbooks are kept, and so are Excel's answers.
- **The fixtures again, from the answers kept,** without a network or a secret:
  `scripts/oracle.sh record --from-raw`.
- **Keep raw output** in `~/sheets-evals/excel/`, where `record` puts its own.

## Setting up

- **For Graph (steps 1 to 3, 5, 9, 11, 12, 14):** Microsoft 365 Business Standard, one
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
- **For desktop Excel (steps 3 to 5, 7, 13):** Excel for Mac, signed in, with no
  workbook open. macOS asks once whether the terminal may control it: allow it.

## The commands

- `ask <book.xlsx>`: one workbook, compared formula by formula.
- `fetch --out <dir> <files, folders>`: many, kept as JSON. It goes on where it
  stopped. `compare --in <dir>` then compares them as often as you like.
- `product`: the recorded cases through sheets' own files, not the engine alone.
- `desktop --out <dir> <files>`: does Excel open each without a repair, what it
  saves, and a PDF. A good and a broken file go first and last: were either
  judged wrongly, nothing it says counts.
- `record-typed`: types every listed formula into desktop Excel, and keeps how
  Excel stored it (plain or as a dynamic array) and what it showed, in
  `internal/xlsx/testdata/excel-typed.txt`. `TestTypedAsExcel` types them all in
  both editors and holds them to it; what differs on purpose is in
  `excel-typed-known.txt`, each line with why. It types a hundred at a time, saves each batch, and
  lets go of Excel in between: started again with `--new`, it goes on where it
  stopped.
- `book <out.xlsx>`: the lists' data sheet, to try a finding's formula on.

**A comparison is made twice:** with every stored result taken out, so that
sheets computes them all as `check --fix` would; then, for a difference, with
Excel's answers in every other cell, which tells a formula's own difference from
one that "follows" a cell it reads. Numbers agree at 15 significant digits, or
within 1 part in 10^12 ("close", counted apart); everything else exactly.

## Adding a case or an edit

- **A formula:** a line in `internal/engine/testdata/excel/cases/<family>.txt`
  (`=` plain, `~=` a dynamic array; its data is `data.txt`), then steps 2, 3, 4b (`--new`) and 6.
  Every function the engine registers needs a case, or a test fails.
  A plain formula's row counts: `D!A1:A8` where one value goes is the cell of
  that row, so list lines 1 to 8 answer otherwise than the rest.
- **A family that spoils others** (a sheet more, names of its own) has
  the line `# In workbooks of its own.` in its list; `record <family>` asks one alone.
- **What Excel makes of a formula, before it is a case:** `try --in <file>`, a formula a
  line, types them into desktop Excel and prints how it stores and shows each.
- **An edit:** a file in `internal/cli/testdata/excel-edits/cases/`, the edit
  written as AppleScript (`excel:`) and as sheets' commands (`sheets:`), then
  `record-edits <name>`. `repeat: 60` runs sheets that often, for an edit whose
  result varies. An edit of a workbook only a person can make (a filter in use)
  starts from one in `excel-edits/books/`: scrub its author and paths first.
  `show: tables` in a case also records the tables, their filters, totals and
  styles; `show: linked` its sparklines, drawings with the cells they show,
  filtered columns, hidden rows, names, rules and validations (the book
  `linked.xlsx` has them around tables, `beside.xlsx` cells beside tables,
  `rules.xlsx` and `within.xlsx` several rules each: `scripts/beside_book.py`);
  `show: filters` every filter as the file has it, its hidden name and the rows
  hidden; `show: formats` how each cell's number is shown; `show: no cells` leaves
  the cells out;
  `show: rules` the conditional formats in the order Excel tries them. A case without `sheets:` lines is one no command
  makes: `TestTableRowsAsExcel` holds the editor to it. A pattern asks several: `record-edits 'group-*'`.
- **Where something that names a cell goes** (a sparkline, a page break, an
  anchor): a case in `internal/xlsx/testdata/follow/cases.txt`, then
  `record-follow --keep-before <case>` (desktop, 0 Graph calls, a few seconds a
  case). Cases named `more-…` start from `more.xlsx`, the others from
  `before.xlsx`; without `--keep-before` both are made anew, and every case has
  to be recorded again. It writes down every place in the file that names a cell
  (`scripts/oracle/excel/places.go`); `TestFollowAsExcel` holds both editors to
  it. A case with no `sheets:` line is recorded to know, and not held.

## Traps

- **Desktop Excel is one program for every session on this Mac.** While several
  runs ask it, take `~/sheets-evals/excel/desktop.lock` with `mkdir` (it fails
  when taken), write your run's name into it, and remove it right after.
  `record-typed`, `try` and `record` of a family with workbooks of its own take it
  themselves, batch by batch: hold it around those and they wait for you, twenty
  minutes long. The others (`record-edits`, `desktop`, `loads`, `refusals`) do not.
- **Never put an ask under `timeout`,** nor kill one midway: on 2026-12-22 one was
  killed, and Excel then answered no call from anyone until it was restarted. The
  list held `=REPT("",2147483647)` too, the other suspect. Neither was tested.
- **Deleting a row of a filtered table by script** (`delete list row`) opens a dialog,
  alerts off or not, and blocks Excel. Do not ask it.
- **Excel may answer nothing for minutes, at 0% CPU and with no dialog known**
  (2026-12-23, several times in an afternoon). Keep the lock while it does, wait, and close your own workbook when it answers.
  Whether files open can be asked of the web meanwhile (`fetch`, then `compare`).
- **One formula Excel cannot load spoils the whole case workbook** ("corrupt").
  `check-cases` finds it by halving.
- **Desktop Excel can open a file for minutes** (whole columns in array
  formulas). `desktop` gives up on it after 40 s and says blocked, while Excel
  goes on: wait until it is done, and close the workbook. Nothing else is asked
  meanwhile.
  `--timeout 10m` waits longer.
- **Excel's alerts** are off while the oracle opens, edits and closes a file, and
  back as they were after each step. The script that turned them off does it, and
  goes on when a call is blocked or the oracle is killed: they are back once
  Excel answers. Were the script killed too, the next run puts them back.
- **Desktop Excel may drop out of a long run** (2026-12-22: "Connection is
  invalid", -609, after some 17 files), and come back with an empty `Book1` that
  blocks the next run. Close that workbook, and ask for the rest again.
- **Excel writes the path a file was opened from into it** (a link to its own
  workbook, in a sheet's `.rels`): `excel.Anonymous` takes it out of what is
  recorded. The repo is public, so look for `Users/` in a new workbook.
- **`=(A1,B1)` alone in a cell hangs desktop Excel** when the file is then
  printed or saved as PDF (2026-12-22): it opens the file, and then answers no
  call, with no dialog to click. The way out, in the run that did it: hold the
  desktop's lock, see with `lsof -p <pid>` that only your own files are open in
  that Excel, stop it by its pid with TERM (never by name), and start it again
  with `open -g -a "Microsoft Excel"`. If anything else is open in it, ask its owner.
  To learn whether a file opens, open it: no PDF, no save.
- **`=SUM((1,2))` in a file hangs it too,** as it opens. Typed, it is refused.
- **Two hangs came with a long run of questions** (2026-12-22, one with no known
  cause). So ask the desktop little: a workbook of at most 100 formulas at a
  time, only what decides a rule, and the rest of Excel for the web. Do not kill
  a script that waits for Excel's answer (`timeout`): it may leave Excel waiting.
- **Whether Excel takes a formula can be asked by typing it:** `scripts/oracle.sh
  loads --in <file>` types some five a second, where a file each takes seconds.
  Typing is stricter than a file. All but a few agreed; a file also takes
  `=LET(x,1)`, a text above 255 characters, calls 64 and 65 deep and a table
  there is not. So what is refused when typed is asked in a file (`refusals
  <text>`) before sheets refuses a new sort of it.
- **`loads --web` asks Excel for the web,** which agreed on 120 of 120. Graph
  slows down after a burst: it answers 429 and asks for two minutes' wait, and
  the budget is one for every run that asks.
- **AppleScript's words for tables have holes.** A variable named `m` breaks a
  script (`mm` does not); `set totals calculation` is ignored without an error,
  so type the SUBTOTAL formula; `has headers:header no` is a syntax error.
- **`group` and `show levels`** go to `outline object of` a sheet, and
  `show levels … row levels 1` folds the outermost groups alone.
- **AppleScript cuts through the clipboard** (`cut`, then `paste`), which is
  the person's: `copy range … destination …` does not. What a move does is not
  recorded for that reason.
- **An error is not always one a file may store,** nor every formula one it may
  hold: `scripts/oracle/excel/refusals.go` lists what was asked. Found another?
  Add it there, and run `refusals`.
- **A file outside Excel's own container** makes macOS ask for access, which
  blocks every later call. The oracle copies files in and out.
- **AppleScript's `replace`** and `formula` use the old formula language: write
  `formula version using formula2` and `formula2` for dynamic arrays.
- **Names like T1 are cell addresses:** Excel calls a table so named corrupt.
- **Graph now and then hangs on an upload.** The client asks again after 25 s,
  and waits as long as `Retry-After` says when refused.
- **A workbook whose formulas go round in a circle** (B2 holding `=B2&1`) opens
  with a dialog that stops Excel for everyone (2026-12-24). Look over the
  formulas of a new case's book first: a reference to its own cell is easy to
  write by mistake.
- **A filter can be set and changed by script** (`autofilter range`, `show all
  data`, `apply filter`), so its cases need no person. On a table's own filter
  `show all data` is refused. Each question wants a sheet of its own:
  `scripts/filter_books.py` makes the books and the cases.

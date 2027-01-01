# sheets

A Go CLI that lets AI agents read, write, format and check Excel (`.xlsx`)
and CSV files without Excel. Module `github.com/eemax/sheets`.

## Read first

- **[docs/vision.md](docs/vision.md):** where this is going and why. Every
  change should serve it.
- **[docs/roadmap.md](docs/roadmap.md):** where it stands, what comes next, and how to
  run the evals and the corpus.
- **[docs/deferred.md](docs/deferred.md):** what we chose not to do yet, and the small gaps.

## Principles (from the vision)

- **Excel is the specification:** semantics, file format, quirks.
- **Unknown over wrong.** Never store or report a value sheets cannot be
  sure of; say it is unknown, and why.
- **No silent changes.** Every change is visible (diff) and reversible
  (undo).
- **Output sized for a model's context.**
- **Verify adversarially before calling anything done.** Cover:
  - files from other producers (openpyxl, XlsxWriter, LibreOffice);
  - both editors (streaming and full);
  - CSV;
  - large sheets;
  - how it looks (`sheets render`).

## Code and tests

- **The engine** (`internal/engine`) computes formulas. `internal/xlsx`
  reads and edits files. `internal/cli` holds the commands, and
  `internal/delim` CSV.
- **The package at the root** (`sheets.go` and the files beside it) is what other
  programs build on: a workbook held in memory. It has no commands of its own:
  `internal/cli/held.go` runs the command line's. So it stays small, and what is
  exported stays: add to it, and rename nothing. It says nothing of any one program.
  - `TestScriptsHeld` (`cmd/sheets`) runs every command of every script through it
    too, and compares what is said and the file, to the byte. `TestEdits`, `TestTyped`,
    `TestAgainEither` and `TestHistories` (the root) make random changes on all
    fixtures: `SEED=n` for others.
  - A change made again (`again.go`, `fill.go`) gives each cell what the same command
    would have given it, or is refused; never a third thing. `judge_test.go` holds it
    to that and shares no code with it: keep it so, and name in `byNature`
    (`again_test.go`) any kind of difference that is right.
  - A new command, flag or kind of word needs its line in `grammars`
    (`internal/cli/lead.go`): which of its words are places. Without one it is refused
    once rows moved. It needs forms in `everyForms` (`judge_every_test.go`) too:
    `TestJudgeEvery` makes every command there is again, after others and under them, and
    compares with the same command run by hand (`EACH=60 SEED=n` for more). Which rows a
    word is about is said by one rule for all (the comment above `Again`): do not add a
    case for one command. A command that reads
    or writes another file does it with `a.readFile`, `a.beside` and `a.makeFile`
    (`files.go`), never `os`: a held workbook's command may not touch the disk.
  - Versions of a workbook share what is known of it, and other workbooks are at work
    beside them: work a thing out before it is shared, or guard it, and keep no setting
    of one command in a package's variable. `TestAtOnce` and `TestSharedAtOnce` under
    `-race` hold it to that.
  - A word that a command takes for a column by looking at the cells (a sort's key, a
    chart's `--x`, a filter's condition) is recorded where it is taken (`a.tookColumn`),
    and led from there; so are the cells a series reached (`a.tookSeries`), which no
    word names: a fill is made again only where they stand together as they did.
    Excelize is opened with `OpenExcelize`: what a program holds goes to no temporary
    file (`TestNoTempFiles`).
  - What a program waits for is measured by `go run ./internal/instant` (`-n 9 large.xlsx`
    for one file): compare on a quiet machine, or by processor time, with a run of the
    build before beside it. `-acts` measures every editing command, held and on a file,
    on books of 20,000 and 100,000 rows: `-json before.json` keeps a run, `-beside
    before.json` prints it beside a new one (`-only 'rows|cols'` for some acts). A new
    command needs an act in `actlist.go`: `TestActsAreAll`.
  - A panic must not end a program that holds workbooks: a goroutine is started with
    `fault.Go` or `fault.Group` (`internal/fault`), never `go` (`TestNoBareGoroutines`), what is
    made once and shared with `fault.Once`, never `sync.Once` (which takes half made for made), and what
    a program can call ends in `fault.Caught`. Each place has a name, and
    `TestFaultsAreErrors` has every one go wrong. That catches a fault, and does not mend it:
    tests set `fault.Loud`, where one still ends the run. What is worked out ahead of a question
    keeps no fault (`State.ahead`): who asks works it out again and is told. Nor does what was asked,
    until it went wrong three times in a row (`fault.Tries`, `fault.Once`): a version is as it was
    after a fault of the moment. A method with no error
    to give passes one it gets to `must`, so that `Fault` tells. `scripts/faults.sh [SEED]` has any
    function go wrong in the middle of edits, in a copy: run it after a change to any of this.
  - A cell with `Pending` and no formula holds what cannot be read. What takes cells elsewhere
    asks `checkTold` first, or it would lose it.
  - **An act runs without the rows of the file** (`internal/xlsx/thin_*.go`): they are most of
    it, and in memory already. The editors are the same; the full one works on a
    `sheetFile`, which answers for cells and rows from memory (`thinRows`) and leaves the rest
    to excelize. What memory cannot answer calls `whole(why)`: the run is thrown away, with all
    it said, and made again on the whole file. So a new call to excelize goes
    through `sheetFile`; one about rows gets an answer there or a `whole`, and one that is not
    about them goes in the list of `TestThinCalls`. `TestThinAsks` asks each method with
    and without the rows. `cli.WentWhole` tells why a run went the full way.
  - The version an act leaves is not written: `State.again` has its file made when it is asked
    for, by the same commands on the version before, and the way the command line's go. On
    disk (`mainThin`, `internal/cli/thin.go`) the file is written at once: `State.splice` puts
    what the act wrote around the rows as they stand, and writes only rows that are
    otherwise now. A batch goes from version to version and is spliced once (`madeSince`,
    `Batch.Settle`), and again before a line that needs the rows (`Batch.Line`, `needsRows`):
    that line works on a file, the others not. A new command goes the full way until it stands
    in `thinCommands`, or `batchedThin`; `TestLinesOfABatch` holds a batch to its lines alone.
  - The streaming editor types beside dynamic arrays, and knows only as results are worked out
    that one of them, or what reads `D2#`, is reached (`calcState.spills`): then `Auto` types
    the same cells again in the full one (`typed`, `afresh`). `TestTypedBesideArrays`
    (`SEED=n ROUNDS=n`) holds both to one answer.
  - `Settle` is a first edit without the edit (`State.Settled`): what leaves out results for
    want of time marks its version (`late`, `settled`), or the next look works them all out.
  - What one act costs may not grow with the rows it leaves alone: thirty cells made bold are
    thirty commands. So a list by row is lent and copied before it is first written
    (`grid.Sheet.Lend`, `thinSheet.ownList`: whoever writes to one asks for its own first), what
    a version looks like is worked out when asked (`layout.sighted`, `styledCells`), and an act
    that changed no value and no formula hands on what is known of them (`State.still`).
    `TestLooksOfABatchAreHandedOn` holds it.
  - The cells and the layouts of a version are asked for together (`State.laid`): it may be put
    aside between two questions.
  - `TestSameness` (the root) holds all of it: random chains of acts, their files asked for at
    random, against the same commands on a file, to the byte, and both editors against each
    other. Run it after any change to an edit
    (`GOMAXPROCS=4 SEED=1000 ROUNDS=500 STARTS=1 go test -run 'TestSameness$' -timeout 0 -v .`);
    the comment above it says the rest. A fault it knows stands in `faultsOfToday`: mend it and
    take its line out. Where two files say the same in other words, a test compares them with
    `xlsxtest.SameSpelledOut`.
  - `Begin` gives cells while the sheet is read (`internal/xlsx/early.go`): what is asked at any
    moment is what `Open` would say, or is said to be unread. `xlsx.Pieces` has tests
    read in small pieces, slowly. A new thing read of a sheet that stands after its rows is
    not known early, and `First` has to say so. What was given early is never changed: the
    grid goes its own way (`Unshare`), and vouches alone once it is there (`EarlyValue`).
  - `Filter`, `Choices` and `Order` (`ask.go`) go through `filtering.plan` and `sorting.values`,
    as the edits do: a rule goes there, never in the question. `TestAskedAsRun`
    holds them to the commands over all test workbooks. What finds values by an index or
    in parts (`internal/filter/quick.go`) is held to the plain reading in its test.
  - An edit that moves cells records it (`recordOp`, `recordSort`, `recordSheet` in
    `internal/xlsx/went.go`), or the package leads places wrongly. A command that
    finds by itself where its cells go says so with `a.put`, and one that gives
    cells something is told of in `about` (`internal/cli/beside.go`).
- **One command at a time changes a file** (`internal/claim`): a new command stands in `writes`
  (`internal/cli/claim.go`), which says when it may save
  (`TestEveryCommandClaims`). It takes the claim before it reads the workbook and after
  standard input. `ROUNDS=n go test ./cmd/sheets -run TestNoEditIsLost` has many at once.
  A save swaps names with the file it replaces (`internal/claim/swap_*.go`), so what another
  program saved in that moment is seen and put back; tests get in between with `between`.
  On macOS use `/bin/chmod +a` and `/bin/ls -le` to test inherited ACLs on a
  temporary folder. GNU tools on PATH lack these options. Test with a separate
  TMPDIR since a rename carries the original directory's access rights.
  Remove test ACLs with `/bin/chmod -N` before cleanup. For disk images,
  confirm the mounted format with `diskutil info` (a small MS-DOS image
  may be FAT16). A 1 GB sparse MS-DOS image exercised FAT32.
- **Rows given to `write`** are read by `input.Records` alone, also where the command is made again
  (`leader.rows`): a second reader took other rows for them. A blank line is a row.
- **A value that goes from one place to another** is what it was, or the command says so:
  `TestEveryKindGoesAlong` (`internal/cli`) sends every kind of value by every way there is. A new
  kind, or a command that takes values somewhere, gets its line there.
- **What is written in a CSV file is read again** before it is saved (`internal/delim/readback.go`),
  and refused where another field would read otherwise. Fields are split by `input.Fields` alone.
- **A query** looks at what it is about to read first (`internal/query/look.go`: cells without a
  value, texts among numbers), and gives SQLite the SQL with functions of its own around what may be
  such a text (`functions.go`, `tokens.go`): a person never sees them (`TestAskedComesBack`).
  A sort, a group and the unit of a result are looked after in `order.go`: what is put in the SQL
  there is a key before the person's own, never another in its place.
- **What is unknown stays so:** a command that saves a result made of values asks whether one it read
  has none, and refuses without `--leave-out-unknown` (`query --into`, `convert`, `script`).
- **Two versions of a file** are compared by `internal/diff` alone, for `diff` and for `check --against`:
  columns by heading, then by what they hold (`columns.go`), rows by a key or values only one has
  (`keyed.go`). An input has changed when a bit of it has. Where nothing tells which is which, it is said
  not to be compared, never "0 inputs changed". `TestPlantedEditsAreNamed` (`internal/cli`,
  `SEED=n ROUNDS=n`) plants edits among sorts, inserts and new columns, with another table beside in
  every third round: run it with 500 after any change.
- **A total row** is told by its figures, in one place (`internal/analyze/total.go`). A command that
  leaves one out says so (`a.leftOut`).
- **What a batch may leave unsaid** (`do -q`) is what a command prints with `a.say(false, …)`; all
  else is shown. Give `say` true where nothing was done, or more than was asked.
- **A formula in a rule** goes through `Editor.takes` as it is typed; `lint` and `check` read those
  of a file from `Unpacked.RuleFormulas`.
- **The end of a sheet:** what holds something is refused room (`roomFor`), a look or a height goes
  off it (`endAt`, `thinSheet.putRows`), as in Excel (`both/sheet_end.txtar`).
- **What a settings element says goes back as it was** (`internal/xlsx/settings.go`): excelize
  leaves out a no, though the format takes many for yes, and drops what it does not know.
  `TestSettingsComeBack` goes over every attribute of the format, both editors.
- **A part packed already is written with `createRaw`**, never `zip.Writer.CreateRaw`: Excel
  refuses a file whose entry does not say which version unpacks it (`TestPartsSayHowTheyArePacked`).
- **Two limits of a formula:** `formula.Enterable` is what Excel lets a person type, asked of
  what is typed (`input.Value.Entered`); `formula.Loadable` what it opens, asked of a file.
- **Month names** (`internal/engine/months.txt`, all languages) are made by `scripts/months.sh`.
- **What a command costs per row, column or line** is held by `TestGrowthOfCommands`
  (`internal/cli`): four times as much may not take six times as long. `byCell` and `rowReaders`
  (`internal/xlsx`) keep things of cells in runs of rows, not in maps by name; widths go
  through `setColWidths`, all at once.
- **Command tests** are txtar scripts in `cmd/sheets/testdata`.
- **Fixtures** from other producers come from `scripts/fixtures.py`
  (openpyxl, XlsxWriter). To add one without churning the others,
  generate into a temporary folder and copy only the new file.
- **Checking CSV imports with openpyxl:** for a read-only workbook call
  `ws.reset_dimensions()` before iterating rows. A streamed sheet can give
  `A1` as its dimension even when the file holds every row. Use
  `uv run --with openpyxl python` for a standalone check.
- **Checks.** Run `~/portal/bin/portal check fast` while working (vet and plain tests,
  with Go's cache), `~/portal/bin/portal check full` before reporting (uncached, explicit
  streaming, and every package under `-race` with rotating cases in large sweeps).
  Worktrees share the rotation. Failed or interrupted seeds retry in the same
  checkout, including for Portal archives. Removed checkouts release their seeds.
  Replay a specific run with `SHEETS_RACE_SEED=n scripts/check.sh full` using its printed seed.
  For a standalone plain sweep use `go test -timeout 40m ./...`. The Go
  default of ten minutes can expire on a busy machine.
  A 30-minute package timeout covers the entire job. The test named in the panic
  may have run only seconds. Use the elapsed times from `go test -json` to put
  expensive groups in `SWEEPS` in `scripts/check.py`. The remaining tests run
  together in a separate job.
  **Run `~/portal/bin/portal check race` for complete race coverage before a release and
  after changes to how work is shared or run concurrently.** [What runs where](docs/checks.md).
  Portal grants the cores and records the pass. Exit 75 means queued. Wait with
  `~/portal/bin/portal gate result <run-id>`, then check `~/portal/bin/portal check --status`.
  To shake out order dependencies, run `GOFLAGS=-shuffle=on scripts/check.sh full`.
  `SHEETS_STREAM=never` makes the full editor do everything. Both `always` and the
  default stream where possible.
- **A test for both editors** goes in `cmd/sheets/testdata/both`: each
  script there runs with the streaming editor and with the full one. To run
  one: `go test ./cmd/sheets -run 'TestScriptsBothEditors/.*/<name>'` (without
  the level between, nothing runs and it still says `ok`).
- **When changing an editor**, `go test ./internal/fuzz -run TestMutantsApply`
  quickly checks whether the patches in `internal/fuzz/mutants` still apply.
  After updating a patch to reproduce the same bug, run
  `scripts/fuzz-mutants.sh OUT --only NAME` to verify the fuzzer still finds it.
- **On one processor** work beside is done in turn, and other code runs: the tests over
  pieces run once more so (`PIECES` in `scripts/check.py`). Add a new one there.
- **Old build against new:** `scripts/compare-builds.py OLD NEW FOLDER` edits
  real workbooks with both, and with both editors (200 books take about a
  minute).
- **Old build against new, any command:** `go run ./internal/compare OLD NEW FOLDER` has both
  make the same random edits (looks, notes, links, rules, views, copies, moves, lines) and
  compares what they say and every part of the file. 600 take half a minute; a difference is
  printed with the seed that makes it again.
- **Old build against new, formulas:** `scripts/compare-formulas.py OLD NEW [SEED [BOOKS]]` makes
  workbooks with columns of lookups, sums and counts over odd data (names of LET spelled as
  functions, defined names, a second sheet, array formulas) and compares each result, and why one
  is unknown. The default takes about a minute. Run it after a change to the engine's quick ways:
  `TestKeptAsPlain` compares two ways of one build, this two builds.
- **Two builds, looking:** `scripts/compare-output.py OLD NEW FOLDER` compares
  every byte that reading, converting and drawing give, and random edits of
  made-up CSV files. `uv run python scripts/compare-reads.py OLD NEW FOLDER`
  checks read samples and whole-workbook check summaries on copies. A
  damage check alone misses a build that distrusts valid stored results.
  When changing the stamp version, update the fingerprint patterns in
  `internal/xlsxtest/same.go` and `sameness_test.go` too.
- **What commands cost:** `scripts/measure.py` times them on files of 10,
  20,000 and 200,000 rows beside a kept run (`before`: main on 2026-12-23).
  Compare processor time and memory, not the clock, and run nothing heavy
  beside it: a busy machine makes processor time grow too.
- **Verify the finished ZIP** with `SHEETS_VERIFY_EDITS=1 go test ./internal/xlsx -run '^TestIntegrityAfterEdits$' -timeout 30m -v`
  for both editor paths over the test workbooks. Measure the final read with
  `go test ./internal/xlsx -run '^$' -bench '^BenchmarkVerifySave$' -benchmem`.
  The fast XML scanner emits a synthetic end token for an empty element.
  Its byte offset can already point past the last byte.
  Excelize registers a default for `.bin` when adding a picture. For
  embedded test data use a content type override for each part instead of
  adding another default for that extension.
- **The scanner of sheets** (`internal/xlsx/scan.go`) knows plain XML only and
  leaves the rest to encoding/xml. Teach it something new only with a piece for it
  in `TestScanAnything`.
  It notes a sheet that is valid and not spelled as Excel spells it (single quotes, a
  line end before an attribute, a blank in an end tag, a comment among its rows); a table's part
  and `workbook.xml` are looked at too. The streaming editor and the quick edits look for tags in
  the text, so `Workbook.Respelled` sends such a file to the full editor, which edits text as well
  and is given it with Excel's spelling (`spelledSheets`; `TestFilterRespelled`, `TestLinesRespelled`).
- **CSV edits** (`internal/xlsx/values.go`) are held to the full editor by
  `TestValuesAsFull`; `SHEETS_VALUES_ROUNDS=5000` runs it longer.
  How a file is written again is `internal/delim/write.go`: it is told where each row and
  column came from (`Origin`, from `went.go`'s record; `Trail`), and only where nobody knows
  (`convert --like`) matches rows by their values. The way (`Dialect`) goes along with a
  State (`Manner`) and with the files of a command (`HeldStep.Ways`), and is not guessed anew
  from what an edit left. `TestCSVWrittenAsItWas`
  (the root) makes files of every kind and changes them.
- **Columns the engine keeps** (`internal/engine`: `columns.go`, `index.go`, `totals.go`, `calls.go`,
  `products.go`, `narrow.go`): what every row looks for in a column is found by an index. An index
  gives rows that may be equal, and the code the plain way goes by decides; where something could
  be unknown or in error elsewhere, the formula goes the plain way. `Engine.Plain` switches it all
  off, and `TestKeptAsPlain` holds one to the other (`SEED=n ROUNDS=700`): a new quick way needs
  its forms there. What reads the formula's own row asks `ctx.here`, or `constant` keeps for all
  rows what is one row's. `TestGrowth` counts the work a row costs (`Engine.Work`, so no clock) in a
  sheet and in one of four times the rows: a new function needs a form there if its arguments do
  not say it. What grows by nature is named in `growsByNature` and in `docs/deferred.md`
  (`TIMES=1 go test -v` prints times). Work that is not counted with `tick` is work no limit sees.
- **Whatever is asked can be ended** (`within.go`, `internal/work`): a loop that may take long calls
  `work.Poll`, which ends the goroutine of a call that was ended; the engine does by itself. That is a
  `fault.Fault` nobody may keep: ask `fault.Ended` before storing an error or a half worked out
  thing. Work others wait for is started with `fault.Group`, which hands on what may end it. A
  new public method stands in `workCalls` (`within_test.go`), or `TestWithinKnowsAll` fails;
  `TestWithinEndsAll` ends each at random places and asks again.
- **What there was no time for stays out** (`State.late`, `grid.Workbook.Late`, `judge.leave`): it is
  unknown at once for who asks again, and only `WithTime` tries it once more. A new place that
  calculates takes its limit from `limitOf`. That is of an edit. A question that has no time left
  leaves nothing out for the next (`calc.ask`, `internal/xlsx/calc.go`): only results are kept,
  and `judge.resume` judges the rest again; what is made of cells (a filter's choices, colours)
  is kept only where `cuts` tells that none was cut short.
- **A function the engine gets** needs its arguments, as Excel writes them, in
  `internal/engine/signatures.txt`: `sheets functions` and the package's `Functions` give them,
  and `TestSignatures` fails without.
- **Why a result is unknown** is said by the judge (`internal/xlsx/judge.go`), for `check` over a
  workbook and for one cell (`why.go`), which judges only the formulas it stands on.
  Where those are thousands it goes in the judge's order up to the first unknown
  (`firstUnknown`), once the workbook is known to have no circle (`State.Acyclic`): change the
  order in `judge.node`, and change it there. `TestWhyAsCheck` (all test workbooks) and
  `TestFirstUnknown` (made-up ones) hold them to the same words.
- **A query over several workbooks** makes a schema of each (`internal/query`), loads only the
  tables its text names, and holds a workbook's lock only while one of its tables is read: never
  two at once. The SQL gets no way to the disk (`apart`). `QueryContext` alone
  stops only the first step inside SQLite. On driver upgrades check the native
  handle and the atomic interrupt in `interruptRows`, and run `TestQueryEnds`
  under `-race` (one result row can take forever after the first).
- A command that writes cells must keep clear of pivot output. Add its case to
  `TestEveryCommandRespectsPivots`, including a script form where applicable.
- **A test that compares answers may not hang on the clock.** Saving, checking and
  colours stop working things out after some seconds, which a busy machine reaches: the
  root's tests stretch those limits (`xlsx.Patient`), an editor's test gives it an hour
  (`allow`). A test that is about a limit belongs in `TIMED` (`scripts/check.py`).
- **A test that edits every sheet of every test workbook** asks `oneOfAKind`
  (`internal/xlsx`) which sheets to try: each edit looks after all charts of the file,
  so `house_excel.xlsx`, with a sheet for every kind, costs minutes under `-race`.
- **What stands out in a chart** is drawn right after a sort or filter in Excel by two hidden
  names (`_sheets.chartN.focus` and `.follow`; docs/charts.md). After a change to them or to
  how points are numbered, ask desktop Excel: `EDIT='<AppleScript>' scripts/excel-charts.sh
  OUT book.xlsx`; close the empty book Excel opens with first, and look for a dialog where it
  says `Parameter error`: that is a file it refused. `TestColourFollowsItsRowInExcel` holds what it answered.
- **Pictures of charts are drawn one at a time:** the fonts are shared, so a test
  that draws in parallel gives other bytes from run to run.
- **How Excel edits** (looks of new rows, tables growing) is recorded in
  `internal/xlsx/testdata/edits` by `scripts/edits_oracle.py`. To ask
  Excel something new, add a case there rather than guess.
- **What names a cell** (sparklines, page breaks, links, anchors, …) follows
  every edit through one pass in both editors (`internal/xlsx/follow.go`).
  [docs/what-follows.md](docs/what-follows.md) lists every place in the file
  format; `TestFollow…` (`internal/cli`) holds both editors to that table and to
  Excel's answers. A new method that edits (`book.Editor`) fails
  `TestFollowEveryEdit` until its edit is tried there. A place no test tries
  fails `TestFollowTableWhole`. Match the file's elements whatever their prefix
  (openpyxl writes `<wsDr>`, Excel `<xdr:wsDr>`): `TestFollowPlacesRespelled`. Under
  `SHEETS_STREAM=always` a workbook with a what-if data table still goes to the
  full editor: check that the streaming one ran (`didStream`).
- **What an edit leaves to finish** (`internal/xlsx/unfinished.go`) is worked out
  from the file before and after, once per command, batch or script: an editor
  says nothing of it itself. A line has to be true, rare and come with a command that
  works as it stands: after a change, `scripts/count-lines.py OLD NEW FOLDER`
  counts them over real workbooks and runs their commands. In a test script,
  `finish` runs them and `! finish` wants none.
  A command changes only what its line says, so make it narrow: `copy --look`,
  `--rules` or `--borders`, never `--format`; `validate --source`, never a new
  rule. Where none is safe, say it with `to check:` and no command.
  A `set` or `name` is tried on the workbook in memory first, and is said with no
  command where a result would become an error (`unfinished_try.go`).
  Run one book with `SHEETS_FINISH_BOOK=../xlsx/testdata/against_before.xlsx go test ./internal/cli -run '^TestFinishSafe$'`.
  Selecting a subtest alone fails the parent’s coverage check.
  `TestFinishSafe` (`internal/cli`) runs every one over all test workbooks and
  compares the rest of the file, looks included; a new kind of line needs an edit there that
  gives it.
- **Cells out of sight** (`out of sight:`, `out_of_sight`) are found for every command
  in one place (`internal/cli/change_sight.go`), from what its session wrote and gave.
  An edit that gives cells something other than a value (a look, a rule, a note) says
  so with `e.give`, or `a.gave` for a change made without an editor. A new command needs
  its forms in `sightForms`, or one in `sightExempt` that is run to show it changes none:
  `TestEveryCommandSaysWhatIsOutOfSight` goes over the program's own list, and compares
  the hidden cells as excelize reads them.
- **A rule's record** (`_sheets.NNNNNN`) is matched to its rule by what both say
  (`rulesOf`, `internal/xlsx/cond_records.go`): Excel saves the rules over the same
  cells in one element (`testdata/rules`). Move or part an element with all its rules,
  its Excel 2010 parts and its records at once (`moveConds`, `takeAcross`), and write a
  record with `e.addRecord` or `e.putRecord`, which say so when a workbook cannot hold
  it. While an edit of lines runs, the names are off the workbook: `e.Records` is empty
  there. `TestRecordsGoWithTheirRules` (`internal/cli`) makes random edits
  (`SEED=n ROUNDS=n`).
- **A name of LET or LAMBDA that reads as a cell or column** (`s:e`, `a1`) keeps the
  mark `_xlpm.` in memory too, where it is declared and where it is used; other names
  have none. So a formula that is shown goes through `formula.ShowAt` or
  `formula.Unmarked`, and one that is typed again through `formula.ToEnter`.
  What moves references gives a formula back in the form it was given, typed or held
  (`asGiven`): a new one starts with that line and stands in `TestFormsComeBack`.
  `TestLetNamesThroughEdits` (`internal/cli`) and `TestLetNamesHeld` (the root) hold
  edits to the same formulas with long names (`SEED=n ROUNDS=n` for the first).
- **A filter in use** is judged by `internal/filter` alone, a series by
  `internal/series`. `TestFilterMatchesFull` (`internal/xlsx`) tries a few sheets of
  each workbook; after a change to how a filter streams, run it with
  `SHEETS_FILTER_ALL=1`. `TestFilterAsExcel` holds the first to every filter Excel stored;
  `TestFilterEdits` (`internal/fuzz`) makes random edits under one. Cases for Excel
  come from `scripts/filter_books.py <folder>`: copy the case over, and a book
  only if it is new (a book written again asks for its answers again).
- **Names take any letter** (`Översikt`, `Продажи`, `売上`). A regexp that reads
  names or references uses `formula.NameChars`, never `\w` or `A-Za-z`.
- **Excel's own answers** are recorded, and tests hold the engine
  (`internal/engine/testdata/excel`) and both editors
  (`internal/cli/testdata/excel-edits`) to them. Never edit an answer; a
  fix removes its lines from the `known.txt` beside them, which also says what
  sheets gives today (`ORACLE_KNOWN=<file>` rewrites it); each finding it names stands
  in bold in `docs/excel-findings.md`. New cases take three steps:
  `scripts/oracle.sh record <family>`, `record-typed --new`, and
  `ORACLE_KNOWN=<file> go test ./internal/xlsx -run TestTypedAsExcel` for
  `excel-typed-unknown.txt`. To ask Excel
  something: `scripts/oracle.sh` ([docs/excel-oracle.md](docs/excel-oracle.md),
  with its traps). Its differences: [docs/excel-findings.md](docs/excel-findings.md).
  If `go run ./scripts/oracle try --in FILE` starts Excel, it may open a
  blank Book1 and then refuse to run with a workbook open. Verify that it
  is the untouched blank it just opened, close only that book and retry.
  For a one-off sort probe, make the workbook in memory in Excel. Opening
  a path outside its container can block AppleScript on a file access dialog.
  To inspect a generated file on macOS, use `/usr/bin/open -g -b com.microsoft.Excel "$book"`
  with its absolute path. Address the workbook by its unique name in AppleScript. Use
  `save b` on the workbook object b, then close only that workbook.
  After a change to how the newer functions are stored, open what both editors write in
  desktop Excel: `TestTypedBooks` (`internal/xlsx`) and `TestRangePlanAsExcel`
  (`internal/cli`) write the workbooks, each with its commands at its head.
- **The repo is public:** the oracle's tenant ids stay outside it.
- **A new version** (`internal/update`, [docs/updates.md](docs/updates.md)): of a server's answer a
  version, a date and a kind are taken, never a word to show. Only `cli.Process` looks or tells, and
  only for a version like `v0.1.2`. No setting changes the server: tests set `update.Base`, or
  run the program with `SHEETS_TEST_VERSION` and `SHEETS_TEST_BASE` (`cmd/sheets/update_test.go`), which
  only the test binary knows. `xlsxtest.OwnCache` turns the look off and leaves no way to the
  network. To try a build by hand: `-ldflags "-X …/internal/cli.Version=v0.1.1 -X
  …/internal/update.Built=release -X …/internal/update.Base=http://127.0.0.1:PORT"`. Every release
  carries `latest.txt` (`go run ./scripts/release`), or nobody hears of it. The command that starts
  a look writes no file: on a Mac one costs more than the whole command (the look makes its own mark).
  An update removes and replaces only what it can tell to be its own, asked again right before (`clear`
  in `replace.go`, `refreshable` in `internal/cli/skill_version.go`). `TestUpdateNoSpace` fills the disk at each
  step: a new one asks `fails` first.
- **What is said of a fault** (`internal/cli/fault_report.go`) is pasted in public: it names only
  what the program knows by itself. The panic's own words are not shown, since they may hold a cell:
  to see them in a test, set `fault.Loud`.
- **The order of a language** is in `alphabets` (`internal/xlsx/sort.go`), and goes with each
  `SortKey`, so what sorts or keeps an order is given it there.
- **The agent guide** is `internal/cli/agent-docs.md`. The skill
  (`skills/sheets`) is generated from it with
  `go run ./cmd/sheets skill --install --replace --dir skills`, and a test fails
  when they drift. Code spans must not break across lines.
- **The undo journal** (`internal/undo`) is the person's: a test, tool or trial of this repo
  writes to one of its own. A package whose tests run commands has a `TestMain` with
  `xlsxtest.OwnCache` (`TestNoTestInThePersonsJournal`); a script sets `SHEETS_CACHE_DIR`, or
  `SHEETS_UNDO=off`; so does who tries a build by hand. Its bounds (`bounds.go`) are kept by
  edits in passing, a slice of 30 ms at a time: nothing there may fail an edit, count on being
  alone, or ask a disk without a limit of time. It removes for good what nothing else has: where
  it is not sure (a file it cannot see, a clock that jumped, a round long ago) it lets go of
  nothing, and the number of a version there is or was a second ago is never given again
  (`next`), for a look beside may be about to remove the one that had it.
- **Eval data** lives in `~/sheets-evals`, never in a session scratchpad
  (macOS empties `/private/tmp`).

## Settled decisions (not to be reopened unasked)

- **No patched or forked excelize** (2026-10-23).
- **Prebuilt binaries are deferred** (2026-10-24).
- **Charts have a house style** (2026-12-23): the title makes the point,
  grey with one colour, names and figures on the marks. sheets writes the
  chart part itself; [docs/charts.md](docs/charts.md) says how, and what
  Excel does with it. A chart someone else made keeps its look.
- **Scripting is JavaScript inside sheets** (goja, with esbuild for
  TypeScript, and the Office Scripts API). A Python client would sit on
  the same command set.
- **The house style** is set. It has:
  - a dark header, with labels left-aligned in every column;
  - thin borders and a bold total row;
  - a frozen header;
  - ISO dates;
  - negatives in parentheses;
  - row banding through conditional formatting, not an Excel table.

  On sheets people made, `fmt` replaces their look with this style rather
  than tidying it.
- **The Excel oracle uses a Microsoft 365 business tenant kept for it** (Graph's workbook
  API needs one, a personal plan won't do) and desktop Excel, for a month at a time. Never a
  client's or an employer's account, and never their files.
- **Desktop Excel is the specification** where it and Excel for the web
  differ (2026-12-22).
- **Breaking changes are fine.** sheets has no external users to keep
  compatible with yet.
- **Anthropic's xlsx skill is Apache 2.0** since 2026-11-06
  (anthropics/skills #2146). The eval's skill arm is committed with its
  LICENSE.

## Git

- Work on `main`, or in a worktree of your own.
- Commit by path: `git commit -m "…" -- <files>`. Never use `git add -A`
  or a bare `git commit`: another session may share this checkout.
- Never force-push.

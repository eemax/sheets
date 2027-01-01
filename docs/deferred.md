# Deferred

Work we chose not to do yet, with the reason and what it would take. Pick
from here when there is time; the reasons still apply unless noted.

## Decided against for now

- **A patched copy of excelize.** The user's call (2026-10-23): "no patched
  copy of excelize at this time, but we might consider it later". It would
  fix, at the source, what we now work around:
  - deleting rows goes through excelize one row at a time (streaming
    avoids it for value and row edits; a session that also styles or
    edits columns still pays it);
  - excelize moves conditional formats and validations wrongly when rows
    or columns go, and removes them only cell by cell (seconds on a large
    range). We keep conditional formats out of excelize altogether and
    take validations off around each edit;
  - `GetConditionalFormats` loses rules that share a range;
  - `SetConditionalFormat` can repeat a priority and puts new rules below
    existing ones (we renumber them on save);
  - a value written into a merge's hidden cell lands on its first cell (we
    refuse it before excelize sees it).
- **Prebuilt binaries.** Deferred by the owner (2026-10-24): releases for
  macOS, Linux and Windows (amd64 and arm64), a Homebrew tap, and `npx` or
  `uvx` shims. A static Linux build already works (about 21 MB, no cgo).
  Until then installing needs a Go toolchain. `scripts/release` can build them, and
  `sheets update` can install them ([updates.md](updates.md)): what is left is to decide.
  - **The cost, from the 2026-11-18 review:** "reach for it first" is not
    possible while installing needs Go. A `uvx` or pip wheel would put
    sheets beside Python, where the position wants it.
- **WebAssembly.** Cut (2026-11-18, the review): the engine compiled for a
  browser that computes. Nothing in the reference workflows needs it.
- **Charts in the house style** (built 2026-12-23, [charts.md](charts.md)) leave
  out: small multiples, a waterfall, a map, notes on single points, more
  than one chart from one command, and two or three things that stand out together:
  the cover that hides a colour gone wrong in Excel holds one name, and the title
  names the others. A name at a line's end does not follow a filter set in Excel
  ([charts.md](charts.md), "What desktop Excel does").

## Larger pieces of work

- **The rest of Excel's functions.** Recognized worksheet functions get their
  file prefixes and keep trusted Excel results until inputs change. Many
  distributions, engineering, bond, database and matrix functions still
  need Excel to calculate them. Add recorded cases before implementing one.
- **One formula's memory.** Intermediate arrays are limited to 4,194,304
  values and generated text to 128 MiB. Exceeding either gives unknown.
  Workbook storage and shared indexes are separate.
- **More of the patterns Excel takes.** Look-ahead and look-behind, references
  back to a group, atomic groups and possessive repeats are unknown in REGEXTEST,
  REGEXEXTRACT and REGEXREPLACE: the matcher (`internal/engine/regex.go`) is
  ours, and says so for what it does not follow. Excel's answers for them are
  recorded (`cases/regex.txt`), and for the patterns of XLOOKUP and XMATCH.
- **A result over 300,000 cells** (`PIVOTBY` with 20,000 styles by 52 weeks) is
  unknown, with all that reads its cells: laid out, a million take 20 s and 3 GB.
  Excel fills them in on open.
- **A name for a LAMBDA from `sheets name`,** which names cells only. A script
  makes one, and it is computed, kept and shown:
  `workbook.addNamedItem("Margin", "=LAMBDA(price,cost,(price-cost)/price)")`.
- **Which month a name means.** `months.txt` tells that `OKT` begins a month's name in some
  language, not which one, so `OKT-04` in a column leaves `COUNTIF(A:A,45295)` unknown though
  no October is 45295. With the months kept, only a date that could match would be unknown. A
  beginning may mean two (`mar` in one language, another month elsewhere), so each word needs
  a set of them.
- **A chart's fixed axis that cuts its data off.** A minimum of 0 stored in a chart hides a
  loss that was written there since, and `lint` says nothing. It needs the axes read
  with the charts, and a rule for the many made so on purpose (a logarithmic one, an axis that
  starts high).
- **Excel's language.** TEXT with local names, ambiguous numbers and dates,
  and comparisons or lookups decided by language can be unknown. A workbook
  does not say which language to use.
- **LibreOffice as a second calculator, and .xls/.ods through it (step
  7).** Not built. LibreOffice is installed now (2026-10-24, approved by
  the user), and the evals use it to grade. As a calculator behind the
  engine it adds little: the engine covers what real files use, and
  LibreOffice computes some functions differently from Excel (dynamic
  arrays do not spill). For .xls and .ods it is still the way. The
  design, ready to build:
  - Find `soffice` (`SHEETS_SOFFICE`, the PATH,
    `/Applications/LibreOffice.app/Contents/MacOS/soffice`); without it
    nothing changes.
  - When a save leaves formulas without a result because the calculator
    cannot evaluate them (not for circular references or the time limit),
    render the package with the results we have and convert it with
    `soffice --headless --convert-to xlsx`, in a private profile
    (`-env:UserInstallation=file://…`) whose `registrymodifications.xcu`
    sets Calc's `OOXMLRecalcMode` to always recalculate.
  - Read the converted file's stored values with our reader. Take
    LibreOffice's results only if it agrees with every result we computed
    ourselves (the cross-check the judge already makes against Excel's
    stored results), never for dynamic arrays, and never an error that
    means an unknown function (`#NAME?`). Store them before the stamp is
    computed, so it vouches for them.
  - Legacy .xls (and .ods): convert to .xlsx on the way in with the same
    call. Reading works on the copy; edits write a sibling .xlsx rather
    than the original format.
- **Drawing conditional formats.** `render` draws banding and supported table styles.
  Check highlights, scales, bars and icons with `cond --list`. Formula rules
  would need the calculator. Pictures are named and omitted.
- **OpenDocument (.ods).** The format seam (`internal/grid`, `internal/book`)
  is there, and CSV now uses it; .ods needs a reader and a writer.
- **Custom house styles.** The presets (`default`, `finance`) are built in.
  They are shaped so a config file (TOML) could override them per project.

- **Pivot tables.** Refresh and create them in Excel. Edits protect output and
  report changes to local sources. External data and calculated names may be
  unverifiable. Copies keep cells only. For summaries use GROUPBY or PIVOTBY.
- Excel calculates what-if tables, iterative cycles and precision as displayed.

- **Commands that still read and write the whole file:** `fmt` (it gives every cell its look),
  `sheet copy` and `sheet rename` (a sheet's rows, and every part that may name it), a query
  written into a sheet, and a dynamic array over many rows, whose results the full editor lays
  out in three passes. On 100,000 rows by 12 they take 1.3 to 3.9 s, where a value takes 0.5 s.
  A column put into or taken out of an Excel table alone (`cols insert 'Sales[Net]'`) and its
  total row take 7 to 10 s there: they move cells beside rows that stay, with every
  attribute, in the rows as excelize holds them. A column of the sheet goes the quick way.
  A sort of a file whose rows hold formulas is written by the full editor cell by cell: 8 s
  there (0.8 s on a workbook held in memory). Where every row holds a formula, deleting,
  moving or hiding a sheet and making a table a range take 3.7 to 5.5 s on a file, 3 to 4.5
  times a value: every formula may name what goes.
- **A workbook that holds an array formula, or a formula with no stored result,** goes the full way
  whatever the command: what such formulas give is only known with all of the file at hand. On
  60,000 rows a cell made bold takes 1.3 s. One without results (openpyxl writes none) is over
  that after its first edit of a value, which stores them: then the same takes 0.3 s. One with array
  formulas stays so. Next: let what changes no value and moves no cell (a look, a note, a freeze)
  go without the rows there too. A row that holds an array formula and is written anew then needs
  its `t="array"`, its reach and its metadata, which memory does not keep.
- **A column of formulas typed at once** takes 4.3 times what a value does on a file of 100,000 rows
  (2.0 against 0.46 s): 100,000 formulas are read, computed and written.
- **Many small commands in one batch, held in memory,** cost about 2 ms each on 100,000 rows by 12,
  and 6 ms where every row holds a formula and there are charts and tables: 30 cells made bold
  here and there take 54 and 193 ms. It hardly grows with the rows any more. What is left is made
  for each command: the small parts of the package read again, excelize opened on them, the
  charts looked after. One editor open over several commands would save most of it, and each
  command would still need its own version, report and refusal.
- **The oldest of many typed cells taken out of a history** has all those after it typed again: with
  100 on a held workbook of 100,000 rows by 12 it takes 0.35 to 0.45 s, the 50th 0.24 s, where 0.3 s
  was the goal. Not tried: leaving a typed cell as it stands where none of those after it reads or
  writes what the one taken out did.
- **Formulas that look at every row for every row.** Most keep an index or what they came to and are
  worked out in step with the rows (`internal/engine`, `TestGrowth`). These are not, measured on
  2026-12-25 as a column of each (processor time of the whole command, 5,000 rows; at 20,000 most
  pass the 15 seconds a command calculates, and what is left has no result):

  | Formula in each row | 5,000 rows | Why it stays |
  |---|---|---|
  | `SUMPRODUCT(--ISNUMBER(SEARCH(B2,B$2:B$5001)))` | 18 s | a text within others: no order helps |
  | `COUNTIF(B$2:B$5001,"*"&B2&"*")` | 1.1 s, 11 s at 20,000 | the same, by a quicker comparison |
  | `SUM(MAP(E$2:E$5001,LAMBDA(x,x*E2)))`, `BYROW`, `REDUCE`, `SCAN` | 20 s | a LAMBDA is run for each row |
  | `GROUPBY`, `PIVOTBY` with a LAMBDA in every row | 17 s | the same, for each group |
  | `SUMPRODUCT((A$2:A$5001=A2)/COUNTIF(A$2:A$5001,A$2:A$5001))` | 9 s | a quotient for each row; the `COUNTIF` is kept |
  | `WORKDAY(D2,30,D$2:D$5001)`, `NETWORKDAYS` | 2 s | holidays as long as the sheet, read anew |
  | `SUMIF(D$2:D$5001,"<="&D2,F$2:F$5001)` with all dates different | 1 s | adding up in another order may give another last digit |

  A rolling `SUMIFS` with two changing bounds still scans the column. Subtracting
  prefix totals can change rounding and retain errors outside the window.
  `STDEV` over a growing range recomputes squared deviations from each new mean.
  Online variance can round differently. Ordered text counts keep both Excel
  orders for words, spaces, common accents and punctuation. They still compare
  texts of uncertain order (such as `²` and `æ`) one by one, and read the whole
  column when the criterion itself is such a text.

  Not tried: keeping the holidays, and sums by date where all numbers are whole.
- **What a limit costs.** The 15 seconds are by the clock, so a busy machine gets less done in them. A
  command that meets the limit in the full editor's way without the rows makes its run again on the
  whole file, and may take twice as long.
- **A large workbook with a formula in every row** (100,000 rows by 12, held in memory) is slower to
  edit than one without: a row put in or taken out takes 0.26 to 0.29 s, where a sheet without
  formulas takes 0.02 s; a column 0.36 s, a sort 0.8 s, a block cleared or copied 0.12 to 0.14 s.
  Every formula is led, compared and written anew, in a dozen steps of about the same length. Where
  100 cells were typed that totals over all rows read, a history is read in 2.4 s, and the
  oldest is taken out in 2.3 s: each cell typed again has the totals summed anew, 23 ms. Not tried:
  keeping formulas relative to their cell, and working out the totals once for the whole history.

## Smaller gaps

- **Taking back a sort moves cells typed right beside the table** with their rows: they count as
  part of the lines (the comment above `Again`). Whether they should stay is a decision, and
  `judge_test.go` would have to follow it.
- **A look made again where one of its cells is torn apart** by a sort is refused whole. Laying it
  on the others would be a third thing between done and refused.

- **A tiny bar beside a huge one** may be marked `0B`: its figure is rounded to the unit the
  chart's figures are written in. Right, and of little use; a format of its own for small
  figures would touch every label measured for room.
- **Two sheets whose names differ only in a dotted or dotless I** (`İzmir` and `izmir`) are two to
  Excel and to sheets, but results are kept by the small-lettered name, where they are
  one: a formula's result on one may be taken for the other's. No workbook seen has it.
- **Strict workbooks can be read, not edited,** nor can relocated ones: save them in Excel
  first. The guard checks new package faults, not every schema rule.
- **Old undo entries without proof cannot be restored.** They need a matching checksum from
  the preceding save, and stay listed without one.
- **No save was tried on SMB or NFS.** One save on FAT32 was seen hanging in the system's
  call that swaps two files, and it never happened again.
- **Spans of a row written past its end.** With `SHEETS_STREAM=never`, `set`, `write`, `move` or
  `copy` beyond a row's last cell leaves its `spans` as it was (`1:5`, with a cell in H), which the
  streaming editor drops. It is a hint for readers; after column edits both drop it.
- **Languages of a sort** are Swedish, Danish, Norwegian and English. W after V in Swedish,
  and aa as Å in Norwegian, are as on the Mac; Excel on Windows was not asked, and is known to
  have had them otherwise. The library behind it has tables for more languages: one is added
  once Excel's order in it is known.
- **The new version's line** reaches nobody who runs only `script`, and a day without
  a network at the moment of the look waits for the next. `sheets update` replaces nothing on
  Windows, where a running program cannot be replaced at once.
- **A small file that unpacks to dozens of megabytes of XML** in a chart or its styles (100 KB can)
  is read whole at every edit, which takes half a minute. Nothing breaks. A bound would
  have to stand in each place that parses a part, and no real workbook seen comes near.
- **One place to hear of faults** of sheets' own: `Workbook.Fault` belongs to a version, and a
  program asks each. A function it sets once would do, when a program wants it: `Faulted`
  tells a fault from a refusal, and gives its stack.
- **Whether a rule of conditional formatting "above average"** compares to 15 digits, as a filter
  does, was not asked of Excel.
- **A number written `<v>28</v >` or as CDATA** is read rightly, and said to be one Excel
  would not open: that look at a file (`opens.go`) reads the text. No program is known to
  write either.
- **A rule `sheets cond` made over one range, and a copy that takes some of its cells and
  lands on others of it:** cells pasted over by ones outside the rule keep it
  (`cond B4:F8 bars`, then `copy F5:G7 C2`: D4 keeps its bar). Excel takes them out.
- `to finish:` lists twelve things (`--json` all). It reads messages in English only when
  `sheet redate` moves the month they name. Next to merged cells it speaks only of the
  stretch without them. A formula counts as stopping short where its range begins with the
  list and ends on its old last line; a print area that does is not named, as sheets has
  no command for one.
- `to finish:` does not say that new rows lack the outline level (`rows group`) of the
  rows they are modelled on, nor that a new column with its first few rows filled lacks a
  look (it needs most of the column).
- `to check:` judges a value by limits written out or in one cell, and by lists; what a
  check of one's own formula (custom) takes, it does not work out.
- `check` and `check --against` do not list what an earlier edit left to finish: only the
  report of the edit does. Finding it afterwards needs the lines added told from the two
  files, which `--against` works out for its own report.
- `chart set` changes the type only of a chart in the house style (`--house` brings
  another into it), and does not change a chart grouped with shapes, nor
  the newer kinds (waterfall, treemap, …), which it refuses by name.
- `check --against` does not compare the number formats of cells whose value held. A column deleted
  and another put in its place, as many as before, are cells changed.
- A chart finds a place clear of cells and other charts, not of pictures and shapes.
- Cells cut to another sheet are not recognised by `check --against`, which
  reports what read them as changed; the report after the move itself does.
- What Excel does with sparklines, protected ranges and drawings when cells are
  cut is not recorded: AppleScript cuts through the clipboard, a person's.
- Rows go through a pivot table or a what-if data table only whole, as in
  Excel. Deleting the table column a slicer is on is refused; Excel deletes the
  slicer.
- `sheet copy` leaves the copy's controls sharing one part with the first
  sheet's. Excel opens it.
- `check --against` takes a row typed at the end of the data for a row
  inserted, and flags a total that reaches past it (`=SUM(B2:B20)` over
  rows 2 to 9) as one that should have grown. Nothing moved; the formula is
  right.
- `sheet copy` copies the shapes and charts drawn on the sheet, but not pictures,
  controls and charts drawn with other parts (a picture, a theme of their own), and
  says so.
- `sheet copy --from` leaves embedded objects, ActiveX controls
  and slicers behind, and says so. A chart of a newer kind (a waterfall) that
  reads another sheet does not come: it cannot hold values of its own. A picture placed
  in a cell and a linked data type stay behind too (`#VALUE!` stands there), and say so.
- `cond --list` does not list the rules only Excel 2010 and later know (those a file has
  in its extension alone); they are kept, and `--clear` counts them.
- Excel tables filled from a query or an XML map, and tables a slicer filters,
  are not resized or made a range: Excel does it.
- Use Excel to move or delete either end of a 3-D reference and to replace
  part of a rich string. Copies leave VBA modules with their original sheets.
- Scripts cannot hide a table's header row, show outline levels by number, or
  delete a table with its cells; each says what to use instead.
- `fmt` leaves merged cells alone, and Excel tables keep their own table
  style; `fmt` only sets their number formats and widths.
- `render` approximates fonts and wrapping. It previews in-cell PNGs and JPEGs.
  Large or unsupported pictures keep their labels and are listed as omitted.
- openpyxl drops the Excel 2010 extension that gives data bars their solid
  fill and negative colours; the bars survive as plain gradient bars. This
  is openpyxl's behaviour, noted in case a user reports it.

- **Was it said?** The fuzzer and `scripts/compare-builds.py` hold what an edit
  does to the file, not what its output says of it. A check of that would compare
  the cells moved, the lines hidden or shown and the formats changed with what the
  command names (`cmd/sheets/testdata/both/said.txtar` holds the known cases).
- **A formula naming a column its table lacks** (`=ROWS(Sales[Gone])`) is
  reported as unknown by `set` and `write`; Excel refuses to take it.
  `cols insert 'Sales[New]'` refuses it already.
- **`write --append` leaves empty rows at a table's end** when anything lies
  below the table in its columns (a value in A9 under a table A1:B5 with
  data to row 3: the new row goes to row 6). With nothing there it fills them
  first, whatever stands beside them.
- **A script timeout inside a JavaScript built-in.** The CLI exits without
  saving. Within a host program an uninterruptible call (such as a
  backtracking regexp) must return before the timeout can be reported.
- **A script's `removeDuplicates`, and a range's `delete("Up")` or
  `insert("Down")`,** move whole sheet rows, and refuse a range that does not
  span the sheet's used columns. Excel moves the range's cells alone, so what
  lies below the range moves in sheets and stays in Excel. `deleteRowsAt`,
  `addRows` and `write --append` move a table's own columns.
- **Rows in the own columns of a table under a filter in use** are refused where
  a hidden row is in the way and something stands beside the table, as Excel
  refuses them. (Folded rows and rows hidden by hand stay where they are, and the
  cells pass through them, as in Excel.)
- **A rule over a table and what stands beside it** parts as in Excel when rows
  come into the table's own columns or go. Still refused: one in Excel 2010's
  extension (it reads another sheet) whose references are relative, and one that
  would part into over 2,000, or reads ranges where over 200 rows go. A rule that
  stands and reads within the table, or on a plain sheet, and reads another row than its
  own (`=$A2<>$A1`) stays one rule, where Excel parts it (`rule-reads-within` in
  [excel-findings.md](excel-findings.md)). A column put into a table refuses a rule that also
  covers cells above or below the table: that was not asked.
- **Rows added with something beside the table take the full editor,** for only
  their columns move. On 150,000 rows one row takes about as long as any other
  edit there (some 7 s and 1 GB, where streaming takes 1 s), and so does
  deleting. A table with nothing beside it streams, unless something reads an
  empty cell beside it, which has to stay where it is.
- **A range over the table and further columns** (`=SUM(D!A1:H40)`), with
  nothing beside the table, grows with rows an append puts in; Excel, moving
  the table's cells alone, leaves it. Rows deleted leave it as Excel does.
- **A chart or picture alone beside a table** (no cell there) moves or grows
  with the rows an append puts in above a total row or notes; Excel leaves it.
  Where cells stand beside the table too, it stays.
- **The undo journal's 1 GB** is counted once a round. Versions that `undo` or the
  limit of 20 let go of while the oldest are being dropped are not taken off, so a
  few more may go than had to; after a day all is counted again. Every edit would
  have to write down what it lets go of.

## A workbook held open

- **Seconds in long histories.** On a workbook of 44,000 formulas, taking out one of
  the first two of six changes takes 2.3 s, as the sort and the script after it are run
  again; a script of three commands takes 1.1 to 1.3 s. What would close them:
  - a sort made again knows from its first run which rows it is about and what each
    comes to: with one key changed, it can place that row anew instead of reading,
    sorting and writing all of them;
  - a script's commands each end in a whole version of the workbook: those between
    could share one, and only the last work out what the formulas come to;
  - versions after the change taken out whose cells no formula of it reaches could be
    taken over as they are, led by the way, instead of made again.
- **Saving outside the CLI.** A program writes the bytes it gets itself.
  A package method to save only if the file still matches could share the CLI's claim.
  On disks without file locking, only commands in the same process wait for each other.
  The save still checks the file. Without exclusive rename or hard links a newly
  created file can be seen while it is being copied.
- Reads within a batch may require intermediate calculations.
- **More refused than has to be.** Once rows stand in another order, a formula that
  reads one of them from elsewhere, and a cell beside them with an empty column between
  (a rate), are refused, as nothing says whether the place was meant or the row. A
  program that asks the person which it is could pass the answer on (`Again` takes
  none today). So is a command about cells beside the rows of which some held something
  when the rows were sorted and others not, and one that would come upon such a cell:
  a look on a column with one old remark in it. A formula that reads a name for some of the rows is refused too, also
  where the name was given by a change that goes along.
- **A stored history ends at the first change that comes out otherwise** after an update.
  Those after it could be kept as one step, from what the program saved.

## Range operations and CSV (step 5)

- `copy` and `move` carry conditional formats and validations, whoever made
  them. What Excel does with them in a `move` was not asked (AppleScript cuts
  through the clipboard, a person's).
- Values already in cells that `copy --format` gives a validation are not held
  against it; values written are.
- Moving cells into, out of or within an Excel table is refused (`sort`
  works within one). Excel would rewrite the table's structured
  references as cells move in or out.
- `sort` orders text as Excel does for case and accents (é next to e),
  but not Excel's "word sort", which ignores hyphens and apostrophes.
  Sorting by colour, by custom lists, or left to right is not offered.
- A hyperlink spanning several cells must move whole. Notes with picture fills
  or custom shapes may need Excel to move across sheets.
- CSV values are edited as they are (`xlsx.Values`), by the full editor's own
  rules. What is not native to it (a formula, `copy`, `move`, `fill`) replays the
  edits in the full editor. These refuse text over 32,767 UTF-16 units.
  Control characters are escaped in workbooks.
- `do` on a CSV reads and writes it again in memory for each command: ten edits
  of a 200,000-row file take about 11 s, where one takes 1.2.
- A CSV file whose rows end in a bare CR (Macs before 2001) is read as one row.
- A tab or `|` file with `1,5` in it is read as text there: its commas may be
  decimal, or part of a list. It is written back as it was.
- `convert --like` cannot tell rows of equal values apart: the first are taken
  for the first. A changed row is taken for the one it shares most values with; where
  a gap has thousands of changed rows and one was deleted too, for the next one, so a
  value may get the look of another row's.
- `Why`, asked of a total before its cell was, finds the first unknown result among the
  first 3,000 formulas in microseconds. It takes what `Cell` takes (about 0.7 s on
  100,000 rows), and again after each edit, where the first unknown comes further down:
  `=SUM(A:D)`, where a whole column of known formulas comes before the one with an
  unknown. So does a total asked right after `Open` with no `Ready`, and one in a
  workbook with a circular reference anywhere, or that reads another workbook.
- `query` loads the tables it names anew each time (about 1 s for 100,000 rows),
  and reads at most ten workbooks in one statement. `--table` names cells of the
  query's own workbook only.
- `render` draws .xlsx only; a CSV file has no formatting to draw.

## Filters and series

- **By a cell's colour or icon,** and by the day it is (`today`, `last week`,
  `year to date`): not offered. One the file holds stays, and sheets says it does
  not judge its rows.
- **Sorting under a filter, and deleting shown and hidden rows at once:** Excel
  touches the rows shown alone. sheets refuses, and gives the command that clears
  the filter.
- **`copy`, `clear`, `fill`, `style` and the rest over rows a filter hides** take them
  in, and say how many cells of them (`out of sight:`); Excel passes over them.
- **A total right below a filter:** Excel takes it in as a row when a filter is
  applied again. sheets stops at one, and says so.
- **A list without some values** (`not in`): to take one line off a long list a program
  names all the others, 200,000 of which take most of a second.
- **Advanced filters** (criteria in cells) are Excel's to make. One that is there is
  kept.
- **Growth** (2, 4, 8) as a series, Excel's custom lists beyond months and weekdays,
  their names in other languages, and `autoFill` in scripts are not there.
- **`> co-op`** and other texts Windows and the Mac order apart are refused as a
  condition.

## Streaming edits (step 6)

- Streaming covers writing values, inserting and deleting rows,
  appending to a table and sorting. Everything else hands the session to the full
  editor, which loads the workbook into excelize. Column edits are the
  next candidate: every formula, merge, rule and table column would move
  sideways, as rows already do.
- Row edits on a sheet holding dynamic arrays (spills), and any write in
  a workbook holding them, go to the full editor, which lays spilled
  results out (spill.go). Streaming them would mean writing new cells
  into rows as the sheet streams past.
- What an edit of a large workbook costs is under Large files.

## Large files

What editing a large workbook costs, measured on 2026-12-23 with
`scripts/measure.py`'s files (200,000 rows by 12 columns, 100 MB of sheet XML)
and a processor profile of each. Nothing here is built; the shares hold, the
seconds are those of a busy laptop. What a program that holds a workbook waits for is
measured by `go run ./internal/instant`, in about a minute.

**One cell set** (`set`, streaming): 4.7 s of processor time, 0.7 GB.

| Step | Share | What it is |
|---|---|---|
| Reading | 14% | unpacking the sheet, and storing 2.4 million cells |
| The edit, formulas, writing | 23% | one pass: unpack, copy the rows, pack; formulas are 2% |
| Checking that Excel will open it | 10% | a scan of the sheet as it will be saved |
| Comparing, for the change report | 40% | the sheet is unpacked again, before and after, for the features and for the lines |
| Garbage collection, and the rest | 13% | |

A third of it all was unpacking the same sheet, five times over. Since 2026-12-24 the
change report unpacks each version once for the features and the lines, the stamp that
vouches for the results is summed as the cells are read, and a save unpacks,
rewrites and packs at the same time. What is left of it: the check that Excel will open
the file, and the comparison, read the sheet once more each; they could take
what the save wrote. Memory is the parsed cells (130 MB), the sheet unpacked
twice (200 MB) and both packages.

**A CSV file held by a program** is read anew for each typed cell, where a workbook's
next version comes of the one before.

**A column inserted** (the full editor; styling and `copy` go the same way):
55 s, 3 GB.

| Step | Share | What it is |
|---|---|---|
| Reading | 20% | excelize decoding the sheet with encoding/xml; sheets' own reading is 2 to 4% |
| The edit | 10% | excelize moving cells |
| Formulas | 11% | setting up results for a workbook without any |
| Writing | 25% | excelize encoding the sheet twice, for a look at it and for the save |
| Comparing | 5% | |
| Garbage collection, and the rest | 29% | every cell is a struct of excelize's, with strings of its own |

Inserting and deleting columns while streaming is what would change this.

**Sorting** streams since: 2 s of processor time at 20,000 rows, 19 s and 1.5 GB at
200,000. In the full editor, where a sort the streaming one does not take still goes,
20,000 rows took 23 s, 61% of it in `FindUnfinished`: `finisher.run` walked the whole
column for each separate cell written. Remembering the runs it has walked would make
that one walk.

**Filtering** streams since, a table's filter too: a filter chosen, changed, judged
again, cleared or taken off costs, on 100,000 rows by 12, about three times a first
typed cell, a tenth of what it did. The full editor filters after another edit of the
same session, and where a result it changes is an array's.

**`do`** can combine chart additions and runs of row or column inserts on one sheet,
even at different positions. Where an intermediate result or layout can matter
(e.g. affected tables, merges, filters, arrays or formulas using names), each
insert can still cost a pass over the workbook.

**Reading** holds every cell in 48 bytes, which is most of what a command that
looks at a large file takes (about 200 MB of 2.4 million cells). A sheet that
has something in column XFD of every row would need 800 KB a row; one such cell
is fine.

**`info` and a first `render`** take 1.3 to 1.6 s and 2.0 s on such a workbook (on a
busy laptop), and a render 0.7 to 0.9 s once the parse is cached. What stands
in the way is the one read of the whole sheet: unpacking 100 MB of XML is a third
of it, and its cells the rest. `render` unpacks the sheet a second time for the
rows it draws, about half a second. A render that never read the rest would have to give up
knowing the used range, and results that formulas elsewhere give.

## Left of what an edit leaves to finish

- **A name and a range one formula pairs** (`=SUMPRODUCT(Units,B2:B9)`), both
  outgrown: each is said with `to check:`, for either alone would give an error.
  One command doing both needs `sheets do` in the line.
- **Large workbooks.** A command that writes a formula, a name or a value is
  tried on the workbook in memory, up to 2 MB of sheet XML an edit. Beyond that
  it is printed only where its form and what reads the cell rule out harm (a lone
  `SUM` nothing reads); the rest is said with `to check:`.
- **`chart set --y`** gives a series another range and takes its categories
  along, but not a bubble chart's sizes or custom error bars.
- **A chart grouped with other drawings** has no command: sheets does not take
  groups apart.

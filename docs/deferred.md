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
  Until then installing needs a Go toolchain.
  - **The cost, from the 2026-11-18 review:** "reach for it first" is not
    possible while installing needs Go. A `uvx` or pip wheel would put
    sheets beside Python, where the position wants it.
- **WebAssembly.** Cut (2026-11-18, the review): the engine compiled for a
  browser that computes. Nothing in the reference workflows needs it.
- **Better-looking charts.** Parked by the owner (2026-10-23). The plan when
  it comes up: write the chart XML ourselves rather than use excelize's
  chart API, so the house dataviz style (thin marks, recessive axes, direct
  labels) is fully ours.

## Larger pieces of work

- **The rest of Excel's functions.** The engine (`internal/engine`)
  computes about 270; the others are unknown, so their results wait for
  Excel. Missing are mostly statistical distributions (NORM.DIST, T.DIST,
  BINOM.DIST, ...), engineering (BIN2DEC, IMSUM, BESSEL...), bond pricing
  (PRICE, YIELD, COUP...), the database functions (DSUM, ...), matrices
  (MINVERSE), EXPAND and ARRAYTOTEXT (whose answers are there: `cases/expand.txt`). Over 800 real workbooks they barely occur: CELL (15
  formulas) and FILTERXML (8) are the only ones seen. Each new function
  needs Excel's answers in `internal/engine/testdata/excel`.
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
- **TEXT in Excel's language.** `TEXT(A2,"mmmm")` gives English month and
  day names; Excel writes them in its own language (186 cells of the
  corpus, mostly Spanish). The file does not say which language Excel
  used, so the result stays English.
- **Text read by Excel's language.** Text like `1,200` or `03/05/2026` is
  read as a number or date differently by language, so a result
  depending on it is unknown. A `--locale` setting could make it known.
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
- **Drawing conditional formats in `render`.** `render` draws cell styles,
  banding and Excel table styles, but not highlight rules, colour scales,
  data bars or icons. Cell-value rules, scales and bars could be drawn from
  the stored values; formula rules need the calculator inside the
  renderer, which is why it was deferred. Agents use `cond --list` to
  check instead.
- **OpenDocument (.ods).** The format seam (`internal/grid`, `internal/book`)
  is there, and CSV now uses it; .ods needs a reader and a writer.
- **Custom house styles.** The presets (`default`, `finance`) are built in.
  They are shaped so a config file (TOML) could override them per project.

- **Making pivot tables.** One that is there is kept and follows edits; sheets makes none.
  A summary by formulas (SUMIFS, GROUPBY, PIVOTBY) covers what was asked for
  so far.

## Smaller gaps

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
- `chart set` does not change a chart's type, nor a chart grouped with shapes, nor
  the newer kinds (waterfall, treemap, …), which it refuses by name.
- Cells cut to another sheet are not recognised by `check --against`, which
  reports what read them as changed; the report after the move itself does.
- What Excel does with sparklines, protected ranges and drawings when cells are
  cut is not recorded: AppleScript cuts through the clipboard, a person's.
- Rows go through a pivot table or a what-if data table only whole, as in
  Excel. Deleting the table column a slicer is on is refused; Excel deletes the
  slicer.
- `sheet copy` leaves the copy's controls sharing one part with the first
  sheet's. Excel opens it.
- `write` and `set` keep a typed error code (`#N/A`) as text; Excel makes
  it an error value. Errors already in a file stay errors when copied,
  moved or sorted.
- `check --against` takes a row typed at the end of the data for a row
  inserted, and flags a total that reaches past it (`=SUM(B2:B20)` over
  rows 2 to 9) as one that should have grown. Nothing moved; the formula is
  right.
- `sheet copy` copies the shapes drawn on the sheet, but not charts, pictures
  and controls, and says so.
- `sheet copy --from` leaves pivot tables, embedded objects, ActiveX controls
  and slicers behind, and says so. A chart of a newer kind (a waterfall) that
  reads another sheet does not come: it cannot hold values of its own. A picture placed
  in a cell and a linked data type stay behind too (`#VALUE!` stands there), and say so.
- `cond --list` does not list the rules only Excel 2010 and later know (those a file has
  in its extension alone); they are kept, and `--clear` counts them.
- Excel tables filled from a query or an XML map, and tables a slicer filters,
  are not resized or made a range: Excel does it.
- A pivot table keeps a source by name: `table rename` rewrites it, and
  `table remove` leaves it naming a table that is gone, and says so.
- Scripts cannot hide a table's header row, show outline levels by number, or
  delete a table with its cells; each says what to use instead.
- `fmt` leaves merged cells alone, and Excel tables keep their own table
  style; `fmt` only sets their number formats and widths.
- `render` stands other fonts in for Calibri, so widths and wrapping are
  approximate.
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
- **A `do` of many lines works out each.** Twenty `set D!C10 5` lines on 45,000 formulas,
  3,000 of them `SUMIF`s over the column that changes, took 35 s, and one `set` with the
  same twenty cells 2.3 s: each line ends in its own results. Until lines share one
  reckoning, where nothing between reads a result, give cells to one `set`.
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
- A note that moves gets a fresh note box: a custom size, or a note set to
  always show, is reset. A hyperlink over a range moves as a link on its
  first cell.
- CSV files are edited through an .xlsx workbook in memory, so editing a
  large CSV costs what editing an .xlsx of its size does (see streaming).
- `render` draws .xlsx only; a CSV file has no formatting to draw.

## Streaming edits (step 6)

- Streaming covers writing values, inserting and deleting rows and
  appending to a table. Everything else hands the session to the full
  editor, which loads the workbook into excelize. Column edits are the
  next candidate: every formula, merge, rule and table column would move
  sideways, as rows already do.
- Row edits on a sheet holding dynamic arrays (spills), and any write in
  a workbook holding them, go to the full editor, which lays spilled
  results out (spill.go). Streaming them would mean writing new cells
  into rows as the sheet streams past.
- The target was about 2 s and 300 MB for a one-cell edit on a
  200,000-row file. It takes 1.2 s with the parse cache warm and 3 s
  cold, in 0.7 GB: the parsed grid of the whole workbook is held in
  memory. A reader that keeps only the edited sheet's formulas and the
  cells formulas read would bring memory down.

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

# sheets: guide for agents

`sheets` reads, writes and formats .xlsx files, and reads and edits CSV.
Its output is compact and sized for your context. Start with an overview and drill down; never dump
a whole sheet. Output ends with a `next:` line, a suggestion, or after an
edit with `to finish:` lines: run those commands, or the edit is half done.

## Reading

    sheets info book.xlsx                 # sheets, used ranges, tables, charts, named ranges
    sheets peek book.xlsx [Sheet]         # one line per column: type, range, distinct values, formulas
    sheets read book.xlsx Sheet!A1:F20    # cells, with row numbers and column letters
    sheets find book.xlsx "acme"          # matching cells with their column header
    sheets query book.xlsx 'SELECT ...'   # SQL over the tables
    sheets render book.xlsx Sheet         # a PNG of the sheet, to look at

- `peek` output stays the same size whether a table has 10 rows or a
  million. Use it before `read`. Past 60 columns it gives the command for the rest.
- Two-row headers (Q1 over Units and Revenue, Q2 over Units and Revenue)
  name columns `Q1 / Units`, `Q1 / Revenue`, ...; `peek` says
  `header rows 2-3`. Use those names in `--as`, `query` and `--append`.
- `info`, `peek` and `read` flag hidden rows and columns (`hidden rows 5:9`)
  and groups (`grouped rows 5:9 (folded)`), and filters in use
  (`filtered: State = Open · 4 of 8 rows shown`). Hidden cells are still read and counted,
  by `query` too, which says so: the filter's condition belongs in the `WHERE`.
- In `peek`, formulas are shown once per column as a pattern, with `{r}` for
  the current row: `=D{r}-E{r}` means every row computes D minus E. A column
  listing several patterns has inconsistent formulas, which is worth checking.
- `read` prints at most 50 rows (`-n` to change) and 30 columns
  (`--max-cols`), then gives the command for the next page.
  `--formulas` shows formulas instead of values.
  `--format tsv|csv` gives plain data, numbers with every digit, all of the range unless
  `-n` says less; `--json` works on every command, and pages as text does.
- Values print plainly: ISO dates (2026-07-01), percentages with % (12.5%),
  numbers without thousands separators, TRUE/FALSE, error codes like
  #DIV/0!. Numbers show up to 15 significant digits, without the noise of
  binary arithmetic (24836587.21, not 24836587.2099999); the file keeps
  every digit. Time that counts on is in the unit Excel shows it in: an hour and a half is
  90:00 as `[m]:ss` and 5400 as `[s]`. CSV, `--json` and queries have it as hours, minutes and
  seconds (1:30:00), which is how to type it.
- Formula results come from the file. When `sheets` saves, it recomputes
  every formula the change reaches with its own calculator and stores the
  result, so pandas, previews and other tools read current numbers, never
  stale ones. The calculator follows Excel: tested on 68,000 formulas of
  800 workbooks Excel saved, it gives Excel's result for 99.8% of those it
  computes. It does about 270 functions, among them XLOOKUP, FILTER, SORT,
  UNIQUE, LET, LAMBDA with MAP, REDUCE, SCAN, BYROW, BYCOL and MAKEARRAY,
  GROUPBY and PIVOTBY, REGEXTEST, REGEXEXTRACT and REGEXREPLACE, TREND and
  LINEST, the financial ones (NPV, IRR, PMT, XIRR), table references
  (`Sales[Units]`, `[@Price]`) and array arithmetic
  (`SUMPRODUCT((A2:A9="East")*B2:B9)`).
- `?` marks a formula with no result yet, with the reason: a function the
  calculator lacks (CELL, statistical distributions such as NORM.DIST, bond
  pricing), a pattern it does not follow (look-ahead `(?=…)`,
  back-references `\1`), cells of another workbook the file keeps no
  values of, or a formula reading one. Excel computes it on open. A
  result that depends on Excel's language is not guessed either: text
  such as `1,200`,
  `1.5`, `03/05/2026` or `May 2026` reads as a number or date differently
  in other languages, so a formula computing with it is left to Excel.
  So is `TEXT` with month or day names (`mmmm`, `ddd`), `AM/PM`, a locale
  tag other than `[$-409]`, or another language's codes (`ÅÅÅÅ`), and a
  criterion holding a date as text (`"<1/2/2020"`). A code kept as text (`2.3`,
  `1.10`) works as a criterion; keep such a column all text, as `2.30` against
  `2.3`, or against a number, depends on the language. Write numbers and ISO
  dates as values, and the calculator computes. Nor is a result that
  hangs on how Windows and the Mac order text, where they differ: which
  of `co-op` and `coop` sorts first (`e-mail` before `fax` is known).
  Circular references are reported and get no result.
- A formula reading another workbook (`[1]Rates!B2`) is computed as Excel
  does with that workbook closed: from the values this file keeps of it.
  Its tables are `#REF!` then. A result Excel stored stays, whatever the
  kept values say, until an edit touches the formula or what it reads. In
  a file that asks Excel to recalculate it may be out of date, so there it
  stays in the file and reads as `?`.
- A report laid out in sections under one header (a heading row such as
  `West`, its lines, a subtotal; then `North`, ...) reads as one table:
  `info` lists the sections, and `query` and `lint` take in all of them.

## SQL queries

    sheets query book.xlsx --schema
    sheets query book.xlsx 'SELECT Region, SUM(Revenue) AS Revenue FROM Sales GROUP BY Region ORDER BY 2 DESC'
    sheets query book.xlsx 'SELECT _row, * FROM Sales WHERE Units > 100'
    sheets query book.xlsx 'SELECT ...' --into Summary        # write the result as a new table

- Every table `sheets` detects is a SQL table (SQLite dialect) named after
  its sheet (`Sales`; a second table on that sheet is `Sales_2`) or its
  Excel table name. Columns are the header labels; quote names with
  spaces: `"Order ID"`. `--schema` lists tables and columns with types.
- A report in sections is one table of every section's lines, with a
  `_section` column holding each line's heading (`West`), so
  `WHERE _section = 'West'` or `GROUP BY _section` work. Subtotals and the
  grand total are left out.
- Numbers are numbers (percentages as fractions: 12.5% is 0.125; time that counts
  past a day, 36:00, as days: 1.5). Dates are ISO text, so `date()`, `strftime()` and
  comparisons work. TRUE is 1, a blank NULL. `_row`, there when you name it
  (`*` leaves it out), is the sheet row of a record, for going back to the cells.
- It reckons as Excel does, not as SQLite: `1/2` is 0.5, and a text among numbers (`n/a`)
  is no 0: sums, averages and comparisons leave it out, a sort puts it after the numbers
  whichever way it goes, and a note says so. `COUNT(Score)` counts it, `COUNT(Score+0)` does
  not. So `GROUP BY Units/10` goes by fractions: `CAST(Units/10 AS INTEGER)` is for tens.
- **A cell without a value is NULL to the SQL, and named:** an unknown result shows as `?`, an
  error as itself, and a note lists the cells (`no_value` in `--json`, with `at`
  where a null stands for one; the rest is in `columns` and `rows`). A sum over such a column
  leaves them out: a part, not the whole. So `--into` refuses it, until the cells
  have values or you say `--leave-out-unknown`.
- Total rows are left out, and a note says which. A row is one by its figures, sums of
  the rows above, or by a label that says Total and no more: a customer called
  Total Energies stays in. The note gives a figure of such a row that is not the sum of
  those above: look whether the total is wrong, or the row a record.
- A result over 100 rows prints nothing as text and fails, so that no part
  passes for the whole: `--format csv|tsv|json` gives every row and every digit, `--limit` as
  many rows as it says.
- A query only reads: UPDATE, DELETE and INSERT fail. Change cells with `set`,
  `write`, `replace` or `rows delete`, or write a result with `--into`.
- `--into Sheet` replaces that sheet with the result, `--into Sheet!C5`
  writes it at that cell. Columns named like a source column keep its
  number format.
- `--with prices.xlsx` reads another workbook beside it (again for more, a
  CSV file too), by its file's name, or by one given: `--with old=jan.xlsx`.
  Its tables are `prices.List`; a table named alone is the first file's, or
  that of the only workbook that has it. Nothing is written to the others.

      sheets query orders.xlsx --with prices.xlsx 'SELECT o.Item, o.Units * p.Price AS Total FROM Orders o JOIN prices.List p USING (Item)'

- Prefer `query` over reading rows to aggregate, filter or join: the
  answer is a few lines whatever the size of the table.

## References

`Sheet!A1:C9`, `Sheet` (its used range), `A1:C9` (first sheet), whole
columns `Sheet!A:C`, whole rows `Sheet!5:20`. Sheet names with spaces need
no inner quotes: `'My Sheet!A1'` is fine (the outer quotes are for the
shell).

`set`, `style`, `cond` and `validate` also take table references in Excel's
syntax, named by a sheet holding one table or by an Excel table, so you
need no column letters: `Sales[Revenue]` (the column's data rows),
`Sales[[Units]:[Revenue]]`, `Sales[#Headers]`, `Sales[#Totals]`,
`Sales[#All]`, `Sales[[#Totals],[Units]]`.

Inside formulas, Excel reads `Sales[Revenue]` only as a column of an Excel
table (Insert › Table). So when `Sales` is a sheet's table rather than an
Excel table, `set` and `write` write the range it stands for:
`=SUM(Sales[Revenue])` is stored as `=SUM(Sales!$D$2:$D$61)`. A formula
naming a table that does not exist is refused.

## Writing

    printf 'Date\tAmount\n2026-07-01\t$1,200\n' | sheets write book.xlsx Sales!A1
    sheets write book.xlsx Sales --append -i rows.json
    sheets set book.xlsx Sales!F2 '=D2*E2'
    sheets set book.xlsx 'Sales!F2:F500' '=D2*E2'    # fill down: F3 gets =D3*E3
    sheets set book.xlsx 'Sales!F2:F500' '=D{r}*E{r}' # the same, with {r} = the row
    sheets set book.xlsx 'Sales[Revenue]' '=D{r}*E{r}' # a table column's data rows
    sheets set book.xlsx Summary!B1 'Q3 total' Summary!B2 '=SUM(Sales!F:F)'

- The file and sheet are created when missing.
- `set` takes a table reference (`Sales[Revenue]`, see the addresses
  topic) for exactly a column's data rows, its total row left alone. The
  column needs its header first. A range past the data fills empty rows,
  where a formula reading them gives errors.
- Input for `write` is TSV, CSV or JSON. JSON can be an array of arrays, or
  an array of objects whose keys become the header row. The format is
  detected automatically.
- Values are typed from their text: `2026-07-01` is a date,
  `2026-07-01 13:30` a datetime, `12.5%` a percentage, `$1,200.50` or
  `250 kr` currency, `1,234` a number, `TRUE` a boolean, `=...` a formula.
  Ids stay text: leading zeros (`007`), more than 15 digits without a
  decimal point, digits around a bare `E` (`12E5`, which Excel would make
  1200000). Decimals of any length and exponents with a sign or a point
  (`1e-7`, `1.5E10`) are numbers, and so is every number of JSON: give ids
  there as strings (`"007"`, `"12"` and `"TRUE"` in JSON stay text). An error typed as
  Excel spells it (`#N/A`) is that error. A text left among numbers is warned of. Prefix
  with `'` or pass `--raw` to force text (else the code `2.10` is a number).
- Only ISO dates are recognised: `07/01/2026` stays text, because it means
  July 1 in the US and January 7 elsewhere. Convert dates to `YYYY-MM-DD`
  before writing.
- Numbers use a decimal point. `1,5` (a decimal comma) stays text; `1,500`
  is fifteen hundred. Convert European-style numbers before writing.
- `--append` adds rows to a table: an Excel table by its name, or the
  sheet's, whose headers the first input row (or the JSON keys) names, in
  any order. Where several could be meant it refuses and lists them. Rows go
  above the total row (whose sums then cover them), or below the table,
  moving notes under it down; what stands beside it stays. Its charts and
  formulas covering a column whole (`=SUM(Sales!$D$2:$D$61)`) take them in.
- Appended rows get the formulas of the columns that compute, as Excel
  fills them: an Excel table's calculated column, or a column whose last
  rows hold one formula filled down. Give only the input columns; a value
  you give for a formula column is kept. The output names the columns it
  filled.
- New cells take the look of the rows above them, as in Excel: appended
  rows, and cells typed (`set`, `write`) right below a table, or a plain
  range whose last three rows (or four of five) look alike. Typed below a
  plain range they get side borders at most, and a total its column's number
  format alone. Where that is not as Excel does it, the output says so
  (`unlike Excel: Data!C7 left empty, where typing fills down =B{r}*2`). An Excel table takes in a row typed right below it,
  and a header typed right of it.
- **A typed value keeps a format someone chose** (`0.00`, `dd/mm/yyyy`, any
  custom code), as in Excel. `0%`, `h:mm`, `mmm-yy`, scientific, fraction and
  accounting formats give way to another kind of value. Where the kept format
  hides or changes what you typed, a line says what it shows (`46204.00` for a
  date, `500%` for a 5) and gives the command that shows it. In a cell formatted
  as text (`@`), what you type is text, which sums leave out: give it a number
  format, then write it again.
- **Cells out of sight:** a line says how many of the cells an edit changed, by a
  value, a look, a rule or a note, nobody sees, and what hides them: a filter, a
  fold, a hand, a hidden sheet
  (`out of sight: 12 cells changed (A3, B3, …) on Sales, rows 3, 5, hidden by the filter on A1:C13`),
  with the command that shows them. Excel's own commands pass over the rows a filter hides;
  sheets changes the cells you name. `--json` has them in `change.out_of_sight`.
- **Protected sheets:** sheets changes locked cells too, and a `warning:` says what
  Excel would have refused: the cells, or rows and columns put in or deleted.
- `--clear` empties the sheet first.
- In formulas, `{r}` stands for the row the value lands on. `=C{r}*D{r}`
  written to row 7 becomes `=C7*D7`. This is the notation `peek` prints,
  and it works with `--append`, where you don't know the row in advance.
  `{r-1}` and `{r+1}` work too.
- TSV input keeps backslashes as they are (so `C:\new` stays intact). For
  values that contain tabs or newlines, use CSV or JSON.
- Formulas are evaluated right away. The output shows a few values, every
  formula error (with the cell), and formulas the calculator cannot
  evaluate. Check it.
- **`to finish:`** names what an edit left unlike its neighbours, as Excel
  leaves it too, each with its command: borders, look or
  rules a new row or column lacks; a formula on any sheet, name, dropdown,
  filter or chart that stops
  before it; a copied month's rules with the old dates; a number
  among codes kept as text. None: nothing was found missing. A batch or
  script says it once, at its end; `--json` has `change.to_finish`.
- **`to check:`** names a value its cell's own validation refuses. Correct
  the value; ask before you change the check.
- Every command that changes a file ends with its change report, in under
  15 lines (in `--json`, the field `change`):

      change: 1 cell written, 3 values moved, 1 new error, 0 new unknowns, 0 features lost, lint +1 error
      moved: Data!D2 6 → 0, Summary!A1 33 → 27, Summary!A2 0.5 → #DIV/0!
      new errors: Summary!A2 #DIV/0! (was 0.5)
      lint: error-value 0 → 1: Summary!A2: 1 cell shows #DIV/0!

  A line before it says what look inserted rows and columns took, and from
  where. New cells that look like their column are not named; `formats:`
  lines name new cells whose number format is not their
  column's.

  It counts the cells the command wrote; the computed values it did not
  write whose results moved (the first five listed); formulas that show
  an error they did not show before (or, marked `no result stored before`,
  in a file that kept none, as openpyxl's); formulas whose result sheets cannot
  know now (`unknown:`, by reason); charts, validations, conditional
  formats, shapes, pictures, names, tables, sparklines, notes, links,
  filters, slicers, pivot tables, page breaks, protected ranges and
  scenarios lost (`lost:`), one left reading `#REF!` among them; the
  validations and conditional formats the command changed
  (`0 features lost (1 changed)`, and a `changed:` line: an edit, not a
  loss); and the lint findings that changed, by rule. A feature that went
  with its cells (`sheets move`, to another sheet too) or with its sheet
  is not lost. A value you did not mean to move, a new error or a feature
  lost is a mistake: fix it, or `sheets undo` (whose own report leaves the
  cells uncompared). The lint is compared only when the sheets hold up to
  512 KB of XML (about 3,500 rows of four columns): on a larger workbook it
  says `lint not compared` and `sheets lint` does it. The validations and
  conditional formats only when there are up to 1,000 of them (else
  `rules not compared`).
  `sheets check --against` gives the whole report.
- **Totals by one or more fields** (sales by brand and season, a pivot that
  stays a formula):

      sheets set plan.xlsx 'Sums!A1' '=GROUPBY(Plan!A1:B900,Plan!E1:E900,SUM,3)'
      sheets set plan.xlsx 'Sums!E1' '=PIVOTBY(Plan!B1:B900,Plan!A1:A900,Plan!E1:E900,SUM,3)'

  The first gives a row for each season and brand (columns A and B) with the
  units (E) summed; the second a row for each brand and a column for each season.
  The `3` says the ranges begin with headers, and shows them. After it come the
  totals (`2` for subtotals too), the sort (`-3` by the third column, largest
  first) and a filter (`Plan!H1:H900<>"Dropped"`). A function goes by its name
  alone (`SUM`, `AVERAGE`, `COUNTA`, `PERCENTOF`), several with
  `HSTACK(SUM,COUNT)`. The result keeps up with the data and grows by itself:
  leave the cells below and to the right free.
- **Which Excel has them.** GROUPBY, PIVOTBY, PERCENTOF, TRIMRANGE, references
  such as `A2:.A999` and the REGEX functions need Microsoft 365; LAMBDA and what
  goes with it, Microsoft 365 or Excel 2024. An older Excel shows `#NAME?`. For a
  reader who may have one, write SUMIFS over a list of the keys instead.
- All Excel functions work, including XLOOKUP, IFS, TEXTJOIN, LET and
  LAMBDA. Type them as in Excel: `=BYROW(B2:D9,SUM)`,
  `=MAP(A2:A9,LAMBDA(x,x*2))`; sheets stores what Excel's file format wants.
  A LAMBDA under a name, for `=Margin(B2,C2)`, is a script's
  `workbook.addNamedItem("Margin", "=LAMBDA(price,cost,(price-cost)/price)")`.
  Functions that return several values (FILTER, UNIQUE, SORT,
  SEQUENCE, ...) are stored as dynamic arrays and spill: the file holds the
  whole result, as Excel saves it, so pandas and other readers see every
  value. Keep the cells below and to the right free: a result that would
  cover values is #SPILL!, as in Excel, and what you write into a spill area
  stays, while the array shows #SPILL!; emptying one of its cells changes
  nothing. A result over 300,000 cells is not
  filled in: it is `?`, as is what reads its cells, until Excel opens the file.
- sheets saves nothing Excel would not open: a command that would says which
  cell, why and what to do.
  Nor does it take a formula Excel would not let you type: over 8,192
  characters, a text in it over 255, or over 64 levels of functions.
- A formula you type is stored as Excel 365 stores it: one that computes
  over a range or an array where one value goes
  (`=SUM(IF(A2:A9>5,B2:B9))`, `=SUM(VLOOKUP({1;2},A1:B9,2,FALSE))`,
  `=A2:A9*2`) as a dynamic array formula, so Excel computes it whole; no
  Ctrl+Shift+Enter needed. `=A2:A9*2` spills, but not inside an Excel
  table (`#SPILL!`): give one result per row there. For the cell in the
  formula's own row alone, write `@`: `=@A2:A9*2`.
- Formulas are shown as Excel shows them, with that `@` where one that a
  program wrote for older Excel takes one cell of a range:
  `=VLOOKUP(@A:A,D:E,2,0)`. Keep the `@` when you write such a formula
  back; `replace --formulas` and a script's `getFormulas` do. Without it
  the formula takes the whole range, and may spill.
- A result that fills a whole column (`=B:B*2`) is #SPILL! in Excel below
  row 1, and stored as unknown: give the rows (`=B2:B99*2`), or `=@B:B*2`.
  Whole columns that end in one value (`=SUM(B:B*2)`) are computed, but
  for a few shapes (`=SUM(TAKE(B:B*2,3))`), which are unknown.
- SUBTOTAL and AGGREGATE leave out hidden rows as Excel does: SUBTOTAL
  101 to 111 and AGGREGATE's options 1, 3, 5 and 7 always, SUBTOTAL 1 to
  11 while a filter is in use on the sheet. `fmt` leaves a filter in use,
  and the rows it hides, as they are.
- A cell hidden inside merged cells (B1 of a merged A1:D1) takes no value:
  Excel shows only the first cell. Writing one is refused with the merge
  named; empty values there are skipped.
- Write data first, then `fmt`, then the styling asked for (`style`,
  `cond`, `validate`, `view`).

## Many changes at once: do

    sheets do report.xlsx <<'EOF'
    write Sales!A1 -i sales.csv
    set Sales!F1 Margin
    set 'Sales[Margin]' '=E{r}/D{r}'
    fmt
    style 'Sales[#Headers]' fill=lightblue
    cond 'Sales[Margin]' '< 0' color=red
    EOF

- One command per line, as on the command line without `sheets` and the
  file. Commands and flags are checked before any line runs. The file is saved
  once at the end as one undo step, even if the output pipe closes.
  An error stops the batch without saving. Each command sees the
  changes before it (`read` and `peek` in a batch show them).
- Keep edits to bounded ranges together. Reads, formula results, and
  changes to the sheet structure can require intermediate saves in memory.
  Prefer one range or block to many lines.
- Data for `write` comes from `-i file`, `< file`, or a here-document in
  the script (`write Sales!A1 <<END`, the rows, `END`).
- The batch ends with one change report (see the writing topic) for all
  its commands, from the file as the batch began: a value moved and moved
  back is not moved. A script reports the same way.
- `-q` prints of each command only what needs a look (warnings, errors, results
  unknown now, a sheet or file made, a command that found nothing to do, what a reading
  command gives), then what was saved.
- Use it whenever a change takes more than two or three commands.

## Scripts: Office Scripts

    sheets script book.xlsx report.ts               # also .js, -e 'code', or stdin
    sheets script book.xlsx report.ts --arg 2026     # main(workbook, 2026)

    function main(workbook: ExcelScript.Workbook) {
      const ws = workbook.getWorksheet("Sales")!;
      const rows = ws.getUsedRange()!.getValues();          // computed values
      const late = rows.slice(1).filter(r => (r[4] as number) > 30);
      ws.getRange("H1").setValue("Late");
      ws.getRange("H2").setFormula("=COUNTIF(E:E,\">30\")");
      return { late: late.length, check: ws.getRange("H2").getValue() };
    }

- For logic that commands do not express: loops, conditions, reshaping,
  reconciling. TypeScript or JavaScript, in Office Scripts' API
  (ExcelScript), as in Excel's Automate tab. Without `main`, plain code
  runs with the global `workbook`. `console.log` prints; what `main`
  returns is printed as JSON.
- Reads give what the cells hold now: values, and formula results the
  sheets calculator computes, the script's own changes included. A result it
  cannot compute is null, and named; what the script wrote after reading one is not
  saved without `--leave-out-unknown`. Dates read as serial
  numbers, as in Excel; `getTexts` gives what Excel shows. Writes take
  values as typed input: `"=SUM(A1:A9)"` is a formula, `"2026-07-01"` a
  date; a Date is written as its UTC date and time; null leaves a cell as
  it is.
- Saved once at the end, as one undo step, like `do`; a script that
  throws saves nothing and the error names its line. A read after writes
  costs a save in memory, so read what you need first, then write.
- What it has: `workbook.getWorksheet(s)`, `getActiveWorksheet`,
  `addWorksheet`, `getTable(s)`, `getNamedItem`; on a sheet `getRange`
  ("A1:C9", "B:B"), `getRangeByIndexes`, `getCell`, `getUsedRange`,
  `getFreezePanes`, `getAutoFilter`, `setName`, `copy`, `delete`; on a
  range values, formulas, texts, number formats and value types (get and
  set), `getCell`, `getRow`, `getColumn`, `getOffsetRange`,
  `getResizedRange`, `getEntireRow`, `getSurroundingRegion`, `clear`,
  `delete` and `insert` of whole rows or columns, `copyFrom`, `moveTo`,
  `getSort().apply`, `getVisibleView` (the rows a filter shows), `removeDuplicates`, `find`, `setHyperlink`, and
  `getFormat()` with font, fill, alignment, wrap, borders, widths. Tables
  are Excel tables, or a sheet's tables named as `query` names them
  (`Sales`, `Sales_2`): `getRange`, `getHeaderRowRange`,
  `getRangeBetweenHeaderAndTotal`, `getColumns`, `getColumnByName`,
  `addRows` (at the end, as `write --append`: above the total row,
  formula columns filled), `deleteRowsAt`, `getSort`; on an Excel table
  also `addColumn`, a column's `delete`, `setName`, `resize`,
  `setShowTotals`, `setPredefinedTableStyle` and `convertToRange`; a sheet has
  `getTable` and `addTable(range, hasHeaders)`, a range `group`, `ungroup`,
  `hideGroupDetails` and `showGroupDetails`. Names: `addNamedItem`,
  `getNamedItem(s)`, a name's `setFormula` and `delete`.
- Filters: `getAutoFilter()` of a sheet or an Excel table (`apply` with
  criteria, `clearCriteria`, `reapply`, `remove`), a table column's
  `getFilter()` (`applyValuesFilter`, `applyCustomFilter`, …).
- Not there: charts, conditional formats and
  validation (use `chart add` or `set`, `cond`, `validate` after the script).
  Positions count from 0, as in Office Scripts.
- No files or network; `--timeout` (default 1m) stops a runaway loop.

## Excel tables

    sheets table add book.xlsx 'Data!A1:E40' --name Sales --total
    sheets table resize book.xlsx Sales A1:F60    # the header stays where it is
    sheets table total book.xlsx Sales Units=average Net=sum   # --off takes it away
    sheets table rename book.xlsx Sales Orders    # formulas naming it follow
    sheets table style book.xlsx Sales medium9    # or none
    sheets table remove book.xlsx Sales           # a range again: its cells stay

- An Excel table (Insert › Table) has a name for formulas (`=SUM(Sales[Net])`),
  grows with what is typed below it, and fills its formula columns down. `fmt`
  gives a range the house style instead; make a table when asked for one, or
  when formulas are to read it by name.
- `table add` takes a range, or a sheet or one cell for the whole block. The
  first row is the header; `--no-header` puts one in. Header cells become text,
  each its own (`Column1`, `Price2`), and the output names what it changed.
  Merged cells in the range are unmerged, as in Excel, and each is named.
- Refused, as in Excel, with the reason: a range over part of another table, a
  name that is taken or could be a cell (`T1`), a table with no data row left.
- `table resize`: new rows get the formula columns' formulas, and what named a
  column left out becomes `#REF!`, which the output lists. A total row is part
  of the range.
- A total row moves the cells below the table down a row (`--off`, up), only in
  the table's columns, as in Excel. The output names them, and warns where a
  block beside them stayed: keep a table clear of what is below it.
- What reads a table's cells by address follows a total row put in or taken out
  and a resize: formulas, names, rules, charts, sparklines, and shapes that show
  a cell. What is drawn below the table moves with the cells there.
- `table remove` keeps values, results and look: formulas that named the table
  read its cells (`=SUM(Data!$E$2:$E$40)`), and rows its filter hid show.
- Columns are added and removed with `cols insert` and `cols delete` (below).

## Rows, columns and sheets

    sheets rows insert book.xlsx Sales!5 -n 3     # three empty rows before row 5
    sheets rows insert book.xlsx Sales!5:7        # the same
    sheets rows delete book.xlsx Sales!5:9
    sheets cols insert book.xlsx Sales!C
    sheets cols delete book.xlsx Sales!C:D
    sheets cols insert book.xlsx 'Sales[Net]' '=[@Price]*(1-[@Discount])' --before Margin
    sheets cols delete book.xlsx 'Sales[Net]'     # a column of an Excel table
    sheets rows group book.xlsx Sales!5:9 --fold  # also: ungroup, fold, unfold; and cols
    sheets sheet add book.xlsx Notes --after Sales
    sheets sheet rename book.xlsx Sales 'Sales 2026'
    sheets sheet copy book.xlsx Sales Backup
    sheets sheet copy book.xlsx Rates --from prices.xlsx   # a sheet of another workbook, or CSV file
    sheets sheet redate book.xlsx April --months 1   # a copied month's rules: dates and messages
    sheets sheet move book.xlsx Summary --first
    sheets sheet hide book.xlsx Backup            # and: show
    sheets sheet delete book.xlsx Old

- References follow the cells, on every sheet: formulas, names, merged
  cells, conditional formats, validations, filters and tables, and what else
  names a cell: sparklines, charts, the cell a check box or a shape is
  linked to, page breaks, protected ranges, scenarios, pivot tables' sources
  and places. A formula that pointed into deleted rows or columns becomes
  #REF!, as in Excel, and the output lists those formulas.
- What stays where it was, as in Excel, the output says: a link to a place
  in the workbook (`Data!C5`) keeps its address when that cell moves or its
  sheet is renamed (`sheets link` sets it anew). Deleting a filter's header
  row or the one column it is set on takes the filter off and shows its rows;
  with other columns filtered too, those judge the rows again.
- Refused, with the reason: rows or columns put in or deleted through a
  pivot table or a what-if data table (Excel refuses too; delete all of it,
  or none), and deleting the table column a slicer is on.
- A conditional format's or validation's formula is written for the first
  cell of its range (`=$D2=1` over A2:F50). Deleting that first row keeps
  the formula reading each cell's own row, as Excel does.
- Chart data ranges and Excel tables (Insert › Table) move with their
  cells too. Deleting an Excel table's header row or all of its data rows
  is refused with the reason. Deleting its totals row leaves a table
  without one.
- **Groups** (Data › Group): `rows group` puts rows one level deeper (seven at
  most), `--fold` hides them, `rows fold` and `rows unfold` close and open them.
  The row that sums a group up is the one below it; `--summary above` sets that
  for the sheet. Groups side by side at one level are one group: folding one
  folds both, and the output names the whole. Unfolding shows rows hidden by hand
  or a filter too, and names them. Rows put in take the level of the row above and show; rows
  copied or moved whole bring theirs along. Totals by `SUBTOTAL(109, …)`, as in
  a table's total row, leave folded rows out, as in Excel.
- Inserted rows take the look of the row above, inserted columns that of
  the column left, as in Excel, with only the borders both neighbours
  share: at a block's edge a `to finish:` line gives the rest. A row inserted just below a header
  looks like the header, and the output says so, with the command that
  gives it the data's look.
- `cols insert` with `'Table[New column]'` adds a column to an Excel table
  (at its end, or `--before` a column), its formula filled down and in
  every row added later. Only the cells in the table's rows move, as in
  Excel. It is refused, and nothing changed, where that would cut another
  table, a merge, an array or a rule in two, or where the formula names a
  column the table lacks. `Sales!C` moves the whole sheet's columns, and
  the table takes the new one as `Column1`.
- Renaming a sheet updates every reference to it, including in charts.
- `sheet copy` gives the copy names of its own for those that read the sheet, as
  in Excel, so `=SUM(Vals)` there reads the copy; the output names them. Its Excel
  tables come along under new names, as in Excel (`Sales3`), and the copy's
  formulas read them.
- `sheet copy --from` brings a sheet looking as it does there: where the themes
  differ, its colours no longer change with this one's. A formula that reads
  another sheet of its workbook becomes the value it shows, and the output says which.
- `sheet delete` refuses while formulas elsewhere still refer to the sheet,
  and lists them. `--force` deletes anyway; those references become #REF!.
- `sheets name book.xlsx Rates!B2 Tax_Rate` names a cell or range, for
  formulas to use (`=[@Price]*Tax_Rate`); a name that exists moves there.
  `--rename Tax_Rate VAT` changes every formula, rule, chart and name that
  uses it, but not text (`INDIRECT("Tax_Rate")`), which it lists.
  `--delete VAT` refuses while it is used; `--force` leaves `#NAME?`.
  `--list` shows all names; `--sheet Sales` is for a sheet's own.
- Excel table column names follow their header cells, as Excel requires:
  changing a header renames the column, and an emptied header becomes
  `Column1`. Formulas naming the old column (`Sales[Units]`, `[@Units]`)
  are rewritten to the new name, as Excel does.
- `write --clear` and `query --into` refuse a sheet holding an Excel
  table (`table remove` first).

## Filters: show only some rows

    sheets filter book.xlsx Sales 'State = Open' 'Units > 100'
    sheets filter book.xlsx Sales 'Region in North, South'   # joins the others; --replace has it alone
    sheets filter book.xlsx Sales                 # what is filtered, how many rows show
    sheets filter book.xlsx Sales --clear State   # or --clear: every row shows again
    sheets filter book.xlsx Sales --reapply       # after values changed
    sheets filter book.xlsx Sales --off           # the buttons too

- As Excel's filter buttons: the other rows are hidden, not deleted, and a
  person sees the choice in the button. The target is a sheet, an Excel table,
  or a range with its header row (`Sales!A3:F90`); left out, the first sheet.
- A condition is a header (or column letter; `Amount (C)` where two columns
  share one) and: `= X`, `<> X`, `> 5`,
  `between 1 and 9`, `in A, B`, `contains x`, `begins with x`, `ends with x`,
  `blank`, `top 10`, `bottom 5%`, `above average`; two comparisons on a column
  join with `and` or `or`. Dates: `>= 2026-03-01`, `in 2026-03`, `in March`,
  `in Q1`. As in Excel, `=` and `in` go by what cells show, `>` by the value.
  `blank` is the empty cells; `= "blank"` is the text blank, as any value may
  stand in quotes.
- **Hidden rows still count** in SUM and COUNTIF; `SUBTOTAL(109,…)` leaves them
  out, and Excel's charts do unless told otherwise. The output names the formulas that count them.
- Values changed under a filter leave the rows as they stand, as in Excel; a
  `to finish:` line says so. Sorting, and deleting shown and hidden rows
  together, is refused until the filter is cleared. `view --filter` over the
  same rows keeps what is chosen.
- To take rows out for good, or to another sheet, use `query --into`.

## Moving data: clear, copy, move, fill, sort, replace

    sheets sort book.xlsx Sales Revenue:desc         # a table's data rows, by header names
    sheets sort book.xlsx Sales Region Units:desc    # several keys
    sheets copy book.xlsx Sales!E2 Sales!E3:E200     # fill a formula down
    sheets fill book.xlsx Plan!A2:A13 Jan            # a series: Jan, Feb, … Dec
    sheets fill book.xlsx Plan!A2 2026-01-31 --step month --count 12   # or --until 2026-12-31
    sheets copy book.xlsx Model!B2:B20 Model!H2 --values   # or --look, --rules, --format (both), --borders
    sheets move book.xlsx Sales!H1:J20 Sales!A30     # cut and paste
    sheets clear book.xlsx Sales!A2:D100             # contents; --format, --notes, --links, --all
    sheets replace book.xlsx 'Acme Inc.' 'Acme Corp' # every sheet, or give a target
    sheets replace book.xlsx 'N/A' '' Sales --exact  # empties those cells

- These behave as in Excel. `copy` shifts relative references, and
  one naming a table keeps it (`[@Units]` off the table's rows is `#VALUE!`). A whole Excel table copied is a table of its own; `--values` pastes results: a cell without a number
  format takes the source's (a date stays a date), one with a format keeps
  it.
  `move` keeps moved formulas reading the same cells, and formulas, names
  and charts anywhere follow the moved cells; references to the cells it
  pastes over become #REF! and are listed.
- `sort` moves whole rows of the target with their formats and notes;
  blanks always sort last. It refuses a sort that would silently change a
  formula's meaning (one reading another row by position, or a column left
  out of the sort) and says how to fix it. Running totals and other
  columns of alike formulas are fine.
- `fill` goes on as Excel's fill handle does, from the first cells of the range,
  or the one or two values given: months, weekdays, quarters, `Week 1`, dates,
  numbers by the step between two (`Plan!A2:A20 5 10`) or `--step`; formulas
  shift, and the look comes along. A range of one row fills to the right. One
  number alone is only copied, as in Excel, and the output says so.
- `replace` reads a changed value as typed input ("1,200" becomes a
  number); `--formulas` replaces in formula text instead; `--regex` takes
  groups as $1.
- An array formula entered with Ctrl+Shift+Enter changes whole or not at
  all, as in Excel: writing, clearing, copying or moving part of its
  range, or inserting or deleting rows or columns through it, is refused,
  and the message names the array. Copy a whole one with `--values`.
- `copy`, `move` and `sort` keep each formula as it was stored: plain
  (`=B1:B2*100` stays plain, reading one cell of the range), an array
  entered with Ctrl+Shift+Enter, or a dynamic array. `sort` takes rows
  holding a dynamic array in one cell, and refuses one over several cells
  or its result, as Excel does.

## Notes and links

    sheets note book.xlsx Sales!D7 'Includes the March refund'   # '' removes it
    sheets note book.xlsx --list
    sheets link book.xlsx Sales!A1 https://example.com/q3 --text 'Q3 report'
    sheets link book.xlsx Summary!B2 Sales!A1                    # a place in the workbook
    sheets link book.xlsx --list

`info` counts a sheet's notes and links. Notes and links move with their
cells. Excel 365 comment threads are listed but cannot be changed.

## CSV files

    sheets peek data.csv
    sheets sort data.csv data Amount:desc
    sheets convert data.csv data.xlsx      # then: sheets fmt data.xlsx
    sheets convert book.xlsx sales.csv --sheet Sales
    sheets convert book.xlsx sales.csv --like original.csv

- A .csv or .tsv file is one sheet named after the file. Reading commands,
  `write`, `set`, `sort`, `replace`, `clear`, `copy`, `move`, `rows` and
  `cols` work on it directly. Its delimiter (also `;` with decimal commas), quotes,
  encoding and line breaks are kept, and rows no edit touched stay byte for
  byte. A character its encoding lacks is refused, and named.
- A CSV file holds values only: formulas are saved as their results, and
  formatting, charts or more sheets need `convert` to .xlsx first. Its
  change report counts the cells written, and nothing more.
- So `set` on a CSV computes from the values as they were, and a column
  can change in place: `sheets set prices.csv 'D2:D41' '=ROUND(D{r}*1.05,2)'`
  raises every price by 5%. New values take the style of their column
  (`1.311,45` in a `1.249,00` column).
- `convert` to a workbook keeps formulas in the CSV as text, one nobody quoted split at
  its commas as Excel splits it, and says so; the `write -i … --clear` it names
  enters them as formulas.
- An edit that would make the rest of a CSV file read otherwise, or lose what a field
  cannot say, is refused with the cells it is about; so is a file whose quote is never closed,
  which reading commands tell of: nothing is made of it either (`convert`, `query --into`,
  `sheet copy --from`).
- `convert` to CSV refuses a sheet with results nobody knows, and names them:
  `--leave-out-unknown` leaves their fields empty. Onto a file that is there, it says what
  it replaced.
- `convert` to CSV writes plain values (1200, 2026-03-01, 12%); `--bom`
  helps Excel read accented letters. `--like original.csv` writes the way
  that file is written, and rows it holds too as they stand there: for a
  workbook made of a CSV file that goes back where it came from. From CSV to
  CSV all stays as it is, unless `--delimiter` or `--bom` ask otherwise.

## Checking: check, lint and diff

    sheets check book.xlsx                # formula results, unknowns, errors, and lint
    sheets check --fix book.xlsx          # store every result sheets can compute, add prefixes
    sheets check book.xlsx --against before.xlsx  # what changed since before.xlsx, and why
    sheets check book.xlsx --against before.xlsx --receipt receipt.md  # the same, for a person
    sheets lint book.xlsx                 # errors, broken patterns, totals that miss rows
    sheets lint book.xlsx --rules         # what it checks
    sheets diff book.xlsx                 # what the last sheets command changed
    sheets diff before.xlsx after.xlsx    # two versions of a workbook

- Finish with `sheets check --fix` on any workbook a script wrote
  (openpyxl, pandas, XlsxWriter), then hand it over. Python's files have
  silent defects: openpyxl stores no formula results, so pandas, previews
  and other programs read blanks; XlsxWriter stores 0 for every formula;
  and both store functions added after Excel 2007 (XLOOKUP, TEXTJOIN,
  MAXIFS, ...) without the `_xlfn.` prefix Excel needs, so Excel shows
  `#NAME?`.
- `check` writes nothing. It counts formulas by their stored results
  (vouched for, missing, or stale: the file asks Excel to recalculate on
  open), and reports:
  - `missing-result` and `stale-result` (errors): results `--fix` would
    store, with an example;
  - `broken-rows` (error): a sheet whose rows or cells are not well formed,
    which sheets reads and does not edit;
  - `will-not-open` (error): what Excel would refuse the file for, with the
    cell and what to do; `over-limit` (warning): a formula it opens but lets
    nobody edit, in a cell, a name, a conditional format or a validation;
  - `no-value` (warning): cells that hold what is no value, like a date that
    is none. They read as `?` too, and are not sorted, copied or moved;
  - `unknown-result` (warning): formulas whose results sheets cannot know,
    grouped by why (a function the calculator lacks, cells of another
    workbook the file keeps no values of, a circular reference, a formula
    they read); Excel computes them on open;
  - `calc-differs` (note): results Excel stored that the sheets
    calculator does not agree with; Excel's are kept;
  - everything `lint` finds, formula errors and missing prefixes included.

  It exits 1 on errors, as `lint` does (`--fail-on warning|note|never`).
- `sheets check book.xlsx Sales!D5` says of one cell alone why its result is
  not known, and which cell that comes from. `sheets functions` lists what the
  calculator has, with arguments; `sheets functions sum` those named so.
- `check --fix` stores every result sheets can compute and adds missing
  prefixes, as one change (`undo` takes it back), and lists what it
  changed, then what is left. A result Excel stored is never replaced, and
  nothing but results and prefixes changes; a stale result sheets cannot
  recompute is removed rather than vouched for, but for one that reads
  another workbook: that stays in the file, as unknown. An array formula over several cells, entered with
  Ctrl+Shift+Enter or spilling, gets every cell of its result; one in a
  single cell whose result is larger stays unknown (Excel shows its first
  value, or spills it if it was a dynamic array whose mark openpyxl
  dropped). In a workbook counting dates from 1904, dates count in its
  system; only a date written as text and read as a number stays unknown
  there. Running it again changes nothing; a file that needs nothing is
  not written. `--dry-run` shows the changes without saving. On a CSV
  file, `check` runs lint.
- On 150,000 rows (300,000 formulas openpyxl left without results),
  `check --fix` takes about 15 seconds, and a second run about 4.
- `check book.xlsx --against before.xlsx` says what a change did, whoever
  made it (a script, openpyxl, LibreOffice, Excel, sheets). Keep a copy
  before you change a workbook, then run it before handing the workbook
  over. It reports:
  - `changed`: inputs and formulas that changed. Flagged, as a likely
    mistake: one row of a formula column changed unlike the rows around it,
    or made a typed-in value; and a formula left as it was when rows or
    columns were inserted or deleted in what it reads (openpyxl's
    `insert_rows` and `delete_rows` rewrite no formula), a sheet it reads
    was renamed (openpyxl's `ws.title`), or the cells it reads were cut and
    pasted elsewhere (openpyxl's `move_range`), with what Excel would have
    written. A defined name left as it was in the same way is flagged in
    `structure` (`name not rewritten`, with what Excel writes), and the
    values it moved name it as their cause. A column added to an Excel table
    or removed from it (`table column added: Sales[Net] (Data!C1:C9)`) moves
    the cells of the table's rows alone, so a total longer than the table or
    over whole columns is right as it was, though it reads other cells now:
    it is not flagged, and names the edit as its cause. Where nothing tells
    whether it was the whole sheet column, the references the two rewrite
    unlike are `unknown`, with what Excel would write. Inputs compare exactly: a
    barcode, an order number or an amount in the millions changed in its
    last digit is a change, in a CSV file too; computed results compare to
    Excel's 15 digits;
  - `moved`: computed values that moved, each with its cause upstream (an
    input or formula change, rows added, removed or moved, a sheet or a
    name removed, a name changed), traced through what each formula reads.
    A value that several changed cells reach names each of them, the first
    five and then `and more` (`input Data!B2, input Data!B3`: a MAX that
    one of them moved is the work of the one that moved it, but both are
    among its sources). An input that changed is always named, whatever
    rows were added, removed or moved around it: a structure change that
    reaches the value comes first, the inputs after it (a row inserted and
    typed in, and an input in the same column changed:
    `rows added: Data!4, input Data!B2`), and so do rows removed and rows
    added that both moved it (`rows removed: Data!3 in a.xlsx, rows added: Data!5`).
    Rows a sort moved
    are a cause only of what reads them by position (a lookup, `=Data!B2`,
    a sum of some of them, an array formula over several rows of them, a
    weight beside them that stays: `SUMPRODUCT(B2:B9,{1;2;3;4;5;6;7;8})`): a
    total over all of them (SUM, MAX, COUNT, an
    average, SUMIF or SUMPRODUCT over the same rows, a table's column,
    ranges combined cell by cell inside them: `SUMPRODUCT((A2:A9="East")*B2:B9)`,
    `SUM(B2:B9*C2:C9)`)
    did not move for the sort, and names the input that moved it. Two
    tables on a sheet sorted apart are each a block of their own: a total over
    one is a total over all the rows moved, and one stored wrong stays
    `unexplained`. Rows
    removed or added are a cause only of what they can move that way, a
    formula Excel rewrote for them included, over a range, a table's
    column or a defined name alike: a MAX that rose for a row removed, a
    COUNT that rose, a SUM that fell though they held 0 or less (or by
    more than they held), or a total (a SUM, a SUMIF per region) that moved for
    an empty row inserted in its range, did not move for them, and stays `unexplained` unless
    something else moved it. That holds when they alone changed what the
    formula reads: with a changed input reaching it, or lines of the other
    kind, the net move is no telling of what they did, and they are named
    when they held something (a row of 7 removed, and an input raised by 45
    in the same column: the total rose, for both). Nor did a formula that moved with its row, or
    that rows added or removed above it moved, and reads the cells it read
    (`=B2*C2` in a sorted row): a wrong result stored for it stays
    `unexplained`, and so does a total over it. A structure change is a
    cause only of what it reaches through formulas it moved: a formula
    whose value held (a MAX an input change left as it was, a total an empty
    row inserted did not move) stops the tracing, so a wrong result stored
    for what reads it stays `unexplained`, and what reads that follows it
    (`which moved with nothing upstream changed`), or holds what it held.
    A total over formulas that rows added moved (a grand total over SUMIFs
    that read a row inserted and typed in) moved for them through those
    formulas, whichever way, and names them as those formulas do. A formula changed is listed too, with what
    it computes now. A value that moved because rows added or removed moved
    its formula or what it reads (`=ROW()`, a range older Excel reads one
    cell of) has them as its cause;
  - `unexplained`: values that moved with nothing upstream changed, the
    sign of a broken formula or a wrong stored result (a total whose rows
    were sorted too: no sort moves it). What it moved is in `moved` with
    it as its cause; the cells that read it and hold what they held are
    listed with it (`held` in `--json`), not as unknown;
  - `features_lost`: charts (on a chart sheet too), validations,
    conditional formats, shapes, pictures, names, tables, sparklines,
    notes, links, filters, slicers, pivot tables, page breaks, protected
    ranges and scenarios the old
    version had, and ones whose cells were deleted from under them, now
    reading `#REF!` (openpyxl drops shapes, a chart grouped with a shape, and
    validations in Excel 2010's extension list, such as a list read from
    another sheet). A feature is kept only by one of its kind and identity
    in the new version: a validation or conditional format of the same
    type and formula, reading the cells rows and columns added or removed
    put it on (as Excel rewrites it for them), a chart of the same type in the same place
    or on the same data, a shape or picture in the same place or by name,
    a name or table by its name. Another of its kind is no stand-in: a
    chart added beside a dropped one, a validation beside one dropped, and
    the banding `sheets fmt` writes over a conditional format, are the old
    one lost. A validation or conditional format whose cells hold another
    of its kind now (a bound raised, a dropdown's items or the range it
    reads, a threshold or the cell it is in) was edited: it is in
    `features_changed`, with its rule before and after, not lost, and sets
    no exit 1. Only on the cells it was on: a dropdown cleared from one range
    and another added on other cells is the first one lost. A lost rule is
    named with its type, operator and values (`what`), so that one of several
    on the same cells is told; of several of a kind there, an edit pairs with
    the one whose text is the closest to it. A rule a tool left as it was where rows moved what it reads
    (openpyxl's `insert_rows`) is changed too, with what Excel writes. Only a rule of the same type is an edit
    of it (a whole-number validation made a decimal one, or one that
    allows any value, too), and a formula rule or custom validation only
    when it is the same formula but for its numbers, texts and
    comparison: another rule on the same cells (a list where a number was,
    data bars for a highlight, banding for a formula highlight) is the old
    one lost. A column deleted takes the
    validations on it, and the ones beside it move into its place. An
    Excel table renamed (the same columns, on the same sheet) is followed,
    not lost: the formulas that read it by name, which Excel rewrites, are
    no changes (`structure` says `table renamed`);
    Also in `features_changed`: a rule that covers fewer cells or other
    ones than the rows and columns moved account for, and a chart, sparkline
    or shape that reads other cells; and a chart, shape or picture that no
    longer stands over its cells, as a tool that moves the cells and not the
    drawings leaves it (one set not to move with cells is not told); and a
    protected range that takes in cells no range did;
  - `fewer`: what else a file holds (merged cells, frozen panes, tab colors,
    hidden and grouped rows and columns, hidden sheets, gridlines, headings
    or zeros turned off, right to left, print areas and titles, page setup,
    each lock of a protected sheet or workbook and its cells still locked,
    iterative or manual calculation, macros, a kind sheets has
    no name for) is counted, not compared. This says what there is less of
    (`merged cells 3 → 2 (Sales)`), and
    the head line that there is
    (`0 features lost (fewer of 1 other kind, below)`); it sets no exit 1,
    so look whether it was meant. Not looked at: column widths, row
    heights, zoom, what is selected or scrolled to, page break preview, the
    window, the theme, the look of cells (fonts, fills, borders), iteration
    limits, printer settings, phonetic guides, old programs' compatibility
    settings, document properties;
  - `formats` (in the text and `--json`; it sets no exit 1): new cells
    whose number format is not their column's, a run at a time, and new
    rows that look like the header;
  - `unknown`: values sheets cannot compare, with why (a function the
    calculator lacks, INDIRECT or OFFSET, another workbook's cells, a
    value from outside the workbook such as RTD, WEBSERVICE, STOCKHISTORY
    or the CUBE functions, or a formula reading one of them): never called
    unexplained. Also a value that moved only because one version stores
    Excel's result and sheets computed the other's, where the sheets
    calculator disagrees with Excel (the difference is the calculator's),
    and a stored result that held though what it reads changed, which the
    calculator gets otherwise now: likely out of date (written without
    recalculating, or Excel calculating by hand);
  - `moved_rows`: rows moved as by a sort, which are not changes: each row
    whole, every column of its table (the columns between empty ones)
    together. A sort of a table with cells past an empty column that stay
    (a note, a list, a formula reading the table) is rows moved in its
    columns, as `Data!A2:D2, were A4:D4`, with `columns` in `--json`. A
    sort that left some of a table's columns behind (its labels, or a
    column next to it: Excel warns of data next to the selection), or two
    values swapped in a column, is inputs changed where they are, each the
    cause of what it moves. Rows cut and pasted where nothing was
    (`sheets move`, Excel's cut and paste) are rows moved too, with the rows
    they passed where they were, not rows added or removed (a total among
    them, reading cells that left, moved for the move). So is a block of
    cells cut from beside a table and pasted below it or into other columns
    (`sheets move book.xlsx Sales!H1:J20 Sales!A30`, listed as
    `Sales!A30:C49, were H1:J20`, with `columns` and `was_columns` in
    `--json`): cells that left one rectangle and filled another of its size,
    holding what they held, formulas as Excel rewrites them, while the
    cells around stayed (a few others may have changed, but not in the
    rows it left or went to, nor in its columns when it moved straight
    down or up: that is not told from a sort of some columns, and is
    changes). Moved straight down or up with nothing beside it, that is
    as well rows added or removed above, and is told as that;
  - then the check of book.xlsx, as above.

  Columns are known by their headings and by what they hold, rows by what is
  theirs alone in a column (a name, a number), so a column added, removed,
  renamed or moved, rows added and removed, a sort and values changed are
  told apart when they come together. A column that moved is `column moved`
  in `structure`. What cannot be told apart (nothing alike in the two, or
  thousands of rows changed that have nothing of their own) stands under
  `not compared` (`not_compared` in `--json`): the head line then says
  `not all inputs compared`, and it exits 1.
  A row whose name and values all changed is a row only in the old version and
  one only in the new: whether one became the other cannot be told. The head line
  then says `no input changed in the rows both have`, with how many rows only one
  has (`rows_only_in_old`, `rows_only_in_new`), and `structure` shows what stands in
  them (`holds`): read those.
  A number typed in has changed when any digit of it has, also where its
  format hides that: the time of a date, or 0.12 and 0.121 as 12%. Both are
  shown with as much as tells them apart. Results that differ past their
  15th digit alone, as rounding leaves them, did not move: one line per
  sheet says so (`rounding: …`; `rounded` in `--json`).

  A row deleted with a cell set in the row that moved up into its place is
  one row removed and one input changed: a row changed pairs with the row
  removed or added beside it that differs from it in the fewest cells. So is
  the last row of a table deleted and a cell set in its place, where nothing
  moves up: one row removed and the cell typed in (from empty), not every
  cell of the row changed, when what reads the rows shows they were removed
  (a formula, a defined name, an Excel table or a chart's series reading
  them as Excel rewrote it for the removal, and none as it was). Otherwise
  its values are the same as the row's cells cleared and typed over where
  they are, and that is what is reported, each cell changed, the cleared
  ones too: the last row edited in place, a CSV file, a sheet nothing reads,
  openpyxl's `delete_rows` (which rewrites no formula). The last rows of a
  table with nothing in their place (cleared with `sheets clear`, or
  deleted) are the other way about: one row removed, unless a formula, a
  defined name, an Excel table or a chart's series reading them reads them
  as it did (not rewritten for a removal), when they were cleared where
  they are: each cell changed, the values cleared named, what reads them
  moved for them, nothing flagged. Both hold when a column was added or
  removed too, and when the table was sorted (a single record cleared or
  deleted, with a cell set in its place or none).
  Formulas Excel rewrites for rows or columns added or removed (a column
  inserted between the columns a formula reads too, or a row inserted on
  the sheet it reads), cells cut and pasted, a sheet renamed, or a sheet
  deleted (`#REF!`), are not changes, nor is LibreOffice's `TRUE()` for
  `TRUE`. An array
  formula's result (a FILTER, SORT or SEQUENCE spilling) is where its
  formula puts it: one that lost a row or was sorted again moved its
  values in place, each with its cause, and rows inserted or deleted
  through it are those rows, its values as they were. Dates compare as
  dates, whether a workbook counts them from 1900 or from 1904 (a Mac's).
  Rows a sort moved are moved rows, though rows were inserted or deleted
  above or inside them. Text lists ten of each section, the check's
  findings too, with counts, and cuts long values and formulas at 120
  characters; `--json` lists everything, whole (each moved value with
  `cell`, `before`, `after` and `cause`). It exits 1 when a value is
  unexplained, a feature is lost, a sheet could not all be compared, or the
  check finds errors, and says which
  in its second line (`exits 1: …`; `fails` in `--json`). On a CSV file
  it compares values only. On 150,000 rows it takes about 4 to 6 seconds
  (15,000 rows changed, or all of them sorted), and about 9 when openpyxl
  left one version without results. It compares the cells there are, not
  the used range's rectangle: a sheet with A1:B1 and one value at
  XFD1048576 takes under a second.
- `--receipt receipt.md` (with `--against`) writes that report for a
  person, as Markdown to attach to a pull request or a message: what to
  look at first (values unexplained, features lost, formula changes
  flagged, the check's errors), a table of the counts, each section's
  first 25 entries (and the command that lists them all), the check of
  the file, then before and after pictures, drawn by `sheets render`, of
  up to three ranges that changed (each sheet before a second range of
  one, at most 30 rows by 12 columns each, the cells that changed named
  under each), written beside it as `receipt-1-before.png`,
  `receipt-1-after.png` and so on (pictures an earlier receipt left under
  those names are removed). A chart lost is pictured where it was. What no
  picture can show it says in words: a validation, a shape or picture, a
  conditional format, a table style, a name or a chart on a chart sheet
  lost; what `render` leaves out of a range; values sheets cannot know.
  The pictures show the results sheets computed where a file stores none,
  as the tables do. Each command's output ends with
  `receipt: receipt.md (4 pictures of 2 ranges)`; `--json` gives
  `receipt` with each range's `before`, `after` and their images. On a CSV
  file there are no pictures. On 150,000 rows it takes about 8 seconds.
- `lint` finds error values, `#REF!` from deleted cells, unknown functions,
  cells that break their column's formula pattern, rows a formula column
  misses, totals that leave out rows, sums that add a total together with
  the rows it totals (double counting), a line reading another line than
  its label names (Summary "Marketing" reading the Events row), numbers
  stored as text, references to Excel tables that do not exist, formulas
  that take one cell of a range where all may be meant (shown with `@`,
  as programs that write files for older Excel leave them), and
  functions stored without the prefix Excel needs (openpyxl leaves it
  off; Excel shows `#NAME?`). It exits 1 on errors
  (`--fail-on warning|never` to change that). Run it before handing a
  workbook over, and on any workbook a script wrote.
- `diff` aligns rows and columns first, so an inserted row is one added
  row, not every row below it changing. It lists sheets added, removed or
  renamed, then rows, columns and cells. A sort is rows moved, and what
  changed in them besides is cells changed; which column and which row is
  which it tells as `check --against` does, and says `not compared` where it
  cannot. Of more cells than `--limit`, what was typed in is listed first.
  With one file it compares with
  the state before the last change (`--since 3`: the last three), from the
  undo history: the way to check what a command did.
- `diff` is git's diff driver for workbooks, so `git diff` shows what
  changed in a `.xlsx` file, not `Binary files differ`. Set it up once in
  a repository:

      git config diff.sheets.command 'sheets diff'
      echo '*.xlsx diff=sheets' >> .gitattributes

  `git diff` and `git diff --cached` use it; `git show` and `git log -p`
  with `--ext-diff`. Each file starts with its line,
  `sheets diff a/book.xlsx b/book.xlsx` (`new file`, `deleted` or
  `renamed` after it), then is as `sheets diff` prints two files.

## Charts

    sheets chart add book.xlsx Sales --y Revenue --title 'Norway passed Germany in June'
    sheets chart add book.xlsx Sales --y Revenue --against Budget --title 'June beat the budget'
    sheets chart add book.xlsx Sales --y Revenue,Margin     # money and its percentage, a band each
    sheets chart set book.xlsx Sales!H2 --title 'Germany leads again' --focus Germany
    sheets chart set book.xlsx Sales!H2 --through 14        # its series now end at row 14 (or a column: N)
    sheets chart set book.xlsx Sales!H2 --add Net           # or --drop, --x, --y, --type
    sheets chart set book.xlsx Old!B2 --house --title 'Norway leads'   # any chart, drawn anew in the style
    sheets chart list book.xlsx
    sheets chart delete book.xlsx Sales!H2

- **Say what the chart shows, and it draws the rest.** Look at the data
  first, then give `--title` as the point it makes, a sentence in the
  sheet's own language. The series or category the title names stands out
  in colour and the rest goes grey; `--focus` says it where the title does
  not. Only one can stand out. Name nothing and the chart stays quiet, and
  the answer asks. Another title moves the colour with it, unless `--focus`
  chose it.
- `--against` is a plan, a target or last year: drawn quietly behind.
- A title states no number unless you mean it to stay: it is text, and
  does not change when the data does.
- The unit is the cells' own number format (`sheets style … format=currency`
  first where they have none), said once under the title. A scale in
  `--subtitle` ('Sales, $ thousands') is what the figures are then written in;
  one in the header or format is what the cells already hold.
- The source is a table: a sheet, an Excel table name, `Sheet_2`, or a
  range whose first row is the header. Total rows are left out.
- Without `--type`, dates get a line, many or long labels a bar chart,
  anything else columns. Types: column, bar, line, area, pie, scatter;
  `--stacked` for column, bar and area.
- A chart that would mislead is refused, with the way out: more than 8
  series, pies over 6 slices, columns in different units on one axis.
- After an edit the chart is drawn again over the data as it is: names
  stay at the ends of their lines, the colour goes with its row, also when
  someone filters or sorts in Excel. Where rows
  of one name cannot be told apart, nothing stands out and a line says so:
  give them names of their own, then `chart set --focus`.
- When figures under a title you wrote change, one `to check:` line per
  chart gives the title and what the chart shows now against before:
  `Q4 2026 5.2% → 12%`. sheets does not judge what the title says: read it
  against the figures yourself. No line is no guarantee that it is true.
- `chart set` changes a chart in place, whoever made it, and one that
  sheets did not draw keeps its look, unless you ask for `--house`.
- `render` the sheet afterwards and look at the chart.

## Looking at a sheet: render

    sheets render book.xlsx Sales                 # writes book-Sales.png next to the file
    sheets render book.xlsx 'Sales!A1:H30' -o check.png
    sheets render book.xlsx Sales -o page.html    # an HTML page for people

- Draws values as formatted in the file, fonts, fills, borders, merged
  cells, banding and charts, with column letters and row numbers. Look at
  the PNG to check formatting or a chart before handing a file over.
- It approximates Excel: other fonts stand in for Calibri, and conditional
  formats other than banding and Excel table styles are not drawn (the
  output says so; `cond --list` shows them). `style --show` lists how
  cells look, as text.

## Safety: dry runs and undo

    sheets --dry-run rows delete book.xlsx Sales!5:9   # report, save nothing
    sheets undo book.xlsx                              # take back the last change
    sheets undo book.xlsx --list                       # what can be undone

- `--dry-run` works with every command that changes a file.
- Every change keeps the previous version of the file (the last 20 per
  file, for 30 days; past 1 GB in all the oldest go). `undo` restores it;
  run it again to go further back. Undoing the change that made a file moves
  the file away, for 30 days at most: it says where. It refuses if something else changed the
  file since; `--force` restores anyway.

## Formatting

    sheets fmt book.xlsx                  # house style
    sheets fmt book.xlsx -p finance       # adds blue inputs / black formulas / green links
    sheets fmt book.xlsx --as Revenue=currency --as 'Q3!D=percent'
    sheets fmt book.xlsx --check          # exit 1 if fmt would change anything

`fmt` removes existing formatting and applies one consistent style, then
lays over it what `style`, `cond` and `view` set:
- a dark header row with filters, labels left-aligned clear of the filter
  buttons
- banded data rows
- thin borders
- a bold total row
- a frozen header row
- fitted column widths, with long text wrapped
- number formats: thousands separators, negatives in parentheses, ISO
  dates, two decimals for currency with cents

The output lists the type it chose for each column. If a type is wrong,
re-run with `--as COLUMN=TYPE`. COLUMN is a header or a column letter.
TYPE is one of integer, decimal, currency[:symbol], percent, date,
datetime, time or text. The choice is saved in the file's number formats,
so later runs keep it.

Excel tables (Insert › Table) keep their own table style (`sheets table style`
changes it). `fmt` only sets their number formats and column widths, and says so
in a note.

Two-row headers are styled as one header: the group labels (Q1, Q2) are
centred across the columns they group.

Detection rules:
- Tables are blocks of cells with a header row. Header labels are text, or
  years (Region | 2024 | 2025).
- A single text cell just above a table is its title.
- A last row is the total row when its figures sum up the rows above, or its
  label says Total and no more.
- Columns named like ids or years (Order ID, Year, Zip) get no thousands
  separator.
- A formula column takes the type of what it computes from: `=Units*Price`
  is currency when Price is, and `=Start+30` is a date. Divisions (ratios)
  and date differences (day counts) stay numbers.

## Styling on request: style, cond, validate, view

    sheets style book.xlsx 'Sales[#Headers]' fill=lightblue bold
    sheets style book.xlsx 'Sales[Revenue]' format=currency decimals=0
    sheets style book.xlsx 'Sales[#Totals]' border=top:thin border=bottom:double
    sheets style book.xlsx Sales!A1 size=16 bold
    sheets style book.xlsx Sales!A1:F9 --show                 # how cells look, in these terms
    sheets cond book.xlsx 'Sales[Margin]' '< 0' color=red
    sheets cond book.xlsx Sales!A2:F200 '=$E2="Late"' fill=lightyellow   # whole rows
    sheets cond book.xlsx 'Sales[Units]' bars                 # also: scale, icons
    sheets validate book.xlsx 'Sales[Region]' list North,South,East,West
    sheets validate book.xlsx 'Sales[Units]' whole '>=' 0 --error 'Units cannot be negative'
    sheets view book.xlsx Sales --freeze B2 --tab green --hide F:G

- `fmt` keeps what `style`, `cond` and `view` set: they record it in the
  file (as hidden names that follow inserted and deleted rows), and every
  `fmt` lays it over the house style again. `style --list` shows the
  record, `--unrecord N` removes an entry, `fmt --reset` drops it all.
- Properties: `bold italic underline strike wrap` (`nobold`, ...),
  `font= size= color= fill=` (`#RRGGBB` or a name: lightblue, lightgreen,
  lightyellow, lightred, lightgray, darkblue, red, green, blue, ...),
  `format=TYPE [decimals=N]` (the `--as` types) or an Excel format code,
  `align=left|center|right|center-across`,
  `valign=top|middle|bottom`, `indent=`, `rotate=`,
  `border=SIDES[:STYLE][:COLOR]` (all, outline, inner, top, bottom; thin,
  medium, thick, double), `width=N|auto height=N`, `merge`, `reset`. A
  fill without `color=` gets black or white text, whichever reads.
- A number format on a column (`Sales[Revenue]`) reaches its total row.
  Rows added with `write --append` take the look, conditional formats and
  validation of the rows above.
- `cond` conditions: `'< 0'`, `'>= 100'`, `'= East'`,
  `'between 1 and 10'`, `'top 10'`, `'bottom 5%'`, `'above average'`,
  `duplicates`, `unique`, `blank`, `errors`, `'contains x'`,
  `'begins with x'`, a formula
  for the range's first cell (`'=$E2="Late"'`: the $ keeps column E, so
  every cell of a row tests that row's E), `scale [red-yellow-green]`,
  `bars`, `icons`. The look defaults to Excel's light red. Quote anything
  with < or >.
- `validate` rules: `list A,B,C`, `list =Lists!$A$2:$A$9`,
  `whole|number|date|time|length OP X` or `... between X and Y`,
  `formula =...`; `--prompt`, `--error`, `--warn`.
  `--source =L!$A$2:$A$9` gives a dropdown another list.
- `cond` and `validate` take `--list` (what a sheet has) and `--clear`:
  the target's cells leave a `cond` rule, which stays on the others (where
  a rule hides what `style` set, its note gives this command); a
  `validate` rule goes if it lies within the target. `view` with no flags
  reports the sheet: frozen cell, gridlines, zoom, tab, filter, hidden
  rows/columns.

## Large files

Reading a large workbook (over 1 MB) the first time keeps a parsed copy in
the user cache, so later commands on the same file start in a fraction of
the time. The copy is used only for exactly the same file contents.
`SHEETS_CACHE=off` turns this off; `SHEETS_CACHE_DIR` moves the cache.

Writing values, inserting and deleting rows, and appending to a table
rewrite only the sheets they change, so they stay quick on large files:
about a second for one cell of a 200,000-row sheet (three the first time
the file is read). Other edits (styling, names,
columns, sheets, copy, move, sort), and listing styling (`cond --list`,
`style --show`, `view`), load the whole workbook, which takes several
seconds at that size. Put a large file's styling into one `do` batch.

Formula results missing from a file (written by a tool that does not
calculate, such as openpyxl) are computed on demand. On a large sheet the
first such value takes a few seconds. Files saved by Excel carry their
results.

Whole columns work well for lookups and for `COUNTIF` or `SUMIFS` with
equality tests. Formulas that scan all rows for each result get slow
around 10,000 rows:

- a rolling `SUMIFS` with changing bounds, or `STDEV` over a growing range;
- a text anywhere in others (`COUNTIF(B:B,"*"&B2&"*")`, `SEARCH` over a
  column): put what is looked for in a helper column and compare with `=`;
- `MAP`, `BYROW`, `REDUCE` or `SCAN` over a column within every row: write the
  row's own formula, or one array formula for the column;
- `(A$2:A$9=A2)/COUNTIF(A$2:A$9,A$2:A$9)`: `COUNTIF` in a helper column, then
  divide by it.

Try such a column on a few hundred rows first. Calculating stops after about 15
seconds: what is left has no result in the file, the answer says how many, and
Excel works them out when it opens it.

## Exit status

0 on success. 1 on errors (a message goes to stderr, or `{"error": ...}`
with `--json`), when `fmt --check` finds changes, when `check` or `lint`
finds problems at `--fail-on` level, when `check --against` finds values
unexplained, features lost or cells it cannot compare, and when `diff --exit-code` finds
differences. 3 when the file was busy or another program changed it meanwhile:
nothing was saved, run the command again. Commands on one file at once wait for
each other, a minute at most (`SHEETS_WAIT=300` for 300 seconds).

---
name: sheets
description: Use this skill whenever a task involves an Excel workbook (.xlsx, .xlsm) or a CSV or TSV file - finding out what a spreadsheet holds, answering questions from its data, adding or changing rows, values or formulas, inserting or deleting rows, columns or sheets, sorting, copying, moving or find-and-replace, notes and hyperlinks, charts, making a sheet look professional or styling it as asked (number formats, highlights, dropdowns, frozen headers), converting between CSV and Excel, or checking a workbook for errors before handing it over. Use it even when the user only names the file or calls it the report or the budget, and use it instead of writing openpyxl or pandas code. It runs the sheets command-line tool, whose output is sized for the context window. Not for Google Sheets, Apple Numbers or legacy .xls files.
license: MIT
compatibility: Needs the sheets command-line tool on the PATH (go install github.com/eemax/sheets/cmd/sheets@latest). Works on local files, without network access.
metadata:
  author: eemax
  repository: https://github.com/eemax/sheets
---

# sheets

`sheets` reads, writes and formats Excel workbooks (.xlsx, .xlsm), and
reads and edits CSV and TSV files. Use it instead of writing openpyxl or
pandas code: its output is compact, it keeps what a workbook already holds
(formulas, formatting, charts, Excel tables, notes), it stores current
formula results when it saves, and every change can be undone. If the
`sheets` command is missing, install it with
`go install github.com/eemax/sheets/cmd/sheets@latest`.

## Look first

    sheets info book.xlsx                  # sheets, used ranges, tables, charts, names
    sheets peek book.xlsx Sales            # one line per column: type, range, values, formulas
    sheets read book.xlsx 'Sales!A1:F20'   # cells; --formulas shows formulas
    sheets find book.xlsx acme             # matching cells, with their column header
    sheets query book.xlsx 'SELECT Region, SUM(Revenue) FROM Sales GROUP BY Region'

Start with `info`, then `peek` the sheet, then `read` only the cells you
need: `peek` is the same size for ten rows or a million. To total, filter
or join, use `query` (SQLite over every table) rather than reading rows.
Each output ends with a `next:` line suggesting what to run next.

## Change

    printf 'Date\tAmount\n2026-07-01\t$1,200\n' | sheets write book.xlsx 'Sales!A1'
    sheets write book.xlsx Sales --append -i rows.json   # into the last table, above its total row
    sheets set book.xlsx Sales!F1 Margin                 # a new column's header,
    sheets set book.xlsx 'Sales[Margin]' '=E{r}/D{r}'    # then its data rows; {r} is the row
    sheets set book.xlsx Sums!A1 '=GROUPBY(Plan!A1:B900,Plan!E1:E900,SUM,3)' # sales by brand and season
    sheets rows delete book.xlsx 'Sales!5:9'             # also: rows insert, cols, sheet
    sheets cols insert book.xlsx 'Orders[Net]' '=[@Price]*2' # a column of an Excel table
    sheets table add book.xlsx 'Data!A1:E40' --name Orders # an Excel table; also: resize, total, remove
    sheets rows group book.xlsx 'Sales!5:9' --fold       # also: ungroup, fold, unfold; and cols
    sheets name book.xlsx Rates!B2 Tax_Rate              # also: --rename, --delete, --list
    sheets sort book.xlsx Sales Revenue:desc             # also: copy, move, clear, replace
    sheets filter book.xlsx Sales 'State = Open'         # hides the other rows; --clear shows them
    sheets fill book.xlsx Plan!A2:A13 Jan                # a series: Jan, Feb, … Dec
    sheets fmt book.xlsx                                 # the house style
    sheets style book.xlsx 'Sales[Revenue]' format=currency decimals=0
    sheets cond book.xlsx 'Sales[Margin]' '< 0' color=red
    sheets chart add book.xlsx Sales --y Revenue --title 'Norway passed Germany in June'

A chart's title is its point, in the sheet's own language: what it names
stands out in colour. A plan goes behind with `--against Budget`. When
its figures change later, a `to check:` line says so: whether the title
still holds is yours to judge, and no line is no guarantee.

Put more than two or three changes in one batch. It is saved once, as
one undo step, and nothing is saved if a line fails:

    sheets do book.xlsx <<'EOF'
    write Sales!A1 -i sales.csv
    set Sales!F1 Margin
    set 'Sales[Margin]' '=E{r}/D{r}'
    fmt
    cond 'Sales[Margin]' '< 0' color=red
    EOF

For logic commands do not express (loops, conditions, reshaping), run an
Office Script (TypeScript, Excel's ExcelScript API) against the file:
reads give computed values, and it saves once, as one undo step.

    sheets script book.xlsx -e 'function main(workbook: ExcelScript.Workbook) {
      const ws = workbook.getWorksheet("Sales")!;
      const v = ws.getUsedRange()!.getValues();
      return v.slice(1).filter(r => (r[3] as number) > 100).length;
    }'

## Check before you finish

1. Read each command's output. It lists formula errors with their cells,
   and formulas only Excel can compute (shown as `?`), with the reason.
   An edit ends with a `change:` report: cells
   written, values moved, new errors and unknowns, features lost, the
   lint. A value you did not mean to move, a new error or a feature lost
   is a mistake: fix it or `sheets undo`. **Run the commands on its
   `to finish:` lines**; `to check:` is yours to settle.
2. Run `sheets check book.xlsx` (`sheets lint` without the results):
   errors, `#REF!`, formulas that break their column's pattern or are
   missing from rows, totals that leave out rows or count a total twice,
   lines that read another line than their label names, numbers stored as
   text. On a workbook a script wrote (openpyxl, XlsxWriter), run
   `sheets check --fix book.xlsx`: it stores the formula results the
   script left out and adds the prefix Excel needs to newer functions
   (`#NAME?` in Excel otherwise).
3. `sheets diff book.xlsx` shows what the last command changed, and
   `sheets undo book.xlsx` takes it back. For a whole change, whoever
   made it, keep a copy and run
   `sheets check book.xlsx --against before.xlsx`: each moved value with
   its cause; it fails on values moved without one, and charts,
   validations or shapes lost. When a person gets the workbook
   back, add `--receipt receipt.md` and hand it over: the report in
   Markdown, with before and after pictures of what changed.
4. After formatting a sheet or adding a chart, look at it:
   `sheets render book.xlsx Sales` writes a PNG. Settle what `chart add`
   asks (what stands out, a unit) first.

## Gotchas

- Values are typed from their text: `2026-07-01` is a date, `12.5%` a
  percentage, `$1,200.50` currency, `1,234` a number, `TRUE` a boolean,
  `=...` a formula. Only ISO dates and decimal points count: `07/01/2026`
  and `1,5` stay text, so convert them first. Leading zeros (`007`) stay
  text; `'` or `--raw` forces text.
- Put formulas, conditions, table references and anything with spaces in
  single quotes: the shell expands `$`, matches `*`, `?` and `[...]` to
  file names, redirects at `<` and `>`, and in zsh expands a leading `=`.
  So `'=SUM($B$2:B9)'`, `'Sales[Revenue]'`, `'< 0'`, `'My Sheet!A1'`.
- Fill a formula down a table column by its name (`'Sales[Margin]'`): a
  guessed range such as `F2:F500` runs past the data and leaves errors in
  the empty rows.
- References follow every edit as in Excel. A formula that loses its cells
  becomes `#REF!`, and the output lists it.
- The sheets calculator computes and stores formula results as Excel
  would (about 270 functions, LAMBDA, GROUPBY and array formulas included).
  Links to other workbooks and a few rare functions get theirs when Excel
  opens the file (`?`, with the reason). So does a formula reading text that
  only some languages read as a number or date (`1,200`, `03/05/2026`):
  write numbers and ISO dates as values. GROUPBY, PIVOTBY and the REGEX
  functions need Microsoft 365, LAMBDA that or Excel 2024; an older Excel
  shows `#NAME?`, so give its reader SUMIFS.
- `--append` adds rows above a total row, whose sums then take them in,
  and fills the table's formula columns in the new rows: give only the
  input columns, and do not add the new rows to the totals yourself.
- New rows, columns and cells take the look of their neighbours, as in
  Excel. A `formats:` line names those unlike their column, or a row put
  under a header that looks like it, with the command that fixes it.
- A cell keeps a number format someone chose, whatever is typed in it, as in
  Excel. A line names a cell whose format hides what you wrote, or a row that
  is folded away.
- In formulas, `Sales[Revenue]` naming a sheet's table is written as its
  range, since Excel knows only Excel tables by name.
- `fmt` replaces the look of a whole sheet with the house style, keeping
  what `style`, `cond` and `view` set. Use it on sheets you build or when
  asked for a consistent look, not after a small edit to someone's
  formatted workbook. Write the data first, then `fmt`, then the styling
  asked for.
- In merged cells, only the first cell takes a value.
- A CSV file holds values only. For formatting, charts or more sheets,
  `sheets convert data.csv data.xlsx` first.
- On files of hundreds of thousands of rows, writing values and inserting
  or deleting rows stay quick. Styling, column and sheet edits load the
  whole workbook, seconds each: put them in one `do` batch.
- Every command takes `--json`, and every command that changes a file
  takes `--dry-run`. A command that fails exits with status 1.

## More detail

Before a task, read its part of the guide:

| Task | Read |
|---|---|
| Reading cells, formula results and patterns | [references/reading.md](references/reading.md) |
| SQL over tables, writing a result back | [references/query.md](references/query.md) |
| Naming cells, ranges and parts of tables (`Sales[#Totals]`) | [references/addresses.md](references/addresses.md) |
| Writing data and formulas, input formats, `--append` | [references/writing.md](references/writing.md) |
| Batches (`do`) | [references/do.md](references/do.md) |
| Scripts in TypeScript or JavaScript (Office Scripts) | [references/script.md](references/script.md) |
| Making and changing Excel tables | [references/tables.md](references/tables.md) |
| Inserting, deleting or grouping rows and columns; sheets; names | [references/structure.md](references/structure.md) |
| Showing only the rows that meet conditions (`filter`) | [references/filter.md](references/filter.md) |
| Clearing, copying, moving, sorting, filling a series, find and replace | [references/ranges.md](references/ranges.md) |
| Notes and hyperlinks | [references/notes.md](references/notes.md) |
| CSV and TSV files, converting | [references/csv.md](references/csv.md) |
| Checking a workbook (`check`, `lint`, `diff`) | [references/check.md](references/check.md) |
| Charts | [references/charts.md](references/charts.md) |
| Looking at a sheet as an image (`render`) | [references/render.md](references/render.md) |
| Dry runs and undo | [references/safety.md](references/safety.md) |
| The house style (`fmt`), column types | [references/fmt.md](references/fmt.md) |
| Styling, highlights, dropdowns, frozen panes | [references/style.md](references/style.md) |
| Large files | [references/large.md](references/large.md) |
| Exit status | [references/exit.md](references/exit.md) |

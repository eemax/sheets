# Writing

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
  Leading zeros (`007`) and digit strings over 15 digits stay text. Prefix
  with `'` or pass `--raw` to force text.
- Only ISO dates are recognised: `07/01/2026` stays text, because it means
  July 1 in the US and January 7 elsewhere. Convert dates to `YYYY-MM-DD`
  before writing.
- Numbers use a decimal point. `1,5` (a decimal comma) stays text; `1,500`
  is fifteen hundred. Convert European-style numbers before writing.
- `--append` adds rows to the sheet's last table: above its total row
  (whose sums then cover the new rows), or below it, moving any notes
  under it down. Charts of the table and its Excel table (if it is one)
  take in the new rows, and so do formulas anywhere covering one of its
  columns whole (`=SUM(Sales!$D$2:$D$61)`), as with an Excel table. If the
  first input row (or the JSON keys) names the table's headers, columns
  are matched by name, in any order.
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
- **Rows folded away:** a line says when an edit wrote to a row nobody sees
  (`folded away: B2 is in the folded Sales!2:3`), with the command that opens it.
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
- Every command that changes a file ends with its change report, in under
  15 lines (before the `next:` line; in `--json`, the field `change`):

      change: 1 cell written, 3 values moved, 1 new error, 0 new unknowns, 0 features lost, lint +1 error
      moved: Data!D2 6 → 0, Summary!A1 33 → 27, Summary!A2 0.5 → #DIV/0!
      new errors: Summary!A2 #DIV/0! (was 0.5)
      lint: error-value 0 → 1: Summary!A2: 1 cell shows #DIV/0!

  A line before it says what look inserted rows and columns took, and from
  where. New cells that look like their column are not named; `formats:`
  lines name new cells whose number format is not their
  column's, and new rows that look like the header, with the command that
  gives them the data's look.

  It counts the cells the command wrote; the computed values it did not
  write whose results moved (the first five listed); formulas that show
  an error they did not show before (a file that stored no result for a
  formula, as openpyxl's and XlsxWriter's do not, cannot say what it
  showed before: an error the edit reached is counted and marked
  `no result stored before`); formulas whose result sheets cannot
  know now (`unknown:`, by reason); charts, validations, conditional
  formats, shapes, pictures, names, tables, sparklines, notes, links,
  filters, slicers, pivot tables, page breaks, protected ranges and
  scenarios lost (`lost:`), one left reading `#REF!` among them; the
  validations and conditional formats the command replaced on the same
  cells with another of their kind, a dropdown's items or a bound edited,
  or the cells a rule reads (a dropdown pointed at another range, a
  highlight testing another column, a threshold in another cell:
  `0 features lost (1 changed)`, and a `changed:` line: an edit, not a
  loss); and the lint findings that changed, by rule. A feature that went
  with its cells (`sheets move`, to another sheet too) or with its sheet
  is not lost. A value you did not mean to move, a new error or a feature
  lost is a mistake: fix it, or `sheets undo` (whose own report leaves the
  cells uncompared and gives the features lost and the lint, the two
  versions paired as `check --against` pairs them, and a feature found
  either that way or by the lines it knows moved is not lost, nor a
  validation or conditional format found by what it is (its kind, type and
  rule) on another sheet that nothing else pairs with, so undoing a rename,
  an insert or a move loses no chart and no rule). The results come from what the save computed
  anyway; the features and lint are read off the file before and after.
  The lint only when the sheets hold up to 512 KB of XML (about 3,500 rows
  of four columns): on a larger workbook it says `lint not compared` and
  `sheets lint` does it. The validations and conditional formats only when
  there are up to 1,000 of them (one for each cell is tens of thousands):
  past that the head says `rules not compared` and a line gives their
  number; the rest (charts, names, tables) is compared as ever. The head
  line counts every lint finding that rose, even when another went away
  (`lint +1 error -1 error`). `sheets check --against` gives the whole
  report.
- All Excel functions work, including XLOOKUP, IFS, TEXTJOIN, LET and
  LAMBDA. Functions that return several values (FILTER, UNIQUE, SORT,
  SEQUENCE, ...) are stored as dynamic arrays and spill: the file holds the
  whole result, as Excel saves it, so pandas and other readers see every
  value. Keep the cells below and to the right free: a result that would
  cover values is #SPILL!, as in Excel, and what you write into a spill area
  stays, while the array shows #SPILL!.
- sheets saves nothing Excel would not open: a command that would says which
  cell, why and what to do. `check` finds the same in other programs' files.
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

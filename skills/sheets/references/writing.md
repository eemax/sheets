# Writing

    printf 'Date\tAmount\n2026-07-01\t$1,200\n' | sheets write book.xlsx Sales!A1
    sheets write book.xlsx Sales --append -i rows.json
    sheets set book.xlsx Sales!F2 '=D2*E2'
    sheets set book.xlsx 'Sales!F2:F500' '=D2*E2'    # fill down: F3 gets =D3*E3
    sheets set book.xlsx 'Sales!F2:F500' '=D{r}*E{r}' # the same, with {r} = the row
    sheets set book.xlsx 'Sales[Revenue]' '=D{r}*E{r}' # a table column's data rows
    sheets set book.xlsx Summary!B1 'Q3 total' Summary!B2 '=SUM(Sales!F:F)'

- Missing files and sheets are created. For a near match, correct the name
  or use `sheet add` first. Excel reserves `History`.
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
- Check the errors and unknowns even after exit 0. In General cells,
  `DATE`, `TODAY` and references to dates get a date format.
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

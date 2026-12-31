# Reading

    sheets info book.xlsx                 # sheets, used ranges, tables, charts, named ranges
    sheets peek book.xlsx [Sheet]         # one line per column: type, range, distinct values, formulas
    sheets read book.xlsx Sheet!A1:F20    # cells, with row numbers and column letters
    sheets find book.xlsx "acme"          # matching cells with their column header
    sheets query book.xlsx 'SELECT ...'   # SQL over the tables
    sheets render book.xlsx Sheet         # a PNG of the sheet, to look at

- `peek` profiles 60 columns at a time. Counts cover known values.
  `find` and `replace` report skipped results (`unknown` in JSON).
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
- `read` pages by 50 rows and 30 columns (`-n`, `--max-cols`).
  Use `--formulas` for formulas, `--full` for full precision.
  `--format tsv|csv` gives every digit and the whole range unless limited.
  Every command takes `--json`. JSON pages like text.
- Dates print as ISO, percentages with %, numbers with up to 15 significant
  digits and no thousands separators, booleans as TRUE/FALSE. Files keep
  every digit. Time that counts on is in the unit Excel shows it in: an hour and a half is
  90:00 as `[m]:ss` and 5400 as `[s]`. CSV, `--json` and queries have it as hours, minutes and
  seconds (1:30:00), which is how to type it.
- Reading starts with saved results. Edits recalculate affected formulas.
  See `sheets functions` for supported functions. Excel must calculate
  what-if data tables, iterative cycles and precision as displayed.
  Stored results stand until stale. Use `check` for unknowns.
- **Lookups across files.** For live formulas, bring the lookup sheet in
  with `sheets sheet copy orders.xlsx Rates --from prices.xlsx`, then use
  `=XLOOKUP(A2,Rates!A:A,Rates!B:B)`. Refresh that copy when prices change.
  For a one-off join use `query --with`. External references can read only
  the values saved in the file.
- `?` means unknown. Excel can compute unsupported functions (CELL,
  NORM.DIST), regex look-ahead and back-references, missing linked
  values and formulas over the memory limit. Circular references get no result.
  A supported Excel function can be unknown here even inside IFERROR.
  A trusted Excel result survives until its inputs change.
- Excel's language can decide how to read `1,200`, `1.5`, `03/05/2026`,
  `May 2026` or a criterion like `"<1/2/2020"`. Enter numbers and ISO dates
  as values. TEXT with month or day names, AM/PM, locale tags other than
  `[$-409]` or local codes like `ÅÅÅÅ` can also be unknown.
  The same goes for comparisons and approximate lookups that depend on
  Nordic letter order or platform differences (`Öl` vs `Zebra`, `co-op` vs `coop`).
- A formula reading another workbook (`[1]Rates!B2`) is computed as Excel
  does with that workbook closed: from the values this file keeps of it.
  Its tables are `#REF!` then. A result Excel stored stays, whatever the
  kept values say, until an edit touches the formula or what it reads. In
  a file that asks Excel to recalculate it may be out of date, so there it
  stays in the file and reads as `?`.
- A report laid out in sections under one header (a heading row such as
  `West`, its lines, a subtotal; then `North`, ...) reads as one table:
  `info` lists the sections, and `query` and `lint` take in all of them.

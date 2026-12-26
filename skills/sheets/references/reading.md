# Reading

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

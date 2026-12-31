# CSV files

    sheets peek data.csv
    sheets sort data.csv data Amount:desc
    sheets convert data.csv data.xlsx      # then: sheets fmt data.xlsx
    sheets convert book.xlsx sales.csv --sheet Sales
    sheets convert book.xlsx sales.csv --like original.csv

- CSV and TSV have one sheet named for the file. Excel's initial `sep=;`
  sets the separator before row 1 and survives edits. For a directive on
  standard input use `write --from csv`. Unchanged fields keep
  their bytes, including quotes. Edits retain decimal convention, encoding
  and line endings. UTF-16 needs clear byte order.
- A lone separator under one heading could be text. Check `file_warning`
  and quote literal separators before adding columns.
- CSV stores values only. Its change report counts cells written.
  Convert to .xlsx for formulas, charts, formatting or more sheets.
- So `set` on a CSV computes from the values as they were, and a column
  can change in place: `sheets set prices.csv 'D2:D41' '=ROUND(D{r}*1.05,2)'`
  raises every price by 5%. New values take the style of their column
  (`1.311,45` in a `1.249,00` column).
- `convert` to a workbook keeps formulas in the CSV as text, one nobody quoted split at
  its commas as Excel splits it, and says so; the `write -i … --clear` it names
  enters them as formulas.
- Edits are read back before saving. A field changing another's reading
  or losing information blocks the save. An unclosed quote blocks edits,
  conversion, query output and sheet copies.
- `convert` to CSV refuses a sheet with results nobody knows, and names them:
  `--leave-out-unknown` leaves their fields empty. Use a new filename or explicitly `--replace`.
- `convert` to CSV writes plain values (1200, 2026-03-01, 12%); `--bom`
  helps Excel read accented letters. `--like original.csv` writes the way
  that file is written, and rows it holds too as they stand there: for a
  workbook made of a CSV file that goes back where it came from. From CSV to
  CSV all stays as it is, unless `--delimiter` or `--bom` ask otherwise.

# CSV files

    sheets peek data.csv
    sheets sort data.csv data Amount:desc
    sheets convert data.csv data.xlsx      # then: sheets fmt data.xlsx
    sheets convert book.xlsx sales.csv --sheet Sales
    sheets convert book.xlsx sales.csv --like original.csv

- A .csv or .tsv is one sheet named after the file. An isolated unquoted
  pipe, semicolon or tab under a single heading can be text. Check stderr
  or `file_warning` in JSON. Quote literal separators before adding
  columns to an ambiguous file. Edits retain
  delimiter, decimal commas, quotes, encoding, line breaks and untouched
  rows, and are read back before saving. UTF-16 needs a clear byte order.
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
  `--leave-out-unknown` leaves their fields empty. Use a new filename or explicitly `--replace`.
- `convert` to CSV writes plain values (1200, 2026-03-01, 12%); `--bom`
  helps Excel read accented letters. `--like original.csv` writes the way
  that file is written, and rows it holds too as they stand there: for a
  workbook made of a CSV file that goes back where it came from. From CSV to
  CSV all stays as it is, unless `--delimiter` or `--bom` ask otherwise.

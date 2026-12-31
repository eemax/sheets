# SQL queries

    sheets query book.xlsx --schema
    sheets query book.xlsx 'SELECT Region, SUM(Revenue) AS Revenue FROM Sales GROUP BY Region ORDER BY 2 DESC'
    sheets query book.xlsx 'SELECT _row, * FROM Sales WHERE Units > 100'
    sheets query book.xlsx 'SELECT ...' --into Summary        # write the result as a new table

- SQLite tables use sheet names (`Sales`, then `Sales_2`) or Excel table names.
  Quote headings with spaces (`"Order ID"`). See `--schema` for types.
  Sheet columns ignore case in comparisons, including WHERE, JOIN, GROUP BY,
  DISTINCT and ORDER BY. Use `Name COLLATE BINARY <> upper(Name)` to find
  ASCII lowercase. To ignore case after a function use `trim(Name) COLLATE sheets_text`.
- Sections share a table. Use `GROUP BY _section` for totals
  by heading. Check notes for gaps. To include rows below a gap, use
  `--table data=Sales!A1:D90` and select from `data` (blank rows too).
- Numbers are numbers (percentages as fractions: 12.5% is 0.125; time that counts
  past a day, 36:00, as days: 1.5). Dates are ISO text, so `date()`, `strftime()` and
  comparisons work. TRUE is 1, a blank NULL. `_row`, there when you name it
  (`*` leaves it out), is the sheet row of a record, for going back to the cells.
- `1/2` is 0.5. SUM, AVG, numeric MIN/MAX and numeric comparisons skip text,
  even `007`. Use `Code='007'` for the text key. Text sorts after numbers.
  `COUNT(Score)` includes text, `COUNT(Score+0)` skips it. To include numeric
  text use `SUM(CAST(Score AS REAL))` (also takes numeric prefixes).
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
- SQL is read-only and stops after one minute. Pivot tables give stored figures.
  For a mixed column, use `CAST(Code AS TEXT)='007'` to match that exact text.
- `--into Sheet` replaces that sheet with the result, `--into Sheet!C5`
  writes it at that cell. Columns named like a source column keep its
  number format.
- `--with prices.xlsx` reads another workbook beside it (again for more, a
  CSV file too), by its file's name, or by one given: `--with old=jan.xlsx`.
  Its tables are `prices.List`; a table named alone is the first file's, or
  that of the only workbook that has it. Nothing is written to the others.

      sheets query orders.xlsx --with prices.xlsx 'SELECT o.Item, o.Units * p.Price AS Total FROM Orders o JOIN prices.List p USING (Item)'

# SQL queries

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

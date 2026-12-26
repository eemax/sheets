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
- Numbers are numbers (percentages as fractions: 12.5% is 0.125). Dates
  are ISO text, so `date()`, `strftime()` and comparisons work. Errors and
  blanks are NULL. Total rows are left out. `_row`, there when you name it
  (`*` leaves it out), is the sheet row of a record, for going back to the cells.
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

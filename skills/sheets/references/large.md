# Large files

Reading a large workbook (over 1 MB) the first time keeps a parsed copy in
the user cache, so later commands on the same file start in a fraction of
the time. The copy is used only for exactly the same file contents.
`SHEETS_CACHE=off` turns this off; `SHEETS_CACHE_DIR` moves the cache.

Writing values, inserting and deleting rows, and appending to a table
rewrite only the sheets they change, so they stay quick on large files:
about a second for one cell of a 200,000-row sheet (three the first time
the file is read). Other edits (styling, names,
columns, sheets, copy, move, sort), and listing styling (`cond --list`,
`style --show`, `view`), load the whole workbook, which takes several
seconds at that size. Put a large file's styling into one `do` batch.

Formula results missing from a file (written by a tool that does not
calculate, such as openpyxl) are computed on demand. On a large sheet the
first such value takes a few seconds. Files saved by Excel carry their
results.

Whole columns work well for lookups and for `COUNTIF` or `SUMIFS` with
equality tests. Formulas that scan all rows for each result get slow
around 10,000 rows:

- a rolling `SUMIFS` with changing bounds, or `STDEV` over a growing range;
- a text anywhere in others (`COUNTIF(B:B,"*"&B2&"*")`, `SEARCH` over a
  column): put what is looked for in a helper column and compare with `=`;
- `MAP`, `BYROW`, `REDUCE` or `SCAN` over a column within every row: write the
  row's own formula, or one array formula for the column;
- `(A$2:A$9=A2)/COUNTIF(A$2:A$9,A$2:A$9)`: `COUNTIF` in a helper column, then
  divide by it.

Try such a column on a few hundred rows first. Calculating stops after about 15
seconds: what is left has no result in the file, the answer says how many, and
Excel works them out when it opens it.

# Rows, columns and sheets

    sheets rows insert book.xlsx Sales!5 -n 3     # three empty rows before row 5
    sheets rows insert book.xlsx Sales!5:7        # the same
    sheets rows delete book.xlsx Sales!5:9
    sheets cols insert book.xlsx Sales!C
    sheets cols delete book.xlsx Sales!C:D
    sheets cols insert book.xlsx 'Sales[Net]' '=[@Price]*(1-[@Discount])' --before Margin
    sheets cols delete book.xlsx 'Sales[Net]'     # a column of an Excel table
    sheets rows group book.xlsx Sales!5:9 --fold  # also: ungroup, fold, unfold; and cols
    sheets sheet add book.xlsx Notes --after Sales
    sheets sheet rename book.xlsx Sales 'Sales 2026'
    sheets sheet copy book.xlsx Sales Backup
    sheets sheet copy book.xlsx Rates --from prices.xlsx   # a sheet of another workbook, or CSV file
    sheets sheet redate book.xlsx April --months 1   # a copied month's rules: dates and messages
    sheets sheet move book.xlsx Summary --first
    sheets sheet hide book.xlsx Backup            # and: show
    sheets sheet delete book.xlsx Old

- References follow the cells, on every sheet: formulas, names, merged
  cells, conditional formats, validations, filters and tables, and what else
  names a cell: sparklines, charts, the cell a check box or a shape is
  linked to, page breaks, protected ranges, scenarios, pivot tables' sources
  and places. A formula that pointed into deleted rows or columns becomes
  #REF!, as in Excel, and the output lists those formulas.
- What stays where it was, as in Excel, the output says: a link to a place
  in the workbook (`Data!C5`) keeps its address when that cell moves or its
  sheet is renamed (`sheets link` sets it anew). Deleting a filter's header
  row or the one column it is set on takes the filter off and shows its rows;
  with other columns filtered too, those judge the rows again.
- Edit pivot output in Excel. Refresh there after changing the source.
  `sheet copy` names omitted pivots and keeps their displayed cells.
  Workbook-wide `replace` skips pivot cells, `fmt` skips their sheets.
  The VBA code name and module stay with the original.
- In `Jan:Mar!A1`, both ends follow a rename. Move or delete an end
  in Excel. Chart tabs can be hidden or shown but have no cells.
- Don't split pivot or what-if tables or delete a slicer's column.
- A conditional format's or validation's formula is written for the first
  cell of its range (`=$D2=1` over A2:F50). Deleting that first row keeps
  the formula reading each cell's own row, as Excel does.
- Chart data ranges and Excel tables (Insert › Table) move with their
  cells too. Deleting an Excel table's header row or all of its data rows
  is refused with the reason. Deleting its totals row leaves a table
  without one.
- **Groups** (Data › Group): `rows group` puts rows one level deeper (seven at
  most), `--fold` hides them, `rows fold` and `rows unfold` close and open them.
  The row that sums a group up is the one below it; `--summary above` sets that
  for the sheet. Groups side by side at one level are one group: folding one
  folds both, and the output names the whole. Unfolding shows rows hidden by hand
  or a filter too, and names them. Rows put in take the level of the row above and show; rows
  copied or moved whole bring theirs along. Totals by `SUBTOTAL(109, …)`, as in
  a table's total row, leave folded rows out, as in Excel.
- Inserted rows take the look of the row above, inserted columns that of
  the column left, as in Excel, with only the borders both neighbours
  share: at a block's edge a `to finish:` line gives the rest. A row inserted just below a header
  looks like the header, and the output says so, with the command that
  gives it the data's look.
- `cols insert` with `'Table[New column]'` adds a column to an Excel table
  (at its end, or `--before` a column), its formula filled down and in
  every row added later. Only the cells in the table's rows move, as in
  Excel. It is refused, and nothing changed, where that would cut another
  table, a merge, an array or a rule in two, or where the formula names a
  column the table lacks. `Sales!C` moves the whole sheet's columns, and
  the table takes the new one as `Column1`.
- Renaming a sheet updates every reference to it, including in charts.
- `sheet copy` gives the copy names of its own for those that read the sheet, as
  in Excel, so `=SUM(Vals)` there reads the copy; the output names them. Its Excel
  tables come along under new names, as in Excel (`Sales3`), and the copy's
  formulas read them.
- `sheet copy --from` brings a sheet looking as it does there: where the themes
  differ, its colours no longer change with this one's. A formula that reads
  another sheet becomes its value. Floating pictures come along. In-cell pictures
  become #VALUE! with a warning.
- `sheet delete` refuses while formulas elsewhere still refer to the sheet,
  and lists them. `--force` deletes anyway; those references become #REF!.
- `sheets name book.xlsx Rates!B2 Tax_Rate` names a cell or range, for
  formulas to use (`=[@Price]*Tax_Rate`); a name that exists moves there.
  `--rename Tax_Rate VAT` changes every formula, rule, chart and name that
  uses it, but not text (`INDIRECT("Tax_Rate")`), which it lists.
  `--delete VAT` refuses while it is used; `--force` leaves `#NAME?`.
  `--list` shows all names; `--sheet Sales` is for a sheet's own.
- Excel table column names follow their header cells, as Excel requires:
  changing a header renames the column, and an emptied header becomes
  `Column1`. Formulas naming the old column (`Sales[Units]`, `[@Units]`)
  are rewritten to the new name, as Excel does.
- `write --clear` and `query --into` refuse a sheet holding an Excel
  table (`table remove` first).

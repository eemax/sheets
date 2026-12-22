# Excel tables

    sheets table add book.xlsx 'Data!A1:E40' --name Sales --total
    sheets table resize book.xlsx Sales A1:F60    # the header stays where it is
    sheets table total book.xlsx Sales Units=average Net=sum   # --off takes it away
    sheets table rename book.xlsx Sales Orders    # formulas naming it follow
    sheets table style book.xlsx Sales medium9    # or none
    sheets table remove book.xlsx Sales           # a range again: its cells stay

- An Excel table (Insert › Table) has a name for formulas (`=SUM(Sales[Net])`),
  grows with what is typed below it, and fills its formula columns down. `fmt`
  gives a range the house style instead; make a table when asked for one, or
  when formulas are to read it by name.
- `table add` takes a range, or a sheet or one cell for the whole block. The
  first row is the header; `--no-header` puts one in. Header cells become text,
  each its own (`Column1`, `Price2`), and the output names what it changed.
  Merged cells in the range are unmerged, as in Excel, and each is named.
- Refused, as in Excel, with the reason: a range over part of another table, a
  name that is taken or could be a cell (`T1`), a table with no data row left.
- `table resize`: new rows get the formula columns' formulas, and what named a
  column left out becomes `#REF!`, which the output lists. A total row is part
  of the range.
- A total row moves the cells below the table down a row (`--off`, up), only in
  the table's columns, as in Excel. The output names them, and warns where a
  block beside them stayed: keep a table clear of what is below it.
- What reads a table's cells by address follows a total row put in or taken out
  and a resize: formulas, names, rules, charts, sparklines, and shapes that show
  a cell. What is drawn below the table moves with the cells there.
- `table remove` keeps values, results and look: formulas that named the table
  read its cells (`=SUM(Data!$E$2:$E$40)`), and rows its filter hid show.
- Columns are added and removed with `cols insert` and `cols delete` (below).

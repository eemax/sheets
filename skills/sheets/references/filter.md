# Filters: show only some rows

    sheets filter book.xlsx Sales 'State = Open' 'Units > 100'
    sheets filter book.xlsx Sales 'Region in North, South'   # joins the others; --replace has it alone
    sheets filter book.xlsx Sales                 # what is filtered, how many rows show
    sheets filter book.xlsx Sales --clear State   # or --clear: every row shows again
    sheets filter book.xlsx Sales --reapply       # after values changed
    sheets filter book.xlsx Sales --off           # the buttons too

- As Excel's filter buttons: the other rows are hidden, not deleted, and a
  person sees the choice in the button. The target is a sheet, an Excel table,
  or a range with its header row (`Sales!A3:F90`); left out, the first sheet.
- A condition is a header (or column letter; `Amount (C)` where two columns
  share one) and: `= X`, `<> X`, `> 5`,
  `between 1 and 9`, `in A, B`, `contains x`, `begins with x`, `ends with x`,
  `blank`, `top 10`, `bottom 5%`, `above average`; two comparisons on a column
  join with `and` or `or`. Dates: `>= 2026-03-01`, `in 2026-03`, `in March`,
  `in Q1`. As in Excel, `=` and `in` go by what cells show, `>` by the value.
  `blank` is the empty cells; `= "blank"` is the text blank, as any value may
  stand in quotes.
- **Hidden rows still count** in SUM and COUNTIF; `SUBTOTAL(109,…)` leaves them
  out, and Excel's charts do unless told otherwise. The output names the formulas that count them.
- Values changed under a filter leave the rows as they stand, as in Excel; a
  `to finish:` line says so. Sorting, and deleting shown and hidden rows
  together, is refused until the filter is cleared. `view --filter` over the
  same rows keeps what is chosen.
- To take rows out for good, or to another sheet, use `query --into`.

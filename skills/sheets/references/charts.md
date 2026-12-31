# Charts

    sheets chart add book.xlsx Sales --y Revenue --title 'Norway passed Germany in June'
    sheets chart add book.xlsx Sales --y Revenue --against Budget --title 'June beat the budget'
    sheets chart add book.xlsx Sales --y Revenue,Margin     # money and its percentage, a band each
    sheets chart set book.xlsx Sales!H2 --title 'Germany leads again' --focus Germany
    sheets chart set book.xlsx Sales!H2 --through 14        # its series now end at row 14 (or a column: N)
    sheets chart set book.xlsx Sales!H2 --add Net           # or --drop, --x, --y, --type
    sheets chart set book.xlsx Old!B2 --house --title 'Norway leads'   # any chart, drawn anew in the style
    sheets chart list book.xlsx
    sheets chart delete book.xlsx Sales!H2   # anchor from chart list

- **Say what the chart shows, and it draws the rest.** Look at the data
  first, then give `--title` as the point it makes, a sentence in the
  sheet's own language. The series or category the title names stands out
  in colour and the rest goes grey; `--focus` says it where the title does
  not. Only one can stand out. Name nothing and the chart stays quiet, and
  the answer asks. Another title moves the colour with it, unless `--focus`
  chose it.
- `--against` is a plan, a target or last year: drawn quietly behind.
- A title states no number unless you mean it to stay: it is text, and
  does not change when the data does.
- The unit is the cells' own number format (`sheets style … format=currency`
  first where they have none), said once under the title. A scale in
  `--subtitle` ('Sales, $ thousands') is what the figures are then written in;
  one in the header or format is what the cells already hold.
- The source is a table: a sheet, an Excel table name, `Sheet_2`, or a
  range whose first row is the header. Total rows are left out.
- Without `--type`, dates get a line, many or long labels a bar chart,
  anything else columns. Types: column, bar, line, area, pie, scatter;
  `--stacked` for column, bar and area.
- A chart that would mislead is refused, with the way out: more than 8
  series, pies over 6 slices, columns in different units on one axis.
- After an edit the chart is drawn again over the data as it is: names
  stay at the ends of their lines, the colour goes with its row, also when
  someone filters or sorts in Excel. Where rows
  of one name cannot be told apart, nothing stands out and a line says so:
  give them names of their own, then `chart set --focus`.
- When figures under a title you wrote change, one `to check:` line per
  chart gives the title and what the chart shows now against before:
  `Q4 2026 5.2% → 12%`. sheets does not judge what the title says: read it
  against the figures yourself. No line is no guarantee that it is true.
- `chart set` changes a chart in place, whoever made it, and one that
  sheets did not draw keeps its look, unless you ask for `--house`.
- `render` the sheet afterwards and look at the chart.

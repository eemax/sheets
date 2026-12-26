# Charts in the house style

`sheets chart add` draws Excel's own chart: every mark, name and figure is part of
the chart and reads the cells. No picture, no loose shape, no text box. sheets
writes the chart part itself (`internal/xlsx/chartdraw.go`); excelize only puts it
in the package.

## What it looks like, and why

- **The title makes the point,** the line under it says what is measured and in
  what unit, once.
- **One thing has the colour,** what `--focus` or the title names. The rest is grey.
  Where nobody said what matters, nothing stands out and the answer asks: a stack
  then has a colour for each of its parts, so that none looks chosen. What stands out
  has its name and figure bold and in its colour, in every kind of chart; the
  others' are plain. Only one can (`--focus` with two is refused).
- **Another title moves the colour** where the title chose it. What `--focus` chose stays.
- **Names and figures stand on the marks.** A line is named at its end; no legend
  where names fit. A figure is there where it is read: at the end of the line that
  stands out, on every bar of a short ranking, on the first, the last, the highest
  and the lowest of a long row. No label stands on another: names round a pie move
  along it, the bars under a line get lower, and at last a bar's figure is left out
  (`TestLabelsNeverOnEachOther`).
- **A pie shows shares,** so the line under it says "share of the total" and no unit.
- **A plan stands behind its outcome,** wider and paler.
- **Money and its percentage** have a band each, one over the other, on the same
  months. Two scales never share a band.
- **Font and colours are the workbook's own:** the theme's body font, its first accent
  (or the header's fill, where the sheet has one), greys that are its text colour
  let through. Printed in grey, the one that stands out is still the darkest.
- **More quiet series than there are greys** to tell apart (three beside each other). Lines
  are named at their ends; where the names stand in a legend instead, the answer says
  so and asks for fewer.
- **Times within a day** are categories: a date axis has one place for a whole day.
- **A size with no room for a plot** is refused, by `add` and `set`.
- **Left as it is:** in a stack, a gridline may run through a name beside it.

## The unit of a series

One value holds it (`Unit`, `internal/xlsx/chartunit.go`): the money or percentage,
the scale, and where each was said, read once from the cells' format, the header,
and the line under the title. It decides both how figures are written and the line
that states it, and refuses series one axis cannot show, for `add`, `set` and
`--house` alike.

- **A scale in the format or header** is what the cells hold already: 250 in a column
  "tkr" is 250 thousand, and is written 250 under "tkr".
- **A scale in the line under the title** is what the reader is to see: 5,200,000 kr
  under "Omsättning, tkr" is written 5,200.
- **A header the title shows counts as said there,** as in every title that is not given:
  "Omsättning (tkr) per månad" over "Mkr" states two scales.
- **Where the two do not agree** and nothing tells which holds, the figures stay as
  they are in the cells, the unit is said, and the answer says why.
- **A title states no scale.** "Up by 0.4 million" never takes the unit line away.

`TestScaleSaid` and `TestUnitsApart` hold the tables.

## One owner

`settleCharts` (`internal/xlsx/charthouse.go`) runs on the finished file of every
edit, in both editors. For each chart in the style it reads what the chart is about
out of the chart part itself (`readHouse`): nothing is recorded beside it.

- **As sheets would have drawn it before the edit:** it is drawn again, over the
  data as it is now.
- **What stands out is the bar with the colour** in the file: its own point (`c:dPt`)
  says which row it is, before any row moves. The hidden name is asked first only
  because someone may have moved the rows in Excel, which leaves the colour behind.
- **One matcher** (`matchRows`, `internal/xlsx/rowtrail.go`) says which row was which: by
  the row itself where the edit knows where it put its rows, then by name and figures
  together, then by place where the order is as it was. Never by the first of a name.
  The colour, the line of what to check and the title all read it. Where two rows
  cannot be told apart nothing gets the colour, and an edit says so
  (`TestColourStaysOnItsBar`, `TestHostileTables`). The hidden name asks for the figure
  too where a name is there twice.
- **The rows it draws are all it reads:** on a workbook of 100,000 rows an edit with a
  chart takes about a quarter of a second more than one without
  (`TestChartsReadTheirRows`).
- **In a workbook a program holds** (the package `sheets`) a chart is an edit like any
  other: said, taken out and put back (`TestHeldChart`). A cell typed there gives the
  next version before its file is written, but not where a chart in the style reads it
  (`facts.drawn`): that one is written, as the chart may be drawn otherwise.
- **Given another look by someone in Excel:** it keeps it. Only the names at the
  ends of its lines move to where the lines end now, and the colour goes with its row.
- **What changed under a title** is said after the edit (`ChartsSaid`), in one line per
  chart and command: the title, and what the chart shows now against before, with what is
  known besides (what stood out is gone, renamed, no longer the largest, over its
  plan). What a title claims is not parsed, so no line is no guarantee. Where the
  title names a bar that is there and has no colour, the line is one `to finish:` with
  the `--focus` that gives it back.

A chart without the marker is someone else's, and is never drawn again unless asked
(`chart set --house`).

## For a program that reads the file

- **The marker:** the drawing's `xdr:cNvPr` has `name="sheets chart N"`, or
  `name="sheets chart N (focus chosen)"` where `--focus` chose what stands out.
- **Every series reads cells**, but for two: a chart where one bar or slice stands
  out has two helpers after them, which read hidden names of its sheet. The *cover*
  (`_sheets.chartN.focus`) draws grey over every bar where the colour in the file is on
  another row than its own; the *follow* (`_sheets.chartN.follow`) draws the colour,
  and the bold figure, on the right one. Both find the row by what its cells say, among
  the rows that show. They have no name of their own, and are empty as long as the
  colour is where it belongs. Leave them out if you do not evaluate names.
- **Marks count the points that show.** Excel gives a hidden row's point no number, so
  the `c:idx` of a colour, of a name at a line's end and of any other single mark
  counts from the first row shown. A mark whose own point is hidden is kept under a
  number no point has (2^20 and its row): it draws nothing, and is there again when
  the row is.
- **What stands out:** a `c:dPt` with the accent colour, on a bar or slice; a
  line's own colour. `View` of the package `sheets` gives it by the point's number
  (`Series.PointColors`), and leaves the cover out.
- **Names at the ends of lines** are a `c:dLbl` on the last point (`showSerName`,
  `showVal`), some moved by a `c:manualLayout`. On a date axis its `c:idx`
  counts points by date, not by row (below).
- **Greys** are `tx1` with `lumMod`/`lumOff`, or with `alpha`: they turn with the theme.
- **The title** is one rich text: the first paragraphs the title, the smaller ones
  after them the line under it.
- **Two bands:** two value axes with a fixed `min` and `max`, so that neither line of data
  gets into the other's half.

## What desktop Excel does (16.118 on a Mac, 2026-12-23)

Seen in Excel, and kept as files in `internal/xlsx/testdata/chart_hand_*.xlsx` (edits
made by hand and saved there), `charts/house_excel.xlsx` (one chart of every
kind, saved by Excel) and `internal/render/testdata/charts` (Excel's pictures of
them, which `render` is held to).

- **On a date axis a label's `idx` counts points by date**, whatever the order of
  the rows; rows without a date come last. On a category axis it is the row.
- **A filter, a sort, or rows hidden in Excel** keep the colour with its row: Excel draws
  only the rows shown, numbers its points anew and leaves the mark where it was, and the
  two hidden names see that and draw the bar right, with its bold figure, or a pie's
  slice with its name. Hide the row itself and nothing stands out; show it and it
  does again. What they cannot follow, until the next edit with sheets:
  - the row renamed: nothing stands out;
  - two rows with the same name and the same figures: nothing tells them apart;
  - a name of some 1,500 characters or more: a formula has no room to find it (8,192 at most),
    so all bars are grey once the row is elsewhere, and from about 7,800 on the colour stays
    at its place;
  - columns hidden where the categories run along a row: no function of Excel tells;
  - **the name at a line's end, and a line's one bold figure:** they stay with
    the number of their point. With the last row out of sight the name is gone, or
    stands inside the line where the rows after it are fewer. Following them takes OFFSET,
    which would be worked out at every change of the workbook.
- **A row inserted** moves them. **A row deleted** does not: a name at the end of a
  line that got shorter is gone, until the next edit with sheets.
- **A sheet copied** in Excel: the copy's chart reads the copy's cells, but still the
  *original* sheet's hidden names. So a copy sorted by hand keeps its colour at the
  place, on another bar. The next edit with sheets puts it right.
- **A column deleted** drops its series.
- **TRUE and FALSE as categories** are the numbers 1 and 0 to Excel, which names them by the
  axis's format (`"TRUE";;"FALSE"`). A pie has no axis: its labels say 1 and 0.
- **Text among the figures** is drawn as 0. sheets says so (`to check:`) when an edit puts it there.
- **A formula holds a text of at most 255 characters:** a longer category is joined in the
  hidden name from pieces.
- **A label's format counts only with `sourceLinked="0"`.** openpyxl leaves that out as
  it saves, and Excel then writes 18400000 where 18.4 stood. openpyxl also names every
  drawing "Chart 1"; the chart is then known by its hidden name, or by the ink
  of its axis (`houseDrawn`), and the next edit with sheets draws it whole again.
- **Missing values are a gap** where the chart does not say (`dispBlanksAs` left out, as
  XlsxWriter does), though the file format's default is zero:
  `internal/render/testdata/blanks`.
- **A fixed step has Excel begin the axis at a multiple of it,** and at zero where all
  points have the same number. So years under a scatter get whole steps (1, 2, 5, …; at
  2.5 the tick at 2022.5 reads 2023), and a single year none: a step of 1 from zero
  would write 2,000 of them (`TestScatterOfYears`).
- **Excel starts bars and areas above zero too,** where all values lie within a sixth of
  the highest: 144 to 160 from 100, and stacked ones by where each part ends. So there, and
  only there, the file says that the end is zero (`standOnZero`): an axis with an end that is
  set shows nothing beyond it, should the cells come to hold a loss.
- **The PDF puts a scatter chart's points out of place;** the screen has them right.
  Pictures are therefore taken from a web page Excel saves (`scripts/excel-charts.sh`),
  which holds what it draws on the screen. `save as picture` answers "Parameter error".
- Excel leaves out the text properties of an axis that is not shown, as it saves.

## What render says it does not draw

`render` draws every chart by the file, and ends with `not drawn:` for what it leaves
out or draws plainer: labels taken from cells, gradients, one marker or stretch of
line with a look of its own, trendlines, error bars, drop lines, a third dimension
(`TestRenderSaysWhatItLeavesOut`). It is held to Excel's pictures by shape, by every
word and by the gridlines (`TestChartWords`), and draws or refuses a broken file within
seconds (`TestRenderHostileCharts`).

## What may look different elsewhere

- **Excel for Windows** was not seen. It draws text with other widths (ClearType, and
  Aptos or Calibri as installed), so a title may fold a word earlier or later than
  here, and a name at a line's end stand a pixel or two nearer. Room is left for
  it: lines are folded at four fifths of the width.
- **LibreOffice** draws the charts, but does not work out the hidden names: the
  helpers are not there, which only matters after a sort or a filter. A workbook *saved* by it has no
  cover, its greys are written out as colours, and a plan's bars take a colour of
  their own and the width of the others. sheets then takes the chart for one
  restyled: the colour goes with its bar and names with the ends of their
  lines, and `chart set --house` draws it anew.
- **PowerPoint** was not seen (not installed here). A chart pasted with "keep source
  formatting" keeps the workbook's font and colours; with the slide's theme it
  takes those, as every colour but the accent of a header is the theme's.

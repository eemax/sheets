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

## One owner

`settleCharts` (`internal/xlsx/charthouse.go`) runs on the finished file of every
edit, in both editors. For each chart in the style it reads what the chart is about
out of the chart part itself (`readHouse`): nothing is recorded beside it.

- **As sheets would have drawn it before the edit:** it is drawn again, over the
  data as it is now.
- **What stands out is the bar with the colour** in the file: its own point (`c:dPt`)
  says which name it is, before any row moves, and after the edit the colour goes to
  that name. The hidden name is asked first only because someone may have moved the rows
  in Excel, which leaves the colour behind. A copied sheet, a name lost, rows
  sorted in the same batch: `TestColourStaysOnItsBar`. Where neither says, nothing
  gets the colour and an edit says so. It never falls back to the first.
- **Given another look by someone in Excel:** it keeps it. Only the names at the
  ends of its lines move to where the lines end now, and the colour goes with its row.
- **What changed under a title** is said after the edit (`ChartsSaid`), in one line per
  chart and command: the title, and what the chart shows now against before, with what is
  known besides (what stood out is gone, renamed, no longer the largest, over its
  plan). What a title claims is not parsed, so no line is no guarantee.

A chart without the marker is someone else's, and is never drawn again unless asked
(`chart set --house`).

## For a program that reads the file

- **The marker:** the drawing's `xdr:cNvPr` has `name="sheets chart N"`, or
  `name="sheets chart N (focus chosen)"` where `--focus` chose what stands out.
- **Every series reads cells**, but for one: a chart where one bar or slice stands
  out has a *cover*, the last series, which reads the hidden name `_sheets.chartN.focus`
  of its sheet. It has no name of its own to show, and is empty as long as the
  colour is where it belongs. Leave it out if you do not evaluate names.
- **What stands out:** a `c:dPt` with the accent colour, on a bar or slice; a
  line's own colour.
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
- **Sorting the rows** moves neither a point's colour nor its label: they stay at
  their place. That is what the cover is for: it draws the bar grey where another
  name has come under the colour. Nothing is then singled out, until the next edit with
  sheets puts the colour on its bar again. In bars the bold figure is covered too, by a
  plain one; a pie's bold name stays at its place, on another slice, until then.
- **A row inserted** moves them. **A row deleted** does not: a name at the end of a
  line that got shorter is gone, until the next edit with sheets.
- **A sheet copied** in Excel: the copy's chart reads the copy's cells, but still the
  *original* sheet's hidden name. So a copy sorted by hand keeps its colour at the
  place, on another bar. The next edit with sheets puts it right.
- **A column deleted** drops its series.
- **A label's format counts only with `sourceLinked="0"`.** openpyxl leaves that out as
  it saves, and Excel then writes 18400000 where 18.4 stood. openpyxl also names every
  drawing "Chart 1"; the chart is then known by its hidden name, or by the ink
  of its axis (`houseDrawn`), and the next edit with sheets draws it whole again.
- **The PDF puts a scatter chart's points out of place;** the screen has them right.
  Pictures are therefore taken from a web page Excel saves (`scripts/excel-charts.sh`),
  which holds what it draws on the screen. `save as picture` answers "Parameter error".
- Excel leaves out the text properties of an axis that is not shown, as it saves.

## What may look different elsewhere

- **Excel for Windows** was not seen. It draws text with other widths (ClearType, and
  Aptos or Calibri as installed), so a title may fold a word earlier or later than
  here, and a name at a line's end stand a pixel or two nearer. Room is left for
  it: lines are folded at four fifths of the width.
- **LibreOffice** draws the charts, but does not work out the hidden name: the cover
  is not there, which only matters after a sort. A workbook *saved* by it has no
  cover, its greys are written out as colours, and a plan's bars take a colour of
  their own and the width of the others. sheets then takes the chart for one
  restyled: the colour goes with its bar and names with the ends of their
  lines, and `chart set --house` draws it anew.
- **PowerPoint** was not seen (not installed here). A chart pasted with "keep source
  formatting" keeps the workbook's font and colours; with the slide's theme it
  takes those, as every colour but the accent of a header is the theme's.

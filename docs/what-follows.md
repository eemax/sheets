# What names a cell, and what becomes of it

A workbook names cells in many places besides its formulas: a sparkline's data,
a page break, a check box's linked cell, a chart's anchor. When rows or columns
come or go, cells are moved, or a sheet is renamed or deleted, each of these has
to follow, or a file that looks right is wrong. This page lists every one the
file format has, and what sheets does.

`TestFollowPlaces` (`internal/cli/follow_places_test.go`) reads this table. It,
`TestFollowRarePlaces`, `TestFollowTableWhole` and `TestFollowEveryEdit` fail when the format's schema has a place the table leaves
out, when no test tries a place (a row may name the test that holds it, which
has to be there), when a place does not do what its row says after any kind of
edit in either editor, also in a file that writes its namespaces with other
prefixes, and when an editor learns a kind of edit the test does not know by
name. Where a place goes was
recorded from desktop Excel (`internal/xlsx/testdata/follow`,
[excel-oracle.md](excel-oracle.md)).

What becomes of a place:

- **reference**: rewritten as a cell's formula would be. The cells deleted, it
  says `#REF!`, as in Excel, and `check --against` calls it broken.
- **with cells**: it stands on cells and goes where they go; deleted with them.
- **object**: drawn over cells and moved with their rows and columns; one wholly
  in rows deleted is deleted. "Don't move or size with cells" holds it still.
- **stays**: left as it was, for the reason given.
- **remade**: worked out again when saving, from what it is about.
- **by name**: names a sheet, table, column or name, and follows its renaming.

A place is written `element@attribute`, or `element` for its text, as in the
XML; more than one is separated by a space.

`check --against` compares charts, shapes, controls, pictures, merges, macros, sparklines, validations,
conditional formats, names, tables, notes, links, filters, slicers, pivot
tables, page breaks, protected ranges and scenarios: lost, broken or reading
other cells. A drawing that stayed behind when rows or columns moved the cells
under it is told as changed, with where its cells are now; not one set to hold
still, nor one put somewhere else. It counts, sheet by sheet, what else a file holds and says what
there is less of (`fewer`, `internal/xlsx/features_rest.go`):

- **On a sheet:** frozen and split panes, tab colors, hidden and
  grouped rows and columns, hidden sheets, ignored errors, recorded sorts,
  consolidation, and protection that is on: each lock by its name (`locks on
  sorting`), passwords, and where cells were unlocked or formulas shown, how many
  are left locked or hidden.
- **How it is shown:** gridlines, headings, zeros or outline symbols turned off,
  formulas shown, right to left.
- **How it prints:** print areas and titles, page setup, print options, fit to
  page, headers and footers.
- **For the workbook:** each lock of its structure, iterative and manual
  calculation, precision as displayed, 1904 dates, cell watches and
  kinds it has no name for.

A count tells that something is gone, not that it changed (a print area made
smaller, another paper size). What it does not look at at all:

- the width of columns and the height of rows;
- the zoom, what is selected or scrolled to, page break preview, and the
  workbook's window;
- the theme, and a cell's font, fill and border;
- how often and how finely iterative calculation runs;
- printer settings (resolution, copies), phonetic guides, and compatibility
  settings of old programs;
- the document's properties (its author, say).

| Place | What it says | Becomes | Notes |
|---|---|---|---|
| `f` | a cell's formula; a sparkline's, chart's or rule's data | reference | Over a table's rows, it takes in those the table gets. A sparkline whose data was deleted is left empty, as in Excel. |
| `f@ref` | the cells a shared or array formula, or a what-if table, fills | with cells | An edit through an array or a what-if table is refused, as in Excel. |
| `f@r1` `f@r2` | the input cells of a what-if data table | with cells | One deleted keeps the address it had, marked `del1` or `del2`, as Excel does. |
| `c@r` | a cell's own address | with cells | Held by `TestExcelEdits`. |
| `definedName` | what a name refers to | reference | A table's column (`Sales[Net]`) stays one, so the name grows with the table. |
| `definedName@localSheetId` | the sheet a name belongs to, by its position | by name | Held by `TestFollowLocalNames`. |
| `mergeCell@ref` | merged cells | with cells | |
| `hyperlink@ref` | the cells a link is on | with cells | |
| `hyperlink@location` | the place in the workbook a link goes to | stays | Excel leaves these too, on row edits and when the sheet is renamed. sheets says so whenever an edit leaves a link behind (as it does for the shapes, sparklines and protected ranges that stay when cells are cut from under them). |
| `conditionalFormatting@sqref` `sqref` | the cells a rule, a sparkline or a 2010 validation is on | with cells | |
| `formula` | a conditional format's formula | reference | |
| `cfvo@val` | the end of a color scale or data bar, as a formula | reference | |
| `dataValidation@sqref` | the cells a validation is on | with cells | |
| `formula1` `formula2` | a validation's formulas | reference | |
| `autoFilter@ref` | a sheet's, table's or custom view's filter | with cells | Goes with its header row; the rows it hid show. |
| `filterColumn@colId` | the column filtered, counted from the filter's first | with cells | The only one set goes with its column, and its rows show. One of several goes and the others judge the rows again; a table's the same. Held by `TestFollowAsExcel`. |
| `sortState@ref` `sortCondition@ref` | how the rows were last sorted | with cells | |
| `brk@id` | a page break, by the row or column before it | with cells | It belongs to the line after it, and is deleted with that one. |
| `protectedRange@sqref` | cells a protected sheet lets some people edit | with cells | |
| `ignoredError@sqref` | cells whose green triangle was dismissed | with cells | |
| `cellWatch@r` | a cell in the Watch Window | with cells | Its cell deleted, Excel keeps the address, and so does sheets. |
| `inputCells@r` | a cell a scenario changes | with cells | |
| `scenarios@sqref` | the result cells of the scenarios | with cells | |
| `cellSmartTags@r` | a cell with smart tags (Excel 2003 to 2007) | with cells | |
| `dataRef@ref` | the cells Data > Consolidate last read | stays | Excel keeps the range as it was entered. |
| `dataRef@sheet` `dataRef@name` | the sheet or name they are on | by name | Not when it says a file too (`r:id`), which Excel writes even for its own workbook: that is left, as in Excel. Held by `TestFollowNameRenamed`. |
| `webPublishItem@sourceRef` | cells published as a web page | with cells | Left as they were when deleted. |
| `controlPr@linkedCell` `controlPr@listFillRange` | the cell and list of an ActiveX control | reference | |
| `anchor` | where a control is, in its sheet | object | |
| `twoCellAnchor` `oneCellAnchor` | where a chart, shape, picture, slicer or control is drawn | object | |
| `sp@textlink` | the cell a shape shows | reference | |
| `cameraTool@cellRange` | the cells a linked picture shows | reference | |
| `formControlPr@fmlaLink` `formControlPr@fmlaRange` `formControlPr@fmlaGroup` `formControlPr@fmlaTxbx` | the cells a form control writes to and lists | reference | |
| `FmlaLink` `FmlaRange` `FmlaGroup` `FmlaTxbx` `FmlaPict` | the same, in the sheet's old drawing (VML) | reference | |
| `sqref15` | the cells of a chart's filtered-out series (`c15:sqref`) | reference | |
| `pivotSource` | the pivot table a pivot chart draws, by its sheet | by name | |
| `comment@ref` `threadedComment@ref` | the cell a note or comment is on | with cells | Cells with a comment thread are not cut and pasted: sheets refuses. Held by `TestNotesMoveWithRows` and `TestThreads`. |
| `table@ref` | an Excel table's cells | with cells | |
| `table@name` `tableColumn@name` | a table's and a column's name | by name | No command renames a table; a column takes its header's text. Held by `TestTableColumnNames`. |
| `calculatedColumnFormula` `totalsRowFormula` | what a table's new rows and its total get | reference | The formula most of the column's rows have by then (a running balance goes on as it was). |
| `location@ref` | where a pivot table stands | with cells | Rows, columns or cells through one are refused, as in Excel. Held by `TestFollowAsExcel`. |
| `worksheetSource@ref` `rangeSet@ref` | the cells a pivot table reads | with cells | Over a table's rows, it takes in those the table gets, as in Excel. Left as they were when deleted, as in Excel; the pivot table shows its old results until refreshed. |
| `worksheetSource@sheet` `rangeSet@sheet` | the sheet a pivot table reads | by name | Its sheet deleted, it keeps the name, as in Excel. |
| `worksheetSource@name` `rangeSet@name` | the table or name a pivot table reads | by name | Held by `TestRenameNameReaches` and `TestFollowNameRenamed`. |
| `tableSlicerCache@tableId` `tableSlicerCache@column` | the table column a slicer filters | stays | Both are ids, which no edit changes. Deleting that column is refused: Excel deletes the slicer with it. |
| `nsvFilter@ref` `columnFilter@colId` `sortRule@colId` | a sheet view's own filter and sort | with cells | |
| `singleXmlCell@r` | a cell mapped to XML | with cells | Left as it was when deleted. |
| `parameter@cell` | the cell a query's parameter is read from | reference | |
| `webExtension` | the cells an add-in's content is bound to | reference | |
| `dimension@ref` | the cells a sheet uses | remade | Held by `TestFollowRemade`. |
| `cell@r` `c@ref` | the calculation chain; a cell of another workbook as last read | remade | Excel makes the chain again. A linked workbook's cells are its own, and stay. Held by `TestCalcChain`. |
| `pane@topLeftCell` | the first cell shown below frozen rows | remade | The frozen rows and columns follow. Held by `TestPanesMove`. |
| `sheetView@topLeftCell` `customSheetView@topLeftCell` `selection@activeCell` `selection@sqref` | how far the sheet is scrolled, and what is selected | stays | A place on the screen, not on cells: Excel's stays at the same address too. |
| `sheetPr@syncRef` | where two windows scroll together | stays | As the selection. |
| `oleSize@ref` | the part of the workbook shown when embedded in a document | stays | It is a window's size. |
| `pivotArea@offset` | a part of a pivot table, counted from its own corner | stays | Relative to the pivot table, which moves. |
| `controlPr@macro` `objectPr@macro` | the macro a button runs | stays | sheets does not read or change VBA, nor the cells its text names. |
| `tr@r` | a cell a live data feed (RTD) goes to | with cells | Left as it was when deleted: Excel makes the list again from the formulas. |
| `raf@ref` `rcft@sheetId` `rfmt@sqref` `rm@source` `rm@destination` `rqt@ref` `rrc@ref` `rcmt@cell` `undo@r` `undo@dr` `oldFormula` `nc@r` `oc@r` | the change history of an old shared workbook | stays | A log of what was, at the addresses it had. |

## When the cells themselves move

Both editors use the same rules. A sort permutes records inside its rectangle.
It leaves references to those addresses in place. A move is a cut followed by
a paste. In the table, copy means a full copy within a sheet, and delete
includes the rows deleted by `removeDuplicates`. Clear alone clears contents.
The other clear options remove only what they name.

| What | Sort | Move or cut | Copy | Insert and delete lines | Clear |
| --- | --- | --- | --- | --- | --- |
| Note and box, including dimensions, colour and visibility | with row | with cell | duplicate | with cell | remove with notes |
| Comment thread | with row | refuse | refuse | with cell | refuse removal with notes |
| Picture in a cell | with row | with value | duplicate value | with cell | remove value and unused media |
| In-cell check box | with row | with format and value | duplicate | with cell | value and format separately |
| Link and tip | with row | with cell | duplicate | with cell | remove with links |
| Dropdown | stays on range | with cells | duplicate | track range | stays |
| Conditional format | stays on range | with cells | duplicate | track range | formats remove whole rules inside |
| Merge | refuse | whole only | whole only | track range | remove with formats |
| Sparkline | with row | with cell | duplicate | with cell | remove with all |
| Floating picture or shape, move and size | within one row | whole only | whole plain objects | both corners follow | stays |
| Floating picture or shape, move only | within one row | whole only | whole plain objects | origin follows | stays |
| Absolute anchor | stays | stays | stays | stays | stays |
| Floating control | movable anchor follows | movable anchor follows | stays with warning | by anchor | stays |

A one-cell drawing has only an origin. On sort, a two-cell drawing moves
when both markers are in the same row, even with `editAs="absolute"`.
A marker at the beginning of the next row keeps it in place. A two-cell drawing must fit in the
selection. See [desktop Excel's sort results](excel-findings.md) for the
distinction between anchor type and the setting for resizing. A drawing
crossing a boundary stays together. The editor names drawings it cannot
carry, including moves between sheets. It also warns about sparklines it
cannot transfer. A note box with a picture fill cannot be transferred
between sheets. A thread cannot be overwritten by a paste.

A picture in a cell is identified by its content, with its description for
reading. Sorting by pictures is refused. Copying a whole sheet from another
workbook cannot bring the rich value across and reports the substitution.
A check box in a cell uses a boolean and an extension to the cell format.
Changing just the boolean leaves the control in place. Copying a sheet
between workbooks warns when only the boolean can be carried over.
Deleting a picture removes its bytes after the last reference goes. When
shared or unfamiliar rich data prevents safe cleanup, sheets warns that
the bytes may remain. A copied drawing gets its own identity.

The object moves are in `follow_objects.go`. The change report uses the
actual row permutation. Comparing saved files with `check --against` can
reconstruct a permutation only where the rows identify it.

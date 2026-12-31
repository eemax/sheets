# Scripts: Office Scripts

    sheets script book.xlsx report.ts               # also .js, -e 'code', or stdin
    sheets script book.xlsx report.ts --arg 2026     # main(workbook, 2026)

    function main(workbook: ExcelScript.Workbook) {
      const ws = workbook.getWorksheet("Sales")!;
      const rows = ws.getUsedRange()!.getValues();          // computed values
      const late = rows.slice(1).filter(r => (r[4] as number) > 30);
      ws.getRange("H1").setValue("Late");
      ws.getRange("H2").setFormula("=COUNTIF(E:E,\">30\")");
      return { late: late.length, check: ws.getRange("H2").getValue() };
    }

- For logic that commands do not express: loops, conditions, reshaping,
  reconciling. TypeScript or JavaScript, in Office Scripts' API
  (ExcelScript), as in Excel's Automate tab. Without `main`, plain code
  runs with the global `workbook`. `console.log` prints; what `main`
  returns is printed as JSON.
- Reads include the script's own changes. Unknown values return null.
  After an unknown read (including a search), any edit needs
  `--leave-out-unknown`. Even then, rows with unknown duplicate keys stay.
  Dates read as serials, `getTexts` as displayed. Writes parse typed input
  (`"=SUM(A1:A9)"`, `"2026-07-01"`) and skip null.
  **Local midnight can change the day.** Use `new Date(Date.UTC(2026,0,1))`.
- A script saves once, nothing on a throw. A read after writes costs a
  save in memory. `cells_written` counts distinct destinations, including
  copied values. An unchanged file has `saved: false`.
- What it has: `workbook.getWorksheet(s)`, `getActiveWorksheet`,
  `addWorksheet`, `getTable(s)`, `getNamedItem`; on a sheet `getRange`
  ("A1:C9", "B:B"), `getRangeByIndexes`, `getCell`, `getUsedRange`,
  `getFreezePanes`, `getAutoFilter`, `setName`, `copy`, `delete`; on a
  range values, formulas, texts, number formats and value types (get and
  set), `getCell`, `getRow`, `getColumn`, `getOffsetRange`,
  `getResizedRange`, `getEntireRow`, `getSurroundingRegion`, `clear`,
  `delete` and `insert` of whole rows or columns, `copyFrom`, `moveTo`,
  `getSort().apply`, `getVisibleView` (the rows a filter shows), `removeDuplicates`, `find`, `setHyperlink`, and
  `getFormat()` with font, fill, alignment, wrap, borders, widths. Tables
  are Excel tables, or a sheet's tables named as `query` names them
  (`Sales`, `Sales_2`): `getRange`, `getHeaderRowRange`,
  `getRangeBetweenHeaderAndTotal`, `getColumns`, `getColumnByName`,
  `addRows` (at the end, as `write --append`: above the total row,
  formula columns filled), `deleteRowsAt`, `getSort`; on an Excel table
  also `addColumn`, a column's `delete`, `setName`, `resize`,
  `setShowTotals`, `setPredefinedTableStyle` and `convertToRange`; a sheet has
  `getTable` and `addTable(range, hasHeaders)`, a range `group`, `ungroup`,
  `hideGroupDetails` and `showGroupDetails`. Names: `addNamedItem`,
  `getNamedItem(s)`, a name's `setFormula` and `delete`.
- Filters: `getAutoFilter()` of a sheet or an Excel table (`apply` with
  criteria, `clearCriteria`, `reapply`, `remove`), a table column's
  `getFilter()` (`applyValuesFilter`, `applyCustomFilter`, …).
- Not there: charts, conditional formats and
  validation (use `chart add` or `set`, `cond`, `validate` after the script).
  Positions count from 0, as in Office Scripts.
- No files or network. `--timeout` (1m) covers edits and the in-memory save.
  The CLI can stop even inside a JavaScript built-in. A program holding a
  workbook must wait for an uninterruptible built-in to return.

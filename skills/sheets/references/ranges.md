# Moving data: clear, copy, move, fill, sort, replace

    sheets sort book.xlsx Sales Revenue:desc         # a table's data rows, by header names
    sheets sort book.xlsx Sales Region Units:desc    # several keys
    sheets copy book.xlsx Sales!E2 Sales!E3:E200     # fill a formula down
    sheets fill book.xlsx Plan!A2:A13 Jan            # a series: Jan, Feb, … Dec
    sheets fill book.xlsx Plan!A2 2026-01-31 --step month --count 12   # or --until 2026-12-31
    sheets copy book.xlsx Model!B2:B20 Model!H2 --values   # or --look, --rules, --format (both), --borders
    sheets move book.xlsx Sales!H1:J20 Sales!A30     # cut and paste
    sheets clear book.xlsx Sales!A2:D100             # contents; --format, --notes, --links, --all
    sheets replace book.xlsx 'Acme Inc.' 'Acme Corp' # every sheet, or give a target
    sheets replace book.xlsx 'N/A' '' Sales --exact  # empties those cells

- `copy` shifts relative references. A whole Excel table becomes a new
  table. `--values` pastes results, including errors, and supplies a
  number format where missing. Across files use `sheet copy --from` or `query --with`.
  `move` keeps formulas reading their sources. A change of meaning for a
  local name stops a move and warns on copy. References to overwritten
  cells become `#REF!` and are listed.
- Plain copies keep rich text and links. Use Excel to replace text within runs.
- In a script, `sheet.getUsedRange().removeDuplicates([0], true)` deduplicates
  by the first column after the header. Include the full used width.
- `sort` moves only the selected columns, formats and notes included.
  Check for adjoining columns left behind. Blanks sort last. Give
  `--language sv` (`da`, `nb`, `en`) for that alphabet: Å, Ä, Ö after Z. In a
  script: `sort.apply([{key: 0, language: "sv"}])`, which then counts for
  every field that gives none. Formulas reading another
  row by position can prevent a sort.
- `fill` goes on as Excel's fill handle does, from the first cells of the range,
  or the one or two values given: months, weekdays, quarters, `Week 1`, dates,
  numbers by the step between two (`Plan!A2:A20 5 10`) or `--step`; formulas
  shift, and the look comes along. A range of one row fills to the right. One
  number alone is only copied, as in Excel, and the output says so.
- `replace` reads a changed value as typed input ("1,200" becomes a
  number); `--formulas` replaces in formula text instead; `--regex` takes
  groups as $1.
- An array formula entered with Ctrl+Shift+Enter changes whole or not at
  all, as in Excel: writing, clearing, copying or moving part of its
  range, or inserting or deleting rows or columns through it, is refused,
  and the message names the array. Copy a whole one with `--values`.
- `copy`, `move` and `sort` keep each formula as it was stored: plain
  (`=B1:B2*100` stays plain, reading one cell of the range), an array
  entered with Ctrl+Shift+Enter, or a dynamic array. `sort` takes rows
  holding a dynamic array in one cell, and refuses one over several cells
  or its result, as Excel does.

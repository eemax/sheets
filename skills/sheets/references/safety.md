# Safety: dry runs and undo

    sheets --dry-run rows delete book.xlsx Sales!5:9   # report, save nothing
    sheets undo book.xlsx                              # take back the last change
    sheets undo book.xlsx --list                       # what can be undone

- `--dry-run` previews edits. Unchanged files take no undo slot.
  Check the Excel owner file. Saves keep Finder tags and quarantine.
  For Strict Open XML or workbook parts outside `xl/`, first save a regular
  .xlsx copy in Excel. A broken XML part or link can stop a save.
  Shorten or split text over 32,767 UTF-16 units before importing into Excel.
- Saving removes disconnected parts, unused shared text, linked values,
  link addresses and note authors. It reports leftovers collected from
  earlier writers. Opening leaves them alone.
- Local undo and cached copies retain deleted data. To clear both, remove the
  `sheets` folder in the user cache (or its `SHEETS_CACHE_DIR` override) while idle.
- Check for an undo warning (`undo_warning` in JSON). One `undo` takes
  back a whole batch or script (20 versions per file, 30 days, 1 GB overall). Undoing
  creation moves the file away for up to 30 days. Undo verifies its copy
  first. After outside changes, `--force` keeps a recovery copy and names it.

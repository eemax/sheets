# Safety: dry runs and undo

    sheets --dry-run rows delete book.xlsx Sales!5:9   # report, save nothing
    sheets undo book.xlsx                              # take back the last change
    sheets undo book.xlsx --list                       # what can be undone

- `--dry-run` previews edits. Unchanged files take no undo slot.
  Check the Excel owner file. Saves keep Finder tags and quarantine.
  Read or export Strict and relocated files. To edit, save as regular .xlsx
  in Excel. New package defects block saving. Check reports existing ones.
  Split text over 32,767 UTF-16 units before import.
- Saving removes unused text, images, links, parts and authors. Shared or
  unfamiliar rich data may retain image bytes. Watch for warnings.
- Undo and caches retain deleted data. To clear both, remove the user cache’s
  `sheets` folder (or `SHEETS_CACHE_DIR`) while idle.
- Check `undo_warning` in JSON. A batch or script takes one slot (20 per file,
  30 days, 1 GB overall). Undoing creation sets the file aside for 30 days.
  `undo --list` marks unverifiable old copies. Undo always checks the copy.
  After outside changes, `--force` keeps a recovery copy and names it.

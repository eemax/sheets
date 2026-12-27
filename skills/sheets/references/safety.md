# Safety: dry runs and undo

    sheets --dry-run rows delete book.xlsx Sales!5:9   # report, save nothing
    sheets undo book.xlsx                              # take back the last change
    sheets undo book.xlsx --list                       # what can be undone

- `--dry-run` works with every command that changes a file.
- Check for an undo warning (`undo_warning` in JSON). With history, `undo` restores
  a previous version (20 per file, 30 days, 1 GB overall). Undoing
  creation moves the file away for up to 30 days. An outside change
  stops undo unless you give `--force`.

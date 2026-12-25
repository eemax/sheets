# Safety: dry runs and undo

    sheets --dry-run rows delete book.xlsx Sales!5:9   # report, save nothing
    sheets undo book.xlsx                              # take back the last change
    sheets undo book.xlsx --list                       # what can be undone

- `--dry-run` works with every command that changes a file.
- Every change keeps the previous version of the file (the last 20 per
  file, for 30 days; past 1 GB in all the oldest go). `undo` restores it;
  run it again to go further back. Undoing the change that made a file moves
  the file away, for 30 days at most: it says where. It refuses if something else changed the
  file since; `--force` restores anyway.

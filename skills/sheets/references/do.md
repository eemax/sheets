# Many changes at once: do

    sheets do report.xlsx <<'EOF'
    write Sales!A1 -i sales.csv
    set Sales!F1 Margin
    set 'Sales[Margin]' '=E{r}/D{r}'
    fmt
    style 'Sales[#Headers]' fill=lightblue
    cond 'Sales[Margin]' '< 0' color=red
    EOF

- One command per line, as on the command line without `sheets` and the
  file. Commands and flags are checked before any line runs. The file is saved
  once at the end as one undo step, even if the output pipe closes.
  An error stops the batch without saving. Each command sees the
  changes before it (`read` and `peek` in a batch show them).
- Keep edits to bounded ranges together. Reads, formula results, and
  changes to the sheet structure can require intermediate saves in memory.
  Prefer one range or block to many lines.
- Data for `write` comes from `-i file`, `< file`, or a here-document in
  the script (`write Sales!A1 <<END`, the rows, `END`).
- The batch ends with one change report (see the writing topic) for all
  its commands, from the file as the batch began: a value moved and moved
  back is not moved. A script reports the same way.
- `-q` prints of each command only what needs a look (warnings, errors, results
  unknown now, a sheet or file made, a command that found nothing to do, what a reading
  command gives), then what was saved.
- Use it whenever a change takes more than two or three commands.

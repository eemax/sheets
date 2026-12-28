# Many changes at once: do

    sheets do report.xlsx <<'EOF'
    write Sales!A1 -i sales.csv
    set Sales!F1 Margin
    set 'Sales[Margin]' '=E{r}/D{r}'
    fmt
    style 'Sales[#Headers]' fill=lightblue
    cond 'Sales[Margin]' '< 0' color=red
    EOF

- Omit `sheets` and the file on each line. Commands and flags are checked
  first. Each line sees earlier changes. The batch saves once at the end,
  even if the output pipe closes. An error stops it without saving.
- Prefer a block to many lines. Reads and structural edits may require
  intermediate saves. Only formula calculation shares the 15-second limit.
  Run `script` separately.
- Data for `write` comes from `-i file`, `< file`, or a here-document in
  the script (`write Sales!A1 <<END`, the rows, `END`).
- The change report covers the whole batch or script. A cell moved and
  moved back counts as unmoved.
- `-q` prints of each command only what needs a look (warnings, errors, results
  unknown now, a sheet or file made, a command that found nothing to do, what a reading
  command gives), then what was saved.

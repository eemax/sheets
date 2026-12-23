#!/bin/zsh
# excel-charts.sh FOLDER BOOK.xlsx…: desktop Excel's own pictures of the charts, as
# it draws them on the screen, one per sheet, in FOLDER/<book>; and each book as
# Excel saves it, FOLDER/<book>.xlsx. For the tests, see docs/charts.md.
# EDIT='<AppleScript>' is done to each book first, on its active sheet, `sh`:
#   EDIT='delete range "A5" of sh' scripts/excel-charts.sh out book.xlsx
# At most 20 books at a time; it waits for the lock on Excel and gives it back.
set -e
here=${0:A:h}; out=${1:A}; shift
lock=~/sheets-evals/excel/desktop.lock
box=~/Library/Containers/com.microsoft.Excel/Data/sheets-excel/charts-$$ # where Excel may read without asking
until mkdir $lock 2>/dev/null; do sleep 1; done
trap 'rm -f $lock/who; rmdir $lock; rm -r $box' EXIT
echo excel-charts > $lock/who
mkdir -p $out $box
for f in $@; do
  b=${f:t:r}
  cp $f $box/$b.xlsx
  osascript <<A >/dev/null
with timeout of 100 seconds
tell application "Microsoft Excel"
 if (count of workbooks) > 0 then error "Excel has a workbook open"
 set was to display alerts
 set display alerts to false
 try
  open workbook workbook file name "$box/$b.xlsx" update links do not update links
  set sh to active sheet
  $EDIT
  save workbook as active workbook filename "$box/saved-$b.xlsx" file format Excel XML file format
  save workbook as active workbook filename "$box/$b.htm" file format HTML file format
  close active workbook saving no
 on error m
  if (count of workbooks) > 0 then close active workbook saving no
  set display alerts to was
  error m
 end try
 set display alerts to was
end tell
end timeout
A
  python3 -I $here/excel_pictures.py $box/$b.htm $out/$b
  cp $box/saved-$b.xlsx $out/$b.xlsx
done

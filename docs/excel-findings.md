# What Excel does that sheets does not

Measured on 2026-12-22 with the Excel oracle ([excel-oracle.md](excel-oracle.md)
says how to run it again). This page lists every difference found, by harm,
with a formula or a command that shows it and a package that would fix it.
The tests hold sheets to Excel's answers, with today's differences listed by
the names on this page. **Fixed the same day:** eight of the edit bugs (part 2),
and everything known that made Excel call a file corrupt (part 1).

| Asked | Excel answered | sheets agrees | sheets says unknown | differs |
|---|---|---|---|---|
| **2,708 formulas**, all 247 functions the engine has | desktop, and the web | 2,336 (86.3%) | 79 (2.9%) | **293 (10.8%)**, 42 causes |
| **400 SpreadsheetBench workbooks**, 41,269 formulas | the web | 40,047 (97.0%; one of them close) | 1,097 (2.7%) | **24**: 18 from one cause, `blank-in-arrays`; in the other 6 desktop Excel agrees with sheets |
| **31 files of the check pack** | desktop, and the web | every formula Excel computed, but one unknown | 1 | 2 files Excel called corrupt, which it opens now |
| **14 known edit bugs** | desktop | – | – | **13 are bugs, 1 is not**; 8 of the 13 are fixed |

(The corpus's other 101 formulas read the clock or random numbers.) The 2,708
formulas are chosen to be hard: limits, blanks, errors, odd arguments. The
corpus is what people write: there sheets is wrong in 1 workbook of 400.

- **Sources.** Desktop: Excel for Mac 16.118 (build 1214), macOS language
  en-US, region Sweden, with `.` and `,` as separators and `$`. Web: Excel for
  the web 16.0.20813.42305, en-US, through Microsoft Graph. **Desktop is the
  specification where the two differ** (Max, 2026-12-22); this one is a Mac's,
  and no Windows Excel was asked.
- **Same** means: errors as errors, text to the letter, every cell of a spill,
  numbers at the 15 digits Excel shows. Numbers within 1 part in 10^12 count as
  close (19 through sheets' files, 1 in the corpus).
- **To try a formula below** (some read the lists' data, sheet D), from the
  repo's root:

      scripts/oracle.sh book /tmp/f.xlsx
      sheets set /tmp/f.xlsx 'D!Z1' '=AVERAGE(,4)'

## 1. Files Excel calls corrupt

The worst kind: a person cannot open what sheets saved without a repair. **None
is known to be left** (2026-12-22): every save passes a guard
(`internal/xlsx/opens.go`) that looks through the file for everything below,
and `check` names the same in another program's file (`will-not-open`).

| Finding | It was | Now |
|---|---|---|
| **stored-spill-error** | `#SPILL!`, `#CALC!` and the other newer errors stored as they are | **fixed**: stored as Excel stores them, `#VALUE!` in the cell and the error beside it in rich value metadata. `check --fix` does it to a file another program wrote |
| **read-spill-error** | the `#SPILL!` and `#CALC!` Excel saved read as `#VALUE!` | **fixed**: read as what they are, by every command and by the formulas over them (`=ERROR.TYPE(D2)` is 9). `=D2` over a blocked array gave the array's first value, and gives `#SPILL!` now |
| **unloadable-formula** | formulas Excel does not load, stored without a word | **fixed**: refused as they are typed, with the reason: `ROUND takes 2 arguments, not 1` |
| **a silent loss** (new) | `sheets set f.xlsx D2 5` over a `#SPILL!` Excel itself had saved: the command said `D2 ← 5`, and the file kept the old formula | **fixed**, in both editors, for `set`, `write`, `clear`, `copy`, `move`, `replace` and a row deleted (`excel-edits/spill-error-*`, `TestOverExcelsSpill`). The library keeps a cell's formula when the cell has value metadata |

**What Excel refuses a file for,** as far as it was asked:

- **An error stored as it is** other than the seven old ones, `#GETTING_DATA`
  and `#BUSY!`. In the metadata, Excel shows type 8 as `#SPILL!`, 9 `#CONNECT!`,
  10 `#BLOCKED!`, 11 `#UNKNOWN!`, 12 `#FIELD!`, 13 `#CALC!` and 19 `#TIMEOUT!`.
  It shows 14 as `#CALC!` and 18 as `#UNKNOWN!` too, and refuses 7 and 17: a
  cell with one of those keeps Excel's own metadata, and reads as the `#VALUE!`
  stored. `#PYTHON!` was not seen: sheets stores no value for it.
- **A formula it cannot load**, in a cell, a name, a conditional format or a
  validation:
  - a wrong count of arguments (`=ROUND(1)`, `=ABS(A1,A1)`);
  - a constant, an array, a calculation or a function's value where only cells
    go (`=COUNTIF(A1:A3*1,1)`, `=COUNTIF(INT(A1:A3),1)`; it takes `IF`, `INDEX`
    and the others that can give cells);
  - an empty argument in some places (`=SUMIF(A1:A3,1,)`);
  - two values with nothing between them, or an operator with nothing beside it
    (`=A1 1`, `=A1=>2`, `=SUM(A1:)`), a semicolon between
    arguments, a parenthesis not closed, `=$A$0`;
  - a number of 1E+308 or more, and an error newer than Excel's file format
    (`=IF(A1=#SPILL!,1,2)`);
  - an array constant with rows of two lengths, an empty place, or anything but
    constants; and calls 66 deep.

  4,558 formulas were typed into desktop Excel, function by function
  (`internal/formula/testdata/excel_loads.txt`), and some of each sort given to
  both Excels in a file (`scripts/oracle/excel/refusals.go`), where they take a
  little more. Only what was refused is refused: a function sheets does not know
  always passes.
- **The sheet itself:** rows or cells out of order or stored twice; merged cells
  that overlap; a style or a value metadata index the workbook does not have; a
  text above 32,767 characters; a boolean that is neither 0 nor 1; a number that
  is none (`NaN`); a table named like a cell.
- **It opens** a name given twice, a merge of one cell, a name `T1`, a
  validation list above 255 characters, and stale value metadata on a number.

**Not refused, as Excel loads them:** a newer function without its `_xlfn.`
prefix (it shows `#NAME?`), whatever its arguments; a table there is not; and
what Excel does not let a person type and opens in a file: `=LET(x,1)`, a text
above 255 characters, calls 64 and 65 deep, and a `LAMBDA` whose name is also a
function's (`=LET(rate,LAMBDA(x,x*2),rate(5))`): the name is the workbook's own
and takes what its `LAMBDA` takes.

**Not asked, and let by:** more than one argument above what a function takes
(`=ABS(A1,A1)` is refused, `=ABS(A1,A1,A1)` passes: the 419 functions marked
`+` in `internal/formula/excel_calls.txt`); what stands in the ninth argument
and later; formulas above 8,192 characters.

`scripts/oracle/excel/refusals.go` keeps what both Excels were asked
(`scripts/oracle.sh refusals` asks again). It holds what Excel was seen to
refuse, not all it would.

**Fixed before:** **sheet-copy-note** (the copy's comments part was written
empty), **table-header-control** (U+0001 stood bare in the table's part;
`_x0001_`, as sheets writes it now, opens and is kept) and
**stream-note-prefix** (a prefix left undeclared, which only the web refused).

## 2. Edits

The 14 bugs `internal/fuzz/known.txt` named, each with the smallest edit that
shows it and what desktop Excel did with the same edit
(`internal/cli/testdata/excel-edits/`: the edit in `cases/`, Excel's result
beside it; `TestExcelEdits` holds both editors to it). **Expected** is Excel's
result, so it is what a fix should give.

| Bug | The edit | Expected (Excel) | sheets today |
|---|---|---|---|
| **escape** | type `_x005F_x0041_` | the cell holds that text, and formulas read it so | **fixed**; stored `_x005FA` |
| **sort-editors** | sort beside a formula with no stored result | the formula is computed | **fixed**; the full editor left it without one |
| **map-order** | paste over a dynamic array and its results | every cell pasted is there | **fixed**; cells went missing at random |
| map-order-meet | two arrays whose results meet | the later one is `#SPILL!`, alone | **fixed**. Which is later: the one entered later, wherever it stands |
| **script-legacy-dynamic** | a script deletes and inserts a column beside a Ctrl+Shift+Enter array | it stays a legacy array | becomes a dynamic array, both editors |
| **table-header-control** | type U+0001 into a table's header | U+FFFD in its place, in the cell, the table and the formulas (in a plain cell Excel keeps U+0001) | **fixed**: a file Excel opens, where it was corrupt. sheets keeps U+0001, and Excel keeps it when it opens the file: harmless |
| **spill-overwrites** | type text, or a formula, into a dynamic array's results | what was typed stays; the array shows `#SPILL!` and clears its other cells | **fixed**; the text stayed but the array still spilled around it, and the formula was lost |
| **insert-turns-dynamic** | insert rows above a plain formula typed where a dynamic array stood | it stays plain | the full editor makes it dynamic |
| **table-header-renamed** | replace a table's header by another column's name | the replaced header takes the name, the **other** column becomes `Price2` | the other column becomes `Column3` |
| **replace-loses-kind** | replace in a dynamic array whose references are `#REF!` | **a plain formula: sheets is right** | the same. Not a bug: drop it from the fuzzer's list |
| **full-keeps-array-metadata** | a plain formula where an array was | plain. Excel opens sheets' file, and stores the formula as plain itself: harmless | the full editor leaves the array's mark on the cell |
| **intersection-kept** | a script inserts a row above `=Data!B2:B3*2` | reads its new row: 2 | keeps the old row's 6, both editors when nothing else computes it |
| **stream-note-prefix** | insert a row below a note | the note stays | **fixed** (part 1) |
| **sheet-copy-note** | copy a sheet with a note, edit the copy | both sheets have the note | **fixed** (part 1) |
| **spill-stays-blocked** (new) | what blocks an array goes, by a clear, a row or column deleted or inserted, another array shrinking, or an unmerge | it spills again, over results that are empty texts too (`excel-edits/spill-again-*`) | **fixed**; it stayed `#SPILL!`, but for a clear with no empty text in the results |
| **spill-into-merge** | a dynamic array above a merged range | `#SPILL!`; the merge keeps its text | **fixed**; the merge's text was overwritten |

- **Half of table-header-renamed is right:** Excel does rename the other
  column, so the fuzzer's reach rule is too strict there. Only the name is
  wrong: Excel adds a number to the header.
- **ref-range** (new): copied off the sheet's edge, a range becomes `#REF!` in
  Excel, and `#REF!:#REF!` in sheets.
- **What AppleScript could not show.** Every edit was made; none needed a
  person's hands. Two caveats: its `replace` goes through the old formula
  language unless told `using formula2`, which these use; and it does not
  trigger what typing does to the format of a new row.
- **What typing does below a plain range** was therefore measured by hand: Max
  typed in desktop Excel on 2026-12-22 (sections (c) and "The rest of it" of
  `~/sheets-evals/excel/desktop-edits/README.md`; no test holds it).
  - **The look:** a typed text or number takes the column's number format, font
    and fill, never its borders, below 3, 5 or 8 rows that look alike, and where
    four of the last five do. Below 2 rows, or where only every other one of the
    last five has it, it takes nothing.
  - **A typed formula** takes only the number format of the cell it reads.
  - **A formula column beside it** was filled down with 5 and 8 rows above, not
    with 2 or 3 (4 was not asked), whatever the look; and not when what was typed
    was a formula, below rows that all looked alike. With every other row
    formatted, a typed formula did fill it.

**Proposed package: "edits as Excel makes them".** The 5 left of the 13, with the fuzzer's
list and `excel-edits/known.txt` shrinking together.

## 3. Formulas

293 differences, by cause. Each line is a name in
`internal/engine/testdata/excel/known.txt`; "Cases" counts its formulas there.
Unless it says otherwise, each is a bug of sheets'. In the formulas, `~=` is a
dynamic array and `=` a plain formula, as the case lists write them.

### Wrong value or text, in formulas people write

| Finding | Cases | What differs | Formula | Excel | sheets |
|---|---|---|---|---|---|
| **blank-in-arrays** | 10 | A blank cell sorts last, is a value of its own in UNIQUE, matches only a blank in XLOOKUP and XMATCH, and stays blank through IFERROR; sheets takes it as 0. So a sorted list of a range with empty rows below it starts with 0. This is the corpus's one wrong workbook (1_59884: Sheet1!G2, and 17 cells that follow it), confirmed on desktop | `~=SORT(UNIQUE(D!A1:A12))` | `{1;2;3;4;5;6;9;0}` | `{0;1;2;3;4;5;6;9}` |
| | | | `~=SORT(D!B1:B8)` | `{-2.5;0;10;"7";"apple";FALSE;TRUE;0}` | `{-2.5;0;0;10;"7";"apple";FALSE;TRUE}` |
| | | | `=XMATCH(D!D1,D!B1:B8)` | `4` | `8` |
| | | | `=IFERROR(D!D1,"none")&"\|"` | `"\|"` | `"0\|"` |
| **omitted-argument** | 17 | An argument left empty after a comma counts as 0 (or FALSE, or "") in Excel; sheets skips it or takes the default | `=AVERAGE(,4)` | `2` | `4` |
| | | | `=MIN(5,)` | `0` | `5` |
| | | | `=NPV(0.1,100,,100)` | `166.04057099924864` | `173.55371900826447` |
| | | | `=LEFT("abc",)` | `""` | `"a"` |
| **near-zero** | 8 | Excel turns a tiny remainder into 0 only when the subtraction is the formula's last step; in parentheses, or followed by another step, it stays. sheets makes it 0 everywhere | `=(0.1+0.2-0.3)=0` | `FALSE` | `TRUE` |
| | | | `=(1.1-1-0.1)` | `8.326672684688674E-17` | `0` |
| **mod** | 9 | MOD: Excel computes n-d*INT(n/d) on the binary numbers, so MOD(6.3,2.1) is not 0; for a number far above its divisor it gives #NUM!, where sheets gives noise | `=MOD(6.3,2.1)` | `2.0999999999999996` | `0` |
| | | | `=MOD(1E+20,3)` | `#NUM!` | `102400` |
| **collation** | 9 | Order of text: Excel puts é beside e, ß with ss, and symbols before digits; sheets puts accented letters after z | `="é"<"f"` | `TRUE` | `FALSE` |
| | | | `="ß"="ss"` | `TRUE` | `FALSE` |
| | | | `~=SORT({"é";"e";"f";"E";"É";"z"})` | `{"e";"E";"é";"É";"f";"z"}` | `{"e";"E";"f";"z";"é";"É"}` |
| **rank-ties** | 3 | RANK.AVG gives ties their mean rank; sheets gives the top one, as RANK.EQ does | `=RANK.AVG(5,D!P1:P8)` | `4.5` | `4` |
| **number-to-text** | 7 | A number joined to text (&, CONCAT, FIXED) has at most 15 digits, written out up to 20 characters; sheets switches to E notation as a General cell does | `=1E-10&""` | `"0.0000000001"` | `"1E-10"` |
| | | | `=D!H4&"/"&D!H7&"/"&D!H8` | `"0.0000000001/1000000000000000/1E+300"` | `"1E-10/1E+15/1E+300"` |
| | | | `=TEXT(123456789012345678,"#,##0")` | `"123,456,789,012,345,000"` | `"123,456,789,012,346,000"` |
| **format-negative** | 5 | TEXT of a negative number with General, or with a fraction, doubles the minus | `=TEXT(-1/3,"General")` | `"-0.333333333"` | `"--0.333333333333333"` |
| | | | `=TEXT(-1.25,"# ?/?")` | `"-1 1/4"` | `"--1 1/4"` |
| | | | `~=TEXT(D!H1:H8,"General")` | `{"-5";"-1.5";"0";"1E-10";"0.1";"2.5";"1E+15";"1E+300"}` | `{"--5";"--1.5";"0";"1E-10";"0.1";"2.5";"1E+15";"1E+300"}` |
| **format-fractions** | 9 | TEXT with fraction formats: a fixed denominator is reduced, and the padding is lost | `=TEXT(1.25,"# ??/16")` | `"1  4/16"` | `"1 1/4"` |
| | | | `=TEXT(0.3,"# ?/8")` | `" 2/8"` | `"2/7"` |
| | | | `=TEXT(1.5,"# ?/100")` | `"1 50/100"` | `"1 1/2"` |
| **text-length** | 8 | Excel counts UTF-16 units: an emoji is 2 characters or more in LEN, LEFT, MID, FIND, SEARCH and REPLACE | `=LEN("😀")` | `2` | `1` |
| | | | `=FIND("b","😀b")` | `3` | `2` |

### Wrong value, in rarer formulas

| Finding | Cases | What differs | Formula | Excel | sheets |
|---|---|---|---|---|---|
| **finance-rules** | 12 | DDB with a factor below 1; FV with a type other than 0 or 1; RATE, NPER, MIRR, PV and NPV at their edges; XNPV's limits; XIRR on a first flow of 0 | `=DDB(2400,300,10,0.5)` | `480` | `0` |
| | | | `=FV(0.05,10,-100,0,2)` | `1320.6787162326273` | `1383.5681789103717` |
| | | | `=XNPV(0.09,{-100,60,60},{45292,45200,45474})` | `#NUM!` | `18.79390973758195` |
| **text-options** | 12 | TEXTBEFORE, TEXTAFTER and TEXTSPLIT: match_mode, match_end, pad_with and several delimiters; SUBSTITUTE on overlapping matches | `~=TEXTSPLIT("aXbxc","x",,,1)` | `{"a","b","c"}` | `{"aXb","c"}` |
| | | | `=TEXTAFTER("a-b-c","-",3,,1)` | `""` | `#N/A` |
| | | | `=TEXTAFTER("a-b_c",{"_","-"})` | `"b_c"` | `"c"` |
| | | | `=SUBSTITUTE("aaaa","aa","b",2)` | `"aba"` | `"aab"` |
| **format-codes** | 15 | TEXT with several points, scaling commas after decimals, [>100] with one section, elapsed hours, rounding up in E notation, and codes Excel refuses | `=TEXT(1234567,"0.0,,")` | `"1.2"` | `"1234567.0"` |
| | | | `=TEXT(9.999,"0.00E+00")` | `"1.00E+01"` | `"10.00E+00"` |
| | | | `=TEXT(1234.5,"0.0.0")` | `"1234.5.0"` | `"1234.50"` |
| **format-empty** | 4 | TEXT with an empty format gives "" (a space gives a space) | `=TEXT(5,"")` | `""` | `"5"` |
| **digits** | 8 | The 16th and 17th digits: Excel reads a typed number to 15, so ROUND(2.4999999999999996,0) is 2; results below 2.2E-308 are 0 | `=ROUND(2.4999999999999996,0)` | `2` | `3` |
| | | | `=123456789012345678-123456789012345000` | `0` | `688` |
| | | | `=MROUND(6.05,0.1)` | `6` | `6.1000000000000005` |
| **root-of-negative** | 2 | (-8)^(1/3) is -2 in Excel; sheets says #NUM! | `=(-8)^(1/3)` | `-1.9999999999999998` | `#NUM!` |
| | | | `=POWER(-8,1/3)` | `-1.9999999999999998` | `#NUM!` |
| **array-constants** | 4 | TRUE and "3" inside {…} are left out by AVERAGEA, VARPA, MAXA and MODE; sheets counts them as it counts cells | `=AVERAGEA({1,TRUE,"3"})` | `0.5` | `0.6666666666666666` |
| | | | `=MAXA({-1,"5"})` | `-1` | `0` |
| **array-shape** | 7 | A row against a column spreads both ways; CHOOSE({1,2},…) gives both columns; FREQUENCY has one bin more than its bins; TEXTJOIN takes its delimiters in turn; RANK.AVG with an array | `~=IFERROR(D!C1:C3,{1,2})` | `{1,1;2,2;1,2}` | `{1;2;1}` |
| | | | `~=CHOOSE({1,2},D!A1:A3,D!G1:G3)` | `{3,10;1,20;4,30}` | `{3,10}` |
| | | | `~=FREQUENCY(D!A1:A8,D!D1:D2)` | `{0;8}` | `8` |
| | | | `=TEXTJOIN({"-","+"},TRUE,1,2,3,4)` | `"1-2+3-4"` | `"1-2-3-4"` |
| **errors-in-arrays** | 4 | UNIQUE keeps each different error; sheets keeps the first and drops the others. SORT puts #DIV/0! before #N/A; sheets leaves them as they came | `~=UNIQUE({#N/A;#N/A;#DIV/0!})` | `{#N/A;#DIV/0!}` | `#N/A` |
| | | | `~=SORT(D!C1:C8)` | `{1;2;4;6;8;"a";#DIV/0!;#N/A}` | `{1;2;4;6;8;"a";#N/A;#DIV/0!}` |
| **date-rules** | 5 | DAYS360 from the end of February; ISOWEEKNUM(1); WORKDAY with a negative fraction; NETWORKDAYS.INTL and WORKDAY.INTL with no working day | `=DAYS360("2023-02-28","2024-02-29")` | `359` | `360` |
| | | | `=ISOWEEKNUM(1)` | `52` | `1` |
| | | | `=WORKDAY(45292,-1.9)` | `45288` | `45289` |
| | | | `=NETWORKDAYS.INTL(45292,45322,"1111111")` | `0` | `#VALUE!` |
| **date-limits** | 4 | DATE counts a year below 1900 from 1900, takes a day above 32767 as 32767, and stops at 9999-12-31 | `=DATE(1899,12,31)` | `693962` | `106783` |
| | | | `=DATE(2024,1,32768)` | `78058` | `78059` |
| | | | `=DATE(9999,12,32)` | `#NUM!` | `106784` |
| **date-text** | 7 | DATEVALUE takes no plain number; "Feb 30" is February 1930; minutes above 59 roll over | `=DATEVALUE("45322")` | `#VALUE!` | `45322` |
| | | | `=DATEVALUE("Feb 30")` | `10990` | `#VALUE!` |
| | | | `=TIMEVALUE("0:75")` | `0.052083333333333336` | `#VALUE!` |
| **time-rounding** | 4 | HOUR, MINUTE and SECOND round to the second together, so 0.999999 is 0:00:00; half a second goes down | `=HOUR(0.999999)` | `0` | `23` |
| | | | `=SECOND("12:34:56.5")` | `56` | `57` |
| **quantile-bounds** | 3 | LARGE with k below 1, QUARTILE.INC below 0; PERCENTILE.EXC at its lowest k is a number | `=LARGE(D!A1:A8,0.5)` | `#NUM!` | `9` |
| | | | `=PERCENTILE.EXC(D!A1:A8,1/9)` | `1` | `#NUM!` |
| | | | `=QUARTILE.INC(D!G1:G8,-0.5)` | `#NUM!` | `10` |
| **criteria-blank** | 1 | COUNTIF(range,"=") counts cells that hold nothing, not a formula's "" | `=COUNTIF(D!E1:E8,"=")` | `0` | `1` |
| **wildcard-tilde** | 3 | Excel drops a ~ that escapes nothing; sheets looks for the ~ itself | `=MATCH("~",{"a","~"},0)` | `#N/A` | `2` |
| | | | `=SEARCH("~b","a~b")` | `3` | `2` |
| **lookup-rules** | 3 | INDEX with one number on a two-column range; MATCH -1 on a tie; VLOOKUP looks for the value before it looks at the column | `=INDEX(D!A1:B8,3)` | `#REF!` | `TRUE` |
| | | | `=MATCH(5,{9,7,5,5,3,1},-1)` | `3` | `4` |
| | | | `=VLOOKUP(99,D!A1:G8,9,FALSE)` | `#N/A` | `#REF!` |
| **indirect-r1c1** | 3 | INDIRECT reads R1C1 text badly, and trims spaces Excel does not; ADDRESS(0,0,4,FALSE) is "RC" | `=SUM(INDIRECT("D!C7",FALSE))` | `360` | `#REF!` |
| | | | `=INDIRECT(" D!A6 ")` | `#REF!` | `9` |
| | | | `=ADDRESS(0,0,4,FALSE)` | `"RC"` | `#VALUE!` |
| **text-to-number** | 7 | VALUE("1 1/2"), VALUE("%10"), VALUE("€5"); NUMBERVALUE with two percent signs | `=VALUE("1 1/2")` | `1.5` | `#VALUE!` |
| | | | `=NUMBERVALUE("10%%",".",",")` | `0.001` | `#VALUE!` |
| | | | `=VALUE("€5")` | `5` | `#VALUE!` |
| **text-characters** | 4 | CLEAN takes out U+0081, U+008D and U+009D too; LOWER knows the final sigma; UNICHAR refuses what is no character | `=LOWER("ΑΣ")` | `"ας"` | `"ασ"` |
| | | | `=UNICHAR(55296)` | `#N/A` | `"�"` |
| **integer-limits** | 7 | GCD, LCM, SEQUENCE and ROUND beyond their limits; LCM of a blank or text; RANDBETWEEN(1.2,1.9) gives a number | `=GCD(1E+300,2)` | `#NUM!` | `2` |
| | | | `=LCM(D!B5,3)` | `21` | `3` |
| | | | `=ISNUMBER(RANDBETWEEN(1.2,1.9))` | `TRUE` | `FALSE` |
| | | | `~=SEQUENCE(1E+10)` | `#VALUE!` | `#CALC!` |
| **name-crossing** | – | SUM(Nums D!A2:A3), a name and a range with a space between (their intersection), is 0 through a file; Excel gives 5. Seen by `oracle product` alone: the engine's own test agrees |  |  |  |
| **crash** | 1 | TOCOL that leaves nothing crashes sheets (index out of range, internal/engine/eval.go:173); Excel gives #CALC! | `~=TOCOL(D!D1:D3,1)` | `#CALC!` | `crash` |

### A value where Excel gives an error (or another error)

| Finding | Cases | What differs | Formula | Excel | sheets |
|---|---|---|---|---|---|
| **toolpak-arguments** | 27 | The functions from the old Analysis ToolPak (EDATE, EOMONTH, WEEKNUM, WORKDAY, NETWORKDAYS, YEARFRAC, MROUND, QUOTIENT, GCD, ISEVEN…) take no TRUE and no range where one value goes: #VALUE!. So =EDATE(A1:A4,1) does not spill in Excel | `=EDATE(45322,TRUE)` | `#VALUE!` | `45351` |
| | | | `~=EDATE(D!F1:F4,1)` | `#VALUE!` | `{45351;45380;45322;43922}` |
| | | | `=MROUND(TRUE,2)` | `#VALUE!` | `2` |
| **criteria-sizes** | 8 | SUMIFS, AVERAGEIFS, MAXIFS, SORTBY, XLOOKUP with ranges of unequal size are #VALUE! | `=SUMIFS(D!A1:A8,D!Q1:Q7,"East")` | `#VALUE!` | `16` |
| | | | `=XLOOKUP(20,D!G1:G8,D!A1:A7)` | `#VALUE!` | `1` |
| | | | `~=SORTBY(D!A1:A8,D!A1:A7)` | `#VALUE!` | `{1;1;2;3;4;5;9;6}` |
| **mode-argument** | 9 | A mode outside its list (SORT order 0 or 2, TOCOL 4, AGGREGATE option 8, ADDRESS 5) is #VALUE! | `~=SORT(D!A1:A8,1,0)` | `#VALUE!` | `{1;1;2;3;4;5;6;9}` |
| | | | `=AGGREGATE(9,8,D!A1:A8)` | `#VALUE!` | `31` |
| | | | `=ADDRESS(2,3,5)` | `#VALUE!` | `"C2"` |
| **pairs-with-text** | 7 | SUMX2MY2 and its kin with no pair of numbers; MMULT; AND("x",TRUE) is TRUE | `=SUMXMY2("3",1)` | `#DIV/0!` | `0` |
| | | | `~=MMULT(D!A1:B2,D!K1:K2)` | `#VALUE!` | `{16;#VALUE!}` |
| | | | `=AND("x",TRUE)` | `TRUE` | `#VALUE!` |
| **range-to-one-value** | 7 | N, T, TYPE, ISFORMULA on a range: N and T take its first cell, TYPE is 16 | `=N(D!B1:B8)` | `10` | `0` |
| | | | `=T(D!E1:E8)` | `"apple"` | `#VALUE!` |
| | | | `=TYPE(D!A1:A8)` | `16` | `64` |
| **text-limit** | 6 | A text above 32,767 characters: #VALUE!, or cut in CONCATENATE | `=LEN(CONCATENATE(REPT("a",20000),REPT("b",20000)))` | `32767` | `40000` |
| | | | `=MID("abcdef",2,1E+10)` | `#VALUE!` | `"bcdef"` |
| **trig-limits** | 6 | SIN, COS and TAN from 2^27 on, ASINH(1E+300): #NUM! | `=SIN(134217728)` | `#NUM!` | `-0.7634032288019807` |
| **format-dates** | 5 | TEXT of a negative number, or one past 9999-12-31, as a date is #VALUE!; sheets writes ######## | `=TEXT(-1,"yyyy-mm-dd")` | `#VALUE!` | `"########"` |
| | | | `=TEXT(2958466,"yyyy-mm-dd")` | `#VALUE!` | `"10000-01-01"` |

### Not worth a fix: a documented difference

| Finding | Cases | What differs | Formula | Excel | sheets |
|---|---|---|---|---|---|
| **finance-iteration** | 8 | IRR, XIRR and RATE stop iterating at another point: they differ from the 8th to the 12th digit, or by less than 1E-9 around 0 | `=IRR(D!I1:I8)` | `0.14060710295927348` | `0.14060710296616877` |
| | | | `=XIRR(D!I1:I6,D!J1:J6)` | `1.312109196186066` | `1.3121091960685143` |
| **mac-characters** | 5 | CHAR and CODE above 127 use the Mac's own character set on a Mac. sheets answers as Excel for the web does. Windows was not asked | `=CHAR(128)` | `"Ä"` | `"€"` |
| | | | `=CODE("é")` | `142` | `233` |

**Proposed packages.** In this order:

1. **"The engine, everyday formulas"**: the first table, 85 cases, `blank-in-arrays` first.
   Every one of them stores a wrong value with `check --fix`, which vouches for it.
2. **"The engine refuses what Excel refuses"**: the third table, 75 cases. Mostly
   two rules (which functions take ranges and TRUE; sizes that must match).
3. **"The engine, the rest"**: the second table, 120 cases. Until then, by
   "unknown over wrong", the cheap step is to answer unknown for them.
   `crash` belongs in the first package anyone starts.

A fix removes its lines from `known.txt`; the test fails until it does. Each line
also says what sheets gives today, so a wrong result that becomes another wrong
one fails too.

## 4. What sheets says is unknown

79 of the 2,708 cases, and 1,097 formulas of the corpus. Not a difference, but
what a reader gets no answer for.

- **In the case lists, by function** (of the cases that call it): TEXT 21 of
  154, VALUE 10 of 28, COUNTIF 7 of 94, DATEVALUE 7 of 20, DOLLAR 7 of 7, and
  one or two each in 20 others.
- **In the corpus, by function** (of its uses, those that only read an unknown
  included): TEXT 222 of 586, AVERAGEIFS 197 of 224, IF 155 of 13,859, INDEX
  141 of 8,360, IFERROR 132 of 5,589, VLOOKUP 118 of 1,235, MATCH 102 of 7,387,
  SUMPRODUCT 82 of 1,460.
- **OFFSET with several offsets at once** (task 52532): both Excels calculate it;
  LibreOffice gets it wrong, and sheets says unknown.

Excel's answers to these are recorded with the rest, so whoever teaches the
engine one of them has its answer to check against.

## 5. Excel for the web is not desktop Excel

17 of the 2,708 cases, and one workbook. Desktop's answer is the one the tests
use; the web's is beside it in the recorded files.

- **Hyphens in text order** (`="co-op"<"coop"`: desktop TRUE, web FALSE), and the
  order of symbols and accents in SORT and COUNTIF(">a*"): 8 cases.
- **CHAR and CODE above 127:** the Mac's own character set against Windows'
  (`=CHAR(128)`: `Ä` on this Mac, `€` on the web): 5 cases.
- **SIN, COS and TAN near π** (`=SIN(PI())`: 1.2246E-16 against 1.2251E-16): 4 cases.
- **`COLUMN(IF(…))`** in corpus workbook 1_42354: sheets and desktop agree.

These follow the machine, so another desktop may differ again. For the first
two, a Windows Excel is worth asking once before sheets follows the Mac.

## 6. Smaller things

- **iso-ceiling:** lint says `ISO.CEILING is not an Excel function (#NAME? in
  Excel)`. Both Excels calculate it: `=ISO.CEILING(4.3)` is 5.
- **intl-prefix:** sheets writes `_xlfn.` before NETWORKDAYS.INTL and
  WORKDAY.INTL; Excel stores them without. Excel accepts both.
- **csv-wrap:** a cell with a line break, from a CSV through `fmt`, does not
  wrap (pack file 18): Excel shows one line.
- **The corpus's own files:** 1,377 formulas in 11 workbooks hold a result
  Excel does not give (1,031 of them a missing space at a text's end). A stored
  result is no proof of what Excel says.
- **Heavy, not wrong:** one eval answer (45896, python-hint) reads whole columns
  inside 27 array formulas. Desktop Excel needs 197 s and six cores to open it,
  the web gives up, and sheets takes 0.2 s. `check` could warn about it.

## 7. SpreadsheetBench graded by Excel

[excel-spreadsheetbench.md](../evals/results/excel-spreadsheetbench.md): eval
C's 270 workbooks, recalculated by Excel instead of LibreOffice. **C's verdict
stands**: check passes 78 of 90 and the hint 71 (LibreOffice said 78 and 70;
p = 0.046, was 0.029). One
grade of 270 changes.

## 8. After the tenant is cancelled

Recorded, and needing no Excel again: the 2,708 answers, the 25 edits, the
corpus's 400 workbooks and the 270 of eval C (`~/sheets-evals/excel/`).

**Still needs Excel**, for as long as sheets changes:

- **Does a file sheets saves open?** No recording answers that for tomorrow's
  files. Run the pack through Excel before a release.
- **A new function, or a new case,** has no answer until it is asked.
- **What an edit does** that is not among the 25.
- **What was never asked:** Excel on Windows; another language or region (this
  Mac's shows `.` and `$`; TEXT, VALUE, DOLLAR and DATEVALUE depend on it).
- **What needs a click:** the pack's dialogs, hovers and refusals, listed in
  [excel-pack.md](../evals/results/excel-pack.md).

Desktop Excel answers the first three without Graph, but only while it is
licensed. One month's subscription refreshes everything:
[excel-oracle.md](excel-oracle.md).

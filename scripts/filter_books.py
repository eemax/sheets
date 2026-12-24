"""Writes the workbooks the filter-* and series-* cases of
internal/cli/testdata/excel-edits start from, into books/, and the cases: made-up data on sheets
that are alike, so that one workbook asks Excel twenty questions.

  uv run --with openpyxl python scripts/filter_books.py internal/cli/testdata/excel-edits
"""
import datetime as dt
import functools
import json
import re
import sys
from openpyxl import Workbook
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.table import Table, TableStyleInfo

day, at = dt.date, dt.datetime
NAMES = ["Apple", "apple", "Pineapple", "Grape", None, "Apple pie", "a*b", "a?b", "~x", "Öland", "10", " Apple", "apple ", "APPLE", "", "aXb", "Zebra", "banana", "=eq", "Apple"]
AMOUNT = [10, 10.004, 9.999, 100, -5, 0, None, "10", True, "=NA()", 1234.5, 1234.504, 50, 50, 7, "n/a", False, 10, 3, 2]
WHEN = [day(2026, 1, 31), day(2026, 2, 1), day(2025, 12, 31), at(2026, 1, 31, 13, 30), "2026-01-31", None, day(2026, 2, 28), day(2026, 3, 1), day(2024, 2, 29), day(2026, 1, 1), day(2026, 1, 31), day(2026, 5, 4), 46053, "soon", day(2025, 1, 31), at(2026, 1, 31, 23, 59, 59), day(2026, 12, 24), day(2027, 1, 1), day(2025, 6, 15), day(2026, 6, 15)]
CALC = ["=1+1", '=""', "=1/0", "=TRUE", '="Apple"', "=A2&\"\"", "=B2*2", "=NA()", "=FALSE", "=0", "=0.1+0.2", "=0.3", "=2", '="2"', "=DATE(2026,1,31)", "=1E+20", "=1/3", "=-1", '="x"', "=2"]
SHARE = [0.1, 0.104, 0.105, 0.2, 0.5, 0.501, 1, 0, None, 0.1, 0.25, 0.254, 0.255, 0.1049, 0.33, 0.333, 0.3333, 0.75, 0.1, 0.9]
SCORE = [5, 3, 8, 8, 1, 9, 2, 7, 7, 4, 6, 10, 10, 1, 5, 3, 8, 2, 6, 4]
HEAD = ["Name", "Amount", "When", "Calc", "Share", "Score"]

def fill(ws):
    ws.append(HEAD)
    for i, r in enumerate(zip(NAMES, AMOUNT, WHEN, CALC, SHARE, SCORE)):
        for c, v in enumerate(r, 1):
            if v is None or v == "" and c == 1 and i == 4:
                continue
            x = ws.cell(i + 2, c)
            if c == 1 and v == "=eq":
                x.value, x.data_type = v, "s"
            else:
                x.value = v
        ws.cell(i + 2, 2).number_format = "#,##0.00"
        ws.cell(i + 2, 3).number_format = "yyyy-mm-dd" if not isinstance(r[2], at) else "yyyy-mm-dd hh:mm"
        ws.cell(i + 2, 5).number_format = "0%"
    ws["H1"] = "=SUBTOTAL(9,F2:F21)"
    ws["H2"] = "=SUBTOTAL(109,F2:F21)"
    ws["H3"] = "=SUM(F2:F21)"
    ws["H4"] = "=AGGREGATE(9,5,F2:F21)"
    for c, w in zip("ABCDEF", (14, 12, 17, 12, 9, 9)):
        ws.column_dimensions[c].width = w

def plain():
    wb = Workbook(); wb.remove(wb.active)
    for i in range(1, 21):
        fill(wb.create_sheet(f"S{i:02d}"))
    return wb

FRUIT = [("North", "Open", 120, day(2026, 1, 5)), ("South", "Closed", 80, day(2026, 1, 20)), ("North", "Closed", 45, day(2026, 2, 3)),
         ("East", "Open", 200, day(2026, 2, 14)), ("South", "Open", 60, day(2026, 3, 1)), ("East", None, 75, day(2026, 3, 9)),
         ("North", "Open", 30, day(2026, 3, 30)), ("West", "Closed", 150, day(2026, 4, 2))]

def orders(ws, at_row=1):
    """Eight orders under a header, a total by formula two rows below, and readers beside."""
    for c, h in enumerate(["Region", "State", "Units", "Date"], 1):
        ws.cell(at_row, c).value = h
    for i, r in enumerate(FRUIT):
        for c, v in enumerate(r, 1):
            if v is not None:
                ws.cell(at_row + 1 + i, c).value = v
        ws.cell(at_row + 1 + i, 4).number_format = "yyyy-mm-dd"

def edges():
    """Orders on sheets that differ in one thing each."""
    wb = Workbook(); wb.remove(wb.active)
    def sheet(name, table=None, totals=False):
        ws = wb.create_sheet(name); orders(ws)
        if table:
            if totals:
                ws["A10"], ws["C10"] = "Total", f"=SUBTOTAL(109,{table}[Units])"
            t = Table(displayName=table, ref="A1:D10" if totals else "A1:D9")
            t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
            t._initialise_columns()
            for c, h in zip(t.tableColumns, ["Region", "State", "Units", "Date"]):
                c.name = h
            if totals:
                t.totalsRowCount = 1; t.autoFilter.ref = "A1:D9"
                t.tableColumns[0].totalsRowLabel, t.tableColumns[2].totalsRowFunction = "Total", "sum"
            ws.add_table(t)
        else:
            ws["A11"], ws["C11"] = "Sum", "=SUM(C2:C9)"
        ws["G1"], ws["G2"], ws["G3"] = "=SUM(C2:C9)", "=SUBTOTAL(9,C2:C9)", "=SUBTOTAL(103,A2:A9)"
        for r in range(1, 15):
            ws.cell(r, 6).value = r
        return ws
    for n in ("P01", "P02", "P03", "P04", "P05", "P06", "P07", "P08"):
        sheet(n)
    for i in range(1, 7):
        sheet(f"T{i:02d}", f"Orders{i}")
    sheet("Totals", "Summed", True)
    sheet("Totals2", "Summed2", True)
    ws = sheet("ByHand"); ws.row_dimensions[3].hidden = ws.row_dimensions[4].hidden = ws.row_dimensions[12].hidden = True
    ws = sheet("ByHand2"); ws.row_dimensions[3].hidden = ws.row_dimensions[4].hidden = ws.row_dimensions[12].hidden = True
    for n in ("Folded", "Folded2"):
        ws = sheet(n)
        for r in (3, 4):
            ws.row_dimensions[r].outlineLevel = 1; ws.row_dimensions[r].hidden = True
        ws.row_dimensions[5].collapsed = True
    ws = sheet("Merged"); ws.merge_cells("A2:A3"); ws.merge_cells("B5:B7")
    ws = sheet("MergedHead"); ws.merge_cells("A1:B1")
    ws = sheet("Gap")
    for c in range(1, 5):
        ws.cell(6, c).value = None
    return wb

SHOWN = [("0.0", 1.25), ("0.0", 1.249), ("0.0", 1.3), ("General", 1.3), ("0", 1), ("General", 1), ("0.00", 1), ('0 "kg"', 1), ("$#,##0", 1), ("0%", 1),
         ("#,##0;(#,##0)", -1), ("General", -1), ("yyyy-mm-dd", 46053), ("mmm yyyy", 46053), ("d/m/yy", 46053), ("General", 46053), ("0.0E+00", 1300), ("# ?/?", 1.5), (";;;", 5), ("@", 1)]

def shown():
    """One column of numbers under twenty formats."""
    wb = Workbook(); wb.remove(wb.active)
    for i in range(1, 21):
        ws = wb.create_sheet(f"S{i:02d}")
        ws["A1"] = "Shown"
        for r, (f, v) in enumerate(SHOWN, 2):
            ws.cell(r, 1).value = v; ws.cell(r, 1).number_format = f
        ws.column_dimensions["A"].width = 14
    return wb

folder = sys.argv[1]
for name, make in (("filters", plain), ("orders", edges), ("shown", shown)):
    wb = make()
    wb.properties.creator = "sheets"
    wb.properties.created = wb.properties.modified = at(2026, 12, 24)
    wb.save(f"{folder}/books/{name}.xlsx")

# The cases: the question of each sheet, in AppleScript's words, and the
# commands that ask sheets the same.
RANGE = {"filters": "A1:F21", "shown": "A1:A21", "orders": "A1:D9"}

def on(book, sheet, field="", rest="", ref=None):
    s = f'autofilter range range "{ref or RANGE[book]}" of worksheet "{sheet}" of wb'
    return s + (f" field {field}" if field else "") + (f" {rest}" if rest else "")

CELL = r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?"
number = lambda col: functools.reduce(lambda n, ch: n * 26 + ord(ch) - 64, col, 0)

def in_sheets(q):
    """The commands that do in sheets what a line of AppleScript does in Excel,
    None where there are none."""
    if g := re.fullmatch(f'autofill range "{CELL}" of worksheet "([^"]+)" of wb destination range "{CELL}" of worksheet .*? of wb', q):
        c1, r1, c2, r2, sheet, d1, e1, d2, e2 = g.groups()
        if (c1, r1) != (d1, e1):
            return None # upwards
        right = e2 == (r2 or r1)
        count = number(d2) - number(c1) + 1 if right else int(e2) - int(r1) + 1
        return [["fill", "BOOK", f"{sheet}!{c1}{r1}" + (f":{c2}{r2}" if c2 else ""), "--count", str(count)] + (["--right"] if right else [])]
    if g := re.fullmatch(r'set value of range "([A-Z]+\d+)" of worksheet "([^"]+)" of wb to "?([^"{]+)"?', q):
        return [["set", "BOOK", f"{g[2]}!{g[1]}", g[3]]]
    done = filtered(q)
    return edited(q) if done is None else done # [] is Excel refusing it, and sheets with nothing to do

TABLES = {**{f"T{i:02d}": f"Orders{i}" for i in range(1, 7)}, "Totals": "Summed", "Totals2": "Summed2"}
def quoted(v):
    return '"' + v + '"' if "," in v else v

def condition(rest):
    """A filter's criteria in sheets' words, None where they have none."""
    one = lambda c: "blank" if c == "=" else "not blank" if c == "<>" else re.sub("^(<>|>=|<=|=|<|>)?(.*)$", lambda g: f"{g[1] or '='} {g[2]}", c)
    if g := re.fullmatch(r'criteria1 "([^"]*)" operator autofilter (and|or) criteria2 "([^"]*)"', rest):
        return None if "=" in (g[1], g[3]) or "<>" in (g[1], g[3]) else f"{one(g[1])} {g[2]} {one(g[3])}"
    if g := re.fullmatch(r'criteria1 "?(\d+)"? operator (top|bottom) 10 (items|percent)', rest):
        return f"{g[2]} {g[1]}" + ("%" if g[3] == "percent" else "")
    if g := re.fullmatch(r"criteria1 filter (above|below) average operator filter dynamic", rest):
        return f"{g[1]} average"
    if g := re.fullmatch(r"criteria1 filter all dates in (\w+?)(\d?) operator filter dynamic", rest):
        return f"in Q{g[2]}" if g[2] else f"in {g[1]}"
    if g := re.fullmatch(r"criteria1 \{(.*)\} operator filter by value", rest):
        return "in " + ", ".join("blank" if v in ("=", "") else quoted(v) for v in re.findall('"([^"]*)"', g[1]))
    if g := re.fullmatch(r'criteria1 (?:"([^"]*)"|([\d.]+))', rest):
        return one(g[1] if g[1] is not None else g[2])
    return None

def filtered(q):
    if g := re.fullmatch(r'autofilter range range "([^"]+)" of worksheet "([^"]+)" of wb(?: field (\d+))?(?: (.*))?', q):
        ref, sheet, field, rest = g.groups()
        if not field:
            return [["filter", "BOOK", sheet, "--off"]]
        col = letter(number(re.match("[A-Z]+", ref)[0]) - 1 + int(field))
        if not rest:
            return [["filter", "BOOK", sheet, "--clear", col]]
        c = condition(rest)
        return None if c is None else [["filter", "BOOK", f"{sheet}!{ref}", f"{col} {c}"]]
    if g := re.fullmatch(r'autofilter range \(range object of list object 1 of worksheet "([^"]+)" of wb\) field (\d+) (.*)', q):
        c = condition(g[3])
        return None if c is None else [["filter", "BOOK", TABLES[g[1]], f"{letter(int(g[2]))} {c}"]]
    if q.startswith("show all data autofilter object of list object"):
        return []  # Excel's script refuses it
    for how, flag in (("show all data ", "--clear"), ("set autofilter mode of ", "--off"), ("apply filter ", "--reapply")):
        if q.startswith(how):
            sheet = re.search('worksheet "([^"]+)"', q)[1]
            return [["filter", "BOOK", TABLES.get(sheet, sheet), flag]]
    if g := re.fullmatch('set show autofilter of list object 1 of worksheet "([^"]+)" of wb to false', q):
        return [["filter", "BOOK", TABLES[g[1]], "--off"]]
    return None

def edited(q):
    if g := re.fullmatch(r'(insert into|delete) range \(entire (row|column) of range "([^"]+)" of worksheet "([^"]+)" of wb\).*', q):
        a, b = g[3].split(":")
        verb, count = "insert" if g[1] == "insert into" else "delete", []
        return [[g[2].replace("umn", "") + "s", verb, "BOOK", f"{g[4]}!{a if a == b or verb == 'insert' else g[3]}"]]
    if g := re.fullmatch(r'set value of range "([A-Z]+)(\d+):[A-Z]+\d+" of worksheet "([^"]+)" of wb to \{\{(.*)\}\}', q):
        return [["set", "BOOK"] + [x for i, v in enumerate(json.loads("[" + g[4].strip("{}") + "]")) for x in (f"{g[3]}!{letter(number(g[1]) + i)}{g[2]}", str(v))]]
    if g := re.fullmatch(r'set hidden of entire row of range "([^"]+)" of worksheet "([^"]+)" of wb to (true|false)', q):
        return [["view", "BOOK", g[2], "--hide" if g[3] == "true" else "--show", g[1]]]
    if g := re.fullmatch(r'sort range "([^"]+)" of worksheet "([^"]+)" of wb key1 range "([A-Z]+)1" .*', q):
        return [["sort", "BOOK", f"{g[2]}!{g[1]}", g[3]]]
    if g := re.fullmatch(r'clear (contents|range) range "([^"]+)" of worksheet "([^"]+)" of wb', q):
        return [["clear", "BOOK", f"{g[3]}!{g[2]}"] + (["--all"] if g[1] == "range" else [])]
    if g := re.fullmatch(r'copy range range "([^"]+)" of worksheet "([^"]+)" of wb destination range "([^"]+)" .*', q):
        return [["copy", "BOOK", f"{g[2]}!{g[1]}", f"{g[2]}!{g[3]}"]]
    if g := re.fullmatch(r'fill down range "([A-Z]+)(\d+):[A-Z]+(\d+)" of worksheet "([^"]+)" of wb', q):
        return [["copy", "BOOK", f"{g[4]}!{g[1]}{g[2]}", f"{g[4]}!{g[1]}{int(g[2]) + 1}:{g[1]}{g[3]}"]]
    return None

def case(name, about, book, questions, show=("filters", "no cells")):
    """questions: (sheet, field, criteria) or a whole line of AppleScript."""
    lines = ["# " + about, f"book: internal/cli/testdata/excel-edits/books/{book}.xlsx"] + ["show: " + s for s in show]
    asked, commands = [], []
    for q in questions:
        cmd = None
        if isinstance(q, dict):
            q, cmd = q["ask"], q["sheets"]
        q = q if isinstance(q, str) else on(book, *q)
        asked.append("excel: " + q)
        commands.append(cmd if cmd is not None else in_sheets(q))
    # One question without a command, and the case is there to know alone.
    commands = [] if None in commands else ["sheets: " + json.dumps(c, ensure_ascii=False) for cs in commands for c in cs]
    with open(f"{folder}/cases/{name}.txt", "w") as f:
        f.write("\n".join(lines + asked + commands) + "\n")

def each(field, rests):
    return [(f"S{i:02d}", field, r) for i, r in enumerate(rests, 1)]

def one(*cs):
    return [f'criteria1 "{c}"' for c in cs]

def values(*lists):
    return ["criteria1 {" + ", ".join(f'"{v}"' for v in l) + "} operator filter by value" for l in lists]

def two(a, how, b):
    return f'criteria1 "{a}" operator autofilter {how} criteria2 "{b}"'

def top(n, what="top 10 items"):
    return f'criteria1 "{n}" operator {what}'

def dynamic(what):
    return f"criteria1 filter {what} operator filter dynamic"

case("filter-text", "Text: contains, begins, ends, their opposites, wildcards and case.", "filters", each(1, one(
    "=*app*", "=app*", "=*apple", "<>*app*", "<>app*", "<>*apple", "=a?b", "=a~*b", "=a~?b", "=~~x",
    "=a*b", "=APPLE", "<>Apple", "=", "<>", "=10", "=1*", "==eq", "=Öland", "=öland")))
case("filter-text-order", "Text compared, two conditions on text, and spaces.", "filters", each(1, one(
    ">m", ">=banana", "<banana", "<=Apple", ">9", "= Apple", "=apple ", "<>10", "=*", "=?*", "<>*", "=???") + [
    two("=a*", "and", "=*e"), two("=z*", "or", "=b*"), two("<>*app*", "and", "<>"), two("=Grape", "or", "="), two("=Grape", "or", "=Zebra"), two(">=a", "and", "<b"), 'criteria1 "Apple"', 'criteria1 "app"']))
case("filter-numbers", "Numbers under #,##0.00 with text, blanks, a boolean and an error among them.", "filters", each(2, one(
    "=10", "=10.00", "=10.004", "<>10", ">10", ">=10", "<10", "<=10", "=1234.5", "=1,234.50",
    "=", "<>", "=TRUE", "=#N/A", "<>#N/A", "=0", "=-5", "=1*", "=n/a", "<>*1*")))
case("filter-numbers-two", "Two conditions on numbers, and what is no number.", "filters", each(2, [
    two(">=10", "and", "<=50"), two("<0", "or", ">1000"), two("=10", "or", "=50"), two(">5", "and", "<>50"), two(">5", "and", "<>"), two("=10", "or", "="), two("<>10", "and", "<>50"),
    two(">=10", "and", "=1*")] + one("=1234.504", "=1.0E+1", "= 10", "=$10", "=10%", ">TRUE", ">n", "<n", "=FALSE", "<>TRUE", "<>0", ">=1,000")))
case("filter-calc", "Results of formulas: numbers, texts, empty texts, booleans and errors.", "filters", each(4, one(
    "=", "<>", "=2", ">0", "=TRUE", "=#DIV/0!", "=Apple", "<>0", "=0.3", "=x",
    ">a", "<>TRUE", "=1E+20", "=0.333333333333333", "=0.3333", "=46053", "=1/31/2026", "=2026-01-31", "<>#DIV/0!", "=#*")))
case("filter-values", "Several values chosen: Excel compares what the cells show.", "filters", [("S01", 1, values(["Apple", "Grape"])[0]), ("S02", 1, values(["apple"])[0]), ("S03", 1, values(["Apple", "="])[0]), ("S04", 1, values(["10", "zebra"])[0]),
    ("S05", 1, values([" Apple", "zebra"])[0]), ("S06", 1, values(["a*b", "zebra"])[0]), ("S07", 1, values(["a*", "zebra"])[0]), ("S08", 1, values(["", "zebra"])[0]),
    ("S09", 2, values(["10.00", "50.00"])[0]), ("S10", 2, values(["10", "50"])[0]), ("S11", 2, values(["TRUE", "#N/A"])[0]), ("S12", 2, values(["1,234.50", "n/a", "="])[0]),
    ("S13", 4, values(["2", "x"])[0]), ("S14", 4, values(["0.3", "0.333333333"])[0]), ("S15", 4, values(["1E+20", "#DIV/0!"])[0]), ("S16", 4, values(["46053", "FALSE"])[0]),
    ("S17", 5, values(["10%", "50%"])[0]), ("S18", 5, values(["0.1", "0.5"])[0]), ("S19", 3, values(["2026-01-31", "soon"])[0]), ("S20", 1, values(["none", "nothing"])[0])])
case("filter-values-one", "One value given as a condition, over columns of every kind.", "filters", [("S01", 5, 'criteria1 "=10%"'), ("S02", 5, 'criteria1 "=0.1"'), ("S03", 5, 'criteria1 "10%"'), ("S04", 5, 'criteria1 "=0.33"'), ("S05", 5, 'criteria1 "=33%"'), ("S06", 5, 'criteria1 ">0.5"'), ("S07", 5, 'criteria1 ">=50%"'),
    ("S08", 5, 'criteria1 "=1"'), ("S09", 5, "criteria1 0.1"), ("S10", 6, "criteria1 8"), ("S11", 6, 'criteria1 "=8"'), ("S12", 6, 'criteria1 "8"'), ("S13", 6, 'criteria1 "=8.0"'), ("S14", 6, two("=8", "or", "=10")), ("S15", 6, two("=8", "and", "=10")),
    ("S16", 2, "criteria1 10"), ("S17", 6, 'criteria1 "<>8"'), ("S18", 6, 'criteria1 "=nothing"'), ("S19", 6, 'criteria1 ">8"'), ("S20", 4, 'criteria1 "=FALSE"')])
case("filter-dates", "Dates compared, with a time, a text that looks like a date and a bare number among them.", "filters", each(3, one(
    "=2026-01-31", "=1/31/2026", "=46053", ">2026-01-31", ">=2026-01-31", "<2026-01-31", "<=2026-01-31", "<>2026-01-31", ">46053", ">=1/31/2026",
    "=", "<>", "=2026*", "=soon", "=2026-01-31 13:30", ">2026-01-31 13:00") + [
    two(">=2026-01-01", "and", "<=2026-01-31"), two(">=46023", "and", "<46054"), two("<2025-01-01", "or", ">2026-12-31"), 'criteria1 "=2026-02"']))
case("filter-dates-in", "Dates chosen by day, month, year, hour, and by the month or quarter of any year.", "filters", each(3, [
    'operator filter by value criteria2 {0, "1/1/2026"}', 'operator filter by value criteria2 {1, "1/31/2026"}', 'operator filter by value criteria2 {2, "1/31/2026"}', 'operator filter by value criteria2 {3, "1/31/2026 13:00"}',
    'operator filter by value criteria2 {1, "1/31/2026", 1, "2/1/2026"}', 'operator filter by value criteria2 {0, "1/1/2025", 2, "1/31/2026"}', 'criteria1 {"="} operator filter by value criteria2 {0, "1/1/2026"}', 'criteria1 {"soon", "2026-01-31"} operator filter by value criteria2 {1, "2/1/2026"}'] +
    [dynamic(w) for w in ("all dates in january", "all dates in february", "all dates in december", "all dates in quarter1", "all dates in quarter2", "all dates in quarter4")] + [
    top(2), top(2, "bottom 10 items"), dynamic("above average"), 'criteria1 {"2026-01-31"} operator filter by value', 'criteria1 {"46053"} operator filter by value', two("=2026-01-31", "or", "=2026-02-01")]))
case("filter-dates-today", "Dates against the day it is asked: recorded to know, as the answer is another tomorrow.", "filters", each(3, [dynamic(w) for w in (
    "today", "yesterday", "tomorrow", "this week", "last week", "next week", "this month", "last month", "next month", "this quarter", "last quarter", "next quarter", "this year", "last year", "next year", "year to date")]))
case("filter-top", "The top and bottom, by number and percent, with ties and with cells that are no numbers.", "filters", [("S01", 6, top(3)), ("S02", 6, top(3, "bottom 10 items")), ("S03", 6, top(1)), ("S04", 6, top(4)), ("S05", 6, top(100)), ("S06", 6, top(500)), ("S07", 6, top(10, "top 10 percent")), ("S08", 6, top(10, "bottom 10 percent")),
    ("S09", 6, top(26, "top 10 percent")), ("S10", 6, top(1, "top 10 percent")), ("S11", 6, top(100, "top 10 percent")), ("S12", 2, top(3)), ("S13", 2, top(3, "bottom 10 items")), ("S14", 4, top(3)), ("S15", 1, top(3)), ("S16", 2, top(20, "top 10 percent")),
    ("S17", 6, top(0)), ("S18", 6, top(24, "bottom 10 percent")), ("S19", 4, top(2, "bottom 10 items")), ("S20", 6, top(25, "top 10 percent"))])
case("filter-average", "Above and below the average, over numbers, texts, errors and shares.", "filters", [("S01", 6, dynamic("above average")), ("S02", 6, dynamic("below average")), ("S03", 2, dynamic("above average")), ("S04", 2, dynamic("below average")), ("S05", 4, dynamic("above average")), ("S06", 5, dynamic("above average")), ("S07", 5, dynamic("below average")), ("S08", 1, dynamic("above average")), ("S09", 3, dynamic("below average"))])
case("filter-second", "A second column's filter on the first: also what the top and the average count then.", "filters", [
    ("S01", 6, 'criteria1 ">4"'), ("S01", 1, 'criteria1 "=*app*"'), ("S02", 1, 'criteria1 "=*app*"'), ("S02", 6, 'criteria1 ">4"'),
    ("S03", 1, 'criteria1 "=*app*"'), ("S03", 6, top(3)), ("S04", 6, top(3)), ("S04", 1, 'criteria1 "=*app*"'),
    ("S05", 1, 'criteria1 "=*app*"'), ("S05", 6, dynamic("above average")), ("S06", 6, dynamic("above average")), ("S06", 1, 'criteria1 "=*app*"'),
    ("S07", 1, 'criteria1 "=*app*"'), ("S07", 6, top(50, "top 10 percent")), ("S08", 6, 'criteria1 ">4"'), ("S08", 6, 'criteria1 "<4"'), ("S09", 6, 'criteria1 ">4"'), ("S09", 1, 'criteria1 "=*app*"'), ("S09", 6, ""),
    ("S10", 6, 'criteria1 ">4"'), ("S10", 1, 'criteria1 "=*app*"'), 'show all data worksheet "S10" of wb', ("S11", 6, 'criteria1 ">4"'), ("S11", "", ""), ("S12", 6, 'criteria1 ">4" visible drop down false'), ("S13", 6, "visible drop down false"),
    ("S14", 6, 'criteria1 ">4"', "A1:F11"), ("S14", 1, 'criteria1 "=*app*"', "A1:F21"), ("S15", 6, 'criteria1 ">4"'), 'set autofilter mode of worksheet "S15" of wb to false', ("S16", 1, 'criteria1 "=*app*"', "A1"), ("S17", 1, 'criteria1 "=*app*"', "C5"), ("S18", 2, 'criteria1 ">4"', "C1:F21")])
case("filter-shown", "Numbers under twenty formats: a value chosen is compared as shown, a condition as a number.", "shown", each(1,
    values(["1.3"], ["1"], ["1.0"], ["1.00"], ["1 kg"], ["$1"], ["100%"], ["(1)"], ["-1"], ["2026-01-31"], ["Jan 2026"], ["46053"], ["1.3E+03"], ["1 1/2"], ["5"], [""]) + one("=1.3", "=1", "=46053", "=1 kg")))
E = "orders"
case("filter-orders", "Plain ranges beside one another: rows hidden by hand or folded before, merged cells, a gap.", E, [
    ("P01", 2, 'criteria1 "=Open"'), ("ByHand", 2, 'criteria1 "=Open"'), ("ByHand2", 2, 'criteria1 "=Open"'), 'show all data worksheet "ByHand2" of wb', ("Folded", 2, 'criteria1 "=Open"'), ("Folded2", 2, 'criteria1 "=Open"'), 'show all data worksheet "Folded2" of wb',
    ("Merged", 1, 'criteria1 "=North"'), ("MergedHead", 1, 'criteria1 "=North"'), ("Gap", 2, 'criteria1 "=Open"', "A1"), ("P02", 2, 'criteria1 "=Open"', "A1:D11"), ("P03", 2, 'criteria1 "=Open"', "A:D"), ("P04", 2, 'criteria1 "=Open"'), ("P04", 1, 'criteria1 "=East"', "A5:D9"), ("P05", 2, 'criteria1 "="'), ("P06", 2, 'criteria1 "<>"')], ("filters",))
T = lambda n, field="", rest="": f'autofilter range (range object of list object 1 of worksheet "{n}" of wb)' + (f" field {field}" if field else "") + (f" {rest}" if rest else "")
case("filter-table", "A table's own filter, with and without a total row, beside a sheet's.", E, [
    T("T01", 2, 'criteria1 "=Open"'), T("T02", 2, 'criteria1 "=Open"'), T("T02", 3, 'criteria1 ">50"'), T("T03", 3, top(3)), T("T04", 2, 'criteria1 "=Open"'), 'show all data autofilter object of list object 1 of worksheet "T04" of wb', T("T05", 2, 'criteria1 "=Open"'), 'set show autofilter of list object 1 of worksheet "T05" of wb to false',
    ("T06", 1, 'criteria1 ">4"', "F1:F14"), T("T06", 2, 'criteria1 "=Open"'), T("Totals", 2, 'criteria1 "=Open"'), T("Totals2", 3, dynamic("above average"))], ("filters", "tables"))

# Edits under a filter in use. Each sheet is filtered first; what follows is the edit.
P = lambda n: on(E, n, 2, 'criteria1 "=Open"')
R = lambda n, r: f'range "{r}" of worksheet "{n}" of wb'
again = lambda n: f'apply filter (autofilter object of worksheet "{n}" of wb)'
case("filter-edit-values", "Values changed under a filter in use, and Reapply after them.", E, [
    P("P01"), f'set value of {R("P01", "B3")} to "Open"', f'set value of {R("P01", "B5")} to "Closed"',
    P("P02"), f'set value of {R("P02", "B3")} to "Open"', f'set value of {R("P02", "B5")} to "Closed"', again("P02"),
    on(E, "P03", 3, top(2)), f'set value of {R("P03", "C4")} to 500', on(E, "P04", 3, top(2)), f'set value of {R("P04", "C4")} to 500', again("P04"),
    on(E, "P05", 3, dynamic("above average")), f'set value of {R("P05", "C4")} to 5000', on(E, "P06", 3, dynamic("above average")), f'set value of {R("P06", "C4")} to 5000', again("P06"),
    P("P07"), f'set hidden of entire row of {R("P07", "3:3")} to false', P("P08"), f'set hidden of entire row of {R("P08", "2:2")} to true', again("P08")], ("filters",))
case("filter-edit-below", "Rows typed right below a filtered range, and Reapply after them.", E, [
    P("P01"), f'set value of {R("P01", "A10:C10")} to {{{{"West", "Closed", 5}}}}', P("P02"), f'set value of {R("P02", "A10:C10")} to {{{{"West", "Closed", 5}}}}', again("P02"),
    P("P03"), f'set value of {R("P03", "A10:C10")} to {{{{"West", "Open", 5}}}}', on(E, "P03", 1, 'criteria1 "=West"'), P("P04"), f'set value of {R("P04", "A10:C10")} to {{{{"West", "Closed", 5}}}}', 'show all data worksheet "P04" of wb', on(E, "P04", 2, 'criteria1 "=Open"', "A1"),
    T("T01", 2, 'criteria1 "=Open"'), f'set value of {R("T01", "A10:C10")} to {{{{"West", "Closed", 5}}}}'], ("filters",))
case("filter-edit-clear-one", "One of two filtered columns cleared after a row was typed below.", E, [
    P("P01"), on(E, "P01", 1, 'criteria1 "=North"'), f'set value of {R("P01", "A10:C10")} to {{{{"West", "Closed", 5}}}}', on(E, "P01", 1, ""),
    P("P02"), on(E, "P02", 1, 'criteria1 "=North"'), f'set value of {R("P02", "A10:C10")} to {{{{"West", "Open", 5}}}}', on(E, "P02", 1, "", "A1"),
    P("P03"), f'set value of {R("P03", "A10:C10")} to {{{{"West", "Closed", 5}}}}', on(E, "P03", 2, "")], ("filters",))
case("filter-folded", "A filter that lets all of a folded group's rows through, some of them, and one cleared by its column.", E, [
    ("Folded", 1, 'criteria1 "=South"'), ("Folded2", 2, 'criteria1 "=Closed"')], ("filters",))
case("filter-folded-clear", "A filter over a folded group cleared by its column, and taken off.", E, [
    ("Folded", 2, 'criteria1 "=Open"'), ("Folded", 2, ""), ("Folded2", 2, 'criteria1 "=Open"'), 'set autofilter mode of worksheet "Folded2" of wb to false'], ("filters",))
case("filter-edit-rows", "Whole rows put in and deleted under a filter in use.", E, [
    P("P01"), f'insert into range (entire row of {R("P01", "3:3")}) shift shift down', P("P02"), f'delete range (entire row of {R("P02", "3:3")}) shift shift up', P("P03"), f'delete range (entire row of {R("P03", "5:5")}) shift shift up',
    P("P04"), f'delete range (entire row of {R("P04", "4:6")}) shift shift up', P("P05"), f'insert into range (entire row of {R("P05", "10:10")}) shift shift down', P("P06"), f'delete range (entire row of {R("P06", "9:10")}) shift shift up',
    P("P07"), f'insert into range (entire row of {R("P07", "2:2")}) shift shift down', P("P08"), f'insert into range (entire row of {R("P08", "9:9")}) shift shift down'], ("filters",))
case("filter-edit-cols", "Columns put in and deleted under one filter and under two.", E, [
    P("P01"), f'insert into range (entire column of {R("P01", "B:B")}) shift shift to right', P("P02"), f'delete range (entire column of {R("P02", "A:A")}) shift shift to left', P("P03"), f'delete range (entire column of {R("P03", "B:B")}) shift shift to left',
    P("P04"), on(E, "P04", 1, 'criteria1 "=North"'), f'delete range (entire column of {R("P04", "B:B")}) shift shift to left', P("P05"), on(E, "P05", 3, 'criteria1 ">50"'), f'delete range (entire column of {R("P05", "C:C")}) shift shift to left',
    P("P06"), f'delete range (entire column of {R("P06", "D:D")}) shift shift to left', P("P07"), f'insert into range (entire column of {R("P07", "E:E")}) shift shift to right', T("T01", 2, 'criteria1 "=Open"'), T("T01", 1, 'criteria1 "=North"'), f'delete range (entire column of {R("T01", "B:B")}) shift shift to left'], ("filters",))
SORT = lambda n, ref, key: f'sort {R(n, ref)} key1 {R(n, key)} order1 sort ascending header header yes'
case("filter-edit-sort", "Sorted, copied and cleared under a filter in use.", E, [
    P("P01"), SORT("P01", "A1:D9", "C1"), P("P02"), SORT("P02", "A1:D9", "B1"), P("P03"), f'clear contents {R("P03", "A2:D9")}', P("P04"), f'copy range {R("P04", "A1:D9")} destination {R("P04", "I1")}',
    P("P05"), f'fill down {R("P05", "C2:C9")}', P("P06"), f'clear range {R("P06", "B2:B6")}', T("T01", 2, 'criteria1 "=Open"'), SORT("T01", "A1:D9", "C1")], ("filters",))

# Filters a file holds already, with rows below them: does Reapply, or another
# condition, take those in?
def stored():
    from openpyxl.worksheet.filters import Filters, FilterColumn
    from openpyxl.workbook.defined_name import DefinedName
    wb = Workbook(); wb.remove(wb.active)
    for i, last in enumerate((9, 9, 5, 5, 9, 9), 1):
        n = f"R{i:02d}"; ws = wb.create_sheet(n); orders(ws)
        if i != 5:
            for c, v in enumerate(["West", "Closed", 5], 1):
                ws.cell(10, c).value = v
        if i == 6:
            for c, v in enumerate(["South", "Open", 7], 1):
                ws.cell(11, c).value = v
        ws.auto_filter.ref = f"A1:D{last}"
        ws.auto_filter.filterColumn.append(FilterColumn(colId=1, filters=Filters(filter=["Open"])))
        ws.sheet_properties.filterMode = True
        ws.defined_names["_xlnm._FilterDatabase"] = DefinedName("_xlnm._FilterDatabase", attr_text=f"{n}!$A$1:$D${last}", hidden=True)
        for r in range(2, last + 1):
            ws.row_dimensions[r].hidden = ws.cell(r, 2).value != "Open"
    return wb

wb = stored()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/stored.xlsx")
RANGE["stored"] = "A1:D9"
case("filter-stored-below", "A filter the file holds, rows below it: Reapply, another condition, its last row amid the data.", "stored",
     [again("R01"), ("R02", 1, 'criteria1 "=East"'), again("R03"), ("R04", 1, 'criteria1 "=East"', "A1:D5"), again("R05"), again("R06")])

# Filling: a question a column, on one sheet; the seeds stand in row 2 on.
def month_ends():
    return [day(2026, 1, 31), day(2026, 2, 28)]

ISO, LONG = "yyyy-mm-dd", "yyyy-mm-dd hh:mm"
SEEDS = [[1], [1, 2], [5, 10], [1, 3, 4], [10, 8], [0.1, 0.2], [1, 1], [1.5], [day(2026, 1, 31)], month_ends(), [day(2026, 1, 31), day(2026, 3, 31)], [day(2026, 1, 1), day(2026, 2, 1)], [day(2026, 1, 1), day(2027, 1, 1)],
         [day(2026, 1, 5), day(2026, 1, 12)], [day(2024, 2, 29), day(2025, 2, 28)], [day(2026, 1, 30), day(2026, 2, 28)], [day(2026, 1, 15), day(2026, 2, 15), day(2026, 3, 15)], [day(2026, 2, 28), day(2026, 3, 31)], [day(2026, 1, 31), day(2026, 1, 31)], [day(2026, 3, 15), day(2026, 2, 15)],
         [at(2026, 1, 1, 9, 0)], [at(2026, 1, 1, 9, 0), at(2026, 1, 1, 9, 30)], [dt.time(9, 0)], [dt.time(9, 0), dt.time(9, 30)], [dt.time(23, 0)], [day(2026, 1, 2), day(2026, 1, 5)], [day(2026, 1, 1), day(2026, 4, 1)], [46053]]
WORDS = [["Jan"], ["January"], ["Mon"], ["Monday"], ["Jan", "Apr"], ["Mon", "Wed"], ["Dec", "Nov"], ["Sun", "Sat"], ["jan"], ["JAN"], ["MON"], ["jANUARY"], ["May"], ["Sept"], ["Sep"], ["Tues"], ["Thursday", "Friday"], ["Jan", "February"], ["Jan", "Feb", "Apr"], ["Mon", "x"], [" Jan"], ["Jan 2026"], ["Jan-26"], ["januari"], ["måndag"], ["May", "June"]]
NUMBERED = [["Item 1"], ["Item 1", "Item 3"], ["Item 09"], ["Item 99"], ["Item 099"], ["A1-01"], ["Item1"], ["1 item"], ["1 item", "3 item"], ["Item 1 of 5"], ["Item -1"], ["v1.9"], ["Item 1.5"], ["007"], ["10"], ["1st"], ["1st place"], ["31st"], ["2nd", "3rd"], ["Item 1", "Thing 1"], ["Item 1", "Item 1"], ["Item 5", "Item 3"], ["Item 3", "Item 2"], ["Item 2147483647"], ["Item 1", "x"], ["Item 1", None], ["Week 52"], ["1-2"], ["12:"], ["Item 1 "], ["(1)"], ["2026-01"]]
QUARTERS = [["Q1"], ["Q3"], ["q1"], ["Qtr 1"], ["Qtr1"], ["Quarter 1"], ["quarter 4"], ["Q1 2026"], ["Q4 2026"], ["2026 Q1"], ["FY26 Q1"], ["1st Quarter"], ["1Q"], ["1Q26"], ["Q1", "Q3"], ["Q4", "Q3"], ["Q5"], ["Q0"], ["Q1-26"], ["Q 1"], ["H1"], ["Quarter1"], ["Q1", "Q2", "Q4"], ["Q01"]]
OTHERS = [["text"], ["x", "y"], [True], [True, False], [1, "x"], [1, None], [1, 2, "x"], [None, 1], ["=A2*2"], ["=$A$2*2", "=A3*3"], ["=A2", 5], ["=SUM(A$2:A2)"], ["=NA()"], [0.1], [1, 2, None], [1, "x", 2, "y"], ["Jan", 1], [1, day(2026, 1, 1)], [1e20], [123456789012345], [1, 2, 4], [1, 2, 4, 8], [1, "x", 5], [3, 2], ["=1+1", "=2+2"], [-1], [1, "Item 1"], [day(2026, 1, 31), "x"]]
OF_TYPE = ["fill default", "fill copy", "fill series", "fill days", "fill weekdays", "fill months", "fill years", "fill formats", "fill values", "linear trend", "growth trend"]
FILLED = {"numbers": SEEDS, "words": WORDS, "numbered": NUMBERED, "quarters": QUARTERS, "others": OTHERS}

def seeded(ws, seeds, down=True, first=2):
    for i, vals in enumerate(seeds):
        for k, v in enumerate(vals):
            if v is None:
                continue
            x = ws.cell(first + k, i + 1) if down else ws.cell(i + 1, first + k)
            x.value = v
            if isinstance(v, at):
                x.number_format = LONG
            elif isinstance(v, day):
                x.number_format = ISO
            elif isinstance(v, dt.time):
                x.number_format = "hh:mm"
            elif v == "10" or v == "007":
                x.data_type = "s"


def series():
    wb = Workbook(); wb.remove(wb.active)
    for n, seeds in FILLED.items():
        ws = wb.create_sheet(n)
        seeded(ws, seeds)
        if n == "others":
            for r in range(2, 15):
                ws.cell(r, 40).value = r
    seeded(wb.create_sheet("right"), SEEDS[:12] + WORDS[:4] + NUMBERED[:3] + QUARTERS[:2] + [["=A1*2"]], False)
    seeded(wb.create_sheet("back"), [[None] * 8 + s for s in (SEEDS[0:1] + SEEDS[1:3] + SEEDS[8:10] + WORDS[0:1] + WORDS[4:5] + NUMBERED[0:1] + NUMBERED[3:4] + QUARTERS[0:1] + [["=A20"]])], True, 2)
    kinds = [[5], [5, 7], [day(2026, 1, 31)], [day(2026, 1, 31), day(2026, 2, 28)], ["Jan"], ["Item 1"], ["text"], [day(2026, 1, 2)], [day(2024, 2, 29)], [2, 4, 8]]
    for i, t in enumerate(OF_TYPE):
        seeded(wb.create_sheet(f"type{i:02d}"), kinds)
    seeded(wb.create_sheet("steps"), [[1], [1], [10], [2], [day(2026, 1, 31)], [day(2026, 1, 31)], [day(2026, 1, 2)], [day(2024, 2, 29)], [day(2026, 1, 31)], [day(2026, 1, 3)], ["Jan"], [1], [100], [1, 5], [day(2026, 1, 31)], [day(2026, 1, 30)], [day(2026, 1, 2)], [1]])
    return wb

wb = series()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/series.xlsx")

def fills(sheet, seeds, to=14):
    return [f'autofill range "{letter(i)}2:{letter(i)}{1 + len(s)}" of worksheet "{sheet}" of wb destination range "{letter(i)}2:{letter(i)}{to}" of worksheet "{sheet}" of wb' for i, s in enumerate(seeds, 1)]
CELLS = ("only", "formats")
def series_case(name, about, sheet, questions):
    case(name, about, "series", questions, (f"only {sheet}", "formats"))
for n, about in (("numbers", "Numbers, dates and times"), ("words", "Names of months and weekdays"), ("numbered", "Texts with a number"), ("quarters", "Quarters"), ("others", "Texts, booleans, formulas, gaps and mixtures")):
    series_case(f"series-{n}", f"{about}, dragged down as a person drags the fill handle: a question a column, from the cells it starts with.", n, fills(n, FILLED[n]))
series_case("series-right", "The same to the right: a question a row.", "right", [f'autofill range "B{i}:{letter(1 + n)}{i}" of worksheet "right" of wb destination range "B{i}:H{i}" of worksheet "right" of wb' for i, n in enumerate([len(s) for s in SEEDS[:12] + WORDS[:4] + NUMBERED[:3] + QUARTERS[:2] + [["f"]]], 1)])
series_case("series-back", "Dragged up: the series runs backwards.", "back", [f'autofill range "{letter(i)}10:{letter(i)}{9 + n}" of worksheet "back" of wb destination range "{letter(i)}2:{letter(i)}{9 + n}" of worksheet "back" of wb' for i, n in enumerate([1, 2, 2, 1, 2, 1, 2, 1, 1, 1, 1], 1)])
for i, t in enumerate(OF_TYPE):
    s = f"type{i:02d}"
    series_case(f"series-type-{t.replace('fill ', '').replace(' ', '-')}", f"The fill handle's menu, {t}: 5; 5, 7; 31 January; two month ends; Jan; Item 1; a text; a Friday; 29 February; 2, 4, 8.", s,
                [f'autofill range "{letter(k)}2:{letter(k)}{1 + n}" of worksheet "{s}" of wb destination range "{letter(k)}2:{letter(k)}12" of worksheet "{s}" of wb type {t}' for k, n in enumerate([1, 2, 1, 2, 1, 1, 1, 1, 1, 3], 1)])
def steps(col, rest, to=14):
    return f'data series range "{col}2:{col}{to}" of worksheet "steps" of wb rowcol by columns {rest}'
LINEAR, DATES = "data series type data series linear", "data series type chronological series date series date "
def stepped(q, *how):
    col, first = re.search(r'range "([A-Z]+)(\d+):', q).groups()
    sheet = re.search(r'worksheet "([^"]+)"', q)[1]
    return {"ask": q, "sheets": [["fill", "BOOK", f"{sheet}!{col}{first}", *how]] if how else []}
ALL = ("--count", "13")
HOW = {"A": ("--step", "5", "--count", "13"), "B": ("--step", "5", "--until", "23"), "C": ("--step", "-3", "--until", "0"), "E": ("--step", "month", *("--count", "13")), "F": ("--step", "quarter", "--count", "13"),
    "G": ("--step", "weekday", "--count", "13"), "H": ("--step", "year", "--count", "13"), "I": ("--step", "week", "--until", "2026-03-19"), "J": ("--step", "2 weekdays", "--count", "13"), "K": ALL, "L": ALL, "N": ("--step", "1", "--count", "13"), "O": ("--step", "month", "--until", "2026-06-27"),
    "P": ("--step", "month", "--count", "13"), "Q": ("--step", "-1 weekday", "--count", "13"), "R": ("--step", "10", "--count", "4")}
series_case("series-steps", "Fill > Series, with a step and an end.", "steps", [stepped(q, *HOW.get(q[19], ())) for q in [steps("A", LINEAR + " increment 5"), steps("B", LINEAR + " increment 5 stop 23"), steps("C", LINEAR + " increment -3 stop 0"), steps("D", "data series type growth series increment 2 stop 100"),
    steps("E", DATES + "month increment 1"), steps("F", DATES + "month increment 3"), steps("G", DATES + "weekday increment 1"), steps("H", DATES + "year increment 1"), steps("I", DATES + "day increment 7 stop 46100"), steps("J", DATES + "weekday increment 2"),
    steps("K", "data series type autofill series"), steps("L", LINEAR + " increment 0"), steps("M", LINEAR + " increment 5 stop 50"), steps("N", LINEAR), steps("O", DATES + "month increment 1 stop 46200"), steps("P", DATES + "month increment 1"), steps("Q", DATES + "weekday increment -1"), steps("R", LINEAR + " increment 10 stop 1000", 5)]])

# Filling over what else a sheet holds: a table's edge, rows a filter or a person
# hid, merged cells, and all a cell carries besides its value.
def carried():
    from openpyxl.comments import Comment
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    wb = Workbook(); wb.remove(wb.active)
    ws = wb.create_sheet("Carried")
    ws["A2"], ws["A3"], ws["B2"], ws["C2"], ws["C3"] = "Item 1", "Item 2", 5, day(2026, 1, 31), day(2026, 2, 28)
    ws["A2"].comment = Comment("first", "sheets"); ws["B2"].hyperlink = "https://example.com/"
    ws["A2"].border, ws["A3"].border = Border(left=Side("thin")), Border(right=Side("medium"))
    ws["A2"].font, ws["A3"].fill = Font(bold=True), PatternFill("solid", fgColor="FFFF00")
    ws["C2"].number_format, ws["C3"].number_format = "yyyy-mm-dd", "d mmm"
    dv = DataValidation(type="whole", operator="greaterThan", formula1="1"); dv.add("B2"); ws.add_data_validation(dv)
    ws.conditional_formatting.add("B2", FormulaRule(formula=["B2>3"], fill=PatternFill(bgColor="FFC7CE", fill_type="solid")))
    ws["D2"], ws["D3"] = "=B2*2", "=SUM($B$2:B3)"
    ws["A6"], ws["B6"] = "in the way", 99
    ws["B6"].number_format = "0.00"
    ws["F2"] = 1; ws.merge_cells("F4:G4")
    return wb

wb = carried()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/carried.xlsx")

def drag(sheet, seed, to, kind=""):
    return f'autofill range "{seed}" of worksheet "{sheet}" of wb destination range "{to}" of worksheet "{sheet}" of wb' + (f" type {kind}" if kind else "")
case("series-carried", "What goes along with a dragged cell: its look, note, link, validation and rule; over cells that hold something, and over merged ones.", "carried",
     [drag("Carried", "A2:A3", "A2:A8"), drag("Carried", "B2", "B2:B8"), drag("Carried", "C2:C3", "C2:C8"), drag("Carried", "D2:D3", "D2:D8"), drag("Carried", "F2", "F2:F8")], ("only Carried", "formats", "looks", "linked"))
case("series-table", "Dragged past a table's last row, past its last column, and within it.", E,
     [drag("T01", "C8:C9", "C8:C12"), drag("T02", "D1", "D1:E1"), drag("T03", "C2:C3", "C2:C9"), drag("Totals", "C8:C9", "C8:C13"), drag("T04", "A9:D9", "A9:D11"), drag("T05", "D2:D9", "D2:E9")], ("tables", "formats"))
case("series-hidden", "Dragged over rows a filter hides, and rows hidden by hand.", E,
     [P("P01"), drag("P01", "C2", "C2:C9"), P("P02"), drag("P02", "D2", "D2:D9"), P("P03"), drag("P03", "A2", "A2:A9"), drag("ByHand", "D2", "D2:D9"), P("P04"), f'set value of {R("P04", "E2")} to "Item 1"', drag("P04", "E2", "E2:E9"), T("T01", 2, 'criteria1 "=Open"'), drag("T01", "D2", "D2:D9")], ("filters", "formats"))

# Blocks: what stands beside a series decides whether one number counts on.
BLOCKS = [([[1, 2]], 0), ([[1, "Jan"]], 0), ([[5, "text"]], 0), ([[5, "=A2"]], 0), ([[5, day(2026, 1, 31)]], 0), ([[5, None, 7]], 0), ([[5, True]], 0), ([["a", 5, "b", "Item 1"]], 0), ([[1, 5], [2, None]], 0), ([[1, 5], [2, 5]], 0), ([["x", 5], ["y", 6]], 0), ([[day(2026, 1, 31), day(2026, 2, 28)]], 0),
          ([[1], [2]], 1), ([[day(2026, 1, 31)], [day(2026, 2, 28)]], 1), ([["Jan"], ["Feb"]], 1), ([["Item 1"], ["x"]], 1), ([[5], [day(2026, 1, 31)]], 1), ([["Head"], [5]], 1), ([["Head"], [day(2026, 1, 31)]], 1), ([["Head"], ["Jan"]], 1), ([[1, 2], [5, 7]], 1), ([[1, 2], ["x", "y"]], 1), ([["Q1"], [5], ["=B3*2"]], 1), ([[0.1, "Mon"]], 0),
          ([["09:00"], [5]], 1), ([[day(2026, 1, 1)], [day(2026, 1, 2)], [day(2026, 1, 3)]], 1), ([["Jan", "=A2&1"]], 0), ([[1, 1]], 0), ([[100, "=A2*2"]], 0)]

def blocks():
    wb = Workbook(); wb.remove(wb.active)
    for i, (rows, _) in enumerate(BLOCKS, 1):
        seeded(wb.create_sheet(f"B{i:02d}"), [[r[c] for r in rows] for c in range(len(rows[0]))])
    return wb

wb = blocks()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/blocks.xlsx")

def block(i, rows, right):
    a, b = f"A2:{letter(len(rows[0]))}{1 + len(rows)}", f"A2:{letter(len(rows[0]) + (4 if right else 0))}{1 + len(rows) + (0 if right else 4)}"
    return drag(f"B{i:02d}", a, b)
case("series-blocks", "Several columns dragged down at once, and several rows to the right: what one number does beside others.", "blocks", [block(i, *b) for i, b in enumerate(BLOCKS, 1)], ("formats",))

KINDS = [([["Item 1", "Item 5"]], 0), ([["Item 1", "Thing 1"]], 0), ([["Q1", "Q3"]], 0), ([["Jan", "Mon"]], 0), ([["Jan", "Mar"]], 0), ([["Jan", "Item 1"]], 0), ([[dt.time(9, 0), dt.time(10, 0)]], 0), ([[dt.time(9, 0), day(2026, 1, 1)]], 0), ([[dt.time(9, 0), 5]], 0),
         ([[day(2026, 1, 31), None]], 0), ([["Jan", None]], 0), ([["Item 1", None]], 0), ([[day(2026, 1, 1), at(2026, 1, 1, 9, 0)]], 0), ([[day(2026, 1, 31), True]], 0), ([[5, None], [None, "x"]], 0), ([["1st", "2nd"]], 0), ([["Jan", "x"]], 0), ([[day(2026, 1, 31), "=A2"]], 0), ([[5, 5, "=A2+B2"]], 0), ([["Jan", "January"]], 0), ([[day(2026, 1, 1), 5], [day(2026, 2, 1), None]], 0), ([[5, "Jan"], [None, "Feb"]], 0)]

def kinds():
    wb = Workbook(); wb.remove(wb.active)
    for i, (rows, _) in enumerate(KINDS, 1):
        seeded(wb.create_sheet(f"B{i:02d}"), [[r[c] for r in rows] for c in range(len(rows[0]))])
    return wb

wb = kinds()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/kinds.xlsx")
case("series-kinds", "Columns dragged down at once whose cells are of one kind, and of two: which are copied.", "kinds", [block(i, *b) for i, b in enumerate(KINDS, 1)], ("formats",))

# What is left to know before a condition may be judged: cells that hold spaces
# alone, formats that pad, booleans among numbers, equal beside a comparison.
ACCOUNT = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'
ODD = {"Text": ["  ", "\u00a0", "~x", "a~b", "line\nbreak", "x\u00a0y", "Straße", "STRASSE", "É", "e", "co-op", "coop", "\tx", "x  y", "a*b"],
       "Money": [(10, ACCOUNT), (0, ACCOUNT), (-3, ACCOUNT), ("n/a", ACCOUNT), (10, "#,##0.00"), (100, "#,##0.00"), (200, "#,##0.00"), (1000, '#,##0 "kr"'), (10, "[Red]0"), (12.5, "0.0 "), (10, "@"), (0.5, "h:mm"), (1, "[h]:mm"), (3, "General;;"), (5, "\\~0")],
       "Flags": [True, 5, 7, False, None, 3, "x", 9, True, 1, None, 2, 4, 6, 8],
       "Days": [(46053, "General"), (46053, "0"), (46053, "yyyy-mm-dd"), (46053.5, "h:mm"), (46053, "mmm"), (31, "yyyy-mm-dd"), (0.5, "hh:mm"), (46084, "d mmm yyyy"), (60, "yyyy-mm-dd"), (46053, "[$-F800]dddd, mmmm dd, yyyy"), (46053, '"wk" 0'), (46053, "dddd"), (46400, "mm-dd-yy"), (46100, "yyyy"), (46143, "yyyy-mm-dd")],
       "Digits": [1 / 3, 1234567890123, 123456789012345680, 0.00001234, 0.1 + 0.2, 1e-12, 100000000000, 99999999999, 1.23456789012, -1 / 3, 12345.678901234, 1e15, 0.0001, 2 / 3, 1e21]}

def odd():
    wb = Workbook(); wb.remove(wb.active)
    for i in range(1, 21):
        ws = wb.create_sheet(f"S{i:02d}")
        for c, (h, vals) in enumerate(ODD.items(), 1):
            ws.cell(1, c).value = h
            for r, v in enumerate(vals, 2):
                v, f = v if isinstance(v, tuple) else (v, None)
                if v is not None:
                    ws.cell(r, c).value = v
                if f:
                    ws.cell(r, c).number_format = f
            ws.column_dimensions[letter(c)].width = 22
    return wb

wb = odd()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/odd.xlsx")
RANGE["odd"] = "A1:E16"
def lone(field, *rests):
    return [(field, r) for r in rests]
def cases_of(name, about, asks):
    case(name, about, "odd", [(f"S{i:02d}", f, r) for i, (f, r) in enumerate(asks, 1)])
cases_of("filter-odd-text", "Texts of spaces, tildes, accents and hyphens, and money under formats that pad.", lone(1, 'criteria1 "="', 'criteria1 "<>"', 'criteria1 "=~x"', values(["~x", "zz"])[0], 'criteria1 "=a~~b"', 'criteria1 "=x y"', 'criteria1 "=strasse"', 'criteria1 "=e"', 'criteria1 ">coop"', 'criteria1 "=*~~*"')
    + lone(2, 'criteria1 "=10.00"', 'criteria1 "= 10.00 "', 'criteria1 "=-"', 'criteria1 "="', two("=10", "or", ">100"), two("=10.00", "or", ">100"), 'criteria1 "=1,000 kr"', 'criteria1 "=10"', 'criteria1 "=12.5"', 'criteria1 "=n/a"'))
cases_of("filter-odd-days", "Booleans among numbers, and dates under formats that show less than a day.", lone(3, top(2), top(2, "bottom 10 items"), dynamic("above average"), 'criteria1 "<5"', 'criteria1 "<>x"')
    + lone(4, 'operator filter by value criteria2 {1, "1/31/2026"}', dynamic("all dates in january"), 'operator filter by value criteria2 {0, "1/1/1900"}', dynamic("all dates in quarter1"), 'criteria1 "=1/31/26"', 'criteria1 "=1/14/27"', 'operator filter by value criteria2 {0, "1/1/2026"}', 'criteria1 "=Jan"', 'criteria1 "=Saturday"')
    + lone(5, 'criteria1 "=0.333333333"', 'criteria1 "=1.23457E+12"', 'criteria1 "=1.234E-05"', 'criteria1 "=1234567890123"', 'criteria1 "=1.23456789"', 'criteria1 "=0.3"'))

# What the first answers on series left open.
D = lambda f, *days: [(day(*d) if len(d) == 3 else at(*d), f) for d in days]
MORE = [D("mmm yyyy", (2026, 1, 1)), D("mmm-yy", (2026, 1, 31)), D("yyyy", (2026, 1, 1)), D("mmmm", (2026, 1, 1)), D("d mmm", (2026, 1, 1)), D("ddd", (2026, 1, 2)), D("h:mm", (2026, 1, 1, 9, 0)), D("mmm yyyy", (2026, 1, 1), (2026, 3, 1)), D("m/yyyy", (2026, 1, 15)), D("yyyy-mm", (2026, 1, 1)),
        D(ISO, (2026, 4, 30), (2026, 6, 30)), D(ISO, (2025, 2, 28), (2026, 2, 28)), D(ISO, (2026, 4, 30), (2026, 5, 30)), D(ISO, (2026, 1, 1), (2026, 2, 1), (2026, 4, 1)), D(ISO, (2026, 1, 1), (2026, 1, 2), (2026, 1, 5)), D(ISO, (2026, 6, 30), (2026, 9, 30)), D(ISO, (2026, 1, 31), (2026, 2, 28), (2026, 3, 31)), D(ISO, (2026, 1, 29), (2026, 2, 28)),
        ["1 of 5"], ["3 Item 4"], ["2026 Week 1"], ["1item"], ["1. item"], ["1-item"], ["1/2 cup"], ["5%"], ["1Q2026"], ["1st Qtr"], ["1st Q"], ["1st half"], ["Item 1", "Item 2", "Item 4"], ["Item 1", "Item 2", "Item 3"], ["Jan", "May"], ["Jan "], ["Q1 "], ["Q1 2026", "Q2 2026"], ["Q1", "Item 1"], ["Item 01", "Item 3"], ["1st", "3rd"], ["Q3", "Q4", "Q5"], ["Item 12345678901234567890"],
        [(0.1, "0%")], [(5, "0.00"), (10, "0")], ["Week 1", "Week 2"], ["Jan 1"], ["1 Jan"], ["FY2026"], ["2026"], ["H1 2026"], ["Q1/2026"], ["Q1 FY26"], ["week 1", "Week 2"]]

def more():
    wb = Workbook(); wb.remove(wb.active)
    ws = wb.create_sheet("more")
    for i, vals in enumerate(MORE, 1):
        for k, v in enumerate(vals):
            v, f = v if isinstance(v, tuple) else (v, None)
            x = ws.cell(2 + k, i); x.value = v
            if f:
                x.number_format = f
            if isinstance(v, str):
                x.data_type = "s"
    return wb

wb = more()
wb.properties.creator = "sheets"
wb.properties.created = wb.properties.modified = at(2026, 12, 24)
wb.save(f"{folder}/books/more.xlsx")
case("series-more", "Dates whose format shows no day, month ends short of 31, texts that start with a number, and other corners.", "more", fills("more", MORE), ("only more", "formats"))
case("series-more-weekdays", "The same dates by month and by year, from one: 28 February goes on as the 28th.", "series", [stepped(q, *how) for q, how in zip([f'data series range "O3:O8" of worksheet "numbers" of wb rowcol by columns {DATES}month increment 1', f'data series range "R2:R8" of worksheet "numbers" of wb rowcol by columns {DATES}month increment 1', f'data series range "U2:U8" of worksheet "numbers" of wb rowcol by columns {DATES}month increment 1', f'data series range "W2:W8" of worksheet "numbers" of wb rowcol by columns {LINEAR} increment 1'], [("--step", "month", "--count", "6")] + [("--step", "month", "--count", "7")] * 2 + [("--step", "1", "--count", "7")])], ("only numbers", "formats"))
# The menu's months from the short ends of months.
SHORT = {"C": 46081, "D": 46142, "H": 46052, "I": 46051}
series_case("series-short-months", "The fill handle's menu, fill months, one date each: 28 February, 30 April, 30 January, 29 January 2026.", "type05",
            [f'set value of range "{c}2" of worksheet "type05" of wb to {v}' for c, v in SHORT.items()] + [f'autofill range "{c}2:{c}2" of worksheet "type05" of wb destination range "{c}2:{c}14" of worksheet "type05" of wb type fill months' for c in SHORT])

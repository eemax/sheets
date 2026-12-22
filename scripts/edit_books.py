#!/usr/bin/env python3
"""The workbooks the edits about tables and groups start from
(internal/cli/testdata/excel-edits/books; the cases beside it name them).

    uv run --with openpyxl python scripts/edit_books.py DIR

A case holds the sum of what its workbook holds: a workbook changed has every
case on it asked of Excel again (scripts/oracle.sh record-edits).
"""
import datetime as d
import pathlib
import sys

from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.worksheet.table import Table, TableFormula, TableStyleInfo

out = pathlib.Path(sys.argv[1])


def rows(ws, at, lines):
    for r, line in enumerate(lines, at):
        for c, v in enumerate(line, 1):
            ws.cell(r, c, v)


def bare():
    """Ranges to make tables of, and what stands around them."""
    wb = Workbook()
    s = wb.active
    s.title = "Data"
    rows(s, 1, [["Item", "Units", "Price", "When", "Net"]] + [[n, u, p, d.date(2026, 1, k + 2), "=B%d*C%d" % (k + 2, k + 2)] for k, (n, u, p) in enumerate([("a", 3, 1.5), ("b", 1, 2.5), ("c", 2, 3.5), ("d", 5, 4.5)])])
    for c in range(1, 6):
        s.cell(1, c).font = Font(bold=True)
    for r in range(2, 6):
        s.cell(r, 4).number_format = "ddd d mmm"
    # Headers of every sort: text, none, one said before, a number, a date, a formula.
    for c, v in zip("GHIJKL", ["A", None, "a", 2026, d.date(2026, 3, 1), "=1+1"]):
        s[c + "1"] = v
        s[c + "2"], s[c + "3"] = 2, 3
    s["K1"].number_format = "dd/mm/yyyy"
    for r in (1, 2, 3):
        s["N%d" % r] = r
    # Below the first range, one row on: cells in its columns and beyond them.
    s["B7"], s["G7"], s["A8"] = "below", "beside", "=B5"
    # Text last, dates last, blanks among numbers last.
    rows(wb.create_sheet("Kinds"), 1, [["T", "N", "D"], ["x", 1, d.date(2026, 1, 2)], ["y", 2, d.date(2026, 1, 3)], ["z", None, None]])
    o = wb.create_sheet("Other")
    o["A1"], o["A2"], o["A3"] = "=SUM(Data!B2:B5)", "=Data!B7", "=Data!G7"
    m = wb.create_sheet("Merged")
    rows(m, 1, [["a", "b", "c"], [1, 2, 3], [4, 5, 6], [7, 8, 9]])
    m.merge_cells("B2:C3")
    f = wb.create_sheet("Filtered")
    rows(f, 1, [["a", "b", "c"], [1, 2, 3], [4, 5, 6]])
    f.auto_filter.ref = "A1:C3"
    return wb


def table(ws, name, ref, heads, calc=None, totals=None):
    t = Table(displayName=name, ref=ref)
    if totals:
        t.totalsRowCount = 1
    t._initialise_columns()
    for c, h in zip(t.tableColumns, heads):
        c.name = h
    if calc:
        t.tableColumns[-1].calculatedColumnFormula = TableFormula(attr_text=calc)
    if totals:
        t.tableColumns[0].totalsRowLabel = "Total"
        t.tableColumns[1].totalsRowFunction = "sum"
        a, b = ref.split(":")
        t.autoFilter.ref = a + ":" + b[0] + str(int(b[1:]) - 1)
    t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
    ws.add_table(t)


HEADS = ["Item", "Units", "Price", "Net"]


def tables():
    """Tables, and formulas that read them."""
    wb = Workbook()
    s = wb.active
    s.title = "T"
    calc = "Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]"
    rows(s, 1, [HEADS, ["a", 3, 1.5, "=" + calc], ["b", 1, 2.5, "=" + calc], ["c", 2, 3.5, "=" + calc]])
    table(s, "Sales", "A1:D4", HEADS, calc)
    s["F2"], s["F3"], s["F4"], s["F5"] = "=SUM(Sales[Units])", "=Sales[[#This Row],[Units]]*2", "=SUM(Sales[[Units]:[Price]])", "=ROWS(Sales[#All])"
    s["F6"], s["F7"], s["A7"], s["F8"] = "=SUM(T!B2:B4)", "=COLUMNS(Sales[])+COLUMNS(Sales[#Headers])", "below", "=SUM(B2:B4)"
    u = wb.create_sheet("U")
    tax = "Cost[[#This Row],[Units]]*2"
    rows(u, 1, [["Item", "Units", "Tax"], ["a", 3, "=" + tax], ["b", 1, "=" + tax], ["Total", "=SUBTOTAL(109,Cost[Units])", None]])
    table(u, "Cost", "A1:C4", ["Item", "Units", "Tax"], tax, totals=True)
    u["E1"], u["E2"], u["A6"], u["E6"] = "=Cost[[#Totals],[Units]]", "=SUM(Cost[Units])", "below", "beside"
    o = wb.create_sheet("Other")
    o["A1"], o["A2"] = "=SUM(Sales[Units])", "=SUM(Cost[Tax])"
    return wb


def groups():
    """Rows and columns to group, with sums and a sheet with an outline."""
    wb = Workbook()
    g = wb.active
    g.title = "G"
    for r in range(1, 21):
        rows(g, r, [["r%d" % r, r, r * 2, r * 3, r * 4, r * 5]])
    g["H1"] = "=SUM(B3:B8)"
    return wb


for name, make in (("bare", bare), ("tables", tables), ("groups", groups)):
    make().save(out / (name + ".xlsx"))

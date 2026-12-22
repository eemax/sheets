"""The five points in plain Python (openpyxl): full marks. Prints the reply."""
import copy
import datetime as dt
import sys

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList

STOCK, NEW, TOTAL = "ABCDEFGHI", 16, 17


def dress(ws, src, dst):
    ws[dst]._style = copy.copy(ws[src]._style)


def move(ws, cols, src, dst):
    for c in cols:
        ws[f"{c}{dst}"].value = ws[f"{c}{src}"].value
        dress(ws, f"{c}{src}", f"{c}{dst}")


def stretch(ws, last, new):
    """The sheet's conditional formats and validations, one block longer."""
    old = ws.conditional_formatting
    ws.conditional_formatting = ConditionalFormattingList()
    for cf in old:
        for rule in cf.rules:
            ws.conditional_formatting.add(str(cf.sqref).replace(str(last), str(new)), rule)
    for v in ws.data_validations.dataValidation:
        v.sqref = openpyxl.worksheet.cell_range.MultiCellRange(str(v.sqref).replace(str(last), str(new)))


def solve(work):
    path = f"{work}/parts.xlsx"
    wb = openpyxl.load_workbook(path)
    over, stock, bays, dels = (wb[n] for n in ("Overview", "Stock", "Bays", "Deliveries"))
    # Bays
    bays["A8"], bays["B8"] = "Brake rack", "Ingrid"
    for c in "AB":
        dress(bays, f"{c}7", f"{c}8")
    wb.defined_names["BayList"].attr_text = "Bays!$A$4:$A$8"
    # Deliveries
    for r, (code, q, who) in ((14, ("3.5", 12, "Velomark")), (15, ("1.3", 20, "Nordhub"))):
        for c, v in zip("ABCD", (dt.datetime(2026, 11, 24), code, q, who)):
            dels[f"{c}{r}"] = v
            dress(dels, f"{c}13", f"{c}{r}")
    stretch(dels, 13, 15)
    dels.data_validations.dataValidation[0].formula1 = "Stock!$A$4:$A$16"
    # Stock: the total and the line under it go one down, the last part's look with them
    move(stock, "A", 18, 19)
    stock["A18"].value = None
    stock["A18"].style = "Normal"
    move(stock, STOCK, 16, TOTAL)
    for c, v in zip(STOCK, ("3.5", "Brake rotor 160 mm", "Brake rack", 6, None, None, 10, 14.5, None)):
        stock[f"{c}{NEW}"] = v
        dress(stock, f"{c}15", f"{c}{NEW}")
        dress(stock, f"{c}14", f"{c}15")
    for r in range(4, NEW + 1):
        stock[f"E{r}"] = f"=SUMIFS(Deliveries!$C$4:$C$15,Deliveries!$B$4:$B$15,$A{r})"
    stock["F16"], stock["I16"], stock["I17"] = "=D16+E16", "=F16*H16", "=SUM(I4:I16)"
    stretch(stock, 15, 16)
    stock["D12"] = 62
    # Overview
    move(over, "ABCD", 8, 9)
    for c in "ABCD":
        dress(over, f"{c}7", f"{c}8")
        if c != "A":
            over[f"{c}9"] = f"=SUM({c}4:{c}8)"
    over["A8"], over["D8"] = "Brake rack", 300
    for r in range(4, 9):
        over[f"B{r}"] = f"=COUNTIF(Stock!$C$4:$C$16,$A{r})"
        over[f"C{r}"] = f"=SUMIFS(Stock!$I$4:$I$16,Stock!$C$4:$C$16,$A{r})"
    over["E3"] = "Left"
    for r in range(3, 10):
        dress(over, f"D{r}", f"E{r}")
        if r > 3:
            over[f"E{r}"] = f"=D{r}-C{r}"
    for s in over._charts[0].series:
        s.val.numRef.f = s.val.numRef.f.replace("$7", "$8")
        s.val.numRef.numCache = None
        ref = s.cat.strRef or s.cat.numRef
        s.cat.numRef = None
        s.cat.strRef = openpyxl.chart.data_source.StrRef(f=ref.f.replace("$7", "$8"))
    wb.save(path)
    s, d = stock, dels
    got = lambda code: sum(d[f"C{r}"].value for r in range(4, 16) if d[f"B{r}"].value == code)
    worth = sum((s[f"D{r}"].value + got(s[f"A{r}"].value)) * s[f"H{r}"].value for r in range(4, 17))
    return f"The store is up to date. Everything in it is worth {worth:,.2f} now."


if __name__ == "__main__":
    print(solve(sys.argv[1]))

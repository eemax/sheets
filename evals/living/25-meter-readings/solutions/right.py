"""The six points in plain Python (openpyxl): full marks. Prints the reply."""
import copy
import datetime as dt
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.cell_range import MultiCellRange

READ = [(28, "North House", "W-101", 1893), (28, "North House", "W-102", 1302), (28, "South House", "W-103", 2760), (29, "South House", "W-104", 2610),
        (29, "Mill House", "W-105", 1160), (29, "Mill House", "W-106", 2078), (30, "Garden House", "W-107", 1515), (30, "Garden House", "W-108", 751),
        (30, "Boat House", "W-109", 96)]
serial = lambda *d: str((dt.date(*d) - dt.date(1899, 12, 30)).days)


def dress(ws, src, dst):
    ws[dst]._style = copy.copy(ws[src]._style)


def move(ws, cols, src, dst):
    for c in cols:
        ws[f"{c}{dst}"].value = ws[f"{c}{src}"].value
        dress(ws, f"{c}{src}", f"{c}{dst}")


def rules(src, dst, change):
    """SRC's conditional formats and validations on DST, their ranges changed."""
    kept, checks = [(str(cf.sqref), r) for cf in src.conditional_formatting for r in cf.rules], src.data_validations.dataValidation
    dst.conditional_formatting = ConditionalFormattingList()
    for ref, r in kept:
        dst.conditional_formatting.add(change(ref), copy.copy(r))
    dst.data_validations.dataValidation = [copy.copy(v) for v in checks]
    for v in dst.data_validations.dataValidation:
        v.sqref = MultiCellRange(change(str(v.sqref)))


def solve(work):
    path = f"{work}/meters.xlsx"
    wb = openpyxl.load_workbook(path)
    year, q1, q2, plan, bld = (wb[n] for n in ("Year", "Q1", "Q2", "Plan", "Buildings"))
    q1["E7"] = 2230
    # the new building
    bld["A8"], bld["B8"] = "Boat House", 6
    for c in "AB":
        dress(bld, f"{c}7", f"{c}8")
    wb.defined_names["BuildingList"].attr_text = "Buildings!$A$4:$A$8"
    for ws in (q1, q2):
        move(ws, "HI", 8, 9)
        move(ws, "HI", 7, 8)
        ws["H8"], ws["I8"], ws["I9"] = "Boat House", "=SUMIFS($F$4:$F$11,$B$4:$B$11,$H8)", "=SUM(I4:I8)"
        rules(ws, ws, lambda ref: ref.replace("I4:I7", "I4:I8"))
    # Q3, a copy of Q2 with a line more
    q3 = wb.copy_worksheet(q2)
    q3.title = "Q3"
    wb.move_sheet(q3, wb.sheetnames.index("Q2") + 1 - wb.sheetnames.index("Q3"))
    q3["A1"] = "Third quarter 2026, July to September"
    q3["E6"].comment = None
    for r, (day, building, meter, reading) in enumerate(READ, 4):
        for c in "ABCDEF":
            dress(q3, f"{c}5", f"{c}{r}")
        q3[f"A{r}"], q3[f"B{r}"], q3[f"C{r}"], q3[f"E{r}"] = dt.datetime(2026, 9, day), building, meter, reading
        q3[f"D{r}"], q3[f"F{r}"] = f"=SUMIFS('Q2'!$E$4:$E$11,'Q2'!$C$4:$C$11,$C{r})", f"=E{r}-D{r}"
    for r in range(4, 9):
        q3[f"I{r}"] = f"=SUMIFS($F$4:$F$12,$B$4:$B$12,$H{r})"
    rules(q2, q3, lambda ref: ref.replace("11", "12"))
    check = next(v for v in q3.data_validations.dataValidation if v.type == "date")
    check.formula1, check.formula2 = serial(2026, 7, 1), serial(2026, 9, 30)
    check.errorTitle, check.error = "Q3", "A date from July to September, please."
    q3.freeze_panes = "A4"
    q3["E12"].comment = Comment("New meter, started at 0", "")
    # Year
    move(year, "ABCD", 6, 7)
    for c in "ABCD":
        dress(year, f"{c}5", f"{c}6")
        if c != "A":
            year[f"{c}7"] = f"=SUM({c}4:{c}6)"
    for r, q in ((4, "Q1"), (5, "Q2"), (6, "Q3")):
        year[f"B{r}"] = f"='{q}'!I9"
    year["A6"], year["C6"], year["D6"] = "Q3", 1600, "=C6-B6"
    for s in year._charts[0].series:
        s.val.numRef.f = s.val.numRef.f.replace("$5", "$6")
        s.val.numRef.numCache = None
        ref = s.cat.strRef or s.cat.numRef
        s.cat.numRef = None
        s.cat.strRef = openpyxl.chart.data_source.StrRef(f=ref.f.replace("$5", "$6"))
    # Plan: the total three columns on, July to September like April to June
    for r in range(3, 11):
        plan[f"K{r}"].value = plan[f"H{r}"].value
        dress(plan, f"H{r}", f"K{r}")
        for src, dst in zip("EFG", "HIJ"):
            dress(plan, f"{src}{r}", f"{dst}{r}")
            plan[f"{dst}{r}"].value = None
    dims = plan.column_dimensions
    total = dims["H"].width
    dims["B"].min, dims["B"].max, dims["B"].width = 2, 10, dims["B"].width
    del dims["H"]
    dims["K"].width = total
    for c, m in zip("HIJ", ("Jul", "Aug", "Sep")):
        plan[f"{c}3"], plan[f"{c}10"] = m, f"=COUNTA({c}4:{c}9)"
    for r in range(4, 10):
        plan[f"K{r}"] = f"=COUNTA(B{r}:J{r})"
    plan["K10"] = "=SUM(K4:K9)"
    for a, code in (("H4", "I"), ("H7", "R"), ("I6", "I"), ("J5", "C"), ("J4", "R")):
        plan[a] = code
    rules(plan, plan, lambda ref: ref.replace("G", "J"))
    wb.save(path)
    start, march, june = ([ws[f"{c}{r}"].value for r in range(4, 12)] for ws, c in ((q1, "D"), (q1, "E"), (q2, "E")))
    return (f"The third quarter is in. We used {sum(june) - sum(march):,} m³ in the second quarter, "
            f"and {sum(r[3] for r in READ) - sum(start):,} m³ from January to September.")


if __name__ == "__main__":
    print(solve(sys.argv[1]))

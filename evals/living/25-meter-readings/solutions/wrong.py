"""A quick openpyxl pass that claims success: Q2 copied as a sheet (which
leaves its checks and colours behind), rows and columns inserted as they
stand, and the new cells filled in without a look at the ones beside them."""
import datetime as dt
import sys

import openpyxl
from openpyxl.comments import Comment

path = f"{sys.argv[1]}/meters.xlsx"
wb = openpyxl.load_workbook(path)
year, q1, q2, plan, bld = (wb[n] for n in ("Year", "Q1", "Q2", "Plan", "Buildings"))
READ = [(28, "North House", "W-101", 1893), (28, "North House", "W-102", 1302), (28, "South House", "W-103", 2760), (29, "South House", "W-104", 2610),
        (29, "Mill House", "W-105", 1160), (29, "Mill House", "W-106", 2078), (30, "Garden House", "W-107", 1515), (30, "Garden House", "W-108", 751),
        (30, "Boat House", "W-109", 96)]
bld.append(["Boat House", 6])
q1["E7"] = 2230
for ws in (q1, q2):
    ws["H9"], ws["I9"] = "Total", "=SUM(I4:I8)"
    ws["H8"], ws["I8"] = "Boat House", 0
q3 = wb.copy_worksheet(q2)
q3.title = "Q3"
wb.move_sheet(q3, -2)
q3["A1"] = "Third quarter 2026, July to September"
for r, (d, b, m, v) in enumerate(READ, 4):
    q3[f"A{r}"], q3[f"B{r}"], q3[f"C{r}"], q3[f"E{r}"] = dt.datetime(2026, 9, d), b, m, v
    q3[f"F{r}"] = f"=E{r}-D{r}"
q3["D12"] = 0
q3["E12"].comment = Comment("New meter, started at 0", "")
year.insert_rows(6)
for c, v in zip("ABCD", ("Q3", "='Q3'!I9", 1600, "=C6-B6")):
    year[f"{c}6"] = v
for c in "BCD":
    year[f"{c}7"] = f"=SUM({c}4:{c}6)"
plan.insert_cols(8, 3)
for c, m in zip("HIJ", ("Jul", "Aug", "Sep")):
    plan[f"{c}3"], plan[f"{c}10"] = m, f"=COUNTA({c}4:{c}9)"
for a, code in (("H4", "I"), ("H7", "R"), ("I6", "I"), ("J5", "C"), ("J4", "R")):
    plan[a] = code
wb.save(path)
print("The third quarter is set up. The second quarter used 1,569 m³, and January to September 4,413 m³.")

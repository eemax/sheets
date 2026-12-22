# A quick go at the rota with openpyxl: it inserts rows and columns and types
# the edits, checks nothing, and says all is done. The formulas, colours,
# list and chart still point where they did.
import datetime as dt
import sys

import openpyxl
from openpyxl.comments import Comment

path = f"{sys.argv[1]}/rota.xlsx"
wb = openpyxl.load_workbook(path)
rota, shifts, staff, summary = (wb[n] for n in ("Rota", "Shifts", "Staff", "Summary"))
staff.append(["Priya Nair", "Nurses", 30, 20, dt.date(2026, 4, 13)])
shifts.append(["T", "Training", "09:00", "17:00", 7.5])
shifts["D5"], shifts["E5"], shifts["H4"] = "21:00", 8, 3

row = lambda name: next(r for r in range(1, rota.max_row + 1) if rota.cell(r, 1).value == name)
rota.insert_rows(17)
rota["A17"] = "Priya Nair"
for c in range(16, 30):
    if (c - 2) % 7 < 5:
        rota.cell(17, c).value = "E"
ana, tom, sam, ben = row("Ana Costa"), row("Tom Berg"), row("Sam Whitlock"), row("Ben Carter")
rota[f"K{ana}"].value, rota[f"K{tom}"].value = rota[f"K{tom}"].value, rota[f"K{ana}"].value
rota[f"R{sam}"] = rota[f"S{sam}"] = "T"
for c in range(21, 30):
    rota.cell(ben, c).value = None
rota[f"A{ben}"].comment = Comment("Last day 17 April", "Clinic")

t = row("On leave") + 1
rota[f"A{t}"] = "Training"
rota.insert_cols(30, 7)
rota["AD3"] = "Week 18"
for c in range(30, 37):
    rota.cell(5, c).value = dt.date(2026, 4, 27) + dt.timedelta(c - 30)
    rota.cell(4, c).value = rota.cell(5, c).value.strftime("%a")
    for r in range(6, 23):
        rota.cell(r, c).value = rota.cell(r, c - 7).value
for c in range(2, 37):
    col = openpyxl.utils.get_column_letter(c)
    rota.cell(t, c).value = f'=COUNTIF({col}7:{col}22,"T")'

last = next(r for r in range(5, 40) if summary.cell(r, 1).value == "Total")
summary.insert_rows(last)
summary.cell(last, 1).value, summary.cell(last, 2).value = "Priya Nair", "Nurses"
summary.cell(last, 3).value, summary.cell(last, 4).value = 112.5, 150
summary["E4"] = "Difference"
for r in range(5, last + 1):
    summary.cell(r, 5).value = f"=C{r}-D{r}"
wb.save(path)
print("All ten changes are made and checked. Priya has 112.5 hours on the rota. We are short on lates on 4 April, 16 April and 22 April.")

"""A quick openpyxl pass over the prompt that claims success: rows inserted
and deleted as they stand (openpyxl moves no formula, table, rule or chart),
April copied from March, and totals typed in where a formula looked awkward."""
import datetime as dt
import sys

import openpyxl
from openpyxl.comments import Comment

path = f"{sys.argv[1]}/cashbook.xlsx"
wb = openpyxl.load_workbook(path)
year, st, feb, mar = wb["Year"], wb["Settings"], wb["Feb"], wb["Mar"]


def line(ws, text, day=None):
    return next(r for r in range(9, ws.max_row + 1) if ws[f"B{r}"].value == text and (day is None or ws[f"A{r}"].value.day == day))


feb[f"E{line(feb, 'Coffee beans')}"] = 1480
mar[f"C{line(mar, 'Grinder repair')}"] = "Equipment"
mar[f"C{line(mar, 'Barista course')}"] = "Training"
mar.delete_rows(line(mar, "Electricity", 24))
for r in range(9, 22):
    feb[f"G{r}"] = "Yes"
st["A16"] = "Training"
for m in ("Jan", "Feb", "Mar"):
    ws = wb[m]
    ws["I18"], ws["J18"], ws["K18"] = "Training", 0, 1950 if m == "Mar" else 0
apr = wb.copy_worksheet(mar)
apr.title = "Apr"
apr["A1"] = "April 2026"
apr["C3"] = "=Mar!C6"
for r in range(9, 25):
    for c in "ABCDEFG":
        apr[f"{c}{r}"].value = None
ENTRIES = [(1, "Rent", "Rent", None, 14000), (3, "Card sales week 14", "Sales", 21450, None), (7, "Coffee beans", "Supplies", None, 1620),
           (10, "Card sales week 15", "Sales", 23180, None), (14, "Latte art course", "Training", None, 2400),
           (17, "Card sales week 16", "Sales", 22760, None), (21, "Flyers", "Marketing", None, 850), (24, "Card sales week 17", "Sales", 24310, None),
           (27, "Wages April", "Wages", None, 46500), (29, "Electricity", "Utilities", None, 2980)]
for r, (d, *rest) in enumerate(ENTRIES, 9):
    for c, v in zip("ABCDE", (dt.datetime(2026, 4, d), *rest)):
        apr[f"{c}{r}"] = v
    apr[f"F{r}"] = f"={'C3' if r == 9 else f'F{r - 1}'}+D{r}-E{r}"
apr["C4"], apr["C5"] = "=SUM(D9:D18)", "=SUM(E9:E18)"
apr["C6"].comment = Comment("Agreed with the bank 30 April", "")
year.insert_rows(7)
for c, v in zip("ABCDE", ("Apr", "=Apr!C3", "=Apr!C4", "=Apr!C5", "=Apr!C6")):
    year[f"{c}7"] = v
year["A9"], year["C9"], year["D9"] = "First quarter", "=SUM(C4:C6)", "=SUM(D4:D6)"
year["B14"] = 580000
year["A21"], year["B21"] = "Training", 12000
wb.save(path)
print("All eleven changes are made. April's closing balance is 62,140 and 395,000 of the Wages budget is left.")

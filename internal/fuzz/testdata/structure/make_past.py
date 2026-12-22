"""Makes openpyxl-past.xlsx, which structure sequences start from:

    uv run --no-project --with openpyxl==3.1.5 python make_past.py OUT.xlsx

Top is an Excel table whose calculated column is an array formula (entered with
Ctrl+Shift+Enter), which the streaming editor hands to the full one. Beside is a
table with costs right of it, and formulas and a name that read them by whole
columns and by ranges longer than the table: a column added to the table moves
the costs, and those formulas stay as they are written. The markers N("l") and
N("p") say each formula's kind (check.go).
"""
import datetime
import sys

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.table import Table, TableFormula

wb = Workbook()
wb.properties.created = wb.properties.modified = datetime.datetime(2026, 1, 1)


def table(ws, name, ref, columns, calculated=None):
    t = Table(displayName=name, ref=ref)
    t._initialise_columns()
    for col, header in zip(t.tableColumns, columns):
        col.name = header
    if calculated:
        t.tableColumns[-1].calculatedColumnFormula = calculated
    ws.add_table(t)


ws = wb.active
ws.title = "Top"
top = 'IF(N("l")=0,MAX(IF($A$2:$A$6=A{r},$B$2:$B$6)))'
ws.append(["Item", "Units", "Most"])
for r in range(2, 7):
    ws.append(["Fig" if r % 2 else "Kiwi", r])
    ws[f"C{r}"] = ArrayFormula(f"C{r}", "=" + top.format(r=r))
ws["A10"] = "below"
ws["E2"] = '=IF(N("p")=0,SUM(C2:C6))'
table(ws, "Most_T", "A1:C6", ["Item", "Units", "Most"], TableFormula(array=True, attr_text=top.format(r=2)))

ws = wb.create_sheet("Beside")
ws.append(["Item", "Units", None, "Cost"])
for r in range(2, 6):
    ws.append([f"i{r}", r, None, r * 5])
ws["D12"] = 100
table(ws, "Side_T", "A1:B5", ["Item", "Units"])

ws = wb.create_sheet("Sums")
ws.append(["What", "Sum"])
for what, f in [
    ("whole column", "SUM(Beside!D:D)"),
    ("past the table", "SUM(Beside!D1:D12)"),
    ("by name", "SUM(Costs)"),
    ("its rows", "SUM(Beside!D2:D5)"),
    ("two columns", "SUM(Beside!$C:$D)"),
    ("the most", "MAX(Beside!D1:D8)"),
]:
    ws.append([what, f'=IF(N("p")=0,{f})'])
wb.defined_names["Costs"] = DefinedName("Costs", attr_text="Beside!$D$1:$D$20")
wb.save(sys.argv[1])

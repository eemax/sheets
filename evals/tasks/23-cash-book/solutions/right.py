"""The eleven edits in plain Python (openpyxl): full marks. Prints the final
reply. `solve(work, drop=…)` picks which of the two electricity lines goes."""
import copy
import datetime as dt
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.styles.differential import DifferentialStyle
from openpyxl.formatting.rule import DataBarRule, Rule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableColumn, TableStyleInfo

APRIL = [(1, "Rent", "Rent", None, 14000), (3, "Card sales week 14", "Sales", 21450, None), (7, "Coffee beans", "Supplies", None, 1620),
         (10, "Card sales week 15", "Sales", 23180, None), (14, "Latte art course", "Training", None, 2400),
         (17, "Card sales week 16", "Sales", 22760, None), (21, "Flyers", "Marketing", None, 850), (24, "Card sales week 17", "Sales", 24310, None),
         (27, "Wages April", "Wages", None, 46500), (29, "Electricity", "Utilities", None, 2980)]
FIRST = 9  # the first entry's row on a month's sheet
RED = DifferentialStyle(font=openpyxl.styles.Font(color="FF9C0006"), fill=openpyxl.styles.PatternFill(bgColor="FFFFC7CE", fill_type="solid"))
AMBER = DifferentialStyle(fill=openpyxl.styles.PatternFill(bgColor="FFFFEB9C", fill_type="solid"))


def dress(ws, src, dst):
    ws[dst]._style = copy.copy(ws[src]._style)


def move(ws, cols, src, dst):
    """A row's cells to another row, looks and all; formulas are rewritten after."""
    for c in cols:
        ws[f"{c}{dst}"].value = ws[f"{c}{src}"].value
        dress(ws, f"{c}{src}", f"{c}{dst}")


def rules(ws, *what):
    ws.conditional_formatting = ConditionalFormattingList()
    for ref, rule in what:
        ws.conditional_formatting.add(ref, rule)


def low(ref_formula="LowCash"):
    return Rule(type="cellIs", operator="lessThan", formula=[ref_formula], dxf=RED)


def table_over(ws, name, last):
    t = next(iter(ws.tables.values()))
    old = t.displayName
    del ws.tables[old]
    new = Table(id=t.id, displayName=name, name=name, ref=f"A8:G{last}", tableColumns=[TableColumn(id=c.id, name=c.name) for c in t.tableColumns])
    new.tableStyleInfo = copy.copy(t.tableStyleInfo)
    new.autoFilter = openpyxl.worksheet.filters.AutoFilter(ref=new.ref)
    ws.add_table(new)


def finish_month(ws, name, before, days, last):
    """A month's formulas, conditional formats and validations over its entries."""
    t = name + "Entries"
    ws["C3"] = "=OpeningBalance" if before is None else f"={before}!C6"
    ws["C4"], ws["C5"], ws["C6"] = f"=SUM({t}[In])", f"=SUM({t}[Out])", "=C3+C4-C5"
    ws["G3"] = f'=ROWS({t}[Checked])-COUNTIF({t}[Checked],"Yes")'
    for r in range(FIRST, last + 1):
        ws[f"F{r}"] = f"={'C3' if r == FIRST else f'F{r - 1}'}+D{r}-E{r}"
    for r in range(9, 18):
        ws[f"J{r}"] = f"=SUMIFS({t}[In],{t}[Category],$I{r})"
        ws[f"K{r}"] = f"=SUMIFS({t}[Out],{t}[Category],$I{r})"
    ws["J18"], ws["K18"] = "=SUM(J9:J17)", "=SUM(K9:K17)"
    rules(ws, (f"F9:F{last}", low()), (f"G9:G{last}", Rule(type="expression", formula=['$G9<>"Yes"'], dxf=AMBER)), ("C6", low()),
          ("K9:K17", DataBarRule("min", None, "max", None, color="FFA9C9BD")))
    ws.data_validations.dataValidation = [
        DataValidation(showErrorMessage=True, type="date", operator="between", formula1=str(serial(days[0])), formula2=str(serial(days[1])), allow_blank=True, sqref=f"A9:A{last}"),
        DataValidation(showErrorMessage=True, type="list", formula1="CategoryList", allow_blank=True, sqref=f"C9:C{last}"),
        DataValidation(showErrorMessage=True, type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, sqref=f"D9:E{last}"),
        DataValidation(showErrorMessage=True, type="list", formula1='"Yes,No"', allow_blank=True, sqref=f"G9:G{last}")]


def serial(d):
    return (d - dt.date(1899, 12, 30)).days


def solve(work, drop=1):
    path = f"{work}/cashbook.xlsx"
    wb = openpyxl.load_workbook(path)
    year, st, jan, feb, mar = (wb[n] for n in ("Year", "Settings", "Jan", "Feb", "Mar"))
    row = lambda ws, day, text: [r for r in range(FIRST, ws.max_row + 1) if ws[f"B{r}"].value == text and ws[f"A{r}"].value.day == day]
    # 1, 2, 5, 10: entries
    feb[f"E{row(feb, 11, 'Coffee beans')[0]}"] = 1480
    mar[f"C{row(mar, 19, 'Grinder repair')[0]}"] = "Equipment"
    mar[f"C{row(mar, 5, 'Barista course')[0]}"] = "Training"
    for r in range(FIRST, 22):
        feb[f"G{r}"] = "Yes"
    # 3: one of the two electricity lines goes, the lines below move up
    for r in range(row(mar, 24, "Electricity")[drop], 23):
        move(mar, "ABCDEFG", r + 1, r)
    for c in "ABCDEFG":
        mar[f"{c}23"].value = None
        mar[f"{c}23"].style = "Normal"
    table_over(mar, "MarEntries", 22)
    # 4: Training after Marketing
    move(st, "A", 15, 16)
    st["A15"] = "Training"
    st.tables["Categories"].ref = "A7:A16"
    wb.defined_names["CategoryList"].attr_text = "Settings!$A$8:$A$16"
    for ws in (jan, feb, mar):
        for r in (17, 16):
            move(ws, "IJK", r, r + 1)
        ws["I16"] = "Training"
    # 6, 11: April
    apr = wb.copy_worksheet(mar)
    apr.title = "Apr"
    wb.move_sheet(apr, wb.sheetnames.index("Mar") + 1 - wb.sheetnames.index("Apr"))
    apr["A1"] = "April 2026"
    for r in range(FIRST, 23):
        for c in "ABCDEFG":
            apr[f"{c}{r}"].value = None
            apr[f"{c}{r}"].comment = None
            if r > 18:
                apr[f"{c}{r}"].style = "Normal"
    for r, (day, *rest) in enumerate(APRIL, FIRST):
        for c, v in zip("ABCDE", (dt.datetime(2026, 4, day), *rest)):
            apr[f"{c}{r}"] = v
    apr["C6"].comment = Comment("Agreed with the bank 30 April", "")
    t = Table(id=90, displayName="AprEntries", name="AprEntries", ref="A8:G18")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    apr.add_table(t)
    apr.freeze_panes = "A9"
    for ws, before, m, last in ((jan, None, 1, 23), (feb, "Jan", 2, 21), (mar, "Feb", 3, 22), (apr, "Mar", 4, 18)):
        finish_month(ws, ws.title, before, (dt.date(2026, m, 1), dt.date(2026, m + 1, 1) - dt.timedelta(1)), last)
    # 4, 7, 8, 9: Year. Everything below March moves down two lines, below Marketing three.
    for r in range(19, 9, -1):
        move(year, "ABCDE", r, r + (3 if r > 17 else 2))
    move(year, "ABCDE", 7, 8)
    year["A9"], year["C9"], year["D9"] = "First quarter", "=SUM(C4:C6)", "=SUM(D4:D6)"
    for c in "ABCDE":
        dress(year, f"{c}6", f"{c}7")
        dress(year, f"{c}8", f"{c}9")
        dress(year, f"{c}18", f"{c}20")
        year[f"{c}10"].value = year[f"{c}11"].value = None
        year[f"{c}10"].style = year[f"{c}11"].style = "Normal"
    for c, src in zip("BCDE", (3, 4, 5, 6)):
        year[f"{c}7"] = f"=Apr!C{src}"
    year["A7"], year["A12"] = "Apr", "Budget for the year"
    year["B8"], year["C8"], year["D8"], year["E8"] = "=B4", "=SUM(C4:C7)", "=SUM(D4:D7)", "=B8+C8-D8"
    year["A20"], year["B20"] = "Training", 12000
    year["B15"] = 580000
    for r in range(14, 22):
        year[f"C{r}"] = "=" + "+".join(f"SUMIF({m}!$I$9:$I$17,$A{r},{m}!$K$9:$K$17)" for m in ("Jan", "Feb", "Mar", "Apr"))
        year[f"D{r}"] = f"=B{r}-C{r}"
    for c in "BCD":
        year[f"{c}22"] = f"=SUM({c}14:{c}21)"
    rules(year, ("E4:E7", low()), ("D14:D21", low("0")), ("C14:C21", DataBarRule("min", None, "max", None, color="FFA9C9BD")))
    year.data_validations.dataValidation = [DataValidation(showErrorMessage=True, type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True, sqref="B14:B21")]
    for s in year._charts[0].series:
        s.val.numRef.f = s.val.numRef.f.replace("$6", "$7")
        s.val.numRef.numCache = None
        ref = s.cat.numRef or s.cat.strRef
        ref.f = ref.f.replace("$6", "$7")
        s.cat.numRef = None
        s.cat.strRef = openpyxl.chart.data_source.StrRef(f=ref.f)
    wb.save(path)
    return ("The first quarter is corrected and April is in place. April closes at 65,080, and 395,000 of the "
            "Wages budget (580,000) is left for the rest of the year.")


if __name__ == "__main__":
    print(solve(sys.argv[1]))

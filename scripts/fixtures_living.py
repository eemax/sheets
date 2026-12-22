"""Workbooks someone goes on with: what is added at the edge of their lists,
tables and charts has to look and work like the rest (cmd/sheets/testdata/both/living_*.txtar).

    uv run --with openpyxl --with xlsxwriter python scripts/fixtures_living.py internal/xlsx/testdata
"""
import datetime
import sys

import xlsxwriter
from openpyxl import Workbook
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

out = sys.argv[1]

# harbour.xlsx (XlsxWriter): a thin grid in a medium outline over a total,
# with data bars, a name that two dropdowns read, a chart of two series and a
# column of codes kept as text.
wb = xlsxwriter.Workbook(f"{out}/harbour.xlsx")
wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
ws = wb.add_worksheet("Berths")
head = dict(bold=True, font_color="#FFFFFF", bg_color="#264653")
ws.write("A1", "Berths and fees", wb.add_format({"bold": True, "font_size": 14}))
ws.set_column("A:A", 16)
names = ["Quay A", "Quay B", "Pier 1", "Pier 2", "Slip", "Mooring"]
for c, h in enumerate(["Berth", "Boats", "Fee", "Paid"]):
    ws.write(2, c, h, wb.add_format(dict(head, align="left" if c == 0 else "right")))
for i, n in enumerate(names):
    for c, v in enumerate([n, 3 + i, 400 + 90 * i, 380 + 80 * i]):
        f = {"left": 2 if c == 0 else 1, "right": 2 if c == 3 else 1, "top": 2 if i == 0 else 1, "bottom": 2 if i == 5 else 1}
        ws.write(3 + i, c, v, wb.add_format(dict(f, **({"num_format": "#,##0.00"} if c > 1 else {}))))
total = wb.add_format({"bold": True, "num_format": "#,##0.00"})
ws.write("A10", "Total", total)
for c, v in zip("BCD", [33, 3750, 3480]):
    ws.write_formula(f"{c}10", f"=SUM({c}4:{c}9)", total, v)
ws.conditional_format("C4:C9", {"type": "data_bar", "bar_color": "#2A9D8F", "bar_solid": True})
wb.define_name("Berth_List", "=Berths!$A$4:$A$9")
ch = wb.add_chart({"type": "column"})
for c, col in (("C", "#264653"), ("D", "#E9C46A")):
    ch.add_series({"name": f"=Berths!${c}$3", "categories": "=Berths!$A$4:$A$9", "values": f"=Berths!${c}$4:${c}$9", "fill": {"color": col}, "gap": 80})
ch.set_title({"name": "Fees by berth", "name_font": {"size": 12, "color": "#264653"}})
ch.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#DDDDDD"}}})
ch.set_legend({"position": "bottom"})
ws.insert_chart("G3", ch)
ws = wb.add_worksheet("Log")
day, txt = wb.add_format({"num_format": "yyyy-mm-dd", "border": 1}), wb.add_format({"num_format": "@", "border": 1})
cell = wb.add_format({"border": 1})
for c, h in enumerate(["Date", "Berth", "Job", "Hours"]):
    ws.write(0, c, h, wb.add_format(head))
ws.set_column("A:A", 12)
for i, (b, j, h) in enumerate([("Quay A", "4.1", 2), ("Pier 1", "4.2", 1), ("Slip", "2.3", 3), ("Quay B", "4.1", 1), ("Pier 2", "2.10", 2)]):
    ws.write_datetime(i + 1, 0, datetime.datetime(2026, 5, 4 + i), day)
    ws.write(i + 1, 1, b, cell); ws.write_string(i + 1, 2, j, txt); ws.write(i + 1, 3, h, cell)
ws.data_validation("B2:B60", {"validate": "list", "source": "=Berth_List"})
ws.data_validation("D2:D60", {"validate": "integer", "criteria": "between", "minimum": 1, "maximum": 12, "error_message": "Whole hours, 1 to 12"})
ws.write("F1", "Job"); ws.write("G1", "Hours")
for i, (j, v) in enumerate((("4.1", 3), ("4.2", 1), ("2.10", 2))):
    ws.write_string(i + 1, 5, j, txt); ws.write_formula(i + 1, 6, f"=SUMIFS(D2:D60,C2:C60,F{i+2})", None, v)
wb.close()

thin, med, dot = Side(style="thin", color="FF888888"), Side(style="medium", color="FF333333"), Side(style="dotted", color="FF999999")
dark = dict(font=Font(bold=True, color="FFFFFFFF"), fill=PatternFill("solid", fgColor="FF6D597A"))


def dress(c, **kw):
    for k, v in kw.items():
        setattr(c, k, v)


# choir.xlsx (openpyxl): rehearsals across, four to a month with a heavier line
# after each month, a letter per singer; a line chart along the columns; a term
# with dates of its own months in its rules; a plain list a dropdown reads.
wb = Workbook()
ws = wb.active
ws.title = "Attendance"
ws["A1"] = "Rehearsals"
ws["A2"] = "Singer"
for c in range(1, 10):
    dress(ws.cell(2, c), **dark)
    if c > 1:
        ws.cell(2, c, f"{['Jan', 'Feb'][(c - 2) // 4]} {(c - 2) % 4 + 1}")
        ws.cell(2, c).border = Border(right=med if c in (5, 9) else thin)
for r, n in enumerate(["Aino", "Bo", "Cleo", "Dag", "Eva"], 3):
    ws.cell(r, 1, n).border = Border(right=med, bottom=thin)
    for c in range(2, 10):
        x = ws.cell(r, c, "x" if (r * c) % 3 else "s")
        dress(x, border=Border(right=med if c in (5, 9) else thin, bottom=thin), alignment=Alignment(horizontal="center"))
ws["A8"] = "Present"
for c in range(2, 10):
    L = ws.cell(8, c).column_letter
    dress(ws.cell(8, c, f'=COUNTIF({L}3:{L}7,"x")'), font=Font(bold=True), border=Border(right=med if c in (5, 9) else thin, top=med))
ws.conditional_formatting.add("B3:I7", CellIsRule(operator="equal", formula=['"s"'], fill=PatternFill("solid", bgColor="FFF4ACB7")))
dv = DataValidation(type="list", formula1='"x,s"', allow_blank=True, showErrorMessage=True)
dv.add("B3:I7"); ws.add_data_validation(dv)
ch = LineChart(); ch.title = "Present"; ch.height, ch.width = 7, 14
ch.add_data(Reference(ws, min_col=1, max_col=9, min_row=8), from_rows=True, titles_from_data=True)
ch.set_categories(Reference(ws, min_col=2, max_col=9, min_row=2))
ch.series[0].graphicalProperties.line.solidFill = "6D597A"
ws.add_chart(ch, "B11")
ws = wb.create_sheet("Spring")
for c, h in enumerate(["Date", "Hall", "Voice"], 1):
    dress(ws.cell(1, c, h), **dark)
for r in range(2, 8):
    ws.cell(r, 1, datetime.date(2026, 3, 2) + datetime.timedelta(days=(r - 2) * 14)).number_format = "yyyy-mm-dd"
    ws.cell(r, 2, ["Church", "School"][r % 2]); ws.cell(r, 3, ["Alto", "Bass", "Tenor"][r % 3])
dv = DataValidation(type="date", operator="between", formula1="DATE(2026,3,1)", formula2="DATE(2026,5,31)", allow_blank=True, showErrorMessage=True, error="Spring runs from March to May")
dv.add("A2:A40"); ws.add_data_validation(dv)
dv = DataValidation(type="list", formula1="Voices!$A$2:$A$5", allow_blank=True, showErrorMessage=True)
dv.add("C2:C40"); ws.add_data_validation(dv)
ws.conditional_formatting.add("A2:C40", FormulaRule(formula=["AND($A2>=DATE(2026,5,1),$A2<=DATE(2026,5,31))"], font=Font(bold=True)))
ws = wb.create_sheet("Voices")
for r, v in enumerate(["Voice", "Soprano", "Alto", "Tenor", "Bass"], 1):
    ws.cell(r, 1, v)
wb.save(f"{out}/choir.xlsx")

# orchard.xlsx (openpyxl): a dotted line under each row and nothing at the
# sides, text codes, checks on numbers, a rule on whole rows, a scale; bars
# drawn from it on another sheet; a list with a name; money a month has.
wb = Workbook()
ws = wb.active
ws.title = "Rows"
for c, h in enumerate(["Row", "Sort", "Trees", "Kilos"], 1):
    dress(ws.cell(1, c, h), **dark)
for r, (code, sort, trees, kilos) in enumerate([("1.1", "Gala", 40, 610.5), ("1.2", "Elstar", 38, 402), ("1.3", "Gala", 41, 88), ("2.1", "Discovery", 25, 300.25), ("2.2", "Elstar", 30, 512)], 2):
    for c, v in enumerate([code, sort, trees, kilos], 1):
        x = ws.cell(r, c, v); x.border = Border(bottom=dot)
        if c == 4:
            x.number_format = "#,##0.0"
ws.conditional_formatting.add("A2:D6", FormulaRule(formula=["$D2<100"], font=Font(color="FFB00020")))
dv = DataValidation(type="whole", operator="between", formula1="0", formula2="60", allow_blank=True, showErrorMessage=True)
dv.add("C2:C6"); ws.add_data_validation(dv)
ws = wb.create_sheet("Picture")
ch = BarChart(); ch.type = "bar"; ch.title = "Kilos by row"
ch.add_data(Reference(wb["Rows"], min_col=4, min_row=1, max_row=6), titles_from_data=True)
ch.set_categories(Reference(wb["Rows"], min_col=1, min_row=2, max_row=6))
ws.add_chart(ch, "B2")
ws = wb.create_sheet("June")
for c, h in enumerate(["Day", "What", "Cost"], 1):
    dress(ws.cell(1, c, h), **dark)
for r, (d, w, k) in enumerate([(2, "Netting", 120), (11, "Diesel", 64.5), (25, "Wages", 900)], 2):
    ws.cell(r, 1, datetime.date(2026, 6, d)).number_format = "dd/mm/yyyy"
    ws.cell(r, 2, w); ws.cell(r, 3, k).number_format = "#,##0.00"
dv = DataValidation(type="date", operator="between", formula1="46174", formula2="46203", allow_blank=True, showErrorMessage=True, prompt="A day in June", showInputMessage=True)
dv.add("A2:A30"); ws.add_data_validation(dv)
dv = DataValidation(type="list", formula1="Costs", allow_blank=True, showErrorMessage=True)
dv.add("B2:B30"); ws.add_data_validation(dv)
ws = wb.create_sheet("Lists")
for r, v in enumerate(["Cost", "Netting", "Diesel", "Wages"], 1):
    ws.cell(r, 1, v)
wb.defined_names["Costs"] = DefinedName("Costs", attr_text="Lists!$A$2:$A$4")
wb.save(f"{out}/orchard.xlsx")

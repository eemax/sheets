"""Generate the workbooks sheets are brought from (sheet copy --from).

A sheet with most of what one can hold, that reads another sheet and names, as
XlsxWriter, openpyxl and LibreOffice write it. Regenerate with:

    uv run --with openpyxl --with xlsxwriter --with pillow python scripts/fixtures_bring.py internal/xlsx/testdata/bring
"""
import datetime
import io
import shutil
import subprocess
import sys
import tempfile

import xlsxwriter
from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.chart import LineChart, PieChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Border, Color, Font, NamedStyle, PatternFill, Side
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.table import Table, TableStyleInfo
from PIL import Image

out = sys.argv[1]
day = datetime.date(2026, 3, 2)
picture = io.BytesIO()
Image.new("RGB", (40, 24), (200, 60, 40)).save(picture, "PNG")

items = [("Anchor", 4, 12.5), ("Buoy", 10, 3.25), ("Cleat", 25, 1.8), ("Davit", 1, 480), ("Eyelet", 200, 0.15)]


def xlsxwriter_book(path):
    wb = xlsxwriter.Workbook(path)
    wb.set_properties({"created": datetime.datetime(2026, 3, 2)})
    rates = wb.add_worksheet("Rates")
    rates.write_row(0, 0, ["Name", "Rate"])
    for r, (k, v) in enumerate([("Low", 0.05), ("Mid", 0.1), ("High", 0.25)], 1):
        rates.write_row(r, 0, [k, v])
    ws = wb.add_worksheet("Stock")
    wb.define_name("Kinds", "=Rates!$A$2:$A$4")
    wb.define_name("Qties", "=Stock!$B$4:$B$8")
    wb.define_name("Floor", "=5")
    f = wb.add_format
    title = f({"bold": True, "font_size": 16, "font_name": "Georgia", "font_color": "#1F3864"})
    money = f({"num_format": '[$€-2] #,##0.00;[Red]-[$€-2] #,##0.00', "border": 1, "border_color": "#808080"})
    date = f({"num_format": "d mmm yyyy", "italic": True, "bg_color": "#FFF2CC"})
    turned = f({"rotation": 45, "text_wrap": True, "align": "center", "valign": "top", "pattern": 4, "bg_color": "#DDEBF7", "fg_color": "#9DC3E6"})
    ws.write("A1", "Stock", title)
    ws.write_rich_string("C1", "all ", f({"bold": True, "font_color": "red"}), "in euros", " net")
    ws.merge_range("E1:F1", "Checked", turned)
    data = [[k, q, p, None, "Mid"] for k, q, p in items]
    ws.add_table("A3:E8", {"name": "Stock_T", "style": "Table Style Medium 4", "data": data, "columns": [
        {"header": "Item"}, {"header": "Qty"}, {"header": "Price", "format": money},
        {"header": "Value", "formula": "=[@Qty]*[@Price]", "format": money}, {"header": "Kind"}]})
    for r, (k, q, p) in enumerate(items, 3):
        ws.write_formula(r, 3, "=Stock_T[[#This Row],[Qty]]*Stock_T[[#This Row],[Price]]", money, q * p)
    ws.write("A10", "Total")
    ws.write_formula("D10", "=SUM(D4:D8)", money, 637.5)
    ws.write("A11", "With tax")
    ws.write_formula("D11", "=D10*(1+Rates!B3)", money, 701.25)
    ws.write("A12", "Most")
    ws.write_formula("D12", "=MAX(Qties)*Floor", None, 1000)
    ws.write("A13", "Counted")
    ws.write_datetime("D13", datetime.datetime(2026, 3, 2), date)
    ws.write("A14", "Kind of it")
    ws.write_formula("D14", "=INDEX(Kinds,2)", None, "Mid")
    ws.write_dynamic_array_formula("G4:G8", "=B4:B8*2", None, 8)
    for r, (k, q, p) in enumerate(items[1:], 4):
        ws.write_number(r, 6, q * 2)
    ws.conditional_format("B4:B8", {"type": "formula", "criteria": "=$B4>100", "format": f({"bg_color": "#F8CBAD", "bold": True})})
    ws.conditional_format("C4:C8", {"type": "formula", "criteria": "=$C4>Rates!$B$4*100", "format": f({"font_color": "#C00000"})})
    ws.conditional_format("D4:D8", {"type": "data_bar", "data_bar_2010": True, "bar_color": "#63C384"})
    ws.data_validation("E4:E8", {"validate": "list", "source": "=Kinds"})
    ws.data_validation("B4:B8", {"validate": "integer", "criteria": ">=", "value": "=Rates!$B$2", "error_message": "too few"})
    ws.write_comment("B4", "counted twice")
    ws.write_url("A16", "https://example.com/stock", string="supplier")
    ws.write_url("A17", "internal:Stock!A3", string="up")
    ws.write_url("A18", "internal:Rates!A1", string="rates")
    ws.add_sparkline("H4", {"range": "Stock!B4:C4"})
    ws.add_sparkline("H5", {"range": "Rates!B2:B4"})
    ch = wb.add_chart({"type": "column"})
    ch.add_series({"name": "=Stock!$B$3", "categories": "=Stock!$A$4:$A$8", "values": "=Stock!$B$4:$B$8"})
    ch.set_title({"name": "Stock by item"})
    ws.insert_chart("J2", ch)
    ch = wb.add_chart({"type": "pie"})
    ch.add_series({"name": "=Rates!$B$1", "categories": "=Rates!$A$2:$A$4", "values": "=Rates!$B$2:$B$4"})
    ch.set_title({"name": "Rates"})
    ws.insert_chart("J18", ch)
    ws.insert_image("A20", "buoy.png", {"image_data": picture, "description": "a red buoy"})
    ws.insert_textbox("D20", "", {"textlink": "=Stock!$D$10"})
    ws.set_column("A:A", 18)
    ws.set_column("C:D", 13.5)
    ws.set_column("F:F", None, None, {"level": 1, "hidden": True})
    ws.set_row(0, 30)
    ws.set_row(11, None, None, {"level": 1})
    ws.freeze_panes(3, 1)
    ws.hide_gridlines(2)
    ws.set_zoom(85)
    ws.set_tab_color("#ED7D31")
    ws.set_landscape()
    ws.fit_to_pages(1, 0)
    ws.repeat_rows(0, 2)
    ws.print_area("A1:H18")
    ws.set_header("&LStock&R&P")
    wb.close()


def openpyxl_book(path):
    wb = Workbook()
    wb.properties.creator = "openpyxl"
    wb.properties.created = wb.properties.modified = datetime.datetime(2026, 3, 2)
    base = wb._fonts[0]
    base.name, base.scheme, base.sz = "Arial", None, 10
    ws = wb.active
    ws.title = "Plan"
    lists = wb.create_sheet("Lists")
    for v in ("Red", "Green", "Blue"):
        lists.append([v])
    wb.defined_names["Colours"] = DefinedName("Colours", attr_text="Lists!$A$1:$A$3")
    good = NamedStyle("Highlighted", font=Font(name="Arial", size=10, bold=True, color="FF7F6000"), fill=PatternFill("solid", fgColor="FFFFE699"))
    wb.add_named_style(good)
    ws.append(["Task", "Hours", "Colour", "Due"])
    for r, (k, q, p) in enumerate(items, 2):
        ws.append([k, q, "Red", day + datetime.timedelta(days=r)])
    side = Side("medium", color=Color(theme=5, tint=-0.249977111117893))
    for c in ws[1]:
        c.font = Font(name="Arial", size=10, bold=True, color=Color(theme=0))
        c.fill = PatternFill("solid", fgColor=Color(theme=4, tint=-0.249977111117893))
        c.border = Border(bottom=side)
    ws["A7"].style = "Highlighted"
    ws["A7"] = CellRichText("sum of ", TextBlock(InlineFont(b=True, color=Color(theme=9)), "hours"))
    ws["B7"] = "=SUM(B2:B6)"
    ws["B8"] = "=COUNTA(Lists!A1:A3)"
    dv = DataValidation(type="list", formula1="Colours")
    dv.add("C2:C6")
    ws.add_data_validation(dv)
    ws.conditional_formatting.add("A2:A6", FormulaRule(formula=["COUNTIF(Lists!$A$1:$A$3,$C2)>0"], fill=PatternFill(bgColor=Color(theme=6, tint=0.6))))
    ws.conditional_formatting.add("B2:B6", FormulaRule(formula=["$B2>20"], fill=PatternFill(bgColor=Color(theme=7, tint=0.6))))
    ws["A2"].comment = Comment("heavy", "sheets")
    line = LineChart()
    line.add_data(Reference(ws, min_col=2, min_row=1, max_row=6), titles_from_data=True)
    line.title = "Hours"
    ws.add_chart(line, "F2")
    pie = PieChart()
    pie.add_data(Reference(ws, min_col=2, min_row=1, max_row=6), titles_from_data=True)
    pie.set_categories(Reference(ws, min_col=1, min_row=2, max_row=6))
    ws.add_chart(pie, "F18")
    ws.column_dimensions["A"].width = 22
    ws.row_dimensions[1].height = 24
    ws.sheet_view.zoomScale = 120
    ws.freeze_panes = "B2"
    ws.auto_filter.ref = "A1:D6"
    t = wb.create_sheet("Codes")
    for row in [("Code", "Name"), (1, "one"), (2, "two")]:
        t.append(row)
    table = Table(displayName="Codes_T", ref="A1:B3")
    table.tableStyleInfo = TableStyleInfo(name="TableStyleLight11", showRowStripes=True)
    t.add_table(table)
    wb.save(path)


xlsxwriter_book(f"{out}/stock_xlsxwriter.xlsx")
openpyxl_book(f"{out}/plan_openpyxl.xlsx")
with tempfile.TemporaryDirectory() as tmp:
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp}/profile", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", tmp, f"{out}/stock_xlsxwriter.xlsx"], check=True)
    shutil.copy(f"{tmp}/stock_xlsxwriter.xlsx", f"{out}/stock_libreoffice.xlsx")

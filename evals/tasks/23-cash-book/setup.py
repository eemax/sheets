# A café's cash book as its owner keeps it, made with XlsxWriter and saved as
# Excel saves (results stored): a sheet per month with a table of entries, a
# running balance and a summary by category; a Year sheet with the months, a
# budget and a chart; Settings with the category list. Named cells, notes,
# conditional formats, validations, frozen panes. Synthetic data. The inputs
# go to the truth file for check.py, which computes the end state itself.
import datetime as dt
import json
import sys

import xlsxwriter

from evalkit import excel_saved
from livebook import Book

work, truth = sys.argv[1], sys.argv[2]
path = f"{work}/cashbook.xlsx"
CATS = ["Sales", "Rent", "Wages", "Supplies", "Equipment", "Utilities", "Marketing", "Other"]
OPENING, LOW = 38400, 30000
BUDGET = {"Rent": 168000, "Wages": 560000, "Supplies": 75000, "Equipment": 40000, "Utilities": 36000, "Marketing": 15000, "Other": 48000}
# day, text, category, in, out, checked
JAN = [(2, "Rent", "Rent", 0, 14000), (2, "Card sales week 1", "Sales", 14200, 0), (6, "Coffee beans", "Supplies", 0, 1790),
       (9, "Card sales week 2", "Sales", 20350, 0), (12, "Milk and cream", "Supplies", 0, 2140), (14, "Dishwasher", "Equipment", 0, 8900),
       (16, "Card sales week 3", "Sales", 21480, 0), (19, "Insurance", "Other", 0, 4300), (20, "Menu printing", "Marketing", 0, 1250),
       (22, "Electricity", "Utilities", 0, 3120), (23, "Card sales week 4", "Sales", 20910, 0), (26, "VAT", "Other", 0, 12600),
       (27, "Wages January", "Wages", 0, 46000), (29, "Cups and lids", "Supplies", 0, 960), (30, "Card sales week 5", "Sales", 21760, 0)]
FEB = [(2, "Rent", "Rent", 0, 14000), (4, "Bakery", "Supplies", 0, 9850), (6, "Card sales week 6", "Sales", 20640, 0),
       (9, "Valentine flyers", "Marketing", 0, 780), (11, "Coffee beans", "Supplies", 0, 1840), (13, "Card sales week 7", "Sales", 21900, 0),
       (16, "Chairs", "Equipment", 0, 6400), (18, "Milk and cream", "Supplies", 0, 2260), (20, "Card sales week 8", "Sales", 22350, 0),
       (23, "Electricity", "Utilities", 0, 3050), (25, "Coffee beans", "Supplies", 0, 1760), (27, "Wages February", "Wages", 0, 46200),
       (27, "Card sales week 9", "Sales", 21180, 0)]
MAR = [(2, "Rent", "Rent", 0, 14000), (4, "Bakery", "Supplies", 0, 10420), (5, "Barista course", "Other", 0, 1950),
       (6, "Card sales week 10", "Sales", 22050, 0), (10, "Coffee beans", "Supplies", 0, 1690), (12, "Spring menu", "Marketing", 0, 1150),
       (13, "Card sales week 11", "Sales", 21730, 0), (17, "Milk and cream", "Supplies", 0, 2310), (19, "Grinder repair", "Supplies", 0, 2350),
       (20, "Card sales week 12", "Sales", 22890, 0), (24, "Electricity", "Utilities", 0, 2940), (24, "Electricity", "Utilities", 0, 2940),
       (25, "Accountant", "Other", 0, 7200), (27, "Wages March", "Wages", 0, 46300), (27, "Card sales week 13", "Sales", 23040, 0)]
UNCHECKED = {"Feb": {"Chairs", "Electricity", "Wages February", "Card sales week 9"}}
MONTHS = [("Jan", "January 2026", 1, JAN), ("Feb", "February 2026", 2, FEB), ("Mar", "March 2026", 3, MAR)]
NOTES = {"Jan": {"C6": "Agreed with the bank 31 January"}, "Mar": {"B17": "Invoice 2231, two years' guarantee"},
         "Settings": {"B4": "Talk to the bank before we go below this"}}
LAST_DAY = {1: 31, 2: 28, 3: 31}

wb = xlsxwriter.Workbook(path)
GREEN = "#2F5D50"
MONEY, DATE = "#,##0;[Red]-#,##0", "ddd d mmm"
f = lambda **k: wb.add_format({"font_name": "Calibri", "font_size": 11, **k})
title = f(bold=True, font_size=16, font_color=GREEN)
label, figure = f(bold=True), f(bold=True, num_format=MONEY, bg_color="#EAF1EE")
head = f(bold=True, bg_color=GREEN, font_color="#FFFFFF")
headr = f(bold=True, bg_color=GREEN, font_color="#FFFFFF", align="right")
headc = f(bold=True, bg_color=GREEN, font_color="#FFFFFF", align="center")
line = dict(bottom=4, bottom_color="#BFBFBF")
text, money, date, mid = f(**line), f(num_format=MONEY, **line), f(num_format=DATE, align="left", **line), f(align="center", **line)
total, totalm = f(bold=True, top=1), f(bold=True, top=1, num_format=MONEY)
red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
amber = wb.add_format({"bg_color": "#FFEB9C"})

year = wb.add_worksheet("Year")
sheets = {m: wb.add_worksheet(m) for m, _, _, _ in MONTHS}
st = wb.add_worksheet("Settings")

# Settings
st.set_column("A:A", 30)
st.set_column("B:B", 14)
st.write("A1", "Settings", title)
st.write("A3", "Opening balance 1 January", label)
st.write("B3", OPENING, figure)
st.write("A4", "Low-cash limit", label)
st.write("B4", LOW, figure)
st.add_table(6, 0, 6 + len(CATS), 0, {"name": "Categories", "style": "Table Style Light 1", "autofilter": False,
                                      "columns": [{"header": "Category", "header_format": head}]})
for i, c in enumerate(CATS):
    st.write(7 + i, 0, c, text)
st.data_validation("B3:B4", {"validate": "decimal", "criteria": ">=", "value": 0})
wb.define_name("OpeningBalance", "=Settings!$B$3")
wb.define_name("LowCash", "=Settings!$B$4")
wb.define_name("CategoryList", f"=Settings!$A$8:$A${7 + len(CATS)}")

# the months
data, sums, opening, before = {}, {}, OPENING, None
for m, name, mon, entries in MONTHS:
    ws, t, n = sheets[m], m + "Entries", len(entries)
    last = 8 + n
    rows = [[f"2026-{mon:02d}-{d:02d}", tx, c, i, o, "" if m == "Mar" or tx in UNCHECKED.get(m, ()) else "Yes"] for d, tx, c, i, o in entries]
    data[m] = rows
    ws.set_column("A:A", 12)
    ws.set_column("B:B", 26)
    ws.set_column("C:C", 14)
    ws.set_column("D:F", 12)
    ws.set_column("G:G", 10)
    ws.set_column("H:H", 3)
    ws.set_column("I:I", 14)
    ws.set_column("J:K", 12)
    ws.merge_range("A1:G1", name, title)
    tin, tout = sum(r[3] for r in rows), sum(r[4] for r in rows)
    closing = opening + tin - tout
    for r, (lab, fm, v) in enumerate([("Opening balance", "=OpeningBalance" if before is None else f"={before}!C6", opening),
                                      ("Money in", f"=SUM({t}[In])", tin), ("Money out", f"=SUM({t}[Out])", tout),
                                      ("Closing balance", "=C3+C4-C5", closing)], 3):
        ws.write(f"A{r}", lab, label)
        ws.write_formula(f"C{r}", fm, figure, v)
    ws.write("E3", "Lines not checked", label)
    ws.write_formula("G3", f'=ROWS({t}[Checked])-COUNTIF({t}[Checked],"Yes")', f(bold=True, align="center", bg_color="#EAF1EE"),
                     sum(r[5] != "Yes" for r in rows))
    ws.add_table(7, 0, 7 + n, 6, {"name": t, "style": "Table Style Light 1", "columns": [
        {"header": h, "header_format": headr if h in ("In", "Out", "Balance") else headc if h == "Checked" else head} for h in ["Date", "Text", "Category", "In", "Out", "Balance", "Checked"]]})
    bal = opening
    for i, (d, tx, c, inn, out, chk) in enumerate(rows):
        r = 9 + i
        bal += inn - out
        ws.write_datetime(f"A{r}", dt.datetime.fromisoformat(d), date)
        ws.write(f"B{r}", tx, text)
        ws.write(f"C{r}", c, text)
        for col, v in (("D", inn), ("E", out)):
            ws.write(f"{col}{r}", v or None, money)
        ws.write_formula(f"F{r}", f"={'C3' if i == 0 else f'F{r - 1}'}+D{r}-E{r}", money, bal)
        ws.write(f"G{r}", chk or None, mid)
    ws.write("I8", "Category", head)
    ws.write("J8", "In", headr)
    ws.write("K8", "Out", headr)
    sums[m] = {c: [sum(r[k] for r in rows if r[2] == c) for k in (3, 4)] for c in CATS}
    for i, c in enumerate(CATS):
        r = 9 + i
        ws.write(f"I{r}", c, text)
        ws.write_formula(f"J{r}", f"=SUMIFS({t}[In],{t}[Category],$I{r})", money, sums[m][c][0])
        ws.write_formula(f"K{r}", f"=SUMIFS({t}[Out],{t}[Category],$I{r})", money, sums[m][c][1])
    e = 8 + len(CATS)
    ws.write(f"I{e + 1}", "Total", total)
    ws.write_formula(f"J{e + 1}", f"=SUM(J9:J{e})", totalm, tin)
    ws.write_formula(f"K{e + 1}", f"=SUM(K9:K{e})", totalm, tout)
    ws.conditional_format(f"F9:F{last}", {"type": "cell", "criteria": "<", "value": "=LowCash", "format": red})
    ws.conditional_format(f"G9:G{last}", {"type": "formula", "criteria": '=$G9<>"Yes"', "format": amber})
    ws.conditional_format("C6", {"type": "cell", "criteria": "<", "value": "=LowCash", "format": red})
    ws.conditional_format(f"K9:K{e}", {"type": "data_bar", "bar_color": "#A9C9BD"})
    ws.data_validation(f"A9:A{last}", {"validate": "date", "criteria": "between", "minimum": dt.date(2026, mon, 1),
                                       "maximum": dt.date(2026, mon, LAST_DAY[mon]), "error_message": f"A date in {name}, please."})
    ws.data_validation(f"C9:C{last}", {"validate": "list", "source": "=CategoryList", "error_message": "Pick a category from Settings."})
    ws.data_validation(f"D9:E{last}", {"validate": "decimal", "criteria": ">=", "value": 0})
    ws.data_validation(f"G9:G{last}", {"validate": "list", "source": ["Yes", "No"]})
    for a, note in NOTES.get(m, {}).items():
        ws.write_comment(a, note)
    ws.freeze_panes(8, 0)
    opening, before = closing, m
for a, note in NOTES["Settings"].items():
    st.write_comment(a, note)

# Year
year.set_column("A:A", 16)
year.set_column("B:E", 13)
year.write("A1", "The café in 2026", title)
for col, h in zip("ABCDE", ["Month", "Opening", "Money in", "Money out", "Closing"]):
    year.write(f"{col}3", h, head if col == "A" else headr)
bal = OPENING
for i, (m, *_) in enumerate(MONTHS):
    r = 4 + i
    tin, tout = (sum(x[k] for x in data[m]) for k in (3, 4))
    year.write(f"A{r}", m, text)
    for col, src, v in zip("BCDE", (3, 4, 5, 6), (bal, tin, tout, bal + tin - tout)):
        year.write_formula(f"{col}{r}", f"={m}!C{src}", money, v)
    bal += tin - tout
allin, allout = (sum(x[k] for m in data for x in data[m]) for k in (3, 4))
year.write("A7", "Total", total)
year.write_formula("B7", "=B4", totalm, OPENING)
year.write_formula("C7", "=SUM(C4:C6)", totalm, allin)
year.write_formula("D7", "=SUM(D4:D6)", totalm, allout)
year.write_formula("E7", "=B7+C7-D7", totalm, bal)
year.write("A10", "Budget for the year", f(bold=True, font_size=12, font_color=GREEN))
for col, h in zip("ABCD", ["Category", "Budget", "Spent", "Left"]):
    year.write(f"{col}11", h, head if col == "A" else headr)
s = 7 + len(CATS)
for i, (c, b) in enumerate(BUDGET.items()):
    r, spent = 12 + i, sum(sums[m][c][1] for m in sums)
    year.write(f"A{r}", c, text)
    year.write(f"B{r}", b, money)
    year.write_formula(f"C{r}", "=" + "+".join(f"SUMIF({m}!$I$9:$I${s + 1},$A{r},{m}!$K$9:$K${s + 1})" for m in sums), money, spent)
    year.write_formula(f"D{r}", f"=B{r}-C{r}", money, b - spent)
e = 11 + len(BUDGET)
year.write(f"A{e + 1}", "Total", total)
allspent = sum(sums[m][c][1] for m in sums for c in BUDGET)
for col, v in zip("BCD", (sum(BUDGET.values()), allspent, sum(BUDGET.values()) - allspent)):
    year.write_formula(f"{col}{e + 1}", f"=SUM({col}12:{col}{e})", totalm, v)
year.conditional_format("E4:E6", {"type": "cell", "criteria": "<", "value": "=LowCash", "format": red})
year.conditional_format(f"D12:D{e}", {"type": "cell", "criteria": "<", "value": 0, "format": red})
year.conditional_format(f"C12:C{e}", {"type": "data_bar", "bar_color": "#A9C9BD"})
year.data_validation(f"B12:B{e}", {"validate": "decimal", "criteria": ">=", "value": 0})
ch = wb.add_chart({"type": "column"})
for col, colour in (("C", GREEN), ("D", "#D98E4A")):
    ch.add_series({"name": f"=Year!${col}$3", "categories": "=Year!$A$4:$A$6", "values": f"=Year!${col}$4:${col}$6", "fill": {"color": colour}})
ch.set_title({"name": "Money in and out by month", "name_font": {"size": 12}})
ch.set_legend({"position": "bottom"})
ch.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
ch.set_size({"width": 460, "height": 290})
year.insert_chart("G3", ch)
year.freeze_panes(3, 0)
for ws in (year, *sheets.values()):
    ws.set_landscape()
    ws.set_paper(9)
    ws.fit_to_pages(1, 0)
wb.close()
excel_saved(path)

# how each kind of cell looks, for the check of what is new and what was there
MONTH_CELLS = {"title": "A1", "label": "A3", "figure": "C3", "unchecked": "G3", "Date": "A9", "Text": "B9", "Category": "C9", "In": "D9", "Out": "E9",
               "Balance": "F9", "Checked": "G9", "head": "A8", "head of figures": "D8", "summary": "I9", "summary figure": "J9",
               "summary total": f"I{9 + len(CATS)}", "summary total figure": f"J{9 + len(CATS)}"}
YEAR_CELLS = {"title": "A1", "head": "A3", "head of figures": "B3", "month": "A4", "month figure": "B4", "total": "A7", "total figure": "B7",
              "budget": "A12", "budget figure": "B12"}
book = Book(path)
json.dump({"cats": CATS, "opening": OPENING, "low": LOW, "budget": BUDGET, "months": data, "titles": {m: n for m, n, _, _ in MONTHS}, "notes": NOTES,
           "looks": {"month": {k: book.look("Jan", a) for k, a in MONTH_CELLS.items()}, "year": {k: book.look("Year", a) for k, a in YEAR_CELLS.items()}},
           "widths": {"month": [12, 26, 14, 12, 12, 12, 10, 3, 14, 12, 12], "Year": [16, 13, 13, 13, 13], "Settings": [30, 14]},
           "red": "FFC7CE", "amber": "FFEB9C"}, open(truth, "w"))

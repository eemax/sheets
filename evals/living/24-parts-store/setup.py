# A bicycle workshop's parts store as its owners keep it, made with
# XlsxWriter and saved as Excel saves (results stored): Stock (a bordered
# block with a total), Bays (a plain list the Bay dropdown reads through a
# name), Deliveries that feed Stock, and an Overview with a chart. Every
# range ends exactly with its lines. Synthetic data. The truth file holds the
# workbook itself, so check.py compares what was added with what was there.
import base64
import datetime as dt
import json
import sys

import xlsxwriter

from evalkit import excel_saved

work, truth = sys.argv[1], sys.argv[2]
path = f"{work}/parts.xlsx"
BAYS = [("Wheel wall", "Marek", 700), ("Drawer cabinet", "Sunniva", 900), ("Long shelf", "Marek", 1000), ("Front counter", "Dele", 250)]
# code, part, bay, counted, reorder level, unit cost
PARTS = [("1.1", "Tyre 28 x 35", "Wheel wall", 14, 8, 21.5), ("1.2", "Tyre 26 x 47", "Wheel wall", 9, 8, 19.9),
         ("1.3", "Inner tube 28 in", "Drawer cabinet", 24, 30, 4.25), ("1.4", "Rim tape", "Drawer cabinet", 22, 15, 1.8),
         ("2.1", "Chain, 9 speed", "Drawer cabinet", 11, 10, 17.4), ("2.2", "Cassette 11-32", "Long shelf", 6, 4, 38),
         ("2.3", "Rear derailleur", "Long shelf", 3, 5, 46.5), ("2.4", "Crankset 42T", "Long shelf", 4, 2, 71),
         ("3.1", "Brake pads, pair", "Drawer cabinet", 26, 24, 6.75), ("3.2", "Brake cable", "Drawer cabinet", 12, 20, 3.1),
         ("3.3", "Brake lever", "Long shelf", 5, 4, 15.6), ("3.4", "Rim brake caliper", "Front counter", 4, 3, 33.2)]
DELIVERIES = [(2, "1.1", 6, "Nordhub"), (3, "2.1", 5, "Velomark"), (5, "3.1", 10, "Velomark"), (6, "1.4", 10, "Nordhub"), (10, "2.2", 2, "Velomark"),
              (11, "1.2", 4, "Nordhub"), (13, "3.2", 6, "Pedalen"), (17, "2.3", 1, "Velomark"), (18, "3.4", 2, "Pedalen"), (20, "1.1", 4, "Nordhub")]

wb = xlsxwriter.Workbook(path)
BLUE, THIN, MEDIUM, DOTTED = "#1F3A5F", 1, 2, 4
f = lambda **k: wb.add_format({"font_name": "Arial", "font_size": 10, **k})
title = f(bold=True, font_size=15, font_color=BLUE)
HEAD = dict(bold=True, bg_color=BLUE, font_color="#FFFFFF")
over, stock, bays, dels = (wb.add_worksheet(n) for n in ("Overview", "Stock", "Bays", "Deliveries"))

# Stock: thin lines on every cell, a medium outline round the block
H, FIRST, LAST = 3, 4, 3 + len(PARTS)
COLS = [("Code", 8, dict(align="center")), ("Part", 24, {}), ("Bay", 17, {}), ("Counted 1 Nov", 14, dict(num_format="0")), ("Delivered", 11, dict(num_format="0")),
        ("On hand", 10, dict(num_format="0", bold=True)), ("Reorder at", 11, dict(num_format="0")), ("Unit cost", 11, dict(num_format="#,##0.00")),
        ("Value", 14, dict(num_format="#,##0.00"))]


def boxed(row, c, **k):
    return f(border=THIN, **k, **{side: MEDIUM for side, on in (("top", row == H), ("bottom", row == LAST), ("left", c == 0), ("right", c == len(COLS) - 1)) if on})


stock.write("A1", "Parts in stock, November 2026", title)
for c, (h, w, _) in enumerate(COLS):
    stock.set_column(c, c, w)
    stock.write(H - 1, c, h, boxed(H, c, align="right" if c > 2 else "center" if c == 0 else "left", **HEAD))
values = {}
for r, (code, part, bay, count, reorder, cost) in enumerate(PARTS, FIRST):
    got = sum(q for _, p, q, _ in DELIVERIES if p == code)
    values[code] = (count + got) * cost
    fm = [boxed(r, c, **k) for c, (_, _, k) in enumerate(COLS)]
    for c, v in ((0, code), (1, part), (2, bay)):
        stock.write_string(r - 1, c, v, fm[c])
    for c, v in ((3, count), (6, reorder), (7, cost)):
        stock.write_number(r - 1, c, v, fm[c])
    end = 3 + len(DELIVERIES)
    stock.write_formula(r - 1, 4, f"=SUMIFS(Deliveries!$C$4:$C${end},Deliveries!$B$4:$B${end},$A{r})", fm[4], got)
    stock.write_formula(r - 1, 5, f"=D{r}+E{r}", fm[5], count + got)
    stock.write_formula(r - 1, 8, f"=F{r}*H{r}", fm[8], values[code])
T = LAST + 1
for c in range(len(COLS)):
    stock.write_blank(T - 1, c, None, f(bold=True, top=THIN))
stock.write(f"A{T}", "Total", f(bold=True, top=THIN))
stock.write_formula(f"I{T}", f"=SUM(I{FIRST}:I{LAST})", f(bold=True, top=THIN, num_format="#,##0.00"), sum(values.values()))
stock.write(f"A{T + 2}", "Counted by hand on the first of the month.", f(italic=True, font_color="#7F7F7F"))
stock.conditional_format(f"F{FIRST}:F{LAST}", {"type": "formula", "criteria": f"=$F{FIRST}<$G{FIRST}", "format": wb.add_format({"bg_color": "#F8CBAD", "font_color": "#C00000"})})
stock.conditional_format(f"I{FIRST}:I{LAST}", {"type": "data_bar", "bar_color": "#9DC3E6"})
stock.data_validation(f"C{FIRST}:C{LAST}", {"validate": "list", "source": "=BayList", "error_message": "Pick one of the bays."})
for c in "DG":
    stock.data_validation(f"{c}{FIRST}:{c}{LAST}", {"validate": "integer", "criteria": ">=", "value": 0, "error_message": "A whole number, please."})
stock.data_validation(f"H{FIRST}:H{LAST}", {"validate": "decimal", "criteria": ">=", "value": 0})
stock.write_comment("B10", "Long cage only")
stock.freeze_panes(H, 2)

# Bays: a plain list
line = dict(bottom=DOTTED, bottom_color="#A6A6A6")
bays.set_column("A:A", 20)
bays.set_column("B:B", 18)
bays.write("A1", "Bays", title)
bays.write("A3", "Bay", f(**HEAD))
bays.write("B3", "Looked after by", f(**HEAD))
for r, (b, who, _) in enumerate(BAYS, 4):
    bays.write(f"A{r}", b, f(bold=True, **line))
    bays.write(f"B{r}", who, f(**line))
BL = 3 + len(BAYS)
wb.define_name("BayList", f"=Bays!$A$4:$A${BL}")

# Deliveries
low = dict(bottom=THIN, bottom_color="#BFBFBF")
dels.set_column("A:A", 14)
dels.set_column("B:C", 10)
dels.set_column("D:D", 18)
dels.write("A1", "Deliveries", title)
for c, h, a in (("A", "Date", "left"), ("B", "Part", "center"), ("C", "Quantity", "right"), ("D", "Supplier", "left")):
    dels.write(f"{c}3", h, f(align=a, **HEAD))
for r, (day, code, q, who) in enumerate(DELIVERIES, 4):
    dels.write_datetime(f"A{r}", dt.datetime(2026, 11, day), f(num_format="d mmm yyyy", align="left", **low))
    dels.write_string(f"B{r}", code, f(align="center", **low))
    dels.write_number(f"C{r}", q, f(num_format="0", **low))
    dels.write(f"D{r}", who, f(**low))
DL = 3 + len(DELIVERIES)
dels.data_validation(f"B4:B{DL}", {"validate": "list", "source": f"=Stock!$A${FIRST}:$A${LAST}", "error_message": "Pick a part from Stock."})
dels.data_validation(f"C4:C{DL}", {"validate": "integer", "criteria": ">", "value": 0})
dels.freeze_panes(3, 0)

# Overview
over.set_column("A:A", 20)
over.set_column("B:D", 12)
over.write("A1", "The parts store at a glance", title)
for c, h in zip("ABCD", ("Bay", "Parts", "Value", "Budget")):
    over.write(f"{c}3", h, f(align="left" if c == "A" else "right", **HEAD))
worth = {b: sum(values[p[0]] for p in PARTS if p[2] == b) for b, _, _ in BAYS}
for r, (b, _, budget) in enumerate(BAYS, 4):
    over.write(f"A{r}", b, f(**line))
    over.write_formula(f"B{r}", f"=COUNTIF(Stock!$C${FIRST}:$C${LAST},$A{r})", f(num_format="0", **line), sum(p[2] == b for p in PARTS))
    over.write_formula(f"C{r}", f"=SUMIFS(Stock!$I${FIRST}:$I${LAST},Stock!$C${FIRST}:$C${LAST},$A{r})", f(num_format="#,##0", **line), worth[b])
    over.write_number(f"D{r}", budget, f(num_format="#,##0", **line))
over.write(f"A{BL + 1}", "Total", f(bold=True, top=THIN))
for c, nf, v in (("B", "0", len(PARTS)), ("C", "#,##0", sum(worth.values())), ("D", "#,##0", sum(b[2] for b in BAYS))):
    over.write_formula(f"{c}{BL + 1}", f"=SUM({c}4:{c}{BL})", f(bold=True, top=THIN, num_format=nf), v)
ch = wb.add_chart({"type": "column"})
for c, colour in (("C", "#2E75B6"), ("D", "#F4B183")):
    ch.add_series({"name": f"=Overview!${c}$3", "categories": f"=Overview!$A$4:$A${BL}", "values": f"=Overview!${c}$4:${c}${BL}", "fill": {"color": colour}, "gap": 80})
ch.set_title({"name": "What each bay holds", "name_font": {"size": 12, "color": BLUE}})
ch.set_legend({"position": "bottom"})
ch.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
ch.set_size({"width": 480, "height": 280})
over.insert_chart("G3", ch)
wb.close()
excel_saved(path)
json.dump({"workbook": base64.b64encode(open(path, "rb").read()).decode()}, open(truth, "w"))

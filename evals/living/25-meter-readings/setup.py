# A housing association's water meters as its caretaker keeps them, made with
# XlsxWriter and saved as Excel saves (results stored): a sheet per quarter
# (readings that carry on from the quarter before, a summary by building), a
# Year sheet with a chart, a Plan with months across, and the list of
# buildings. Every range ends exactly with its lines, and the date checks hold
# one quarter's typed limits. Synthetic data. The truth file holds the
# workbook itself, so check.py compares what was added with what was there.
import base64
import datetime as dt
import json
import sys

import xlsxwriter

from evalkit import excel_saved

work, truth = sys.argv[1], sys.argv[2]
path = f"{work}/meters.xlsx"
BUILDINGS = [("North House", 24), ("South House", 30), ("Mill House", 18), ("Garden House", 16)]
# meter, building, reading at New Year, 31 March, 30 June
METERS = [("W-101", 0, 1204, 1431, 1650), ("W-102", 0, 872, 1010, 1163), ("W-103", 1, 2051, 2290, 2544), ("W-104", 1, 1980, 2130, 2402),
          ("W-105", 2, 640, 815, 973), ("W-106", 2, 1518, 1702, 1911), ("W-107", 3, 933, 1121, 1298), ("W-108", 3, 410, 522, 649)]
QUARTERS = [("Q1", "First quarter", "January to March", 1, [27, 27, 27, 30, 30, 30, 31, 31], 1500),
            ("Q2", "Second quarter", "April to June", 4, [26, 26, 26, 29, 29, 29, 30, 30], 1550)]
JOBS = [("Boilers", "I..R.."), ("Gutters", "..C..."), ("Fire alarms", ".I..I."), ("Lifts", "I..I.."), ("Playground", "..R.C."), ("Stairwells", "CCCCCC")]
LIMIT = 240

wb = xlsxwriter.Workbook(path)
TEAL, THIN, DOTTED, THICK = "#1D5C63", 1, 4, 5
f = lambda **k: wb.add_format({"font_name": "Verdana", "font_size": 9, **k})
title = f(bold=True, font_size=14, font_color=TEAL)
HEAD = dict(bold=True, bg_color=TEAL, font_color="#FFFFFF")
GRID, LINE = dict(border=THIN, border_color="#A6A6A6"), dict(bottom=DOTTED, bottom_color="#7F7F7F")
year, *quarters, plan, bld = (wb.add_worksheet(n) for n in ("Year", "Q1", "Q2", "Plan", "Buildings"))
high = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
B = 3 + len(BUILDINGS)

# Buildings
bld.set_column("A:A", 20)
bld.set_column("B:B", 9)
bld.write("A1", "Buildings", title)
bld.write("A3", "Building", f(**HEAD))
bld.write("B3", "Flats", f(align="right", **HEAD))
for r, (name, flats) in enumerate(BUILDINGS, 4):
    bld.write(f"A{r}", name, f(**LINE))
    bld.write(f"B{r}", flats, f(num_format="0", **LINE))
wb.define_name("BuildingList", f"=Buildings!$A$4:$A${B}")

# the quarters
used = []
E = 3 + len(METERS)
for q, (ws, (name, nth, months, m, days, _)) in enumerate(zip(quarters, QUARTERS)):
    for cols, w in (("A:A", 14), ("B:B", 17), ("C:F", 10), ("G:G", 3), ("H:H", 17), ("I:I", 12)):
        ws.set_column(cols, w)
    ws.write("A1", f"{nth} 2026, {months}", title)
    for c, h in enumerate(["Date", "Building", "Meter", "Before", "Reading", "Used"]):
        ws.write(2, c, h, f(align="left" if c < 2 else "center" if c == 2 else "right", **GRID, **HEAD))
    figure = f(num_format="#,##0", **GRID)
    now = []
    for r, ((meter, b, *reads), day) in enumerate(zip(METERS, days), 4):
        ws.write_datetime(f"A{r}", dt.datetime(2026, m + 2, day), f(num_format="d mmm yyyy", align="left", **GRID))
        ws.write(f"B{r}", BUILDINGS[b][0], f(**GRID))
        ws.write(f"C{r}", meter, f(align="center", **GRID))
        if q == 0:
            ws.write_number(f"D{r}", reads[0], figure)
        else:
            ws.write_formula(f"D{r}", f"=SUMIFS(Q{q}!$E$4:$E${E},Q{q}!$C$4:$C${E},$C{r})", figure, reads[q])
        ws.write_number(f"E{r}", reads[q + 1], figure)
        now.append(reads[q + 1] - reads[q])
        ws.write_formula(f"F{r}", f"=E{r}-D{r}", f(num_format="#,##0", bold=True, **GRID), now[-1])
    used.append(sum(now))
    ws.write("H3", "Building", f(**HEAD))
    ws.write("I3", "Used, m³", f(align="right", **HEAD))
    for r, (b, _) in enumerate(BUILDINGS, 4):
        ws.write(f"H{r}", b, f(**LINE))
        ws.write_formula(f"I{r}", f"=SUMIFS($F$4:$F${E},$B$4:$B${E},$H{r})", f(num_format="#,##0", **LINE), sum(v for v, mt in zip(now, METERS) if BUILDINGS[mt[1]][0] == b))
    ws.write(f"H{B + 1}", "Total", f(bold=True, top=THIN))
    ws.write_formula(f"I{B + 1}", f"=SUM(I4:I{B})", f(bold=True, top=THIN, num_format="#,##0"), sum(now))
    ws.conditional_format(f"F4:F{E}", {"type": "cell", "criteria": ">", "value": LIMIT, "format": high})
    ws.conditional_format(f"I4:I{B}", {"type": "data_bar", "bar_color": "#8FC1B5"})
    end = dt.date(2026, m + 3, 1) - dt.timedelta(1)
    ws.data_validation(f"A4:A{E}", {"validate": "date", "criteria": "between", "minimum": dt.date(2026, m, 1), "maximum": end,
                                    "error_title": name, "error_message": f"A date from {months}, please."})
    ws.data_validation(f"B4:B{E}", {"validate": "list", "source": "=BuildingList", "error_message": "Pick one of our buildings."})
    ws.data_validation(f"E4:E{E}", {"validate": "decimal", "criteria": ">=", "value": 0})
    ws.freeze_panes(3, 0)
quarters[1].write_comment("E6", "Caretaker away, read by a tenant")

# Year
year.set_column("A:A", 14)
year.set_column("B:D", 13)
year.write("A1", "Water in 2026, cubic metres", title)
for c, h in zip("ABCD", ("Quarter", "Used", "Target", "Below target")):
    year.write(f"{c}3", h, f(align="left" if c == "A" else "right", **HEAD))
fig = dict(num_format="#,##0;[Red]-#,##0")
for r, ((name, *_, target), u) in enumerate(zip(QUARTERS, used), 4):
    year.write(f"A{r}", name, f(**LINE))
    year.write_formula(f"B{r}", f"={name}!I{B + 1}", f(**fig, **LINE), u)
    year.write_number(f"C{r}", target, f(**fig, **LINE))
    year.write_formula(f"D{r}", f"=C{r}-B{r}", f(**fig, **LINE), target - u)
targets = sum(q[-1] for q in QUARTERS)
year.write("A6", "Total", f(bold=True, top=THIN))
for c, v in (("B", sum(used)), ("C", targets), ("D", targets - sum(used))):
    year.write_formula(f"{c}6", f"=SUM({c}4:{c}5)", f(bold=True, top=THIN, **fig), v)
ch = wb.add_chart({"type": "line"})
for c, colour, dash in (("B", "#2A9D8F", "solid"), ("C", "#E76F51", "dash")):
    ch.add_series({"name": f"=Year!${c}$3", "categories": "=Year!$A$4:$A$5", "values": f"=Year!${c}$4:${c}$5", "line": {"color": colour, "width": 2.25, "dash_type": dash}})
ch.set_title({"name": "Water used against the target", "name_font": {"size": 12, "color": TEAL}})
ch.set_legend({"position": "top"})
ch.set_y_axis({"num_format": "#,##0", "min": 0, "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
ch.set_size({"width": 440, "height": 270})
year.insert_chart("F3", ch)

# Plan: a thick line on the right of each quarter's last month
MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun"]
plan.set_column("A:A", 18)
plan.set_column("B:G", 6)
plan.set_column("H:H", 9)
plan.write("A1", "Maintenance jobs in 2026", title)
box = lambda c, **k: f(**{**dict(border=THIN), **({"right": THICK} if c in (3, 6) else {}), **k})
plan.write("A3", "Job", box(0, **HEAD))
last, tot = 3 + len(JOBS), 4 + len(JOBS)
for c, m in enumerate(MONTHS, 1):
    plan.write(2, c, m, box(c, align="center", **HEAD))
    col = "ABCDEFG"[c]
    plan.write_formula(tot - 1, c, f"=COUNTA({col}4:{col}{last})", box(c, bold=True, align="center", bg_color="#E3EFEE"), sum(j[1][c - 1] != "." for j in JOBS))
plan.write("H3", "Total", box(7, align="right", **HEAD))
for r, (job, codes) in enumerate(JOBS, 4):
    plan.write(f"A{r}", job, box(0))
    for c, k in enumerate(codes, 1):
        plan.write(r - 1, c, None if k == "." else k, box(c, align="center"))
    plan.write_formula(f"H{r}", f"=COUNTA(B{r}:G{r})", box(7, bold=True, num_format="0"), sum(k != "." for k in codes))
plan.write(f"A{tot}", "Jobs in the month", box(0, bold=True, bg_color="#E3EFEE"))
plan.write_formula(f"H{tot}", f"=SUM(H4:H{last})", box(7, bold=True, num_format="0", bg_color="#E3EFEE"), sum(k != "." for j in JOBS for k in j[1]))
plan.write(f"A{tot + 2}", "I inspection, R repair, C cleaning", f(italic=True, font_color="#7F7F7F"))
for k, colour in (("I", "#BDD7EE"), ("R", "#F8CBAD"), ("C", "#C6E0B4")):
    plan.conditional_format(f"B4:G{last}", {"type": "cell", "criteria": "==", "value": f'"{k}"', "format": wb.add_format({"bg_color": colour})})
plan.data_validation(f"B4:G{last}", {"validate": "list", "source": ["I", "R", "C"], "error_message": "I, R or C, please."})
plan.freeze_panes(3, 1)
wb.close()
excel_saved(path)
json.dump({"workbook": base64.b64encode(open(path, "rb").read()).decode()}, open(truth, "w"))

# The cost plan of a school renovation the way a project office keeps one,
# made with XlsxWriter and saved as Excel saves (results stored): sections
# with grouped lines and subtotals, an invoice table the lines sum by ref, a
# supplier table that sums the lines, and an overview with a chart. Its
# ranges end where the data ends, as people's do. Synthetic data. The inputs,
# and how every cell looks, go to the truth file for check.py.
import datetime as dt
import json
import sys
import types
import xlsxwriter
from evalkit import excel_saved
from livebook import Book

import openpyxl

work, truth = sys.argv[1], sys.argv[2]
path = f"{work}/cost-plan.xlsx"
# section: lines of ref, item, supplier, budget, committed
SECTIONS = [("1", "Groundworks", [("1.1", "Site clearance", "Markab", 22000, 21400),
                                  ("1.2", "Drainage", "Markab", 36500, 38200),
                                  ("1.3", "Bike shed", "Markab", 14000, 15200)]),
            ("2", "Structure", [("2.1", "Load-bearing walls", "Holm Bygg", 96000, 94500),
                                ("2.2", "Roof repairs", "Holm Bygg", 64000, 64000),
                                ("2.3", "Windows", "Fönsterhuset", 78000, 81300)]),
            ("3", "Services", [("3.1", "Heating", "Rörtjänst", 58000, 56200),
                               ("3.2", "Ventilation", "Rörtjänst", 71500, None),
                               ("3.3", "Electrical", "Nordic Electric", 49000, 47600),
                               ("3.4", "Water and drains", "Rörtjänst", 33000, 32100)]),
            ("4", "Finishes", [("4.1", "Flooring", "Golvteam", 41000, 39800),
                               ("4.2", "Tiling", "Kakelmäster", 26000, 25400),
                               ("4.3", "Painting", "Måleri Syd", 29000, None),
                               ("4.4", "Acoustic ceilings", "Takmontage", 31000, 33600)])]
INVOICES = [("2026-03-06", "MA-540", "1.1", "Markab", 21400, "Yes"),
            ("2026-03-20", "MA-552", "1.2", "Markab", 19000, "Yes"),
            ("2026-04-02", "RT-3310", "3.1", "Rörtjänst", 28100, "Yes"),
            ("2026-03-27", "HB-101", "2.1", "Holm Bygg", 30000, "Yes"),
            ("2026-04-24", "HB-112", "2.1", "Holm Bygg", 22000, "No"),
            ("2026-04-10", "FH-77", "2.3", "Fönsterhuset", 40650, "Yes"),
            ("2026-04-30", "HB-115", "2.2", "Holm Bygg", 18000, "No"),
            ("2026-04-14", "NE-2188", "3.3", "Nordic Electric", 15800, "Yes"),
            ("2026-05-14", "RT-3350", "3.1", "Rörtjänst", 8900, "No"),
            ("2026-04-17", "MA-561", "1.2", "Markab", 12500, "Yes"),
            ("2026-05-11", "TM-309", "4.4", "Takmontage", 11000, "No"),
            ("2026-04-21", "TM-301", "4.4", "Takmontage", 9800, "Yes"),
            ("2026-05-07", "RT-3342", "3.4", "Rörtjänst", 9600, "No"),
            ("2026-05-04", "KM-0918", "4.2", "Kakelmäster", 5400, "Yes"),
            ("2026-05-05", "FH-83", "2.3", "Fönsterhuset", 20000, "No")]
SUPPLIERS = [("Markab", "Groundworks", "Eva Lind"), ("Holm Bygg", "Building", "Jonas Holm"), ("Fönsterhuset", "Windows", "Petra Sand"),
             ("Rörtjänst", "Plumbing and heating", "Ali Demir"), ("Nordic Electric", "Electrical", "Mia Falk"), ("Golvteam", "Flooring", "Oskar Ek"),
             ("Kakelmäster", "Tiling", "Rita Moreau"), ("Måleri Syd", "Painting", "Nils Berg"), ("Takmontage", "Ceilings", "Karin Ståhl")]
RATE = 0.08
NOTES = {"2.1": "Holm Bygg's price holds until 30 June.", "4.4": "Ceiling height agreed with the fire consultant on 22 April.",
         "FH-77": "Half on order, the rest when the windows are in."}
RED, GREEN, GREY, AMBER = "FFC7CE", "C6EFCE", "EDEDED", "FFEB9C"

wb = xlsxwriter.Workbook(path)
F = lambda **k: wb.add_format({"font_name": "Calibri", "font_size": 11, **k})
MONEY, DIFF, DATE = "#,##0", "#,##0;-#,##0;\"-\"", "d mmm yyyy"
title, small = F(bold=True, font_size=16, font_color="#1F3864"), F(italic=True, font_color="#7F7F7F")
head = F(bold=True, bg_color="#1F3864", font_color="#FFFFFF", text_wrap=True, valign="vcenter", border=1)
headnum = F(bold=True, bg_color="#1F3864", font_color="#FFFFFF", text_wrap=True, valign="vcenter", align="right", border=1)
red, green, grey, amber = (wb.add_format(d) for d in ({"bg_color": "#" + RED, "font_color": "#9C0006"}, {"bg_color": "#" + GREEN, "font_color": "#006100"},
                                                      {"bg_color": "#" + GREY, "font_color": "#595959"}, {"bg_color": "#" + AMBER}))


def dress(**k):
    """The formats of a row's text, money and difference cells."""
    return {"t": F(**k), "m": F(num_format=MONEY, **k), "d": F(num_format=DIFF, **k), "s": F(indent=1, **k)}


line, sect = dress(bottom=4), dress(bold=True, bg_color="#D9E2F3")
sub, tot = dress(bold=True, top=1, bg_color="#F2F2F2"), dress(bold=True, top=1, bottom=6)
over, co, inv, sup = (wb.add_worksheet(n) for n in ("Overview", "Costs", "Invoices", "Suppliers"))
KINDS = "tttmmmmds"  # of the columns of Costs

# ---- Costs
co.merge_range("A1:E1", "School renovation: cost plan", title)
co.write("A2", "All amounts in euro, excluding VAT", small)
for i, h in enumerate(["Ref", "Item", "Supplier", "Budget", "Committed", "Invoiced", "Forecast", "Variance", "Status"]):
    co.write(3, i, h, headnum if KINDS[i] in "md" else head)
co.set_row(3, 30)
LAST = 4 + sum(len(s[2]) + 2 for s in SECTIONS)  # the last subtotal's row
r, subs, count, ordered = 5, [], 0, {}


def put(row, values, kind):
    for i, v in enumerate(values):
        f = kind[KINDS[i]]
        if isinstance(v, tuple):
            co.write_formula(row - 1, i, v[0], f, v[1])
        elif v is None:
            co.write_blank(row - 1, i, None, f)
        elif isinstance(v, str):
            co.write_string(row - 1, i, v, f)
        else:
            co.write_number(row - 1, i, v, f)


for no, name, lines in SECTIONS:
    put(r, [no, name] + [None] * 7, sect)
    first, sums = r + 1, [0] * 5
    for ref, item, supplier, budget, committed in lines:
        r += 1
        got = sum(i[4] for i in INVOICES if i[2] == ref)
        fc = committed or budget
        status = "Planned" if not committed else "Invoiced" if got >= committed else "Ordered"
        put(r, [ref, item, supplier, budget, committed, (f"=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})", got), (f"=IF(E{r}>0,E{r},D{r})", fc),
                (f"=D{r}-G{r}", budget - fc), (f'=IF(E{r}=0,"Planned",IF(F{r}>=E{r},"Invoiced","Ordered"))', status)], line)
        co.set_row(r - 1, None, None, {"level": 1})
        sums = [a + b for a, b in zip(sums, (budget, committed or 0, got, fc, budget - fc))]
        ordered[supplier] = ordered.get(supplier, 0) + (committed or 0)
        count += budget < fc
        if ref in NOTES:
            co.write_comment(f"{'C' if ref == '2.1' else 'B'}{r}", NOTES[ref], {"author": "Project office"})
    r += 1
    put(r, [None, f"Subtotal {name}", None] + [(f"=SUM({c}{first}:{c}{r - 1})", v) for c, v in zip("DEFGH", sums)] + [None], sub)
    subs.append((name, r, sums))
    r += 1
assert r == LAST + 1
B, C, T = r, r + 1, r + 2
before = [sum(s[2][i] for s in subs) for i in range(5)]
put(B, [None, "Total before contingency", None] + [("=" + "+".join(f"{c}{s[1]}" for s in subs), v) for c, v in zip("DEFGH", before)] + [None], tot)
cont = [before[0] * RATE, before[3] * RATE]
put(C, [None, "Contingency", None, (f"=D{B}*ContingencyRate", cont[0]), None, None, (f"=G{B}*ContingencyRate", cont[1]),
        (f"=D{C}-G{C}", cont[0] - cont[1]), None], line)
co.write_number(f"C{C}", RATE, F(num_format="0%", bottom=4, align="left", font_color="#0000FF"))
total = [before[0] + cont[0], before[1], before[2], before[3] + cont[1]]
put(T, [None, "Total including contingency", None, (f"=D{B}+D{C}", total[0]), (f"=E{B}", total[1]), (f"=F{B}", total[2]), (f"=G{B}+G{C}", total[3]),
        (f"=D{T}-G{T}", total[0] - total[3]), None], tot)
wb.define_name("ContingencyRate", f"=Costs!$C${C}")
wb.define_name("TotalForecast", f"=Costs!$G${T}")
co.freeze_panes(4, 2)
for cols, w in (("A:A", 6), ("B:B", 28), ("C:C", 18), ("D:H", 12), ("I:I", 11)):
    co.set_column(cols, w)
co.outline_settings(True, True, True, False)
co.set_landscape()
co.set_paper(9)
co.fit_to_pages(1, 0)
co.repeat_rows(3)
co.print_area(f"A1:I{T}")
co.conditional_format(f"H5:H{T}", {"type": "cell", "criteria": "<", "value": 0, "format": red})
co.conditional_format(f"I5:I{LAST}", {"type": "cell", "criteria": "==", "value": '"Invoiced"', "format": green})
co.conditional_format(f"I5:I{LAST}", {"type": "cell", "criteria": "==", "value": '"Planned"', "format": grey})
co.data_validation(f"C6:C{LAST - 1}", {"validate": "list", "source": "=SupplierList", "error_message": "Pick a supplier from the Suppliers sheet."})
co.data_validation(f"D6:E{LAST - 1}", {"validate": "decimal", "criteria": ">=", "value": 0, "error_message": "An amount in euro, 0 or more."})

# ---- Invoices
text, mark, money, date = F(), F(indent=1), F(num_format=MONEY), F(num_format=DATE, align="left")
inv.write("A1", "Invoices received", title)
END = 3 + len(INVOICES)
inv.add_table(f"A3:F{END}", {"name": "Invoices", "style": "Table Style Light 9", "columns": [
    {"header": h, "format": f} for h, f in zip(["Date", "Invoice no", "Item ref", "Supplier", "Amount", "Paid"], [date, text, text, text, money, mark])]})
for i, (day, no, ref, supplier, amount, paid) in enumerate(INVOICES):
    n = 4 + i
    inv.write_datetime(f"A{n}", dt.datetime.fromisoformat(day), date)
    for col, v in zip("BCDF", (no, ref, supplier, paid)):
        inv.write_string(f"{col}{n}", v, mark if col == "F" else text)
    inv.write_number(f"E{n}", amount, money)
    if no in NOTES:
        inv.write_comment(f"B{n}", NOTES[no], {"author": "Project office"})
inv.freeze_panes(3, 0)
for cols, w in (("A:B", 13), ("C:C", 9), ("D:D", 18), ("E:E", 12), ("F:F", 8)):
    inv.set_column(cols, w)
inv.conditional_format(f"A4:F{END}", {"type": "formula", "criteria": '=$F4="No"', "format": amber})
inv.data_validation(f"A4:A{END}", {"validate": "date", "criteria": ">=", "value": dt.date(2026, 1, 1), "error_message": "A date in 2026 or later."})
inv.data_validation(f"D4:D{END}", {"validate": "list", "source": "=SupplierList"})
inv.data_validation(f"E4:E{END}", {"validate": "decimal", "criteria": ">", "value": 0})
inv.data_validation(f"F4:F{END}", {"validate": "list", "source": ["Yes", "No"]})

# ---- Suppliers
sup.write("A1", "Suppliers", title)
SEND = 3 + len(SUPPLIERS)
sup.add_table(f"A3:D{SEND}", {"name": "Suppliers", "style": "Table Style Light 9", "columns": [
    {"header": "Supplier", "format": text}, {"header": "Trade", "format": text}, {"header": "Contact", "format": text},
    {"header": "Ordered", "format": money, "formula": f"=SUMIFS(Costs!$E$5:$E${LAST},Costs!$C$5:$C${LAST},Suppliers[[#This Row],[Supplier]])"}]})
for i, s in enumerate(SUPPLIERS):
    for col, v in zip("ABC", s):
        sup.write_string(f"{col}{4 + i}", v, text)
    sup.write_formula(f"D{4 + i}", f"=SUMIFS(Costs!$E$5:$E${LAST},Costs!$C$5:$C${LAST},Suppliers[[#This Row],[Supplier]])", money, ordered.get(s[0], 0))
wb.define_name("SupplierList", f"=Suppliers!$A$4:$A${SEND}")
sup.freeze_panes(3, 0)
for cols, w in (("A:A", 18), ("B:B", 22), ("C:C", 16), ("D:D", 12)):
    sup.set_column(cols, w)

# ---- Overview
over.write("A1", "School renovation: overview", title)
over.write("A2", "Main contractor: Holm Bygg", small)
unpaid = sum(i[4] for i in INVOICES if i[5] == "No")
key, keym, keyn = F(bottom=4), F(bold=True, bottom=4, num_format=MONEY), F(bold=True, bottom=4, num_format="0")
for i, (label, f, v, fmt) in enumerate([
        ("Total forecast including contingency", "=TotalForecast", total[3], keym),
        ("Total budget including contingency", f"=Costs!D{T}", total[0], keym),
        ("Invoiced so far", "=SUM(Invoices[Amount])", before[2], keym),
        ("Of which not paid", '=SUMIFS(Invoices[Amount],Invoices[Paid],"No")', unpaid, keym),
        ("Items over budget", f'=COUNTIFS(Costs!$H$5:$H${LAST},"<0",Costs!$C$5:$C${LAST},"<>")', count, keyn)]):
    over.write(f"A{4 + i}", label, key)
    over.write_formula(f"B{4 + i}", f, fmt, v)
for i, h in enumerate(["Section", "Budget", "Forecast", "Variance"]):
    over.write(9, i, h, headnum if i else head)
for i, (name, row, s) in enumerate(subs):
    n = 11 + i
    over.write(f"A{n}", name, line["t"])
    for col, src, v, k in (("B", "D", s[0], "m"), ("C", "G", s[3], "m"), ("D", "H", s[4], "d")):
        over.write_formula(f"{col}{n}", f"=Costs!{src}{row}", line[k], v)
O = 11 + len(subs)
over.write(f"A{O}", "Total before contingency", tot["t"])
for col, v, k in zip("BCD", (before[0], before[3], before[4]), "mmd"):
    over.write_formula(f"{col}{O}", f"=SUM({col}11:{col}{O - 1})", tot[k], v)
over.conditional_format(f"D11:D{O}", {"type": "cell", "criteria": "<", "value": 0, "format": red})
over.set_column("A:A", 36)
over.set_column("B:D", 13)
over.freeze_panes(2, 0)
ch = wb.add_chart({"type": "column"})
for col, colour in (("B", "#8EA9DB"), ("C", "#1F3864")):
    ch.add_series({"name": f"=Overview!${col}$10", "categories": f"=Overview!$A$11:$A${O - 1}", "values": f"=Overview!${col}$11:${col}${O - 1}",
                   "fill": {"color": colour}})
ch.set_title({"name": "Budget and forecast by section", "name_font": {"size": 12}})
ch.set_legend({"position": "bottom"})
ch.set_y_axis({"num_format": "#,##0", "major_gridlines": {"visible": True, "line": {"color": "#D9D9D9"}}})
ch.set_size({"width": 540, "height": 300})
over.insert_chart(f"A{O + 4}", ch)
over.activate()
wb.close()
excel_saved(path)

book = types.SimpleNamespace(wb=openpyxl.load_workbook(path))
looks = {ws.title: {c.coordinate: Book.look(book, ws.title, c.coordinate) for row in ws.iter_rows() for c in row if type(c).__name__ != "MergedCell"}
         for ws in book.wb}
json.dump({"sections": SECTIONS, "invoices": INVOICES, "suppliers": SUPPLIERS, "notes": NOTES, "looks": looks,
           "colours": {"over": RED, "Invoiced": GREEN, "Planned": GREY, "unpaid": AMBER}}, open(truth, "w"))

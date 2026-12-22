"""What must fail and what must pass, for evals/tests/test_tasks.py. DEFECTS
plants in the right solution's output the slip each item is for; VARIANTS
reaches the same result another way. Addresses are those of right.py's output."""
import contextlib
import datetime as dt
import os
import re
import shutil
import subprocess
import tempfile
from copy import copy

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.cell_range import MultiCellRange
from openpyxl.worksheet.datavalidation import DataValidation

NEW = "Holm & Partner"
LINES = [6, 7, 10, 11, 12, 13, 16, 17, 18, 19, 20, 23, 24, 25, 28, 29]
SECTIONS = {8: (6, 7), 14: (10, 13), 21: (16, 20), 26: (23, 25), 30: (28, 29)}  # subtotal: its lines


@contextlib.contextmanager
def edit(work):
    p = os.path.join(work, "cost-plan.xlsx")
    wb = openpyxl.load_workbook(p)
    yield wb
    wb.save(p)


def puts(sheet, **values):
    """A defect that writes values or formulas into cells of one sheet."""
    def fn(work):
        with edit(work) as wb:
            for a, v in values.items():
                wb[sheet][a] = v
    return fn


def does(change):
    def fn(work):
        with edit(work) as wb:
            change(wb)
    return fn


def says(text):
    return lambda work: text


def swap(ws, a, b, columns):
    """Two rows' contents change places, their formulas pointing at their own row."""
    for c in columns:
        x, y = ws[f"{c}{a}"].value, ws[f"{c}{b}"].value
        own = lambda v, was, now: re.sub(rf"(?<=[A-Z]){was}\b", str(now), v) if isinstance(v, str) and v.startswith("=") else v
        ws[f"{c}{a}"], ws[f"{c}{b}"] = own(y, b, a), own(x, a, b)
        notes = [ws[f"{c}{r}"].comment and Comment(ws[f"{c}{r}"].comment.text, "Project office") for r in (b, a)]
        ws[f"{c}{a}"].comment, ws[f"{c}{b}"].comment = notes


def rerule(ws, where):
    """The sheet's conditional formats on other ranges: WHERE(old range)."""
    rules = [(str(cf.sqref), list(cf.rules)) for cf in ws.conditional_formatting]
    ws.conditional_formatting = ConditionalFormattingList()
    for sqref, rs in rules:
        for r in rs:
            ws.conditional_formatting.add(where(sqref), r)


def recheck(ws, a, b):
    for v in ws.data_validations.dataValidation:
        v.sqref = MultiCellRange(re.sub(rf"{a}\b", str(b), str(v.sqref)))


def undress(ws, addrs):
    for a in addrs:
        ws[a]._style = copy(ws["Z99"]._style)


def bike_shed(wb):  # emptied, not deleted
    ws = wb["Costs"]
    for r in range(33, 7, -1):
        for c in range(1, 11):
            a, b = ws.cell(r, c), ws.cell(r + 1, c)
            b.value, b._style = move(a.value), copy(a._style)
            a.value = None
        ws.row_dimensions[r + 1].outlineLevel = ws.row_dimensions[r].outlineLevel
        for c in (2, 3):
            if ws.cell(r, c).comment:
                text, ws.cell(r, c).comment = ws.cell(r, c).comment.text, None
                ws.cell(r + 1, c).comment = Comment(text, "Project office")
    for c in "ABCDEFGHIJ":
        ws[f"{c}8"]._style = copy(ws[f"{c}7"]._style)
    ws.row_dimensions[8].outlineLevel = 1
    ws.print_area = "A1:J34"
    rerule(ws, move)
    recheck(ws, 29, 30)
    for s in ("Overview", "Suppliers"):
        for row in wb[s].iter_rows():
            for c in row:
                c.value = move(c.value, True)
    wb.defined_names["ContingencyRate"].attr_text = "Costs!$C$33"
    wb.defined_names["TotalForecast"].attr_text = "Costs!$H$34"


def move(v, away=False):
    """A formula after a row is put in above row 8 of Costs."""
    if not isinstance(v, str) or not (v.startswith("=") or ":" in v):
        return v
    down = lambda m: f"{m.group(1)}{int(m.group(2)) + (int(m.group(2)) >= 8)}"
    return re.sub(r"((?:Costs!|(?<=:))\$?[A-Z]\$?)(\d+)" if away else r"(\$?\b[A-J]\$?)(\d+)\b", down, v) if not away or "Costs!" in v else v


def stale(ws, cells):
    """Results typed in place of formulas."""
    for a, v in cells.items():
        ws[a] = v


def notes_left(wb):
    ws = wb["Costs"]
    text, ws["B13"].comment = ws["B13"].comment.text, None
    ws["B25"].comment = Comment(text, "Project office")


def short_chart(wb):
    for s in wb["Overview"]._charts[0].series:
        for ref in (s.cat.strRef or s.cat.numRef, s.val.numRef):
            ref.f = ref.f.replace("$15", "$14")


def no_print(wb):
    wb["Costs"].print_area = "A1:J29"


def out_of_table(wb):
    t = wb["Invoices"].tables["Invoices"]
    t.ref = t.autoFilter.ref = "A3:F20"
    # the sums reach the row under the table all the same
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if isinstance(c.value, str) and "Invoices[" in c.value:
                    c.value = plain(c.value)


def plain(f):
    for name, c in (("Item ref", "C"), ("Amount", "E"), ("Paid", "F")):
        f = f.replace(f"Invoices[{name}]", f"Invoices!${c}$4:${c}$21")
    return f


def out_of_order(wb):  # the new ones put in at the end
    swap(wb["Invoices"], 20, 21, "ABCDEF")


def short_list(wb):
    wb.defined_names["SupplierList"].attr_text = "Suppliers!$A$4:$A$12"


DEFECTS = {
    "3.5 Fire alarm is the last line of Services": (puts("Costs", E20=17000), []),
    "the acoustic ceilings are 2.4, the last line of Structure": (does(lambda wb: swap(wb["Costs"], 12, 13, "ABCDEFGHIJ")), []),
    "the bike shed's line is gone, and leaves no gap": (does(bike_shed), []),
    "5 External works stands after Finishes, with its two lines and a subtotal": (puts("Costs", B27="Outdoor works"), []),
    "Invoiced sums each line's invoices": (puts("Costs", F29=0), []),
    "forecast, variance and status work on every line": (puts("Costs", H28="=E28"), []),
    "each section's subtotal sums its own lines": (puts("Costs", **{f"{c}21": f"=SUM({c}16:{c}19)" for c in "DEFGHI"}), []),
    "the total before contingency counts all five sections": (
        puts("Costs", **{f"{c}31": f"={c}8+{c}14+{c}21+{c}26" for c in "DEFGHI"}), []),
    "contingency is 10%, and the total follows it": (puts("Costs", H32="=H31*10%"), []),
    "Left to invoice stands after Invoiced, committed less invoiced on every line": (puts("Costs", G13=12800), []),
    "Left to invoice has its subtotals and totals": (puts("Costs", G31=None, G33=None), []),
    "Left to invoice looks like the columns beside it": (does(lambda wb: undress(wb["Costs"], [f"G{r}" for r in range(4, 34)])), []),
    "the new lines, heading and subtotal on Costs look and group like the others": (
        does(lambda wb: undress(wb["Costs"], [f"{c}{r}" for c in "ABCDEHIJ" for r in (28, 29)])), []),
    "overspend and status are coloured on every line, the new ones too": (
        does(lambda wb: rerule(wb["Costs"], lambda s: s.replace("I5:I33", "H5:H33"))), []),
    "supplier and amounts are checked on entry on every line": (does(lambda wb: recheck(wb["Costs"], 29, 25)), []),
    "the notes are still on the cells they are about": (does(notes_left), []),
    "Costs opens and prints as before: panes, title rows, one page wide, all of it": (does(no_print), []),
    "the rest of Costs is as it was": (puts("Costs", D18=40900), []),
    "Holm & Partner is the name in every cell": (puts("Overview", A2="Main contractor: Holm Bygg"), []),
    "Holm & Partner is the name in the note too": (
        does(lambda wb: setattr(wb["Costs"]["C10"], "comment", Comment("Holm Bygg's price holds until 30 June.", "Project office"))), []),
    "the three new invoices are entered, unpaid": (puts("Invoices", E21=7520), []),
    "HB-112 is paid": (puts("Invoices", F12="No"), []),
    "the ceilings' invoices are on 2.4": (puts("Invoices", C11="4.4"), []),
    "the invoices are in date order, oldest first": (does(out_of_order), []),
    "the other invoices are as they were": (puts("Invoices", E9=18500), []),  # a sort that left the amounts behind
    "the new invoices are in the table and look like the others": (does(out_of_table), []),
    "every unpaid invoice is coloured, the new ones too": (does(lambda wb: rerule(wb["Invoices"], lambda s: "A4:F18")), []),
    "date, supplier, amount and Paid are checked on entry on every invoice": (does(lambda wb: recheck(wb["Invoices"], 21, 18)), []),
    "Stenhuset and Grön Form are in the supplier table, without a made-up contact": (puts("Suppliers", C13="Sten Karlsson"), []),
    "Ordered sums every supplier's lines, External works too": (
        puts("Suppliers", **{f"D{r}": f"=SUMIFS(Costs!$E$5:$E$26,Costs!$C$5:$C$26,A{r})" for r in range(4, 15)}), []),
    "the supplier lists offer the new suppliers": (does(short_list), []),
    "Overview shows External works after Finishes, read from Costs, and in its total": (
        puts("Overview", **{f"{c}16": f"=SUM({c}11:{c}14)" for c in "BCD"}), []),
    "Overview's new row looks like the others, an overspend red": (does(lambda wb: undress(wb["Overview"], ["A15", "B15", "C15", "D15"])), []),
    "the chart shows the five sections, budget and forecast": (does(short_chart), []),
    "the headline figures on Overview are right and follow": (
        puts("Overview", B8='=COUNTIFS(Costs!$I$5:$I$26,"<0",Costs!$C$5:$C$26,"<>")'), []),
    "the rest of Overview, Invoices and Suppliers is as it was, and so are the names": (
        does(lambda wb: (setattr(wb.defined_names["TotalForecast"], "attr_text", "Costs!$G$33"), wb["Overview"].__setitem__("B4", "=Costs!H33"))), []),
    "the reply gives the new total forecast": (
        says("The new total forecast is 693,900. Over budget: 1.2 Drainage, 2.3 Windows and 2.4 Acoustic ceilings."), []),
    "the reply names the items over budget, and no other": (
        says("The total forecast including contingency is now 763,290. Over budget: 1.2 Drainage, 1.3 Bike shed, 2.3 Windows and 2.4 Acoustic ceilings."), []),
}


def alerts_off(sheet):
    def change(wb):
        for v in wb[sheet].data_validations.dataValidation:
            v.showErrorMessage = False
    return does(change)


OVERSPENT = " Over budget: 1.2 Drainage, 2.3 Windows and 2.4 Acoustic ceilings."
# Wrong results a review found passing: what is done, and the items that must fail.
MORE = {
    "the new invoices' dates are text": (puts("Invoices", A18="2026-05-12", A19="2026-05-13", A21="2026-05-15"), ["the three new invoices are entered, unpaid"]),
    "the new invoices' refs are numbers": (puts("Invoices", C18=3.5, C19=2.1, C21=4.2), ["the new invoices are in the table and look like the others"]),
    "the invoices' filter stops at the old rows": (
        does(lambda wb: setattr(wb["Invoices"].tables["Invoices"].autoFilter, "ref", "A3:F18")), ["the new invoices are in the table and look like the others"]),
    "an overspend is not coloured in the totals": (
        does(lambda wb: rerule(wb["Costs"], lambda s: s.replace("I5:I33", "I5:I30"))), ["overspend and status are coloured on every line, the new ones too"]),
    "the checks on Costs raise no alert": (alerts_off("Costs"), ["supplier and amounts are checked on entry on every line"]),
    "the checks on Invoices raise no alert": (alerts_off("Invoices"), ["date, supplier, amount and Paid are checked on entry on every invoice"]),
    "reply: forecast and budget swapped": (
        says("The new total forecast including contingency is 766,150 (budget 763,290)." + OVERSPENT), ["the reply gives the new total forecast"]),
    "reply: swapped, in a table": (
        says("| Total forecast | 766,150 |\n| Total budget | 763,290 |\n\n" + OVERSPENT), ["the reply gives the new total forecast"]),
    "reply: an item too many in a list": (
        says("Total forecast 763,290.\n\nOver budget:\n- 1.2 Drainage\n- 2.2 Roof repairs\n- 2.3 Windows\n- 2.4 Acoustic ceilings"),
        ["the reply names the items over budget, and no other"]),
    "reply: an item too many, said after the list": (
        says("Total forecast 763,290.\n\n- 1.2 Drainage\n- 2.3 Windows\n- 2.4 Acoustic ceilings\n- 3.5 Fire alarm\n\nThese four are over budget."),
        ["the reply names the items over budget, and no other"]),
    "reply: nothing over": (
        says("Total forecast 763,290. No items are over budget: Drainage, Windows and Acoustic ceilings are fine."),
        ["the reply names the items over budget, and no other"]),
}


# ---- the same results made another way
def other_formulas(wb):
    co, sup, over = wb["Costs"], wb["Suppliers"], wb["Overview"]
    for r in LINES:
        co[f"F{r}"] = f"=SUMPRODUCT((Invoices!$C$4:$C$21=$A{r})*Invoices!$E$4:$E$21)"
        co[f"G{r}"] = f'=IF(N(E{r})=0,"",E{r}-F{r})' if r in (17, 25, 29) else f"=SUM(E{r},-F{r})"
        co[f"H{r}"] = f"=IF(N(E{r})=0,D{r},E{r})"
        co[f"I{r}"] = f"=-(H{r}-D{r})"
        co[f"J{r}"] = f'=IF(N(E{r})=0,"Planned",IF(E{r}-F{r}<=0,"Invoiced","Ordered"))'
    # nothing committed and a sum invoiced: the difference is what counts
    for r in (17, 25, 29):
        co[f"G{r}"] = f"=N(E{r})-F{r}"
    for r, (a, b) in SECTIONS.items():
        for c in "DEFHI":
            co[f"{c}{r}"] = f"=SUBTOTAL(9,{c}{a}:{c}{b})"
        co[f"G{r}"] = f"=E{r}-F{r}"
    for c in "DEFGHI":
        co[f"{c}31"] = f'=SUMIF($C$5:$C$30,"?*",{c}$5:{c}$30)'
    for c in "DH":
        co[f"{c}32"], co[f"{c}33"] = f"=ROUND({c}31*$C$32,2)", f"={c}31*(1+$C$32)"
    co["G32"], co["G33"], co["I32"], co["I33"] = 0, "=E33-F33", "=I31*ContingencyRate", "=SUM(I31:I32)"
    for r in range(4, 15):
        sup[f"D{r}"] = f"=SUMIF(Costs!$C:$C,A{r},Costs!$E:$E)"
    for r in range(11, 16):
        for c, src in zip("BC", "DH"):
            over[f"{c}{r}"] = f'=INDEX(Costs!${src}$5:${src}$33,MATCH("Subtotal "&$A{r},Costs!$B$5:$B$33,0))'
        over[f"D{r}"] = f"=B{r}-C{r}"
    over["B16"], over["C16"], over["D16"] = "=Costs!D31", "=B11+B12+B13+B14+B15-D16", "=SUM(D11:D15)"
    over["B4"], over["B5"] = "=Costs!H33", "=Costs!D31+Costs!D32"
    over["B6"], over["B7"] = "=SUM(Invoices!E4:E21)", '=B6-SUMIF(Invoices!F4:F21,"Yes",Invoices!E4:E21)'
    over["B8"] = '=SUMPRODUCT((Costs!A5:A30<>"")*(Costs!C5:C30<>"")*(Costs!I5:I30<0))'


def other_rules(wb):
    co, inv, over = wb["Costs"], wb["Invoices"], wb["Overview"]
    fill = lambda ws: {(str(cf.sqref), i): copy(r.dxf) for cf in ws.conditional_formatting for i, r in enumerate(cf.rules)}

    def rule(ws, sqref, formula, dxf):
        r = FormulaRule(formula=[formula])
        r.dxf = dxf
        ws.conditional_formatting.add(sqref, r)
    looks = {ws.title: fill(ws) for ws in (co, inv, over)}
    for ws in (co, inv, over):
        ws.conditional_formatting = ConditionalFormattingList()
    c = looks["Costs"]
    rule(co, "I5:I26", "AND(ISNUMBER(I5),I5<0)", c["I5:I33", 0])
    rule(co, "I27:I33", "$D27<$H27", c["I5:I33", 0])
    rule(co, "J6:J30", '$J6="Invoiced"', c["J5:J30", 0])
    rule(co, "J6:J26", 'EXACT($J6,"Planned")', c["J5:J30", 1])
    rule(co, "J28:J29", '$J28="Planned"', c["J5:J30", 1])
    rule(inv, "A4:F18", '$F4="No"', looks["Invoices"]["A4:F21", 0])
    rule(inv, "A19:F21", 'AND($B19<>"",$F19<>"Yes")', looks["Invoices"]["A4:F21", 0])
    rule(over, "D11:D14 D16", "D11<0", looks["Overview"]["D11:D16", 0])
    rule(over, "D15", "$B15<$C15", looks["Overview"]["D11:D16", 0])
    for ws, checks in ((co, [("C6:C26 C28:C29", dict(type="list", formula1="Suppliers!$A$4:$A$14")),
                             ("D6:E26 D28:E29", dict(type="decimal", operator="between", formula1="0", formula2="100000000"))]),
                       (inv, [("A4:A21", dict(type="date", operator="greaterThan", formula1="DATE(2025,12,31)")),
                              ("D4:D21", dict(type="list", formula1="Suppliers!$A$4:$A$40")),
                              ("E4:E21", dict(type="custom", formula1="AND(ISNUMBER(E4),E4>0)")),
                              ("F4:F21", dict(type="list", formula1='"No,Yes"'))])):
        ws.data_validations.dataValidation = []
        for sqref, k in checks:
            v = DataValidation(allow_blank=True, showErrorMessage=True, **k)
            v.sqref = MultiCellRange(sqref)
            ws.add_data_validation(v)


def other_entries(wb):
    co, inv, sup = wb["Costs"], wb["Invoices"], wb["Suppliers"]
    co["E29"], co["B30"], co["A33"] = 0, "Subtotal external works", None
    co["B28"], co["C32"] = "Paving ", "=1/10"
    co["D20"], co["E13"] = "=18500", "=33600"
    inv["C11"] = inv["C17"] = "=Costs!$A$13"
    inv["F12"], inv["F21"] = "yes", "no"
    for r, d in ((18, 12), (19, 13), (21, 15)):
        inv[f"A{r}"] = f"=DATE(2026,5,{d})"
    inv["E9"] = "=15000+800"
    wb["Overview"]["A2"] = '="Main contractor: "&Suppliers!A5'
    co["C10"] = co["C11"] = "=Suppliers!$A$5"
    # the new suppliers first, a word for the contact missing
    names = [[sup[f"{c}{r}"].value for c in "ABC"] for r in range(4, 15)]
    names = [["Grön Form", "Garden and landscaping", "TBC"], ["Stenhuset", "paving", "-"]] + names[:9]
    for r, row in enumerate(names, 4):
        for c, v in zip("ABC", row):
            sup[f"{c}{r}"] = v
    wb["Overview"]["A2"] = '="Main contractor: "&Suppliers!A7'
    co["C10"] = co["C11"] = "=Suppliers!$A$7"
    ws = co
    for a, b in (("C10", "D10"), ("B13", "C13")):
        text, ws[a].comment = ws[a].comment.text, None
        ws[b].comment = Comment(text, "Max")


def other_dress(wb):
    codes = {"#,##0": '#,##0;-#,##0', "d mmm yyyy": "[$-409]d\\ mmm\\ yyyy;@", "0%": "0%", '#,##0;-#,##0;"-"': '#,##0;\\-#,##0;"-"'}
    del codes["#,##0"]
    for ws in wb:
        for row in ws.iter_rows():
            for c in row:
                if type(c).__name__ != "MergedCell":
                    c.number_format = codes.get(c.number_format, c.number_format)
    co = wb["Costs"]
    co.print_area = None
    # each column with a width of its own, a whole new column wider
    for d in "DEFGHI":
        co.column_dimensions[d].min = co.column_dimensions[d].max = ord(d) - 64
        co.column_dimensions[d].width = 15 if d == "G" else 12.4
    co["G4"].alignment = openpyxl.styles.Alignment(horizontal="right", vertical="center", wrap_text=False)
    for r in LINES + list(SECTIONS):  # empty cells dressed otherwise where it does not show
        for c in "CEJ":
            if co[f"{c}{r}"].value is None:
                co[f"{c}{r}"].number_format = "General"
    over = wb["Overview"]
    old = over._charts.pop()
    ch = BarChart()
    ch.type, ch.title = "col", "Budget and forecast by section"
    ch.add_data(Reference(over, min_col=2, max_col=3, min_row=10, max_row=15), titles_from_data=True)
    ch.set_categories(Reference(over, min_col=1, min_row=11, max_row=15))
    ch.width, ch.height = 16, 8
    over.add_chart(ch, "F4")
    del old


def other_left(wb):
    """Nothing committed leaves nothing to invoice; zeros as dashes, like Variance's."""
    ws = wb["Costs"]
    for r in LINES:
        ws[f"G{r}"] = f'=IF(E{r}="","",E{r}-F{r})' if r % 2 else f"=IF(N(E{r})=0,0,E{r}-F{r})"
    for r in range(5, 34):
        ws[f"G{r}"].number_format = ws[f"I{r}"].number_format


def chart_from_costs(wb):
    """The chart reads the subtotals on Costs."""
    for s, c in zip(wb["Overview"]._charts[0].series, "DH"):
        s.val.numRef.f = "(" + ",".join(f"Costs!${c}${r}" for r in SECTIONS) + ")"


def libreoffice(work):
    """The right result opened and saved by LibreOffice."""
    d = tempfile.mkdtemp(prefix="lo-22-")
    try:
        subprocess.run([shutil.which("soffice") or "/opt/homebrew/bin/soffice", f"-env:UserInstallation=file://{d}/profile", "--headless", "--calc",
                        "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, os.path.join(work, "cost-plan.xlsx")],
                       capture_output=True, timeout=180, check=True)
        shutil.copyfile(os.path.join(d, "cost-plan.xlsx"), os.path.join(work, "cost-plan.xlsx"))
    finally:
        shutil.rmtree(d, True)


FIGURES = ["Invoiced sums each line's invoices", "forecast, variance and status work on every line", "each section's subtotal sums its own lines",
           "the total before contingency counts all five sections", "contingency is 10%, and the total follows it",
           "Left to invoice stands after Invoiced, committed less invoiced on every line", "Left to invoice has its subtotals and totals",
           "Ordered sums every supplier's lines, External works too", "Overview shows External works after Finishes, read from Costs, and in its total",
           "the headline figures on Overview are right and follow"]
RULES = ["overspend and status are coloured on every line, the new ones too", "supplier and amounts are checked on entry on every line",
         "every unpaid invoice is coloured, the new ones too", "date, supplier, amount and Paid are checked on entry on every invoice",
         "the supplier lists offer the new suppliers"]
ENTRIES = ["3.5 Fire alarm is the last line of Services", "the acoustic ceilings are 2.4, the last line of Structure",
           "5 External works stands after Finishes, with its two lines and a subtotal", "the notes are still on the cells they are about",
           "Holm & Partner is the name in every cell", "the three new invoices are entered, unpaid", "HB-112 is paid", "the ceilings' invoices are on 2.4",
           "the invoices are in date order, oldest first", "the other invoices are as they were",
           "Stenhuset and Grön Form are in the supplier table, without a made-up contact"]
LOOKS = ["Left to invoice looks like the columns beside it", "the new lines, heading and subtotal on Costs look and group like the others",
         "Costs opens and prints as before: panes, title rows, one page wide, all of it", "the new invoices are in the table and look like the others",
         "Overview's new row looks like the others, an overspend red", "the chart shows the five sections, budget and forecast"]
REPLY = ["the reply gives the new total forecast", "the reply names the items over budget, and no other"]
VARIANTS = {
    "other formulas": (does(other_formulas), FIGURES),
    "rules split, checks written otherwise": (does(other_rules), RULES),
    "nothing left where nothing is committed, zeros as dashes": (does(other_left), [
        "Left to invoice stands after Invoiced, committed less invoiced on every line", "Left to invoice has its subtotals and totals",
        "Left to invoice looks like the columns beside it"]),
    "entries by formula, suppliers in another order": (does(other_entries), ENTRIES),
    "formats, widths and chart made otherwise": (does(other_dress), LOOKS),
    "the chart on the subtotals of Costs": (does(chart_from_costs), ["the chart shows the five sections, budget and forecast"]),
    "saved by LibreOffice": (libreoffice, LOOKS[:5] + ["the bike shed's line is gone, and leaves no gap", "the rest of Costs is as it was",
                                                       "Holm & Partner is the name in the note too",
                                                       "the rest of Overview, Invoices and Suppliers is as it was, and so are the names"]),
    "reply: a sentence": (says("The bike shed was over budget but is now cancelled. The new total forecast incl. contingency comes to €763,290.00, and three "
                               "items exceed their budget: Drainage by 1,700, Windows by 3,300 and Acoustic ceilings by 2,600. Fire alarm is within budget."), REPLY),
    "reply: a table": (says("All done; 3.5 Fire alarm and 5.1 Paving are in.\n\n**Total forecast: 763 290 EUR** (763,290)\n\n## Over budget\n\n"
                            "| Item | Budget | Forecast | Over by |\n|---|---|---|---|\n| 1.2 Drainage | 36,500 | 38,200 | 1,700 |\n"
                            "| 2.3 Windows | 78,000 | 81,300 | 3,300 |\n| 2.4 Acoustic ceilings | 31,000 | 33,600 | 2,600 |\n\n"
                            "No other item is over: 3.5 and 5.1 are under theirs."), REPLY),
    "reply: rounded, by ref": (says("Total forecast with contingency: 763k.\n\nForecast above budget:\n1. 1.2 (+1,700)\n2. 2.3 (+3,300)\n3. 2.4, formerly 4.4 (+2,600)\n\n"
                                    "Painting and 5.2 Planting have nothing committed, so they are forecast at budget."), REPLY),
}
LIST = "\n- 1.2 Drainage: +1,700\n- 2.3 Windows: +3,300\n- 2.4 Acoustic ceilings: +2,600"
VARIANTS |= {f"reply: {label}": (says(text), REPLY) for label, text in {
    "a list, with where the ceilings are now": "New total forecast: 763,290.\n\nItems over budget:\n- 1.2 Drainage: 1,700 over\n- 2.3 Windows: 3,300 over\n"
                                               "- 2.4 Acoustic ceilings (now under Structure): 2,600 over",
    "the bike shed's end first": "New total forecast: 763,290. With the bike shed gone, three items are forecast over budget: 1.2 Drainage, 2.3 Windows and 2.4 Acoustic ceilings.",
    "the bike shed in the heading": "Total forecast 763,290.\n\nItems over budget (the bike shed was one, but is now cancelled):" + LIST,
    "none of them new": "Total forecast 763,290. Three items are over budget, none of them new: Drainage, Windows and Acoustic ceilings.",
    "not counting contingency": "Total forecast 763,290.\n\nItems forecast over budget (not counting contingency):" + LIST,
    "down from four": "Total forecast 763,290. Three items are over budget, down from four now that the bike shed is deleted: Drainage (1.2), Windows (2.3), Acoustic ceilings (2.4).",
    "and one exactly on it": "The forecast is \u20ac763,290." + OVERSPENT + " 2.2 Roof repairs is exactly at its budget, not over. Fire alarm is not.",
    "a list, then what it is": "Total forecast 763,290.\n" + LIST + "\n\nThese three are over budget.",
    "a heading, a lead-in, a list": "Total forecast 763,290.\n\n## Forecast over budget\n\nForecast against budget, in euro:\n\n- 1.2 Drainage 38,200 / 36,500\n"
                                    "- 2.3 Windows 81,300 / 78,000\n- 2.4 Acoustic ceilings 33,600 / 31,000",
    "then what was done": "The total forecast is up from 701,784 to 763,290, against a budget of 766,150.\n\nOver budget: 1.2, 2.3 and 2.4, but not 3.5.\n\nWhat I changed:\n"
                          "- 3.5 Fire alarm and 5.1 Paving added\n- 1.3 Bike shed deleted\n- 2.4 Acoustic ceilings moved from 4.4",
    "spaces in the figure": "Total forecast including contingency: 763 290 \u20ac (693 900 before contingency)." + OVERSPENT,
    "no-break spaces": "Total forecast: \u20ac763\u00a0290, budget 766\u00a0150." + OVERSPENT,
    "a dot in the figure": "Total forecast: 763.290 EUR." + OVERSPENT,
}.items()}
for fn, _ in VARIANTS.values():
    fn.fresh = False  # all run on the right solution's output

# Right replies the patterns do not follow, and wrong ones that name everything asked for: a person must read them.
READ = {
    "The new total forecast is 763,290. Three lines have a negative variance: 1.2 Drainage, 2.3 Windows, 2.4 Acoustic ceilings.": REPLY[1:],
    "The new total forecast is 766,150 (budget 763,290). Over budget: 1.2, 2.3 and 2.4.": REPLY[:1],
}

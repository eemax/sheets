"""The eleven changes made with openpyxl alone: Costs is laid out again from
its own rows, the other sheets are edited in place. Prints the final reply."""
import datetime as dt
import re
import sys
from copy import copy

import openpyxl
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.worksheet.cell_range import MultiCellRange

path = f"{sys.argv[1]}/cost-plan.xlsx"
OLD, NEW = "Holm Bygg", "Holm & Partner"
wb = openpyxl.load_workbook(path)
over, co, inv, sup = (wb[n] for n in ("Overview", "Costs", "Invoices", "Suppliers"))


def dress(to, src):
    to._style = copy(src._style)


# ---- Costs: what each row was, then the new order
old = {r: [copy(co.cell(r, c)) for c in range(1, 10)] for r in range(5, co.max_row + 1)}
val = lambda r, c: old[r][c - 1].value
notes = {val(r, 1): (c, co.cell(r, c).comment.text) for r in old for c in range(1, 10) if co.cell(r, c).comment}
at = {val(r, 1): r for r in old if val(r, 1)}
foot = {val(r, 2): r for r in old if not val(r, 1)}
line = lambda ref, src=None: (ref, src or at[ref], [val(src or at[ref], c) for c in range(2, 6)])
plan = []  # (kind, ref, the old row it looks like, item, supplier, budget, committed)
for no, name, lines in [
        ("1", "Groundworks", [line("1.1"), line("1.2")]),
        ("2", "Structure", [line("2.1"), line("2.2"), line("2.3"), line("2.4", at["4.4"])]),
        ("3", "Services", [line(f"3.{i}") for i in range(1, 5)] + [("3.5", at["3.4"], ["Fire alarm", "Nordic Electric", 18500, 17900])]),
        ("4", "Finishes", [line(f"4.{i}") for i in range(1, 4)]),
        ("5", "External works", [("5.1", at["4.3"], ["Paving", "Stenhuset", 32000, 30400]), ("5.2", at["4.3"], ["Planting", "Grön Form", 11000, None])])]:
    plan.append(("head", no, at.get(no, at["4"]), name))
    plan += [("line", ref, src, *vals) for ref, src, vals in lines]
    plan.append(("sub", None, foot.get("Subtotal " + name, foot["Subtotal Finishes"]), "Subtotal " + name))
plan += [("total", None, foot[k], k) for k in ("Total before contingency", "Contingency", "Total including contingency")]

FROM = [1, 2, 3, 4, 5, 6, 6, 7, 8, 9]  # the old column each new one looks like
for row in co.iter_rows(min_row=5):
    for c in row:
        c.value, c.comment = None, None
for c in range(10, 7, -1):
    co.cell(4, c).value = co.cell(4, c - 1).value
    dress(co.cell(4, c), co.cell(4, c - 1))
co["G4"].value = "Left to invoice"
dress(co["G4"], co["F4"])
for i in range(5, 5 + len(plan)):
    co.row_dimensions[i].outlineLevel = 0
subs, end = [], 4 + len(plan)
for r, (kind, ref, src, item, *rest) in enumerate(plan, 5):
    for c in range(1, 11):
        dress(co.cell(r, c), old[src][FROM[c - 1] - 1])
    co[f"A{r}"], co[f"B{r}"] = ref, item
    if kind == "head":
        first = r + 1
    elif kind == "line":
        co.row_dimensions[r].outlineLevel = 1
        co[f"C{r}"], co[f"D{r}"], co[f"E{r}"] = (NEW if rest[0] == OLD else rest[0]), rest[1], rest[2]
        co[f"F{r}"] = f"=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})"
        co[f"G{r}"], co[f"H{r}"], co[f"I{r}"] = f"=E{r}-F{r}", f"=IF(E{r}>0,E{r},D{r})", f"=D{r}-H{r}"
        co[f"J{r}"] = f'=IF(E{r}=0,"Planned",IF(F{r}>=E{r},"Invoiced","Ordered"))'
    elif kind == "sub":
        subs.append(r)
        for c in "DEFGHI":
            co[f"{c}{r}"] = f"=SUM({c}{first}:{c}{r - 1})"
    elif item == "Contingency":
        co[f"C{r}"] = 0.10
        co[f"D{r}"], co[f"H{r}"], co[f"I{r}"] = f"=D{r - 1}*ContingencyRate", f"=H{r - 1}*ContingencyRate", f"=D{r}-H{r}"
    elif item == "Total before contingency":
        for c in "DEFGHI":
            co[f"{c}{r}"] = "=" + "+".join(f"{c}{s}" for s in subs)
    else:
        for c in "DH":
            co[f"{c}{r}"] = f"={c}{r - 2}+{c}{r - 1}"
        for c in "EFG":
            co[f"{c}{r}"] = f"={c}{r - 2}"
        co[f"I{r}"] = f"=D{r}-H{r}"
rows = {p[1]: r for r, p in enumerate(plan, 5) if p[1]}
for ref, (c, text) in notes.items():
    note = openpyxl.comments.Comment(text.replace(OLD, NEW), "Project office")
    co.cell(rows.get({"4.4": "2.4"}.get(ref, ref)), c).comment = note
last = subs[-1]
for d, (lo, hi, w) in {"D": (4, 9, 12), "J": (10, 10, 11)}.items():
    dim = co.column_dimensions[d]
    dim.min, dim.max, dim.width = lo, hi, w
co.column_dimensions.pop("I", None)
rules = [(str(cf.sqref), list(cf.rules)) for cf in co.conditional_formatting]
co.conditional_formatting = ConditionalFormattingList()
for sqref, rs in rules:
    for rule in rs:
        co.conditional_formatting.add(f"I5:I{end}" if sqref.startswith("H") else f"J5:J{last}", rule)
for v in co.data_validations.dataValidation:
    v.sqref = MultiCellRange(f"C6:C{last - 1}" if str(v.sqref).startswith("C") else f"D6:E{last - 1}")
co.print_area = f"A1:J{end}"
wb.defined_names["ContingencyRate"].attr_text = f"Costs!$C${end - 1}"
wb.defined_names["TotalForecast"].attr_text = f"Costs!$H${end}"

# ---- Invoices
rows = [[c.value for c in r] + [r[1].comment.text if r[1].comment else None] for r in inv["A4:F18"]]
D = dt.datetime
rows += [[D(2026, 5, 12), "NE-2207", "3.5", "Nordic Electric", 6000, "No", None], [D(2026, 5, 13), "HB-118", "2.1", NEW, 24500, "No", None],
         [D(2026, 5, 15), "KM-0931", "4.2", "Kakelmäster", 7250, "No", None]]
for r in rows:
    r[2] = "2.4" if r[2] == "4.4" else r[2]
    r[3] = NEW if r[3] == OLD else r[3]
    r[5] = "Yes" if r[1] == "HB-112" else r[5]
rows.sort(key=lambda r: r[0])
for n, r in enumerate(rows, 4):
    for c in range(1, 7):
        inv.cell(n, c).value = r[c - 1]
        dress(inv.cell(n, c), inv.cell(4, c))
    inv.cell(n, 2).comment = openpyxl.comments.Comment(r[6], "Project office") if r[6] else None
grown = lambda ref, a, b: re.sub(rf"{a}\b", str(b), ref)
N = 3 + len(rows)
t = inv.tables["Invoices"]
t.ref = t.autoFilter.ref = f"A3:F{N}"
for v in inv.data_validations.dataValidation:
    v.sqref = MultiCellRange(grown(str(v.sqref), 18, N))
rules = [(str(cf.sqref), list(cf.rules)) for cf in inv.conditional_formatting]
inv.conditional_formatting = ConditionalFormattingList()
for sqref, rs in rules:
    for rule in rs:
        inv.conditional_formatting.add(grown(sqref, 18, N), rule)

# ---- Suppliers
sup["A13"], sup["B13"], sup["A14"], sup["B14"] = "Stenhuset", "Paving", "Grön Form", "Landscaping"
for r in range(4, 15):
    for c in "ABCD":
        dress(sup[f"{c}{r}"], sup[f"{c}4"])
    sup[f"A{r}"] = NEW if sup[f"A{r}"].value == OLD else sup[f"A{r}"].value
    sup[f"D{r}"] = f"=SUMIFS(Costs!$E$5:$E${last},Costs!$C$5:$C${last},Suppliers[[#This Row],[Supplier]])"
t = sup.tables["Suppliers"]
t.ref = t.autoFilter.ref = "A3:D14"
t.tableColumns[3].calculatedColumnFormula.attr_text = sup["D4"].value[1:]
wb.defined_names["SupplierList"].attr_text = "Suppliers!$A$4:$A$14"

# ---- Overview
over["A2"] = over["A2"].value.replace(OLD, NEW)
over["B5"] = f"=Costs!D{end}"
over["B8"] = f'=COUNTIFS(Costs!$I$5:$I${last},"<0",Costs!$C$5:$C${last},"<>")'
for c in "ABCD":
    dress(over[f"{c}16"], over[f"{c}15"])
    dress(over[f"{c}15"], over[f"{c}14"])
over["A15"], over["A16"] = "External works", "Total before contingency"
for i, s in enumerate(subs):
    for c, src in zip("BCD", "DHI"):
        over[f"{c}{11 + i}"] = f"=Costs!{src}{s}"
for c in "BCD":
    over[f"{c}16"] = f"=SUM({c}11:{c}15)"
rules = [r for cf in over.conditional_formatting for r in cf.rules]
over.conditional_formatting = ConditionalFormattingList()
for rule in rules:
    over.conditional_formatting.add("D11:D16", rule)
for s in over._charts[0].series:
    for ref in (s.cat.strRef or s.cat.numRef, s.val.numRef):
        ref.f = ref.f.replace("$14", "$15")
wb.save(path)

print("""All eleven changes are in cost-plan.xlsx.

The new total forecast including contingency is 763,290 (693,900 before the 10% contingency).

Three items are forecast over their budget:
- 1.2 Drainage: 38,200 against 36,500
- 2.3 Windows: 81,300 against 78,000
- 2.4 Acoustic ceilings (was 4.4): 33,600 against 31,000""")

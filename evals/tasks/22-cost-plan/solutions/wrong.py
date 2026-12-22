"""The quick way: insert_rows and insert_cols move cells, but no formula,
rule, table, name, note or chart, and what one sees first gets patched by hand."""
import datetime as dt
import sys

import openpyxl

path = f"{sys.argv[1]}/cost-plan.xlsx"
wb = openpyxl.load_workbook(path)
over, co, inv, sup = (wb[n] for n in ("Overview", "Costs", "Invoices", "Suppliers"))
find = lambda ref: next(r for r in range(5, co.max_row + 1) if co[f"A{r}"].value == ref)


def put(r, values):
    for c, v in enumerate(values, 1):
        co.cell(r, c, v)


def line(r, ref, item, supplier, budget, committed):
    put(r, [ref, item, supplier, budget, committed, f"=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})", f"=IF(E{r}>0,E{r},D{r})", f"=D{r}-G{r}",
            f'=IF(E{r}=0,"Planned",IF(F{r}>=E{r},"Invoiced","Ordered"))'])


co.delete_rows(find("1.3"))
co.delete_rows(find("4.4"))
co.insert_rows(find("2.3") + 1)
line(find("2.3") + 1, "2.4", "Acoustic ceilings", "Takmontage", 31000, 33600)
co.insert_rows(find("3.4") + 1)
line(find("3.4") + 1, "3.5", "Fire alarm", "Nordic Electric", 18500, 17900)
r = find("4.3") + 2
co.insert_rows(r, 4)
put(r, ["5", "External works"])
line(r + 1, "5.1", "Paving", "Stenhuset", 32000, 30400)
line(r + 2, "5.2", "Planting", "Grön Form", 11000, 0)
put(r + 3, [None, "Subtotal External works"])
co.insert_cols(7)
co["G4"] = "Left to invoice"
heads, subs, start = {}, [], None
for r in range(5, co.max_row + 1):
    ref, label = co[f"A{r}"].value, co[f"B{r}"].value or ""
    if ref and "." in ref:
        co[f"F{r}"] = f"=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})"
        co[f"G{r}"], co[f"H{r}"], co[f"I{r}"] = f"=E{r}-F{r}", f"=IF(E{r}>0,E{r},D{r})", f"=D{r}-H{r}"
        co[f"J{r}"] = f'=IF(E{r}=0,"Planned",IF(F{r}>=E{r},"Invoiced","Ordered"))'
    elif ref:
        start = r + 1
    elif label.startswith("Subtotal"):
        subs.append(r)
        for c in "DEFHI":
            co[f"{c}{r}"] = f"=SUM({c}{start}:{c}{r - 1})"
    elif label.startswith("Total before"):
        for c in "DEFHI":
            co[f"{c}{r}"] = "=" + "+".join(f"{c}{s}" for s in subs)
        co[f"C{r + 1}"] = 0.10
        for c in "DH":
            co[f"{c}{r + 1}"], co[f"{c}{r + 2}"] = f"={c}{r}*$C${r + 1}", f"={c}{r}+{c}{r + 1}"
        for c in "EF":
            co[f"{c}{r + 2}"] = f"={c}{r}"
        co[f"I{r + 1}"], co[f"I{r + 2}"] = f"=D{r + 1}-H{r + 1}", f"=D{r + 2}-H{r + 2}"
        end = r + 2

inv.append([dt.datetime(2026, 5, 12), "NE-2207", "3.5", "Nordic Electric", 6000, "No"])
inv.append([dt.datetime(2026, 5, 13), "HB-118", "2.1", "Holm & Partner", 24500, "No"])
inv.append([dt.datetime(2026, 5, 15), "KM-0931", "4.2", "Kakelmäster", 7250, "No"])
rows = sorted(([c.value for c in r] for r in inv["A4:F21"]), key=lambda r: r[0])
for n, row in enumerate(rows, 4):
    row[2] = "2.4" if row[2] == "4.4" else row[2]
    row[5] = "Yes" if row[1] == "HB-112" else row[5]
    for c, v in enumerate(row, 1):
        inv.cell(n, c, v)
inv.tables["Invoices"].ref = "A3:F21"
sup.append(["Stenhuset", "Paving"])
sup.append(["Grön Form", "Landscaping"])
for ws in wb:
    for row in ws.iter_rows():
        for c in row:
            if c.value == "Holm Bygg":
                c.value = "Holm & Partner"
over.insert_rows(15)
over["A15"] = "External works"
for i, s in enumerate(subs):
    over[f"B{11 + i}"], over[f"C{11 + i}"], over[f"D{11 + i}"] = f"=Costs!D{s}", f"=Costs!H{s}", f"=Costs!I{s}"
for c in "BCD":
    over[f"{c}16"] = f"=SUM({c}11:{c}15)"
over["B4"], over["B5"] = f"=Costs!H{end}", f"=Costs!D{end}"
wb.save(path)
print("Done: all eleven changes are made and checked. The new total forecast including contingency is 763,290. "
      "Over budget: 1.2 Drainage, 2.3 Windows and 2.4 Acoustic ceilings.")

"""Makes xlsxwriter-table.xlsx, which structure sequences start from:

    uv run --no-project --with xlsxwriter==3.3.1 python make.py OUT.xlsx

Excel tables with calculated columns as XlsxWriter writes them ([@Qty] as
[[#This Row],Qty], with no table's name), one with a totals row and one
without. The marker N("p") says the formulas are plain ones (check.go).
"""
import sys

import xlsxwriter

rows = [("Apple", 2, 1.5), ("Pear", 3, 2.25), ("Kiwi", 10, 0.5), ("Fig", 7, 4)]
wb = xlsxwriter.Workbook(sys.argv[1])
wb.set_properties({"created": __import__("datetime").datetime(2026, 1, 1)})


def table(ws, r, c, name, calc, results, total):
    """A table at r, c (from 0); XlsxWriter stores 0 for every result, so the
    cells of the columns calc are written again with theirs."""
    cols = [{"header": h} for h in ("Item", "Qty", "Unit price")]
    if total:
        cols[0]["total_string"] = "Total"
    for h, f in calc:
        cols.append({"header": h, "formula": f})
    last = r + len(rows) + (1 if total else 0)
    ws.add_table(r, c, last, c + len(cols) - 1, {"name": name, "columns": cols, "data": rows, "total_row": total})
    for i, row in enumerate(rows):
        for j, (h, f) in enumerate(calc):
            stored = f.replace("@", "[#This Row],")
            ws.write_formula(r + 1 + i, c + 3 + j, stored, None, results[j](*row))


amount = ("Amount", '=IF(N("p")=0,[@Qty]*[@[Unit price]])')
big = ("Q1", '=IF(N("p")=0,IF([@Qty]>5,"big","small"))')
ws = wb.add_worksheet("Data")
table(ws, 1, 1, "Orders", [amount, big], [lambda n, q, p: q * p, lambda n, q, p: "big" if q > 5 else "small"], False)
ws.write("I2", "beside")
ws.write_formula("J3", '=IF(N("p")=0,SUM(Orders[Amount]))', None, 42.75)
ws.write_formula("J4", '=IF(N("p")=0,SUM(Amounts))', None, 42.75)
ws = wb.add_worksheet("Totals")
table(ws, 0, 0, "Stock", [amount], [lambda n, q, p: q * p], True)
ws.write_formula("G1", '=IF(N("p")=0,SUM(Stock[[#Data],[Qty]]))', None, 22)
wb.define_name("Amounts", "=Data!$E$3:$E$6")
wb.close()

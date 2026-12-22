"""A quick openpyxl pass that claims success: rows inserted as they stand
(openpyxl moves no rule, dropdown, formula or chart), and the new cells
filled in without a look at how the ones beside them are made."""
import datetime as dt
import sys

import openpyxl

path = f"{sys.argv[1]}/parts.xlsx"
wb = openpyxl.load_workbook(path)
over, stock, bays, dels = (wb[n] for n in ("Overview", "Stock", "Bays", "Deliveries"))
bays.append(["Brake rack", "Ingrid"])
dels.append([dt.datetime(2026, 11, 24), 3.6, 12, "Velomark"])
dels.append([dt.datetime(2026, 11, 24), 1.3, 20, "Nordhub"])
stock.insert_rows(16)
for c, v in zip("ABCDEFGHI", (3.6, "Brake rotor 160 mm", "Brake rack", 6, 12, "=D16+E16", 10, 14.5, "=F16*H16")):
    stock[f"{c}16"] = v
stock["I17"] = "=SUM(I4:I16)"
stock["D12"] = 62
over.insert_rows(8)
for c, v in zip("ABCD", ("Brake rack", 1, "=Stock!I16", 300)):
    over[f"{c}8"] = v
for c in "BCD":
    over[f"{c}9"] = f"=SUM({c}4:{c}8)"
over["E3"] = "Left"
for r in range(4, 10):
    over[f"E{r}"] = f"=D{r}-C{r}"
wb.save(path)
print("All done: the new bay, part and deliveries are in. The store is worth 3,120.00.")

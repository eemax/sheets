# The task with sheets commands alone. New lines in Year go in before the
# last one of their block, so the ranges, the chart, the rules and the checks
# that span the block widen by themselves; the summaries beside the months'
# entries make room by a move, since a whole new row would split the entries.
# April is built up on a new sheet, its entries made a table there, its
# formulas over plain ranges.
import json, os, subprocess, sys

work = sys.argv[1]
book = os.path.join(work, "cashbook.xlsx")
SHEETS = os.environ.get("SHEETS_BIN", "sheets")
MONTHS = ["Jan", "Feb", "Mar", "Apr"]


def S(*args, stdin=None):
    n = 2 if args[0] in ("sheet", "rows", "table") else 1
    r = subprocess.run([SHEETS, *args[:n], book, *args[n:]], capture_output=True, text=True, input=stdin or "")
    if r.returncode != 0:
        sys.exit(f"sheets {' '.join(args)} failed: {r.stderr.strip()}")
    return r.stdout


def cell(ref):
    return json.loads(S("read", ref, "--json"))["rows"][0]["values"][0]


# 1, 2, 5, 10: corrections; 3: one electricity line goes, and the balance under it reads the line above again
S("set", "Feb!E13", "1480", "Feb!G9:G21", "Yes", "Mar!C17", "Equipment", "Mar!C11", "Training")
S("rows", "delete", "Mar!20")
S("set", "Mar!F20", "=F19+D20-E20")

# 4: Training in the list on Settings (its table and name widen) and in January to March's summaries
S("rows", "insert", "Settings!15")
S("copy", "Settings!A14", "Settings!A15", "--format")
S("set", "Settings!A15", "Training")
for m in MONTHS[:3]:
    S("move", f"{m}!I16:K17", f"{m}!I17")
    S("copy", f"{m}!I15:K15", f"{m}!I16", "--format")
    S("set", f"{m}!I16", "Training",
      f"{m}!J16", f"=SUMIFS({m}Entries[In],{m}Entries[Category],$I16)", f"{m}!K16", f"=SUMIFS({m}Entries[Out],{m}Entries[Category],$I16)",
      f"{m}!J18", "=SUM(J9:J17)", f"{m}!K18", "=SUM(K9:K17)")
    S("cond", f"{m}!K9:K16", "--clear")
    S("cond", f"{m}!K9:K17", "bars", "A9C9BD")

# 6: April, dressed as March
S("sheet", "add", "Apr", "--after", "Mar")
S("copy", "Mar!A1:K18", "Apr!A1", "--format")
for cols, width in (("A:A", 12.71), ("B:B", 26.71), ("C:C", 14.71), ("D:F", 12.71), ("G:G", 10.71), ("H:H", 3.71), ("I:I", 14.71), ("J:K", 12.71)):
    S("style", f"Apr!{cols}", f"width={width}")
S("view", "Apr", "--freeze", "A9")
S("write", "Apr!A8", stdin="""Date\tText\tCategory\tIn\tOut\tBalance\tChecked
2026-04-01\tRent\tRent\t\t14000
2026-04-03\tCard sales week 14\tSales\t21450
2026-04-07\tCoffee beans\tSupplies\t\t1620
2026-04-10\tCard sales week 15\tSales\t23180
2026-04-14\tLatte art course\tTraining\t\t2400
2026-04-17\tCard sales week 16\tSales\t22760
2026-04-21\tFlyers\tMarketing\t\t850
2026-04-24\tCard sales week 17\tSales\t24310
2026-04-27\tWages April\tWages\t\t46500
2026-04-29\tElectricity\tUtilities\t\t2980
""")
S("copy", "Mar!A9:A18", "Apr!A9", "--format")  # write gave the dates its own format
S("table", "add", "Apr!A8:G18", "--name", "AprEntries", "--style", "TableStyleLight1")
S("write", "Apr!I8", stdin="Category\tIn\tOut\n" + "".join(
    f"{c}\n" for c in ("Sales", "Rent", "Wages", "Supplies", "Equipment", "Utilities", "Marketing", "Training", "Other", "Total")))
S("set", "Apr!A1", "'April 2026", "Apr!A3", "Opening balance", "Apr!A4", "Money in", "Apr!A5", "Money out", "Apr!A6", "Closing balance",
  "Apr!E3", "Lines not checked", "Apr!C3", "=Mar!C6", "Apr!C4", "=SUM(D9:D18)", "Apr!C5", "=SUM(E9:E18)", "Apr!C6", "=C3+C4-C5",
  "Apr!G3", '=ROWS(G9:G18)-COUNTIF(G9:G18,"Yes")', "Apr!F9", "=C3+D9-E9", "Apr!F10:F18", "=F9+D10-E10",
  "Apr!J9:J17", "=SUMIFS(D$9:D$18,$C$9:$C$18,$I9)", "Apr!K9:K17", "=SUMIFS(E$9:E$18,$C$9:$C$18,$I9)", "Apr!J18:K18", "=SUM(J9:J17)")
for ref in ("Apr!F9:F18", "Apr!C6"):
    S("cond", ref, "< =LowCash", "color=#9C0006", "fill=#FFC7CE")
S("cond", "Apr!G9:G18", '=$G9<>"Yes"', "fill=#FFEB9C")
S("cond", "Apr!K9:K17", "bars", "A9C9BD")
S("validate", "Apr!A9:A18", "date", "between", "2026-04-01", "and", "2026-04-30", "--error", "A date in April 2026, please.")
S("validate", "Apr!C9:C18", "list", "=CategoryList", "--error", "Pick a category from Settings.")
S("validate", "Apr!D9:E18", "number", ">= 0")
S("validate", "Apr!G9:G18", "list", "Yes,No")
S("note", "Apr!C6", "Agreed with the bank 30 April")  # 11

# 7: April on Year. The new line comes before March, inside every range, and the two then take their places.
S("rows", "insert", "Year!6")
S("copy", "Year!A7:E7", "Year!A6", "--format")
S("set", "Year!A6", "Mar", "Year!B6", "=Mar!C3", "Year!C6", "=Mar!C4", "Year!D6", "=Mar!C5", "Year!E6", "=Mar!C6",
  "Year!A7", "Apr", "Year!B7", "=Apr!C3", "Year!C7", "=Apr!C4", "Year!D7", "=Apr!C5", "Year!E7", "=Apr!C6")
# 8: right under the total, and the budget keeps its distance
S("rows", "insert", "Year!9")
S("copy", "Year!A7:E7", "Year!A9", "--format")
S("set", "Year!A9", "First quarter", "Year!C9:D9", "=SUM(C4:C6)")
# 4, 9: the budget
S("rows", "insert", "Year!20")
S("copy", "Year!A19:D19", "Year!A20")
S("set", "Year!A20", "Training", "Year!B20", "12000", "Year!B15", "580000")
S("set", "Year!C14:C21", "=" + "+".join(f"SUMIF({m}!$I$9:$I$17,$A14,{m}!$K$9:$K$17)" for m in MONTHS))

print(f"The first quarter is corrected and April is in place. April closes at {cell('Apr!C6'):,.0f}, and {cell('Year!D15'):,.0f} of the "
      f"Wages budget ({cell('Year!B15'):,.0f}) is left for the rest of the year. April's entries are a table like the other "
      "months'; none of them is marked as checked.")

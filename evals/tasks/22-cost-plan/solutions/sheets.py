# The right way with sheets: one batch of its own commands. Rows and the
# column are inserted and dressed by copying a neighbour, so formulas, names,
# notes, checks and the print area follow; the suppliers and Overview's row go
# inside their lists, whose name and chart then take them in. A range that
# ended at the last section is written again.
import json, os, subprocess, sys

work = sys.argv[1]
book = os.path.join(work, "cost-plan.xlsx")
SHEETS = os.environ.get("SHEETS_BIN", "sheets")


def S(*args, stdin=None):
    r = subprocess.run([SHEETS, args[0], book, *args[1:]], input=stdin, capture_output=True, text=True)
    if r.returncode != 0:
        sys.exit(f"sheets {' '.join(args)} failed: {r.stderr.strip()}")
    return r.stdout


S("do", stdin=r"""
# 8: section 5, dressed as Finishes
# (copy refuses Invoiced's formula, so its cell is dressed as Forecast's and written)
rows insert Costs!27 -n 4
copy Costs!A21:I21 Costs!A27
copy Costs!A22:E22 Costs!A28
copy Costs!G22 Costs!F28
copy Costs!G22:I22 Costs!G28
copy Costs!A24:E24 Costs!A29
copy Costs!G24 Costs!F29
copy Costs!G24:I24 Costs!G29
set Costs!F28:F29 '=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})'
copy Costs!A26:I26 Costs!A30
set Costs!A27 "'5" Costs!B27 'External works' Costs!B30 'Subtotal External works'
set Costs!A28 "'5.1" Costs!B28 Paving Costs!C28 Stenhuset Costs!D28 32000 Costs!E28 30400
set Costs!A29 "'5.2" Costs!B29 Planting Costs!C29 'Grön Form' Costs!D29 11000
set Costs!D30:H30 '=SUM(D28:D29)'
set Costs!D31:H31 '=D9+D14+D20+D26+D30'
# 4: the ceilings, with their note, to the end of Structure
rows insert Costs!14
move Costs!A26:I26 Costs!A14
rows delete Costs!26
set Costs!A14 "'2.4"
set Costs!D15:H15 '=SUM(D11:D14)'
# 1: the fire alarm
rows insert Costs!21
copy Costs!A20:E20 Costs!A21
copy Costs!G20 Costs!F21
copy Costs!G20:I20 Costs!G21
set Costs!F21 '=SUMIFS(Invoices[Amount],Invoices[Item ref],A{r})'
set Costs!A21 "'3.5" Costs!B21 'Fire alarm' Costs!C21 'Nordic Electric' Costs!D21 18500 Costs!E21 17900
set Costs!D22:H22 '=SUM(D17:D21)'
# 5: the bike shed
rows delete Costs!8
# 7
set Costs!C32 10%
# 10: Left to invoice
cols insert Costs!G
copy Costs!H4:H33 Costs!G4
clear Costs!G32
set Costs!G33 '=G31'
style Costs!G:G width=12.71
set Costs!G4 'Left to invoice'
set Costs!G6:G7 '=E{r}-F{r}'
set Costs!G10:G13 '=E{r}-F{r}'
set Costs!G16:G20 '=E{r}-F{r}'
set Costs!G23:G25 '=E{r}-F{r}'
set Costs!G28:G29 '=E{r}-F{r}'
# the status colours end at the last section: written again, to the new one
cond Costs!J5:J30 --clear
cond Costs!J5:J30 '= Invoiced' fill=#C6EFCE color=#006100
cond Costs!J5:J30 '= Planned' fill=#EDEDED color=#595959
# 2, 3 and 4: the invoices
write Invoices --append <<END
Date	Invoice no	Item ref	Supplier	Amount	Paid
2026-05-12	NE-2207	'3.5	Nordic Electric	6000	No
2026-05-13	HB-118	'2.1	Holm Bygg	24500	No
2026-05-15	KM-0931	'4.2	Kakelmäster	7250	No
END
style Invoices!A19:A21 'format=d mmm yyyy' align=left
style Invoices!E19:E21 format=#,##0
style Invoices!F19:F21 align=left indent=1
set Invoices!F8 Yes
set Invoices!C14 "'2.4" Invoices!C15 "'2.4"
# 11
sort Invoices Date
# 8: the suppliers, inside the list
rows insert Suppliers!12 -n 2
copy Suppliers!A11:D11 Suppliers!A12:D13
set Suppliers!A12 Stenhuset Suppliers!B12 Paving Suppliers!A13 'Grön Form' Suppliers!B13 Landscaping
clear Suppliers!C12:C13
set Suppliers!D4:D14 '=SUMIFS(Costs!$E$5:$E$30,Costs!$C$5:$C$30,A{r})'
# 6
replace 'Holm Bygg' 'Holm & Partner'
note Costs!C10 "Holm & Partner's price holds until 30 June."
# 9: the row goes in above Finishes, inside the chart's range, and Finishes moves up into it
rows insert Overview!14
copy Overview!A15:D15 Overview!A14
set Overview!A14 Finishes Overview!B14 '=Costs!D26' Overview!C14 '=Costs!H26' Overview!D14 '=Costs!I26'
set Overview!A15 'External works' Overview!B15 '=Costs!D30' Overview!C15 '=Costs!H30' Overview!D15 '=Costs!I30'
set Overview!B8 '=COUNTIFS(Costs!$I$5:$I$30,"<0",Costs!$C$5:$C$30,"<>")'
# each section's lines are a group, its heading and subtotal outside it
rows ungroup Costs!5:30
rows group Costs!6:7
rows group Costs!10:13
rows group Costs!16:20
rows group Costs!23:25
rows group Costs!28:29
""")


def cell(ref):
    return json.loads(S("read", ref, "--json"))["rows"][0]["values"][0]


rows = [r["values"] for r in json.loads(S("read", "Costs!A6:I29", "--json"))["rows"]]
over = [r for r in rows if r[2] and r[8] < 0]
print(f"All eleven points are in. The new total forecast including contingency is {cell('Costs!H33'):,.0f}.\n\nForecast over budget:")
for r in over:
    print(f"- {r[0]} {r[1]}: {r[7]:,.0f} against {r[3]:,.0f}")

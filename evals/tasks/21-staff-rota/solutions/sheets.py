# The rota's ten edits with sheets commands alone. The new week goes in before
# the last one and the last week is copied into it: inserted inside the
# ranges, it takes the hours, colours, code list, name and print area along.
import json, os, subprocess, sys

work = sys.argv[1]
book = os.path.join(work, "rota.xlsx")
SHEETS = os.environ.get("SHEETS_BIN", "sheets")


def S(*args, stdin=None):
    r = subprocess.run([SHEETS, args[0], book, *args[1:]], input=stdin, capture_output=True, text=True)
    if r.returncode != 0:
        sys.exit(f"sheets {' '.join(args)} failed: {r.stderr.strip()}\n{r.stdout.strip()}")
    return r.stdout


print(S("do", stdin="""
# 3, 5, 7: the codes and the fewest people on lates; the row goes in above
# annual leave, inside the name the code list reads, which only then grows
rows insert Shifts!7
copy Shifts!A8:E8 Shifts!A7
set Shifts!A8 T Shifts!B8 Training Shifts!C8 09:00 Shifts!D8 17:00 Shifts!E8 7.5
set Shifts!D5 21:00 Shifts!E5 8 Shifts!H4 3

# 1: Priya, under Elsie Grant on every sheet (copy takes no formula that names
# a table, so the look is copied and the formulas are set)
rows insert Staff!13
copy Staff!A12:E12 Staff!A13
set Staff!A13 'Priya Nair' Staff!B13 Nurses Staff!C13 30 Staff!D13 20 Staff!E13 2026-04-13
style Staff!E13 'format=d mmm yyyy'
rows insert Rota!17
copy Rota!A16:AE16 Rota!A17 --format
set Rota!A17 'Priya Nair' Rota!P17:T17 E Rota!W17:AA17 E
set Rota!AD17 '=SUMPRODUCT(SUMIF(ShiftCodes[Code],B17:AC17,ShiftCodes[Hours]))' Rota!AE17 '=COUNTIF(B17:AC17,"AL")'
rows insert Summary!14
copy Summary!A13:D13 Summary!A14 --format
set Summary!A14 'Priya Nair' Summary!B14 '=INDEX(StaffList[Team],MATCH(A14,StaffList[Name],0))'
set Summary!C14 '=INDEX(Rota!$AD$7:$AD$22,MATCH(A14,Rota!$A$7:$A$22,0))'
set Summary!D14 '=INDEX(StaffList[Hours a week],MATCH(A14,StaffList[Name],0))*RotaWeeks'

# 2, 4, 6: 8 April is column K, 15 and 16 April R and S, 18 April U
set Rota!K12 L Rota!K13 E
set Rota!R10:S10 T
clear Rota!U19:AC19
note Rota!A19 'Last day 17 April'

# 8
rows insert Rota!29
copy Rota!A28:AC28 Rota!A29
set Rota!A29 Training Rota!B29:AC29 '=COUNTIF(B$7:B$22,"T")'

# 9: the week of 20 April moves to AD:AJ and becomes the week of the 27th
cols insert Rota!W -n 7
copy Rota!AD3:AJ29 Rota!W3
set Rota!W5 '=V5+1' Rota!AD5 '=AC5+1' Rota!AD3 'Week 18'

# 10
copy Summary!D4:D19 Summary!E4 --format
set Summary!E4 'Over / under' Summary!E5:E19 '=C{r}-D{r}'
"""), file=sys.stderr)


def cells(ref):
    return [row["values"] for row in json.loads(S("read", ref, "--json", "--max-cols", "40"))["rows"]]


hours = cells("Rota!AK17")[0][0]
dates, late = cells("Rota!B5:AJ5")[0], cells("Rota!B26:AJ26")[0]
short = [d for d, n in zip(dates, late) if n < 3]
print(f"The rota is up to date. Priya has {hours:g} hours on the whole rota.\n\nShort on lates (fewer than 3 people):")
for d in short:
    print(f"- {d}")

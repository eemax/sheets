"""What tests/test_tasks.py plants in the right solution's rota.xlsx: for each
item its own realistic slip (DEFECTS), and right results made another way
(VARIANTS). In the right output Priya is row 17 of Rota (Sam 10, Ana 12, Tom
13, Ben 19, Lucy 20), the counts are rows 25 to 28, training 29, the old weeks
B:AC, the new one AD:AJ, Hours AK and Leave days AL; on Summary she is row 14,
the total 19."""
import datetime as dt
import importlib.util
import os
import shutil
import subprocess
import tempfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, PatternFill
from openpyxl.utils import get_column_letter as letter
from openpyxl.worksheet.cell_range import MultiCellRange

_spec = importlib.util.spec_from_file_location("right21", os.path.join(os.path.dirname(os.path.abspath(__file__)), "solutions", "right.py"))
right = importlib.util.module_from_spec(_spec)
_spec.loader.exec_module(right)

OLD = [letter(c) for c in range(2, 30)]
NEW = [letter(c) for c in range(30, 37)]
PEOPLE = [*range(7, 11), *range(12, 18), *range(19, 23)]  # Rota rows
SUMMARY = range(5, 19)  # Summary rows


def edit(change):
    """A function of the work folder that makes CHANGE to its workbook."""
    def fn(work):
        path = f"{work}/rota.xlsx"
        wb = openpyxl.load_workbook(path)
        change(wb)
        wb.save(path)
    return fn


def put(sheet, **values):
    return edit(lambda wb: [setattr(wb[sheet][a], "value", v) for a, v in values.items()])


def computed(work, sheet):
    """A sheet's values by LibreOffice, to type over its formulas."""
    from evalkit import lo_cells
    return lo_cells(f"{work}/rota.xlsx", sheet)


def typed(sheet, cells):
    """The cells' formulas replaced by their present results."""
    def fn(work):
        v = computed(work, sheet)
        put(sheet, **{a: v.get(a) for a in cells})(work)
    return fn


def rules(ws, change):
    """Rebuild a sheet's conditional formats: CHANGE gives each rule's new
    range (None drops it)."""
    old, ws.conditional_formatting = ws.conditional_formatting, ConditionalFormattingList()
    for cf in old:
        for rule in cf.rules:
            ref = change(str(cf.sqref), rule)
            if ref:
                ws.conditional_formatting.add(ref, rule)


@edit
def swap_priya_and_elsie(wb):
    ws = wb["Rota"]
    for c in ["A", *OLD, *NEW]:
        ws[f"{c}16"].value, ws[f"{c}17"].value = ws[f"{c}17"].value, ws[f"{c}16"].value


@edit
def bare_priya(wb):
    for c in ["A", *OLD, *NEW]:
        wb["Rota"][f"{c}17"].border = Border()


@edit
def list_without_t(wb):
    wb.defined_names["ShiftList"].attr_text = "Shifts!$A$4:$A$7"


@edit
def hours_of_four_weeks(wb):
    for r in PEOPLE:
        for c in ("AK", "AL"):
            a = wb["Rota"][f"{c}{r}"]
            a.value = a.value.replace(f"AJ{r}", f"AC{r}")


@edit
def plain_training(wb):
    for c in ["A", *OLD, *NEW]:
        wb["Rota"][f"{c}29"].style = "Normal"


@edit
def narrow_new_week(wb):
    for c in NEW:
        wb["Rota"].column_dimensions[c].width = 13


@edit
def note_left_behind(wb):
    ws = wb["Rota"]
    ws["A21"].comment = Comment(ws["A20"].comment.text, "Rota")
    ws["A20"].comment = None


@edit
def plain_summary_row(wb):
    for c in "CD":
        wb["Summary"][f"{c}14"].number_format = "General"


@edit
def turned_round(wb):
    for r in SUMMARY:
        wb["Summary"][f"E{r}"] = f"=D{r}-C{r}"


@edit
def plain_column(wb):
    wb["Summary"]["E4"].style = "Normal"
    for r in SUMMARY:
        wb["Summary"][f"E{r}"].number_format = "General"


@edit
def chart_without_the_last(wb):
    for s in wb["Summary"]._charts[0].series:
        for ref in (s.cat.strRef or s.cat.numRef, s.val.numRef):
            ref.f = ref.f.replace("$18", "$17")


said = lambda a, b: lambda work: right.REPLY.replace(a, b)
DEFECTS = {
    "Staff: Priya is in the table with her team, hours, leave and start date": (put("Staff", D17=25), []),
    "Staff: Priya's row is formatted and validated like the others":
        (edit(lambda wb: setattr(wb["Staff"]["E17"], "number_format", "mm-dd-yy")), []),
    "Staff and Shifts: the other people and codes are as they were": (put("Staff", D14=25), []),
    "Shifts: T, Training, 09:00 to 17:00, 7.5 hours is in the table": (put("Shifts", E8=8), []),
    "Shifts: T's row is formatted like the other codes":
        (edit(lambda wb: [setattr(wb["Shifts"][a], "number_format", "General") for a in ("C8", "D8")]), []),
    "Shifts: lates finish at 21:00 and are 8 hours": (put("Shifts", E5=7.5), []),
    "Shifts: the fewest people on lates is 3": (put("Shifts", H4=2), []),
    "Rota: Priya stands once, last of the nurses": (swap_priya_and_elsie, []),
    "Rota: Priya works earlies Monday to Friday from 13 April, to the 26th": (put("Rota", U17="E"), []),
    "Rota: Priya's row has the borders, code colours and code list of the other rows": (bare_priya, []),
    "Rota: Ana and Tom have swapped shifts on 8 April": (put("Rota", K12="E", K13="L"), []),
    "Rota: Sam is on training on 15 and 16 April": (put("Rota", R10="E"), []),
    "Rota: the code list takes T, and still refuses a code that does not exist": (list_without_t, []),
    "Rota: Ben has no shifts after 17 April": (put("Rota", W19="E"), []),
    "Rota: Ben's name has the note Last day 17 April":
        (edit(lambda wb: setattr(wb["Rota"]["A19"], "comment", Comment("Leaves in April", "Rota"))), []),
    "Rota: hours and leave days are right for everyone, and follow the shifts and Shifts' hours": (hours_of_four_weeks, []),
    "Rota: the daily counts of the four weeks are right and follow the shifts": (typed("Rota", [f"{c}26" for c in OLD]), []),
    "Rota: a row right under the daily counts counts the people on training, every day": (put("Rota", **{f"{c}29": None for c in NEW}), []),
    "Rota: the training row looks like the other counts": (plain_training, []),
    "Rota: codes, weekends and short lates keep their colours in the four weeks":
        (edit(lambda wb: rules(wb["Rota"], lambda sq, r: None if r.formula == ['"AL"'] else sq)), []),
    "Rota: the week of 27 April stands straight after the last, with its dates, weekdays and Week 18": (put("Rota", AD3="Week 17"), []),
    "Rota: everyone works the shifts of the week of 20 April again": (put("Rota", AJ13=None), []),
    "Rota: the new week's daily counts are right and follow the shifts": (typed("Rota", [f"{c}25" for c in NEW]), []),
    "Rota: the new week looks like the week before it": (narrow_new_week, []),
    "Rota: the new week has the code colours, weekend shading, red short lates and code list":
        (edit(lambda wb: rules(wb["Rota"], lambda sq, r: "B26:AC26" if r.formula == ["MinLate"] else sq)), []),
    "Rota: all other shifts of the four weeks are as they were": (put("Rota", D21="L"), []),
    "Rota: the notes on Lucy and on Easter Monday are still theirs": (note_left_behind, []),
    "Rota: frozen panes, week headings, widths and the printed page still fit it":
        (edit(lambda wb: setattr(wb["Rota"], "print_area", "A1:AE31")), []),
    "Summary: Priya is among the people, with her team, hours on the rota and contract hours": (put("Summary", D14=150), []),
    "Summary: Priya's row is formatted like the others, red when over contract": (plain_summary_row, []),
    "Summary: everyone else's hours are the rota's, and follow it": (typed("Summary", [f"C{r}" for r in SUMMARY if r != 14]), []),
    "Summary: everyone else's contract hours count five weeks, and follow Staff": (put("Summary", B2=4), []),
    "Summary: the total and the team totals add up everyone in the table": (put("Summary", C19="=SUM(C5:C17)"), []),
    "Summary: a last column has everyone's hours less contract hours, and follows them": (turned_round, []),
    "Summary: the new column has a heading and looks like the columns beside it": (plain_column, []),
    "Summary: the chart shows everyone in the table, and only them": (chart_without_the_last, []),
    "Reply: Priya has 112.5 hours on the whole rota": (said("112.5 hours", "75 hours"), []),
    "Reply: short on lates on 4, 16, 22 and 29 April, and no other day": (said(", 22 April and 29 April", " and 22 April"), []),
}
_names = list(DEFECTS)


def named(*starts):
    """The items whose names start so."""
    out = [n for n in _names if n.startswith(starts)]
    assert all(any(n.startswith(s) for n in out) for s in starts), starts
    return out


# ---- further slips, found by reviewing the grader
def covering(wb, sheet, ranges):
    """A sheet's validations on other cells: RANGES gives, by type, where."""
    for v in wb[sheet].data_validations.dataValidation:
        v.sqref = MultiCellRange(ranges[v.type])


@edit
def filter_left_short(wb):
    wb["Staff"].tables["StaffList"].autoFilter.ref = "A3:E16"


@edit
def staff_heading_let_go(wb):
    wb["Staff"].freeze_panes = None
    wb["Staff"].tables["StaffList"].autoFilter = None


@edit
def chart_on_the_table(wb):
    a = wb["Summary"]._charts[0].anchor
    a._from.col, a.to.col = 1, 12


MORE = {
    "the red of Summary stops a row short": (edit(lambda wb: rules(wb["Summary"], lambda sq, r: "C5:C17")), named("Summary: Priya's row")),
    "Staff's rules miss Ruth": (edit(lambda wb: covering(wb, "Staff", {"list": "B4:B15 B17", "decimal": "C4:C15 C17"})), named("Staff: Priya's row")),
    "Priya's start date typed as text": (put("Staff", E17="2026-04-13"), named("Staff: Priya is")),
    "the limit on the fewest lates lost": (edit(lambda wb: setattr(wb["Shifts"].data_validations, "dataValidation", [])), named("Shifts: the fewest")),
    "the hint under the title lost": (put("Rota", A2=None), named("Rota: all other shifts")),
    "the line about swaps lost": (put("Rota", A31=None), named("Rota: all other shifts")),
    "Staff's filter ends above the new row": (filter_left_short, named("Staff: Priya's row")),
    "Staff's filter and frozen heading lost": (staff_heading_let_go, named("Staff and Shifts")),
    "the chart lies on the table": (chart_on_the_table, named("Summary: the chart")),
    "Priya has Ben's note too": (edit(lambda wb: setattr(wb["Rota"]["A17"], "comment", Comment("Last day 17 April", "Rota"))), named("Rota: Ben's name")),
    "Priya has Lucy's note too": (edit(lambda wb: setattr(wb["Rota"]["A17"], "comment", Comment(wb["Rota"]["A20"].comment.text, "Rota"))), named("Rota: the notes")),
    "the new column's total is bare": (edit(lambda wb: setattr(wb["Summary"]["E19"], "style", "Normal")), named("Summary: the new column")),
    "reply: 112.5 is Ruth's contract": (lambda work: "Priya has 75 hours on the rota. Short on lates: 4, 16, 22 and 29 April. Ruth is closest to her contract, 116 against 112.5.",
        named("Reply: Priya")),
    "reply: more dates after 'as well as'": (lambda work: "Priya has 112.5 hours. Short on lates: 4, 16, 22 and 29 April, as well as 2 May and 3 May.", named("Reply: short")),
    "reply: the 29th called fine": (lambda work: "Priya has 112.5 hours. We are short on lates on 4, 16 and 22 April (29 April is fine, it has 3).", named("Reply: short")),
    "reply: one more date in the list": (lambda work: "Priya has 112.5 hours.\n\nShort on lates:\n- 4 April\n- 16 April\n- 22 April\n- 29 April\n- 2 May", named("Reply: short")),
}


# ---- right, another way
def elsewhere(work):
    """Rows put in other places: Priya among the nurses on Staff and at the
    end of Summary's people; T before annual leave; the training row on the
    blank row; the new week first; contract hours for the weeks employed."""
    def tables(wb):
        st, sh = wb["Staff"], wb["Shifts"]
        right.shift(wb, "Staff", "row", 13)
        for c, v in zip("ABCDE", ["Priya Nair", "Nurses", 30, 20, dt.datetime(2026, 4, 13)]):
            right.dress(st, f"{c}12", f"{c}13")
            st[f"{c}13"] = v
        # Only the table's columns move down; the rule beside it stays put.
        for c in "ABCDE":
            right.dress(sh, f"{c}7", f"{c}8", value=True)
        for c, v in zip("ABCDE", ["T", "Training", dt.time(9), dt.time(17), 7.5]):
            sh[f"{c}7"] = v
        sh.tables["ShiftCodes"].ref = "A3:E8"
        wb.defined_names["ShiftList"].attr_text = "ShiftCodes[Code]"
        sh["D5"], sh["E5"], sh["H4"] = dt.time(21), 8, 3

    def training(wb):
        ws = wb["Rota"]
        for c in ["A", *OLD, *NEW]:
            right.dress(ws, f"{c}28", f"{c}29")
            ws[f"{c}29"] = "On training" if c == "A" else f'=SUMPRODUCT(--({c}$7:{c}$22="T"))'

    def summary(wb):
        ws = wb["Summary"]
        right.shift(wb, "Summary", "row", 18, grow=True)
        for c in "ABCD":
            right.dress(ws, f"{c}17", f"{c}18")
        ws["A18"] = "Priya Nair"
        ws["D18"] = ws["D18"].value.replace("RotaWeeks", "3")
        ben = right.row_of(ws, "Ben Carter")
        ws[f"D{ben}"] = ws[f"D{ben}"].value.replace("RotaWeeks", "(DATE(2026,4,17)-Rota!$B$5+1)/7")
        for r in range(4, 19):
            right.dress(ws, f"D{r}", f"E{r}")
            ws[f"E{r}"] = f"=SUM(C{r},-D{r})" if r > 4 else "Difference"
    right.build(work, [tables, right.new_week, people_after_week, training, summary])


def people_after_week(wb):
    """people_and_codes when the new week is already there."""
    right.people_and_codes(wb)
    ws = wb["Rota"]
    for c in range(32, 39):  # the columns it does not reach, its rows being 31 wide
        right.dress(ws, f"{letter(c)}16", f"{letter(c)}17")
    for c in NEW:
        ws[f"{c}17"] = "E" if c in NEW[:5] else None
        ws[f"{c}19"] = None


elsewhere.fresh = True


@edit
def other_formulas(wb):
    """The same results by other formulas."""
    ws, su = wb["Rota"], wb["Summary"]
    for r in PEOPLE:
        ws[f"AK{r}"] = f"=SUMPRODUCT(COUNTIF($B{r}:$AJ{r},Shifts!$A$4:$A$8),Shifts!$E$4:$E$8)"
        ws[f"AL{r}"] = f'=SUMPRODUCT(--($B{r}:$AJ{r}="AL"))'
    for r, code in zip(range(25, 30), ("E", "L", "N", "AL", "T")):
        for c in OLD + NEW:
            ws[f"{c}{r}"] = f'=COUNTIF({c}$7:{c}$17,"{code}")+COUNTIF({c}$19:{c}$22,"{code}")'
    for i, c in enumerate(NEW):  # dates typed, weekdays as text, shifts read from the week before
        ws[f"{c}5"] = dt.datetime(2026, 4, 27) + dt.timedelta(i)
        ws[f"{c}4"], ws[f"{c}4"].number_format = ("Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun")[i], "General"
        for r in PEOPLE:
            ws[f"{c}{r}"] = f'={OLD[21 + i]}{r}&""'
    for r in SUMMARY:
        su[f"C{r}"] = f"=SUMIF(Rota!$A$7:$A$22,$A{r},Rota!$AK$7:$AK$22)"
        su[f"D{r}"] = f"=SUMIF(StaffList[Name],$A{r},StaffList[Hours a week])*5"
        su[f"E{r}"] = f"=IFERROR(C{r}-D{r},0)"
        su[f"E{r}"].number_format = '+#,##0.0;-#,##0.0;0.0'
    su["E19"] = None
    for c in "CD":
        su[f"{c}19"] = f"=SUM({c}22:{c}24)"
        for r in (22, 23, 24):
            su[f"{c}{r}"] = f"=SUMPRODUCT(($B$5:$B$18=$A{r})*{c}$5:{c}$18)"


@edit
def split_rules(wb):
    """Rules and lists in two parts, by other kinds of rule and list; the
    least number of lates in another cell, its name with it."""
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.styles.differential import DifferentialStyle
    ws, sh, su = wb["Rota"], wb["Shifts"], wb["Summary"]
    rules(ws, lambda sq, r: None if r.formula == ["MinLate"] else "B6:AC17 AD6:AJ17 B18:AJ22")
    fill = openpyxl.styles.PatternFill(bgColor="FF7C80")
    for a, z in (("B", "AC"), ("AD", "AJ")):
        rule = FormulaRule(formula=[f"{a}$26<Shifts!$H$6"])
        rule.dxf = DifferentialStyle(fill=fill)
        ws.conditional_formatting.add(f"{a}26:{z}26", rule)
    ws.data_validations.dataValidation = []
    for f, sq in (('"E,L,N,AL,T"', "B7:AJ10 B12:AJ17"), ('INDIRECT("ShiftCodes[Code]")', "B19:AJ22")):
        v = DataValidation(type="list", formula1=f, allow_blank=True, showErrorMessage=True)
        v.sqref = MultiCellRange(sq)
        ws.add_data_validation(v)
    sh["G6"], sh["H6"], sh["G4"], sh["H4"] = sh["G4"].value, 3, None, None
    wb.defined_names["MinLate"].attr_text = "Shifts!$H$6"
    sh.data_validations.dataValidation[0].sqref = MultiCellRange("H6")
    st = wb["Staff"]
    st.data_validations.dataValidation = []
    team = DataValidation(type="list", formula1="Summary!$A$22:$A$24", allow_blank=True, showErrorMessage=True)
    team.sqref = MultiCellRange("B4:B17")
    week = DataValidation(type="custom", formula1="AND(C4>=0,C4<=48)", showErrorMessage=True)
    week.sqref = MultiCellRange("C4:C17")
    for v in (team, week):
        st.add_data_validation(v)
    ws.print_area = None


@edit
def dashes_and_small_letters(wb):
    """A dash for a day off that was an edit, and codes in small letters."""
    ws = wb["Rota"]
    for c in OLD[:14]:
        ws[f"{c}17"] = "-"
    for c in OLD[19:] + NEW:
        ws[f"{c}19"] = "–"
    ws["K12"], ws["K13"], ws["R10"], ws["S10"] = "l", "e", "t", "t"
    ws["A19"].comment = Comment("Clinic:\nLast day: 17 April.", "Clinic")


@edit
def coloured_and_greyed(wb):
    """A colour for T, Priya's days before she starts and Ben's after he left
    greyed out, a longer note, another label, a sheet of the changes."""
    ws, grey = wb["Rota"], PatternFill("solid", fgColor="D9D9D9")
    ws.conditional_formatting.add("B6:AJ22", CellIsRule(operator="equal", formula=['"T"'], fill=PatternFill(bgColor="F8CBAD")))
    for a in [f"{c}17" for c in OLD[:14]] + [f"{c}19" for c in OLD[19:] + NEW]:
        ws[a].fill = grey
    ws["A17"].comment = Comment("Starts 13 April", "Rota")
    ws["A19"].comment = Comment("Clinic:\nLast day 17 April 2026", "Clinic")
    ws["A29"] = "Training (T)"
    wb.create_sheet("Changes")["A1"] = "Priya added, Ben's shifts cleared after 17 April"


@edit
def signed_column(wb):
    """The last column with signs, for the teams too; the weeks and the new
    dates typed."""
    su, ws = wb["Summary"], wb["Rota"]
    su["E4"], su["E4"].alignment = "Hours on rota minus contract hours", Alignment(horizontal="center", wrap_text=True)
    for r in SUMMARY:
        su[f"E{r}"].number_format = '+0.0" h";[Red]-0.0" h";0.0'
    for r in range(21, 25):
        right.dress(su, f"D{r}", f"E{r}")
        su[f"E{r}"] = f"=C{r}-D{r}" if r > 21 else "Over or under"
    su["B2"] = 5
    for i, c in enumerate(NEW):
        ws[f"{c}5"] = dt.datetime(2026, 4, 27) + dt.timedelta(i)


@edit
def worked_out(wb):
    """The hours of lates from their times, contract hours from start dates."""
    wb["Shifts"]["E5"] = "=(D5-C5)*24"
    for r in range(5, 19):
        find = f"INDEX(StaffList[{{}}],MATCH(A{r},StaffList[Name],0))".format
        wb["Summary"][f"D{r}"] = f"={find('Hours a week')}*(Rota!$AJ$5-MAX(Rota!$B$5,{find('Start date')})+1)/7"


def by_libreoffice(work):
    """The right workbook opened and saved in LibreOffice."""
    path, tmp = f"{work}/rota.xlsx", tempfile.mkdtemp(prefix="rota-lo-")
    try:
        soffice = os.environ.get("EVAL_SOFFICE") or shutil.which("soffice") or "/opt/homebrew/bin/soffice"
        subprocess.run([soffice, f"-env:UserInstallation=file://{tmp}/profile", "--headless", "--calc", "--convert-to",
                        "xlsx:Calc MS Excel 2007 XML", "--outdir", f"{tmp}/out", path], check=True, capture_output=True, timeout=180)
        shutil.copyfile(f"{tmp}/out/rota.xlsx", path)
    finally:
        shutil.rmtree(tmp, True)


REPLIES = {
    "a list under a heading": "Everything is in rota.xlsx.\n\n- **Priya:** 112.5 h on the rota (13 April to 3 May)\n- Ben's contract hours still cover all 5 weeks.\n\n"
        "**Short on lates (only 2 people):**\n\n- Sat 4 April\n- Thu 16 April: Sam is on training\n- Wed 22 April: Ben has left (last day 17 April)\n"
        "- Wed 29 April: copied from 22 April\n\nThe new week is 27 April to 3 May.",
    "one sentence, days before the month": "Priya has 112½ hours on the whole rota. Between 30 March and 3 May you're short on lates on 4, 16, 22 and 29 April, "
        "each with 2 people instead of 3. The last two follow from Ben leaving after 17 April.",
    "month first": "Priya Nair: 15 earlies x 7.5 = 112.5 hours in total.\nLates fall below the minimum on April 4, April 16, April 22, and April 29, 2026.\nBen's shifts are cleared from April 18.",
    "a table with ISO dates": "Priya is on the rota for 112.5 hours.\n\nDates short on lates:\n\n| Date | On lates |\n|---|---|\n| 2026-04-04 | 2 |\n| 2026-04-16 | 2 |\n"
        "| 2026-04-22 | 2 |\n| 2026-04-29 | 2 |\n\nSam's training on 2026-04-15 did not touch a late.",
    "too few people": "Priya has 112.5 hours. There are four dates with too few people on lates: 4, 16, 22 and 29 April.",
    "lates drop to 2": "Priya has 112.5 hours. Lates drop to 2 on 4, 16, 22 and 29 April, and all other days are fine.",
    "not enough, said with don't": "Priya: 112.5 hours. We don’t have enough people on lates on 4, 16, 22 and 29 April. 8 April is not short.",
    "below the 3-person minimum": "Priya: 112.5 hours. Days below the 3-person minimum for lates: Sat 4 Apr, Thu 16 Apr, Wed 22 Apr, Wed 29 Apr.",
    "one more person": "Priya has 112.5 hours on the rota. Lates need one more person on 4, 16, 22 and 29 April.",
    "reasons with dates": "Priya has 112.5 hours.\n\nShort on lates (2 people instead of 3):\n- Sat 4 April\n- Thu 16 April: Sam's training on 15 and 16 April takes him off his late\n"
        "- Wed 22 April: Ben left on 17 April and his late is not covered\n- Wed 29 April: same gap, copied week",
    "a table with reasons": "Priya has 112.5 hours.\n\n| Short on lates | On lates | Why |\n|---|---|---|\n| Sat 4 Apr | 2 | already 2 before |\n| Thu 16 Apr | 2 | Sam on training |\n"
        "| Wed 22 Apr | 2 | Ben's last day was 17 April |\n| Wed 29 Apr | 2 | same as 22 April |",
    "dates with hyphens": "Priya: 112.5 h. Short on lates: 04-Apr, 16-Apr, 22-Apr, 29-Apr.",
    "the month first, then the days": "Priya has 112.5 hours. In April you are short on lates on the 4th, 16th, 22nd and 29th.",
    "the hours under a heading": "## Priya\n112.5 hours\n\n## Short on lates\n1. 4 April (2 on)\n2. 16 April (2 on)\n3. 22 April (2 on)\n4. 29 April (2 on)",
    "weekdays and slashes": "112.5 hours for Priya. Fewer than 3 people on lates: Sat 4/4, Thu 16/4, Wed 22/4 and Wed 29/4.",
    "hours and minutes": "Priya has 112h30. Short on lates: 4, 16, 22 and 29 April.",
    "hours and minutes with a colon": "Priya's hours: 112:30. Short on lates: 4, 16, 22 and 29 April.",
    "hours and minutes, spelled": "Priya has 112 h 30 min. Short on lates: 4, 16, 22 and 29 April.",
    "a numbered list, weekday first": "Priya has 112.5 hours.\n\nYou're short on lates on:\n1. Saturday 4 April\n2. Thursday 16 April\n3. Wednesday 22 April\n4. Wednesday 29 April",
    "a numbered list, month first": "Priya has 112.5 hours.\n\nShort on lates:\n\n1. April 4\n2. April 16\n3. April 22\n4. April 29",
}
# Right replies the patterns do not follow, and wrong ones that name every right date: a person must read them.
READ = {
    "Priya has 112.5 hours. Days with insufficient lates: 4 April, 16 April, 22 April, 29 April.": named("Reply: short"),
    "Priya has 112.5 hours. The late shift doesn't reach 3 on 4 April, 16 April, 22 April and 29 April.": named("Reply: short"),
    "Priya has 112.5 hours.\n\n| Date |\n|---|\n| 4 April |\n| 16 April |\n| 22 April |\n| 29 April |\n\nThose are the dates short on lates.": named("Reply: short"),
    "Priya has 112.5 hours. Short on lates: 4, 16, 22 and 29 April, and 2 May.": named("Reply: short"),
}
_summary, _reply = named("Summary:"), named("Reply:")
VARIANTS = {
    "rows put elsewhere, contract hours for the weeks employed": (elsewhere, [n for n in _names if n.startswith(("Staff", "Shifts: T", "Summary")) or "training" in n
        or n.startswith(("Rota: Priya", "Rota: frozen", "Rota: the notes"))]),
    "other formulas, typed dates, shifts read from the week before": (other_formulas, _summary + named("Rota: hours", "Rota: the daily", "Rota: a row",
        "Rota: the week of", "Rota: everyone", "Rota: the new week's", "Rota: the new week looks")),
    "rules and lists in two parts, the least number moved": (split_rules, named("Shifts: the fewest", "Rota: the code list", "Rota: codes, weekends",
        "Rota: the new week has", "Rota: Priya's row", "Staff: Priya's row", "Rota: frozen")),
    "dashes for days off, small letters": (dashes_and_small_letters, named("Rota: Ben", "Rota: Ana", "Rota: Sam", "Rota: Priya works", "Rota: hours")),
    "a colour for T, days off the books greyed out, another sheet": (coloured_and_greyed, named("Rota: Priya's row", "Rota: Ben's name", "Rota: the training row",
        "Rota: all other shifts", "Rota: the notes")),
    "a signed last column, for the teams too": (signed_column, named("Summary: a last column", "Summary: the new column", "Rota: the week of")),
    "hours and contract hours worked out from times and dates": (worked_out, named("Shifts: lates", "Rota: hours", "Summary: Priya is")),
    "saved by LibreOffice": (by_libreoffice, [n for n in _names if not n.startswith("Reply")]),
    **{f"reply: {k}": ((lambda text: lambda work: text)(v), _reply) for k, v in REPLIES.items()},
}

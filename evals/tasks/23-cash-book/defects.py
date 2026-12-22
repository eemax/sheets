"""For evals/tests/test_tasks.py: a realistic defect for every item of
check.py, planted in the right solution's output, and correct results reached
another way. An fn may return the reply to grade instead of the right one."""
import contextlib
import datetime as dt
import glob
import importlib.util
import os
import shutil
import subprocess
import tempfile

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formatting.rule import Rule
from openpyxl.worksheet.datavalidation import DataValidation

spec = importlib.util.spec_from_file_location("right23", os.path.join(os.path.dirname(os.path.abspath(__file__)), "solutions", "right.py"))
right = importlib.util.module_from_spec(spec)
spec.loader.exec_module(right)
LAST = {"Jan": 23, "Feb": 21, "Mar": 22, "Apr": 18}  # each month's last entry
DAYS = {"Jan": 31, "Feb": 28, "Mar": 31, "Apr": 30}


@contextlib.contextmanager
def opened(work):
    path = f"{work}/cashbook.xlsx"
    wb = openpyxl.load_workbook(path)
    yield wb
    wb.save(path)


def put(sheet, **cells):
    """A defect that is a few cells' contents."""
    def fn(work):
        with opened(work) as wb:
            for a, v in cells.items():
                wb[sheet][a] = v
    return fn


def book_fn(change):
    def fn(work):
        with opened(work) as wb:
            change(wb)
    return fn


def reply(text):
    return lambda work: text


# ---- defects
def short_list(wb):  # the name still ends a line above the list's end
    wb.defined_names["CategoryList"].attr_text = "Settings!$A$8:$A$15"


def april_from_march(wb):  # copied from March, the summary still adds up March's entries
    for r in range(9, 18):
        for c in "JK":
            wb["Apr"][f"{c}{r}"] = wb["Apr"][f"{c}{r}"].value.replace("AprEntries", "MarEntries")


def plain_amounts(wb):
    for r in range(9, 19):
        for c in "DEF":
            wb["Apr"][f"{c}{r}"].number_format = "General"


def ranges(ws, last):
    """A month's formulas over cells instead of its table."""
    for row in ws.iter_rows():
        for c in row:
            if isinstance(c.value, str) and c.value.startswith("=") and "Entries[" in c.value:
                for h, col in (("In", "D"), ("Out", "E"), ("Category", "C"), ("Checked", "G")):
                    c.value = c.value.replace(f"{ws.title}Entries[{h}]", f"${col}$9:${col}${last}")


def april_no_table(wb):
    ranges(wb["Apr"], 18)
    del wb["Apr"].tables["AprEntries"]


def rules_but(ws, ref, new=None):
    """The sheet's conditional formats, with the ones on REF put on NEW or dropped."""
    kept = [(str(cf.sqref), r) for cf in ws.conditional_formatting for r in cf.rules]
    right.rules(ws, *[(new if q == ref else q, r) for q, r in kept if q != ref or new])


def march_dates(wb):
    v = next(v for v in wb["Apr"].data_validations.dataValidation if v.type == "date")
    v.formula1, v.formula2 = str(right.serial(dt.date(2026, 3, 1))), str(right.serial(dt.date(2026, 3, 31)))


def lost_checks(wb):  # only the category list survived on March
    dv = wb["Mar"].data_validations
    dv.dataValidation = [v for v in dv.dataValidation if v.formula1 == "CategoryList"]


def old_chart(wb):
    for s in wb["Year"]._charts[0].series:
        s.val.numRef.f = s.val.numRef.f.replace("$7", "$6")
        s.cat.strRef.f = s.cat.strRef.f.replace("$7", "$6")


def leftover_note(wb):
    wb["Apr"]["B17"].comment = Comment("Invoice 2231, two years' guarantee", "")


def no_format(sheet, *addrs):
    def change(wb):
        for a in addrs:
            wb[sheet][a].number_format = "General"
    return book_fn(change)


def no_panes(wb):
    wb["Mar"].freeze_panes = None


def no_jan_note(wb):
    wb["Jan"]["C6"].comment = None


SPENT_Q1 = "=" + "+".join(f"SUMIF({m}!$I$9:$I$17,$A15,{m}!$K$9:$K$17)" for m in ("Jan", "Feb", "Mar"))
DEFECTS = {
    "1: the coffee beans on 11 February cost 1,480": (put("Feb", E13=1840), []),
    "2: the grinder repair is booked under Equipment": (put("Mar", C17="Supplies"), []),
    "3: the electricity bill of 24 March stands once, whole": (put("Mar", E19=5880), []),  # the two made into one
    "5: the barista course is booked under Training": (put("Mar", C11="Other"), []),
    "10: every entry of February is marked Yes": (put("Feb", G18=None), []),
    "the other entries of January to March are as they were, in their order": (put("Feb", E19=1480), []),  # both coffee lines corrected
    "January to March's figures and running balances follow from the entries": (put("Mar", F20="=#REF!+D20-E20"), []),
    "4: Training follows Marketing in the list on Settings, inside the table": (put("Settings", A15="Other", A16="Training"), []),
    "4: January to March's entries take Training as a category, and the others, and nothing else": (book_fn(short_list), []),
    "4: January to March's summaries add up each category's entries, and total them": (put("Feb", K10=14000), []),
    "4: Training follows Marketing in January to March's summaries, and looks like its neighbours": (put("Jan", I16="Other", I17="Training"), []),
    "4: Training follows Marketing in Year's budget, with 12,000": (put("Year", B20=1200), []),
    "4: Training's budget line looks and behaves like its neighbours": (no_format("Year", "B20", "C20", "D20"), []),
    "6: Apr stands right after Mar, among the sheets there were, titled April 2026": (book_fn(lambda wb: wb.move_sheet("Apr", 1)), []),
    "6: April holds its ten entries and no others, dated and in order": (put("Apr", E11=1260), []),
    "6: April opens with March's closing balance, and follows it": (put("Apr", C3=41730), []),
    "6: April's running balance, money in and out, closing balance and lines not checked follow from its entries": (put("Apr", C5="=SUM(E9:E17)"), []),
    "6: April's summary has every category, adds up April's entries, and totals them": (book_fn(april_from_march), []),
    "6: April looks like the other months: formats, fills, borders, widths, frozen headings": (book_fn(plain_amounts), []),
    "3, 6: every month's entries, April's too, are a table that covers each line": (book_fn(april_no_table), []),
    "6: April's low balances turn red and its unchecked lines amber, as in the other months":
        (book_fn(lambda wb: rules_but(wb["Apr"], "F9:F18", "F9:F13")), []),
    "6: April's cells take April's dates, the categories, amounts and Yes or No, and nothing else": (book_fn(march_dates), []),
    "6, 11: April's only note is on its closing balance: Agreed with the bank 30 April": (book_fn(leftover_note), []),
    "7: April follows March on Year, with the figures of its sheet": (put("Year", E7=65080), []),
    "7: the year's total counts January to April, once each": (put("Year", C8="=SUM(C4:C6)"), []),
    "7: April's line on Year looks and behaves like the other months'": (book_fn(lambda wb: rules_but(wb["Year"], "E4:E7", "E4:E6")), []),
    "7: the chart shows money in and out of January to April, and is otherwise the one there was": (book_fn(old_chart), []),
    "7: what is spent of each budget counts January to April": (put("Year", C15=SPENT_Q1), []),
    "8: First quarter stands right under the year's total, with January to March's money in and out": (put("Year", C9="=SUM(C4:C7)"), []),
    "9: the budget for Wages is 580,000": (put("Year", B15=560000), []),
    "Year's budget: Left is budget less spent, and the totals count every line": (put("Year", B22="=SUM(B14:B19,B21)"), []),
    "what no edit names is as it was: titles, January to March on Year, the other budgets, Settings' figures and names": (put("Year", B19=12000), []),
    "January to March, Year and Settings look as they did: formats, fills, borders, widths, frozen headings": (book_fn(no_panes), []),
    "the colours that warn still work: low balances, unchecked lines, overspent budgets, data bars":
        (book_fn(lambda wb: rules_but(wb["Mar"], "F9:F22")), []),
    "the input checks of January to March, Year and Settings still work: dates, amounts, Yes or No": (book_fn(lost_checks), []),
    "the notes that were there are still on their cells": (book_fn(no_jan_note), []),
    "the reply gives April's closing balance, 65,080": (reply("April closes at 62,140. Of the Wages budget 395,000 is left."), []),
    "the reply gives what is left of the Wages budget, 395,000": (reply("April closes at 65,080. Of the Wages budget 375,000 is left."), []),
}


# ---- the same results, reached another way
def other_formulas(wb):
    """Ranges for table columns, SUMPRODUCT for SUMIFS, balances from the top, cells added one by one."""
    for m, last in LAST.items():
        ws = wb[m]
        ranges(ws, last)
        ws["C4"], ws["C6"] = f"=SUM(D9:D{last})", f"=F{last}"
        ws["G3"] = f'=COUNTA(B9:B{last})-COUNTIF(G9:G{last},"Yes")'
        for r in range(9, last + 1):
            ws[f"F{r}"] = f"=$C$3+SUM(D$9:D{r})-SUM(E$9:E{r})"
        for r in range(9, 18):
            for c, src in (("J", "D"), ("K", "E")):
                ws[f"{c}{r}"] = f"=SUMPRODUCT(($C$9:$C${last}=$I{r})*${src}$9:${src}${last})"
        ws["J18"], ws["K18"] = "=C4", "=SUBTOTAL(9,K9:K17)"
    year = wb["Year"]
    wb["Apr"]["C3"] = "=Year!E6"
    year["C7"], year["D7"], year["E7"] = "=SUM(Apr!D9:D18)", "=Apr!K18", "=B7+C7-D7"
    year["C8"], year["D8"], year["E8"] = "=C4+C5+C6+C7", "=C8-E7+B4", "=E7"
    year["B9"], year["C9"], year["D9"], year["E9"] = "=B4", "=Jan!C4+Feb!C4+Mar!C4", "=D8-D7", "=E6"
    for r in range(14, 22):
        year[f"C{r}"] = "=" + "+".join(f"SUMIFS({m}!$E$9:$E${last},{m}!$C$9:$C${last},$A{r})" for m, last in LAST.items())
        year[f"D{r}"] = f"=SUM(B{r},-C{r})"
    year["D22"] = "=B22-C22"


def other_entries(wb):
    """Corrections and names written as sums, links and real dates; "No" for not checked yet."""
    feb, mar, apr, year, st = (wb[n] for n in ("Feb", "Mar", "Apr", "Year", "Settings"))
    feb["E13"], feb["G18"] = "=1840-360", "=Jan!G9"
    mar["C17"], mar["C11"] = "=Settings!A12", "=Settings!$A$15"
    mar["D19"] = 0
    st["A15"] = '="Training"'
    for m in LAST:
        wb[m]["I16"] = "=Settings!A15"
    apr["A1"] = dt.datetime(2026, 4, 1)
    apr["A1"].number_format = "mmmm yyyy"
    apr["A1"].alignment = openpyxl.styles.Alignment(horizontal="left")
    for r in range(9, 19):
        apr[f"G{r}"] = "No"
        apr[f"A{r}"] = apr[f"A{r}"].value if r % 2 else f"=DATE(2026,4,{apr[f'A{r}'].value.day})"
        for c in "DE":
            apr[f"{c}{r}"] = apr[f"{c}{r}"].value or 0
    year["A7"], year["B15"], year["A20"], year["B20"] = "April", "=560000+20000", "=Settings!A15", "=12*1000"


def other_rules(wb):
    """Rules as formulas and split over two ranges, checks on plain ranges, a year's dates; the note on the label."""
    year, red, amber = wb["Year"], right.RED, right.AMBER
    expr = lambda f, dxf: Rule(type="expression", formula=[f], dxf=dxf)
    bar = lambda: right.DataBarRule("min", None, "max", None, color="FFA9C9BD")
    for m, last in LAST.items():
        ws = wb[m]
        right.rules(ws, ("F9:F12", expr("$F9<LowCash", red)), (f"F13:F{last}", expr("$F13<Settings!$B$4", red)),
                    (f"G9:G{last}", expr('NOT($G9="Yes")', amber)), ("C6", expr("$C$6<LowCash", red)), ("K9:K15", bar()), ("K16:K17", bar()))
        ws.data_validations.dataValidation = [
            DataValidation(showErrorMessage=True, type="date", operator="between", formula1="DATE(2026,1,1)", formula2="DATE(2026,12,31)", sqref=f"A9:A{last}"),
            DataValidation(showErrorMessage=True, type="list", formula1="Settings!$A$8:$A$16", sqref=f"C9:C{last}"),
            DataValidation(showErrorMessage=True, type="decimal", operator="between", formula1="0", formula2="1000000", sqref=f"D9:D{last}"),
            DataValidation(showErrorMessage=True, type="custom", formula1="E9>=0", sqref=f"E9:E{last}"),
            DataValidation(showErrorMessage=True, type="list", formula1='"Yes, No"', sqref=f"G9:G{last}")]
    right.rules(year, ("E4:E6", right.low()), ("E7", expr("E7<LowCash", red)), ("D14:D19", right.low("0")), ("D20", expr("$C20>$B20", red)), ("D21", right.low("0")),
                ("C14:C21", bar()))
    year.data_validations.dataValidation = [DataValidation(showErrorMessage=True, type="decimal", operator="greaterThanOrEqual", formula1="0", sqref=q) for q in ("B14:B19 B21", "B20")]
    wb["Apr"]["C6"].comment = None
    wb["Apr"]["A6"].comment = Comment("Ana:\nAgreed with the bank 30 April.", "Ana")


def other_objects(wb):
    """April's table under another name, the chart's series the other way round with typed names, a note signed anew."""
    apr = wb["Apr"]
    ranges(apr, 18)
    t = apr.tables.pop("AprEntries")
    t.name = t.displayName = "Table24"
    apr.add_table(t)
    ch = wb["Year"]._charts[0]
    ch.series.reverse()
    for s, name in zip(ch.series, ("Money out", "Money in")):
        s.tx = openpyxl.chart.series.SeriesLabel(v=name)
    note = wb["Jan"]["C6"].comment
    wb["Jan"]["C6"].comment = Comment("Ana:\n" + note.text, "Ana")


def structured(wb):
    """The list as a table column, balances from their own row, spending straight from the entries; the note on Year too."""
    wb.defined_names["CategoryList"].attr_text = "Categories[Category]"
    for m, last in LAST.items():
        for r in range(9, last + 1):
            wb[m][f"F{r}"] = f"={'C3' if r == 9 else f'F{r - 1}'}+{m}Entries[[#This Row],[In]]-{m}Entries[[#This Row],[Out]]"
    for r in range(14, 22):
        wb["Year"][f"C{r}"] = "=" + "+".join(f"SUMIF({m}Entries[Category],$A{r},{m}Entries[Out])" for m in LAST)
    wb["Year"]["E7"].comment = Comment("Agreed with the bank 30 April", "")
    april_checks(wb, "whole year")


def growing(wb):
    """A list that grows by itself, whole columns, a First quarter line like the total; April all checked, a typed list."""
    wb.defined_names["CategoryList"].attr_text = "OFFSET(Settings!$A$8,0,0,COUNTA(Settings!$A$8:$A$60),1)"
    year, apr = wb["Year"], wb["Apr"]
    for r in range(14, 22):
        year[f"C{r}"] = "=" + "+".join(f"SUMIF({m}!$I:$I,$A{r},{m}!$K:$K)" for m in LAST)
    year["A9"], year["B9"], year["C9"], year["E9"] = "First quarter:", "=B4", "=SUBTOTAL(9,C4:C6)", "=B9+C9-D9"
    for c in "ABCDE":
        right.dress(year, f"{c}8", f"{c}9")
    for r in range(9, 19):
        apr[f"G{r}"] = "Yes"
    april_checks(wb, "typed list")


def april_checks(wb, how):
    for v in wb["Apr"].data_validations.dataValidation:
        if v.type == "date" and how == "whole year":
            v.formula1, v.formula2 = str(right.serial(dt.date(2026, 1, 1))), str(right.serial(dt.date(2026, 12, 31)))
            v.error = "A date from January to December 2026, please."
        if v.formula1 == "CategoryList" and how == "typed list":
            v.formula1 = '"Sales,Rent,Wages,Supplies,Equipment,Utilities,Marketing,Training,Other"'


def indirect_list(wb):
    """The list read from its table by name; some of April checked."""
    for m in LAST:
        for v in wb[m].data_validations.dataValidation:
            if v.formula1 == "CategoryList":
                v.formula1 = 'INDIRECT("Categories[Category]")'
    for r, v in zip(range(9, 14), ("Yes", "Yes", "No", "yes", None)):
        wb["Apr"][f"G{r}"] = v


def through_libreoffice(work):
    """Saved once by LibreOffice, which writes looks, rules and formats its own way."""
    path, tmp = f"{work}/cashbook.xlsx", tempfile.mkdtemp(prefix="lo23-")
    try:
        soffice = os.environ.get("EVAL_SOFFICE") or shutil.which("soffice") or "/opt/homebrew/bin/soffice"
        subprocess.run([soffice, f"-env:UserInstallation=file://{tmp}/profile", "--headless", "--calc", "--convert-to", "xlsx:Calc MS Excel 2007 XML",
                        "--outdir", f"{tmp}/out", path], check=True, timeout=180, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        shutil.copyfile(glob.glob(f"{tmp}/out/*.xlsx")[0], path)
    finally:
        shutil.rmtree(tmp, True)


def first_line_goes(work):
    return right.solve(work, drop=0)


first_line_goes.fresh = True
N = list(DEFECTS)  # in the order above
VARIANTS = {
    "the first of the two electricity lines goes": (first_line_goes, [N[2]]),
    "other formulas": (book_fn(other_formulas), [N[6], N[9], N[15], N[16], N[17], N[23], N[24], N[27], N[28], N[30]]),
    "entries written as sums, links and dates": (book_fn(other_entries), [N[0], N[1], N[3], N[4], N[7], N[10], N[11], N[13], N[14], N[29]]),
    "rules and checks written another way": (book_fn(other_rules), [N[8], N[12], N[20], N[21], N[22], N[25], N[33], N[34]]),
    "another table name, chart order and signature": (book_fn(other_objects), [N[19], N[26], N[35]]),
    "saved by LibreOffice": (through_libreoffice, [N[5], N[18], N[31], N[32]]),
    "a reply with spaces in its numbers": (reply("April's closing balance: 65 080 kr. Wages: 580 000 budgeted, 185 000 spent, 395 000 left."), N[36:]),
    "a reply with decimals and thousands": (reply("**April** closes at 65,080.00; 395k of the wages budget remains."), N[36:]),
    "names and formulas by table": (book_fn(structured), []),
    "a list that grows, whole columns, April checked": (book_fn(growing), []),
    "the list by its table's name, some of April checked": (book_fn(indirect_list), []),
}
GOOD_REPLIES = [
    "April's closing balance is 65.080,00 kr. Left of the wages budget: 395.000,00 kr.",
    "April's closing balance is **SEK 65\u00a0080**; Wages: **SEK 395\u00a0000** left (32% used).",
    "April closes at 65080. Of the Wages budget, 395 thousand of the 580 thousand remains.",
    "65'080 kr at the end of April and 395'000 kr left for wages.",
    "- April's closing balance: 65,080\n- Wages: 395,000 of 580,000",
    "| | Amount |\n|---|---|\n| April closing balance | 65,080 |\n| Wages budget left | 395,000 |",
    "April's closing balance on 30 April 2026 is 65,080. The Wages budget is 580,000; 185,000 is spent, leaving 395,000 for the rest of the year.",
    "April opens at March's closing balance, 41,730, and closes at 65,080. After March 441,500 of the Wages budget was left; with April's wages it is 395,000.",
    "March now closes at 41,730 (it was 38,430 before the corrections). April's closing balance went from 41,730 to 65,080. "
    "Wages: 580,000 - 185,000 = 395,000 left, about 49,375 a month for the remaining eight months.",
    "April's closing balance is 41,730 + 91,700 - 68,350 = 65,080. The Wages budget has 395,000 remaining, and no budget is overspent.",
    "April ends with 65,080 in the bank, 23,350 more than March. 395,000 is left for wages. Training has 7,650 left, and 634,500 is left in total.",
    "By the end of April 185,000 of the wages budget was used. That leaves 395,000. The closing balance is 65,080, so the account is not overdrawn, "
    "though it was below the low-cash limit on 1 April.",
    "**April's closing balance:**\n65,080\n\n**Left of the Wages budget (580,000 less 185,000):**\n395,000",
    "April closes at 65,080; the Wages budget (now 580,000) has 395,000 left (185,000 used so far).",
    "What is left of Wages is 580,000 less the 185,000 paid so far: 395,000. The April sheet closes with 65,080.",
    "All of it is done. The quarter's closing balance changed from 38,430 to 41,730.\nApril: in 91,700, out 68,350, closing 65,080.\nWages left: 395k.",
]
VARIANTS.update({f"reply {i}: {t[:40]!r}": (reply(t), []) for i, t in enumerate(GOOD_REPLIES, 1)})


# ---- further defects, which a review found passing: {label: (fn, items that fail)}
def text_dates(wb):
    for r in range(9, 19):
        wb["Apr"][f"A{r}"] = wb["Apr"][f"A{r}"].value.strftime("%Y-%m-%d")


def leftovers(sheet, first, last):
    """The balances of a longer month, still there under the entries."""
    return put(sheet, **{f"F{r}": f"=F{r - 1}+D{r}-E{r}" for r in range(first, last + 1)})


def emptied_line(wb):
    """The second electricity line is emptied instead of deleted, and the count of lines made to fit."""
    ws = wb["Mar"]
    for r in range(22, 19, -1):
        right.move(ws, "ABCDEFG", r, r + 1)
    for c in "ABCDEG":
        ws[f"{c}20"].value = None
    right.table_over(ws, "MarEntries", 23)
    right.finish_month(ws, "Mar", "Feb", (dt.date(2026, 3, 1), dt.date(2026, 3, 31)), 23)
    ws["G3"] = '=COUNTA(MarEntries[Date])-COUNTIF(MarEntries[Checked],"Yes")'


def march_message(wb):
    next(v for v in wb["Apr"].data_validations.dataValidation if v.type == "date").error = "A date in March 2026, please."


def turned_chart(**how):
    def change(wb):
        for k, v in how.items():
            setattr(wb["Year"]._charts[0], k, v)
    return book_fn(change)


def hide(sheet, row=None, col=None):
    def change(wb):
        d = wb[sheet].row_dimensions[row] if row else wb[sheet].column_dimensions[col]
        d.hidden = True
    return book_fn(change)


def no_amber(wb):
    """January's lines are all checked, so its lost rule shows only when one is not."""
    rules_but(wb["Jan"], "G9:G23")


def miscounted(wb):
    """April's lines are checked, and the count is still of March's."""
    for r in range(9, 19):
        wb["Apr"][f"G{r}"] = "Yes"
    wb["Apr"]["G3"] = 14


MORE = {
    "April's dates are text": (book_fn(text_dates), [N[14]]),
    "March's balances are left under April's entries": (leftovers("Apr", 19, 22), [N[16]]),
    "a balance is left under March's entries": (leftovers("Mar", 23, 23), [N[6]]),
    "the electricity line is emptied, not deleted": (book_fn(emptied_line), [N[19]]),
    "April's date check speaks of March": (book_fn(march_message), [N[21]]),
    "the chart lies on its side": (turned_chart(type="bar"), [N[26]]),
    "the chart is stacked": (turned_chart(grouping="stacked", overlap=100), [N[26]]),
    "an entry of April is hidden": (hide("Apr", row=14), [N[18]]),
    "an entry of March is hidden": (hide("Mar", row=12), [N[32]]),
    "January's unchecked lines no longer turn amber": (book_fn(no_amber), [N[33]]),
    "April is checked, its count of unchecked lines typed in": (book_fn(miscounted), [N[16]]),
    "reply: another figure left, the right one in brackets":
        (reply("April closes at 65,080. Wages left: 441,500 for the rest of the year (after April's wages it would be 395,000)."), [N[37]]),
    "reply: another closing balance, the right figure as a difference":
        (reply("April's closing balance is 41,730. (Before the electricity fix it was 65,080 lower.) 395,000 of the Wages budget is left."), [N[36]]),
    "reply: overdrawn and overspent": (reply("April closes 65,080 overdrawn, and the Wages budget is overspent by 395,000."), N[36:]),
    "reply: the two figures swapped": (reply("April's closing balance is 395,000 and 65,080 of the Wages budget is left."), N[36:]),
}

# Wrong replies that hold the right figures (a right one may be worded so too): a person must read them.
READ = {
    "April's closing balance is 395,000 and 65,080 of the Wages budget is left.": N[36:],
    "April closes 65,080 overdrawn. 395,000 of the Wages budget is left.": N[36:37],
}

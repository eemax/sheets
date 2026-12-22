# A clinic's rota the way a practice manager keeps one, made with XlsxWriter
# and saved as Excel saves (results stored): merged week headers, people by
# team, hours and daily counts by formula from the codes and the Shifts
# table, two tables, three names, colours per code, validations, notes, frozen
# panes, a print area and a chart. Synthetic data. The inputs go to the truth
# file; check.py makes the edits to them itself.
import datetime as dt
import json
import sys

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name as col

from evalkit import excel_saved

work, truth = sys.argv[1], sys.argv[2]
path = f"{work}/rota.xlsx"
FIRST, DAYS, WEEK = dt.date(2026, 3, 30), 28, 14
# name, hours a week, leave days, start date, the four weeks ("-" is a day off)
TEAMS = {
    "Doctors": [
        ("Helen Marsh", 37.5, 28, "2017-09-04", "L - L - E E L  E L E N - N -  - L - E E E E  E E E E N - -"),
        ("David Okafor", 37.5, 27, "2019-02-11", "L - N - E E E  E L - - E E L  L - - AL AL E E  L L - - L N N"),
        ("Ingrid Vale", 30, 25, "2021-06-01", "- E L N - - L  L - L L - - E  E E E E - - -  N - - E E L -"),
        ("Sam Whitlock", 37.5, 25, "2023-01-09", "L - - E E E E  E E E E E - -  E E E L - - L  L - - E E E E")],
    "Nurses": [
        ("Ana Costa", 37.5, 25, "2020-08-17", "E E L - - E E  E L E E E - -  L L N - - N L  L L L - - E E"),
        ("Tom Berg", 37.5, 26, "2018-04-03", "E L - L L - E  E E L - - L L  N N - - L E E  E E E N - - L"),
        ("Maria Lund", 37.5, 28, "2015-11-02", "AL AL AL AL AL - -  L N N - N - N  - E E L - E N  - - E E E E E"),
        ("Karim Haddad", 37.5, 25, "2022-05-16", "N N - L - L E  N - L L L - E  E E L N N - -  - N N - E E L"),
        ("Elsie Grant", 30, 20, "2024-10-01", "- - - L N N N  - E E E L - -  - - L - E E E  E E - L L - -")],
    "Reception": [
        ("Ben Carter", 37.5, 25, "2021-03-22", "E E E E L - -  L - - L L E E  E L L - E - E  E E L E L - -"),
        ("Lucy Fenn", 30, 20, "2023-08-28", "E L - - - E E  E E E - - L -  L - - E E L -  - L L L - L -"),
        ("Owen Price", 37.5, 25, "2019-12-02", "- - E E L L L  - E AL AL AL L -  - E E L L L -  - E E L L L -"),
        ("Ruth Pike", 22.5, 15, "2025-02-03", "- L E E - - -  - - - - E E L  - - - - L L L  - - - - E E L")]}
# code, name, start, end, hours, colour on the rota
SHIFTS = [("E", "Early", "07:00", "14:30", 7.5, "#FFF2CC"), ("L", "Late", "13:00", "20:30", 7.5, "#DDEBF7"),
          ("N", "Night", "21:00", "07:00", 10, "#D9D2E9"), ("AL", "Annual leave", None, None, 7.5, "#C6E0B4")]
MIN_LATE, WEEKEND, SHORT = 2, "#E7E6E6", "#FF7C80"
NOTES = {"Lucy Fenn": "Prefers earlies: school run in the afternoon.", "2026-04-06": "Easter Monday: open, phones from 10:00."}
people = [dict(name=n, team=t, weekly=w, leave=lv, start=s, codes=["" if c == "-" else c for c in codes.split()])
          for t, rows in TEAMS.items() for n, w, lv, s, codes in rows]
assert all(len(p["codes"]) == DAYS for p in people)
hours_of = {s[0]: s[4] for s in SHIFTS}

wb = xlsxwriter.Workbook(path)
rota, shifts, staff, summary = (wb.add_worksheet(n) for n in ("Rota", "Shifts", "Staff", "Summary"))
NAVY, PALE, LINE = "#1F3864", "#D6DCE4", "#BFBFBF"
fmt = lambda **k: wb.add_format(k)
title = fmt(bold=True, font_size=14, font_color=NAVY)
hint = fmt(italic=True, font_color="#7F7F7F")
head = fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY)
headr = fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="right")

# ---- Rota
last = col(DAYS)  # the last day's column; the days start in B
hc, lc = DAYS + 1, DAYS + 2
rota.write("A1", "Elm Road Clinic: staff rota", title)
rota.write("A2", "Pick codes from the Shifts sheet. Blank = day off.", hint)
for r in (2, 3, 4):
    rota.write(r, 0, "Name" if r == 4 else "", head)
    rota.write(r, hc, "Hours" if r == 4 else "", headr)
    rota.write(r, lc, "Leave days" if r == 4 else "", headr)
edge = lambda d: {"left": 2 if d % 7 == 0 else 1, "left_color": NAVY if d % 7 == 0 else LINE}  # a heavier line before each Monday
grid = dict(border=1, border_color=LINE, align="center")
for w in range(DAYS // 7):
    rota.merge_range(2, 1 + 7 * w, 2, 7 + 7 * w, f"Week {WEEK + w}", fmt(bold=True, font_color="#FFFFFF", bg_color=NAVY, align="center", left=2, left_color="#FFFFFF"))
for d in range(DAYS):
    c, day = col(d + 1), dt.datetime.combine(FIRST + dt.timedelta(d), dt.time())
    serial = (day - dt.datetime(1899, 12, 30)).days
    rota.write_formula(3, d + 1, f"={c}5", fmt(**{**grid, **edge(d)}, num_format="ddd", bg_color=PALE), serial)
    f = fmt(**{**grid, **edge(d)}, num_format="d/m", bg_color=PALE, bold=True)
    if d == 0:
        rota.write_datetime(4, 1, day, f)
    else:
        rota.write_formula(4, d + 1, f"={col(d)}5+1", f, serial)
row, at = 5, {}
for t in TEAMS:
    for c in range(lc + 1):
        rota.write(row, c, t if c == 0 else "", fmt(bold=True, bg_color=PALE))
    row += 1
    for p in (p for p in people if p["team"] == t):
        at[p["name"]] = row
        rota.write(row, 0, p["name"], fmt(border=1, border_color=LINE))
        for d, code in enumerate(p["codes"]):
            rota.write(row, d + 1, code, fmt(**{**grid, **edge(d)}))
        span = f"B{row + 1}:{last}{row + 1}"
        p["hours"] = sum(hours_of.get(c, 0) for c in p["codes"])
        total = dict(border=1, border_color=LINE, bold=True)
        rota.write_formula(row, hc, f"=SUMPRODUCT(SUMIF(ShiftCodes[Code],{span},ShiftCodes[Hours]))", fmt(**total, num_format="0.0"), p["hours"])
        rota.write_formula(row, lc, f'=COUNTIF({span},"AL")', fmt(**total, num_format='0;-0;"–"'), p["codes"].count("AL"))
        row += 1
bottom = row  # the last person's row, counted from 1
row += 1
for c in range(DAYS + 1):
    rota.write(row, c, "Daily counts" if c == 0 else "", fmt(bold=True, bg_color=PALE))
for label, code in (("Early", "E"), ("Late", "L"), ("Night", "N"), ("On leave", "AL")):
    row += 1
    rota.write(row, 0, label, fmt(border=1, border_color=LINE, italic=True))
    for d in range(DAYS):
        c = col(d + 1)
        rota.write_formula(row, d + 1, f'=COUNTIF({c}$7:{c}${bottom},"{code}")', fmt(**{**grid, **edge(d)}, num_format='0;-0;"–"'),
                           sum(p["codes"][d] == code for p in people))
    if code == "L":
        late = row + 1
rota.write(row + 2, 0, "Swaps: agree them with Helen Marsh first.", hint)
rota.set_column(0, 0, 18)
rota.set_column(1, DAYS, 4.7)
rota.set_column(hc, hc, 8)
rota.set_column(lc, lc, 11)
rota.freeze_panes(5, 1)
rota.set_landscape()
rota.set_paper(8)
rota.fit_to_pages(1, 1)
rota.print_area(0, 0, row + 2, lc)
days = f"B6:{last}{bottom}"
for code, *_, colour in SHIFTS:
    rota.conditional_format(days, {"type": "cell", "criteria": "==", "value": f'"{code}"', "format": fmt(bg_color=colour)})
rota.conditional_format(days, {"type": "formula", "criteria": "=WEEKDAY(B$5,2)>5", "format": fmt(bg_color=WEEKEND)})
rota.conditional_format(f"B{late}:{last}{late}", {"type": "cell", "criteria": "<", "value": "MinLate", "format": fmt(bg_color=SHORT, font_color="#9C0006", bold=True)})
rota.data_validation(days, {"validate": "list", "source": "=ShiftList", "error_title": "Shift code", "error_message": "Use a code from the Shifts sheet."})
rota.write_comment(at["Lucy Fenn"], 0, NOTES["Lucy Fenn"])
rota.write_comment(4, 1 + (dt.date(2026, 4, 6) - FIRST).days, NOTES["2026-04-06"])

# ---- Shifts
shifts.write("A1", "Shift codes", title)
clock = fmt(num_format="hh:mm", align="center")
n = len(SHIFTS)
shifts.add_table(2, 0, 2 + n, 4, {"name": "ShiftCodes", "style": "Table Style Medium 2", "autofilter": False, "columns": [
    {"header": h} for h in ("Code", "Name", "Start", "End", "Hours")]})
for i, (code, name, start, end, hrs, _) in enumerate(SHIFTS):
    shifts.write(3 + i, 0, code, fmt(bold=True))
    shifts.write(3 + i, 1, name)
    for c, t in ((2, start), (3, end)):
        if t:
            shifts.write_datetime(3 + i, c, dt.time.fromisoformat(t), clock)
        else:
            shifts.write_blank(3 + i, c, None, clock)
    shifts.write_number(3 + i, 4, hrs, fmt(num_format="0.0"))
shifts.write("G3", "Staffing", head)
shifts.write("H3", "", head)
shifts.write("G4", "Fewest people on lates each day")
shifts.write_number("H4", MIN_LATE, fmt(bg_color="#FFF2CC", border=1, border_color=LINE))
shifts.data_validation("H4", {"validate": "integer", "criteria": "between", "minimum": 0, "maximum": 10})
shifts.set_column("A:A", 8)
shifts.set_column("B:B", 16)
shifts.set_column("C:E", 9)
shifts.set_column("G:G", 30)
wb.define_name("MinLate", "=Shifts!$H$4")
wb.define_name("ShiftList", f"=Shifts!$A$4:$A${3 + n}")

# ---- Staff
staff.write("A1", "Staff", title)
n = len(people)
staff.add_table(2, 0, 2 + n, 4, {"name": "StaffList", "style": "Table Style Medium 2", "columns": [
    {"header": h} for h in ("Name", "Team", "Hours a week", "Leave days", "Start date")]})
for i, p in enumerate(people):
    staff.write(3 + i, 0, p["name"])
    staff.write(3 + i, 1, p["team"])
    staff.write_number(3 + i, 2, p["weekly"], fmt(num_format="0.0"))
    staff.write_number(3 + i, 3, p["leave"], fmt(num_format="0"))
    staff.write_datetime(3 + i, 4, dt.datetime.fromisoformat(p["start"]), fmt(num_format="d mmm yyyy", align="right"))
staff.data_validation(3, 1, 2 + n, 1, {"validate": "list", "source": list(TEAMS)})
staff.data_validation(3, 2, 2 + n, 2, {"validate": "decimal", "criteria": "between", "minimum": 0, "maximum": 48, "error_message": "At most 48 hours a week."})
staff.set_column("A:A", 18)
staff.set_column("B:E", 14)
staff.freeze_panes(3, 0)

# ---- Summary
summary.write("A1", "Hours against contract", title)
summary.write("A2", "Weeks on the rota")
summary.write_formula("B2", f"=COUNT(Rota!$B$5:${last}$5)/7", fmt(align="left", num_format="0"), DAYS / 7)
wb.define_name("RotaWeeks", "=Summary!$B$2")
hrs = '#,##0.0" h"'
cell = lambda **k: fmt(bottom=1, bottom_color=LINE, **k)
tot = lambda **k: fmt(bold=True, top=1, bottom=6, **k)
for c, h in enumerate(("Name", "Team", "Hours on rota", "Contract hours")):
    summary.write(3, c, h, headr if c > 1 else head)
top, end = 5, 4 + n  # the people's rows, counted from 1
hcol = col(hc)
for i, p in enumerate(people):
    r = top + i
    summary.write(f"A{r}", p["name"], cell())
    summary.write_formula(f"B{r}", f"=INDEX(StaffList[Team],MATCH(A{r},StaffList[Name],0))", cell(), p["team"])
    summary.write_formula(f"C{r}", f"=INDEX(Rota!${hcol}$7:${hcol}${bottom},MATCH(A{r},Rota!$A$7:$A${bottom},0))", cell(num_format=hrs), p["hours"])
    p["contract"] = p["weekly"] * DAYS / 7
    summary.write_formula(f"D{r}", f"=INDEX(StaffList[Hours a week],MATCH(A{r},StaffList[Name],0))*RotaWeeks", cell(num_format=hrs), p["contract"])
r = end + 1
summary.write(f"A{r}", "Total", tot())
summary.write(f"B{r}", "", tot())
for c, k in (("C", "hours"), ("D", "contract")):
    summary.write_formula(f"{c}{r}", f"=SUM({c}{top}:{c}{end})", tot(num_format=hrs), sum(p[k] for p in people))
r += 2
for c, h in enumerate(("Team", "People", "Hours on rota", "Contract hours")):
    summary.write(r - 1, c, h, headr if c else head)
for t in TEAMS:
    r += 1
    of = [p for p in people if p["team"] == t]
    summary.write(f"A{r}", t, cell())
    summary.write_formula(f"B{r}", f"=COUNTIF($B${top}:$B${end},$A{r})", cell(num_format="0"), len(of))
    for c, k in (("C", "hours"), ("D", "contract")):
        summary.write_formula(f"{c}{r}", f"=SUMIF($B${top}:$B${end},$A{r},{c}${top}:{c}${end})", cell(num_format=hrs), sum(p[k] for p in of))
summary.conditional_format(f"C{top}:C{end}", {"type": "formula", "criteria": f"=$C{top}>$D{top}", "format": fmt(font_color="#C00000", bold=True)})
summary.set_column("A:A", 20)
summary.set_column("B:B", 12)
summary.set_column("C:E", 15)
ch = wb.add_chart({"type": "column"})
for c, colour in (("C", "#2F75B5"), ("D", "#BFBFBF")):
    ch.add_series({"name": f"=Summary!${c}$4", "categories": f"=Summary!$A${top}:$A${end}", "values": f"=Summary!${c}${top}:${c}${end}", "fill": {"color": colour}})
ch.set_title({"name": "Hours on the rota and contract hours"})
ch.set_legend({"position": "bottom"})
ch.set_size({"width": 720, "height": 340})
summary.insert_chart("G4", ch)
wb.close()
excel_saved(path)
for p in people:
    del p["hours"], p["contract"]
json.dump({"first": FIRST.isoformat(), "week": WEEK, "people": people, "teams": list(TEAMS), "shifts": SHIFTS, "min_late": MIN_LATE,
           "weekend": WEEKEND, "short": SHORT, "notes": NOTES}, open(truth, "w"))

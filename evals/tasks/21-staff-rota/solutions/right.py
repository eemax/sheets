# The rota's ten edits done right with openpyxl alone (no sheets). openpyxl
# moves cells but not what points at them, so shift() does what Excel does:
# formulas, conditional formats, validations, names, tables, merged cells,
# widths, the print area and the chart all follow an insertion.
import copy
import datetime as dt
import re
import sys

import openpyxl
from openpyxl.comments import Comment
from openpyxl.formatting.formatting import ConditionalFormattingList
from openpyxl.formula.translate import Translator
from openpyxl.utils import column_index_from_string as n_of, get_column_letter as letter
from openpyxl.worksheet.dimensions import ColumnDimension

REF = re.compile(r"((?:'[^']+'|\b[A-Za-z_]\w*)!)?(?<![\w.\[$])(\$?)([A-Z]{1,3})(\$?)(\d+)(?::(\$?)([A-Z]{1,3})(\$?)(\d+))?(?![\w(\[!])")


def moved(text, home, sheet, axis, at, n, grow):
    """A formula with its references to SHEET moved for N rows or columns
    inserted before AT. GROW: a range that ends right before AT takes them in."""
    def one(m):
        own = (m.group(1) or home + "!").rstrip("!").strip("'")
        if own != sheet:
            return m.group(0)
        ends = [[m.group(2), n_of(m.group(3)), m.group(4), int(m.group(5))]]
        if m.group(7):
            ends.append([m.group(6), n_of(m.group(7)), m.group(8), int(m.group(9))])
        k = 1 if axis == "col" else 3
        lo, hi = ends[0][k], ends[-1][k]
        if hi >= at or (grow and lo < hi == at - 1):
            ends[-1][k] += n
        if len(ends) > 1 and lo >= at:
            ends[0][k] += n
        return (m.group(1) or "") + ":".join(f"{a}{letter(c)}{b}{r}" for a, c, b, r in ends)
    parts = re.split(r'("[^"]*")', text)
    return "".join(p if i % 2 else REF.sub(one, p) for i, p in enumerate(parts))


def shift(wb, sheet, axis, at, n=1, grow=False):
    """Insert N rows or columns before AT, as Excel does."""
    ws = wb[sheet]
    mv = lambda t, home=sheet, g=grow: moved(t, home, sheet, axis, at, n, g)
    refs = lambda sq, g=grow: " ".join(mv(p, g=g) for p in str(sq).split())
    merged = [str(r) for r in ws.merged_cells.ranges]
    for r in merged:
        ws.unmerge_cells(r)
    if axis == "col":
        wide = {}
        for d in list(ws.column_dimensions.values()):
            wide.update({c: d.width for c in range(d.min or n_of(d.index), (d.max or n_of(d.index)) + 1)})
        ws.insert_cols(at, n)
        ws.column_dimensions.clear()
        for c, w in wide.items():
            c += n if c >= at else 0
            ws.column_dimensions[letter(c)] = ColumnDimension(ws, index=letter(c), width=w, customWidth=True)
    else:
        ws.insert_rows(at, n)
    for r in merged:
        ws.merge_cells(refs(r, False))
    for s in wb.worksheets:
        for row in s.iter_rows():
            for c in row:
                if isinstance(c.value, str) and c.value.startswith("="):
                    c.value = mv(c.value, s.title)
        old, s.conditional_formatting = s.conditional_formatting, ConditionalFormattingList()
        for cf in old:
            for rule in cf.rules:
                rule.formula = [mv(f, s.title) for f in rule.formula]
                s.conditional_formatting.add(refs(cf.sqref) if s is ws else str(cf.sqref), rule)
        for v in s.data_validations.dataValidation:
            v.formula1, v.formula2 = (f and (f if f.startswith('"') else mv(f, s.title)) for f in (v.formula1, v.formula2))
            if s is ws:
                v.sqref = openpyxl.worksheet.cell_range.MultiCellRange(refs(v.sqref))
        for ch in s._charts:
            for ser in ch.series:
                for src in (ser.cat and (ser.cat.strRef or ser.cat.numRef), ser.val and ser.val.numRef, ser.tx and ser.tx.strRef):
                    if src:
                        src.f = mv(src.f, s.title)
                        src.strCache = src.numCache = None
    for d in wb.defined_names.values():
        d.attr_text = mv(d.attr_text)
    for t in ws.tables.values():
        t.ref = mv(t.ref)
        if t.autoFilter:
            t.autoFilter.ref = t.ref
    if ws.print_area:
        ws.print_area = mv(ws.print_area.split("!")[-1])


def dress(ws, src, dst, value=False):
    """Give DST the look of SRC, and its formula (or with VALUE its value)."""
    a, b = ws[src], ws[dst]
    b._style = copy.copy(a._style)
    if isinstance(a.value, str) and a.value.startswith("="):
        b.value = Translator(a.value, origin=src).translate_formula(dst)
    elif value:
        b.value = a.value


def row_of(ws, text, first=1):
    return next(r for r in range(first, ws.max_row + 1) if ws[f"A{r}"].value == text)


def new_week(wb):
    """The week of 27 April, after AC, with the shifts of the week before."""
    ws = wb["Rota"]
    shift(wb, "Rota", "col", 30, 7, grow=True)
    for c in range(30, 37):
        src, dst = letter(c - 7), letter(c)
        for r in range(3, ws.max_row + 1):
            if type(ws[f"{src}{r}"]).__name__ != "MergedCell":
                dress(ws, f"{src}{r}", f"{dst}{r}", value=5 < r < row_of(ws, "Daily counts"))
            else:
                ws[f"{dst}{r}"]._style = copy.copy(ws[f"{src}{r}"]._style)
        ws.column_dimensions[dst] = ColumnDimension(ws, index=dst, width=ws.column_dimensions[src].width, customWidth=True)
    ws["AD3"] = "Week 18"
    ws.merge_cells("AD3:AJ3")


def staff_and_shifts(wb):
    st, sh = wb["Staff"], wb["Shifts"]
    shift(wb, "Staff", "row", 17, 1, grow=True)
    for c, v in zip("ABCDE", ["Priya Nair", "Nurses", 30, 20, dt.datetime(2026, 4, 13)]):
        dress(st, f"{c}16", f"{c}17")
        st[f"{c}17"] = v
    shift(wb, "Shifts", "row", 8, 1, grow=True)
    for c, v in zip("ABCDE", ["T", "Training", dt.time(9), dt.time(17), 7.5]):
        dress(sh, f"{c}4", f"{c}8")
        sh[f"{c}8"] = v
    sh["D5"], sh["E5"], sh["H4"] = dt.time(21), 8, 3


def people_and_codes(wb):
    ws = wb["Rota"]
    shift(wb, "Rota", "row", 17)
    for c in range(1, 32):
        dress(ws, f"{letter(c)}16", f"{letter(c)}17")
    ws["A17"] = "Priya Nair"
    for c in range(2, 30):  # B is 30 March, so P is 13 April
        if c >= 16 and (c - 2) % 7 < 5:
            ws.cell(17, c).value = "E"
    ana, tom, sam, ben = (row_of(ws, n) for n in ("Ana Costa", "Tom Berg", "Sam Whitlock", "Ben Carter"))
    ws[f"K{ana}"].value, ws[f"K{tom}"].value = ws[f"K{tom}"].value, ws[f"K{ana}"].value
    ws[f"R{sam}"] = ws[f"S{sam}"] = "T"
    for c in range(21, 30):
        ws.cell(ben, c).value = None
    ws[f"A{ben}"].comment = Comment("Last day 17 April", "Rota")


def training_row(wb):
    ws = wb["Rota"]
    r = row_of(ws, "On leave") + 1
    shift(wb, "Rota", "row", r)
    for c in range(1, 30):
        a = f"{letter(c)}{r}"
        dress(ws, f"{letter(c)}{r - 1}", a)
        if c > 1:
            ws[a] = ws[a].value.replace('"AL"', '"T"')
    ws[f"A{r}"] = "Training"


def summary(wb):
    ws = wb["Summary"]
    r = row_of(ws, "Elsie Grant") + 1
    shift(wb, "Summary", "row", r)
    for c in "ABCD":
        dress(ws, f"{c}{r - 1}", f"{c}{r}")
    ws[f"A{r}"] = "Priya Nair"
    last = row_of(ws, "Total")
    dress(ws, "D4", "E4")
    ws["E4"] = "Over or under"
    for i in range(5, last + 1):
        dress(ws, f"D{i}", f"E{i}")
        ws[f"E{i}"] = f"=C{i}-D{i}" if i < last else f"=SUM(E5:E{last - 1})"


REPLY = ("The rota is up to date in rota.xlsx.\n\nPriya has 112.5 hours on the whole rota (15 earlies of 7.5 hours).\n\n"
         "We are short on lates (fewer than 3 people) on 4 April, 16 April, 22 April and 29 April.")


def build(work, steps=None):
    path = f"{work}/rota.xlsx"
    wb = openpyxl.load_workbook(path)
    for step in steps or STEPS:
        step(wb)
    wb.save(path)


STEPS = [staff_and_shifts, people_and_codes, training_row, new_week, summary]

if __name__ == "__main__":
    build(sys.argv[1])
    print(REPLY)

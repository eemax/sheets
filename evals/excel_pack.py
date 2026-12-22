"""Check the Excel check pack's facts in the files desktop Excel saved.

    scripts/excel-check.sh <pack>
    scripts/oracle.sh desktop --out <saved> <pack>
    uv run --with openpyxl python evals/excel_pack.py <saved>

Each line below is an item of the pack's CHECKLIST.md that a value, a formula
or a property of the file Excel saved can settle: Excel opened the file,
calculated it and wrote what it holds. What only an eye can judge is judged
on the PDFs, and what needs a click or a key is not checked
(evals/results/excel-pack.md says which is which).
"""
import json
import os
import sys
import warnings
import zipfile

import openpyxl

warnings.filterwarnings("ignore")


def text(v):
    v = getattr(v, "text", v)
    return v


# file: [(what, function of (values, formulas) -> what it is, what it should be)]
def col(sheet, rng):
    return lambda v, f: [c.value for row in v[sheet][rng] for c in row]


def one(sheet, cell):
    return lambda v, f: v[sheet][cell].value


def form(sheet, cell):
    return lambda v, f: text(f[sheet][cell].value)


def fill(sheet, cell):
    return lambda v, f: v[sheet][cell].fill.fgColor.rgb


def raw(part, what):
    """openpyxl drops rules that read another sheet: look in the part."""
    def look(v, f):
        with zipfile.ZipFile(f.path_read) as z:
            return part in z.namelist() and what in z.read(part).decode()
    return look


def first(v):
    return v.worksheets[0]


FACTS = {
    "01-house-style": [
        ("total row adds up", lambda v, f: [round(first(v)["C9"].value, 2), round(first(v)["E9"].value, 2)], [2620, 1500 + 2400 + 25000 + 1800 + 2850 + 3875]),
        ("header frozen", lambda v, f: bool(first(v).freeze_panes), True),
        ("no gridlines", lambda v, f: first(v).sheet_view.showGridLines, False),
        ("the negative margin", lambda v, f: first(v)["F6"].value, -0.03),
    ],
    "02-finance": [
        ("typed blue, formulas black, from another sheet green", lambda v, f: [first(v)[c].font.color.rgb for c in ("C3", "E3", "H3")], ["FF0000FF", "FF000000", "FF008000"]),
    ],
    "03-modern-formulas": [
        ("column E", lambda v, f: [c.value for c in first(v)["E"][:6]], [4, "high", "Ada, Bob, Cy, Ada", 36, 14, 9]),
        ("E1 is XLOOKUP, prefixed in the file", lambda v, f: text(first(f)["E1"].value).startswith("=_xlfn.XLOOKUP("), True),
        ("G2 spills", lambda v, f: [first(v)[f"G{r}"].value for r in (2, 3, 4)], ["Ada", "Bob", "Cy"]),
        ("H2 spills", lambda v, f: [first(v)[f"H{r}"].value for r in (2, 3, 4)], [7, 8, 9]),
        ("I2 spills", lambda v, f: [first(v)[f"I{r}"].value for r in (2, 3, 4)], [1, 2, 3]),
        ("G2 has no @", lambda v, f: text(first(f)["G2"].value), "=_xlfn.UNIQUE(A2:A5)"),
    ],
    "04-structure": [
        ("sheets", lambda v, f: v.sheetnames, ["Sales Data", "T", "Summary", "Summary copy"]),
        ("B1, B2", col("Summary", "B1:B2"), [5, 15]),
        ("B1's formula", form("Summary", "B1"), "='Sales Data'!C2"),
        ("the chart is there", lambda v, f: len(v["Sales Data"]._charts), 1),
        ("T keeps its table", lambda v, f: len(v["T"].tables), 1),
        ("a validation is there", lambda v, f: len(v["Sales Data"].data_validations.dataValidation) > 0, True),
        ("a comment is there", lambda v, f: any(c.comment for r in v["Sales Data"] for c in r), True),
        ("a link is there", lambda v, f: any(c.hyperlink for r in v["Sales Data"] for c in r), True),
    ],
    "05-restyled": [
        ("the title is bold 14", lambda v, f: any(c.value == "Budget overview" and c.font.b and c.font.sz == 14 for r in first(v) for c in r), True),
        ("no Comic Sans", lambda v, f: any(c.font.name == "Comic Sans MS" for r in first(v) for c in r if c.value is not None), False),
        ("the tab is red", lambda v, f: first(v).sheet_properties.tabColor.rgb, "FFFF0000"),
    ],
    "06-excel-table": [
        ("the table keeps its style", lambda v, f: [t.tableStyleInfo.name for t in v["T"].tables.values()], ["TableStyleMedium9"]),
        ("no filter beside the table's", lambda v, f: v["T"].auto_filter.ref, None),
    ],
    "07-charts": [("charts", lambda v, f: {s.title: len(s._charts) for s in v if s._charts}, {"Regions": 2, "Traffic": 2, "Mix": 1, "Ads": 1})],
    "09-excel-table-edits": [
        ("A1", lambda v, f: first(v)["A1"].value, "Inserted above the table"),
        ("the table", lambda v, f: [(t.ref, t.totalsRowCount) for t in first(v).tables.values()], [("A3:C9", 1)]),
        ("the headers", lambda v, f: [c.value for c in first(v)["A3:C3"][0]], ["Region", "Qty", "Unit price"]),
        ("rows", lambda v, f: [first(v)[f"A{r}"].value for r in range(4, 10)], ["North", "South", "East", "West", "Central", "Total"]),
        ("B9, E4", lambda v, f: [first(v)["B9"].value, first(v)["E4"].value], [24, 24]),
        ("B9, E4 as formulas", lambda v, f: [text(first(f)["B9"].value), text(first(f)["E4"].value)], ["=SUBTOTAL(109,SalesT[Qty])", "=SUM(SalesT[Qty])"]),
    ],
    "08-two-row-header": [("the totals", lambda v, f: [c.value for c in first(v)["A6:E6"][0]], ["Total", 12, 240, 14, 280])],
    "10-query-into": [
        ("Summary", lambda v, f: [[c.value for c in r] for r in v["Summary"]["A1:C5"]],
         [["Region", "Units", "Revenue"], ["East", 2000, 25000], ["South", 390, 6275], ["North", 215, 4350], ["West", 15, 1800]]),
    ],
    "12-conditional": [
        ("rules on Scores and Scales", lambda v, f: [len(v[s].conditional_formatting) for s in ("Scores", "Scales")], [5, 4]),
    ],
    "13-validation": [
        ("rules on A, C to G", lambda v, f: [d.type for d in v["Orders"].data_validations.dataValidation], ["list", "whole", "decimal", "date", "custom", "textLength"]),
        ("B2's list is on Lists", raw("xl/worksheets/sheet1.xml", "<xm:f>Lists!"), True),
    ],
    "15b-sorted-table": [
        ("rows by units", lambda v, f: [[c.value for c in r] for r in first(v)["A2:B5"]], [["South", 7], ["North", 5], ["East", 2], ["Total", 14]]),
        ("the table keeps a style", lambda v, f: [bool(t.tableStyleInfo.name) for t in first(v).tables.values()], [True]),
    ],
    "17b-thread": [
        ("comments", lambda v, f: sorted(c.coordinate for r in v["Data"] for c in r if c.comment), ["A1", "B3", "C3"]),
        ("the thread is one, on B3, with its reply", raw("xl/threadedComments/threadedComment1.xml", 'parentId='), True),
    ],
    "11-styling": [
        ("A1 merged", lambda v, f: "A1:F1" in [str(m) for m in first(v).merged_cells.ranges], True),
        ("A1 bold 16", lambda v, f: (first(v)["A1"].font.b, first(v)["A1"].font.sz), (True, 16)),
        ("frozen at B4", lambda v, f: first(v).freeze_panes, "B4"),
        ("zoom", lambda v, f: first(v).sheet_view.zoomScale, 120),
        ("E3 turned 45", lambda v, f: first(v)["E3"].alignment.textRotation, 45),
        ("the budget's total", lambda v, f: 2230000 in [c.value for r in first(v) for c in r], True),
        ("_sheets names are hidden", lambda v, f: [n for n, d in v.defined_names.items() if n.startswith("_sheets") and not d.hidden], []),
    ],
    "14-moved": [
        ("A1", lambda v, f: v["Scores"]["A1"].value, "Two rows and a column were inserted"),
        ("frozen at C4", lambda v, f: v["Scores"].freeze_panes, "C4"),
    ],
    "15-sorted": [
        ("regions", lambda v, f: [first(v)[f"A{r}"].value for r in range(2, 7)], ["East", "South", "North", "West", "Total"]),
        ("revenue", lambda v, f: any([c.value for c in k[1:5]] == [150, 100, 90, 80] for k in first(v).iter_cols()), True),
        ("running total", lambda v, f: any([c.value for c in k[1:5]] == [150, 250, 340, 420] for k in first(v).iter_cols()), True),
        ("the note is on West's name", lambda v, f: bool(first(v)["A5"].comment), True),
        ("the link is on North's name", lambda v, f: "example.com/north" in first(v)["A4"].hyperlink.target, True),
    ],
    "16-copy-move": [
        ("Summary", lambda v, f: [c[0].value for c in v["Summary"]["B1:B3"]], [92, 92, "#REF!"]),
        ("B2's formula", form("Summary", "B2"), "=Data!B9"),
        ("the note is on A9", lambda v, f: bool(v["Data"]["A9"].comment), True),
        ("the link is on A10", lambda v, f: bool(v["Data"]["A10"].hyperlink), True),
        ("the dropdown is on C9:C11", lambda v, f: any("C9:C11" in str(d.sqref) for d in v["Data"].data_validations.dataValidation), True),
    ],
    "17-notes": [
        ("notes", lambda v, f: sorted(c.coordinate for r in v["Data"] for c in r if c.comment), ["A1", "B4"]),
    ],
    "18-from-csv": [
        ("the sheet", lambda v, f: v.sheetnames, ["18-orders"]),
        ("codes keep their zeros", lambda v, f: any(c.value == "00042" for r in first(v) for c in r), True),
        ("the two-line comment wraps", lambda v, f: [c.alignment.wrapText for r in first(v) for c in r if isinstance(c.value, str) and "\n" in c.value], [True]),
    ],
    "19-rules": [
        ("rows", lambda v, f: [v["Data"][f"B{r}"].value for r in range(3, 8)], ["West", "North", "Added", "South", "East"]),
        ("the title is merged", lambda v, f: "B1:E1" in [str(m) for m in v["Data"].merged_cells.ranges], True),
        ("D3's rule", lambda v, f: any("D3>$C3" in str(d.formula1) for d in v["Data"].data_validations.dataValidation), True),
        ("Other's highlight", raw("xl/worksheets/sheet2.xml", "<xm:f>Data!$C$3&gt;1</xm:f>"), True),
        ("Other's dropdown", raw("xl/worksheets/sheet2.xml", "<xm:f>Data!$B$3:$B$7</xm:f>"), True),
    ],
    "20c-spill-on-new-sheet": [
        ("New", lambda v, f: [v["New"][c].value for c in ("A1", "B3", "B4", "B5", "B6", "B8")], ["Sorted", "a", "b", "c", "d", "below"]),
        ("B3's formula", lambda v, f: text(v and f["New"]["B3"].value), "=_xlfn._xlws.SORT(Data!A2:A5)"),
    ],
    "21-spill-refs": [
        ("C2:C4", lambda v, f: [first(v)[f"C{r}"].value for r in (2, 3, 4)], ["Blue", "Green", "Red"]),
        ("D2, G2", lambda v, f: [first(v)["D2"].value, first(v)["G2"].value], [3, "Green"]),
        ("E2:E4", lambda v, f: [first(v)[f"E{r}"].value for r in (2, 3, 4)], ["Blue!", "Green!", "Red!"]),
        ("F2:F4", lambda v, f: [first(v)[f"F{r}"].value for r in (2, 3, 4)], [2, 1, 2]),
    ],
    "23-script": [
        ("Orders", lambda v, f: [[c.value for c in r] for r in v["Orders"]["A2:D6"]],
         [["North", 10, 2.5, 25], ["West", 12, 2, 24], ["South", 4, 3, 12], ["East", 7, 1.5, 10.5], ["Total", 33, None, 71.5]]),
        ("F2:F5", lambda v, f: [v["Orders"][f"F{r}"].value for r in range(2, 6)], ["East", "North", "South", "West"]),
        ("the table", lambda v, f: [t.ref for t in v["Sales"].tables.values()], ["A1:C7"]),
        ("B7, E2", lambda v, f: [v["Sales"]["B7"].value, v["Sales"]["E2"].value], [24, 24]),
        ("Summary", lambda v, f: [v["Summary"]["B1"].value, v["Summary"]["B2"].value], [4, "North"]),
    ],
    "24-unprefixed-as-is": [("C2:F2", lambda v, f: [first(v)[c].value for c in ("C2", "D2", "E2", "F2")], [None, "#NAME?", "#NAME?", 60])],
    "24b-unprefixed-reentered": [("C2:F2", lambda v, f: [first(v)[c].value for c in ("C2", "D2", "E2", "F2")], ["PK1", "PK1,XX2,PK3", 30, 60])],
    "25-array-formulas": [
        ("D2, F2:I2", lambda v, f: [first(v)[c].value for c in ("D2", "F2", "G2", "H2", "I2")], [5, 2, 20, 40, 30]),
        ("E2:E4", lambda v, f: [first(v)[f"E{r}"].value for r in (2, 3, 4)], [6, 2, 4]),
        ("J2:J4", lambda v, f: [first(v)[f"J{r}"].value for r in (2, 3, 4)], [True, False, False]),
        ("D2 has no @", lambda v, f: text(first(f)["D2"].value), "=SUM(IF(A2:A4>1,A2:A4))"),
        ("G2 is a plain formula", lambda v, f: text(first(f)["G2"].value), "=B:B*2"),
    ],
}
SHARED = [
    ("revenue", lambda v, f: [first(v)[f"D{r}"].value for r in range(2, 8)], [150, 100, 90, 80, 10, 430]),
    ("labels", lambda v, f: any([c.value for c in k[1:6]] == ["East #5", "South #1", "North #9", "West #2", "Mid #4"] for k in first(v).iter_cols()), True),
    ("Big", lambda v, f: any([c.value for c in k[1:6]] == [True, False, True, False, False] for k in first(v).iter_cols()), True),
    ("B7", lambda v, f: first(v)["B7"].value, 21),
    ("D3, G3, C11 as formulas", lambda v, f: [text(first(f)[c].value) for c in ("D3", "G3", "C11")], ["=B3*C3", "=D3/SUM($D$2:$D$6)", "=B11*2"]),
]
FACTS["22-shared-sort"] = FACTS["22b-shared-sort-streamed"] = SHARED


def main():
    saved = sys.argv[1]
    report = json.load(open(os.path.join(saved, "report.json")))
    src = report["source"]
    print(f"Asked {src['app']}, {src['version']}, {src['language']}, {src['date']}.\n")
    print("| File | Excel | Facts | Failed |\n|---|---|---|---|")
    passed = failed = 0
    for o in report["files"]:
        name = os.path.basename(o["file"]).removesuffix(".xlsx")
        path = os.path.join(saved, name + ".saved.xlsx")
        if o["outcome"] != "opened":
            print(f"| {name} | **{o['outcome']}** (it would ask to repair) | – | opening |")
            failed += 1
            continue
        passed += 1  # it opened
        v, f = openpyxl.load_workbook(path, data_only=True), openpyxl.load_workbook(path)
        f.path_read = path
        good, bad = 0, []
        for what, get, want in FACTS.get(name, []):
            try:
                got = get(v, f)
            except Exception as e:
                got = f"{type(e).__name__}: {e}"
            if got == want:
                good += 1
            else:
                bad.append(f"{what}: {got}, not {want}")
        passed, failed = passed + good, failed + len(bad)
        print(f"| {name} | opened | {good} of {good + len(bad)} | {'; '.join(bad)} |")
    print(f"\n{passed} facts pass and {failed} fail, opening each file counted as one.")


if __name__ == "__main__":
    main()

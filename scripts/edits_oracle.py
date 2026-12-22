#!/usr/bin/env python3
"""What Excel does to a workbook's looks, rules and tables when rows, columns
and table columns are added: the recordings the Go tests hold sheets to
(internal/xlsx/testdata/edits, read by TestEditsAsExcel).

  python3 scripts/edits_oracle.py make DIR      the workbooks, and cases.json
  python3 scripts/edits_oracle.py record DIR [BOOK...]    asks Excel, through Graph

record uploads each workbook to a folder of the Microsoft 365 tenant, makes
its edits through Excel's workbook API, saves what Excel made of it as
NAME-excel.xlsx and deletes the upload. It needs MSGRAPH_TENANT,
MSGRAPH_CLIENT, MSGRAPH_USER and MSGRAPH_CLIENT_SECRET (sec run ms-graph).
make needs openpyxl.

A case is one edit of one sheet. "do" is what the test does with sheets:
  rows AT N | cols AT N          insert rows, columns
  cutcols AT N                   delete columns
  append [[v, ...], ...]         rows at the end of the sheet's Excel table
  type CELL V                    a value typed
  tcol add AT NAME [v, ...]      a table column (AT: its place, 0-based)
  tcol delete NAME
"""
import datetime, json, os, sys, time, urllib.error, urllib.parse, urllib.request
from concurrent.futures import ThreadPoolExecutor

HEADS = ["Item", "Price", "Margin", "When", "Calc"]


def build():
    """The workbooks, by name, and their cases."""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import CellIsRule
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.worksheet.datavalidation import DataValidation
    from openpyxl.worksheet.table import Table, TableFormula, TableStyleInfo

    thin = Side(style="thin", color="FF000000")
    fill = lambda rgb: PatternFill("solid", fgColor="FF" + rgb)

    def plain(wb, name, total=True):
        # Every row of the body has its own number formats, so that the row
        # a look came from shows.
        ws = wb.create_sheet(name)
        for j, h in enumerate(HEADS):
            c = ws.cell(1, j + 1, h)
            c.font, c.fill, c.alignment = Font(bold=True, color="FFFFFFFF"), fill("203040"), Alignment(horizontal="center")
        for r in range(2, 6):
            ws.cell(r, 1, "i%d" % r).font = Font(italic=True)
            c = ws.cell(r, 2, r * 10)
            c.number_format, c.fill, c.alignment = "$#,##0." + "0" * r, fill("FFFF%02d" % (r * 10)), Alignment(horizontal="center")
            c.border = Border(left=thin, right=thin, top=thin, bottom=thin)
            ws.cell(r, 3, r / 100).number_format = "0." + "0" * r + "%"
            ws.cell(r, 4, datetime.date(2026, 1, r)).number_format = "yyyy-mm-dd"
            ws.cell(r, 5, "=B%d*C%d" % (r, r)).number_format = "#,##0.00"
            ws.row_dimensions[r].height = 20 + r
        if total:
            ws.cell(6, 1, "Total").font = Font(bold=True)
            c = ws.cell(6, 2, "=SUM(B2:B5)")
            c.font, c.number_format, c.border = Font(bold=True), "$#,##0", Border(top=Side(style="double"))
        ws.conditional_formatting.add("B2:B5", CellIsRule(operator="greaterThan", formula=["30"], font=Font(color="FFFF0000")))
        dv = DataValidation(type="decimal", operator="greaterThan", formula1="0")
        ws.add_data_validation(dv)
        dv.add("C2:C5")
        ws.column_dimensions["B"].width = 22
        return ws

    def table(wb, name, totals=False):
        ws = plain(wb, name, total=False)
        t = Table(displayName="t" + name + "_x", ref="A1:E6" if totals else "A1:E5")
        t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium2", showRowStripes=True)
        t._initialise_columns()
        for c, h in zip(t.tableColumns, HEADS):
            c.name = h
        calc = "t%s_x[[#This Row],[Price]]*t%s_x[[#This Row],[Margin]]" % (name, name)
        t.tableColumns[4].calculatedColumnFormula = TableFormula(attr_text=calc)
        for r in range(2, 6):
            ws.cell(r, 5).value = "=" + calc
        if totals:
            t.totalsRowCount = 1
            t.tableColumns[0].totalsRowLabel, t.tableColumns[1].totalsRowFunction = "Total", "sum"
            ws.cell(6, 1, "Total")
            ws.cell(6, 2, "=SUBTOTAL(109,t%s_x[Price])" % name).number_format = "$0.0"
        ws.add_table(t)
        return ws

    books, cases = {}, []

    def book(name):
        books[name] = Workbook()
        books[name].remove(books[name].active)
        return books[name]

    def case(bookname, sheet, *do):
        cases.append({"book": bookname, "sheet": sheet, "do": list(do)})

    wb = book("rows")
    for name, at, n in [("Head", 2, 1), ("Mid", 4, 1), ("Multi", 4, 3), ("AboveTotal", 6, 1), ("Top", 1, 1), ("BelowTotal", 7, 1), ("End", 6, 1),
                        ("Gap", 9, 1), ("Merge", 4, 1), ("Hidden", 4, 1), ("RowStyle", 4, 1)]:
        ws = plain(wb, name, total=name not in ("End", "Gap", "RowStyle"))
        if name == "Gap":
            for c in range(1, 6):
                ws.cell(9, c, 5).number_format = "0.000"
        if name == "Merge":
            ws.merge_cells("D3:E3")
        if name == "Hidden":
            ws.row_dimensions[3].hidden = True
        if name == "RowStyle":
            ws.row_dimensions[3].fill = fill("00FF00")
        case("rows", name, "rows", at, n)
    wb = book("tablerows")
    for name, at in [("TFirst", 2), ("TMid", 4), ("TEnd", 6), ("TTotal", 6)]:
        table(wb, name, totals=name == "TTotal")
        case("tablerows", name, "rows", at, 1)
    new = ["new", 48, 0.5625, 46000]
    for name, rows in [("TAdd", [new, ["n2", 7, 0.25, 46001]]), ("TAddTotal", [new])]:
        table(wb, name, totals=name == "TAddTotal")
        case("tablerows", name, "append", rows)
    wb = book("cols")
    for name, at, n in [("CMid", 3, 1), ("CTwo", 3, 2), ("CFirst", 1, 1), ("CEnd", 6, 1)]:
        plain(wb, name)
        case("cols", name, "cols", at, n)
    wb = book("borders")
    med, red = Side(style="medium"), Side(style="thin", color="FFFF0000")
    t = Side(style="thin")
    pairs = [(dict(left=t, right=t, top=t, bottom=t), dict(left=t, right=t)), (dict(left=t, right=t, top=t, bottom=t), dict(left=med, right=med, top=med, bottom=med)),
             (dict(bottom=t), dict(bottom=t)), (dict(bottom=t), dict(top=t)), (dict(bottom=t), dict()), (dict(), dict(bottom=t)), (dict(left=t), dict(left=red)),
             (dict(top=t), dict(top=t, bottom=t)), (dict(left=t, bottom=t), dict(left=t, top=t))]
    for name in ("BRows", "BCols"):
        ws = wb.create_sheet(name)
        for i, (a, b) in enumerate(pairs):
            for at, sides in ((3, a), (4, b)):
                c = ws.cell(at, 2 + 2 * i, 1) if name == "BRows" else ws.cell(2 + 2 * i, at, 1)
                c.border = Border(**sides)
        case("borders", name, "rows" if name == "BRows" else "cols", 4, 1)
    wb = book("typed")
    for name, cell, v in [("Value", "B6", 48), ("Formula", "B6", "=SUM(B2:B5)"), ("Below", "B6", 48), ("Beside", "B6", 48), ("Header", "F1", "Net"), ("Right", "F3", 5)]:
        ws = table(wb, name)
        if name == "Below":
            ws["A7"] = "note"
        if name == "Beside":
            ws["F6"] = "x"
        case("typed", name, "type", cell, v)
    wb = book("tablecols")
    table(wb, "KEnd").cell(3, 7, "right")
    ws = wb["KEnd"]
    ws["F9"] = "below"
    case("tablecols", "KEnd", "tcol", "add", 5, "Net", ["=[@Price]*2"] * 4)
    ws = table(wb, "KMid")
    for r in range(8, 11):
        for c in range(1, 8):
            ws.cell(r, c, r * c)
    ws["J3"], ws["J4"], ws["J5"], ws["J6"] = "=SUM(C2:D5)", "=SUM(C8:D10)", "=SUM(C1:D10)", "=E3"
    case("tablecols", "KMid", "tcol", "add", 2, "Net", ["=[@Price]*2"] * 4)
    table(wb, "KTotal", totals=True)
    case("tablecols", "KTotal", "tcol", "add", 5, "Net", [1, 2, 3, 4])
    table(wb, "KDel")
    case("tablecols", "KDel", "tcol", "delete", "Margin")
    table(wb, "KDelTotal", totals=True)
    case("tablecols", "KDelTotal", "tcol", "delete", "When")
    ws = wb.create_sheet("Refs")
    for i, f in enumerate(["=SUM(tKDel_x[[Price]:[Margin]])", "=SUM(tKDel_x[[Margin]:[When]])", "=SUM(tKDel_x[[Price]:[When]])", "=SUM(tKDel_x[Margin])", "=SUM(KDel!B2:C5)",
                           "=SUM(KDel!C2:D5)", "=SUM(tKDel_x[#All])", "=KDel!D3", "=SUM(tKMid_x[[Price]:[When]])", "=SUM(KMid!B2:D5)", "=SUM(KMid!C8:D10)", "=SUM(KMid!C1:D10)", "=KMid!E3"]):
        ws.cell(i + 1, 1, f)
    wb = book("headers")
    for name, do in [("NClear", ("type", "C1", "")), ("NTwice", ("type", "C1", "Price")), ("NCols", ("cols", 3, 1)), ("NTwo", ("cols", 3, 2)),
                     ("NCut", ("cutcols", 3, 1)), ("NFirst", ("tcol", "add", 0, "Net", ["=[@Price]*2"] * 4))]:
        ws = table(wb, name)
        ws["H3"] = "=SUM(t%s_x[Margin])" % name
        case("headers", name, *do)
    return books, cases


def column(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def step(case):
    """A case as a request to Excel's workbook API."""
    at, do = "/worksheets/%s/" % case["sheet"], case["do"]
    # $select=address, or a whole column's cells come back.
    if do[0] == "rows":
        return "POST", at + "range(address='%d:%d')/insert?$select=address" % (do[1], do[1] + do[2] - 1), {"shift": "Down"}
    if do[0] == "cutcols":
        return "POST", at + "range(address='%s:%s')/delete" % (column(do[1]), column(do[1] + do[2] - 1)), {"shift": "Left"}
    if do[0] == "cols":
        return "POST", at + "range(address='%s:%s')/insert?$select=address" % (column(do[1]), column(do[1] + do[2] - 1)), {"shift": "Right"}
    table = "/tables/t%s_x/" % case["sheet"]
    if do[0] == "append":
        return "POST", table + "rows/add", {"index": None, "values": [r + [None] for r in do[1]]}
    if do[0] == "type":
        return "PATCH", at + "range(address='%s')?$select=address" % do[1], {"values": [[do[2]]]}
    if do[1] == "add":
        total = [[""]] if case["sheet"] == "KTotal" else []
        return "POST", table + "columns/add", {"index": do[2], "values": [[do[3]]] + [[v] for v in do[4]] + total}
    return "DELETE", table + "columns/" + do[2], None


GRAPH = "https://graph.microsoft.com/v1.0"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"


def ask(url, data=None, headers=None, method=None, raw=False):
    r = urllib.request.Request(url, data=data, headers=headers or {}, method=method)
    try:
        with urllib.request.urlopen(r, timeout=20) as f:
            b = f.read()
            return f.status, b if raw else json.loads(b) if b else {}
    except urllib.error.HTTPError as e:
        return e.code, e.read()[:300].decode("utf8", "replace")
    except OSError as e:
        return 599, str(e)


def record(folder):
    env = {}
    for k in ("TENANT", "CLIENT", "USER", "CLIENT_SECRET"):
        env[k] = os.environ.get("MSGRAPH_" + k) or sys.exit("MSGRAPH_%s is not set (see the top of this file)" % k)
    form = {"client_id": env["CLIENT"], "client_secret": env["CLIENT_SECRET"], "scope": "https://graph.microsoft.com/.default", "grant_type": "client_credentials"}
    s, tok = ask("https://login.microsoftonline.com/%s/oauth2/v2.0/token" % env["TENANT"], urllib.parse.urlencode(form).encode())
    if s != 200:
        sys.exit("no token: %s" % s)
    auth = {"Authorization": "Bearer " + tok["access_token"]}
    drive = "%s/users/%s/drive" % (GRAPH, env["USER"])
    cases = json.load(open(os.path.join(folder, "cases.json")))

    def one(book):
        t0, notes = time.time(), []
        src = open(os.path.join(folder, book + ".xlsx"), "rb").read()
        s, item = ask("%s/root:/sheets-oracle/edits/edits-%s.xlsx:/content" % (drive, book), src, {**auth, "Content-Type": XLSX}, "PUT")
        if s >= 300:
            return ["%s: upload %s %s" % (book, s, item)]
        own = "%s/items/%s" % (drive, item["id"])
        try:
            h = {**auth, "Content-Type": "application/json"}
            for wait in (0, 5, 10):
                time.sleep(wait)
                s, session = ask(own + "/workbook/createSession", b'{"persistChanges":true}', h)
                if s < 300:
                    break
            else:
                return ["%s: session %s %s" % (book, s, session)]
            h["workbook-session-id"] = session["id"]
            for c in cases:
                if c["book"] == book:
                    m, url, body = step(c)
                    s, r = ask(own + "/workbook" + url, None if body is None else json.dumps(body).encode(), h, m)
                    if s >= 300:
                        notes.append("%s %s: %s %s" % (book, c["sheet"], s, r))
            ask(own + "/workbook/application/calculate", b'{"calculationType":"Full"}', h, "POST")
            ask(own + "/workbook/closeSession", b"", h, "POST")
            s, b = ask(own + "/content", None, auth, raw=True)
            open(os.path.join(folder, book + "-excel.xlsx"), "wb").write(b)
        finally:
            gone = ask(own, None, auth, "DELETE")[0]
        return notes + ["%s: %.0f s, upload deleted (%s)" % (book, time.time() - t0, gone)]

    names = sorted({c["book"] for c in cases} & set(sys.argv[3:] or [c["book"] for c in cases]))
    with ThreadPoolExecutor(3) as ex:
        for notes in ex.map(one, names):
            print("\n".join(notes), flush=True)


def main():
    if len(sys.argv) < 3 or sys.argv[1] not in ("make", "record"):
        sys.exit(__doc__)
    if sys.argv[1] == "record":
        return record(sys.argv[2])
    books, cases = build()
    os.makedirs(sys.argv[2], exist_ok=True)
    for name, wb in books.items():
        wb.save(os.path.join(sys.argv[2], name + ".xlsx"))
    with open(os.path.join(sys.argv[2], "cases.json"), "w") as f:
        f.write("[\n" + ",\n".join("  " + json.dumps(c) for c in cases) + "\n]\n")


main()

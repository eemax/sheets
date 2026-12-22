# Grades the cost plan after the site meeting's eleven points. Lines, invoices
# and suppliers are found by ref, number and name, columns by heading.
# LibreOffice computes the workbook as it stands and with its inputs changed
# in two ways (setup), and each derived cell is judged against the inputs and
# the cells it should read in that same file, so a slip costs its own item
# only and a typed-in total fails. How each line of the prompt is read is in
# readings.md.
import datetime as dt
import json
import re
import types

from evalkit import args, numbers, stored
from livebook import Book, Items, cells, grade, heard, letter, norm, same, split

work, truth, answer = args()
path = f"{work}/cost-plan.xlsx"
OLD, NEW = "Holm Bygg", "Holm & Partner"
BUILT = [("1", "Groundworks", ["1.1", "1.2"]), ("2", "Structure", ["2.1", "2.2", "2.3", "2.4"]), ("3", "Services", ["3.1", "3.2", "3.3", "3.4", "3.5"]),
         ("4", "Finishes", ["4.1", "4.2", "4.3"]), ("5", "External works", ["5.1", "5.2"])]
LINES = {r: [i, s, b, c] for _, _, ls in truth["sections"] for r, i, s, b, c in ls}  # ref: item, supplier, budget, committed
CEILINGS = LINES.pop("4.4")
del LINES["1.3"]
OLD_LINES = list(LINES)
LINES |= {"2.4": CEILINGS, "3.5": ["Fire alarm", "Nordic Electric", 18500, 17900], "5.1": ["Paving", "Stenhuset", 32000, 30400],
          "5.2": ["Planting", "Grön Form", 11000, None]}
ADDED = ["2.4", "3.5", "5.1", "5.2"]
INVOICED = {i[1]: list(i) for i in truth["invoices"]}
ARRIVED = {"NE-2207": ["2026-05-12", "NE-2207", "3.5", "Nordic Electric", 6000, "No"], "HB-118": ["2026-05-13", "HB-118", "2.1", OLD, 24500, "No"],
           "KM-0931": ["2026-05-15", "KM-0931", "4.2", "Kakelmäster", 7250, "No"]}
MONEY_COLS = ["Budget", "Committed", "Invoiced", "Forecast", "Variance"]
LEFT = "Left to invoice"
RATE = 0.10
FORECAST = sum(l[3] or l[2] for l in LINES.values()) * (1 + RATE)
OVER = [r for r, l in LINES.items() if (l[3] or l[2]) > l[2]]
low = lambda v: " ".join(str(v).split()).lower() if v is not None else ""
num = lambda v: v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0
holm = lambda v: OLD if low(v) in (low(OLD), low(NEW)) else v  # its new name has an item of its own
items = Items()
S = types.SimpleNamespace()


def verdict(bad, good=""):
    return not bad, "; ".join(map(str, bad[:6])) or good


def ref_of(v):
    """A ref as text; one entered as a number still finds its line."""
    return f"{v:g}" if isinstance(v, (int, float)) else str(norm(v) or "").rstrip(".")


def headings(sheet, first):
    """The row and the {heading: column} of a sheet's heading row."""
    g = S.now(sheet)
    row = next((split(a)[1] for a, v in sorted(g.items(), key=lambda x: split(x[0])[1]) if low(v) == low(first)), None)
    if row is None:
        raise AssertionError(f"no heading {first} on {sheet}")
    return row, {low(v): split(a)[0] for a, v in g.items() if split(a)[1] == row}


def setup():
    book = S.book = Book(path)
    S.now = book.lo
    # Costs, top down: sections with their lines and subtotal, then the totals
    S.head, S.col = headings("Costs", "Ref")
    g, S.lines, S.sections, S.foot, S.at = book.lo("Costs"), {}, [], {}, []
    for r in sorted({split(a)[1] for a in g if split(a)[1] > S.head}):
        ref, label = ref_of(g[f"A{r}"]), low(g[f"B{r}"]) or low(g[f"A{r}"]) or low(g[f"C{r}"])
        if re.fullmatch(r"\d+\.\d+", ref):
            S.lines.setdefault(ref, r)
            S.at.append((r, ref))
            if S.sections:
                S.sections[-1]["lines"].append(r)
        elif re.fullmatch(r"\d+", ref):
            S.sections.append(dict(no=ref, name=label, head=r, lines=[], sub=None))
        elif "subtotal" in label and S.sections and S.sections[-1]["sub"] is None:
            S.sections[-1]["sub"] = r
        elif label.startswith("total before"):
            S.foot["before"] = r
        elif label.startswith("contingency"):
            S.foot["contingency"] = r
        elif label.startswith("total"):
            S.foot["total"] = r
    S.rate = book.names().get("ContingencyRate", "")
    if not (re.fullmatch(r"Costs![A-Z]+\d+", S.rate) and 0 < num(g[S.rate[6:]]) < 1):  # a name gone astray has an item of its own
        S.rate = f"Costs!C{S.foot.get('contingency')}"
    # Invoices and Suppliers, by number and by name
    S.ihead, S.icol = headings("Invoices", "Invoice no")
    g = book.lo("Invoices")
    S.inv = {str(norm(v)): r for r, v in reversed(g.column(S.icol["invoice no"], S.ihead + 1))}
    S.shead, S.scol = headings("Suppliers", "Supplier")
    S.sup = {low(holm(v)): r for r, v in book.lo("Suppliers").column(S.scol["supplier"], S.shead + 1)}
    S.ohead, S.ocol = headings("Overview", "Section")
    S.over = {}
    for r, v in book.lo("Overview").column("A", S.ohead + 1):
        S.over.setdefault(re.sub(r"^5\.?\s+", "", low(v)), r)
    # The inputs changed: every amount and the rate; then what is committed, paid and invoiced for turned round
    I, C = S.icol, S.col
    first, second = {S.rate: 0.2}, {}
    for i, r in enumerate(S.lines.values()):
        first |= {f"Costs!{C['budget']}{r}": 50000 + 1010 * i, f"Costs!{C['committed']}{r}": 47000 + 1310 * i}
        second[f"Costs!{C['committed']}{r}"] = [None, 90000 + 170 * i, 100 + i][i % 3]
    ends = [S.lines[r] for r in ("5.2", "3.5", "2.4") if r in S.lines]
    second |= {f"Costs!{C['committed']}{r}": v for r, v in zip(ends, (77000, None, 1))}
    for i, r in enumerate(S.inv.values()):
        first[f"Invoices!{I['amount']}{r}"] = 3000 + 37 * i
        second[f"Invoices!{I['paid']}{r}"] = "Yes" if i % 2 else "No"
    for no, ref in (("HB-101", "5.1"), ("KM-0918", "5.2")):
        if no in S.inv:
            first[f"Invoices!{I['item ref']}{S.inv[no]}"] = ref
    # and the new lines turned over and under budget, for the colours
    S.turned = {f"Costs!{C['committed']}{S.lines[r]}": v for r, v in (("2.4", 1), ("3.5", 99999), ("5.1", None), ("5.2", 50000)) if r in S.lines}
    rules = [fn for name, fn, _ in items.all if re.search("colour|overspend|checked on entry|supplier list|takes", name)]
    book.rehearse([lambda: book.probe(first), lambda: book.probe(second), lambda: book.probe(S.turned), *rules])
    S.allow = {}
    S.states = [("", book.lo), (" once the amounts change", book.probe(first)), (" once other lines are committed", book.probe(second)),
                (" once the new lines change", book.probe(S.turned))]


def col(name):
    if low(name) not in S.col:
        raise AssertionError(f"no column {name} on Costs")
    return S.col[low(name)]


def follows(sheet, expected):
    """What is wrong with cells that must equal EXPECTED(state's grids) as
    the workbook stands and after each change of its inputs."""
    for when, state in S.states:
        g = state(sheet)
        bad = [f"{sheet}!{a} is {g[a]}, not {v}{when}" for a, v in expected(state).items()
               if not (same(g[a], v) or v == 0 and g[a] is None or isinstance(v, set) and low(g[a]) in v)]
        if bad:
            return bad
    return []


def sums(columns, sections):
    def expected(state):
        g = state("Costs")
        return {f"{col(c)}{s['sub']}": sum(num(g[f"{col(c)}{r}"]) for r in s["lines"]) for s in sections for c in columns}
    return expected


def need_foot(*keys):
    lost = [k for k in keys if k not in S.foot]
    if lost:
        raise AssertionError(f"no {lost} row under the sections on Costs")
    return [S.foot[k] for k in keys]


def line_is(ref):
    """What is wrong with a line's inputs, its supplier's new name aside."""
    if ref not in S.lines:
        return [f"no line {ref}"]
    r, g = S.lines[ref], S.now("Costs")
    got = [g[f"{col(c)}{r}"] for c in ("Item", "Supplier", "Budget", "Committed")]
    item, supplier, budget, committed = LINES[ref]
    ok = [low(got[0]) == low(item), low(holm(got[1])) == low(supplier), same(got[2], budget), same(num(got[3]), committed or 0) and not (committed and got[3] is None)]
    return ([] if all(ok) else [f"{ref} is {got}"])


def new_lines():
    got = [r for r in ADDED if r in S.lines]
    if not got:
        raise AssertionError("none of the new lines is there")
    return got


def section(no):
    s = next((s for s in S.sections if s["no"] == no), None)
    if s is None or s["sub"] is None:
        raise AssertionError(f"section {no} has no " + ("heading" if s is None else "subtotal"))
    return s


def width(sheet, c):
    """A column's width; a definition may cover several columns."""
    from openpyxl.utils import column_index_from_string as n
    ws = S.book.wb[sheet]
    return next((d.width for d in ws.column_dimensions.values() if d.width and (d.min or 0) <= n(c) <= (d.max or 0)), ws.sheet_format.defaultColWidth or 8.43)


def unlike(sheet, a, want, empty_ok=True):
    """How a cell looks other than WANT (a look, or an address)."""
    want = S.book.look(sheet, want) if isinstance(want, str) else want
    want, got = json.loads(json.dumps(want)), json.loads(json.dumps(S.book.look(sheet, a)))
    v = S.now(sheet)[a]
    for look in (want, got):  # what general alignment comes to
        look["align"] = look["align"] if look["align"] != "general" else "left" if isinstance(v, str) else "right"
    skip = ["format"] if not isinstance(v, (int, float, dt.date)) else []  # a number format on text or nothing does not show
    skip += [] if v is not None else ["bold", "italic", "color", "align"]
    return [f"{sheet}!{a}: {k} {got[k]}, not {want[k]}" for k in want if k not in skip and got[k] != want[k]]


# ---- Costs: the lines
@items("3.5 Fire alarm is the last line of Services")
def _():
    s = next((s for s in S.sections if s["no"] == "3"), None)
    bad = line_is("3.5")
    if not bad and (not s or s["lines"][-1:] != [S.lines["3.5"]]):
        bad = ["3.5 is not the last line of Services"]
    return verdict(bad)


@items("the acoustic ceilings are 2.4, the last line of Structure")
def _():
    bad, g = line_is("2.4"), S.now("Costs")
    s = next((s for s in S.sections if s["no"] == "2"), None)
    if not bad and (not s or s["lines"][-1:] != [S.lines["2.4"]]):
        bad = ["2.4 is not the last line of Structure"]
    n = sum("acoustic ceilings" in low(v) for a, v in g.items() if a[0] == col("Item") and split(a)[1] > S.head)
    return verdict(bad + (["4.4 is still there"] if "4.4" in S.lines else []) + ([f"the ceilings are there {n} times"] if n != 1 else []))


@items("the bike shed's line is gone, and leaves no gap")
def _():
    g = S.now("Costs")
    bad = [f"Costs!{a} still says {v}" for a, v in g.items() if "bike shed" in low(v) or split(a)[0] == "A" and ref_of(v) == "1.3"]
    s = section("1")
    if s["sub"] - s["head"] - 1 != len(s["lines"]):
        bad.append("an empty row is left in Groundworks")
    return verdict(bad)


@items("5 External works stands after Finishes, with its two lines and a subtotal")
def _():
    got = [(s["no"], s["name"]) for s in S.sections]
    bad = [] if got == [(no, low(n)) for no, n, _ in BUILT] else [f"the sections are {got}"]
    if not bad:
        s = section("5")
        bad = line_is("5.1") + line_is("5.2")
        if not bad and s["lines"] != [S.lines["5.1"], S.lines["5.2"]]:
            bad = ["the lines of External works are not 5.1 and 5.2"]
        label = low(S.now("Costs")[f"B{s['sub']}"])
        bad += [] if "external works" in label else [f"its subtotal is called {label!r}"]
        bad += [] if s["sub"] < min(need_foot("before")) else ["it stands under the totals"]
    return verdict(bad)


# ---- Costs: what is computed
@items("Invoiced sums each line's invoices")
def _():
    def expected(state):
        g, by = state("Invoices"), {}
        for r in S.inv.values():
            k = ref_of(g[f"{S.icol['item ref']}{r}"])
            by[k] = by.get(k, 0) + num(g[f"{S.icol['amount']}{r}"])
        return {f"{col('Invoiced')}{r}": by.get(ref, 0) for ref, r in S.lines.items()}
    new_lines()
    return verdict(follows("Costs", expected))


@items("forecast, variance and status work on every line")
def _():
    def expected(state):
        g, out = state("Costs"), {}
        for r in S.lines.values():
            b, c, i, f = (num(g[f"{col(k)}{r}"]) for k in MONEY_COLS[:4])
            out[f"{col('Forecast')}{r}"] = c or b
            out[f"{col('Variance')}{r}"] = b - f
            out[f"{col('Status')}{r}"] = {"planned" if not c else "invoiced" if i >= c else "ordered"}
        return out
    new_lines()
    return verdict(follows("Costs", expected))


@items("each section's subtotal sums its own lines")
def _():
    return verdict(follows("Costs", sums(MONEY_COLS, [section(no) for no, _, _ in BUILT])))


@items("the total before contingency counts all five sections")
def _():
    row, = need_foot("before")
    subs = [section(no)["sub"] for no, _, _ in BUILT]
    return verdict(follows("Costs", lambda st: {f"{col(c)}{row}": sum(num(st("Costs")[f"{col(c)}{r}"]) for r in subs) for c in MONEY_COLS}))


@items("contingency is 10%, and the total follows it")
def _():
    before, cont, total = need_foot("before", "contingency", "total")
    v = S.now("Costs")[S.rate.split("!")[1]]

    def expected(state):
        g, out = state("Costs"), {}
        rate = num(g[S.rate.split("!")[1]])
        for c in ("Budget", "Forecast", "Variance"):
            out[f"{col(c)}{cont}"] = rate * num(g[f"{col(c)}{before}"])
        for c in MONEY_COLS:
            out[f"{col(c)}{total}"] = num(g[f"{col(c)}{before}"]) + num(g[f"{col(c)}{cont}"])
        return out
    return verdict(([] if same(v, RATE, 1e-9) else [f"the rate, {S.rate}, is {v}"]) + follows("Costs", expected))


@items("Left to invoice stands after Invoiced, committed less invoiced on every line")
def _():
    from openpyxl.utils import column_index_from_string as n
    c = col(LEFT)
    if n(c) != n(col("Invoiced")) + 1:
        return False, f"it is column {c}, Invoiced is {col('Invoiced')}"

    def expected(state):
        g, out = state("Costs"), {}
        for r in S.lines.values():
            committed, invoiced = (num(g[f"{col(k)}{r}"]) for k in ("Committed", "Invoiced"))
            nothing = not committed and norm(g[f"{c}{r}"]) in (None, 0)  # nothing committed: 0 and blank do as well
            out[f"{c}{r}"] = 0 if nothing else committed - invoiced
        return out
    return verdict(follows("Costs", expected))


@items("Left to invoice has its subtotals and totals")
def _():
    before, total = need_foot("before", "total")
    subs = [s for s in S.sections if s["sub"]]

    def expected(state):
        g = state("Costs")
        left = lambda r: num(g[f"{col(LEFT)}{r}"])

        def right(r, above):
            """Committed less invoiced, or the sum of the column above it: a wrong line is that line's own item."""
            total = sum(map(left, above))
            return total if same(left(r), total) else num(g[f"{col('Committed')}{r}"]) - num(g[f"{col('Invoiced')}{r}"])
        out = {s["sub"]: right(s["sub"], s["lines"]) for s in subs}
        out[before] = right(before, [s["sub"] for s in subs])
        out[total] = right(total, range(before, total))
        return {f"{col(LEFT)}{r}": v for r, v in out.items()}
    return verdict(follows("Costs", expected))


# ---- Costs: how it looks and works
@items("Left to invoice looks like the columns beside it")
def _():
    c, bad = col(LEFT), []
    like, other = col("Invoiced"), col("Variance")  # whose zeros are dashes: either's number format does
    for r in [S.head] + [x for s in S.sections for x in (s["head"], *s["lines"], s["sub"]) if x] + list(S.foot.values()):
        want = S.book.look("Costs", f"{like}{r}")
        dashed = {**want, "format": S.book.look("Costs", f"{other}{r}")["format"]}
        bad += min((unlike("Costs", f"{c}{r}", w) for w in (want, dashed)), key=len)
    if width("Costs", c) < width("Costs", like) - 2:
        bad.append(f"column {c} is {width('Costs', c)} wide, Invoiced is {width('Costs', like)}")
    return verdict(bad)


@items("the new lines, heading and subtotal on Costs look and group like the others")
def _():
    bad, columns = [], [c for h, c in S.col.items() if h != low(LEFT)]
    s, like = section("5"), section("3")
    pairs = [(S.lines[r], S.lines["3.3"]) for r in new_lines()] + [(s["head"], like["head"]), (s["sub"], like["sub"])]
    bad += [f"ref {ref} is a number, the others are text" for ref in new_lines() if not isinstance(S.now("Costs")[f"A{S.lines[ref]}"], str)]
    for r, model in pairs:
        for c in columns:
            bad += unlike("Costs", f"{c}{r}", f"{c}{model}")
    dims = S.book.wb["Costs"].row_dimensions
    level = lambda r: dims[r].outlineLevel if r in dims else 0
    bad += [f"line {ref} is at outline level {level(r)}" for ref, r in S.lines.items() if level(r) != 1]
    bad += [f"row {r} is at outline level {level(r)}" for s in S.sections for r in (s["head"], s["sub"]) if r and level(r)]
    bad += [f"row {r} is hidden" for r in S.lines.values() if r in dims and dims[r].hidden]
    return verdict(bad)


@items("overspend and status are coloured on every line, the new ones too")
def _():
    new_lines()
    H, J = col("Variance"), col("Status")
    rows = list(S.lines.values()) + [s["sub"] for s in S.sections if s["sub"]]
    rows += S.foot.values()  # the totals were coloured too
    lit = S.book.lit("Costs", [f"{c}{r}" for r in rows for c in (H, J)], S.turned)
    g, bad = S.book.probe(S.turned)("Costs"), []
    for r in rows:
        over = num(g[f"{H}{r}"]) < 0
        fills = [s["fill"] if isinstance(s, dict) else s for s in lit[f"{H}{r}"]][:1]
        if fills != ([truth["colours"]["over"]] if over else []):
            bad.append(f"the variance in row {r} ({g[f'{H}{r}']}) shows {fills}")
        if r in S.lines.values():
            want = truth["colours"].get(g[f"{J}{r}"])
            fills = [s["fill"] if isinstance(s, dict) else s for s in lit[f"{J}{r}"]][:1]
            if fills != ([want] if want else []):
                bad.append(f"the status in row {r} ({g[f'{J}{r}']}) shows {fills}")
    return verdict(bad)


def allowed(sheet, addrs, takes, refuses):
    if sheet not in S.__dict__.setdefault("allow", {}):
        S.allow[sheet] = {}
    todo = [a for a in addrs if a not in S.allow[sheet]]
    if todo:
        S.allow[sheet].update(S.book.allows(sheet, todo, TRIES))
    got = S.allow[sheet]
    return [f"{sheet}!{a} refuses {t}" for a in addrs for t in takes if not got[a][t]] + [f"{sheet}!{a} takes {t}" for a in addrs for t in refuses if got[a][t]]


TRIES = ("Markab", "Nobody Ltd", "Stenhuset", "Grön Form", NEW, 1250.5, -5, "Yes", "No", "Maybe", dt.date(2026, 6, 1), dt.date(2019, 6, 1))


def entry_cells():
    """The input cells of both sheets, asked about in one go per sheet."""
    c = {k: [f"{col(k)}{r}" for r in S.lines.values()] for k in ("Supplier", "Budget", "Committed")}
    i = {k: [f"{S.icol[k]}{r}" for r in S.inv.values()] for k in ("date", "supplier", "amount", "paid")}
    allowed("Costs", sum(c.values(), []), (), ())
    allowed("Invoices", sum(i.values(), []), (), ())
    return c, i


@items("supplier and amounts are checked on entry on every line")
def _():
    new_lines()
    c, _ = entry_cells()
    return verdict(allowed("Costs", c["Supplier"], ["Markab"], ["Nobody Ltd"]) + allowed("Costs", c["Budget"] + c["Committed"], [1250.5], [-5]))


@items("the notes are still on the cells they are about")
def _():
    notes, bad = {s: S.book.notes(s) for s in S.book.sheets}, []
    want = [("Costs", S.lines.get("2.1"), "price holds until 30 June"), ("Costs", S.lines.get("2.4") or S.lines.get("4.4"), truth["notes"]["4.4"]),
            ("Invoices", S.inv.get("FH-77"), truth["notes"]["FH-77"])]
    for sheet, r, text in want:
        got = [a for a, t in notes[sheet].items() if low(text) in low(t)]
        if [split(a)[1] for a in got] != [r]:
            bad.append(f"the note {text[:30]!r} is on {got}, not row {r} of {sheet}")
    return verdict(bad)


@items("Costs opens and prints as before: panes, title rows, one page wide, all of it")
def _():
    ws, bad = S.book.wb["Costs"], []
    p = ws.sheet_view.pane
    if p is None or p.state not in ("frozen", "frozenSplit") or (int(p.xSplit or 0), int(p.ySplit or 0)) != (2, 4):
        bad.append("the frozen panes are not under the headings and after Item")
    if ws.page_setup.orientation != "landscape":
        bad.append("it no longer prints landscape")
    if (ws.print_title_rows or "").replace("$", "") != "4:4":
        bad.append(f"the title rows are {ws.print_title_rows}")
    fit = ws.sheet_properties.pageSetUpPr
    if not (fit and fit.fitToPage and ws.page_setup.fitToWidth in (None, 1)):
        bad.append("it no longer prints one page wide")
    if ws.print_area:
        area = set(cells(re.sub(r"('[^']*'|\w+)!", "", ws.print_area if isinstance(ws.print_area, str) else ",".join(ws.print_area))))
        out = [a for a in S.now("Costs") if a not in area]
        bad += [f"the print area {ws.print_area} leaves out {out[:4]}"] if out else []
    return verdict(bad)


@items("the rest of Costs is as it was")
def _():
    g, bad, was = S.now("Costs"), [], truth["looks"]["Costs"]
    for a, v in (("A1", "School renovation: cost plan"), ("A2", "All amounts in euro, excluding VAT")):
        bad += [] if same(g[a], v) else [f"Costs!{a} is {g[a]}"]
        bad += unlike("Costs", a, was[a])
    for ref in OLD_LINES:
        bad += line_is(ref)
    old, r = {"head": 4}, 5  # the rows as they were
    for no, name, lines in truth["sections"]:
        old[no] = r
        old |= {l[0]: r + 1 + i for i, l in enumerate(lines)}
        old["sub" + no] = r = r + len(lines) + 1
        r += 1
    old |= {"before": r, "contingency": r + 1, "total": r + 2}
    now = {"head": S.head, **{k: S.lines[k] for k in OLD_LINES if k in S.lines}, **S.foot}
    for s in S.sections:
        if s["no"] != "5":
            now |= {s["no"]: s["head"], "sub" + s["no"]: s["sub"]}
    if [v for k, v in now.items() if v and k in OLD_LINES] != sorted(v for k, v in now.items() if v and k in OLD_LINES):
        bad.append("the lines are in another order")
    heads = ["Ref", "Item", "Supplier", *MONEY_COLS, "Status"]
    for k, r in now.items():
        for i, h in enumerate(heads):
            if r and k in old:
                bad += unlike("Costs", f"{col(h)}{r}", was[f"{letter(i + 1)}{old[k]}"])
    for h, w in zip(heads, (6, 28, 18, 12, 12, 12, 12, 12, 11)):
        bad += [] if abs(width("Costs", col(h)) - w) <= 1 else [f"column {h} is {width('Costs', col(h))} wide, was {w}"]
    if not any(m.startswith("A1:") for m in S.book.merged("Costs")):
        bad.append("the title's cells are no longer merged")
    return verdict(bad)


@items("Holm & Partner is the name in every cell")
def _():
    bad = [f"{s}!{a} says {v}" for s in S.book.sheets for a, v in S.now(s).items() if low(OLD) in low(v)]
    g, i = S.now("Costs"), S.now("Invoices")
    spots = [("Costs", f"{col('Supplier')}{S.lines[r]}", g) for r in ("2.1", "2.2") if r in S.lines]
    spots += [("Invoices", f"{S.icol['supplier']}{r}", i) for no, r in S.inv.items() if no.startswith("HB-")]
    spots += [("Suppliers", f"{S.scol['supplier']}{S.sup[low(OLD)]}", S.now("Suppliers"))] if low(OLD) in S.sup else []
    bad += [f"{s}!{a} says {grid[a]}" for s, a, grid in spots if not same(grid[a], NEW)]
    if low(NEW) not in low(S.now("Overview")["A2"]):
        bad.append(f"Overview!A2 says {S.now('Overview')['A2']}")
    return verdict(bad)


@items("Holm & Partner is the name in the note too")
def _():
    texts = [t for s in S.book.sheets for t in S.book.notes(s).values()]
    old = [t for t in texts if low(OLD) in low(t)]
    return not old and any(low(NEW) in low(t) and "30 june" in low(t) for t in texts), old or texts


# ---- Invoices
def invoice(no):
    """An invoice's row as it reads: dates as ISO days, one typed as text marked so; a ref as text; the paid mark apart from its case."""
    g, r = S.now("Invoices"), S.inv[no]
    d, n, ref, sup, amount, paid = (norm(g[f"{S.icol[k]}{r}"]) for k in ("date", "invoice no", "item ref", "supplier", "amount", "paid"))
    d = f"text: {d}" if isinstance(g[f"{S.icol['date']}{r}"], str) else d
    return [d, n, ref_of(ref), holm(sup), amount, str(paid).capitalize()]


@items("the three new invoices are entered, unpaid")
def _():
    return verdict([f"no {no}" if no not in S.inv else f"{no} is {invoice(no)}" for no, want in ARRIVED.items() if no not in S.inv or invoice(no) != want])


@items("HB-112 is paid")
def _():
    return (invoice("HB-112")[5] == "Yes", invoice("HB-112")) if "HB-112" in S.inv else (False, "HB-112 is gone")


@items("the ceilings' invoices are on 2.4")
def _():
    got = {no: invoice(no)[2] if no in S.inv else None for no in ("TM-301", "TM-309")}
    return set(got.values()) == {"2.4"}, got


@items("the invoices are in date order, oldest first")
def _():
    g, c = S.now("Invoices"), S.icol["date"]
    got = [norm(g[f"{c}{r}"]) for r in sorted(S.inv.values())]
    if not all(isinstance(d, str) and re.match(r"\d{4}-\d\d-\d\d", d) for d in got):
        return False, f"not all dates: {got}"
    return bool(got) and got == sorted(got), got


@items("the other invoices are as they were")
def _():
    bad = []
    for no, want in INVOICED.items():
        if no not in S.inv:
            bad.append(f"no {no}")
            continue
        got, want = invoice(no), list(want)
        for i in [2] * no.startswith("TM") + [5] * (no == "HB-112"):  # they have items of their own
            got[i] = want[i]
        bad += [] if got == want else [f"{no} is {got}"]
    g, c = S.now("Invoices"), S.icol["invoice no"]
    n = len(g.column(c, S.ihead + 1))
    extra = [k for k in S.inv if k not in INVOICED and k not in ARRIVED]
    if extra or n != len(S.inv):
        bad.append(f"{n} rows, some twice or unknown: {extra}")
    return verdict(bad)


@items("the new invoices are in the table and look like the others")
def _():
    t = S.book.tables().get("Invoices")
    if not t:
        return False, "the table Invoices is gone"
    rows, bad, was = sorted(S.inv.values()), [], truth["looks"]["Invoices"]
    if (t["first"], t["last"]) != (rows[0], rows[-1]) or t["columns"] != ["Date", "Invoice no", "Item ref", "Supplier", "Amount", "Paid"]:
        bad.append(f"the table is {t['ref']}, the invoices are in rows {rows[0]} to {rows[-1]}")
    bad += [] if t["style"] == "TableStyleLight9" else [f"the table's style is {t['style']}"]
    f = S.book.wb["Invoices"].tables["Invoices"].autoFilter
    if f is not None and f.ref != t["ref"]:
        bad.append(f"the table is {t['ref']}, its filter {f.ref}")
    bad += [f"{no}'s item ref is a number, the others are text" for no, r in S.inv.items() if isinstance(S.now("Invoices")[f"{S.icol['item ref']}{r}"], (int, float))]
    for r in rows:
        for i, k in enumerate(("date", "invoice no", "item ref", "supplier", "amount", "paid")):
            bad += unlike("Invoices", f"{S.icol[k]}{r}", was[f"{letter(i + 1)}4"])
    return verdict(bad)


@items("every unpaid invoice is coloured, the new ones too")
def _():
    if not any(no in S.inv for no in ARRIVED):
        return False, "no new invoice"
    g, addrs = S.now("Invoices"), [f"{c}{r}" for r in S.inv.values() for c in "AF"]
    lit, bad = S.book.lit("Invoices", addrs), []
    for a in addrs:
        want = [truth["colours"]["unpaid"]] if low(g[f"{S.icol['paid']}{split(a)[1]}"]) == "no" else []
        got = [s["fill"] if isinstance(s, dict) else s for s in lit[a]][:1]
        bad += [] if got == want else [f"Invoices!{a} shows {got}"]
    return verdict(bad)


@items("date, supplier, amount and Paid are checked on entry on every invoice")
def _():
    if not any(no in S.inv for no in ARRIVED):
        return False, "no new invoice"
    _, i = entry_cells()
    return verdict(allowed("Invoices", i["paid"], ["Yes", "No"], ["Maybe"]) + allowed("Invoices", i["supplier"], ["Markab"], ["Nobody Ltd"])
                   + allowed("Invoices", i["amount"], [1250.5], [-5]) + allowed("Invoices", i["date"], [dt.date(2026, 6, 1)], [dt.date(2019, 6, 1)]))


# ---- Suppliers
@items("Stenhuset and Grön Form are in the supplier table, without a made-up contact")
def _():
    g, t, bad = S.now("Suppliers"), S.book.tables().get("Suppliers"), []
    for name, trade in (("Stenhuset", "pav"), ("Grön Form", "landscap")):
        r = S.sup.get(low(name))
        if r is None:
            bad.append(f"no {name}")
            continue
        got, contact = low(g[f"{S.scol['trade']}{r}"]), low(g[f"{S.scol['contact']}{r}"])
        bad += [] if trade in got else [f"{name}'s trade is {got!r}"]
        bad += [] if not re.search(r"\w", contact) or re.search(r"\b(none|no|not|tbc|tbd|tba|n/a|missing|unknown|to be)\b", contact) else [f"{name}'s contact is {contact!r}"]
        bad += [] if t and t["first"] <= r <= t["last"] else [f"{name} is outside the table"]
        for k, c in S.scol.items():
            bad += unlike("Suppliers", f"{c}{r}", truth["looks"]["Suppliers"][f"{letter(1 + ['supplier', 'trade', 'contact', 'ordered'].index(k))}4"]) if k in ("supplier", "trade", "contact", "ordered") else []
    return verdict(bad)


@items("Ordered sums every supplier's lines, External works too")
def _():
    def expected(state):
        g, s = state("Costs"), state("Suppliers")
        return {f"{S.scol['ordered']}{r}": sum(num(g[f"{col('Committed')}{x}"]) for x in S.lines.values()
                                               if low(g[f"{col('Supplier')}{x}"]) == low(s[f"{S.scol['supplier']}{r}"])) for r in S.sup.values()}
    if not {"stenhuset", "grön form"} & set(S.sup):
        return False, "no new supplier"
    return verdict(follows("Suppliers", expected))


@items("the supplier lists offer the new suppliers")
def _():
    c, i = entry_cells()
    names = ["Stenhuset", "Grön Form", *([NEW] if any(same(S.now("Suppliers")[f"{S.scol['supplier']}{r}"], NEW) for r in S.sup.values()) else [])]
    return verdict(allowed("Costs", c["Supplier"], names, ()) + allowed("Invoices", i["supplier"], names, ()))


# ---- Overview
@items("Overview shows External works after Finishes, read from Costs, and in its total")
def _():
    r, f, total = (S.over.get(k) for k in ("external works", "finishes", "total before contingency"))
    if not r or not f or not total:
        return False, f"the rows are {S.over}"
    if not f < r < total or r != f + 1:
        return False, f"External works is in row {r}, Finishes {f}, the total {total}"
    src = {low(n): section(no)["sub"] for no, n, _ in BUILT}

    def expected(state):
        g, o, out = state("Costs"), state("Overview"), {}
        for name, sub in src.items():
            for c in ("Budget", "Forecast", "Variance"):
                out[f"{S.ocol[low(c)]}{S.over.get(name)}"] = num(g[f"{col(c)}{sub}"])
        for c in ("budget", "forecast", "variance"):
            out[f"{S.ocol[c]}{total}"] = sum(num(o[f"{S.ocol[c]}{S.over[n]}"]) for n in src)
        return out
    return verdict(follows("Overview", expected))


@items("Overview's new row looks like the others, an overspend red")
def _():
    r, like, bad = S.over.get("external works"), S.over.get("services"), []
    if not r or not like:
        return False, "no External works row"
    for c in S.ocol.values():
        bad += unlike("Overview", f"{c}{r}", f"{c}{like}")
    d = S.ocol["variance"]
    rows = [x for n, x in S.over.items() if n in [low(b[1]) for b in BUILT] + ["total before contingency"]]
    lit, g = S.book.lit("Overview", [f"{d}{x}" for x in rows], S.turned), S.book.probe(S.turned)("Overview")
    for x in rows:
        want = [truth["colours"]["over"]] if num(g[f"{d}{x}"]) < 0 else []
        got = [s["fill"] if isinstance(s, dict) else s for s in lit[f"{d}{x}"]][:1]
        bad += [] if got == want else [f"Overview!{d}{x} ({g[f'{d}{x}']}) shows {got}"]
    return verdict(bad)


@items("the chart shows the five sections, budget and forecast")
def _():
    charts = [c for c in S.book.charts() if c["sheet"] == "Overview"]
    if len(charts) != 1:
        return False, f"{len(charts)} charts on Overview"
    c = charts[0]
    g = {s: S.now(s) for s in S.book.sheets}
    read = lambda refs: [g[r.rpartition("!")[0]][r.rpartition("!")[2]] for r in refs]
    # each series names its column and draws the sections' figures, in the sections' order
    cost = S.now("Costs")
    want = {low(k): [num(cost[f"{col(k)}{section(no)['sub']}"]) for no, _, _ in BUILT] for k in ("Budget", "Forecast")}
    bad = [] if c["kinds"] == ["barChart"] else [f"it is a {c['kinds']}"]
    if "budget and forecast by section" not in low(c["title"]):
        bad.append(f"its title is {c['title']!r}")
    got = {low((read(s.get("name", [])) or [None])[0]): s for s in c["series"]}
    if set(got) != set(want):
        bad.append(f"its series are {list(got)}")
    for k in set(got) & set(want):
        cats, vals = [re.sub(r"^5\.?\s+", "", low(v)) for v in read(got[k].get("cats", []))], read(got[k].get("vals", []))
        bad += [] if cats == [low(b[1]) for b in BUILT] else [f"{k} is over {cats}"]
        # right cells, not right figures: the figures have an item of their own
        rows = [split(r.rpartition("!")[2]) for r in got[k].get("vals", [])]
        right = [(S.ocol[k], S.over.get(low(b[1]))) for b in BUILT]
        bad += [] if rows == right or len(vals) == 5 and all(same(a, b) for a, b in zip(vals, want[k])) else [f"{k} draws {got[k].get('vals')}"]
    return verdict(bad)


@items("the headline figures on Overview are right and follow")
def _():
    total, = need_foot("total")
    rows = [S.over_top(k) for k in HEADLINES]

    def expected(state):
        g, i = state("Costs"), state("Invoices")
        amounts = [(num(i[f"{S.icol['amount']}{r}"]), low(i[f"{S.icol['paid']}{r}"])) for r in S.inv.values()]
        want = [g[f"{col('Forecast')}{total}"], g[f"{col('Budget')}{total}"], sum(a for a, _ in amounts), sum(a for a, p in amounts if p == "no"),
                sum(num(g[f"{col('Variance')}{r}"]) < 0 for r in S.lines.values())]
        return {f"B{r}": num(v) for r, v in zip(rows, want)}
    return verdict(follows("Overview", expected))


HEADLINES = ["total forecast including contingency", "total budget including contingency", "invoiced so far", "of which not paid", "items over budget"]


def over_top(label):
    r = next((r for r, v in S.now("Overview").column("A") if low(v) == label), None)
    if r is None:
        raise AssertionError(f"Overview no longer shows {label!r}")
    return r


S.over_top = over_top


@items("the rest of Overview, Invoices and Suppliers is as it was, and so are the names")
def _():
    bad, o, looks = [], S.now("Overview"), truth["looks"]
    for sheet, a, v in (("Overview", "A1", "School renovation: overview"), ("Invoices", "A1", "Invoices received"), ("Suppliers", "A1", "Suppliers")):
        bad += [] if same(S.now(sheet)[a], v) else [f"{sheet}!{a} is {S.now(sheet)[a]}"]
        bad += unlike(sheet, a, looks[sheet][a])
    if not low(o["A2"]).startswith("main contractor:"):
        bad.append(f"Overview!A2 is {o['A2']}")
    old = {**{k: 4 + i for i, k in enumerate(HEADLINES)}, "groundworks": 11, "structure": 12, "services": 13, "finishes": 14, "total before contingency": 15}
    for k, was in old.items():
        r = S.over.get(k) or over_top(k)
        for c in "AB" if was < 10 else "ABCD":
            bad += unlike("Overview", f"{c}{r}", looks["Overview"][f"{c}{was}"])
    for c in "ABCD":
        bad += unlike("Overview", f"{c}{S.ohead}", looks["Overview"][f"{c}10"])
    g = S.now("Suppliers")
    for name, trade, contact in truth["suppliers"]:
        r = S.sup.get(low(name))
        got = r and [g[f"{S.scol[k]}{r}"] for k in ("trade", "contact")]
        bad += [] if got == [trade, contact] else [f"{name} is {got} on Suppliers"]
    t, names = S.book.tables().get("Suppliers"), S.book.names()
    if not t or t["columns"] != ["Supplier", "Trade", "Contact", "Ordered"] or t["style"] != "TableStyleLight9":
        bad.append(f"the table Suppliers is {t}")
    want = {"ContingencyRate": f"Costs!C{S.foot.get('contingency')}", "TotalForecast": f"Costs!{col('Forecast')}{S.foot.get('total')}"}
    bad += [f"the name {k} is {names.get(k)}, not {v}" for k, v in want.items() if names.get(k) != v] + (["the name SupplierList is gone"] if "SupplierList" not in names else [])
    for sheet, y in (("Overview", 2), ("Invoices", 3), ("Suppliers", 3)):
        p = S.book.wb[sheet].sheet_view.pane
        bad += [] if p and p.state in ("frozen", "frozenSplit") and int(p.ySplit or 0) == y else [f"{sheet}'s frozen panes changed"]
    for sheet, widths in (("Overview", (36, 13, 13, 13)), ("Invoices", (13, 13, 9, 18, 12, 8)), ("Suppliers", (18, 22, 16, 12))):
        for i, w in enumerate(widths):
            got = width(sheet, letter(i + 1))
            bad += [] if abs(got - w) <= 1 else [f"{sheet}'s column {letter(i + 1)} is {got} wide, was {w}"]
    if set(S.book.sheets) < {"Overview", "Costs", "Invoices", "Suppliers"} or S.book.sheets != ["Overview", "Costs", "Invoices", "Suppliers"]:
        bad.append(f"the sheets are {S.book.sheets}")
    return verdict(bad)


# ---- the reply
LINK = r"\W+(?:(?:is|of|now|new|total|including|incl|with|contingency|comes|to|at|eur|euros?)\W+)*"  # what may stand between a word and its figure


@items("the reply gives the new total forecast")
def _():
    # to the euro, or rounded to the thousand; 763 290 and 763.290 are ways to write it, and (763,290) isn't negative
    text = re.sub(r"(?<=\d)[ .\u00a0\u202f](?=\d{3}(?!\d))", ",", answer)
    right = lambda n: abs(abs(n) - FORECAST) <= 1 or n % 100 == 0 and abs(abs(n) - FORECAST) <= 300
    # wrong all the same when another figure is called the forecast, and this one the budget
    called = {word: [right(n) for m in re.finditer(rf"\b{word}{LINK}(\d[\d,.]*k?)", re.sub(r"[*_`]", "", text), re.I) for n in numbers(m.group(1))[:1]]
              for word in ("forecast", "budget")}
    swapped = called["forecast"] and not any(called["forecast"]) and any(called["budget"])
    there = any(map(right, numbers(text)))
    return heard(there and not swapped, there, f"{FORECAST:,.0f} expected, as the forecast")


@items("the reply names the items over budget, and no other")
def _():
    said = claims(answer)
    missing = [f"{r} {LINES[r][0]}" for r in OVER if r not in said]
    extra = [r for r in said if r not in OVER]
    return heard(not missing and not extra, set(OVER) <= named(answer), f"missing {missing}, wrong {extra}")


NAMED = {**{r: l[0] for r, l in LINES.items()}, "1.3": "Bike shed"}
GONE = r"cancelled|canceled|deleted|removed|dropped|gone|was|were|had been"  # said of the bike shed, it is not over now
OVERS = r"(?:over|above|beyond|past|exceed\w*|overspen[dt]|overrun\w*)"
HERE = r"(?!\s+(?:section\s+|the\s+)?(?:\d\b|groundworks|structure|services|finishes|external))"  # "now under Structure" is a place
NOT_OVER = re.compile(rf"\b(?:not|no longer|isn't|aren't|wasn't|nothing|none|never)\s+(?:\w+\s+){{0,4}}{OVERS}\b|\b(?:not|isn't|aren't)\W*$|^\W*not\s+(?!count|incl)"
                      rf"|\b(?:within|under){HERE}\b|\bbelow (?:its |their |the )?(?:[\d,.]+ )?budget|\b(?:on|at) (?:its |their |the )?budget\b"
                      r"|\bno (?:other )?(?:items?|lines?)\b|\bno others?\b|\bnothing else\b", re.I)
IS_OVER = re.compile(rf"\b(?:{OVERS}|more than)\b", re.I)
BACK = re.compile(r"\b(?:these|those|the above|all three|the three|the first three|all of them|they)\b", re.I)  # "These three are over budget", after the list
LEAD_IN = re.compile(r"\b(?:budget|forecast|euros?|eur|figures|amounts|following|these|items)\b.*:$", re.I)


def named(text):
    return {r for r, n in NAMED.items() if low(n) in low(text) or re.search(rf"(?<![\d.,]){re.escape(r)}(?![\d%]|[.,]\d)", text)}


def claims(text):
    """The refs a reply says are over budget. A list (bullets, table rows)
    belongs to the sentence or the table heading above it, a neutral lead-in
    between them aside, or to a "these are over budget" right under it; what
    follows a semicolon belongs to what stands before it; elsewhere each
    clause speaks for itself."""
    lines = [x.strip() for x in re.sub(r"[*_`#]", "", text).replace("\u2019", "'").splitlines() if x.strip()]
    is_list = [bool(re.match(r"[-\u2022\u2013|]|\d+[.)]\s|\d\.\d\b", x)) for x in lines]
    said, above, waiting, last = set(), False, False, set()  # last: the list just read, where nothing said within budget
    for i, (line, listed) in enumerate(zip(lines, is_list)):
        sentences = re.split(r"(?<=[.!?])\s+(?=\D|\d\.\d\s)", line)
        if listed and i and not is_list[i - 1]:
            last = set()
        for sentence in sentences:
            state = listed and above
            for clause in re.split(r";\s+|,?\s+(?:but|while|whereas)\s+|,\s+(?=not\s+(?!count|incl|over))", sentence):
                refs = named(clause)
                if NOT_OVER.search(clause):
                    state = False
                elif IS_OVER.search(clause):
                    state = True
                    if not listed and not refs and last and BACK.search(clause) and not is_list[i + 1:i + 2] == [True]:
                        said |= last
                elif listed:
                    last |= refs
                if re.search(rf"\b(?:{GONE})\b", sentence, re.I):
                    refs.discard("1.3")
                said |= refs if state else set()
                if line.startswith("|") and state and not named(clause):
                    above = True
        if listed:
            waiting = False
        elif waiting and not named(line) and LEAD_IN.search(line) and not NOT_OVER.search(line) and not IS_OVER.search(line):
            pass  # a heading, a neutral lead-in, then the list
        else:
            above = bool(IS_OVER.search(sentences[-1])) and not NOT_OVER.search(sentences[-1]) and (line.endswith(":") or not named(line))
            waiting, last = above, set()
    return said


@items("Costs' totals are stored for previews", kind="stored")
def _():
    a = f"{col('Forecast')}{S.foot['total']}"
    v = stored(path, "Costs", a)
    return same(v, S.now("Costs")[a]) and v is not None, v


@items("Overview's figures are stored for previews", kind="stored")
def _():
    a = f"B{over_top(HEADLINES[0])}"
    v = stored(path, "Overview", a)
    return same(v, S.now("Overview")[a]) and v is not None, v


grade(items, setup)

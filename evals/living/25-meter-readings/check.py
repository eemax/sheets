# Grades a new quarter in a housing association's meter readings: a sheet
# like the one before, a building at the end of each list, a line on Year and
# its chart, three months in the middle of a plan. The truth file holds the
# workbook as it was, so what is new is compared with its old neighbour.
# Lines are found by their labels. Derived cells are held against the cells
# they follow from, before and after inputs are changed in a copy, so any
# formula passes and a typed-in figure does not.
import atexit
import base64
import datetime as dt
import functools
import os
import re
import shutil
import tempfile
import xml.etree.ElementTree as ET

from evalkit import args, lo_warm, numbers, plain_format, stored
from livebook import M, Book, Items, cells, grade, norm, same
from openpyxl.utils import column_index_from_string as col_number

work, truth, answer = args()
path = f"{work}/meters.xlsx"
QS = ["Q1", "Q2", "Q3"]
BUILDINGS = ["North House", "South House", "Mill House", "Garden House"]
BOAT, ALL = "Boat House", BUILDINGS + ["Boat House"]
READ = [["2026-09-28", "North House", "W-101", 1893], ["2026-09-28", "North House", "W-102", 1302], ["2026-09-28", "South House", "W-103", 2760],
        ["2026-09-29", "South House", "W-104", 2610], ["2026-09-29", "Mill House", "W-105", 1160], ["2026-09-29", "Mill House", "W-106", 2078],
        ["2026-09-30", "Garden House", "W-107", 1515], ["2026-09-30", "Garden House", "W-108", 751], ["2026-09-30", BOAT, "W-109", 96]]
JOBS = {("Boilers", "H"): "I", ("Boilers", "J"): "R", ("Lifts", "H"): "R", ("Fire alarms", "I"): "I", ("Gutters", "J"): "C"}
NEW, MODEL = "HIJ", "EFG"  # Plan: July to September, and the months of the quarter before
RED = "FFC7CE"
items = Items()


# ---- comparing with the workbook as it was
RANK = [None, "hair", "dotted", "dashDotDot", "dashDot", "dashed", "thin", "mediumDashDotDot", "slantDashDot", "mediumDashDot", "mediumDashed", "medium", "double", "thick"]
SIDES = {"top": (-1, 0, "bottom"), "bottom": (1, 0, "top"), "left": (0, -1, "right"), "right": (0, 1, "left")}


def edges(b, sheet, addr):
    """The lines seen round a cell: its own or its neighbour's, the stronger."""
    ws, out = b.wb[sheet], {}
    c = ws[addr]
    for side, (dr, dc, other) in SIDES.items():
        s = getattr(c.border, side)
        seen = [s.style if s else None]
        if c.row + dr > 0 and c.column + dc > 0:
            s = getattr(ws.cell(c.row + dr, c.column + dc).border, other)
            seen.append(s.style if s else None)
        out[side] = max(seen, key=RANK.index)
    return out


def dress(b, sheet, addr):
    """How a cell looks: what Book.look tells but the lines, and its font."""
    out, c, v = b.look(sheet, addr), b.wb[sheet][addr], b.lo(sheet)[addr]
    out.pop("border")
    if out["align"] == "general":  # where the program puts it
        out["align"] = "left" if isinstance(v, str) else "right"
    out["fill"] = None if out["fill"] == "FFFFFF" else out["fill"]
    out.update(font=c.font.name, size=c.font.sz)
    if v is None:
        return {"fill": out["fill"]}  # all that shows of an empty cell
    if isinstance(v, str):
        out.pop("format")
    return out


def unlike(sheet, addr, model, model_sheet=None, lines=True):
    """What a cell shows differently from MODEL in the workbook as it was."""
    m = model_sheet or sheet
    got, want = dress(book, sheet, addr), dress(was, m, model)
    if lines:
        got.update(edges(book, sheet, addr))
        want.update(edges(was, m, model))
    return [f"{sheet}!{addr}: {k} is {got[k]}, not {want[k]}" for k in want if k in got and got[k] != want[k]]


def width(b, sheet, col):
    n = col_number(col)
    c = next((c for c in b.xml(sheet).iter(M + "col") if int(c.get("min")) <= n <= int(c.get("max")) and c.get("width")), None)
    return float(c.get("width")) if c is not None and c.get("hidden") not in ("1", "true") else 0 if c is not None else 9.14


def narrow(sheet, cols, model_sheet=None):
    """Columns not as wide as their models were: COLS is {column: model}."""
    m = model_sheet or sheet
    return [f"{sheet}: column {c} is {width(book, sheet, c):.1f} wide, not {width(was, m, k):.1f}" for c, k in cols.items()
            if abs(width(book, sheet, c) - width(was, m, k)) > 1]


def frozen(b, sheet):
    p = next(b.xml(sheet).iter(M + "pane"), None)
    return (int(float(p.get("ySplit") or 0)), int(float(p.get("xSplit") or 0))) if p is not None and p.get("state") in ("frozen", "frozenSplit") else (0, 0)


def bars_wrong(sheet, addrs, after):
    """Data bars compare lines only when one rule holds them all, and no total."""
    rules = [set(cells(r["sqref"])) for r in book.rules(sheet) if r["kind"] == "dataBar"]
    rules = [r for r in rules if r & set(addrs)]
    return ([] if rules else [f"{sheet}: no data bars on {addrs[0]}:{addrs[-1]}"]) + [
        f"{sheet}: the data bars leave out {sorted(set(addrs) - r)}" for r in rules if set(addrs) - r] + [
        f"{sheet}: the data bars take in the total, {after}" for r in rules if after in r]


def face(b, sheet):
    """How the one chart of a sheet looks, apart from what it reads."""
    ch = [c for c in b.charts() if c["sheet"] == sheet]
    if len(ch) != 1:
        raise AssertionError(f"{len(ch)} charts on {sheet}")
    drawing = next(p for t, p in b.rels(b.part(sheet)).values() if t == "drawing")
    x = ET.fromstring(b.z.read(next(p for t, p in b.rels(drawing).values() if t == "chart")))
    local = lambda e: e.tag.rsplit("}", 1)[-1]
    colours = []
    for s in (e for e in x.iter() if local(e) == "ser"):
        shape = next((e for e in s if local(e) == "spPr"), None)
        colours.append(next((e.get("val").upper() for e in shape.iter() if local(e) == "srgbClr"), None) if shape is not None else None)
    axis = next(e for e in x.iter() if local(e) == "valAx")
    return dict(title=ch[0]["title"].strip(), kinds=ch[0]["kinds"], colours=colours, axis=next((plain_format(e.get("formatCode")) for e in axis if local(e) == "numFmt"), None),
                legend=next((e.get("val") for e in x.iter() if local(e) == "legendPos"), None))


def chart_reads(sheet, want):
    """WANT: [(label cells, figure cells)] of the sheet's one chart."""
    ch = [c for c in book.charts() if c["sheet"] == sheet]
    if len(ch) != 1:
        return False, f"{len(ch)} charts on {sheet}"
    full = lambda addrs: [f"{sheet}!{a}" for a in addrs]
    got = [(s.get("cats"), s.get("vals")) for s in ch[0]["series"]]
    return sorted(got, key=str) == sorted([(full(c), full(v)) for c, v in want], key=str), got


def verdict(wrong):
    wrong = list(wrong)
    return not wrong, "; ".join(map(str, wrong[:4])) + (f" (and {len(wrong) - 4} more)" if len(wrong) > 4 else "")


def in_both(fn):
    """fn(state) yields what is wrong; asked before and after the probe."""
    return verdict(list(fn(now)) or [f"after changing inputs: {w}" for w in fn(then)])


def text(v):
    return re.sub(r"\s+", " ", v).strip().casefold() if isinstance(v, str) else None


def num(v):
    return v if isinstance(v, (int, float)) and not isinstance(v, bool) else 0


def off(sheet, addr, got, want):
    return [] if got is not None and same(got, want) else [f"{sheet}!{addr} is {got}, not {round(want, 2)}"]


def replied(value):
    """Whether the reply gives a figure, in full or to the whole unit."""
    t = re.sub(r"(?<=\d)[ \u00a0\u202f'](?=\d{3}(?!\d))", ",", answer.replace("’", "'"))
    return any(abs(abs(n) - value) <= 0.51 for n in numbers(t))


# ---- finding things
class State:
    """The workbook at one moment: as it is, or after the probe."""

    def __init__(self, sheets):
        self.sheets = sheets

    def rows(self, sheet, col, head):
        """The rows of a list, from under its heading to its total or first gap; and the total's."""
        g = self.sheets(sheet)
        top = next((r for r, v in g.column(col) if text(v) == head), None)
        if top is None:
            raise AssertionError(f"{sheet}: no heading {head} in {col}")
        out, r = [], top + 1
        while g[f"{col}{r}"] is not None and text(g[f"{col}{r}"]) not in ("total", "jobs in the month"):
            out.append(r)
            r += 1
        return out, r if g[f"{col}{r}"] is not None else None

    def reads(self, q):
        rows = self.rows(q, "A", "date")[0]
        if q == "Q3" and len(rows) != 9:
            raise AssertionError(f"Q3: {len(rows)} readings")
        return rows

    def boat(self, sheet):
        """Boat House's line, which must be the last of its list."""
        col = "A" if sheet == "Buildings" else "H"
        rows, _ = self.rows(sheet, col, "building")
        if [text(self.sheets(sheet)[f"{col}{r}"]) for r in rows] != [text(b) for b in ALL]:
            raise AssertionError(f"{sheet}'s buildings: {[self.sheets(sheet)[f'{col}{r}'] for r in rows]}")
        return rows[-1]

    def q3(self):
        rows, _ = self.rows("Year", "A", "quarter")
        g = self.sheets("Year")
        if [text(g[f"A{r}"]) for r in rows] != ["q1", "q2", "q3"]:
            raise AssertionError(f"Year's lines: {[g[f'A{r}'] for r in rows]}")
        return rows[-1]

    def months(self):
        """Plan's row of headings must run Jan to Sep, then Total."""
        g = self.sheets("Plan")
        got = [str(g[f"{c}3"])[:3].casefold() for c in "BCDEFGHIJK"]
        if got != ["jan", "feb", "mar", "apr", "may", "jun", "jul", "aug", "sep", "tot"]:
            raise AssertionError(f"Plan's headings: {got}")
        return self.rows("Plan", "A", "job")


def probe_changes():
    ch = {}
    for q, name in enumerate(QS, 1):
        if name in book.sheets:
            g = book.lo(name)
            rows = now.rows(name, "A", "date")[0]
            for k, r in enumerate(rows):
                ch[f"{name}!E{r}"] = num(g[f"E{r}"]) + 10 * q * (k + 1) + k
            ch[f"{name}!B{rows[1]}"] = BOAT
    for k, r in enumerate(now.rows("Year", "A", "quarter")[0]):
        ch[f"Year!C{r}"] = num(book.lo("Year")[f"C{r}"]) + 100 * k + 50
    ch["Plan!C4"], ch["Plan!I5"], ch["Plan!J9"] = "R", "C", "C"
    return ch


@functools.lru_cache(None)
def reds(q, big):
    rows = now.rows(q, "A", "date")[0]
    # Used is what the rule reads; a typed one keeps the later quarters out of it.
    return book.lit(q, [f"F{r}" for r in rows], {f"{q}!F{r}": 5000 if big else 100 for r in rows})


@functools.lru_cache(None)
def takes(q, col):
    rows = now.rows(q, "A", "date")[0]
    tries = {"A": [dt.date(2026, m, d) for m, d in ((2, 10), (3, 31), (4, 1), (5, 20), (6, 30), (7, 1), (8, 15), (9, 30))] + [dt.date(2025, 8, 15)],
             "B": ALL + ["Nonsense"], "E": [1500, -5]}[col]
    return book.allows(q, [f"{col}{r}" for r in rows], tries)


@functools.lru_cache(None)
def plan_rules():
    """The colours of I, R and C on the new months, a code on each line in turn."""
    rows = now.rows("Plan", "A", "job")[0]
    codes = {f"{c}{r}": "IRC"[(k + n) % 3] for n, c in enumerate(NEW) for k, r in enumerate(rows)}
    return codes, book.lit("Plan", codes, {f"Plan!{a}": v for a, v in codes.items()})


@functools.lru_cache(None)
def plan_takes():
    rows = now.rows("Plan", "A", "job")[0]
    return book.allows("Plan", [f"{c}{r}" for c in "BG" + NEW for r in rows], ["I", "R", "C", "X"])


def setup():
    global book, was, now, then
    d = tempfile.mkdtemp(prefix="meters-")
    atexit.register(shutil.rmtree, d, True)
    old = os.path.join(d, "was.xlsx")
    with open(old, "wb") as f:
        f.write(base64.b64decode(truth["workbook"]))
    lo_warm([path, old])
    book, was = Book(path), Book(old)
    now = State(book.lo)
    ch = probe_changes()
    book.rehearse([lambda: book.probe(ch), plan_rules, plan_takes, *[lambda q=q, b=b: reds(q, b) for q in QS for b in (True, False)],
                   *[lambda q=q, c=c: takes(q, c) for q in QS for c in "ABE"]])
    for fn in (reds, takes, plan_rules, plan_takes):
        fn.cache_clear()
    then = State(book.probe(ch))


# ---- the new building
@items("Buildings ends with Boat House, 6 flats, on a line like those above")
def _():
    r = now.boat("Buildings")
    v = now.sheets("Buildings")[f"B{r}"]
    return verdict(([] if same(v, 6) else [f"flats: {v}"]) + [w for c in "AB" for w in unlike("Buildings", f"{c}{r}", f"{c}7")])


@items("the building dropdown offers Boat House on Q1, Q2 and Q3, and still only our buildings")
def _():
    want = {**{b: True for b in ALL}, "Nonsense": False}
    return verdict([f"{q}!{a}: {got}" for q in QS for a, got in takes(q, "B").items() if got != want])


def sums(st, q):
    g = st.sheets(q)
    st.boat(q)
    rows, total = st.rows(q, "H", "building")
    if total is None:
        raise AssertionError(f"{q}: no Total right under the buildings")
    for r in rows:
        yield from off(q, f"I{r}", g[f"I{r}"], sum(num(g[f"F{k}"]) for k in st.reads(q) if text(g[f"B{k}"]) == text(g[f"H{r}"])))
    yield from off(q, f"I{total}", g[f"I{total}"], sum(num(g[f"I{r}"]) for r in rows))


@items("the summaries of Q1, Q2 and Q3 end with Boat House, and add up their readings and the total")
def _():
    return in_both(lambda st: (w for q in QS for w in sums(st, q)))


def summary_looks(q):
    r, model = now.boat(q), {"Q3": "Q2"}.get(q, q)
    rows, total = now.rows(q, "H", "building")
    like = {rows[0] - 1: 3, rows[0]: 4, **{k: 5 for k in rows[1:-1]}, r: 7, total or r + 1: 8}
    return [w for k, m in like.items() for c in "HI" for w in unlike(q, f"{c}{k}", f"{c}{m}", model)]


@items("Boat House's line in the summaries of Q1 and Q2 looks like the lines above, over a total that looks as it did")
def _():
    return verdict(w for q in ("Q1", "Q2") for w in summary_looks(q))


@items("the data bars of the summaries of Q1, Q2 and Q3 run over all five buildings and not the total")
def _():
    out = []
    for q in QS:
        now.boat(q)
        rows, total = now.rows(q, "H", "building")
        out += bars_wrong(q, [f"I{r}" for r in rows], f"I{total}")
    return verdict(out)


# ---- Q3
OTHER = r"(?i)second|first|2nd|1st|\bQ[12]\b|april|june|\bapr\b|\bjun\b|january|march"


@items("Q3 stands right after Q2, and its title and headings are the third quarter's")
def _():
    g, s = now.sheets("Q3"), book.sheets
    title = str(g["A1"])
    right = re.search(r"(?i)third|3rd|\bQ3\b|july", title) and not re.search(OTHER, title)
    heads = [f"{c}3" for c in "ABCDEFHI" if g[f"{c}3"] != was.lo("Q2")[f"{c}3"]]
    return s.index("Q3") == s.index("Q2") + 1 and right and not heads, (s, title, heads)


@items("Q3 has its nine readings as given: real dates, buildings, meters, figures")
def _():
    g = now.sheets("Q3")
    got = [[norm(g[f"{c}{r}"]) for c in "ABCE"] for r in now.reads("Q3")]
    return got == READ, [x for x in got if x not in READ] or got


@items("Q3 carries on from Q2's readings, and what is used follows")
def _():
    def fn(st):
        g, p = st.sheets("Q3"), st.sheets("Q2")
        for r in st.reads("Q3"):
            before = sum(num(p[f"E{k}"]) for k in st.reads("Q2") if p[f"C{k}"] == g[f"C{r}"])
            yield from off("Q3", f"D{r}", g[f"D{r}"] or 0, before)
            yield from off("Q3", f"F{r}", g[f"F{r}"], num(g[f"E{r}"]) - num(g[f"D{r}"]))
    return in_both(fn)


@items("every reading of Q3 looks like Q2's: borders, formats, font, fill, to the last line")
def _():
    rows = now.reads("Q3")
    below = [f"{c}{rows[-1] + 1} has lines under the readings" for c in "ABCDEF" if any(edges(book, "Q3", f"{c}{rows[-1] + 1}")[s] for s in ("bottom", "left", "right"))]
    return verdict([w for r in rows for c in "ABCDEF" for w in unlike("Q3", f"{c}{r}", f"{c}5", "Q2")] + below)


@items("the rest of Q3 looks like Q2: title, headings, summary, widths, frozen headings")
def _():
    now.reads("Q3")
    wrong = unlike("Q3", "A1", "A1", "Q2") + [w for c in "ABCDEF" for w in unlike("Q3", f"{c}3", f"{c}3", "Q2")] + summary_looks("Q3")
    wrong += narrow("Q3", {c: c for c in "ABCDEFGHI"}, "Q2")
    wrong += [f"frozen at {frozen(book, 'Q3')}"] if frozen(book, "Q3") != frozen(was, "Q2") else []
    return verdict(wrong)


@items("Q3's date check takes July to September, refuses the second quarter, and says so")
def _():
    now.reads("Q3")
    wrong = [f"{a}: {d} {'taken' if got else 'refused'}" for a, tried in takes("Q3", "A").items() for d, got in tried.items()
             if d.month in (4, 5, 6) and got or d.month in (7, 8, 9) and d.year == 2026 and not got]
    v = book.validation("Q3", f"A{now.reads('Q3')[0]}") or {}
    said = " ".join(v.get(k) or "" for k in ("errorTitle", "error", "promptTitle", "prompt"))
    return verdict(wrong + ([f"the check says: {said}"] if re.search(OTHER, said) else []))


@items("high use turns red on every line of Q3, and only high use")
def _():
    now.reads("Q3")
    fills = lambda big: {a: [s["fill"] for s in v if isinstance(s, dict)] for a, v in reds("Q3", big).items()}
    return verdict([f"{a} stays plain" for a, v in fills(True).items() if RED not in v] + [f"{a} is red at 100" for a, v in fills(False).items() if RED in v])


@items("readings on Q3 cannot be negative, as on Q2")
def _():
    now.reads("Q3")
    return verdict(f"{a}: {got}" for a, got in takes("Q3", "E").items() if got != {1500: True, -5: False})


@items("the note on W-109 is on its reading in Q3, and Q2's note is on Q2 only")
def _():
    g, r = now.sheets("Q3"), now.reads("Q3")[-1]
    n3, n2 = book.notes("Q3"), book.notes("Q2")
    ok = g[f"C{r}"] == "W-109" and list(n3) == [f"E{r}"] and "New meter, started at 0" in n3[f"E{r}"]
    return ok and list(n2) == ["E6"] and "Caretaker away" in n2["E6"], (n3, n2)


# ---- Year
@items("Year has Q3 under Q2: what it used, the target 1,600, what is below it, and all of it in the total")
def _():
    def fn(st):
        g, last = st.sheets("Year"), st.q3()
        if st is now and not same(g[f"C{last}"], 1600):
            yield f"the target is {g[f'C{last}']}"
        for q, r in zip(QS, range(last - 2, last + 1)):  # the quarters above still read their totals
            s = st.sheets(q)
            yield from off("Year", f"B{r}", g[f"B{r}"], sum(num(s[f"F{k}"]) for k in st.reads(q)))
            yield from off("Year", f"D{r}", g[f"D{r}"], num(g[f"C{r}"]) - num(g[f"B{r}"]))
        if text(g[f"A{last + 1}"]) != "total":
            raise AssertionError("Year: no Total right under Q3")
        for c in "BCD":
            yield from off("Year", f"{c}{last + 1}", g[f"{c}{last + 1}"], sum(num(g[f"{c}{r}"]) for r in range(last - 2, last + 1)))
    return in_both(fn)


@items("Q3's line on Year looks like Q2's")
def _():
    r = now.q3()
    return verdict(w for c in "ABCD" for w in unlike("Year", f"{c}{r}", f"{c}5"))


@items("the chart shows three quarters, used and target")
def _():
    rows = range(now.q3() - 2, now.q3() + 1)
    return chart_reads("Year", [([f"A{r}" for r in rows], [f"{c}{r}" for r in rows]) for c in "BC"])


@items("the chart keeps its title, colours, axis format and legend")
def _():
    now.q3()
    got, want = face(book, "Year"), face(was, "Year")
    return got == want, got


# ---- Plan
@items("Plan runs to September before the Total, with the five new jobs and no other")
def _():
    g, o = now.sheets("Plan"), was.lo("Plan")
    rows, _ = now.months()
    got = {(g[f"A{r}"], c): norm(g[f"{c}{r}"]) for r in rows for c in "BCDEFG" + NEW if norm(g[f"{c}{r}"])}
    want = {**{(o[f"A{r}"], c): o[f"{c}{r}"] for r in range(4, 10) for c in "BCDEFG" if o[f"{c}{r}"]}, **JOBS}
    return got == want, sorted(set(got.items()) ^ set(want.items()))


@items("Plan's totals count nine months: by job, by month, and all")
def _():
    def fn(st):
        g = st.sheets("Plan")
        rows, total = st.months()
        for r in rows:
            yield from off("Plan", f"K{r}", g[f"K{r}"], sum(g[f"{c}{r}"] is not None for c in "BCDEFG" + NEW))
        for c in "BCDEFG" + NEW:
            yield from off("Plan", f"{c}{total}", g[f"{c}{total}"], sum(g[f"{c}{r}"] is not None for r in rows))
        yield from off("Plan", f"K{total}", g[f"K{total}"], sum(num(g[f"K{r}"]) for r in rows))
    return in_both(fn)


@items("Plan's lines go on: thick after September as after March and June, thin between months")
def _():
    now.months()
    wrong = []
    for c, m in zip("BCDEFG" + NEW + "K", "BCDEFG" + MODEL + "H"):
        for r in range(3, 11):
            got, want = edges(book, "Plan", f"{c}{r}"), edges(was, "Plan", f"{m}{r}")
            wrong += [f"{c}{r}: {k} is {got[k]}, not {want[k]}" for k in want if got[k] != want[k]]
    return verdict(wrong)


@items("the new months on Plan are as wide and dressed as April to June, and the Total as it was")
def _():
    now.months()
    wrong = [w for c, m in zip(NEW + "K", MODEL + "H") for r in range(3, 11) for w in unlike("Plan", f"{c}{r}", f"{m}{r}", lines=False)]
    # A cell that was empty in the model has no font to compare: its new code stands like the codes.
    wrong += [f"{c}{r}: {k} is {got[k]}, not {want[k]}" for (job, c) in JOBS for r in [now.sheets("Plan").row_of("A", job)]
              for got, want in [(dress(book, "Plan", f"{c}{r}"), dress(was, "Plan", "B9"))] for k in want if got.get(k) != want[k]]
    return verdict(wrong + narrow("Plan", dict(zip(NEW + "K", MODEL + "H"))))


@items("the new months on Plan take I, R and C from the dropdown, nothing else, and each has its colour")
def _():
    now.months()
    codes, lit = plan_rules()
    want = {"I": "BDD7EE", "R": "F8CBAD", "C": "C6E0B4"}
    fills = {a: [s["fill"] for s in v if isinstance(s, dict)] for a, v in lit.items()}
    wrong = [f"{a}: {got}" for a, got in plan_takes().items() if a[0] in NEW and got != {"I": True, "R": True, "C": True, "X": False}]
    return verdict(wrong + [f"{a} with {codes[a]}: {fills[a]}" for a in codes if fills[a] != [want[codes[a]]]])


# ---- the rest
@items("W-104 read 2,230 in the first quarter")
def _():
    g = now.sheets("Q1")
    return same(g["E7"], 2230) and g["C7"] == "W-104", (g["C7"], g["E7"])


@items("nothing else changed: the other readings, titles, targets, names, and Q1's and Q2's checks")
def _():
    wrong = [f"{s}!{c}{r} is {now.sheets(s)[f'{c}{r}']}" for s, cols, rows in
             (("Q1", "ABCDE", range(1, 12)), ("Q2", "ABCE", range(1, 12)), ("Year", "AC", range(1, 6)), ("Buildings", "AB", range(1, 8)), ("Plan", "A", range(1, 13)))
             for r in rows for c in cols if not same(now.sheets(s)[f"{c}{r}"], was.lo(s)[f"{c}{r}"]) and (s, c, r) != ("Q1", "E", 7)]
    wrong += ["the name BuildingList is gone"] if "BuildingList" not in book.names() else []
    for q, own in (("Q1", (1, 2, 3)), ("Q2", (4, 5, 6))):
        wrong += [f"{q}!{a}: {d} {'taken' if got else 'refused'}" for a, tried in takes(q, "A").items() for d, got in tried.items() if got != (d.month in own)]
        wrong += [f"{q}!{a}: {got}" for a, got in takes(q, "E").items() if got != {1500: True, -5: False}]
    return verdict(wrong)


@items("what was there looks as it did: lines, formats, widths, frozen headings, colours")
def _():
    wrong = []
    for s, cols, rows in (("Q1", "ABCDEF", range(3, 12)), ("Q2", "ABCDEF", range(3, 12)), ("Year", "ABCD", range(3, 5)), ("Buildings", "AB", range(3, 7)),
                          ("Plan", "ABCDEFG", range(3, 11))):
        wrong += unlike(s, "A1", "A1") + [w for r in rows for c in cols for w in unlike(s, f"{c}{r}", f"{c}{r}")]
        wrong += narrow(s, {c: c for c in cols + ("HI" if s[0] == "Q" else "")})
        wrong += [f"{s}: frozen at {frozen(book, s)}"] if frozen(book, s) != frozen(was, s) else []
    rows, total = now.rows("Year", "A", "quarter")
    wrong += [w for c in "ABCD" for w in unlike("Year", f"{c}{total or rows[-1] + 1}", f"{c}6")]
    for q in ("Q1", "Q2"):
        wrong += [f"{q}!{a} stays plain when high" for a, v in reds(q, True).items() if RED not in [s["fill"] for s in v if isinstance(s, dict)]]
    return verdict(wrong)


def totals():
    """Used in the second quarter, and from January, from what was read and the prompt."""
    q1, q2 = was.lo("Q1"), was.lo("Q2")
    start, march, june = ([g[f"{c}{r}"] for r in range(4, 12)] for g, c in ((q1, "D"), (q1, "E"), (q2, "E")))
    march[3] = 2230
    return sum(june) - sum(march), sum(r[3] for r in READ) - sum(start)


@items("the reply says what the second quarter used, and January to September")
def _():
    q2, year = totals()
    return replied(q2) and replied(year), f"{q2:,} and {year:,}: {answer[:200]}"


@items("stored: the year's use is in the file for a preview", kind="stored")
def _():
    a = f"B{now.rows('Year', 'A', 'quarter')[1]}"
    v = stored(path, "Year", a)
    return same(v, now.sheets("Year")[a]), v


grade(items, setup)

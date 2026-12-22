# Grades a new part, bay, two deliveries and a column in a workshop's parts
# store: whether what was added works and looks like what was there. The
# truth file holds the workbook as it was, so a new cell is compared with its
# old neighbour. Lines are found by their labels. Derived cells are held
# against the cells they follow from, before and after inputs are changed in a
# copy, so any formula passes and a typed-in figure does not.
import atexit
import base64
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
path = f"{work}/parts.xlsx"
BAYS = ["Wheel wall", "Drawer cabinet", "Long shelf", "Front counter"]
RACK = "Brake rack"
STOCK, OVER = "ABCDEFGHI", "ABCD"
F, L, T = 4, 15, 16  # Stock as it was: first part, last part, total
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
def code(v):
    return norm(v) if isinstance(v, str) else f"{v:g}" if isinstance(v, (int, float)) else None


class State:
    """The workbook at one moment: as it is, or after the probe."""

    def __init__(self, sheets):
        self.g = {s: sheets(s) for s in ("Stock", "Bays", "Deliveries", "Overview")}
        self.parts, self.total = self.block("Stock", "code")
        self.bays, _ = self.block("Bays", "bay")
        self.dels, _ = self.block("Deliveries", "date")
        self.lines, self.sum = self.block("Overview", "bay")

    def block(self, sheet, head):
        """The rows of a list, from under its heading to its total or first gap."""
        g = self.g[sheet]
        top = next((r for r, v in g.column("A") if text(v) == head), None)
        if top is None:
            raise AssertionError(f"{sheet}: no heading {head}")
        rows, r = [], top + 1
        while g[f"A{r}"] is not None and text(g[f"A{r}"]) != "total":
            rows.append(r)
            r += 1
        return rows, r if text(g[f"A{r}"]) == "total" else None

    def part(self, c):
        r = next((r for r in self.parts if code(self.g["Stock"][f"A{r}"]) == c), None)
        if r is None:
            raise AssertionError(f"Stock: no part {c}")
        return r

    def bay(self, sheet, name):
        rows = self.bays if sheet == "Bays" else self.lines
        r = next((r for r in rows if text(self.g[sheet][f"A{r}"]) == text(name)), None)
        if r is None:
            raise AssertionError(f"{sheet}: no line {name}")
        return r

    def new_dels(self):
        rows = self.dels[10:]
        if len(rows) != 2:
            raise AssertionError(f"Deliveries: {len(rows)} lines after the ten there were")
        return rows


def probe_changes():
    s, d = now.g["Stock"], now.g["Deliveries"]
    ch = {}
    for k, r in enumerate(now.parts):
        ch[f"Stock!D{r}"] = num(s[f"D{r}"]) + k + 1
        ch[f"Stock!H{r}"] = num(s[f"H{r}"]) + 0.5 * (k + 1)
    for k, r in enumerate(now.dels):
        ch[f"Deliveries!C{r}"] = num(d[f"C{r}"]) + 2 * k + 1
    ch[f"Stock!C{now.parts[0]}"] = RACK
    for k, r in enumerate(now.lines):
        ch[f"Overview!D{r}"] = num(now.g["Overview"][f"D{r}"]) + 10 * k + 5
    return ch


@functools.lru_cache(None)
def red(short):
    """Which On hand cells light up when every part is short, or none is."""
    ch = {f"Stock!G{r}": 9999 if short else 0 for r in now.parts}
    return book.lit("Stock", [f"F{r}" for r in now.parts], ch)


@functools.lru_cache(None)
def takes(sheet, col):
    rows = now.parts if sheet == "Stock" else now.dels
    tries = {"StockC": [*BAYS, RACK, "Nonsense"], "DeliveriesB": ["1.1", "3.4", "3.6", "9.9"]}.get(sheet + col, [5, 2.5, -1])
    return book.allows(sheet, [f"{col}{r}" for r in rows], tries)


def setup():
    global book, was, now, then
    d = tempfile.mkdtemp(prefix="parts-")
    atexit.register(shutil.rmtree, d, True)
    old = os.path.join(d, "was.xlsx")
    with open(old, "wb") as f:
        f.write(base64.b64decode(truth["workbook"]))
    lo_warm([path, old])
    book, was = Book(path), Book(old)
    now = State(book.lo)
    ch = probe_changes()
    book.rehearse([lambda: book.probe(ch), lambda: red(True), lambda: red(False),
                   *[lambda s=s, c=c: takes(s, c) for s, c in (*(("Stock", c) for c in "CDGH"), ("Deliveries", "B"), ("Deliveries", "C"))]])
    red.cache_clear()
    takes.cache_clear()
    then = State(book.probe(ch))


# ---- the new part
@items("Stock ends with the new part: its name, bay, count, reorder level and cost")
def _():
    g, r = now.g["Stock"], now.part("3.6")
    got = [norm(g[f"{c}{r}"]) for c in "BCDGH"]
    return r == now.parts[-1] and all(map(same, got, ["Brake rotor 160 mm", RACK, 6, 10, 14.5])), (r, got)


@items("the codes on Stock and Deliveries are text, the new ones too")
def _():
    now.part("3.6"), now.new_dels()
    return verdict(f"{s}!{a} is the number {now.g[s][a]}" for s, c, rows in (("Stock", "A", now.parts), ("Deliveries", "B", now.dels))
                   for a in (f"{c}{r}" for r in rows) if not isinstance(now.g[s][a], str))


@items("the new part is written like the parts above it: number formats, font, alignment, fill")
def _():
    r = now.part("3.6")
    return verdict(w for c in STOCK for w in unlike("Stock", f"{c}{r}", f"{c}{L}", lines=False))


@items("Stock's outline closes under the new part, with thin lines inside it")
def _():
    r, wrong = now.part("3.6"), []
    for at, model in ((r, L), (r - 1, L - 1)):
        for c in STOCK:
            got, want = edges(book, "Stock", f"{c}{at}"), edges(was, "Stock", f"{c}{model}")
            wrong += [f"{c}{at}: {k} is {got[k]}, not {want[k]}" for k in want if got[k] != want[k]]
    return verdict(wrong)


@items("On hand turns red on the new part when it is short, and only then")
def _():
    a, want = f"F{now.part('3.6')}", "F8CBAD"
    on, no = ([s["fill"] for s in red(x)[a] if isinstance(s, dict)] for x in (True, False))
    return want in on and want not in no, f"short: {on}, enough: {no}"


@items("the data bars on Value run over all thirteen parts and not the total")
def _():
    now.part("3.6")
    return verdict(bars_wrong("Stock", [f"I{r}" for r in now.parts], f"I{now.total}"))


@items("the new part's cells take what the parts above take: a bay from the list, whole numbers, no negatives")
def _():
    r = now.part("3.6")
    wrong = [f"C{r} takes any bay"] if takes("Stock", "C")[f"C{r}"]["Nonsense"] else []
    for c, half in (("D", False), ("G", False), ("H", True)):
        got = takes("Stock", c)[f"{c}{r}"]
        wrong += [f"{c}{r}: {got}"] if got != {5: True, 2.5: half, -1: False} else []
    return verdict(wrong)


# ---- the new bay
@items("the Bay dropdown offers Brake rack beside the four bays")
def _():
    want = {**{b: True for b in [*BAYS, RACK]}, "Nonsense": False}
    # Whether the new part has the dropdown at all is the item above.
    return verdict(f"{a}: {got}" for a, got in takes("Stock", "C").items() if got != want and code(now.g["Stock"][a.replace("C", "A")]) != "3.6")


@items("Bays ends with Brake rack, looked after by Ingrid, on a line like those above")
def _():
    r = now.bay("Bays", RACK)
    v = now.g["Bays"][f"B{r}"]
    if r != now.bays[-1] or len(now.bays) != 5 or text(v) != "ingrid":
        return False, (r, v)
    return verdict(w for c in "AB" for w in unlike("Bays", f"{c}{r}", f"{c}7"))


# ---- deliveries
@items("the two deliveries stand after the others: real dates, parts, quantities, suppliers")
def _():
    g = now.g["Deliveries"]
    got = sorted([norm(g[f"A{r}"]), code(g[f"B{r}"]), g[f"C{r}"], norm(g[f"D{r}"])] for r in now.new_dels())
    return got == [["2026-11-24", "1.3", 20, "Nordhub"], ["2026-11-24", "3.6", 12, "Velomark"]], got


@items("the new deliveries look like the lines above them")
def _():
    return verdict(w for r in now.new_dels() for c in "ABCD" for w in unlike("Deliveries", f"{c}{r}", f"{c}12"))


@items("the Part dropdown on Deliveries offers 3.6, on the new lines too, and quantities stay whole and above zero")
def _():
    now.new_dels()
    wrong = [f"{a}: {got}" for a, got in takes("Deliveries", "B").items() if got != {"1.1": True, "3.4": True, "3.6": True, "9.9": False}]
    wrong += [f"{a}: {got}" for a, got in takes("Deliveries", "C").items() if got != {5: True, 2.5: False, -1: False}]
    return verdict(wrong)


@items("Stock counts every delivery of each part, and on hand and value follow, the new part's too")
def _():
    def fn(st):
        g, d = st.g["Stock"], st.g["Deliveries"]
        st.part("3.6"), st.new_dels()
        for r in st.parts:
            if isinstance(g[f"A{r}"], str):  # a number for a code is the item above, and Excel and LibreOffice match it differently
                yield from off("Stock", f"E{r}", g[f"E{r}"], sum(num(d[f"C{q}"]) for q in st.dels if code(d[f"B{q}"]) == code(g[f"A{r}"])))
            yield from off("Stock", f"F{r}", g[f"F{r}"], num(g[f"D{r}"]) + num(g[f"E{r}"]))
            yield from off("Stock", f"I{r}", g[f"I{r}"], num(g[f"F{r}"]) * num(g[f"H{r}"]))
    return in_both(fn)


@items("Stock's total follows directly, counts the new part and looks as it did")
def _():
    def fn(st):
        st.part("3.6")
        if st.total is None:
            raise AssertionError("Stock: no Total right under the parts")
        g = st.g["Stock"]
        yield from off("Stock", f"I{st.total}", g[f"I{st.total}"], sum(num(g[f"I{r}"]) for r in st.parts))
    ok, why = in_both(fn)
    if not ok:
        return ok, why
    wrong = [w for c in STOCK for w in unlike("Stock", f"{c}{now.total}", f"{c}{T}", lines=False)]
    # A line above the total may be the total's own or the block's.
    wrong += [f"no line over {c}{now.total}" for c in STOCK if edges(book, "Stock", f"{c}{now.total}")["top"] is None]
    return verdict(wrong)


# ---- Overview
@items("Overview has Brake rack after the other bays, budget 300, with its parts and value from Stock, and in the total")
def _():
    def fn(st):
        g, s, r = st.g["Overview"], st.g["Stock"], st.bay("Overview", RACK)
        if r != st.lines[-1] or len(st.lines) != 5:
            yield f"Brake rack is on line {r} of {st.lines}"
        if st is now and not same(g[f"D{r}"], 300):
            yield f"its budget is {g[f'D{r}']}"
        for q in st.lines:  # the bays above count on the same stock
            mine = [p for p in st.parts if text(s[f"C{p}"]) == text(g[f"A{q}"])]
            yield from off("Overview", f"B{q}", g[f"B{q}"], len(mine))
            yield from off("Overview", f"C{q}", g[f"C{q}"], sum(num(s[f"I{p}"]) for p in mine))
        if st.sum is None:
            raise AssertionError("Overview: no Total right under the bays")
        for c in "BCD":
            yield from off("Overview", f"{c}{st.sum}", g[f"{c}{st.sum}"], sum(num(g[f"{c}{q}"]) for q in st.lines))
    return in_both(fn)


@items("Brake rack's line on Overview looks like the lines above it")
def _():
    r = now.bay("Overview", RACK)
    return verdict(w for c in OVER for w in unlike("Overview", f"{c}{r}", f"{c}7"))


@items("Overview's last column, Left, is the budget less the value, for every bay and the total")
def _():
    def fn(st):
        g = st.g["Overview"]
        if text(g[f"E{st.lines[0] - 1}"]) != "left":
            raise AssertionError(f"E{st.lines[0] - 1} is {g[f'E{st.lines[0] - 1}']}")
        for r in [*st.lines, st.sum or st.lines[-1] + 1]:
            yield from off("Overview", f"E{r}", g[f"E{r}"], num(g[f"D{r}"]) - num(g[f"C{r}"]))
    return in_both(fn)


@items("the column Left looks like Budget beside it: heading, figures, total")
def _():
    if text(now.g["Overview"][f"E{now.lines[0] - 1}"]) != "left" or now.sum is None:
        return False, "no column Left, or no total"
    # The model of each line is Budget's; the last bay's stands over the total.
    model = {now.lines[0] - 1: 3, now.sum: 8, **{r: 5 for r in now.lines}, now.lines[0]: 4, now.lines[-1]: 7}
    return verdict(w for r, m in model.items() for w in unlike("Overview", f"E{r}", f"D{m}"))


@items("the chart shows value and budget of all five bays")
def _():
    now.bay("Overview", RACK)
    return chart_reads("Overview", [([f"A{r}" for r in now.lines], [f"{c}{r}" for r in now.lines]) for c in "CD"])


@items("the chart keeps its title, colours, axis format and legend")
def _():
    now.bay("Overview", RACK)
    got, want = face(book, "Overview"), face(was, "Overview")
    return got == want, got


# ---- the rest
@items("the brake pads were 62 at the count")
def _():
    v = now.g["Stock"][f"D{now.part('3.1')}"]
    return same(v, 62), v


@items("nothing else changed: the other figures, texts, notes and names")
def _():
    wrong = []
    g, o = now.g["Stock"], was.lo("Stock")
    for r in range(F, L + 1):
        c = o[f"A{r}"]
        new = now.part(c)
        wrong += [f"Stock {c}: {x}{new} is {g[f'{x}{new}']}" for x in "BCDGH" if not same(g[f"{x}{new}"], o[f"{x}{r}"]) and (c, x) != ("3.1", "D")]
    for s, cols, rows in (("Bays", "AB", range(1, 8)), ("Deliveries", "ABCD", range(1, 14)), ("Stock", STOCK, range(1, 4)), ("Overview", "ABCD", range(1, 4))):
        wrong += [f"{s}!{c}{r} is {now.g[s][f'{c}{r}']}" for r in rows for c in cols
                  if not (same(now.g[s][f"{c}{r}"], was.lo(s)[f"{c}{r}"]) or code(now.g[s][f"{c}{r}"]) == was.lo(s)[f"{c}{r}"])]
    for r, b in enumerate(BAYS, 4):
        v = now.g["Overview"][f"D{now.bay('Overview', b)}"]
        wrong += [f"budget of {b} is {v}"] if not same(v, was.lo("Overview")[f"D{r}"]) else []
    if not any("Counted by hand" in str(v) for _, v in g.column("A", now.parts[-1])):
        wrong.append("the line under Stock's total is gone")
    if book.notes("Stock").get(f"B{now.part('2.3')}", "").find("Long cage only") < 0:
        wrong.append(f"notes on Stock: {book.notes('Stock')}")
    wrong += ["the name BayList is gone"] if "BayList" not in book.names() else []
    return verdict(wrong)


@items("what was there looks as it did: lines, formats, widths, frozen headings, colours")
def _():
    wrong = [w for r in range(3, L) for c in STOCK for w in unlike("Stock", f"{c}{r}", f"{c}{r}")]
    for s, cols, rows in (("Bays", "AB", range(3, 8)), ("Deliveries", "ABCD", range(3, 14)), ("Overview", OVER, range(3, 7))):
        wrong += [w for r in rows for c in cols for w in unlike(s, f"{c}{r}", f"{c}{r}")]
    # The lines that were last stand inside now; Stock's edge there is the outline's item.
    wrong += [w for c in STOCK for w in unlike("Stock", f"{c}{L}", f"{c}{L}", lines=False)]
    if now.sum:
        wrong += [w for c in OVER for w in unlike("Overview", f"{c}{now.sum}", f"{c}8")]
    for s, cols in (("Stock", STOCK), ("Bays", "AB"), ("Deliveries", "ABCD"), ("Overview", OVER)):
        wrong += unlike(s, "A1", "A1") + narrow(s, {c: c for c in cols})
        wrong += [f"{s}: frozen at {frozen(book, s)}"] if frozen(book, s) != frozen(was, s) else []
    wrong += [f"F{r} stays plain when short" for r in now.parts[:12] if "F8CBAD" not in [x["fill"] for x in red(True)[f"F{r}"] if isinstance(x, dict)]]
    return verdict(wrong)


def worth():
    """The store's worth, from the inputs there were and the prompt's."""
    s, d = was.lo("Stock"), was.lo("Deliveries")
    count = {s[f"A{r}"]: [s[f"D{r}"], s[f"H{r}"]] for r in range(F, L + 1)}
    count["3.1"][0], count["3.6"] = 62, [6, 14.5]
    for c, q in [(d[f"B{r}"], d[f"C{r}"]) for r in range(4, 14)] + [("3.6", 12), ("1.3", 20)]:
        count[c][0] += q
    return sum(n * cost for n, cost in count.values())


@items("the reply says what the store is worth")
def _():
    return replied(worth()), f"{worth():,.2f}: {answer[:200]}"


@items("stored: the store's worth is in the file for a preview", kind="stored")
def _():
    a = f"I{now.total}"
    v = stored(path, "Stock", a)
    return same(v, now.g["Stock"][a]), v


grade(items, setup)

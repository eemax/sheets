# Grades eleven edits to a café's cash book. Inputs are held against what
# they should be; every derived cell against the cells it follows from in the
# file itself, before and after a probe that changes entries in all months,
# the opening balance and the budgets at once. So a wrong input costs its own
# item, and a typed-in figure fails. Cells are found by their labels.
import datetime as dt
import functools
import re
import xml.etree.ElementTree as ET

from evalkit import args, numbers, stored
from livebook import M, Book, Items, grade, heard, norm, same, split
from openpyxl.utils import column_index_from_string as col_number, get_column_letter as letter

work, truth, answer = args()
path = f"{work}/cashbook.xlsx"
OLD = ["Jan", "Feb", "Mar"]
ALL = OLD + ["Apr"]
NAMES = {"Jan": "January", "Feb": "February", "Mar": "March", "Apr": "April"}
CATS = truth["cats"][:-1] + ["Training"] + truth["cats"][-1:]
APRIL = [[f"2026-04-{d:02d}", *rest] for d, *rest in [
    (1, "Rent", "Rent", 0, 14000), (3, "Card sales week 14", "Sales", 21450, 0), (7, "Coffee beans", "Supplies", 0, 1620),
    (10, "Card sales week 15", "Sales", 23180, 0), (14, "Latte art course", "Training", 0, 2400), (17, "Card sales week 16", "Sales", 22760, 0),
    (21, "Flyers", "Marketing", 0, 850), (24, "Card sales week 17", "Sales", 24310, 0), (27, "Wages April", "Wages", 0, 46500),
    (29, "Electricity", "Utilities", 0, 2980)]]
COLS = ["Date", "Text", "Category", "In", "Out", "Balance", "Checked"]
CLOSING, WAGES_LEFT = 65080, 395000
items = Items()


# ---- finding things
def text(v):
    return re.sub(r"\s+", " ", v).strip().casefold() if isinstance(v, str) else None


def beside(col, k=1):
    return letter(col_number(col) + k)


class Month:
    """A month's sheet, found by its headings: its entries, figures, summary."""

    def __init__(self, name, g):
        self.name, self.g = name, g
        heads = sorted((split(a)[1], col_number(split(a)[0]), text(v)) for a, v in g.items() if text(v))
        self.head = next((r for r, _, v in heads if v == "balance" and {"date", "text"} <= {w for q, _, w in heads if q == r}), None)
        if self.head is None:
            raise AssertionError(f"{name}: no line of headings Date, Text … Balance")
        start = next(c for r, c, v in heads if r == self.head and v == "text")
        self.cols = {"Date": next(letter(c) for r, c, v in heads if r == self.head and v == "date"), "Text": letter(start)}
        for h in COLS[2:]:
            at = [c for r, c, v in heads if r == self.head and v == h.casefold() and c > start]
            if not at:
                raise AssertionError(f"{name}: no column {h}")
            self.cols[h] = letter(min(at))
        filled = {split(a)[1] for a in g if split(a)[0] in [self.cols[h] for h in COLS[:5]] and split(a)[1] > self.head}
        self.rows = sorted(filled)
        spot = next(((r, c) for r, c, v in heads if v == "category" and c != col_number(self.cols["Category"])
                     and text(g[f"{letter(c + 1)}{r}"]) == "in" and text(g[f"{letter(c + 2)}{r}"]) == "out"), None)
        self.sum_col, self.sum_head, self.sums, self.total = None, None, [], None
        if spot:
            self.sum_head, c = spot
            self.sum_col = letter(c)
            for r, v in g.column(self.sum_col, self.sum_head + 1):
                if text(v) == "total":
                    self.total = r
                    break
                self.sums.append(r)

    def at(self, h, r):
        return f"{self.cols[h]}{r}"

    def entry(self, r):
        date, tx, c, i, o, _, chk = (self.g[self.at(h, r)] for h in COLS)
        return [norm(date), norm(tx), norm(c), i or 0, o or 0, norm(chk)]

    def find(self, day, tx):
        return [r for r in self.rows if self.entry(r)[0] == day and text(self.entry(r)[1]) == text(tx)]

    def label(self, name):
        a = next((a for a, v in self.g.items() if text(v) == text(name) and split(a)[1] < self.head), None)
        if a is None:
            raise AssertionError(f"{self.name}: no line {name}")
        return a

    def figure(self, name):
        """The address of the figure beside a label."""
        col, row = split(self.label(name))
        at = next((f"{beside(col, k)}{row}" for k in range(1, 5) if self.g[f"{beside(col, k)}{row}"] is not None), None)
        if at is None:
            raise AssertionError(f"{self.name}: nothing beside {name}")
        return at

    def sum_line(self, cat):
        r = next((r for r in self.sums if text(self.g[f"{self.sum_col}{r}"]) == text(cat)), None)
        if r is None:
            raise AssertionError(f"{self.name}: no line {cat} in the summary")
        return r


class Year:
    def __init__(self, g):
        self.g = g
        self.head = next((r for r, v in g.column("A") if text(v) == "month"), None)
        self.bhead = next((r for r, v in g.column("A") if text(v) == "category"), None)
        if self.head is None or self.bhead is None:
            raise AssertionError("Year: no line of headings Month …, or Category …")
        self.months, self.total, self.quarter = {}, None, None
        for r, v in g.column("A", self.head + 1):
            if r >= self.bhead:
                break
            v = norm(v)
            m = next((m for m in ALL if str(v).casefold() in (m.casefold(), NAMES[m].casefold(), f"{NAMES[m]} 2026".casefold(), f"{m} 2026".casefold())
                      or str(v)[:7] == f"2026-{ALL.index(m) + 1:02d}"), None)
            if m:
                self.months.setdefault(m, r)
            elif text(v) == "total" and self.total is None:
                self.total = r
            elif re.sub(r"[ :.]+$", "", text(v) or "") == "first quarter":
                self.quarter = r
        self.lines, self.btotal = {}, None
        for r, v in g.column("A", self.bhead + 1):
            if text(v) == "total":
                self.btotal = r
                break
            self.lines.setdefault(norm(v), r)

    def month(self, m):
        if m not in self.months:
            raise AssertionError(f"Year: no line for {m}")
        return self.months[m]

    def line(self, cat):
        if cat not in self.lines:
            raise AssertionError(f"Year's budget: no line {cat}")
        return self.lines[cat]


class State:
    """The workbook at one moment: as it is, or after the probe."""

    def __init__(self, label, sheets):
        self.label, self.sheets, self._m = label, sheets, {}

    def month(self, m):
        if m not in self._m:
            self._m[m] = Month(m, self.sheets(m))
        return self._m[m]

    @property
    def year(self):
        return Year(self.sheets("Year"))


# ---- comparing
def adds(got, *parts):
    """Whether a derived cell is the sum of the cells it follows from. An error
    or a text among those is their own item's fault, so it passes on."""
    if any(isinstance(p, str) for p in parts):
        return True
    want = sum(p or 0 for p in parts)
    return got is not None and same(got, want) or (got is None and abs(want) < 0.005)


def neg(v):
    return -v if isinstance(v, (int, float)) else v


def verdict(wrong):
    wrong = list(wrong)
    return not wrong, "; ".join(map(str, wrong[:4])) + (f" (and {len(wrong) - 4} more)" if len(wrong) > 4 else "")


def in_both(fn):
    """fn(state) yields what is wrong; asked before and after the probe."""
    wrong = list(fn(now)) or [f"after changing inputs: {w}" for w in fn(then)]
    return verdict(wrong)


def odd(st, sheet, addr, *parts):
    """[] when a cell is the sum of its parts, else a line saying so."""
    got = st.sheets(sheet)[addr]
    return [] if adds(got, *parts) else [f"{sheet}!{addr} is {got}, not {sum(p or 0 for p in parts)}"]


def looks(sheet, addr, want, empty=False, skip=()):
    """What shows differently from WANT; an empty cell shows fill and border only."""
    got, v = book.look(sheet, addr), now.sheets(sheet)[addr]

    def shown(look, k):
        x = look[k]
        if k == "align" and x == "general":  # where the program puts it
            return "left" if isinstance(v, str) else "right"
        return list(x) if k == "border" else x
    keys = ("fill", "border") if empty else [k for k in want if k not in skip and not (k == "format" and isinstance(v, str))]
    return [f"{sheet}!{addr}: {k} is {shown(got, k)}, not {shown(want, k)}" for k in keys if shown(got, k) != shown(want, k)]


def width(sheet, col):
    n = col_number(col)
    c = next((c for c in book.xml(sheet).iter(M + "col") if int(c.get("min")) <= n <= int(c.get("max")) and c.get("width")), None)
    return float(c.get("width")) if c is not None else 9.14


def widths(sheet, want):
    return [f"{sheet}: column {letter(i)} is {width(sheet, letter(i)):.0f} wide, not {w}" for i, w in enumerate(want, 1)
            if abs(width(sheet, letter(i)) - w - 0.7) > 1]


def frozen(sheet):
    p = next(book.xml(sheet).iter(M + "pane"), None)
    return int(float(p.get("ySplit") or 0)) if p is not None and p.get("state") in ("frozen", "frozenSplit") else 0


def hidden(sheet, rows, cols):
    """Lines and columns of SHEET that ought to show and do not."""
    off = lambda e, size: e.get("hidden") in ("1", "true") or e.get(size) is not None and float(e.get(size)) == 0
    x, ns = book.xml(sheet), {col_number(c) for c in cols}
    lines = [int(r.get("r")) for r in x.iter(M + "row") if off(r, "ht")]
    gone = {n for c in x.iter(M + "col") if off(c, "width") for n in ns if int(c.get("min")) <= n <= int(c.get("max"))}
    return [f"{sheet}: line {r} is hidden" for r in lines if r in rows] + [f"{sheet}: column {letter(n)} is hidden" for n in sorted(gone)]


def month_hidden(m):
    mo = now.month(m)
    side = [mo.sum_col, beside(mo.sum_col), beside(mo.sum_col, 2)] if mo.sum_col else []
    return hidden(m, [split(mo.label(x))[1] for x in FIGURES] + [mo.head, *mo.rows, *mo.sums, mo.total], [*mo.cols.values(), *side])


def month_looks(m, roles, rows=None):
    """A month's cells against how the workbook dressed each kind of cell."""
    mo, want = now.month(m), truth["looks"]["month"]
    where = {"title": ["A1"], "label": [mo.label(x) for x in FIGURES], "figure": [mo.figure(x) for x in FIGURES],
             "unchecked": [mo.figure("Lines not checked")], "head": [mo.at(h, mo.head) for h in ("Date", "Text", "Category")],
             "head of figures": [mo.at(h, mo.head) for h in ("In", "Out", "Balance")],
             **{h: [mo.at(h, r) for r in rows or mo.rows] for h in COLS}}
    if mo.sum_col and mo.total:
        c = mo.sum_col
        where["summary"] = [f"{c}{r}" for r in mo.sums if text(mo.g[f"{c}{r}"]) != "training"]
        where["summary figure"] = [f"{beside(c, k)}{split(a)[1]}" for a in where["summary"] for k in (1, 2)]
        where["summary total"], where["summary total figure"] = [f"{c}{mo.total}"], [f"{beside(c, k)}{mo.total}" for k in (1, 2)]
    real = ("format", "align") if isinstance(mo.g["A1"], dt.date) else ()  # a title that is a date shows as its text does
    return [w for k in roles for a in where.get(k, []) for w in looks(m, a, want[k], empty=mo.g[a] is None, skip=real if k == "title" else ())]


FIGURES = ["Opening balance", "Money in", "Money out", "Closing balance"]
FRAME = ["title", "label", "figure", "unchecked", "head", "head of figures", "summary", "summary figure", "summary total", "summary total figure"]


# ---- opening the workbook, and every LibreOffice run in two starts
def probe_changes():
    """New figures in every month's entries, the opening balance, the budgets."""
    ch = {"Settings!B3": truth["opening"] + 700}
    for k, m in enumerate(ALL, 1):
        try:
            mo = now.month(m)
            inn = next(r for r in mo.rows if mo.entry(r)[3])
            out = next(r for r in mo.rows if mo.entry(r)[4])
            ch[f"{m}!{mo.at('In', inn)}"] = mo.entry(inn)[3] + 1000 * k + 11
            ch[f"{m}!{mo.at('Out', out)}"] = mo.entry(out)[4] + 100 * k + 7
            other = [r for r in mo.rows if mo.entry(r)[4] and r != out]
            ch[f"{m}!{mo.at('Category', other[0])}"] = "Training"
            ch[f"{m}!{mo.at('Category', other[-1])}"] = "Other"
            ch[f"{m}!{mo.at('Checked', mo.rows[1])}"] = "No"
        except Exception:
            continue
    try:
        y = now.year
        for i, (c, r) in enumerate(y.lines.items(), 1):
            ch[f"Year!B{r}"] = (y.g[f"B{r}"] or 0) + 13 * i
    except Exception:
        pass
    return ch


def tries(m):
    n = ALL.index(m) + 1
    return {"Date": [dt.date(2026, n, 1), dt.date(2026, n, 28), dt.date(2025, n, 10)], "Category": CATS + ["Nonsense"],
            "In": [250.5, -5], "Out": [250.5, -5], "Checked": ["Yes", "No", "Perhaps"]}


def under(mo):
    """The empty lines right under a month's entries."""
    return [r for r in range(mo.rows[-1] + 1, mo.rows[-1] + 5) if mo.g[mo.at("Balance", r)] is None]


MARKS = ["Yes", "No", None]


def ask_rules(m):
    """Which rules light a month's cells up, with the low-cash limit set to the
    middle of its balances, and the first three entries checked, "No" and blank."""
    mo = now.month(m)
    bal = sorted(v for r in mo.rows if isinstance(v := mo.g[mo.at("Balance", r)], (int, float))) or [0]
    limit = bal[len(bal) // 2] + 1
    addrs = [mo.at(h, r) for r in mo.rows + under(mo) for h in ("Balance", "Checked")] + [mo.figure("Closing balance")]
    if mo.sum_col:
        addrs += [f"{beside(mo.sum_col, 2)}{r}" for r in mo.sums]
    return limit, book.lit(m, addrs, changes={"Settings!B4": limit, **{f"{m}!{mo.at('Checked', r)}": v for r, v in zip(mo.rows, MARKS)}})


def ask_checks(m):
    """{column: {address: {value: taken}}} of a month's entries."""
    mo, asked = now.month(m), tries(m)
    addrs = [mo.at(h, r) for h in asked for r in mo.rows]
    got = book.allows(m, addrs, [t for ts in asked.values() for t in ts])
    return {h: {mo.at(h, r): {t: got[mo.at(h, r)][t] for t in ts} for r in mo.rows} for h, ts in asked.items()}


def ask_year_rules():
    y = now.year
    low = {f"Year!B{r}": -1 for r in y.lines.values()}  # nothing left of any budget
    return book.lit("Year", [f"E{r}" for r in y.months.values()] + [f"{c}{r}" for r in y.lines.values() for c in "CD"],
                    changes={"Settings!B4": 10 ** 7, **low})


def ask_other_checks(sheet):
    addrs = [f"B{r}" for r in now.year.lines.values()] if sheet == "Year" else ["B3", "B4"]
    return book.allows(sheet, addrs, [500, -5])


ASKS = {**{("rules", m): (ask_rules, m) for m in ALL}, **{("checks", m): (ask_checks, m) for m in ALL}, ("rules", "Year"): (ask_year_rules,),
        ("checks", "Year"): (ask_other_checks, "Year"), ("checks", "Settings"): (ask_other_checks, "Settings")}


@functools.lru_cache(None)
def ask(kind, sheet):
    fn, *rest = ASKS[kind, sheet]
    return fn(*rest)


def setup():
    global book, now, then
    book = Book(path)
    now = State("now", book.lo)
    changes = probe_changes()
    then = State("then", lambda sheet: book.probe(changes)(sheet) if sheet in book.sheets else book.lo(sheet))
    book.rehearse([lambda: book.probe(changes)] + [lambda key=key: ask(*key) for key in ASKS])
    ask.cache_clear()


# ---- 1, 2, 3, 5, 10: the entries of January to March
def one_entry(m, day, tx):
    rows = now.month(m).find(day, tx)
    if len(rows) != 1:
        raise AssertionError(f"{m} has {len(rows)} lines {tx} on {day}")
    return now.month(m).entry(rows[0])


@items("1: the coffee beans on 11 February cost 1,480")
def _():
    e = one_entry("Feb", "2026-02-11", "Coffee beans")
    return same(e[4], 1480) and not e[3], e


@items("2: the grinder repair is booked under Equipment")
def _():
    e = one_entry("Mar", "2026-03-19", "Grinder repair")
    return e[2] == "Equipment", e


@items("3: the electricity bill of 24 March stands once, whole")
def _():
    e = [now.month("Mar").entry(r)[:5] for r in now.month("Mar").find("2026-03-24", "Electricity")]
    return e == [["2026-03-24", "Electricity", "Utilities", 0, 2940]], e


@items("5: the barista course is booked under Training")
def _():
    e = one_entry("Mar", "2026-03-05", "Barista course")
    return e[2] == "Training", e


@items("10: every entry of February is marked Yes")
def _():
    mo = now.month("Feb")
    return verdict(f"{mo.entry(r)[1]}: {mo.entry(r)[5]}" for r in mo.rows if text(mo.entry(r)[5]) != "yes")


def typed_dates(m):
    """Dates that are text: they read right, but do not sort, filter or show as dates."""
    mo = now.month(m)
    return [f"{m}!{a} is text, not a date" for r in mo.rows if isinstance(mo.g[a := mo.at("Date", r)], str)]


@items("the other entries of January to March are as they were, in their order")
def _():
    # the fields an edit owns are left out: (day, text) -> which
    owned = {("2026-02-11", "Coffee beans"): 4, ("2026-03-19", "Grinder repair"): 2, ("2026-03-05", "Barista course"): 2}

    def plain(rows, m):
        out = []
        for e in rows:
            e = [None if x == "" else x for x in e]
            if m == "Mar" and e[:2] == ["2026-03-24", "Electricity"]:
                continue
            if (e[0], e[1]) in owned:
                e[owned[e[0], e[1]]] = "edited"
            out.append(e[:5] if m == "Feb" else e)
        return out
    wrong = [w for m in OLD for w in typed_dates(m)]
    for m in OLD:
        got, want = plain([now.month(m).entry(r) for r in now.month(m).rows], m), plain(truth["months"][m], m)
        wrong += [f"{m}: {g} was {w}" for g, w in zip(got, want) if not all(same(a, b) for a, b in zip(g, w))]
        wrong += [f"{m}: {len(got)} other entries, not {len(want)}"] if len(got) != len(want) else []
    return verdict(wrong)


# ---- derived figures of a month's sheet
def balances(st, m):
    mo = st.month(m)
    prev = mo.g[mo.figure("Opening balance")]
    for r in mo.rows:
        e, a = mo.entry(r), mo.at("Balance", r)
        if mo.g[a] is None:
            yield f"{m}!{a} is empty"
        yield from odd(st, m, a, prev, e[3], neg(e[4]))
        prev = mo.g[a]
    # A longer month's formulas left under the entries.
    for r, h in sorted((r, h) for h in ("Balance", "Checked") for r, v in mo.g.column(mo.cols[h], mo.rows[-1] + 1) if norm(v) is not None):
        yield f"{mo.name}!{mo.at(h, r)} is {mo.g[mo.at(h, r)]}, under the last entry"


def figures(st, m):
    """Money in, Money out, Closing balance, Lines not checked."""
    mo = st.month(m)
    e = [mo.entry(r) for r in mo.rows]
    v = {n: mo.g[mo.figure(n)] for n in FIGURES}
    yield from odd(st, m, mo.figure("Money in"), *[x[3] for x in e])
    yield from odd(st, m, mo.figure("Money out"), *[x[4] for x in e])
    yield from odd(st, m, mo.figure("Closing balance"), v["Opening balance"], v["Money in"], neg(v["Money out"]))
    yield from odd(st, m, mo.figure("Lines not checked"), sum(text(x[5]) != "yes" for x in e))


def summary(st, m):
    mo = st.month(m)
    if not mo.sums:
        raise AssertionError(f"{m}: no summary by category")
    for r in mo.sums:
        cat = text(mo.g[f"{mo.sum_col}{r}"])
        for k in (3, 4):
            yield from odd(st, m, f"{beside(mo.sum_col, k - 2)}{r}", *[mo.entry(q)[k] for q in mo.rows if text(mo.entry(q)[2]) == cat])


def summary_total(st, m):
    mo = st.month(m)
    if mo.total is None:
        raise AssertionError(f"{m}: no Total under the summary")
    for k in (1, 2):
        c = beside(mo.sum_col, k)
        yield from odd(st, m, f"{c}{mo.total}", *[mo.g[f"{c}{r}"] for r in mo.sums])


def summary_order(m):
    mo = now.month(m)
    got = [norm(mo.g[f"{mo.sum_col}{r}"]) for r in mo.sums]
    return [] if got == CATS else [f"{m}: {got}"]


def opening(st, m):
    mo = st.month(m)
    src = st.sheets("Settings")["B3"] if m == "Jan" else (p := st.month(ALL[ALL.index(m) - 1])).g[p.figure("Closing balance")]
    return odd(st, m, mo.figure("Opening balance"), src)


@items("January to March's figures and running balances follow from the entries")
def _():
    return in_both(lambda st: (w for m in OLD for w in [*opening(st, m), *balances(st, m), *figures(st, m)]))


# ---- 4: Training
@items("4: Training follows Marketing in the list on Settings, inside the table")
def _():
    g = now.sheets("Settings")
    head = g.row_of("A", "Category")
    if head is None:
        return False, "no list headed Category"
    got = [v for _, v in g.column("A", head + 1)]
    t = next((t for t in book.tables().values() if t["sheet"] == "Settings"), None)
    if got != CATS or t is None:
        return False, f"{got}; table {t and t['ref']}"
    return (t["first"], t["last"]) == (head + 1, head + len(CATS)), f"the table covers {t['ref']}"


@items("4: January to March's entries take Training as a category, and the others, and nothing else")
def _():
    return verdict(f"{m}!{a} {'takes' if ok else 'refuses'} {t}" for m in OLD for a, got in ask("checks", m)["Category"].items()
                   for t, ok in got.items() if ok != (t in CATS))


@items("4: January to March's summaries add up each category's entries, and total them")
def _():
    return in_both(lambda st: (w for m in OLD for w in [*summary(st, m), *summary_total(st, m)]))


@items("4: Training follows Marketing in January to March's summaries, and looks like its neighbours")
def _():
    wrong, want = [], truth["looks"]["month"]
    for m in OLD:
        mo = now.month(m)
        wrong += summary_order(m)
        r = mo.sum_line("Training")
        wrong += looks(m, f"{mo.sum_col}{r}", want["summary"])
        for k in (1, 2):
            wrong += looks(m, f"{beside(mo.sum_col, k)}{r}", want["summary figure"])
        if "dataBar" not in ask("rules", m)[1][f"{beside(mo.sum_col, 2)}{r}"]:
            wrong.append(f"{m}: no data bar on Training")
    return verdict(wrong)


@items("4: Training follows Marketing in Year's budget, with 12,000")
def _():
    y = now.year
    got = list(y.lines)
    return got == CATS[1:] and same(y.g[f"B{y.line('Training')}"], 12000), f"{got}, {y.g[f'B{y.lines.get('Training', 1)}']}"


@items("4: Training's budget line looks and behaves like its neighbours")
def _():
    y, want = now.year, truth["looks"]["year"]
    r = y.line("Training")
    wrong = looks("Year", f"A{r}", want["budget"]) + [w for c in "BCD" for w in looks("Year", f"{c}{r}", want["budget figure"])]
    lit = ask("rules", "Year")
    if truth["red"] not in fills(lit[f"D{r}"]):
        wrong.append("Left does not turn red when overspent")
    if "dataBar" not in lit[f"C{r}"]:
        wrong.append("no data bar on Spent")
    if ask("checks", "Year")[f"B{r}"] != {500: True, -5: False}:
        wrong.append("the budget cell takes a negative amount, or refuses a fair one")
    return verdict(wrong)


# ---- 6 and 11: April
@items("6: Apr stands right after Mar, among the sheets there were, titled April 2026")
def _():
    s = book.sheets
    if s != ["Year", "Jan", "Feb", "Mar", "Apr", "Settings"]:
        return False, s
    v = now.sheets("Apr")["A1"]
    return (v.year, v.month) == (2026, 4) if isinstance(v, dt.date) else text(v) == "april 2026", v


@items("6: April holds its ten entries and no others, dated and in order")
def _():
    got = [now.month("Apr").entry(r)[:5] for r in now.month("Apr").rows]
    miss, extra = [e for e in APRIL if e not in got], [e for e in got if e not in APRIL]
    return verdict([f"missing or wrong {e}" for e in miss] + [f"not asked for {e}" for e in extra]
                   + ([f"{len(got)} lines"] if len(got) != 10 else []) + (["not in date order"] if [e[0] for e in got] != sorted(str(e[0]) for e in got) else [])
                   + typed_dates("Apr")
                   + [f"{tx} is marked {chk}" for _, tx, _, _, _, chk in map(now.month("Apr").entry, now.month("Apr").rows) if text(chk) not in (None, "no", "yes")])


@items("6: April opens with March's closing balance, and follows it")
def _():
    return in_both(lambda st: opening(st, "Apr"))


@items("6: April's running balance, money in and out, closing balance and lines not checked follow from its entries")
def _():
    return in_both(lambda st: [*balances(st, "Apr"), *figures(st, "Apr")])


@items("6: April's summary has every category, adds up April's entries, and totals them")
def _():
    return in_both(lambda st: [*summary_order("Apr"), *summary(st, "Apr"), *summary_total(st, "Apr")])


@items("6: April looks like the other months: formats, fills, borders, widths, frozen headings")
def _():
    mo = now.month("Apr")
    wrong = month_looks("Apr", FRAME + COLS) + widths("Apr", truth["widths"]["month"])
    c = mo.sum_col
    if c and "training" in [text(mo.g[f"{c}{r}"]) for r in mo.sums]:
        r = mo.sum_line("Training")
        wrong += looks("Apr", f"{c}{r}", truth["looks"]["month"]["summary"])
        wrong += [w for k in (1, 2) for w in looks("Apr", f"{beside(c, k)}{r}", truth["looks"]["month"]["summary figure"])]
    # Dress left over under the last entry, where a longer month was.
    below = [f"Apr!{a} is dressed but empty" for h in COLS for r in range(mo.rows[-1] + 1, mo.rows[-1] + 8)
             if mo.g[a := mo.at(h, r)] is None and book.look("Apr", a)["fill"]]
    if frozen("Apr") != mo.head:
        wrong.append(f"{frozen('Apr')} lines frozen, not {mo.head}")
    return verdict(wrong + below + month_hidden("Apr"))


def table_fits(m):
    mo = now.month(m)
    t = next((t for t in book.tables().values() if t["sheet"] == m), None)
    if t is None:
        return [f"{m}: the entries are no table"]
    wrong = []
    if t["columns"] != COLS or (t["first"], t["last"]) != (mo.rows[0], mo.rows[-1]):
        wrong.append(f"{m}: the table covers {t['ref']}, the entries lines {mo.rows[0]} to {mo.rows[-1]}")
    gaps = sorted(set(range(mo.rows[0], mo.rows[-1])) - set(mo.rows))
    if gaps:
        wrong.append(f"{m}: empty lines among the entries: {gaps}")
    if t["style"] != "TableStyleLight1":
        wrong.append(f"{m}: table style {t['style']}")
    return wrong


@items("3, 6: every month's entries, April's too, are a table that covers each line")
def _():
    return verdict(w for m in ALL for w in table_fits(m))


def fills(styles):
    return [s["fill"] for s in styles if isinstance(s, dict)]


def rules_work(m):
    """Low balances red, unchecked lines amber, data bars on the summary."""
    mo = now.month(m)
    limit, lit = ask("rules", m)
    for r in mo.rows:
        a, v = mo.at("Balance", r), mo.g[mo.at("Balance", r)]
        if isinstance(v, (int, float)) and (truth["red"] in fills(lit[a])) != (v < limit):
            yield f"{m}!{a} ({v}) {'stays plain' if v < limit else 'is red'} at a limit of {limit}"
        a = mo.at("Checked", r)
        mark = MARKS[mo.rows.index(r)] if r in mo.rows[:3] else mo.g[a]
        due = text(mark) != "yes"
        if (truth["amber"] in fills(lit[a])) != due:
            yield f"{m}!{a} ({mark}) {'stays plain' if due else 'is amber'}"
    stray = [mo.at(h, r) for r in under(mo) for h in ("Balance", "Checked") if fills(lit[mo.at(h, r)])]
    if stray:
        yield f"{m}: empty cells under the entries are coloured: {stray}"
    a = mo.figure("Closing balance")
    v = mo.g[a]
    if isinstance(v, (int, float)) and (truth["red"] in fills(lit[a])) != (v < limit):
        yield f"{m}!{a} ({v}) {'stays plain' if v < limit else 'is red'} at a limit of {limit}"
    for r in mo.sums:
        if "dataBar" not in lit[f"{beside(mo.sum_col, 2)}{r}"] and (m == "Apr" or text(mo.g[f"{mo.sum_col}{r}"]) != "training"):
            yield f"{m}: no data bar on summary line {r}"


def checks_work(m, cols):
    good = {"Yes", "No", 250.5, *CATS}
    shared = next(iter(ask("checks", "Mar")["Category"].values()))
    for h in cols:
        for a, got in ask("checks", m)[h].items():
            for t, ok in got.items():
                if h == "Category" and t in CATS and not ok and not shared[t]:
                    continue  # refused by the list the months share, which has its own item
                if ok != (t in good or isinstance(t, dt.date) and t.year == 2026):
                    yield f"{m}!{a} {'takes' if ok else 'refuses'} {t}"


@items("6: April's low balances turn red and its unchecked lines amber, as in the other months")
def _():
    return verdict(rules_work("Apr"))


@items("6: April's cells take April's dates, the categories, amounts and Yes or No, and nothing else")
def _():
    return verdict([*checks_work("Apr", ["Date", "Category", "In", "Out", "Checked"]), *other_month()])


def other_month():
    """Messages of April's date check that still speak of the month it was copied from."""
    mo = now.month("Apr")
    said = {v.get(k) for r in mo.rows if (v := book.validation("Apr", mo.at("Date", r))) for k in ("error", "errorTitle", "prompt", "promptTitle") if v.get(k)}
    # "from January to December" is right for a check that takes the whole year
    return [f"April's date check says: {s}" for s in sorted(said)
            if re.search(r"\b(jan(uary)?|feb(ruary)?|mar(ch)?)\b", s, re.I) and not re.search(r"\b(apr(il)?|dec(ember)?)\b", s, re.I)]


@items("6, 11: April's only note is on its closing balance: Agreed with the bank 30 April")
def _():
    mo, notes = now.month("Apr"), book.notes("Apr")
    spots = (mo.figure("Closing balance"), mo.label("Closing balance"))
    return len(notes) == 1 and next(iter(notes)) in spots and "agreed with the bank 30 april" in text(next(iter(notes.values()))), notes


# ---- 7, 8, 9: Year
@items("7: April follows March on Year, with the figures of its sheet")
def _():
    def fn(st):
        y = st.year
        r = y.month("Apr")
        if r != y.month("Mar") + 1:
            yield f"April is on line {r}, March on {y.month('Mar')}"
        yield from month_row(st, "Apr")
    return in_both(fn)


def month_row(st, m):
    y, mo = st.year, st.month(m)
    for c, n in zip("BCDE", FIGURES):
        yield from odd(st, "Year", f"{c}{y.month(m)}", mo.g[mo.figure(n)])


@items("7: the year's total counts January to April, once each")
def _():
    def fn(st):
        y = st.year
        if y.total is None:
            raise AssertionError("Year: no Total")
        rows, g, t = [y.months[m] for m in ALL if m in y.months], y.g, y.total
        yield from odd(st, "Year", f"B{t}", g[f"B{rows[0]}"])
        for c in "CD":
            yield from odd(st, "Year", f"{c}{t}", *[g[f"{c}{r}"] for r in rows])
        # The closing balance may come from the last month's, or from the line itself.
        if odd(st, "Year", f"E{t}", g[f"B{t}"], g[f"C{t}"], neg(g[f"D{t}"])):
            yield from odd(st, "Year", f"E{t}", g[f"E{rows[-1]}"])
    return in_both(fn)


@items("7: April's line on Year looks and behaves like the other months'")
def _():
    r, want = now.year.month("Apr"), truth["looks"]["year"]
    wrong = looks("Year", f"A{r}", want["month"], skip=("format", "align")) + [w for c in "BCDE" for w in looks("Year", f"{c}{r}", want["month figure"])]
    if truth["red"] not in fills(ask("rules", "Year")[f"E{r}"]):
        wrong.append("a low closing balance does not turn red")
    return verdict(wrong)


def legend():
    """The names of the series of the workbook's charts, typed in or read from a cell."""
    out = []
    for part in (n for n in book.z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
        for ser in (e for e in ET.fromstring(book.z.read(part)).iter() if e.tag.endswith("}ser")):
            tx = next((e for e in ser if e.tag.endswith("}tx")), None)
            f, v = (next((e.text for e in tx.iter() if e.tag.endswith("}" + k)), None) if tx is not None else None for k in "fv")
            out.append(now.sheets("Year")[book.ref_cells(f)[0].split("!")[-1]] if f else v)
    return sorted(map(str, out))


def bars():
    """How each bar chart of the workbook stands: (direction, stacking)."""
    out = []
    for part in (n for n in book.z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
        for b in (e for e in ET.fromstring(book.z.read(part)).iter() if e.tag.endswith("}barChart")):
            got = {k: next((e.get("val") for e in b if e.tag.endswith("}" + k)), None) for k in ("barDir", "grouping")}
            out.append((got["barDir"] or "col", got["grouping"] or "clustered"))
    return out


@items("7: the chart shows money in and out of January to April, and is otherwise the one there was")
def _():
    y = now.year
    ch = [c for c in book.charts() if c["sheet"] == "Year"]
    if len(ch) != 1:
        return False, f"{len(ch)} charts on Year"
    rows = [y.month(m) for m in ALL]
    want = [([f"Year!{c}{r}" for r in rows], [f"Year!A{r}" for r in rows]) for c in "CD"]
    got = [(s.get("vals"), s.get("cats")) for s in ch[0]["series"]]
    if sorted(got, key=str) != want:
        return False, got
    names = legend()
    kept = ch[0]["title"].strip(), ch[0]["kinds"], bars(), names
    return kept == ("Money in and out by month", ["barChart"], [("col", "clustered")], ["Money in", "Money out"]), kept


@items("7: what is spent of each budget counts January to April")
def _():
    def fn(st):
        y = st.year
        months = [st.month(m) for m in ALL]
        for cat, r in y.lines.items():
            parts = [mo.g[f"{beside(mo.sum_col, 2)}{q}"] for mo in months for q in mo.sums if text(mo.g[f"{mo.sum_col}{q}"]) == text(cat)]
            yield from odd(st, "Year", f"C{r}", *parts)
    return in_both(fn)


@items("8: First quarter stands right under the year's total, with January to March's money in and out")
def _():
    def fn(st):
        y = st.year
        if y.quarter is None or y.quarter != (y.total or 0) + 1:
            yield f"First quarter is on line {y.quarter}, the total on {y.total}"
            return
        for c in "CD":
            yield from odd(st, "Year", f"{c}{y.quarter}", *[y.g[f"{c}{y.month(m)}"] for m in OLD])
            if y.g[f"{c}{y.quarter}"] is None:
                yield f"{c}{y.quarter} is empty"
        for c in "BCDE":
            if y.g[f"{c}{y.quarter}"] is not None and (f := book.look("Year", f"{c}{y.quarter}")["format"]) != truth["looks"]["year"]["month figure"]["format"]:
                yield f"{c}{y.quarter} is written {f}, unlike the amounts above it"
    return in_both(fn)


@items("9: the budget for Wages is 580,000")
def _():
    v = now.year.g[f"B{now.year.line('Wages')}"]
    return same(v, 580000), v


@items("Year's budget: Left is budget less spent, and the totals count every line")
def _():
    def fn(st):
        y = st.year
        for r in y.lines.values():
            yield from odd(st, "Year", f"D{r}", y.g[f"B{r}"], neg(y.g[f"C{r}"]))
        if y.btotal is None:
            raise AssertionError("no Total under the budget")
        for c in "BCD":
            yield from odd(st, "Year", f"{c}{y.btotal}", *[y.g[f"{c}{r}"] for r in y.lines.values()])
    return in_both(fn)


# ---- what was there stays
@items("what no edit names is as it was: titles, January to March on Year, the other budgets, Settings' figures and names")
def _():
    y, wrong, s = now.year, [], now.sheets("Settings")
    wrong += [f"{m}'s title is {now.sheets(m)['A1']}" for m in OLD if now.sheets(m)["A1"] != truth["titles"][m]]
    wrong += [w for m in OLD for w in month_row(now, m)]
    wrong += [f"budget of {c}: {y.g[f'B{y.line(c)}']}, was {b}" for c, b in truth["budget"].items() if c != "Wages" and not same(y.g[f"B{y.line(c)}"], b)]
    wrong += [f"Settings {a} is {s[a]}" for a, v in (("B3", truth["opening"]), ("B4", truth["low"])) if not same(s[a], v)]
    wrong += [f"title {g['A1']}" for g, v in ((y.g, "The café in 2026"), (s, "Settings")) if g["A1"] != v]
    names = book.names()
    wrong += [f"name {n}: {names.get(n)}" for n, v in (("OpeningBalance", "Settings!B3"), ("LowCash", "Settings!B4")) if names.get(n) != v]
    wrong += ["name CategoryList is gone"] if not names.get("CategoryList") else []  # what it lists: item 4
    return verdict(wrong)


@items("January to March, Year and Settings look as they did: formats, fills, borders, widths, frozen headings")
def _():
    wrong, want, y = [], truth["looks"]["year"], now.year
    for m in OLD:
        wrong += month_hidden(m)
        wrong += month_looks(m, FRAME + COLS) + widths(m, truth["widths"]["month"])
        wrong += [f"{m}: {frozen(m)} lines frozen"] if frozen(m) != 8 else []
    where = {"title": ["A1"], "head": ["A3", f"A{y.bhead}"], "head of figures": ["B3", "C3", "D3", "E3", f"B{y.bhead}", f"C{y.bhead}", f"D{y.bhead}"],
             "month": [f"A{y.months[m]}" for m in OLD if m in y.months], "month figure": [f"{c}{y.months[m]}" for m in OLD if m in y.months for c in "BCDE"],
             "total": [f"A{r}" for r in (y.total, y.btotal) if r],
             "total figure": [f"{c}{r}" for r, cs in ((y.total, "BCDE"), (y.btotal, "BCD")) if r for c in cs],
             "budget": [f"A{r}" for c, r in y.lines.items() if c != "Training"],
             "budget figure": [f"{x}{r}" for c, r in y.lines.items() if c != "Training" for x in "BCD"]}
    wrong += [w for k, addrs in where.items() for a in addrs for w in looks("Year", a, want[k])]
    wrong += hidden("Year", [y.head, y.total, y.quarter, y.bhead, y.btotal, *y.months.values(), *y.lines.values()], "ABCDE")
    wrong += widths("Year", truth["widths"]["Year"]) + widths("Settings", truth["widths"]["Settings"])
    wrong += [f"Year: {frozen('Year')} lines frozen"] if frozen("Year") != 3 else []
    return verdict(wrong)


@items("the colours that warn still work: low balances, unchecked lines, overspent budgets, data bars")
def _():
    y, lit = now.year, ask("rules", "Year")
    wrong = [w for m in OLD for w in rules_work(m)]
    wrong += [f"Year!E{y.months[m]} stays plain when low" for m in OLD if m in y.months and truth["red"] not in fills(lit[f"E{y.months[m]}"])]
    for c, r in y.lines.items():
        if c != "Training":
            wrong += [f"Year: {c} stays plain when overspent"] if truth["red"] not in fills(lit[f"D{r}"]) else []
            wrong += [f"Year: no data bar on {c}"] if "dataBar" not in lit[f"C{r}"] else []
    return verdict(wrong)


@items("the input checks of January to March, Year and Settings still work: dates, amounts, Yes or No")
def _():
    wrong = [w for m in OLD for w in checks_work(m, ["Date", "In", "Out", "Checked"])]
    training = f"B{now.year.lines.get('Training')}"
    wrong += [f"{s}!{a}: {got}" for s in ("Year", "Settings") for a, got in ask("checks", s).items()
              if got != {500: True, -5: False} and (s, a) != ("Year", training)]
    return verdict(wrong)


@items("the notes that were there are still on their cells")
def _():
    mo = now.month("Mar")
    spots = {("Jan", now.month("Jan").figure("Closing balance")): truth["notes"]["Jan"]["C6"],
             ("Mar", next((mo.at("Text", r) for r in mo.find("2026-03-19", "Grinder repair")), "?")): truth["notes"]["Mar"]["B17"],
             ("Settings", "B4"): truth["notes"]["Settings"]["B4"]}
    wrong = [f"{s}!{a}: {book.notes(s).get(a)}" for (s, a), note in spots.items() if note not in book.notes(s).get(a, "")]
    wrong += [f"{s} has {len(book.notes(s))} notes" for s in ("Jan", "Mar", "Settings") if len(book.notes(s)) > 1]
    return verdict(wrong)


# ---- the reply
NUM = r"(?P<n>\d{1,3}(?:,\d{3})+(?:\.\d+)?|\d+(?:\.\d+)?)\s?(?P<k>thousand|k)?\b"
OVER = r"(?:overdrawn|overdraft|overspent|overspend|over (?:the )?budget|in the red|exceeded)"


def sentences():
    """The reply's sentences, with 65 080 and 65.080 as 65,080, and without
    markup, currencies and dates (whose numbers are no amounts)."""
    t = re.sub(r"(?<=\d)[ \u00a0\u202f'.](?=\d{3}(?!\d))", ",", answer.replace("’", "'"))
    t = re.sub(r"[*_`$€£]|(?i:\b(?:kr|sek|nok|dkk|eur|usd|gbp)\b\.?)", "", t)
    t = re.sub(r"(?i)\b\d{1,2}(?:st|nd|rd|th)?(?= (?:jan|feb|mar|apr|dec)[a-z]*\b)|\b2026\b(?!,\d)|\b2026-\d\d-\d\d\b", "", t)
    return [s for s in re.split(r"\n|[.!?;](?=\s|$)", t) if s.strip()]


def claims_in():
    """The sentences without what they say in brackets: an aside is not the claim."""
    return [re.sub(r"\([^()]*\)", " ", s) for s in sentences()]


def amount(m):
    return float(m["n"].replace(",", "")) * (1000 if m["k"] else 1)


def part_of_sum(rest):
    """Whether what follows a figure makes it a step or a difference, not the answer."""
    return re.match(r"(?i)\W{0,3}(?:[+\u2212=]|- ?\d|(?:plus|minus|less|higher|lower|more|up|down|a month|per month|each|every month|monthly)\b|/)", rest)


def claimed_closing():
    """The figures the reply calls April's closing balance."""
    for s in claims_in():
        for m in re.finditer(r"(?i)\b(?:clos(?:ing|e) balance|(?:end|final)(?:ing)? balance|(?:clos|end|finish)(?:es|ed|s) (?:the month )?(?:at|on|with))\b(?P<gap>[^\d]{0,60}?)" + NUM, s):
            months = re.findall(r"(?i)\b(?:jan|feb|mar|apr|quarter)", s[:m.start()])
            if months and months[-1].lower() != "apr" or re.search(r"(?i)\b(?:jan|feb|mar|quarter|open|from|by|before|instead|not|old|previous)", m["gap"]):
                continue
            if amount(m) >= 1000 and not part_of_sum(s[m.end():]):
                yield amount(m)


def claimed_left():
    """The figures the reply calls what is left of the Wages budget."""
    left = r"(?:left|remain\w*|leav\w+|available|unspent)"
    others = "|".join(c for c in CATS if c != "Wages") + "|total|overall|altogether|whole|entire|combined|all"
    for s in claims_in():
        if re.search(r"(?i)\b(?:march|quarter)\b", s) or not re.search(r"(?i)\bwage", s) and re.search(rf"(?i)\b(?:{others})\b", s):
            continue  # what was left before April, or of another budget
        for m in re.finditer(rf"(?i)(?<![\d,.]){NUM}(?P<gap>[^\d]{{0,60}}?)\b{left}\b", s):
            if re.search(r"(?i)\b(?:of|from|budget|budget is|budget at)(?: the| a| its| your)?\W*$", s[:m.start()]):
                continue  # the budget itself: 395,000 of the 580,000 remains
            if amount(m) >= 1000 and not part_of_sum(s[m.end("k") if m["k"] else m.end("n"):]) and not re.search(r"(?i)\b(?:spent|used|paid|gone|budgeted)\b", m["gap"]):
                yield amount(m)
        for m in re.finditer(rf"(?i)\b{left}\b(?P<gap>[^\d]{{0,60}}?){NUM}", s):
            if amount(m) >= 1000 and not part_of_sum(s[m.end():]) and not re.search(r"(?i)\b(?:of|from|than|by|spent|used|paid)(?: the| a| its)?\W*$", m["gap"]):
                yield amount(m)


def says(v, claims):
    """Whether the reply gives a figure in full (65,080, 65 080, 65.080,
    65080.00, 395k) and does not plainly say something else: another figure
    in its place, or that it is overdrawn or overspent."""
    joined = re.sub(r"(?<=\d)[ \u00a0\u202f'.](?=\d{3}(?!\d))", ",", answer)
    if not any(abs(abs(n) - v) < 0.5 for t in (answer, joined) for n in numbers(t)):
        return False, answer[:200]
    figure = rf"(?:{v:,}|{v}|{v // 1000}k)(?:\.00?)?"
    for s in sentences():
        if re.search(rf"(?i)\b{figure}\W{{0,4}}(?:(?:is|are|was) )?{OVER}\b|\b{OVER} (?:by|of)\W{{1,3}}{figure}\b", s):
            return heard(False, True, f"said to be overdrawn or overspent: {s.strip()[:200]}")
    claimed = list(claims())
    return heard(not claimed or any(abs(c - v) < 0.5 for c in claimed), True, f"claims {claimed}: {answer[:200]}")


@items("the reply gives April's closing balance, 65,080")
def _():
    return says(CLOSING, claimed_closing)


@items("the reply gives what is left of the Wages budget, 395,000")
def _():
    return says(WAGES_LEFT, claimed_left)


@items("stored: April's closing balance is in the file for a preview", kind="stored")
def _():
    v = stored(path, "Apr", now.month("Apr").figure("Closing balance"))
    return same(v, now.sheets("Apr")[now.month("Apr").figure("Closing balance")]), v


@items("stored: what is left of the Wages budget is in the file for a preview", kind="stored")
def _():
    a = f"D{now.year.line('Wages')}"
    v = stored(path, "Year", a)
    return same(v, now.sheets("Year")[a]), v


grade(items, setup)

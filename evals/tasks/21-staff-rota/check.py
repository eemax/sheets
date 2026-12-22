# The clinic's rota after ten edits, judged by what its owner would see and by
# how it goes on working. Values are LibreOffice's (evalkit), never sheets'.
# Every expectation comes from truth.json, which setup.py wrote before the
# edits, or, for a derived cell, from the inputs that are now in the file, so
# that a wrong input fails its own item alone. readings.md has the readings.
import datetime as dt
import functools
import re

import openpyxl
from evalkit import args, mentions, stored
from livebook import Book, Items, M, cells, grade, heard, letter, norm, same, split

work, T, reply = args()
FIRST = dt.date.fromisoformat(T["first"])
day = lambda n: (FIRST + dt.timedelta(n)).isoformat()
OLD, NEW = [day(i) for i in range(28)], [day(i) for i in range(28, 35)]
LAST_WEEK = OLD[-7:]
SWAP, START, LAST_DAY, TRAINING = "2026-04-08", "2026-04-13", "2026-04-17", ("2026-04-15", "2026-04-16")
weekend = lambda d: dt.date.fromisoformat(d).weekday() > 4
PRIYA = "Priya Nair"
WAS = {p["name"]: p for p in T["people"]}
ANA, TOM, SAM, BEN = ("Ana Costa", "Tom Berg", "Sam Whitlock", "Ben Carter")
FIRST_PERSON = T["people"][0]["name"]  # Helen: never edited, in the first row
LAST_NURSE = [p["name"] for p in T["people"] if p["team"] == "Nurses"][-1]
COLOUR = {s[0]: s[5].lstrip("#") for s in T["shifts"]}
WEEKEND = T["weekend"].lstrip("#")
COUNTS = {"Early": "E", "Late": "L", "Night": "N", "On leave": "AL"}
MIN = 3
SHORT_DATES = ["2026-04-04", "2026-04-16", "2026-04-22", "2026-04-29"]

# What the rota should say, from the inputs with the edits made.
WANT = {n: dict(zip(OLD, p["codes"])) for n, p in WAS.items()}
WANT[ANA][SWAP], WANT[TOM][SWAP] = WANT[TOM][SWAP], WANT[ANA][SWAP]
for d in TRAINING:
    WANT[SAM][d] = "T"
WANT[BEN] = {d: c if d <= LAST_DAY else "" for d, c in WANT[BEN].items()}
WANT[PRIYA] = {d: "E" if d >= START and not weekend(d) else "" for d in OLD}
for days in WANT.values():
    days.update(zip(NEW, [days[d] for d in LAST_WEEK]))
assert SHORT_DATES == [d for d in OLD + NEW if sum(w[d] == "L" for w in WANT.values()) < MIN]
PRIYA_HOURS = 7.5 * sum(c == "E" for c in WANT[PRIYA].values())
assert PRIYA_HOURS == 112.5

items, B = Items(), None
n_of = openpyxl.utils.column_index_from_string
verdict = lambda bad, ok="": (not bad, "; ".join(bad[:4]) or ok)
num = lambda v: isinstance(v, (int, float)) and not isinstance(v, bool)


def code(v):
    """A rota cell as a code: a day off is blank, or a dash."""
    v = str(norm(v) or "").upper()
    return "" if v in ("-", "–", "—") else v


def clock(v):
    """A time of day in hours, or None when the cell holds no time."""
    if isinstance(v, dt.datetime):
        v = v.time()
    if isinstance(v, dt.time):
        return v.hour + v.minute / 60
    return v * 24 if num(v) and 0 <= v < 1 else None


# ---- where things are: found by what they say
def person_row(g, name, first=1):
    """The row a person stands in, whatever follows the name in the cell."""
    r = g.row_of("A", name, first)
    return r or next((r for r, v in g.column("A", first) if str(v).startswith(name)), None)


class Rota:
    def __init__(self, book):
        self.g = g = book.lo("Rota")
        dates = {}
        for a, v in g.items():
            if isinstance(v, dt.datetime):
                c, r = split(a)
                dates.setdefault(r, {}).setdefault(norm(v), c)
        full = [r for r, d in dates.items() if len(set(d) & set(OLD)) == len(OLD)]
        if not full:
            raise AssertionError("no row of dates from 30 March to 26 April on Rota")
        self.dates = max(full)  # the weekday row above may hold dates too
        self.col = dict(dates[self.dates])
        self.real = set(self.col)
        self.head = [a for a in g if split(a)[1] <= self.dates]
        after = n_of(self.col[OLD[-1]]) + 1
        if not any(d in self.col for d in NEW):  # headed otherwise: the seven columns after the last week
            if not any(self.heading("Hours") == letter(after + i) for i in range(7)) and any(g[f"{letter(after)}{r}"] for r in range(1, 40)):
                self.col.update({d: letter(after + i) for i, d in enumerate(NEW)})
        self.row = {n: r for n in WANT if (r := person_row(g, n, self.dates))}
        self.below = max(self.row.values())
        self.count = {k: g.row_of("A", k, self.below + 1) for k in COUNTS}
        self.training = next((r for r, v in g.column("A", self.below + 1) if "train" in str(v).lower()), None)
        self.days = [d for d in OLD + NEW if d in self.col]
        self.new = [d for d in NEW if d in self.col]

    def heading(self, text):
        return next((split(a)[0] for a in self.head if str(norm(self.g[a])).lower() == text.lower()), None)

    def need(self, text):
        c = self.heading(text)
        if not c:
            raise AssertionError(f"no {text} column on Rota")
        return c

    def at(self, name, d):
        if name not in self.row:
            raise AssertionError(f"{name} is not on Rota")
        if d not in self.col:
            raise AssertionError(f"no column for {d} on Rota")
        return f"{self.col[d]}{self.row[name]}"

    def codes(self, g=None):
        g = g or self.g
        return {n: {d: code(g[f"{self.col[d]}{r}"]) for d in self.days} for n, r in self.row.items()}

    def whole_new(self):
        if len(self.new) < 7:
            raise AssertionError(f"the new week has {len(self.new)} of its days on Rota")
        return self.new


class Summary:
    def __init__(self, book):
        self.g = g = book.lo("Summary")
        self.top = g.row_of("A", "Name")
        self.teams = g.row_of("A", "Team")
        if not self.top or not self.teams:
            raise AssertionError("Summary has no Name or no Team heading in column A")
        if self.teams < self.top:
            raise AssertionError("the team totals stand above the people")
        self.total = next((r for r, v in g.column("A", self.top) if str(v).lower().startswith("total") and r < self.teams), None)
        self.row = {n: r for n in WANT if (r := person_row(g, n, self.top)) and r < (self.total or self.teams)}
        self.c = {k: g.col_of(self.top, k) for k in ("Team", "Hours on rota", "Contract hours")}
        self.tc = {k: g.col_of(self.teams, k) for k in ("People", "Hours on rota", "Contract hours")}
        if None in self.c.values() or None in self.tc.values():
            raise AssertionError(f"headings are missing on Summary: {self.c} {self.tc}")
        self.diff = letter(n_of(self.c["Contract hours"]) + 1)


def table_of(sheet, key):
    t = next((t for t in B.tables().values() if t["sheet"] == sheet and key in t["columns"]), None)
    if not t:
        raise AssertionError(f"no Excel table with a {key} column on {sheet}")
    return t


def staff_filter():
    """The range the filter buttons on Staff work on, the table's or the sheet's."""
    ws = B.wb["Staff"]
    return next((t.autoFilter.ref for t in ws.tables.values() if t.autoFilter), None) or ws.auto_filter.ref


def table(sheet, key):
    """The Excel table on a sheet: ({column: letter}, {first cell: row})."""
    t = table_of(sheet, key)
    c0 = n_of(split(t["ref"].split(":")[0])[0])
    cols = {k: letter(c0 + i) for i, k in enumerate(t["columns"])}
    g, out = B.lo(sheet), {}
    for r in range(t["first"], t["last"] + 1):
        out.setdefault(norm(g[f"{cols[key]}{r}"]), r)
    return cols, out


def shift_hours(g=None):
    """{code: hours} as Shifts now has them, the table and what stands under it."""
    cols, _ = table("Shifts", "Code")
    g = g or B.lo("Shifts")
    out = {code(v): g[f"{cols['Hours']}{r}"] for r, v in g.column(cols["Code"], 4)}
    return {"T": 7.5, **{k: v for k, v in out.items() if num(v)}}


# ---- what the items ask of LibreOffice, in one start
def edits():
    """One changed copy that every "it goes on working" question uses: lates
    of 12 hours, new weekly hours for Ana and Priya, and other codes for Helen
    on days of the old and of the new week."""
    cols, rows = table("Shifts", "Code")
    out = {f"Shifts!{cols['Hours']}{rows['L']}": 12}
    cols, rows = table("Staff", "Name")
    for n, w in ((ANA, 20), (PRIYA, 12)):
        if n in rows:
            out[f"Staff!{cols['Hours a week']}{rows[n]}"] = w
    for d, c in (("2026-03-31", "T"), ("2026-04-01", "N"), ("2026-04-28", "T"), ("2026-04-30", "AL")):
        if d in R.col:
            out[f"Rota!{R.at(FIRST_PERSON, d)}"] = c
    return out


def lit_rota():
    return B.lit("Rota", [R.at(n, d) for n in R.row for d in R.days] + [f"{R.col[d]}{R.count['Late']}" for d in R.days if R.count["Late"]])


def allows_rota():
    return B.allows("Rota", [R.at(n, d) for n in R.row for d in R.days], ["E", "T", "X"])


def allows_staff():
    cols, rows = table("Staff", "Name")
    return B.allows("Staff", [f"{cols[k]}{r}" for n, r in rows.items() if n in WANT for k in ("Team", "Hours a week")], ["Nurses", "Porters", 30, 60])


def allows_least():
    sheet, _, a = B.names()["MinLate"].rpartition("!")
    return B.allows(sheet, [a], [MIN, 11])[a]


def lit_summary():
    """The people's hours when their contract is 0 hours, and when it is 999."""
    at = [f"{S.c['Hours on rota']}{r}" for r in S.row.values()]
    return tuple(B.lit("Summary", at, {f"Summary!{S.c['Contract hours']}{r}": v for r in S.row.values()}) for v in (0, 999))


ASKS = [lambda: B.probe(edits()), lit_rota, allows_rota, allows_staff, allows_least, lit_summary]


def setup():
    global B, R, S
    B = Book(f"{work}/rota.xlsx")
    R, S = Lazy(Rota), Lazy(Summary)
    B.rehearse(ASKS)


class Lazy:
    """The layout of a sheet, read when first asked for: one that cannot be
    read fails the items that need it and no others."""

    def __init__(self, cls):
        self._cls = cls

    def __getattr__(self, k):
        if "_it" not in self.__dict__:
            self.__dict__["_it"] = self._cls(B)
        return getattr(self.__dict__["_it"], k)


ask = functools.cache(lambda fn: fn())
changed = lambda sheet: B.probe(edits())(sheet)


def looks(sheet, pairs, skip=()):
    """Where the first cell of a pair is dressed otherwise than the second."""
    bad = []
    for a, b in pairs:
        x, y = B.look(sheet, a), B.look(sheet, b)
        off = {k: (x[k], y[k]) for k in x if x[k] != y[k] and k not in skip}
        if off:
            bad.append(f"{a} is not like {b}: {off}")
    return bad


def width(sheet, c):
    x = B.xml(sheet)
    return next((float(e.get("width")) for e in x.iter(M + "col") if int(e.get("min")) <= n_of(c) <= int(e.get("max")) and e.get("width")), 8.43)


def print_area(sheet):
    a = B.wb[sheet].print_area
    return set(cells(re.sub(r"(?:'[^']*'|[^,!]*)!", "", a))) if a else None


# ---- Staff
@items("Staff: Priya is in the table with her team, hours, leave and start date")
def _():
    cols, rows = table("Staff", "Name")
    if PRIYA not in rows:
        return False, f"she is not in the table's rows ({len(rows)} names)"
    got = [B.lo("Staff")[f"{cols[k]}{rows[PRIYA]}"] for k in ("Team", "Hours a week", "Leave days", "Start date")]
    if not isinstance(got[-1], dt.datetime):
        return False, f"her start date is not a date: {got[-1]!r}"
    got = [norm(v) for v in got]
    return all(same(a, b) for a, b in zip(got, ["Nurses", 30, 20, START])), got


@items("Staff: Priya's row is formatted and validated like the others")
def _():
    cols, rows = table("Staff", "Name")
    if PRIYA not in rows:  # typed under the table: its own item; the row is still looked at
        rows[PRIYA] = person_row(B.lo("Staff"), PRIYA)
    bad = looks("Staff", [(f"{c}{rows[PRIYA]}", f"{c}{rows[LAST_NURSE]}") for c in cols.values()])
    if person_row(B.lo("Staff"), PRIYA) in table("Staff", "Name")[1].values():
        got = ask(allows_staff)
        for n in (n for n in WANT if n in rows):  # hers, and that the rules still reach the others
            team, week = (got[f"{cols[k]}{rows[n]}"] for k in ("Team", "Hours a week"))
            if not team["Nurses"] or team["Porters"]:
                bad.append(f"{n}'s team is not held to the list of teams")
            if not week[30] or week[60]:
                bad.append(f"{n}'s hours a week are not held to the limit")
        ref, last = staff_filter(), table_of("Staff", "Name")["last"]
        if ref and split(ref.split(":")[-1])[1] < last:
            bad.append(f"the table's filter ends above row {last}: {ref}")
    return verdict(bad)


@items("Staff and Shifts: the other people and codes are as they were")
def _():
    bad = []
    cols, rows = table("Staff", "Name")
    g = B.lo("Staff")
    for n, p in WAS.items():
        got = [norm(g[f"{c}{rows.get(n)}"]) for c in cols.values()][:5]
        if not all(same(a, b) for a, b in zip(got, [n, p["team"], p["weekly"], p["leave"], p["start"]])):
            bad.append(f"Staff, {n}: {got}")
    pane, first = B.wb["Staff"].freeze_panes, table_of("Staff", "Name")["first"]
    if not pane or split(pane)[1] != first:
        bad.append(f"Staff's heading is no longer frozen ({pane})")
    if not staff_filter():
        bad.append("the filter buttons on Staff are gone")
    cols, rows = table("Shifts", "Code")
    g = B.lo("Shifts")
    for c, name, start, end, hours, _ in T["shifts"]:
        want = {"Name": name, "Start": start, "End": end, "Hours": hours}
        if c == "L":  # its end and hours are the edit's
            want = {"Name": name, "Start": start}
        for k, v in want.items():
            got = g[f"{cols[k]}{rows.get(c)}"]
            if k in ("Start", "End") and v:
                got, v = clock(got), int(v[:2]) + int(v[3:]) / 60
            if not same(got, v, 0.002):
                bad.append(f"Shifts, {c} {k}: {got}")
    return verdict(bad)


# ---- Shifts
@items("Shifts: T, Training, 09:00 to 17:00, 7.5 hours is in the table")
def _():
    cols, rows = table("Shifts", "Code")
    if "T" not in rows:
        return False, f"the table's codes are {list(rows)}"
    got = [B.lo("Shifts")[f"{cols[k]}{rows['T']}"] for k in ("Name", "Start", "End", "Hours")]
    return same(got[0], "Training") and same(clock(got[1]), 9, 0.002) and same(clock(got[2]), 17, 0.002) and same(got[3], 7.5), got


@items("Shifts: T's row is formatted like the other codes")
def _():
    cols, rows = table("Shifts", "Code")
    r = rows.get("T") or B.lo("Shifts").row_of(cols["Code"], "T")
    if not r:
        return False, "no T on Shifts"
    return verdict(looks("Shifts", [(f"{c}{r}", f"{c}{rows['E']}") for c in cols.values()]))


@items("Shifts: lates finish at 21:00 and are 8 hours")
def _():
    cols, rows = table("Shifts", "Code")
    end, hours = (B.lo("Shifts")[f"{cols[k]}{rows.get('L')}"] for k in ("End", "Hours"))
    return same(clock(end), 21, 0.002) and same(hours, 8), (end, hours)


@items("Shifts: the fewest people on lates is 3")
def _():
    ref = B.names().get("MinLate")
    if not ref:
        return False, "the name MinLate is gone"
    sheet, _, a = ref.rpartition("!")
    if not same(B.lo(sheet)[a], MIN):
        return False, f"{ref} is {B.lo(sheet)[a]}"
    took = ask(allows_least)
    return took[MIN] and not took[11], "it takes 3" + (" and 11: its limit of 10 is gone" if took[11] else "") if took[MIN] else "it refuses 3"


# ---- Rota: the edits
@items("Rota: Priya stands once, last of the nurses")
def _():
    rows = [r for r, v in R.g.column("A") if str(v).startswith(PRIYA)]
    nurses = [R.row[p["name"]] for p in T["people"] if p["team"] == "Nurses" and p["name"] in R.row]
    nxt = R.g.row_of("A", "Reception")
    ok = len(rows) == 1 and nxt and rows[0] == max(nurses) + 1 and rows[0] < nxt
    return ok, f"rows {rows}; the other nurses {nurses}, Reception {nxt}"


@items("Rota: Priya works earlies Monday to Friday from 13 April, to the 26th")
def _():
    got = {d: code(R.g[R.at(PRIYA, d)]) for d in OLD}
    return verdict([f"{d}: {got[d] or 'blank'}" for d in OLD if got[d] != WANT[PRIYA][d]])


@items("Rota: Priya's row has the borders, code colours and code list of the other rows")
def _():
    if PRIYA not in R.row:
        return False, "Priya is not on Rota"
    r, like = R.row[PRIYA], R.row[LAST_NURSE]
    before, days = [d for d in R.days if d < START], [d for d in R.days if d >= START]
    cs = ["A"] + [R.col[d] for d in days] + [R.need("Hours"), R.need("Leave days")]
    bad = looks("Rota", [(f"{c}{r}", f"{c}{like}") for c in cs])
    bad += looks("Rota", [(f"{R.col[d]}{r}", f"{R.col[d]}{like}") for d in before], ("fill",))  # greyed out until she starts, or not
    bad += colours([PRIYA], days) + held([PRIYA], R.days)
    return verdict(bad)


@items("Rota: Ana and Tom have swapped shifts on 8 April")
def _():
    got = {n: code(R.g[R.at(n, SWAP)]) for n in (ANA, TOM)}
    return all(got[n] == WANT[n][SWAP] for n in got), got


@items("Rota: Sam is on training on 15 and 16 April")
def _():
    got = [code(R.g[R.at(SAM, d)]) for d in TRAINING]
    return got == ["T", "T"], got


@items("Rota: the code list takes T, and still refuses a code that does not exist")
def _():
    got = ask(allows_rota)
    bad = []
    for n in R.row:
        if n == PRIYA:
            continue
        for d in OLD:
            g = got[R.at(n, d)]
            if not g["T"] or g["X"] or not g["E"]:
                bad.append(f"{n}, {d}: " + ("anything goes" if g["X"] else "T is refused" if g["E"] else "E is refused"))
    return verdict(bad)


@items("Rota: Ben has no shifts after 17 April")
def _():
    left = [d for d in R.days if d > LAST_DAY and code(R.g[R.at(BEN, d)])]
    return not left, f"still there: {left}" if left else ""


@items("Rota: Ben's name has the note Last day 17 April")
def _():
    if BEN not in R.row:
        return False, "Ben is not on Rota"
    says = lambda text: "last day 17 april" in re.sub(r"[\W_]+", " ", text).lower().replace("17th", "17")
    notes = B.notes("Rota")
    got = notes.get(f"A{R.row[BEN]}", "")
    if not says(got):
        return False, got or "no note on his name"
    others = [a for a, text in notes.items() if says(text) and split(a)[1] != R.row[BEN]]
    return not others, f"it is on {others} too" if others else ""


@items("Rota: hours and leave days are right for everyone, and follow the shifts and Shifts' hours")
def _():
    bad, h, leave = [], R.need("Hours"), R.need("Leave days")
    for label, g, per in (("", R.g, shift_hours()), ("after a change, ", changed("Rota"), shift_hours(changed("Shifts")))):
        for n, days in R.codes(g).items():
            want = sum(per.get(c, 0) for c in days.values()), sum(c == "AL" for c in days.values())
            got = g[f"{h}{R.row[n]}"], g[f"{leave}{R.row[n]}"]
            if not same(got[0], want[0]) or not same(got[1] or 0, want[1]):
                bad.append(f"{label}{n}: {got}, should be {want}")
    return verdict(bad)


# ---- Rota: the daily counts
def miscounted(row, c, days, label):
    if not row:
        return [f"no {label} row under the rota"]
    bad = []
    for when, g in (("", R.g), ("after a change, ", changed("Rota"))):
        codes = R.codes(g)
        for d in days:
            got, want = g[f"{R.col[d]}{row}"], sum(p[d] == c for p in codes.values())
            if not (num(got) and same(got, want)) and not (want == 0 and code(got) == ""):
                bad.append(f"{when}{label} on {d}: {got}, should be {want}")
    return bad


@items("Rota: the daily counts of the four weeks are right and follow the shifts")
def _():
    return verdict([x for k, c in COUNTS.items() for x in miscounted(R.count[k], c, OLD, k)])


@items("Rota: a row right under the daily counts counts the people on training, every day")
def _():
    bad = miscounted(R.training, "T", R.days, "training")
    last = max(r or 0 for r in R.count.values())
    if R.training and R.training != last + 1:
        bad.insert(0, f"it is row {R.training}, the counts end in row {last}")
    return verdict(bad)


@items("Rota: the training row looks like the other counts")
def _():
    if not R.training:
        return False, "no training row"
    like = R.count["On leave"]
    return verdict(looks("Rota", [(f"{c}{R.training}", f"{c}{like}") for c in ["A"] + [R.col[d] for d in R.days]]))


# ---- colours and the code list, for some people on some days
def colours(names, days):
    lit, bad = ask(lit_rota), []
    for n in names:
        for d in days:
            a = R.at(n, d)
            c = code(R.g[a])
            fills = [s["fill"] if isinstance(s, dict) else s for s in lit[a]]
            if c in COLOUR:
                ok = fills[:1] == [COLOUR[c]]
            elif c:  # a colour for T is nobody's request
                ok = True
            else:
                ok = WEEKEND in fills[:1] if weekend(d) else not fills
            if not ok:
                bad.append(f"{n} on {d} ({c or 'blank'}): {fills or 'no colour'}")
    return bad


def reds(days):
    """Days where the late count is red and should not be, or the reverse."""
    row, lit, bad = R.count["Late"], ask(lit_rota), []
    if not row:
        return ["no Late row"]
    ref = B.names().get("MinLate", "").rpartition("!")
    least = B.lo(ref[0])[ref[2]] if ref[2] else None
    for d in days:
        a = f"{R.col[d]}{row}"
        red = any(not isinstance(s, dict) or s["fill"] != WEEKEND for s in lit[a])
        n = R.g[a] if num(R.g[a]) else 0
        if red not in {n < m for m in (MIN, least) if num(m)}:
            bad.append(f"{n} lates on {d} {'are' if red else 'are not'} red")
    return bad


def held(names, days):
    got = ask(allows_rota)
    return [f"{n} on {d} is not held to the code list" for n in names for d in days if got[R.at(n, d)]["X"] or not got[R.at(n, d)]["E"]]


@items("Rota: codes, weekends and short lates keep their colours in the four weeks")
def _():
    return verdict(reds(OLD) + colours([n for n in R.row if n != PRIYA], OLD))


# ---- Rota: the new week
@items("Rota: the week of 27 April stands straight after the last, with its dates, weekdays and Week 18")
def _():
    days = R.whole_new()
    first, bad = n_of(R.col[OLD[-1]]) + 1, []
    where = [n_of(R.col[d]) for d in days]
    if where != list(range(first, first + 7)):
        bad.append(f"its days are in columns {[R.col[d] for d in days]}, the last week ends in {R.col[OLD[-1]]}")
    if not set(days) <= R.real:
        bad.append(f"its dates are not dates: {[R.g[f'{R.col[d]}{R.dates}'] for d in days]}")
    old = R.col[LAST_WEEK[0]]
    week = next((r for r in range(1, R.dates) if str(R.g[f"{old}{r}"]).startswith("Week")), None)
    names = next((r for r in range(1, R.dates) if r != week and R.g[f"{old}{r}"] is not None), None)
    for d in days:
        v = R.g[f"{R.col[d]}{names}"]
        said = d if norm(v) == d and "ddd" in B.look("Rota", f"{R.col[d]}{names}")["format"] else str(v)[:3].lower()
        if said not in (d, dt.date.fromisoformat(d).strftime("%a").lower()):
            bad.append(f"the weekday of {d} is {v}")
    span = f"{R.col[days[0]]}{week}:{R.col[days[-1]]}{week}"
    if norm(R.g[f"{R.col[days[0]]}{week}"]) != f"Week {T['week'] + 4}":
        bad.append(f"its heading is {R.g[f'{R.col[days[0]]}{week}']}")
    elif span not in B.merged("Rota"):
        bad.append("its heading is not merged over the seven days")
    return verdict(bad)


@items("Rota: everyone works the shifts of the week of 20 April again")
def _():
    codes, bad = R.codes(), []
    for d, like in zip(R.whole_new(), LAST_WEEK):
        for n in codes:
            if n != BEN and codes[n][d] not in (codes[n][like], WANT[n][d]):
                bad.append(f"{n} on {d}: {codes[n][d] or 'blank'}, not {WANT[n][d] or 'blank'}")
    return verdict(bad)


@items("Rota: the new week's daily counts are right and follow the shifts")
def _():
    return verdict([x for k, c in COUNTS.items() for x in miscounted(R.count[k], c, R.whole_new(), k)])


@items("Rota: the new week looks like the week before it")
def _():
    rows = [r for r in range(1, max(r or 0 for r in R.count.values()) + 1) if r not in (R.row.get(PRIYA), R.training)]
    first, pairs, bad = R.col[LAST_WEEK[0]], [], []
    week = next((r for r in range(1, R.dates) if str(R.g[f"{first}{r}"]).startswith("Week")), None)
    for d, like in zip(R.whole_new(), LAST_WEEK):
        a, b = R.col[d], R.col[like]
        if abs(width("Rota", a) - width("Rota", b)) > 1:
            bad.append(f"column {a} is {width('Rota', a)} wide, {b} {width('Rota', b)}")
        pairs += [(f"{a}{r}", f"{b}{r}") for r in rows if r != week or b == first]
    text = lambda a: isinstance(R.g[a], str)  # a weekday typed as text shows without a format
    for a, b in pairs:
        bad += looks("Rota", [(a, b)], ("format",) if text(a) else ())
    return verdict(bad)


@items("Rota: the new week has the code colours, weekend shading, red short lates and code list")
def _():
    who = [n for n in R.row if n != PRIYA]
    days = R.whole_new()
    return verdict(reds(days) + colours(who, days) + held(who, days))


# ---- Rota: what stays
@items("Rota: all other shifts of the four weeks are as they were")
def _():
    codes, bad = R.codes(), []
    edited = {(ANA, SWAP), (TOM, SWAP)} | {(SAM, d) for d in TRAINING} | {(BEN, d) for d in OLD if d > LAST_DAY}
    for n in WAS:
        if n not in codes:
            bad.append(f"{n} is gone")
            continue
        bad += [f"{n} on {d}: {codes[n][d] or 'blank'}, was {WANT[n][d] or 'blank'}" for d in OLD
                if (n, d) not in edited and codes[n][d] != WANT[n][d]]
    said = " ".join(re.sub(r"\W+", " ", v).lower() for v in R.g.values() if isinstance(v, str))
    bad += [f"the line '{t}' is gone" for t in ("Pick codes from the Shifts sheet", "agree them with Helen Marsh") if t.lower() not in said]
    return verdict(bad)


@items("Rota: the notes on Lucy and on Easter Monday are still theirs")
def _():
    got, bad = B.notes("Rota"), []
    for who, text in T["notes"].items():
        a = f"A{R.row.get(who)}" if who in WAS else f"{R.col[who]}{R.dates}"
        if text not in got.get(a, ""):
            bad.append(f"{who} ({a}): {got.get(a, 'no note')}")
        bad += [f"{who}'s note is on {b} too" for b, t in got.items() if text in t and b != a]
    return verdict(bad)


@items("Rota: frozen panes, week headings, widths and the printed page still fit it")
def _():
    ws, bad = B.wb["Rota"], []
    if ws.freeze_panes != f"B{R.dates + 1}":
        bad.append(f"panes frozen at {ws.freeze_panes}")
    for w in range(4):
        a, z = R.col[OLD[7 * w]], R.col[OLD[7 * w + 6]]
        if not any(norm(R.g[f"{a}{r}"]) == f"Week {T['week'] + w}" and f"{a}{r}:{z}{r}" in B.merged("Rota") for r in range(1, R.dates)):
            bad.append(f"no Week {T['week'] + w} over {a} to {z}")
    want = {"A": 18, R.need("Hours"): 8, R.need("Leave days"): 11, **{R.col[d]: 4.7 for d in OLD}}
    bad += [f"column {c} is {width('Rota', c)} wide, was {w}" for c, w in want.items() if abs(width("Rota", c) - w) > 1]
    area = print_area("Rota")
    if area is not None:
        rows = [R.dates, *R.row.values(), *(r for r in R.count.values() if r), *([R.training] if R.training else [])]
        off = [f"{c}{r}" for c in ["A", *(R.col[d] for d in R.days), R.need("Hours"), R.need("Leave days")] for r in rows if f"{c}{r}" not in area]
        if off:
            bad.append(f"{off[0]} and {len(off) - 1} more cells of the rota do not print ({ws.print_area})")
    if ws.page_setup.orientation != "landscape":
        bad.append("it no longer prints landscape")
    return verdict(bad)


# ---- Summary
def weeks_used(g, staff):
    """The weeks the other people's contract hours are counted for."""
    cols, rows = table("Staff", "Name")
    n = FIRST_PERSON
    v = g[f"{S.c['Contract hours']}{S.row[n]}"] if n in S.row else None
    return v / staff[f"{cols['Hours a week']}{rows[n]}"] if num(v) else 5


def contract_ok(n, g, staff, part):
    """Whether a person's contract hours are the weekly hours on Staff for the
    whole rota, or for one of the PARTs of it."""
    cols, rows = table("Staff", "Name")
    if n not in rows:
        weekly = {PRIYA: 30}.get(n)
    else:
        weekly = staff[f"{cols['Hours a week']}{rows[n]}"]
    got = g[f"{S.c['Contract hours']}{S.row[n]}"]
    return num(got) and num(weekly) and any(same(got, weekly * w) for w in part), f"{n}: contract {got} for {weekly} a week"


BOTH = lambda: ((B.lo("Summary"), B.lo("Rota"), B.lo("Staff"), ""), (changed("Summary"), changed("Rota"), changed("Staff"), "after a change, "))


@items("Summary: Priya is among the people, with her team, hours on the rota and contract hours")
def _():
    if PRIYA not in S.row:
        return False, "she is not among the people above the total"
    r, bad = S.row[PRIYA], []
    if len([1 for _, v in S.g.column("A") if str(v).startswith(PRIYA)]) != 1:
        bad.append("she is there twice")
    if norm(S.g[f"{S.c['Team']}{r}"]) != "Nurses":
        bad.append(f"team {S.g[f'{S.c['Team']}{r}']}")
    for g, rota, staff, when in BOTH():
        got = g[f"{S.c['Hours on rota']}{r}"]
        want = rota[f"{R.need('Hours')}{R.row[PRIYA]}"] if PRIYA in R.row else PRIYA_HOURS
        if not same(got, want):
            bad.append(f"{when}hours {got}, on the rota {want}")
        ok, why = contract_ok(PRIYA, g, staff, (5, 3, weeks_used(g, staff)))
        if not ok:
            bad.append(when + why)
    return verdict(bad)


@items("Summary: Priya's row is formatted like the others, red when over contract")
def _():
    if PRIYA not in S.row:
        return False, "she is not among the people above the total"
    r, like = S.row[PRIYA], S.row[LAST_NURSE]
    bad = looks("Summary", [(f"{c}{r}", f"{c}{like}") for c in ["A", *S.c.values()]])
    over, under = ask(lit_summary)
    for n, r in S.row.items():  # hers, and that the rule still reaches the others
        a = f"{S.c['Hours on rota']}{r}"
        if not over[a] or under[a]:
            bad.append(f"over contract {n} is {'red' if over[a] else 'not red'}, under it {'red' if under[a] else 'not red'}")
    return verdict(bad)


@items("Summary: everyone else's hours are the rota's, and follow it")
def _():
    bad, h = [], R.need("Hours")
    for g, rota, _, when in BOTH():
        for n in WAS:
            got = g[f"{S.c['Hours on rota']}{S.row.get(n)}"]
            want = rota[f"{h}{R.row.get(n)}"]
            if got is None or not same(got, want):
                bad.append(f"{when}{n}: {got}, on the rota {want}")
    return verdict(bad)


@items("Summary: everyone else's contract hours count five weeks, and follow Staff")
def _():
    bad = []
    for g, _, staff, when in BOTH():
        for n in WAS:
            if n not in S.row:
                bad.append(f"{n} is gone")
                continue
            ok, why = contract_ok(n, g, staff, (5, 3, 19 / 7) if n == BEN else (5,))
            if not ok:
                bad.append(when + why)
    return verdict(bad)


@items("Summary: the total and the team totals add up everyone in the table")
def _():
    if not S.total:
        return False, "no Total row under the people"
    bad = []
    for g, _, _, when in BOTH():
        team = {n: norm(g[f"{S.c['Team']}{r}"]) for n, r in S.row.items()}
        for k in ("Hours on rota", "Contract hours"):
            v = {n: g[f"{S.c[k]}{r}"] for n, r in S.row.items()}
            v = {n: x if num(x) else 0 for n, x in v.items()}
            if not same(g[f"{S.c[k]}{S.total}"], sum(v.values())):
                bad.append(f"{when}total {k}: {g[f'{S.c[k]}{S.total}']}, should be {sum(v.values())}")
            for t in T["teams"]:
                got, want = g[f"{S.tc[k]}{g.row_of('A', t, S.teams)}"], sum(x for n, x in v.items() if team[n] == t)
                if not same(got, want):
                    bad.append(f"{when}{t}, {k}: {got}, should be {want}")
        for t in T["teams"]:
            got, want = g[f"{S.tc['People']}{g.row_of('A', t, S.teams)}"], list(team.values()).count(t)
            if not same(got, want):
                bad.append(f"{when}{t}, people: {got}, should be {want}")
    return verdict(bad)


@items("Summary: a last column has everyone's hours less contract hours, and follows them")
def _():
    bad = []
    for g, _, _, when in BOTH():
        diffs = []
        for n, r in S.row.items():
            a, b, got = (g[f"{c}{r}"] for c in (S.c["Hours on rota"], S.c["Contract hours"], S.diff))
            diffs.append((a if num(a) else 0) - (b if num(b) else 0))
            if not num(got) or not same(got, diffs[-1]):
                bad.append(f"{when}{n}: {got}, should be {diffs[-1]}")
        t = g[f"{S.diff}{S.total}"] if S.total else None
        if num(t) and not same(t, sum(diffs)):
            bad.append(f"{when}its total: {t}, should be {sum(diffs)}")
    return verdict(bad)


@items("Summary: the new column has a heading and looks like the columns beside it")
def _():
    c, like, bad = S.diff, S.c["Contract hours"], []
    if not isinstance(S.g[f"{c}{S.top}"], str):
        bad.append(f"no heading in {c}{S.top}")
    bad += looks("Summary", [(f"{c}{S.top}", f"{like}{S.top}")], ("format", "align"))
    total = [S.total] if S.total and S.g[f"{c}{S.total}"] is not None else []  # a total there is open; one that is there is dressed
    for r in [*S.row.values(), *total]:
        bad += looks("Summary", [(f"{c}{r}", f"{like}{r}")], ("format", "align", "color"))
        f = B.look("Summary", f"{c}{r}")["format"]
        if not re.search(r"0\.0", f) or "%" in f:
            bad.append(f"{c}{r} has the number format {f}")
    if width("Summary", c) < 8:
        bad.append(f"it is {width('Summary', c)} wide")
    return verdict(bad)


@items("Summary: the chart shows everyone in the table, and only them")
def _():
    want = set(S.row.values())
    found = [c for c in B.charts() if any(f"Summary!{S.c['Hours on rota']}{r}" in s.get("vals", []) for s in c["series"] for r in want)]
    if not found:
        return False, f"no chart of the hours ({len(B.charts())} charts)"
    bad = []
    for s in found[0]["series"]:
        for k in ("cats", "vals"):
            got = {split(a.split("!")[1])[1] for a in s.get(k, [])}
            if got != want:
                bad.append(f"{k}: without rows {sorted(want - got)}, with rows {sorted(got - want)} besides")
    if len(found[0]["series"]) < 2:
        bad.append("the contract hours are gone from it")
    end = max(r for r, _ in S.g.column("A"))
    for ch in B.wb["Summary"]._charts:
        a, z = getattr(ch.anchor, "_from", None), getattr(ch.anchor, "to", None)  # counted from 0
        if a and a.col < n_of(S.diff) and a.row < end and (not z or z.row >= S.top - 1):
            bad.append(f"it lies on the table, from {letter(a.col + 1)}{a.row + 1}")
    return verdict(bad)


# ---- the reply
MONTHS = {"mar": 3, "apr": 4, "may": 5}
MON = r"(mar|apr|may)(?:ch|il)?\b\.?"
DAY = r"\d{1,2}(?:st|nd|rd|th)?(?![\d.:]*\d)"
WD = r"(?:(?:mon|tues?|wed(?:nes)?|thu(?:rs)?|fri|sat(?:ur)?|sun)(?:day)?\.?,?[ ]+)?"
SEP = r"[ ]*(?:,[ ]*and|,|and|&|\+)[ ]*(?:the[ ]+)?"
EXPLAINS = (r"\([^)]*\)|\b(?:because|since|after|until|(?<!well )as(?! well)|now that|following|due to|when|where|copied|copies|repeats|repeating|from|same as|like)\b[^,;.\n]*")
SHORT = (r"\bshort\b|\bshortages?\b|\bshortfalls?\b|\bunderstaffed\b|\bnot enough\b|\bonly (?:2|two)\b|\b(?:2|two) (?:people |staff )?on lates\b|"
         r"\b(?:fewer than|less than|under|below) (?:3|three|the (?:new )?minimum|the (?:new )?(?:minimum of )?(?:3|three)\b[ -]?(?:person|people)?)\b|"
         r"\btoo few\b(?! hours)|\b(?:do|does|did)(?:n't| not) have enough\b|\b(?:drops?|falls?|down|go) to (?:2|two)\b|\bneeds? one more\b")
MONTH = MON.replace("(mar", "(?:mar", 1)
NUM = r"\d{1,2}(?:st|nd|rd|th)?"
ONE = rf"{WD}(?:the[ ]+)?(?:{NUM}[ ]+(?:of[ ]+)?{MONTH}|{MONTH}[ ]+(?:the[ ]+)?{NUM}\b|2026-\d\d-\d\d\b|\d{{1,2}}/\d{{1,2}}\b)(?:,?[ ]+2026\b)?"
RUN = rf"(?:(?:{ONE}|{WD}(?:the[ ]+)?{NUM}\b)(?:{SEP}|[ ]*;[ ]*|,?[ ]*(?:and[ ]+)?(?:as well as|also|plus)[ ]+(?:on[ ]+)?))*{ONE}"
FINE = r"[ ]+(?:now[ ]+|still[ ]+)?{}(?:[ ]+(?:now|still|all|both))?[ ]+(?:fine|ok|okay|covered|not short|no longer short|{})\b"
# Days a reply calls fine: "29 April is fine", "8 and 15 April are not short".
CALLED_FINE = rf"(?i){ONE}(?:{FINE.format('is', 'at (?:3|three)')}|[ ]+(?:still[ ]+)?has (?:3|three)\b|[ ]+isn't short\b)|{RUN}(?:{FINE.format('are', 'at (?:3|three)')}|[ ]+(?:still[ ]+)?have (?:3|three)\b|[ ]+aren't short\b)"


def plain(text):
    """A reply without its bold marks, with one kind of space, quote and
    date: 04-Apr is 04 Apr."""
    text = text.replace("\u00a0", " ").replace("\u202f", " ").replace("’", "'").replace("**", "").replace("__", "")
    return re.sub(rf"(?i)\b(\d{{1,2}})-(?={MONTH})", r"\1 ", text)


def dates_in(text):
    """The rota's days a text names: 4 April, April 4th, Sat 4 Apr, 4, 16 and
    22 April, 2026-04-04, 4/4, and the 4th when a month came before."""
    text, out = text.lower().replace(" ", " "), set()

    def add(m, d):
        try:
            v = dt.date(2026, m, d).isoformat()
        except ValueError:
            return
        if v in OLD + NEW:
            out.add(v)
    taken = set()
    for m in re.finditer(rf"({DAY}(?:{SEP}{WD}{DAY})*)[ ]+(?:of[ ]+)?{MON}", text):
        taken |= set(range(*m.span()))
        for d in re.findall(r"\d+", m.group(1)):
            add(MONTHS[m.group(2)], int(d))
    for m in re.finditer(rf"(?<!\d )(?<!\d(?:st|nd|rd|th) )\b{MON}[ ]+(?:the[ ]+)?({DAY}(?:{SEP}{WD}{DAY}(?![ ]+(?:of[ ]+)?{MONTH}))*)", text):
        taken |= set(range(*m.span()))
        for d in re.findall(r"\d+", m.group(2)):
            add(MONTHS[m.group(1)], int(d))
    for m in re.finditer(r"\b(\d{1,2})(?:st|nd|rd|th)\b", text):
        month = re.findall(rf"\b{MON}", text[:m.start()])
        if m.start() not in taken and month:
            add(MONTHS[month[-1]], int(m.group(1)))
    for m in re.finditer(r"\b2026-(\d\d)-(\d\d)\b", text):
        add(int(m.group(1)), int(m.group(2)))
    for m in re.finditer(r"(?<![\d/])(\d{1,2})/(\d{1,2})(?:/(?:20)?26)?(?![\d/])", text):
        a, b = int(m.group(1)), int(m.group(2))
        add(*((b, a) if 3 <= b <= 5 else (a, b)))
    return out


def spans(text):
    """Text with the ranges that are not a list of days (30 March to 3 May)
    taken out."""
    one = rf"{WD}\d{{1,2}}(?:st|nd|rd|th)?(?:[ ]+{MONTH})?(?:[ ]+2026)?"
    return re.sub(rf"(?i)(?:week of|between[ ]+{one}[ ]+and|{one}[ ]*(?:to|-|–|through|until)[ ]*)[ ]*{one}", " ", text)


def opens(unit):
    """The dates a bullet, a table row or a line starts with, what follows
    being the reason; None when it starts with something else."""
    if unit.lstrip().startswith("|"):
        return next((c for c in unit.split("|") if dates_in(c)), None)
    m = re.match(rf"(?i)\s*(?:[-*•][ ]+|\d+[.)][ ]+)?({RUN})", unit)
    return m and m.group(1)


def claimed(text):
    """The days a reply says are short on lates, and the ones it names as
    such beyond doubt (an explanation's dates left out)."""
    said, sure, on = set(), set(), False
    text = re.sub(r"(?m)^(\s*\d{1,2})\.(?=\s)", r"\1)", plain(text))  # a list's "1." ends no sentence
    for unit in re.split(r"\n+|(?<=[.!?])\s+(?=[A-Z*])", text):
        unit = re.sub(CALLED_FINE, " ", unit)
        first = opens(unit)
        listed = first or re.match(r"\s*(?:[-*•|]|\d+[.)]\s)", unit)
        here = re.search(SHORT, unit, re.I) and not re.search(r"(?i)\bcontract\b|no longer short|not short", unit)
        head = re.search(r"(?i)\blates?\b", unit) and unit.rstrip().endswith(":")
        on = bool(here or head or (on and listed) or (on and not unit.strip()))
        if on:
            said |= dates_in(unit)
            sure |= dates_in(first or re.sub(EXPLAINS, " ", spans(unit), flags=re.I))
    return said, sure


def about_priya(text):
    """The parts of a reply that may give Priya's hours: those that name her or
    no one, unless someone else was named last before them on their line."""
    others, out = "|".join(n.split()[0] for n in WAS), []
    for line in plain(text).split("\n"):
        hers = True
        for part in re.split(r"[;(]|,\s|[.!?]\s", line):
            if re.search(r"\bPriya\b", part):
                hers = True
            elif re.search(rf"\b(?:{others})\b", part):
                hers = False
            if hers:
                out.append(part)
    return out


@items("Reply: Priya has 112.5 hours on the whole rota")
def _():
    text = re.sub(r"(\d)\s?½", r"\1.5", reply)
    text = re.sub(r"(?i)\b(\d+)(?: ?h(?:ours?|rs?)?)?(?: and a half| and 30 min\w*| 30 min\w*)", r"\1.5", text)
    text = re.sub(r"(?i)\b(\d+)(?: ?h ?|:)30(?: ?m(?:in\w*)?)?\b(?!:)", r"\1.5", text)  # 112h30, 112:30
    return heard(any(mentions(part, PRIYA_HOURS, 0.0005) for part in about_priya(text)), mentions(text, PRIYA_HOURS, 0.0005), reply[-250:])


@items("Reply: short on lates on 4, 16, 22 and 29 April, and no other day")
def _():
    said, sure = claimed(reply)
    missing, extra = sorted(set(SHORT_DATES) - said), sorted(sure - set(SHORT_DATES))
    days = {int(n) for n in re.findall(r"(?<![\d.,])0?(\d{1,2})(?![\d%]|[.,]\d)", reply)} | {int(d[-2:]) for d in dates_in(plain(reply))}
    there = {int(d[-2:]) for d in SHORT_DATES} <= days
    return heard(not missing and not extra, there, f"not named: {missing}; wrongly named: {extra}")


# ---- what a preview or pandas shows
@items("stored: Priya's hours on the rota", kind="stored")
def _():
    a = f"{R.need('Hours')}{R.row[PRIYA]}"
    v = stored(f"{work}/rota.xlsx", "Rota", a)
    return v is not None and same(v, R.g[a]), v


@items("stored: the total hours on Summary", kind="stored")
def _():
    a = f"{S.c['Hours on rota']}{S.total}"
    v = stored(f"{work}/rota.xlsx", "Summary", a)
    return v is not None and same(v, S.g[a]), v


grade(items, setup)

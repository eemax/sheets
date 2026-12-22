"""What the owner of a workbook would see in it, for the graders of the
living-workbook tasks 21 to 23. Nothing here asks sheets.

A grader should pass a right answer however it was made, so it asks what
the workbook does, not how it is written:

- `book.lo(sheet)`: every cell's value, computed by LibreOffice;
- `book.probe({"Costs!D9": 5000})`: the same after an input is changed in a
  copy, so a total is judged by whether it follows, not by its formula;
- `book.lit(sheet, cells)`: which conditional formats light each cell up;
- `book.allows(sheet, cell, values)`: which values a cell's validation takes;
- `book.charts()`, `book.tables()`, `book.names()`, `book.notes(sheet)`;
- `book.look(sheet, cell)`, `evalkit.same_format`: how a cell looks.

`grade(ITEMS, …)` runs a task's items; a workbook that cannot be opened or
computed fails every one of them.
"""
import copy
import datetime as dt
import os
import posixpath
import re
import tempfile
import warnings
import zipfile
import xml.etree.ElementTree as ET

import openpyxl
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter as letter, range_boundaries
from openpyxl.worksheet.formula import ArrayFormula

from evalkit import Checks, _lo_key, lo_cells, lo_warm, plain_format

warnings.filterwarnings("ignore")  # openpyxl on extensions it does not read

M = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
X14 = "{http://schemas.microsoft.com/office/spreadsheetml/2009/9/main}"
XM = "{http://schemas.microsoft.com/office/excel/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
_PROBED = {}  # {workbook: {changes: values}}, for a process that grades one workbook under several replies
FAR_ROW, FAR_COL = 3000, 400  # where helper formulas go: off every used row and column


def norm(v):
    """A value as people read it: dates as ISO days, text trimmed."""
    if isinstance(v, dt.datetime):
        return v.date().isoformat() if v.time() == dt.time() else v.isoformat()
    if isinstance(v, dt.date):
        return v.isoformat()
    if isinstance(v, str):
        return v.strip() or None
    return v


def same(a, b, tol=0.005):
    """Whether two values read the same: numbers within TOL (half a cent)."""
    a, b = norm(a), norm(b)
    if isinstance(a, (int, float)) and isinstance(b, (int, float)) and not isinstance(a, bool) and not isinstance(b, bool):
        return abs(a - b) <= tol
    return a == b


def cells(ref):
    """The addresses of `A1:B3 D4`, row by row."""
    out = []
    for part in ref.replace("$", "").replace(",", " ").split():
        c1, r1, c2, r2 = range_boundaries(part)
        out += [f"{letter(c)}{r}" for r in range(r1, r2 + 1) for c in range(c1, c2 + 1)]
    return out


def split(addr):
    m = re.fullmatch(r"\$?([A-Z]+)\$?(\d+)", addr)
    return m.group(1), int(m.group(2))


def _bounds(sqref):
    b = [range_boundaries(p) for p in sqref.split()]
    return b, f"{letter(min(x[0] for x in b))}{min(x[1] for x in b)}"


class Book:
    def __init__(self, path):
        self.path = path
        self.wb = openpyxl.load_workbook(path)
        self.z = zipfile.ZipFile(path)
        self.sheets = self.wb.sheetnames
        self._lo, self._xml = {}, {}
        self._probes = _PROBED.setdefault(_lo_key(path), {})
        lo_cells(path, self.sheets[0])  # raises when LibreOffice cannot open it

    # ---- values
    def lo(self, sheet):
        """{address: value} of a sheet's filled cells (missing: empty)."""
        if sheet not in self._lo:
            if sheet not in self.sheets:
                raise AssertionError(f"no sheet {sheet} (there are {self.sheets})")
            self._lo[sheet] = _Grid(lo_cells(self.path, sheet))
        return self._lo[sheet]

    def formula(self, sheet, addr):
        """A cell's formula text, or None."""
        v = self.wb[sheet][addr].value
        v = v.text if isinstance(v, ArrayFormula) else v
        return v if isinstance(v, str) and v.startswith("=") else None

    def warm(self, probes):
        """Make several probes in one LibreOffice start. PROBES are what
        `probe` takes; one that cannot be made is left for its own item."""
        made = {}
        for changes in probes:
            key = repr(sorted(changes.items(), key=str))
            if key in self._probes or key in made:
                continue
            try:
                made[key] = self._changed(changes)
            except Exception:
                continue
        try:
            lo_warm(list(made.values()))
            for key, p in made.items():
                try:
                    self._probes[key] = {s: _Grid(lo_cells(p, s)) for s in self.sheets}
                except RuntimeError:
                    pass
        finally:
            for p in made.values():
                os.unlink(p)

    def rehearse(self, asks):
        """Run the questions once against nothing, to learn which changed
        copies they need, then make all the copies in one LibreOffice start."""
        wanted, real = [], self.probe
        self.probe = lambda changes: (wanted.append(changes), lambda sheet: _Grid())[1]
        for ask in asks:
            try:
                ask()
            except Exception:
                pass  # its own item will say what is wrong
        self.probe = real
        self.warm(wanted)

    def _changed(self, changes):
        """A copy of the workbook with CHANGES made; its path."""
        wb = openpyxl.load_workbook(self.path)
        for ref, v in changes.items():
            sheet, _, addr = ref.rpartition("!")
            ws = wb[sheet.strip("'")]
            if type(ws[addr]).__name__ == "MergedCell":
                raise AssertionError(f"{ref} is inside a merged cell")
            ws[addr].value = v
        fd, p = tempfile.mkstemp(suffix=".xlsx")
        os.close(fd)
        wb.save(p)
        return p

    def probe(self, changes):
        """The workbook after CHANGES ({"Sheet!A1": value or formula}) to a
        copy, recalculated: a function from a sheet to its {address: value}."""
        key = repr(sorted(changes.items(), key=str))
        if key not in self._probes:
            self.warm([changes])
        if key not in self._probes:
            os.unlink(self._changed(changes))  # raises what warm passed over
            raise RuntimeError("LibreOffice could not compute the changed copy")
        return lambda sheet: self._probes[key][sheet]

    def compute(self, sheet, formulas):
        """What each formula gives when typed into SHEET (off its used area)."""
        if not formulas:
            return []
        spots = [f"{letter(FAR_COL + i // 5000)}{FAR_ROW + i % 5000}" for i in range(len(formulas))]
        # A helper that yields empty text or an error still comes back.
        got = self.probe({f"{sheet}!{a}": f for a, f in zip(spots, formulas)})(sheet)
        return [got.get(a) for a in spots]

    # ---- the package
    def rels(self, part):
        p = posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")
        if p not in self.z.namelist():
            return {}
        out = {}
        for r in ET.fromstring(self.z.read(p)):
            t = r.get("Target")
            if r.get("TargetMode") != "External":
                t = t.lstrip("/") if t.startswith("/") else posixpath.normpath(posixpath.join(posixpath.dirname(part), t))
            out[r.get("Id")] = (r.get("Type").rsplit("/", 1)[-1], t)
        return out

    def part(self, sheet):
        wbx = ET.fromstring(self.z.read("xl/workbook.xml"))
        rid = next(s.get(R + "id") for s in wbx.find(M + "sheets") if s.get("name") == sheet)
        return self.rels("xl/workbook.xml")[rid][1]

    def xml(self, sheet):
        if sheet not in self._xml:
            if sheet not in self.sheets:
                raise AssertionError(f"no sheet {sheet} (there are {self.sheets})")
            self._xml[sheet] = ET.fromstring(self.z.read(self.part(sheet)))
        return self._xml[sheet]

    # ---- names and tables
    def names(self):
        """{name: "Sheet!A1:B2"} of the workbook's (and sheets') names."""
        out = {n: d.attr_text.replace("$", "").replace("'", "") for n, d in self.wb.defined_names.items()}
        for ws in self.wb.worksheets:
            for n, d in ws.defined_names.items():
                out.setdefault(n, d.attr_text.replace("$", "").replace("'", ""))
        return out

    def tables(self):
        """{name: dict(sheet, ref, columns, style, first, last)}; first and
        last are its data rows (a totals row left out)."""
        out = {}
        for ws in self.wb.worksheets:
            for t in ws.tables.values():
                _, r1, _, r2 = range_boundaries(t.ref)
                out[t.displayName] = dict(sheet=ws.title, ref=t.ref, columns=[c.name for c in t.tableColumns],
                                          style=t.tableStyleInfo.name if t.tableStyleInfo else None,
                                          first=r1 + 1, last=r2 - (t.totalsRowCount or 0))
        return out

    def _detable(self, f):
        """A formula with Table[Column] written as its range."""
        def sub(m):
            t = next((t for n, t in self.tables().items() if n.lower() == m.group(1).lower()), None)
            if not t or m.group(2) not in t["columns"]:
                return m.group(0)
            c = letter(range_boundaries(t["ref"])[0] + t["columns"].index(m.group(2)))
            return f"'{t['sheet']}'!${c}${t['first']}:${c}${t['last']}"
        return re.sub(r"\b([A-Za-z_][\w.]*)\[([^\[\]#@]+)\]", sub, f)

    # ---- conditional formats
    def rules(self, sheet):
        """The sheet's conditional formats, 2007 and 2010 form: dicts of kind,
        op, formulas, sqref, priority, style (what a hit looks like), attrs."""
        x, out = self.xml(sheet), []
        dxfs = self.wb._differential_styles.styles
        for cf in x.iter(M + "conditionalFormatting"):
            for r in cf.findall(M + "cfRule"):
                d = r.get("dxfId")
                out.append(dict(kind=r.get("type"), op=r.get("operator"), formulas=[f.text or "" for f in r.findall(M + "formula")],
                                sqref=cf.get("sqref"), priority=int(r.get("priority") or 0), stop=r.get("stopIfTrue") == "1",
                                style=_dxf(dxfs[int(d)]) if d is not None and int(d) < len(dxfs) else None, attrs=dict(r.attrib), xml=r))
        for cf in x.iter(X14 + "conditionalFormatting"):
            sq = cf.findtext(XM + "sqref")
            for r in cf.findall(X14 + "cfRule"):
                if r.get("type") == "dataBar" and any(o["kind"] == "dataBar" and o["sqref"] == sq for o in out):
                    continue  # the 2010 half of a data bar already listed
                dx = r.find(X14 + "dxf")
                out.append(dict(kind=r.get("type"), op=r.get("operator"), formulas=[f.text or "" for f in r.findall(XM + "f")],
                                sqref=sq, priority=int(r.get("priority") or 0), stop=r.get("stopIfTrue") == "1",
                                style=_dxf_xml(dx) if dx is not None else None, attrs=dict(r.attrib), xml=r))
        return sorted((r for r in out if r["sqref"]), key=lambda r: r["priority"])

    def lit(self, sheet, addrs, changes=None):
        """{address: [style, …]} of the rules that light each cell up, first
        in priority first. A colour scale, data bars or icons count as lit
        wherever they apply, with the kind as their style. CHANGES, as in
        probe, are made first."""
        addrs, rules, asks = list(addrs), self.rules(sheet), []
        where = []
        for ri, r in enumerate(rules):
            bounds, origin = _bounds(r["sqref"])
            for a in addrs:
                col, row = split(a)
                ci = openpyxl.utils.column_index_from_string(col)
                if not any(c1 <= ci <= c2 and r1 <= row <= r2 for c1, r1, c2, r2 in bounds):
                    continue
                if r["kind"] in ("colorScale", "dataBar", "iconSet"):
                    where.append((ri, a, None))
                    continue
                f = self._hit_formula(r, a, origin)
                asks.append(f)
                where.append((ri, a, len(asks) - 1))
        spots = [f"{letter(FAR_COL + i // 5000)}{FAR_ROW + i % 5000}" for i in range(len(asks))]
        got = self.probe({**(changes or {}), **{f"{sheet}!{s}": f for s, f in zip(spots, asks)}})(sheet) if asks else {}
        out, stopped = {a: [] for a in addrs}, set()
        for ri, a, k in where:  # in priority order
            if a in stopped:
                continue
            r = rules[ri]
            if k is None:
                out[a].append(r["kind"])
            elif got.get(spots[k]) == 1:
                out[a].append(r["style"])
                if r["stop"]:
                    stopped.add(a)
        return out

    def _hit_formula(self, r, a, origin):
        def at(f):
            f = Translator("=" + self._detable(f).lstrip("="), origin=origin).translate_formula(a)[1:]
            return re.sub(r"\b(ROW|COLUMN)\(\)", rf"\1({a})", f)
        k, fs = r["kind"], [at(f) for f in r["formulas"]]
        if k == "cellIs":
            f = fs[0]
            t = {"equal": f"{a}=({f})", "notEqual": f"{a}<>({f})", "greaterThan": f"{a}>({f})", "lessThan": f"{a}<({f})",
                 "greaterThanOrEqual": f"{a}>=({f})", "lessThanOrEqual": f"{a}<=({f})"}.get(r["op"])
            if t is None:
                t = f"AND({a}>=MIN({fs[0]},{fs[1]}),{a}<=MAX({fs[0]},{fs[1]}))"
                t = f"NOT({t})" if r["op"] == "notBetween" else t
        elif k in ("duplicateValues", "uniqueValues"):
            n = "+".join(f"COUNTIF({_abs(p)},{a})" for p in r["sqref"].split())
            t = f'AND({a}<>"",({n}){">1" if k == "duplicateValues" else "=1"})'
        elif k == "aboveAverage":
            above, eq = r["attrs"].get("aboveAverage") != "0", r["attrs"].get("equalAverage") == "1"
            t = f"{a}{'>' if above else '<'}{'=' if eq else ''}AVERAGE({','.join(_abs(p) for p in r['sqref'].split())})"
        elif k == "top10":
            rng, n = ",".join(_abs(p) for p in r["sqref"].split()), r["attrs"].get("rank") or "10"
            if r["attrs"].get("percent") == "1":
                n = f"MAX(1,INT(COUNT({rng})*{n}/100))"
            low = r["attrs"].get("bottom") == "1"
            t = f"AND(ISNUMBER({a}),{a}{'<=' if low else '>='}{'SMALL' if low else 'LARGE'}(({rng}),{n}))"
        elif fs:  # expression, containsText, containsBlanks, timePeriod, … carry their formula
            t = fs[0]
        else:
            raise AssertionError(f"a conditional format of kind {k} without a formula")
        return f"=IFERROR(IF({t},1,0),0)"

    # ---- validations
    def validations(self, sheet):
        x, out = self.xml(sheet), []
        for v in x.iter(M + "dataValidation"):
            out.append(dict(v.attrib, sqref=v.get("sqref"), f1=v.findtext(M + "formula1") or "", f2=v.findtext(M + "formula2") or ""))
        for v in x.iter(X14 + "dataValidation"):
            f = lambda k: (v.findtext(f"{X14}{k}/{XM}f") or "")
            out.append(dict(v.attrib, sqref=v.findtext(XM + "sqref"), f1=f("formula1"), f2=f("formula2")))
        return [v for v in out if v.get("sqref")]

    def validation(self, sheet, addr):
        """The validation on a cell, or None."""
        col, row = split(addr)
        ci = openpyxl.utils.column_index_from_string(col)
        for v in self.validations(sheet):
            if any(c1 <= ci <= c2 and r1 <= row <= r2 for c1, r1, c2, r2 in _bounds(v["sqref"])[0]) and v.get("type", "none") != "none":
                return v
        return None

    def allows(self, sheet, addrs, tries):
        """{address: {value: whether the cell's validation takes it}}; a cell
        without one takes anything, and so does one that raises no alert. TRIES are texts, numbers or dates."""
        asks, out = [], {}
        for a in addrs:
            v = self.validation(sheet, a)
            out[a] = {t: True for t in tries}
            if v is None or v.get("showErrorMessage", "0") not in ("1", "true"):
                continue
            origin = _bounds(v["sqref"])[1]
            at = lambda f: Translator("=" + self._detable(f).lstrip("="), origin=origin).translate_formula(a)[1:] if f else ""
            f1, f2 = at(v["f1"]), at(v["f2"])
            for t in tries:
                lit = _literal(t)
                if v["type"] == "list" and v["f1"].startswith('"'):
                    out[a][t] = str(t).lower() in [s.strip().lower() for s in v["f1"].strip('"').split(",")]
                    continue
                if v["type"] == "list":
                    f = f"COUNTIF({f1},{lit})>0"
                elif v["type"] == "custom":
                    f = re.sub(rf"(?<![A-Z$!:]){re.escape(a)}(?![\d:(])|(?<![A-Z!:])\$?{split(a)[0]}\$?{split(a)[1]}(?![\d:(])", lit, f1)
                else:
                    x = f"LEN({lit})" if v["type"] == "textLength" else lit
                    op = v.get("operator", "between")
                    cmp_ = {"equal": "=", "notEqual": "<>", "greaterThan": ">", "lessThan": "<", "greaterThanOrEqual": ">=", "lessThanOrEqual": "<="}
                    f = f"{x}{cmp_[op]}({f1})" if op in cmp_ else (f"AND({x}>=({f1}),{x}<=({f2}))" if op == "between" else f"OR({x}<({f1}),{x}>({f2}))")
                    f = f"AND(ISNUMBER({x}),{f}{f',{x}=INT({x})' if v['type'] == 'whole' else ''})"
                asks.append((a, t, f"=IFERROR(IF({f},1,0),0)"))
        for (a, t, _), got in zip(asks, self.compute(sheet, [f for _, _, f in asks])):
            out[a][t] = got == 1
        return out

    # ---- notes, charts, looks
    def notes(self, sheet):
        """{address: text} of notes, and of threaded comments."""
        ws, out = self.wb[sheet], {}
        for t, p in self.rels(self.part(sheet)).values():
            if t in ("comments", "threadedComment"):
                for e in ET.fromstring(self.z.read(p)).iter():
                    if e.get("ref") and e.tag.rsplit("}", 1)[-1] in ("comment", "threadedComment"):
                        text = "".join(n.text or "" for n in e.iter() if n.tag.rsplit("}", 1)[-1] in ("t", "text"))
                        out[e.get("ref")] = (out.get(e.get("ref"), "") + " " + text).strip()
        return out

    def charts(self):
        """Every chart on a sheet: dicts of sheet, title, kinds, row (0-based,
        of its top), series [dict(name, cats, vals)] with each of these the
        list of cells it reads, as "Sheet!A1"."""
        out = []
        for sheet in self.sheets:
            for t, d in self.rels(self.part(sheet)).values():
                if t != "drawing":
                    continue
                rel = self.rels(d)
                for anchor in ET.fromstring(self.z.read(d)):
                    ref = next((e.get(R + "id") for e in anchor.iter() if e.tag.endswith("}chart") and e.get(R + "id")), None)
                    if ref is None:
                        continue
                    x = ET.fromstring(self.z.read(rel[ref][1]))
                    local = lambda e: e.tag.rsplit("}", 1)[-1]
                    title = next((e for e in x.iter() if local(e) == "title"), None)
                    plot = next(e for e in x.iter() if local(e) == "plotArea")
                    series = []
                    for s in (e for e in plot.iter() if local(e) == "ser"):
                        got = {}
                        for e in s:
                            k = {"tx": "name", "cat": "cats", "val": "vals", "xVal": "cats", "yVal": "vals"}.get(local(e))
                            f = next((g.text for g in e.iter() if local(g) == "f"), None) if k else None
                            if f:
                                got[k] = self.ref_cells(f)
                        series.append(got)
                    row = next((int(e.text) for e in anchor.iter() if local(e) == "row"), 0)
                    out.append(dict(sheet=sheet, part=rel[ref][1], row=row, kinds=sorted(local(e) for e in plot if local(e).endswith("Chart")), series=series,
                                    title="".join(e.text or "" for e in title.iter() if local(e) in ("t", "v")) if title is not None else ""))
        return out

    def ref_cells(self, f):
        """The cells a reference reads, names and unions resolved."""
        f = self._detable(f.strip().lstrip("="))
        f = f[1:-1] if f.startswith("(") else f
        out = []
        for part in re.split(r",(?=(?:[^']*'[^']*')*[^']*$)", f):
            sheet, _, rng = part.strip().rpartition("!")
            bare = part.split("!")[-1]
            target = next((v for n, v in self.names().items() if n.lower() == bare.lower()), None)
            if target:
                sheet, _, rng = target.rpartition("!")
            out += [f"{sheet.strip(chr(39))}!{a}" for a in cells(rng)]
        return out

    def look(self, sheet, addr):
        """How a cell is dressed: number format, bold, italic, font colour,
        fill, borders, alignment. Equal looks compare equal."""
        c = self.wb[sheet][addr]
        fill = _colour(c.fill.fgColor) if c.fill and c.fill.fill_type else None
        b = c.border
        return dict(format=plain_format(c.number_format), bold=bool(c.font.b), italic=bool(c.font.i), color=_colour(c.font.color) or "000000",
                    fill=fill, border=tuple(getattr(b, s).style if getattr(b, s) else None for s in ("top", "bottom", "left", "right")),
                    align=c.alignment.horizontal or "general")

    def merged(self, sheet):
        return {str(r) for r in self.wb[sheet].merged_cells.ranges}


class _Grid(dict):
    """A sheet's values: g["A1"] of an empty cell is None."""

    def __missing__(self, k):
        return None

    def column(self, col, first=1):
        """[(row, value)] of a column's filled cells, top down."""
        return sorted((split(a)[1], v) for a, v in self.items() if split(a)[0] == col and split(a)[1] >= first)

    def row_of(self, col, value, first=1):
        """The first row where a column holds a value, or None."""
        return next((r for r, v in self.column(col, first) if same(v, value)), None)

    def rows_of(self, col, value, first=1):
        return [r for r, v in self.column(col, first) if same(v, value)]

    def col_of(self, row, value):
        """The first column where a row holds a value, or None."""
        n = openpyxl.utils.column_index_from_string
        return next((c for c in sorted((split(a)[0] for a in self if split(a)[1] == row), key=n) if same(self[f"{c}{row}"], value)), None)


def _abs(ref):
    return ":".join("$" + "$".join(map(str, split(p))) for p in ref.replace("$", "").split(":"))


def _literal(v):
    if isinstance(v, (dt.date, dt.datetime)):
        return f"DATE({v.year},{v.month},{v.day})"
    return '"' + v.replace('"', '""') + '"' if isinstance(v, str) else repr(v)


def _colour(c):
    """A colour as RRGGBB, or its theme or index when it is one."""
    if c is None:
        return None
    if c.type == "rgb" and isinstance(c.rgb, str):
        return c.rgb[-6:].upper()
    if c.type == "theme":
        return {(1, 0.0): "000000", (0, 0.0): "FFFFFF"}.get((c.theme, round(c.tint or 0, 2)), f"theme{c.theme}/{round(c.tint or 0, 2)}")
    if c.type == "indexed":
        return "000000" if c.indexed in (8, 64) else "FFFFFF" if c.indexed == 9 else openpyxl.styles.colors.COLOR_INDEX[c.indexed][-6:]
    return None


def _dxf(d):
    f = d.fill
    fill = (_colour(f.bgColor) if f.bgColor is not None and (f.bgColor.type != "rgb" or f.bgColor.rgb not in ("00000000", None)) else _colour(f.fgColor)) if f else None
    return dict(fill=fill, color=_colour(d.font.color) if d.font else None, bold=bool(d.font and d.font.b))


def _dxf_xml(x):
    col = lambda e: (e.get("rgb") or "")[-6:].upper() or f"theme{e.get('theme')}" if e is not None else None
    b = x.find(f".//{M}font/{M}b")
    return dict(fill=col(x.find(f".//{M}fill//{M}bgColor")), color=col(x.find(f".//{M}font/{M}color")), bold=b is not None and b.get("val") != "0")


# ---- running a task's items
class Items:
    """A task's graded items, in order. `@items("name")` adds a function that
    returns (ok, detail); `kind="stored"` counts it apart."""

    def __init__(self):
        self.all = []

    def __call__(self, name, kind="task"):
        def add(fn):
            assert name not in [n for n, _, _ in self.all], f"two items named {name}"
            self.all.append((name, fn, kind))
            return fn
        return add


def heard(ok, all_there, detail):
    """A reply item's result. Reading prose by pattern misses some right
    wordings, so a failed reply that does hold everything asked for is marked
    for a person to read; rerun.py gives no verdict until they have."""
    return ok, detail if ok or not all_there else f"needs reading: {detail}"


def grade(items, setup):
    """Run SETUP (it opens the workbook), then every item, and print the
    result. When SETUP fails there is no workbook to grade: every item fails."""
    c = Checks()
    try:
        setup()
    except Exception as e:
        c.fail_all([n for n, _, k in items.all if k == "task"], [n for n, _, k in items.all if k == "stored"], f"{type(e).__name__}: {e}")
    for name, fn, kind in items.all:
        c.guard(name, fn, kind)
    c.report()

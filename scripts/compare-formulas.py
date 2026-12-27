#!/usr/bin/env python3
"""compare-formulas.py OLD NEW [SEED [BOOKS]]: two builds of sheets work out the same formulas.

Each made-up workbook has columns of odd values and columns of one formula filled down: the
lookups, sums and counts that look through whole columns, written as Excel writes them to a
file, without results. Both builds convert its sheets to CSV and say what `check` finds, so the
values and why one is unknown are compared. A difference is printed with its workbook's seed
and formula: `compare-formulas.py OLD NEW <seed> 1` makes that one again. Exit status 1 if
there is any. Needs Python alone; nothing goes to the undo history or the cache.
"""
import concurrent.futures, csv, os, random, re, subprocess, sys, tempfile, zipfile
from xml.sax.saxutils import escape

ODD = ["a", "A", "b", "abc", "ABC", "a*", "a~*", "~", "?", "a?c", "ß", "ss", "ẞ", "ς", "σ", "İ", "i", "ı", "é", "E", "æ", "ae",
       "co-op", "coop", "01", "1", "1.0", "1.10", "2.3", "2,3", "1,200", "1e3", "10%", "2024-01-02", "1/2/2024", "Jan 2", "1-2", "12:30", "38.98", "0.5",
       "mars 5", "TRUE", "<5", "=5", "²", "１", "", "k" * 256, True, False, None, None, 0.1 + 0.2, 0.3, 1e-300, 1000, 45293, -3, 0, 5, 5, 7, 1.1,
       1e15 + 1, 1e15, 9e59, ("#N/A",), ("#DIV/0!",)]

# X and Y are cells of the formula's row; A, D and E columns; T a table; W a whole column;
# G a column down to the row, S one from it on; C one cell; N a defined name.
FORMS = """MATCH(X,A,0)|MATCH(X,A,1)|VLOOKUP(X,T,3,FALSE)|VLOOKUP(X,T,2,TRUE)|HLOOKUP(X,T,3,FALSE)|LOOKUP(X,A,D)|INDEX(D,MATCH(X,A,0))|INDEX(E,MATCH(X&Y,A&D,0))
XLOOKUP(X,A,D,"none")|XLOOKUP(X,A,D,"none",0,-1)|XLOOKUP(X,A,D,"none",-1)|XLOOKUP(X,A,D,"none",1,-1)|XMATCH(X,A,2)|XMATCH(X,A,0,-1)|XLOOKUP(X&Y,A&D,E)
COUNTIF(A,X)|COUNTIF(G,X)|COUNTIF(S,X)|COUNTIF(W,X)|COUNTIF(N,X)|COUNTIF(A,">"&X)|COUNTIF(A,"<>"&X)|COUNTIF(A,X&"*")|COUNTIF(A,C)|COUNTIFS(A,X,D,Y)|COUNTIFS(A,X,E,">"&Y)|COUNTIFS(E,">="&Y,E,"<"&Y+7)
SUMIF(A,X,E)|SUMIF(A,X,C)|SUMIF(W,X)|SUMIFS(E,A,X,D,Y)|SUMIFS(E,N,X)|AVERAGEIF(A,X,E)|AVERAGEIFS(E,A,X)|MINIFS(E,A,X)|MAXIFS(E,A,X,D,Y)
SUM(G)|SUM(S)|AVERAGE(G)|MIN(A)|MAX(G)|COUNTA(A)|COUNTBLANK(A)|SUM(N)|SUM(A,D)|SUBTOTAL(9,G)|SUBTOTAL(3,A)|AGGREGATE(9,6,A)|AGGREGATE(14,6,E/(A=X),1)|AGGREGATE(15,6,ROW(A)/(A=X)/(D=Y),1)
RANK(X,E)|RANK.AVG(X,E,1)|LARGE(E,3)|SMALL(A,2)|PERCENTILE(E,0.3)|QUARTILE.EXC(E,1)|MEDIAN(A)|MODE(E)|STDEV(E)|TRIMMEAN(E,0.2)|CORREL(A,E)|TREND(E,D,Y)|FREQUENCY(E,Y)
SUMPRODUCT((A=X)*1)|SUMPRODUCT(--(A=X),E)|SUMPRODUCT((A=X)*(D=Y)*E)|SUMPRODUCT((N=X)*E)|SUMPRODUCT(--(E>Y))|SUMPRODUCT((A=X)*(E>Y))|SUMPRODUCT((A=X)/COUNTIF(A,A))|SUMPRODUCT(E*E*E*E*E*E*(A=X))|SUMPRODUCT(E,E,(A=X)*D*E*E*E)|SUMPRODUCT((A=X)*C)
MAX(IF(A=X,E))|MIN(IF(A=X,IF(D=Y,E)))|SUM(IF(A=X,E,0))|SUM((A=X)*(D=Y)*E)|COUNT(IF(A=X,C))|SMALL(IF(A=X,ROW(A)),2)|TEXTJOIN(",",TRUE,IF(A=X,D,""))|MATCH(1,(A=X)*(D=Y),0)|XLOOKUP(1,(A=X)*(D=Y),E,"none")
LOOKUP(2,1/(A=X),E)|LOOKUP(2,1/(A=X),C)|LOOKUP(2,1/(A=X),5)|LOOKUP(2,1/((A=X)*(D=Y)),E)|LOOKUP(2,1/(N=X),D)|SUM(FILTER(E,A=X,0))|ROWS(UNIQUE(FILTER(D,A=X,0)))|ROWS(UNIQUE(A))|INDEX(SORT(E),ROW())|INDEX(SORTBY(E,D),ROW())
SUM(LEN(A))|SUM(SORT(A))|LET(_xlpm.len,LAMBDA(_xlpm.x,9),SUM(_xlpm.len(A)))|LET(_xlpm.sort,LAMBDA(_xlpm.x,9),SUM(_xlpm.sort(A)))+SUM(SORT(A))|LET(_xlpm.if,LAMBDA(_xlpm.p,_xlpm.q,9),MAX(_xlpm.if(A=X,E)))
LET(_xlpm.row,LAMBDA(_xlpm.p,9),AGGREGATE(14,6,_xlpm.row(E)/(A=X),1))|LET(_xlpm.max,LAMBDA(_xlpm.p,9),_xlpm.max(IF(A=X,E)))|LET(_xlpm.k,X,COUNTIF(A,_xlpm.k))|LET(_xlpm.r,A,SUM(IF(_xlpm.r=X,E)))|LET(_xlpm.countif,LAMBDA(_xlpm.p,_xlpm.q,9),_xlpm.countif(A,X))
SUM(INDEX(E,2):INDEX(E,9))|COUNTIF(INDIRECT("A2:A"&ROW()),X)|SUMIF(A,X,OFFSET(E,1,0))|X/SUM(E)|IFERROR(VLOOKUP(X,T,5,0),"-")|IF(COUNTIF(A,X)>1,"Yes","No")""".replace("\n", "|").split("|")

COLUMNS = 14  # of formulas, from G on


def cell(ref, v):
    if v is None:
        return ""
    if isinstance(v, bool):
        return f'<c r="{ref}" t="b"><v>{int(v)}</v></c>'
    if isinstance(v, tuple):
        return f'<c r="{ref}" t="e"><v>{v[0]}</v></c>'
    if isinstance(v, (int, float)):
        return f'<c r="{ref}"><v>{v!r}</v></c>'
    return f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>'


def formula(r, form, c1, c2, look, last, one, others):
    """The formula of a form as a function of the row it stands in."""
    where = {k: "Other!" if o else "" for k, o in others.items()}

    def at(row):
        def word(m):
            return {
                "X": f"${look}{row}", "Y": f"$E{row}", "A": f"{where['A']}${c1}$2:${c1}${last}", "D": f"{where['D']}${c2}$2:${c2}${last}",
                "E": f"$E$2:$E${last}", "T": f"$A$2:$E${last}", "W": f"{c1}:{c1}", "G": f"{c1}$2:{c1}{row}", "S": f"{c1}{row}:{c1}${last}",
                "C": one, "N": f"keys_{c1}",
            }[m.group()]
        parts = re.split(r'("[^"]*")', form)
        return "".join(p if p.startswith('"') else re.sub(r"\b[XYADETWGSCN]\b", word, p) for p in parts)
    return at


def book(path, seed):
    r = random.Random(seed)
    rows = r.randrange(50, 160)
    last = rows + 1
    data = {}
    for sheet in ("Data", "Other"):
        cols = []
        for c in "ABCD":
            kind = r.choice(["few", "odd", "key", "code", "mixed"])
            pick = {"few": lambda: r.randrange(12), "odd": lambda: r.choice(ODD), "key": lambda: r.choice(["key ", "KEY "]) + str(r.randrange(20)),
                    "code": lambda: f"{r.randrange(1, 40)}.{r.randrange(100):02d}"}
            cols.append([pick[kind if kind != "mixed" else r.choice(["few", "odd", "key"])]() for _ in range(rows)])
        cols.append([round(r.uniform(-50, 50), r.choice([0, 1, 2])) if r.random() < .97 else r.choice([None, 9e59]) for _ in range(rows)])
        data[sheet] = cols
    forms, texts = r.sample(FORMS, COLUMNS), []
    for form in forms:
        c1, c2 = r.sample("ABCD", 2)
        one = r.choice([f"${c2}$2", f"Other!${c2}$3", "$E$2"])
        others = {"A": r.random() < .15, "D": r.random() < .15}
        texts.append((formula(r, form, c1, c2, r.choice([c1, c1, c2]), last, one, others), r.random() < .5))
    sheets = {}
    for sheet, cols in data.items():
        x = ['<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1">']
        x += [cell(f"{c}1", f"head {c}") for c in "ABCDE"] + ["</row>"]
        for row in range(2, last + 1):
            x.append(f'<row r="{row}">')
            x += [cell(f"{c}{row}", cols[i][row - 2]) for i, c in enumerate("ABCDE")]
            if sheet == "Data":
                for j, (text, array) in enumerate(texts):
                    ref = f"{chr(ord('G') + j)}{row}"
                    kind = f' t="array" ref="{ref}"' if array else ""
                    x.append(f'<c r="{ref}"><f{kind}>{escape(text(row))}</f></c>')
            x.append("</row>")
        sheets[sheet] = "".join(x) + "</sheetData></worksheet>"
    rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    main = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    names = "".join(f'<definedName name="keys_{c}">Data!${c}$2:${c}${last}</definedName>' for c in "ABCD")
    parts = {
        "[Content_Types].xml": f'<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="{main}.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="{main}.worksheet+xml"/><Override PartName="/xl/worksheets/sheet2.xml" ContentType="{main}.worksheet+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="{rel}"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Other" sheetId="2" r:id="rId2"/></sheets><definedNames>{names}</definedNames></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{rel}/worksheet" Target="worksheets/sheet2.xml"/></Relationships>',
        "xl/worksheets/sheet1.xml": sheets["Data"], "xl/worksheets/sheet2.xml": sheets["Other"],
    }
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + text)
    return rows, [(form, text(2), array) for form, (text, array) in zip(forms, texts)]


def compare(builds, tmp, seed):
    path = os.path.join(tmp, f"b{seed}.xlsx")
    rows, forms = book(path, seed)
    env = dict(os.environ, SHEETS_UNDO="off", SHEETS_CACHE="off", SHEETS_CACHE_DIR=os.path.join(tmp, "cache"))
    got, said = [], []
    for i, build in enumerate(builds):
        out = os.path.join(tmp, f"b{seed}-{i}.csv")
        run = subprocess.run([build, "convert", path, out, "--leave-out-unknown"], text=True, capture_output=True, env=env)
        if "unknown flag" in run.stderr:  # a build that left them out unasked
            run = subprocess.run([build, "convert", path, out], text=True, capture_output=True, env=env)
        if run.returncode:
            return rows, 0, [f"seed {seed}: convert failed with {build}: {(run.stdout + run.stderr)[-300:]}"]
        with open(out, encoding="utf-8-sig", newline="") as f:
            got.append(list(csv.reader(f)))
        run = subprocess.run([build, "check", path, "--json"], text=True, capture_output=True, env=env)
        said.append(run.stdout + run.stderr)
        os.remove(out)
    os.remove(path)
    bad, known = [], 0
    for j, (form, text, array) in enumerate(forms):
        apart = []
        for row, (a, b) in enumerate(zip(*got), 1):
            a, b = (x[6 + j] if len(x) > 6 + j else "" for x in (a, b))
            known += row > 1 and a != ""
            if a != b:
                apart.append(f"row {row}: {a!r}, now {b!r}")
        if apart:
            bad.append(f"seed {seed}, {form}{' (array)' if array else ''}, in row 2 ={text}\n  {len(apart)} rows; " + "; ".join(apart[:3]))
    if not bad and said[0] != said[1]:
        for a, b in zip(said[0].splitlines(), said[1].splitlines()):
            if a != b:
                bad.append(f"seed {seed}: check says\n  {a.strip()[:300]}\n  {b.strip()[:300]}")
                break
        else:
            bad.append(f"seed {seed}: check says more or less than before")
    return rows, known, bad


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    builds = [os.path.abspath(p) for p in sys.argv[1:3]]
    seed = int(sys.argv[3]) if len(sys.argv) > 3 else 1
    books = int(sys.argv[4]) if len(sys.argv) > 4 else 200
    cells = known = differ = 0
    with tempfile.TemporaryDirectory() as tmp, concurrent.futures.ThreadPoolExecutor(4) as pool:
        for rows, k, bad in pool.map(lambda s: compare(builds, tmp, s), range(seed, seed + books)):
            cells, known, differ = cells + rows * COLUMNS, known + k, differ + bool(bad)
            for line in bad:
                print(line)
    print(f"{books} workbooks, {cells} formulas, {known} with a result: {differ} workbooks differ")
    sys.exit(1 if differ else 0)


main()

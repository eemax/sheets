"""What sheets costs on large files: processor time and peak memory, command by command.

    python3 scripts/measure.py [BINARY] [--save NAME] [--against NAME] [--only WORDS] [--slow] [--list]

BINARY is a build of sheets (by default one made now from this checkout). The
files are made up, once, under ~/sheets-evals/quick/files (some 60 MB): a small
table, one of 20,000 and one of 200,000 rows by 12 columns, as CSV, as a plain
workbook, styled, and with 20,000 formulas. Every command runs on a copy, with
a cache of its own: empty, but for the rows that say "again", which run on a
file already read once.

--save keeps the run as NAME; --against prints it beside a kept one (by default
"before", which is main as it was on 2026-12-23). Processor time is user and
system together, so other work on the machine blurs it less than it does the
clock; still, measure with nothing heavy beside it. --slow adds what takes a
large file through the full editor.
"""

import argparse
import concurrent.futures
import datetime
import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

HOME = Path(os.environ.get("SHEETS_QUICK", "~/sheets-evals/quick")).expanduser()
FILES, RUNS = HOME / "files", HOME / "runs"
REPO = Path(__file__).resolve().parent.parent
HEAD = ["Order", "Date", "Region", "Product", "Units", "Price", "Amount", "Discount", "Paid", "Rep", "Note", "Code"]
SIZES = {"small": 10, "mid": 20_000, "big": 200_000}


def rows(n):
    rnd = random.Random(7)
    day = datetime.date(2024, 1, 1)
    regions = ["North", "South", "East", "West", "Översikt"]
    for i in range(n):
        units, price = rnd.randint(1, 400), rnd.randint(100, 99999) / 100
        note = rnd.choice(["", "", "", "call back", 'said "yes", twice', "late, again", "ok"])
        yield [i + 1, day + datetime.timedelta(days=rnd.randint(0, 900)), rnd.choice(regions), f"Product {rnd.randint(1, 900)}", units,
               price, round(units * price, 2), rnd.randint(0, 30) / 100, rnd.random() < 0.7, f"Rep {rnd.randint(1, 60)}", note, f"{rnd.randint(0, 99999):05d}"]


def make_csv(at, n):
    import csv

    with open(at, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, lineterminator="\n")
        w.writerow(HEAD)
        for r in rows(n):
            r[1], r[7], r[8] = r[1].isoformat(), f"{round(r[7] * 100)}%", "TRUE" if r[8] else "FALSE"
            w.writerow(r)


MAKE_XLSX = """
import sys
sys.path.insert(0, sys.argv[1])
import measure, xlsxwriter
at, n, kind = sys.argv[2], int(sys.argv[3]), sys.argv[4]
b = xlsxwriter.Workbook(at, {"constant_memory": kind == "plain"})
s = b.add_worksheet("Data")
date, pct = b.add_format({"num_format": "yyyy-mm-dd"}), b.add_format({"num_format": "0%"})
looks = [None] * 12
looks[1], looks[7] = date, pct
head = None
if kind == "styled":
    head = b.add_format({"bold": True, "font_color": "white", "bg_color": "#1F3864", "border": 1})
    edge = {"border": 1, "border_color": "#D9D9D9"}
    looks = [b.add_format({**edge, **x}) for x in [{}, {"num_format": "yyyy-mm-dd"}, {}, {}, {"num_format": "#,##0"}, {"num_format": "#,##0.00"}, {"num_format": "#,##0.00;(#,##0.00)"}, {"num_format": "0%"}, {}, {}, {"text_wrap": True}, {}]]
    s.freeze_panes(1, 0)
    s.set_column(0, 11, 14)
s.write_row(0, 0, measure.HEAD, head)
for i, r in enumerate(measure.rows(n), 1):
    for c, v in enumerate(r):
        if c == 1:
            s.write_datetime(i, c, v, looks[c])
        elif c == 6 and kind == "formulas" and i <= 20000:
            s.write_formula(i, c, f"=E{i+1}*F{i+1}", looks[c], r[4] * r[5])
        elif v == "":
            s.write_blank(i, c, None, looks[c])
        else:
            s.write(i, c, v, looks[c])
if kind == "styled":
    s.conditional_format(1, 0, n, 11, {"type": "formula", "criteria": "=MOD(ROW(),2)=0", "format": b.add_format({"bg_color": "#F2F2F2"})})
if kind == "formulas":
    t = b.add_worksheet("Summary")
    sums = dict.fromkeys(["North", "South", "East", "West"], 0)
    for r in measure.rows(n):
        if r[2] in sums:
            sums[r[2]] += r[4] * r[5] if r[0] <= 20000 else r[6]
    for i, r in enumerate(["North", "South", "East", "West"]):
        t.write(i, 0, r)
        t.write_formula(i, 1, f"=SUMIFS(Data!G:G,Data!C:C,A{i+1})", None, sums[r])
b.close()
"""


def make(at, n, kind):
    tmp = at.with_name(f"making-{os.getpid()}-{at.name}")
    if kind == "csv":
        make_csv(tmp, n)
    else:
        subprocess.run(["uv", "run", "--no-project", "--with", "xlsxwriter", "python", "-c", MAKE_XLSX, str(REPO / "scripts"), str(tmp), str(n), kind], check=True)
    os.replace(tmp, at)


def files():
    FILES.mkdir(parents=True, exist_ok=True)
    todo = []
    for size, n in SIZES.items():
        for kind in ("csv", "plain", "styled", "formulas"):
            at = FILES / (f"{size}.csv" if kind == "csv" else f"{size}-{kind}.xlsx")
            if not at.exists():
                todo.append((at, n, kind))
    if todo:
        print(f"making {len(todo)} files in {FILES}, once", file=sys.stderr)
        with concurrent.futures.ThreadPoolExecutor(4) as pool:
            list(pool.map(lambda t: make(*t), todo))


# name, file, arguments ({} is the copy, {o} a file to write), stdin, and:
# again (on a file read before), slow (only with --slow).
def commands():
    out = []

    def add(name, file, args, stdin="", **kw):
        out.append(dict(name=name, file=file, args=args, stdin=stdin, **kw))

    add("version", "small.csv", ["--version"])
    for size in SIZES:
        n, mid = SIZES[size], SIZES[size] // 2 + 1
        c, x = f"{size}.csv", f"{size}-plain.xlsx"
        row = "\t".join(["9", "2026-01-02", "North", "Product 1", "3", "2.50", "7.50", "5%", "TRUE", "Rep 1", "new", "00012"]) + "\n"
        ten = "\n".join(f"set {size}!E{i} {i}" for i in range(2, 12)) + "\n"
        for f, s in ((c, size), (x, "Data")):
            kind = "csv" if f == c else "xlsx"
            sql = f"select Region, sum(Amount) from {s if size == 'small' or kind == 'xlsx' else size} group by Region"
            add(f"{size} {kind} info", f, ["info", "{}"])
            add(f"{size} {kind} peek", f, ["peek", "{}"])
            add(f"{size} {kind} read ten rows", f, ["read", "{}", f"{s}!A{mid}:L{min(mid + 9, n + 1)}"])
            add(f"{size} {kind} read ten rows, again", f, ["read", "{}", f"{s}!A{mid}:L{min(mid + 9, n + 1)}"], again=True)
            add(f"{size} {kind} query", f, ["query", "{}", sql])
            add(f"{size} {kind} find", f, ["find", "{}", "Product 77"])
            add(f"{size} {kind} lint", f, ["lint", "{}"])
            add(f"{size} {kind} diff", f, ["diff", "{}", "{other}"])
            slow = size == "big" and kind == "xlsx"
            add(f"{size} {kind} set a cell", f, ["set", "{}", f"{s}!E5", "7"])
            add(f"{size} {kind} add a row", f, ["write", "{}", s, "--append"], row)
            add(f"{size} {kind} insert a column", f, ["cols", "insert", "{}", f"{s}!C"], slow=slow)
            add(f"{size} {kind} sort", f, ["sort", "{}", s, "Amount:desc"], slow=kind == "xlsx" and size != "small")
            add(f"{size} {kind} replace", f, ["replace", "{}", "Product 77", "Thing 77"], slow=slow)
            add(f"{size} {kind} do ten edits", f, ["do", "{}"], ten.replace(size + "!", s + "!"), slow=slow)
        add(f"{size} csv to xlsx", c, ["convert", "{}", "{o}.xlsx"])
        add(f"{size} xlsx to csv", x, ["convert", "{}", "{o}.csv"])
        add(f"{size} xlsx check", x, ["check", "{}"])
        for kind in ("plain", "styled"):
            add(f"{size} {kind} render", f"{size}-{kind}.xlsx", ["render", "{}", f"Data!A1:L{min(30, n)}", "-o", "{o}.png"])
        add(f"{size} styled info", f"{size}-styled.xlsx", ["info", "{}"])
        for what, args in (("info", ["info", "{}"]), ("check", ["check", "{}"]), ("set a cell", ["set", "{}", "Data!E5", "7"])):
            add(f"{size} formulas {what}", f"{size}-formulas.xlsx", args)
        add(f"{size} styled style a column", f"{size}-styled.xlsx", ["style", "{}", "Data!E:E", "bold"], slow=size == "big")
    return out


def run(binary, cmd):
    with tempfile.TemporaryDirectory(dir=HOME) as tmp:
        src = FILES / cmd["file"]
        copy, other = f"{tmp}/{src.name}", f"{tmp}/other{src.suffix}"
        if src.name.startswith(("small.", "mid.", "big.")) or "{}" in cmd["args"]:
            shutil.copyfile(src, copy)
        if "{other}" in cmd["args"]:
            shutil.copyfile(src, other)
            if src.suffix == ".csv":  # one cell differs
                b = Path(other).read_bytes()
                Path(other).write_bytes(b.replace(b"Product", b"Produce", 3))
        env = {**os.environ, "SHEETS_CACHE_DIR": f"{tmp}/cache"}
        args = [binary] + [a.replace("{other}", other).replace("{o}", f"{tmp}/out").replace("{}", copy) for a in cmd["args"]]
        for _ in range(2 if cmd.get("again") else 1):
            with open(f"{tmp}/in", "w") as f:
                f.write(cmd["stdin"])
            with open(f"{tmp}/in") as i, open(f"{tmp}/said", "w") as o:
                t = time.time()
                p = subprocess.Popen(args, stdin=i, stdout=o, stderr=o, env=env)
                _, code, use = os.wait4(p.pid, 0)
                p.returncode = os.waitstatus_to_exitcode(code)
                t = time.time() - t
        said = Path(f"{tmp}/said").read_text(errors="replace")
    mb = use.ru_maxrss / (1 << 20 if sys.platform == "darwin" else 1 << 10)
    return dict(cpu=use.ru_utime + use.ru_stime, mb=mb, clock=t, code=p.returncode, said=said[-300:])


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("binary", nargs="?")
    ap.add_argument("--save")
    ap.add_argument("--against", default="before")
    ap.add_argument("--only", help="the rows with these words in their name")
    ap.add_argument("--slow", action="store_true")
    ap.add_argument("--list", action="store_true")
    ap.add_argument("--not", dest="without", help="leave out the rows with any of these words, by | (csv set|sort)")
    ap.add_argument("-v", action="store_true", help="say what a command that failed said")
    args = ap.parse_args()
    todo = [c for c in commands() if (args.slow or not c.get("slow")) and all(w in c["name"] for w in (args.only or "").split())
            and not (args.without and re.search(args.without, c["name"]))]
    if args.list:
        return print("\n".join(f"{c['name']:36} {' '.join(c['args'])}" for c in todo))
    files()
    binary = args.binary and os.path.abspath(args.binary)
    if not binary:
        binary = str(HOME / "bin" / "sheets-now")
        subprocess.run(["go", "build", "-o", binary, "./cmd/sheets"], cwd=REPO, check=True)
    RUNS.mkdir(parents=True, exist_ok=True)
    kept = RUNS / f"{args.against}.json"
    was = json.loads(kept.read_text()) if kept.exists() else {}
    run(binary, commands()[0])  # the first start of a new binary is checked by the system
    got = {}
    print(f"{'':38}{args.against:>20}{'now':>20}\n{'':38}{'cpu s':>11}{'MB':>9}{'cpu s':>11}{'MB':>9}")
    for c in todo:
        # A short command is measured over more runs: the middle one counts.
        rs = [run(binary, c)]
        while len(rs) < 5 and sum(r["cpu"] for r in rs) < 0.6:
            rs.append(run(binary, c))
        r = sorted(rs, key=lambda r: r["cpu"])[len(rs) // 2]
        got[c["name"]] = {k: r[k] for k in ("cpu", "mb", "clock", "code")}
        w = was.get(c["name"])
        old = f"{w['cpu']:11.3f}{w['mb']:9.0f}" if w else f"{'':20}"
        less = f"   {w['cpu'] / max(r['cpu'], 1e-3):5.1f}x" if w else ""
        print(f"{c['name']:38}{old}{r['cpu']:11.3f}{r['mb']:9.0f}{less}{'   exit ' + str(r['code']) if r['code'] else ''}", flush=True)
        if r["code"] and args.v:
            print("    " + r["said"].strip().replace("\n", "\n    "))
    if args.save:
        out = RUNS / f"{args.save}.json"
        old = json.loads(out.read_text()) if out.exists() else {}
        out.write_text(json.dumps({**old, **got}, indent=1))


if __name__ == "__main__":
    main()

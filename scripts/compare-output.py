"""Hold a build of sheets to another: the same output, files and pictures.

    python3 scripts/compare-output.py OLD NEW FOLDER [FOLDER ...] [--books 100] [--csvs 200] [--seed 1] [--jobs 4]

Both builds look at a sample of the folders' workbooks and CSV files (info,
peek, read, find, query, check, lint, convert, render): what they print, their
exit code and every file they write have to be the same, to the byte (of an
.xlsx, each part's). Then both make the same random edits on made-up CSV files,
odd ones among them, as commands of their own and in one sheets do. It prints
what differs, and exits 1 when anything does. compare-builds.py does the edits
of workbooks.
"""

import argparse
import concurrent.futures
import json
import os
import random
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from pathlib import Path

ap = argparse.ArgumentParser()
ap.add_argument("old")
ap.add_argument("new")
ap.add_argument("folders", nargs="*")
ap.add_argument("--books", type=int, default=100)
ap.add_argument("--csvs", type=int, default=200)
ap.add_argument("--large", type=int, default=8, help="made-up large workbooks to draw parts of")
ap.add_argument("--seed", type=int, default=1)
ap.add_argument("--jobs", type=int, default=4)
args = ap.parse_args()
CLOCK = re.compile(r"\(\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\)")  # when an edit undone was made
BUILDS = [os.path.abspath(args.old), os.path.abspath(args.new)]


def run(binary, cmd, tmp, stdin=""):
    try:
        p = subprocess.run([binary, *cmd], input=stdin.encode(), capture_output=True, timeout=120, cwd=tmp,
                           env={**os.environ, "SHEETS_CACHE_DIR": f"{tmp}/.cache"})
        return p.returncode, *(CLOCK.sub("(when)", b.decode(errors="replace")) for b in (p.stdout, p.stderr))
    except subprocess.TimeoutExpired:
        return -1, "", "no answer in 120 s"


def content(p):
    if p.suffix in (".xlsx", ".xlsm"):
        try:
            z = zipfile.ZipFile(p)
            return {n: z.read(n) for n in z.namelist() if not n.startswith("docProps/")}
        except zipfile.BadZipFile:
            pass
    return p.read_bytes()


def left(tmp):
    return {p.name: content(p) for p in sorted(Path(tmp).iterdir()) if p.is_file()}


def any_order(said):
    code, out, err = said
    try:
        told = json.loads(out)
        told["findings"] = sorted(json.dumps(f) for f in told.get("findings") or [])
        return code, told, err
    except (ValueError, AttributeError):
        return code, sorted(out.split("\n")), err


def compare(name, cmds, files):
    """Runs cmds, one after the other, with each build in a folder of its own."""
    out = []
    with tempfile.TemporaryDirectory() as a, tempfile.TemporaryDirectory() as b:
        for tmp in (a, b):
            for to, data in files.items():
                Path(tmp, to).write_bytes(data)
        for cmd, stdin in cmds:
            said = [run(binary, cmd, tmp, stdin) for binary, tmp in zip(BUILDS, (a, b))]
            fa, fb = left(a), left(b)
            what = ""
            if cmd[0] in ("lint", "check") and any_order(said[0]) == any_order(said[1]):
                said[0] = said[1]  # before 2026-12-23 findings on one cell came in any order
            if said[0] != said[1]:
                what = f"    old: {said[0]}\n    new: {said[1]}"
            elif fa != fb:
                for f in sorted(set(fa) | set(fb)):
                    if fa.get(f) != fb.get(f):
                        x, y = fa.get(f), fb.get(f)
                        if isinstance(x, dict) and isinstance(y, dict):
                            f += " " + ", ".join(n for n in sorted(set(x) | set(y)) if x.get(n) != y.get(n))
                            x = y = b""
                        i = next((i for i, (p, q) in enumerate(zip(x or b"", y or b"")) if p != q), 0)
                        what += f"    {f} differs from byte {i}:\n    old {(x or b'')[max(i - 30, 0):i + 50]!r}\n    new {(y or b'')[max(i - 30, 0):i + 50]!r}\n"
            if what:
                out.append(f"{name}: sheets {' '.join(cmd)}\n{what[:1500]}")
                break
    return len(cmds), out


def looked_at(p):
    f = "book" + p.suffix.lower()
    sheet = "book" if p.suffix.lower() != ".xlsx" else ""
    cmds = [["info", f], ["info", f, "--json"], ["peek", f], ["peek", f, "--json"], ["read", f], ["read", f, "--json", "--limit", "500"], ["read", f, "A3:D9"],
            ["find", f, "a"], ["lint", f], ["lint", f, "--json"], ["query", f], ["query", f, "select * from " + (sheet or "Sheet1") + " limit 5", "--json"]]
    if p.suffix.lower() == ".xlsx":
        cmds += [["check", f], ["check", f, "--json"], ["convert", f, "out.csv"], ["render", f, "-o", "a.png"], ["render", f, "B2:H20", "-o", "b.png"], ["render", f, "-o", "c.html"]]
    else:
        cmds += [["convert", f, "out.xlsx"], ["convert", f, "out.tsv"]]
    return compare(str(p), [(c, "") for c in cmds], {f: p.read_bytes()})


def drawn(seed):
    """Pictures from the top, the middle and the end of a made-up large workbook:
    from 256 KB on only the rows drawn are opened, and where the scanner's buffer
    ends within a row depends on how wide the rows are."""
    rnd = random.Random(seed)
    cols = rnd.choice([3, 12, 40, 150, 400])
    rows = max(60, 120_000 // cols)
    lines = [",".join(f"H{c}" for c in range(cols))]
    lines += [",".join(rnd.choice([str(rnd.randint(1, 10**9)), f"word {rnd.randint(1, 99999)}", f"{rnd.random():.4f}"]) for _ in range(cols)) for _ in range(rows - 1)]
    with tempfile.TemporaryDirectory() as tmp:
        Path(tmp, "big.csv").write_text("\n".join(lines) + "\n")
        run(BUILDS[0], ["convert", "big.csv", "big.xlsx"], tmp)
        data = Path(tmp, "big.xlsx").read_bytes()
    at = [1, rows - 9, rows + 5] + [rnd.randint(1, rows) for _ in range(12)]
    return compare(f"made-up workbook {seed} of {rows} rows by {cols}", [(["render", "big.xlsx", f"A{r}:H{r + rnd.randint(0, 12)}", "-o", f"{i}.html"], "") for i, r in enumerate(at)], {"big.xlsx": data})


KINDS = [["1", "2", "30"], ["1.50", "2.25", "3.00"], ["1,200", "3,400", "50"], ["$5.50", "$1,200.00"], ["12%", "5%", "7.5%"], ["2026-01-02", "2026-03-04"],
         ["2026-01-02 10:30", "10:30"], ["ann", "Bob", "b, c", 'say "x"', "two\nlines", "Örn"], ["TRUE", "true", "FALSE"], ["007", "x", "", "1e3", "+5"], ["3,5", "4,25"], ["", "9", ""]]


def made_up(rnd):
    sep = rnd.choice([",", ",", ",", ";", "\t", "|"])
    nl = rnd.choice(["\n", "\n", "\r\n"])
    cols = [rnd.choice(KINDS) for _ in range(rnd.randint(1, 6))]
    lines = [sep.join(f"H{i}" for i in range(len(cols)))] if rnd.random() < 0.8 else []
    for _ in range(rnd.randint(0, 25)):
        fields = [rnd.choice(k) for k in cols]
        if rnd.random() < 0.08:
            fields = fields[: rnd.randint(0, len(fields))] + ["extra"] * rnd.randint(0, 2)
        quote = rnd.random() < 0.05
        lines.append(sep.join('"' + v.replace('"', '""') + '"' if quote or any(c in v for c in sep + '"\n') else v for v in fields))
    text = nl.join(lines) + rnd.choice([nl, nl, "", nl * 3])
    enc = rnd.choice(["utf-8"] * 5 + ["utf-8-sig", "utf-16", "cp1252"])
    return text.encode(enc, errors="replace")


def edits(rnd):
    out = []
    for _ in range(rnd.randint(1, 5)):
        cell = f"{rnd.choice('ABCDEFG')}{rnd.randint(1, 30)}"
        v = rnd.choice(["7", "1.5", "2.10", "1,300", "$9.99", "15%", "2026-05-06", "11:45", "word", "TRUE", "", "'007", "a,b", 'q"q', "=SUM(A2:A9)", "=ROUND(B{r}*1.1,2)", "Ω"])
        n = rnd.randint(1, 20)
        out.append(rnd.choice([
            lambda: (["set", "f.csv", cell, v], ""),
            lambda: (["set", "f.csv", f"C{n}:C{n + 4}", v], ""),
            lambda: (["write", "f.csv", "f", "--append"], "\t".join(rnd.choice(rnd.choice(KINDS)).replace("\n", " ") for _ in range(rnd.randint(1, 5))) + "\n"),
            lambda: (["write", "f.csv", cell], "1\t2026-01-01\n=1+2\tx\n"),
            lambda: (["rows", "insert", "f.csv", f"f!{n}"], ""),
            lambda: (["rows", "delete", "f.csv", f"f!{n}:{n + 1}"], ""),
            lambda: (["cols", rnd.choice(["insert", "delete"]), "f.csv", f"f!{cell[0]}"], ""),
            lambda: (["sort", "f.csv", "f", rnd.choice(["A", "B:desc", "H0"])], ""),
            lambda: (["replace", "f.csv", rnd.choice(["1", "a", "5"]), rnd.choice(["2", "", "b"])], ""),
            lambda: (["clear", "f.csv", f"f!{cell}:G{n + 10}"], ""),
            lambda: (["copy", "f.csv", "f!A2:B4", f"f!{cell}"], ""),
            lambda: (["move", "f.csv", "f!A2:B4", f"f!{cell}"], ""),
            lambda: (["undo", "f.csv"], ""),
        ])())
    return out


def edited(seed):
    rnd = random.Random(seed)
    data, cmds = made_up(rnd), edits(rnd)
    n, out = compare(f"made-up CSV {seed}", cmds + [(["read", "f.csv"], "")], {"f.csv": data})
    steps = [" ".join("'" + a.replace("'", "'\\''") + "'" for a in c if a != "f.csv") for c, stdin in cmds if not stdin and c[0] != "undo"]
    m, more = compare(f"made-up CSV {seed}", [(["do", "f.csv"], "\n".join(s for s in steps if "\n" not in s) + "\n")], {"f.csv": data})
    return n + m, out + more


found = sorted(p for f in args.folders for p in Path(f).expanduser().rglob("*") if p.suffix.lower() in (".xlsx", ".csv", ".tsv") and not p.name.startswith("~$"))
books = random.Random(args.seed).sample(found, min(args.books, len(found)))
ran = differ = 0
with concurrent.futures.ThreadPoolExecutor(args.jobs) as pool:
    jobs = [pool.submit(looked_at, p) for p in books] + [pool.submit(edited, args.seed * 100000 + i) for i in range(args.csvs)] + [pool.submit(drawn, args.seed * 100000 + i) for i in range(args.large)]
    for j in jobs:
        n, out = j.result()
        ran += n
        differ += len(out)
        if out:
            print("\n".join(out), flush=True)
print(f"{ran} commands run with both builds over {len(books)} files, {args.csvs} made-up CSVs and {args.large} made-up workbooks: {differ} differ")
sys.exit(1 if differ else 0)

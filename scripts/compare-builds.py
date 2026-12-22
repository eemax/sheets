"""Compare two builds of sheets on real workbooks, edit by edit.

    python3 scripts/compare-builds.py OLD NEW FOLDER [--books 60] [--seed 1] [--jobs 4]

Takes a sample of FOLDER's .xlsx files. On a copy of each it makes the same
edits with the OLD build, with NEW, and with NEW's full editor
(SHEETS_STREAM=never): a row and a column inserted in the middle of the
largest sheet and just below its first row, a row typed below it, a row
appended, and a column added to its Excel table. Then NEW reads each pair:

  - editors: NEW's two editors left different workbooks. Always a bug.
  - builds: OLD and NEW left different workbooks, or one refused. Read them:
    each should be a change that was meant.

A difference is a formula, value or number format (sheets diff). It prints
each with its first lines, and a count; it exits 1 when the editors differ.
No undo history is kept.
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
from pathlib import Path

ap = argparse.ArgumentParser()
ap.add_argument("old")
ap.add_argument("new")
ap.add_argument("folder")
ap.add_argument("--books", type=int, default=60)
ap.add_argument("--seed", type=int, default=1)
ap.add_argument("--jobs", type=int, default=4)
args = ap.parse_args()
OLD, NEW = os.path.abspath(args.old), os.path.abspath(args.new)


def run(binary, *cmd, stdin="", **env):
    try:
        p = subprocess.run([binary, *cmd], input=stdin, capture_output=True, text=True, timeout=60, env={**os.environ, **env})
        return p.returncode, p.stdout, p.stderr
    except subprocess.TimeoutExpired:
        return -1, "", "no answer in 60 s"


def quoted(sheet):
    return "'" + sheet.replace("'", "''") + "'"


def edits(book):
    code, out, _ = run(NEW, "info", str(book), "--json")
    if code:
        return []
    best = None
    for s in json.loads(out).get("sheets") or []:
        m = re.search(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", s.get("used") or "")
        if m and int(m[4] or m[2]) > int(m[2]) and (best is None or int(m[4]) > best[2]):
            best = (s, int(m[2]), int(m[4]), m[1])
    if best is None:
        return []
    s, first, last, col = best
    at = quoted(s["name"]) + "!"
    mid = (first + last) // 2 + 1
    out = [
        ("rows insert", ["rows", "insert", None, f"{at}{mid}"], ""),
        ("rows insert below the first", ["rows", "insert", None, f"{at}{first + 1}"], ""),
        ("cols insert", ["cols", "insert", None, f"{at}B"], ""),
        ("typed below", ["set", None, f"{at}{col}{last + 1}", "7", f"{at}B{last + 1}", "8"], ""),
        ("appended", ["write", None, s["name"], "--append"], "x\t5\t6\n"),
    ]
    for t in s.get("regions") or []:
        if t.get("excel_table"):
            out.append(("table column", ["cols", "insert", None, f"{t['excel_table']}[Compared]"], ""))
            break
    return out


def compare(book):
    found = []
    with tempfile.TemporaryDirectory() as tmp:
        env = {"SHEETS_UNDO": "off"}
        for name, cmd, stdin in edits(book):
            left = {}
            for who, binary, extra in (("old", OLD, {}), ("new", NEW, {}), ("full", NEW, {"SHEETS_STREAM": "never"})):
                copy = f"{tmp}/{who}.xlsx"
                shutil.copyfile(book, copy)
                code, _, err = run(binary, *[copy if c is None else c for c in cmd], stdin=stdin, **env, **extra)
                left[who] = (copy, code, err.strip().replace(copy, "BOOK"))
            for kind, a, b in (("editors", "new", "full"), ("builds", "old", "new")):
                (fa, ca, ea), (fb, cb, eb) = left[a], left[b]
                if ca or cb:
                    same, what = (ca, ea) == (cb, eb), f"{a}: {ea or 'done'}\n{b}: {eb or 'done'}"
                else:
                    code, what, err = run(NEW, "diff", fa, fb, "--exit-code", "--limit", "4", **env)
                    same, what = code == 0, (what + err).replace(tmp + "/", "")
                found.append((kind, name, same, what))
    return book, found


books = sorted(p for p in Path(args.folder).expanduser().rglob("*.xlsx") if not p.name.startswith("~$"))
books = random.Random(args.seed).sample(books, min(args.books, len(books)))
count = {"editors": [0, 0], "builds": [0, 0]}
with concurrent.futures.ThreadPoolExecutor(args.jobs) as pool:
    for book, found in pool.map(compare, books):
        for kind, name, same, what in found:
            count[kind][0] += 1
            if not same:
                count[kind][1] += 1
                print(f"{kind}: {book.name}: {name}")
                print("\n".join("    " + line for line in what.strip().splitlines()[:8]))
for kind, (n, differ) in count.items():
    print(f"{kind}: {n} edits compared, {differ} differ")
sys.exit(1 if count["editors"][1] else 0)

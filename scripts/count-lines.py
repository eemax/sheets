"""Count what a build of sheets says on real workbooks, against another build.

    python3 scripts/count-lines.py OLD NEW FOLDER [--books 200] [--seed 1] [--read 20]

On a copy of each of a sample of FOLDER's .xlsx files it makes everyday edits
with both builds: a value changed, a row and a column put in amid the largest
sheet, a row put in before its last, a row appended like the last, a row typed
below (also with a sheet added that sums the list up), a column typed beside, a sheet copied. It counts each kind of `to
finish:` line by edit, tells how many edits print more lines than with OLD,
says after how many the lines' own commands leave nothing more to finish, and
prints a sample of the lines to read: one that is usually noise should go.
"""
import argparse, collections, concurrent.futures, json, os, random, re, shutil, subprocess, tempfile
from pathlib import Path

ap = argparse.ArgumentParser()
ap.add_argument("old"); ap.add_argument("new"); ap.add_argument("folder")
ap.add_argument("--books", type=int, default=200)
ap.add_argument("--seed", type=int, default=1)
ap.add_argument("--jobs", type=int, default=4)
ap.add_argument("--read", type=int, default=20)
args = ap.parse_args()
OLD, NEW = os.path.abspath(args.old), os.path.abspath(args.new)
ENV = {**os.environ, "SHEETS_UNDO": "off"}


def run(b, *cmd, stdin="", cwd=None):
    try:
        p = subprocess.run([b, *cmd], input=stdin, capture_output=True, text=True, timeout=60, env=ENV, cwd=cwd)
        return p.returncode, p.stdout, p.stderr
    except subprocess.TimeoutExpired:
        return -1, "", ""


def col(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def edits(book):
    code, out, _ = run(NEW, "info", book, "--json")
    if code:
        return []
    info = json.loads(out)
    s = max(info["sheets"], key=lambda s: s.get("cells", 0) or 0)
    m = re.match(r"([A-Z]+)(\d+)(?::([A-Z]+)(\d+))?$", (s.get("used") or s.get("range") or "").split("!")[-1])
    if not m or not m[3]:
        return []
    num = lambda c: sum((ord(x) - 64) * 26**i for i, x in enumerate(reversed(c)))
    r1, r2, c1, c2 = int(m[2]), int(m[4]), num(m[1]), num(m[3])
    if r2 - r1 < 4 or c2 - c1 < 1:
        return []
    q = "'" + s["name"].replace("'", "''") + "'!"
    mid, midc = (r1 + r2) // 2, col((c1 + c2 + 1) // 2)
    code, out, _ = run(NEW, "read", book, f"{q}{col(c1)}{r2}:{col(c2)}{r2}", "--format", "csv", "--raw")
    last = out.strip().splitlines()[-1:] if not code else []
    wide = min(c2 - c1 + 1, 8)
    row = "\t".join("abc" if i == 0 else str(5 + i) for i in range(wide)) + "\n"
    side = "Extra\n" + "".join(f"{i}\n" for i in range(1, r2 - r1 + 1))
    return [("a value", ["set", None, f"{q}{midc}{mid}", "7"], ""),
            ("row amid", ["rows", "insert", None, f"{q}{mid}"], ""),
            ("column amid", ["cols", "insert", None, f"{q}{midc}"], ""),
            ("row before the last", ["rows", "insert", None, f"{q}{r2}"], ""),
            ("row appended", ["write", None, s["name"], "--append"], row),
            ("over the total", ["write", None, f"{q}{col(c1)}{r2}"], row + "Total\t" + "\t".join(f"=SUM({col(c1+i)}{r1+1}:{col(c1+i)}{r2})" for i in range(1, wide)) + "\n"),
            ("row typed below", ["write", None, f"{q}{col(c1)}{r2 + 1}"], row),
            ("column beside", ["write", None, f"{q}{col(c2 + 1)}{r1}"], side),
            ("below, summed up", ["write", None, f"{q}{col(c1)}{r2 + 1}"], row),
            ("column beside, long", ["write", None, f"{q}{col(c2 + 1)}{r1}"], "Extra\n" + "=1/2\n" * (r2 - r1)),
            ("sheet copied", ["sheet", "copy", None, s["name"], "Copy of it"], "")]


KINDS = [("check", r"^to check"), ("unread", r"^not looked"), ("look", r" lacks | still stands "), ("rules", r" is outside the (?!name|list|chart|total|filter|formula|\d)"), ("name", r"outside the name"), ("list", r"outside the list"),
         ("chart", r"outside the chart"), ("dates", r"has the dates of"), ("refused", r"check takes"), ("codes", r"codes kept as text"), ("header", r"look of the header"), ("total", r"outside the total"), ("formulas", r"outside the (\d+ )?formulas?"), ("filter", r"outside the filter")]


def one(book):
    found = []
    with tempfile.TemporaryDirectory() as tmp:
        for name, cmd, stdin in edits(book):
            out = {}
            for which, b in (("old", OLD), ("new", NEW)):
                d = Path(tmp, which); d.mkdir(exist_ok=True)
                shutil.copy(book, d / "b.xlsx")
                if name == "below, summed up":
                    at = re.match(r"(.*!)([A-Z]+)(\d+)$", cmd[2])
                    end = int(at[3]) - 1
                    run(OLD, "write", "b.xlsx", "Summed up!A1", stdin="".join(f"=SUM({at[1]}{at[2]}{f}:{at[2]}{end})\n" for f in (1, end - 1)), cwd=d)
                code, out[which], _ = run(b, *["b.xlsx" if c is None else c for c in cmd], stdin=stdin, cwd=d)
            if code:
                continue
            lines = [l for l in out["new"].splitlines() if l.startswith("to finish: ")]
            aside = [l for l in out["new"].splitlines() if l.startswith(("to check: ", "not looked at: "))]
            left = None
            if lines:
                left = 0
                for l in lines:
                    c = l[l.rindex(": sheets ") + 2:].replace("sheets ", f"{NEW} ", 1).replace("&& sheets ", f"&& {NEW} ")
                    p = subprocess.run(["sh", "-c", c], capture_output=True, text=True, env=ENV, cwd=Path(tmp, "new"))
                    left += p.returncode != 0
                    if p.returncode:
                        lines.append("FAILED " + c + " | " + p.stderr.strip()[:300])
                        break
            found.append((name, lines + aside, len(out["new"].splitlines()) - len(out["old"].splitlines()), left))
    return book, found


books = sorted(Path(args.folder).rglob("*.xlsx"))
random.Random(args.seed).shuffle(books)
books = books[: args.books]
count, more, total, sample, failed = collections.Counter(), collections.Counter(), collections.Counter(), [], []
with concurrent.futures.ThreadPoolExecutor(args.jobs) as ex:
    for book, found in ex.map(one, books):
        for name, lines, grew, left in found:
            total[name] += 1
            more[name] += grew > 0
            for l in lines:
                if l.startswith("FAILED"):
                    failed.append((book.name, name, l))
                    continue
                kind = next((k for k, p in KINDS if re.search(p, l)), "other")
                count[name, kind] += 1
                sample.append((kind, name, f"{book.parent.name}/{book.name}", l))
kinds = [k for k, _ in KINDS] + ["other"]
print(f"{'edit':22}{'made':>6}{'longer':>8}" + "".join(f"{k:>9}" for k in kinds))
for name in total:
    print(f"{name:22}{total[name]:6}{more[name]:8}" + "".join(f"{count[name, k]:9}" for k in kinds))
print(f"\n{len(failed)} commands named that failed")
for f in failed[:10]:
    print("  ", *f)
random.Random(args.seed).shuffle(sample)
by = collections.defaultdict(list)
for s in sample:
    by[s[0]].append(s)
for k, l in by.items():
    print(f"\n{k}:")
    for _, name, book, line in l[: args.read]:
        print(f"  [{name}, {book}] {line[11:420]}")

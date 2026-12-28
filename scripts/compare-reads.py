"""Compare displayed values and check summaries over a folder of .xlsx copies.

    uv run python scripts/compare-reads.py OLD NEW FOLDER [--jobs 3]

By default compare the first 400 rows of the first four sheets, and the
whole workbook's check summary. Set --sheets 0 to compare every sheet.
Print counts, not cell contents. Exit nonzero for differences or gaps.
"""

import argparse
from concurrent.futures import ThreadPoolExecutor
import json
import os
from pathlib import Path
import subprocess
import tempfile


def compare(book, args, env):
    def run(binary, *words):
        result = subprocess.run(
            [binary, *words], stdin=subprocess.DEVNULL, capture_output=True,
            env=env, timeout=120,
        )
        return result.returncode, result.stdout

    notes = []
    try:
        summaries = []
        for binary in (args.old, args.new):
            code, out = run(binary, "check", book)
            summaries.append((code, out.partition(b"\n")[0]))
        if summaries[0] != summaries[1]:
            for label, (code, line) in zip(("old", "new"), summaries):
                notes.append(f"{label} check ({code}) {line.decode(errors='replace')}")
        if any(not line for _, line in summaries):
            notes.append("missing check summary")
        code, info = run(args.old, "--json", "info", book)
        if code:
            return notes + ["cannot list sheets"]
        sheets = json.loads(info)["sheets"]
        for i, sheet in enumerate(sheets[:args.sheets or None], 1):
            words = "read", book, sheet["name"], "--limit", str(args.rows)
            a, old = run(args.old, *words)
            b, new = run(args.new, *words)
            if a or b or old != new:
                notes.append(f"read sheet {i} (exit {a} → {b}, "
                             f"? count {old.count(b'?')} → {new.count(b'?')})")
    except subprocess.TimeoutExpired:
        notes.append("timeout")
    except (ValueError, KeyError, TypeError):
        notes.append("unreadable sheet list")
    return notes


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("old", type=Path)
    parser.add_argument("new", type=Path)
    parser.add_argument("folder", type=Path)
    parser.add_argument("--jobs", type=int, default=3)
    parser.add_argument("--rows", type=int, default=400)
    parser.add_argument("--sheets", type=int, default=4)
    args = parser.parse_args()
    args.old, args.new = args.old.resolve(), args.new.resolve()
    books = sorted(f for f in args.folder.rglob("*.xlsx") if not f.name.startswith("~$"))
    if not books:
        parser.error("no .xlsx files found")
    count = 0
    with tempfile.TemporaryDirectory() as cache, ThreadPoolExecutor(args.jobs) as pool:
        env = dict(os.environ, SHEETS_CACHE_DIR=cache, SHEETS_UNDO="off")
        for book, notes in zip(books, pool.map(lambda b: compare(b, args, env), books)):
            if notes:
                count += 1
                print(book.relative_to(args.folder), *notes, sep="\n  ", flush=True)
    print(f"{len(books)} books, {count} with differences or incomplete comparisons")
    return int(count != 0)


if __name__ == "__main__":
    raise SystemExit(main())

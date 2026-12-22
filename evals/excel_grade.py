"""Grade SpreadsheetBench runs with real Excel in LibreOffice's place.

    scripts/oracle.sh fetch --out <answers> --match workbook.xlsx <runs>
    scripts/oracle.sh fetch --out <golden answers> --match '*golden.xlsx' <data>/spreadsheet
    uv run --with openpyxl python evals/excel_grade.py <runs> --data <data> \
        --answers <answers> --golden <golden answers> [--out grades.json]

The runs are ssb.py's (evals/ssb.py): nothing is run again. Excel's values,
which scripts/oracle.sh fetched, go into a copy of the answer cells with the
run's own number formats, and ssb.py's grader judges that copy as it judges
the file LibreOffice recalculates: only the program that calculated differs.
The golden files are the control: each should pass when Excel recalculates it.
"""
import argparse
import concurrent.futures
import glob
import json
import os
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import ssb  # noqa: E402

ARMS = ["python", "python-hint", "python+check"]


def kept(folder):
    """The answers fetch kept, by the workbook they are of."""
    out = {}
    for f in glob.glob(os.path.join(folder, "*.json")):
        k = json.load(open(f))
        out[os.path.realpath(k["file"])] = k
    return out


def answered(path, reply, places, dest):
    """Write the answer cells as Excel shows them: its values, the file's
    number formats."""
    from openpyxl import Workbook, load_workbook
    src = load_workbook(path)
    wb = Workbook()
    wb.remove(wb.active)
    sheets = {s["Name"]: s for s in reply["Sheets"]}
    want = {}
    for name, rng in places:
        want.setdefault((name or src.sheetnames[0]).lower(), []).append(rng)
    for name in src.sheetnames:
        ws = wb.create_sheet(name)
        s = sheets.get(name)
        if s is None or not s["Values"]:
            continue
        last = s["R1"] + len(s["Values"]) - 1
        ws.cell(last, 1)  # as far as Excel says the sheet reaches
        for rng in want.get(name.lower(), []):
            for ref in grid_cells(rng, last):
                c = ws[ref]
                r, k = c.row - s["R1"], c.column - s["C1"]
                v = s["Values"][r][k] if 0 <= r < len(s["Values"]) and 0 <= k < len(s["Values"][r]) else None
                if isinstance(v, dict):
                    v = v["error"]
                c.value = v
                if isinstance(v, str):
                    c.data_type = "e" if v in ("#N/A", "#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#NUM!", "#NULL!") else "s"
                c.number_format = src[name][ref].number_format if hasattr(src[name], "cell") else "General"
    wb.save(dest)


# The grader's own reading of a range.
_ns = {}
exec(ssb.GRADER[ssb.GRADER.index("import datetime"):ssb.GRADER.index("def sheet_of")], _ns)
grid_cells = _ns["cells"]


def grade(data, t, path, k):
    if k is None:
        return {"passed": False, "problems": ["not asked"], "unasked": True}
    if k.get("reply") is None:
        return {"passed": False, "problems": ["Excel would not open it: " + (k.get("refused") or k.get("error"))]}
    with tempfile.TemporaryDirectory() as tmp:
        dest = os.path.join(tmp, "workbook.xlsx")
        answered(path, k["reply"], ssb.positions(t), dest)
        return ssb.grade_file(ssb.task_file(data, t, "golden"), dest, t, "lo")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("runs")
    ap.add_argument("--data", required=True)
    ap.add_argument("--answers", required=True)
    ap.add_argument("--golden", required=True)
    ap.add_argument("--out", default="grades.json")
    ap.add_argument("--jobs", type=int, default=6)
    a = ap.parse_args()
    old = {(r["id"], r["arm"]): r for r in json.load(open(os.path.join(a.runs, "results.json")))}
    ids = sorted({i for i, _ in old})
    tasks = {t["id"]: t for t in ssb.load(a.data)}
    runs, golden = kept(a.answers), kept(a.golden)
    todo = [(i, arm, os.path.join(a.runs, i, arm, "work", "workbook.xlsx"), runs) for i in ids for arm in ARMS]
    todo += [(i, "golden", ssb.task_file(a.data, tasks[i], "golden"), golden) for i in ids]

    def one(x):
        i, arm, path, answers = x
        return i, arm, grade(a.data, tasks[i], path, answers.get(os.path.realpath(path)))
    with concurrent.futures.ThreadPoolExecutor(a.jobs) as pool:
        new = {(i, arm): g for i, arm, g in pool.map(one, todo)}
    json.dump([{"id": i, "arm": arm, **g} for (i, arm), g in sorted(new.items())], open(a.out, "w"), indent=1)
    unasked = [k for k, g in new.items() if g.get("unasked")]
    if unasked:
        print(f"PARTIAL: {len(unasked)} files Excel was not asked about, counted as fails:", unasked[:10])
    print(f"golden files that pass when Excel recalculates them: {sum(new[i, 'golden']['passed'] for i in ids)}/{len(ids)}")
    for i in ids:
        if not new[i, "golden"]["passed"]:
            print(f"  {i}: {new[i, 'golden']['problems'][:2]}")
    print("\n| arm | LibreOffice | Excel | changed |\n|---|---|---|---|")
    for arm in ARMS:
        lo, xl = [old[i, arm]["passed"] for i in ids], [new[i, arm]["passed"] for i in ids]
        print(f"| {arm} | {sum(lo)}/{len(ids)} | {sum(xl)}/{len(ids)} | {sum(x != y for x, y in zip(lo, xl))} |")
    print("\n| pair, Excel recalculating | both | first only | second only | neither | p |\n|---|---|---|---|---|---|")
    for x, y in ssb.PAIRS:
        b = sum(new[i, x]["passed"] and not new[i, y]["passed"] for i in ids)
        c = sum(new[i, y]["passed"] and not new[i, x]["passed"] for i in ids)
        n = sum(new[i, x]["passed"] and new[i, y]["passed"] for i in ids)
        print(f"| {x} vs {y} | {n} | {b} | {c} | {len(ids) - n - b - c} | {ssb.mcnemar(b, c):.2g} |")
    print("\nGrades that change:")
    for i in ids:
        for arm in ARMS:
            if old[i, arm]["passed"] != new[i, arm]["passed"]:
                g = new[i, arm]
                why = g["problems"] if not g["passed"] else old[i, arm]["problems"]
                print(f"- {i} / {arm}: {'pass' if old[i, arm]['passed'] else 'fail'} → {'pass' if g['passed'] else 'fail'}: {'; '.join(why[:2])}")


if __name__ == "__main__":
    main()

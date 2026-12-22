"""Make internal/formula/excel_calls.txt, what Excel takes in a call of each
function, from the answers in internal/formula/testdata/excel_loads.txt.

    scripts/oracle.sh loads --in formulas.txt >> internal/formula/testdata/excel_loads.txt
    python3 scripts/oracle/calls.py

It prints what no line of the table can say: Loadable lets that by.
"""
import collections
import pathlib
import re

ROOT = pathlib.Path(__file__).resolve().parents[2] / "internal/formula"
HEAD = """# What desktop Excel (16.118 for Mac, 2026-12-22) takes in a call of each
# function: testdata/excel_loads.txt has every formula asked, and
# scripts/oracle.sh loads asks again. Made from those answers by
# scripts/oracle/calls.py; a function not listed was not asked, or answers in a
# way no line here can say, and Loadable lets it by.
#
#   NAME least most [step:2] [not:count,...] [value:] [kind:position/from,...]
#
# kind is of argument (const 1, array {1,2}, expr A1:B1*1, empty), refused at
# that position in a call of so many arguments or more. 255: as many as any.
# most+: one more was refused, and beyond that was not asked (Loadable passes
# it). value: it never gives cells, so its call is refused where they must be.
"""
KINDS = {"const": "1", "array": "{1,2}", "expr": "(A1:B1*1)", "empty": ""}
# FILTERXML was only asked of the web, as the Mac has none; NOPE is no function.
SKIP = {"FILTERXML", "NOPE"}
# A LAMBDA is not A1, so the counts asked with A1 say nothing of this family:
# each was asked by hand, and takes at least so many.
LAMBDAS = {"GROUPBY(A1)": 2, "LAMBDA()": 1, "LET(x)": 2, "MAKEARRAY(1,2)": 3, "MAP(A1:B1)": 2, "REDUCE(1,A1:B1)": 3}
ASKED = 13  # the most arguments asked


def call(f, args):
    return f"{f}({','.join(args)})"


def main():
    kept = {}
    for line in (ROOT / "testdata/excel_loads.txt").read_text().splitlines():
        answer, tab, formula = line.partition("\t")
        if tab:
            kept[formula] = answer == "kept"
    counts, value = collections.defaultdict(dict), set()
    for f, ok in kept.items():
        if m := re.fullmatch(r"([A-Z0-9.]+)\((A1(?:,A1)*)?\)", f):
            counts[m[1]][len(m[2].split(",")) if m[2] else 0] = ok
        if (m := re.fullmatch(r"COUNTIF\(([A-Z0-9.]+)\(.*\),1\)", f)) and not ok:
            value.add(m[1])
    rows = [f"{f.partition('(')[0]} {least} 255" for f, least in LAMBDAS.items() if not kept[f]]
    for f, c in counts.items():
        if f in SKIP or not any(c.values()):
            continue
        least = min(n for n, ok in c.items() if ok)
        if least > 0 and c.get(least - 1) is not False:
            continue
        most = least
        while c.get(most + 1):
            most += 1
        line = [f, str(least)]
        if most >= ASKED:
            line.append("255")
        elif c.get(most + 1) is None:
            print("not asked how many it takes:", f)
            continue
        elif most + 2 not in c:
            line.append(f"{most}+")
        elif not c[most + 2]:
            line.append(str(most))
        else:
            line.append("255")
            takes = [n for n in sorted(c) if n > 0 and c[n]]
            if all(b - a == 2 for a, b in zip(takes, takes[1:])):
                line.append("step:2")
            else:
                line.append("not:" + ",".join(str(n) for n in sorted(c) if n > least and not c[n]))
        if f in value:
            line.append("value:")
        for kind, arg in KINDS.items():
            at = []
            for i in range(1, 9):
                got = {}
                for n in range(i, ASKED + 1):
                    q = call(f, ["A1"] * (i - 1) + [arg] + ["A1"] * (n - i))
                    # An empty only argument is no argument.
                    if c.get(n) and q in kept and (kind, n) != ("empty", 1):
                        got[n] = kept[q]
                no = [n for n in got if not got[n]]
                if not no:
                    continue
                if any(got[n] for n in got if n > min(no)):
                    print("refused in some calls and not in longer ones:", f, kind, i)
                    continue
                at.append(f"{i}/{min(no)}")
            if at:
                line.append(kind + ":" + ",".join(at))
        rows.append(" ".join(line))
    (ROOT / "excel_calls.txt").write_text(HEAD + "\n".join(sorted(rows)) + "\n")
    print(len(rows), "functions, from", len(kept), "answers")


main()

#!/usr/bin/env python3
"""The decision rule of the living-workbook test, how firm a verdict is, and
the arithmetic behind the sample's size (results/heldout-claims.md).

    uv run -q --with numpy python evals/sample.py     # the pre-registration's tables

The rule is wave 2's (results/wave2-claims.md): sheets passes when its defect
rate is at most half the best Python arm's, at no more than 1.3 times that
arm's cost. Every arm has the same items, so counts compare as rates do.
"""
import random

ROUNDS = {"new": 10, "old": 3}  # runs per arm and task
FIRM = 0.8                      # the share of resamples that must agree with the verdict
GAP_TASKS = 2                   # new tasks with one item sheets has no command for (solutions/sheets-gaps.json)
FLOOR = 10                      # defects the best Python arm needs before a pass can be firm
# Wave 2's defects per run (results/wave2-claims.md): tasks 19 and 20, three runs each.
WAVE2 = {"sheets": [1, 1, 1, 1, 0, 1], "python": [2, 1, 0, 0, 6, 2], "skill-lo": [0, 0, 0, 4, 3, 0]}
WAVE2_COST = {"sheets": 1.27, "python": 1.00, "skill-lo": 1.85}  # USD over those six runs


def best_python(defects, cost):
    """The Python arm with fewer defects; on a tie the cheaper.

    >>> best_python({"sheets": 1, "python": 4, "skill-lo": 4}, {"python": 1.0, "skill-lo": 2.0})
    'python'
    """
    return min((a for a in defects if a != "sheets"), key=lambda a: (defects[a], cost[a]))


def verdict(defects, cost):
    """The rule on each arm's total defects and cost: (passes, the best
    Python arm, whether defects hold, whether cost holds).

    >>> verdict({"sheets": 5, "python": 11, "skill-lo": 7}, WAVE2_COST)
    (False, 'skill-lo', False, True)
    >>> verdict({"sheets": 3, "python": 11, "skill-lo": 7}, WAVE2_COST)[0]
    True
    >>> verdict({"sheets": 0, "python": 0, "skill-lo": 7}, {"sheets": 1.4, "python": 1, "skill-lo": 1})
    (False, 'python', True, False)
    """
    b = best_python(defects, cost)
    fewer, cheap = 2 * defects["sheets"] <= defects[b], cost["sheets"] <= 1.3 * cost[b]
    return fewer and cheap, b, fewer, cheap


def agreement(runs, n=10000, seed=20261222):
    """How often the verdict stays the same when the runs are drawn again
    (with replacement, within each arm and task). RUNS is {arm: {task:
    [(defects, cost), …]}}.

    >>> steady = {"sheets": {"t": [(0, 1)] * 5}, "python": {"t": [(4, 1)] * 5}, "skill-lo": {"t": [(5, 1)] * 5}}
    >>> agreement(steady, 200)
    1.0
    """
    rng = random.Random(seed)
    total = lambda k: {a: sum(r[k] for t in ts.values() for r in t) for a, ts in runs.items()}
    said = verdict(total(0), total(1))[0]
    same = 0
    for _ in range(n):
        d, c = {}, {}
        for a, ts in runs.items():
            drawn = [r for t in ts.values() for r in rng.choices(t, k=len(t))]
            d[a], c[a] = sum(r[0] for r in drawn), sum(r[1] for r in drawn)
        same += verdict(d, c)[0] == said
    return same / n


def decided(defects, cost, share):
    """Whether the sample could decide: the verdict holds in at least FIRM of
    the resamples, and a pass isn't half of next to nothing.

    >>> decided({"sheets": 0, "python": 3, "skill-lo": 4}, WAVE2_COST, 0.95)
    False
    >>> decided({"sheets": 5, "python": 30, "skill-lo": 24}, WAVE2_COST, 0.95)
    True
    """
    passes, best, _, _ = verdict(defects, cost)
    return share >= FIRM and (not passes or defects[best] >= FLOOR)


def tables():
    import numpy as np
    rng = np.random.default_rng(20261222)
    mean = {a: sum(v) / len(v) for a, v in WAVE2.items()}
    # How unevenly defects fall on runs: the negative binomial's k, by moments, over the two Python arms.
    ks = [mean[a] ** 2 / (np.var(WAVE2[a], ddof=1) - mean[a]) for a in ("python", "skill-lo")]
    k = float(np.mean(ks))
    print("Wave 2's defects per run: " + ", ".join(f"{a} {m:.2f}" for a, m in mean.items()) + f"; k = {k:.2f} ({ks[0]:.2f}, {ks[1]:.2f})\n")
    draw = lambda m, k, size: rng.poisson(rng.gamma(k, m / k, size)) if m else np.zeros(size, int)

    def run(ratio, n, ks, scale=1.0, trials=2000, boot=300):
        """Shares of trials: passes, firm passes, firm fails, best arm under
        the floor; and the passes among those at or over it."""
        S = draw(mean["skill-lo"] * scale * ratio, ks, (trials, n))
        P, Q = draw(mean["python"] * scale, k, (trials, n)), draw(mean["skill-lo"] * scale, k, (trials, n))
        ok = lambda s, p, q: 2 * s <= np.minimum(p, q)
        s, p, q = S.sum(1), P.sum(1), Q.sum(1)
        said, enough = ok(s, p, q), np.minimum(p, q) >= FLOOR
        W = rng.multinomial(n, [1 / n] * n, (3, boot)).astype(float)  # the same resamples for every trial
        # einsum, not @: on Apple chips numpy's @ warns of overflows that are not there
        again = ok(*(np.einsum("ij,kj->ik", x.astype(float), w) for x, w in zip((S, P, Q), W))).mean(1)
        firm = np.where(said, again, 1 - again) >= FIRM
        return said.mean(), (said & firm & enough).mean(), (~said & firm).mean(), (~enough).mean(), (said & enough).sum() / max(1, enough.sum())

    pct = lambda x: f"{x:.0%}"
    print("The rule's verdict, and how often the sample can decide, by sheets' true defect rate against the best Python arm's.")
    print("Two assumptions for sheets' own defects: as uneven as the Python arms', or even (Poisson).\n")
    print("| true ratio | runs per arm | passes | firm pass | firm fail | cannot decide |\n|---|---|---|---|---|---|")
    span = lambda x, y: pct(x) if pct(x) == pct(y) else f"{pct(min(x, y))[:-1]} to {pct(max(x, y))}"
    for ratio in (0, 0.1, 0.25, 0.5, 5 / 7, 1.0):
        for n in (9, 18, 30, 60):
            a, b = run(ratio, n, k), run(ratio, n, 1e4)
            print(f"| {ratio:.2f} | {n}{' (planned)' if n == 3 * ROUNDS['new'] else ''} | {span(a[0], b[0])} | {span(a[1], b[1])} | "
                  f"{span(a[2], b[2])} | {span(1 - a[1] - a[2], 1 - b[1] - b[2])} |")
    n = 3 * ROUNDS["new"]
    print(f"\nIf the new tasks are easier or harder than wave 2's ({n} runs per arm; defects per run scaled):\n")
    print(f"| scale | best Python arm's expected defects | under the floor of {FLOOR} | equal rates pass by luck | the same, at or over the floor | a quarter passes |\n|---|---|---|---|---|---|")
    for scale in (0.1, 0.25, 0.5, 1, 2):
        eq, quarter = run(1.0, n, k, scale), run(0.25, n, k, scale)
        print(f"| {scale} | {mean['skill-lo'] * scale * n:.0f} | {pct(eq[3])} | {pct(eq[0])} | {pct(eq[4]) if eq[3] < 0.995 else 'n/a'} | {pct(quarter[0])} |")
    def with_gaps(ratio, share, scale, trials=2000, boot=300):
        """The same, when an item of GAP_TASKS tasks fails in SHARE of
        sheets' runs, beside its other defects (as uneven as the Python
        arms'). Resampled within each task, as the report does."""
        m = ROUNDS["new"]
        S = draw(mean["skill-lo"] * scale * ratio, k, (trials, n))
        S[:, :GAP_TASKS * m] += rng.random((trials, GAP_TASKS * m)) < share
        P, Q = draw(mean["python"] * scale, k, (trials, n)), draw(mean["skill-lo"] * scale, k, (trials, n))
        s, p, q = S.sum(1), P.sum(1), Q.sum(1)
        said, enough = 2 * s <= np.minimum(p, q), np.minimum(p, q) >= FLOOR
        W = [np.concatenate([rng.multinomial(m, [1 / m] * m, boot) for _ in range(3)], axis=1).astype(float) for _ in range(3)]
        s, p, q = (np.einsum("ij,kj->ik", x.astype(float), w) for x, w in zip((S, P, Q), W))
        again = (2 * s <= np.minimum(p, q)).mean(1)
        firm = np.where(said, again, 1 - again) >= FIRM
        return said.mean(), (said & firm & enough).mean(), (~said & firm).mean()

    print(f"\nWith the known gaps counted in: {GAP_TASKS} items sheets has no command for, each failing in some share of its {ROUNDS['new']} runs "
          f"(at {n} runs per arm; passes / firm passes / firm fails):\n")
    shares = (0, 0.25, 0.5, 1)
    print("| defects per run, against wave 2's | other defects, against the best Python arm's | " + " | ".join(f"gaps fail {pct(x)} ({GAP_TASKS * ROUNDS['new'] * x:.0f} defects)" for x in shares)
          + " |\n|---|---|" + "---|" * len(shares))
    for scale in (1, 2):
        for ratio in (0, 0.1, 0.25, 0.5):
            print(f"| {scale} | {ratio:.2f} | " + " | ".join(" / ".join(map(pct, with_gaps(ratio, x, scale))) for x in shares) + " |")

    per = {a: c / 6 for a, c in WAVE2_COST.items()}
    old, new = 2 * ROUNDS["old"], n
    print(f"\nAgents: {3 * new} on the new tasks, {3 * old} on the old, {3 * (new + old)} in all. At wave 2's API-equivalent cost per run "
          f"({', '.join(f'{a} ${c:.2f}' for a, c in per.items())}): ${sum(per.values()) * (new + old):.0f}; "
          f"at 1.6 times that for longer new tasks: ${sum(per.values()) * (1.6 * new + old):.0f}.")


if __name__ == "__main__":
    tables()

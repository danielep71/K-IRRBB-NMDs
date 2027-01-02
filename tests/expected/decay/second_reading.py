#!/usr/bin/env python3
"""Second reading of the decay expected values (#36), standard library only.

Recomputes every value of tests/expected/decay/*.json from the text of
docs/methodology/MODEL_CONTRACTS.md, the inputs each file states and the fixtures,
and compares it with the file under the tolerance the file declares. It writes
nothing: a disagreement is investigated, and no expected value is taken from here.

It shares no code with make_expected.py, censoring_case.py or the VBA engine, and
reaches the same quantities another way:

- decimal arithmetic with 40 digits, fixtures and inputs read as decimals;
- OLS from the normal equations, with the dummy columns written out;
- z from Newton's method on a series for the normal distribution;
- mean lives by summation by parts, as sums of balances instead of h * runoff;
- chi-square tails from their finite sums (12 and 2 degrees of freedom);
- backtest exceedances compared as logarithms.

DEC-ERR-01 has no expected file (its expectations are error numbers) and is not read.

Usage:
    python tests/expected/decay/second_reading.py    # one line per case; exit 1 on a difference
"""
from __future__ import annotations

import csv
import json
import sys
from collections.abc import Callable
from datetime import date
from decimal import Decimal, getcontext, localcontext
from pathlib import Path
from typing import Any

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[2]
DIGITS = 40
ZERO, ONE = Decimal(0), Decimal(1)
# REG-1 Table 2: core-share cap and average-maturity cap of the core, in months.
CAPS = {"RET_TX": (Decimal("0.90"), Decimal(60)), "RET_NTX": (Decimal("0.70"), Decimal(54)),
        "WHS_NFC": (Decimal("0.50"), Decimal(48))}

Series = tuple[list[date], list[Decimal]]


# ---------------------------------------------------------------- estimation
def load_series(relative: str) -> Series:
    with (ROOT / relative).open(encoding="ascii", newline="") as handle:
        rows = list(csv.reader(handle))[1:]
    return [date.fromisoformat(r[0]) for r in rows], [Decimal(r[1]) for r in rows]


def solve(a: list[list[Decimal]], b: list[Decimal]) -> list[Decimal]:
    """Gaussian elimination with partial pivoting."""
    n = len(b)
    m = [row[:] + [rhs] for row, rhs in zip(a, b)]
    for i in range(n):
        pivot = max(range(i, n), key=lambda r: abs(m[r][i]))
        m[i], m[pivot] = m[pivot], m[i]
        for r in range(i + 1, n):
            f = m[r][i] / m[i][i]
            m[r] = [x - f * y for x, y in zip(m[r], m[i])]
    x = [ZERO] * n
    for i in reversed(range(n)):
        x[i] = (m[i][n] - sum((m[i][j] * x[j] for j in range(i + 1, n)), ZERO)) / m[i][i]
    return x


def fit(g: list[Decimal], ends: list[date], breaks: list[date]) -> tuple[list[Decimal], Decimal, list[Decimal]]:
    """Coefficients (mu, kappa_1, ...), sigma and residuals. ends[i] is the month end
    at which g[i] ends, so the dummy of a break dated D is 1 where ends[i] = D."""
    x = [[ONE] + [ONE if end == d else ZERO for d in breaks] for end in ends]
    k = len(breaks) + 1
    xtx = [[sum((row[i] * row[j] for row in x), ZERO) for j in range(k)] for i in range(k)]
    xty = [sum((row[i] * y for row, y in zip(x, g)), ZERO) for i in range(k)]
    beta = solve(xtx, xty)
    resid = [y - sum((c * v for c, v in zip(beta, row)), ZERO) for row, y in zip(x, g)]
    sigma = (sum((e * e for e in resid), ZERO) / (len(g) - k)).sqrt()
    return beta, sigma, resid


def log_changes(balances: list[Decimal], censored: list[Decimal] | None = None) -> list[Decimal]:
    w = censored or [ZERO] * len(balances)
    return [(balances[t] / (balances[t - 1] - w[t - 1])).ln() for t in range(1, len(balances))]


# ---------------------------------------------------------------- distributions
def arctan_inverse(n: int) -> Decimal:
    total, term, k = ZERO, ONE / n, 0
    while abs(term) > Decimal(10) ** -(DIGITS + 5):
        total += term / (2 * k + 1) * (-1) ** k
        term /= n * n
        k += 1
    return total


def normal_quantile(p: Decimal) -> Decimal:
    """Newton on Phi(z) = p, with Phi(z) = 1/2 + phi(z) (z + z^3/3 + z^5/(3*5) + ...)."""
    pi = 4 * (4 * arctan_inverse(5) - arctan_inverse(239))  # Machin
    z = ZERO
    for _ in range(100):
        density = (-z * z / 2).exp() / (2 * pi).sqrt()
        total, term, k = ZERO, z, 1
        while abs(term) > Decimal(10) ** -(DIGITS + 5):
            total += term
            k += 2
            term *= z * z / k
        step = (Decimal("0.5") + density * total - p) / density
        z -= step
        if abs(step) < Decimal(10) ** -(DIGITS - 8):
            return z
    raise ArithmeticError("the normal quantile did not converge")


def chi2_tail(x: Decimal, df: int) -> Decimal:
    """P(X > x) for an even number of degrees of freedom: a finite Poisson sum."""
    total = term = ONE
    for k in range(1, df // 2):
        term *= x / 2 / k
        total += term
    return (-x / 2).exp() * total


def moments(e: list[Decimal]) -> tuple[Decimal, Decimal]:
    """Population skewness and kurtosis (3 for a normal distribution)."""
    n = len(e)
    mean = sum(e, ZERO) / n
    m2, m3, m4 = (sum(((v - mean) ** p for v in e), ZERO) / n for p in (2, 3, 4))
    return m3 / (m2 * m2.sqrt()), m4 / (m2 * m2)


def ljung_box(e: list[Decimal], lags: int) -> Decimal:
    """OLS residuals with a constant sum to zero, so no mean is taken out."""
    n = len(e)
    den = sum((v * v for v in e), ZERO)
    rho = [sum((e[t] * e[t - k] for t in range(k, n)), ZERO) / den for k in range(1, lags + 1)]
    return n * (n + 2) * sum((r * r / (n - k) for k, r in enumerate(rho, 1)), ZERO)


def quantile_type7(values: list[Decimal], p: Decimal) -> Decimal:
    ordered = sorted(values)
    position = (len(ordered) - 1) * p
    low = int(position)
    high = min(low + 1, len(ordered) - 1)
    return ordered[low] + (position - low) * (ordered[high] - ordered[low])


# ---------------------------------------------------------------- profile, overlay, backtest
def path(b0: Decimal, mu_star: Decimal, sigma: Decimal, z: Decimal, cutoff: int) -> list[Decimal]:
    return [b0 * (mu_star * h + z * sigma * Decimal(h).sqrt()).exp() for h in range(cutoff + 1)]


def mean_life(balances: list[Decimal]) -> Decimal:
    """sum of h * runoff(h) plus H * remainder is the sum of the balances at 0 .. H-1."""
    return sum(balances[:-1], ZERO) / balances[0]


def core_mean_life(balances: list[Decimal]) -> Decimal:
    """The same sum from h = 2 drops the runoff of month 1, MPA(0) - MPA(1)."""
    return ONE + sum(balances[1:-1], ZERO) / balances[1]


def overlay(segment: str, balances: list[Decimal]) -> dict[str, Any]:
    share_cap, maturity_cap = CAPS[segment]
    b0, full = balances[0], len(balances) - 1
    scale = min(ONE, share_cap * b0 / balances[1])
    core = [scale * v for v in balances[1:]]  # core[i] is the balance at month i + 1
    life_in = core_mean_life(balances)  # a common scale leaves it unchanged
    cutoff, life = 1, ONE
    while cutoff < full and life + core[cutoff - 1] / core[0] <= maturity_cap:
        life += core[cutoff - 1] / core[0]
        cutoff += 1
    buckets = [b0 - core[0]] + [ZERO] * full
    for h in range(2, cutoff + 1):
        buckets[h] = core[h - 2] - core[h - 1]
    buckets[cutoff] += core[cutoff - 1]
    return {"buckets": buckets, "scale": scale, "share_applied": int(scale < 1), "core_share": core[0] / b0,
            "core_mean_life_in": life_in, "cutoff": cutoff, "mat_applied": int(cutoff < full),
            "core_mean_life": life, "overnight": buckets[0], "share_cap": share_cap, "mat_cap": maturity_cap}


def backtest(series: Series, est_end: date, test_end: date, mu_star: Decimal, sigma: Decimal, z: Decimal,
             horizons: int) -> dict[str, Any]:
    """Origin and realization both inside the test window (est_end, test_end]."""
    logs = [b.ln() for d, b in zip(*series) if est_end < d <= test_end]
    pairs, exceed = [], []
    for h in range(1, horizons + 1):
        bound = mu_star * h + z * sigma * Decimal(h).sqrt()
        changes = [later - origin for origin, later in zip(logs, logs[h:])]
        pairs.append(len(changes))
        exceed.append(sum(change < bound for change in changes))
    return {"pairs_by_h": pairs, "exceed_by_h": exceed, "origins": len(logs) - 1, "pairs": sum(pairs),
            "exceed": sum(exceed), "rate": Decimal(sum(exceed)) / sum(pairs)}


# ---------------------------------------------------------------- one reading per expected file
def read_log(case: dict[str, Any]) -> dict[str, Any]:
    dates, balances = load_series(case["fixture"])
    g = log_changes(balances)
    plain, plain_sigma, _ = fit(g, dates[1:], [])
    beta, sigma, resid = fit(g, dates[1:], [date.fromisoformat(d) for d in case["inputs"]["break_dates"]])
    return {"g": g, "nobreak_mu": plain[0], "nobreak_sigma": plain_sigma, "break_mu": beta[0],
            "break_sigma": sigma, "break_kappa": beta[1], "break_resid": resid}


def read_mpa(case: dict[str, Any]) -> dict[str, Any]:
    i = case["inputs"]
    z = normal_quantile(ONE - i["confidence"])
    return {"z": z, "mpa": path(i["b0"], i["mu_star"], i["sigma"], z, i["cutoff"])}


def hand_path(inputs: dict[str, Any]) -> list[Decimal]:
    return path(inputs["b0"], inputs["mu_star"], inputs["sigma"], inputs["z"], inputs["cutoff"])


def read_profile(case: dict[str, Any]) -> dict[str, Any]:
    mpa = hand_path(case["inputs"])
    runoff = [a - b for a, b in zip(mpa, mpa[1:])]
    return {"mpa": mpa, "runoff": runoff, "remainder": mpa[-1], "sum": sum(runoff, mpa[-1])}


def read_life(case: dict[str, Any]) -> dict[str, Any]:
    mpa = hand_path(case["inputs"])
    return {"mean_life": mean_life(mpa), "core_mean_life": core_mean_life(mpa), "noncore_share": 1 - mpa[1] / mpa[0]}


def read_caps(case: dict[str, Any]) -> dict[str, Any]:
    return {name: overlay(i["segment"], hand_path(i)) for name, i in case["inputs"].items()}


def window(case: dict[str, Any]) -> tuple[Series, date, list[date]]:
    """The estimation window [est_start, est_end] of the fixture, the window end and the breaks."""
    i = case["inputs"]
    start, end = date.fromisoformat(i["est_start"]), date.fromisoformat(i["est_end"])
    rows = [(d, b) for d, b in zip(*load_series(case["fixture"])) if start <= d <= end]
    return ([d for d, _ in rows], [b for _, b in rows]), end, [date.fromisoformat(d) for d in i["break_dates"]]


def read_end_to_end(case: dict[str, Any]) -> dict[str, Any]:
    i = case["inputs"]
    (dates, balances), est_end, breaks = window(case)
    g = log_changes(balances)
    (mu, kappa), sigma, resid = fit(g, dates[1:], breaks)
    mu_star, z = min(mu, ZERO), normal_quantile(ONE - i["confidence"])
    mpa = path(balances[-1], mu_star, sigma, z, i["cutoff"])
    skew, kurt = moments(resid)
    jb = len(g) * (skew ** 2 + (kurt - 3) ** 2 / 4) / 6
    q = ljung_box(resid, 12)
    ov = overlay(i["segment"], mpa)
    bt = backtest(load_series(case["fixture"]), est_end, date.fromisoformat(i["test_end"]), mu_star, sigma, z,
                  i["max_horizon"])
    return {"n": len(g), "mu_hat": mu, "kappa": kappa, "sigma": sigma, "z": z, "mu_star": mu_star,
            "b0": balances[-1], "mpa1": mpa[1], "mpa12": mpa[12], "mpa60": mpa[60], "mpa120": mpa[120],
            "noncore_share": 1 - mpa[1] / mpa[0], "mean_life": mean_life(mpa), "core_mean_life": core_mean_life(mpa),
            "lb_q": q, "lb_p": chi2_tail(q, 12), "jb": jb, "jb_p": chi2_tail(jb, 2), "skew": skew, "kurt": kurt,
            "emp_q": quantile_type7([e / sigma for e in resid], ONE - i["confidence"]),
            "ov_scale": ov["scale"], "ov_cutoff": ov["cutoff"], "ov_overnight": ov["overnight"],
            "ov_core_mean_life": ov["core_mean_life"], "bt_origins": bt["origins"], "bt_pairs": bt["pairs"],
            "bt_exceed": bt["exceed"], "bt_rate": bt["rate"], "bt_pairs_by_h": bt["pairs_by_h"],
            "bt_exceed_by_h": bt["exceed_by_h"]}


def read_exceedance(case: dict[str, Any]) -> dict[str, Any]:
    i = case["inputs"]
    dates = [date.fromisoformat(d) for d in i["dates"]]
    return backtest((dates, i["balances"]), date.fromisoformat(i["origin"]), dates[-1], i["mu_star"], i["sigma"],
                    i["z"], i["max_horizon"])


def read_censoring(case: dict[str, Any]) -> dict[str, Any]:
    i = case["inputs"]
    (dates, balances), est_end, breaks = window(case)
    by_date = {date.fromisoformat(c["date"]): c["balance"] for c in i["censored"]}
    # The value at the origin (the last month end of the window) is not used.
    w = [by_date.get(d, ZERO) if d < est_end else ZERO for d in dates]
    beta, sigma, _ = fit(log_changes(balances, w), dates[1:], breaks)
    mu_star = min(beta[0], ZERO)
    mpa = path(balances[-1], mu_star, sigma, normal_quantile(ONE - i["confidence"]), i["cutoff"])
    return {"mu_hat": beta[0], "mu_star": mu_star, "sigma": sigma, "b0": balances[-1], "core": mpa[1],
            "noncore_share": 1 - mpa[1] / mpa[0], "mean_life": mean_life(mpa), "core_mean_life": core_mean_life(mpa),
            "mpa12": mpa[12], "mpa60": mpa[60], "mpa120": mpa[120], "censored_total": sum(w, ZERO),
            "censored_months": sum(v > 0 for v in w)}


READINGS: dict[str, Callable[[dict[str, Any]], dict[str, Any]]] = {
    "DEC-LOG-01": read_log, "DEC-MPA-01": read_mpa, "DEC-PROF-01": read_profile, "DEC-LIFE-01": read_life,
    "DEC-CAP-01": read_caps, "DEC-E2E-01": read_end_to_end, "DEC-CENS-01": read_censoring,
    "OOS-SCORE-01": read_exceedance,
}


# ---------------------------------------------------------------- comparison
def flatten(value: Any, key: str = "") -> dict[str, Decimal]:
    if isinstance(value, dict):
        return {k: v for name, item in value.items() for k, v in flatten(item, f"{key}.{name}" if key else name).items()}
    if isinstance(value, list):
        return {k: v for i, item in enumerate(value) for k, v in flatten(item, f"{key}[{i}]").items()}
    return {key: Decimal(value)}


def load_case(file: Path) -> dict[str, Any]:
    case: dict[str, Any] = json.loads(file.read_text(encoding="ascii"), parse_float=Decimal)
    return case


def compare(case: dict[str, Any]) -> tuple[int, Decimal, list[str]]:
    """Values compared, the largest difference as a share of the tolerance, and the
    problems: a key only one side has, or a value outside the declared tolerance."""
    with localcontext() as context:
        context.prec = DIGITS
        expected, read = flatten(case["expected"]), flatten(READINGS[case["case"]](case))
        kind, eps = case["tolerance"]["kind"], case["tolerance"]["eps"]
        if kind not in ("abs", "rel"):
            raise ValueError(f"{case['case']}: tolerance kind {kind}")
        problems = [f"{key}: on one side only" for key in sorted(set(expected) ^ set(read))]
        worst = ZERO
        for key in expected.keys() & read.keys():
            reference = expected[key]
            share = abs(read[key] - reference) / (eps * max(ONE, abs(reference)) if kind == "rel" else eps)
            worst = max(worst, share)
            if not share <= 1:
                problems.append(f"{key}: expected {reference}, second reading {read[key]:.17g}")
        return len(expected), worst, problems


def main() -> int:
    getcontext().prec = DIGITS
    failed = False
    for file in sorted(HERE.glob("*.json")):
        case = load_case(file)
        count, worst, problems = compare(case)
        failed = failed or bool(problems)
        print(f"{case['case']}: {'DIFFERENT' if problems else 'agrees'}, {count} values, "
              f"largest difference {worst:.1e} of the tolerance")
        for problem in problems:
            print(f"  {problem}")
    return int(failed)


if __name__ == "__main__":
    sys.exit(main())

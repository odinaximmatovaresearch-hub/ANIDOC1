"""Independent mathematical helpers for scientific tests."""

import itertools
import math
from typing import Iterable, Sequence


def mean(values: Sequence[float]) -> float:
    return sum(values) / len(values)


def var(values: Sequence[float]) -> float:
    average = mean(values)
    return sum((value - average) ** 2 for value in values) / (len(values) - 1)


def pearson(x: Sequence[float], y: Sequence[float]) -> float:
    mx = mean(x)
    my = mean(y)
    numerator = sum((a - mx) * (b - my) for a, b in zip(x, y))
    dx = sum((a - mx) ** 2 for a in x)
    dy = sum((b - my) ** 2 for b in y)
    return numerator / math.sqrt(dx * dy)


def ranks(values: Sequence[float]) -> list[float]:
    sorted_values = sorted(set(values))
    rank_lookup = {}
    for rank, value in enumerate(sorted_values, 1):
        rank_lookup[value] = rank
    return [rank_lookup[value] for value in values]


def t_two_sided_p(t: float, df: float) -> float:
    """Numerically calculate the two-sided Student-t survival probability."""
    from scipy import stats
    return float(2.0 * stats.t.sf(abs(t), df))


def f_sf_d1_2(f: float, df_within: float) -> float:
    """Exact F survival when d1 = 2."""
    from scipy import stats
    return float(stats.f.sf(f, 2, df_within))


def ols(x: Sequence[float], y: Sequence[float]) -> tuple[float, float, float, float, float]:
    mx = mean(x)
    my = mean(y)
    sxx = sum((value - mx) ** 2 for value in x)
    slope = sum((a - mx) * (b - my) for a, b in zip(x, y)) / sxx
    intercept = my - slope * mx
    residuals = [b - (intercept + slope * a) for a, b in zip(x, y)]
    sse = sum(value * value for value in residuals)
    df = len(x) - 2
    residual_variance = sse / df
    slope_se = math.sqrt(residual_variance / sxx)
    intercept_se = math.sqrt(
        residual_variance * (1 / len(x) + mx * mx / sxx)
    )
    sst = sum((b - my) ** 2 for b in y)
    r_squared = 1.0 - sse / sst
    return slope, intercept, slope_se, intercept_se, r_squared


def mann_whitney_u_bruteforce(x: Sequence[float], y: Sequence[float]) -> float:
    return float(sum(a < b for a in x for b in y))


def mann_whitney_exact_two_sided_p(x: Sequence[float], y: Sequence[float]) -> float:
    values = list(x) + list(y)
    nx = len(x)
    total = 0
    extreme = 0
    target_u = mann_whitney_u_bruteforce(x, y)

    for combination in itertools.combinations(range(len(values)), nx):
        selected = set(combination)
        group_x = [values[i] for i in range(len(values)) if i in selected]
        group_y = [values[i] for i in range(len(values)) if i not in selected]
        u = mann_whitney_u_bruteforce(group_x, group_y)
        total += 1
        if u <= target_u:
            extreme += 1

    return 2.0 * extreme / total if extreme * 2 <= total else 1.0


def wilcoxon_exact_two_sided_p(differences: Sequence[float]) -> float:
    nonzero = [abs(value) for value in differences if value != 0]
    n = len(nonzero)
    total = 2 ** n
    target = sum(
        rank for rank, difference in enumerate(differences, 1)
        if difference > 0
    )
    extreme = 0

    for signs in itertools.product((-1, 1), repeat=n):
        w_plus = sum(
            rank * 1
            for rank, sign in enumerate(signs, 1)
            if sign > 0
        )
        if w_plus <= min(target, sum(range(1, n + 1)) - target):
            extreme += 1
        elif w_plus >= max(target, sum(range(1, n + 1)) - target):
            extreme += 1

    return 2.0 * extreme / total
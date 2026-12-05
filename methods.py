"""Statistical methods — one explicit implementation per test.

Design rules
------------
* Each test has its own function and its own exact name in the result. No function stands in for another test.
* Reliable library routines (SciPy >= 1.11) compute test statistics, p-values and confidence intervals.
  Effect sizes and sums of squares are computed here from documented formulas and verified by independent tests.
* Missing values are handled explicitly: ``missing="error"`` (default) raises; ``missing="drop"`` removes them
  (listwise for paired data) and **reports the number removed** in quality checks and warnings.
* Invalid input raises :class:`core.exceptions.ValidationError`; it is never silently repaired.
* p-values are reported exactly; interpretation text never equates statistical significance with biological
  importance.
"""
from __future__ import annotations

import math
from typing import Any, Mapping, Sequence

import numpy as np
from scipy import stats as sps

from core.exceptions import ValidationError
from core.results import QualityCheck, ScientificResult, canonical_checksum

MODULE = "statistics"
ALGORITHM_VERSION = "1.0.0"

REF_SCIPY = "Virtanen P. et al. (2020) SciPy 1.0: fundamental algorithms for scientific computing in Python. Nature Methods 17:261-272."
REF_COHEN = "Cohen J. (1988) Statistical Power Analysis for the Behavioral Sciences, 2nd ed. Lawrence Erlbaum."
REF_HEDGES = "Hedges L.V. (1981) Distribution theory for Glass's estimator of effect size and related estimators. J Educ Stat 6(2):107-128."
REF_STUDENT = "Student (1908) The probable error of a mean. Biometrika 6(1):1-25."
REF_WELCH = "Welch B.L. (1947) The generalization of 'Student's' problem when several different population variances are involved. Biometrika 34:28-35."
REF_SATTERTHWAITE = "Satterthwaite F.E. (1946) An approximate distribution of estimates of variance components. Biometrics Bulletin 2(6):110-114."
REF_MWU = "Mann H.B., Whitney D.R. (1947) On a test of whether one of two random variables is stochastically larger than the other. Ann Math Stat 18(1):50-60."
REF_WILCOXON = "Wilcoxon F. (1945) Individual comparisons by ranking methods. Biometrics Bulletin 1(6):80-83."
REF_KW = "Kruskal W.H., Wallis W.A. (1952) Use of ranks in one-criterion variance analysis. J Am Stat Assoc 47(260):583-621."
REF_TUKEY = "Tukey J.W. (1949) Comparing individual means in the analysis of variance. Biometrics 5(2):99-114."
REF_DUNNETT = "Dunnett C.W. (1955) A multiple comparison procedure for comparing several treatments with a control. J Am Stat Assoc 50(272):1096-1121."
REF_HOLM = "Holm S. (1979) A simple sequentially rejective multiple test procedure. Scand J Statist 6(2):65-70."
REF_BH = "Benjamini Y., Hochberg Y. (1995) Controlling the false discovery rate. J R Stat Soc B 57(1):289-300."
REF_SW = "Shapiro S.S., Wilk M.B. (1965) An analysis of variance test for normality (complete samples). Biometrika 52:591-611."
REF_BF = "Brown M.B., Forsythe A.B. (1974) Robust tests for the equality of variances. J Am Stat Assoc 69(346):364-367."
REF_KERBY = "Kerby D.S. (2014) The simple difference formula: an approach to teaching nonparametric correlation. Comprehensive Psychology 3:11.IT.3.1."
REF_FISHER = "Fisher R.A. (1921) On the 'probable error' of a coefficient of correlation deduced from a small sample. Metron 1:3-32."
REF_BONETT = "Bonett D.G., Wright T.A. (2000) Sample size requirements for estimating Pearson, Kendall and Spearman correlations. Psychometrika 65:23-28."

SIGNIFICANCE_NOTE = ("A p-value is the probability of data at least this extreme if the null hypothesis and all model "
                     "assumptions were true. It is not the probability that the hypothesis is true, and statistical "
                     "significance does not establish biological or clinical importance.")
_ALT = ("two-sided", "less", "greater")


# ---------------------------------------------------------------------------
# input handling
# ---------------------------------------------------------------------------
def _to_array(label: str, x: Any, missing: str) -> tuple[np.ndarray, int]:
    """Convert to a float array; return (array, number_of_missing_removed)."""
    if missing not in ("error", "drop"):
        raise ValidationError("missing must be 'error' or 'drop'.")
    try:
        arr = np.asarray([np.nan if v is None else v for v in list(x)], dtype=float)
    except (TypeError, ValueError) as exc:
        raise ValidationError(f"'{label}' contains non-numeric values.") from exc
    if arr.ndim != 1:
        raise ValidationError(f"'{label}' must be one-dimensional.")
    if np.isinf(arr).any():
        raise ValidationError(f"'{label}' contains infinite values.")
    n_missing = int(np.isnan(arr).sum())
    if n_missing and missing == "error":
        raise ValidationError(f"'{label}' contains {n_missing} missing value(s); remove them or pass missing='drop'.")
    arr = arr[~np.isnan(arr)]
    if arr.size == 0:
        raise ValidationError(f"'{label}' has no valid observations.")
    return arr, n_missing


def _paired_arrays(x: Any, y: Any, missing: str, labels: tuple[str, str] = ("x", "y")) -> tuple[np.ndarray, np.ndarray, int]:
    if missing not in ("error", "drop"):
        raise ValidationError("missing must be 'error' or 'drop'.")
    try:
        a = np.asarray([np.nan if v is None else v for v in list(x)], dtype=float)
        b = np.asarray([np.nan if v is None else v for v in list(y)], dtype=float)
    except (TypeError, ValueError) as exc:
        raise ValidationError("Paired data contain non-numeric values.") from exc
    if a.shape != b.shape or a.ndim != 1:
        raise ValidationError(f"Paired samples must have the same length (got {a.size} and {b.size}).")
    if np.isinf(a).any() or np.isinf(b).any():
        raise ValidationError("Paired data contain infinite values.")
    bad = np.isnan(a) | np.isnan(b)
    n_drop = int(bad.sum())
    if n_drop and missing == "error":
        raise ValidationError(f"{n_drop} pair(s) contain missing values; remove them or pass missing='drop' (listwise deletion).")
    a, b = a[~bad], b[~bad]
    if a.size == 0:
        raise ValidationError("No complete pairs remain.")
    return a, b, n_drop


def _groups_dict(groups: Mapping[str, Sequence[float]] | Sequence[Sequence[float]], missing: str, min_groups: int = 2) -> tuple[dict[str, np.ndarray], dict[str, int]]:
    if not isinstance(groups, Mapping):
        groups = {f"group_{i + 1}": g for i, g in enumerate(groups)}
    if len(groups) < min_groups:
        raise ValidationError(f"At least {min_groups} groups are required.")
    out, dropped = {}, {}
    for k, g in groups.items():
        out[str(k)], dropped[str(k)] = _to_array(str(k), g, missing)
    return out, dropped


def _missing_checks(dropped: Mapping[str, int], warnings: list[str]) -> list[QualityCheck]:
    total = sum(dropped.values())
    if total:
        detail = ", ".join(f"{k}: {v}" for k, v in dropped.items() if v)
        warnings.append(f"{total} missing value(s) were removed (missing='drop'): {detail}.")
        return [QualityCheck("missing_values", "warning", f"{total} removed ({detail})")]
    return [QualityCheck("missing_values", "passed", "No missing values.")]


def _normality(label: str, x: np.ndarray) -> QualityCheck:
    n = x.size
    if n < 3:
        return QualityCheck(f"normality_{label}", "not_tested", f"n={n}: Shapiro-Wilk needs n>=3.")
    if n > 5000:
        return QualityCheck(f"normality_{label}", "not_tested", "n>5000: Shapiro-Wilk p-value unreliable.")
    if np.ptp(x) == 0:
        return QualityCheck(f"normality_{label}", "not_tested", "All values identical.")
    w, p = sps.shapiro(x)
    status = "passed" if p >= 0.05 else "warning"
    note = "" if n >= 20 else " Low power at this n: a non-significant result does not demonstrate normality."
    return QualityCheck(f"normality_{label}", status, f"Shapiro-Wilk W={w:.4f}, p={p:.4g}.{note}")


def _finish(method: str, params: dict, inputs: dict, result: dict, uncertainty: dict, checks: list[QualityCheck],
            warnings: list[str], limitations: list[str], refs: list[str], checksum_payload: Any) -> ScientificResult:
    return ScientificResult(
        module=MODULE, method=method, algorithm_version=ALGORITHM_VERSION, parameters=params, input_summary=inputs,
        input_checksum=canonical_checksum(checksum_payload), result=result, uncertainty=uncertainty,
        quality_checks=checks, warnings=warnings, limitations=limitations + [SIGNIFICANCE_NOTE], references=refs + [REF_SCIPY],
    ).finalize()


def _check_alt(alternative: str) -> None:
    if alternative not in _ALT:
        raise ValidationError(f"alternative must be one of {_ALT}.")


def _check_conf(confidence: float) -> None:
    if not (0.5 <= confidence < 1.0):
        raise ValidationError("confidence must be in [0.5, 1).")


def _f(v: Any) -> float | None:
    return None if v is None or (isinstance(v, float) and math.isnan(v)) else float(v)


# ---------------------------------------------------------------------------
# descriptive statistics
# ---------------------------------------------------------------------------
def descriptive_statistics(x: Sequence[float], confidence: float = 0.95, missing: str = "error", label: str = "x") -> ScientificResult:
    """n, mean, median, sample SD (ddof=1), SEM, t-based CI of the mean, min, max, quartiles."""
    _check_conf(confidence)
    arr, n_missing = _to_array(label, x, missing)
    warnings: list[str] = []
    checks = _missing_checks({label: n_missing}, warnings)
    n = arr.size
    mean = float(arr.mean())
    res: dict[str, Any] = {"n": n, "mean": mean, "median": float(np.median(arr)), "min": float(arr.min()), "max": float(arr.max()),
                           "q1": float(np.percentile(arr, 25)), "q3": float(np.percentile(arr, 75))}
    unc: dict[str, Any] = {}
    if n >= 2:
        sd = float(arr.std(ddof=1))
        sem = sd / math.sqrt(n)
        tcrit = float(sps.t.ppf(0.5 + confidence / 2, n - 1))
        res.update(sd=sd, sem=sem)
        unc = {"ci_mean": [mean - tcrit * sem, mean + tcrit * sem], "confidence": confidence, "df": n - 1, "t_critical": tcrit,
               "method": "t-distribution, df = n-1"}
        if n < 5:
            warnings.append(f"n={n}: interval estimates are very imprecise.")
    else:
        res.update(sd=None, sem=None)
        warnings.append("n=1: SD, SEM and CI are undefined.")
    return _finish("Descriptive statistics", {"confidence": confidence, "missing": missing}, {label: {"n": n, "n_missing_removed": n_missing}},
                   res, unc, checks, warnings, ["Quartiles use linear interpolation (NumPy default)."], [], {label: arr.tolist()})


# ---------------------------------------------------------------------------
# two-sample / paired parametric tests
# ---------------------------------------------------------------------------
def _two_group_prep(x, y, missing):
    a, na = _to_array("x", x, missing)
    b, nb = _to_array("y", y, missing)
    if a.size < 2 or b.size < 2:
        raise ValidationError("Each group needs at least 2 observations.")
    if np.ptp(a) == 0 and np.ptp(b) == 0:
        raise ValidationError("Both groups have zero variance; the t statistic is undefined.")
    return a, b, {"x": na, "y": nb}


def _common_t_checks(a: np.ndarray, b: np.ndarray, warnings: list[str]) -> list[QualityCheck]:
    checks = [_normality("x", a), _normality("y", b)]
    for c in checks:
        if c.status == "warning":
            warnings.append(f"{c.name}: {c.detail}")
    if a.size < 3 or b.size < 3:
        warnings.append("Very small group(s): parametric assumptions cannot be assessed; consider exact/non-parametric methods and report effect sizes with CIs.")
    return checks


def student_t_test(x: Sequence[float], y: Sequence[float], alternative: str = "two-sided", confidence: float = 0.95,
                   missing: str = "error") -> ScientificResult:
    """Independent two-sample Student's t-test (pooled variance, assumes equal population variances)."""
    _check_alt(alternative); _check_conf(confidence)
    a, b, dropped = _two_group_prep(x, y, missing)
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings) + _common_t_checks(a, b, warnings)
    n1, n2 = a.size, b.size
    t = sps.ttest_ind(a, b, equal_var=True, alternative=alternative)
    ci = t.confidence_interval(confidence_level=confidence)
    df = float(t.df)
    v1, v2 = a.var(ddof=1), b.var(ddof=1)
    sp = math.sqrt(((n1 - 1) * v1 + (n2 - 1) * v2) / df)
    diff = float(a.mean() - b.mean())
    d = diff / sp
    j = 1 - 3 / (4 * df - 1)  # Hedges small-sample correction
    se_d = math.sqrt((n1 + n2) / (n1 * n2) + d * d / (2 * (n1 + n2)))
    z = float(sps.norm.ppf(0.5 + confidence / 2))
    if v1 > 0 and v2 > 0:
        lev = sps.levene(a, b, center="median")
        if lev.pvalue < 0.05:
            warnings.append(f"Brown-Forsythe test suggests unequal variances (p={lev.pvalue:.4g}); Welch's t-test is more appropriate.")
        checks.append(QualityCheck("equal_variances", "passed" if lev.pvalue >= 0.05 else "warning", f"Brown-Forsythe W={lev.statistic:.4f}, p={lev.pvalue:.4g}."))
    res = {"test": "Independent two-sample Student's t-test (pooled variance)", "n": [n1, n2], "means": [float(a.mean()), float(b.mean())],
           "sds": [math.sqrt(v1), math.sqrt(v2)], "mean_difference_x_minus_y": diff, "t": float(t.statistic), "df": df,
           "p_value": float(t.pvalue), "alternative": alternative, "pooled_sd": sp,
           "cohens_d": d, "hedges_g": d * j}
    unc = {"ci_mean_difference": [float(ci.low), float(ci.high)], "confidence": confidence,
           "ci_cohens_d_approx": [d - z * se_d, d + z * se_d], "ci_d_method": "large-sample normal approximation (Hedges & Olkin); approximate for small n"}
    return _finish("Independent two-sample Student's t-test", {"alternative": alternative, "confidence": confidence, "missing": missing},
                   {"x": {"n": n1}, "y": {"n": n2}}, res, unc, checks, warnings,
                   ["Assumes independent observations, approximately normal populations and equal variances.",
                    "For small n, normality cannot be verified."], [REF_STUDENT, REF_COHEN, REF_HEDGES], {"x": a.tolist(), "y": b.tolist()})


def welch_t_test(x: Sequence[float], y: Sequence[float], alternative: str = "two-sided", confidence: float = 0.95,
                 missing: str = "error") -> ScientificResult:
    """Independent two-sample Welch's t-test (unequal variances; Welch-Satterthwaite degrees of freedom)."""
    _check_alt(alternative); _check_conf(confidence)
    a, b, dropped = _two_group_prep(x, y, missing)
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings) + _common_t_checks(a, b, warnings)
    t = sps.ttest_ind(a, b, equal_var=False, alternative=alternative)
    ci = t.confidence_interval(confidence_level=confidence)
    v1, v2 = a.var(ddof=1), b.var(ddof=1)
    d_av = float((a.mean() - b.mean()) / math.sqrt((v1 + v2) / 2)) if (v1 + v2) > 0 else None
    res = {"test": "Independent two-sample Welch's t-test (unequal variances)", "n": [a.size, b.size], "means": [float(a.mean()), float(b.mean())],
           "sds": [math.sqrt(v1), math.sqrt(v2)], "mean_difference_x_minus_y": float(a.mean() - b.mean()), "t": float(t.statistic),
           "df": float(t.df), "df_method": "Welch-Satterthwaite", "p_value": float(t.pvalue), "alternative": alternative,
           "cohens_d_av": d_av, "effect_size_definition": "mean difference / sqrt((s1^2 + s2^2)/2)"}
    unc = {"ci_mean_difference": [float(ci.low), float(ci.high)], "confidence": confidence}
    return _finish("Independent two-sample Welch's t-test", {"alternative": alternative, "confidence": confidence, "missing": missing},
                   {"x": {"n": a.size}, "y": {"n": b.size}}, res, unc, checks, warnings,
                   ["Assumes independent observations and approximately normal populations; no equal-variance assumption.",
                    "No confidence interval is given for the standardised effect size."], [REF_WELCH, REF_SATTERTHWAITE, REF_COHEN], {"x": a.tolist(), "y": b.tolist()})


def paired_t_test(x: Sequence[float], y: Sequence[float], alternative: str = "two-sided", confidence: float = 0.95,
                  missing: str = "error") -> ScientificResult:
    """Paired t-test on within-pair differences (x - y). Use only for genuinely paired/matched observations."""
    _check_alt(alternative); _check_conf(confidence)
    a, b, n_drop = _paired_arrays(x, y, missing)
    if a.size < 2:
        raise ValidationError("At least 2 complete pairs are required.")
    diff = a - b
    if np.ptp(diff) == 0:
        raise ValidationError("All paired differences are identical (zero variance); the t statistic is undefined.")
    warnings: list[str] = []
    checks = _missing_checks({"pairs": n_drop}, warnings) + [_normality("differences", diff)]
    if checks[-1].status == "warning":
        warnings.append(f"{checks[-1].name}: {checks[-1].detail}")
    if a.size < 5:
        warnings.append("Fewer than 5 pairs: normality of differences cannot be assessed meaningfully.")
    t = sps.ttest_rel(a, b, alternative=alternative)
    ci = t.confidence_interval(confidence_level=confidence)
    sd_d = float(diff.std(ddof=1))
    res = {"test": "Paired t-test", "n_pairs": int(a.size), "mean_difference_x_minus_y": float(diff.mean()), "sd_difference": sd_d,
           "t": float(t.statistic), "df": float(t.df), "p_value": float(t.pvalue), "alternative": alternative,
           "cohens_dz": float(diff.mean() / sd_d), "effect_size_definition": "mean(diff) / sd(diff)"}
    return _finish("Paired t-test", {"alternative": alternative, "confidence": confidence, "missing": missing}, {"pairs": int(a.size)}, res,
                   {"ci_mean_difference": [float(ci.low), float(ci.high)], "confidence": confidence}, checks, warnings,
                   ["Requires true pairing; treating independent samples as paired (or vice-versa) invalidates the test.",
                    "Assumes differences are approximately normal."], [REF_STUDENT, REF_COHEN], {"x": a.tolist(), "y": b.tolist()})


# ---------------------------------------------------------------------------
# one-way ANOVA and post-hoc procedures
# ---------------------------------------------------------------------------
def one_way_anova(groups: Mapping[str, Sequence[float]] | Sequence[Sequence[float]], missing: str = "error") -> ScientificResult:
    """Fixed-effects one-way ANOVA (classical F test) with eta-squared and omega-squared."""
    g, dropped = _groups_dict(groups, missing)
    if any(v.size < 2 for v in g.values()):
        raise ValidationError("Each group needs at least 2 observations.")
    k, N = len(g), sum(v.size for v in g.values())
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings)
    allv = np.concatenate(list(g.values()))
    grand = allv.mean()
    ss_b = float(sum(v.size * (v.mean() - grand) ** 2 for v in g.values()))
    ss_w = float(sum(((v - v.mean()) ** 2).sum() for v in g.values()))
    ss_t = ss_b + ss_w
    if ss_w == 0:
        raise ValidationError("Within-group variance is zero in every group; F is undefined.")
    df_b, df_w = k - 1, N - k
    ms_w = ss_w / df_w
    f = sps.f_oneway(*g.values())
    resid = np.concatenate([v - v.mean() for v in g.values()])
    checks.append(_normality("pooled_residuals", resid))
    if checks[-1].status == "warning":
        warnings.append(f"{checks[-1].name}: {checks[-1].detail}")
    if all(np.ptp(v) > 0 for v in g.values()):
        lev = sps.levene(*g.values(), center="median")
        checks.append(QualityCheck("equal_variances", "passed" if lev.pvalue >= 0.05 else "warning", f"Brown-Forsythe W={lev.statistic:.4f}, p={lev.pvalue:.4g}."))
        if lev.pvalue < 0.05:
            warnings.append(f"Brown-Forsythe test suggests unequal variances (p={lev.pvalue:.4g}); classical ANOVA may be unreliable (consider Welch ANOVA - not implemented here).")
    sizes = [v.size for v in g.values()]
    if max(sizes) / min(sizes) > 2:
        warnings.append("Group sizes are markedly unbalanced; ANOVA is less robust to variance heterogeneity.")
    if k >= 3:
        warnings.append("A significant omnibus F test does not say which groups differ; use an appropriate post-hoc procedure (Tukey HSD or Dunnett) with multiplicity control.")
    res = {"test": "One-way ANOVA (classical F test)", "k_groups": k, "N": N, "df_between": df_b, "df_within": df_w,
           "ss_between": ss_b, "ss_within": ss_w, "ss_total": ss_t, "ms_between": ss_b / df_b, "ms_within": ms_w,
           "F": float(f.statistic), "p_value": float(f.pvalue), "eta_squared": ss_b / ss_t,
           "omega_squared": (ss_b - df_b * ms_w) / (ss_t + ms_w),
           "group_summary": {k_: {"n": int(v.size), "mean": float(v.mean()), "sd": float(v.std(ddof=1))} for k_, v in g.items()}}
    return _finish("One-way ANOVA (classical F test)", {"missing": missing}, {k_: {"n": int(v.size)} for k_, v in g.items()}, res,
                   {"note": "Effect sizes are point estimates; omega-squared can be slightly negative when the true effect is ~0."},
                   checks, warnings, ["Assumes independent observations, normal residuals and equal variances.",
                                       "Does not adjust for multiple outcomes or repeated measures (use mixed models for the latter - not implemented)."],
                   [REF_COHEN], {k_: v.tolist() for k_, v in g.items()})


def tukey_hsd(groups: Mapping[str, Sequence[float]] | Sequence[Sequence[float]], confidence: float = 0.95, missing: str = "error") -> ScientificResult:
    """Tukey HSD (Tukey-Kramer for unequal n) all-pairwise comparisons with familywise-adjusted p-values and CIs."""
    _check_conf(confidence)
    g, dropped = _groups_dict(groups, missing)
    if any(v.size < 2 for v in g.values()):
        raise ValidationError("Each group needs at least 2 observations.")
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings)
    names = list(g)
    r = sps.tukey_hsd(*g.values())
    ci = r.confidence_interval(confidence_level=confidence)
    rows = []
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            rows.append({"group_a": names[i], "group_b": names[j], "mean_difference_a_minus_b": float(r.statistic[i, j]),
                         "ci_low": float(ci.low[i, j]), "ci_high": float(ci.high[i, j]), "p_adjusted": float(r.pvalue[i, j])})
    warnings.append("Tukey HSD assumes equal variances and independent normal errors; p-values are already adjusted for all pairwise comparisons.")
    return _finish("Tukey HSD (Tukey-Kramer) post-hoc comparisons", {"confidence": confidence, "missing": missing},
                   {k: {"n": int(v.size)} for k, v in g.items()}, {"comparisons": rows, "n_comparisons": len(rows)},
                   {"confidence": confidence, "method": "studentized range distribution"}, checks, warnings,
                   ["Should follow, not replace, assessment of assumptions."], [REF_TUKEY], {k: v.tolist() for k, v in g.items()})


def dunnett_test(control: Sequence[float], treatments: Mapping[str, Sequence[float]], alternative: str = "two-sided",
                 confidence: float = 0.95, missing: str = "error") -> ScientificResult:
    """Dunnett's test: each treatment versus one control, familywise-adjusted p-values and CIs."""
    _check_alt(alternative); _check_conf(confidence)
    ctrl, nc = _to_array("control", control, missing)
    t, dropped = _groups_dict(treatments, missing, min_groups=1)
    dropped["control"] = nc
    if ctrl.size < 2 or any(v.size < 2 for v in t.values()):
        raise ValidationError("Control and each treatment need at least 2 observations.")
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings)
    r = sps.dunnett(*t.values(), control=ctrl, alternative=alternative)
    ci = r.confidence_interval(confidence_level=confidence)
    # NOTE: scipy's ``statistic`` is the Dunnett t-value, not the mean difference -> compute the difference explicitly.
    rows = [{"treatment": name, "mean_difference_treatment_minus_control": float(t[name].mean() - ctrl.mean()), "t_statistic": float(r.statistic[i]),
             "ci_low": float(ci.low[i]), "ci_high": float(ci.high[i]), "p_adjusted": float(r.pvalue[i])} for i, name in enumerate(t)]
    warnings.append("Dunnett's test assumes equal variances and independent normal errors; p-values are adjusted for the number of treatment-vs-control comparisons only.")
    return _finish("Dunnett's test (treatments vs control)", {"alternative": alternative, "confidence": confidence, "missing": missing},
                   {"control": {"n": int(ctrl.size)}, **{k: {"n": int(v.size)} for k, v in t.items()}}, {"comparisons": rows, "n_comparisons": len(rows)},
                   {"confidence": confidence}, checks, warnings, ["Does not compare treatments with each other."], [REF_DUNNETT],
                   {"control": ctrl.tolist(), **{k: v.tolist() for k, v in t.items()}})


# ---------------------------------------------------------------------------
# non-parametric tests
# ---------------------------------------------------------------------------
def mann_whitney_u_test(x: Sequence[float], y: Sequence[float], alternative: str = "two-sided", method: str = "auto",
                        missing: str = "error") -> ScientificResult:
    """Mann-Whitney U (Wilcoxon rank-sum) test for two independent samples, with rank-biserial correlation."""
    _check_alt(alternative)
    if method not in ("auto", "exact", "asymptotic"):
        raise ValidationError("method must be 'auto', 'exact' or 'asymptotic'.")
    a, na = _to_array("x", x, missing)
    b, nb = _to_array("y", y, missing)
    n1, n2 = a.size, b.size
    warnings: list[str] = []
    checks = _missing_checks({"x": na, "y": nb}, warnings)
    ties = len(np.unique(np.concatenate([a, b]))) < n1 + n2
    r = sps.mannwhitneyu(a, b, alternative=alternative, method=method)
    u1 = float(r.statistic)
    used = method if method != "auto" else ("exact" if (min(n1, n2) <= 8 and max(n1, n2) <= 8 and not ties) else "asymptotic (normal approximation, tie-corrected)")
    if ties and method == "exact":
        warnings.append("Ties present: the exact method assumes no ties.")
    if min(n1, n2) < 5:
        warnings.append("Very small sample: the smallest attainable p-value may exceed 0.05.")
    res = {"test": "Mann-Whitney U test", "n": [n1, n2], "U_x": u1, "U_y": n1 * n2 - u1, "p_value": float(r.pvalue), "alternative": alternative,
           "method_requested": method, "method_used_inferred": used, "ties_present": bool(ties),
           "rank_biserial_correlation": 2 * u1 / (n1 * n2) - 1, "common_language_effect_size": u1 / (n1 * n2),
           "effect_size_definition": "rank-biserial r = 2*U_x/(n1*n2) - 1 (positive: x tends to be larger than y); CLES = P(X>Y)+0.5P(X=Y)",
           "medians": [float(np.median(a)), float(np.median(b))]}
    return _finish("Mann-Whitney U test", {"alternative": alternative, "method": method, "missing": missing}, {"x": {"n": n1}, "y": {"n": n2}},
                   res, {}, checks, warnings, ["Tests stochastic dominance; it is a test of medians only if the two distributions have the same shape.",
                                                "Assumes independent observations."], [REF_MWU, REF_KERBY], {"x": a.tolist(), "y": b.tolist()})


def wilcoxon_signed_rank_test(x: Sequence[float], y: Sequence[float] | None = None, alternative: str = "two-sided",
                              missing: str = "error") -> ScientificResult:
    """Wilcoxon signed-rank test on paired differences (x - y), or on x alone against zero when y is None.
    Zero differences are discarded (Wilcoxon's method) and their number is reported."""
    _check_alt(alternative)
    if y is None:
        d, n_drop = _to_array("differences", x, missing)
    else:
        a, b, n_drop = _paired_arrays(x, y, missing)
        d = a - b
    warnings: list[str] = []
    checks = _missing_checks({"pairs": n_drop}, warnings)
    n_zero = int((d == 0).sum())
    nz = d[d != 0]
    if nz.size == 0:
        raise ValidationError("All differences are zero; the test is undefined.")
    ranks = sps.rankdata(np.abs(nz))
    w_plus = float(ranks[nz > 0].sum())
    w_minus = float(ranks[nz < 0].sum())
    r = sps.wilcoxon(nz, alternative=alternative, zero_method="wilcox", method="auto")
    ties = len(np.unique(np.abs(nz))) < nz.size
    if n_zero:
        warnings.append(f"{n_zero} zero difference(s) were discarded (Wilcoxon's zero method).")
    if ties:
        warnings.append("Tied absolute differences: p-value uses the normal approximation with tie correction.")
    if nz.size < 6:
        warnings.append("Fewer than 6 non-zero differences: the smallest attainable two-sided p-value exceeds 0.05.")
    res = {"test": "Wilcoxon signed-rank test", "n_nonzero_differences": int(nz.size), "n_zero_differences_discarded": n_zero,
           "W_plus": w_plus, "W_minus": w_minus, "scipy_statistic": float(r.statistic), "p_value": float(r.pvalue), "alternative": alternative,
           "rank_biserial_correlation": (w_plus - w_minus) / (w_plus + w_minus),
           "effect_size_definition": "matched-pairs rank-biserial r = (W+ - W-)/(W+ + W-)", "median_difference": float(np.median(d))}
    return _finish("Wilcoxon signed-rank test", {"alternative": alternative, "zero_method": "wilcox", "missing": missing}, {"pairs": int(d.size)},
                   res, {}, checks, warnings, ["Requires paired observations and (for the median interpretation) symmetric differences."],
                   [REF_WILCOXON, REF_KERBY], {"d": d.tolist()})


def kruskal_wallis_test(groups: Mapping[str, Sequence[float]] | Sequence[Sequence[float]], missing: str = "error") -> ScientificResult:
    """Kruskal-Wallis H test (tie-corrected, chi-square approximation) with eta-squared_H effect size."""
    g, dropped = _groups_dict(groups, missing)
    if any(v.size < 1 for v in g.values()):
        raise ValidationError("Each group needs at least 1 observation.")
    allv = np.concatenate(list(g.values()))
    if np.ptp(allv) == 0:
        raise ValidationError("All observations are identical; the test is undefined.")
    k, N = len(g), allv.size
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings)
    r = sps.kruskal(*g.values())
    if min(v.size for v in g.values()) < 5:
        warnings.append("A group has fewer than 5 observations: the chi-square approximation may be inaccurate.")
    if k >= 3:
        warnings.append("The omnibus test does not say which groups differ; use pairwise_mann_whitney_holm (explicitly not Dunn's test) with multiplicity control.")
    res = {"test": "Kruskal-Wallis H test", "k_groups": k, "N": N, "H": float(r.statistic), "df": k - 1, "p_value": float(r.pvalue),
           "eta_squared_H": (float(r.statistic) - k + 1) / (N - k), "effect_size_definition": "eta^2_H = (H - k + 1)/(N - k)",
           "group_medians": {k_: float(np.median(v)) for k_, v in g.items()}}
    return _finish("Kruskal-Wallis H test", {"missing": missing}, {k_: {"n": int(v.size)} for k_, v in g.items()}, res, {}, checks, warnings,
                   ["Assumes independent observations; compares rank distributions (a test of medians only under equal shapes)."], [REF_KW],
                   {k_: v.tolist() for k_, v in g.items()})


# ---------------------------------------------------------------------------
# multiple-comparison corrections
# ---------------------------------------------------------------------------
def adjust_pvalues(pvalues: Sequence[float], method: str = "holm") -> ScientificResult:
    """Adjust a family of p-values. Methods: 'bonferroni' and 'holm' (FWER), 'benjamini-hochberg' (FDR)."""
    methods = ("bonferroni", "holm", "benjamini-hochberg")
    if method not in methods:
        raise ValidationError(f"method must be one of {methods}.")
    try:
        p = np.asarray(list(pvalues), dtype=float)
    except (TypeError, ValueError) as exc:
        raise ValidationError("p-values must be numeric.") from exc
    if p.size == 0 or p.ndim != 1:
        raise ValidationError("Provide a non-empty one-dimensional list of p-values.")
    if np.isnan(p).any() or (p < 0).any() or (p > 1).any():
        raise ValidationError("p-values must lie in [0, 1] and contain no missing values.")
    m = p.size
    if method == "bonferroni":
        adj = np.minimum(1.0, p * m)
        ref, ctl = REF_HOLM, "FWER (conservative)"
    elif method == "holm":
        order = np.argsort(p, kind="stable")
        stepped = (m - np.arange(m)) * p[order]
        adj_sorted = np.minimum(1.0, np.maximum.accumulate(stepped))
        adj = np.empty(m)
        adj[order] = adj_sorted
        ref, ctl = REF_HOLM, "FWER"
    else:
        adj = np.asarray(sps.false_discovery_control(p, method="bh"), dtype=float)
        ref, ctl = REF_BH, "FDR (assumes independence or positive dependence)"
    return _finish(f"p-value adjustment: {method}", {"method": method}, {"n_tests": m},
                   {"adjusted": adj.tolist(), "raw": p.tolist(), "n_tests": m, "controls": ctl}, {}, [], [],
                   ["The family of tests must be defined before looking at the data; adjusting a post-hoc-selected subset is not valid."], [ref],
                   {"p": p.tolist(), "method": method})


def pairwise_mann_whitney_holm(groups: Mapping[str, Sequence[float]] | Sequence[Sequence[float]], missing: str = "error") -> ScientificResult:
    """All-pairs Mann-Whitney U tests with Holm adjustment. This is NOT Dunn's test."""
    g, dropped = _groups_dict(groups, missing)
    names = list(g)
    warnings: list[str] = []
    checks = _missing_checks(dropped, warnings)
    pairs, raw = [], []
    for i in range(len(names)):
        for j in range(i + 1, len(names)):
            r = sps.mannwhitneyu(g[names[i]], g[names[j]], alternative="two-sided", method="auto")
            n1, n2 = g[names[i]].size, g[names[j]].size
            pairs.append({"group_a": names[i], "group_b": names[j], "U_a": float(r.statistic), "p_raw": float(r.pvalue),
                          "rank_biserial_correlation": 2 * float(r.statistic) / (n1 * n2) - 1})
            raw.append(float(r.pvalue))
    adj = adjust_pvalues(raw, "holm").result["adjusted"]
    for row, a in zip(pairs, adj):
        row["p_holm"] = a
    warnings.append("Pairwise Mann-Whitney tests do not use the pooled rank structure of the Kruskal-Wallis test (Dunn's test does); results can differ.")
    return _finish("Pairwise Mann-Whitney U tests with Holm adjustment", {"adjustment": "holm", "missing": missing},
                   {k: {"n": int(v.size)} for k, v in g.items()}, {"comparisons": pairs, "n_comparisons": len(pairs)}, {}, checks, warnings,
                   ["Not Dunn's test."], [REF_MWU, REF_HOLM], {k: v.tolist() for k, v in g.items()})


# ---------------------------------------------------------------------------
# correlation and regression
# ---------------------------------------------------------------------------
def correlation(x: Sequence[float], y: Sequence[float], method: str = "pearson", confidence: float = 0.95, missing: str = "error") -> ScientificResult:
    """Pearson or Spearman correlation with p-value and confidence interval (listwise deletion if missing='drop')."""
    if method not in ("pearson", "spearman"):
        raise ValidationError("method must be 'pearson' or 'spearman'.")
    _check_conf(confidence)
    a, b, n_drop = _paired_arrays(x, y, missing)
    n = a.size
    if n < 4:
        raise ValidationError("At least 4 complete pairs are required (the confidence interval needs n>=4).")
    if np.ptp(a) == 0 or np.ptp(b) == 0:
        raise ValidationError("One variable is constant; the correlation is undefined.")
    warnings: list[str] = []
    checks = _missing_checks({"pairs": n_drop}, warnings)
    z = float(sps.norm.ppf(0.5 + confidence / 2))
    if method == "pearson":
        r = sps.pearsonr(a, b)
        coef, p = float(r.statistic), float(r.pvalue)
        if abs(coef) >= 1.0 - 1e-12:
            lo = hi = None
            ci_m = "undefined: |r| = 1 (Fisher z is infinite)"
            warnings.append("Perfect linear correlation (|r| = 1): the confidence interval is undefined.")
        else:
            ci = r.confidence_interval(confidence_level=confidence)
            lo, hi, ci_m = float(ci.low), float(ci.high), "Fisher z transform (exact for bivariate normal)"
        warnings.append("Pearson r measures linear association only and is sensitive to outliers; inspect a scatter plot.")
    else:
        r = sps.spearmanr(a, b)
        coef, p = float(r.statistic), float(r.pvalue)
        if abs(coef) >= 1.0 - 1e-12:
            lo = hi = None
            ci_m = "undefined: |rho| = 1 (Fisher z is infinite)"
            warnings.append("Perfect rank correlation (|rho| = 1): the confidence interval is undefined and no p-value-based claim of certainty is justified at this n.")
        else:
            se = math.sqrt((1 + coef ** 2 / 2) / (n - 3))
            zr = math.atanh(coef)
            lo, hi, ci_m = math.tanh(zr - z * se), math.tanh(zr + z * se), "Bonett-Wright Fisher-z approximation (approximate)"
        if len(np.unique(a)) < n or len(np.unique(b)) < n:
            warnings.append("Ties present: Spearman rho uses average ranks.")
    if n < 10:
        warnings.append("n<10: correlation estimates are highly unstable.")
    warnings.append("Correlation does not imply causation.")
    res = {"test": f"{method.capitalize()} correlation", "n_pairs": n, "coefficient": coef, "p_value": p, "r_squared_pearson_only": coef ** 2 if method == "pearson" else None}
    return _finish(f"{method.capitalize()} correlation", {"method": method, "confidence": confidence, "missing": missing}, {"pairs": n}, res,
                   {"ci": None if lo is None else [lo, hi], "confidence": confidence, "ci_method": ci_m}, checks, warnings, ["Assumes independent pairs."],
                   [REF_FISHER] + ([REF_BONETT] if method == "spearman" else []), {"x": a.tolist(), "y": b.tolist()})


def linear_regression(x: Sequence[float], y: Sequence[float], confidence: float = 0.95, missing: str = "error") -> ScientificResult:
    """Simple ordinary-least-squares regression y = a + b x with SEs, CIs and basic diagnostics."""
    _check_conf(confidence)
    a, b, n_drop = _paired_arrays(x, y, missing)
    n = a.size
    if n < 3:
        raise ValidationError("At least 3 complete pairs are required.")
    if np.ptp(a) == 0:
        raise ValidationError("x is constant; the slope is undefined.")
    warnings: list[str] = []
    checks = _missing_checks({"pairs": n_drop}, warnings)
    r = sps.linregress(a, b)
    df = n - 2
    tcrit = float(sps.t.ppf(0.5 + confidence / 2, df))
    fitted = r.intercept + r.slope * a
    resid = b - fitted
    sse = float((resid ** 2).sum())
    s = math.sqrt(sse / df) if df > 0 else float("nan")
    sxx = float(((a - a.mean()) ** 2).sum())
    h = 1.0 / n + (a - a.mean()) ** 2 / sxx
    with np.errstate(divide="ignore", invalid="ignore"):
        std_res = resid / (s * np.sqrt(1 - h))
        cook = (resid ** 2 / (2 * s * s)) * h / (1 - h) ** 2
    checks.append(_normality("residuals", resid) if n >= 3 else QualityCheck("normality_residuals", "not_tested", "n<3"))
    if checks[-1].status == "warning":
        warnings.append(f"{checks[-1].name}: {checks[-1].detail}")
    if df == 0:
        warnings.append("n=3 gives 1 residual degree of freedom; inference is extremely unreliable.")
    outl = int(np.sum(np.abs(std_res) > 3)) if sse > 0 else 0
    infl = int(np.sum(cook > 1)) if sse > 0 else 0
    if outl:
        warnings.append(f"{outl} observation(s) with |standardised residual| > 3.")
    if infl:
        warnings.append(f"{infl} observation(s) with Cook's distance > 1 (influential).")
    res = {"test": "Simple linear regression (OLS)", "n": n, "slope": float(r.slope), "intercept": float(r.intercept), "slope_se": float(r.stderr),
           "intercept_se": float(r.intercept_stderr), "r_squared": float(r.rvalue ** 2), "p_value_slope": float(r.pvalue), "df_residual": df,
           "residual_sd": s, "max_abs_standardised_residual": float(np.nanmax(np.abs(std_res))) if sse > 0 else 0.0,
           "max_cooks_distance": float(np.nanmax(cook)) if sse > 0 else 0.0}
    unc = {"ci_slope": [float(r.slope - tcrit * r.stderr), float(r.slope + tcrit * r.stderr)],
           "ci_intercept": [float(r.intercept - tcrit * r.intercept_stderr), float(r.intercept + tcrit * r.intercept_stderr)], "confidence": confidence}
    return _finish("Simple linear regression (OLS)", {"confidence": confidence, "missing": missing}, {"pairs": n}, res, unc, checks, warnings,
                   ["Assumes linearity, independent errors, constant variance and normal residuals; only residual normality and outliers/influence are checked here.",
                    "Extrapolation beyond the observed x range is not supported."], [], {"x": a.tolist(), "y": b.tolist()})

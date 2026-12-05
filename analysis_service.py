"""UI-independent orchestration of statistical analyses (no Streamlit imports)."""
from __future__ import annotations

from typing import Any, Callable

from core.exceptions import ValidationError
from core.results import ScientificResult
from modules.statistics import methods as M
from modules.statistics.parsing import parse_numbers

# key -> (label, kind). kind: one | two | paired | multi | multi_control | xy | pvalues
STATISTICAL_TESTS: dict[str, tuple[str, str]] = {
    "descriptive": ("Descriptive statistics", "one"),
    "student_t": ("Independent Student's t-test (equal variances)", "two"),
    "welch_t": ("Independent Welch's t-test (unequal variances)", "two"),
    "mann_whitney": ("Mann–Whitney U test (independent)", "two"),
    "paired_t": ("Paired t-test", "paired"),
    "wilcoxon": ("Wilcoxon signed-rank test (paired)", "paired"),
    "anova": ("One-way ANOVA", "multi"),
    "tukey": ("Tukey HSD post-hoc (all pairs)", "multi"),
    "kruskal": ("Kruskal–Wallis H test", "multi"),
    "pairwise_mwu_holm": ("Pairwise Mann–Whitney + Holm (not Dunn's)", "multi"),
    "dunnett": ("Dunnett's test (vs first group = control)", "multi_control"),
    "pearson": ("Pearson correlation", "xy"),
    "spearman": ("Spearman correlation", "xy"),
    "linear_regression": ("Simple linear regression (OLS)", "xy"),
    "adjust_p": ("Multiple-comparison p-value adjustment", "pvalues"),
}


def run_statistical_test(key: str, texts: dict[str, str], *, alternative: str = "two-sided", confidence: float = 0.95,
                         drop_missing: bool = False, adjust_method: str = "holm") -> ScientificResult:
    """Parse pasted data and run exactly the requested test. Raises ValidationError for bad input."""
    if key not in STATISTICAL_TESTS:
        raise ValidationError(f"Unknown test '{key}'.")
    kind = STATISTICAL_TESTS[key][1]
    miss = "drop" if drop_missing else "error"
    data = {name: parse_numbers(t, name) for name, t in texts.items()}
    vals = list(data.values())
    if kind == "one":
        return M.descriptive_statistics(vals[0], confidence, miss, label=list(data)[0])
    if kind == "two":
        a, b = _need(vals, 2)
        fn: Callable[..., ScientificResult] = {"student_t": M.student_t_test, "welch_t": M.welch_t_test}.get(key)  # type: ignore[assignment]
        if key == "mann_whitney":
            return M.mann_whitney_u_test(a, b, alternative, "auto", miss)
        return fn(a, b, alternative, confidence, miss)
    if kind == "paired":
        a, b = _need(vals, 2)
        return M.paired_t_test(a, b, alternative, confidence, miss) if key == "paired_t" else M.wilcoxon_signed_rank_test(a, b, alternative, miss)
    if kind == "multi":
        groups = {k: v for k, v in data.items()}
        return {"anova": lambda: M.one_way_anova(groups, miss), "tukey": lambda: M.tukey_hsd(groups, confidence, miss),
                "kruskal": lambda: M.kruskal_wallis_test(groups, miss), "pairwise_mwu_holm": lambda: M.pairwise_mann_whitney_holm(groups, miss)}[key]()
    if kind == "multi_control":
        names = list(data)
        if len(names) < 2:
            raise ValidationError("Dunnett's test needs a control and at least one treatment group.")
        return M.dunnett_test(data[names[0]], {k: data[k] for k in names[1:]}, alternative, confidence, miss)
    if kind == "xy":
        a, b = _need(vals, 2)
        if key == "linear_regression":
            return M.linear_regression(a, b, confidence, miss)
        return M.correlation(a, b, key, confidence, miss)
    if kind == "pvalues":
        p = vals[0]
        if any(v is None for v in p):
            raise ValidationError("p-values must not contain missing entries.")
        return M.adjust_pvalues(p, adjust_method)
    raise ValidationError("Unsupported test configuration.")  # pragma: no cover


def _need(vals: list, n: int) -> list:
    if len(vals) < n:
        raise ValidationError(f"This test needs {n} data columns.")
    return vals[:n]


def flatten_scalars(d: dict[str, Any], prefix: str = "") -> list[tuple[str, Any]]:
    """Flatten a result dict into (name, value) rows for display; nested lists/dicts of records are skipped."""
    rows: list[tuple[str, Any]] = []
    for k, v in d.items():
        name = f"{prefix}{k}"
        if isinstance(v, dict) and all(not isinstance(x, (dict, list)) for x in v.values()):
            rows += [(f"{name}.{kk}", vv) for kk, vv in v.items()]
        elif isinstance(v, (str, int, float, bool)) or v is None:
            rows.append((name, v))
        elif isinstance(v, list) and v and all(isinstance(x, (int, float)) for x in v):
            rows.append((name, v))
    return rows


# ---------------------------------------------------------------------------
# reproducibility: re-run from archived inputs and compare
# ---------------------------------------------------------------------------
def make_stat_dataset(key: str, texts: dict[str, str], options: dict[str, Any]) -> dict[str, Any]:
    """The archived input of a statistical analysis (exactly what is needed to re-run it)."""
    return {"test": key, "texts": dict(texts), "options": dict(options)}


def rerun_statistical(content: dict[str, Any]) -> ScientificResult:
    return run_statistical_test(content["test"], content["texts"], **content["options"])


def _close(a: Any, b: Any, rel: float = 1e-9, path: str = "") -> list[str]:
    if isinstance(a, dict) and isinstance(b, dict):
        out: list[str] = []
        for k in sorted(set(a) | set(b)):
            out += _close(a.get(k), b.get(k), rel, f"{path}.{k}" if path else str(k))
        return out
    if isinstance(a, list) and isinstance(b, list):
        if len(a) != len(b):
            return [f"{path}: length {len(a)} vs {len(b)}"]
        return [d for i, (x, y) in enumerate(zip(a, b)) for d in _close(x, y, rel, f"{path}[{i}]")]
    if isinstance(a, float) and isinstance(b, float):
        return [] if abs(a - b) <= rel * max(1.0, abs(a), abs(b)) else [f"{path}: {a!r} vs {b!r}"]
    return [] if a == b else [f"{path}: {a!r} vs {b!r}"]


def compare_with_stored(stored: dict[str, Any], new: ScientificResult) -> dict[str, Any]:
    """Compare a stored result with a fresh re-run. ``reproduced`` is True only when the scientific content matches
    (numeric tolerance 1e-9 relative). Environment differences (e.g. other SciPy version) are reported separately."""
    n = new.to_dict()
    diffs: list[str] = []
    for part in ("result", "uncertainty", "parameters", "input_checksum", "algorithm_version", "status"):
        diffs += _close(stored.get(part), n.get(part), path=part)
    env_diff = {k: (stored.get("environment", {}).get(k), v) for k, v in n["environment"].items()
                if stored.get("environment", {}).get(k) != v and k != "platform"}
    return {"reproduced": not diffs, "differences": diffs[:50], "environment_differences": env_diff,
            "stored_software_version": stored.get("software_version"), "current_software_version": n["software_version"]}

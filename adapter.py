"""Adapter: new ScientificResult  ->  the dict shape consumed by the existing UI, report and review code.

Rule: a ``not_identifiable``/``failed`` analysis maps to ``ic50 = None`` and RED flags carrying the reasons.
The adapter never invents a number and never hides the failure. The full ScientificResult is kept under
``"scientific"`` so provenance (analysis id, checksum, versions, quality checks, limitations, references) is shown and stored.
"""
from __future__ import annotations

import math
from typing import Any, Sequence

import numpy as np
from scipy import stats as sps

from core.results import ScientificResult
from .model import prepare_data


def to_ui_result(sr: ScientificResult, conc: Sequence[float], responses: Sequence[Sequence[float | None]]) -> dict[str, Any]:
    data = prepare_data(conc, responses)
    groups, ctrl = data["groups"], data["control"]
    pts: list[dict[str, Any]] = []
    if ctrl:
        pts.append({"conc": 0.0, "mean": float(np.mean(ctrl)), "sd": float(np.std(ctrl, ddof=1)) if len(ctrl) > 1 else None, "n": len(ctrl)})
    for c, v in groups:
        pts.append({"conc": float(c), "mean": float(np.mean(v)), "sd": float(np.std(v, ddof=1)) if len(v) > 1 else None, "n": len(v)})
    means = np.array([np.mean(v) for _, v in groups])
    logc = np.log10([c for c, _ in groups])
    slope = float(sps.linregress(logc, means).slope) if len(groups) >= 3 else None
    ref = float(np.mean(ctrl)) if ctrl else 100.0
    res = sr.result
    ident = sr.status in ("ok", "ok_with_warnings")
    hill = res.get("hill_slope")
    top, bottom = res.get("top"), res.get("bottom")
    y0 = (top if hill < 0 else bottom) if (ident and hill is not None) else None      # response at zero dose
    yinf = (bottom if hill < 0 else top) if (ident and hill is not None) else None     # response at infinite dose
    flags: list[dict[str, str]] = []
    if not ident:
        flags += [{"level": "RED", "msg": r} for r in res.get("failure_reasons", ["The analysis failed."])]
    else:
        flags += [{"level": "AMBER", "msg": w} for w in sr.warnings]
    level = "RED" if not ident else ("AMBER" if flags else "GREEN")
    gof = res.get("goodness_of_fit", {})
    return {
        "kind": res.get("parameter_name", "IC50"), "unit": sr.parameters.get("unit", ""), "method": sr.method,
        "ic50": res.get("relative_midpoint"), "ic50_ci": sr.uncertainty.get("ci_relative_midpoint"), "ic50_abs": res.get("absolute_midpoint"),
        "hill": hill, "y0": y0, "yinf": yinf, "r2": gof.get("r_squared"), "rmse": gof.get("rmse"),
        "n_conc": len(groups), "min_replicates": min(len(v) for _, v in groups), "constrained": bool(res.get("fixed_parameters")),
        "points": pts, "curve": res.get("curve", {"x": [], "y": []}),
        "trend": {"slope_per_log10": slope, "r": None, "p": None, "direction": "decreasing" if (means[0] >= means[-1]) else "increasing",
                  "response_at_max_conc": float(means[-1]), "max_effect_pct": float(abs(ref - means[-1])), "reference_level": ref},
        "flags": flags, "level": level, "status": sr.status, "analysis_id": sr.analysis_id, "scientific": sr.to_dict(),
    }

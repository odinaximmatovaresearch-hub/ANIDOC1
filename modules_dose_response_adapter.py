from __future__ import annotations

import math
from typing import Any, Sequence

import numpy as np
from scipy import stats as sps

from core.results import ScientificResult
from .model import prepare_data


def to_ui_result(
    sr: ScientificResult,
    conc: Sequence[float],
    responses: Sequence[Sequence[float | None]],
) -> dict[str, Any]:
    data = prepare_data(conc, responses)
    groups = data["groups"]
    control = data["control"]

    points: list[dict[str, Any]] = []

    if control:
        points.append({
            "conc": 0.0,
            "mean": float(np.mean(control)),
            "sd": float(np.std(control, ddof=1)) if len(control) > 1 else None,
            "n": len(control),
        })

    for concentration, values in groups:
        points.append({
            "conc": float(concentration),
            "mean": float(np.mean(values)),
            "sd": float(np.std(values, ddof=1)) if len(values) > 1 else None,
            "n": len(values),
        })

    means = np.array([np.mean(values) for _, values in groups])
    log_concentrations = np.log10([concentration for concentration, _ in groups])

    slope = (
        float(sps.linregress(log_concentrations, means).slope)
        if len(groups) >= 3
        else None
    )

    reference = float(np.mean(control)) if control else 100.0
    result = sr.result
    identifiable = sr.status in ("ok", "ok_with_warnings")

    hill = result.get("hill_slope")
    top = result.get("top")
    bottom = result.get("bottom")

    y0 = (top if hill is not None and hill < 0 else bottom) if identifiable else None
    yinf = (bottom if hill is not None and hill < 0 else top) if identifiable else None

    flags = []
    if not identifiable:
        reasons = result.get(
            "failure_reasons",
            ["The dose-response analysis failed."],
        )
        flags.extend({"level": "RED", "msg": reason} for reason in reasons)
    else:
        flags.extend(
            {"level": "AMBER", "msg": warning}
            for warning in sr.warnings
        )

    level = "RED" if not identifiable else ("AMBER" if flags else "GREEN")
    goodness = result.get("goodness_of_fit", {})

    return {
        "kind": result.get("parameter_name", "IC50"),
        "unit": sr.parameters.get("unit", ""),
        "method": sr.method,
        "ic50": result.get("relative_midpoint"),
        "ic50_ci": sr.uncertainty.get("ci_relative_midpoint"),
        "ic50_abs": result.get("absolute_midpoint"),
        "hill": hill,
        "y0": y0,
        "yinf": yinf,
        "r2": goodness.get("r_squared"),
        "rmse": goodness.get("rmse"),
        "n_conc": len(groups),
        "min_replicates": min(len(values) for _, values in groups),
        "constrained": bool(result.get("fixed_parameters")),
        "points": points,
        "curve": result.get("curve", {"x": [], "y": []}),
        "trend": {
            "slope_per_log10": slope,
            "r": None,
            "p": None,
            "direction": "decreasing"
            if len(means) > 1 and means[0] >= means[-1]
            else "increasing",
            "response_at_max_conc": float(means[-1]),
            "max_effect_pct": float(abs(reference - means[-1]))
            if len(means)
            else 0.0,
            "reference_level": reference,
        },
        "flags": flags,
        "level": level,
        "status": sr.status,
        "analysis_id": sr.analysis_id,
        "scientific": sr.to_dict(),
    }
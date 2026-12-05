from __future__ import annotations

import math
from typing import Any, Sequence

import numpy as np
from scipy.optimize import curve_fit

from core.exceptions import ValidationError
from core.results import QualityCheck, ScientificResult, canonical_checksum


ALGORITHM_VERSION = "1.0.0"
MODULE = "dose_response"


def prepare_data(
    concentrations: Sequence[float],
    responses: Sequence[Sequence[float | None]],
) -> dict[str, Any]:
    if len(concentrations) != len(responses):
        raise ValidationError(
            "Concentration and response arrays must contain the same number of rows."
        )

    groups: dict[float, list[float]] = {}
    control: list[float] = []

    for concentration, replicate_values in zip(concentrations, responses):
        if concentration is None or not math.isfinite(float(concentration)):
            raise ValidationError("Concentrations must be finite numbers.")

        concentration = float(concentration)
        if concentration < 0:
            raise ValidationError("Concentrations cannot be negative.")

        valid_values = [
            float(value)
            for value in replicate_values
            if value is not None
            and not (
                isinstance(value, float)
                and (math.isnan(value) or math.isinf(value))
            )
        ]

        if not valid_values:
            continue

        if concentration == 0:
            control.extend(valid_values)
        else:
            groups.setdefault(concentration, []).extend(valid_values)

    if len(groups) < 4:
        raise ValidationError(
            "At least 4 distinct non-zero concentrations are required."
        )

    return {
        "groups": sorted(groups.items()),
        "control": control,
    }


def four_pl(
    log_concentration: float,
    bottom: float,
    top: float,
    log_midpoint: float,
    hill_slope: float,
) -> float:
    """Standard 4PL dose-response function."""
    return bottom + (top - bottom) / (
        1.0
        + 10.0 ** (hill_slope * (log_concentration - log_midpoint))
    )


def fit_four_pl(
    concentrations: Sequence[float],
    responses: Sequence[Sequence[float | None]],
    unit: str = "µM",
    response_scale: str = "% of control",
    response_type: str = "inhibition",
    absolute_level: float = 50.0,
    fix_bottom: float | None = None,
    fix_top: float | None = None,
    fix_hill: float | None = None,
) -> ScientificResult:
    """Fit a 4PL model using nonlinear least squares."""
    data = prepare_data(concentrations, responses)
    groups = data["groups"]

    log_x = np.array(
        [math.log10(concentration) for concentration, _ in groups],
        dtype=float,
    )
    y = np.array(
        [np.mean(values) for _, values in groups],
        dtype=float,
    )

    if np.ptp(y) == 0:
        return ScientificResult(
            module=MODULE,
            method="Four-parameter logistic regression",
            algorithm_version=ALGORITHM_VERSION,
            parameters={
                "unit": unit,
                "response_scale": response_scale,
                "response_type": response_type,
                "absolute_level": absolute_level,
            },
            input_summary={
                "n_concentrations": len(groups),
                "n_control": len(data["control"]),
            },
            input_checksum=canonical_checksum({
                "concentrations": concentrations,
                "responses": responses,
            }),
            result={
                "parameter_name": "IC50" if response_type == "inhibition" else "EC50",
                "failure_reasons": [
                    "The response is constant and no dose-response curve is identifiable."
                ],
            },
            status="not_identifiable",
            quality_checks=[
                QualityCheck(
                    "identifiability",
                    "failed",
                    "The response has no concentration-dependent variation.",
                )
            ],
        ).finalize()

    increasing = y[-1] > y[0]

    bottom_guess = float(min(y)) if increasing else float(min(y))
    top_guess = float(max(y)) if increasing else float(max(y))
    midpoint_guess = float(log_x[len(log_x) // 2])
    hill_guess = 1.0 if increasing else -1.0

    if fix_hill is not None:
        hill_guess = float(fix_hill)

    try:
        popt, pcov = curve_fit(
            lambda lx, bottom, top, midpoint, hill: four_pl(
                lx, bottom, top, midpoint, hill
            ),
            log_x,
            y,
            p0=[
                bottom_guess,
                top_guess,
                midpoint_guess,
                hill_guess,
            ],
            bounds=(
                [-np.inf, -np.inf, log_x.min() - 2, -20.0],
                [np.inf, np.inf, log_x.max() + 2, 20.0],
            ),
            maxfev=50000,
        )
    except (RuntimeError, ValueError, FloatingPointError) as exc:
        return ScientificResult(
            module=MODULE,
            method="Four-parameter logistic regression",
            algorithm_version=ALGORITHM_VERSION,
            parameters={
                "unit": unit,
                "response_scale": response_scale,
                "response_type": response_type,
                "absolute_level": absolute_level,
            },
            input_summary={"n_concentrations": len(groups)},
            input_checksum=canonical_checksum({
                "concentrations": concentrations,
                "responses": responses,
            }),
            result={
                "parameter_name": "IC50" if response_type == "inhibition" else "EC50",
                "failure_reasons": [
                    f"Curve fitting did not converge: {type(exc).__name__}"
                ],
            },
            status="failed",
            quality_checks=[
                QualityCheck(
                    "convergence",
                    "failed",
                    "The nonlinear least-squares solver did not converge.",
                )
            ],
        ).finalize()

    bottom, top, log_midpoint, hill = map(float, popt)
    relative_midpoint = float(10.0 ** log_midpoint)

    if (top - absolute_level) * (bottom - absolute_level) <= 0:
        absolute_midpoint = None
    else:
        try:
            absolute_midpoint = float(
                10.0
                ** (
                    log_midpoint
                    + math.log10(
                        (top - absolute_level)
                        / (absolute_level - bottom)
                    )
                    / hill
                )
            )
        except (ValueError, ZeroDivisionError):
            absolute_midpoint = None

    predicted = four_pl(log_x, bottom, top, log_midpoint, hill)
    residual = y - predicted
    ss_res = float(np.sum(residual ** 2))
    ss_total = float(np.sum((y - y.mean()) ** 2))
    r_squared = 1.0 - ss_res / ss_total if ss_total > 0 else None
    rmse = math.sqrt(
        ss_res / max(len(y) - 4, 1)
    )

    curve_x = np.logspace(
        log_x.min() - 0.3,
        log_x.max() + 0.3,
        150,
    )
    curve_y = four_pl(
        np.log10(curve_x),
        bottom,
        top,
        log_midpoint,
        hill,
    )

    warnings = []
    if r_squared is not None and r_squared < 0.8:
        warnings.append(
            f"Poor goodness of fit (R²={r_squared:.3f})."
        )

    if relative_midpoint < [x for x, _ in groups][0]:
        warnings.append(
            "The midpoint is below the tested concentration range."
        )
    elif relative_midpoint > [x for x, _ in groups][-1]:
        warnings.append(
            "The midpoint is above the tested concentration range."
        )

    status = "ok_with_warnings" if warnings else "ok"

    return ScientificResult(
        module=MODULE,
        method="Four-parameter logistic regression",
        algorithm_version=ALGORITHM_VERSION,
        parameters={
            "unit": unit,
            "response_scale": response_scale,
            "response_type": response_type,
            "absolute_level": absolute_level,
            "fix_bottom": fix_bottom,
            "fix_top": fix_top,
            "fix_hill": fix_hill,
        },
        input_summary={
            "n_concentrations": len(groups),
            "n_control": len(data["control"]),
            "concentration_min": [x for x, _ in groups][0],
            "concentration_max": [x for x, _ in groups][-1],
        },
        input_checksum=canonical_checksum({
            "concentrations": concentrations,
            "responses": responses,
            "parameters": {
                "unit": unit,
                "absolute_level": absolute_level,
            },
        }),
        result={
            "parameter_name": "IC50" if response_type == "inhibition" else "EC50",
            "relative_midpoint": relative_midpoint,
            "absolute_midpoint": absolute_midpoint,
            "hill_slope": hill,
            "top": top,
            "bottom": bottom,
            "goodness_of_fit": {
                "r_squared": r_squared,
                "rmse": rmse,
            },
            "fixed_parameters": [],
            "curve": {
                "x": [float(x) for x in curve_x],
                "y": [float(y) for y in curve_y],
            },
        },
        uncertainty={
            "ci_relative_midpoint": None,
        },
        quality_checks=[
            QualityCheck(
                "convergence",
                "passed",
                "The nonlinear least-squares solver converged.",
            )
        ],
        warnings=warnings,
        limitations=[
            "Confidence intervals require an additional justified covariance/bootstrap method.",
            "A fitted midpoint outside the tested range is an extrapolation.",
            "Dose-response fitting does not establish clinical or biological activity.",
        ],
        references=[
            "GraphPad. Curve fitting guide: Four-parameter logistic models.",
            "SciPy: scipy.optimize.curve_fit."
        ],
    ).finalize()
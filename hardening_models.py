"""各向同性硬化公式与有界多初值拟合；不包含文件读写。

Hollomon: sigma=K*ep**n.
Swift: sigma=K*(eps0+ep)**n.
Voce: sigma=sigma0+Q*(1-exp(-b*ep)).
SwiftVoce: alpha*Swift+(1-alpha)*Voce; alpha is fixed, never fitted.

Swift/Voce/weighted combination: LS-DYNA Keyword Manual R14,
*DEFINE_CURVE_STRESS, pp.17-134--17-135.
"""

from __future__ import annotations

import numpy as np
from scipy.optimize import least_squares

MODEL_NAMES = ("Hollomon", "Swift", "Voce", "SwiftVoce")
PARAMETERS = {
    "Hollomon": ("K", "n"),
    "Swift": ("K", "eps0", "n"),
    "Voce": ("sigma0", "Q", "b"),
    "SwiftVoce": ("K", "eps0", "n", "sigma0", "Q", "b"),
}
# Initial, lower, upper; stress-valued entries use the input Stress_Unit.
DEFAULT_BOUNDS = {
    "K": (1000.0, 1.0, 10000.0),
    "n": (0.2, 0.001, 2.0),
    "eps0": (0.002, 1e-8, 0.2),
    "sigma0": (300.0, 1.0, 3000.0),
    "Q": (500.0, 1e-6, 10000.0),
    "b": (10.0, 0.001, 1000.0),
}


def hardening(model, ep, parameters, alpha=0.5):
    x = np.asarray(ep, dtype=float)
    p = np.asarray(parameters, dtype=float)
    if model not in PARAMETERS or p.shape != (len(PARAMETERS[model]),):
        raise ValueError("Unknown model or wrong parameter count")
    if (
        not np.isfinite(x).all()
        or np.any(x < 0)
        or not np.isfinite(p).all()
        or np.any(p <= 0)
    ):
        raise ValueError(
            "Finite nonnegative plastic strain and positive parameters required"
        )
    if model == "Hollomon":
        value = p[0] * x ** p[1]
    elif model == "Swift":
        value = p[0] * (p[1] + x) ** p[2]
    elif model == "Voce":
        value = p[0] - p[1] * np.expm1(-p[2] * x)
    else:
        if not np.isfinite(alpha) or not 0 < alpha < 1:
            raise ValueError(
                "SwiftVoce requires fixed 0<alpha<1; use Swift/Voce for endpoints"
            )
        value = alpha * p[0] * (p[1] + x) ** p[2] + (1 - alpha) * (
            p[3] - p[4] * np.expm1(-p[5] * x)
        )
    if not np.isfinite(value).all():
        raise ValueError("Nonfinite hardening prediction")
    return value


def objective_residual(prediction, observed, weight, objective):
    pred, y, w = np.asarray(prediction), np.asarray(observed), np.asarray(weight)
    if objective == "absolute":
        error = pred - y
    elif objective == "relative":
        error = (pred - y) / y
    elif objective == "log":
        if np.any(pred <= 0):
            raise ValueError(
                "Log objective requires positive prediction; Hollomon at EPS=0 is outside this objective domain"
            )
        error = np.log(pred) - np.log(y)
    else:
        raise ValueError("Objective must be absolute, relative or log")
    return np.sqrt(w) * error


def validate_samples(x, y, weight):
    x, y, w = [np.asarray(v, dtype=float) for v in (x, y, weight)]
    if x.ndim != 1 or y.shape != x.shape or w.shape != x.shape or len(x) < 3:
        raise ValueError("At least three paired one-dimensional samples required")
    if (
        not all(np.isfinite(v).all() for v in (x, y, w))
        or np.any(x < 0)
        or np.any(y <= 0)
        or np.any(w <= 0)
    ):
        raise ValueError("Selected samples require finite EPS>=0, stress>0, weight>0")
    if np.any(np.diff(x) <= 0):
        raise ValueError(
            "Selected plastic strain must increase strictly; no sorting or duplicate averaging"
        )
    return x, y, w


def fit_hardening(
    model,
    x,
    y,
    weight,
    bounds=None,
    *,
    alpha=0.5,
    objective="absolute",
    multistart=8,
    seed=42,
    max_nfev=4000,
    error_warning=0.05,
):
    """记录每个初值；缩放参数后检查雅可比，而不是仅信任 success。"""
    x, y, w = validate_samples(x, y, weight)
    names = PARAMETERS[model]
    k = len(names)
    count = len(x)
    if count <= k + 1:
        raise ValueError(f"{model} needs more than {k+1} selected points for AICc")
    definitions = bounds or {name: DEFAULT_BOUNDS[name] for name in names}
    if set(definitions) != set(names):
        raise ValueError(f"Bounds must specify exactly {names}")
    initial, lower, upper = np.asarray([definitions[n] for n in names], dtype=float).T
    if (
        not np.isfinite([initial, lower, upper]).all()
        or np.any(lower <= 0)
        or np.any(upper <= lower)
        or np.any(initial < lower)
        or np.any(initial > upper)
    ):
        raise ValueError(
            "Require finite positive lower < upper and initial inside bounds"
        )
    if (
        not isinstance(multistart, int)
        or multistart < 1
        or not isinstance(max_nfev, int)
        or max_nfev < 1
    ):
        raise ValueError("Positive integer multistart/max_nfev required")
    scale = np.array(
        [
            (
                max(y)
                if n in ("K", "sigma0", "Q")
                else (
                    0.01 if n == "eps0" else (1 / max(x[-1], 0.01) if n == "b" else 1.0)
                )
            )
            for n in names
        ]
    )
    residual_scale = max(y) if objective == "absolute" else 1.0

    def residual(z):
        return (
            objective_residual(hardening(model, x, z * scale, alpha), y, w, objective)
            / residual_scale
        )

    # Early domain validation gives a precise failure instead of penalty fitting.
    residual(initial / scale)
    rng = np.random.default_rng(seed)
    starts = [initial] + [
        np.exp(rng.uniform(np.log(lower), np.log(upper))) for _ in range(multistart - 1)
    ]
    trials = []
    solutions = []
    for index, start in enumerate(starts):
        try:
            sol = least_squares(
                residual,
                start / scale,
                bounds=(lower / scale, upper / scale),
                x_scale="jac",
                max_nfev=max_nfev,
                ftol=1e-11,
                xtol=1e-11,
                gtol=1e-11,
            )
            success = bool(
                sol.success and np.isfinite(sol.fun).all() and np.isfinite(sol.x).all()
            )
            trials.append(
                dict(
                    index=index,
                    initial=start.tolist(),
                    parameters=(sol.x * scale).tolist(),
                    success=success,
                    nfev=int(sol.nfev),
                    message=str(sol.message),
                    scaled_sse=float(sol.fun @ sol.fun),
                )
            )
            if success:
                solutions.append(sol)
        except (ValueError, FloatingPointError, OverflowError) as exc:
            trials.append(
                dict(
                    index=index, initial=start.tolist(), success=False, message=str(exc)
                )
            )
    if not solutions:
        return dict(
            model=model,
            status="FAILED",
            error="No finite converged solution",
            trials=trials,
        )
    best = min(solutions, key=lambda z: float(z.fun @ z.fun))
    p = best.x * scale
    prediction = hardening(model, x, p, alpha)
    error = prediction - y
    relative = error / y
    raw_residual = objective_residual(prediction, y, w, objective)
    sse = float(raw_residual @ raw_residual)
    # Common scale floor prevents machine-precision fits from claiming infinite evidence.
    floor = count * (100 * np.finfo(float).eps * residual_scale) ** 2
    aic = count * np.log(max(sse, floor) / count) + 2 * k
    aicc = float(aic + 2 * k * (k + 1) / (count - k - 1))
    sv = np.linalg.svd(best.jac, compute_uv=False)
    rank = int(np.sum(sv > max(sv[0] * 1e-8, 1e-14)))
    condition = float(sv[0] / sv[-1]) if sv[-1] > 0 else None
    hit = ((p - lower) / (upper - lower) < 1e-5) | (
        (upper - p) / (upper - lower) < 1e-5
    )
    spread = np.ptp(np.array([z.x * scale for z in solutions]), axis=0) / (
        upper - lower
    )
    warnings = []
    if hit.any():
        warnings.append("PARAMETER_BOUNDARY_HIT")
    if rank < k:
        warnings.append("LOCALLY_UNIDENTIFIABLE")
    elif condition is None or condition > 1e6:
        warnings.append("ILL_CONDITIONED_LOCAL_SENSITIVITY")
    if spread.max() > 0.05:
        warnings.append("MULTISTART_PARAMETER_DISAGREEMENT")
    if len(solutions) < len(starts):
        warnings.append("SOME_STARTS_FAILED")
    if max(abs(relative)) > error_warning:
        warnings.append("LARGE_TRAINING_RESIDUAL")
    if model == "Hollomon" and x[0] == 0:
        warnings.append("HOLLOMON_CANNOT_REPRESENT_FINITE_INITIAL_YIELD")
    if x[0] > 0:
        warnings.append("INITIAL_YIELD_IS_EXTRAPOLATED")
    denominator = float(np.sum(w * (y - np.average(y, weights=w)) ** 2))
    severe = {
        "PARAMETER_BOUNDARY_HIT",
        "LOCALLY_UNIDENTIFIABLE",
        "ILL_CONDITIONED_LOCAL_SENSITIVITY",
        "MULTISTART_PARAMETER_DISAGREEMENT",
        "LARGE_TRAINING_RESIDUAL",
        "HOLLOMON_CANNOT_REPRESENT_FINITE_INITIAL_YIELD",
    }
    return dict(
        model=model,
        status="CONVERGED_WITH_WARNINGS" if warnings else "CONVERGED",
        parameters=dict(zip(names, p.tolist())),
        bounds={n: list(definitions[n]) for n in names},
        fixed_alpha=alpha if model == "SwiftVoce" else None,
        free_parameters=k,
        initial_yield_prediction=float(hardening(model, np.array([0.0]), p, alpha)[0]),
        statistics=dict(
            RMSE=float(np.sqrt(np.mean(error**2))),
            MAE=float(np.mean(abs(error))),
            MAPE=float(np.mean(abs(relative))),
            Max_Relative_Error=float(max(abs(relative))),
            Weighted_R2=(
                1 - float(np.sum(w * error**2)) / denominator
                if denominator > 0
                else None
            ),
            Objective_Function=sse,
            AICc=aicc,
        ),
        diagnostics=dict(
            scaled_jacobian_rank=rank,
            scaled_jacobian_condition=condition,
            scaled_singular_values=sv.tolist(),
            parameter_scales=scale.tolist(),
            boundary_hit=hit.tolist(),
            multistart_parameter_spread=spread.tolist(),
            nfev=int(best.nfev),
            message=str(best.message),
        ),
        warnings=warnings,
        eligible_for_recommendation=not bool(severe.intersection(warnings)),
        prediction=prediction.tolist(),
        trials=trials,
    )


def compare_models(x, y, weight, bounds=None, **options):
    """在完全相同的数据和目标上比较；AICc 不是独立验证。"""
    x, y, w = validate_samples(x, y, weight)
    results = []
    for model in MODEL_NAMES:
        try:
            results.append(
                fit_hardening(
                    model, x, y, w, None if bounds is None else bounds[model], **options
                )
            )
        except (ValueError, KeyError) as exc:
            results.append(
                dict(model=model, status="FAILED", error=str(exc), trials=[])
            )
    successful = [r for r in results if r["status"] != "FAILED"]
    eligible = [r for r in successful if r["eligible_for_recommendation"]]
    return dict(
        models=results,
        best_aicc_model=(
            min(successful, key=lambda r: r["statistics"]["AICc"])["model"]
            if successful
            else None
        ),
        recommended_model=(
            min(eligible, key=lambda r: r["statistics"]["AICc"])["model"]
            if eligible
            else None
        ),
        recommendation_scope="Observed fitting interval only; AICc penalizes free parameters and does not validate extrapolation",
    )


def equivalent_mmc_power(x, y, weight, maximum_relative_error=0.05):
    """显式区间的加权 log-log Hollomon 近似；不修改 MMC 输入或材料卡。"""
    x, y, w = validate_samples(x, y, weight)
    if np.any(x <= 0):
        raise ValueError("MMC A/n approximation requires positive plastic strain")
    matrix = np.column_stack([np.ones(len(x)), np.log(x)])
    coefficient = np.linalg.lstsq(
        matrix * np.sqrt(w)[:, None], np.log(y) * np.sqrt(w), rcond=None
    )[0]
    A, n = float(np.exp(coefficient[0])), float(coefficient[1])
    pred = A * x**n
    relative = (pred - y) / y
    valid = bool(
        np.isfinite([A, n]).all() and A > 0 and n > np.sqrt(np.finfo(float).eps)
    )
    return dict(
        A=A,
        n=n,
        method="weighted log-log least squares",
        effective_interval=[float(x[0]), float(x[-1])],
        samples=len(x),
        maximum_relative_error=float(max(abs(relative))),
        RMSE=float(np.sqrt(np.mean((pred - y) ** 2))),
        candidate_ready=bool(valid and max(abs(relative)) <= maximum_relative_error),
        status=(
            "MMC_POWER_APPROXIMATION_ONLY" if valid else "INVALID_MMC_POWER_PARAMETERS"
        ),
        prediction=pred.tolist(),
        does_not_replace_selected_hardening_model=True,
    )

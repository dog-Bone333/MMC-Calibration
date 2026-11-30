"""MMC 数值标定；不安装依赖、不联网、不调用有限元求解器。"""

import numpy as np
from dataclasses import dataclass
from scipy.optimize import least_squares
from mmc_data import validate
from mmc_model import fracture_strain

# 一、拟合误差指标


def metrics(observed, predicted, weights, objective):
    e = np.asarray(predicted) - np.asarray(observed)
    rel = e / observed
    w = np.asarray(weights)
    return dict(
        RMSE=float(np.sqrt(np.mean(e * e))),
        MAE=float(np.mean(abs(e))),
        MAPE=float(np.mean(abs(rel))),
        Max_Relative_Error=float(max(abs(rel))),
        Objective_Function=float(
            np.sum(w * (e if objective == "absolute" else rel) ** 2)
        ),
        Weighted_RMSE=float(np.sqrt(np.sum(w * e * e) / np.sum(w))),
    )


# 二、有界多初值拟合与辨识性诊断


class CalibrationError(RuntimeError):
    def __init__(self, message, trials=None):
        super().__init__(message)
        self.trials = trials or []


@dataclass
class FitResult:
    input: object
    parameters: np.ndarray
    predictions: np.ndarray
    statistics: dict
    trials: list
    warnings: list
    diagnostics: dict
    status: str


def fit(inp):
    """校验输入后执行有界多初值拟合，并返回残差、灵敏度和诊断信息。"""
    # 1. 选出参与拟合的观测，并将 c2 按 A 缩放以改善数值条件。
    inp = validate(inp)
    df = inp.data
    s = inp.settings
    mat = inp.material
    active = df.Used.to_numpy()
    d = df[active]
    eta = d.Eta_avg.to_numpy()
    lode = d.Lode_avg.to_numpy()
    y = d.Fracture_Strain.to_numpy()
    w = d.Weight.to_numpy()
    lower = np.array([s.c1_lower, s.c2_lower, s.c3_lower])
    upper = np.array([s.c1_upper, s.c2_upper, s.c3_upper])
    scale = np.array([1.0, mat.A, 1.0])
    x0 = np.array([s.c1_initial, s.c2_initial, s.c3_initial]) / scale
    lo = lower / scale
    hi = upper / scale

    def residual(x):
        error = fracture_strain(eta, lode, x * scale, mat.A, mat.n) - y
        return np.sqrt(w) * (error if s.Objective == "absolute" else error / y)

    # 2. 固定随机种子；每个初值独立求解并保留结果。
    rng = np.random.default_rng(s.Random_Seed)
    starts = [x0] + [rng.uniform(lo, hi) for _ in range(s.Multi_Start_Count - 1)]
    trials = []
    converged = []
    for i, start in enumerate(starts):
        try:
            sol = least_squares(
                residual,
                start,
                bounds=(lo, hi),
                method=s.Algorithm,
                max_nfev=s.Max_Function_Evaluations,
                xtol=1e-11,
                ftol=1e-11,
                gtol=1e-11,
                x_scale="jac",
            )
            with np.errstate(over="ignore", invalid="ignore"):
                objective_value = float(np.dot(sol.fun, sol.fun))
            finite = bool(
                np.isfinite(sol.fun).all()
                and np.isfinite(sol.x).all()
                and np.isfinite(sol.jac).all()
                and np.isfinite(sol.optimality)
                and np.isfinite(objective_value)
            )
            good = bool(sol.success and finite)
            message = (
                str(sol.message)
                if finite
                else "NONFINITE_SOLUTION_OR_JACOBIAN: " + str(sol.message)
            )
            trials.append(
                dict(
                    index=i,
                    initial=(start * scale).tolist(),
                    parameters=(
                        (sol.x * scale).tolist() if np.isfinite(sol.x).all() else None
                    ),
                    success=good,
                    status=int(sol.status),
                    message=message,
                    nfev=int(sol.nfev),
                    objective=objective_value if np.isfinite(objective_value) else None,
                )
            )
            if good:
                converged.append(sol)
        except (ValueError, FloatingPointError, OverflowError) as exc:
            trials.append(
                dict(
                    index=i,
                    initial=(start * scale).tolist(),
                    success=False,
                    message=str(exc),
                )
            )
    if not converged:
        raise CalibrationError(
            "No finite converged solution; see failed trials", trials
        )
    best = min(converged, key=lambda z: float(sum(z.fun**2)))
    p = best.x * scale
    predictions = fracture_strain(
        df.Eta_avg.to_numpy(), df.Lode_avg.to_numpy(), p, mat.A, mat.n, invalid="nan"
    )
    # 3. 检查局部可辨识性、边界命中及多初值间的参数差异。
    warnings = list(inp.warnings)
    sv = np.linalg.svd(best.jac, compute_uv=False)
    rank = int(np.sum(sv > max(sv[0] * 1e-8, 1e-14)))
    condition = float(sv[0] / sv[-1]) if sv[-1] > 0 else None
    hit = ((p - lower) / (upper - lower) < 1e-5) | (
        (upper - p) / (upper - lower) < 1e-5
    )
    if np.any(hit):
        warnings.append("PARAMETER_BOUNDARY_HIT")
    if rank < 3:
        warnings.append("LOCALLY_UNIDENTIFIABLE")
    elif condition is None or condition > 1e6:
        warnings.append("ILL_CONDITIONED_LOCAL_SENSITIVITY")
    spread = np.ptp(np.array([z.x for z in converged]), axis=0) / (hi - lo)
    if np.max(spread) > 0.05:
        warnings.append("MULTISTART_PARAMETER_DISAGREEMENT")
    if len(converged) < len(trials):
        warnings.append("SOME_STARTS_FAILED")
    if np.any(~np.isfinite(predictions)):
        warnings.append("NONTRAINING_PREDICTION_OUTSIDE_DOMAIN")
    stat = metrics(y, predictions[active], w, s.Objective)
    # Explicit numerical diagnostic threshold, not an engineering acceptance criterion.
    if stat["Max_Relative_Error"] > 0.2:
        warnings.append("LARGE_RESIDUAL_OVER_20_PERCENT")
    dof = len(y) - 3
    diagnostics = dict(
        converged=True,
        message=str(best.message),
        nfev=int(best.nfev),
        optimality=float(best.optimality),
        boundary_hit=hit.tolist(),
        scaled_jacobian_singular_values=sv.tolist(),
        scaled_jacobian_rank=rank,
        scaled_jacobian_condition=condition,
        sensitivity_parameter_scales=scale.tolist(),
        scaled_sensitivity_column_norms=np.linalg.norm(best.jac, axis=0).tolist(),
        jacobian=best.jac.tolist(),
        degrees_of_freedom=dof,
        multistart_normalized_parameter_spread=spread.tolist(),
        training_count=len(y),
        stress_state_min=[float(min(eta)), float(min(lode))],
        stress_state_max=[float(max(eta)), float(max(lode))],
    )
    status = (
        "ASSUMPTION_DEPENDENT_FIT"
        if s.Input_Mode == "B"
        else (
            "CONVERGED_WITH_WARNINGS"
            if warnings
            else "CONVERGED_NUMERICALLY_NOT_MATERIAL_VALIDATED"
        )
    )
    return FitResult(
        inp,
        p,
        predictions,
        stat,
        trials,
        list(dict.fromkeys(warnings)),
        diagnostics,
        status,
    )

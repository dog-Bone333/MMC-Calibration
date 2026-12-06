"""弹性/塑性硬化标定入口；与现有 MMC 标定解耦，不写材料卡。

python mmc_hardening.py template --mode true_plastic
python mmc_hardening.py template --mode engineering --output Engineering_Input.xlsx
python mmc_hardening.py fit --input Hardening_Input.xlsx
"""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import importlib.metadata
from pathlib import Path
import sys

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

from mmc_data import InputError, add_sheet, strict_bool, file_hash, json_write
from hardening_models import (
    MODEL_NAMES,
    PARAMETERS,
    DEFAULT_BOUNDS,
    hardening,
    compare_models,
    equivalent_mmc_power,
)

VERSION = "hardening-calibration-1.0"
SOURCES = {
    "laws": "https://ansyshelp.ansys.com/public/Views/Secured/Doc_Assets/Release/v242/LS-DYNA_Manual_Volume_I_R14.pdf",
    "conversion": "https://lsdyna.ansys.com/from-engineering-to-true-strain-true-stress-2/",
}
DEFAULT_SETTINGS = dict(
    Material_Name="SYNTHETIC_FORMAT_DEMO",
    Stress_Unit="MPa",
    Strain_Unit="fraction",
    Input_Mode="true_plastic",
    E_Mode="fixed",
    E=210000.0,
    Nu=None,
    Elastic_Min=0.0,
    Elastic_Max=0.001,
    Uniform_End_Strain=None,
    Plastic_Min=0.02,
    Plastic_Max=0.4,
    Objective="absolute",
    Swift_Voce_Alpha=0.5,
    Multi_Start_Count=8,
    Random_Seed=42,
    Max_Function_Evaluations=4000,
    Relative_Error_Warning=0.05,
    Plot_Plastic_Max=0.5,
    MMC_AN_Source="raw_data",
    MMC_Min=0.02,
    MMC_Max=0.4,
    MMC_Max_Relative_Error=0.05,
    Demonstration_Data=True,
)


def _table(ws):
    rows = list(ws.values)
    if not rows or any(v is None for v in rows[0]) or len(set(rows[0])) != len(rows[0]):
        raise InputError("Missing or duplicate spreadsheet headers")
    return pd.DataFrame(
        [r for r in rows[1:] if any(v is not None for v in r)], columns=rows[0]
    )


def read_input(path):
    path = Path(path)
    wb = load_workbook(path, data_only=False)
    if not {"Stress_Strain", "Settings", "Parameter_Bounds"}.issubset(wb.sheetnames):
        raise InputError("Require Stress_Strain, Settings and Parameter_Bounds sheets")
    if any(c.data_type == "f" for ws in wb for row in ws for c in row):
        raise InputError("Use explicit numeric inputs, not Excel formulas")
    config = _table(wb["Settings"])
    if list(config) != ["Setting", "Value"] or config.Setting.duplicated().any():
        raise InputError("Settings requires unique Setting,Value rows")
    unknown = set(config.Setting) - set(DEFAULT_SETTINGS)
    if unknown:
        raise InputError("Unknown settings: " + str(sorted(unknown)))
    settings = {**DEFAULT_SETTINGS, **dict(config.itertuples(index=False, name=None))}
    definitions = _table(wb["Parameter_Bounds"])
    if list(definitions) != ["Model", "Parameter", "Initial", "Lower", "Upper"]:
        raise InputError("Parameter_Bounds columns do not match template")
    bounds = {model: {} for model in MODEL_NAMES}
    for row in definitions.itertuples(index=False):
        if (
            row.Model not in PARAMETERS
            or row.Parameter not in PARAMETERS[row.Model]
            or row.Parameter in bounds[row.Model]
        ):
            raise InputError("Unknown or duplicate model/parameter bounds")
        bounds[row.Model][row.Parameter] = [
            float(row.Initial),
            float(row.Lower),
            float(row.Upper),
        ]
    for model, names in PARAMETERS.items():
        if set(bounds[model]) != set(names):
            raise InputError("Missing bounds for " + model)
    return (
        _table(wb["Stress_Strain"]),
        settings,
        bounds,
        dict(input_path=str(path.resolve()), input_sha256=file_hash(path)),
    )


def validate_settings(settings):
    c = dict(settings)
    for key in ["Material_Name", "Stress_Unit"]:
        if not isinstance(c[key], str) or not c[key].strip():
            raise InputError(key + " is required")
    if c["Input_Mode"] not in ("true_plastic", "true_total", "engineering"):
        raise InputError("Unknown Input_Mode")
    if c["Strain_Unit"] not in ("fraction", "percent"):
        raise InputError("Strain_Unit must be fraction or percent")
    if c["E_Mode"] not in ("fixed", "fit"):
        raise InputError("E_Mode must be fixed or fit")
    if c["Objective"] not in ("absolute", "relative", "log"):
        raise InputError("Unknown Objective")
    if c["MMC_AN_Source"] not in ("raw_data", *MODEL_NAMES):
        raise InputError("Unknown MMC_AN_Source")
    c["Demonstration_Data"] = strict_bool(c["Demonstration_Data"])
    for key in [
        "Plastic_Min",
        "Plastic_Max",
        "Elastic_Min",
        "Elastic_Max",
        "Plot_Plastic_Max",
        "MMC_Min",
        "MMC_Max",
        "Relative_Error_Warning",
        "MMC_Max_Relative_Error",
        "Swift_Voce_Alpha",
    ]:
        c[key] = float(c[key])
        if not np.isfinite(c[key]):
            raise InputError(key + " must be finite")
    if (
        not 0 <= c["Plastic_Min"] < c["Plastic_Max"]
        or not 0 < c["MMC_Min"] < c["MMC_Max"]
    ):
        raise InputError("Require 0<=Plastic_Min<Plastic_Max and 0<MMC_Min<MMC_Max")
    if not 0 <= c["Elastic_Min"] < c["Elastic_Max"] or c["Plot_Plastic_Max"] <= 0:
        raise InputError("Invalid elastic/plot range")
    if not 0 < c["Swift_Voce_Alpha"] < 1:
        raise InputError("Swift_Voce_Alpha must be fixed between 0 and 1")
    if min(c["Relative_Error_Warning"], c["MMC_Max_Relative_Error"]) <= 0:
        raise InputError("Positive error thresholds required")
    for key in ["Multi_Start_Count", "Random_Seed", "Max_Function_Evaluations"]:
        v = float(c[key])
        minimum = 0 if key == "Random_Seed" else 1
        if not np.isfinite(v) or v != int(v) or v < minimum:
            raise InputError(key + " must be an integer")
        c[key] = int(v)
    for key in ["E", "Uniform_End_Strain", "Nu"]:
        if c[key] is not None:
            c[key] = float(c[key])
            if not np.isfinite(c[key]):
                raise InputError(key + " must be finite")
    if c["E"] is not None and c["E"] <= 0:
        raise InputError("E must be positive")
    if c["Nu"] is not None and not -1 < c["Nu"] < 0.5:
        raise InputError("Nu must lie in (-1,0.5)")
    if c["Input_Mode"] == "engineering" and (
        c["Uniform_End_Strain"] is None or c["Uniform_End_Strain"] <= 0
    ):
        raise InputError(
            "Engineering conversion requires explicit Uniform_End_Strain in fractional engineering strain; no automatic post-necking conversion"
        )
    return c


def prepare_data(raw, settings):
    """按显式区间转换/选择；原表完整返回，不平滑、补点或截断负塑性应变。"""
    c = validate_settings(settings)
    required = {"Strain", "Stress", "Weight", "Enabled"}
    if set(raw) != required or raw.empty:
        raise InputError("Stress_Strain columns must be Strain,Stress,Weight,Enabled")
    enabled = np.array([strict_bool(v) for v in raw.Enabled], dtype=bool)
    weight = pd.to_numeric(raw.Weight, errors="coerce").to_numpy(float)
    if not np.isfinite(weight).all() or np.any(weight < 0):
        raise InputError("All weights must be finite and nonnegative")
    active = enabled & (weight > 0)
    strain = pd.to_numeric(raw.Strain, errors="coerce").to_numpy(float)
    stress = pd.to_numeric(raw.Stress, errors="coerce").to_numpy(float)
    if c["Strain_Unit"] == "percent":
        strain = strain / 100.0
    if (
        active.sum() < 3
        or not np.isfinite(strain[active]).all()
        or not np.isfinite(stress[active]).all()
        or np.any(strain[active] < 0)
        or np.any(stress[active] < 0)
    ):
        raise InputError(
            "Enabled positive-weight data require finite nonnegative strain/stress and >=3 rows"
        )
    if np.any(np.diff(strain[active]) <= 0):
        raise InputError(
            "Active input strain must increase strictly; no sorting or merging"
        )
    mode = c["Input_Mode"]
    domain = active.copy()
    if mode == "engineering":
        domain &= strain <= c["Uniform_End_Strain"]
    total = np.full(len(raw), np.nan)
    true_stress = np.full(len(raw), np.nan)
    eps = np.full(len(raw), np.nan)
    if mode == "engineering":
        total[domain] = np.log1p(strain[domain])
        true_stress[domain] = stress[domain] * (1 + strain[domain])
    elif mode == "true_total":
        total[domain] = strain[domain]
        true_stress[domain] = stress[domain]
    else:
        eps[domain] = strain[domain]
        true_stress[domain] = stress[domain]
    elastic_mask = np.zeros(len(raw), dtype=bool)
    warnings = []
    elastic = dict(
        E=c["E"],
        E_Source="FIXED_INPUT" if c["E"] is not None else "UNAVAILABLE",
        Nu=c["Nu"],
        Nu_Source="FIXED_INPUT" if c["Nu"] is not None else "UNIDENTIFIED",
    )
    if c["E_Mode"] == "fit":
        if mode == "true_plastic":
            raise InputError(
                "E cannot be fitted from a plastic-strain-only curve; provide total strain or a known E"
            )
        elastic_mask = (
            domain & (strain >= c["Elastic_Min"]) & (strain <= c["Elastic_Max"])
        )
        if (
            elastic_mask.sum() < 3
            or np.sum(weight[elastic_mask] * total[elastic_mask] ** 2) <= 0
        ):
            raise InputError("At least three valid elastic-range points required")
        tx, sy, ww = (
            total[elastic_mask],
            true_stress[elastic_mask],
            weight[elastic_mask],
        )
        E = float(np.sum(ww * tx * sy) / np.sum(ww * tx**2))
        if not np.isfinite(E) or E <= 0:
            raise InputError("Elastic fit produced nonpositive E")
        error = E * tx - sy
        rms = float(np.sqrt(np.average(error**2, weights=ww)))
        line = np.linalg.lstsq(
            np.column_stack([np.ones(len(tx)), tx]) * np.sqrt(ww)[:, None],
            sy * np.sqrt(ww),
            rcond=None,
        )[0]
        relative_rms = rms / max(float(np.ptp(sy)), np.finfo(float).eps)
        if relative_rms > 0.02:
            warnings.append("ELASTIC_RANGE_NOT_LINEAR")
        if abs(line[0]) > 0.02 * max(float(np.ptp(sy)), 1e-30):
            warnings.append("ELASTIC_ZERO_OFFSET_REVIEW_REQUIRED")
        elastic.update(
            E=E,
            E_Source="THROUGH_ORIGIN_WEIGHTED_ELASTIC_FIT",
            Points=int(elastic_mask.sum()),
            RMSE=rms,
            Relative_RMSE=relative_rms,
            Intercept_Diagnostic=float(line[0]),
            Input_Strain_Range=[
                float(strain[elastic_mask][0]),
                float(strain[elastic_mask][-1]),
            ],
        )
    if mode != "true_plastic":
        if elastic["E"] is None:
            raise InputError(
                "Known or fitted E is required to convert total strain to plastic strain"
            )
        eps[domain] = total[domain] - true_stress[domain] / elastic["E"]
    else:
        warnings.append("ELASTIC_BEHAVIOR_NOT_IDENTIFIED_FROM_PLASTIC_CURVE")
    mask = domain & (eps >= c["Plastic_Min"]) & (eps <= c["Plastic_Max"])
    if mask.sum() < 3:
        raise InputError("Too few points in the selected plastic interval")
    if np.any(true_stress[mask] <= 0) or np.any(np.diff(eps[mask]) <= 0):
        raise InputError(
            "Plastic fit needs positive stress and strictly increasing EPS; no clipping/reordering"
        )
    reason = np.full(len(raw), "OUTSIDE_PLASTIC_RANGE", dtype=object)
    reason[~enabled] = "DISABLED"
    reason[enabled & (weight == 0)] = "ZERO_WEIGHT"
    if mode == "engineering":
        reason[active & ~domain] = "AFTER_UNIFORM_CONVERSION_LIMIT"
    reason[domain & (eps < 0)] = "NEGATIVE_DERIVED_EPS_RETAINED_NOT_FITTED"
    reason[mask] = "USED_IN_HARDENING_FIT"
    prepared = pd.DataFrame(
        dict(
            Input_Strain_Fraction=strain,
            Input_Stress=stress,
            True_Total_Strain=total,
            True_Stress=true_stress,
            Plastic_Strain=eps,
            Weight=weight,
            Enabled=enabled,
            In_Conversion_Domain=domain,
            Used_For_Elastic_Fit=elastic_mask,
            Used_For_Hardening_Fit=mask,
            Selection_Reason=reason,
        )
    )
    # 0.2% proof stress is a separate engineering-curve observation, not model sigma0.
    if mode == "engineering" and elastic["E"] is not None:
        ex, sy = strain[domain], stress[domain]
        diff = sy - elastic["E"] * (ex - 0.002)
        hit = np.flatnonzero((diff[:-1] > 0) & (diff[1:] <= 0))
        if len(hit):
            i = int(hit[0])
            fraction = diff[i] / (diff[i] - diff[i + 1])
            elastic["Engineering_0.2pct_Proof_Stress"] = float(
                sy[i] + fraction * (sy[i + 1] - sy[i])
            )
        else:
            elastic["Engineering_0.2pct_Proof_Stress"] = None
    return prepared, elastic, warnings, c


def write_input(path, raw=None, settings=None, bounds=None, mode="true_plastic"):
    path = Path(path)
    if path.exists():
        raise InputError("Input already exists; choose another filename")
    c = {**DEFAULT_SETTINGS, **(settings or {})}
    if raw is None:
        # Explicitly synthetic Swift curve, E=210000 MPa.
        eps = np.r_[0.0, np.geomspace(0.0001, 0.4, 64)]
        sy = hardening("Swift", eps, [950.0, 0.002, 0.18])
        if mode in ("engineering", "true_total"):
            elastic_total = np.linspace(0, sy[0] / 210000.0, 12, endpoint=False)
            total = np.r_[elastic_total, eps + sy / 210000.0]
            stress = np.r_[210000.0 * elastic_total, sy]
            if mode == "engineering":
                strain = np.expm1(total)
                stress = stress / (1 + strain)
            else:
                strain = total
            c.update(Input_Mode=mode, E_Mode="fit", E=None, Elastic_Max=0.0008)
            if mode == "engineering":
                c["Uniform_End_Strain"] = float(strain[-1])
        else:
            strain, stress = eps, sy
            c["Input_Mode"] = "true_plastic"
        raw = pd.DataFrame(dict(Strain=strain, Stress=stress, Weight=1.0, Enabled=True))
    wb = Workbook()
    wb.remove(wb.active)
    add_sheet(
        wb,
        "Stress_Strain",
        ["Strain", "Stress", "Weight", "Enabled"],
        raw[["Strain", "Stress", "Weight", "Enabled"]].itertuples(
            index=False, name=None
        ),
    )
    add_sheet(wb, "Settings", ["Setting", "Value"], list(c.items()))
    rows = []
    for model, names in PARAMETERS.items():
        for name in names:
            rows.append(
                [
                    model,
                    name,
                    *(DEFAULT_BOUNDS[name] if bounds is None else bounds[model][name]),
                ]
            )
    add_sheet(
        wb,
        "Parameter_Bounds",
        ["Model", "Parameter", "Initial", "Lower", "Upper"],
        rows,
    )
    notes = [
        [
            "Input",
            "One material, one temperature and strain-rate condition per workbook. Synthetic template is not material data. Raw rows are preserved. Enabled=FALSE or Weight=0 excludes a row explicitly.",
        ],
        [
            "Modes",
            "true_plastic: true flow stress vs equivalent plastic strain. true_total: uniaxial true stress vs total logarithmic strain. engineering: uniaxial nominal stress vs engineering strain. Strain_Unit is fraction or percent.",
        ],
        [
            "Engineering",
            "Explicit Uniform_End_Strain (fractional engineering strain) is required. Only that domain uses sigma_true=sigma_eng*(1+e), epsilon_true=log(1+e). Do not apply this conversion to necked data; input corrected local true data separately.",
        ],
        [
            "Elastic",
            "E_Mode=fixed uses supplied E. E_Mode=fit requires total-strain data and a user-defined elastic interval (input strain converted to fraction). Weighted through-origin slope; offset/nonlinearity diagnostics reported. Plastic-only data cannot identify E or Nu.",
        ],
        [
            "Plastic",
            "EPS=true_total_strain-sigma_true/E is a small-elastic-strain uniaxial conversion. No clipping of negative EPS. Plastic_Min/Max are explicit EPS fractions; all four models use exactly the same selected rows.",
        ],
        [
            "Models",
            "Hollomon K*EPS^n; Swift K*(eps0+EPS)^n; Voce sigma0+Q*(1-exp(-b*EPS)); SwiftVoce alpha*Swift+(1-alpha)*Voce. Parameters positive, stresses share Stress_Unit.",
        ],
        [
            "Combination",
            "Swift_Voce_Alpha is fixed, default 0.5. Simultaneously fitting alpha,K,sigma0,Q creates exact amplitude redundancy. Fixed alpha is a convention/assumption, not an independently identified physical fraction.",
        ],
        [
            "Selection",
            "AICc compares common rows/objectives with a free-parameter penalty. Boundary hits, multistart disagreement, weak local rank/conditioning and residuals affect recommendation. Recommendations concern only the observed interval.",
        ],
        [
            "MMC A/n",
            "Separate weighted log-log approximation over MMC_Min/Max. MMC_AN_Source is raw_data or a fitted model name. Swift K,n or Voce coefficients are NOT automatically standard MMC A,n. Candidate includes max approximation error and is never auto-written into existing MMC/material inputs.",
        ],
        [
            "Limits",
            "These are isotropic hardening laws, not a full validation of yield surface, anisotropy, rate/temperature dependence or damage. No solver or material-card writing.",
        ],
        [
            "Run",
            "python mmc_hardening.py fit --input Hardening_Input.xlsx. Outputs are static calculation snapshots; rerun after edits.",
        ],
        ["Sources", SOURCES],
    ]
    ws = add_sheet(wb, "README", ["Topic", "Instructions"], notes)
    ws.column_dimensions["A"].width = 24
    ws.column_dimensions["B"].width = 110
    for i in range(2, len(notes) + 2):
        ws.row_dimensions[i].height = 65
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def plots(prepared, elastic, comparison, proxy, proxy_data, c, out):
    mask = prepared.Used_For_Hardening_Fit
    x = prepared.loc[mask, "Plastic_Strain"].to_numpy()
    y = prepared.loc[mask, "True_Stress"].to_numpy()
    grid = np.linspace(0, c["Plot_Plastic_Max"], 501)
    inside = (grid >= x[0]) & (grid <= x[-1])
    curves = pd.DataFrame(dict(Plastic_Strain=grid, Inside_Observed_Fit_Range=inside))
    fig, axes = plt.subplots(1, 2, figsize=(13, 5))
    colors = ["#0072B2", "#D55E00", "#009E73", "#CC79A7"]
    valid = (
        np.isfinite(prepared.Plastic_Strain)
        & np.isfinite(prepared.True_Stress)
        & (prepared.Plastic_Strain >= 0)
    )
    for ax in axes:
        ax.scatter(
            prepared.loc[valid, "Plastic_Strain"],
            prepared.loc[valid, "True_Stress"],
            s=13,
            color=".75",
            label="Available converted data",
        )
        ax.scatter(x, y, s=15, color="black", label="Common fitting data")
    for result, color in zip(comparison["models"], colors):
        if result["status"] == "FAILED":
            continue
        model = result["model"]
        parameters = list(result["parameters"].values())
        values = hardening(model, grid, parameters, c["Swift_Voce_Alpha"])
        curves[model] = values
        for ax in axes:
            ax.plot(grid, np.where(inside, values, np.nan), color=color, label=model)
            ax.plot(
                grid,
                np.where(~inside, values, np.nan),
                color=color,
                linestyle="--",
                alpha=0.65,
            )
    for ax in axes:
        ax.set(
            xlabel="Equivalent plastic strain",
            ylabel="True flow stress (" + c["Stress_Unit"] + ")",
        )
        ax.grid(alpha=0.2)
    axes[0].set_xlim(0, c["Plot_Plastic_Max"])
    axes[1].set_xlim(0, min(c["Plot_Plastic_Max"], max(0.05, x[-1] * 0.15)))
    axes[0].legend(fontsize=8)
    axes[1].set_title("Initial plastic region; dashed = extrapolation")
    fig.suptitle(
        "Hardening comparison | common fitting interval | " + c["Material_Name"]
    )
    fig.tight_layout()
    fig.savefig(out / "Hardening_Comparison.png", dpi=170)
    plt.close(fig)
    fig, ax = plt.subplots(figsize=(8, 4.8))
    for r, color in zip(comparison["models"], colors):
        if r["status"] != "FAILED":
            ax.plot(
                x,
                100 * (np.array(r["prediction"]) - y) / y,
                color=color,
                label=r["model"],
            )
    ax.axhline(0, color=".4", lw=0.7)
    ax.set(
        xlabel="Equivalent plastic strain",
        ylabel="Relative residual (%)",
        title="Training residuals: prediction minus data",
    )
    ax.legend()
    ax.grid(alpha=0.2)
    fig.tight_layout()
    fig.savefig(out / "Hardening_Residuals.png", dpi=170)
    plt.close(fig)
    if c["Input_Mode"] != "true_plastic":
        fig, ax = plt.subplots(figsize=(8, 4.8))
        d = prepared[prepared.In_Conversion_Domain]
        ax.plot(
            d.True_Total_Strain, d.True_Stress, "o-", ms=2, label="Converted true curve"
        )
        e = elastic["E"]
        end = min(float(d.True_Total_Strain.max()), c["Elastic_Max"])
        ax.plot(
            [0, end],
            [0, end * e],
            "--",
            label=f'Elastic E={e:.6g} ({elastic["E_Source"]})',
        )
        ax.set(
            xlabel="True total strain",
            ylabel="True stress (" + c["Stress_Unit"] + ")",
            title="Elastic input and total curve",
        )
        ax.legend(fontsize=8)
        ax.grid(alpha=0.2)
        fig.tight_layout()
        fig.savefig(out / "Elastic_Response.png", dpi=170)
        plt.close(fig)
    if proxy_data is not None:
        xx, yy = proxy_data
        fig, axes = plt.subplots(1, 2, figsize=(11, 4.5))
        axes[0].plot(xx, yy, "o", ms=3, label="Approximation source")
        axes[0].plot(xx, proxy["prediction"], label="A * EPS^n")
        axes[0].set(
            xlabel="Equivalent plastic strain",
            ylabel="Flow stress (" + c["Stress_Unit"] + ")",
        )
        axes[0].legend()
        axes[1].plot(xx, 100 * (np.asarray(proxy["prediction"]) - yy) / yy)
        axes[1].set(
            xlabel="Equivalent plastic strain", ylabel="Approximation error (%)"
        )
        for ax in axes:
            ax.grid(alpha=0.2)
        fig.suptitle("Separate power-law approximation for existing MMC formula")
        fig.tight_layout()
        fig.savefig(out / "MMC_Power_Approximation.png", dpi=170)
        plt.close(fig)
    return curves


def run(input_path, out):
    out = Path(out)
    if out.exists() and any(out.iterdir()):
        raise InputError("Output directory is nonempty")
    raw, c, bounds, meta = read_input(input_path)
    prepared, elastic, warnings, c = prepare_data(raw, c)
    out.mkdir(parents=True, exist_ok=True)
    used = prepared.Used_For_Hardening_Fit
    x, y, w = [
        prepared.loc[used, k].to_numpy(float)
        for k in ["Plastic_Strain", "True_Stress", "Weight"]
    ]
    comparison = compare_models(
        x,
        y,
        w,
        bounds,
        alpha=c["Swift_Voce_Alpha"],
        objective=c["Objective"],
        multistart=c["Multi_Start_Count"],
        seed=c["Random_Seed"],
        max_nfev=c["Max_Function_Evaluations"],
        error_warning=c["Relative_Error_Warning"],
    )
    if any(
        v in warnings
        for v in ["ELASTIC_RANGE_NOT_LINEAR", "ELASTIC_ZERO_OFFSET_REVIEW_REQUIRED"]
    ):
        comparison["recommended_model"] = None
    if c["Demonstration_Data"]:
        warnings.append("SYNTHETIC_DEMONSTRATION_NOT_MATERIAL_DATA")
    proxy_data = None
    try:
        proxy_mask = (
            prepared.In_Conversion_Domain
            & (prepared.Weight > 0)
            & prepared.Enabled
            & (prepared.Plastic_Strain >= c["MMC_Min"])
            & (prepared.Plastic_Strain <= c["MMC_Max"])
        )
        xx, yy, ww = [
            prepared.loc[proxy_mask, k].to_numpy(float)
            for k in ["Plastic_Strain", "True_Stress", "Weight"]
        ]
        if c["MMC_AN_Source"] != "raw_data":
            found = next(
                r for r in comparison["models"] if r["model"] == c["MMC_AN_Source"]
            )
            if found["status"] == "FAILED":
                raise InputError("Requested source model failed")
            yy = hardening(
                found["model"],
                xx,
                list(found["parameters"].values()),
                c["Swift_Voce_Alpha"],
            )
        proxy = equivalent_mmc_power(xx, yy, ww, c["MMC_Max_Relative_Error"])
        proxy.update(
            source=c["MMC_AN_Source"],
            requested_interval=[c["MMC_Min"], c["MMC_Max"]],
            Stress_Unit=c["Stress_Unit"],
            automatic_transfer=False,
        )
        available = prepared.loc[prepared.In_Conversion_Domain, "Plastic_Strain"]
        covered = bool(
            c["MMC_Min"] >= available.min() - 1e-12
            and c["MMC_Max"] <= available.max() + 1e-12
        )
        proxy["requested_interval_within_observations"] = covered
        if not covered:
            proxy["candidate_ready"] = False
            proxy["interval_warning"] = "REQUESTED_INTERVAL_EXCEEDS_OBSERVATIONS"
        if c["MMC_AN_Source"] != "raw_data" and (
            xx[0] < x[0] - 1e-12 or xx[-1] > x[-1] + 1e-12
        ):
            proxy["candidate_ready"] = False
            proxy["extrapolation_warning"] = (
                "SOURCE_MODEL_OUTSIDE_HARDENING_FIT_INTERVAL"
            )
        if (
            c["MMC_AN_Source"] != "raw_data"
            and not found["eligible_for_recommendation"]
        ):
            proxy["candidate_ready"] = False
            proxy["source_warning"] = "SOURCE_MODEL_DIAGNOSTICS_REQUIRE_REVIEW"
        if any(
            v in warnings
            for v in ["ELASTIC_RANGE_NOT_LINEAR", "ELASTIC_ZERO_OFFSET_REVIEW_REQUIRED"]
        ):
            proxy["candidate_ready"] = False
        proxy_data = (xx, yy)
    except (ValueError, InputError) as exc:
        proxy = dict(
            status="UNAVAILABLE",
            candidate_ready=False,
            error=str(exc),
            automatic_transfer=False,
        )
    curves = plots(prepared, elastic, comparison, proxy, proxy_data, c, out)
    metadata = {
        **meta,
        "version": VERSION,
        "utc": datetime.now(timezone.utc).isoformat(),
        "settings": c,
        "sources": SOURCES,
        "alpha_is_fixed_not_identified": True,
        "common_fit_points": len(x),
        "effective_plastic_interval": [float(x[0]), float(x[-1])],
        "warnings": warnings,
        "dependencies": {
            n: importlib.metadata.version(n)
            for n in ["numpy", "scipy", "pandas", "openpyxl", "matplotlib"]
        },
    }
    results = dict(
        metadata=metadata, elastic=elastic, comparison=comparison, MMC_AN=proxy
    )
    json_write(out / "Hardening_Results.json", results)
    json_write(out / "MMC_AN_Candidate.json", proxy)
    wb = Workbook()
    wb.remove(wb.active)
    ranking = []
    parameters = []
    trials = []
    for result in comparison["models"]:
        model = result["model"]
        stat = result.get("statistics", {})
        ranking.append(
            [
                model,
                result["status"],
                stat.get("RMSE"),
                stat.get("MAPE"),
                stat.get("Max_Relative_Error"),
                stat.get("AICc"),
                result.get("eligible_for_recommendation", False),
                "; ".join(result.get("warnings", [])) or result.get("error", ""),
            ]
        )
        if result["status"] != "FAILED":
            for name, value in result["parameters"].items():
                initial, low, high = result["bounds"][name]
                parameters.append(
                    [
                        model,
                        name,
                        value,
                        low,
                        high,
                        (
                            c["Stress_Unit"]
                            if name in ["K", "sigma0", "Q"]
                            else "dimensionless"
                        ),
                        "FITTED",
                    ]
                )
            if model == "SwiftVoce":
                parameters.append(
                    [
                        model,
                        "alpha",
                        c["Swift_Voce_Alpha"],
                        None,
                        None,
                        "dimensionless",
                        "FIXED_NOT_IDENTIFIED",
                    ]
                )
            prepared[model + "_Prediction"] = np.nan
            prepared.loc[used, model + "_Prediction"] = result["prediction"]
        for trial in result["trials"]:
            trials.append(
                [
                    model,
                    trial["index"],
                    trial["success"],
                    trial.get("scaled_sse"),
                    trial.get("nfev"),
                    trial["message"],
                    trial.get("initial"),
                    trial.get("parameters"),
                ]
            )
    add_sheet(
        wb,
        "Model_Comparison",
        [
            "Model",
            "Status",
            "RMSE",
            "MAPE",
            "Max_Relative_Error",
            "AICc",
            "Eligible",
            "Warnings",
        ],
        ranking,
    )
    add_sheet(
        wb,
        "Fit_Parameters",
        ["Model", "Parameter", "Value", "Lower", "Upper", "Unit", "Status"],
        parameters,
    )
    add_sheet(wb, "Elastic_Properties", ["Property", "Value"], list(elastic.items()))
    add_sheet(
        wb,
        "MMC_AN",
        ["Property", "Value"],
        [(k, v) for k, v in proxy.items() if k != "prediction"],
    )
    for name, frame in [
        ("Prepared_Data", prepared),
        ("Raw_Input", raw),
        ("Curve_Samples", curves),
    ]:
        add_sheet(wb, name, list(frame), frame.itertuples(index=False, name=None))
    add_sheet(
        wb,
        "Optimization_Trials",
        [
            "Model",
            "Start",
            "Success",
            "Scaled_SSE",
            "Nfev",
            "Message",
            "Initial",
            "Parameters",
        ],
        trials,
    )
    add_sheet(
        wb, "Metadata", ["Property", "Value"], [(k, v) for k, v in metadata.items()]
    )
    for ws in wb:
        if ws.title in ["Elastic_Properties", "MMC_AN", "Metadata"]:
            ws.column_dimensions["A"].width = 36
            ws.column_dimensions["B"].width = 100
            for row in range(2, ws.max_row + 1):
                ws.row_dimensions[row].height = (
                    36 if len(str(ws.cell(row, 2).value)) < 130 else 80
                )
    wb.save(out / "Hardening_Fit_Results.xlsx")
    lines = [
        "# 弹塑性硬化标定报告",
        "",
        f"材料：{c['Material_Name']}；输入模式：{c['Input_Mode']}；应力单位：{c['Stress_Unit']}。",
        f"E={elastic['E']}，来源 {elastic['E_Source']}。塑性数据不能独立辨识弹性模量或泊松比。",
        f"共同拟合区间：EPS={x[0]:.8g}～{x[-1]:.8g}，{len(x)} 点；目标={c['Objective']}。",
        "",
        "| 模型 | RMSE | 最大相对误差 | AICc | 状态 |",
        "|---|---:|---:|---:|---|",
    ]
    for r in comparison["models"]:
        if r["status"] == "FAILED":
            lines.append(f"| {r['model']} | — | — | — | FAILED: {r['error']} |")
        else:
            st = r["statistics"]
            lines.append(
                f"| {r['model']} | {st['RMSE']:.6g} | {st['Max_Relative_Error']:.2%} | {st['AICc']:.6g} | {r['status']} |"
            )
    lines += [
        "",
        f"AICc 最低模型：{comparison['best_aicc_model']}；通过当前诊断的区间内推荐候选：{comparison['recommended_model']}。",
        "这不是独立材料验证或外推保证。Swift–Voce 的 alpha 为固定输入，不能解释为本次识别出的物理混合比例。",
        "",
        "![硬化比较](Hardening_Comparison.png)",
        "",
        "![残差](Hardening_Residuals.png)",
        "",
        "## 供现有 MMC 使用的独立 A/n 近似",
        "",
    ]
    if proxy_data is not None:
        lines += [
            f"来源：{proxy['source']}；有效区间 {proxy['effective_interval']}；加权 log-log 拟合。",
            f"A={proxy['A']:.12g} {c['Stress_Unit']}，n={proxy['n']:.12g}；最大相对近似误差={proxy['maximum_relative_error']:.3%}；候选质量门槛通过={proxy['candidate_ready']}。",
            "Hollomon 的 K,n 对应幂律参数；Swift 的 n、Voce 的 b 或组合模型参数不能直接替代标准 MMC 的 A,n。此独立近似不改变所选硬化模型，也不自动修改现有 MMC 输入。",
            "",
            "![幂律近似](MMC_Power_Approximation.png)",
        ]
    else:
        lines += ["A/n 暂不可用：" + proxy["error"]]
    lines += ["", "## 诊断与限制", "", *["- " + v for v in warnings]]
    for r in comparison["models"]:
        if r.get("warnings"):
            lines.append("- " + r["model"] + ": " + ", ".join(r["warnings"]))
    lines += [
        "",
        "工程曲线只在明确的均匀变形区间转换；原始数据完整保留。没有自动颈缩修正、材料卡写入、MMC 重新标定或 LS-DYNA 计算。",
        "这些模型描述各向同性强化；屈服面、各向异性、应变率、温度和损伤行为尚未由本功能确定。",
        "",
        "[公式来源：LS-DYNA *DEFINE_CURVE_STRESS*](%s)" % SOURCES["laws"],
        "[工程量转换说明](%s)" % SOURCES["conversion"],
    ]
    (out / "Hardening_Fit_Report.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    return results


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    p = commands.add_parser("template")
    p.add_argument(
        "--mode",
        choices=["true_plastic", "engineering", "true_total"],
        default="true_plastic",
    )
    p.add_argument("--output", type=Path, default=Path("Hardening_Input.xlsx"))
    p = commands.add_parser("fit")
    p.add_argument("--input", type=Path, required=True)
    p.add_argument("--output", type=Path)
    args = parser.parse_args(argv)
    try:
        if args.command == "template":
            write_input(args.output, mode=args.mode)
            print(args.output.resolve())
            return 0
        out = args.output or Path("output") / datetime.now().strftime(
            "hardening_%Y%m%d_%H%M%S_%f"
        )
        r = run(args.input, out)
        print("Recommended in fitted interval:", r["comparison"]["recommended_model"])
        print("MMC A/n:", {k: v for k, v in r["MMC_AN"].items() if k != "prediction"})
        print("Output:", out.resolve())
        return (
            0 if any(m["status"] != "FAILED" for m in r["comparison"]["models"]) else 2
        )
    except Exception as exc:
        print("Hardening calibration failed:", exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

"""运行入口。先检查已有环境：python mmc_run.py --check-env。"""

# 此检查只导入当前环境已有的库；不会安装或下载。
import importlib
import sys


def check_environment():
    required = ("numpy", "scipy", "pandas", "openpyxl", "matplotlib", "plotly")
    failed = []
    print("Python:", sys.version.split()[0])
    for name in required:
        try:
            module = importlib.import_module(name)
            print(name + ": OK " + str(getattr(module, "__version__", "")))
        except Exception as exc:
            failed.append(name)
            print(name + ": UNAVAILABLE - " + str(exc))
    if sys.version_info < (3, 10):
        print("Python 3.10 or later is required by this source version.")
        return 1
    if failed:
        print("The current environment cannot run the complete workflow.")
        print("No installation or download was attempted.")
        return 1
    return 0


if __name__ == "__main__":
    if "--check-env" in sys.argv:
        raise SystemExit(check_environment())
    if check_environment():
        raise SystemExit(1)

import matplotlib
import numpy as np
import pandas as pd
from scipy.spatial import Delaunay, QhullError
import plotly.graph_objects as go
import importlib.metadata
import json
import platform
import time
from dataclasses import asdict
from datetime import datetime, timezone
from pathlib import Path
import argparse
import sys
from datetime import datetime
from mmc_data import ExcelReader, write_input, write_results
from mmc_fit import CalibrationError, fit
from mmc_model import MODEL_VERSION, SOURCE, fracture_strain, plane_stress_lode

matplotlib.use("Agg")
import matplotlib.pyplot as plt

# 一、曲面采样和绘图


def coverage(points, queries):
    points = np.unique(np.asarray(points), axis=0)
    queries = np.asarray(queries)
    if len(points) < 3 or np.linalg.matrix_rank(points - points.mean(0)) < 2:
        return np.zeros(len(queries), dtype=bool)
    try:
        return Delaunay(points).find_simplex(queries, tol=1e-10) >= 0
    except QhullError:
        return np.zeros(len(queries), dtype=bool)


def build_grids(result):
    s = result.input.settings
    mat = result.input.material
    p = result.parameters
    eta, lode = np.meshgrid(
        np.linspace(s.Eta_Min, s.Eta_Max, s.Grid_Size),
        np.linspace(s.Lode_Min, s.Lode_Max, s.Grid_Size),
    )
    z = fracture_strain(eta, lode, p, mat.A, mat.n, invalid="nan")
    points = result.input.data.loc[
        result.input.data.Used, ["Eta_avg", "Lode_avg"]
    ].to_numpy()
    queries = np.c_[eta.ravel(), lode.ravel()]
    inside = coverage(points, queries)
    surface = pd.DataFrame(
        dict(
            Eta=eta.ravel(),
            Lode=lode.ravel(),
            Fracture_Strain=z.ravel(),
            Model_Valid=np.isfinite(z).ravel(),
            Inside_Training_Hull=inside,
        )
    )
    pe = np.linspace(-2 / 3, 2 / 3, 401)
    pl = plane_stress_lode(pe)
    pz = fracture_strain(pe, pl, p, mat.A, mat.n, invalid="nan")
    plane = pd.DataFrame(
        dict(
            Eta=pe,
            Lode=pl,
            Fracture_Strain=pz,
            Model_Valid=np.isfinite(pz),
            Inside_Training_Hull=coverage(points, np.c_[pe, pl]),
        )
    )
    return dict(
        surface=surface,
        plane=plane,
        eta=eta,
        lode=lode,
        z=z,
        inside=inside.reshape(z.shape),
    )


def plot_all(result, out, artifacts):
    s = result.input.settings
    df = result.input.data
    used = df.Used.to_numpy()
    mat = result.input.material
    eta = artifacts["eta"]
    lode = artifacts["lode"]
    z = artifacts["z"]
    inside = artifacts["inside"]
    plane = artifacts["plane"]
    label = "SYNTHETIC / FORMAT DEMO" if s.Demonstration_Data else "Input observations"
    fig = go.Figure()
    fig.add_trace(
        go.Surface(
            x=eta,
            y=lode,
            z=z,
            surfacecolor=inside.astype(int),
            colorscale=[
                [0, "#b8bcc5"],
                [0.49, "#b8bcc5"],
                [0.5, "#3b82c4"],
                [1, "#3b82c4"],
            ],
            cmin=0,
            cmax=1,
            opacity=0.65,
            colorbar=dict(
                title="Hull support",
                tickvals=[0, 1],
                ticktext=["Extrapolation", "Inside hull"],
            ),
            name="MMC3 surface",
        )
    )
    for mask, color, name in [
        (used, "#bd2020", label + " (training)"),
        (~used, "#555555", "Excluded / zero weight"),
    ]:
        if mask.any():
            fig.add_trace(
                go.Scatter3d(
                    x=df.Eta_avg[mask],
                    y=df.Lode_avg[mask],
                    z=df.Fracture_Strain[mask],
                    text=df.Case[mask],
                    mode="markers",
                    marker=dict(size=5, color=color),
                    name=name,
                )
            )
    fig.add_trace(
        go.Scatter3d(
            x=df.Eta_avg[used],
            y=df.Lode_avg[used],
            z=result.predictions[used],
            text=df.Case[used],
            mode="markers",
            marker=dict(size=5, symbol="cross", color="black"),
            name="Fitted predictions",
        )
    )
    fig.update_layout(
        title=f"MMC3 fracture surface — {result.status}<br>Blue: inside training hull (not validated); gray: extrapolation",
        scene=dict(
            xaxis_title="eta",
            yaxis_title="Normalized Lode",
            zaxis_title="Fracture strain",
        ),
        legend=dict(orientation="h", y=-0.1),
        margin=dict(b=100),
    )
    fig.write_html(out / "MMC_Surface.html", include_plotlyjs=True, full_html=True)
    f = plt.figure(figsize=(10, 7))
    ax = f.add_subplot(111, projection="3d")
    ax.plot_surface(
        eta,
        lode,
        z,
        facecolors=plt.cm.Blues(np.where(inside, 0.7, 0.15)),
        alpha=0.65,
        linewidth=0,
    )
    ax.scatter(
        df.Eta_avg[used],
        df.Lode_avg[used],
        df.Fracture_Strain[used],
        color="#bd2020",
        label=label,
    )
    ax.scatter(
        df.Eta_avg[used],
        df.Lode_avg[used],
        result.predictions[used],
        color="black",
        marker="x",
        label="Prediction",
    )
    ax.set(
        xlabel="eta",
        ylabel="Normalized Lode",
        zlabel="Fracture strain",
        title="MMC3 surface | dark: training hull; pale: extrapolation\nHull coverage does not establish validation",
    )
    ax.legend(fontsize=8)
    f.savefig(out / "MMC_Surface.png", dpi=160, bbox_inches="tight", pad_inches=0.4)
    plt.close(f)
    f, ax = plt.subplots(figsize=(9, 5))
    ax.plot(
        plane.Eta, plane.Fracture_Strain, label="Compatible instantaneous plane stress"
    )
    ax.scatter(
        plane.Eta[plane.Inside_Training_Hull],
        plane.Fracture_Strain[plane.Inside_Training_Hull],
        s=3,
        label="Inside training hull",
    )
    ax.set(
        xlabel="eta",
        ylabel="Fracture strain",
        title="Plane-stress restriction of MMC3 (not a general GISSMO curve)",
    )
    ax.legend()
    ax.grid(alpha=0.2)
    f.tight_layout()
    f.savefig(out / "MMC_Plane_Stress.png", dpi=160)
    plt.close(f)
    f, ax = plt.subplots(figsize=(9, 5))
    x = np.linspace(s.Eta_Min, s.Eta_Max, 401)
    for lv in [float(v) for v in s.Fixed_Lode_Values.split(",")]:
        ax.plot(
            x,
            fracture_strain(x, lv, result.parameters, mat.A, mat.n, invalid="nan"),
            label=f"Fixed Lode={lv:g}",
        )
    ax.set(
        xlabel="eta",
        ylabel="Fracture strain",
        title="Fixed-Lode slices: separate conditional curves",
    )
    ax.legend()
    ax.grid(alpha=0.2)
    f.tight_layout()
    f.savefig(out / "MMC_Fixed_Lode.png", dpi=160)
    plt.close(f)
    f, axs = plt.subplots(1, 2, figsize=(12, 5))
    axs[0].scatter(df.Eta_avg[used], df.Fracture_Strain[used], label=label)
    axs[0].scatter(
        df.Eta_avg[used],
        result.predictions[used],
        marker="x",
        label="Prediction at each supplied Lode",
    )
    axs[0].set(
        xlabel="Average eta",
        ylabel="Fracture strain",
        title="eta-strain data and predictions (no unique 3D curve)",
    )
    axs[0].legend(fontsize=8)
    axs[1].scatter(df.Fracture_Strain[used], result.predictions[used])
    lim = [
        min(df.Fracture_Strain[used].min(), min(result.predictions[used])),
        max(df.Fracture_Strain[used].max(), max(result.predictions[used])),
    ]
    axs[1].plot(lim, lim, "k--")
    axs[1].set(xlabel="Observed", ylabel="Predicted", title="Parity plot")
    f.tight_layout()
    f.savefig(out / "MMC_Prediction.png", dpi=160)
    plt.close(f)
    err = result.predictions[used] - df.Fracture_Strain[used].to_numpy()
    f, axs = plt.subplots(1, 2, figsize=(12, 5))
    axs[0].bar(np.arange(len(err)), err)
    axs[0].set_xticks(np.arange(len(err)), df.Case[used], rotation=55, ha="right")
    axs[0].set_ylabel("Prediction minus observation")
    axs[1].hist(err, bins=min(12, max(3, len(err) // 2)))
    axs[1].set(xlabel="Signed residual", ylabel="Count")
    f.suptitle("Training residuals only")
    f.tight_layout()
    f.savefig(out / "MMC_Residuals.png", dpi=160)
    plt.close(f)


# 二、一次拟合的输出流程


def clean(v):
    if isinstance(v, dict):
        return {str(k): clean(x) for k, x in v.items()}
    if isinstance(v, (list, tuple, np.ndarray)):
        return [clean(x) for x in v]
    if isinstance(v, (np.integer, np.bool_)):
        return v.item()
    if isinstance(v, (float, np.floating)):
        return float(v) if np.isfinite(v) else None
    return v


def dump(path, value):
    path.write_text(
        json.dumps(clean(value), ensure_ascii=False, indent=2, allow_nan=False),
        encoding="utf-8",
    )


def run(inp, output):
    """串联拟合、曲面采样、绘图和导出；拒绝覆盖已有结果目录。"""
    out = Path(output)
    if out.exists() and any(out.iterdir()):
        raise ValueError(
            "Output directory is not empty; select a new --output directory"
        )
    out.mkdir(parents=True, exist_ok=True)
    start = time.perf_counter()
    try:
        result = fit(inp)
    except (ValueError, CalibrationError) as exc:
        dump(
            out / "MMC_Failure.json",
            dict(
                error=str(exc),
                trials=getattr(exc, "trials", []),
                input_metadata=inp.metadata,
            ),
        )
        (out / "MMC_Fit_Report.md").write_text(
            "# MMC fit failed\n\n"
            + str(exc)
            + "\n\nNo successful calibration outputs produced. See MMC_Failure.json.\n",
            encoding="utf-8",
        )
        raise
    artifacts = build_grids(result)
    invalid = int((~artifacts["surface"].Model_Valid).sum())
    if invalid:
        result.warnings.append("SURFACE_CONTAINS_UNDEFINED_DOMAIN")
    if (
        result.warnings
        and result.status == "CONVERGED_NUMERICALLY_NOT_MATERIAL_VALIDATED"
    ):
        result.status = "CONVERGED_WITH_WARNINGS"
    plot_all(result, out, artifacts)
    metadata = {
        **result.input.metadata,
        "software_version": "1.0.0",
        "formula_source": SOURCE,
        "formula": "Eq.32 with c_eta=0, c_theta_c=1, c3=c_theta_s; general Eq.24 evaluator available",
        "model_version": MODEL_VERSION,
        "material": asdict(result.input.material),
        "optimizer_configuration": asdict(result.input.settings),
        "random_seed": result.input.settings.Random_Seed,
        "utc_timestamp": datetime.now(timezone.utc).isoformat(),
        "elapsed_seconds_before_export": time.perf_counter() - start,
        "python_version": platform.python_version(),
        "dependencies": {
            n: importlib.metadata.version(n)
            for n in ["numpy", "scipy", "pandas", "openpyxl", "matplotlib", "plotly"]
        },
        "status": result.status,
        "warnings": result.warnings,
        "coverage_definition": "Convex hull of positive-weight enabled (eta,Lode) states; geometric support only, not material validation",
        "surface_invalid_nodes": invalid,
    }
    write_results(out / "MMC_Fit_Results.xlsx", result, artifacts, metadata)
    dump(
        out / "MMC_Fit_Metadata.json",
        {
            **metadata,
            "diagnostics": result.diagnostics,
            "statistics": result.statistics,
            "parameters": result.parameters,
            "trials": result.trials,
        },
    )
    s = result.input.settings
    p = result.parameters
    st = result.statistics
    lines = [
        "# MMC Fit Report",
        f"Status: **{result.status}**",
        f"Material: {result.input.material.Material_Name}",
        (
            "**SYNTHETIC / FORMAT DEMONSTRATION — not material test data.**"
            if s.Demonstration_Data
            else "Input observations supplied by user; their experimental validity has not been verified."
        ),
        f"Model: {MODEL_VERSION}. [Bai–Wierzbicki original article]({SOURCE}), Eq.32 specialization of Eq.24. A,n fixed; c_eta=0, c_theta_c=1, c3=c_theta_s. General 3D surface and plane-stress restriction are separate outputs.",
        f"Parameters: c1={p[0]:.12g}, c2={p[1]:.12g} {result.input.material.Stress_Unit}, c3={p[2]:.12g}. A={result.input.material.A:g}, n={result.input.material.n:g}.",
        f'Objective: {s.Objective}; sum of weighted squared residuals={st["Objective_Function"]:.12g}. RMSE={st["RMSE"]:.12g}; MAE={st["MAE"]:.12g}; MAPE={st["MAPE"]:.4%}; max relative error={st["Max_Relative_Error"]:.4%}. Metrics use only enabled positive-weight rows.',
        f'Converged: {result.diagnostics["converged"]}; {result.diagnostics["message"]}. Local scaled-Jacobian rank={result.diagnostics["scaled_jacobian_rank"]}/3; condition={result.diagnostics["scaled_jacobian_condition"]}; boundary hits={result.diagnostics["boundary_hit"]}.',
        "Warnings: "
        + (
            ", ".join(result.warnings)
            or "None from implemented numerical checks; this does not validate engineering applicability."
        ),
        (
            "Mode B: **ASSUMPTION_DEPENDENT_FIT**. Signed plane-stress invariants plus an explicitly accepted proportional/constant state approximation infer Lode. General 3D applicability is unverified."
            if s.Input_Mode == "B"
            else "Mode A uses supplied eta and Lode. Averaged stress-state fitting approximates history; it does not perform path-integrated damage calibration."
        ),
        "Blue/dark surface regions are within the training convex hull, not independently validated. Pale/gray regions are extrapolations. A line or point dataset has no 2D hull area. Undefined model-domain nodes are blank and flagged in exported tables.",
        "Plane stress uses Lode=1−2 acos[−(27/2)eta(eta²−1/3)]/pi for signed eta in [−2/3,2/3]. The two in-plane principal-stress permutations share the same Lode. Average Lode cannot generally be inferred from average eta without a path assumption.",
        "Fixed-Lode slices are conditional curves, not a universal GISSMO curve. No LS-DYNA execution or material-card generation is included.",
        "[Interactive surface](MMC_Surface.html) · [Excel results](MMC_Fit_Results.xlsx) · [Metadata and diagnostics](MMC_Fit_Metadata.json)",
        "![Surface](MMC_Surface.png)",
        "![Plane stress](MMC_Plane_Stress.png)",
        "![Fixed Lode](MMC_Fixed_Lode.png)",
        "![Prediction](MMC_Prediction.png)",
        "![Residuals](MMC_Residuals.png)",
    ]
    (out / "MMC_Fit_Report.md").write_text("\n\n".join(lines) + "\n", encoding="utf-8")
    return result


# 三、命令行入口


def main(argv=None):
    """解析命令行参数，创建模板或启动一次 MMC 拟合。"""
    parser = argparse.ArgumentParser(
        description="Excel-driven MMC3 calibration; no LS-DYNA integration in V1"
    )
    sub = parser.add_subparsers(dest="command", required=True)
    p = sub.add_parser("fit")
    p.add_argument("--input", required=True, type=Path)
    p.add_argument("--output", type=Path)
    p = sub.add_parser("template")
    p.add_argument("--output", type=Path, default=Path("input/MMC_Input_Template.xlsx"))
    args = parser.parse_args(argv)
    try:
        if args.command == "template":
            if args.output.exists():
                raise ValueError("Template exists; choose a new filename")
            write_input(args.output)
            print(args.output.resolve())
            return 0
        inp = ExcelReader(args.input).load()
        out = args.output or Path("output")
        if args.output is None and out.exists() and any(out.iterdir()):
            out = out / datetime.now().strftime("run_%Y%m%d_%H%M%S_%f")
        result = run(inp, out)
        print(
            f'{result.status}\nOutput: {out.resolve()}\nParameters: {result.parameters.tolist()}\nRMSE: {result.statistics["RMSE"]:.8g}'
        )
        if result.warnings:
            print("Warnings: " + ", ".join(result.warnings))
        return 0
    except Exception as exc:
        print(f"MMC calibration failed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

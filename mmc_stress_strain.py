"""Export local equivalent stress versus EPS using existing FE readers.

Examples:
  python mmc_stress_strain.py d3plot --input Read_Points.xlsx --stress-unit MPa --output output/local_01
  python mmc_stress_strain.py binout --input Binout_Points.xlsx --stress-unit MPa --output output/local_02
  python mmc_stress_strain.py history --input MMC_Extracted_History.xlsx --stress-unit MPa --output output/local_03

The exported hardening input is deliberately disabled until the user selects a
monotonic, suitable, undamaged loading interval. No automatic material fitting.
"""

from pathlib import Path
import argparse
import sys

import numpy as np
import pandas as pd
from openpyxl import load_workbook
import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt

from mmc_data import InputError, add_sheet, file_hash, json_write, strict_bool
from mmc_hardening import write_input


def inspect_history(frame, setting):
    """Annotate raw rows without sorting, smoothing or discarding stress jumps."""
    required = {"Time", "EPS", "Sigma_eq", "Element_ID", "Layer"}
    if not required.issubset(frame) or frame.empty:
        raise InputError("Require Time, EPS, Sigma_eq, Element_ID and Layer")
    d = frame.copy().reset_index(drop=True)
    for key in ("Element_ID", "Layer"):
        if d[key].isna().any() or d[key].nunique() != 1:
            raise InputError("One case must contain one element and one stored layer")
    for key in ("Time", "EPS", "Sigma_eq"):
        d[key] = pd.to_numeric(d[key], errors="coerce")
    t = d.Time.to_numpy(float)
    if not np.isfinite(t).all() or np.any(np.diff(t) <= 0):
        raise InputError("Finite strictly increasing times required; no reordering")
    window = np.ones(len(d), dtype=bool)
    for key in ("End_Time", "Fracture_Time"):
        value = setting.get(key)
        if value is not None and not pd.isna(value):
            value = float(value)
            if not np.isfinite(value):
                raise InputError(key + " must be finite")
            window &= t <= value if key == "End_Time" else t < value
    warnings = [
        "FE_RESPONSE_NOT_INDEPENDENT_MATERIAL_TEST",
        "DAMAGE_AND_LOADING_INTERVAL_REQUIRE_REVIEW",
    ]
    if "Alive" in d:
        alive = np.array([strict_bool(value) for value in d.Alive])
        deleted = np.flatnonzero(~alive)
        if len(deleted):
            window[deleted[0] :] = False
            if alive[deleted[0] :].any():
                warnings.append("ALIVE_REACTIVATION_AFTER_DELETION")
    else:
        warnings.append("NO_SAMPLED_ALIVE_CHANNEL")
    pair = (
        np.isfinite(d.EPS) & np.isfinite(d.Sigma_eq) & (d.EPS >= 0) & (d.Sigma_eq >= 0)
    )
    d["Delta_EPS"] = d.EPS.diff()
    d["Delta_Sigma_eq"] = d.Sigma_eq.diff()
    d["Finite_Nonnegative_Pair"] = pair
    d["In_Declared_Window"] = window
    d["EPS_Rollback"] = d.Delta_EPS < 0
    d["Stress_Decrease"] = d.Delta_Sigma_eq < 0
    if not pair.all():
        warnings.append("INVALID_PAIRS_RETAINED")
    if d.loc[window, "EPS_Rollback"].any():
        warnings.append("EPS_ROLLBACK_RETAINED")
    if d.loc[window, "Stress_Decrease"].any():
        warnings.append("STRESS_DECREASE_NOT_AUTOMATICALLY_CLASSIFIED_AS_DAMAGE")
    if d.loc[window, "EPS"].duplicated().any():
        warnings.append("REPEATED_EPS_RETAINED_ELASTIC_OR_UNLOADING_POSSIBLE")
    return d, warnings


def export_history(source, out, stress_unit):
    source, out = Path(source).resolve(), Path(out)
    if not isinstance(stress_unit, str) or not stress_unit.strip():
        raise InputError("Stress unit must be supplied; no conversion or inference")
    if out.exists() and any(out.iterdir()):
        raise InputError("Output directory is nonempty")
    wb = load_workbook(source, data_only=False)
    if "History_Data" not in wb or "Case_Settings" not in wb:
        raise InputError("Use an existing d3plot/binout extracted-history workbook")
    if any(c.data_type == "f" for sheet in wb for row in sheet for c in row):
        raise InputError("Formulas are not accepted as source history values")

    def table(name):
        rows = list(wb[name].values)
        if (
            not rows
            or any(v is None for v in rows[0])
            or len(set(rows[0])) != len(rows[0])
        ):
            raise InputError("Invalid headers: " + name)
        return pd.DataFrame(rows[1:], columns=rows[0]).dropna(how="all")

    history, settings = table("History_Data"), table("Case_Settings")
    if (
        "Case" not in history
        or "Case" not in settings
        or settings.Case.duplicated().any()
    ):
        raise InputError("Require unique Case settings and Case history column")
    if history.Case.isna().any() or not all(
        isinstance(c, str) and c.strip() for c in history.Case
    ):
        raise InputError("Case names must be nonempty strings")
    out.mkdir(parents=True, exist_ok=True)
    records = []
    source_hash = file_hash(source)
    for index, (case, frame) in enumerate(history.groupby("Case", sort=False), 1):
        record = dict(Case=case, status="FAILED")
        try:
            match = settings.loc[settings.Case.eq(case)]
            if len(match) != 1:
                raise InputError("Missing Case_Settings row")
            d, warnings = inspect_history(frame, match.iloc[0].to_dict())
            stem = f"Point_{index:03d}"
            destination = out / (stem + "_Hardening_Input.xlsx")
            # All original rows stay aligned with the source history. Explicit user
            # activation avoids mistaking damaged or elastic data for a flow curve.
            raw = pd.DataFrame(
                dict(Strain=d.EPS, Stress=d.Sigma_eq, Weight=1.0, Enabled=False)
            )
            write_input(
                destination,
                raw=raw,
                settings=dict(
                    Material_Name=str(case),
                    Stress_Unit=stress_unit,
                    Input_Mode="true_plastic",
                    E_Mode="fixed",
                    E=None,
                    Nu=None,
                    Demonstration_Data=False,
                ),
            )
            result = load_workbook(destination)
            add_sheet(
                result, "Source_History", list(d), d.itertuples(index=False, name=None)
            )
            add_sheet(
                result,
                "Source_Info",
                ["Property", "Value"],
                [
                    ["Source", str(source)],
                    ["SHA256", source_hash],
                    ["Case", case],
                    ["Stress_Unit_User_Supplied", stress_unit],
                    ["Warnings", warnings],
                    ["Fit_Enabled", False],
                    [
                        "Review",
                        "Enable only reviewed monotonic undamaged loading rows in Stress_Strain; set Plastic_Min/Max and MMC_Min/Max explicitly. EPS alone cannot identify E.",
                    ],
                ],
            )
            result["Source_Info"].column_dimensions["B"].width = 100
            for row in range(2, result["Source_Info"].max_row + 1):
                result["Source_Info"].row_dimensions[row].height = 55
            result.save(destination)
            d.to_csv(out / (stem + "_History.csv"), index=False)
            good = d.Finite_Nonnegative_Pair.to_numpy(bool)
            window = d.In_Declared_Window.to_numpy(bool) & good
            fig, ax = plt.subplots(figsize=(8, 5))
            ax.plot(
                np.where(good, d.EPS, np.nan),
                np.where(good, d.Sigma_eq, np.nan),
                ".",
                color=".65",
                label="All recorded states (including post-deletion)",
                ms=3,
            )
            ax.plot(
                np.where(window, d.EPS, np.nan),
                np.where(window, d.Sigma_eq, np.nan),
                "o-",
                ms=2,
                label="Declared pre-deletion window",
                lw=1.2,
            )
            ax.set(
                xlabel="Equivalent plastic strain",
                ylabel=f"Von Mises stress ({stress_unit})",
                title=f"{case}\nLocal FE response; not automatically a hardening law",
            )
            ax.grid(alpha=0.2)
            ax.legend()
            fig.tight_layout()
            fig.savefig(out / (stem + ".png"), dpi=160)
            plt.close(fig)
            record.update(
                status="EXPORTED_REVIEW_REQUIRED",
                rows=len(d),
                finite_window_rows=int(window.sum()),
                warnings=warnings,
                workbook=destination.name,
                plot=stem + ".png",
                all_fitting_rows_disabled=True,
            )
        except (InputError, ValueError) as exc:
            record["error"] = str(exc)
        records.append(record)
    if not records:
        raise InputError("No history cases found")
    audit = dict(
        source=str(source),
        source_sha256=source_hash,
        stress_unit=stress_unit,
        cases=records,
        automated_hardening_fit=False,
    )
    json_write(out / "Stress_Strain_Audit.json", audit)
    lines = [
        "# 单元应力—塑性应变导出",
        "",
        "应力为同一单元、同一存储层的 von Mises 等效应力，横轴为等效塑性应变。完整记录保留，没有按应力下降、EPS 重复或突变自动清洗。",
        "",
        "每个候选硬化输入的 Enabled 初始全部为 FALSE。请结合材料模型、损伤变量及加载过程，选定合适的单调、未损伤塑性段，将对应行改为 TRUE，并填写 Plastic_Min/Max、MMC_Min/Max。仅有 EPS 不能标定弹性模量。",
        "",
        "binout 缺少 Alive 时，不能由此证明所有点均在删除前。应力下降可能来自卸载、损伤、应变率或温度效应，程序不自动分类。",
        "",
        "有限元结果反映原有材料模型的响应，不是新的独立材料试验。未自动拟合 MMC、修改材料卡或运行 LS-DYNA。",
        "",
    ]
    for record in records:
        lines += [
            f"- {record['Case']}: {record['status']}"
            + (
                " — " + record["error"]
                if "error" in record
                else f"；[候选输入]({record['workbook']})；{record['rows']} 个原始状态"
            )
        ]
        if "plot" in record:
            lines += ["", f"![Local response]({record['plot']})", ""]
    (out / "Stress_Strain_Report.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    print("Stress-strain output:", out.resolve())
    return 2 if any(r["status"] == "FAILED" for r in records) else 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", choices=["d3plot", "binout", "history"])
    parser.add_argument("--input", required=True, type=Path)
    parser.add_argument("--output", required=True, type=Path)
    parser.add_argument("--stress-unit", required=True)
    args = parser.parse_args(argv)
    try:
        if args.output.exists() and any(args.output.iterdir()):
            raise InputError("Output directory is nonempty")
        if args.source == "history":
            return export_history(args.input, args.output, args.stress_unit)
        if args.source == "d3plot":
            from mmc_d3plot import extract
        else:
            from mmc_binout import extract
        reader_status = extract(args.input, args.output / "raw", calculate=False)
        history = args.output / "raw/MMC_Extracted_History.xlsx"
        if not history.exists():
            raise InputError("No history exported; inspect reader audit")
        status = export_history(
            history, args.output / "stress_strain", args.stress_unit
        )
        return 2 if reader_status or status else 0
    except Exception as exc:
        print("Stress-strain export failed:", exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

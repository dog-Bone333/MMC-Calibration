"""Excel 数据读写与校验。直接与另外三个 .py 文件放在同一目录。"""

from dataclasses import dataclass, field
from typing import Protocol
import pandas as pd
import hashlib
from dataclasses import fields
from pathlib import Path
from openpyxl import load_workbook
from dataclasses import asdict
import numpy as np
import json
import math
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from mmc_model import MODEL_VERSION, SOURCE, fracture_strain, plane_stress_lode

# 一、统一数据结构与默认设置


@dataclass(frozen=True)
class Material:
    Material_Name: str
    A: float
    n: float
    Stress_Unit: str
    MMC_Model_Version: str = MODEL_VERSION


@dataclass(frozen=True)
class FitSettings:
    Input_Mode: str = "A"
    Plane_Stress_Assumption: bool = False
    Proportional_Loading_Assumption: bool = False
    c1_initial: float = 0.1
    c2_initial: float = 500.0
    c3_initial: float = 0.9
    c1_lower: float = 0.0
    c2_lower: float = 1.0
    c3_lower: float = 0.1
    c1_upper: float = 2.0
    c2_upper: float = 3000.0
    c3_upper: float = 3.0
    Algorithm: str = "trf"
    Max_Function_Evaluations: int = 3000
    Multi_Start_Count: int = 8
    Random_Seed: int = 42
    Objective: str = "absolute"
    Eta_Min: float = -0.2
    Eta_Max: float = 1.0
    Lode_Min: float = -1.0
    Lode_Max: float = 1.0
    Grid_Size: int = 61
    Fixed_Lode_Values: str = "-1,0,1"
    Demonstration_Data: bool = True


@dataclass
class CalibrationInput:
    data: pd.DataFrame
    material: Material
    settings: FitSettings = field(default_factory=FitSettings)
    metadata: dict = field(default_factory=dict)
    warnings: list[str] = field(default_factory=list)


class DataAdapter(Protocol):
    """V2 adapters supply this exact structure; they never enter models/optimizer."""

    def load(self) -> CalibrationInput: ...


# 二、读取 Excel


class InputError(ValueError):
    pass


def strict_bool(v):
    if isinstance(v, bool):
        return v
    if isinstance(v, str) and v.strip().upper() in ("TRUE", "FALSE"):
        return v.strip().upper() == "TRUE"
    # Reject 1/0 and arbitrary non-empty strings; no bool("FALSE") bug.
    raise InputError(f"Expected TRUE or FALSE, got {v!r}")


def _config(ws):
    if [ws.cell(1, i).value for i in (1, 2)] != ["Setting", "Value"]:
        raise InputError(f"{ws.title}: expected Setting,Value header")
    out = {}
    for key, value, *_ in ws.iter_rows(min_row=2, values_only=True):
        if key is None:
            continue
        key = str(key).strip()
        if key in out:
            raise InputError(f"Duplicate setting {key}")
        out[key] = value
    return out


class ExcelReader:
    def __init__(self, path):
        self.path = Path(path)

    def load(self):
        wb = load_workbook(self.path, data_only=False)
        required = {"Fracture_Data", "Material_Properties", "Fit_Settings", "README"}
        if not required.issubset(wb.sheetnames):
            raise InputError(f"Missing sheets: {required-set(wb.sheetnames)}")
        for ws in wb:
            for row in ws:
                if any(c.data_type == "f" for c in row):
                    raise InputError(
                        "Input formulas are not evaluated: replace formulas with numeric values"
                    )
        material = _config(wb["Material_Properties"])
        config = _config(wb["Fit_Settings"])
        allowed = {f.name for f in fields(Material)}
        if set(material) != allowed:
            raise InputError(f"Material keys must be {sorted(allowed)}")
        try:
            mat = Material(
                **{**material, "A": float(material["A"]), "n": float(material["n"])}
            )
        except (TypeError, ValueError) as exc:
            raise InputError(f"Invalid material: {exc}") from exc
        defaults = FitSettings()
        allowed = {f.name for f in fields(defaults)}
        if set(config) - allowed:
            raise InputError(f"Unknown settings: {set(config)-allowed}")
        converted = {}
        for key, v in config.items():
            typ = type(getattr(defaults, key))
            try:
                if typ is bool:
                    converted[key] = strict_bool(v)
                elif typ is int:
                    if isinstance(v, bool) or float(v) != int(float(v)):
                        raise ValueError("integer required")
                    converted[key] = int(float(v))
                else:
                    converted[key] = typ(v)
            except (TypeError, ValueError) as exc:
                raise InputError(f"Invalid {key}: {v!r}") from exc
        raw = list(wb["Fracture_Data"].values)
        if not raw:
            raise InputError("Fracture_Data empty")
        headers = list(raw[0])
        if len(headers) != len(set(headers)) or any(x is None for x in headers):
            raise InputError("Missing/duplicate column header")
        frame = pd.DataFrame(
            [r for r in raw[1:] if any(v is not None for v in r)], columns=headers
        )
        return CalibrationInput(
            frame,
            mat,
            FitSettings(**converted),
            dict(
                input_path=str(self.path.resolve()),
                input_sha256=hashlib.sha256(self.path.read_bytes()).hexdigest(),
                source="Excel",
            ),
        )


# 三、校验数据与平面应力假设


def validate(inp):
    """检查观测、材料及设置，并在副本中添加实际参与拟合的行标记。"""
    df = inp.data.copy(deep=True)
    mat = inp.material
    s = inp.settings
    warnings = list(inp.warnings)
    if mat.MMC_Model_Version != MODEL_VERSION:
        raise InputError(f"Supported version: {MODEL_VERSION}")
    if not np.all(np.isfinite([mat.A, mat.n])) or min(mat.A, mat.n) <= 0:
        raise InputError("A,n must be positive finite")
    if (
        not isinstance(mat.Material_Name, str)
        or not mat.Material_Name.strip()
        or not isinstance(mat.Stress_Unit, str)
        or not mat.Stress_Unit.strip()
    ):
        raise InputError("Material name and stress unit required")
    if s.Input_Mode not in ("A", "B"):
        raise InputError("Input_Mode must be A or B")
    # Revalidate public validated inputs without treating derived columns as observations.
    if inp.metadata.get("validated") and {"Lode_input", "Used"}.issubset(df):
        df["Lode_avg"] = df["Lode_input"]
        df = df.drop(columns=["Lode_input", "Used"])
    required = {"Case", "Eta_avg", "Fracture_Strain", "Weight", "Enabled"}
    if not required.issubset(df):
        raise InputError(f"Missing data columns: {required-set(df)}")
    if set(df) - required - {"Lode_avg"}:
        raise InputError("Unknown Fracture_Data columns")
    if df.empty or df.Case.isna().any():
        raise InputError("Cases required")
    df["Case"] = df.Case.astype(str).str.strip()
    if df.Case.eq("").any() or df.Case.duplicated().any():
        raise InputError("Case names must be nonempty and unique")
    for col in ["Eta_avg", "Fracture_Strain", "Weight"]:
        try:
            df[col] = pd.to_numeric(df[col], errors="raise").astype(float)
        except (TypeError, ValueError) as exc:
            raise InputError(f"Numeric {col} required") from exc
        if not np.isfinite(df[col]).all():
            raise InputError(f"Nonfinite {col}")
    if (df.Fracture_Strain <= 0).any() or (df.Weight < 0).any():
        raise InputError("Strain must be positive; Weight nonnegative")
    df["Enabled"] = [strict_bool(v) for v in df.Enabled]
    if s.Input_Mode == "A":
        if "Lode_avg" not in df:
            raise InputError("Mode A requires Lode_avg")
        df["Lode_input"] = df.Lode_avg
        try:
            df["Lode_avg"] = pd.to_numeric(df.Lode_avg, errors="raise").astype(float)
        except (TypeError, ValueError) as exc:
            raise InputError("Numeric Lode_avg required") from exc
        if not np.isfinite(df.Lode_avg).all() or (df.Lode_avg.abs() > 1).any():
            raise InputError("Lode_avg must be finite in [-1,1]")
    else:
        if not s.Plane_Stress_Assumption:
            raise InputError("Mode B requires explicit Plane_Stress_Assumption=TRUE")
        if not s.Proportional_Loading_Assumption:
            raise InputError(
                "Average eta cannot determine average Lode: provide Lode/history or explicitly accept Proportional_Loading_Assumption=TRUE"
            )
        if "Lode_avg" in df and df.Lode_avg.notna().any():
            raise InputError(
                "Mode B requires all Lode cells blank; use Mode A for supplied Lode"
            )
        df["Lode_input"] = np.nan
        try:
            df["Lode_avg"] = plane_stress_lode(df.Eta_avg.to_numpy())
        except ValueError as exc:
            raise InputError(str(exc)) from exc
        warnings.append("ASSUMPTION_DEPENDENT_FIT")
    df["Used"] = df.Enabled & (df.Weight > 0)
    if df.Used.sum() < 3:
        raise InputError(
            "At least 3 enabled positive-weight rows required for 3 parameters"
        )
    if s.Objective not in ("absolute", "relative") or s.Algorithm not in (
        "trf",
        "dogbox",
    ):
        raise InputError("Objective absolute/relative; Algorithm trf/dogbox")
    for key in [
        "Max_Function_Evaluations",
        "Multi_Start_Count",
        "Grid_Size",
        "Random_Seed",
    ]:
        v = getattr(s, key)
        if isinstance(v, bool) or not isinstance(v, int):
            raise InputError(f"{key} must be integer")
    if (
        not 1 <= s.Max_Function_Evaluations <= 100000
        or not 1 <= s.Multi_Start_Count <= 100
        or not 5 <= s.Grid_Size <= 200
        or s.Random_Seed < 0
    ):
        raise InputError(
            "Settings exceed limits: max_nfev 1..100000, starts 1..100, grid 5..200, seed>=0"
        )
    lo = np.array([s.c1_lower, s.c2_lower, s.c3_lower])
    hi = np.array([s.c1_upper, s.c2_upper, s.c3_upper])
    x = np.array([s.c1_initial, s.c2_initial, s.c3_initial])
    if (
        not np.isfinite(np.r_[lo, hi, x]).all()
        or np.any(lo >= hi)
        or np.any(x < lo)
        or np.any(x > hi)
        or lo[0] < 0
        or np.any(lo[1:] <= 0)
    ):
        raise InputError("Invalid parameter bounds/initial values")
    if (
        not np.isfinite([s.Eta_Min, s.Eta_Max, s.Lode_Min, s.Lode_Max]).all()
        or s.Eta_Min >= s.Eta_Max
        or not -1 <= s.Lode_Min < s.Lode_Max <= 1
    ):
        raise InputError("Invalid plot range")
    try:
        fixed = [float(v) for v in s.Fixed_Lode_Values.split(",")]
    except ValueError as exc:
        raise InputError("Fixed_Lode_Values must be comma separated numbers") from exc
    if not fixed or not np.isfinite(fixed).all() or max(abs(v) for v in fixed) > 1:
        raise InputError("Fixed Lode values must be in [-1,1]")
    # Require the entire fitting box to be in model domain for active data.
    active = df[df.Used]
    z = np.pi * active.Lode_avg.to_numpy() / 6
    a = np.cos(z) / np.sqrt(3)
    h = active.Eta_avg.to_numpy() + np.sin(z) / 3
    for ai, hh in zip(a, h):
        points = [lo[0], hi[0]]
        if hh < 0 and abs(hh) < ai:
            points.append(np.clip(-hh / np.sqrt(ai * ai - hh * hh), lo[0], hi[0]))
        if min(ai * np.sqrt(1 + c * c) + c * hh for c in points) <= 0:
            raise InputError(
                "Parameter box crosses MMC nonpositive domain at training states; constrain bounds explicitly"
            )
    if len(active) == 3:
        warnings.append("ZERO_RESIDUAL_DEGREES_OF_FREEDOM")
    if len(active[["Eta_avg", "Lode_avg"]].drop_duplicates()) < 3:
        warnings.append("INSUFFICIENT_DISTINCT_STRESS_STATES")
    if s.Demonstration_Data:
        warnings.append("DEMONSTRATION_DATA_NOT_MATERIAL_TESTS")
    metadata = {
        **inp.metadata,
        "validated": True,
        "model_version": MODEL_VERSION,
        "mode": s.Input_Mode,
    }
    return CalibrationInput(df, mat, s, metadata, list(dict.fromkeys(warnings)))


# 四、创建模板与导出结果


def _value(v):
    if isinstance(v, (np.integer, np.floating, np.bool_)):
        v = v.item()
    if isinstance(v, (dict, list, tuple)):
        return json.dumps(v, ensure_ascii=False, allow_nan=False)
    if isinstance(v, float) and not math.isfinite(v):
        return None
    return v


def add_sheet(wb, name, headers, rows):
    ws = wb.create_sheet(name)
    ws.append(headers)
    for row in rows:
        ws.append([_value(v) for v in row])
        # User-provided strings are data, never spreadsheet formulas.
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    ws.sheet_view.showGridLines = False
    for cell in ws[1]:
        cell.font = Font(name="Arial", bold=True, color="FFFFFF", size=10)
        cell.fill = PatternFill("solid", fgColor="243B53")
        cell.alignment = Alignment(wrap_text=True, vertical="center")
    ws.row_dimensions[1].height = 32
    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial", size=10)
            cell.alignment = Alignment(
                vertical="top", wrap_text=isinstance(cell.value, str)
            )
            if isinstance(cell.value, float):
                cell.number_format = (
                    "0.000000E+00"
                    if 0 < abs(cell.value) < 1e-6 or abs(cell.value) >= 1e9
                    else "0.00000000"
                )
    for cells in ws.columns:
        width = max(len(str(c.value or "")) for c in list(cells)[:100])
        ws.column_dimensions[cells[0].column_letter].width = min(58, max(16, width + 2))
    return ws


def write_input(path, data=None, material=None, settings=None):
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    mat = material or Material("FORMAT_DEMO_NOT_REAL_MATERIAL", 740.0, 0.2, "MPa")
    settings = settings or FitSettings()
    rows = (
        data
        if data is not None
        else [
            ["Shear", 0.1, 0.0, 0.85, 1.0, True],
            ["Shear45", 0.25, 0.5, 0.75, 1.0, True],
            ["Uniaxial", 0.333333, 1.0, 0.65, 1.0, True],
            ["Notched", 0.5, 0.5, 0.50, 1.0, True],
            ["Biaxial", 0.666667, -1.0, 0.80, 1.0, True],
        ]
    )
    wb = Workbook()
    wb.remove(wb.active)
    ws = add_sheet(
        wb,
        "Fracture_Data",
        ["Case", "Eta_avg", "Lode_avg", "Fracture_Strain", "Weight", "Enabled"],
        rows,
    )
    dv = DataValidation(type="list", formula1='"TRUE,FALSE"')
    ws.add_data_validation(dv)
    dv.add("F2:F10001")
    ws2 = add_sheet(
        wb, "Material_Properties", ["Setting", "Value"], list(asdict(mat).items())
    )
    ws3 = add_sheet(
        wb, "Fit_Settings", ["Setting", "Value"], list(asdict(settings).items())
    )
    for sheet in [ws2, ws3]:
        sheet.column_dimensions["A"].width = 38
        sheet.column_dimensions["B"].width = 48
    notes = [
        (
            "Purpose",
            "FORMAT DEMONSTRATION ONLY. Default data are not experimental material measurements.",
        ),
        (
            "Input",
            "One row per case, unique Case. Numeric finite Eta_avg, Lode_avg in [-1,1], Fracture_Strain>0, Weight>=0. Enabled is TRUE/FALSE.",
        ),
        (
            "Units",
            "All strains, eta, Lode, c1, c3, n are dimensionless. A and c2 have the identical user-selected stress unit. No implicit conversion.",
        ),
        (
            "Lode",
            "Tension positive. q=sqrt(3/2 s:s), eta=mean_stress/q, Lode=1-2/pi*acos(27 det(s)/(2q^3)). Pure shear 0, uniaxial tension +1, compression -1.",
        ),
        (
            "Model",
            MODEL_VERSION
            + "; Eq.32 specialization of Eq.24: c_eta=0, c_theta_c=1, c3=c_theta_s; A,n fixed.",
        ),
        (
            "Source",
            SOURCE
            + "; Bai & Wierzbicki, Int J Fract 161 (2010), 1-20, Eqs.24,32. See mmc_model.py; formula source is linked above.",
        ),
        (
            "Mode A",
            "Supply eta, Lode and fracture strain. Preferred general 3D-data mode; average-state fitting approximates full loading history.",
        ),
        (
            "Mode B",
            "Set Input_Mode=B and leave all Lode cells blank. Requires Plane_Stress_Assumption=TRUE and Proportional_Loading_Assumption=TRUE. Otherwise provide Lode/history.",
        ),
        (
            "Plane stress",
            "Signed eta must be in [-2/3,2/3]. Two in-plane principal permutations share a unique normalized Lode. Averaging a nonproportional path invalidates this inference.",
        ),
        (
            "Weights",
            "Used=Enabled AND Weight>0. Zero-weight/disabled rows retained in Prediction, excluded from training metrics.",
        ),
        (
            "Objective",
            "absolute: sum w*(prediction-observation)^2; relative: sum w*((prediction-observation)/observation)^2. MAPE exported as a fraction with percent formatting.",
        ),
        (
            "Algorithm",
            "Bounded scipy least_squares (trf/dogbox). Max_Function_Evaluations limits evaluations per start, not iterations. Deterministic seed and multistart.",
        ),
        (
            "Diagnostics",
            "Convergence is not material validation. Review residuals, boundary hits, scaled Jacobian rank/conditioning and multistart parameter disagreement.",
        ),
        (
            "Steps",
            "1 edit data and A,n; 2 set bounds/settings; 3 run python mmc_run.py fit --input input/MMC_Input_Template.xlsx; 4 inspect warnings and outputs.",
        ),
        (
            "Outputs",
            "MMC_Fit_Results.xlsx, standalone offline MMC_Surface.html, PNG plots, MMC_Fit_Report.md and JSON metadata. Outputs are snapshots; rerun after editing Excel.",
        ),
        (
            "Coverage",
            "Training convex hull is geometric interpolation support, not validation. Outside hull is extrapolation; rank-deficient data have no 2D coverage area.",
        ),
        (
            "Data quality",
            "Use same-point stress/strain histories with documented failure observation. No failure EPS fabrication; no silent point dropping. Input Excel formulas are rejected.",
        ),
        (
            "V2",
            "Future DataAdapter.load returns CalibrationInput; model and optimizer consume no LS-DYNA files. V1 has no lasso adapter.",
        ),
    ]
    ws = add_sheet(wb, "README", ["Topic", "Instructions"], notes)
    ws.column_dimensions["A"].width = 23
    ws.column_dimensions["B"].width = 110
    for i in range(2, len(notes) + 2):
        ws.row_dimensions[i].height = 45
    wb.save(path)


def write_results(path, result, artifacts, metadata):
    wb = Workbook()
    wb.remove(wb.active)
    s = result.input.settings
    mat = result.input.material
    add_sheet(
        wb,
        "Fit_Parameters",
        [
            "Parameter",
            "Value",
            "Lower",
            "Upper",
            "Unit",
            "Boundary_Hit",
            "Optimization_Status",
        ],
        [
            [
                name,
                float(v),
                getattr(s, name + "_lower"),
                getattr(s, name + "_upper"),
                mat.Stress_Unit if name == "c2" else "dimensionless",
                result.diagnostics["boundary_hit"][i],
                result.status,
            ]
            for i, (name, v) in enumerate(zip(["c1", "c2", "c3"], result.parameters))
        ]
        + [
            ["A", mat.A, None, None, mat.Stress_Unit, False, "FIXED_USER_INPUT"],
            ["n", mat.n, None, None, "dimensionless", False, "FIXED_USER_INPUT"],
        ],
    )
    rows = []
    for row, pred in zip(result.input.data.to_dict("records"), result.predictions):
        err = pred - row["Fracture_Strain"]
        rows.append(
            [
                row["Case"],
                row["Eta_avg"],
                row["Lode_input"],
                row["Lode_avg"],
                row["Fracture_Strain"],
                pred,
                err,
                abs(err),
                err / row["Fracture_Strain"],
                row["Weight"],
                row["Enabled"],
                row["Used"],
            ]
        )
    ws = add_sheet(
        wb,
        "Prediction",
        [
            "Case",
            "Eta_avg",
            "Input_Lode",
            "Used_Lode",
            "Observed_Strain",
            "Predicted_Strain",
            "Signed_Error",
            "Absolute_Error",
            "Relative_Error",
            "Weight",
            "Enabled",
            "Used_In_Fit",
        ],
        rows,
    )
    for row in ws.iter_rows(min_row=2):
        row[8].number_format = "0.00%"
    ws = add_sheet(
        wb,
        "Fit_Statistics",
        ["Statistic", "Value"],
        list(result.statistics.items())
        + [
            ["Status", result.status],
            ["Warnings", result.warnings],
            ["Metric_population", "Enabled AND Weight>0"],
            ["Scaled_Jacobian_Rank", result.diagnostics["scaled_jacobian_rank"]],
            [
                "Scaled_Jacobian_Condition",
                result.diagnostics["scaled_jacobian_condition"],
            ],
            ["Boundary_Hit", result.diagnostics["boundary_hit"]],
        ],
    )
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 95
    for row in ws.iter_rows(min_row=2):
        if row[0].value in ("MAPE", "Max_Relative_Error"):
            row[1].number_format = "0.00%"
        if isinstance(row[1].value, str) and len(row[1].value) > 80:
            ws.row_dimensions[row[0].row].height = 45
    for name, frame in [
        ("MMC_Surface", artifacts["surface"]),
        ("Plane_Stress_Curve", artifacts["plane"]),
    ]:
        add_sheet(
            wb, name, list(frame.columns), frame.itertuples(index=False, name=None)
        )
    ws = add_sheet(
        wb,
        "Fit_Metadata",
        ["Key", "Value"],
        list(metadata.items())
        + [["Diagnostics", result.diagnostics], ["Multistart", result.trials]],
    )
    ws.column_dimensions["A"].width = 35
    ws.column_dimensions["B"].width = 110
    for row in ws.iter_rows(min_row=2):
        ws.row_dimensions[row[0].row].height = min(
            180, max(22, 15 * (len(str(row[1].value or "")) // 100 + 1))
        )
    wb["Fit_Parameters"].column_dimensions["G"].width = 55
    for i in range(2, 7):
        wb["Fit_Parameters"].row_dimensions[i].height = 30
    # Structured extra sheet keeps every optimizer trial readily inspectable.
    add_sheet(
        wb,
        "Optimization_Trials",
        [
            "Start",
            "Success",
            "Initial",
            "Parameters",
            "Objective",
            "Evaluations",
            "Message",
        ],
        [
            [
                t["index"],
                t["success"],
                t["initial"],
                t.get("parameters"),
                t.get("objective"),
                t.get("nfev"),
                t["message"],
            ]
            for t in result.trials
        ],
    )
    wb.save(path)

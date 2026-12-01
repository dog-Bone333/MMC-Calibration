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


# 五、binout 已导出历史曲线的塑性应变加权计算（不直接读取 binout）


def _history_table(ws):
    rows = list(ws.values)
    if not rows or not rows[0]:
        raise InputError(f"{ws.title}: empty table")
    headers = list(rows[0])
    if any(v is None for v in headers) or len(set(headers)) != len(headers):
        raise InputError(f"{ws.title}: missing or duplicate headers")
    return pd.DataFrame(
        [r for r in rows[1:] if any(v is not None for v in r)], columns=headers
    )


def read_history_input(path):
    """读取 Excel/CSV 材料点历史，原表单独保留，不改写输入文件。"""
    path = Path(path)
    if path.suffix.lower() == ".csv":
        raw = pd.read_csv(path, encoding="utf-8-sig")
        settings = pd.DataFrame()
    elif path.suffix.lower() == ".xlsx":
        wb = load_workbook(path, data_only=False)
        if "History_Data" not in wb:
            raise InputError("Excel requires a History_Data sheet")
        for name in ["History_Data", "Case_Settings"]:
            if name in wb and any(c.data_type == "f" for row in wb[name] for c in row):
                raise InputError("History input formulas must be replaced with values")
        raw = _history_table(wb["History_Data"])
        settings = (
            _history_table(wb["Case_Settings"])
            if "Case_Settings" in wb
            else pd.DataFrame()
        )
    else:
        raise InputError(
            "History input must be an exported .xlsx or UTF-8 .csv, not raw binout"
        )
    return (
        raw,
        settings,
        {
            "input_path": str(path.resolve()),
            "input_sha256": hashlib.sha256(path.read_bytes()).hexdigest(),
            "source": "Excel/CSV point histories; original solver files are handled by an optional adapter",
        },
    )


def write_history_template(path):
    """模板是合成格式示例，不包含真实试验观测或已确认失效。"""
    path = Path(path)
    if path.exists():
        raise InputError("History template exists; choose a new filename")
    wb = Workbook()
    wb.remove(wb.active)
    add_sheet(
        wb,
        "History_Data",
        ["Case", "Time", "Eta", "EPS", "Lode"],
        [
            ["FORMAT_DEMO", 0.0, 0.1, 0.0, 0.0],
            ["FORMAT_DEMO", 1.0, 0.2, 0.1, 0.1],
            ["FORMAT_DEMO", 3.0, 0.4, 0.4, 0.3],
        ],
    )
    add_sheet(
        wb,
        "Case_Settings",
        ["Case", "End_Time", "Fracture_Time", "Fracture_Confirmed"],
        [
            ["FORMAT_DEMO", None, None, False],
        ],
    )
    notes = [
        [
            "Data",
            "FORMAT DEMONSTRATION ONLY. Replace rows with your exported histories. One Case must identify one material point and one stored layer.",
        ],
        [
            "Required",
            "Common time: Case,Time,Eta,EPS. Case defaults to Case_1 when omitted. Optional Lode,Alive,Valid,Sigma_eq,Element_ID,Layer. Keep Eta and EPS from the same point/layer.",
        ],
        [
            "Independent time",
            "Alternatively use Time_Eta,Eta,Time_EPS,EPS; optional Time_Lode,Lode. Unequal grids require --align-time linear. No extrapolation; raw samples remain in output.",
        ],
        [
            "Units",
            "Eta, Lode and EPS are dimensionless. All time columns and settings must use the same time unit. EPS must be cumulative equivalent plastic strain, not total strain.",
        ],
        [
            "Window",
            "End_Time includes the last sample <= cutoff. Fracture_Time and the first Alive=1 to 0 transition exclude the deletion state. Full history is retained separately.",
        ],
        [
            "Failure",
            "Fracture_Confirmed=TRUE asserts that the chosen endpoint is the final observed valid state before failure. Without that assertion or Alive deletion evidence, EPS_end is an observation, not fracture strain.",
        ],
        [
            "Average",
            "sum(0.5*(Eta_i+Eta_i+1)*(EPS_i+1-EPS_i))/sum(EPS_i+1-EPS_i). Lode uses the same rule. This is not a time average.",
        ],
        [
            "Quality",
            "Times must increase strictly. EPS decreases are rejected, not clipped. Undefined state on an interval with positive EPS growth makes the full-window average unavailable. No smoothing or jump-based point removal.",
        ],
        [
            "Initial EPS",
            "If first EPS>0, the result is an observed-window average only, not a complete loading-history mean. Such rows are not placed in Fracture_Data.",
        ],
        [
            "Lode",
            "Optional; leave blank if unavailable. No conversion from average eta is silently made. Mode A candidates require valid Lode coverage.",
        ],
        [
            "Fracture_Data",
            "Contains only complete, valid, user-confirmed or deletion-observed candidates with Lode. EPS is explicitly a pre-failure proxy; review it and existing A,n before fitting. History command never starts an MMC fit.",
        ],
        [
            "Commands",
            "python mmc_run.py history --input MMC_History_Input.xlsx; use --end-time for a common cutoff or --fracture-confirmed only when evidence supports every case.",
        ],
    ]
    ws = add_sheet(wb, "README", ["Topic", "Instructions"], notes)
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 110
    for i in range(2, len(notes) + 2):
        ws.row_dimensions[i].height = 55
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def _history_flag(value):
    if isinstance(value, (bool, np.bool_)):
        return bool(value)
    if isinstance(value, (int, float, np.integer, np.floating)) and value in (0, 1):
        return bool(value)
    return strict_bool(value)


def _numeric_history(frame, column):
    try:
        return pd.to_numeric(frame[column], errors="raise").to_numpy(dtype=float)
    except (TypeError, ValueError) as exc:
        raise InputError(f"Numeric history column required: {column}") from exc


def align_history(frame, mode="strict"):
    """不同时间轴只在明确选择 linear 时插值，保留所有原始时间节点的并集。"""
    frame = frame.copy(deep=True)
    if mode not in ("strict", "linear"):
        raise InputError("Alignment must be strict or linear")
    for column in ["Element_ID", "Layer"]:
        if column in frame and (
            frame[column].isna().any() or frame[column].nunique() != 1
        ):
            raise InputError(
                f"Mixed or missing {column}: use a separate Case for each material point/layer"
            )
    if "Time" in frame:
        if any(c.startswith("Time_") for c in frame.columns):
            raise InputError("Use common Time or independent time columns, not both")
        return frame, []
    if not {"Time_Eta", "Eta", "Time_EPS", "EPS"}.issubset(frame):
        raise InputError("Provide Time,Eta,EPS or Time_Eta,Eta,Time_EPS,EPS")
    if any(c in frame for c in ["Alive", "Valid", "Sigma_eq"]):
        raise InputError(
            "Alive/Valid/Sigma_eq need a common Time grid; their separate time base is ambiguous"
        )
    curves = {}
    for value in ["Eta", "EPS", "Lode"]:
        if value == "Lode" and (value not in frame or frame[value].isna().all()):
            continue
        time_column = "Time_" + value
        if time_column not in frame:
            raise InputError(f"Missing {time_column}; no implicit Lode time base")
        padded = frame[[time_column, value]]
        padded = padded[~padded.isna().all(axis=1)]
        times = _numeric_history(padded, time_column)
        values = _numeric_history(padded, value)
        if (
            len(times) < 2
            or not np.isfinite(times).all()
            or np.any(np.diff(times) <= 0)
        ):
            raise InputError(f"{time_column} must be finite and strictly increasing")
        if value == "EPS" and (
            not np.isfinite(values).all()
            or np.any(values < 0)
            or np.any(np.diff(values) < 0)
        ):
            raise InputError(
                "EPS must be finite, nonnegative and nondecreasing on its original time grid"
            )
        curves[value] = (times, values)
    reference = curves["EPS"][0]
    equal = all(np.array_equal(times, reference) for times, _ in curves.values())
    if not equal and mode != "linear":
        raise InputError(
            "Independent time grids differ; explicitly choose --align-time linear"
        )
    start = max(t[0] for t, _ in curves.values())
    end = min(t[-1] for t, _ in curves.values())
    if end <= start:
        raise InputError("Time histories have no common interval")
    grid = np.unique(
        np.concatenate([t[(t >= start) & (t <= end)] for t, _ in curves.values()])
    )
    aligned = pd.DataFrame({"Time": grid})
    for value, (times, values) in curves.items():
        aligned[value] = np.interp(grid, times, values)
    for column in ["Case", "Element_ID", "Layer"]:
        if column in frame:
            aligned[column] = frame[column].iloc[0]
    warnings = [] if equal else ["EXPLICIT_LINEAR_TIME_ALIGNMENT"]
    if any(t[0] < start or t[-1] > end for t, _ in curves.values()):
        warnings.append("LIMITED_TO_COMMON_TIME_RANGE")
    return aligned, warnings


def average_history(
    frame, *, end_time=None, fracture_time=None, fracture_confirmed=False
):
    """计算单材料点历史；无效塑性增长区间不跨接、不自动插值修补。"""
    required = {"Time", "Eta", "EPS"}
    if not required.issubset(frame):
        raise InputError("Missing Time, Eta or EPS")
    history = frame.copy(deep=True).reset_index(drop=True)
    t = _numeric_history(history, "Time")
    eta = _numeric_history(history, "Eta")
    eps = _numeric_history(history, "EPS")
    if len(t) < 2 or not np.isfinite(t).all() or np.any(np.diff(t) <= 0):
        raise InputError(
            "Time must be finite and strictly increasing; duplicates are not merged"
        )
    for value in [end_time, fracture_time]:
        if value is not None and not np.isfinite(value):
            raise InputError("Cutoff times must be finite")
    lode = (
        _numeric_history(history, "Lode")
        if "Lode" in history
        else np.full(len(t), np.nan)
    )
    history["Time"], history["Eta"], history["EPS"], history["Lode"] = t, eta, eps, lode
    valid = (
        np.array([_history_flag(v) for v in history.Valid])
        if "Valid" in history
        else np.ones(len(t), dtype=bool)
    )
    alive = (
        np.array([_history_flag(v) for v in history.Alive])
        if "Alive" in history
        else np.ones(len(t), dtype=bool)
    )
    warnings = []
    if not alive[0]:
        raise InputError(
            "The first recorded point is already deleted; failure history is incomplete"
        )
    deleted = np.flatnonzero(alive[:-1] & ~alive[1:]) + 1
    deletion_time = float(t[deleted[0]]) if len(deleted) else None
    if np.any(~alive[:-1] & alive[1:]):
        warnings.append("ALIVE_REVIVAL_IN_FULL_HISTORY")
    events = [v for v in (deletion_time, fracture_time) if v is not None]
    event = min(events) if events else None
    if (
        deletion_time is not None
        and fracture_time is not None
        and deletion_time != fracture_time
    ):
        warnings.append("DELETION_AND_GIVEN_FRACTURE_TIME_DIFFER")
    selected = np.ones(len(t), dtype=bool)
    if end_time is not None:
        selected &= t <= end_time
    if event is not None:
        if event > t[-1]:
            warnings.append("FRACTURE_EVENT_BEYOND_RECORDED_HISTORY")
        selected &= t < event
    indices = np.flatnonzero(selected)
    if len(indices) < 2:
        raise InputError(
            "Fewer than two recorded states inside the selected pre-event window"
        )
    last = int(indices[-1])
    e = eps[indices]
    if not np.isfinite(e).all() or np.any(e < 0) or np.any(np.diff(e) < 0):
        raise InputError(
            "Selected EPS must be finite, nonnegative and nondecreasing; no increments are clipped"
        )
    de = np.diff(e)
    total = float(e[-1] - e[0])
    positive = de > 0
    state_valid = valid & alive
    if "Sigma_eq" in history:
        q = _numeric_history(history, "Sigma_eq")
        state_valid &= np.isfinite(q) & (q > 0)
    eta_valid = state_valid & np.isfinite(eta)
    lode_valid = state_valid & np.isfinite(lode) & (np.abs(lode) <= 1)
    eta_ok = eta_valid[indices[:-1]] & eta_valid[indices[1:]]
    lode_ok = lode_valid[indices[:-1]] & lode_valid[indices[1:]]
    eta_terms = np.full(len(de), np.nan)
    lode_terms = np.full(len(de), np.nan)
    eta_terms[~positive] = 0.0
    lode_terms[~positive] = 0.0
    good_eta = positive & eta_ok
    good_lode = positive & lode_ok
    eta_terms[good_eta] = (
        (eta[indices[:-1]][good_eta] + eta[indices[1:]][good_eta]) * 0.5 * de[good_eta]
    )
    lode_terms[good_lode] = (
        (lode[indices[:-1]][good_lode] + lode[indices[1:]][good_lode])
        * 0.5
        * de[good_lode]
    )
    eta_complete = total > 0 and bool(np.all(eta_ok[positive]))
    lode_complete = total > 0 and bool(np.all(lode_ok[positive]))
    eta_average = float(np.sum(eta_terms) / total) if eta_complete else None
    lode_average = float(np.sum(lode_terms) / total) if lode_complete else None
    if total <= 0:
        warnings.append("NO_PLASTIC_STRAIN_INCREMENT")
    elif not eta_complete:
        warnings.append("UNDEFINED_ETA_DURING_PLASTIC_INCREMENT")
    if not np.isfinite(lode).any():
        warnings.append("LODE_HISTORY_NOT_PROVIDED")
    elif not lode_complete:
        warnings.append("INCOMPLETE_LODE_COVERAGE")
    if e[0] > 0:
        warnings.append("NONZERO_INITIAL_EPS_OBSERVED_WINDOW_ONLY")
    jumps = (
        np.isfinite(eta[indices[:-1]])
        & np.isfinite(eta[indices[1:]])
        & (np.abs(np.diff(eta[indices])) > 0.5)
    )
    if jumps.any():
        warnings.append("ETA_JUMP_RETAINED_REVIEW_RAW_HISTORY")
    history["In_Window"] = selected
    history["Eta_State_Valid"] = eta_valid
    history["Lode_State_Valid"] = lode_valid
    interval = pd.DataFrame(
        {
            "Time_Start": t[indices[:-1]],
            "Time_End": t[indices[1:]],
            "EPS_Increment": de,
            "Eta_Trapezoid_Term": eta_terms,
            "Lode_Trapezoid_Term": lode_terms,
            "Eta_Endpoints_Valid": eta_ok,
            "Lode_Endpoints_Valid": lode_ok,
            "Eta_Jump_Over_0_5": jumps,
        }
    )
    evidence = bool(fracture_confirmed or deletion_time is not None)
    proxy = evidence and bool(state_valid[last])
    if end_time is not None and end_time > t[-1]:
        warnings.append("REQUESTED_CUTOFF_BEYOND_RECORDED_HISTORY")
        proxy = False
    if event is not None:
        pre_event = np.flatnonzero(t < event)
        proxy &= last == int(pre_event[-1]) and event <= t[-1]
    if evidence and not proxy:
        warnings.append("SELECTED_ENDPOINT_NOT_CONFIRMED_PREFAILURE_STATE")
    ready = bool(proxy and e[0] == 0 and eta_complete and lode_complete and e[-1] > 0)
    if (
        "ALIVE_REVIVAL_IN_FULL_HISTORY" in warnings
        or "DELETION_AND_GIVEN_FRACTURE_TIME_DIFFER" in warnings
    ):
        ready = False
    summary = {
        "Eta_avg": eta_average,
        "Lode_avg": lode_average,
        "EPS_Start": float(e[0]),
        "EPS_End": float(e[-1]),
        "Plastic_Increment_Total": total,
        "Window_Start": float(t[indices[0]]),
        "Window_End": float(t[last]),
        "First_Deletion_Time": deletion_time,
        "Fracture_Time_Input": fracture_time,
        "Eta_Plastic_Coverage": float(de[good_eta].sum() / total) if total > 0 else 0.0,
        "Lode_Plastic_Coverage": (
            float(de[good_lode].sum() / total) if total > 0 else 0.0
        ),
        "Fracture_Strain_Proxy": float(e[-1]) if proxy else None,
        "EPS_Label": "PREFAILURE_EPS_PROXY" if proxy else "OBSERVED_END_EPS",
        "MMC_Mode_A_Candidate": ready,
        "Status": "CALCULATED" if eta_complete else "INCOMPLETE_AVERAGE",
        "Warnings": "; ".join(warnings),
    }
    return summary, history, interval


def calculate_histories(
    raw, settings=None, *, alignment="strict", end_time=None, fracture_confirmed=False
):
    """逐工况处理；失败工况仍保留原表并在汇总中记录，不编造数据。"""
    frame = raw.copy(deep=True)
    if "Case" not in frame:
        frame.insert(0, "Case", "Case_1")
    if frame.empty or frame.Case.isna().any():
        raise InputError("History cases must be nonempty")
    frame["Case"] = frame.Case.astype(str).str.strip()
    if frame.Case.eq("").any():
        raise InputError("Blank case name")
    configurations = {}
    if settings is not None and not settings.empty:
        allowed = {"Case", "End_Time", "Fracture_Time", "Fracture_Confirmed"}
        if "Case" not in settings or set(settings) - allowed:
            raise InputError(
                "Case_Settings requires Case and only End_Time,Fracture_Time,Fracture_Confirmed"
            )
        for row in settings.to_dict("records"):
            case = str(row["Case"]).strip()
            if case in configurations or case not in set(frame.Case):
                raise InputError("Duplicate or unknown Case_Settings case: " + case)
            configurations[case] = row
    summaries, histories, intervals, candidates = [], [], [], []
    for case, group in frame.groupby("Case", sort=False):
        try:
            config = configurations.get(case, {})

            def setting(name, fallback):
                value = config.get(name)
                return fallback if value is None or pd.isna(value) else value

            cutoff = setting("End_Time", end_time)
            failure = setting("Fracture_Time", None)
            confirmed = _history_flag(setting("Fracture_Confirmed", fracture_confirmed))
            aligned, notes = align_history(group, alignment)
            summary, history, interval = average_history(
                aligned,
                end_time=float(cutoff) if cutoff is not None else None,
                fracture_time=float(failure) if failure is not None else None,
                fracture_confirmed=confirmed,
            )
            summary = {"Case": case, **summary}
            if notes:
                summary["Warnings"] = "; ".join(notes + [summary["Warnings"]]).strip(
                    "; "
                )
                # A truncated intersection may omit the true pre-failure endpoint.
                if "LIMITED_TO_COMMON_TIME_RANGE" in notes:
                    summary["MMC_Mode_A_Candidate"] = False
                    summary["Fracture_Strain_Proxy"] = None
                    summary["EPS_Label"] = "OBSERVED_END_EPS"
            history["Case"] = case
            interval.insert(0, "Case", case)
            summaries.append(summary)
            histories.append(history)
            intervals.append(interval)
            if summary["MMC_Mode_A_Candidate"]:
                candidates.append(
                    [
                        case,
                        summary["Eta_avg"],
                        summary["Lode_avg"],
                        summary["Fracture_Strain_Proxy"],
                        1.0,
                        True,
                    ]
                )
        except (InputError, ValueError, TypeError) as exc:
            summaries.append(
                {
                    "Case": case,
                    "Status": "INVALID_INPUT",
                    "Warnings": str(exc),
                    "MMC_Mode_A_Candidate": False,
                }
            )
    return {
        "summary": pd.DataFrame(summaries),
        "history": (
            pd.concat(histories, ignore_index=True)
            if histories
            else pd.DataFrame(columns=["Case", "Time", "Eta", "EPS", "In_Window"])
        ),
        "intervals": (
            pd.concat(intervals, ignore_index=True)
            if intervals
            else pd.DataFrame(
                columns=["Case", "Time_Start", "Time_End", "EPS_Increment"]
            )
        ),
        "candidates": pd.DataFrame(
            candidates,
            columns=[
                "Case",
                "Eta_avg",
                "Lode_avg",
                "Fracture_Strain",
                "Weight",
                "Enabled",
            ],
        ),
        "raw": raw.copy(deep=True),
        "settings": (
            settings.copy(deep=True)
            if settings is not None and not settings.empty
            else pd.DataFrame(
                columns=["Case", "End_Time", "Fracture_Time", "Fracture_Confirmed"]
            )
        ),
    }


# 六、有限元结果读取器共用的应力不变量与日志证据

import re

NUMBER = r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[EeDd][+-]?\d+)?"
EVENT = re.compile(
    rf"\b(shell|solid)\s+element\s+(\d+)\s+(?:failed|deleted)\s+at\s+time\s+({NUMBER})\b",
    re.IGNORECASE,
)


def file_hash(path):
    digest = hashlib.sha256()
    with Path(path).open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            digest.update(block)
    return digest.hexdigest()


def json_write(path, value):
    Path(path).write_text(
        json.dumps(value, indent=2, ensure_ascii=False, allow_nan=False) + "\n",
        encoding="utf-8",
    )


def d3hsp_events(path):
    """仅接受明确包含实体类型、ID、事件和时间的行；保留行号和原文。"""
    events, unmatched = [], []
    with Path(path).open(encoding="utf-8", errors="replace") as stream:
        for line_number, line in enumerate(stream, 1):
            match = EVENT.search(line)
            if match:
                kind, eid, time = match.groups()
                value = float(time.replace("D", "E").replace("d", "e"))
                if not np.isfinite(value) or value < 0:
                    raise InputError(f"Invalid d3hsp event time at line {line_number}")
                events.append(
                    dict(
                        Element_Type=kind.lower(),
                        Element_ID=int(eid),
                        Time=value,
                        Line=line_number,
                        Text=line.rstrip(),
                    )
                )
            elif re.search(
                r"\b(?:shell|solid)\s+element\b.*\b(?:failed|deleted)\b", line, re.I
            ):
                unmatched.append(dict(Line=line_number, Text=line.rstrip()))
    return {
        "events": events,
        "unparsed_event_lines": unmatched,
        "absence_means": "No matching log evidence; not proof of survival",
        "path": str(Path(path).resolve()),
        "sha256": file_hash(path),
    }


def stress_invariants(stresses):
    """顺序 xx,yy,zz,xy,yz,xz；拉应力为正。归一化 Lode：1-2 acos(xi)/pi。"""
    s = np.asarray(stresses, dtype=float)
    if s.ndim != 2 or s.shape[1] != 6:
        raise InputError("Six same-point stress components are required")
    tensors = np.zeros((len(s), 3, 3))
    tensors[:, 0, 0], tensors[:, 1, 1], tensors[:, 2, 2] = s[:, 0], s[:, 1], s[:, 2]
    for i, j, k in [(0, 1, 3), (1, 2, 4), (0, 2, 5)]:
        tensors[:, i, j] = tensors[:, j, i] = s[:, k]
    finite = np.isfinite(s).all(axis=1)
    principal = np.full((len(s), 3), np.nan)
    # Scaling avoids avoidable overflow in determinant and eigenvalue calculations.
    scale = np.max(np.abs(s), axis=1)
    good = finite & (scale > 0)
    normalized = tensors[good] / scale[good, None, None]
    mean = np.trace(normalized, axis1=1, axis2=2) / 3
    dev = normalized - mean[:, None, None] * np.eye(3)
    q = np.sqrt(1.5 * np.sum(dev * dev, axis=(1, 2)))
    eta, lode, equivalent = [np.full(len(s), np.nan) for _ in range(3)]
    equivalent[finite & (scale == 0)] = 0
    principal[finite & (scale == 0)] = 0
    principal[good] = np.linalg.eigvalsh(normalized)[:, ::-1] * scale[good, None]
    equivalent[good] = q * scale[good]
    active = q > 0
    rows = np.flatnonzero(good)[active]
    eta[rows] = mean[active] / q[active]
    xi = 13.5 * np.linalg.det(dev[active]) / q[active] ** 3
    lode[rows] = 1 - 2 * np.arccos(np.clip(xi, -1, 1)) / np.pi
    return pd.DataFrame(
        dict(
            Eta=eta,
            Lode=lode,
            Sigma_eq=equivalent,
            Principal_1=principal[:, 0],
            Principal_2=principal[:, 1],
            Principal_3=principal[:, 2],
        )
    )

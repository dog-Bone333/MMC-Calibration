"""Conservative contiguous plastic-loading selection; raw rows are preserved.

Stress decrease is a stop/review condition, not a diagnosis of damage. No
smoothing, stress-jump filtering, or searching later segments for a better fit.
"""

from pathlib import Path
import numpy as np
import pandas as pd
from openpyxl import load_workbook

from mmc_data import InputError, strict_bool, add_sheet, file_hash, json_write


def select_loading(
    frame, lower, upper, stress_relative_tolerance=1e-6, minimum_points=8
):
    if (
        not np.isfinite([lower, upper, stress_relative_tolerance]).all()
        or not 0 < lower < upper
    ):
        raise InputError("Automatic selection requires 0 < Plastic_Min < Plastic_Max")
    if not 0 <= stress_relative_tolerance < 1:
        raise InputError("Invalid relative stress tolerance")
    required = {"Time", "EPS", "Sigma_eq", "Alive", "In_Declared_Window"}
    if not required.issubset(frame):
        raise InputError(
            "Automatic selection requires sampled Alive and declared-window evidence"
        )
    t, x, y = [
        pd.to_numeric(frame[k], errors="coerce").to_numpy(float)
        for k in ["Time", "EPS", "Sigma_eq"]
    ]
    if not np.isfinite(t).all() or np.any(np.diff(t) <= 0):
        raise InputError("Time must increase strictly; no sorting")
    alive = np.array([strict_bool(v) for v in frame.Alive.tolist()])
    window = np.array([strict_bool(v) for v in frame.In_Declared_Window.tolist()])
    selected = np.zeros(len(frame), dtype=bool)
    reasons = np.full(len(frame), "AFTER_STOP", dtype=object)
    stop_reason, stop_row = "END_OF_HISTORY", None
    peak = 0.0
    plastic_started = False
    for i in range(len(frame)):
        reason = None
        if not alive[i]:
            reason = "FIRST_DELETED_STATE"
        elif not window[i]:
            reason = "END_OF_DECLARED_WINDOW"
        elif not np.isfinite([x[i], y[i]]).all() or x[i] < 0 or y[i] < 0:
            reason = "INVALID_PAIR"
        elif i and x[i] < x[i - 1]:
            reason = "EPS_ROLLBACK"
        elif plastic_started and y[i] < peak * (1 - stress_relative_tolerance):
            reason = "STRESS_DECREASE_REQUIRES_REVIEW"
        elif x[i] > upper:
            reason = "REQUESTED_PLASTIC_MAX_REACHED"
        elif plastic_started and i and x[i] <= x[i - 1]:
            reason = "PLASTIC_STRAIN_PLATEAU_REQUIRES_REVIEW"
        elif x[i] >= lower and y[i] <= 0:
            reason = "NONPOSITIVE_STRESS_IN_PLASTIC_RANGE"
        if reason:
            reasons[i] = "STOP:" + reason
            stop_reason, stop_row = reason, i
            break
        plastic_started |= x[i] > 0
        peak = max(peak, y[i])
        if lower <= x[i] <= upper:
            selected[i] = True
            reasons[i] = "SELECTED_CONTIGUOUS_PLASTIC_LOADING"
        else:
            reasons[i] = "BEFORE_REQUESTED_PLASTIC_MIN"
    indices = np.flatnonzero(selected)
    enough = len(indices) >= minimum_points
    audit = dict(
        status=(
            "LOADING_CANDIDATE_DAMAGE_UNVERIFIED"
            if enough
            else "INSUFFICIENT_CONTIGUOUS_DATA"
        ),
        selected_count=int(len(indices)),
        original_count=len(frame),
        requested_plastic_interval=[lower, upper],
        actual_plastic_interval=(
            [float(x[indices[0]]), float(x[indices[-1]])] if len(indices) else None
        ),
        selected_time_interval=(
            [float(t[indices[0]]), float(t[indices[-1]])] if len(indices) else None
        ),
        first_selected_source_row=int(indices[0]) if len(indices) else None,
        last_selected_source_row=int(indices[-1]) if len(indices) else None,
        stop_reason=stop_reason,
        stop_source_row=stop_row,
        stress_relative_tolerance=stress_relative_tolerance,
        stress_reference="Maximum prior equivalent stress; no smoothing or positive-jump filtering",
        minimum_points=minimum_points,
        numerical_window_accepted=bool(enough),
        damage_state="UNKNOWN_NO_DAMAGE_CHANNEL_USED",
        physical_undamaged_state_verified=False,
        original_rows_deleted=False,
        later_segments_searched=False,
    )
    return selected, reasons, audit


def prepare_auto_input(source, directory):
    source, directory = Path(source), Path(directory)
    if directory.exists() and any(directory.iterdir()):
        raise InputError("Auto-selection directory must be new or empty")
    before = file_hash(source)
    wb = load_workbook(source, data_only=False)
    if any(c.data_type == "f" for ws in wb for row in ws for c in row):
        raise InputError("Use numeric workbook values, not formulas")
    for name in ["Stress_Strain", "Settings", "Source_History"]:
        if name not in wb:
            raise InputError("Missing " + name + "; use the extracted-history input")
    settings = dict(list(wb["Settings"].values)[1:])
    if (
        settings["Input_Mode"] != "true_plastic"
        or settings["Strain_Unit"] != "fraction"
    ):
        raise InputError(
            "This selector handles extracted true_plastic data in fractional strain only"
        )
    rows = list(wb["Source_History"].values)
    frame = pd.DataFrame(rows[1:], columns=rows[0])
    for name in ["Case", "Element_ID", "Layer"]:
        if name not in frame or frame[name].isna().any() or frame[name].nunique() != 1:
            raise InputError("Expected one case, element and stored layer")
    raw_rows = list(wb["Stress_Strain"].values)
    raw = pd.DataFrame(raw_rows[1:], columns=raw_rows[0])
    np.testing.assert_allclose(
        raw.Strain.to_numpy(float),
        frame.EPS.to_numpy(float),
        rtol=1e-14,
        atol=1e-16,
        equal_nan=True,
    )
    np.testing.assert_allclose(
        raw.Stress.to_numpy(float),
        frame.Sigma_eq.to_numpy(float),
        rtol=1e-14,
        atol=1e-16,
        equal_nan=True,
    )
    weights = pd.to_numeric(raw.Weight, errors="coerce").to_numpy(float)
    if not np.isfinite(weights).all() or np.any(weights < 0):
        raise InputError("Weights must be finite and nonnegative")
    selected, reasons, audit = select_loading(
        frame, float(settings["Plastic_Min"]), float(settings["Plastic_Max"])
    )
    audit.update(
        source=str(source.resolve()),
        source_sha256=before,
        mode="AUTO_REPLACES_ENABLED_IN_NEW_COPY_ONLY",
    )
    directory.mkdir(parents=True, exist_ok=True)
    if not audit["numerical_window_accepted"]:
        json_write(directory / "Auto_Selection_Audit.json", audit)
        raise InputError(
            f"Only {audit['selected_count']} consecutive points; stopped at {audit['stop_reason']}"
        )
    if np.any(weights[selected] <= 0):
        raise InputError(
            "Zero-weight rows interrupt the automatic interval; use manual mode"
        )
    mmc_min, mmc_max = float(settings["MMC_Min"]), float(settings["MMC_Max"])
    if not 0 < mmc_min < mmc_max:
        raise InputError("Require 0 < MMC_Min < MMC_Max")
    subset = selected & (frame.EPS >= mmc_min) & (frame.EPS <= mmc_max)
    if subset.sum() < 3:
        raise InputError("Too few selected points inside requested MMC A/n interval")
    actual_mmc = [
        float(frame.loc[subset, "EPS"].min()),
        float(frame.loc[subset, "EPS"].max()),
    ]
    audit.update(
        requested_mmc_interval=[mmc_min, mmc_max], actual_mmc_interval=actual_mmc
    )
    changes = dict(
        zip(["Plastic_Min", "Plastic_Max"], audit["actual_plastic_interval"])
    )
    changes.update(dict(zip(["MMC_Min", "MMC_Max"], actual_mmc)))
    enabled_col = raw_rows[0].index("Enabled") + 1
    for i, flag in enumerate(selected, 2):
        wb["Stress_Strain"].cell(i, enabled_col).value = bool(flag)
    for row in wb["Settings"].iter_rows(min_row=2):
        if row[0].value in changes:
            row[1].value = changes[row[0].value]
    ws = wb["Source_History"]
    first_col = ws.max_column + 1
    ws.cell(1, first_col).value = "Auto_Selected"
    ws.cell(1, first_col + 1).value = "Auto_Reason"
    for i, (flag, reason) in enumerate(zip(selected, reasons), 2):
        ws.cell(i, first_col).value = bool(flag)
        ws.cell(i, first_col + 1).value = reason
    add_sheet(wb, "Auto_Selection", ["Property", "Value"], list(audit.items()))
    destination = directory / "Flachzug_Hardening_Auto.xlsx"
    wb.save(destination)
    assert file_hash(source) == before
    audit["output_sha256"] = file_hash(destination)
    json_write(directory / "Auto_Selection_Audit.json", audit)
    (directory / "Auto_Selection_Report.txt").write_text(
        "自动选取连续塑性加载段；不是未损伤状态的验证。\n"
        f"原始 {len(frame)} 行，启用 {int(selected.sum())} 行。\n"
        f"设定区间：{audit['requested_plastic_interval']}；实际数据点：{audit['actual_plastic_interval']}。\n"
        f"截止原因：{audit['stop_reason']}。\n"
        "原始文件未修改，未平滑，未删除有效突变，未越过异常继续拼接。\n"
        "应力下降可能来自卸载、损伤、应变率或温度变化；未根据应力下降判定具体原因。\n"
        "仅有 Alive 不能证明未损伤；工程应用前仍需检查损伤变量及材料模型。\n",
        encoding="utf-8",
    )
    return destination, audit

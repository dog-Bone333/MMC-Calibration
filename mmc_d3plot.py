"""从 d3plot 按手动指定的壳单元 ID、存储层提取完整历史。

python mmc_d3plot.py template
python mmc_d3plot.py inspect --d3plot "D:/case/d3plot"
python mmc_d3plot.py extract --input MMC_D3plot_Points.xlsx --calculate

不读取 binout，不需要 Branch；不自动选择位置，不拟合 MMC，不运行 LS-DYNA。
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

from mmc_data import (
    InputError,
    add_sheet,
    file_hash,
    json_write,
    d3hsp_events,
    stress_invariants,
)

VERSION = "manual-d3plot-reader-1.0"
COLUMNS = ["Case", "D3plot", "D3hsp", "Element_ID", "Layer", "Window", "End_Time"]
SOURCE = "https://open-lasso-python.github.io/lasso-python/dyna/ArrayType/"


def open_plot(path):
    try:
        from lasso.dyna import D3plot, ArrayType
    except ImportError as exc:
        raise InputError(
            "d3plot reading requires lasso-python in the current environment. No installation or download was attempted."
        ) from exc
    path = Path(path).resolve()
    if not path.is_file():
        raise InputError(
            f"Missing d3plot base file: {path}; select d3plot, not a wildcard"
        )
    # ArrayType.global_timesteps is 'timesteps' in older lasso versions.
    names = [
        ArrayType.global_timesteps,
        ArrayType.element_shell_stress,
        ArrayType.element_shell_effective_plastic_strain,
        ArrayType.element_shell_is_alive,
    ]
    plot = D3plot(str(path), state_array_filter=names, buffered_reading=True)
    if not hasattr(D3plot, "_find_dyna_result_files"):
        raise InputError(
            "Cannot enumerate the exact d3plot family with this lasso version"
        )
    files = [str(path), *D3plot._find_dyna_result_files(str(path))]
    return plot, sorted({str(Path(p).resolve()) for p in files})


def integer(value, name):
    if isinstance(value, bool):
        raise InputError(f"{name} must be a positive integer")
    try:
        v = float(value)
    except (TypeError, ValueError) as exc:
        raise InputError(f"{name} is required") from exc
    if not np.isfinite(v) or v <= 0 or v != int(v):
        raise InputError(f"{name} must be a positive integer")
    return int(v)


def normalize_arrays(arrays):
    """ID 映射由实际数组与材料类型验证；不按单元 ID 直接当数组下标。"""
    time_keys = [k for k in ("timesteps", "global_timesteps") if k in arrays]
    if not time_keys:
        raise InputError("No timestep array")
    t = np.asarray(arrays[time_keys[0]], dtype=float)
    if len(time_keys) == 2 and not np.array_equal(t, arrays[time_keys[1]]):
        raise InputError("Conflicting timestep arrays")
    if t.ndim != 1 or len(t) < 2 or not np.isfinite(t).all() or np.any(np.diff(t) <= 0):
        raise InputError(
            "Timesteps must be finite and strictly increasing; no sorting/restart merging"
        )
    required = [
        "element_shell_ids",
        "element_shell_stress",
        "element_shell_effective_plastic_strain",
        "element_shell_is_alive",
    ]
    missing = [k for k in required if k not in arrays]
    if missing:
        raise InputError("Required d3plot arrays missing: " + ", ".join(missing))
    ids = np.asarray(arrays["element_shell_ids"])
    if (
        ids.ndim != 1
        or not len(ids)
        or not np.isfinite(ids).all()
        or np.any(ids <= 0)
        or np.any(ids != np.floor(ids))
        or len(np.unique(ids)) != len(ids)
    ):
        raise InputError("Shell IDs must be unique positive integers")
    stress = np.asarray(arrays["element_shell_stress"])
    eps = np.asarray(arrays["element_shell_effective_plastic_strain"])
    alive = np.asarray(arrays["element_shell_is_alive"])
    if (
        stress.ndim != 4
        or stress.shape[0] != len(t)
        or stress.shape[-1] != 6
        or stress.shape[2] < 1
    ):
        raise InputError("Expected shell stress shape (time, shell, stored_layer, 6)")
    if eps.shape != stress.shape[:-1]:
        raise InputError("Stress/EPS shell and stored-layer axes disagree")
    nonrigid = None
    if "element_shell_part_indexes" in arrays and "part_material_type" in arrays:
        parts = np.asarray(arrays["element_shell_part_indexes"])
        types = np.asarray(arrays["part_material_type"])
        if (
            parts.shape != ids.shape
            or types.ndim != 1
            or not np.isfinite(parts).all()
            or np.any(parts != np.floor(parts))
            or np.any(parts < 0)
            or np.any(parts >= len(types))
        ):
            raise InputError("Invalid shell-to-material mapping")
        nonrigid = types[parts.astype(int)] != 20
    count = stress.shape[1]
    if count == len(ids):
        state_ids = ids
        mapping = "full_shell_ids"
    elif nonrigid is not None and count == int(nonrigid.sum()):
        state_ids = ids[nonrigid]
        mapping = "verified_nonrigid_shell_ids"
    else:
        raise InputError(
            "Stress shell axis cannot be mapped to geometry IDs; no positional guessing"
        )
    if alive.shape == (len(t), len(ids)):
        alive_ids = ids
    elif alive.shape == (len(t), len(state_ids)):
        alive_ids = state_ids
    else:
        raise InputError("Alive axis cannot be mapped to shell IDs")
    if not np.isfinite(alive).all() or np.any(alive < 0):
        raise InputError(
            "Invalid alive data; zero means deleted, positive values mean alive"
        )
    return dict(
        time=t,
        ids=ids,
        state_ids=state_ids,
        alive_ids=alive_ids,
        stress=stress,
        eps=eps,
        alive=alive,
        mapping=mapping,
        rigid_ids=ids[~nonrigid] if nonrigid is not None else np.array([], dtype=int),
    )


def deletion_info(time, alive):
    alive = np.asarray(alive) > 0
    if not alive[0]:
        raise InputError(
            "Selected element is already deleted in the first recorded state"
        )
    if np.any(~alive[:-1] & alive[1:]):
        raise InputError(
            "Selected element returns to alive; restart/deletion history is inconsistent"
        )
    hits = np.flatnonzero(alive[:-1] & ~alive[1:]) + 1
    if not len(hits):
        return None
    i = int(hits[0])
    return dict(
        state=i,
        time=float(time[i]),
        previous_state=i - 1,
        previous_time=float(time[i - 1]),
    )


def extract_point(arrays, point, log=None):
    data = normalize_arrays(arrays)
    eid, layer = integer(point["Element_ID"], "Element_ID"), integer(
        point["Layer"], "Layer"
    )
    if eid in data["rigid_ids"]:
        raise InputError(
            "Selected element belongs to a rigid part; no plastic fracture history"
        )
    indexes = np.flatnonzero(data["state_ids"] == eid)
    if len(indexes) != 1:
        raise InputError(
            f"Requested shell Element_ID {eid} has no mapped stress history"
        )
    if layer > data["stress"].shape[2]:
        raise InputError(
            f"Layer {layer} requested; only {data['stress'].shape[2]} stored layers exist"
        )
    j = int(indexes[0])
    aj = int(np.flatnonzero(data["alive_ids"] == eid)[0])
    t, raw_alive = data["time"], data["alive"][:, aj]
    own = deletion_info(t, raw_alive)
    dead = data["alive"] == 0
    first = np.flatnonzero(np.any(dead, axis=1))
    first_state = int(first[0]) if len(first) else None
    global_event = (
        None
        if first_state is None
        else dict(
            state=first_state,
            time=float(t[first_state]),
            previous_time=float(t[first_state - 1]) if first_state else None,
            element_ids=data["alive_ids"][dead[first_state]].astype(int).tolist(),
        )
    )
    matched = (
        []
        if log is None
        else [
            e
            for e in log["events"]
            if e["Element_Type"] == "shell" and e["Element_ID"] == eid
        ]
    )
    log_time = min(e["Time"] for e in matched) if matched else None
    log_status = "NO_MATCHING_LOG_EVENT" if log else "LOG_NOT_SUPPLIED"
    if log_time is not None:
        if own:
            # Compare against the interval, not exact sampled deletion time.
            if not own["previous_time"] < log_time <= own["time"]:
                raise InputError(
                    f"d3hsp time {log_time} is outside d3plot deletion bracket ({own['previous_time']}, {own['time']}] for shell {eid}"
                )
            log_status = "CONSISTENT_WITH_D3PLOT_TIME_BRACKET"
        elif log_time <= t[-1]:
            raise InputError(
                "d3hsp reports deletion within recorded history, but selected d3plot element stays alive"
            )
        else:
            log_status = "EVENT_AFTER_D3PLOT_END_OBSERVATION_ONLY"
    cutoff = point.get("End_Time")
    if cutoff is not None:
        cutoff = float(cutoff)
        if not np.isfinite(cutoff):
            raise InputError("End_Time must be finite")
    window = point.get("Window", "OWN_DELETION")
    if window == "FIRST_SHELL_DELETION":
        if global_event is None or first_state == 0:
            raise InputError(
                "No valid first-shell-deletion bracket for requested window"
            )
        cutoff = (
            global_event["previous_time"]
            if cutoff is None
            else min(cutoff, global_event["previous_time"])
        )
    elif window != "OWN_DELETION":
        raise InputError("Window must be OWN_DELETION or FIRST_SHELL_DELETION")
    stress = data["stress"][:, j, layer - 1, :]
    history = pd.DataFrame(stress, columns=["Sxx", "Syy", "Szz", "Sxy", "Syz", "Sxz"])
    history = pd.concat([history, stress_invariants(stress)], axis=1)
    history.insert(0, "Case", point["Case"])
    history.insert(1, "Time", t)
    history["EPS"] = data["eps"][:, j, layer - 1]
    history["Alive"] = raw_alive > 0
    history["Raw_Alive"] = raw_alive
    history["Element_ID"], history["Layer"] = eid, layer
    history["Source_State"] = np.arange(len(t))
    info = dict(
        element_id=eid,
        stored_layer=layer,
        stored_layer_count=data["stress"].shape[2],
        mapping=data["mapping"],
        own_deletion=own,
        first_shell_deletion=global_event,
        d3hsp_time=log_time,
        d3hsp_status=log_status,
        window=window,
        effective_end_time=cutoff,
        triggering_integration_point="UNKNOWN; a stored layer is not proof of the failure-triggering integration point",
    )
    # Alive supplies the sampled event to the existing calculator. The log is
    # kept separately because a consistent intra-interval time is not a conflict.
    settings = [point["Case"], cutoff, None, False]
    return history, settings, info


def inventory(plot, files):
    data = normalize_arrays(plot.arrays)
    return dict(
        version=VERSION,
        files=files,
        states=len(data["time"]),
        first_time=float(data["time"][0]),
        last_time=float(data["time"][-1]),
        stored_layers=data["stress"].shape[2],
        mapping=data["mapping"],
        shell_ids=data["ids"].astype(int).tolist(),
        stress_shell_ids=data["state_ids"].astype(int).tolist(),
        stress_shape=list(data["stress"].shape),
        eps_shape=list(data["eps"].shape),
        note="Layer is a 1-based stored-layer position, not necessarily the original through-thickness integration-point number",
    )


def write_template(path):
    path = Path(path)
    if path.exists():
        raise InputError("Template exists; choose a new filename")
    wb = Workbook()
    wb.remove(wb.active)
    add_sheet(
        wb,
        "Points",
        COLUMNS,
        [["EDIT_ME", "D:/case/d3plot", None, None, None, "OWN_DELETION", None]],
    )
    notes = [
        [
            "Position",
            "Manually specify shell Element_ID and Layer (1-based stored-layer position). No automatic region/first-failure element selection. Each Case is unique.",
        ],
        [
            "Files",
            "D3plot is the base d3plot file, not d3plot01 or a wildcard. Keep its numbered family files together. D3hsp is optional and must belong to the same run. Relative paths resolve against this workbook.",
        ],
        [
            "Layer",
            "inspect lists actual stored layers. A model can have 5 integration points but save only 3 layers. Layer=1/2/3 refers only to stored positions; the actual triggering integration point is unknown.",
        ],
        [
            "Window",
            "OWN_DELETION: loading start to selected element's last recorded alive state; if never deleted, observation only. FIRST_SHELL_DELETION: stop before first shell deletion in the model without changing selected point. End_Time can further shorten either window.",
        ],
        [
            "Evidence",
            "d3plot Alive=0 means deleted; positive values, including material IDs, mean alive. d3hsp event must lie in (previous alive time, first deleted output time]. Contradictions stop the selected point.",
        ],
        [
            "History",
            "Every selected-point state is exported, including post-window/deletion data. No smoothing, jump filtering, invented EPS or missing-stress zero filling. Existing history integration checks valid plastic increments.",
        ],
        [
            "Tensor",
            "All six components and EPS come from the same shell and stored layer. Stress order xx,yy,zz,xy,yz,xz. Tension positive. Invariants do not require rotation from a consistent orthonormal local frame.",
        ],
        [
            "Outputs",
            "MMC_Extracted_History.xlsx; D3plot_Extraction_Audit.json; D3plot_Extraction_Report.md. --calculate adds existing history averages and plots; no MMC fit or LS-DYNA run.",
        ],
    ]
    ws = add_sheet(wb, "README", ["Topic", "Instructions"], notes)
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 110
    for i in range(2, len(notes) + 2):
        ws.row_dimensions[i].height = 65
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def read_points(path):
    wb = load_workbook(path, data_only=False)
    if "Points" not in wb:
        raise InputError("Points sheet is required")
    ws = wb["Points"]
    rows = list(ws.values)
    if not rows or list(rows[0]) != COLUMNS:
        raise InputError("Points columns must match the d3plot template")
    if any(c.data_type == "f" for row in ws for c in row):
        raise InputError("Use explicit configuration values, not formulas")
    points = [
        dict(zip(COLUMNS, row)) for row in rows[1:] if any(v is not None for v in row)
    ]
    cases = [p["Case"] for p in points]
    if (
        not cases
        or any(not isinstance(c, str) or not c.strip() for c in cases)
        or len(set(cases)) != len(cases)
    ):
        raise InputError("Every selected point/layer needs a unique nonempty Case")
    return points


def extract(config, output, calculate=False):
    config, out = Path(config).resolve(), Path(output)
    if out.exists() and any(out.iterdir()):
        raise InputError("Output directory is nonempty")
    points = read_points(config)
    out.mkdir(parents=True, exist_ok=True)
    frames, settings, records = [], [], []

    def resolve(value):
        p = Path(str(value))
        return p if p.is_absolute() else config.parent / p

    # Load each family once; process all requested positions before releasing it.
    groups = {}
    for point in points:
        groups.setdefault(str(resolve(point["D3plot"]).resolve()), []).append(point)
    for filename, group in groups.items():
        plot = None
        try:
            plot, files = open_plot(filename)
            file_info = [dict(path=p, sha256=file_hash(p)) for p in files]
            load_error = None
        except Exception as exc:
            load_error = str(exc)
        for point in group:
            record = dict(Case=point["Case"], selection=point, status="FAILED")
            try:
                if load_error:
                    raise InputError(load_error)
                record["files"] = file_info
                log = d3hsp_events(resolve(point["D3hsp"])) if point["D3hsp"] else None
                if log:
                    record["d3hsp"] = log
                frame, setting, info = extract_point(plot.arrays, point, log)
                frames.append(frame)
                settings.append(setting)
                record.update(status="EXTRACTED", states=len(frame), **info)
            except Exception as exc:
                record["error"] = str(exc)
            records.append(record)
        del plot
    meta = dict(
        version=VERSION,
        source=SOURCE,
        config_sha256=file_hash(config),
        utc=datetime.now(timezone.utc).isoformat(),
        cases=records,
        interpretation="Selected stored-layer pre-element-deletion EPS proxy; actual triggering integration point unknown",
    )
    try:
        meta["lasso_version"] = importlib.metadata.version("lasso-python")
    except importlib.metadata.PackageNotFoundError:
        meta["lasso_version"] = "unknown"
    json_write(out / "D3plot_Extraction_Audit.json", meta)
    lines = [
        "# d3plot 手动选点读取报告",
        "",
        "应力、EPS 和删除状态来自 d3plot；d3hsp 只核对失效事件。原始文件不修改，完整选点历史保留。",
        "所选存储层不一定是真正触发失效的积分点。删除前 EPS 为代理值；未删除时仅为观察值。",
        "",
    ]
    for record in records:
        lines.append(
            f"- {record['Case']}: {record['status']}"
            + (
                f"；{record['error']}"
                if "error" in record
                else f"；存储层 {record['stored_layer']}/{record['stored_layer_count']}；{record['d3hsp_status']}"
            )
        )
    if frames:
        history = pd.concat(frames, ignore_index=True)
        wb = Workbook()
        wb.remove(wb.active)
        add_sheet(
            wb,
            "History_Data",
            list(history),
            history.itertuples(index=False, name=None),
        )
        add_sheet(
            wb,
            "Case_Settings",
            ["Case", "End_Time", "Fracture_Time", "Fracture_Confirmed"],
            settings,
        )
        add_sheet(wb, "Points", COLUMNS, ([p[k] for k in COLUMNS] for p in points))
        add_sheet(
            wb,
            "README",
            ["Topic", "Notes"],
            [
                ["Evidence", meta["interpretation"]],
                [
                    "Deletion times",
                    "Alive contains sampled d3plot deletion. Consistent d3hsp time is recorded separately in D3plot_Extraction_Audit.json.",
                ],
                [
                    "Full history",
                    "All selected-point states retained, including deleted states. The history calculator limits the integration window.",
                ],
            ],
        )
        destination = out / "MMC_Extracted_History.xlsx"
        wb.save(destination)
        lines += ["", "[完整选点历史](MMC_Extracted_History.xlsx)"]
    (out / "D3plot_Extraction_Report.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    failed = any(r["status"] != "EXTRACTED" for r in records)
    if calculate and frames:
        from mmc_run import run_history

        result = run_history(destination, out / "history_calculation")
        failed |= (
            result["summary"].Status.isin(["INVALID_INPUT", "INCOMPLETE_AVERAGE"]).any()
        )
    return 2 if failed else 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    p = commands.add_parser("template")
    p.add_argument("--output", type=Path, default=Path("MMC_D3plot_Points.xlsx"))
    p = commands.add_parser("inspect")
    p.add_argument("--d3plot", required=True)
    p.add_argument("--output", type=Path, default=Path("D3plot_Inventory.json"))
    p = commands.add_parser("extract")
    p.add_argument("--input", required=True, type=Path)
    p.add_argument("--output", type=Path)
    p.add_argument("--calculate", action="store_true")
    args = parser.parse_args(argv)
    try:
        if args.command == "template":
            write_template(args.output)
            print(args.output.resolve())
            return 0
        if args.command == "inspect":
            if args.output.exists():
                raise InputError("Inventory already exists; choose another output")
            plot, files = open_plot(args.d3plot)
            result = inventory(plot, files)
            json_write(args.output, result)
            print(
                f"States: {result['states']}; stored layers: {result['stored_layers']}; shell IDs: {len(result['shell_ids'])}"
            )
            print(args.output.resolve())
            return 0
        out = args.output or Path("output") / datetime.now().strftime(
            "d3plot_%Y%m%d_%H%M%S_%f"
        )
        status = extract(args.input, out, args.calculate)
        print("Output:", out.resolve())
        return status
    except Exception as exc:
        print(f"D3plot extraction failed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

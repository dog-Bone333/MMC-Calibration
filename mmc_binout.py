"""手动指定单元与存储层，读取 binout 应力/EPS 和 d3hsp 失效事件。

python mmc_binout.py template
python mmc_binout.py inspect --binout "D:/case/binout*" --d3hsp "D:/case/d3hsp"
python mmc_binout.py extract --input MMC_Read_Points.xlsx --calculate

只读源文件；不启动 LS-DYNA，不选择临界位置，不拟合 MMC。
"""

from __future__ import annotations

import argparse
from datetime import datetime, timezone
import glob
import hashlib
import importlib.metadata
import json
from pathlib import Path
import re
import sys

import numpy as np
import pandas as pd
from openpyxl import Workbook, load_workbook

from mmc_data import InputError, add_sheet, _history_flag

VERSION = "manual-binout-reader-1.0"
SOURCE = "https://open-lasso-python.github.io/lasso-python/dyna/Binout/"
POINT_COLUMNS = [
    "Case",
    "Binout",
    "D3hsp",
    "Branch",
    "Element_Type",
    "Element_ID",
    "Layer",
    "Layer_Count",
    "Layout",
    "Layout_Confirmed",
    "End_Time",
]
FIELD_COLUMNS = ["Case", "Time", "IDs", "EPS", "Sxx", "Syy", "Szz", "Sxy", "Syz", "Sxz"]
DEFAULT_FIELDS = dict(
    zip(
        FIELD_COLUMNS[1:],
        [
            "time",
            "ids",
            "plastic_strain",
            "sig_xx",
            "sig_yy",
            "sig_zz",
            "sig_xy",
            "sig_yz",
            "sig_zx",
        ],
    )
)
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


def open_binout(pattern):
    """lasso 是此读取功能的可选依赖，不下载、不安装。"""
    try:
        from lasso.dyna import Binout
    except ImportError as exc:
        raise InputError(
            "Reading binout requires lasso-python in the current Python environment. No installation or download was attempted; exported Excel/CSV history mode remains available."
        ) from exc
    if not glob.glob(str(pattern)):
        raise InputError(f"No binout files match: {pattern}")
    return Binout(str(pattern))


def opened_files(binary):
    """Include LSDA continuation files opened implicitly from an exact filename."""
    return sorted({str(Path(file.name).resolve()) for file in binary.lsda.files})


def close_binout(binary):
    if hasattr(binary, "lsda"):
        binary.lsda.close()


def children(symbol):
    return {
        (key.decode() if isinstance(key, bytes) else key): value
        for key, value in symbol.children.items()
    }


def branch_symbol(binary, branch):
    """检查逐状态字段，避免 lasso 聚合读取时跳过缺失字段造成错位。"""
    if not hasattr(binary, "lsda_root"):
        raise InputError(
            "This lasso backend does not expose LSDA state metadata; alignment cannot be verified"
        )
    symbol = binary.lsda_root
    for name in branch.strip("/").split("/"):
        if name not in children(symbol):
            raise InputError(
                f"Missing binout branch: {branch}. Run inspect; nodout/secforc cannot replace element stresses."
            )
        symbol = children(symbol)[name]
    return symbol


def positive_integer(value, name):
    if isinstance(value, bool):
        raise InputError(f"{name} must be an integer")
    try:
        number = float(value)
    except (TypeError, ValueError) as exc:
        raise InputError(f"{name} is required") from exc
    if not np.isfinite(number) or number < 1 or number != int(number):
        raise InputError(f"{name} must be a positive integer")
    return int(number)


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


def read_point(binary, point, fields):
    """仅支持明确确认的固定 ID、固定层数、固定布局；不猜测展平次序。"""
    branch = str(point["Branch"])
    kind = point["Element_Type"]
    if kind not in ("shell", "solid") or branch.strip("/").split("/")[-1] != kind:
        raise InputError("Element_Type must be shell/solid and match the branch suffix")
    if not _history_flag(point.get("Layout_Confirmed", False)):
        raise InputError(
            "Inspect the file and explicitly set Layout_Confirmed=TRUE; no automatic layer mapping"
        )
    eid = positive_integer(point["Element_ID"], "Element_ID")
    layer = positive_integer(point["Layer"], "Layer")
    count = positive_integer(point["Layer_Count"], "Layer_Count")
    if layer > count:
        raise InputError("Layer exceeds Layer_Count")
    layout = point["Layout"]
    if layout not in ("element_layer", "layer_element"):
        raise InputError("Layout must be element_layer or layer_element")
    if set(fields) != set(FIELD_COLUMNS[1:]):
        raise InputError(
            "Channel_Map must define Time,IDs,EPS and all six stress components"
        )
    for key, value in fields.items():
        if not isinstance(value, str) or not value.strip() or "/" in value:
            raise InputError(
                f"Invalid field name for {key}; use a leaf name in the chosen branch"
            )
        if value == "ZERO" and key not in ("Szz", "Syz", "Sxz"):
            raise InputError(
                "Explicit ZERO is supported only for Szz/Syz/Sxz; never for EPS, IDs or time"
            )
    symbol = branch_symbol(binary, branch)
    nodes = children(symbol)
    metadata = children(nodes["metadata"]) if "metadata" in nodes else {}
    id_name = fields["IDs"]
    if id_name not in metadata:
        raise InputError(
            "V1 requires a fixed IDs array in branch metadata; per-state/ragged IDs are not supported"
        )
    raw_ids = np.asarray(metadata[id_name].read())
    if (
        raw_ids.ndim != 1
        or not len(raw_ids)
        or not np.isfinite(raw_ids).all()
        or np.any(raw_ids != np.floor(raw_ids))
    ):
        raise InputError("Invalid metadata IDs")
    ids = raw_ids.astype(np.int64)
    if len(set(ids)) != len(ids):
        raise InputError("Repeated element IDs: layer mapping is ambiguous in V1")
    found = np.flatnonzero(ids == eid)
    if len(found) != 1:
        raise InputError(f"Requested Element_ID {eid} is not in this binout branch")
    element_index = int(found[0])
    expected = len(ids) * count
    column = (
        element_index * count + layer - 1
        if layout == "element_layer"
        else (layer - 1) * len(ids) + element_index
    )
    records = []
    for name, state in nodes.items():
        if name == "metadata":
            continue
        if state.type != 0:
            raise InputError(f"Unsupported branch entry {name}")
        values = children(state)
        if fields["Time"] not in values:
            raise InputError(
                f"State {name} has no time; cannot prove stress/EPS alignment"
            )
        time = np.asarray(values[fields["Time"]].read(), dtype=float)
        if time.size != 1 or not np.isfinite(time).all():
            raise InputError(f"Invalid state time in {name}")
        if id_name in values and not np.array_equal(
            np.asarray(values[id_name].read()), ids
        ):
            raise InputError(
                f"Element IDs changed in {name}; fixed-layout extraction is unsafe"
            )
        row = {"Time": float(time.ravel()[0]), "Source_State": name}
        for component in ["EPS", "Sxx", "Syy", "Szz", "Sxy", "Syz", "Sxz"]:
            field = fields[component]
            if field == "ZERO":
                row[component] = 0.0
                continue
            if field not in values:
                raise InputError(
                    f"Missing {field} in state {name}; no state skipping or zero filling"
                )
            data = np.asarray(values[field].read(), dtype=float)
            if data.ndim != 1 or data.size != expected:
                raise InputError(
                    f"{name}/{field} has {data.shape}; expected {expected} flattened values for {len(ids)} IDs x {count} layers. No automatic reshape guessing."
                )
            row[component] = float(data[column])
        records.append(row)
    history = pd.DataFrame(records)
    if len(history) < 2:
        raise InputError("Fewer than two binout states")
    # LSDA directories are not necessarily in chronological insertion order.
    history = history.sort_values("Time", kind="stable").reset_index(drop=True)
    if np.any(np.diff(history.Time) <= 0):
        raise InputError(
            "Duplicate/non-increasing times; restart segments must be resolved explicitly"
        )
    invariants = stress_invariants(history[["Sxx", "Syy", "Szz", "Sxy", "Syz", "Sxz"]])
    history = pd.concat([history, invariants], axis=1)
    history.insert(0, "Case", point["Case"])
    history["Element_ID"], history["Layer"] = eid, layer
    history["Stress_Zero_Assumptions"] = ",".join(
        k for k, v in fields.items() if v == "ZERO"
    )
    return history


def table(sheet):
    rows = list(sheet.values)
    if not rows or any(v is None for v in rows[0]) or len(set(rows[0])) != len(rows[0]):
        raise InputError(f"Missing/duplicate headers in {sheet.title}")
    if any(cell.data_type == "f" for row in sheet for cell in row):
        raise InputError("Replace configuration formulas with explicit values")
    return [
        dict(zip(rows[0], row)) for row in rows[1:] if any(v is not None for v in row)
    ]


def read_config(path):
    wb = load_workbook(path, data_only=False)
    if not {"Points", "Channel_Map"}.issubset(wb.sheetnames):
        raise InputError("Configuration requires Points and Channel_Map")
    points, mapping = table(wb["Points"]), table(wb["Channel_Map"])
    if not points or any(set(p) != set(POINT_COLUMNS) for p in points):
        raise InputError("Points columns must match the template")
    names = [p["Case"] for p in points]
    if any(not isinstance(n, str) or not n.strip() for n in names) or len(
        set(names)
    ) != len(names):
        raise InputError(
            "Case must be nonempty and unique; use a distinct Case per selected point/layer"
        )
    if any(set(p) != set(FIELD_COLUMNS) for p in mapping):
        raise InputError("Channel_Map columns must match the template")
    if len(mapping) != len(points) or {m["Case"] for m in mapping} != set(names):
        raise InputError("Exactly one Channel_Map row is required for every Case")
    return points, {
        m["Case"]: {k: v for k, v in m.items() if k != "Case"} for m in mapping
    }


def write_template(path):
    path = Path(path)
    if path.exists():
        raise InputError("Template already exists; choose another filename")
    wb = Workbook()
    wb.remove(wb.active)
    add_sheet(
        wb,
        "Points",
        POINT_COLUMNS,
        [
            [
                "EDIT_ME",
                "D:/case/binout*",
                "D:/case/d3hsp",
                "elout/shell",
                "shell",
                None,
                1,
                None,
                "element_layer",
                False,
                None,
            ]
        ],
    )
    add_sheet(wb, "Channel_Map", FIELD_COLUMNS, [["EDIT_ME", *DEFAULT_FIELDS.values()]])
    notes = [
        [
            "Selection",
            "Manually specify Element_ID and Layer (1-based stored position). No geometric or first-failure location selection. A Case identifies one point/layer.",
        ],
        [
            "Layer mapping",
            "Inspect metadata and solver output configuration. Layer_Count is the number stored in this binout, not the d3plot layer count. element_layer: element1 layer1,...layerN, element2...; layer_element: layer1 all elements, layer2... . Confirm with Layout_Confirmed=TRUE only after verification.",
        ],
        [
            "Scope",
            "V1 supports fixed unique metadata IDs and uniform layer count. Ragged output, repeated IDs, changing IDs, missing states or unknown layouts stop extraction.",
        ],
        [
            "Channels",
            "Default leaf names are suggestions, not detected facts. inspect lists actual names. All stresses and EPS must be from the same branch, time, element, and layer.",
        ],
        [
            "Zero components",
            "Only explicit ZERO in Szz/Syz/Sxz allows a missing component to be set to zero. Use only when the model/output convention proves it is zero; this assumption is recorded. Full six-component tensors are preferred. No implicit plane-stress assumption.",
        ],
        [
            "Convention",
            "Tensile stress positive; common orthonormal coordinate basis and stress units for all components. q=sqrt(3/2 s:s), eta=mean(sigma)/q, xi=27 J3/(2q^3), Lode=1-2 acos(xi)/pi. Zero q gives undefined Eta/Lode.",
        ],
        [
            "D3hsp",
            "Optional path; only explicitly matched shell/solid element failed/deleted at time lines are event evidence. Missing line is not evidence of no failure. The triggering integration point remains unknown.",
        ],
        [
            "Window",
            "End_Time is optional. Own-element d3hsp failure time excludes that event and later states in the existing history calculator. To use another cutoff, set End_Time explicitly. Other elements failing earlier never change the selected location.",
        ],
        [
            "Units",
            "All source stresses use the same unit; EPS and invariants are dimensionless. End_Time uses the binout time unit. d3hsp must belong to the same run and use the same time unit; hashes document files but cannot prove physical run identity.",
        ],
        [
            "Evidence",
            "A logged element deletion is not proof that the selected layer triggered failure. EPS remains a selected-layer pre-element-deletion proxy. No deletion evidence means observed EPS only.",
        ],
        [
            "Paths",
            "Relative paths resolve relative to this configuration workbook. binout wildcards may match only one run's family. Existing input files are never overwritten.",
        ],
        [
            "Run",
            "python mmc_binout.py extract --input MMC_Read_Points.xlsx --calculate. Outputs history Excel and extraction evidence; --calculate also runs existing history averaging, never MMC fitting.",
        ],
    ]
    ws = add_sheet(wb, "README", ["Topic", "Instructions"], notes)
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 110
    for i in range(2, len(notes) + 2):
        ws.row_dimensions[i].height = 65
    path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(path)


def inspect_files(pattern, d3hsp=None, branch=None):
    binary = open_binout(pattern)
    try:
        result = {
            "version": VERSION,
            "root_branches": binary.read(),
            "binout_files": opened_files(binary),
        }
        if branch:
            symbol = branch_symbol(binary, branch)
            nodes = children(symbol)
            result["branch"] = branch
            result["metadata"] = {}
            for name, field in (
                children(nodes["metadata"]).items() if "metadata" in nodes else []
            ):
                data = np.asarray(field.read())
                result["metadata"][name] = {
                    "shape": list(data.shape),
                    "preview": data.ravel()[:30].tolist(),
                }
            states = [(n, s) for n, s in nodes.items() if n != "metadata"]
            result["state_count"] = len(states)
            result["state_samples"] = [
                {
                    "state": n,
                    "fields": {k: int(v.length) for k, v in children(s).items()},
                }
                for n, s in states[:2]
            ]
        if d3hsp:
            result["d3hsp"] = d3hsp_events(d3hsp)
        return result
    finally:
        close_binout(binary)


def extract(config, output, calculate=False):
    config, out = Path(config).resolve(), Path(output)
    if out.exists() and any(out.iterdir()):
        raise InputError("Output directory is nonempty; choose a new directory")
    points, mapping = read_config(config)
    out.mkdir(parents=True, exist_ok=True)
    frames, settings, audit = [], [], []

    def resolve(value):
        path = Path(str(value))
        return str(path if path.is_absolute() else config.parent / path)

    for point in points:
        record = {
            "Case": point["Case"],
            "selection": point,
            "channels": mapping[point["Case"]],
            "status": "FAILED",
        }
        binary = None
        try:
            pattern = resolve(point["Binout"])
            binary = open_binout(pattern)
            record["files"] = [
                {"path": str(Path(p).resolve()), "sha256": file_hash(p)}
                for p in opened_files(binary)
            ]
            failure = None
            if point["D3hsp"]:
                log = d3hsp_events(resolve(point["D3hsp"]))
                record["d3hsp"] = log
                matched = [
                    e
                    for e in log["events"]
                    if e["Element_Type"] == point["Element_Type"]
                    and e["Element_ID"] == int(point["Element_ID"])
                ]
                if matched:
                    failure = min(e["Time"] for e in matched)
            frame = read_point(binary, point, mapping[point["Case"]])
            cutoff = point["End_Time"]
            if cutoff is not None and not np.isfinite(float(cutoff)):
                raise InputError("End_Time must be finite")
            settings.append([point["Case"], cutoff, failure, failure is not None])
            frames.append(frame)
            record.update(
                status="EXTRACTED",
                states=len(frame),
                selected_element_failure_time=failure,
                trigger_layer="UNKNOWN: element-level log does not identify the triggering layer",
            )
        except Exception as exc:
            record["error"] = str(exc)
        finally:
            if binary is not None:
                close_binout(binary)
        audit.append(record)
    metadata = {
        "version": VERSION,
        "source": SOURCE,
        "utc": datetime.now(timezone.utc).isoformat(),
        "config_sha256": file_hash(config),
        "cases": audit,
        "stress_convention": "tension positive; eta=mean/q; Lode=1-2*acos(27*J3/(2*q^3))/pi",
        "inputs_unmodified": True,
        "interpretation": "Manually selected stored-layer pre-element-deletion EPS proxy; actual triggering layer unknown",
    }
    try:
        metadata["lasso_version"] = importlib.metadata.version("lasso-python")
    except importlib.metadata.PackageNotFoundError:
        metadata["lasso_version"] = "unavailable"
    json_write(out / "Extraction_Audit.json", metadata)
    report = [
        "# 手动选点读取报告",
        "本次不自动选择位置、不拟合 MMC。单元删除日志无法证明选定存储层触发失效。",
        "",
    ]
    for item in audit:
        report.append(
            f"- {item['Case']}: {item['status']}"
            + (
                f" — {item['error']}"
                if "error" in item
                else f"；{item['states']} 个状态"
            )
        )
    report += [
        "",
        "完整字段映射、文件哈希、d3hsp 事件行及失败原因见 Extraction_Audit.json。",
        "",
    ]
    if frames:
        wb = Workbook()
        wb.remove(wb.active)
        history = pd.concat(frames, ignore_index=True)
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
        add_sheet(
            wb, "Points", POINT_COLUMNS, ([p[k] for k in POINT_COLUMNS] for p in points)
        )
        add_sheet(
            wb,
            "Channel_Map",
            FIELD_COLUMNS,
            (
                [p["Case"], *[mapping[p["Case"]][k] for k in FIELD_COLUMNS[1:]]]
                for p in points
            ),
        )
        add_sheet(
            wb,
            "README",
            ["Topic", "Notes"],
            [
                ["Evidence", metadata["interpretation"]],
                [
                    "Raw history",
                    "All selected-point states retained; EPS rollback or missing stress is handled explicitly by history calculation.",
                ],
                [
                    "Sources",
                    "Extraction_Audit.json holds file hashes and log evidence. Source files remain unchanged.",
                ],
            ],
        )
        destination = out / "MMC_Extracted_History.xlsx"
        wb.save(destination)
        report += ["[提取的历史数据](MMC_Extracted_History.xlsx)", ""]
    (out / "Extraction_Report.md").write_text("\n".join(report), encoding="utf-8")
    failures = any(r["status"] != "EXTRACTED" for r in audit)
    if calculate and frames:
        from mmc_run import run_history

        result = run_history(destination, out / "history_calculation")
        failures |= (
            result["summary"].Status.isin(["INVALID_INPUT", "INCOMPLETE_AVERAGE"]).any()
        )
    return 2 if failures else 0


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    p = commands.add_parser("template")
    p.add_argument("--output", type=Path, default=Path("MMC_Read_Points.xlsx"))
    p = commands.add_parser("inspect")
    p.add_argument("--binout", required=True)
    p.add_argument("--d3hsp")
    p.add_argument("--branch")
    p.add_argument("--output", type=Path)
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
            result = inspect_files(args.binout, args.d3hsp, args.branch)
            if args.output:
                if args.output.exists():
                    raise InputError("Inspect output already exists")
                json_write(args.output, result)
            print(json.dumps(result, ensure_ascii=False, indent=2))
            return 0
        out = args.output or Path("output") / datetime.now().strftime(
            "binout_%Y%m%d_%H%M%S_%f"
        )
        status = extract(args.input, out, args.calculate)
        print("Output:", out.resolve())
        return status
    except Exception as exc:
        print(f"Binout extraction failed: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

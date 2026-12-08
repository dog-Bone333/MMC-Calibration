"""Stage runner. Edit run_manual.py for portable paths and Run Python File usage."""

import argparse
from datetime import datetime
import json
from pathlib import Path
import sys

import run_local_calibration as calibration
from mmc_data import file_hash

HERE = Path(__file__).resolve().parent
INPUT = HERE / "input" / "Flachzug_Hardening_Input.xlsx"
STATE = HERE / "output" / "Latest_Hardening_Run.json"
# False restores manual Enabled-row selection. Automatic mode writes a new copy.
AUTO_SELECT_LOADING = True


def run(
    stage,
    *,
    input_path=None,
    read_points=None,
    fracture_history=None,
    output_root=None,
    auto_select=None,
):
    if stage not in {"extract", "hardening", "mmc"}:
        raise ValueError("Unknown stage")
    source = Path(input_path or INPUT).resolve()
    root = Path(output_root or HERE / "output").resolve()
    state_file = (
        root / "Latest_Hardening_Run.json" if output_root is not None else STATE
    )
    automatic = AUTO_SELECT_LOADING if auto_select is None else auto_select
    points = Path(read_points or HERE / "input" / "Read_Points_Flachzug.xlsx").resolve()
    fractures = Path(fracture_history or calibration.DEFAULT_FRACTURE_HISTORY).resolve()
    root.mkdir(parents=True, exist_ok=True)
    state_file.parent.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    output = root / f"{stage}_{stamp}"
    if stage == "extract":
        from mmc_stress_strain import main as extract

        code = extract(
            [
                "d3plot",
                "--input",
                str(points),
                "--stress-unit",
                "MPa",
                "--output",
                str(output),
            ]
        )
        print("New extracted candidates:", output / "stress_strain")
        print(
            "The existing editable Flachzug_Hardening_Input.xlsx has not been overwritten."
        )
        return code
    if stage == "hardening":
        # Invalidate the previous success before starting: never silently reuse an
        # older A/n result when the most recent attempt has failed.
        state = dict(status="STARTED", input=str(source), output=str(output))
        state_file.write_text(json.dumps(state, indent=2), encoding="utf-8")
        try:
            before = file_hash(source)
            effective_input, selection = source, None
            if automatic:
                from auto_select_loading import prepare_auto_input

                effective_input, selection = prepare_auto_input(
                    source, root / f"selection_{stamp}"
                )
                state["auto_selection"] = selection
                state["effective_input"] = str(effective_input)
                print(
                    "Selected plastic interval:", selection["actual_plastic_interval"]
                )
                print(
                    "Selected rows:",
                    selection["selected_count"],
                    "Stop:",
                    selection["stop_reason"],
                )
                print("Damage state remains unverified; raw data are preserved.")
            code = calibration.main(
                ["hardening", "--input", str(effective_input), "--output", str(output)]
            )
            if before != file_hash(source):
                raise ValueError(
                    "Input changed during fitting; rerun with the workbook closed"
                )
            if code:
                state["status"] = "FAILED_OR_CANDIDATE_REJECTED"
            else:
                result = output / "Hardening_Results.json"
                if selection is not None:
                    payload = json.loads(result.read_text(encoding="utf-8"))
                    payload.setdefault("metadata", {})[
                        "automatic_loading_selection"
                    ] = selection
                    result.write_text(
                        json.dumps(
                            payload, ensure_ascii=False, indent=2, allow_nan=False
                        ),
                        encoding="utf-8",
                    )
                    with (output / "Hardening_Fit_Report.md").open(
                        "a", encoding="utf-8"
                    ) as handle:
                        handle.write(
                            "\n自动截取连续塑性加载候选段："
                            + str(selection["actual_plastic_interval"])
                            + "；截止原因："
                            + selection["stop_reason"]
                            + "。没有损伤变量验证，不能仅凭此区间宣称未损伤。A/n 门槛仅检查数值近似质量。\n"
                        )
                state.update(
                    status="READY",
                    input_sha256=before,
                    results=str(result),
                    results_sha256=file_hash(result),
                )
            state_file.write_text(json.dumps(state, indent=2), encoding="utf-8")
            return code
        except Exception:
            state["status"] = "FAILED"
            state_file.write_text(json.dumps(state, indent=2), encoding="utf-8")
            raise
    if stage != "mmc":
        raise ValueError("Unknown stage")
    if not state_file.exists():
        raise ValueError("Run the hardening step first; no A/n result is selected")
    state = json.loads(state_file.read_text(encoding="utf-8"))
    if state.get("status") != "READY":
        raise ValueError("Latest hardening run did not provide a passing A/n candidate")
    if file_hash(source) != state["input_sha256"]:
        raise ValueError("Hardening input has changed; run hardening again before MMC")
    if file_hash(state["results"]) != state["results_sha256"]:
        raise ValueError("Hardening result has changed; run hardening again before MMC")
    return calibration.main(
        [
            "mmc",
            "--hardening-results",
            state["results"],
            "--fracture-history",
            str(fractures),
            "--output",
            str(output),
        ]
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "stage", nargs="?", default="hardening", choices=["extract", "hardening", "mmc"]
    )
    args = parser.parse_args()
    try:
        return run(args.stage)
    except Exception as exc:
        print("Stopped:", exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

"""Local DP590 hardening -> MMC handoff, using the existing calibration modules.

Use an existing Python environment with the dependencies documented in README.
Accepts manually reviewed rows or an audited automatic-loading candidate copy.
"""

import argparse
from datetime import datetime
import json
from pathlib import Path
import sys

HERE = Path(__file__).resolve().parent
DEFAULT_HARDENING_INPUT = HERE / "input" / "Flachzug_Hardening_Input.xlsx"
DEFAULT_FRACTURE_HISTORY = HERE / "input" / "MMC_History_Results.xlsx"

import numpy as np
import pandas as pd
from mmc_data import (
    Material,
    FitSettings,
    ExcelReader,
    write_input,
    file_hash,
    json_write,
)
from mmc_hardening import run as run_hardening
from mmc_run import run as run_mmc


def prepare_mmc(hardening_results, fracture_history, output):
    """Only transfer a passing A/n candidate and audited six-case observations."""
    hardening_results, fracture_history, output = map(
        Path, (hardening_results, fracture_history, output)
    )
    if output.exists() and any(output.iterdir()):
        raise ValueError("Output directory is nonempty; choose a new directory")
    hard = json.loads(hardening_results.read_text(encoding="utf-8"))
    candidate = hard["MMC_AN"]
    if candidate.get("candidate_ready") is not True:
        raise ValueError(
            "A/n candidate did not pass review gates; inspect the hardening report"
        )
    A, n = float(candidate["A"]), float(candidate["n"])
    if not np.isfinite([A, n]).all() or A <= 0 or n <= 0:
        raise ValueError("Positive finite A and n required")
    if candidate["Stress_Unit"] != "MPa":
        raise ValueError("This DP590 example expects MPa; no implicit unit conversion")
    data = pd.read_excel(fracture_history, sheet_name="Fracture_Data")
    summary = pd.read_excel(fracture_history, sheet_name="Summary")
    expected = {"Scherzug", "Shear45", "Flachzug", "FlachR20", "Kerbzug", "punch"}
    if (
        len(data) != 6
        or set(data.Case) != expected
        or len(summary) != 6
        or set(summary.Case) != expected
    ):
        raise ValueError("Expected the six previously audited DP590 cases")
    if not summary.Status.eq("CALCULATED").all() or not all(
        v is True for v in summary.MMC_Mode_A_Candidate.tolist()
    ):
        raise ValueError(
            "Fracture history contains invalid or unconfirmed fracture candidates"
        )
    for row in data.itertuples(index=False):
        reference = summary.loc[summary.Case.eq(row.Case)].iloc[0]
        np.testing.assert_allclose(
            [row.Eta_avg, row.Lode_avg, row.Fracture_Strain],
            [reference.Eta_avg, reference.Lode_avg, reference.Fracture_Strain_Proxy],
            rtol=1e-12,
            atol=1e-14,
        )
    output.mkdir(parents=True, exist_ok=True)
    destination = output / "MMC_Input.xlsx"
    material = Material("DP590_HARDENING_TO_SIX_CASE_MMC", A, n, "MPa")
    settings = FitSettings(
        Demonstration_Data=False, Multi_Start_Count=8, Random_Seed=42
    )
    columns = ["Case", "Eta_avg", "Lode_avg", "Fracture_Strain", "Weight", "Enabled"]
    write_input(
        destination,
        data[columns].itertuples(index=False, name=None),
        material,
        settings,
    )
    json_write(
        output / "Handoff_Audit.json",
        dict(
            hardening_results=str(hardening_results.resolve()),
            hardening_results_sha256=file_hash(hardening_results),
            fracture_history=str(fracture_history.resolve()),
            fracture_history_sha256=file_hash(fracture_history),
            A=A,
            n=n,
            unit="MPa",
            source_candidate=candidate,
            source_metadata=hard.get("metadata", {}),
            material_cards_modified=False,
            interpretation="A/n from reviewed hardening input; six simulated deletion proxies, not independent fracture experiments",
        ),
    )
    return destination


def main(argv=None):
    parser = argparse.ArgumentParser(description=__doc__)
    commands = parser.add_subparsers(dest="command", required=True)
    p = commands.add_parser("hardening", help="Fit reviewed Flachzug loading rows")
    p.add_argument("--input", type=Path, default=DEFAULT_HARDENING_INPUT)
    p.add_argument("--output", type=Path)
    p = commands.add_parser("mmc", help="Transfer passing A/n and fit six-case MMC")
    p.add_argument("--hardening-results", type=Path, required=True)
    p.add_argument("--fracture-history", type=Path, default=DEFAULT_FRACTURE_HISTORY)
    p.add_argument("--output", type=Path)
    args = parser.parse_args(argv)
    output = args.output or HERE / "output" / (
        args.command + "_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
    )
    try:
        if args.command == "hardening":
            result = run_hardening(args.input, output)
            print(
                "Recommended hardening model:",
                result["comparison"]["recommended_model"],
            )
            candidate = result["MMC_AN"]
            print(
                "MMC A/n candidate:",
                {k: v for k, v in candidate.items() if k != "prediction"},
            )
            print("Output:", output.resolve())
            return 0 if candidate.get("candidate_ready") else 2
        destination = prepare_mmc(args.hardening_results, args.fracture_history, output)
        result = run_mmc(ExcelReader(destination).load(), output / "fit")
        print("MMC status:", result.status)
        print("Parameters:", result.parameters.tolist())
        print("Warnings:", result.warnings)
        print("Output:", output.resolve())
        return 0
    except Exception as exc:
        print("Calibration stopped:", exc, file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())

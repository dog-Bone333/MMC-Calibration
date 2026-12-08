import json
from pathlib import Path
import numpy as np
import pandas as pd
import pytest
from openpyxl import Workbook, load_workbook
from mmc_data import InputError, add_sheet
from mmc_stress_strain import inspect_history, export_history, main


def frame():
    return pd.DataFrame(
        dict(
            Case="point",
            Time=[0.0, 1.0, 2.0, 3.0, 4.0],
            EPS=[0.0, 0.0, 0.1, 0.2, 0.0],
            Sigma_eq=[0.0, 300.0, 400.0, 350.0, 0.0],
            Alive=[True, True, True, True, False],
            Element_ID=42,
            Layer=2,
        )
    )


def source(path, d=None):
    d = frame() if d is None else d
    wb = Workbook()
    wb.remove(wb.active)
    add_sheet(wb, "History_Data", list(d), d.itertuples(index=False, name=None))
    add_sheet(
        wb,
        "Case_Settings",
        ["Case", "End_Time", "Fracture_Time", "Fracture_Confirmed"],
        [["point", None, None, False]],
    )
    wb.save(path)


def test_raw_history_and_deletion():
    raw = frame()
    d, warnings = inspect_history(raw, {})
    assert len(d) == len(raw)
    np.testing.assert_array_equal(d.EPS, raw.EPS)
    np.testing.assert_array_equal(d.Sigma_eq, raw.Sigma_eq)
    assert d.In_Declared_Window.tolist() == [True, True, True, True, False]
    assert d.loc[3, "Stress_Decrease"] and d.loc[3, "In_Declared_Window"]
    assert "REPEATED_EPS_RETAINED_ELASTIC_OR_UNLOADING_POSSIBLE" in warnings


def test_window_end_and_logged_event():
    d, _ = inspect_history(frame(), {"End_Time": 3.0, "Fracture_Time": 3.0})
    assert d.In_Declared_Window.tolist() == [True, True, True, False, False]


def test_unknown_alive_and_rollback_retained():
    raw = frame().drop(columns="Alive")
    raw.loc[3, "EPS"] = 0.05
    d, warnings = inspect_history(raw, {})
    assert d.loc[3, "EPS_Rollback"] and d.loc[3, "In_Declared_Window"]
    assert "NO_SAMPLED_ALIVE_CHANNEL" in warnings
    assert "EPS_ROLLBACK_RETAINED" in warnings


@pytest.mark.parametrize("mode", ["element", "layer", "time", "missing"])
def test_mixed_or_invalid_source_rejected(mode):
    raw = frame()
    if mode == "element":
        raw.loc[2, "Element_ID"] = 43
    if mode == "layer":
        raw.loc[2, "Layer"] = 1
    if mode == "time":
        raw.loc[2, "Time"] = 1.0
    if mode == "missing":
        raw = raw.drop(columns="EPS")
    with pytest.raises(InputError):
        inspect_history(raw, {})


def test_invalid_pairs_preserved_without_bridging():
    raw = frame()
    raw.loc[2, "Sigma_eq"] = np.nan
    d, warnings = inspect_history(raw, {})
    assert len(d) == 5 and np.isnan(d.loc[2, "Sigma_eq"])
    assert not d.loc[2, "Finite_Nonnegative_Pair"]
    assert "INVALID_PAIRS_RETAINED" in warnings


def test_workbook_no_automatic_activation(tmp_path):
    p = tmp_path / "source.xlsx"
    source(p)
    out = tmp_path / "out"
    assert export_history(p, out, "MPa") == 0
    wb = load_workbook(out / "Point_001_Hardening_Input.xlsx", data_only=True)
    rows = list(wb["Stress_Strain"].values)
    assert len(rows) == 6 and all(row[3] is False for row in rows[1:])
    np.testing.assert_array_equal([r[0] for r in rows[1:]], frame().EPS)
    np.testing.assert_array_equal([r[1] for r in rows[1:]], frame().Sigma_eq)
    assert wb["Source_History"].max_row == 6
    assert (out / "Point_001.png").stat().st_size > 100
    audit = json.loads((out / "Stress_Strain_Audit.json").read_text())
    assert not audit["automated_hardening_fit"]
    with pytest.raises(InputError, match="nonempty"):
        export_history(p, out, "MPa")


def test_formula_input_rejected(tmp_path):
    p = tmp_path / "source.xlsx"
    source(p)
    wb = load_workbook(p)
    wb["History_Data"]["C2"] = "=1"
    wb.save(p)
    with pytest.raises(InputError, match="Formulas"):
        export_history(p, tmp_path / "out", "MPa")


@pytest.mark.parametrize("reader", ["d3plot", "binout"])
def test_reader_reuse_and_failure_propagation(tmp_path, monkeypatch, reader):
    import importlib

    module = importlib.import_module("mmc_" + reader)
    calls = []

    def extract(config, output, calculate=False):
        calls.append((config, calculate))
        output.mkdir(parents=True)
        source(output / "MMC_Extracted_History.xlsx")
        return 2

    monkeypatch.setattr(module, "extract", extract)
    assert (
        main(
            [
                reader,
                "--input",
                "manual_points.xlsx",
                "--output",
                str(tmp_path / "out"),
                "--stress-unit",
                "MPa",
            ]
        )
        == 2
    )
    assert calls == [(Path("manual_points.xlsx"), False)]
    assert (tmp_path / "out/stress_strain/Stress_Strain_Audit.json").exists()

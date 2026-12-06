"""Hardening equations, conversion, identifiability and offline workflow checks."""

import json
import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook
from hardening_models import (
    hardening,
    fit_hardening,
    equivalent_mmc_power,
    PARAMETERS,
    DEFAULT_BOUNDS,
)
from mmc_hardening import (
    DEFAULT_SETTINGS,
    prepare_data,
    write_input,
    read_input,
    run,
    main,
)
from mmc_data import InputError


def curve(x=None):
    x = np.linspace(0.02, 0.4, 40) if x is None else np.asarray(x)
    return pd.DataFrame(dict(Strain=x, Stress=950 * x**0.18, Weight=1.0, Enabled=True))


def config(**kwargs):
    return {**DEFAULT_SETTINGS, **kwargs}


@pytest.mark.parametrize(
    "model,p,expected",
    [
        ("Hollomon", [1000, 0.5], 500),
        ("Swift", [1000, 0.11, 0.5], 600),
        ("Voce", [300, 500, 4], 300 + 500 * (1 - np.exp(-1))),
        (
            "SwiftVoce",
            [1000, 0.11, 0.5, 300, 500, 4],
            0.5 * (600 + 300 + 500 * (1 - np.exp(-1))),
        ),
    ],
)
def test_formula_independent(model, p, expected):
    assert hardening(model, [0.25], p)[0] == pytest.approx(expected)


def test_free_alpha_amplitude_redundancy():
    p = np.array([900, 0.003, 0.2, 300, 500, 6.0])
    q = p.copy()
    q[0] *= 0.3 / 0.7
    q[3:5] *= 0.7 / 0.3
    x = np.linspace(0, 1, 80)
    np.testing.assert_allclose(
        hardening("SwiftVoce", x, p, 0.3), hardening("SwiftVoce", x, q, 0.7)
    )
    with pytest.raises(ValueError):
        hardening("SwiftVoce", x, p, 1.0)


@pytest.mark.parametrize(
    "model,p",
    [
        ("Hollomon", [950, 0.18]),
        ("Swift", [950, 0.003, 0.18]),
        ("Voce", [300, 500, 6]),
        ("SwiftVoce", [950, 0.003, 0.18, 300, 500, 6]),
    ],
)
def test_parameter_recovery(model, p):
    x = np.linspace(0.0001, 1.5, 150)
    y = hardening(model, x, p)
    bounds = {k: (v * 1.08, v * 0.6, v * 1.5) for k, v in zip(PARAMETERS[model], p)}
    r = fit_hardening(model, x, y, np.ones(len(x)), bounds, multistart=2)
    assert r["status"] != "FAILED"
    np.testing.assert_allclose(list(r["parameters"].values()), p, rtol=2e-4)


@pytest.mark.parametrize("mode", ["engineering", "true_total"])
def test_elastic_conversion_recovery(tmp_path, mode):
    path = tmp_path / "input.xlsx"
    write_input(path, mode=mode)
    raw, c, _, _ = read_input(path)
    data, e, w, c = prepare_data(raw, c)
    assert e["E"] == pytest.approx(210000, rel=1e-12)
    valid = data.Used_For_Hardening_Fit
    np.testing.assert_allclose(
        data.loc[valid, "True_Stress"],
        950 * (0.002 + data.loc[valid, "Plastic_Strain"]) ** 0.18,
        rtol=1e-12,
    )
    assert len(data) == len(raw)


def test_engineering_requires_limit_and_preserves_tail(tmp_path):
    path = tmp_path / "input.xlsx"
    write_input(path, mode="engineering")
    raw, c, _, _ = read_input(path)
    with pytest.raises(InputError, match="Uniform_End"):
        prepare_data(raw, {**c, "Uniform_End_Strain": None})
    data, *_ = prepare_data(raw, {**c, "Uniform_End_Strain": 0.2})
    tail = data.Input_Strain_Fraction > 0.2
    assert tail.any() and len(data) == len(raw)
    assert data.loc[tail, "True_Stress"].isna().all()
    assert not data.loc[tail, "Used_For_Hardening_Fit"].any()


def test_plastic_cannot_identify_E():
    with pytest.raises(InputError, match="E cannot"):
        prepare_data(curve(), config(E_Mode="fit"))


def test_percent_conversion():
    raw = curve()
    reference = prepare_data(raw, config())[0]
    raw.Strain *= 100
    actual = prepare_data(raw, config(Strain_Unit="percent"))[0]
    np.testing.assert_allclose(actual.Plastic_Strain, reference.Plastic_Strain)


@pytest.mark.parametrize("bad", ["weight", "nan", "order", "duplicate"])
def test_input_rejections(bad):
    raw = curve()
    if bad == "weight":
        raw.loc[2, "Weight"] = -1
    if bad == "nan":
        raw.loc[2, "Stress"] = np.nan
    if bad == "order":
        raw = raw.iloc[::-1]
    if bad == "duplicate":
        raw.loc[2, "Strain"] = raw.loc[1, "Strain"]
    with pytest.raises(InputError):
        prepare_data(raw, config())


def test_disabled_rows_and_negative_eps_preserved():
    raw = curve()
    raw.loc[2, "Enabled"] = False
    raw.loc[2, "Stress"] = np.nan
    data, *_ = prepare_data(raw, config())
    assert len(data) == len(raw) and not data.loc[2, "Used_For_Hardening_Fit"]
    raw = curve()
    raw.Strain += raw.Stress / 210000
    raw.loc[-1] = [0.0, 100.0, 1.0, True]
    raw = raw.sort_index().reset_index(drop=True)
    data, *_ = prepare_data(raw, config(Input_Mode="true_total"))
    assert data.loc[0, "Plastic_Strain"] == pytest.approx(-100 / 210000)
    assert not data.loc[0, "Used_For_Hardening_Fit"]


def test_bad_bounds_and_failure():
    x = np.linspace(0.02, 0.4, 40)
    y = 900 * x**0.2
    with pytest.raises(ValueError, match="lower"):
        fit_hardening(
            "Hollomon", x, y, np.ones(40), {"K": (900, 0, 1000), "n": (0.2, 0.01, 1)}
        )
    r = fit_hardening("Hollomon", x, y, np.ones(40), multistart=1, max_nfev=1)
    assert r["status"] == "FAILED" and not r["trials"][0]["success"]


def test_bound_hit_disables_recommendation():
    x = np.linspace(0.02, 0.4, 40)
    y = 900 * x**0.2
    r = fit_hardening(
        "Hollomon",
        x,
        y,
        np.ones(40),
        {"K": (500, 100, 600), "n": (0.2, 0.01, 1)},
        multistart=2,
    )
    assert "PARAMETER_BOUNDARY_HIT" in r["warnings"]
    assert not r["eligible_for_recommendation"]


def test_reproducibility_and_power_fit():
    x = np.linspace(0.02, 0.4, 40)
    y = 950 * x**0.18
    w = np.ones(40)
    a = fit_hardening("Hollomon", x, y, w, multistart=3, seed=8)
    b = fit_hardening("Hollomon", x, y, w, multistart=3, seed=8)
    assert a == b
    proxy = equivalent_mmc_power(x, y, w)
    assert proxy["A"] == pytest.approx(950) and proxy["n"] == pytest.approx(0.18)
    assert proxy["candidate_ready"]
    assert not equivalent_mmc_power(x, np.full(40, 500.0), w)["candidate_ready"]


def test_excel_roundtrip_and_formula_rejection(tmp_path):
    raw = curve()[["Weight", "Enabled", "Stress", "Strain"]]
    path = tmp_path / "in.xlsx"
    write_input(path, raw=raw)
    result, *_ = read_input(path)
    np.testing.assert_allclose(result.Strain, raw.Strain)
    np.testing.assert_allclose(result.Stress, raw.Stress)
    wb = load_workbook(path)
    wb["Stress_Strain"]["A2"] = "=1+1"
    wb.save(path)
    with pytest.raises(InputError, match="formulas"):
        read_input(path)


def test_full_output_and_no_transfer(tmp_path):
    path = tmp_path / "input.xlsx"
    write_input(
        path,
        raw=curve(),
        settings={
            "Multi_Start_Count": 2,
            "Max_Function_Evaluations": 1200,
            "MMC_Max": 0.5,
        },
    )
    output = tmp_path / "output"
    result = run(path, output)
    for name in [
        "Hardening_Fit_Results.xlsx",
        "Hardening_Comparison.png",
        "Hardening_Residuals.png",
        "Hardening_Fit_Report.md",
        "MMC_AN_Candidate.json",
    ]:
        assert (output / name).stat().st_size > 100
    assert result["MMC_AN"]["automatic_transfer"] is False
    assert result["MMC_AN"]["candidate_ready"] is False
    assert (
        result["MMC_AN"]["interval_warning"]
        == "REQUESTED_INTERVAL_EXCEEDS_OBSERVATIONS"
    )
    wb = load_workbook(output / "Hardening_Fit_Results.xlsx", data_only=True)
    assert wb["Raw_Input"].max_row == 41
    assert len(list(wb["Model_Comparison"].values)) == 5
    saved = json.loads((output / "Hardening_Results.json").read_text(encoding="utf-8"))
    assert saved["metadata"]["input_sha256"] == result["metadata"]["input_sha256"]
    assert main(["fit", "--input", str(path), "--output", str(output)]) == 2


def test_mmc_source_extrapolation_not_approved(tmp_path):
    path = tmp_path / "in.xlsx"
    write_input(
        path,
        raw=curve(),
        settings={
            "Multi_Start_Count": 1,
            "Max_Function_Evaluations": 800,
            "Plastic_Min": 0.1,
            "MMC_AN_Source": "Hollomon",
        },
    )
    result = run(path, tmp_path / "out")
    assert (
        result["MMC_AN"]["extrapolation_warning"]
        == "SOURCE_MODEL_OUTSIDE_HARDENING_FIT_INTERVAL"
    )
    assert not result["MMC_AN"]["candidate_ready"]

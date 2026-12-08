from pathlib import Path
import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook

from auto_select_loading import select_loading, prepare_auto_input
from mmc_data import InputError, file_hash


def frame():
    x = np.r_[0.0, 0.0, np.linspace(0.001, 0.5, 80)]
    return pd.DataFrame(
        dict(
            Time=np.arange(len(x), dtype=float),
            EPS=x,
            Sigma_eq=300 + 500 * x,
            Alive=True,
            In_Declared_Window=True,
        )
    )


def test_single_contiguous_interval_preserves_source():
    raw = frame()
    before = raw.copy(deep=True)
    mask, reasons, audit = select_loading(raw, 0.02, 0.4)
    assert audit["numerical_window_accepted"]
    assert audit["stop_reason"] == "REQUESTED_PLASTIC_MAX_REACHED"
    assert np.all(np.diff(np.flatnonzero(mask)) == 1)
    assert mask.sum() == ((raw.EPS >= 0.02) & (raw.EPS <= 0.4)).sum()
    pd.testing.assert_frame_equal(raw, before)
    assert not audit["physical_undamaged_state_verified"]


@pytest.mark.parametrize(
    "cause", ["stress", "rollback", "plateau", "invalid", "deleted", "window"]
)
def test_does_not_resume_after_stop(cause):
    raw = frame()
    if cause == "stress":
        raw.loc[30, "Sigma_eq"] = 10.0
    if cause == "rollback":
        raw.loc[30, "EPS"] = 0.01
    if cause == "plateau":
        raw.loc[30, "EPS"] = raw.loc[29, "EPS"]
    if cause == "invalid":
        raw.loc[30, "Sigma_eq"] = np.nan
    if cause == "deleted":
        raw.loc[30, "Alive"] = False
    if cause == "window":
        raw.loc[30, "In_Declared_Window"] = False
    selected, _, audit = select_loading(raw, 0.02, 0.4)
    assert selected[29] and not selected[30:].any()
    assert audit["stop_source_row"] == 30


def test_positive_stress_jump_is_not_removed():
    raw = frame()
    raw.loc[30:, "Sigma_eq"] += 500.0
    selected, _, audit = select_loading(raw, 0.02, 0.4)
    assert selected[30] and selected[31]
    assert audit["stop_reason"] == "REQUESTED_PLASTIC_MAX_REACHED"


def test_missing_alive_is_not_guessed():
    with pytest.raises(InputError, match="Alive"):
        select_loading(frame().drop(columns="Alive"), 0.02, 0.4)


def test_insufficient_segment_is_not_accepted():
    raw = frame()
    raw.loc[7, "Alive"] = False
    _, _, audit = select_loading(raw, 0.02, 0.4)
    assert not audit["numerical_window_accepted"]


def test_workbook_rows_preserved_and_source_unchanged(tmp_path, synthetic_loading_book):
    source = synthetic_loading_book
    before = file_hash(source)
    destination, audit = prepare_auto_input(source, tmp_path / "selection")
    assert file_hash(source) == before
    old = load_workbook(source, data_only=True)
    new = load_workbook(destination, data_only=True)
    assert old["Stress_Strain"].max_row == new["Stress_Strain"].max_row
    for a, b in zip(
        list(old["Stress_Strain"].values)[1:], list(new["Stress_Strain"].values)[1:]
    ):
        np.testing.assert_allclose(a[:3], b[:3], rtol=1e-14, atol=1e-16, equal_nan=True)
    assert (
        sum(row[3] is True for row in list(new["Stress_Strain"].values)[1:])
        == audit["selected_count"]
    )
    from mmc_hardening import read_input, prepare_data

    raw, settings, _, _ = read_input(destination)
    prepared, *_ = prepare_data(raw, settings)
    assert prepared.Used_For_Hardening_Fit.sum() == audit["selected_count"]

import json
from pathlib import Path

import pytest
from openpyxl import load_workbook

from run_local_calibration import prepare_mmc, main, ExcelReader


def test_parameter_handoff(tmp_path, synthetic_handoff):
    HARDENING, DEFAULT_FRACTURE_HISTORY = synthetic_handoff
    candidate = json.loads(HARDENING.read_text(encoding="utf-8"))["MMC_AN"]
    path = prepare_mmc(HARDENING, DEFAULT_FRACTURE_HISTORY, tmp_path / "out")
    result = ExcelReader(path).load()
    assert result.material.A == pytest.approx(candidate["A"], rel=1e-14)
    assert result.material.n == pytest.approx(candidate["n"], rel=1e-14)
    assert len(result.data) == 6


def test_reject_failed_an_gate(tmp_path, synthetic_handoff):
    HARDENING, DEFAULT_FRACTURE_HISTORY = synthetic_handoff
    payload = json.loads(HARDENING.read_text(encoding="utf-8"))
    payload["MMC_AN"]["candidate_ready"] = False
    source = tmp_path / "hardening.json"
    source.write_text(json.dumps(payload), encoding="utf-8")
    with pytest.raises(ValueError, match="did not pass"):
        prepare_mmc(source, DEFAULT_FRACTURE_HISTORY, tmp_path / "out")
    assert not (tmp_path / "out").exists()


def test_reject_mismatched_fracture_observation(tmp_path, synthetic_handoff):
    HARDENING, DEFAULT_FRACTURE_HISTORY = synthetic_handoff
    wb = load_workbook(DEFAULT_FRACTURE_HISTORY)
    wb["Fracture_Data"].cell(2, 4).value = 123.0
    path = tmp_path / "changed.xlsx"
    wb.save(path)
    with pytest.raises(AssertionError):
        prepare_mmc(HARDENING, path, tmp_path / "out")
    assert not (tmp_path / "out").exists()


def test_unreviewed_flachzug_does_not_fit(tmp_path, synthetic_loading_book):
    assert (
        main(
            [
                "hardening",
                "--input",
                str(synthetic_loading_book),
                "--output",
                str(tmp_path / "out"),
            ]
        )
        == 2
    )
    assert not (tmp_path / "out").exists()

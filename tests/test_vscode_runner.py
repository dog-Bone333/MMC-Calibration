import json
from pathlib import Path

import pytest
import run_vscode as runner


@pytest.fixture
def setup(tmp_path, monkeypatch):
    source = tmp_path / "input.xlsx"
    source.write_bytes(b"reviewed workbook")
    monkeypatch.setattr(runner, "HERE", tmp_path)
    monkeypatch.setattr(runner, "INPUT", source)
    monkeypatch.setattr(runner, "STATE", tmp_path / "latest.json")
    monkeypatch.setattr(runner, "AUTO_SELECT_LOADING", False)
    calls = []

    def fake_main(args):
        calls.append(args)
        out = Path(args[args.index("--output") + 1])
        out.mkdir(parents=True)
        (out / "Hardening_Results.json").write_text(
            '{"MMC_AN": {"candidate_ready": true}}'
        )
        return 0

    monkeypatch.setattr(runner.calibration, "main", fake_main)
    return source, calls


def test_mmc_needs_prior_hardening(setup):
    with pytest.raises(ValueError, match="first"):
        runner.run("mmc")


def test_latest_result_is_used(setup):
    source, calls = setup
    assert runner.run("hardening") == 0
    state = json.loads(runner.STATE.read_text())
    assert runner.run("mmc") == 0
    assert calls[-1][calls[-1].index("--hardening-results") + 1] == state["results"]
    source.write_bytes(b"edited workbook")
    with pytest.raises(ValueError, match="input has changed"):
        runner.run("mmc")


def test_failed_attempt_does_not_fall_back(setup, monkeypatch):
    assert runner.run("hardening") == 0
    monkeypatch.setattr(runner.calibration, "main", lambda args: 2)
    assert runner.run("hardening") == 2
    with pytest.raises(ValueError, match="Latest hardening"):
        runner.run("mmc")


def test_modified_results_rejected(setup):
    assert runner.run("hardening") == 0
    state = json.loads(runner.STATE.read_text())
    Path(state["results"]).write_text("changed")
    with pytest.raises(ValueError, match="result has changed"):
        runner.run("mmc")


def test_configured_paths_from_another_working_directory(setup, tmp_path, monkeypatch):
    source, calls = setup
    output = tmp_path / "custom results"
    fractures = tmp_path / "custom fractures.xlsx"
    outside = tmp_path / "different working directory"
    outside.mkdir()
    monkeypatch.chdir(outside)
    options = dict(
        input_path=source,
        output_root=output,
        fracture_history=fractures,
        auto_select=False,
    )
    assert runner.run("hardening", **options) == 0
    assert (output / "Latest_Hardening_Run.json").exists()
    assert runner.run("mmc", **options) == 0
    assert calls[-1][calls[-1].index("--fracture-history") + 1] == str(fractures)
    assert Path(calls[-1][calls[-1].index("--output") + 1]).parent == output


def test_extract_uses_configured_points(setup, tmp_path, monkeypatch):
    import mmc_stress_strain

    calls = []
    monkeypatch.setattr(mmc_stress_strain, "main", lambda args: calls.append(args) or 0)
    points = tmp_path / "selected points.xlsx"
    assert (
        runner.run("extract", read_points=points, output_root=tmp_path / "results") == 0
    )
    assert calls[0][calls[0].index("--input") + 1] == str(points)


def test_automatic_path_records_audit(setup, synthetic_loading_book, tmp_path):
    output = tmp_path / "auto results"
    assert (
        runner.run(
            "hardening",
            input_path=synthetic_loading_book,
            output_root=output,
            auto_select=True,
        )
        == 0
    )
    state = json.loads((output / "Latest_Hardening_Run.json").read_text())
    assert state["auto_selection"]["selected_count"] >= 8
    assert not state["auto_selection"]["physical_undamaged_state_verified"]
    payload = json.loads(Path(state["results"]).read_text(encoding="utf-8"))
    assert payload["metadata"]["automatic_loading_selection"] == state["auto_selection"]

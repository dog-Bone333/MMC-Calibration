"""Synthetic fixtures: public tests never require DP590 result files."""

import json

import numpy as np
import pandas as pd
import pytest
from openpyxl import load_workbook

from mmc_data import add_sheet
from mmc_hardening import write_input


@pytest.fixture
def synthetic_loading_book(tmp_path):
    eps = np.r_[0.0, 0.0, np.linspace(0.001, 0.5, 80)]
    stress = 950 * (0.002 + eps) ** 0.18
    raw = pd.DataFrame(dict(Strain=eps, Stress=stress, Weight=1.0, Enabled=False))
    source = tmp_path / "synthetic_loading.xlsx"
    write_input(
        source,
        raw,
        dict(
            Plastic_Min=0.02,
            Plastic_Max=0.4,
            MMC_Min=0.02,
            MMC_Max=0.4,
            Demonstration_Data=True,
        ),
    )
    history = pd.DataFrame(
        dict(
            Case="SYNTHETIC",
            Element_ID=42,
            Layer=1,
            Time=np.arange(len(eps), dtype=float),
            EPS=eps,
            Sigma_eq=stress,
            Alive=True,
            In_Declared_Window=True,
        )
    )
    wb = load_workbook(source)
    add_sheet(
        wb, "Source_History", list(history), history.itertuples(index=False, name=None)
    )
    wb.save(source)
    return source


@pytest.fixture
def synthetic_handoff(tmp_path):
    hard = tmp_path / "hardening.json"
    hard.write_text(
        json.dumps(
            dict(MMC_AN=dict(candidate_ready=True, A=950.0, n=0.18, Stress_Unit="MPa"))
        ),
        encoding="utf-8",
    )
    data = pd.DataFrame(
        dict(
            Case=["Scherzug", "Shear45", "Flachzug", "FlachR20", "Kerbzug", "punch"],
            Eta_avg=[0.1, 0.25, 1 / 3, 0.4, 0.5, 2 / 3],
            Lode_avg=[0.0, 0.5, 1.0, 0.7, 0.3, -1.0],
            Fracture_Strain=[0.8, 0.7, 0.65, 0.6, 0.5, 0.8],
            Weight=1.0,
            Enabled=True,
        )
    )
    summary = data.rename(columns={"Fracture_Strain": "Fracture_Strain_Proxy"}).copy()
    summary["Status"] = "CALCULATED"
    summary["MMC_Mode_A_Candidate"] = True
    history = tmp_path / "synthetic_fracture.xlsx"
    with pd.ExcelWriter(history, engine="openpyxl") as writer:
        data.to_excel(writer, sheet_name="Fracture_Data", index=False)
        summary.to_excel(writer, sheet_name="Summary", index=False)
    return hard, history

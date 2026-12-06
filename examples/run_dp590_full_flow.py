"""Run the existing offline DP590 calibration tools, without a solver or card edits.

Supply --source-root, --card and a fresh --output directory.
The only selected points are the previously audited center-candidate dataset.
"""

from pathlib import Path
import argparse
import importlib.metadata
import json
import platform
import sys

PROJECT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(PROJECT))


def offline(event, args):
    if event in ("socket.connect", "socket.getaddrinfo"):
        raise RuntimeError("NETWORK_DISABLED_FOR_FULL_FLOW_CHECK")


sys.addaudithook(offline)

import numpy as np
import pandas as pd
from openpyxl import load_workbook
from mmc_data import Material, FitSettings, file_hash, write_input, ExcelReader
from mmc_hardening import write_input as write_hardening, run as fit_hardening
from mmc_d3plot import write_template, main as read_main
from mmc_run import run as fit_mmc


def curve_from_card(path):
    lines = path.read_text(encoding="utf-8").splitlines()
    start = next(
        i + 2
        for i, line in enumerate(lines[:-2])
        if line.strip() == "*DEFINE_CURVE_TITLE"
        and lines[i + 2].split()[0] == "89010041"
    )
    points = []
    for line in lines[start + 1 :]:
        if line.startswith("*"):
            break
        if not line.strip() or line.startswith("$"):
            continue
        values = line.split()
        if len(values) != 2:
            raise ValueError("Unexpected hardening curve row")
        points.append(tuple(map(float, values)))
    return np.asarray(points)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--source-root",
        type=Path,
        required=True,
        help="Existing DP590 project containing res/ and audited selections",
    )
    parser.add_argument(
        "--card",
        type=Path,
        required=True,
        help="DP590 material card containing curve 89010041",
    )
    parser.add_argument("--output", type=Path, required=True)
    args = parser.parse_args()
    SOURCE = args.source_root.resolve()
    CARD = args.card.resolve()
    out = args.output.resolve()
    out.mkdir(parents=True, exist_ok=False)
    inputs = out / "inputs"
    inputs.mkdir()
    stages = []

    def save(name, value):
        (out / name).write_text(
            json.dumps(value, ensure_ascii=False, indent=2, allow_nan=False),
            encoding="utf-8",
        )

    def stage(name):
        stages.append(name)
        save("Progress.json", dict(completed=stages))
        print("PASS:", name, flush=True)

    selections = SOURCE / "runs/mmc_center_region_refit/center_candidate_dataset.csv"
    frozen = pd.read_csv(selections)
    assert set(frozen.case) == {
        "Scherzug",
        "Shear45",
        "Flachzug",
        "FlachR20",
        "Kerbzug",
        "punch",
    }
    protected = [CARD, SOURCE / "DP590.k", selections]
    for case in frozen.case:
        folder = SOURCE / "res" / case
        protected.extend(sorted(folder.glob("d3plot*")))
        protected.append(folder / "d3hsp")
    protected = [p for p in protected if p.is_file()]
    before = {str(p): file_hash(p) for p in protected}
    save("Source_Hashes_Before.json", before)
    code_hashes = {p.name: file_hash(p) for p in (PROJECT / "standalone").glob("*.py")}
    curve = curve_from_card(CARD)
    np.testing.assert_array_equal(curve, curve_from_card(SOURCE / "DP590.k"))
    assert any(
        "210000." in line and "0.3" in line for line in CARD.read_text().splitlines()
    )
    stage("Source cards have identical hardening curve; source hashes saved")

    hard_input = inputs / "DP590_Hardening_Input.xlsx"
    write_hardening(
        hard_input,
        raw=pd.DataFrame(curve, columns=["Strain", "Stress"]).assign(
            Weight=1.0, Enabled=True
        ),
        settings=dict(
            Material_Name="DP590_CARD_CURVE_CHECK",
            E=210000.0,
            Nu=0.3,
            Plastic_Min=0.0,
            Plastic_Max=1.0,
            MMC_Min=0.02,
            MMC_Max=1.0,
            Plot_Plastic_Max=1.2,
            Demonstration_Data=False,
        ),
    )
    hard = fit_hardening(hard_input, out / "01_hardening")
    proxy = hard["MMC_AN"]
    assert proxy["candidate_ready"] and proxy["source"] == "raw_data"
    assert proxy["effective_interval"] == [0.02, 1.0]
    stage("Four hardening models fitted and MMC A/n approximation gate passed")

    points = inputs / "DP590_Read_Points.xlsx"
    write_template(points)
    wb = load_workbook(points)
    for i, row in enumerate(frozen.itertuples(index=False), 2):
        folder = SOURCE / "res" / row.case
        values = [
            row.case,
            str(folder / "d3plot"),
            str(folder / "d3hsp"),
            int(row.element),
            int(row.layer) + 1,
            "OWN_DELETION",
            None,
        ]
        for j, value in enumerate(values, 1):
            wb["Points"].cell(i, j).value = value
    wb.save(points)
    assert (
        read_main(
            [
                "extract",
                "--input",
                str(points),
                "--output",
                str(out / "02_histories"),
                "--calculate",
            ]
        )
        == 0
    )
    history_book = out / "02_histories/history_calculation/MMC_History_Results.xlsx"
    summary = pd.read_excel(history_book, sheet_name="Summary")
    candidates = pd.read_excel(history_book, sheet_name="Fracture_Data")
    assert len(summary) == len(candidates) == 6
    assert summary.Status.eq("CALCULATED").all() and summary.MMC_Mode_A_Candidate.all()
    np.testing.assert_allclose(summary.Eta_Plastic_Coverage, 1.0, atol=1e-12)
    np.testing.assert_allclose(summary.Lode_Plastic_Coverage, 1.0, atol=1e-12)
    audit = json.loads(
        (out / "02_histories/D3plot_Extraction_Audit.json").read_text(encoding="utf-8")
    )
    for record in audit["cases"]:
        assert record["own_deletion"] is not None
        assert record["d3hsp_status"] == "CONSISTENT_WITH_D3PLOT_TIME_BRACKET"
    comparisons = []
    for row in frozen.itertuples(index=False):
        actual = summary.loc[summary.Case.eq(row.case)].iloc[0]
        diff = np.array(
            [
                actual.Eta_avg - row.eta,
                actual.Lode_avg - row.lode,
                actual.Fracture_Strain_Proxy - row.eps_proxy,
            ]
        )
        assert np.max(abs(diff)) < 1e-9
        record = next(r for r in audit["cases"] if r["Case"] == row.case)
        comparisons.append(
            dict(
                Case=row.case,
                Element=int(row.element),
                Stored_Layer=int(row.layer) + 1,
                Eta_avg=float(actual.Eta_avg),
                Lode_avg=float(actual.Lode_avg),
                EPS_Proxy=float(actual.Fracture_Strain_Proxy),
                Previous_Alive_Time=record["own_deletion"]["previous_time"],
                Own_Deletion_Time=record["own_deletion"]["time"],
                First_Shell_Deletion_Time=record["first_shell_deletion"]["time"],
                Historical_Max_Difference=float(np.max(abs(diff))),
            )
        )
    pd.DataFrame(comparisons).to_csv(out / "DP590_Fracture_Data.csv", index=False)
    stage(
        "Six d3plot histories extracted, deletion confirmed, weighted averages reproduced"
    )

    # Explicit data handoff authorized for this demonstration; no production input edited.
    material = Material(
        "DP590_SIMULATION_PROXY_FULL_FLOW", proxy["A"], proxy["n"], "MPa"
    )
    mmc_input = inputs / "DP590_MMC_Input.xlsx"
    write_input(
        mmc_input,
        candidates.itertuples(index=False, name=None),
        material,
        FitSettings(Demonstration_Data=False, Multi_Start_Count=8, Random_Seed=42),
    )
    loaded = ExcelReader(mmc_input).load()
    assert abs(loaded.material.A - proxy["A"]) < 1e-10
    assert abs(loaded.material.n - proxy["n"]) < 1e-14
    fit_mmc(loaded, out / "03_mmc")
    fit = json.loads((out / "03_mmc/MMC_Fit_Metadata.json").read_text(encoding="utf-8"))
    assert fit["diagnostics"]["converged"]
    pred = pd.read_excel(out / "03_mmc/MMC_Fit_Results.xlsx", sheet_name="Prediction")
    assert len(pred) == 6 and pred.Used_In_Fit.all()
    pred.to_csv(out / "DP590_MMC_Predictions.csv", index=False)
    for name in [
        "MMC_Surface.html",
        "MMC_Surface.png",
        "MMC_Plane_Stress.png",
        "MMC_Residuals.png",
        "MMC_Fit_Results.xlsx",
        "MMC_Fit_Report.md",
    ]:
        assert (out / "03_mmc" / name).stat().st_size > 100
    stage(
        "New A/n passed through Excel into MMC fit; plots, surface and reports exported"
    )

    after = {path: file_hash(Path(path)) for path in before}
    assert before == after
    stage("All original source files unchanged")
    report = dict(
        status=(
            "PIPELINE_PASSED_WITH_FIT_WARNINGS"
            if fit["warnings"]
            else "PIPELINE_PASSED"
        ),
        stages=stages,
        source_cards_have_identical_curve=True,
        curve_id=89010041,
        elastic_source="MAT24_FIXED_NOT_FITTED",
        hardening=hard["comparison"],
        mmc_an=proxy,
        fracture_data=comparisons,
        mmc_fit={
            k: fit[k]
            for k in ["status", "parameters", "statistics", "warnings", "diagnostics"]
        },
        source_hashes_before=before,
        source_hashes_after=after,
        code_hashes=code_hashes,
        handoff=dict(
            source=str(out / "01_hardening/MMC_AN_Candidate.json"),
            destination=str(mmc_input),
            A=proxy["A"],
            n=proxy["n"],
            only_new_demonstration_input=True,
        ),
        python=sys.executable,
        python_version=platform.python_version(),
        dependencies={
            n: importlib.metadata.version(n)
            for n in [
                "numpy",
                "scipy",
                "pandas",
                "openpyxl",
                "matplotlib",
                "plotly",
                "lasso-python",
            ]
        },
        offline=True,
        solver_run=False,
        material_cards_modified=False,
        experimental_elastic_data_available=False,
        interpretation="Software pipeline check with simulated deletion proxies, not independent material validation",
    )
    save("DP590_Full_Flow_Audit.json", report)
    lines = [
        "# DP590 全流程运行检查",
        "",
        "结果：程序流程已跑通，MMC 拟合存在残差警告。所有数据为既有材料卡与仿真结果，本报告不构成独立材料试验验证。",
        "",
        "## 流程与输入",
        "",
        "既有 MAT24 曲线 → 四种强化模型标定 → 独立幂律 A/n → 六工况 d3plot 选点历史 → 塑性应变增量加权平均 → Excel 传递 → 三维 MMC 拟合及平面应力曲线。",
        "",
        f"输出目录：`{out}`。只复用现有程序，未启动 LS-DYNA，未修改材料卡或既有标定输入。",
        "",
        f"材料曲线：`{CARD}` 的 89010041；与 `GISSMO_Agent_v1/DP590.k` 的该曲线逐点一致。E=210000 MPa、ν=0.3 来自 MAT24 固定输入，未用塑性曲线识别弹性参数。",
        "",
        f"断裂结果：`{SOURCE / 'res'}` 六工况；沿用 `center_candidate_dataset.csv` 选点。未混用 `DP590/sample/punch` 的另一版计算。",
        "",
        "## 塑性强化与 A/n",
        "",
        "共同拟合区间 EPS=0～1；Hollomon 在 EPS=0 无法表示有限初始屈服，所以这张表不表示它在单独强化段同样差。Swift–Voce 的 α=0.5 固定，不是被识别的物理比例。",
        "",
        "| 模型 | RMSE / MPa | 最大相对误差 | 诊断 |",
        "|---|---:|---:|---|",
    ]
    for model in hard["comparison"]["models"]:
        stats = model.get("statistics", {})
        lines.append(
            f"| {model['model']} | {stats.get('RMSE', float('nan')):.6g} | {stats.get('Max_Relative_Error', float('nan')):.2%} | {model['status']} |"
        )
    lines += [
        "",
        "![硬化模型比较](01_hardening/Hardening_Comparison.png)",
        "",
        f"供标准 MMC 使用的独立幂律近似来自原材料曲线 EPS=0.02～1：A={proxy['A']:.12g} MPa、n={proxy['n']:.12g}，最大近似误差 {proxy['maximum_relative_error']:.3%}。本次明确将此结果传入新的演示输入表；没有把 Swift–Voce 参数直接替代为 A/n。",
        "",
        "## 六工况断裂观测",
        "",
        "使用各选中单元自身删除前最后有效状态，按同一存储层的塑性应变增量梯形积分。完整历史独立保留；中心单元的积分可包含全模型其他单元先删除后的应力重分布。",
        "",
        "| 工况 | 单元 | 存储层（从1开始） | 平均 η | 平均 Lode | 删除前 EPS 代理值 |",
        "|---|---:|---:|---:|---:|---:|",
    ]
    for r in comparisons:
        lines.append(
            f"| {r['Case']} | {r['Element']} | {r['Stored_Layer']} | {r['Eta_avg']:.8f} | {r['Lode_avg']:.8f} | {r['EPS_Proxy']:.8f} |"
        )
    lines += [
        "",
        "六个点都确认有单元删除，d3hsp 时间与 d3plot 删除区间一致。η/Lode 的塑性增量覆盖率均为100%，与既有审计均值之差小于1e-9。壳模型5个厚度积分点仅保存3层，实际触发层未知；以上均为删除前应变代理值。",
        "",
        "## MMC 拟合结果",
        "",
        f"c1={fit['parameters'][0]:.12g}，c2={fit['parameters'][1]:.12g} MPa，c3={fit['parameters'][2]:.12g}。固定随机种子42，多初值8次，绝对应变误差最小二乘，六工况等权。",
        "",
        f"RMSE={fit['statistics']['RMSE']:.8g}；目标函数={fit['statistics']['Objective_Function']:.8g}；状态={fit['status']}。",
        "",
        "| 工况 | 观测 EPS 代理值 | MMC 预测 | 有符号相对误差 |",
        "|---|---:|---:|---:|",
    ]
    for row in pred.itertuples(index=False):
        lines.append(
            f"| {row.Case} | {row.Observed_Strain:.8f} | {row.Predicted_Strain:.8f} | {row.Relative_Error:.2%} |"
        )
    lines += [
        "",
        "![MMC 曲面](03_mmc/MMC_Surface.png)",
        "",
        "[可旋转的离线三维曲面](03_mmc/MMC_Surface.html)",
        "",
        "![平面应力曲线](03_mmc/MMC_Plane_Stress.png)",
        "",
        "## 尚未解决的问题",
        "",
        "- MMC 残差超过20%的警告仍保留，程序完成不等于拟合精度已经满足工程要求。",
        "- Scherzug/Shear45 中心点在其他单元先删除后发生应力重分布；未为了减小拟合残差删除有效历史。",
        "- 六点来源于仿真，不是独立实验；平均应力状态拟合也不等价于全路径损伤积分。",
        "- 没有独立 DP590 弹性段试验输入，本次未验证真实试验的 E 识别。工程应力转换入口此前仅通过合成数据检查。",
        "- 本次未运行六工况新仿真，未计算新的载荷—位移误差、DTW 或 GISSMO 验证目标函数。",
        "",
        f"源文件保护：{len(before)} 个源文件运行前后 SHA-256 全部一致；代码版本、依赖和 A/n 传递记录见 [完整审计](DP590_Full_Flow_Audit.json)。",
        "",
        "后续建议：先检查 PUNCH 与剪切中心的加载路径、积分层代表性及断裂观测来源，再决定是否更改模型或补充实验。不能仅凭本次残差自动调整材料参数。",
    ]
    (out / "DP590_Full_Flow_Report.md").write_text(
        "\n".join(lines) + "\n", encoding="utf-8"
    )
    print("RESULT", report["status"], flush=True)
    print("OUTPUT", out, flush=True)
    print(
        pred[
            ["Case", "Observed_Strain", "Predicted_Strain", "Relative_Error"]
        ].to_string(index=False),
        flush=True,
    )


if __name__ == "__main__":
    main()

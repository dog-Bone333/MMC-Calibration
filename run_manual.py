"""直接运行的 DP590 示例入口；只需修改下方步骤和数据路径。"""

from pathlib import Path

from run_vscode import run

# 每次执行一个步骤：extract → hardening → mmc。
STEP = "hardening"
BASE = Path(__file__).resolve().parent

# 可改成绝对路径，例如 Path(r"D:\MMC_Data\Flachzug_Hardening_Input.xlsx")。
HARDENING_INPUT = BASE / "input" / "Flachzug_Hardening_Input.xlsx"
READ_POINTS = BASE / "input" / "Read_Points_Flachzug.xlsx"
FRACTURE_HISTORY = BASE / "input" / "MMC_History_Results.xlsx"
OUTPUT_ROOT = BASE / "output"

# 自动模式仅适用于含 Source_History 的单点提取表。
# 工程应力应变或手工提供的曲线使用 False，并在表中设置 Enabled。
AUTO_SELECT_LOADING = True


def main():
    try:
        code = run(
            STEP,
            input_path=HARDENING_INPUT,
            read_points=READ_POINTS,
            fracture_history=FRACTURE_HISTORY,
            output_root=OUTPUT_ROOT,
            auto_select=AUTO_SELECT_LOADING,
        )
    except Exception as exc:
        print("运行停止：", exc)
        return 2
    print("运行完成，请查看输出目录。" if code == 0 else "未通过，请检查终端及报告。")
    return code


if __name__ == "__main__":
    raise SystemExit(main())

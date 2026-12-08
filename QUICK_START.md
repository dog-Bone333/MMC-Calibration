# 不需要 workspace 的运行方法

将仓库的 Python 文件放在同一个文件夹，使用已有的 Python 环境即可。程序不依赖 Codex、GitHub 登录或 `.code-workspace`；计算时无需联网，也不安装本项目。

环境需要已有 NumPy、SciPy、pandas、openpyxl、matplotlib、Plotly；读取 d3plot 另需 lasso-python（导入名 `lasso`）。如果公司环境缺少这些库，只有脚本不能运行，需使用公司批准的已有环境。不要混用不同 Python 环境的 site-packages。

## 1. 修改 `run_manual.py`

在 VS Code 打开此文件，选择已有的 Python 解释器。修改文件顶部：

| 配置 | 填写内容 |
|---|---|
| `STEP` | `extract`、`hardening` 或 `mmc`，每次执行一个步骤 |
| `HARDENING_INPUT` | Flachzug 局部应力—塑性应变输入表 |
| `READ_POINTS` | 手动指定 d3plot 路径、单元和存储层的表 |
| `FRACTURE_HISTORY` | 六工况已审核的 `MMC_History_Results.xlsx` |
| `OUTPUT_ROOT` | 新结果保存目录，三个步骤使用同一目录 |
| `AUTO_SELECT_LOADING` | `True` 自动选择连续塑性加载候选段；`False` 使用表中 Enabled |

默认数据路径在代码目录的 `input` 文件夹下，也可填写 `Path(r"D:\MMC_Data\文件名.xlsx")`。实际有限元数据及已审核结果不包含在仓库中，需要自行提供。

点击 **Run Python File**，或者在代码目录运行 `python run_manual.py`。无需创建 workspace。

## 2. 提取 Flachzug 曲线

先按照 [数据指南](DATA_GUIDE.md) 生成并填写选点表：

```text
python mmc_d3plot.py template --output Read_Points_Flachzug.xlsx
```

将 `READ_POINTS` 指向该表，设置 `STEP = "extract"` 后运行。此入口使用 MPa，要求原模型应力单位确为 MPa。选点由你指定，程序不会自动猜测临界位置。

输出在 `output/extract_时间戳/stress_strain/`。找到所选材料点的 `Point_001_Hardening_Input.xlsx`，将 `HARDENING_INPUT` 指向它，或者复制并改名到自己的输入目录。提取步骤不会覆盖之前的硬化输入表。

这仍是有限元输出的局部等效应力—EPS 曲线，不是拟合曲线，也不是工程应力—应变曲线；仅凭它不能识别弹性模量 E。

## 3. 标定强化模型及 A/n

设置 `STEP = "hardening"` 后运行。自动模式要求输入表含同一单元、同一存储层的 `Source_History`，并有 Alive 和声明的时间窗证据。

程序在 Settings 的 `Plastic_Min`～`Plastic_Max` 内，选择最初连续加载段。遇到删除、声明窗口结束、无效值、EPS 回退或停滞、等效应力下降等情况停止，不越过停止点搜索更好拟合段。所有原始行和原文件保留；选择结果另存一份，包含截止原因及逐行标记。

自动模式会在新副本中重设 Enabled。因此，如果你希望手动排除某些行，请使用 `AUTO_SELECT_LOADING = False`。手工提供的工程曲线也应使用 False，并按数据指南填写均匀变形截止点等设置。

自动截取只提供加载候选段，**不能证明材料尚未损伤**。它不修改断裂状态的三轴度平均规则，也不删除原始历史中的有效跳变。

输出包括四种强化模型比较、图表、报告及 `Hardening_Results.json`。只有 A/n 数值近似通过现有门槛，才记录可供下一步使用的结果。失败后不会回退使用旧 A/n；修改硬化输入或结果文件后，必须重新运行硬化步骤。

## 4. 拟合六工况 MMC

Flachzug 在此用于确定 A/n。**单个 Flachzug 点不足以标定完整 MMC 断裂曲面**，本入口还需要此前审核的六工况断裂数据。

如果尚未提取六工况历史，按数据指南填写六工况选点表后运行：

```text
python mmc_d3plot.py extract --input Read_Points.xlsx --calculate --output output/history_01
```

审核输出中的断裂确认、平均应力状态及代理应变，再将 `FRACTURE_HISTORY` 指向生成的 `MMC_History_Results.xlsx`。表需包含 Fracture_Data 与 Summary。

设置 `STEP = "mmc"` 后运行。该衔接入口专用于当前 DP590 六工况（Scherzug、Shear45、Flachzug、FlachR20、Kerbzug、punch），检查六组数据与 Summary 一致、候选有效，并继承最近通过门槛的 A/n。

输出在 `output/mmc_时间戳/`：衔接输入、来源哈希及 `fit/` 下的 MMC 图表和报告。优化器完成不等于材料模型已经可靠；仍需查看边界、残差、可辨识性和应力状态覆盖警告。

其他材料或不同工况集请使用通用的 `mmc_hardening.py` 和 `mmc_run.py` 接口，按数据指南准备输入。不要仅改名套用 DP590 六工况入口。

本流程只读取结果和进行数值拟合，不运行 LS-DYNA，不修改材料卡。由仿真输出拟合得到的结果属于本构响应复现，不能作为独立材料试验验证。

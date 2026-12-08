# 如何提供数据与运行 MMC 标定

只想在 VS Code 中直接运行：先看 [独立运行指南](QUICK_START.md)，配置 `run_manual.py`。

你需要提供两类数据：**应力—应变曲线**和**多个断裂工况的观测**。A、n 由硬化模块计算；d3plot 只提供文件路径还不够，需要明确单元与存储层。首次使用可按下面三个步骤完成。

代码放在同一文件夹即可，不需要安装本项目。运行环境需已具备 Python、NumPy、SciPy、pandas、openpyxl、matplotlib、Plotly；读取 d3plot 还需要 lasso-python。脚本运行不联网、不下载库、不调用 LS-DYNA。公司电脑缺少这些库时，单独复制代码无法运行。

## 第一步：应力—应变数据，用于确定 A/n

生成符合你数据类型的模板。下面两个命令选择一个，不要覆盖已经填写的文件：

```bash
python mmc_hardening.py template --mode true_plastic --output Hardening_Input.xlsx
```

```bash
python mmc_hardening.py template --mode engineering --output Hardening_Input.xlsx
```

打开 `Hardening_Input.xlsx`，将 `Stress_Strain` 中的合成演示数据**全部替换**为自己的数据，不要将剩余演示行混入真实曲线。

| 列名 | true_plastic 模式 | engineering 模式 |
|---|---|---|
| Strain | 等效塑性应变 | 工程应变 |
| Stress | 真应力/流动应力 | 工程应力 |
| Weight | 非负权重，通常先用 1 | 同左 |
| Enabled | TRUE 参与；FALSE 排除 | 同左 |

一行一个数据点，有效应变递增。填写真实 Excel 布尔值 TRUE/FALSE 或同名文本，不用 1/0 代替。一个工作簿对应一种材料及同一温度、应变率条件；不要把多个试样曲线首尾拼接成一条。

在 `Settings` 中填写：

| 设置 | 你需要确认的内容 |
|---|---|
| Material_Name | 材料名称 |
| Input_Mode | true_plastic 或 engineering，与表内数据对应 |
| Stress_Unit | 例如 MPa；E 与所有应力参数必须同单位 |
| Strain_Unit | fraction：0.01 表示1%；percent：1表示1% |
| Demonstration_Data | 真实数据设 FALSE |
| E_Mode / E | 已知 E 用 fixed 并填写 E；有弹性段总应变数据可用 fit |
| Elastic_Min / Elastic_Max | E_Mode=fit 时的弹性段区间，按输入应变类型、以小数应变填写 |
| Uniform_End_Strain | 工程输入必须提供的均匀变形截止工程应变，以小数填写 |
| Plastic_Min / Plastic_Max | 四种强化模型共用的塑性应变拟合区间 |
| MMC_Min / MMC_Max | 提取 MMC 幂律 A/n 的塑性应变区间，MMC_Min 必须大于0 |
| MMC_AN_Source | 默认 raw_data，表示对所选原始曲线作幂律近似 |

工程应力—应变在均匀变形范围内转换成真应力—塑性应变。不能直接用该转换处理颈缩后的名义数据。塑性应变输入不能识别 E：若 E 未知，可在 true_plastic 模式保持 E_Mode=fixed、E 留空，但这不构成弹性参数标定。

在 `Parameter_Bounds` 可调整各模型的初值和边界。模板应力参数的数值量级按 MPa 设置，若使用 Pa 必须相应修改边界。

运行：

```bash
python mmc_hardening.py fit --input Hardening_Input.xlsx --output output/hardening_01
```

查看 `Hardening_Fit_Report.md` 和 `MMC_AN_Candidate.json`。检查 A、n、拟合区间、近似误差与 `candidate_ready`。如果候选不通过，先处理报告所列问题，不应直接传给 MMC。

Swift、Voce、Swift–Voce 的参数不能直接作为标准 MMC 的 A/n；程序会另外计算 σ=A·EPS^n 的幂律近似。无需自己手算 A/n。

## 第二步：断裂数据，用于计算平均应力状态和删除前应变

### 方式 A：从 d3plot 提取

保留每个工况的完整文件族，例如：

```text
D:/DP590/Scherzug/d3plot
D:/DP590/Scherzug/d3plot01
D:/DP590/Scherzug/d3plot02
D:/DP590/Scherzug/d3hsp
```

d3hsp 可选；若提供，必须与 d3plot 属于同一次计算。仅有模型 .k 文件不足以提取应力历史。

生成选点模板：

```bash
python mmc_d3plot.py template --output Read_Points.xlsx
```

在 `Points` 每个单元/层填写一行：

| 列名 | 填写方式 |
|---|---|
| Case | 唯一名称，如 Scherzug_Center_L1 |
| D3plot | 基础 d3plot 文件路径，非目录，非 d3plot01 |
| D3hsp | 同次计算日志路径，或留空 |
| Element_ID | 自己确认的代表单元 ID |
| Layer | 实际保存的存储层位置，从1开始 |
| Window | 通常 OWN_DELETION：到该单元自身删除前；或 FIRST_SHELL_DELETION：到全模型首次壳单元删除前 |
| End_Time | 可选更早截止时刻，单位与仿真一致；无需要则留空 |

选择位置须依据几何、起裂证据和数据质量，程序不自动选择三轴度最低或使拟合误差最小的单元。模型厚度积分点数量不等于保存层数；先核对实际输出：

```bash
python mmc_d3plot.py inspect --d3plot "D:/DP590/Scherzug/d3plot" --output D3plot_Inventory.json
```

读取并计算：

```bash
python mmc_d3plot.py extract --input Read_Points.xlsx --calculate --output output/history_01
```

关键输出：

- `output/history_01/MMC_Extracted_History.xlsx`：完整原始选点历史。
- `output/history_01/D3plot_Extraction_Audit.json`：源文件、层号、删除区间和日志核对。
- `output/history_01/history_calculation/MMC_History_Results.xlsx`：`Summary` 查看状态与覆盖率；`Fracture_Data` 为后续 MMC 候选数据。

η 与归一化 Lode 都由同一单元、同一存储层的应力计算，再按等效塑性应变增量梯形积分。未删除单元或提前截止且没有相应失效证据的终点不能作为断裂应变。已删除单元的末次有效 EPS 也是存储层代理值，不证明真实触发积分点已经被识别。

### 方式 B：已有可靠的断裂数据

如果已经从试验/后处理获得以下数据，可跳过 d3plot 读取：

| Case | Eta_avg | Lode_avg | Fracture_Strain | Weight | Enabled |
|---|---|---|---|---|---|
| 工况名称 | 塑性增量加权平均三轴度 | 同一位置的平均归一化Lode | 有失效依据的应变 | 非负权重 | TRUE/FALSE |

本工具的归一化 Lode：单轴拉伸为1，纯剪切为0，等双轴拉伸为−1。不同软件的 Lode 定义可能不同，不能仅按列名复制。

## 第三步：将 A/n 与断裂候选数据交给 MMC

生成模板：

```bash
python mmc_run.py template --output MMC_Input.xlsx
```

1. 在 `Material_Properties` 填入第一步得到的 A、n、应力单位和材料名，保留模板模型版本。
2. 用第二步审核通过的 `Fracture_Data` **替换**同名工作表的演示数据，保持列名与顺序。保留各工况实际权重，不把缺少断裂证据的观测改成 Enabled=TRUE。
3. `Fit_Settings` 设 `Demonstration_Data=FALSE`；有 η、Lode 的完整数据使用 Mode A。检查参数边界、初值、目标函数及绘图范围。
4. 运行：

```bash
python mmc_run.py fit --input MMC_Input.xlsx --output output/mmc_01
```

生成拟合参数、残差、Excel、PNG 和可离线旋转的 `MMC_Surface.html`。三个参数的拟合至少需要3个正权重有效点，但3点没有残差自由度；独立应力状态覆盖不足时，即使点数更多也可能不可辨识。应优先提供多个有失效证据、覆盖不同三轴度和 Lode 的工况。

每次选择新的输出目录，不覆盖历史结果。以上通用命令是三个独立入口，目前第二步结束后需要审核数据，并把 A/n 和候选数据传入新的 MMC 输入表。

## 已有 DP590 数据的整套演示

`examples/run_dp590_full_flow.py` 会读取已有 DP590 材料卡、运行四种硬化拟合，随后自动把本次 A/n 传入新的 MMC 输入并拟合；不改生产材料卡。

```bash
python examples/run_dp590_full_flow.py --source-root "D:/GISSMO_Agent_v1" --card "D:/DP590/DP590.k" --output "output/DP590_full_flow_01"
```

这是依赖现有审核数据的 DP590 专用检查脚本，要求 source-root 内已有：

- `DP590.k`，包含曲线 89010041；与 --card 所指定材料卡的该曲线一致。
- `res/Scherzug`、`res/Shear45`、`res/Flachzug`、`res/FlachR20`、`res/Kerbzug`、`res/punch`，每个目录有完整 d3plot 文件族和 d3hsp。
- `runs/mmc_center_region_refit/center_candidate_dataset.csv`，列为 `case,element,layer,eta,lode,eps_proxy,provenance`。这里历史 CSV 的 layer 从0开始，脚本明确转为读取器的从1开始。

它会比较本次提取值与旧审计表，并检查源文件前后哈希。缺少既有 DP590 审计文件时使用上面的通用三个步骤；不要编造 CSV 中的历史观测值来绕过检查。该演示固定 E=210000 MPa、ν=0.3，强化拟合 EPS=0～1，独立 A/n 区间 EPS=0.02～1，不能照搬这些数值到其他材料。

GitHub 仓库只保存程序、文档和合成测试，不包含真实材料卡、试验数据、d3plot 或本机运行结果。


## 如果应力—应变数据也来自有限元结果

可以复用第二步的选点配置，直接生成“等效应力—等效塑性应变”曲线：

```bash
python mmc_stress_strain.py d3plot --input Read_Points.xlsx --stress-unit MPa --output output/local_curve_01
```

输出的 `stress_strain/Point_001_Hardening_Input.xlsx` 已将 EPS 填入 Strain、Sigma_eq 填入 Stress，逐行保留对应时间及单元/层信息于 Source_History。所有 Enabled 默认 FALSE，需你依据加载/损伤证据明确启用合适的塑性段，并修改拟合区间。然后运行：

```bash
python mmc_hardening.py fit --input output/local_curve_01/stress_strain/Point_001_Hardening_Input.xlsx --output output/hardening_from_FE_01
```

支持 `binout` 入口，但要求实际含有同一积分层的单元应力/EPS，配置方式见 README。已有提取工作簿可用 `history` 入口。不会从仅含反力/位移的 binout 推算局部等效应力，也没有用 EPS 代替总应变来拟合 E。

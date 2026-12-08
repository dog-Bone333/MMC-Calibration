# MMC-Calibration

直接运行的 Python 脚本：支持弹性与塑性强化标定、MMC 断裂拟合，以及手动指定位置的 d3plot 历史读取。各流程独立运行，适合复制到已有 Python 环境的离线电脑。

数据准备和逐步运行请先看 [数据提供指南](DATA_GUIDE.md)。

## 直接在 VS Code 运行

打开 `run_manual.py`，修改顶部的数据路径和 `STEP`，点击 Run Python File 即可。不需要 workspace。详细步骤见 [独立运行指南](QUICK_START.md)。

新入口支持 Flachzug 连续塑性加载段自动选择、四种强化模型标定，以及将通过门槛的 A/n 传给当前 DP590 六工况 MMC 拟合。原始数据保留；自动选择不等于验证未损伤。

## 文件

| 文件 | 作用 |
|---|---|
| `run_manual.py` | 修改步骤和路径后直接运行的 DP590 示例入口 |
| `run_vscode.py` | 分阶段执行及最近一次 A/n 结果校验 |
| `run_local_calibration.py` | DP590 六工况的硬化到 MMC 数据衔接 |
| `auto_select_loading.py` | 连续塑性加载候选段选择，另存副本和审计记录 |
| `mmc_stress_strain.py` | 复用 d3plot/binout 读取器导出局部等效应力—EPS 曲线和待审核硬化输入 |
| `hardening_models.py` | Hollomon、Swift、Voce、Swift–Voce 公式、拟合与独立 A/n 近似 |
| `mmc_hardening.py` | 弹塑性输入模板、数据转换、模型比较和报告入口 |
| `mmc_model.py` | MMC 数学公式与平面应力相容关系 |
| `mmc_data.py` | Excel/CSV 历史积分、模板、数据读写和校验 |
| `mmc_fit.py` | 有界多初值拟合、误差与局部辨识性分析 |
| `mmc_run.py` | 运行入口、绘图和结果输出 |
| `mmc_d3plot.py` | 推荐：按手动指定壳单元/存储层读取 d3plot，d3hsp 核对事件 |
| `mmc_binout.py` | 旧版可选：仅在 binout 已含单元历史时使用；d3plot 模式不需要此文件 |

将需要的文件放在同一个文件夹即可，无需安装本项目。运行时不联网、不下载或安装依赖，不调用 LS-DYNA。

## 新增：弹性与塑性强化标定

将 `mmc_hardening.py`、`hardening_models.py`、`mmc_data.py`、`mmc_model.py` 放在同一文件夹。仅运行此功能时不需要 lasso 或 Plotly。Python 环境需已经具备 NumPy、SciPy、pandas、openpyxl、matplotlib；程序不安装依赖，也不联网。

### 1. 生成输入表

两种主要输入各有一个模板：

```bash
python mmc_hardening.py template --mode true_plastic --output Hardening_True_Plastic_Input.xlsx
python mmc_hardening.py template --mode engineering --output Hardening_Engineering_Input.xlsx
```

也支持 `--mode true_total`：单轴真应力—总对数应变。模板数据来自合成 Swift 模型，仅用于演示代码。工程模板是数学转换演示，不是已验证的实际均匀拉伸试验。

### 2. 填入数据和区间

`Stress_Strain` 中填写 `Strain`、`Stress`、`Weight`、`Enabled`。权重非负，TRUE 且权重大于零的点参与处理；有效应变必须递增。原始行全部保留，不平滑、不自动排序、不合并重复点。

`Settings` 的主要设置如下：

| 设置 | 含义 |
|---|---|
| `Input_Mode` | `true_plastic`、`engineering` 或 `true_total` |
| `Stress_Unit` | 例如 MPa；所有应力、E 和应力参数使用相同单位 |
| `Strain_Unit` | `fraction`（0.01 表示 1%）或 `percent`（1 表示 1%） |
| `E_Mode`、`E` | `fixed` 使用已知 E；`fit` 从显式弹性区间拟合 E |
| `Elastic_Min`、`Elastic_Max` | E 拟合区间，按输入应变类型，始终用小数应变 |
| `Uniform_End_Strain` | 工程输入必须填写的均匀变形截止工程应变，始终用小数应变 |
| `Plastic_Min`、`Plastic_Max` | 四个模型使用相同的等效塑性应变拟合区间 |
| `Objective` | `absolute`、`relative` 或 `log` |
| `Swift_Voce_Alpha` | 固定混合系数，严格在 0 和 1 之间 |
| `Multi_Start_Count`、`Random_Seed` | 多初值数量与固定随机种子 |
| `Max_Function_Evaluations` | 每个初值的最大函数评估次数 |
| `MMC_AN_Source` | 独立幂律近似的来源：`raw_data` 或某个模型名称 |
| `MMC_Min`、`MMC_Max` | 提取 A/n 的显式塑性区间，最小值必须大于零 |
| `MMC_Max_Relative_Error` | A/n 近似误差门槛，默认 0.05（5%） |
| `Demonstration_Data` | 真实数据改为 FALSE；模板保持 TRUE |

`Parameter_Bounds` 为每个模型的每个参数指定初值、下界和上界。默认应力参数边界按常见 MPa 量级提供；改用 Pa 或其他应力量级时必须相应修改边界。`Nu` 可填写已知泊松比，程序不从单轴轴向曲线推断它。

工程量仅在你确认的均匀变形区间转换：

```text
true_stress = engineering_stress * (1 + engineering_strain)
true_total_strain = log(1 + engineering_strain)
plastic_strain = true_total_strain - true_stress / E
```

截止点之后保留原始值，转换结果留空，不用于标定。颈缩后的名义曲线不能直接用上述公式；需要独立修正的局部真实数据。真应力—塑性应变输入不能识别 E；若只有这种输入，使用已知 E 或保留弹性参数未确定状态。E 拟合采用弹性区间加权过原点直线，报告偏移与非线性诊断，不自动清零或裁剪负塑性应变。

### 3. 运行

```bash
python mmc_hardening.py fit --input Hardening_True_Plastic_Input.xlsx
python mmc_hardening.py fit --input Hardening_Engineering_Input.xlsx
```

可用 `--output output/my_hardening_run` 指定新的输出目录。默认生成带时间戳的目录；不会覆盖非空目录。

### 4. 比较模型与提取 A/n

| 模型 | 公式 | 自由参数 |
|---|---|---|
| Hollomon | σ = K·εp^n | K、n |
| Swift | σ = K·(ε0+εp)^n | K、ε0、n |
| Voce | σ = σ0+Q·[1−exp(−b·εp)] | σ0、Q、b |
| Swift–Voce | σ = α·Swift+(1−α)·Voce | K、ε0、n、σ0、Q、b；α固定 |

K、σ0、Q 与输入应力同单位，其他参数无量纲。Hollomon 在零塑性应变处给出零应力，适合塑性强化段，不能表示有限初始屈服。若共同拟合区间包含零应变，程序会保留这个误差并警告；如只比较强化段，请显式提高 `Plastic_Min`。

Swift–Voce 若把 α 与 K、σ0、Q 同时作为自由参数，会出现幅值补偿而无法唯一识别。因此本版固定 α，报告实际取值和其余六个自由参数；并不声称识别了物理混合比例。固定后仍检查雅可比秩、条件数、参数边界以及多初值差异。

采用有界 `scipy.optimize.least_squares`。同一工作表中使用同一批数据、权重和目标函数，通过 AICc 比较模型复杂度。输出最低 AICc 模型和通过诊断的区间内候选，两者可能不同；也可能没有推荐候选。AICc 是训练数据上的相对比较，不等于独立验证。

现有标准 MMC 使用幂律 σ=A·εp^n。**Swift 的指数、Voce 参数或 Swift–Voce 参数不能直接替换为 MMC 的 A/n。** 程序另外在 `MMC_Min`～`MMC_Max` 内做加权 log-log 幂律近似，并记录来源、有效区间和误差。超出观测区间、来源模型外推、诊断未通过或近似误差超限时，候选标为不可直接使用。它不会修改 MMC 输入，不会自动重新拟合断裂曲面。

输出内容：

- `Hardening_Fit_Results.xlsx`：模型比较、参数、弹性参数、A/n 候选、原始与转换数据、离散曲线、各初值状态和元数据。
- `Hardening_Comparison.png`、`Hardening_Residuals.png`：拟合与残差图；观测拟合区间外用虚线表示。
- `Elastic_Response.png`：总应变输入时生成的弹性与总曲线图。
- `MMC_Power_Approximation.png`、`MMC_AN_Candidate.json`：独立幂律近似及候选状态。
- `Hardening_Results.json`、`Hardening_Fit_Report.md`：完整数值结果和说明。

本功能描述单调加载下的各向同性强化，未辨识屈服面、各向异性、温度、应变率或损伤。公式采用 [LS-DYNA R14 Keyword Manual 的 *DEFINE_CURVE_STRESS*，17-134～17-135 页](https://ansyshelp.ansys.com/public/Views/Secured/Doc_Assets/Release/v242/LS-DYNA_Manual_Volume_I_R14.pdf)；工程转换参见 [LS-DYNA 官方说明](https://lsdyna.ansys.com/from-engineering-to-true-strain-true-stress-2/)。

## 推荐：从 d3plot 读取，不需要 Branch

将 **mmc_model.py、mmc_data.py、mmc_fit.py、mmc_run.py、mmc_d3plot.py** 五个文件放在同一文件夹。已有版本至少需要更新 `mmc_data.py` 并增加 `mmc_d3plot.py`。d3plot 模式不依赖 `mmc_binout.py`。

环境需已有 NumPy、SciPy、pandas、openpyxl、matplotlib、Plotly 和 **lasso-python**；程序不联网安装任何库。d3plot 文件族必须完整保留，例如 `d3plot`、`d3plot01`、`d3plot02`。

**第一步：生成选点表。**

```bash
python mmc_d3plot.py template --output MMC_D3plot_Points.xlsx
```

打开 Excel 的 `Points`，每个想读取的单元/层填写一行：

| 列 | 填写内容 |
|---|---|
| Case | 自定义唯一名称，例如 Shear_Center_L1 |
| D3plot | 基础文件路径，例如 `D:/case/d3plot` |
| D3hsp | 同一次计算的 d3hsp 路径；可留空 |
| Element_ID | 你要读取的壳单元 ID |
| Layer | 你要读取的**存储层**，从 1 开始 |
| Window | 默认 `OWN_DELETION`，或 `FIRST_SHELL_DELETION` |
| End_Time | 可选截止时间，单位与仿真结果一致 |

**没有 Branch、Channel_Map、层数或展平排列配置。** 程序从 d3plot 数组读取实际层数并核对 ID 映射，模板不预填单元或层，不自动选择中心位置或首次失效位置。

若不确定有哪些单元及存储层，先检查文件：

```bash
python mmc_d3plot.py inspect --d3plot "D:/case/d3plot" --output D3plot_Inventory.json
```

清单包括完整壳单元 ID、状态数量、实际保存层数与数组结构。**模型有 5 个厚度积分点，不意味着 d3plot 保存了 5 层。** 若文件仅保存 3 层，Layer 只能选 1～3；这些是存储位置，不能未经核对当成原始积分点编号，也不能自动认定为触发失效的积分点。

**第二步：读取并计算。**

```bash
python mmc_d3plot.py extract --input MMC_D3plot_Points.xlsx --calculate
```

省略 `--calculate` 则只提取历史。默认输出到新的 `output/d3plot_时间戳/`：

- `MMC_Extracted_History.xlsx`：完整选点应力、EPS、Alive、三轴度、Lode、主应力和源状态序号。
- `D3plot_Extraction_Audit.json`：全部 d3plot 分卷哈希、ID/层映射、删除区间、d3hsp 原文和核对结果。
- `D3plot_Extraction_Report.md`：读取成功/失败说明。
- `history_calculation/`：原有历史积分功能生成的 Excel、曲线图和报告。

`OWN_DELETION` 积分截至所选单元自身删除前的最后记录状态；没有删除时只报告观察值。`FIRST_SHELL_DELETION` 对应全模型首次壳单元删除前的窗口，不改变你选定的位置。`End_Time` 可进一步提前截止。所有窗口之后的数据仍完整导出，不按突变、数值大小或平滑程度删除数据。

`Alive=0` 视为删除；非零正值（可能是材料编号）视为存活。d3hsp 只提供核对证据：日志失效时间应位于“上一次存活输出时刻 < 日志时间 ≤ 第一次删除输出时刻”的区间。正常的时间离散差不会被当成冲突；真正矛盾时停止该点处理。日志只有单元级证据时，仍不能确定真实触发积分点。

此版直接读取功能支持壳单元。刚性壳的压缩数组只有能由材料类型验证映射时才处理；缺少应力/EPS/Alive、层不一致、时间重复、未知 ID 或映射不明都会报告错误，不猜测、不补零。删除前 EPS 为所选存储层的代理值，不是已经核实的精确材料断裂应变。

实现采用 [LASSO D3plot 数组定义](https://open-lasso-python.github.io/lasso-python/dyna/ArrayType/)。没有执行 MMC 重新拟合、材料卡修改或 LS-DYNA 计算。

## Excel 拟合与导出曲线模式

需要已有的 **Python 3.10+** 环境，以及 NumPy、SciPy、pandas、openpyxl、matplotlib、Plotly。

先检查现有环境：

```bash
python mmc_run.py --check-env
```

生成 Excel 模板：

```bash
python mmc_run.py template --output MMC_Input.xlsx
```

填写并保存 Excel 后运行：

```bash
python mmc_run.py fit --input MMC_Input.xlsx
```

缺少依赖时会明确报告并停止，不会自动安装。默认模板数据只是格式演示，不是真实材料试验数据。

## 输入与输出

Excel 输入包含 `Fracture_Data`、`Material_Properties`、`Fit_Settings` 和 `README` 四张表。A、n 为已知固定参数；c1、c2、c3 为拟合参数。支持加权绝对误差和相对误差最小二乘。

输出位于 `output/`；已有结果时使用新的时间戳目录：

- `MMC_Fit_Results.xlsx`：参数、预测、误差、曲面网格及元数据。
- `MMC_Surface.html`：可离线旋转的三维曲面。
- PNG 图片：曲面、平面应力曲线、固定 Lode 切片、预测对比和残差。
- `MMC_Fit_Report.md`、`MMC_Fit_Metadata.json`：报告、输入哈希与求解诊断。

## binout 导出曲线的平均值计算

此功能读取你已经导出的 **Excel 或 UTF-8 CSV**，不直接读取二进制 binout 文件。仍然只需同一目录下的四个 Python 文件。

先生成历史输入模板：

```bash
python mmc_run.py history-template --output MMC_History_Input.xlsx
```

在 `History_Data` 表中用真实曲线替换示例。每行一个时刻，每个 `Case` 对应同一材料点、同一存储积分层。

| 列 | 含义 | 必需 |
|---|---|---|
| Case | 曲线名称；不同单元/层使用不同名称 | 建议填写 |
| Time | 时间，各列和截止时间单位一致 | 是 |
| Eta | 瞬时应力三轴度 | 是 |
| EPS | 累积等效塑性应变，不是总应变 | 是 |
| Lode | 归一化 Lode 参数，定义与 MMC 模型相同 | 可选 |
| Alive | 1 为存活，0 为删除 | 可选 |
| Valid | 1 为输出有效，0 为无效 | 可选 |
| Sigma_eq | 等效应力，用于检查三轴度是否有定义 | 可选 |
| Element_ID、Layer | 单元和存储层标识，同一 Case 内须一致 | 可选 |

运行计算：

```bash
python mmc_run.py history --input MMC_History_Input.xlsx
```

CSV 使用相同列名，也可以直接输入：

```bash
python mmc_run.py history --input history.csv --end-time 0.015
```

`Case_Settings` 可以分别填写每个 Case 的 `End_Time`、`Fracture_Time` 和 `Fracture_Confirmed`。截止时间取最后一个不超过 `End_Time` 的已有记录；删除/失效时刻本身被排除，取其之前的记录。留空的设置使用命令行值或默认值；表中明确填写的 FALSE 会覆盖命令行确认。

平均值采用：

```text
ΔEPS_i = EPS_(i+1) − EPS_i
Eta_avg = Σ[0.5 × (Eta_i + Eta_(i+1)) × ΔEPS_i] / ΣΔEPS_i
```

Lode 使用同样公式。这不是时间平均。时间应严格递增，EPS 不能回退。零塑性增量贡献为零；正增量区间若端点应力状态缺失，则完整窗口平均值不可用，不跨越缺失点积分。有效的三轴度突变只标记供复核，不自动删除或平滑。起始 EPS 非零时只报告已观测窗口平均，不能当作完整加载历史平均。

**只有 Eta 和 EPS 时，也能计算平均三轴度。** 不会将缺失的 Lode 设为零，也不会自动由平均三轴度推断 Lode。

如果两条曲线的时间轴不同，可采用 `Time_Eta,Eta,Time_EPS,EPS` 列；可选 Lode 必须配套 `Time_Lode`。显式启用线性插值：

```bash
python mmc_run.py history --input histories.xlsx --align-time linear
```

程序使用共同时间范围内所有原始时间节点的并集，不外推、不跨越缺失值修补。不同时间轴的 Alive/Valid/Sigma_eq 无明确配对关系时会拒绝处理。时间对齐属于插值近似，原始表另存供检查。

**末端 EPS 不会自动成为断裂应变。** 没有 Alive 删除证据或明确的失效确认时，仅输出 `EPS_End`。`Fracture_Time` 单独填写只是窗口界限，不代表已确认该材料点失效。只有依据充分，才将该 Case 的 `Fracture_Confirmed` 改为 TRUE；对于 CSV，`--fracture-confirmed` 表示明确确认所有 Case 的选定末端是失效前最后有效记录。即便确认，结果仍标为失效前 EPS **代理值**，受输出时间分辨率限制。

输出到独立的 `output/history_时间戳/`：

- `MMC_History_Results.xlsx`：平均值、逐区间积分、完整原始表、对齐历史和窗口标记。
- `History_001.png` 等：Eta–EPS、Lode–EPS、EPS–时间图，区分完整历史与积分窗口。
- `MMC_History_Report.md`：汇总、异常说明和图表。
- `MMC_History_Metadata.json`：输入文件哈希、计算设置和时间。

仅在起始 EPS=0、状态覆盖完整、具有 Lode 和失效依据时，`Fracture_Data` 才列出 Mode A 候选点。复核后可复制到拟合模板；候选权重默认 1，请保留或重新设置你实际需要的权重和材料 A、n。该历史命令不会自动拟合 MMC，也不会修改已有材料参数。

模板是纯格式演示：Eta 为 0.1、0.2、0.4，EPS 为 0、0.1、0.4 时，平均三轴度应为 **0.2625**。默认未确认失效，因此候选断裂数据为空。

## 旧版可选：binout 与 d3hsp 读取

额外复制 `mmc_binout.py`，与四个核心文件放在一起。此功能还需要当前 Python 环境**已经具备 lasso-python**；不联网，不安装依赖。缺少该库时仍可使用前面的 Excel/CSV 导出曲线模式。

1. 查看实际输出内容：

```bash
python mmc_binout.py inspect --binout "D:/case/binout*" --d3hsp "D:/case/d3hsp"
```

若存在单元输出分支，再查看其字段、ID 预览和每状态数组长度：

```bash
python mmc_binout.py inspect --binout "D:/case/binout*" --branch elout/shell --output inventory.json
```

2. 生成选点配置表：

```bash
python mmc_binout.py template --output MMC_Read_Points.xlsx
```

在 `Points` 中填写：

| 列 | 填写方式 |
|---|---|
| Case | 自定义且唯一；每个单元/层一个名称 |
| Binout | 文件路径或同一工况的 `binout*` 文件族 |
| D3hsp | 同一次计算的 d3hsp；可留空 |
| Branch | 实际单元输出分支，如 `elout/shell` |
| Element_Type | `shell` 或 `solid`，与分支一致 |
| Element_ID | **你指定的单元 ID**；不会自动找中心或首次失效单元 |
| Layer | **你指定的存储积分层位置，从 1 开始** |
| Layer_Count | 该 binout 实际保存的层数，不是 d3plot 保存层数 |
| Layout | `element_layer` 或 `layer_element`，见下方说明 |
| Layout_Confirmed | 核对输出布局后填写 TRUE；模板默认 FALSE |
| End_Time | 可选积分截止时间，与结果文件使用相同时间单位 |

`element_layer` 表示“单元1的所有层、单元2的所有层……”；`layer_element` 表示“第1层的所有单元、第2层的所有单元……”。数组长度只能验证数量，不能证明排列顺序。必须根据输出设置和可核对的后处理结果确认，程序不自动选择。实体 ID 不重复、固定层数、固定排列的输出是初版支持范围；重复 ID、变长布局、改变的 ID 表或缺失状态会停止该点读取。

`Channel_Map` 为每个 Case 指定时间、ID、EPS 和六个应力分量的实际字段名。默认 `sig_xx` 等名称只是配置示例，以 `inspect` 结果为准。所有分量必须来自同一单元、同一存储层、同一时刻和同一正交坐标系，拉应力为正，单位一致。

默认要求完整应力张量。只有物理与输出约定明确支持时，才可将 `Szz`、`Syz` 或 `Sxz` 的字段名显式写为 `ZERO`；该假设会保留在结果中。程序不静默采用平面应力，不把没有输出的 EPS 或应力当成零。

3. 提取并调用已有历史计算：

```bash
python mmc_binout.py extract --input MMC_Read_Points.xlsx --calculate
```

省略 `--calculate` 则只导出历史。结果位于新的 `output/binout_时间戳/`：

- `MMC_Extracted_History.xlsx`：完整选点应力、EPS、三轴度、Lode、等效应力、主应力、源状态、配置和窗口信息。
- `Extraction_Audit.json`：实际文件哈希、字段映射、d3hsp 事件原文及行号、成功/失败原因。
- `Extraction_Report.md`：选点读取状态。
- `history_calculation/`：加上 `--calculate` 后生成的已有历史积分结果、图和报告。

对缺失字段不跳过状态、不重新选择位置、不拿相邻单元代替。有效突变完整保留。若某点失败，退出码为 2，成功点仍保存，失败原因单独记录；不要把部分成功当成所有位置均可用。

**d3hsp 的用途是匹配你指定单元的明确失效/删除事件。** 没有匹配日志不等于没有失效。匹配到单元删除时，历史积分截至该事件之前；其他单元先删除不改变读取位置。如需统一 Window A，请手动填写相应 `End_Time`。单元级日志不能证明所选积分层触发失效，所得 EPS 仍是“所选层在单元删除前的应变代理值”。原始 binout/d3hsp 不被修改，也不启动 MMC 拟合或 LS-DYNA。

应力不变量使用 `q=sqrt(3/2*s:s)`、`eta=mean(sigma)/q`、`Lode=1−2*acos(27*J3/(2*q^3))/pi`。纯拉伸 Lode=1、纯剪切=0、等双轴拉伸=-1。零等效应力时 Eta/Lode 未定义，不填零。坐标旋转不改变这些不变量，但不能混合不同坐标系的应力分量。

实现基于 [LASSO Binout/LSDA 读取接口](https://open-lasso-python.github.io/lasso-python/dyna/Binout/)。**仅有 nodout、secforc、rcforc 等分支时，无法从中恢复单元应力/EPS 历史；d3hsp 也无法补齐这些曲线。** 请先检查实际保存了哪些单元历史输出，本工具不会更改算例或自动补算。

## 公式与适用范围

采用 Bai–Wierzbicki 原文 Eq.32 的明确三参数特化：`c_eta=0`、`c_theta_c=1`、`c3=c_theta_s`。A 与 c2 使用相同应力单位；其他模型参数和应变均无量纲。

来源：[Bai & Wierzbicki, Application of extended Mohr–Coulomb criterion to ductile fracture, International Journal of Fracture 161 (2010), 1–20](https://doi.org/10.1007/s10704-009-9422-8)。公式实现见 `mmc_model.py`。

Mode A 提供平均 eta、归一化 Lode 和断裂应变。Mode B 缺少 Lode 时，必须显式接受平面应力及比例/恒定应力状态假设，结果标记为 `ASSUMPTION_DEPENDENT_FIT`。平均应力状态拟合不等价于完整加载路径损伤积分。

数值收敛、低训练误差和训练点凸包覆盖不证明实际材料的工程适用性。边界命中、多初值差异与局部不可辨识等问题会单独警告。

## 已执行验证

四文件版本在阻断网络连接的本地环境中通过 72 项测试（44 项既有回归测试和 28 项历史计算测试），并实际执行历史模板→计算→Excel/PNG/报告输出演示。测试覆盖加权积分、截止窗口、删除事件、缺失值、时间对齐、原始数据保留和原有 MMC 拟合。该结果不表示已在用户公司电脑上验证。本仓库提供核心脚本、读取器及使用说明，不包含安装包、虚拟环境或试验数据。

新增读取器已通过 26 项测试，与原有测试合计 **98 项通过**。包含实际 LSDA 格式的合成 binout 读取、两种手动层布局、已知应力状态、旋转不变性、d3hsp 事件、缺失字段拒绝及接入原有历史积分的演示。合成文件不代表真实 LS-DYNA 算例验证；当前本地六工况原始 binout 缺少单元应力/EPS 分支，因此真实应力提取尚未在这些文件上验证。

当前 d3plot 版本已通过 **122 项测试**（包括 24 项新增 d3plot 测试）。真实 Scherzug 文件的 688 号单元第 1 存储层已完成只读端到端技术测试：102 个状态，EPS 与源数组在 Excel 序列化精度范围内一致，d3hsp 事件与 d3plot 删除区间相符。此测试选点仅用于验证代码，不构成材料标定选点或工程可靠性结论。


弹塑性功能新增 **25 项测试**，与此前回归测试合计 **147 项通过**，在阻断网络连接的环境中实际运行。合成工程曲线恢复 E=210000 MPa；DP590 既有材料卡曲线在 EPS=0～1 的比较中，Swift–Voce（α固定0.5）RMSE=0.4854 MPa，Swift=1.5477 MPa。另在 EPS=0.02～1 拟合得到 A=976.783703 MPa、n=0.168318466，最大相对近似误差0.654%。这些是代码与既有曲线检查，不是独立试验验证，也未改变材料卡或 MMC 断裂参数。

新增测试可在已有 pytest 环境中执行：`python -m pytest tests/test_hardening.py -q`。数值函数、数据转换和命令行分开排版，源码使用 Black 格式化。


已有 DP590 数据的串联检查脚本见 `examples/run_dp590_full_flow.py`。路径改为命令行输入；它仍是针对既有 DP590 数据结构和已审计选点的示例，所需文件、运行方式及限制见 [数据提供指南](DATA_GUIDE.md#已有-dp590-数据的整套演示)。


## 从 d3plot/binout 直接导出局部应力—应变曲线

新增 `mmc_stress_strain.py`，复用现有选点表与读取器，不改变原始提取和断裂计算。

```bash
python mmc_stress_strain.py d3plot --input Read_Points.xlsx --stress-unit MPa --output output/local_curve_01
python mmc_stress_strain.py binout --input Binout_Points.xlsx --stress-unit MPa --output output/local_curve_02
```

两条命令按实际文件类型选择一条。d3plot 表用 `mmc_d3plot.py template` 生成；binout 表用 `mmc_binout.py template` 生成，仍须确认实际 branch、分量字段与层排列。binout 必须已输出单元应力和 EPS；只有反力/位移的 binout 不能走此入口。

已读取过的 `MMC_Extracted_History.xlsx` 也可直接转换，无需重新读取大文件：

```bash
python mmc_stress_strain.py history --input MMC_Extracted_History.xlsx --stress-unit MPa --output output/local_curve_03
```

每个指定单元/存储层分别导出 PNG、完整历史 CSV、`Point_001_Hardening_Input.xlsx` 等候选表，以及审核报告。横轴 EPS，纵轴 von Mises 等效应力 `Sigma_eq`；不是轴向应力—总应变或整个试样的工程曲线。`--stress-unit` 由用户按模型单位体系指定，不会自动换算。

候选输入 `Stress_Strain.Enabled` 初始全部为 FALSE。查看 `Source_History` 和损伤/加载证据后，人工启用未损伤、单调加载塑性段，并设定 `Plastic_Min/Max`、`MMC_Min/Max`，再用 `mmc_hardening.py fit` 标定。没有因应力下降、EPS 重复或突变自动删除行；不自动识别损伤开始。EPS 为0的弹性段无法据此识别 E。

仅有 Alive=TRUE 不意味着材料未损伤；局部曲线反映既有模型响应，用于复现/核对，不能当作新的独立材料试验。MAT24 的应力—塑性应变定义参见 [LS-DYNA 官方塑性材料说明](https://ansyshelp.ansys.com/public/Views/Secured/corp/v251/en/lsdyna_ug/exd_ag_lsd_mat_plast.html)。

直接曲线导出新增12项测试，与原有测试合计 **159项通过**。DP590六工况真实d3plot已完成读取→曲线→候选硬化输入的技术检查，EPS和等效应力逐行保持至Excel序列化精度。binout导出接口复用原读取器，新增测试覆盖接口和失败状态传递；这些DP590 binout缺少单元应力/EPS，因此没有用它们验证真实binout应力曲线。

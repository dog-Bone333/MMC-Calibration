# MMC-Calibration

四个核心 Python 文件，加一个 d3plot 读取脚本：手动指定壳单元与存储层，提取应力/EPS/删除历史，计算塑性应变加权平均应力状态；也支持 Excel 断裂数据拟合。

## 文件

| 文件 | 作用 |
|---|---|
| `mmc_model.py` | MMC 数学公式与平面应力相容关系 |
| `mmc_data.py` | Excel/CSV 历史积分、模板、数据读写和校验 |
| `mmc_fit.py` | 有界多初值拟合、误差与局部辨识性分析 |
| `mmc_run.py` | 运行入口、绘图和结果输出 |
| `mmc_d3plot.py` | 推荐：按手动指定壳单元/存储层读取 d3plot，d3hsp 核对事件 |
| `mmc_binout.py` | 旧版可选：仅在 binout 已含单元历史时使用；d3plot 模式不需要此文件 |

将需要的文件放在同一个文件夹即可，无需安装本项目。运行时不联网、不下载或安装依赖，不调用 LS-DYNA。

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

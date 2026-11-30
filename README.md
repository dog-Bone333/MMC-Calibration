# MMC-Calibration

四个可直接复制运行的 Python 文件：Excel 断裂数据输入 → MMC3 参数拟合 → 三维曲面、二维曲线和结果报告。

## 文件

| 文件 | 作用 |
|---|---|
| `mmc_model.py` | MMC 数学公式与平面应力相容关系 |
| `mmc_data.py` | Excel 模板、数据读写和校验 |
| `mmc_fit.py` | 有界多初值拟合、误差与局部辨识性分析 |
| `mmc_run.py` | 运行入口、绘图和结果输出 |

将四个文件放在同一个文件夹即可，无需安装本项目。运行时不联网、不下载或安装依赖，不调用 LS-DYNA。

## 使用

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

## 公式与适用范围

采用 Bai–Wierzbicki 原文 Eq.32 的明确三参数特化：`c_eta=0`、`c_theta_c=1`、`c3=c_theta_s`。A 与 c2 使用相同应力单位；其他模型参数和应变均无量纲。

来源：[Bai & Wierzbicki, Application of extended Mohr–Coulomb criterion to ductile fracture, International Journal of Fracture 161 (2010), 1–20](https://doi.org/10.1007/s10704-009-9422-8)。公式实现见 `mmc_model.py`。

Mode A 提供平均 eta、归一化 Lode 和断裂应变。Mode B 缺少 Lode 时，必须显式接受平面应力及比例/恒定应力状态假设，结果标记为 `ASSUMPTION_DEPENDENT_FIT`。平均应力状态拟合不等价于完整加载路径损伤积分。

数值收敛、低训练误差和训练点凸包覆盖不证明实际材料的工程适用性。边界命中、多初值差异与局部不可辨识等问题会单独警告。

## 已执行验证

四文件版本在阻断网络连接的本地环境中通过 44 项适配后的回归测试，并完成模板生成、完整拟合与缺失依赖处理检查。该结果不表示已在用户公司电脑上验证。本仓库只提供上述四个源文件及本说明，不包含安装包、虚拟环境或试验数据。

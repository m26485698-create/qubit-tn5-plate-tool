# Qubit 96-Well Plate Concentration Converter & Tn5 Dilution Planner

> **100% 纯本地离线单文件网页工具 + Linux 服务器批量换算脚本**  
> 一站式完成 96 孔酶标仪（Tecan Spark 等）Qubit dsDNA（BR / HS）荧光值批量换算、质控（QC）高亮与 Tn5 建库 10 ng / 40 ng 离散档位稀释配液表生成。

**[在线直接使用（GitHub Pages，纯本地计算不上传数据）](https://m26485698-create.github.io/qubit-tn5-plate-tool/)** ｜ **[下载单文件离线版 (`index.html`)](https://raw.githubusercontent.com/m26485698-create/qubit-tn5-plate-tool/main/index.html)**

---

## 项目亮点

- **直读酶标仪原始 `.xlsx`，彻底免手工拼表**：自动跳过 Tecan SparkControl 导出的前方仪器参数行与 `Plate layout` 全 `None` 占位矩阵，自动提取 `Gain`、温度、检测时间及自定义板号 `Name`，同时兼容手工拼接表与多 Sheet 工作簿。
- **100% 本地离线零依赖（网页版 `index.html`）**：不引入任何外部 CDN，内置纯 JavaScript ZIP/OOXML 读写器，断网环境也可直接拖入几十个原始 `.xlsx` 或整个文件夹并导出带配色的多 Sheet `.xlsx`。
- **S0/S1 标准品孔均值补齐（可选）**：默认使用该板其余 94 个有效样本的平均浓度填充 `G12 (S0)` / `H12 (S1)`，避免整板 96 孔下游加样丢失两个孔位（界面与命令行均支持一键关闭）。
- **Tn5 建库 10 ng / 40 ng 6 步彩色稀释方案（网页版）**：
  - 面向 `10 µL` 片段化体系（默认 `2 µL Buffer + 7 µL DNA + 1 µL 酶`，支持切换 `6.0 µL` / `6.9 µL`）；
  - 采用 **20 µL 原液 + 15 个离散加水档位（0–200 µL）** 自动配色分档；
  - 网页端支持 **「按加水档位点击高亮」**，方便端着移液枪按颜色逐档批量加样，并一键导出含「浓度矩阵 + 6 步彩色操作表 + 方案说明」的完整多 Sheet Excel。
- **Linux 服务器批量脚本（`qubit_batch_calc.py`）**：
  - 支持零外部依赖模式（无 `openpyxl` 时使用 Python 标准库解析 `.xlsx` 并输出长表 CSV / 质控 CSV / 矩阵 TSV）；安装 `openpyxl` 后额外生成带条件高亮的多 Sheet Excel；
  - 支持自定义试剂盒（BR / HS）、重复标品孔（如 `G11,G12`）、以及按目标终浓度自动计算均一化稀释体积。

---

## 目录结构

```text
qubit-tn5-plate-tool/
├── index.html                   # 纯本地离线单文件网页工具（支持 GitHub Pages 直接打开）
├── qubit_batch_calc.py          # Linux / 本地命令行批量换算脚本
├── examples/
│   └── demo_spark_plate.csv     # 脱敏的 Tecan SparkControl V2.3 示例导出表
├── LICENSE                      # MIT License
└── README.md
```

---

## 快速使用

### 方式一：网页版（推荐日常交互与建库稀释）

1. 直接访问 **[在线页面](https://m26485698-create.github.io/qubit-tn5-plate-tool/)**，或下载 `index.html` 后用 Chrome / Edge / Firefox 双击离线打开。
2. 点击右上角 **「加载示例数据」** 可立即体验全部功能；实际使用时将酶标仪导出的多个 `.xlsx` / `.csv` / `.tsv` 文件拖入虚线框（或点击「选择整个文件夹」）。
3. 核对参数（默认 `Qubit dsDNA BR`、`S0=G12`、`S1=H12`、`样品=5 µL`），在下方按需切换 **40 ng 方案 / 10 ng 方案 / 关闭**。
4. 点击 **「导出建库稀释方案 Excel」** 或 **「仅导出浓度汇总 Excel」** 下载本地文件。

> **隐私与安全说明**：所有文件读取、浓度计算与 Excel 生成均在你的浏览器内存中完成，不会向任何服务器发送实验数据。

### 方式二：Linux 服务器命令行批量换算 (`qubit_batch_calc.py`)

```bash
# 可选：安装 openpyxl 以生成带高亮配色的多 Sheet Excel（不安装也可零依赖输出 CSV/TSV）
pip install openpyxl

# 1. 处理整个文件夹的原始酶标仪导出表（输出目录不存在会自动创建）
python3 qubit_batch_calc.py -i ./raw_plates -o ./qubit_results

# 2. 使用自带示例文件快速测试
python3 qubit_batch_calc.py -i ./examples/demo_spark_plate.csv -o ./demo_out

# 3. 切换 Qubit HS 试剂盒 / 自定义样品加样体积 (如 2 uL)
python3 qubit_batch_calc.py -i ./raw_plates -o ./qubit_results --kit hs --sample-vol 2

# 4. 使用双孔重复标品 (自动取均值并检测重复孔 CV)
python3 qubit_batch_calc.py -i ./raw_plates -o ./qubit_results --blank-well G11,G12 --std-well H11,H12

# 5. 关闭 S0/S1 整板均值填充（保留为空）
python3 qubit_batch_calc.py -i ./raw_plates -o ./qubit_results --no-fill-std-mean

# 6. 按目标终浓度计算均一化稀释体积（例如 10 ng/uL，终体积 20 uL）
python3 qubit_batch_calc.py -i ./raw_plates -o ./qubit_results --target-conc 10 --target-vol 20
```

也可以直接修改 `qubit_batch_calc.py` 顶部的 `【用户配置区】`（`INPUT_DIR`、`OUTPUT_DIR` 等），然后直接运行 `python3 qubit_batch_calc.py`。

---

## 计算公式与稀释分档说明

### 1. Qubit 荧光值换算公式

假设每孔总测定体积一致（如 `200 µL`）：标准品 `S0`（`0 ng/µL`）与 `S1`（BR 为 `100 ng/µL`，HS 为 `10 ng/µL`）各加 `V_std`（默认 `10 µL`），样品加 `V_sample`（默认 `5 µL`），则样品原始 DNA 浓度：

$$C = \frac{F - F_{S0}}{F_{S1} - F_{S0}} \times \frac{V_{\text{std}} \times C_{\text{std}}}{V_{\text{sample}}}$$

对于默认 Qubit dsDNA BR 配置（`10 µL × 100 ng/µL / 5 µL`），换算系数 `Factor = 200`。

### 2. Tn5 建库离散加水稀释规则（网页版，默认 `20 µL` 原液 → `7 µL` DNA 进反应）

离散加水档位：`[0, 6, 10, 16, 20, 30, 40, 60, 80, 100, 120, 140, 160, 180, 200] µL`

| 方案 | 目标投入 (±20%) | 重提/浓缩 (标红) | 低投入 (TTE 0.5 µL) | 直接取 (不稀释取 7 µL) | 中浓度 (稀释取 7 µL) | 高浓度 (稀释取 2 µL + 补水 5 µL) | 超高浓度 (稀释取 1 µL + 补水 6 µL) |
| :--- | :---: | :---: | :---: | :---: | :---: | :---: | :---: |
| **40 ng 方案** | 32–48 ng | `< 2.86` | `2.86 – 4.57` | `4.57 – 6.86` | `6.86 – 18.0` | `18.0 – 264.0` | `264.0 – 528.0` |
| **10 ng 方案** | 8–12 ng | `< 0.70` | `0.70 – 1.43` | `1.43 – 2.00` | `2.00 – 7.15` | `7.15 – 66.0` | `66.0 – 132.0` |

> 单位均为原液浓度 `ng/µL`。超过最高上限自动标红提示预稀释后复核。

---

## 许可协议

本项目基于 [MIT License](LICENSE) 开源，欢迎实验室与科研同行自由使用、修改与提交 Issue / Pull Request。

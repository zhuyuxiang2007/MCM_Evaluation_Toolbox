# MCM Evaluation Toolbox

一个面向美赛的 Python 多指标评价工具箱。把 Excel 中的方案和指标整理成评价矩阵，比较 **AHP / 熵权法 × GRA / TOPSIS** 四种组合，并导出权重、得分、排名、计算中间量和 Spearman 等级相关系数。

## 项目结构

```text
MCM_Evaluation_Toolbox/
├── data/                       # 本地输入 Excel 与 AHP 判断矩阵
├── results/
│   └── evaluate_methods.py     # 综合评价入口，结果也写入此目录
├── examples/                   # 各算法的独立教学脚本
├── tests/                      # 算法、导出和四类正向化测试
├── requirements.txt            # 锁定依赖版本
└── USAGE_GUIDE_CN.md            # 中文操作手册
```

## 快速开始（Windows PowerShell）

在项目根目录运行。已有 `.venv` 时，直接从准备数据开始。

```powershell
python -m venv .venv
& .\.venv\Scripts\python.exe -m pip install -r .\requirements.txt
```

1. **准备数据。** 将输入工作簿放在 `data/data.xlsx`。默认读取「数据（直接读取）」页，首行是表头，首列是唯一方案名，其余列是数值指标。若要换路径或工作表，修改 `results/evaluate_methods.py` 顶部的 `DATA` 和 `SHEET`。
2. **设置指标。** 在同一工作簿创建「指标设置」页，严格使用下表五个表头。每个指标填一行，名称与数据页表头一致。

   | 指标名称 | 指标类型 | 最优值 | 区间下限 | 区间上限 |
   |---|---|---|---|---|
   | 示例指标甲 | 极大型 | | | |
   | 示例指标乙 | 极小型 | | | |
   | 示例指标丙 | 中间型 | 25 | | |
   | 示例指标丁 | 区间型 | | 40 | 60 |

3. **按需填写 AHP。** 如果没有 `data/AHP判断矩阵.xlsx`，程序会按当前指标生成空白模板。只填上三角，保存后重跑。只有一致性检验 `CR < 0.10` 才使用 AHP 权重。矩阵未填或未通过时，仍可获得熵权结果。
4. **运行并看结果。**

   ```powershell
   & .\.venv\Scripts\python.exe -B .\results\evaluate_methods.py
   ```

   打开 `results` 中最新的 `评价实验_时间戳.xlsx`，先看「四种方法排名对照」。每次运行会生成独立工作簿。

**只增减方案行**时，配置可以沿用，得分和排名会用新数据重新计算。**增删或改名指标列**时，先同步更新「指标设置」。如需 AHP，把旧判断矩阵改名保留，让程序生成与新指标匹配的模板。更多操作见 [中文操作手册](USAGE_GUIDE_CN.md)。

## 计算方法

- **四类指标正向化。** 极大型和极小型按极差归一化。中间型和区间型根据到最优点或最优区间的距离评分。所有方案均达到理想条件时，该指标统一得 1。
- **权重。** AHP 由两两判断矩阵的主特征向量给出权重，同时报告最大特征值、CI、RI 和 CR。熵权法根据正向化后各列的差异计算客观权重。
- **评分。** GRA 取各列最大值作为参考序列，对关联系数做加权求和。TOPSIS 在共享预处理矩阵上做列向量归一化和加权，再计算到正、负理想解的相对接近度。两种得分均越大越优。

`examples/` 里的脚本使用模拟数据和 pyDecision 公共接口。综合评价入口显式计算公式，便于核对中间量。pyDecision 5.1.8 的 GRA 接口会额外用方案数缩放分数，综合评价入口使用直接加权和。

## 测试

```powershell
& .\.venv\Scripts\python.exe -B -m unittest discover -s tests -v
```

已验证 15 项测试，覆盖四类指标同时输入、单类输入、理想条件下的零距离、异常配置、旧接口兼容及算法输出。真实数据的输入和历史结果在本地保存。克隆后请按上面的格式准备自己的输入工作簿。

## 参考

教学示例依赖 [pyDecision](https://github.com/Valdecy/pyDecision)，上游采用 [GPL-3.0-or-later](https://github.com/Valdecy/pyDecision/blob/master/LICENSE)。官方论文见 [Pereira、Basilio 与 Santos（2026）](https://doi.org/10.1108/JM2-04-2024-0118)。

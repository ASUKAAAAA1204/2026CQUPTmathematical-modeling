# 剩磁衰减与初值反演 · 数学建模 B 题

已知一次测量的剩磁、样品类型与逐日气象记录，怎样估计初始剩磁？本项目使用模拟实验数据拟合保留率，再将测量值反推到初始时刻。结果用于赛题分析，不作为现场鉴定依据。

[建模方案](赛题主要文件夹/B题_深度分析与建模方案.md) · [输入数据](赛题主要文件夹/原始数据) · [求解程序](赛题主要文件夹/结果输出/solve_b.py) · [制图程序](赛题主要文件夹/结果输出/generate_figures.py)

## 如何复核

| 阶段 | 关注点 | 结果 |
| --- | --- | --- |
| 衰减拟合 | 留出整个样品后，模型能否解释未见样品？ | [LOSO 验证](赛题主要文件夹/结果输出/问题1_LOSO交叉验证.csv) |
| 气象影响 | 加入交互项对不同误差指标有何影响？ | [交叉验证](赛题主要文件夹/结果输出/问题2_交叉验证.csv) |
| 初值反演 | 点估计跨越阈值时，区间是否仍支持判断？ | [三区域判定](赛题主要文件夹/结果输出/问题4_三区域判定结果.csv) |

问题二的交叉验证中，无交互模型的 RMSE 更低，门槛交互模型的 MAPE 更低。两者对大误差与相对误差的侧重不同。

| 模型 | RMSE（mT） | MAE（mT） | MAPE |
| --- | ---: | ---: | ---: |
| 无交互 | 0.049663 | 0.036012 | 3.7047% |
| 对称交互 | 0.050879 | 0.035600 | 3.6147% |
| 门槛交互 | 0.051389 | 0.036924 | 3.5197% |

## 在独立目录复算

在仓库根目录打开 PowerShell，使用 Python 3。每次运行创建新目录，避免覆盖存档。输入目录只放一份 CSV 和一份 XLSX，脚本按扩展名选取文件。

```powershell
$work = Join-Path ([IO.Path]::GetTempPath()) ("remanence-" + [guid]::NewGuid())
New-Item -ItemType Directory -Path $work | Out-Null
Copy-Item "赛题主要文件夹/原始数据" $work -Recurse
$old = $env:B_PATH
try {
    $env:B_PATH = $work
    python -X utf8 "赛题主要文件夹/结果输出/solve_b.py"
    if ($LASTEXITCODE) { throw "Solver failed" }
    Get-Content "$work/结果输出/问题2_交叉验证.csv" -Encoding UTF8
} finally { $env:B_PATH = $old }
```

数值结果位于 `$work/结果输出`。Word 报告需要 `python-docx`；若报告生成失败，求解程序会尝试写出 Markdown 版本。

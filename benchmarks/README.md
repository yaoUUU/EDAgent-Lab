# 工程模板回归集

## EXP-001

在根目录安装 [工具依赖](../tools/requirements.txt)，执行 `python -X utf8 -m unittest discover -s benchmarks -v`。退出码非零表示失败。测试引用 [原实验](../experiments/EXP-001-DB33-1192/)，无需联网、Excel 或 Codex。保留 source、intermediate/layout.json、output-single、output-r2、output-r3 和 preview，缺文件时应失败。

[基线](exp001.json)按表号保存 R3 工作簿摘要、打印页数和规则。测试阶段不从待测件生成规则。摘要锁定存档样本，不能用于判断重生成文件的业务等价性。比较新工作簿时取对应 rules 对象单独保存，用 check 执行。更新基线时记录人工确认范围、变更原因与新旧证据，勿为通过测试批量刷新预期。

| 人工反馈来源 | 固定断言及反例 |
| --- | --- |
| R1、R2 | 业务表和工作表数量分开。5.0.8-2 的单工作表旧件应被拒绝，R3 为三张 |
| R2 | 5.0.6 逐行检查两结果栏，旧件 G17:H17 缺失。5.0.8-3 旧件漏掉 B32:C38 的末行。5.0.8-4 不允许空行 |
| R3 | 全量名称、矩形外框和普通内线。反例含 3.0.1 旧名称、5.0.8-2 全角续名、5.0.10 内部粗线、5.0.5 空行和 5.0.9-3 过小行高 |

人工证据为三轮反馈中明确的期望和缺陷，参见 [问题记录](../experiments/EXP-001-DB33-1192/issues.md)。没有找到逐张签署的最终通过清单。R3 行列地址、打印页数、文件摘要等属于机器基线。合成网格仅测算法边界。打印 PDF 为历史 Excel 导出件，运行测试不会重新导出。详见 [最近运行](last-run.txt)。

## EXP-002.2 人工验收集及联合回归

[manifest.json](exp0022/manifest.json) 锁定 original 调整前与 accepted 人工验收后各 12 份。archive.py 为一次封存程序，普通测试不要运行。模拟数据、历史检查和规则来自原实验。保留 [首次回放差异](results/close1/0022-4.2.5/plan.json)以追溯日期行步长问题。[最终结果](results/close2/results.csv)和[实际调整](results/close2/changes.csv)独立存放。EXP-001 继续使用已有 R3 引用和人工反馈断言。

~~~powershell
python -B -X utf8 -m unittest discover -s benchmarks -v
python -B -X utf8 benchmarks/replay.py benchmarks/results/new-run
./tools/render-static.ps1 benchmarks/results/new-run
python -B -X utf8 benchmarks/verify_prints.py benchmarks/results/new-run
~~~

在仓库根目录使用新路径、开启 Python 断言。首条无需 Excel。后面三条需本机 Excel，分别生成独立副本、实际打印、检查并输出 CSV 与 JSON。不要对验收目录运行导出。EXP-001 的零增长试填测试仅覆盖代表字段。EXP-002.2 回放使用样本字段清单和实验预算，检查所有空表内部文件、试填值、逐页字符及像素、历史贴边风险。环境导致的像素差异需调查。

## EXP-002.3 人工确认集与 EXP-002.4 公共工具测试

[验收反馈](../experiments/EXP-002-DB33-1197/EXP-002.4/acceptance.md)覆盖整批 15 份最终 XLSX。[manifest](exp0023/manifest.json)绑定文件、参考打印 PDF、原稿物理页和独立检查契约。封存副本位于 `exp0023/accepted` 和 `exp0023/print`。测试 `test_exp0023.py` 回读这些文件，重放 15 张、718 格试填，使用历史打印件回归填写空间和间距。`test_template_tools.py` 单独测试合并、静态写入、局部上下标、只写新文件及 Python 写入后直接试填。

本轮实际 Excel 重印将验收副本复制到新目录，逐页校验同引擎栅格；另外分开记录历史模型重建和 2 个从 PDF 候选重建的表体。详见 [EXP-002.4 报告](../experiments/EXP-002-DB33-1197/EXP-002.4/report.md)及[执行步骤](../experiments/EXP-002-DB33-1197/EXP-002.4/logs/commands.md)。

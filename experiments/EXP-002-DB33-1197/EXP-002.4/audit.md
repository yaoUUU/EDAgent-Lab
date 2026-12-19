# 历史代码与执行审计

## 实验与实际调用

| 实验 | 调用的公共能力 | 实验适配器、人工和模型依赖 | 可独立执行范围与证据 |
| --- | --- | --- | --- |
| EXP-001 | `forms` 编目、网格、回读与比较，`layout` 拼接演进为公共几何能力 | `extract.py` 绑定页、格和裁边，再由 `layout.py` 分配原稿题头与坐标。R1–R3 调整表号、专业分组、行列、空白、照片与边框，受用户反馈影响。两层 Excel 写出用 `build.mjs` 与 `print.ps1` | 实验可按环境装配重放，原型写出依赖 Artifact Tool 及 Excel。12 份 R3 为机器回归与人工纠正证据。[报告](../../EXP-001-DB33-1192/report.md) · [脚本](../../EXP-001-DB33-1192/scripts/) · [人工反馈](../../EXP-001-DB33-1192/issues.md) |
| EXP-002.1 | `forms scan`、回读、结构及打印检查，`layout.join` | `raw.py`、`catalog.py`、`model.py`、`improve.py`、`build.mjs`、`print.ps1`、`audit.py`。依据编号栏和签署判断，以人工选表及试验顾问判断特殊续页、红色、下标和表注。在 75 份首轮成功件上缩小到正式样本 12 张，1 张历史首轮失败后补齐 | 公共端到端为 0。适配器按本稿运行，通用部分是文字网格、样式写出、Excel 导出。[记录](../report.md) · [原型](../scripts/) |
| EXP-002.2 | 收尾沉淀 `space`、`clearance`、`render-static`、`forms print-check`；`benchmarks/replay.py` 回放 | 起初用 `plan.py`、`edit.mjs`、`preserve.py`、`render.ps1`、`check.py` 等。根据用户“行高过矮”的批量反馈，调用方设置字段、目标和预算，打印后再调。最终 12 张人工通过 | 填写与打印阶段可独立运行，依赖提供的策略与引擎。90 行、593 个 EXP-002.2 试填位置有历史证据。[验收记录](../EXP-002.2/report.md) · [脚本](../EXP-002.2/scripts/) |
| EXP-002.3 原始范围 | `forms scan` 重扫，单元回归经 `forms`、`layout`、`space` | `audit_history.py` 对账正式抽样、首轮输出、失败及历史签收；另用 PDFium 生成源页复核图。发现 64 张“留出”都曾生成，资格固定为 0 | 这是资格核查和旧样本回归，无 Excel 制作和修复。[原始报告](../EXP-002.3/report.md) · [资格问题](../EXP-002.3/issues.md) |
| EXP-002.3 重新执行 | `forms scan/inspect/check/print-check`、`layout.join`、`space`、`clearance` | A 阶段沿用 EXP-002.1 原型，15 张首轮成功，旧改进版因断言只完成 14 张。B 阶段 `stage_b_model.py`、`fit.py`、`render-final.ps1`、`validate.py`；重新结合原稿修复 4 张的结构或对象，再为 15 张制定试填策略，718 格试填 | 15 份按交付范围已人工确认。实验脚本中的源图、红色位置、业务断字、试填角色及固定预算分别归类，未直接转成公共业务规则。[执行报告](../EXP-002.3/rerun/report.md) · [复现](../EXP-002.3/rerun/logs/reproduce.md) · [问题](../EXP-002.3/rerun/issues.md) |

## 重复、硬编码和提取边界

| 问题 | 实际位置和表现 | 本阶段归类与处理 |
| --- | --- | --- |
| XLSX 样式及真实打印两条链重复 | EXP-001 与 EXP-002.1 的 `build.mjs` 逐格映射高度、宽度、字体、合并和边线；两份 `print.ps1` 配 Excel 列宽和分页。002.3 又编排调用 | 公共 `xlsx.py` 消费确认后的网格和显式页配置。老 Node 文件保留。打印继续复用公共 Excel 导出入口 |
| 重复 PDF 候选和画面处理 | 001 `extract.py` 和 002.1 `raw.py/model.py` 重复逐页读线框与分字。002.3 资格核查、重新执行 `source-preview.py` 和 `validate.py` 又实现截图与裁切 | 追加 `grid --details`、`fragment` 和 `render`，复用 `layout.join`。表号或相邻区域的选定仍由调用者完成 |
| 表号硬编码 | 001 `extract.py:9` 静态样本地图，`r2.py` 对 5.0.6、5.0.8-2/3/4 分支。002.3 `stage_b_model.py` 针对 10.3.5、7.7.7-1、4.12.5 | 样本名单、旧回归地址和有来源的单表修订属于实验/测试数据。不得借用其字面值判定新表 |
| 坐标及命中条件 | 001 `layout.py` 写入 406/451 列边和特定页/行条件，`r2.py` 使用 seam 与具体行号。002.1 `improve.py` 的左凸格触发依赖宽度和“加强层宽度”原文，002.3 挡土墙触发假阳性 | 确定性轴归并只验证几何；带条文含义的异常还原留给 Agent 和单表结构配置 |
| 固定高度与页容量 | 001 `r3.py` 的照片表逐行高度数组及空行 30 pt 阈值。002.1 `model.py` 的 24/18 pt 题行、`improve.py` 的 14 pt 签署日期。002.2 `plan.py` 中 42/30/17 pt 等目标和 714 pt 页段上限。002.3 `fit.py` 使用 702 pt、步长 0.75 pt 与经验字体估算 | 记录来源、纸型和印刷引擎，参数随策略提供。公共行高计算由 `space` 执行。Writer 读取显式高度 |
| 模型或人工之分 | 选表、续页、红色语义、附件归属、可填空格和手写需要来自原稿或工程判断。EXP-001 多轮人工反馈触发拆表、错列、空白、外框修订。EXP-002.2 人工提出行高。002.3 人工确认整批交付 | 人工决定验收和有权威依据的业务异常，LLM 可承担需上下文的分析。公共工具只执行可复验的决策。已有历史整批反馈保存在 [验收记录](acceptance.md) |

逐条定位可重跑 [审计命令](logs/commands.md)。公共入口与重复实现的映射见 [工具目录](../../../docs/tool-catalog.md)。六类能力及旧证据见 [能力清单](../../../docs/capability-inventory.md)。

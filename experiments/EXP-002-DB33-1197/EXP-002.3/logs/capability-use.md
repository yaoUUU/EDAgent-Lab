# 实际能力调用

此表记录本轮实验级调用。固定样本为 0，逐表 Skill、Tool、规则、能力缺失、试填和人工介入均无条目。历史资产的调用不计入新样本。

| 能力 | 本轮证据 | 触发修复与人工干预 |
| --- | --- | --- |
| `engineering-form-inventory` | 原件核对、`forms.py scan` 复扫、历史台账、编号索引及候选来源复核。范围为本份 PDF | 0 次模板修复。Agent 复核原稿截图 |
| `engineering-template-review` | 用阶段 A、B 确立验收项，阅读 EXP-002.2 调整和验收文件。重跑旧样本测试执行阶段 A 的读取及结构检查、阶段 B 的试填空间回放单元测试 | 0 次新样本调用和修复。历史基线未重写 |
| `forms.py` 与 `layout.py` | 独立 `scan`。历史回归经 CLI 或接口执行 `grid`、`join`、`inspect`、`check`、`print-check`，并测试错误输入 | 结果见 [回归日志](regression.txt) |
| `space.py`、`benchmarks/replay.py` | 回归经 `replay.jobs` 载入固定策略，`space.run` 在临时目录对 24 个历史样本复算并断言 EXP-002.2 的 90 处行高变化 | 仅历史复算，计入回归 |
| `render-static.ps1`、`clearance.py`、`verify_prints.py` | 核对历史的真实 Excel 导出、打印复验及贴边记录 | 本轮读取历史记录，未调用渲染或贴边测量 |
| 实验编排 | `audit_history.py` 对账、哈希、筛查及锁定。PowerShell 和既有 PDFium 渲染库保存原稿审阅证据 | 修正 1 次历史 ZIP 文件名对账逻辑。无人工输入、人工改表或验收 |

已有经验使用范围包括通用的各阶段留存与验收状态区分，工程领域的编号、空栏和签署判断，以及浙江本稿的来源和分章线索。`PR-001` 至 `PR-016` 用于复核已有经验边界。新样本为空，未将候选规则写入验收契约。未调用独立模型 API，当前对话计费不可获取。

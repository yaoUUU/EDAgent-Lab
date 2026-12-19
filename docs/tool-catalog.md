# 公共 Tool 目录

| Tool | 接口与职责 | 独立环境 | 实测边界 |
| --- | --- | --- | --- |
| [forms](../tools/forms.py) | CLI `scan`、`grid --details`、`render`、`compare`、`inspect`、`check`、`print-check`。读取页、候选格、字形和对象，提供 PNG、静态检查及打印字符比较 | Python，按命令使用 pdfplumber、PDFium、Pillow、openpyxl | 矢量网格为候选。无 OCR；字符计数不能识别错格或字体重叠 |
| [layout](../tools/layout.py) | 模块 `fragment(page, index, tolerance)`、`join(parts, ...)`，亦可用 `forms fragment/join`。坐标归并、覆盖校验、已知片段拼接 | Python 标准库 | 需要上游选定片段和坐标容差。边框归一只适用于显式请求的单矩形表体 |
| [xlsx](../tools/xlsx.py) | `python -m tools.xlsx MODEL.json NEW.xlsx` 或 `build()`。组装静态内容、样式、合并、边界、局部富文本、图形、打印区域和行分页 | Python 3.11+，openpyxl 3.1.5 与 Pillow | 列宽为默认近似换算或显式校准值。既有表体和历史模型实印有证据 |
| [space](../tools/space.py) | `python tools/space.py INPUT.xlsx POLICY.json --out DIR` 或 `run()`。按明确的字段、样例和页段预算调整行高，生成空表和成对试填件 | Python、openpyxl。支持已验证的 Excel 和本项目 openpyxl 写入 XML 形式 | 不推断字段；跨行不足留提示。策略与输入摘要绑定 |
| [clearance](../tools/clearance.py) | `python tools/clearance.py INPUT.xlsx PRINT.pdf PLAN.json GRID.json --margin PT` 或 `measure()`。按实印边线测量试填字框 | Python、pdfplumber、openpyxl | 使用实测矩形及手动分页。阈值、近似定位、手写空间仍需业务复核 |
| [render-static](../tools/render-static.ps1) | `./tools/render-static.ps1 DIR -Report NEW.json`。在可信副本上用 Excel COM 只读导出 PDF，可记录引擎和打印设置 | Windows、PowerShell 7、Microsoft Excel、可用打印机 | 当前只验证这一引擎，机器或字体改变可能产生视觉差异 |

CLI 默认 JSON 输出。检查的退出码 0 为符合，1 为检查不符或提示，2 为输入或运行异常。Excel COM 脚本以 PowerShell 错误和可选报告表示结果。调用者应给每次运行分配新的输出目录，保留来源哈希、版本和结构化结果。模型和输出不需要 Codex。依赖锁定、输入示例和全部命令见 [工具 README](../tools/README.md)。

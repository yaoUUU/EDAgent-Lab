# EXP-001 浙江省建筑工程施工质量验收检查用表自动提取与 Excel 高保真还原

[打开成果索引](index.html) · [下载 12 份 Excel](EXP-001-Excel.zip) · [全表清单](inventory/tables.csv) · [R2 回归结果](inventory/results.csv) · [问题记录](issues.md)

## R2 当前交付

[新版 Excel 目录](output-r2/) · [修订前完整索引](logs/before-r2/index.html) · [四项问题、根因和自动化边界](issues.md) · [打印验证](logs/print-r2.txt)

12 份工作簿，共 14 个工作表、18 张 A4 打印页。4 份重建，8 份与 R1 快照逐字节一致。第二次人工反馈中的 4 项专项检查均通过，12 份均通过本轮机器回归。此前的专业归类、复合表头、竖排原文及实贴照片复核仍然有效，另有表 5.0.8-2 的专业末尾预留行待核。未作正式系统验收。

| 模板 | R1 → R2 工作表 | R1 → R2 打印页 | 结果与原稿对照 |
| --- | --- | --- | --- |
| 5.0.6 | 1 → 1 | 2 → 1 | [统一 15 行明细的表头边界](comparison/r2/5.0.6.png) |
| 5.0.8-2 | 1 → 3 | 3 → 3 | [主表、续1、续2，分别具备表头](comparison/r2/5.0.8-2.png) |
| 5.0.8-3 | 1 → 1 | 2 → 2 | [建筑电气完整置于第二页](comparison/r2/5.0.8-3.png) |
| 5.0.8-4 | 1 → 1 | 2 → 1 | [保留 28 条检查项及签字空间](comparison/r2/5.0.8-4.png) |

### 取舍与验证范围

按 A4 高度 841.89 pt 减上下边距 72、60 pt，结合 98% 打印比例估算所需高度。以超过两个可打印页高作为本次超长候选，再核对可独立使用的续页表头。只有 5.0.8-2 达到约 2.50 倍，5.0.8-3 约 1.32 倍，保留单工作表并在专业边界分页。见 [全部测量](logs/layout-r2.txt)。此阈值为实验选择，不能当作标准条文。

实际使用 Excel 16.0 重新打开全部文件，14 个工作表各试填一处，关闭时未保存测试值。执行 12 次打印 PDF 导出，Excel 脚本耗时约 9.43 秒。全程费用及模型调用次数未知。检查 XLSX 实际合并地址、单元格值、打印区域、分页符、纸型、工作表数、逐页打印字符多重集和文字边界，核对原稿非空白字符，允许按要求替换两处续题。四份对照图分别由原始 PDF 与两次 Excel 实际输出裁切。未沿用 R1 旧页框的像素覆盖率作为 R2 指标。字符核验不能排除所有局部重叠，尚未测试实物打印或填入长文本后的布局。

### 复现本次修订

在实验副本中保留 logs/before-r2、intermediate、source。运行环境及自带依赖链接同下方基线说明。使用 PowerShell 按以下顺序执行。

```powershell
$dep="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies"
$py="$dep/python/python.exe"
New-Item -ItemType Junction -Path scripts/node_modules -Target "$dep/node/node_modules"
& $py -X utf8 scripts/r2.py | Tee-Object logs/layout-r2.txt
& "$dep/node/bin/node.exe" scripts/build.mjs
./scripts/print.ps1 | Tee-Object logs/print-r2.txt
& $py -X utf8 scripts/audit_r2.py | Tee-Object logs/audit-r2.txt
```

旧版程序、文件、预览和对照在 logs/before-r2，R1 的历史报告见 [原报告](logs/before-r2/report.md)。当前对照在 comparison/r2，comparison 根目录旧图与旧指标仅供历史追溯。

## 文献与范围

浙江省住房和城乡建设厅发布《建筑工程施工质量验收检查用表统一标准》DB33/T 1192-2020，2020-03-05 发布，2020-08-01 实施。采用[公开转载发布稿](https://www.hzcinda.com/upload/at/file/20220510/1652145437126743mwm8.pdf)，与[住建厅发布稿索引](https://jst.zj.gov.cn/module/download/downfile.jsp?classid=0&filename=a16f86874d694a2bb402e428982b5252.pdf)核对封面、主编单位、5.0.8 系列表题、续表、附件表及末页 6.0.6 说明结尾。封面备案状态为正在报备。未将备案版编号写入原稿。原始文件 1,205,894 字节，下载时间及地址见 [source.txt](source/source.txt)。

SHA-256 `8D27A7C966A290A1CC9BA0ED034B42D8F3BE66E7A9C012958DA8C96CC6DE8C8F`。复验时重新计算相符。

[逐页清单](inventory/pages.csv)覆盖全部 49 页。[全文](intermediate/text.txt)包括封面、扉页、前言、中英文目录、六章、附录 A 至 C、用词说明和条文说明。正文及说明印刷页 1–44 对应物理页 6–49。总则与术语界定适用范围，第三章出现现场检查表及抽样表，第四章说明划分和编号，第五章集中给出验收与记录用表，第六章规定组织程序。附录 A、B 是分类对照，附录 C 两表与 3.0.9 是抽样对照。5 张对照表不制作模板。说明部分无另列的说明性表格，未发现类型未决的独立表。仅 5.0.8-2 有显式续表标题。复杂程度按跨页、多方盖章或图片区列高，其他业务表及二次抽样列中，简单对照列低。CSV 的原表编号栏应以文本导入以保留前导零。

## 环境与可复用性

Windows、Python 3.12、pdfplumber、PDFium、Pillow、Node、Artifact Tool 和 Microsoft Excel。文字坐标、列边界核对、分组连续性检查及验收断言可独立封装。r2.py 中的表号、行号、标题和阈值针对当前发布稿。尚未晋升为正式 Skill 或 Tool。

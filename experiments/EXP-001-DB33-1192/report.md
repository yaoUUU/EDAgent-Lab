# EXP-001 浙江省建筑工程施工质量验收检查用表自动提取与 Excel 高保真还原

[打开成果索引](index.html) · [下载 12 份 Excel](EXP-001-Excel.zip) · [全表清单](inventory/tables.csv) · [R3 回归结果](inventory/results.csv) · [问题记录](issues.md)

## R3 当前交付

[12 份新版](output-r3/) · [全部原稿、R2 与 R3 对比](index.html) · [R2 快照](logs/before-r3/index.html) · [打印总览](comparison/r3/contact.png)

按第三轮人工反馈重建全部 12 份。14 张工作表、15 张纵向 A4 打印页。只有 5.0.8-2 有两个续表。5.0.8-3 仍在同一工作表内分页，建筑电气 32–38 行保持连续。5.0.5、5.0.7、5.0.10 去掉原书分页产生的强制断点，分别从两张打印页合并为一张，避免短表断开。其余表页数不变。

| 检查 | 结果 |
| --- | --- |
| 统一名称 | 5 个旧页号名和 2 个续表名修正。14 个实际名称均符合最新约定 |
| 空行 | 5.0.5、5.0.8-2 合计删除 7 行。保留有效空白填写区及签章空间 |
| 网格 | 照片表简化为 2 列 9 行，图名用右侧输入格替代短横线。另外 3 份表格消除 4 个冗余列界 |
| 边框 | [4315 段实际样式核验](comparison/r3/borders.csv)通过，仅表体外框加粗 |
| 回归 | 12 个文件均可在 Excel 重开，14 次试填通过，15 页逐页打印非空白字符计数一致。8-2 两处续表标题沿用人工授权文本 |

R3 的专项检查全部通过，未发现新增机器检查失败。查看了 12 份打印缩略图。字符统计和样式检查无法证明所有字间距、每处局部显示完全一致。未进行现场照片粘贴、长文本、实体打印、档案系统导入或备案版校对。5.0.5 的复合表头、5.0.8-3 的相近专业名、5.0.8-4 的原稿竖排文字和 5.0.9-3 实贴效果仍待业务复核。

### 本轮执行与复现

[布局检查](logs/layout-r3.txt) · [Excel 运行记录](logs/print-r3.txt) · [逐表回读](logs/audit-r3.txt) · [问题分析](issues.md)

本机 Excel 16.0 本轮打印脚本实测约 12.45 秒，导出 PDF 12 次。全程耗时、调用费用未知。使用实验副本和已归档的 R2 布局。r3.py 将命名、空行筛选、列界清理与边框计算用于所有工作表。build.mjs 与 print.ps1 对全部模板生成和导出。audit_r3.py 和 borders_r3.py 分别验证内容与边框。各阶段使用独立输出目录，R2 的旧代码及预览在 logs/before-r3。

```powershell
$dep="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies"
$py="$dep/python/python.exe"
New-Item -ItemType Junction -Path scripts/node_modules -Target "$dep/node/node_modules"
& $py -X utf8 scripts/r3.py | Tee-Object logs/layout-r3.txt
& "$dep/node/bin/node.exe" scripts/build.mjs
./scripts/print.ps1 | Tee-Object logs/print-r3.txt
& $py -X utf8 scripts/audit_r3.py | Tee-Object logs/audit-r3.txt
& $py -X utf8 scripts/borders_r3.py
```

## 文献与范围

浙江省住房和城乡建设厅发布《建筑工程施工质量验收检查用表统一标准》DB33/T 1192-2020，2020-03-05 发布，2020-08-01 实施。采用[公开转载发布稿](https://www.hzcinda.com/upload/at/file/20220510/1652145437126743mwm8.pdf)，与[住建厅发布稿索引](https://jst.zj.gov.cn/module/download/downfile.jsp?classid=0&filename=a16f86874d694a2bb402e428982b5252.pdf)核对封面、主编单位、5.0.8 系列表题、续表、附件表及末页 6.0.6 说明结尾。封面备案状态为正在报备。未将备案版编号写入原稿。原始文件 1,205,894 字节，下载时间及地址见 [source.txt](source/source.txt)。

SHA-256 `8D27A7C966A290A1CC9BA0ED034B42D8F3BE66E7A9C012958DA8C96CC6DE8C8F`。复验时重新计算相符。

[逐页清单](inventory/pages.csv)覆盖全部 49 页。[全文](intermediate/text.txt)包括封面、扉页、前言、中英文目录、六章、附录 A 至 C、用词说明和条文说明。正文及说明印刷页 1–44 对应物理页 6–49。总则与术语界定适用范围，第三章出现现场检查表及抽样表，第四章说明划分和编号，第五章集中给出验收与记录用表，第六章规定组织程序。附录 A、B 是分类对照，附录 C 两表与 3.0.9 是抽样对照。5 张对照表不制作模板。说明部分无另列的说明性表格，未发现类型未决的独立表。仅 5.0.8-2 有显式续表标题。复杂程度按跨页、多方盖章或图片区列高，其他业务表及二次抽样列中，简单对照列低。CSV 的原表编号栏应以文本导入以保留前导零。

## 环境与可复用性

Windows、Python 3.12、pdfplumber、PDFium、Pillow、Node、Artifact Tool 和 Microsoft Excel。文字坐标、列边界核对、分组连续性检查及验收断言可独立封装。r2.py 和 r3.py 中的表号、行号、标题和阈值针对当前发布稿。尚未晋升为正式 Skill 或 Tool。

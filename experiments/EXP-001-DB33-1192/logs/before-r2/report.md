# EXP-001 浙江省建筑工程施工质量验收检查用表自动提取与 Excel 高保真还原

[打开成果索引](index.html) · [下载 12 份 Excel](EXP-001-Excel.zip) · [全表清单](inventory/tables.csv) · [逐表结论](inventory/results.csv) · [问题记录](issues.md)

## 人工复核后修订 R1

本轮用户明确要求每张业务表在一个工作表中连续显示。当前成品位于 [output-single](output-single/)，首页和压缩包均已切换到新版。原 output 目录保留旧版，完整快照在 [修订前索引](logs/before-single/index.html)。

[七表前后对比](comparison/revision.html) · [全部工作表数和原页对应行号](comparison/revision.csv) · [Excel 试填与导出日志](logs/print-single.txt)

原交付 12 份共 20 个工作表。7 份跨页表重新生成，5 份单页表复用且与旧版逐字节一致。新版 12 份各 1 个工作表，8 个手动分页符，合计 20 张打印页。每个片段保留原页的表头、空行、字段与签章区域，沿行号向下连续编排，5.0.8-2 的两处续表标题也保留。不同片段共享列坐标，因此合并区域从 617 个增至 1,049 个，空白区域仍为 811 个。回归检查按源格内容和区域覆盖判定，不能直接用合并总数相等判定。

单工作表要求 12/12 通过。逐格、边框、页数和近界检查无新增失败。此前四项业务复核仍未关闭。新版已通过本机 Excel 的打印测试，前后图按实际打印区域拼接，未验证其他软件的屏幕显示。最终一次 Excel 全量复验日志为 10:30:52.281 至 10:31:03.384，约 11.10 秒，另有一次因文件占用中断的尝试。修订总耗时及费用未知。

## 当前结果

共识别 17 张独立编号表，12 张为业务表，全部生成独立、无宏、无图片的可编辑 XLSX。7 张业务表跨页，共 12 个工作表和 20 张打印页。可直接打印当前工作表。保留原有短页和仅含签字的续页。独立模板去除周围条文和书页页码，表体水平居中、上移到统一页首。页眉位置不再随前文长度变化。

12 份均通过本轮机器检查。按模板最终状态互斥统计，**自动验证通过 8，待人工复核 4，验证失败 0**。4 份具体事项见 [问题记录](issues.md)。全套对备案版的一致性和正式系统验收仍待复核。

## 文献与范围

浙江省住房和城乡建设厅发布《建筑工程施工质量验收检查用表统一标准》DB33/T 1192-2020，2020-03-05 发布，2020-08-01 实施。采用[公开转载发布稿](https://www.hzcinda.com/upload/at/file/20220510/1652145437126743mwm8.pdf)，与[住建厅发布稿索引](https://jst.zj.gov.cn/module/download/downfile.jsp?classid=0&filename=a16f86874d694a2bb402e428982b5252.pdf)核对封面、主编单位、5.0.8 系列表题、续表、附件表及末页 6.0.6 说明结尾。封面备案状态为正在报备。未将备案版编号写入原稿。原始文件 1,205,894 字节，下载时间及地址见 [source.txt](source/source.txt)。

SHA-256 `8D27A7C966A290A1CC9BA0ED034B42D8F3BE66E7A9C012958DA8C96CC6DE8C8F`。复验时重新计算相符。

[逐页清单](inventory/pages.csv)覆盖全部 49 页。[全文](intermediate/text.txt)包括封面、扉页、前言、中英文目录、六章、附录 A 至 C、用词说明和条文说明。正文及说明印刷页 1–44 对应物理页 6–49。总则与术语界定适用范围，第三章出现现场检查表及抽样表，第四章说明划分和编号，第五章集中给出验收与记录用表，第六章规定组织程序。附录 A、B 是分类对照，附录 C 两表与 3.0.9 是抽样对照。5 张对照表不制作模板。说明部分无另列的说明性表格，未发现类型未决的独立表。仅 5.0.8-2 有显式续表标题。复杂程度按跨页、多方盖章或图片区列高，其他业务表及二次抽样列中，简单对照列低。CSV 的原表编号栏应以文本导入以保留前导零。

## 制作与验证

1. PowerShell 和 curl 下载并保留原件。pdfplumber 读取文字坐标和矢量线框。全页扫描后结合标题、编号、空栏、结论与签名判断用途。正文有可用文字层，省去 OCR。记录在 logs/scan.txt 和 intermediate/grid.json。
2. 对每个片段合并近邻坐标轴，按实际边线恢复矩形与跨行跨列范围。行高、列宽按点换算。保留单格中的换行和点数空隙，部分签字和粘贴区用无内框子格定位。宋体正文、黑体标题、外框 medium、内框 thin 近似原稿。竖排采用逐字换行。含提示文字的日期、签名栏可直接编辑单元格内容。
3. Node 与 Artifact Tool 构建基础工作簿，Excel 16.0 以实测列宽校准尺寸，设定打印区域后另存成品。重新打开，在每个存在空白格的原页片段内试写和读回一个值，关闭不保存。19 次试填成功。5.0.7 的第二页仅有签字文字和说明，没有独立空白格。Excel 实际导出 12 个 PDF，未出现额外分页。
4. 读取 XLSX 压缩包和 XML，检查合并范围、文本、空白区、打印区域定义、无错误值及无图像。对照 1,360 个源单元格逐格核对字符，拆格区域比较字符多重集，其余比较顺序。共 4,344 个非空白字符、1,049 个 Excel 合并区域。811 个空白区域含拆格后的留白，不代表业务字段数。
5. PDFium 渲染原稿和打印 PDF，按表框配准并生成 [逐页对照](comparison/)。检查打印字符中心所在格及顺序、额外折行、字符中心距上下界不足字号 36% 的风险。每个原格的四条边在 3 倍栅格的 ±6 像素范围检测暗像素覆盖。实验阈值为每边至少 95%，外框宽高差各不超过 3 pt，缺字、错格、额外折行、近界告警均为零。实测最低覆盖 97%，宽高差最大分别为 1.89、2.24 pt。见 [逐页指标](comparison/checks.csv)。这些阈值仅用于本次空表比较。
6. 检视全部 20 对缩略预览和关键页局部。两轮修复针对日期错位、签字间距、标题和打印比例。线条在 Excel 导出中略重，字距和签字位置仍有细微差异。内容检查忽略排版空白，栅格检查不能排除所有局部重叠。未验证真实填报长文本、实体打印机、签章、档案系统导入及其他办公软件。

## 复现与观测

Windows，Python 3.12.14，pdfplumber 0.11.9，pypdfium2 5.13.0，Pillow 13.0.0，NumPy 2.3.5，Node 24.22.1，自带 @oai/artifact-tool，Excel 16.0，Microsoft Print to PDF。建议在实验副本运行，保留 source，不覆盖已有结果。下载脚本拒绝覆盖原件，缺失时可运行 ./scripts/download.ps1 -Mirror。以下在实验目录的 PowerShell 中执行，依赖链接只需建立一次。

```powershell
$dep="$HOME/.cache/codex-runtimes/codex-primary-runtime/dependencies"
$py="$dep/python/python.exe"
New-Item -ItemType Junction -Path scripts/node_modules -Target "$dep/node/node_modules"
& $py -X utf8 scripts/scan.py
& $py -X utf8 scripts/extract.py
& $py -X utf8 scripts/inventory.py
& $py -X utf8 scripts/layout.py 2
& $py -X utf8 scripts/single.py
New-Item -ItemType Directory output-single -Force
Copy-Item logs/before-single/output/*.xlsx output-single
& "$dep/node/bin/node.exe" scripts/build.mjs
./scripts/print.ps1 | Tee-Object logs/print-single.txt
& $py -X utf8 scripts/check.py review
& $py -X utf8 scripts/revision.py
& $py -X utf8 scripts/deliver.py
```

以上命令在实验副本运行，依赖修订前快照。以下数据仅计首次基线，旧程序见 logs/before-single/scripts。下载尝试 5 次，含沙箱 DNS 失败。基础工作簿批量构建 2 次，Excel 批量输出 3 次，共 36 次工作簿 PDF 导出。首轮检查因前导空格断言中断一次，调整检查后完成三套逐页验证。logs/start.txt 至 verified.txt 实测 629.36 秒，包含授权等待，未计入前期检索和后续报告撰写。总任务耗时、模型调用次数、令牌、费用及各阶段独立算力成本未知。

## 可迁移性

- 通用工具候选包括下载校验、矢量格网提取、坐标到合并单元格映射、工作簿回读、打印差异检查。将 grid.json 和 layout.json 作为输入输出，其他 Agent 可调用命令行并读取 CSV。Windows Excel 打印依赖需单独适配和回归验证。
- 工程领域可探索将空栏、签字、验收结论和附件追溯字段作为候选信号。版本核对、续页判定、视觉复验和失败留档可在多份规范复现后沉淀为 Skill。
- 本稿专用内容包括 extract.py 的页码与裁切、inventory.py 的类型与判断、layout.py 的复合表头和签字区、deliver.py 的复核清单及阈值。印刷页偏移、浙江用表编号和专业名称均不得外推。此次不发布通用 Tool 或 Skill。

# EXP-002.1　建筑地基基础工程检查用表抽样实验

状态为等待人工验收。为保留历史，沿用 EXP-002-DB33-1197 目录。请从[三栏对照](index.html)逐张查看原稿、首轮和改进稿，也可下载 [12 份 Excel](EXP-002.1-Excel.zip)。[样本理由](samples.md) · [全量清单](inventory/tables.csv) · [逐表结果](comparison/status.csv) · [问题及人工判断](issues.md)

## 样本与结果

201 个物理页检出 213 个网格片段，按标题及无题续页合为 166 张。76 张工程业务表共 101 段，其中 24 张跨页。其余含 1 张编号分类、84 张参数或检验标准及 5 张条文说明表。按编号栏和验收签署区识别业务表，另从原格文字核对“专业监理工程师”和“检查员”的组合，未发现分类冲突。标题和表体不在同一页时保留标题页（如 153–154 页）。清单按物理页和印刷页分别计，正文页差为 10。无框表漏检仍有可能。

范围调整前已批量生成 75 份首轮工作簿，其中 64 份属于现在的留出组。原件和预览留在 baseline，未对留出组继续生成、修复或计分。后续可以独立测试这些表，但它们已经过首轮生成，不能作为完全未见数据。抽样在已知首轮生成结果后进行，按第 4 至 10 章、结构和风险选取，保留首轮失败样本。样本名单和说明的 SHA-256 见 logs/lock.csv。**以下成功率仅针对固定 12 张，不能外推整份规范。**

|检查范围|首轮|改进后|
|---|---:|---:|
|工作簿生成、Excel 重开及试填|11/12|12/12|
|EXP-001 结构与打印检查通过|11/12（91.7%）|12/12（100%）|
|叠加本次红字和孤立下标检查后通过|0/12（0%）|12/12（100%）|
|含生成失败在内的未通过数|12|0|
|等待人工验收|12|12|

直接复用成功的环节包括全稿扫描、11 张首轮网格拼接和既有结构及打印检查。仅靠公共工具端到端直接交付为 0 张，12 张均需实验代码。首轮 5.11.5 缺格，8.2.16-1 下标错行，其余 10 张红字丢失。两轮调整及元数据校正后得到 12 个单工作表文件，10 张各印一页，5.11.5 和 5.13.5 各印两页，共 14 页。为保持原稿无题续段的关联，长表采用同一工作表手动分页，未添加续题和重复表头。此选择待验收。

## 证据和局限

- 通过网络检索取得[发布稿转载 PDF](https://www.hzcinda.com/upload/at/file/20221027/1666834627476027SduM.pdf)。封面 DB33/T 1197-2020《建筑地基基础工程施工质量验收检查用表标准》，浙江省住房和城乡建设厅发布，2020-04-02 发布，2020-09-01 实施。未取得政府站原件，备案号处为“正在报建设部备案”，第 164 页有编号冲突。来源和 SHA-256 见 [source.txt](source/source.txt)。本次未核实现行效力。
- 复用 engineering-form-inventory 和 engineering-template-review。公共 forms.py 扫描、检查、核对打印，layout.join 检查网格完整性并设置外框。首次就需要实验适配器，按坐标汇集文字、处理表注、生成工作簿并调用 Excel。改进层增加本稿配色、复合表头、日期、跨页断字和下标处理，未修改公共库，新增公共工具及 Skill 均为 0。冻结清单 20 项、首轮文件 323 项和抽样锁 2 项哈希一致。
- 以独立表号、模型格值与合并范围、外框中线及普通内线、打印区域、分页、签字字段、试填日志和导出字符多重集检查。另对最终稿复查原 PDF 表体字符、A4 坐标范围、共享字符串下标及无嵌入图片。每表只试填一个空位，不保存。红色检查只判断存在性。模型与成品相符无法排除共同解析错误，字符计数不能排除错位和遮挡。对照图按内容裁切，页边距查看实际 PDF。请人工核对视觉细节、签字空间和业务含义。
- Git 起点 6cb53bdb091b5ccd70694c8427ce8bb7af5e0922。Python 3.12.14、Node 24.22.1、@oai/artifact-tool 2.8.158、Excel 16.0，详见 logs/version.txt、打印日志。EXP-001 回归 7/7 通过，12.233 秒，见 [日志](logs/regression.txt)。从 logs/start.txt 的 15:42:26 至最终 Excel 导出 15:53:54 约 11 分 28 秒，含范围变化前的全量首轮和等待。单独样本总耗时、模型调用量和费用未知。人工业务改单 0 次，范围调整按一次连续决策记录，尚无人工验收。

## 复现

在同级独立实验副本中保留 source、scripts、inventory/sample.txt 及空的 baseline、improved、logs、comparison 目录。避免覆盖已封存结果。使用 PowerShell 7 和上述运行环境，在 scripts 所在路径配置 Node 包解析，Excel 需可用打印机。以原始摘要验证输入。以下命令只生成样本。baseline/scripts 为历史存档，旧版会遍历全稿，勿用于本次抽样重跑。

```powershell
python -B -X utf8 ../../tools/forms.py scan source/1197.pdf --sha256 (Get-Content source/source.txt)[2] -o inventory/scan.json
python -B -X utf8 scripts/raw.py
python -B -X utf8 scripts/catalog.py
python -B -X utf8 scripts/sample.py
python -B -X utf8 scripts/model.py baseline
node scripts/build.mjs baseline
./scripts/print.ps1 baseline | Tee-Object logs/print-baseline.txt
python -B -X utf8 scripts/audit.py baseline
python -B -X utf8 scripts/improve.py
node scripts/build.mjs improved
./scripts/print.ps1 improved | Tee-Object logs/print-improved.txt
python -B -X utf8 scripts/audit.py improved
python -B -X utf8 scripts/review.py
python -B -X utf8 -m unittest discover -s ../../benchmarks -v
```

首轮明细在 baseline/checks，第一次调整留在 logs/revision1，第二轮框底索引修正前的记录见 logs/r2-before-*。最终检查位于 improved/checks。复现流程使用校正后的模型，跳过历史中间错误。

# 工程表格命令行工具

在仓库根目录用 Python 3.11+ 运行，实测 3.12.14。用 `python -m pip install -r tools/requirements.txt` 安装依赖。Python 工具读写本地文件，无需网络、模型或 Office。`render-static.ps1` 单独调用 Windows Excel。输入不修改。标准输出为 UTF-8 JSON，`forms` 可用 `-o NEW.json` 排他创建结果文件。退出码 0 表示执行完成或指定检查通过，1 表示比对不符，2 表示参数、依赖、输入或执行错误。参数错误使用 argparse 文本，运行错误写 stderr JSON。

## 可直接运行的示例

以下为 PowerShell。另存图片前选用不存在的文件名。

```powershell
$e = 'experiments/EXP-001-DB33-1192'
python tools/forms.py scan "$e/source/DB33-T1192-2020.pdf" -o scan.json
python tools/forms.py grid "$e/source/DB33-T1192-2020.pdf" --page 14 -o grid.json
python tools/forms.py inspect "$e/output-r3/5.0.6.xlsx"
python tools/forms.py check "$e/output-r3/5.0.6.xlsx" benchmarks/row-alignment.json
python tools/forms.py print-check "$e/output-r3/5.0.6.xlsx" "$e/preview/5.0.6.pdf" --pages 1
python tools/forms.py compare "$e/source/DB33-T1192-2020.pdf" "$e/preview/5.0.6.pdf" --pages 14 1 --png pair.png
```

- `scan` 和 `grid` 均支持 `--sha256 HEX`。返回 sha256、total、pages。page 为从 1 开始的物理页，size 为宽高，text 为文字层，edges 为线段数，tables 为候选框和格数。grid 另返回 cells 列表，box 为左上原点的 [左,上,右,下]，单位 pt。空文字格保留，跨行列由矩形范围表达。检测依赖 PDF 矢量边线，无 OCR、无表号判定。
- `grid --details` 同页增加 glyphs、edge_boxes、image_boxes，均以左上为原点。颜色返回对应 PDF 色彩空间与原组件值。没有检测结果时需按来源复核。选定候选后用 `python tools/forms.py fragment grid.json --table 0 -o part.json` 生成保留每格来源的 `X/Y/layout`。可用 `--tolerance PT` 归并近似边界，重叠和缺格报错。
- `python tools/forms.py render INPUT.pdf --page 9 --png crop.png --box 20 100 550 650` 渲染全页或给定矩形，可用 `--scale`（默认 2，上限 8）设置像素比例。边框或照片归属由调用者确定。
- `inspect` 返回文件摘要及有序 sheets。values 为单元格地址到原值字符串，空值省略。merges 为合并地址，blank_rows 仅表示该行没有起始文字，包含合并区域和必要留白。breaks 是分页前行号，area 是打印区域，heights 为显式行高，widths 为列宽定义起始列，borders 为 openpyxl 读回的边界样式。限无公式静态模板，每张至多一百万个网格位置。日期和数字按读取值输出，未模拟显示格式。
- `check` 读取独立的 JSON 规则，示例见 [两列对齐检查](../benchmarks/row-alignment.json)。根对象仅含有序 sheets 数组，每项必填 name。rows、cols、breaks、blank_rows 精确匹配。cells 指定地址和原值字符串，merges 指定必须存在的范围。headers 在整张表匹配去空白后的标签，具体位置应用 cells。min_height 仅检查显式行高。frame 指定一个矩形表体，查外框 medium 和已有内部边线 thin，不判断哪些内部线条应存在。仅传入 name 时只能判定名称及数量。返回 ok、errors、sha256。
- `print-check` 比较工作簿与外部引擎导出的 PDF 的全局非空白字符多重集，报告 pages、missing、extra、两个摘要，拒绝空白页。可指定 --pages。页眉、数值格式和重复打印标题可能引起差异，顺序错乱或跨格移动可能漏检。
- `compare` 取两份 PDF 各一页，按每 pt 两像素左右并排，左边为第一个文件，不自动裁切或打分。输出 PNG 路径、页号和比例。图像和报告均只写本地，不应将工程资料写入公共日志。

## 已确认片段的网格合并

`python tools/forms.py join fragments.json --tolerance 1 --breaks --outline -o joined.json`

输入是按业务顺序排列的片段数组，可取 EXP-001 中 intermediate/layout.json 某一表号对应的数组。每个片段共用同一横坐标参考系。X、Y 是严格递增的边界坐标，layout 用从 0 开始的 i、j 表示左上角，p、q 表示不含终点的右下边界。需显式包含空白格。最小示例为

```json
[{"X":[0,80],"Y":[10,30],"layout":[{"i":0,"j":0,"p":1,"q":1,"s":"项目","edges":{"L":"thin","T":"thin","R":"thin","B":"thin"}}]}]
```

输出统一 X、累计 Y、更新的 layout、offsets 和 breaks。除位置和指定重算的边线外保留原字段。默认容差为零，不增加分页。--breaks 在片段交界分页。--outline 仅适用于同宽单一矩形表体，对现有边线重算粗细。重叠、缺格、压塌原列和不等宽外框重算会报错。grid 的候选框需要经表格归属判断和坐标转换才能作为片段，join 不负责自动选表、跨页专业续并、删除空行或输出 Excel。


## 写入静态 XLSX

`python -m tools.xlsx model.json new.xlsx` 接收 [版本 1 中间模型](../docs/template-data-model.md)，也可从 `tools.xlsx` 导入 `build(spec, output, asset_root)`。输出路径、摘要、各表尺寸、图片数、跨手动断点的合并区数。写入真实单元格，以 `=` 起始的来源字符串按字面保存。已有目标、非法布局、未知图像路径和错误样式会报错。支持显式宽度、边框、合并、局部 RGB 和上下标、已授权的 PNG 锚点及打印配置。Agent 负责来源内容、显式图像、填报语义及纸型页段。实际打印须在选定引擎复验。入口只依赖 Python 和固定依赖，无需 Node、Artifact Tool 或 Excel COM。

## 独立阶段 B　填写空间与打印

从未改动的静态 Excel 空表开始。使用 Python 3.12 和 requirements.txt。策略由 Agent 根据标签和用途提供。[样例策略](../benchmarks/results/close2/001-3.0.1/policy.json)使用零预算，[多字段策略](../benchmarks/results/close2/0022-4.2.5/policy.json)展示回放格式。表号、地址及尺寸只属于样本。

~~~powershell
python tools/space.py input.xlsx policy.json
python tools/space.py input.xlsx policy.json --out new-run
./tools/render-static.ps1 new-run
python tools/forms.py print-check new-run/optimized.xlsx new-run/optimized.pdf --strict-breaks
python tools/clearance.py new-run/filled.xlsx new-run/filled.pdf new-run/plan.json grid.json --margin 0.5
~~~

- space 输入 sha256 和按原顺序列出的 sheets 对象，键为工作表名。每表提供 step（正步长，最多两位小数）、tolerance（容差）、budgets（手动行分页各段可增长的磅数）和非空 fields。高度和距离均用磅。自动分页或余量不明时先用零预算渲染，再依据实测空间及表体比例确定预算。预算不保证打印一定合页。
- 字段需有 role、sample（合成文本）、target（整个填写区所需高度）、priority（从小到大），并用 ref 指定锚点或 right_of 选择唯一左侧标签。覆盖签字等预置文字的试填须声明 existing 原文。样例数据写成字符串。目标由调用方按字宽、行数、签署留白或试填结果传入。工具不推断业务意义。
- 工具计算跨行总高度。单行缺口超过容差时逐步优先补最矮行，接近目标半个容差时停止。共用行只计算一次增量。跨行缺口不单独分配，剩余不足标 review。无 --out 时仅返回计划。指定全新目录时输出 plan.json、optimized.xlsx 空表、before.xlsx 原高试填、filled.xlsx 调高试填。已验证 Excel 原生格式与本项目 Python 写入器的显式行高和单元格 XML。宏、数字签名、公式和复杂对象超出支持范围。错误返回 2，部分输出不可交付，重跑用新目录。
- render-static.ps1 在 PowerShell 7 和本机 Windows Excel 对指定目录递归只读导出同名 PDF，拒绝已有目标。`-Report NEW.json` 保存 Excel 版本、打印机、每个工作簿 PDF 和工作表设置。仅用于可信静态测试副本。print-check 的 --strict-breaks 适用于每个工作表仅按手动横向断点分页、无重复打印标题、全部文字可见的模板。--reference 原参考.pdf 对比同一版式的全部打印页尺寸与双倍栅格，差异返回 1。优化前后的不同版式按各自的目标复验。
- clearance 的 grid.json 以表名为键，X 为全部列边位置，frame 为表体起止行的零基半开区间。[例](../benchmarks/results/close2/0022-4.2.5/grid.json)。分别检查 before 和 filled，输出逐格 gap、text_match、overlap、review。0 无提示，1 待复核，2 输入或引擎异常。示例 margin 为本次候选阈值。依赖 Excel 矩形边线、单表体与手动分页，边界近似和字形框可能误报。没有可靠几何或出现自动分页时保留人工复核。

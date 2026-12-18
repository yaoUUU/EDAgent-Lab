# 工程表格命令行工具

在仓库根目录用 Python 3.11+ 运行，实测 3.12.14。用 `python -m pip install -r tools/requirements.txt` 安装依赖。只处理本地文件，不调用网络、模型或 Office。输入不修改。标准输出为 UTF-8 JSON，可用 `-o NEW.json` 排他创建结果文件。退出码 0 表示执行完成或指定检查通过，1 表示比对不符，2 表示参数、依赖、输入或执行错误。参数错误使用 argparse 文本，运行错误写 stderr JSON。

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


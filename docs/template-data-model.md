# 静态模板中间数据模型

历史 `X/Y/layout` 已承载坐标、空格、合并、固定文字和边线。EXP-002.4 沿用该结构并加版本、工作表和显式打印配置。源 PDF、Agent 策略及检查结果彼此绑定，分别保存。处理链条可直接使用 JSON 和本地文件。

| 层 | 文件与职责 |
| --- | --- |
| 原稿证据 | PDF 摘要、版本、物理页及候选框，`forms grid --details` 的字形、线、图对象。以 PDF 左上角为原点，单位 pt |
| 已确认片段 | `forms fragment` 产出 `X,Y,layout`，格内 `source` 有物理页、零基候选序号和原框。调用者为题行、续页关系、样式语义提供证据 |
| 写入模型 v1 | `{"version":1,"defaults":{},"sheets":[...]}`。工作表有 `name`、`X/Y/layout`、`print` 和可选 `breaks`、`column_widths`、`images` |
| 填写策略 | `space.py` 的输入摘要、表名、区段预算、字段位置、语义、样例、目标及优先级。随每次填写目标独立生成 |
| 校验与验收 | `forms check` 的独立预期、真实打印件、测量 JSON、状态和人工验收摘要。模型可留 `source` 元数据，Excel 仅写其展示内容 |

行列索引 `i,j` 从 0 起，`p,q` 是排他终点。必须显式覆盖每个网格位置，空格写为空字符串或省略 `s`。跨列、跨行通过同一矩形表示。行高用相邻 Y 差，列宽按 X 差近似换算，或通过 `column_widths` 提供已校准的 Excel 字符宽度。题名、编号、备注作为普通可编辑格。边框用 `L/T/R/B` 映射样式；`runs` 用 Unicode 字符零基半开区间设置 RGB 或上下标。图片为模型目录中的本地 PNG，锚定业务上已批准的空格。

迁移历史工作簿的已校准列宽时，还需保留工作簿 Normal 基础字体。顶层可选项 `"normal":{"font":"Carlito","size":11}` 与每表 `column_widths` 配合使用。此例的字体来自历史工作簿，采用其他环境时重新测量。

```json
{
  "version": 1,
  "defaults": {"font": "宋体", "size": 10},
  "sheets": [{
    "name": "工程记录",
    "X": [0, 90, 300],
    "Y": [0, 22],
    "layout": [
      {"i": 0, "j": 0, "p": 1, "q": 1, "s": "工程名称", "edges": {"L": "thin", "R": "thin"}},
      {"i": 1, "j": 0, "p": 2, "q": 1, "s": "", "edges": {"R": "thin"}}
    ],
    "print": {
      "paper": "A4", "orientation": "portrait", "scale": 98, "center_horizontal": true,
      "margins_pt": {"left": 60, "right": 60, "top": 72, "bottom": 60}
    }
  }]
}
```

打印范围为整张显式网格。手动断点值表示在该行末后分页，例如 `breaks: [5]` 表示第六行开始新页。尺寸、断点和单元格位置只描述假设版式，实际页数由打印引擎复验。复用历史模型时，转换旧式 `sub`、`zoom`、对象位置和字体等配置，由实验调用者提供，不在公共 Tool 内猜测。v1 覆盖已验证的静态矩形网格、文字、合并、印刷配置及 PNG。OCR、工作簿公式、业务签章、复杂自由形状和跨模板往返语义尚未建立接口。[Tool 用法](../tools/README.md)

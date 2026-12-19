# 复现步骤和审计依据

从仓库根目录操作。使用本实验记录中的等价 Python 3.12 环境和 [固定依赖](../../../../tools/requirements.txt)。打印需 Windows PowerShell 7、Excel 16.0 和可用打印机。在隔离副本或新输出目录复现。项目起点与本地修改分别记录在 [commit](commit.txt) 与 [Git 起始状态](git-start.txt)。

## 历史代码审计

```powershell
rg -n '^def |^function |^param|artifact-tool' experiments -g '*.py' -g '*.mjs' -g '*.ps1' -g '!**/logs/**' -g '!**/work/**'
rg -n '5\.0\.|1\.45|\b30\b|zoom|RowHeight' experiments/EXP-001-DB33-1192/scripts
rg -n '702|714|加强层宽度|10\.3\.5|7\.7\.7-1|4\.12\.5' experiments/EXP-002-DB33-1197/scripts experiments/EXP-002-DB33-1197/EXP-002.2/scripts experiments/EXP-002-DB33-1197/EXP-002.3/rerun/scripts
```

审计同时核对各组输出和真实运行记录，结论见 [审计报告](../audit.md)。封存首次执行 `scripts/seal.py`，同时核对交付 ZIP、逐表摘要、参考 PDF 和锁定数量。封存目录已存在时跳过这次性的步骤。用 `--snapshot NEW.json` 记录既有实验与 002.2 验收副本摘要，前后比较。

## 工具测试、回放与重新打印

```powershell
$e = (Resolve-Path 'experiments/EXP-002-DB33-1197/EXP-002.4').Path
$p = 'C:/Users/23223/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/python.exe'
& $p -B -X utf8 -m unittest discover -s benchmarks -v
& $p -B -X utf8 benchmarks/replay.py "$e/checks/replay-001-0022"
& ./tools/render-static.ps1 "$e/checks/replay-001-0022" -Report "$e/checks/replay-render.json"
& $p -B -X utf8 benchmarks/verify_prints.py "$e/checks/replay-001-0022"
New-Item -Type Directory "$e/checks/accepted-0023-reprint"
Copy-Item 'benchmarks/exp0023/accepted/*.xlsx' "$e/checks/accepted-0023-reprint"
& ./tools/render-static.ps1 "$e/checks/accepted-0023-reprint" -Report "$e/checks/accepted-0023-render.json"
& $p -B -X utf8 "$e/scripts/check_reprints.py"
```

历史回放仍使用冻结的既有策略，自动测试包括合成 Tool 断言及历史比对。实际重印仅复制验收件到新目录后执行。另一 Python 环境实际使用 `D:/CodeSoft/anaconda3/python.exe -B -X utf8 -m unittest discover -s benchmarks -p test_template_tools.py -v` 验证基本写入与试填。

## 公共工具还原试验

```powershell
$probe = "$e/checks/probes-final"
& $p -B -X utf8 "$e/scripts/probes.py" prepare $probe
& ./tools/render-static.ps1 $probe -Report "$e/checks/probes-final-render.json"
& $p -B -X utf8 "$e/scripts/probes.py" verify $probe
```

两个 PDF 表体试验从原文件取候选，使用模块接口 `pdf_info/fragment/join/build` 直接生成并保留裁图。三个历史模型级试验输入已有 JSON 网格、校准宽高和基础字体，另一条证据通过 CLI 验证 `grid --details`、`fragment`、`render` 与 `xlsx`。见 [CLI 样件](../checks/cli/) 和 [实际渲染记录](probes-final-render.txt)。

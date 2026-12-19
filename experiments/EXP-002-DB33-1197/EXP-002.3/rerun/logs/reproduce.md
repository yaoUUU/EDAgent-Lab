# 操作与复现

环境使用 Python 3.12.14、openpyxl 3.1.5、pdfplumber 0.11.9、pypdfium2 5.13.0、Pillow 13.0.0、Node.js v24.22.1、`@oai/artifact-tool` 2.8.158、Windows Excel 16.0 及 Microsoft Print to PDF。原输入见 `work/source`，实际版本采集见 [versions.txt](versions.txt)。[Git 起始记录](git-start.txt)保留本轮已有改动与未跟踪文件。阶段 A 运行时只读取已有脚本、原件及清单元数据。

复现时在隔离工作副本保留原 EXP-002.1、EXP-002.2、EXP-002.3 资格核查以及公共能力。在 `EXP-002.3/rerun/` 仅放本次 `scripts/` 和 `samples/selection.tsv`，新建以下目录再执行。命令从工作副本根目录运行。所有截图及原稿 PDF 的页码均从封面算起。

```powershell
$run = (Resolve-Path 'experiments/EXP-002-DB33-1197/EXP-002.3/rerun').Path
$runtime = 'C:/Users/23223/.cache/codex-runtimes/codex-primary-runtime/dependencies'
$python = "$runtime/python/python.exe"
New-Item -Type Directory -Force -Path @('logs','baseline','final','preview','comparison','validation','work/source','work/inventory' |
  ForEach-Object { Join-Path $run $_ }) | Out-Null
Copy-Item "$run/../input/1197.pdf","$run/../input/source.txt" "$run/work/source"
& $python -B -X utf8 "$run/scripts/prepare.py"
& $python -B -X utf8 tools/forms.py scan "$run/work/source/1197.pdf" --sha256 ((Get-Content "$run/work/source/source.txt")[2]) -o "$run/work/inventory/scan.json"
Push-Location "$run/work"
& $python -B -X utf8 '../../../scripts/raw.py'
Pop-Location
& "$run/scripts/stage-a.ps1" -Python $python -NodeRoot "$runtime/node"
& $python -B -X utf8 "$run/scripts/source-preview.py"
```

阶段 A 的 `catalog.py` 复核固定片段 ID，`model.py` 和 `improve.py` 分别重建，原有 `build.mjs`、`print.ps1` 写入及导出。阶段 A 脚本保留两次实际 XLSX、模型、失败记录及摘要。运行历史校验保留原稿裁图和基线结果。

```powershell
$env:PYTHONPATH = (Resolve-Path tools).Path
New-Item -Type Directory -Force -Path "$run/work/logs","$run/work/comparison" | Out-Null
Copy-Item "$run/logs/print-baseline.txt","$run/logs/print-improved.txt" "$run/work/logs"
Push-Location "$run/work"
& $python -B -X utf8 '../../../scripts/audit.py' baseline
& $python -B -X utf8 '../../../scripts/audit.py' improved
Pop-Location
& $python -B -X utf8 "$run/scripts/stage_b_model.py"
& "$run/scripts/build-native.ps1" -NodeRoot "$runtime/node"
& $python -B -X utf8 "$run/scripts/fit.py"
& "$run/scripts/render-final.ps1"
& $python -B -X utf8 "$run/scripts/validate.py"
& $python -B -X utf8 "$run/scripts/prepare.py" --verify
```

阶段 B 的输入是本轮已封存模型与同一份原始 PDF。新策略、空间计划、优化前后试填工作簿分别位于 `validation/policies/`、`work/fit/表号/plan.json`、`work/fit/表号/`。之后实际渲染图形与混色字并生成 PDF。验证时首先核验首轮和改进版封存摘要，再读取旧 Excel 对照。只在这一步读取 15 张目标的历史成品。10.3.5 的颜色复核前版本及其原校验记录保存在 `work/b-before-color-review/`。复现脚本已包含最终修正。

场景适用范围为本份浙江发布稿和当前 Windows Excel 引擎。Skill 的目录、可填区域、工作表和打印页判断经过 Agent 检查。普通几何、静态验证、增量优化及打印测量已实际调用。待验证规则只用于复核，不将样本特例写入公共能力。

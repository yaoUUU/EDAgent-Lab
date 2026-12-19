# 复现与执行记录

起点是 [commit.txt](commit.txt) 中的 commit 与 [git-start.txt](git-start.txt) 中的脏工作区，包含 EXP-002.2 在本地沉淀的未提交版本。以 [frozen-before.json](frozen-before.json) 复核完整输入状态，不能仅按 commit 还原。哈希覆盖 Git 跟踪以及未忽略、未跟踪文件，排除本实验目录。

复现时在 EXP-002.3 同级建立新目录，将 `scripts/audit_history.py` 放入其 `scripts`，建立 `input`、`samples`、`logs`、`validation`、`preview`。在仓库根目录运行以下命令，将第一行指向新目录。使用 [本轮版本](versions.txt) 中的 Python 和依赖。本轮的 Node 与系统 Excel 版本只做了环境盘点。Excel COM 和 Node 包未调用。

```powershell
$e = 'experiments/EXP-002-DB33-1197/EXP-002.3-replay'
$p = 'C:/Users/23223/.cache/codex-runtimes/codex-primary-runtime/dependencies/python/python.exe'
& $p -B -X utf8 "$e/scripts/audit_history.py" --snapshot "$e/logs/frozen-before.json"
Copy-Item experiments/EXP-002-DB33-1197/source/1197.pdf "$e/input/1197.pdf"
Copy-Item experiments/EXP-002-DB33-1197/source/source.txt "$e/input/source.txt"
& $p -B -X utf8 tools/forms.py scan "$e/input/1197.pdf" --sha256 ((Get-Content "$e/input/source.txt" -Encoding utf8)[2]) -o "$e/validation/scan.json"
& $p -B -X utf8 -m unittest discover -s benchmarks -v
& $p -B -X utf8 "$e/scripts/audit_history.py"
& $p -B -X utf8 "$e/scripts/audit_history.py" --source-evidence
```

核对逐页填写标记、编号索引和附录图，形成 `validation/source-review.md`。本轮初次审阅还保存了 [文字摘录](source-review-extracts.txt)。确认 0 张后运行以下命令，检查冻结快照一致、无新 Excel，并记录实际结束时间。

```powershell
& $p -B -X utf8 "$e/scripts/audit_history.py" --lock-empty
& $p -B -X utf8 "$e/scripts/audit_history.py" --snapshot "$e/logs/frozen-after.json"
if ((Get-FileHash "$e/logs/frozen-before.json").Hash -ne (Get-FileHash "$e/logs/frozen-after.json").Hash) {
    throw 'Frozen files changed'
}
Get-ChildItem "$e" -File -Recurse -Filter '*.xlsx'
```

[扫描日志](scan.txt)与[回归日志](regression.txt)分别记录退出码和实测用时。历史回归测试临时生成的对照件由测试清理，未交付或计入本轮新表。

"""Lock an eligible sample list and hash the frozen procedures and prior audit."""
import csv
import hashlib
import json
from pathlib import Path
import sys


RUN = Path(__file__).resolve().parents[1]
PRIOR = RUN.parent
OLD = PRIOR.parent
ROOT = OLD.parents[1]


def sha(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def write_json(path, data):
    with path.open("x", encoding="utf8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)


def read_rows(path, delimiter=","):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream, delimiter=delimiter))


def frozen():
    roots = [ROOT / ".agents/skills", ROOT / "tools", ROOT / "experience", ROOT / "docs",
             OLD / "scripts", PRIOR]
    paths = [ROOT / "AGENTS.md"]
    for folder in roots:
        paths.extend(p for p in folder.rglob("*") if p.is_file() and RUN not in p.parents
                     and "__pycache__" not in p.parts)
    return {p.relative_to(ROOT).as_posix(): sha(p) for p in sorted(set(paths))}


def prepare():
    selection = read_rows(RUN / "samples/selection.tsv", "\t")
    history = read_rows(PRIOR / "samples/history-1197.csv")
    eligible = {r["原表号"]: r for r in history if r["EXP-002.1首轮"] == "工作簿及打印PDF"
                and r["EXP-002.1调试交付"] == "否" and r["EXP-002.2人工验收"] == "否"}
    groups = json.loads((OLD / "inventory/groups.json").read_text(encoding="utf8"))
    groups = {g["k"]: g for g in groups if g["biz"]}
    ids = [r["表号"] for r in selection]
    assert len(eligible) == 64 and len(ids) == len(set(ids)) == 15 and set(ids) <= eligible.keys()
    rows = []
    for n, row in enumerate(selection, 1):
        key = row["表号"]
        old = eligible[key]
        rows.append({"样本": n} | row | {
            "名称": old["名称"], "物理页": old["物理页"], "印刷页": old["印刷页"],
            "原稿片段(物理页:零基序号)": " ".join(f"{p}:{i}" for p, i in groups[key]["parts"]),
            "历史处理": "EXP-002.1仅首轮生成，未优化，未人工验收",
        })
    path = RUN / "samples/fixed.csv"
    with path.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    (RUN / "work/inventory/sample.txt").write_text(" ".join(ids), encoding="utf8")
    expected = (RUN / "work/source/source.txt").read_text(encoding="utf-8-sig").splitlines()[2].lower()
    assert sha(RUN / "work/source/1197.pdf") == expected
    write_json(RUN / "samples/lock.json", {
        "count": len(ids), "eligible": len(eligible), "sample_sha256": sha(path),
        "selection_sha256": sha(RUN / "samples/selection.tsv"), "source_sha256": expected,
        "keys": ids,
    })
    write_json(RUN / "logs/frozen-before.json", frozen())


if __name__ == "__main__":
    if len(sys.argv) == 1:
        prepare()
    else:
        before = json.loads((RUN / "logs/frozen-before.json").read_text(encoding="utf8"))
        after = frozen()
        lock = json.loads((RUN / "samples/lock.json").read_text(encoding="utf8"))
        assert sha(RUN / "samples/fixed.csv") == lock["sample_sha256"]
        write_json(RUN / "validation/freeze.json", {"files": len(before), "unchanged": before == after})
        assert before == after

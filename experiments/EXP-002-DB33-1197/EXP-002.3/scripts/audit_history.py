"""Reconcile archived artifacts and the frozen inventory. Never writes templates."""

import argparse
from collections import Counter
import csv
import hashlib
from io import BytesIO
import json
from pathlib import Path
import re
import subprocess
import zipfile


HERE = Path(__file__).resolve().parents[1]
E2 = HERE.parent
ROOT = E2.parents[1]
E1 = E2.with_name("EXP-001-DB33-1192")
ACCEPTED = ROOT / "benchmarks/exp0022"


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def digest(path):
    with path.open("rb") as stream:
        return hashlib.file_digest(stream, "sha256").hexdigest()


def workbook_ids(folder):
    return {path.stem for path in folder.glob("*.xlsx") if not path.name.startswith("~$")}


def csv_read(path):
    with path.open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


def csv_write(path, columns, rows):
    with path.open("x", encoding="utf-8-sig", newline="") as stream:
        writer = csv.DictWriter(stream, fieldnames=columns)
        writer.writeheader()
        writer.writerows(rows)


def json_write(path, data):
    with path.open("x", encoding="utf-8", newline="\n") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)
        stream.write("\n")


def snapshot(dest):
    selected = HERE.relative_to(ROOT).as_posix() + "/"
    paths = subprocess.check_output(
        ["git", "ls-files", "-z", "--cached", "--others", "--exclude-standard"],
        cwd=ROOT,
    ).decode("utf-8").split("\0")
    entries = {}
    for name in sorted(set(paths)):
        if name and not name.startswith(selected):
            path = ROOT / name
            entries[name] = digest(path) if path.is_file() else None
    json_write(dest, entries)


def audit():
    inventory = csv_read(E2 / "inventory/tables.csv")
    business = [row for row in inventory if row["业务候选"] == "是"]
    business_ids = {row["原表号"] for row in business}
    first = workbook_ids(E2 / "baseline/output")
    first_base = workbook_ids(E2 / "baseline/base")
    first_preview = {path.stem for path in (E2 / "baseline/preview").glob("*.pdf")}
    first_failures = dict(load(E2 / "baseline/fail.json"))
    first_ledger = {
        row["原表号"] for row in csv_read(E2 / "logs/first-tables.csv")
        if row["制作Excel"] == "是"
    }
    model_ids = set(load(E2 / "baseline/model.json"))
    fixed_21 = set((E2 / "inventory/sample.txt").read_text(encoding="utf-8-sig").split())
    with zipfile.ZipFile(E2 / "EXP-002.1-Excel.zip") as archive:
        delivered_21 = {
            Path(name).stem.removeprefix("表").split(maxsplit=1)[0]
            for name in archive.namelist() if name.endswith(".xlsx")
        }
    tuned_21 = workbook_ids(E2 / "improved/output")
    reference_22 = load(ACCEPTED / "manifest.json")
    accepted_22 = set(reference_22)
    if not (
        len(business) == len(business_ids)
        and first == first_base == first_preview == model_ids
        and not first.intersection(first_failures)
        and first_ledger == first.union(first_failures) == business_ids
        and fixed_21 == delivered_21 == tuned_21 == accepted_22
        and accepted_22 == workbook_ids(ACCEPTED / "accepted")
        and accepted_22 == workbook_ids(ACCEPTED / "original")
        and accepted_22 == workbook_ids(E2 / "EXP-002.2/optimized")
        and accepted_22 <= business_ids
    ):
        raise ValueError("Historical artifact identities disagree. Inspect before locking samples.")
    reference_hashes = []
    for key, record in sorted(reference_22.items()):
        for folder, field in (("original", "original"), ("accepted", "accepted")):
            path = ACCEPTED / folder / (key + ".xlsx")
            actual = digest(path)
            reference_hashes.append({
                "表号": key, "版本": folder, "存档": path.relative_to(ROOT).as_posix(),
                "预期SHA256": record[field], "实测SHA256": actual,
                "一致": "是" if actual == record[field] else "否",
            })
        if digest(E2 / "EXP-002.2/optimized" / (key + ".xlsx")) != record["accepted"]:
            raise ValueError(f"Accepted output differs from manifest: {key}")
    csv_write(HERE / "validation/accepted-22-hashes.csv", list(reference_hashes[0]), reference_hashes)
    if any(row["一致"] != "是" for row in reference_hashes):
        raise ValueError("Historical fixture hash mismatch")

    historical = []
    frozen = []
    for row in inventory:
        key = row["原表号"]
        is_business = row["业务候选"] == "是"
        attempted = is_business and key in first_ledger
        created = is_business and key in first
        accepted = is_business and key in accepted_22
        if is_business and not (attempted or accepted):
            frozen.append(row)
        historical.append(row | {
            "EXP-002.1首轮": "工作簿及打印PDF" if created else
            "生成失败" if attempted else "—",
            "首轮证据": f"baseline/output/{key}.xlsx" if created else
            f"baseline/fail.json · {first_failures[key]}" if attempted else "",
            "EXP-002.1调试交付": "是" if is_business and key in tuned_21 else "否",
            "EXP-002.2人工验收": "是" if accepted else "否",
            "资格判断": "完整未触达" if is_business and not (attempted or accepted) else
            "历史已触达" if is_business else "参考查用表",
        })
    csv_write(HERE / "samples/history-1197.csv", list(historical[0]), historical)
    e1_inventory = csv_read(E1 / "inventory/tables.csv")
    e1_ids = workbook_ids(E1 / "output-r3")
    e1 = [row | {"R3已生成": "是" if Path(row["文件"]).stem in e1_ids else "否"}
          for row in e1_inventory]
    csv_write(HERE / "samples/history-1192.csv", list(e1[0]), e1)

    prior_scan = load(E2 / "inventory/scan.json")
    scan = load(HERE / "validation/scan.json")
    if scan["sha256"].lower() != prior_scan["sha256"].lower():
        raise ValueError("The source scan uses a different PDF")
    if [page["page"] for page in scan["pages"]] != list(range(1, scan["total"] + 1)):
        raise ValueError("Physical pages are not continuous")
    page_set = set()
    business_fragments = set()
    for group in load(E2 / "inventory/groups.json"):
        if group["biz"]:
            page_set.update(range(group["head"], group["parts"][-1][0] + 1))
            business_fragments.update(tuple(part) for part in group["parts"])
    screens = []
    for earlier, current in zip(prior_scan["pages"], scan["pages"], strict=True):
        number = current["page"]
        if (earlier["page"], earlier["tables"], earlier["text"]) != (
            number, current["tables"], current["text"]
        ):
            raise ValueError(f"Historical scan differs at physical page {number}")
        compact = re.sub(r"\s+", "", current["text"])
        flags = [flag for flag in ("专业监理工程师", "检查员", "编号：", "□□□") if flag in compact]
        screens.append({
            "物理页": number,
            "网格片段": len(current["tables"]),
            "历史已归组业务片段": sum((number, i) in business_fragments
                              for i in range(len(current["tables"]))),
            "落在历史业务表页段": "是" if number in page_set else "否",
            "填写标记": "、".join(flags),
            "需核查": "是" if flags and number not in page_set else "否",
        })
    csv_write(HERE / "validation/page-screen.csv", list(screens[0]), screens)
    if frozen:
        raise ValueError("Eligible candidates exist. Review and choose samples before generating.")
    summary = {
        "pdf_pages": scan["total"],
        "grid_fragments": sum(len(page["tables"]) for page in scan["pages"]),
        "catalog_rows": len(inventory),
        "business_tables": len(business),
        "baseline_xlsx": len(first),
        "baseline_failures": first_failures,
        "fixed_21_and_accepted_22": sorted(accepted_22),
        "baseline_only": len(first - accepted_22),
        "exp001_r3_standard": "DB33/T 1192-2020",
        "exp001_r3_workbooks": sorted(e1_ids),
        "out_of_business_pages_with_markers": [
            row for row in screens if row["需核查"] == "是"
        ],
        "unexposed_inventory_count": len(frozen),
    }
    json_write(HERE / "validation/history-summary.json", summary)
    print(json.dumps(summary, ensure_ascii=False, indent=2))


def lock_empty():
    summary = load(HERE / "validation/history-summary.json")
    review = HERE / "validation/source-review.md"
    if summary["unexposed_inventory_count"] != 0 or not review.is_file():
        raise ValueError("Review inventory eligibility and document the source decision first.")
    fixed = HERE / "samples/fixed.csv"
    csv_write(
        fixed,
        ["样本编号", "表号", "名称", "物理页", "印刷页", "结构类型", "复杂度", "选择原因", "历史相似程度"],
        [],
    )
    json_write(HERE / "samples/lock.json", {
        "count": 0,
        "sha256": digest(fixed),
        "history_audit_sha256": digest(HERE / "validation/history-summary.json"),
        "source_review_sha256": digest(review),
    })


def source_evidence():
    import pypdfium2

    pages = load(HERE / "validation/scan.json")["pages"]
    flagged = load(HERE / "validation/history-summary.json")["out_of_business_pages_with_markers"]
    page_numbers = {1, 2, 159, 160, 161, 164, len(pages)}
    page_numbers.update(row["物理页"] for row in flagged)
    with pypdfium2.PdfDocument(HERE / "input/1197.pdf") as document:
        for number in sorted(page_numbers):
            page = document[number - 1]
            try:
                path = HERE / "preview" / f"source-{number:03}.png"
                with BytesIO() as stream:
                    page.render(scale=1.3).to_pil().save(stream, format="PNG")
                    png = stream.getvalue()
                if path.is_file():
                    if path.read_bytes() != png:
                        raise ValueError(f"Existing screenshot differs: {path}")
                else:
                    with path.open("xb") as stream:
                        stream.write(png)
            finally:
                page.close()

    def normalize_code(code):
        code = re.sub(r"\s+", "", code.removeprefix("编号："))
        return code.replace("（", "(").replace("）", ")")

    rows = []
    for number in (14, 15, 16):
        for line in pages[number - 1]["text"].splitlines():
            match = re.match(r"^(\d{6}□□□(?:\s*[（(]\d+[）)])?)\s*(.*)$", line)
            if match:
                rows.append({"物理页": number, "索引编号": normalize_code(match[1]), "索引表名": match[2]})
    csv_write(HERE / "validation/reference-index.csv", list(rows[0]), rows)
    indexed = Counter(row["索引编号"] for row in rows)
    body = Counter(
        normalize_code(row["编号"]) for row in csv_read(HERE / "samples/history-1197.csv")
        if row["业务候选"] == "是"
    )
    json_write(HERE / "validation/reference-index-diff.json", {
        "index_counts_by_page": dict(Counter(row["物理页"] for row in rows)),
        "index_only_or_higher_count": dict(indexed - body),
        "body_only_or_higher_count": dict(body - indexed),
    })


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    action = parser.add_mutually_exclusive_group()
    action.add_argument("--snapshot", type=Path)
    action.add_argument("--lock-empty", action="store_true")
    action.add_argument("--source-evidence", action="store_true")
    args = parser.parse_args()
    if args.snapshot:
        snapshot(args.snapshot)
    elif args.lock_empty:
        lock_empty()
    elif args.source_evidence:
        source_evidence()
    else:
        audit()

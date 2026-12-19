"""Prepare source-conditioned filling policies and invoke the frozen space optimizer."""
import math
from pathlib import Path
import re
import sys
import unicodedata

from openpyxl.utils import get_column_letter
from prepare import ROOT, RUN, write_json

sys.path.insert(0, str(ROOT))
from tools import forms, space

from stage_b_model import addr, compact, model


LABELS = {
    "单位(子单位)工程名称": "江南创新产业园二期工程",
    "分部(子分部)工程名称": "地基与基础",
    "分项工程名称": "样板区地基处理",
    "施工单位": "浙江示例建设工程集团有限公司",
    "项目负责人": "陈工",
    "检验批容量": "24处",
    "分包单位": "浙江示例岩土工程有限公司",
    "分包单位项目负责人": "王工",
    "检验批部位": "北区 A-1～A-3 轴",
    "施工依据": "施工方案示例（2026-12）",
    "验收依据": "DB33/T 1197-2020",
}


def normalized(value):
    return unicodedata.normalize("NFKC", compact(value))


def approx_advance(text):
    return sum(1 if ord(c) > 127 else .58 for c in text)


def record_sample(context):
    for pattern, sample in (
        (r"mm", "实测+4mm\n复测+3mm"),
        (r"MPa", "实测0.08MPa\n已复测"),
        (r"[0-9]+%", "实测96%\n已复测"),
        (r"℃", "实测8℃\n已复测"),
        (r"[0-9]+s", "实测25s\n已复测"),
    ):
        if re.search(pattern, context, re.I):
            return sample
    return "现场复核\n见试填记录"


def make_fields(table, sheet):
    cells = table["layout"]
    widths = table["X"]
    pending = {}

    def add(cell, role, sample, priority, floor=0):
        ref = addr(cell)
        cell_width = widths[cell["p"]] - widths[cell["i"]]
        font_size = cell["size"]
        units = max(1, (.91*cell_width - 4)/font_size)
        lines = sum(max(1, math.ceil(approx_advance(v)/units)) for v in sample.splitlines())
        target = max(floor, math.ceil(lines * font_size * 1.34 + 5))
        field = dict(ref=ref, role=role, sample=sample, target=target, priority=priority)
        if ref in sheet["values"]:
            field["existing"] = sheet["values"][ref]
        if ref in pending:
            raise ValueError(f"Ambiguous input field {ref}")
        pending[ref] = field

    headers = {normalized(c["s"]): c for c in cells if c["s"] and c["j"] <= table["frame"][0]+5}
    roles = {"最小/实际抽样数量": ("抽样数量", "3/3"),
             "检查记录": ("检查记录", None), "检查结果": ("检查结果", "符合")}
    columns = [(headers[label], role, sample) for label, (role, sample) in roles.items()]
    detail_start = max(c["q"] for c, _, _ in columns)
    detail_end = min(c["j"] for c in cells if normalized(c["s"]) == "施工单位检查结果")
    for cell in cells:
        token = normalized(cell["s"])
        if cell["j"] < detail_start and token in LABELS:
            field = [c for c in cells if c["j"] == cell["j"] and c["i"] == cell["p"] and not c["s"]]
            if len(field) != 1:
                raise ValueError(f"Cannot identify a unique entry field next to {token}")
            add(field[0], token, LABELS[token], 1, 17)
        if detail_start <= cell["j"] < detail_end and not token:
            context = [c["s"] for c in cells if c["j"] <= cell["j"] < c["q"]
                       and c["p"] <= columns[0][0]["i"] and c["s"]]
            if not any(c["j"] == cell["j"] and c["p"] <= columns[0][0]["i"] and c["s"] for c in cells):
                # Leave source-only blank rows and split divider rows available in the empty template.
                continue
            for column, role, sample in columns:
                if column["i"] <= cell["i"] < cell["p"] <= column["p"]:
                    add(cell, role, sample or record_sample("".join(context)), 2, 18)
        if token == "年月日":
            add(cell, "日期", "2026年12月18日", 0)
        elif token.startswith(("专业工长或施工员:", "项目专业质量检查员:", "专业监理工程师或")):
            lines = cell["s"].splitlines()
            if any("监理" in line for line in lines):
                names = "\n".join(line.rstrip() + " 周工" for line in lines)
                add(cell, "监理验收结论和签字", "模拟复核，记录齐备。\n" + names, 0, 37)
            elif len(lines) == 1:
                add(cell, "施工分栏签字", lines[0] + " 李工", 0, 20)
            else:
                names = "\n".join(line.rstrip() + " " + name for line, name in zip(lines, ("李工", "赵工"), strict=True))
                add(cell, "施工检查结论和签字", "模拟自检，所列记录齐备。\n" + names, 0, 47)
    return list(pending.values())


def main():
    native = RUN / "work/b-native/baseline"
    staging = RUN / "work/fit"
    staging.mkdir(exist_ok=True)
    configs = RUN / "validation/policies"
    configs.mkdir(exist_ok=True)
    tables = model.read(str(native / "model.json"))
    status = {}
    for key, (table,) in tables.items():
        try:
            source = native / "output" / (key + ".xlsx")
            loaded = forms.inspect_book(source)
            sheet = loaded["sheets"][0]
            cuts = [0, *sheet["breaks"], sheet["rows"]]
            budgets = []
            for lo, hi in zip(cuts, cuts[1:]):
                printed_height = sum(sheet["heights"][str(row)] for row in range(lo + 1, hi + 1))
                # Reserve a conservative margin in the existing 98% Excel print setup.
                budgets.append(max(0, round(702 - printed_height, 2)))
            fields = make_fields(table, sheet)
            policy = {"sha256": loaded["sha256"], "sheets": {
                sheet["name"]: {"step": .75, "tolerance": .8, "budgets": budgets, "fields": fields}}}
            write_json(configs / f"{key}.json", policy)
            plan = space.run(source, policy, staging / key)["sheets"][0]
            status[key] = {"fields": len(fields), "resized_rows": len(plan["changes"]),
                           "roles": sorted({f["role"] for f in fields}),
                           "remaining": [f["ref"] for f in plan["fields"] if f["review"]]}
        except Exception as exc:
            status[key] = {"error": f"{type(exc).__name__}: {exc}"}
        print(key, status[key])
    write_json(RUN / "validation/fit-status.json", status)


if __name__ == "__main__":
    main()

"""Check delivery files, compare the two trials, and build the reviewer index and ZIP."""
from collections import Counter
import csv
from html import escape
import json
from pathlib import Path
import sys
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
import pdfplumber
import pypdfium2
from PIL import Image, ImageChops

from prepare import OLD, ROOT, RUN, read_rows, sha, write_json

sys.path.insert(0, str(ROOT))
from tools import clearance, forms


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def norm_count(values):
    return Counter(forms.norm("".join(values)))


def pos(cell):
    return get_column_letter(cell["i"] + 1) + str(cell["j"] + 1)


def combine(images, horizontal=False, gap=24):
    widths, heights = zip(*(im.size for im in images))
    size = ((sum(widths)+gap*(len(widths)-1), max(heights)) if horizontal
            else (max(widths), sum(heights)+gap*(len(heights)-1)))
    out = Image.new("RGB", size, "white")
    offset = 0
    for im in images:
        out.paste(im, (offset, 0) if horizontal else (0, offset))
        offset += (im.width if horizontal else im.height) + gap
    return out


def make_comparison(key):
    with Image.open(RUN / "work/comparison" / (key + "-source.png")) as source:
        original = source.convert("RGB")
    pages = []
    with pypdfium2.PdfDocument(RUN / "preview/final" / (key + ".pdf")) as pdf:
        for page in pdf:
            im = page.render(scale=2).to_pil().convert("RGB")
            pages.append(im.crop(ImageChops.invert(im).getbbox()))
            page.close()
    combine([original, combine(pages)], horizontal=True).save(RUN / "comparison" / (key + ".png"))


def red_chars(chars, box=None):
    def red(char):
        color = char["non_stroking_color"]
        if not char["text"].strip() or len(color) != 3 or color[0] - color[1] <= .4:
            return False
        return box is None or (
            box[0] <= (char["x0"]+char["x1"])/2 < box[2]
            and box[1] <= (char["top"]+char["bottom"])/2 < box[3])
    return Counter(char["text"] for char in chars if red(char))


def verify_one(sample, table, first, hints, source_pdf):
    key = sample["表号"]
    path = RUN / "final" / (key + ".xlsx")
    actual = forms.inspect_book(path)
    sheet = actual["sheets"][0]
    trials = RUN / "work/fit" / key
    plan = load(trials / "plan.json")
    trial = plan["sheets"][0]
    expected = {pos(c): c["s"] for c in table["layout"] if c["s"]}
    merges = [
        pos(c) + ":" + get_column_letter(c["p"]) + str(c["q"])
        for c in table["layout"] if c["p"]-c["i"]+c["q"]-c["j"] > 2
    ]
    last_col, last_row = len(table["X"])-1, len(table["Y"])-1
    frame_start, frame_end = table["frame"]
    rule = {"name": table["name"], "rows": last_row, "cols": last_col, "breaks": table["breaks"],
            "cells": expected, "merges": merges,
            "frame": f"A{frame_start+1}:{get_column_letter(last_col)}{frame_end}"}
    static = forms.check(actual, {"sheets": [rule]})
    area = "$A$1:$" + get_column_letter(last_col) + "$" + str(last_row)
    checks = {
        "static": static["ok"],
        "all_fixed_cells_and_merges": sheet["values"] == expected and sorted(merges) == sheet["merges"],
        "source_characters": norm_count(expected.values()) == norm_count([first["ref"]]),
        "a4_print_area": area in sheet["area"] and str(sheet["paper"]) == "9" and sheet["orientation"] == "portrait",
    }
    workbook = load_workbook(path, rich_text=True)
    ws = workbook.active
    fields = load(RUN / "validation/policies" / (key + ".json"))["sheets"][table["name"]]["fields"]
    checks["editable_static_cells"] = (
        not ws.protection.sheet and all(ws[ref].data_type != "f" for ref in sheet["values"]) and
        all(str(ws[f["ref"]].value or "") == f.get("existing", "") for f in fields))
    checks["objects_retained"] = len(ws._images) == len(hints["figures"])
    workbook.close()
    source_red = Counter()
    for part_index, fragment in enumerate(sample["原稿片段(物理页:零基序号)"].split()):
        page, index = map(int, fragment.split(":"))
        _, boxes, _ = load(RUN / "work/inventory/raw" / (str(page) + ".json"))
        left, top, right, bottom = boxes[index]["box"]
        source_red.update(red_chars(source_pdf.pages[page - 1].chars,
                                    (left, top - (42 if part_index == 0 else 0), right, bottom)))
    with pdfplumber.open(RUN / "preview/final" / (key + ".pdf")) as pdf:
        checks["printed_a4_and_artwork"] = (
            all(abs(p.width-595.28)<2 and abs(p.height-841.89)<2 for p in pdf.pages)
            and sum(len(p.images) for p in pdf.pages) == len(hints["figures"]))
        printed_red = red_chars(char for page in pdf.pages for char in page.chars)
        checks["printed_red_characters"] = printed_red == source_red

    measured, printing, serialized = {}, {}, {}
    for kind in ("final", "before", "filled"):
        book_path = path if kind == "final" else trials / (kind + ".xlsx")
        print_path = RUN / "preview" / kind / (key + ".pdf")
        inspected = actual if kind == "final" else forms.inspect_book(book_path)
        printing[kind] = forms.print_check(inspected, print_path, len(table["breaks"])+1, strict_breaks=True)
        if kind != "final":
            serialized[kind] = inspected["sheets"][0]["values"] == (expected | trial["samples"])
            measured[kind] = clearance.measure(book_path, print_path, plan, {
                table["name"]: {"X": table["X"], "frame": table["frame"]},
            }, .5)
    checks["filled_save_and_reopen"] = all(serialized.values())
    checks["pdf_round_trip"] = all(item["ok"] for item in printing.values())
    checks["trial_clearance"] = not any(item["review"] for item in measured["filled"])
    make_comparison(key)

    # Historical workbooks are consulted only after validating the Stage A seal.
    old_path = OLD / "baseline/output" / (key + ".xlsx")
    historical = forms.inspect_book(old_path)["sheets"][0]
    history_delta = {
        "first_historical_sha256": sha(old_path),
        "text_multiset_unchanged": norm_count(historical["values"].values()) == norm_count(sheet["values"].values()),
        "old_cells": len(historical["values"]), "current_cells": len(expected),
        "old_merges": len(historical["merges"]), "current_merges": len(merges),
        "old_print_pages": 1+len(historical["breaks"]), "current_print_pages": printing["final"]["pages"],
    }
    write_json(RUN / "validation/forms" / (key + ".json"), {
        "checks": checks, "static_errors": static["errors"], "rule": rule, "printing": printing,
        "clearance": measured, "history_delta": history_delta, "sha256": actual["sha256"],
        "red_characters": {"source": source_red, "printed": printed_red},
        "estimated_unmet": [f["ref"] for f in trial["fields"] if f["review"]],
    })
    return {
        "表号": key, "名称": sample["名称"], "文件名称": path.name, "文件路径": path.relative_to(RUN).as_posix(),
        "字节": path.stat().st_size, "SHA256": actual["sha256"],
        "自动检查": "通过" if all(checks.values()) else "失败",
        "整体验收": "待人工复核" if all(checks.values()) else "验证失败",
        "最终打印页数": printing["final"]["pages"], "试填格数": len(trial["samples"]),
        "增高行数": len(trial["changes"]),
        "优化前贴边或重叠提示": sum(f["review"] for f in measured["before"]),
        "优化后贴边或重叠提示": sum(f["review"] for f in measured["filled"]),
        "优化后策略估算未达": sum(f["review"] for f in trial["fields"]),
    }


def reviewer_index(rows, samples):
    lines = [
        '<!doctype html><html lang="zh-CN"><meta charset="utf-8">',
        '<meta name="viewport" content="width=device-width,initial-scale=1">',
        '<title>EXP-002.3 打印对照</title>',
        '<style>body{font:16px/1.6 system-ui,sans-serif;max-width:1100px;margin:2rem auto;padding:0 1rem}'
        'img{display:block;width:100%;height:auto;border:1px solid #ccc}details{border-bottom:1px solid #ddd;'
        'padding:1rem 0}a{margin-right:1rem} summary{cursor:pointer}</style>',
        '<h1>EXP-002.3 打印对照</h1><p>展开表格查看对照。左侧为原稿片段，右侧为 Excel 实际打印结果。'
        '模拟试填值仅存在于试填副本。</p>',
    ]
    for row, sample in zip(rows, samples, strict=True):
        key, name = row["表号"], escape(row["名称"])
        pages = sorted({int(p.split(":")[0]) for p in sample["原稿片段(物理页:零基序号)"].split()})
        source = "".join(f'<a href="../preview/source/{p:03}.png">原稿第 {p} 页</a>' for p in pages)
        lines.extend([
            f'<details><summary>{key} {name} · 自动检查{row["自动检查"]} · {row["整体验收"]}</summary>',
            f'<p>{source}<a href="../final/{key}.xlsx">Excel</a>'
            f'<a href="../preview/final/{key}.pdf">打印 PDF</a>'
            f'<a href="../preview/before/{key}.pdf">原高试填</a>'
            f'<a href="../preview/filled/{key}.pdf">优化试填</a>'
            f'<a href="../validation/forms/{key}.json">检查明细</a></p>',
            f'<a href="{key}.png"><img src="{key}.png" alt="{key} 左原稿右打印对照" loading="lazy"></a></details>',
        ])
    (RUN / "comparison/index.html").write_text("\n".join(lines) + "\n", encoding="utf8")


def main():
    samples = read_rows(RUN / "samples/fixed.csv")
    lock = load(RUN / "samples/lock.json")
    assert sha(RUN / "samples/fixed.csv") == lock["sample_sha256"]
    for name, folder in (("baseline", "baseline"), ("improved", "baseline/historical-adapter")):
        for row in read_rows(RUN / "validation" / (name + "-seal.csv")):
            assert sha(RUN / folder / Path(row["Path"]).name) == row["Hash"].lower()
    assert {p.stem for p in (RUN / "final").glob("*.xlsx")} == set(lock["keys"])
    first = load(RUN / "baseline/model.json")
    models = load(RUN / "work/b-native/baseline/model.json")
    options = load(RUN / "validation/source-artwork-and-color.json")
    (RUN / "validation/forms").mkdir(exist_ok=True)
    rows = []
    with pdfplumber.open(RUN / "work/source/1197.pdf") as source_pdf:
        for sample in samples:
            key = sample["表号"]
            row = verify_one(sample, models[key][0], first[key][0], options[key], source_pdf)
            rows.append(row)
            print(key, row["字节"], row["自动检查"], row["试填格数"], row["优化后贴边或重叠提示"])
    with (RUN / "validation/delivery.csv").open("x", newline="", encoding="utf-8-sig") as stream:
        writer = csv.DictWriter(stream, list(rows[0]))
        writer.writeheader()
        writer.writerows(rows)
    reviewer_index(rows, samples)
    archive = RUN / "EXP-002.3-Excel-Templates.zip"
    with ZipFile(archive, "x", compression=ZIP_DEFLATED) as z:
        for row in rows:
            z.write(RUN / row["文件路径"], row["文件名称"])
    with ZipFile(archive) as z:
        assert not z.testzip() and set(z.namelist()) == {r["文件名称"] for r in rows}
        assert all(z.read(r["文件名称"]) == (RUN / r["文件路径"]).read_bytes() for r in rows)
    write_json(RUN / "validation/delivery-summary.json", {
        "count": len(rows), "automatic_checks_pass": sum(r["自动检查"] == "通过" for r in rows),
        "pending_human_review": sum(r["整体验收"] == "待人工复核" for r in rows),
        "totals": {k: sum(r[k] for r in rows) for k in (
            "最终打印页数", "试填格数", "增高行数", "优化前贴边或重叠提示", "优化后贴边或重叠提示", "优化后策略估算未达")},
        "zip": {"file": archive.name, "members": len(rows), "bytes": archive.stat().st_size, "sha256": sha(archive)},
    })


if __name__ == "__main__":
    main()

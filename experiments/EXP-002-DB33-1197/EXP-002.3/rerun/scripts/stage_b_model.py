"""Refine sealed, PDF-derived models and preserve source artwork as a local object."""
from collections import Counter
from pathlib import Path
import os
import re
import sys

import pdfplumber
import pypdfium2
from openpyxl.utils import get_column_letter

from prepare import OLD, ROOT, RUN, write_json

sys.path[:0] = [str(OLD / "scripts"), str(ROOT / "tools")]
import model


def compact(value):
    return "".join(value.split())


def span(cell):
    return cell["i"], cell["p"]


def addr(cell):
    return get_column_letter(cell["i"] + 1) + str(cell["j"] + 1)


def geometry(table, cell):
    i, p = span(cell)
    return (table["X"][i], table["Y"][cell["j"]], table["X"][p], table["Y"][cell["q"]])


def merge_labels(table, cut, first, second, separator=""):
    layout = table["layout"]
    upper = [c for c in layout if c["q"] == cut and compact(c["s"]) == first]
    lower = [c for c in layout if c["j"] == cut and compact(c["s"]) == second]
    pairs = [(a, b) for a in upper for b in lower if span(a) == span(b)]
    if len(pairs) != 1:
        raise ValueError(f"Cannot confirm continuation {first!r} / {second!r}")
    a, b = pairs[0]
    a["s"] = a["s"] + separator + b["s"]
    a["q"] = b["q"]
    if "B" in b["edges"]:
        a["edges"]["B"] = b["edges"]["B"]
    layout.remove(b)
    return a


def split_dates(table):
    for signature in list(table["layout"]):
        lines = signature["s"].splitlines()
        if len(lines) < 2 or compact(lines[-1]) != "年月日":
            continue
        at = signature["q"]
        table["Y"].insert(at, table["Y"][at] - 14)
        for cell in table["layout"]:
            for axis in ("j", "q"):
                if cell[axis] >= at:
                    cell[axis] += 1
        for name in ("frame", "offsets", "breaks"):
            table[name] = [r + (r >= at) for r in table[name]]
        date = signature | {
            "j": at, "s": "年    月    日", "align": "right",
            "edges": {key: v for key, v in signature["edges"].items() if key != "T"},
        }
        signature["q"] = at
        signature["s"] = "\n".join(lines[:-1])
        signature["edges"] = {key: v for key, v in signature["edges"].items() if key != "B"}
        table["layout"].append(date)


def source_features(group, table, document, raster, figures):
    """Locate source objects in the selected grid, preserving true text separately."""
    images = []
    mixed = []
    whole_red = []
    for part_index, (number, piece) in enumerate(group["parts"]):
        page = document.pages[number - 1]
        x, y, r, b = model.raw(number)[1][piece]["box"]
        skeleton = model.part(group, part_index, False)
        other = [c for c in table["layout"] if c["page"] == number]
        for source in skeleton["layout"]:
            l, t, h, v = geometry(skeleton, source)
            source_text = compact(source["s"])
            if source_text.startswith("表" + group["k"]):
                # Synthetic caption begins 42 points above the border. Bound it by the code row.
                t = max(t, y - 48)
            glyphs = [a for a in page.chars if a["text"].strip()
                      and l <= (a["x0"] + a["x1"])/2 < h and t <= (a["top"] + a["bottom"])/2 < v]
            red = [a for a in glyphs if a.get("non_stroking_color") == (.753, 0., 0.)]
            related = [c for c in other if abs(table["X"][c["i"]] - l) < 1.5
                       and abs(table["X"][c["p"]] - h) < 1.5 and compact(c["s"]) == source_text]
            if len(related) > 1:
                start_y = table["Y"][table["offsets"][part_index]]
                related = [c for c in related
                           if abs(table["Y"][c["j"]] - start_y - (t-skeleton["Y"][0])) < 1.5]
            if red and source_text and len(related) == 1:
                cell = related[0]
                cell["color"] = "#C00000"
                if len(red) == len(glyphs):
                    whole_red.append(cell)
                else:
                    chars = sorted(red, key=lambda a: (round((a["top"] + a["bottom"])/5), a["x0"]))
                    fragment = "".join(a["text"] for a in chars)
                    words = list(re.finditer(r"\S", cell["s"]))
                    start = source_text.find(fragment)
                    if fragment and start >= 0 and source_text.count(fragment) == 1 and len(words) == len(source_text):
                        begin, finish = words[start].start(), words[start + len(fragment) - 1].end()
                        mixed.append((cell, begin + 1, finish - begin))
        for obj in page.images:
            box = [obj[k] for k in ("x0", "top", "x1", "bottom")]
            if not (x <= box[0] < box[2] <= r and y <= box[1] < box[3] <= b):
                continue
            matches = []
            for source in skeleton["layout"]:
                l, t, h, v = geometry(skeleton, source)
                if l <= box[0] < box[2] <= h and t <= box[1] < box[3] <= v:
                    matches.append(source)
            if len(matches) != 1:
                raise ValueError(f"Image outside a unique table cell at PDF page {number}")
            source = matches[0]
            row = table["offsets"][part_index] + source["j"]
            left, _, right, _ = geometry(skeleton, source)
            dest = [c for c in other if c["j"] == row and abs(table["X"][c["i"]] - left) < 1.5
                    and abs(table["X"][c["p"]] - right) < 1.5]
            if len(dest) != 1 or dest[0]["s"]:
                raise ValueError(f"Image overlaps an existing data cell at PDF page {number}")
            image = figures / f'{group["k"]}-{number}-{len(images)+1}.png'
            rp = raster[number-1]
            scale = 3
            full = rp.render(scale=scale).to_pil()
            full.crop(tuple(round(i*scale) for i in box)).save(image)
            rp.close()
            images.append((dest[0], dict(path=image.relative_to(RUN).as_posix(), physical_page=number,
                                         box=box, width=box[2]-box[0], height=box[3]-box[1])))
        page.close()
    return images, mixed, whole_red


def refine():
    baseline = model.read(str(RUN / "baseline/model.json"))
    historical = model.read(str(RUN / "baseline/historical-adapter/model.json"))
    keys = model.read(str(RUN / "samples/lock.json"))["keys"]
    work = RUN / "work"
    os.chdir(work)
    groups = {g["k"]: g for g in model.read("inventory/groups.json") if g["biz"]}
    figures = RUN / "preview/source/objects"
    figures.mkdir(exist_ok=True)
    out = work / "b-native/baseline"
    out.mkdir(parents=True, exist_ok=True)
    for name in ("output", "preview"):
        (out / name).mkdir(exist_ok=True)
    tables, hints, decisions = {}, {}, {}
    with pdfplumber.open("source/1197.pdf") as document, pypdfium2.PdfDocument("source/1197.pdf") as raster:
        for key in keys:
            table = (historical.get(key) or baseline[key])[0]
            original = Counter(compact(baseline[key][0]["ref"]))
            images, mixed, whole_red = source_features(groups[key], table, document, raster, figures)
            decisions[key] = ["复用阶段 A 历史改进模型" if key in historical else "从阶段 A 原始网格恢复"]
            if key == "10.3.5":
                cut = table["offsets"][1]
                merge_labels(table, cut, "监理单位", "（建设单位）验收结论", "\n")
                merge_labels(table, cut, "", "专业监理工程师或建设单位专业工程师：年月日")
                split_dates(table)
                decisions[key].append("合回跨页监理标题和签署栏，保留年月日")
            if key == "7.7.7-1":
                cut = table["offsets"][1]
                merge_labels(table, cut, "一般项", "目", "\n")
                merge_labels(table, cut, "黏", "度", "\n")
                item = next(c for c in table["layout"] if c["q"] == cut and compact(c["s"]) == "l")
                title = next(c for c in table["layout"] if c["q"] == cut and compact(c["s"]) == "新拌制泥浆")
                left = next(c for c in table["layout"] if c["j"] == cut and c["i"] == item["i"])
                right = next(c for c in table["layout"] if c["j"] == cut and c["p"] == title["p"])
                assert not left["s"] and not right["s"] and left["p"] == right["i"]
                left["p"] = right["i"] = item["p"]
                merge_labels(table, cut, "l", "")
                merge_labels(table, cut, "新拌制泥浆", "")
                decisions[key].append("原稿证实接合一般项目、黏度、新拌制泥浆范围")
            if key == "4.12.5":
                cell = next(c for c in table["layout"] if "验收项目应符合" in c["s"])
                rows = cell["s"].splitlines()
                assert len(rows) == 3 and rows[1] == "验收项目应符合"
                threshold = next(c for c in table["layout"] if c["j"] == cell["q"] and "≥设计值" in c["s"])
                division = threshold["i"]
                assert cell["i"] < division < cell["p"]
                new = cell | {"i": division, "s": rows[0] + "\n" + rows[2], "size": 9, "align": "left",
                              "edges": {e: v for e, v in cell["edges"].items() if e != "L"}}
                cell.update(p=division, s=rows[1], size=9, align="right",
                            edges={e: v for e, v in cell["edges"].items() if e != "R"})
                table["layout"].append(new)
                decisions[key].append("按原稿复合标题拆配验收项目和两行要求，编号按正文保留")
            for cell in table["layout"]:
                text = compact(cell["s"])
                if text.startswith(("专业工长或施工员：", "项目专业质量检查员：", "专业监理工程师或")):
                    cell.update(align="left", vertical="bottom", size=9)
                if text == "年月日":
                    cell.update(align="right", size=9)
            # Guard every adjustment against the first PDF-derived character inventory.
            assert Counter(compact("".join(c["s"] for c in table["layout"]))) == original, key
            filled = set()
            for cell in table["layout"]:
                for i in range(cell["i"], cell["p"]):
                    for j in range(cell["j"], cell["q"]):
                        if (i, j) in filled:
                            raise ValueError(f"Overlapping geometry: {key} {addr(cell)}")
                        filled.add((i, j))
            assert len(filled) == (len(table["X"])-1)*(len(table["Y"])-1), key
            formal = {addr(c): {**item, "end": get_column_letter(c["p"]) + str(c["q"])} for c, item in images}
            details = []
            for c, start, length in mixed:
                if any(c is cell for cell in table["layout"]):
                    details.append(dict(ref=addr(c), start=start, length=length))
            hints[key] = {"figures": formal, "mixed_red": details,
                          "whole_red": [addr(c) for c in whole_red if any(c is cell for cell in table["layout"])]}
            tables[key] = [table]
    write_json(out / "model.json", tables)
    write_json(RUN / "validation/stage-b-model-decisions.json", decisions)
    write_json(RUN / "validation/source-artwork-and-color.json", hints)


if __name__ == "__main__":
    refine()

"""Separate frozen-model generation from source-PDF candidate reproduction."""
from collections import Counter
from itertools import accumulate
import json
from pathlib import Path
import sys

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
import pdfplumber


EXP = Path(__file__).resolve().parents[1]
ROOT = EXP.parents[2]
E1 = ROOT / "experiments/EXP-001-DB33-1192"
E2 = EXP.parent
RUN = E2 / "EXP-002.3/rerun"
OUT = EXP / "checks/probes" if len(sys.argv) < 3 else Path(sys.argv[2]).resolve()
sys.path.insert(0, str(ROOT))
from tools import forms, layout, xlsx


def read(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def save(path, data):
    with path.open("x", encoding="utf8") as stream:
        json.dump(data, stream, ensure_ascii=False, indent=2)


def print_config(scale=98):
    return dict(paper="A4", orientation="portrait", scale=scale, center_horizontal=True,
                margins_pt=dict(left=60, right=60, top=72, bottom=60))


def prepare_pdf():
    directory = OUT / "pdf"
    directory.mkdir()
    cases = [
        ("1192-3.0.1-body", E1 / "source/DB33-T1192-2020.pdf", 9, 0),
        ("1197-4.4.5-body", E2 / "source/1197.pdf", 23, 0),
    ]
    for name, source, pa, index in cases:
        page = forms.pdf_info(source, pa, details=True)
        save(directory / (name + "-grid.json"), page)
        part = layout.fragment(page["pages"][0], index)
        model = layout.join([part], outline=True)
        model.update(name=name, print=print_config())
        spec = dict(version=1, defaults={"font": "宋体", "size": 8}, sheets=[model])
        save(directory / (name + ".json"), spec)
        forms.render_page(source, pa, directory / (name + "-source.png"),
                          page["pages"][0]["tables"][index]["box"])
        xlsx.build(spec, directory / (name + ".xlsx"), directory)


def upgrade_sheet(table, reference, hints=None):
    """Translate archived metadata explicitly. Calibrated widths are regression inputs."""
    table["Y"] = list(accumulate(
        [reference["heights"][str(i)] for i in range(1, reference["rows"]+1)], initial=0))
    table["column_widths"] = list(reference["widths"].values())
    table["breaks"] = reference["breaks"]
    table["print"] = print_config(scale=table.get("zoom", 98))
    for cell in table["layout"]:
        cell["font"] = "黑体" if cell.get("bold") else "宋体"
        cell["bold"] = False
        spans = cell.pop("sub", [])
        if spans:
            cell["runs"] = [dict(start=start-1, end=start-1+length, script="subscript")
                            for start, length in spans]
    if hints:
        for ref in hints["whole_red"]:
            j, i = coordinate_to_tuple(ref)
            cell = next(c for c in table["layout"] if (c["i"], c["j"]) == (i-1, j-1))
            cell["color"] = "#C00000"
        for run in hints["mixed_red"]:
            j, i = coordinate_to_tuple(run["ref"])
            cell = next(c for c in table["layout"] if (c["i"], c["j"]) == (i-1, j-1))
            cell["color"] = "#000000"
            start = run["start"]-1
            cell.setdefault("runs", []).append(dict(start=start, end=start+run["length"], color="#C00000"))
        for ref, asset in hints["figures"].items():
            filename = Path(asset["path"]).name
            copy = OUT / "model" / filename
            copy.write_bytes((RUN / asset["path"]).read_bytes())
            j, i = coordinate_to_tuple(ref)
            table.setdefault("images", []).append(dict(i=i-1, j=j-1, file=filename,
                                             width=asset["width"], height=asset["height"]))
    return table


def prepare_models():
    directory = OUT / "model"
    directory.mkdir()
    historical = [
        ("001-5.0.6", E1 / "intermediate/r3.json", "5.0.6", E1 / "output-r3/5.0.6.xlsx",
         E1 / "preview/5.0.6.pdf", None),
        ("0022-4.2.5", E2 / "improved/model.json", "4.2.5", ROOT / "benchmarks/exp0022/accepted/4.2.5.xlsx",
         E2 / "EXP-002.2/preview/optimized-4.2.5.pdf", None),
        ("0023-5.10.5", RUN / "work/b-native/baseline/model.json", "5.10.5",
         ROOT / "benchmarks/exp0023/accepted/5.10.5.xlsx", ROOT / "benchmarks/exp0023/print/5.10.5.pdf",
         read(RUN / "validation/source-artwork-and-color.json")["5.10.5"]),
    ]
    for name, model_path, key, path, reference_pdf, hints in historical:
        tables = read(model_path)[key]
        reference = forms.inspect_book(path)["sheets"]
        workbook = load_workbook(path)
        font = workbook._named_styles["Normal"].font
        normal = {"font": font.name, "size": font.sz}
        workbook.close()
        spec = dict(version=1, normal=normal,
                    sheets=[upgrade_sheet(t, s, hints) for t, s in zip(tables, reference, strict=True)])
        save(directory / (name + ".json"), spec)
        build = xlsx.build(spec, directory / (name + ".xlsx"), directory)
        actual = forms.inspect_book(directory / (name + ".xlsx"))["sheets"]
        save(directory / (name + "-structure.json"), {
            "bound_to": str(path.relative_to(ROOT)), "reference_pdf": str(reference_pdf.relative_to(ROOT)),
            "build": build,
            "checks": {key: all(a[key] == b[key] for a, b in zip(actual, reference, strict=True))
                       for key in ("values", "merges", "borders", "heights", "breaks", "area")},
        })


def frames(pages):
    return [[min(rect["x0"] for rect in p.rects), min(rect["top"] for rect in p.rects),
             max(rect["x1"] for rect in p.rects), max(rect["bottom"] for rect in p.rects)]
            for p in pages]


def verify():
    results = {}
    for path in sorted(OUT.rglob("*.xlsx")):
        name = path.stem
        book = forms.inspect_book(path)
        expected_pages = sum(1+len(s["breaks"]) for s in book["sheets"])
        printing = forms.print_check(book, path.with_suffix(".pdf"), expected_pages, strict_breaks=True)
        geometry = None
        if path.parent.name == "pdf":
            grid = read(path.parent / (name + "-grid.json"))["pages"][0]["tables"][0]
            tokens = Counter(forms.norm("".join(c["text"] for c in grid["cells"])))
            actual = Counter(forms.norm("".join(book["sheets"][0]["values"].values())))
            with pdfplumber.open(path.with_suffix(".pdf")) as rendered:
                a4 = all(abs(p.width-595.28) < 2 and abs(p.height-841.89) < 2 for p in rendered.pages)
            checks = {"candidate_characters": actual == tokens, "printed_a4": a4}
        else:
            evidence = read(path.parent / (name + "-structure.json"))
            reference = forms.inspect_book(ROOT / evidence["bound_to"])["sheets"]
            checks = dict(evidence["checks"])
            delta = max(abs(h - old["heights"][row]) for new, old in zip(book["sheets"], reference, strict=True)
                        for row, h in new["heights"].items())
            checks["heights"] = delta < 1e-6
            print(name, f"height_max_delta_pt={delta:.12g}")
            expected_images = sum(s["objects"] for s in evidence["build"]["sheets"])
            with (pdfplumber.open(path.with_suffix(".pdf")) as rendered,
                  pdfplumber.open(ROOT / evidence["reference_pdf"]) as ref_pdf):
                checks["printed_objects"] = sum(len(p.images) for p in rendered.pages) == expected_images
                geometry = {"reference": frames(ref_pdf.pages), "actual": frames(rendered.pages)}
                geometry["max_delta_pt"] = max(abs(a-b)
                    for old, new in zip(geometry["reference"], geometry["actual"], strict=True)
                    for a, b in zip(old, new, strict=True))
                print(name, "frame_max_delta_pt", geometry["max_delta_pt"])
                checks["print_frame_within_1pt"] = geometry["max_delta_pt"] <= 1
        results[name] = dict(claim=path.parent.name, checks=checks, printing=printing, geometry=geometry)
        print(name, checks, printing["ok"], printing["missing"], printing["extra"])
    save(OUT / "results.json", results)
    return all(all(r["checks"].values()) and r["printing"]["ok"] for r in results.values())


if __name__ == "__main__":
    if sys.argv[1] == "prepare":
        OUT.mkdir(exist_ok=False)
        prepare_pdf()
        prepare_models()
    else:
        sys.exit(int(not verify()))

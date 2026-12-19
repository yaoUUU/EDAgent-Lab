"""Seal accepted EXP-002.3 files and capture immutable historical inputs."""
import argparse
import csv
import json
from pathlib import Path
import sys
from zipfile import ZipFile


EXPERIMENT = Path(__file__).resolve().parents[1]
ROOT = EXPERIMENT.parents[2]
RERUN = EXPERIMENT.with_name("EXP-002.3") / "rerun"
ARCHIVE = ROOT / "benchmarks/exp0023"
sys.path.insert(0, str(ROOT))
from tools.forms import digest


def snapshot(path):
    files = [
        p for directory in (ROOT / "experiments", ROOT / "benchmarks/exp0022")
        for p in directory.rglob("*") if p.is_file() and EXPERIMENT not in p.parents
        and "__pycache__" not in p.parts
    ]
    result = {p.relative_to(ROOT).as_posix(): digest(p) for p in sorted(files)}
    with path.open("x", encoding="utf8") as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2)
    return len(result)


def seal():
    with (RERUN / "validation/delivery.csv").open(encoding="utf-8-sig", newline="") as stream:
        rows = list(csv.DictReader(stream))
    manifest = {}
    copies = {}
    sample_rows = samples()
    with ZipFile(RERUN / "EXP-002.3-Excel-Templates.zip") as delivery:
        names = {r["文件名称"] for r in rows}
        if len(rows) != len(names) or len(names) != 15 or sorted(names) != sorted(delivery.namelist()):
            raise ValueError("Expected the 15 delivered workbooks")
        for row in rows:
            key = row["表号"]
            workbook = RERUN / row["文件路径"]
            pdf = RERUN / "preview/final" / (key + ".pdf")
            detail = json.loads((RERUN / "validation/forms" / (key + ".json")).read_text(encoding="utf8"))
            if (digest(workbook) != row["SHA256"] or workbook.read_bytes() != delivery.read(workbook.name)
                    or digest(pdf) != detail["printing"]["final"]["pdf_sha256"]
                    or not all(detail["checks"].values())):
                raise ValueError(f"Delivery evidence changed: {key}")
            copies[Path("accepted") / workbook.name] = workbook
            copies[Path("print") / pdf.name] = pdf
            fragments = next(r["原稿片段(物理页:零基序号)"] for r in sample_rows if r["表号"] == key)
            manifest[key] = {"accepted": digest(workbook), "print": digest(pdf),
                "pages": int(row["最终打印页数"]), "acceptance": "batch_user_confirmed",
                "rule": detail["rule"], "source_pages": [int(part.split(":")[0]) for part in fragments.split()]}
    ARCHIVE.mkdir(exist_ok=False)
    for item, source in copies.items():
        (ARCHIVE / item).parent.mkdir(exist_ok=True)
        with (ARCHIVE / item).open("xb") as out:
            out.write(source.read_bytes())
        assert digest(ARCHIVE / item) == digest(source)
    with (ARCHIVE / "manifest.json").open("x", encoding="utf8") as stream:
        json.dump(manifest, stream, ensure_ascii=False, indent=2)


def samples():
    with (RERUN / "samples/fixed.csv").open(encoding="utf-8-sig", newline="") as stream:
        return list(csv.DictReader(stream))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--snapshot", type=Path)
    args = parser.parse_args()
    if args.snapshot:
        print(snapshot(args.snapshot))
    else:
        seal()
        print("Sealed 15 accepted XLSX and 15 reference PDFs")

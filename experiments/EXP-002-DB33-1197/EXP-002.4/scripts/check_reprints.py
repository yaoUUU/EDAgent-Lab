"""Verify each accepted EXP-002.3 workbook against its same-engine reprint."""
import json
from pathlib import Path
import sys

EXP = Path(__file__).resolve().parents[1]
ROOT = EXP.parents[2]
sys.path.insert(0, str(ROOT))
from tools import forms


def main():
    fixture = ROOT / "benchmarks/exp0023"
    directory = EXP / "checks/accepted-0023-reprint"
    reference = json.loads((fixture / "manifest.json").read_text(encoding="utf8"))
    result = {}
    for key, record in reference.items():
        book = forms.inspect_book(directory / (key + ".xlsx"))
        assert book["sha256"] == record["accepted"], key
        pdf = fixture / "print" / (key + ".pdf")
        assert forms.digest(pdf) == record["print"], key
        result[key] = forms.print_check(book, directory / pdf.name, record["pages"], pdf, True)
        print(key, result[key]["ok"], result[key]["different_pages"])
    with (EXP / "checks/accepted-0023-reprint.json").open("x", encoding="utf8") as stream:
        json.dump(result, stream, ensure_ascii=False, indent=2)
    return all(r["ok"] for r in result.values())


if __name__ == "__main__":
    sys.exit(int(not main()))

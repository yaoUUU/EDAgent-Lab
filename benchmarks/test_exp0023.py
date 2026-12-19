"""Accepted EXP-002.3 snapshots and replay, independent of the new writer."""
import json
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook
from tools import clearance, forms, space

ROOT = Path(__file__).resolve().parents[1]
RERUN = ROOT / "experiments/EXP-002-DB33-1197/EXP-002.3/rerun"
FIXTURE = ROOT / "benchmarks/exp0023"


def load(path):
    return json.loads(path.read_text(encoding="utf-8-sig"))


def records():
    return load(FIXTURE / "manifest.json").items()


class AcceptedTransferTests(unittest.TestCase):
    def test_accepted_files_and_prints(self):
        self.assertEqual(len(list(records())), 15)
        for key, reference in records():
            with self.subTest(form=key):
                path = FIXTURE / "accepted" / (key + ".xlsx")
                pdf = FIXTURE / "print" / (key + ".pdf")
                book = forms.inspect_book(path)
                self.assertEqual(book["sha256"], reference["accepted"])
                self.assertEqual(forms.digest(RERUN / "final" / path.name), reference["accepted"])
                self.assertEqual(forms.digest(pdf), reference["print"])
                self.assertTrue(forms.check(book, {"sheets": [reference["rule"]]})["ok"])
                self.assertTrue(forms.print_check(book, pdf, reference["pages"], strict_breaks=True)["ok"])
                workbook = load_workbook(path)
                self.assertFalse(workbook.active.protection.sheet)
                for f in load(RERUN / "validation/policies" / (key + ".json"))["sheets"][workbook.active.title]["fields"]:
                    self.assertEqual(str(workbook.active[f["ref"]].value or ""), f.get("existing", ""))
                if key == "5.10.5":
                    self.assertEqual(len(workbook.active._images), 1)
                workbook.close()

    def test_positions_and_space_replay(self):
        fields, changed, first_flags = 0, 0, 0
        models = load(RERUN / "work/b-native/baseline/model.json")
        with tempfile.TemporaryDirectory() as directory:
            for key, record in records():
                with self.subTest(form=key):
                    out = Path(directory) / key
                    name = key + ".xlsx"
                    source = RERUN / "work/b-native/baseline/output" / name
                    plan = space.run(source, load(RERUN / "validation/policies" / (key + ".json")), out)
                    self.assertEqual(plan, load(RERUN / "work/fit" / key / "plan.json"))
                    sheet = plan["sheets"][0]
                    fields += len(sheet["fields"])
                    changed += len(sheet["changes"])
                    model = models[key][0]
                    grid = {sheet["name"]: {k: model[k] for k in ("X", "frame")}}
                    fixed = forms.inspect_book(out / "optimized.xlsx")["sheets"]
                    self.assertEqual(fixed, forms.inspect_book(FIXTURE / "accepted" / name)["sheets"])
                    for kind in ("before", "filled"):
                        actual = out / (kind + ".xlsx")
                        historical = RERUN / "work/fit" / key / actual.name
                        self.assertEqual(forms.inspect_book(actual)["sheets"], forms.inspect_book(historical)["sheets"])
                        geometry = clearance.measure(actual, RERUN / "preview" / kind / (key + ".pdf"), plan, grid, .5)
                        self.assertTrue(all(f["text_match"] and not f["overlap"] for f in geometry))
                        if kind == "before":
                            first_flags += sum(f["review"] for f in geometry)
                        else:
                            self.assertFalse(any(f["review"] for f in geometry))
        self.assertEqual((fields, changed, first_flags), (718, 191, 67))

"""Synthetic grid/model boundary tests, independent of historical experiment scripts."""
from pathlib import Path
import tempfile
import unittest

from openpyxl import load_workbook

from tools import forms, layout, space, xlsx


class StaticTemplateTests(unittest.TestCase):
    def fixture(self):
        page = {"page": 2, "tables": [{"cells": [
            {"box": [20, 30, 180, 49], "text": "=字面 H2"},
            {"box": [20, 49, 90, 61], "text": "签字："},
            {"box": [90, 49, 180, 61], "text": ""},
        ]}]}
        sheet = layout.join([layout.fragment(page, 0)], outline=True)
        sheet.update(name="回归表", print=dict(paper="A4", orientation="portrait", scale=100,
                     margins_pt=dict(left=50, right=50, top=50, bottom=50)))
        sheet["layout"][0]["runs"] = [dict(start=5, end=6, script="subscript", color="#C00000")]
        return page, {"version": 1, "sheets": [sheet]}

    def test_fragment_to_workbook_and_space(self):
        _, spec = self.fixture()
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "form.xlsx"
            record = xlsx.build(spec, dest)
            book = forms.inspect_book(dest)
            self.assertEqual(record["sha256"], book["sha256"])
            rule = dict(sheets=[dict(name="回归表", frame="A1:B2", merges=["A1:B1"],
                                  cells={"A1": "=字面 H2", "A2": "签字："})])
            self.assertTrue(forms.check(book, rule)["ok"])
            self.assertEqual(book["sheets"][0]["paper"], 9)
            with dest.open("rb") as stream:
                w = load_workbook(stream, rich_text=True)
                self.assertEqual(str(w.active["A1"].value), "=字面 H2")
                self.assertEqual(w.active["A1"].value[-1].font.vertAlign, "subscript")
                self.assertEqual(w.active["A1"].data_type, "s")
                w.close()
            out = Path(tmp) / "trial"
            policy = dict(sha256=record["sha256"], sheets={"回归表": dict(step=1, tolerance=0,
                budgets=[12], fields=[
                    dict(ref="A2", role="签字", existing="签字：", sample="签字：示例", priority=0, target=24),
                    dict(ref="B2", role="记录", sample="试填\n复测", priority=0, target=24)])})
            result = space.run(dest, policy, out)
            self.assertEqual(result["sheets"][0]["changes"], {"2": 24})
            self.assertEqual(forms.inspect_book(out / "filled.xlsx")["sheets"][0]["values"]["B2"], "试填\n复测")
            self.assertNotIn("B2", forms.inspect_book(out / "optimized.xlsx")["sheets"][0]["values"])
            self.assertEqual(forms.digest(dest), record["sha256"])

    def test_invalid_grid_or_output_rejected(self):
        page, spec = self.fixture()
        with self.assertRaises(ValueError):
            layout.fragment(page, 1)
        page["tables"][0]["cells"].pop()
        with self.assertRaisesRegex(ValueError, "Missing cells"):
            layout.fragment(page, 0)
        with tempfile.TemporaryDirectory() as tmp:
            dest = Path(tmp) / "new.xlsx"
            spec["sheets"][0]["breaks"] = [0]
            with self.assertRaises(ValueError):
                xlsx.build(spec, dest)
            self.assertFalse(dest.exists())
            spec["sheets"][0]["breaks"] = []
            spec["normal"] = {"font": "Arial", "size": 11}
            with self.assertRaisesRegex(ValueError, "calibrated"):
                xlsx.build(spec, dest)
            spec["sheets"][0]["column_widths"] = [14, 18]
            xlsx.build(spec, dest)
            w = load_workbook(dest)
            self.assertEqual(w._named_styles["Normal"].font.name, "Arial")
            w.close()
            dest = Path(tmp) / "occupied.xlsx"
            dest.touch()
            with self.assertRaises(ValueError):
                xlsx.build(spec, dest)
            self.assertEqual(dest.stat().st_size, 0)

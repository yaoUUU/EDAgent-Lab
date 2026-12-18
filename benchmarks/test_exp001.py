"""Human-requested invariants plus separately recorded machine baselines."""
import json
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

ROOT=Path(__file__).resolve().parents[1]
sys.path.insert(0,str(ROOT))
from tools import forms
from tools.layout import join

EXP=ROOT/"experiments"/"EXP-001-DB33-1192"
SOURCE=EXP/"source"/"DB33-T1192-2020.pdf"
HASH="8d27a7c966a290a1cc9ba0ed034b42d8f3be66e7a9c012958da8c96cc6de8c8f"
BASE=json.loads(Path(__file__).with_name("exp001.json").read_text(encoding="utf8"))


def command(*args):
    return subprocess.run([sys.executable,str(ROOT/"tools/forms.py"),*map(str,args)],
                          capture_output=True,encoding="utf8",timeout=90)


class Experiment(unittest.TestCase):
    def test_pdf_source_and_grid(self):
        result=forms.pdf_info(SOURCE,14,HASH)
        self.assertEqual(result["total"],49)
        tables=result["pages"][0]["tables"]
        self.assertEqual([len(t["cells"]) for t in tables],[104,80])
        self.assertTrue(any(c["text"]=="" for c in tables[1]["cells"]))
        self.assertIn("施工单位检验结果",[c["text"] for c in tables[1]["cells"]])
        with self.assertRaises(ValueError):
            forms.pdf_info(SOURCE,50)
        with self.assertRaises(ValueError):
            forms.pdf_info(SOURCE,1,"0"*64)

    def test_non_fixture_grid(self):
        grid={"X":[0,80],"Y":[10,30],"layout":[{"i":0,"j":0,"p":1,"q":1,"s":"项目","edges":dict.fromkeys("LTRB","thin")}]}
        r=join([grid,grid],outline=True)
        self.assertEqual(r["Y"],[0,20,40])
        self.assertEqual(r["layout"][0]["edges"]["B"],"thin")
        self.assertEqual(r["layout"][1]["edges"]["B"],"medium")
        with self.assertRaises(ValueError):
            join([dict(grid,layout=[])])
        with self.assertRaises(ValueError):
            join([grid,dict(grid,X=[0,100])],outline=True)

    def test_full_scan(self):
        run=command("scan",SOURCE,"--sha256",HASH)
        self.assertEqual(run.returncode,0,run.stderr)
        pages=json.loads(run.stdout)["pages"]
        self.assertEqual([p["page"] for p in pages],list(range(1,50)))
        self.assertEqual(len(pages[34]["tables"]),2)

    def test_delivery(self):
        self.assertEqual(len(BASE),12)
        for key,sample in BASE.items():
            with self.subTest(form=key):
                book=forms.inspect_book(EXP/"output-r3"/(key+".xlsx"))
                result=forms.check(book,sample["rules"])
                self.assertTrue(result["ok"],result["errors"])
                self.assertEqual(book["sha256"],sample["sha256"],"fixture changed")
                self.assertTrue(all(s["area"] and s["orientation"]=="portrait" and str(s["paper"])=="9"
                                    for s in book["sheets"]))
                pdf=EXP/"preview"/(key+".pdf")
                self.assertTrue(forms.print_check(book,pdf,sample["pages"])["ok"])

    def test_known_faults(self):
        # Check specific defects, independently of unrelated layout changes.
        cases=[
            ("output-r2","3.0.1",{"name":"表3.0.1"},"name:"),
            ("output-r2","5.0.5",{"blank_rows":[]},"blank_rows:"),
            ("output-r2","5.0.9-3",{"min_height":10},"short row"),
            ("output-r2","5.0.10",{"frame":"A3:D19"},"."),
            ("output-single","5.0.8-3",{"merges":["B32:C38"]},"missing merge"),
            ("output-single","5.0.6",{"merges":["G17:H17","I17:J17"]},"missing merge"),
        ]
        for folder,key,extra,expected in cases:
            with self.subTest(form=key):
                b=forms.inspect_book(EXP/folder/(key+".xlsx"))
                r=forms.check(b,{"sheets":[dict(name="表"+key)|extra]})
                self.assertTrue(any(expected in e.split(" ",1)[1] for e in r["errors"]),r)
        rules=BASE["5.0.8-2"]["rules"]
        old=forms.inspect_book(EXP/"output-single/5.0.8-2.xlsx")
        self.assertIn("sheet count",forms.check(old,rules)["errors"])
        old=forms.inspect_book(EXP/"output-r2/5.0.8-2.xlsx")
        self.assertTrue(any("name:" in e for e in forms.check(old,rules)["errors"]))

    def test_join(self):
        parts=json.loads((EXP/"intermediate/layout.json").read_text(encoding="utf8"))["5.0.6"]
        prior=json.dumps(parts)
        out=join(parts,1.45,True,True)
        self.assertEqual(out["breaks"],[16])
        self.assertEqual(len(out["Y"])-1,28)
        self.assertEqual(out["offsets"],[0,16])
        self.assertTrue(all(c["edges"].get("B")=="thin" for c in out["layout"] if c["q"]==16))
        self.assertEqual(json.dumps(parts),prior)
        with self.assertRaises(ValueError):
            join(parts,200)
        parts[0]["layout"].append(parts[0]["layout"][0])
        with self.assertRaises(ValueError):
            join(parts)

    def test_cli(self):
        with tempfile.TemporaryDirectory(dir=ROOT/"benchmarks") as tmp:
            d=Path(tmp)
            subset=d/"fragments.json"
            subset.write_text(json.dumps(json.loads((EXP/"intermediate/layout.json").read_text(encoding="utf8"))["5.0.6"]),encoding="utf8")
            joined=command("join",subset,"--tolerance","1.45","--breaks")
            self.assertEqual(json.loads(joined.stdout)["breaks"],[16])
            grid=d/"grid.json"
            run=command("grid",SOURCE,"--page",14,"-o",grid)
            self.assertEqual(run.returncode,0,run.stderr)
            saved=grid.read_bytes()
            self.assertEqual(command("grid",SOURCE,"--page",13,"-o",grid).returncode,2)
            self.assertEqual(saved,grid.read_bytes())
            x=EXP/"output-r3/5.0.6.xlsx"
            self.assertEqual(command("check",x,ROOT/"benchmarks/row-alignment.json").returncode,0)
            self.assertEqual(command("check",EXP/"output-r3/5.0.7.xlsx",ROOT/"benchmarks/row-alignment.json").returncode,1)
            self.assertEqual(command("print-check",x,EXP/"preview/5.0.7.pdf").returncode,1)
            png=d/"pair.png"
            r=command("compare",SOURCE,EXP/"preview/5.0.6.pdf","--pages",14,1,"--png",png)
            self.assertEqual(r.returncode,0,r.stderr)
            self.assertEqual(command("compare",SOURCE,SOURCE,"--pages",1,2,"--png",png).returncode,2)
            self.assertTrue(png.read_bytes().startswith(b"\x89PNG"))
            self.assertEqual(command("inspect",grid).returncode,2)


if __name__=="__main__":
    unittest.main()


"""One-time sealing. Refuse replacement of any previously sealed file."""
import csv,json,hashlib
from pathlib import Path

here=Path(__file__).resolve().parent
exp=here.parents[1]/'experiments/EXP-002-DB33-1197/EXP-002.2'
plans=json.loads((exp/'logs/plan.json').read_text(encoding='utf8'))
with (exp/'logs/hashes.csv').open(encoding='utf-8-sig') as f:
    hashes={r['Path'].replace('\\','/').split('EXP-002.2/')[-1]:r['Hash'].lower() for r in csv.DictReader(f)}
manifest={}
assert set(plans)==set((exp.parent/'inventory/sample.txt').read_text().split()) and len(plans)==12
for k,p in plans.items():
    record=manifest[k]={}
    for src,dst in [('optimized','accepted'),('original','original')]:
        rel=f'{src}/{k}.xlsx'
        data=(exp/rel).read_bytes()
        record[dst]=hashlib.sha256(data).hexdigest()
        assert hashes[rel]==record[dst]
        with (here/dst/(k+'.xlsx')).open('xb') as f:
            f.write(data)
    record['filled_pdf']=hashes[f'preview/filled-{k}.pdf']
    record['pages']=int(next(r['页数'] for r in csv.DictReader((exp/'verification.csv').read_text(encoding='utf-8-sig').splitlines()) if r['表号']==k))
with (here/'manifest.json').open('x',encoding='utf8') as f:
    json.dump(manifest,f,indent=2)


import pdfplumber,json
from pathlib import Path
out=Path('inventory/raw');out.mkdir(exist_ok=True)
with pdfplumber.open('source/1197.pdf') as d:
 for i,p in enumerate(d.pages,1):
  cs=[[round(c['x0'],2),round(c['x1'],2),round((c['top']+c['bottom'])/2,2),c['text'],round(c['size'],2)] for c in p.chars if c['text'].strip()]
  tabs=[dict(box=t.bbox,cells=t.cells) for t in p.find_tables()]
  lines=[[round(l['top'],1),l['text']] for l in p.extract_text_lines()]
  (out/f'{i}.json').write_text(json.dumps([cs,tabs,lines],ensure_ascii=False),encoding='utf8')
  p.close()

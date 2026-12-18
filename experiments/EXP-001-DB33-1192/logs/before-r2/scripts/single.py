"""EXP-001: logical table -> one sheet. Keep source Y coordinates for per-page checks."""
import json,statistics
from pathlib import Path
data=json.loads(Path('intermediate/layout.json').read_text(encoding='utf8'))
for key,parts in data.items():
 clusters=[]
 for x in sorted(x for t in parts for x in t['X']):
  if not clusters or x-clusters[-1][0]>1.45:clusters.append([])
  clusters[-1].append(x)
 X=[statistics.mean(g) for g in clusters]
 def col(x):return min(range(len(X)),key=lambda j:abs(X[j]-x))
 start=0
 for t in parts:
  old=t['X']
  assert len(set(map(col,old)))==len(old)
  t['offset']=start
  start+=len(t['Y'])-1
  for c in t['layout']:
   for attr in ('i','p'):c[attr]=col(old[c[attr]])
  t['X']=X
 print(key,len(X)-1,start,[t['offset'] for t in parts])
Path('intermediate/single.json').write_text(json.dumps(data,ensure_ascii=False),encoding='utf8')

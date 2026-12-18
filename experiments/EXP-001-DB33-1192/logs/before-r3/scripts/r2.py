"""EXP-001 review 2. Original row numbers and business decisions are specific to this PDF."""
import json,shutil
from pathlib import Path
def load(name):return json.loads(Path('intermediate/'+name+'.json').read_text(encoding='utf8'))
D=load('single')
out={}
Path('output-r2').mkdir(exist_ok=True)
for k,parts in D.items():
 sheets=out[k]=[]
 # Local heuristic only: exceeds two printable A4 heights, then require approved continuation headers.
 ratio=sum(t['Y'][-1]-t['Y'][0] for t in parts)*.98/(841.89-72-60)
 split=ratio>2
 if split and k!='5.0.8-2':raise ValueError('Review continuation layout: '+k)
 print(k,'A4 ratio',round(ratio,3))
 if split:parts=load('layout')[k]
 if k not in ('5.0.6','5.0.8-2','5.0.8-3','5.0.8-4'):
  shutil.copy2(Path('logs/before-r2/output-single')/(k+'.xlsx'),'output-r2')
 for ix,t in enumerate(parts):
  if not ix or split:
   sh=dict(name='表'+k+(f'（续{ix}）' if ix else ''),X=t['X'],Y=[0],layout=[],breaks=[],offset=0)
   sheets.append(sh)
  elif k not in ('5.0.6','5.0.8-4'):sh['breaks'].append(31 if k=='5.0.8-3' else len(sh['Y'])-1)
  for a,b in zip(t['Y'],t['Y'][1:]):sh['Y'].append(sh['Y'][-1]+b-a)
  for c in t['layout']:
   if split and ix and c['j']==0:
    c.update(s='表 5.0.8-2  单位工程质量控制资料核查记录（续）',align='center',size=10.5,bold=True)
   if not split:
    c['j']+=t['offset'];c['q']+=t['offset']
   sh['layout'].append(c)
 L=sh['layout']
 if k=='5.0.6':
  hdr=sorted([c for c in L if c['j']==6],key=lambda c:c['i'])
  for j in range(7,22):
   row=sorted([c for c in L if c['j']==j],key=lambda c:c['i'])
   assert len(row)==len(hdr)==6
   for c,h in zip(row,hdr):c.update(i=h['i'],p=h['p'])
 if k=='5.0.8-3':
  for col in [1,9]:
   first=next(c for c in L if c['i']==col and c['j']==31)
   last=next(c for c in L if c['i']==col and c['j']==37)
   assert first['q']==37 and last['q']==38 and not last['s']
   first['q']=38;L.remove(last)
 if k=='5.0.8-4':
  # Remove only reviewed group-end blanks. Absorb signature padding without reducing height.
  drop={15,20,30,33,37,40,43}
  def pos(j):return j-sum(r<=j for r in drop)
  Y=sh['Y'];new=[0]
  for j in range(1,len(Y)):
   if j not in drop:new.append(new[-1]+Y[j]-Y[j-1])
   elif j in [40,43]:new[-1]+=Y[j]-Y[j-1]
  sh['Y']=new
  for c in L[:]:
   if c['j']+1 in drop:
    assert not c['s']
    L.remove(c);continue
   if c['j']==41:c['edges']['B']='medium'
   c.update(j=pos(c['j']),q=pos(c['q']))
  assert all(any(c['s'] for c in L if c['j']==j) for j in range(len(new)-1))
 if k in ('5.0.6','5.0.8-3','5.0.8-4'):
  seam={'5.0.6':16,'5.0.8-3':37,'5.0.8-4':21}[k]
  for c in L:
   if c['q']==seam:c['edges']['B']='thin'
   if c['j']==seam:c['edges']['T']='thin'
 for s in sheets:
  occupied=set()
  for c in s['layout']:
   assert 0<=c['j']<c['q']<len(s['Y'])
   for i in range(c['i'],c['p']):
    for j in range(c['j'],c['q']):
     assert (i,j) not in occupied
     occupied.add((i,j))
  print(s['name'],len(s['Y'])-1,round(s['Y'][-1]),s['breaks'])
Path('intermediate/r2.json').write_text(json.dumps(out,ensure_ascii=False),encoding='utf8')

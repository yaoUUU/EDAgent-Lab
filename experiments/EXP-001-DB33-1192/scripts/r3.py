"""R3. Apply naming, grid cleanup, blank-row checks and border policy to every sheet."""
from pathlib import Path
import json
from itertools import accumulate
D=json.loads(Path('intermediate/r2.json').read_text(encoding='utf8'))
Path('output-r3').mkdir(exist_ok=True)
def photo(t):
 old=t['layout'];new=[]
 def put(i,p,j,source,edges,align='center',v='center'):
  c=old[source].copy()
  c.update(i=i,p=p,j=j-1,q=j,edges=dict.fromkeys(edges,'thin'),align=align,vertical=v)
  new.append(c)
 t['X']=[t['X'][i] for i in (0,2,4)]
 t['Y']=[0,*accumulate([21,15,168.6,23,168.7,23,18,46,21])]
 put(0,2,1,0,'');put(0,2,2,1,'','right')
 for j,idx in [(3,2),(5,7)]:
  put(0,2,j,idx,'LTR');put(0,1,j+1,idx+1,'LB','right');put(1,2,j+1,idx+2,'RB','left')
 put(0,1,7,12,'LTR','left');put(1,2,7,16,'LTR')
 put(0,1,8,13,'LR','left','top');put(1,2,8,17,'LR','left','top')
 put(0,1,9,15,'LRB','right');put(1,2,9,19,'LRB','right')
 t['layout']=new
for k,ts in D.items():
 for index,t in enumerate(ts):
  t['name']='表'+k+(f'(续{index})' if index else '')
  if sum(c['s']=='粘贴处' for c in t['layout'])==2:photo(t)
  L=t['layout'];Y=t['Y'];X=t['X']
  # Reviewed exclusions: large write-in spaces and runs of blank data rows must remain.
  drop=set()
  for j in range(len(Y)-1):
   row=[c for c in L if c['j']==j]
   if not row or any(c['s'] for c in row):continue
   enclosed=all('T' in c['edges'] and 'B' in c['edges'] for c in row)
   numbered=any(c['j']==j-1 and c['i']==0 and c['s'].isdigit() for c in L)
   if enclosed and (j in t['breaks'] or numbered) and Y[j+1]-Y[j]<30:drop.add(j)
  pos=lambda j:j-sum(d<j for d in drop)
  L[:]=[c for c in L if c['j'] not in drop]
  for c in L:c.update(j=pos(c['j']),q=pos(c['q']))
  t['Y']=[0,*accumulate(b-a for j,(a,b) in enumerate(zip(Y,Y[1:])) if j not in drop)]
  if t['Y'][-1]*.98<700:t['breaks']=[]
  else:t['breaks']=[pos(j) for j in t['breaks']]
  # Eliminate unused boundaries and near-coincident cut lines without losing a logical cell.
  for n in range(len(X)-2,0,-1):
   if all(n not in [c['i'],c['p']] for c in L):
    X.pop(n)
    for c in L:
     for side in ['i','p']:c[side]-=int(c[side]>n)
  for n in range(len(X)-2,0,-1):
   if X[n]-X[n-1]<5 and n>1 and not any(c['i']==n-1 and c['p']==n for c in L):
    X[n-1]=(X[n-1]+X[n])/2;X.pop(n)
    for c in L:
     for side in ['i','p']:c[side]-=int(c[side]>=n)
  top=min(c['j'] for c in L if c['edges']);bottom=max(c['q'] for c in L if c['edges'])
  t['frame']=[top,bottom]
  seen=set()
  for c in L:
   outer=dict(L=c['i']==0,R=c['p']==len(X)-1,T=c['j']==top,B=c['q']==bottom)
   for e in c['edges']:c['edges'][e]='medium' if outer[e] else 'thin'
   assert c['i']<c['p'] and c['j']<c['q']
   for i in range(c['i'],c['p']):
    for j in range(c['j'],c['q']):
     assert (i,j) not in seen
     seen.add((i,j))
  assert len(seen)==(len(X)-1)*(len(t['Y'])-1),k
  print(t['name'],'removed',sorted(d+1 for d in drop),'cols',len(X)-1,'rows',len(t['Y'])-1,'min col',round(min(b-a for a,b in zip(X,X[1:])),2))
Path('intermediate/r3.json').write_text(json.dumps(D,ensure_ascii=False),encoding='utf8')

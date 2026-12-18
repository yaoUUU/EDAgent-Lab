"""Release-specific layout. Keep the PDF grid, subdivide sparse signature areas without adding lines."""
import json,math,re,sys
from pathlib import Path
from collections import Counter
D=json.loads(Path('intermediate/grid.json').read_text(encoding='utf8'))
stage=int(sys.argv[1])
for k,parts in D.items():
 for t in parts:
  x,y,r,b=t['box'];n=t['page'];areas=[]
  def put(a,u,z,v,s='',align='center',sz=9,edges='',bold=False):
   areas.append([a,u,z,v,s,align,sz,edges,bold])
  for j,(m,s,l,h,sz) in enumerate(t['head']):
   isno=s.startswith('编号')
   if n==9 and isno:
    put(x,y-14,406,y,'编号：000001','left');put(406,y-14,451,y,'开工日期：','left');put(451,y-14,r,y)
   else:
    put(x,y-(15 if isno or len(t['head'])==1 else 36),r,y if isno or len(t['head'])==1 else y-(14 if n==9 else 15),s,'right' if isno else 'left' if s.startswith('续') else 'center',sz,'',not isno)
  for j,(m,s,l,h,sz) in enumerate(t['foot']):put(x,b+j*15,r,b+(j+1)*15,s,'left',sz)
  for a,u,z,v,ls in t['cells']:
   w=z-a;h=v-u
   if n==14 and round(u)==94 and a<90:
    put(a,u,199,v,ls[1][1],'right',9,'LTB');put(199,u,z,v,ls[0][1]+'\n'+ls[2][1],'left',9,'RTB');continue
   if ls and ls[0][1]=='粘贴处':
    put(a,u,z,v-23,'粘贴处','center',9,'LRT')
    put(a,v-23,279,v,'图名','right',9,'LB')
    put(279,v-23,343,v-8,'','center',9,'B')
    put(279,v-8,343,v,'','center',9,'B')
    put(343,v-23,z,v,'','center',9,'RB');continue
   if n==16 and k=='5.0.7' and len(ls)==3:
    for jj,L in enumerate(ls):
     cuts=[u,u+13,u+31,v]
     put(a,cuts[jj],z,cuts[jj+1],L[1],'left' if jj==1 else 'center',9,'LR'+('T' if jj==0 else 'B' if jj==2 else ''))
    continue
   if len(ls)>1 and any('：' in s for m,s,*_ in ls) and (w>100 or h>100):
    # preserve tall blank signing / stamp zones
    cuts=[u]
    for m,s,*_ in ls:
     for c in (m-6.1,m+6.1):
      if c-cuts[-1]>8 and v-c>8:cuts.append(c)
    cuts.append(v)
    for top,bot in zip(cuts,cuts[1:]):
     lines=[L for L in ls if top<=L[0]<bot]
     txt='\n'.join(L[1] for L in lines)
     align='center'
     if lines:
      m,s,l,e,_=lines[0]
      if l-a<14:align='left'
      elif z-e<14:align='right'
      elif s.startswith('年') and w>350:
       first,last=re.split(' {8,}',s)
       edge='B' if bot==v else ''
       put(a,top,l-1,bot,'','center',9,'L'+edge)
       put(l-1,top,e-47,bot,first,'left',9,edge)
       put(e-47,top,z,bot,last,'left',9,'R'+edge)
       continue
     put(a,top,z,bot,txt,align,9,'LR'+('T' if top==u else '')+('B' if bot==v else ''))
    continue
   if n==17 and len(ls)==5 and w<35:
    put(a,u,z,v,('\n'*3).join(L[1] for L in ls),'center',9,'LRTB')
    continue
   align='center'
   if ls and w>95 and ls[0][2]-a<9 and (z-ls[0][3]>11 or n in range(17,23)):align='left'
   put(a,u,z,v,'\n'.join(L[1] for L in ls),align,ls[0][-1] if ls else 9,'LRTB')
  def axis(i):
   res=[]
   for f in sorted(set(A[j] for A in areas for j in (i,i+2))):
    if not res or f-res[-1]>1.8:res.append(f)
   return res
  X=axis(0);Y=axis(1)
  def idx(ax,q):return min(range(len(ax)),key=lambda j:abs(ax[j]-q))
  cells=[];seen=set()
  for a,u,z,v,s,align,sz,edges,bold in areas:
   i,j,p,q=idx(X,a),idx(Y,u),idx(X,z),idx(Y,v)
   assert i<p and j<q,(k,s)
   for col in range(i,p):
    for row in range(j,q):
     assert (col,row) not in seen
     seen.add((col,row))
   width=max(sum(.5 if ord(c)<128 else 1 for c in line) for line in s.split('\n'))
   size=min(sz,(z-a-3)/max(width,1),(v-u)/len(s.split('\n'))/1.28) if s else 9
   size=max(6.5,math.floor((size+0.05)*2)/2)
   if size<7.5:print(k,n,s,size)
   border={e:('medium' if abs(dict(L=a-x,R=z-r,T=u-y,B=v-b)[e])<1 else 'thin') for e in edges}
   cells.append(dict(i=i,j=j,p=p,q=q,s=s,align=align,size=size,edges=border,bold=bold))
  assert Counter(''.join(''.join(c['s'].split()) for c in cells))==Counter(t['raw']),(k,n)
  t.update(X=X,Y=Y,layout=cells)
Path('intermediate/layout.json').write_text(json.dumps(D,ensure_ascii=False),encoding='utf8')

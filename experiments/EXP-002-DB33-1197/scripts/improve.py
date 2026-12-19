from sample import *
import model,pdfplumber
from model import norm
# Experimental inferences specific to this source. Never edit PDF data on disk.
def repair(cells,cs,x,y,r,b):
 left=[c for c in cells if c[0]==x]
 if len(left)==1 and left[0][2]<r-300:
  a,t,h,v=left[0]
  chars=[c for c in cs if a<c[0]<h and t<c[2]<v]
  assert ''.join(c[3] for c in chars)=='加强层宽度'
  row=sorted(c for c in cells if c[1]==t and c[3]==v)
  dest=next(u for u,w in zip(row,row[1:]) if ''.join(c[3] for c in cs if w[0]<c[0]<w[2] and t<c[2]<v)=='≤3mm')
  assert not any(dest[0]<c[0]<dest[2] and t<c[2]<v for c in cs)
  for i,c in enumerate(chars):c[:2]=[dest[0]+1+i*8,dest[0]+9+i*8]
  cells.remove(left[0]);x=h
 return cells,x
def notes(ls):
 for i,(a,s) in enumerate(ls):
  if s.startswith('注：d ') and ls[i+1][1]=='50':
   ls[i][1]=s.replace('d ','d50 ');ls.pop(i+1);break
 return ls
def special(A,add,rows,chars,l,t,h,v):
 if len(rows)==2 and rows[0][1]=='l' and '‰' in rows[1][1]:
  add(l,t,h,v,''.join(c[3] for c in sorted(chars)))
  return True
 if len(rows)==3 and rows[1][1]=='验收项目':
  mid=min((c[0] for c in chars if c[3]=='1'))-3
  add(l,t,mid,v,'验收项目','right',9,'LTB')
  add(mid,t,h,v,rows[0][1]+'\n'+rows[2][1],'left',9,'RTB')
  return True
 if rows and norm(rows[-1][1])=='年月日' and len(rows)>=2 and v-t>=23:
  cut=v-min(14,(v-t)/len(rows))
  add(l,t,h,cut,'\n'.join(row[1] for row in rows[:-1]),'center',9,'LRT')
  add(l,cut,h,v,'年    月    日','right',9,'LRB')
  return True
def style(c,l,t,h,v,n):
 if any(l<x<h and t<y<v for x,y in reds[n]):c['color']='#C00000'
 if '专业' in c['s'] and '：' in c['s']:c['vertical']='bottom'
 c['sub']=[[m.start(1)+1,len(m[1])] for m in re.finditer(r'(?:d(50)|(?<=[HLD])([123]))',c['s'])] if 'd50' in c['s'] else [[m.start()+1,1] for m in re.finditer(r'(?<=[HLD])[123]',c['s'])]
def improve(t,g):
 L=t['layout']
 for a in list(L):
  if a['i']!=0:continue
  for b in list(L):
   if b['i']!=0 or b['p']!=a['p'] or b['j']!=a['q']:continue
   if norm(a['s']+b['s'])=='主控项目' and a['s']=='主':
    a['s']+='\n'+b['s'];a['q']=b['q'];L.remove(b)
   if norm(a['s'])=='施工单位检查结果' and not b['s']:
    a['q']=b['q'];L.remove(b)
 # A split category can leave a completely empty continuation with exactly matching spans.
 for cut in t['offsets'][1:]:
  after=[c for c in L if c['j']==cut]
  before={(c['i'],c['p']):c for c in L if c['q']==cut}
  if after and all(not c['s'] and c['q']==cut+1 and (c['i'],c['p']) in before for c in after):
   for c in after:
    before[c['i'],c['p']]['q']=cut+1
    L.remove(c)
   t['Y'].pop(cut)
   t['frame'][1]-=1
   for c in L:
    for axis in 'jq':
     if c[axis]>cut:c[axis]-=1
   t['offsets']=[i-(i>cut) for i in t['offsets']]
   t['breaks']=[i-(i>cut) for i in t['breaks'] if i!=cut]
   break
 if len(t['offsets'])>2:
  cut=next(c['j'] for c in L if norm(c['s'])=='一般项目')
  assert not any(c['j']<cut<c['q'] for c in L)
  assert max(t['Y'][cut],t['Y'][-1]-t['Y'][cut])<706
  t['breaks']=[cut]
reds={}
with pdfplumber.open('source/1197.pdf') as f:
 for k in keys:
  for n,i in G[k]['parts']:
   reds[n]=[((c['x0']+c['x1'])/2,(c['top']+c['bottom'])/2) for c in f.pages[n-1].chars if c['text'].strip() and c['non_stroking_color']==(.753,0.,0.)]
model.repair=repair;model.notes=notes;model.style=style;model.special=special;model.improve=improve
model.run('improved')
assert set(read('improved/model.json'))==set(keys)



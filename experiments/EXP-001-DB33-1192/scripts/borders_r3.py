from zipfile import ZipFile
from xml.etree import ElementTree as ET
from pathlib import Path
import json,csv,re
def xml(z,name):return ET.fromstring(z.read('xl/'+name+'.xml'))
def edges(i,j,p,q):
 return {'L':[('v',i,r) for r in range(j,q)],'R':[('v',p,r) for r in range(j,q)],'T':[('h',j,c) for c in range(i,p)],'B':[('h',q,c) for c in range(i,p)]}
rows=[]
for k,ts in json.loads(Path('intermediate/r3.json').read_text(encoding='utf8')).items():
 z=ZipFile('output-r3/'+k+'.xlsx')
 sty=xml(z,'styles');xf=sty.find('{*}cellXfs');bs=sty.find('{*}borders')
 for ix,t in enumerate(ts,1):
  a={};exp={};bad=[]
  top,bot=t['frame'];end=len(t['X'])-1
  for c in t['layout']:
   es=edges(*(c[x] for x in 'ijpq'))
   for side in c['edges']:
    for d,v,m in es[side]:exp[d,v,m]='medium' if v in ((0,end) if d=='v' else (top,bot)) else 'thin'
  for c in xml(z,f'worksheets/sheet{ix}').findall('.//{*}c'):
   r=c.get('r');i,j=ord(r[0])-65,int(r[1:])-1
   b=bs[int(xf[int(c.get('s',0))].get('borderId','0'))]
   for tag,pts in edges(i,j,i+1,j+1).items():
    name={'L':'left','R':'right','T':'top','B':'bottom'}[tag]
    node=b.find('{*}'+name)
    if node is not None and node.get('style'):
     val=node.get('style');pt=pts[0];a[pt]=val
     if val!=exp.get(pt):bad.append((r,name,val,exp.get(pt)))
  missing=set(exp)-set(a)
  print(t['name'],len(a),len(bad),bad[:2],len(missing),list(missing)[:2])
  rows.append([t['name'],list(a.values()).count('medium'),list(a.values()).count('thin'),len(bad),len(missing)])
with open('comparison/r3/borders.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow(['工作表','外框段','普通内框段','样式或位置异常','缺失段']);w.writerows(rows)
assert not any(b or m for _,_,_,b,m in rows)

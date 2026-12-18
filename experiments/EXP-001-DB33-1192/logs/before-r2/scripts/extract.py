"""EXP-001 only. Coordinates and continuation groups apply to the 49-page release."""
import glob,json,csv,re,statistics as st,pdfplumber,pypdfium2
from pathlib import Path
from collections import Counter
pdf=glob.glob('source/*.pdf')[0]
doc=pdfplumber.open(pdf)
render=pypdfium2.PdfDocument(pdf)
assert len(doc.pages)==len(render)==49
groups={'3.0.1':[(9,0,169)],'5.0.5':[(13,0,634),(14,0,70)],'5.0.6':[(14,1,404),(15,0,70)],'5.0.7':[(15,1,334),(16,0,70)],'5.0.8-1':[(16,1,217)],'5.0.8-2':[(17,0,77),(18,0,72),(19,0,71)],'5.0.8-3':[(20,0,71),(21,0,70)],'5.0.8-4':[(21,1,350),(22,0,70)],'5.0.9-1':[(23,0,119)],'5.0.9-2':[(24,0,72)],'5.0.9-3':[(25,0,72)],'5.0.10':[(25,1,604),(26,0,70)]}
def mid(c):return (c['top']+c['bottom'])/2
def cx(c):return (c['x0']+c['x1'])/2
def lines(chars):
 out=[]
 for c in sorted(chars,key=mid):
  if not c['text'].strip():continue
  if not out or mid(c)-mid(out[-1][0])>3.4:out.append([])
  out[-1].append(c)
 result=[]
 for row in out:
  row.sort(key=cx);s='';last=None
  for c in row:
   if last is not None:s+=' '*max(0,round((c['x0']-last)/4.5))
   s+=c['text'];last=c['x1']
  result.append([round(st.mean(map(mid,row)),2),s,round(row[0]['x0'],2),round(last,2),round(st.median(c['size'] for c in row),1)])
 return result
data={}
for k,parts in groups.items():
 data[k]=[]
 for i,j,start in parts:
  p=doc.pages[i-1];t=p.find_tables()[j];x,y,r,b=t.bbox
  end=(180 if j==0 else 770) if i==16 else b
  render[i-1].render(scale=2).to_pil().save(f'intermediate/p{i}.png')
  chars=[c for c in p.chars if start<=mid(c)<end and c['text'].strip()]
  cells=[]
  for a,u,z,v in sorted(t.cells,key=lambda q:(q[1],q[0])):
   ls=lines([c for c in chars if a<=cx(c)<z and u<=mid(c)<v])
   cells.append([a,u,z,v,ls])
   if len(ls)>1 and (v-u>40 or len(ls)>3) or any(len(s)>32 for _,s,*_ in ls):print(k,i,round(a),round(u),round(v),[(round(m),s) for m,s,*_ in ls])
  head=lines([c for c in chars if mid(c)<y]);foot=lines([c for c in chars if mid(c)>=b])
  raw=''.join(c['text'] for c in chars)
  assert Counter(''.join(s for _,s,*_ in head+foot+sum([c[-1] for c in cells],[])).replace(' ',''))==Counter(raw),(i,k)
  data[k].append(dict(page=i,box=t.bbox,head=head,foot=foot,cells=cells,raw=raw,start=start,end=end))
  print('HEAD',i,[s for _,s,*_ in head],len(foot))
Path('intermediate/grid.json').write_text(json.dumps(data,ensure_ascii=False),encoding='utf8')

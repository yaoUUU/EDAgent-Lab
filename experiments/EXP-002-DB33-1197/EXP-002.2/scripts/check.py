import sys,json,re,csv,pdfplumber
from pathlib import Path
from zipfile import ZipFile
from collections import Counter
from openpyxl.utils import get_column_letter
sys.path.insert(0,'../../../tools')
import forms
def load(f):return json.loads(Path(f).read_text(encoding='utf8'))
plan=load('logs/plan.json');model=load('../improved/model.json')
def save(f,d):Path(f).write_text(json.dumps(d,ensure_ascii=False,indent=1),encoding='utf8')
def csvwrite(f,headers,rows):
 with open(f,'w',encoding='utf-8-sig',newline='') as dest:
  w=csv.writer(dest);w.writerow(headers.split());w.writerows(rows)
def verify(k,p):
 t=model[k][0];results={}
 x='xl/worksheets/sheet1.xml'
 with ZipFile('original/'+k+'.xlsx') as a,ZipFile('optimized/'+k+'.xlsx') as b:
  assert a.namelist()==b.namelist() and all(a.read(f)==b.read(f) for f in a.namelist() if f!=x)
  strip=lambda z:re.sub(rb'(<row [^>]*? ht=")[^"]+',rb'\1',z.read(x))
  assert strip(a)==strip(b)
  assert b.testzip() is None
 for mode in ['original','optimized','before','filled']:
  test=mode in ('before','filled')
  file=Path(mode,k+'.xlsx');book=forms.inspect_book(file);s=book['sheets'][0]
  if mode=='original':
   base=s;assert book['sha256']==p['sha']==forms.digest(Path('../improved/output',k+'.xlsx'))
  expected=base['values'].copy()
  if test:expected.update(p['values'])
  assert s['values']==expected
  heights=base['heights'].copy()
  if mode in ('optimized','filled'):heights.update({str(a['row']):a['new'] for a in p['adjust']})
  assert s==dict(base,heights=heights,values=expected)
  f=Path('preview',mode+'-'+k+'.pdf')
  bounds=[0,*s['breaks'],s['rows']]
  d=forms.print_check(book,f,len(bounds)-1)
  d.update(risk=[],overlap=[],outside=[],page_text=[],growth=[])
  results[mode]=d
  with pdfplumber.open(f) as doc:
   for page,(start,end) in zip(doc.pages,zip(bounds,bounds[1:])):
    assert 590<page.width<600 and 835<page.height<850
    chars=[a for a in page.chars if a['text'].strip()]
    assert chars and all(0<a['x0']<a['x1']<page.width and 0<a['top']<a['bottom']<page.height for a in chars)
    page_values=''.join(v for addr,v in expected.items() if start<int(re.search(r'\d+',addr)[0])<=end)
    d['page_text'].append(Counter(forms.norm(page_values))==Counter(''.join(a['text'] for a in chars)))
    # Measure the printed outer frame. Match interior horizontal strokes at cell midpoint.
    top=max(t['frame'][0],start);bottom=min(t['frame'][1],end)
    y0=min(a['top'] for a in page.rects)+.9;y1=max(a['bottom'] for a in page.rects)-.9
    x0=min(a['x0'] for a in page.rects)+.9;x1=max(a['x1'] for a in page.rects)-.9
    Y=lambda j:sum(heights[str(i+1)] for i in range(top,j))
    X=lambda i:x0+(x1-x0)*(t['X'][i]-t['X'][0])/(t['X'][-1]-t['X'][0])
    d['growth'].append(round((y1-y0)/(x1-x0),4))
    for c in t['layout']:
     if not top<=c['j']<bottom:continue
     ref=get_column_letter(c['i']+1)+str(c['j']+1)
     if ref not in expected:continue
     l,r=X(c['i']),X(c['p'])
     lines=[(a['top']+a['bottom'])/2 for a in page.rects if a['height']<3 and a['x0']<(l+r)/2<a['x1']]
     def edge(j):
      y=y0+Y(j)*(y1-y0)/Y(bottom)
      return min([v for v in lines if abs(v-y)<2.5]+[y+100],key=lambda v:abs(v-y)) if any(abs(v-y)<2.5 for v in lines) else y
     u,v=edge(c['j']),edge(c['q'])
     inside=[a for a in chars if l<=(a['x0']+a['x1'])/2<r and u<=(a['top']+a['bottom'])/2<v]
     if Counter(''.join(a['text'] for a in inside))!=Counter(forms.norm(expected[ref])):d['outside'].append(ref)
     if test and ref in p['values'] and inside:
      gap=min(min(a['top']-u,v-a['bottom'],a['x0']-l,r-a['x1']) for a in inside)
      if gap<.5:d['risk'].append([ref,round(gap,1)])
      for i,a in enumerate(inside):
       if any(min(a['bottom'],b['bottom'])-max(a['top'],b['top'])>2 and min(a['x1'],b['x1'])-max(a['x0'],b['x0'])>1.5 for b in inside[i+1:]):
        d['overlap'].append(ref);break
  print(k,mode,d['ok'],d['page_text'],d['risk'],d['outside'],d['overlap']) if not d['ok'] or d['risk'] or d['outside'] or d['overlap'] or not all(d['page_text']) else None
 return results
if __name__=='__main__':
 results={k:verify(k,p) for k,p in plan.items()}
 save('logs/verification.json',results)

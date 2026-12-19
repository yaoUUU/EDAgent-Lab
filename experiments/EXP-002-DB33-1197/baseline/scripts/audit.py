from sample import *
import sys,hashlib,pdfplumber,pypdfium2 as pdf,numpy as np
from collections import Counter
from PIL import Image,ImageChops
from openpyxl.utils import get_column_letter as col
sys.path.insert(0,'../../tools')
import forms
stage=sys.argv[1];D=read(stage+'/model.json')
logs=Path('logs/print-'+stage+'.txt').read_text(encoding='utf8')
def crop(p,box=None):
 a=p.render(scale=2).to_pil().convert('RGB')
 if box:a=a.crop(tuple(round(x*2) for x in box))
 return a.crop(ImageChops.invert(a).getbbox())
def stack(ims):
 a=Image.new('RGB',(max(i.width for i in ims),sum(i.height+14 for i in ims)),'white');y=0
 for i in ims:a.paste(i,(0,y));y+=i.height+14
 return a
def red(a):
 r,g,b=np.asarray(a,dtype=float).transpose(2,0,1);return int((r-g>55).sum())
def test(k,g):
 src=[]
 for u,(n,ix) in enumerate(g['parts']):
  _,tabs,lines=raw(n);x,y,r,b=tabs[ix]['box']
  foot=[a for a,s in lines if b-1<a<b+18 and s.startswith('注')]
  src.append(crop(doc[n-1],(x-2,y-(46 if not u else 2),r+2,b+(24 if foot else 2))))
 a=stack(src);a.save('comparison/'+k+'-source.png')
 if k not in D:return dict(errors=[dict(read(stage+'/fail.json'))[k]])
 t=D[k][0];w=forms.inspect_book(Path(stage+'/output/'+k+'.xlsx'));s=w['sheets'][0]
 path=Path(stage+'/preview/'+k+'.pdf')
 pr=forms.print_check(w,path,len(t['breaks'])+1)
 with pdf.PdfDocument(path) as f:z=stack([crop(p) for p in f])
 z.save('comparison/'+k+'-'+stage+'.png')
 addr=lambda i,j:col(i+1)+str(j+1)
 rows=len(t['Y'])-1;cols=len(t['X'])-1;top,end=t['frame']
 merged=[];vals={};bad=[]
 for c in t['layout']:
  i,j,p,q=[c[l] for l in 'ijpq'];ref=addr(i,j)
  if p-i+q-j>2:merged.append(ref+':'+col(p)+str(q))
  if c['s']:vals[ref]=c['s']
  for e,v in c['edges'].items():
   side=dict(L='left',R='right',T='top',B='bottom')[e]
   if s['borders'].get(ref+'.'+side)!=v:bad.append(ref+e)
 rule=dict(name='表'+k,rows=rows,cols=cols,breaks=t['breaks'],merges=merged,frame=f'A{top+1}:{col(cols)}{end}',cells=vals)
 errs=forms.check(w,{'sheets':[rule]})['errors']
 if bad:errs.append('边线 '+str(bad[:4]))
 if sorted(merged)!=s['merges'] or vals!=s['values']:errs.append('结构或文字')
 if not pr['ok']:errs.append('打印文字或页数')
 if not re.search('edit '+re.escape(k)+' 1 .* OK',logs):errs.append('试填')
 if '$A$1:$'+col(cols)+'$'+str(rows) not in s['area'] or str(s['paper'])!='9' or s['orientation']!='portrait':errs.append('打印设置')
 if red(a)>50 and red(z)<50:errs.append('红字丢失')
 if any(forms.norm(v)=='50' for v in vals.values()):errs.append('孤立下标')
 if Counter(forms.norm(t['ref']))!=Counter(forms.norm(''.join(vals.values()))):errs.append('源字符')
 if not all(any(h in forms.norm(v) for v in vals.values()) for h in ['项目专业质量检查员','专业监理工程师','年月日']):errs.append('签字')
 return dict(errors=errs,printed=pr,red=[red(a),red(z)],blank=s['blank_rows'],merges=len(merged),small=[r for r,h in s['heights'].items() if h<8],editable=len(t['layout'])-len(vals))
with pdf.PdfDocument('source/1197.pdf') as doc:
 result={}
 for k in keys:
  d=test(k,G[k]);result[k]=d;print(k,d['errors'][:3],d.get('printed',{}).get('missing'),d.get('small'),d.get('blank'))
  save(stage+'/checks/'+k+'.json',d)
 save(stage+'/results.json',result)

if __name__=='__main__':raise SystemExit('R1 only. Use scripts/audit_r2.py for R2. Unmodified R1 script in logs/before-r2/scripts.')
import pdfplumber,pypdfium2,json,zipfile,re,csv,sys,hashlib,glob,shutil
from collections import Counter
from pathlib import Path
from PIL import Image,ImageDraw,ImageFont
import numpy as np
from xml.etree import ElementTree as ET
def norm(s):return ''.join(s.split())
def addr(i,j):return chr(i+65)+str(j+1)
def xml(z,p):return ET.fromstring(re.sub(' xmlns="[^"]+"','',z.read(p).decode()))
def verify(k,parts):
 z=zipfile.ZipFile('output-single/'+k+'.xlsx')
 assert not z.testzip() and not any('/media/' in s or '/drawings/' in s for s in z.namelist())
 ss=[''.join(a.itertext()) for a in xml(z,'xl/sharedStrings.xml')]
 wb=xml(z,'xl/workbook.xml')
 assert len(wb.findall('.//definedName[@name="_xlnm.Print_Area"]'))==1 and len(wb.findall('.//sheet'))==1
 f='preview/'+k+'.pdf'
 doc=pdfplumber.open(f);pdf=pypdfium2.PdfDocument(f)
 assert len(doc.pages)==len(parts)
 for ix,t in enumerate(parts):
  pg=doc.pages[ix];n=t['page'];X=t['X'];Y=t['Y'];x,y,r,b=t['box']
  sh=xml(z,f'xl/worksheets/sheet1.xml')
  assert not sh.findall('.//f') and not sh.findall('.//c[@t="e"]')
  assert [int(a.get('id')) for a in sh.findall('.//rowBreaks/brk')]==[a['offset'] for a in parts[1:]]
  off=t['offset']
  def here(ref):return off<int(re.search(r'\d+',ref)[0])<=off+len(Y)-1
  actual={c.get('r'):ss[int(c.findtext('v'))] if c.get('t')=='s' else c.findtext('v','') for c in sh.findall('.//c') if here(c.get('r'))}
  merges={a.get('ref') for a in sh.findall('.//mergeCell') if here(a.get('ref'))}
  desired=set();blanks=0
  im=pdf[ix].render(scale=3).to_pil().convert('L')
  A=np.asarray(im)<140
  ys=np.where(A.sum(axis=1)>1050)[0]
  left=np.where(A[ys[0]])[0][0]/3
  right=np.where(A[ys[0]])[0][-1]/3
  top=ys[0]/3;bot=ys[-1]/3
  dx=lambda a:left+(a-x)*(right-left)/(r-x)
  dy=lambda u:top+(u-y)*(bot-top)/(b-y)
  chk=[];err=[];over=[];extra=[]
  for a,u,z1,v,_ in t['cells']:
   l,h,g,o=[round(v*3) for v in [dx(a),dy(u),dx(z1),dy(v)]]
   for mat in [A[h-6:h+7,l:g],A[o-6:o+7,l:g],A[h:o,l-6:l+7].T,A[h:o,g-6:g+7].T]:
    chk.append(round(mat.any(axis=0).mean(),3))
  chars=[((c['x0']+c['x1'])/2,(c['top']+c['bottom'])/2,c['text'],c['size']) for c in pg.chars if norm(c['text'])]
  for c in t['layout']:
   i,j,p,q,s=[c[a] for a in ['i','j','p','q','s']]
   ref=addr(i,j+off)
   if p-i+q-j>2:desired.add(ref+':'+addr(p-1,q-1+off))
   assert actual.get(ref,'').strip()==s.strip(),(k,n,ref,actual.get(ref),s)
   if not s:blanks+=1
   l,g,h,o=dx(X[i]),dx(X[p]),dy(Y[j]),dy(Y[q])
   inside=[(a,m,v,size) for a,m,v,size in chars if l<=a<g and h<=m<o]
   ls=[]
   for a,m,v,size in sorted(inside,key=lambda c:c[1]):
    if not ls or m-ls[-1][0][1]>3:ls.append([])
    ls[-1].append((a,m,v,size))
   read=''.join(v for line in ls for a,m,v,size in sorted(line))
   if read!=norm(s):err.append((ref,s,read))
   if len(ls)>s.count('\n')+1:extra.append((ref,s))
   if any(min(m-h,o-m)<size*.36 for a,m,v,size in inside):over.append(ref)
  assert desired==merges,(k,n,merges^desired)
  assert Counter(t['raw'])==Counter(norm(''.join(actual.values())))
  diff=Counter(t['raw'])-Counter(norm(pg.extract_text()))
  file=f'{k}-p{n}'
  orig=Image.open(f'intermediate/p{n}.png').convert('L')
  orig=orig.crop((round(x*2)-10,round(Y[0]*2)-6,round(r*2)+10,round(Y[-1]*2)+6))
  copy=im.crop((round(left*3)-15,round(dy(Y[0])*3)-9,round(right*3)+15,round(dy(Y[-1])*3)+9)).resize(orig.size,Image.Resampling.LANCZOS)
  w,H=orig.size
  board=Image.new('L',(w*2+22,H+55),255);draw=ImageDraw.Draw(board)
  font=ImageFont.truetype('C:/Windows/Fonts/msyh.ttc',23)
  for pos,img,label in [(0,orig,f'原稿   /   PDF 第 {n} 页'),(w+22,copy,f'Excel 打印   /   表 {k}   第 {ix+1} 页')]:
   draw.text((pos+8,8),label,font=font,fill=55);board.paste(img,(pos,49))
  board.save('comparison/'+file+'.png')
  board.thumbnail((650,610));thumbs.append(board)
  print(file,'grid',min(chk),'mis',err[:3],'risk',over,'wrap',extra[:4])
  results.append([k,n,len(t['cells']),blanks,len(merges),len(t['raw']),sum(diff.values()),len(err),len(over),len(extra),min(chk),round(right-left-(r-x),2),round(bot-top-(b-y),2),len(doc.pages)])
  details[file]=[err,over,extra]
 doc.close()
thumbs=[];results=[];details={}
assert hashlib.sha256(Path(glob.glob('source/*.pdf')[0]).read_bytes()).hexdigest().upper()==Path('source/source.txt').read_text().splitlines()[-1]
for k,t in json.load(open('intermediate/single.json',encoding='utf8')).items():verify(k,t)
for j in range(0,len(thumbs),5):
 batch=thumbs[j:j+5];im=Image.new('L',(650,sum(t.height+8 for t in batch)),230);pos=0
 for t in batch:im.paste(t,(0,pos));pos+=t.height+8
 im.save(f'comparison/contact{j}.png')
with open('comparison/checks.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow('表号 物理页 原格数 空白区 合并数 原非空白字符 打印缺字 格内文字不符 近上下界 额外折行 边框最小覆盖率 宽差pt 高差pt 打印总页数'.split());w.writerows(results)
Path('comparison/details.json').write_text(json.dumps(details,ensure_ascii=False),encoding='utf8')
dest=Path('logs')/('single-'+sys.argv[1]);dest.mkdir(exist_ok=True)
for f in ['output-single','preview','comparison']:shutil.copytree(f,dest/f,dirs_exist_ok=True)
for f in ['scripts/layout.py','scripts/build.mjs','scripts/print.ps1','intermediate/single.json']:shutil.copy(f,dest)



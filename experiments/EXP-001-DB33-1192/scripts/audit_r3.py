from pathlib import Path
from collections import Counter
from zipfile import ZipFile,ZIP_DEFLATED
from xml.etree import ElementTree as E
from PIL import Image,ImageDraw,ImageFont
import pdfplumber,pypdfium2 as pdf,json,csv,re,hashlib
def norm(x):return ''.join(x.split())
def addr(i,j):return chr(i+65)+str(j+1)
def xml(z,s):return E.fromstring(z.read('xl/'+s+'.xml'))
def read(f):return list(csv.DictReader(open(f,encoding='utf-8-sig')))
def render(path):
 d=pdf.PdfDocument(str(path));out=[]
 for p in d:
  im=p.render(scale=2).to_pil().convert('L')
  box=im.point(lambda v:255 if v<190 else 0).getbbox()
  out.append(im.crop(box))
 return out
old=Path('logs/before-r3')
D=json.loads(Path('intermediate/r3.json').read_text(encoding='utf8'))
orig=json.loads(Path('intermediate/single.json').read_text(encoding='utf8'))
assert hashlib.sha256(next(Path('source').glob('*.pdf')).read_bytes()).hexdigest().upper()==Path('source/source.txt').read_text().splitlines()[-1]
changed=list(D)
target=Path('comparison/r3');target.mkdir(exist_ok=True)
labels=read('inventory/tables.csv')
names={r['表格编号'][1:]:r['表格名称'] for r in labels}
html=(old/'index.html').read_text(encoding='utf8').split('<h2>')[0].replace('comparison/checks.csv','inventory/results.csv').replace('逐页验证数据','回归检查')+'<h2>R3　人工复核修订版</h2><p>三栏对照依次为原稿、上版打印、新版打印。表 5.0.8-2 打印时请选择整个工作簿。 <a href="EXP-001-Excel.zip">下载全部</a></p><table><tr><th>表号与名称</th><th>工作表</th><th>打印</th><th>复核</th></tr>'
rows=[]
font=ImageFont.truetype('C:/Windows/Fonts/msyh.ttc',26)
assert len(re.findall(r'^edit .* OK$',Path('logs/print-r3.txt').read_text(encoding='utf8'),re.M))==14
for k,ts in D.items():
 f=Path('output-r3')/(k+'.xlsx');z=ZipFile(f)
 if k not in changed:assert f.read_bytes()==(old/'output-single'/f.name).read_bytes()
 assert not z.testzip() and not any('/media/' in n for n in z.namelist())
 wb=xml(z,'workbook')
 sns=[n.get('name') for n in wb.findall('.//{*}sheet')]
 assert len(sns)==len(ts)==(3 if k=='5.0.8-2' else 1)
 assert len(wb.findall('.//{*}definedName[@name="_xlnm.Print_Area"]'))==len(ts)
 ss=[''.join(n.itertext()) for n in xml(z,'sharedStrings')]
 pp=Path('preview')/(k+'.pdf')
 d=pdfplumber.open(pp);page=0;count=0;blank=[];alltext=''
 for ix,t in enumerate(ts):
  assert sns[ix]=='表'+k+(f'(续{ix})' if ix else '')
  sh=xml(z,f'worksheets/sheet{ix+1}')
  assert sh.find('{*}pageSetup').get('paperSize')=='9'
  assert [int(n.get('id')) for n in sh.findall('.//{*}rowBreaks/{*}brk')]==t['breaks']
  merges={a.get('ref') for a in sh.findall('.//{*}mergeCell')}
  count+=len(merges)
  vals={c.get('r'):ss[int(c.findtext('{*}v'))] if c.get('t')=='s' else c.findtext('{*}v','') for c in sh.findall('.//{*}c')}
  expect=set()
  for c in t['layout']:
   i,j,p,q=[c[h] for h in 'ijpq']
   assert vals.get(addr(i,j),'').strip()==c['s'].strip()
   if p-i+q-j>2:expect.add(addr(i,j)+':'+addr(p-1,q-1))
  assert expect==merges and not sh.findall('.//{*}f')
  if k=='5.0.8-3':assert 'J32:J38' in merges and '接地故障回路阻抗测试记录'==norm(vals['D38'])
  alltext+=norm(''.join(vals.values()))
  empty=[j+1 for j in range(len(t['Y'])-1) if not any(c['s'] and c['j']==j for c in t['layout'])]
  blank.append(str(empty))
  if k=='5.0.5':assert '验收项目应符合'==norm(vals['A7'])
  if k=='5.0.9-3':assert len(t['Y'])==10 and len(t['X'])==3 and vals['A3']==vals['A5']=='粘贴处'
  if k=='5.0.8-2':assert empty==([24] if ix==2 else [])
  if k=='5.0.6':
   for j in range(8,23):
    assert vals[f'A{j}']==str(j-7)
    for a,b in ['DE','FG','HI']:assert f'{a}{j}:{b}{j}' in merges
  if k=='5.0.8-2':
   assert sns[ix]=='表5.0.8-2'+(f'(续{ix})' if ix else '')
   if ix:assert vals['A1']=='表 5.0.8-2  单位工程质量控制资料核查记录（续）'
   for v in ['工程名称','施工单位','序号','资料名称','份数','监理单位']:assert v in [norm(s) for a,s in vals.items() if int(a[1:])<=5]
  if k=='5.0.8-3':
   assert 'B32:C38' in merges and norm(vals['B32'])=='建筑电气' and [vals[f'A{j}'] for j in range(32,39)]==list('1234567')
  if k=='5.0.8-4':assert not empty and sum('共检查' in v for v in vals.values())==28
  for start,end in zip([0]+t['breaks'],t['breaks']+[len(t['Y'])-1]):
   pg=d.pages[page];page+=1
   text=norm(pg.extract_text())
   expected=norm(''.join(c['s'] for c in t['layout'] if start<=c['j']<end))
   assert Counter(text)==Counter(expected),(k,page)
   assert all(0<c['x0']<c['x1']<pg.width and 0<c['top']<c['bottom']<pg.height for c in pg.chars if norm(c['text']))
 assert page==len(d.pages)
 src=Counter(''.join(t['raw'] for t in orig[k]))
 if k=='5.0.8-2':
  for t in orig[k][1:]:
   src.subtract(norm(t['head'][0][1]));src.update('表5.0.8-2单位工程质量控制资料核查记录（续）')
 assert +src==Counter(alltext),k
 print(k,sns,page,count,blank)
 if k in changed:
  srcs=[]
  for t in orig[k]:
   x,y,r,b=t['box']
   srcs.append(Image.open('intermediate/p%d.png'%t['page']).convert('L').crop((round(x*2)-4,round(t['Y'][0]*2)-4,round(r*2)+4,round(t['Y'][-1]*2)+4)))
  sets=[srcs,render(old/pp),render(pp)]
  im=Image.new('L',(2700,max(sum(p.height+30 for p in col) for col in sets)+80),245)
  dr=ImageDraw.Draw(im)
  for i,col in enumerate(sets):
   dr.text((i*900+30,20),['PDF 原稿　'+k,'R2 打印','R3 打印'][i],font=font,fill=20);y=75
   for img in col:im.paste(img,(i*900+(900-img.width)//2,y));y+=img.height+30
  im.save(target/(k+'.png'));im.thumbnail((880,1100));im.save(target/(k+'-small.png'))
 link=f'<a href="comparison/r3/{k}.png">三栏对比</a>' if k in changed else '原件未变'
 html+=f'<tr><td><a href="{f.as_posix()}">{k}　{names[k]}</a></td><td>{len(ts)}</td><td><a href="{pp.as_posix()}">{page} 页</a></td><td>{link}</td></tr>'
 rows.append([k,names[k],len(ts),page,count,'通过',' / '.join(blank),hashlib.sha256(f.read_bytes()).hexdigest()])
assert len(rows)==12
with open('inventory/results.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow('表号 表名 Sheet数 打印页数 合并数 R3回归 无文字起始行含留白 SHA256'.split());w.writerows(rows)
with ZipFile('EXP-001-Excel.zip','w',ZIP_DEFLATED) as z:
 for k in D:z.write('output-r3/'+k+'.xlsx',k+' '+names[k]+'.xlsx')
with ZipFile('EXP-001-Excel.zip') as z:assert not z.testzip() and len(z.namelist())==12
for path in re.findall('href="(.*?)"',html):assert Path(path).exists(),path
Path('index.html').write_text(html+'</table><p>原稿采用发布稿。机器检查仅覆盖本次模板范围，业务复核见报告。</p>',encoding='utf8')

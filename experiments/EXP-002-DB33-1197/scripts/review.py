from sample import *
from collections import Counter
from PIL import Image,ImageDraw
import zipfile,csv,hashlib
from xml.etree import ElementTree as ET
import pdfplumber
assert hashlib.sha256(Path('inventory/sample.txt').read_bytes()).hexdigest()=='cf015b4f081e14326c99dc2a4daa6ba21bf96efe959e23667a4304f1f7bbc9c6'
groups=read('inventory/groups.json')
assert len(groups)==166 and len(G)==76 and len(set(keys))==12
def body(g):
 for n,i in g['parts']:
  cs,tabs,_=raw(n);l,t,r,b=tabs[i]['box']
  yield ''.join(c[3] for c in cs if l<=(c[0]+c[1])/2<r and t<=c[2]<b)
for g in groups:
 s=''.join(body(g))
 if g['biz']!=('专业监理工程师' in s and '检查员' in s):print('verify',g['k'])
a=read('baseline/results.json');b=read('improved/results.json');m=read('improved/model.json')
assert set(keys)==set(a)==set(b)==set(m)
old=read('logs/r2-before-model.json') if Path('logs/r2-before-model.json').exists() else read('improved/model.json')
for k in m:
 old[k][0]['frame']=m[k][0]['frame']
assert old==m
board=Image.new('RGB',(1200,4*355),'white');draw=ImageDraw.Draw(board)
html=['''<!doctype html><meta charset="utf-8"><title>EXP-002.1 样本验收</title>
<style>body{font:16px system-ui;color:#183852;margin:3%}nav{position:sticky;top:0;background:white;padding:12px}a{color:#00695c;margin-right:16px}section{scroll-margin-top:90px;border-top:2px solid #1a8074}article{display:flex;gap:1%}div{width:32.5%}img{width:100%;display:block;margin-top:12px}h2{font-size:19px}</style>
<h1>EXP-002.1 · 12 张检查用表</h1>点击图片可放大，白色间隔表示原页或打印页的分界。全部等待人工验收。
<nav>'''+''.join(f'<a href="#t{k}">{k}</a>' for k in keys)+'</nav>']
out=[]
def norm(s):return ''.join(s.split())
with zipfile.ZipFile('EXP-002.1-Excel.zip','w',zipfile.ZIP_DEFLATED) as z:
 for j,k in enumerate(keys):
  g=G[k];t=m[k][0]
  x=Path('improved/output/'+k+'.xlsx');z.write(x,'表'+k+' '+g['name']+'.xlsx')
  assert not b[k]['errors']
  with zipfile.ZipFile(x) as book:
   assert not any('media/' in f for f in book.namelist())
   assert book.testzip() is None
   sub=len(ET.fromstring(book.read('xl/sharedStrings.xml')).findall('.//{*}vertAlign[@val="subscript"]'))
   assert sub==sum({c['s']:len(c['sub']) for c in t['layout']}.values()),(k,sub)
  target=Counter(''.join(body(g)))
  cells=Counter(norm(''.join(c['s'] for c in t['layout'] if c['edges'])))
  assert target==cells,(k,target-cells,cells-target)
  with pdfplumber.open('improved/preview/'+k+'.pdf') as doc:
   assert all(590<p.width<600 and 835<p.height<850 and all(0<c['x0']<c['x1']<p.width and 0<c['top']<c['bottom']<p.height for c in p.chars) for p in doc.pages)
  err='、'.join(a[k]['errors'])
  out.append([k,g['name'],err,'通过' if a[k].get('printed',{}).get('ok') else '未生成','需实验脚本','通过',b[k]['printed']['pages'],b[k]['merges'],b[k]['editable'],sub,'待人工验收'])
  html.append(f'<section id="t{k}"><h2>表{k}　{g["name"]}　<a href="{x.as_posix()}">Excel</a><a href="improved/preview/{k}.pdf">打印 PDF</a></h2>首轮 {err}　　改进后机器项通过<article>')
  xx=j%3*400;yy=j//3*355;draw.text((xx,yy),k,fill='black')
  for i,(stage,label) in enumerate(zip(['source','baseline','improved'],['原稿','首轮','改进后'])):
   f=f'comparison/{k}-{stage}.png'
   if Path(f).exists():
    im=Image.open(f);im.thumbnail((130,330));board.paste(im,(xx+i*132,yy+20))
    html.append(f'<div>{label}<a href="{f}"><img loading="lazy" src="{f}"></a></div>')
   else:html.append('<div>首轮未生成</div>')
  html.append('</article></section>')
board.save('comparison/contact.png')
Path('index.html').write_text('\n'.join(html),encoding='utf8')
csvout('comparison/status.csv','表号 名称 首轮失败项 首轮打印检查 复用情况 改进机器项 打印页数 合并数 空白区数 下标段 人工结论',out)
with zipfile.ZipFile('EXP-002.1-Excel.zip') as z:assert len(z.namelist())==12 and z.testzip() is None
print('OK',len(out))



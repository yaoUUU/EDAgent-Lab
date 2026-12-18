if __name__=='__main__':raise SystemExit('R1 only. Use scripts/audit_r2.py for R2. Unmodified R1 script in logs/before-r2/scripts.')
"""Compare actual Excel print regions and workbook structure with immutable review snapshot."""
from pathlib import Path
from zipfile import ZipFile
from xml.etree import ElementTree as ET
from PIL import Image,ImageDraw,ImageFont
import csv,json,re
old=Path('logs/before-single')
def sheets(p):
 with ZipFile(p) as z:return [s.get('name') for s in ET.fromstring(z.read('xl/workbook.xml')).findall('.//{*}sheet')]
def crop(path):
 im=Image.open(path).convert('RGB')
 return im.crop(((im.width+22)//2,49,im.width,im.height))
font=ImageFont.truetype('C:/Windows/Fonts/msyh.ttc',22)
data=json.loads(Path('intermediate/single.json').read_text(encoding='utf8'))
assert {p.stem for p in Path('output-single').glob('*.xlsx')}==set(data)
rows=[]
html="""<!doctype html><meta charset="utf-8"><title>EXP-001 单工作表复核</title><style>body{max-width:1120px;margin:40px auto;font:16px/1.7 Microsoft YaHei,sans-serif;color:#1b3544}img{width:100%}a{color:#00655c}summary{cursor:pointer;border-top:1px solid #ddd;padding:14px 0;font-size:18px}</style><a href="../index.html">返回模板索引</a><h1>跨页表修改前后</h1><p>左侧按旧工作表分开，右侧按新工作表行序拼接。图像取自 Excel 实际打印区域，已裁除纸张空白。打印分页保留，点击表号行展开。</p>"""
for k,parts in data.items():
 f=Path('output-single/'+k+'.xlsx')
 before=sheets(old/'output'/f.name);after=sheets(f)
 assert len(before)==len(parts) and len(after)==1
 spans='、'.join(f"p{t['page']} → {t['offset']+1}–{t['offset']+len(t['Y'])-1}行" for t in parts)
 rows.append([k,len(before),len(after),spans,len(parts),'通过'])
 if len(parts)==1:
  assert f.read_bytes()==(old/'output'/f.name).read_bytes()
  continue
 imgs=[(crop(old/'comparison'/f"{k}-p{t['page']}.png"),crop(Path('comparison')/f"{k}-p{t['page']}.png")) for t in parts]
 board=Image.new('RGB',(1820,90+sum(a.height+55 for a,b in imgs)), '#eff3f6')
 dr=ImageDraw.Draw(board)
 for side in range(2):
  x=side*910;top=75
  dr.text((x+28,16),('修改后    1 个工作表    '+after[0]) if side else f'修改前    {len(parts)} 个工作表    表 {k}',fill='#15495a',font=font)
  for i,pair in enumerate(imgs):
   img=pair[side]
   if not side:
    dr.text((x+28,top-30),before[i],font=font,fill='#405264')
   board.paste(img,(x+(910-img.width)//2,top))
   top+=img.height+(48 if not side else -10)
 board.save(f'comparison/change-{k}.png')
 html+=f'<details><summary>表 {k}　{len(before)} → 1　{spans}</summary><a href="../logs/before-single/output/{k}.xlsx">原版</a>　<a href="../output-single/{k}.xlsx">新版</a>　<a href="../preview/{k}.pdf">新版打印</a><img src="change-{k}.png"></details>'
for p in re.findall('(?:src|href)="(.*?)"',html):assert (Path('comparison')/p).is_file()
Path('comparison/revision.html').write_text(html,encoding='utf8')
with open('comparison/revision.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow(['表号','原工作表数','新工作表数','物理页对应新行号','打印页数','单表检查']);w.writerows(rows)


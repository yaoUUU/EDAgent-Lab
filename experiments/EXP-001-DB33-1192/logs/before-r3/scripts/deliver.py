if __name__=='__main__':raise SystemExit('R1 only. Use scripts/audit_r2.py for R2. Unmodified R1 script in logs/before-r2/scripts.')
"""Final audit and local links. Review decisions specific to EXP-001."""
from pathlib import Path
from zipfile import ZipFile,ZIP_DEFLATED
from xml.etree import ElementTree as ET
import csv,json,re,hashlib
from collections import Counter
def read(path):return list(csv.DictReader(open(path,encoding='utf-8-sig')))
rows=read('inventory/tables.csv')
checks=read('comparison/checks.csv')
data=json.loads(Path('intermediate/single.json').read_text(encoding='utf8'))
manual={'5.0.5':'复合表头分为两个无内边框的编辑区，请核对填写习惯','5.0.8-3':'原页相邻两组给水排水类名称相近，保留原文，请核对业务归类','5.0.8-4':'跨页竖排专业名称有重复，点数在同一格内填写，请核对实际填报','5.0.9-3':'已还原两处粘贴区及图名横线，未试贴现场照片并复印'}
assert len(rows)==17 and len(checks)==20 and len(data)==12
assert len(read('inventory/pages.csv'))==49
html="""<!doctype html><html lang="zh-CN"><meta charset="utf-8"><title>EXP-001 · 表模板与对照</title>
<style>body{font:16px/1.65 "Microsoft YaHei",sans-serif;background:#f4f6f8;color:#192f40;max-width:1140px;margin:48px auto;padding:0 24px}h1{font-size:27px;margin:5px 0}a{color:#096660;text-decoration:underline;text-underline-offset:4px}table{width:100%;border-collapse:collapse;background:white;font-size:15px}td,th{padding:14px;text-align:left;border-bottom:1px solid #dde5e9}th{background:#163448;color:white}td:first-child{width:40%}small{display:block;color:#7b4d14}header{letter-spacing:2px;color:#12706e}p{margin-bottom:25px}</style>
<header>EDAgent-Lab / EXP-001</header><h1>建筑工程施工质量验收检查用表统一标准</h1>
<p>DB33/T 1192-2020　·　发布稿　·　<a href="source/DB33-T1192-2020.pdf">原始 PDF</a>　 <a href="inventory/tables.csv">全部 17 张表</a>　 <a href="comparison/checks.csv">逐页验证数据</a></p>
<h2>12 份可编辑模板</h2><p>按表号打开 Excel。每表一个工作表，跨页内容向下连续排列。<a href="comparison/revision.html">查看修改前后对比</a>点击物理页码查看左侧原稿与右侧 Excel 打印结果。</p>
<table><tr><th>表号与名称</th><th>物理页对比</th><th>打印预览</th><th>模板检查</th></tr>"""
results=[]
with ZipFile('EXP-001-Excel.zip','w',ZIP_DEFLATED) as out:
 for row in rows:
  k=row['表格编号'][1:]
  if k not in data:continue
  path=Path('output-single/'+k+'.xlsx');out.write(path,k+' '+row['表格名称']+'.xlsx')
  z=ZipFile(path)
  log=Path('logs/print-single.txt').read_text(encoding='utf8')
  assert 'edit '+k+' ' in log
  links=[]
  for ix,t in enumerate(data[k],1):
   n=t['page'];s=ET.fromstring(z.read(f'xl/worksheets/sheet1.xml'))
   setup=s.find('{*}pageSetup')
   assert setup.get('paperSize')=='9' and setup.get('orientation')=='portrait' and setup.get('scale')=='98'
   v=next(a for a in checks if a['表号']==k and int(a['物理页'])==n)
   assert all(int(v[key])==0 for key in ('打印缺字','格内文字不符','近上下界','额外折行'))
   assert abs(float(v['宽差pt']))<=3 and abs(float(v['高差pt']))<=3 and float(v['边框最小覆盖率'])>=.95
   # Compare contents within each original cell, including deliberately partitioned regions.
   for x,y,r,b,lines in t['cells']:
    selected=[c for c in t['layout'] if x<(t['X'][c['i']]+t['X'][c['p']])/2<r and y<(t['Y'][c['j']]+t['Y'][c['q']])/2<b]
    src=''.join(''.join(l[1].split()) for l in lines)
    dst=''.join(''.join(c['s'].split()) for c in selected)
    assert selected and Counter(src)==Counter(dst),(k,n,src,dst)
    if len(selected)==1:assert src==dst
   links.append(f'<a href="comparison/{k}-p{n}.png">{n}</a>')
  status='待人工复核' if k in manual else '自动验证通过'
  results.append([k,row['表格名称'],len(links),'通过',status,manual.get(k,''),hashlib.sha256(path.read_bytes()).hexdigest()])
  html+=f"""<tr><td><a href="{path.as_posix()}">{k}　{row['表格名称']}</a><small>{manual.get(k,'')}</small></td><td>{'　'.join(links)}</td><td><a href="preview/{k}.pdf">PDF</a></td><td>{status}</td></tr>"""
html+='</table><p>自动检查仅覆盖空白模板和本机 Excel 输出。来源为公开转载的发布稿，尚未与备案版逐字校对。</p></html>'
for href in re.findall('href="(.*?)"',html):assert Path(href).is_file()
Path('index.html').write_text(html,encoding='utf8')
with open('inventory/results.csv','w',encoding='utf-8-sig',newline='') as f:
 w=csv.writer(f);w.writerow('表号 名称 页数 机器检查 模板结论 复核事项 SHA256'.split());w.writerows(results)
with ZipFile('EXP-001-Excel.zip') as z:assert len(z.namelist())==12 and not z.testzip()
print(Counter(r[4] for r in results))


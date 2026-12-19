from check import *
import pypdfium2 as pdf
from PIL import Image
import zipfile
checks=load('logs/verification.json')
adj=[];status=[];fields=[]
html=['''<!doctype html><meta charset=utf-8><title>EXP-002.2 · 行高验收</title><style>
body{margin:3%;font:16px system-ui;color:#19384b}nav{position:sticky;top:0;background:#f0f7f8;padding:14px;line-height:2}a{color:#00736d;margin-right:16px}article{display:flex;gap:2%}div{width:49%}img{width:100%;border:1px solid #ccd}section{scroll-margin-top:100px}strong{color:#aa4520}</style>
<h1>EXP-002.2　填写空间对照</h1>左侧为原行高，右侧为优化行高。试填数据均为合成样例，点击图片打开原尺寸打印 PDF。<nav>'''+''.join(f'<a href="#t{k}">{k}</a>' for k in plan)+'</nav>']
def render(mode,k):
 with pdf.PdfDocument(f'preview/{mode}-{k}.pdf') as doc:
  pages=[page.render(scale=1.7).to_pil().convert('RGB') for page in doc]
  im=Image.new('RGB',(pages[0].width,sum(a.height+8 for a in pages)),'#cde1e5')
  y=0
  for page in pages:im.paste(page,(0,y));y+=page.height+8
  im.save(f'comparison/{mode}-{k}.png')
for k,p in plan.items():
 d=checks[k]
 assert all(v['ok'] and all(v['page_text']) and not v['overlap'] and not v['outside'] for v in d.values())
 before=dict(d['before']['risk']);after=dict(d['filled']['risk'])
 growth=[round((b/a-1)*100,1) for a,b in zip(d['original']['growth'],d['optimized']['growth'])]
 delta={a['row']:round(a['new']-a['old'],2) for a in p['adjust']}
 for ref,field,span,h,goal in p['regions']:
  fields.append([k,ref,field,'-'.join(map(str,span)),h,round(h+sum(delta.get(r,0) for r in span),2),p['values'][ref],before.get(ref,''),after.get(ref,'')])
 for a in p['adjust']:
  row=a['row'];risk='、'.join(ref for ref in after if int(re.search(r'\d+',ref)[0])==row)
  reason='多行签署或日期留白' if any(w in a['fields'] for w in ['签字','日期']) else '记录换行或连续书写空间' if '记录' in a['fields'] else '单位长名称及同排容量' if '施工单位' in a['fields'] else '基础信息填写余量'
  if a['limit']:reason+='，受单页高度限制'
  adj.append([k,p['sheet'],a['page'],row,a['old'],a['new'],delta[row],a['fields'],reason,'待复核 '+risk if risk else '保持原高，未达建议空间' if not delta[row] else '自动验证通过'])
 count=sum(v>0 for v in delta.values())
 status.append([k,count,len(p['values']),len(before),len(after),'、'.join(after),d['filled']['pages'],' / '.join(map(str,growth)),'待人工复核' if after else '自动验证通过'])
 html.append(f'<section id="t{k}"><h2>表{k}　{count} 行加高</h2><a href="optimized/{k}.xlsx">空白模板</a><a href="filled/{k}.xlsx">试填副本</a>边线风险 {len(before)} → {len(after)}　<strong>{"、".join(after)}</strong>')
 for pair in [('before','filled'),('original','optimized')]:
  html.append(('<details><summary>查看空白版对照</summary>' if pair[0]=='original' else '')+'<article>')
  for mode,title in zip(pair,['调整前','调整后']):
   render(mode,k)
   html.append(f'<div><h3>{title}</h3><a href="preview/{mode}-{k}.pdf"><img loading="lazy" src="comparison/{mode}-{k}.png"></a></div>')
  html.append('</article>'+('</details>' if pair[0]=='original' else ''))
 html.append('</section>')
Path('index.html').write_text('\n'.join(html),encoding='utf8')
csvwrite('rows.csv','表号 工作表 打印页 行号 原高pt 现高pt 增量pt 业务字段 原因 验证结果',adj)
csvwrite('fields.csv','表号 地址 字段 跨行 原有效高度pt 现有效高度pt 模拟值 原风险间距pt 现风险间距pt',fields)
csvwrite('verification.csv','表号 加高行 试填格 原风险数 现风险数 待复核位置 页数 各页表体高宽比增幅% 状态',status)
for mode,title in [('optimized','空白模板'),('filled','模拟填写')]:
 with ZipFile('EXP-002.2-'+title+'.zip','w',zipfile.ZIP_DEFLATED) as z:
  for k in plan:z.write(mode+'/'+k+'.xlsx',title+'-'+model[k][0]['layout'][0]['s'].replace('  ',' ')+'.xlsx')
 with ZipFile('EXP-002.2-'+title+'.zip') as z:assert not z.testzip() and len(z.namelist())==12
print([sum(a[i] for a in status) for i in (1,2,3,4,6)])

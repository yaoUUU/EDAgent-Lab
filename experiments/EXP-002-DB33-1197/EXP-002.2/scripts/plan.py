from pathlib import Path
import json,sys,re,math
sys.path.insert(0,'../../../tools')
import forms
from openpyxl.utils import get_column_letter
data=json.loads(Path('../improved/model.json').read_text(encoding='utf8'))
assert set(data)==set(Path('../inventory/sample.txt').read_text().split())
plan={}
for k,(t,) in data.items():
 path=Path('original',k+'.xlsx')
 assert forms.digest(path)==forms.digest(Path('../improved/output')/path.name)
 book=forms.inspect_book(path);sheet=book['sheets'][0]
 h={int(i):x for i,x in sheet['heights'].items()}
 L=t['layout'];norm=forms.norm
 addr=lambda c:get_column_letter(c['i']+1)+str(c['j']+1)
 requests={};values={};regions=[]
 def want(c,role,value,goal,priority):
  r=c['j']+1;span=list(range(r,c['q']+1));ref=addr(c)
  assert ref not in values and sheet['values'].get(ref,'')==c['s']
  values[ref]=value
  orig=sum(h[i] for i in span)
  regions.append([ref,role,span,orig,goal])
  if goal>orig+0.8:
   assert len(span)==1
   requests.setdefault(r,[]).append((priority,role,goal))
 info={'单位（子单位）工程名称':('滨江科创园一期综合楼',27,1),'施工单位':('浙江海澜城市建设工程集团有限公司',29,0),'项目负责人':('李明',17,2),'检验批容量':('30处',18,2),'检验批部位':('二区基础',21,2),'施工依据':('专项施工方案',18,3),'验收依据':('设计文件及验收标准',18,3)}
 row=lambda j:sorted([c for c in L if c['j']==j],key=lambda c:c['i'])
 for c in L:
  s=norm(c['s'])
  if s in info:
   d=next(a for a in row(c['j']) if a['i']==c['p'] and not a['s'])
   want(d,s,*info[s])
  if s=='年月日':want(c,'日期','2026 年  6 月  8 日',17,4)
  if '专业工长或施工员：' in s or '项目专业质量检查员：' in s:
   v=c['s'].replace('施工员：','施工员：陈峰').replace('检查员：','检查员：王宁')
   if '施工员' in v:v='检查结果符合要求\n'+v
   want(c,'施工检查及签字',v,42 if v.count('\n')==2 else 30 if '\n' in v else 17,1)
  if '专业监理工程师或建设单位专业工程师：' in s:
   want(c,'监理验收结论及签字','同意验收\n'+c['s']+'周晨',29,1)
 header=next(c for c in L if norm(c['s'])=='检查记录')
 end=min(c['j'] for c in L if norm(c['s'])=='施工单位检查结果')
 first=header['q']
 labels=''.join(norm(c['s']) for c in row(first))
 measured=next(v for word,v in [('轴线','3、4、5 mm'),('混凝土强度','32、33、34 MPa'),('水泥用量','52、53、51 kg'),('井、滤管','材质核对'),('标高','-3、-5、-6 mm'),('锚杆','85、86、88 kN'),('桩长','12、13、12 m'),('承载力','181、185、183 kPa')] if word in labels)
 if '静压桩' in t['layout'][0]['s']:measured='385、390 kN'
 for j in range(first,end):
  slots=[c for c in row(j) if not c['s'] and c['i']>=header['i']-2]
  # Classify by physical intersection, including shifted continuation grids.
  for c in slots:
   if t['X'][c['p']]-t['X'][c['i']]<26:continue
   x=(t['X'][c['i']]+t['X'][c['p']])/2
   if x<t['X'][header['i']]:
    want(c,'抽样数量','3/3',17,4)
   elif x<t['X'][header['p']]:
    v=measured+'\n现场复核' if j==first else ('21%、22%、23%\n现场复核' if '滤管' in labels else '复核记录\n符合要求') if j==first+1 else '已复核'
    if 'kPa' in v and len(v)>16:v='181、185 kPa\n现场复核'
    width=t['X'][c['p']]-t['X'][c['i']]
    target=40 if width<60 and 'mm' in v and '\n' in v else 29 if '\n' in v or width<31 else 19.5
    want(c,'实测及检查记录' if j==first else '检查记录',v,target,1 if '\n' in v else 3)
   else:want(c,'检查结果','合格',18,4)
 assert all(any(r[1]==s for r in regions) for s in [*info,'日期','监理验收结论及签字','实测及检查记录'])
 adj=[];bounds=[0,*sheet['breaks'],sheet['rows']]
 for page,(start,stop) in enumerate(zip(bounds,bounds[1:]),1):
  total=sum(h[i] for i in range(start+1,stop+1))
  room=min(714-total,total*.135)
  rows=[i for i in requests if start<i<=stop]
  inc=dict.fromkeys(rows,0)
  for level in range(5):
   while room>=.75:
    candidates=[i for i in rows if any(p<=level and h[i]+inc[i]+.4<goal for p,_,goal in requests[i])]
    if not candidates:break
    i=min(candidates,key=lambda i:h[i]+inc[i])
    inc[i]+=.75;room-=.75
  for i in sorted(rows):
   fields='、'.join(dict.fromkeys(s for _,s,_ in requests[i]))
   goal=max(q for _,_,q in requests[i])
   adj.append(dict(row=i,old=h[i],new=round(h[i]+inc[i],2),page=page,fields=fields,goal=goal,limit=h[i]+inc[i]<goal-.8))
 plan[k]=dict(sha=book['sha256'],sheet=sheet['name'],adjust=adj,values=values,regions=regions)
 print(k,len(values),len(adj),[a['row'] for a in adj if a['limit']],[(r[0],r[1]) for r in regions if '实测' in r[1]])
Path('logs/plan.json').write_text(json.dumps(plan,ensure_ascii=False,indent=1),encoding='utf8')




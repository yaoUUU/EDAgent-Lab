from pathlib import Path
import json,csv,re
def read(f):return json.loads(Path(f).read_text(encoding='utf8'))
def save(f,d):Path(f).write_text(json.dumps(d,ensure_ascii=False),encoding='utf8')
def csvout(f,header,rows):
 with open(f,'w',encoding='utf-8-sig',newline='') as h:
  w=csv.writer(h);w.writerow(header.split());w.writerows(rows)
def raw(n):return read(f'inventory/raw/{n}.json')
def catalog():
 P=read('inventory/scan.json')['pages'];groups=[];ledger=[];pending=None
 for p in P:
  n=p['page'];cs,tabs,lines=raw(n);ids=[]
  assert len(tabs)==len(p['tables'])
  for j,t in enumerate(tabs):
   x,a,r,b=t['box']
   captions=[(y,s) for y,s in lines if 0<a-y<74 and re.match(r'^表\s*[A0-9]',s)]
   if captions or pending:
    y,title=captions[-1] if captions else pending
    m=re.match(r'^表\s*([A0-9.\-]+)\s*(.*)',title)
    k,name=m.groups()
    code=next((s for u,s in lines if a-33<u<a and '编号：' in s),'')
    if code:code=''.join(c[3] for c in sorted(cs,key=lambda c:c[0]) if a-22<c[2]<a).split('编号：')[-1];code='编号：'+code
    g=dict(k=k,name=name,code=code,head=n-bool(pending),parts=[],biz=bool(code))
    groups.append(g);pending=None
   g=groups[-1];g['parts'].append([n,j]);ids.append(g['k'])
  if lines and not tabs:
   for y,s in lines:
    if re.match(r'^表\s*\d+\.',s) and y>600:pending=(y,s)
  ledger.append([n,p['text'].splitlines()[-1] if p['text'] else '',len(tabs),' '.join(ids),p['edges'],p['text'][:25].replace('\n',' ')])
 assert not pending
 selected=Path('inventory/sample.txt').read_text().split()
 rows=[]
 for g in groups:
  k=g['k'];biz=g['biz'];start=g['head'];end=g['parts'][-1][0];pg=lambda off:str(start-off) if start==end else f'{start-off}–{end-off}'
  kind='工程验收记录' if biz else '条文说明性表格' if start>=164 else '编号分类' if start<17 else '参数及质量标准'
  basis='编号栏、施工检查及验收签署' if biz else '查用数值或分类，无项目签署区'
  rows.append([k,g['name'],g['code'],pg(0),pg(10),kind,'是' if end>start else '否','无题续页' if len(g['parts'])>1 else '否','高' if len(g['parts'])>1 or len(raw(end)[1][g['parts'][0][1]]['cells'])>90 else '中','是' if biz else '否',basis,'样本' if biz and k in selected else '留出' if biz else '排除'])
 csvout('inventory/tables.csv','原表号 名称 编号 物理页 印刷页 类型 跨页 续表 复杂度 业务候选 依据 EXP-002.1',rows)
 csvout('inventory/pages.csv','PDF页 页脚候选 线框表数 所属表号 边段数 开头',ledger)
 save('inventory/groups.json',groups)
 print(len(groups),sum(g['biz'] for g in groups),sum(len(g['parts']) for g in groups))
 for g in groups:
  if g['biz'] and ('□' not in g['code'] or '检查用表' not in g['name']) or not g['name'] or g['name'].endswith('检查用表') and not g['biz']:print(g)
if __name__=='__main__':catalog()



"""EXP-001 only. Adjudicated table types and page associations for the release PDF."""
import csv,json,re
from pathlib import Path
grid=json.loads(Path('intermediate/grid.json').read_text(encoding='utf8'))
extra={'3.0.9':('检验批最小抽样数量',[11],'参数对照表格','检验批容量与最小抽样数对照，无签署区'),'A':('建筑工程的分部工程',list(range(28,34)),'分类对照表格','附录A分部、子分部、分项名称和代码，后页沿用列结构'),'B':('室外工程的划分',[34],'分类对照表格','附录B室外工程各层级划分，无填写栏'),'C.0.1-1':('一般项目正常检验一次抽样',[35],'参数对照表格','附录C一次抽样判定数查表'),'C.0.1-2':('一般项目正常检验二次抽样判定',[35],'参数对照表格','附录C二次抽样判定数及表注')}
criteria=['检查记录 自检结果、检查结论及双方签字','验收记录 主控与一般项目、抽样、检查结果与验收结论','验收记录 检验批明细、施工检查及监理验收','验收记录 分项汇总、验收结论、五方签名及表注','验收记录 综合验收结论、五方公章及授权表注','检查记录 资料份数、核查意见、核查人和结论','检查记录 核查与抽查、责任人签字及日期','检查记录 抽查点数、质量评价与结论','检查记录 自复记录、复核意见及责任人','验收记录 隐蔽部位、质量要求、图像编号与验收结论','资料填写 两处图像粘贴和图名栏、责任人签字','附件表格 追溯编号、事项说明、检查及验收签字']
rows=[]
def span(a):return str(a[0]) if len(a)==1 else f'{a[0]}–{a[-1]}'
for k in [*list(grid)[:1],'3.0.9',*list(grid)[1:],'A','B','C.0.1-1','C.0.1-2']:
 if k in grid:
  a=grid[k];pages=[p['page'] for p in a]
  title=re.sub(r'\s+','',a[0]['head'][0][1])[len(k)+1:]
  code=a[0]['head'][1][1].split('：')[1].split()[0]
  kind,why=criteria[list(grid).index(k)].split()
  kind='工程'+kind+'表格' if kind!='附件表格' else kind
 else:
  title,pages,kind,why=extra[k];code=''
 cross=len(pages)>1
 rows.append(['表'+k,title,code,span(pages),span([p-5 for p in pages]),kind,'是' if cross else '否','是，明示续表' if k=='5.0.8-2' else '是，未另标题' if cross else '否','高' if cross or k in ['5.0.8-1','5.0.9-3'] else '中' if k in grid or k=='C.0.1-2' else '低','是' if k in grid else '否',why,k+'.xlsx' if k in grid else ''])
with open('inventory/tables.csv','w',newline='',encoding='utf-8-sig') as f:
 w=csv.writer(f);w.writerow('表格编号 表格名称 原表编号栏 PDF物理页码 规范印刷页码 表格类型 是否跨页 是否存在续表 复杂程度 是否制作Excel 判断依据 文件'.split());w.writerows(rows)
with open('inventory/pages.csv','w',newline='',encoding='utf-8-sig') as f:
 w=csv.writer(f);w.writerow(['PDF页','印刷页','表号与关系','识别说明'])
 for n in range(1,50):
  ids=[]
  for row in rows:
   p=list(map(int,row[3].split('–')))
   if p[0]<=n<=p[-1]:ids.append(row[0]+('（续）' if n>p[0] else ''))
  w.writerow([n,(['封面','I','II','III','IV'][n-1] if n<=5 else n-5),'、'.join(ids), '表体或续页' if ids else '图4.0.9为编号示意图' if n==12 else '条文说明，无独立表体' if n>=37 else '无独立表体'])


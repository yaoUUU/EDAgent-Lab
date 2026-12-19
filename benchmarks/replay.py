"""Experiment adapters only. Run against immutable inputs."""
import json,sys,csv
from pathlib import Path
BASE=Path(__file__).resolve().parent
ROOT=BASE.parent
sys.path.insert(0,str(ROOT))
from tools import forms,space

E1=ROOT/'experiments/EXP-001-DB33-1192'
E2=ROOT/'experiments/EXP-002-DB33-1197/EXP-002.2'
FIX=BASE/'exp0022'
def read(path): return json.loads(path.read_text(encoding='utf8'))
def save(path,data): path.write_text(json.dumps(data,indent=2,ensure_ascii=False),encoding='utf8')
def config(path,sha,plan=None):
    sheets={}
    for s in forms.inspect_book(path)['sheets']:
        fields=[]
        if plan:
            cuts=[0,*s['breaks'],s['rows']]
            totals=[sum(s['heights'][str(i)] for i in range(a+1,b+1)) for a,b in zip(cuts,cuts[1:])]
            budgets=[max(0,min(714-t,t*.135)) for t in totals]
            for ref,role,span,h,target in plan['regions']:
                value=plan['values'][ref]
                priority=3
                if role=='施工单位':priority=0
                elif '签字' in role or '工程名称' in role or '\n' in value:priority=1
                elif role in ['项目负责人','检验批容量','检验批部位']:priority=2
                elif role in ['抽样数量','检查结果','日期']:priority=4
                fields.append(dict(ref=ref,role=role,target=target,sample=value,priority=priority,existing=s['values'].get(ref,'')))
        else:
            budgets=[0]*(len(s['breaks'])+1)
            for ref,value in s['values'].items():
                label=forms.norm(value)
                if label in ('工程名称','单位(子单位)工程名称','图名','复核部位'):
                    if label=='复核部位':
                        col,row,_,end=space.region(s,ref)
                        pos=dict(ref=space.get_column_letter(col)+str(end+1))
                    elif label=='图名':
                        _,row,end,_=space.region(s,ref)
                        pos=dict(ref=space.get_column_letter(end+1)+str(row))
                    else:pos=dict(right_of=label)
                    sample={'图名':'基础验槽照片','复核部位':'二区基础'}.get(label,'滨江科创园一期综合楼')
                    fields.append(dict(**pos,role=label,sample=sample,target=27,priority=1))
        sheets[s['name']]=dict(fields=fields,budgets=budgets,step=.75,tolerance=.8)
    return dict(sha256=sha,sheets=sheets)

def jobs():
    for k,g in read(BASE/'exp001.json').items():
        source=E1/'output-r3'/(k+'.xlsx')
        yield '001',k,source,source,g,config(source,g['sha256'])
    plans=read(E2/'logs/plan.json')
    for k,g in read(FIX/'manifest.json').items():
        source=FIX/'original'/(k+'.xlsx')
        yield '0022',k,source,FIX/'accepted'/(k+'.xlsx'),g,config(source,g['original'],plans[k])

def replay(out):
    out.mkdir(parents=True,exist_ok=False)
    for group,k,source,standard,g,policy in jobs():
        dest=out/(group+'-'+k)
        result=space.run(source,policy,dest)
        save(dest/'policy.json',policy)
        actual=forms.inspect_book(dest/'optimized.xlsx')
        ref=forms.inspect_book(standard)
        assert ref['sha256']==g.get('accepted',g.get('sha256'))
        assert actual['sheets']==ref['sheets'],k
        if group=='001':
            assert forms.check(actual,g['rules'])['ok']
        else:
            for mode in ('before','filled'):
                assert forms.inspect_book(dest/(mode+'.xlsx'))['sheets']==forms.inspect_book(E2/mode/(k+'.xlsx'))['sheets']
        print(group,k,sum(len(t['changes']) for t in result['sheets']))

if __name__=='__main__': replay(Path(sys.argv[1]))


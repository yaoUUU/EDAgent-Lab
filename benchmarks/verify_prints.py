"""Compare real Excel reprints. Reuse prior risk observations only for identical images."""
from replay import *
from zipfile import ZipFile
from tools.clearance import measure

def verify(out):
    rows=[]
    changed=[]
    details={}
    risks=read(E2/'logs/verification.json')
    model=read(E2.parent/'improved/model.json')
    old_rows=list(csv.DictReader((E2/'rows.csv').read_text(encoding='utf-8-sig').splitlines()))
    for group,k,source,standard,g,policy in jobs():
        d=out/(group+'-'+k)
        plan=read(d/'plan.json')
        a=forms.inspect_book(source)
        b=forms.inspect_book(d/'optimized.xlsx')
        assert b['sheets']==forms.inspect_book(standard)['sheets']
        with ZipFile(standard) as ref,ZipFile(d/'optimized.xlsx') as actual:
            assert set(ref.namelist())==set(actual.namelist())
            for part in ref.namelist():
                assert ref.read(part)==actual.read(part),(k,part)
        result=details[d.name]={}
        for mode in ['optimized','before','filled']:
            if group=='001':
                reference=E1/'preview'/(k+'.pdf') if mode=='optimized' else d/'before.pdf' if mode=='filled' else None
            else:
                reference=E2/'preview'/f'{mode}-{k}.pdf'
                if mode=='filled':assert forms.digest(reference)==g['filled_pdf']
            book=forms.inspect_book(d/(mode+'.xlsx'))
            result[mode]=forms.print_check(book,d/(mode+'.pdf'),g['pages'],reference,True)
            if not result[mode]['ok']:print(d.name,mode,result[mode])
        ok=all(v['ok'] for v in result.values())
        if group=='0022':
            s=plan['sheets'][0]
            grid={s['name']:{key:model[k][0][key] for key in ('X','frame')}}
            save(d/'grid.json',grid)
            for mode in ('before','filled'):
                tests=measure(d/(mode+'.xlsx'),d/(mode+'.pdf'),plan,grid,.5)
                save(d/(mode+'-gaps.json'),tests)
                assert all(t['text_match'] and not t['overlap'] for t in tests)
                assert {t['ref']:t['gap'] for t in tests if t['review']}==dict(risks[k][mode]['risk']),k
            for r,h in s['changes'].items():
                record=next(x for x in old_rows if x['表号']==k and x['行号']==r)
                old=a['sheets'][0]['heights'][r]
                assert float(record['原高pt'])==old and float(record['现高pt'])==h
                cells='、'.join(f['ref']+' '+f['role'] for f in s['fields'] if f['start']<=int(r)<=f['end'])
                changed.append([k,s['name'],r,cells,old,h,round(h-old,2),record['原因']])
            note='、'.join(r for r,gap in risks[k]['filled']['risk']) if ok else '重新核查'
            status='人工通过，保留历史提示' if note else '人工通过'
        else:
            note='仅试填代表字段，完整业务空间待人工复核'
            status='历史机器基线'
        rows.append([group,k,g['pages'],sum(len(s['fields']) for s in plan['sheets']),
                     '通过' if ok else '差异待查',status,note])
    save(out/'print.json',details)
    for name,header,data in [('results','组 表号 页数 试填格 回归 验收范围 填写空间复核',rows),
                             ('changes','表号 工作表 行 试填地址及字段 原高pt 现高pt 增幅pt 原因',changed)]:
        with (out/(name+'.csv')).open('w',encoding='utf-8-sig',newline='') as f:
            w=csv.writer(f);w.writerow(header.split());w.writerows(data)
    print(len(rows),len(changed),sum(x[3] for x in rows))
    assert len(rows)==24 and len(changed)==90 and all(x[4]=='通过' for x in rows)

if __name__=='__main__':verify(Path(sys.argv[1]))


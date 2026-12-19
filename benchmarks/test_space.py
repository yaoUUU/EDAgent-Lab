import unittest
import tempfile
from replay import jobs, forms, space, FIX, read, E2


class SpaceTests(unittest.TestCase):
    def test_accepted_replay(self):
        manifest=read(FIX/'manifest.json')
        self.assertEqual(len(manifest),12)
        changes=0
        with tempfile.TemporaryDirectory() as tmp:
            for group,key,source,standard,g,policy in jobs():
                with self.subTest(key=key):
                    target=space.Path(tmp)/key
                    report=space.run(source,policy,target)
                    reference=forms.inspect_book(standard)
                    self.assertEqual(reference['sha256'],g.get('accepted',g.get('sha256')))
                    self.assertEqual(forms.inspect_book(target/'optimized.xlsx')['sheets'],reference['sheets'])
                    if group=='0022':
                        self.assertEqual(forms.digest(E2/'optimized'/(key+'.xlsx')),g['accepted'])
                        changes+=len(report['sheets'][0]['changes'])
                    else:
                        self.assertTrue(all(not s['changes'] for s in report['sheets']))
        self.assertEqual(changes,90)

    def test_shared_budget_and_merge(self):
        s=dict(name='测试',rows=3,cols=2,values={'A1':'单位'},merges=['A2:A3'],
               heights={'1':14,'2':13,'3':12},breaks=[1])
        fields=[dict(role='单位',right_of='单位',sample='示例',target=21,priority=0),
                dict(role='意见',ref='A2',sample='复核',target=35,priority=1)]
        policy=dict(step=1,tolerance=0,budgets=[4,15],fields=fields)
        p=space.plan_sheet(s,policy)
        self.assertEqual(p['changes'],{'1':18})
        self.assertEqual(p['fields'][1]['old'],25)
        self.assertTrue(all(f['review'] for f in p['fields']))
        for field in [dict(fields[1],ref='A3'),dict(fields[1],ref='A1'),dict(fields[0],right_of='无')]:
            with self.assertRaises(ValueError):
                space.plan_sheet(s,dict(policy,fields=[field]))
        with self.assertRaises(ValueError):
            space.plan_sheet(s,dict(policy,budgets=[-1,1]))

    def test_reject_existing_destination_and_wrong_input(self):
        _,_,src,_,_,config=next(jobs())
        with self.assertRaises(ValueError):
            space.run(src,dict(config,sha256='0'*64))
        with tempfile.TemporaryDirectory() as tmp:
            with self.assertRaises(FileExistsError):
                space.run(src,config,space.Path(tmp))

    def test_print_reject_wrong_reference(self):
        k=next(iter(read(FIX/'manifest.json')))
        book=forms.inspect_book(FIX/'accepted'/(k+'.xlsx'))
        check=forms.print_check(book,E2/'preview'/f'optimized-{k}.pdf',
                                reference=E2/'preview'/f'filled-{k}.pdf',strict_breaks=True)
        self.assertTrue(check['page_text'])
        self.assertFalse(check['ok'])
        self.assertTrue(check['different_pages'])


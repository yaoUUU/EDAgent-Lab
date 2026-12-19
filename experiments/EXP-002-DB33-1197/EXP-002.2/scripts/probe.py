from pathlib import Path
import json,sys,pdfplumber
from collections import Counter
sys.path.insert(0,'../../../tools')
import forms
plan=json.loads(Path('logs/plan.json').read_text(encoding='utf8'))
for k,p in plan.items():
 for mode in ['original','optimized','before','filled']:
  w=forms.inspect_book(Path(mode,k+'.xlsx'));s=w['sheets'][0]
  path=Path('preview',mode+'-'+k+'.pdf')
  d=forms.print_check(w,path,len(s['breaks'])+1)
  if not d['ok']:print(k,mode,d['pages'],d['missing'],d['extra'])

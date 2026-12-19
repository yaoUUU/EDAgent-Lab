# Retain the original Excel package including rich text and printer settings.
from zipfile import ZipFile
from pathlib import Path
from xml.etree import ElementTree as ET
from xml.sax.saxutils import escape
import json,re,copy
sheet='xl/worksheets/sheet1.xml'
for k,p in json.loads(Path('logs/plan.json').read_text(encoding='utf8')).items():
 name=k+'.xlsx'
 with ZipFile('logs/'+name) as draft:
  root=ET.fromstring(draft.read(sheet))
  heights={int(a.get('r')):round(float(a.get('ht')),2) for a in root.findall('.//{*}row')}
  values={c.get('r'):c.findtext('{*}v') for c in root.findall('.//{*}c') if c.get('r') in p['values']}
  assert values==p['values']
 with ZipFile('original/'+name) as src:
  x=src.read(sheet).decode()
  y=x
  for a in p['adjust']:
   i=a['row']
   assert heights[i]==a['new']
   if a['old']==a['new']:continue
   y,n=re.subn(fr'(<row r="{i}" [^>]*?ht=")[^"]+',lambda m:m[1]+str(heights[i]),y)
   assert n==1
  for mode,s in [('optimized',y),('before',x),('filled',y)]:
   if mode!='optimized':
    for ref,v in values.items():
     s,n=re.subn(fr'<c r="{ref}" s="(\d+)"(?: t="s")?(?:/>|><v>\d+</v></c>)',lambda m:f'<c r="{ref}" s="{m[1]}" t="inlineStr"><is><t xml:space="preserve">{escape(v)}</t></is></c>',s)
     assert n==1,ref
   with ZipFile(mode+'/'+name,'w') as dst:
    for info in src.infolist():
     dst.writestr(copy.copy(info),s.encode() if info.filename==sheet else src.read(info.filename))


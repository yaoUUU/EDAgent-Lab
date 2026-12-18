import pdfplumber as p,glob,re,json
d=p.open(glob.glob('source/*.pdf')[0])
with open('intermediate/text.txt','w',encoding='utf8') as f:
 for i,a in enumerate(d.pages,1):
  t=a.extract_text();print('===',i,t,sep='\n',file=f)
  print(i,len(a.edges),t[:19].replace('\n',' '),','.join(x for x in t.splitlines() if re.match(r'^(续?表\s*[0-9A-Z]|编号)',x))[:100],t.splitlines()[-1][-5:])
  if len(a.edges)>15:
   json.dump([a.chars,a.edges],open(f'intermediate/{i}.json','w'),default=str)
  a.close()

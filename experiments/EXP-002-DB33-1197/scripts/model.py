from catalog import *
import sys,math,statistics as st,traceback
sys.path.insert(0,'../../tools')
import layout
from collections import Counter
def lines(cs):
 rows=[]
 for c in sorted(cs,key=lambda c:c[2]):
  if not rows or c[2]-rows[-1][0][2]>3.4:rows.append([])
  rows[-1].append(c)
 out=[]
 for row in rows:
  row.sort(key=lambda c:c[0]);s='';last=None
  for l,r,y,ch,sz in row:
   if last is not None:s+=' '*max(0,round((l-last)/4.5))
   s+=ch;last=r
  out.append((st.mean(c[2] for c in row),s,row[0][0],row[-1][1],st.median(c[4] for c in row)))
 return out
def norm(s):return ''.join(s.split())
def part(g,u,fix):
 n,ix=g['parts'][u];cs,tabs,ls=raw(n);tab=tabs[ix];x,y,r,b=tab['box'];cells=tab['cells'];A=[]
 def add(l,t,h,v,s='',align='center',size=9,edges='LRTB',bold=False):
  A.append([l,t,h,v,s,align,size,edges,bold])
 if fix:cells,x=repair(cells,cs,x,y,r,b);ls=notes(ls)
 ref=''
 if not u:
  s='表'+g['k']+'  '+g['name'];add(x,y-42,r,y-18,s,'center',10.5,'',True);add(x,y-18,r,y,g['code'],'right',10,'')
  ref+=s+g['code']
 ref+=''.join(c[3] for c in cs if x<=(c[0]+c[1])/2<r and y<=c[2]<b)
 for l,t,h,v in cells:
  chars=[c for c in cs if l<=(c[0]+c[1])/2<h and t<=c[2]<v]
  rows=lines(chars)
  text='\n'.join(a[1] for a in rows)
  if fix and special(A,add,rows,chars,l,t,h,v):continue
  align='left' if rows and rows[0][2]-l<8 and h-l>100 and h-rows[0][3]>16 else 'center'
  add(l,t,h,v,text,align,st.median(c[4] for c in chars) if chars else 9)
 if u==len(g['parts'])-1:
  tail=[(a,s) for a,s in ls if b-1<a<735]
  if tail and tail[0][1].startswith('注'):
   for j,(a,s) in enumerate(tail):
    if j and (a-tail[j-1][0]>18 or re.match(r'^(表|\d+\.)',s)):break
    if j and s.isdigit() and len(s)==1:break
    add(x,b+j*17,r,b+j*17+17,s,'left',9,'');ref+=s
 def axis(i):
  vals=[]
  for val in sorted(set(v for a in A for v in [a[i],a[i+2]])):
   if not vals or val-vals[-1]>1:vals.append(val)
  return vals
 X=axis(0);Y=axis(1);L=[]
 def idx(ax,v):return min(range(len(ax)),key=lambda i:abs(v-ax[i]))
 for l,t,h,v,s,align,size,edges,bold in A:
  width=max(sum(.5 if ord(c)<128 else 1 for c in line) for line in s.split('\n'))
  size=max(6,math.floor(2*min(size,(h-l-3)/max(width,1),(v-t)/len(s.split('\n'))/1.27)+.1)/2)
  L.append(dict(i=idx(X,l),p=idx(X,h),j=idx(Y,t),q=idx(Y,v),s=s,align=align,size=size,bold=bold,edges=dict.fromkeys(edges,'thin'),page=n))
  if fix:style(L[-1],l,t,h,v,n)
 assert Counter(norm(ref))==Counter(norm(''.join(c['s'] for c in L))),(n,ref[:25])
 return dict(X=X,Y=Y,layout=L,ref=ref)
def run(stage):
 dest=Path(stage)
 for name in ['output','preview','base','checks']:(dest/name).mkdir(exist_ok=True)
 D={};fails=[]
 for g in read('inventory/groups.json'):
  if not g['biz'] or g['k'] not in Path('inventory/sample.txt').read_text().split():continue
  k=g['k']
  try:
   parts=[part(g,i,stage=='improved') for i in range(len(g['parts']))]
   t=layout.join(parts,1.45,True,True)
   t.update(zoom=98,name='表'+k,offset=0,ref=''.join(p['ref'] for p in parts))
   if t['Y'][-1]<707:t['breaks']=[]
   if stage=='improved':improve(t,g)
   D[k]=[t]
  except Exception as e:
   fails.append([k,str(e)]);traceback.print_exc()
 save(dest/'model.json',D);save(dest/'fail.json',fails);print(len(D),fails)
if __name__=='__main__':run(sys.argv[1])



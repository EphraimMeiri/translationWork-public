"""python3 tools/check.py BOOK [NAME...] : notes, page marks and brackets of BOOK/he/NAME.md"""
import re,sys,os
d=os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),sys.argv[1],'he')
R=dict(I=1,V=5,X=10,L=50)
def num(x):
    if x.isdigit(): return int(x)
    v=[R[c] for c in x]; return sum(-a if i+1<len(v) and v[i+1]>a else a for i,a in enumerate(v))
names=sys.argv[2:] or sorted(f[:-3] for f in os.listdir(d) if f.endswith('.md') and not f.endswith('.doubts.md'))
bad=0
for n in names:
    s=open(f'{d}/{n}.md',encoding='utf8').read(); e=[]
    defs=re.findall(r'^\[\^([\w-]+)\]:',s,re.M); body=re.sub(r'^\[\^[\w-]+\]:.*$','',s,flags=re.M); refs=re.findall(r'\[\^([\w-]+)\]',body)
    if set(refs)-set(defs): e.append(f'no definition {sorted(set(refs)-set(defs))}')
    if set(defs)-set(refs): e.append(f'never called {sorted(set(defs)-set(refs))}')
    if len(set(defs))<len(defs): e.append('defined twice')
    last={}
    for r in dict.fromkeys(refs):
        a,_,k=r.rpartition('-')
        if k.isdigit():
            if int(k)!=last.get(a,0)+1: e.append(f'order: {r} after {last.get(a,0)}')
            last[a]=int(k)
    pg=re.findall(r'<!-- p\. (\w+) -->',s); v=[num(x) for x in pg]
    for i in range(1,len(v)):
        if v[i]!=v[i-1]+1 and pg[i].isdigit()==pg[i-1].isdigit(): e.append(f'pages {pg[i-1]} -> {pg[i]}')
    for a,b in ('«»','[]','()','„“'):
        if s.count(a)!=s.count(b): e.append(f'{a}{b} {s.count(a)}/{s.count(b)}')
    print(n,'notes',len(defs),'pages',pg[:1],pg[-1:],'OK' if not e else 'CHECK: '+'; '.join(e)); bad+=bool(e)
sys.exit(bad>0)

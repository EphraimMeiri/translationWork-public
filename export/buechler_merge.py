# joins the three checked parts of Büchler, Todesstrafen, into one text
import re
R='periodicals/buechler-todesstrafen/'
a1,a,b=[open(R+f'review/{n}.md',encoding='utf8').read() for n in ('a1','a2a','a2b')]
# second instalment: running title of the print dropped, page mark kept
a,n=re.subn(r'(<!-- p\. 664 -->)\s*# [^\n]+\n+מאת [^\n]+\n+\(סוף\)\n+',r'\1\n\n',a,count=1); assert n==1
# notes 683-1 … 684-3 stand in both halves: keep those in b
i=a.index('[^p683-1]:'); defs=a[i:]; a=a[:i].rstrip()
assert set(re.findall(r'(?m)^\[\^([\w-]+)\]:',defs))=={'p683-1','p684-1','p684-2','p684-3'}, re.findall(r'(?m)^\[\^([\w-]+)\]:',defs)
assert a.endswith('אחת'), a[-80:]
s=a1.rstrip()+'\n\n'+a+' '+b.lstrip()
s=re.sub(r'(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)',r'\2\1',s)
calls=re.findall(r'\[\^([\w-]+)\](?!:)',s); d=re.findall(r'(?m)^\[\^([\w-]+)\]:',s)
assert sorted(calls)==sorted(d) and len(set(d))==len(d), set(calls)^set(d)
pp=[int(x) for x in re.findall(r'<!-- p\. (\d+) -->',s)]; assert pp==[*range(539,563),*range(664,707)], pp
open(R+'buechler-todesstrafen.he.md','w',encoding='utf8').write(s); print(len(d),'notes',len(pp),'pages',len(s.split()),'words')

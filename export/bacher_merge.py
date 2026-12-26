"""one spelling, one note position, no doubled page marks -> bacher-bab/tmp/m1..7.md; prints what changed"""
import re,os,collections
c=collections.Counter(); seen=set()
for i in range(1,8):
    r=f'bacher-bab/review/b{i}.md'; done=os.path.exists(f'bacher-bab/review/b{i}.changes.md')
    s=open(r if done else f'bacher-bab/he/b{i}.md',encoding='utf8').read()
    if not done: print('NOT second-read:',i)
    for a,b in ((r'\*\*אפיפניה\*\* \[Epiphania; היא פפוניא שבתלמוד\]','**פפוניא** [Epiphania]'),(r'אנשי אפיפניה','בני פפוניא'),(r'אפיפניה \[Epiphania\]','פפוניא [Epiphania]'),(r'אפיפניה','פפוניא'),(r'(רבה|רבתי|זוטא) ל־(?=[א-ת]{1,3}, )',r'\1 על ')):
        s,n=re.subn(a,b,s); c[a]+=n
    s,n=re.subn(r'([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\*|—|–)',r'\2\1',s); c['note marks moved']+=n
    def pg(m):
        if m[1] in seen: c['doubled page mark '+m[1]]+=1; return ''
        seen.add(m[1]); return m[0]
    s=re.sub(r'<!-- p\. (\w+)[^>]*-->',pg,s)
    open(f'bacher-bab/tmp/m{i}.md','w',encoding='utf8').write(s)
print(dict(c)); miss=[p for p in range(1,152) if str(p) not in seen]; print('missing page marks',miss)

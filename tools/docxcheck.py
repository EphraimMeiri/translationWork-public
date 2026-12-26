"""python3 tools/docxcheck.py FILE.docx LASTPAGE : page numbers, notes, leftover markup"""
import zipfile,re,sys
z=zipfile.ZipFile(sys.argv[1]);d=z.read('word/document.xml').decode();n=z.read('word/footnotes.xml').decode()
tx=lambda x:'\n'.join(''.join(re.findall(r'<w:t(?: [^>]*)?>([^<]*)',p)) for p in x.split('</w:p>'))
D,N=tx(d),tx(n);L=int(sys.argv[2])
pg=[int(x) for x in re.findall(r'\[עמ׳ (\d+)\]',D)]
print('pages',len(pg),pg[:1],pg[-1:],'missing',sorted(set(range(1,L+1))-set(pg)),'out of order',[(a,b) for a,b in zip(pg,pg[1:]) if b<=a],'| notes',len(re.findall('<w:footnote ',n))-2,'refs',d.count('<w:footnoteReference '))
for nm,t in(('body',D),('notes',N)):
    m=re.findall(r'.{0,25}(?:\*\*|\[\^|&lt;|<!--|^#|(?<!\w)\*(?=\w)|\||```).{0,25}',t,re.M);print(nm,'leftover markup',len(m),m[:10])

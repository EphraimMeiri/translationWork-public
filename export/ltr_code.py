"""After build_docx.py: set code blocks (letter figures) in a fixed-width font; Latin/Greek ones run left to right. usage: ltr_code.py FILE.docx"""
import sys,re
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
f=sys.argv[1];d=Document(f);n=[0,0]
for p in d.paragraphs:
    if p.style.name!='Source Code': continue
    heb=bool(re.search('[\u05d0-\u05ea]',p.text));n[heb]+=1;pr=p._p.get_or_add_pPr()
    if not heb:
        for z in pr.findall(qn('w:bidi')): pr.remove(z)
    for z in pr.findall(qn('w:jc')): pr.remove(z)
    p.paragraph_format.keep_together=True
    for r in p._p.iter(qn('w:r')):
        rp=r.get_or_add_rPr()
        if not heb:
            for z in rp.findall(qn('w:rtl')): rp.remove(z)
        for z in rp.findall(qn('w:rFonts')): rp.remove(z)
        rf=OxmlElement('w:rFonts')
        for a in('ascii','hAnsi','cs'): rf.set(qn('w:'+a),'Courier New')
        st=rp.find(qn('w:rStyle')); st.addnext(rf) if st is not None else rp.insert(0,rf)
d.save(f);print('figures: left to right',n[0],'Hebrew',n[1])

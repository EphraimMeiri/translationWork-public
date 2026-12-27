"""Hebrew Markdown sections -> one RTL Word file with real footnotes.
usage: build_docx.py out.docx "title" "author" "source line" a.md b.md ..."""
import sys,re,subprocess,os,copy,tempfile
from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Pt,Cm
out,title,author,source,*files=sys.argv[1:]
FONT='David'; LAT='Times New Roman'
s='\n\n'.join(open(f,encoding='utf8').read().strip() for f in files)
# footnotes that belong to one table page stay on the page as starred notes, so Word's numbers equal the printed ones
if os.environ.get('STAR_PAGE_NOTES'):
    s=re.sub(r'^\[\^(p\d+-\d+)\]:\s*',r'\\* ',s,flags=re.M); s=re.sub(r'\[\^p\d+-\d+\]',r'\\*',s)
s=re.sub(r'(?m)^(\[\^[\w-]+\]:.*)$',lambda m:re.sub(r'<!-- (?:fn\. )?p\. (?:\d+|[IVXLC]+)\b[^>]*-->\s*','',m[1]),s)   # page marks inside notes go; the one in the body stays
seen=set()
def mark(m):
    n=m[1].lstrip('0')
    if n in seen: return ''
    seen.add(n); return f'⟦{n}⟧ '
PG=r'<!-- p\. (\d+|[IVXLC]+)\b[^>]*-->[ \t]*'; W=s.split('<!-- new work -->')   # several works in one file: page numbers begin again
for i,w in enumerate(W): seen.clear(); W[i]=re.sub(PG,mark,w)
s='\n\n'.join(W); s=re.sub(r'<!--.*?-->','',s,flags=re.S)
s=re.sub(r'⟦(\d+|[IVXLC]+)⟧ *\n+(?=[^\n#|⟦\[\\>-])',r'⟦\1⟧ ',s)
s=re.sub(r'(⟦(?:\d+|[IVXLC]+)⟧) *\n+(?=[#|>])',r'\1\n\n',s)   # a heading, table or quotation right after a page mark needs a blank line
# footnote definitions to the end, then rejoin sentences cut by a page break
blocks=re.split(r'\n\s*\n',s); D=[];B=[]
for b in blocks:
    (D if re.match(r'\[\^[\w-]+\]:',b.strip()) or (D and b.startswith('    ') and lastdef) else B).append(b.rstrip()); lastdef=B is not None and (len(D) and D[-1]==b.rstrip())
J=[];joined=0
for b in B:
    m=re.match(r'⟦(?:\d+|[IVXLC]+)⟧ ',b); prev=J[-1] if J else ''
    core=re.sub(r'(\[\^[\w-]+\]|[*\s])+$','',prev)
    if m and prev and not re.match(r'[#|>\-⟦]?[#|>-]|\\\*',prev.split('\n')[-1]) and not re.search(r'[.!?:]["״)\]]*$',core) and not re.match(r'\s*$',core): J[-1]=prev+' '+b; joined+=1
    else: J.append(b)
s='\n\n'.join(J+D); print('joined across pages',joined)
note=os.environ.get('NOTE')
if note:
    h=re.match(r'(?s)((?:⟦(?:\d+|[IVXLC]+)⟧\s*)?)(.*)',s); s=f'> {note}\n\n'+s
refs=[x for x in re.findall(r'\[\^([\w-]+)\]',re.sub(r'^\[\^[\w-]+\]:','',s,flags=re.M))]; defs=re.findall(r'^\[\^([\w-]+)\]:',s,re.M)
nums=[int(x) for x in refs if x.isdigit()]
print('notes',len(defs),'unmatched',sorted(set(refs)^set(defs)),'order ok',nums==list(range(nums[0],nums[0]+len(nums))) if nums else '-', 'first out of order',next(((a,b) for a,b in zip(nums,nums[1:]) if b!=a+1),None))
tmp=tempfile.mkdtemp(); md=os.path.join(tmp,'x.md'); raw=os.path.join(tmp,'x.docx'); open(md,'w',encoding='utf8').write(s)
subprocess.run(['pandoc',md,'-f','markdown-yaml_metadata_block-smart-tex_math_dollars-citations-example_lists','-o',raw],check=True)
d=Document(raw)
HEB=re.compile('[\u0590-\u05ff\ufb1d-\ufb4f]'); LTR=re.compile('[A-Za-zÀ-ɏͰ-Ͽἀ-῿]')
def segs(t):
    """split into (is_ltr, text): an LTR stretch runs from first to last Latin letter with the neutrals/digits between"""
    res=[];i=0
    for m in re.finditer(r'„?[A-Za-zÀ-ɏͰ-Ͽἀ-῿](?:[^\u0590-\u05ff\ufb1d-\ufb4f⟦⟧״]*[A-Za-zÀ-ɏͰ-Ͽἀ-῿0-9.“])?',t):
        if m.start()>i: res.append((False,t[i:m.start()]))
        res.append((True,m[0])); i=m.end()
    if i<len(t): res.append((False,t[i:]))
    return res
def el(tag,**a):
    e=OxmlElement(tag)
    for k,v in a.items(): e.set(qn('w:'+k),str(v))
    return e
def fixrun(r):
    ts=r.findall(qn('w:t'))
    if len(ts)!=1 or len([c for c in r if c.tag!=qn('w:rPr')])!=1: return
    parts=[]
    for p in re.split(r'(⟦(?:\d+|[IVXLC]+)⟧|[\u0700-\u074f\u0860-\u086f]+)',ts[0].text or ''):
        if p: parts+=[(False,p)] if p[0]=='⟦' and p[-1]=='⟧' else segs(p)
    parent=r.getparent(); at=parent.index(r); parent.remove(r)
    for ltr,t in parts:
        n=copy.deepcopy(r); x=n.find(qn('w:t')); pg=re.fullmatch(r'⟦(\d+|[IVXLC]+)⟧',t)
        x.text=f'[עמ׳ {pg[1]}]' if pg else t; x.set('{http://www.w3.org/XML/1998/namespace}space','preserve')
        pr=n.find(qn('w:rPr'))
        if pr is None: pr=OxmlElement('w:rPr'); n.insert(0,pr)
        if re.fullmatch(r'[\u0700-\u074f\u0860-\u086f]+', t):
            # Default Hebrew fonts can leave a blank space for the entire word.
            for old in pr.findall(qn('w:rFonts')): pr.remove(old)
            syr='Noto Sans Syriac'
            pr.insert(int(pr.find(qn('w:rStyle')) is not None),el('w:rFonts',ascii=syr,hAnsi=syr,cs=syr))
        if pr.find(qn('w:b')) is not None and pr.find(qn('w:bCs')) is None: pr.find(qn('w:b')).addnext(el('w:bCs'))
        if pg:
            for tag in('w:b','w:bCs'):
                for z in pr.findall(qn(tag)): pr.remove(z)
            pr.append(el('w:color',val='808080')); pr.append(el('w:sz',val=16)); pr.append(el('w:szCs',val=16))
        if not ltr: pr.append(el('w:rtl'))
        parent.insert(at,n); at+=1
def fixpara(p):
    pr=p.find(qn('w:pPr'))
    if pr is None: pr=OxmlElement('w:pPr'); p.insert(0,pr)
    if pr.find(qn('w:bidi')) is None:
        b=el('w:bidi'); after=[c for c in pr if c.tag in{qn('w:'+t) for t in('pStyle','keepNext','keepLines','pageBreakBefore','widowControl','numPr','pBdr','shd','tabs')}]
        (after[-1].addnext(b) if after else pr.insert(0,b))
    for r in list(p.iter(qn('w:r'))): fixrun(r)
    txt=''.join(t.text or '' for t in p.iter(qn('w:t'))).strip()
    if re.fullmatch(r'[*\s]+',txt):
        for j in pr.findall(qn('w:jc')): pr.remove(j)
        pr.append(el('w:jc',val='center'))
roots=[d.element.body]
for rel in d.part.rels.values():
    if rel.reltype.endswith('/footnotes'):
        from lxml import etree
        fp=rel.target_part; froot=etree.fromstring(fp.blob); roots.append(froot)
for root in roots:
    for p in list(root.iter(qn('w:p'))): fixpara(p)
if os.environ.get('PRINTED_NOTES') and len(roots)>1:   # show the printed number (24a, 96a ...) instead of Word's own count
    lab={}
    fr=list(d.element.body.iter(qn('w:footnoteReference'))); assert len(fr)==len(refs),(len(fr),len(refs))
    for e,x in zip(fr,refs):
        x=x.split('-')[-1]; lab[e.get(qn('w:id'))]=x; e.set(qn('w:customMarkFollows'),'1'); t=OxmlElement('w:t'); t.text=x; e.addnext(t)
    for f in froot.iter(qn('w:footnote')):
        x=lab.get(f.get(qn('w:id')))
        for z in list(f.iter(qn('w:footnoteRef'))) if x else []: t=OxmlElement('w:t'); t.text=x; z.addnext(t); z.getparent().remove(z)
if len(roots)>1: fp._blob=etree.tostring(froot,xml_declaration=True,encoding='UTF-8',standalone=True)
for t in d.element.body.iter(qn('w:tbl')):
    pr=t.find(qn('w:tblPr'))
    for tag in('w:tblW','w:tblLayout','w:tblBorders','w:bidiVisual','w:jc'):
        for z in pr.findall(qn(tag)): pr.remove(z)
    st=pr.find(qn('w:tblStyle')); bv=el('w:bidiVisual'); (st.addnext(bv) if st is not None else pr.insert(0,bv))
    w=el('w:tblW',w=0,type='auto'); bv.addnext(w); jc=el('w:jc',val='center'); w.addnext(jc)
    bd=OxmlElement('w:tblBorders')
    for side in('top','left','bottom','right','insideH','insideV'): bd.append(el('w:'+side,val='single',sz=4,space=0,color='BFBFBF'))
    jc.addnext(bd)
    rows=t.findall(qn('w:tr'))
    for i,tr in enumerate(rows):
        tp=tr.find(qn('w:trPr'))
        if tp is None: tp=OxmlElement('w:trPr'); tr.insert(0,tp)
        if tp.find(qn('w:cantSplit')) is None: tp.insert(0,el('w:cantSplit'))
        if i==0 and tp.find(qn('w:tblHeader')) is None: tp.append(el('w:tblHeader'))
def style(name,size,bold=None,before=0,after=6,line=None,jc=None,keep=False,indent=None):
    try: st=d.styles[name]
    except KeyError: return
    f=st.font; f.name=LAT; f.size=Pt(size); f.color.rgb=None
    if bold is not None: f.bold=bold
    f.italic=False
    rp=st.element.get_or_add_rPr(); rf=rp.find(qn('w:rFonts'))
    for a in list(rf.attrib): del rf.attrib[a]
    for a,v in(('ascii',LAT),('hAnsi',LAT),('cs',FONT)): rf.set(qn('w:'+a),v)
    for z in rp.findall(qn('w:szCs'))+rp.findall(qn('w:bCs'))+rp.findall(qn('w:color')): rp.remove(z)
    rp.find(qn('w:sz')).addnext(el('w:szCs',val=int(size*2)))
    if bold: rp.find(qn('w:b')).addnext(el('w:bCs'))
    pf=st.paragraph_format; pf.space_before=Pt(before); pf.space_after=Pt(after); pf.keep_with_next=keep
    if line: pf.line_spacing=line
    if indent is not None: pf.first_line_indent=Cm(indent)
    pp=st.element.get_or_add_pPr()
    for z in pp.findall(qn('w:jc')): pp.remove(z)
    if jc:
        j=el('w:jc',val=jc); ind=pp.find(qn('w:ind')); sp=pp.find(qn('w:spacing')); (ind if ind is not None else sp).addnext(j)
style('Normal',12,line=1.3)
for n in('Body Text','First Paragraph'): style(n,12,after=6,line=1.3,jc='both')
style('Compact',10,after=0,line=1.0)
style('Block Text',10,after=10,line=1.1,jc='both')
style('Footnote Text',10,after=2,line=1.1,jc='both')
style('Title',22,True,after=6,jc='center'); style('Heading 1',18,True,18,8,jc='center',keep=True); style('Heading 2',15,True,16,6,jc='both',keep=True); style('Heading 3',13,True,12,4,jc='both',keep=True)
sec=d.sections[0]; sec.page_width=Cm(21); sec.page_height=Cm(29.7)
for m in('left_margin','right_margin','top_margin','bottom_margin'): setattr(sec,m,Cm(2.5))
sec.gutter=Cm(0); sec.header_distance=Cm(1.25); sec.footer_distance=Cm(1.25)
for pp in d.styles.element.iter(qn('w:pPr')):
    cs=pp.find(qn('w:contextualSpacing')); j=pp.find(qn('w:jc'))
    if cs is not None and j is not None: j.addprevious(cs)
sp=sec._sectPr; sp.append(el('w:bidi')) if sp.find(qn('w:bidi')) is None else None
fpg=sec.footer.paragraphs[0]; fpg.alignment=1
for kind,txt in(('begin',None),(None,'PAGE'),('end',None)):
    r=fpg.add_run()
    if kind: r._r.append(el('w:fldChar',fldCharType=kind))
    else:
        i=OxmlElement('w:instrText'); i.text=txt; r._r.append(i)
d.core_properties.title=title; d.core_properties.author=author; d.core_properties.comments=source; d.core_properties.language='he-IL'
assert not [p.text for p in d.paragraphs if re.match(r'(\[עמ׳ \d+\] ?)?#+ ',p.text)],'heading left as text'
assert not (set(refs)^set(defs)),'footnotes do not match'
d.save(out); print('saved',out,os.path.getsize(out)//1024,'KB; tables',len(d.tables))

"""Export paragraph and footnote records directly from the published DOCX files."""
import json, zipfile
from pathlib import Path
from xml.etree import ElementTree as ET
W='{http://schemas.openxmlformats.org/wordprocessingml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
def emit(doc):
    key=doc.stem
    with zipfile.ZipFile(doc) as z:
        def parse(part):
            rel='word/_rels/'+part+'.xml.rels'
            images={x.get('Id'):x.get('Target') for x in ET.fromstring(z.read(rel)) if x.get('Type').endswith('/image')} if rel in z.namelist() else {}
            return ET.fromstring(z.read('word/'+part+'.xml')), images
        def paragraph(p,images):
            text=[]
            for x in p.iter():
                if x.tag==W+'t':text.append(x.text or '')
                elif x.tag==W+'tab':text.append('\t')
                elif x.tag in (W+'br',W+'cr'):text.append('\n')
                elif x.tag==W+'footnoteReference':
                    yield ('note',x.get(W+'id'),len(''.join(text)))
                elif x.tag.endswith('}blip'):
                    target=images[x.get(R+'embed')]
                    yield ('image',target,len(''.join(text)))
            yield ('text',''.join(text),0)
        def record(p,rid,kind,images,**extra):
            refs=[]
            for tag,value,offset in paragraph(p,images):
                if tag=='text': text=value
                if tag=='note': refs.append({'offset':offset,'note':key+':n'+value})
                if tag=='image': refs.append({'offset':offset,'image':asset(key,value)})
            return dict(id=key+':'+rid,kind=kind,text=text,refs=refs,**extra)
        body,images=parse('document')
        cells={}
        for t,tbl in enumerate(body.iter(W+'tbl'),1):
            for r,tr in enumerate(tbl.findall(W+'tr'),1):
                for c,tc in enumerate(tr.findall(W+'tc'),1):
                    for p in tc.iter(W+'p'): cells[p]=[t,r,c]
        for i,p in enumerate(body.iter(W+'p'),1):
            style=p.find('./'+W+'pPr/'+W+'pStyle')
            kw={'style':style.get(W+'val') if style is not None else None}
            if p in cells:kw['cell']=cells[p]
            row=record(p,'p'+str(i),'paragraph',images,**kw)
            if row['text'] or row['refs'] or 'cell' in row:yield row
        if 'word/footnotes.xml' not in z.namelist():return
        foot,images=parse('footnotes')
        for note in foot.findall(W+'footnote'):
            if note.get(W+'type','normal')!='normal':continue
            rows=[record(p,'','',images) for p in note.iter(W+'p')]
            pos=0
            refs=[]
            for row in rows:
                for ref in row['refs']: refs.append(dict(ref,offset=ref['offset']+pos))
                pos+=len(row['text'])+1
            yield dict(id=key+':n'+note.get(W+'id'),kind='footnote',text='\n'.join(x['text'] for x in rows),refs=refs)
def asset(key,path):
    if key=='noeldeke':path='figures/'+Path(path).name[1:3]+'/'+Path(path).name
    return 'markdown/he/'+key+'/'+path
def main():
    dest=Path('records')
    dest.mkdir(exist_ok=True)
    for p in sorted(Path('export').glob('*.docx')):
        rows=list(emit(p))
        ids={x['id'] for x in rows}
        assert len(ids)==len(rows)
        for x in rows:
            for ref in x['refs']:
                if 'note' in ref:assert ref['note'] in ids,(p,ref)
        (dest/(p.stem+'.jsonl')).write_text(''.join(json.dumps(x,ensure_ascii=False)+'\n' for x in rows))
if __name__=='__main__':main()

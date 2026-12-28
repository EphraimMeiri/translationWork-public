"""Build the OCR Markdown, crosswalk and integrity checks from the repo root."""
from pathlib import Path
import re, json, hashlib, collections, zipfile
def digest(p):return hashlib.sha256(Path(p).read_bytes()).hexdigest()
def dump(p,x):Path(p).write_text(json.dumps(x,indent=2,ensure_ascii=False)+'\n')
def source(p):
    # split only on FF, never infer print page numbers from OCR
    text=p.read_bytes().decode()
    pieces=text.split('\f')
    if pieces[-1]=='': pieces.pop()
    split=len(pieces)>1
    name=p.parent.name+'-ocr' if p.name=='ocr.txt' else p.stem
    s=f'# {name}\n\n[Raw UTF-8](../../{p}) · [Source catalog](../../ocr/README.md)\n\n'
    fence='\x60'*max(3,1+max(map(len,re.findall('\x60+',text)),default=0))
    for i,piece in enumerate(pieces,1):
        if split:s+=f'## Segment {i}\n\n'
        s+=fence+'text\n'+piece+('' if piece.endswith('\n') else '\n')+fence+'\n\n'
    dst=Path('markdown/ocr')/(name+'.md')
    dst.write_text(s)
    return dict(id=name,raw=str(p),markdown=str(dst),segments=len(pieces),sha256=digest(p))
# Works whose drafts are selected by file: folder and the start of each file name.
def numbered(letter,lo,hi):return tuple(f'{letter}{i:03d}' for i in range(lo,hi+1))
SELECT={
 'bacher-avot':('periodicals/avot-mekhilta',('avot',)),
 'krauss-mekhilta':('periodicals/avot-mekhilta',('mekhilta',)),
 'bacher-notizen':('periodicals/avot-mekhilta',('notizen',)),
 'bacher-esther':('bacher-mgwj',('esther',)),
 'bacher-raschi':('bacher-mgwj',('raschi',)),
 'bacher-tanchuma':('bacher-mgwj',('tanchuma',)),
 'theodor-bacher':('periodicals/theodor',('v28-',)),
 'theodor-wuensche':('periodicals/theodor',('v29-',)),
 'theodor-buber':('periodicals/theodor',('v34-p035','v34-p422')),
 'theodor-cycle':('periodicals/theodor',('v34-p351','v34-p405','v34-p454','v35-','v36-')),
 'theodor-bereshit':('periodicals/theodor',('v37-','v38-p009','v38-p436','v39-')),
 'theodor-zunz':('periodicals/theodor',('v38-p514',)),
 'theodor-friedmann':('periodicals/theodor',('v44-',)),
 'theodor-seder':('periodicals/theodor',('v47-',)),
 'theodor-kuenstler':('periodicals/theodor',('v55-',)),
 'krauss3-society':('krauss3',numbered('s',235,246)),
 'krauss3-games':('krauss3',numbered('s',247,259)),
 'krauss3-school':('krauss3',numbered('s',282,300)),
 'steinschneider-1':('steinschneider',numbered('s',1,63)),
 'steinschneider-2':('steinschneider',numbered('s',64,82)),
 'steinschneider-3':('steinschneider',numbered('s',82,106)),
 'steinschneider-4-5':('steinschneider',numbered('s',107,124)),
 'steinschneider-notes':('steinschneider',numbered('s',125,129)),
 'steinschneider-index':('steinschneider',numbered('s',129,136)),
 'brockelmann-1':('brockelmann',('',)),
 'spanier-akzente':('spanier/akzente',('',)),
}
# No separate source text in this release. The scans are cited in each edition.
NO_OCR={'bacher-review-notes','hoffmann-gerichtshof','schlesinger-satzlehre','bacher-grammar','bacher-avot','krauss-mekhilta','bacher-notizen','bacher-esther','bacher-raschi','bacher-schulwesen','bacher-tanchuma','berliner-lex','lerner-rabba','brockelmann-1','loew-flora-1','loew-flora-3','loew-flora-4','sachs-beitraege-1','sachs-beitraege-2','ziegler-koenigsgleichnisse','poznanski-geonim','poznanski-ibn-chiquitilla'}
# Contributed from outside: Word files only, not covered by the project license.
CONTRIB={'poznanski-geonim':'David Yosef','poznanski-ibn-chiquitilla':'David Yosef'}
def drafts(n):
    mgwj={'agron','caesarea','dunasch','hadassi','ibn-balaam','job-targum','psalms-targum','wortvertauschungen'}
    short=n.removeprefix('bacher-')
    if short in mgwj:return 'bacher-mgwj',('balaam' if short=='ibn-balaam' else short)+'*'
    for root in ['vogelstein-rieger','zuckermandel']:
        if n.startswith(root+'-'):return root,'v'+n[-1]+'-*'
    if n.startswith('krauss2-'):return 'krauss2','*'
    if n.startswith('sachs-beitraege-'):return 'sachs-beitraege/'+n[-1],'*'
    if n=='bacher-ibn-janah':return 'bacher-abulwalid','*'
    if n=='steinschneider-front':return 'steinschneider','front*'
    if n.startswith('loew-'):return n.replace('-','/',1),'*'
    if Path('periodicals',n,'he').exists():return 'periodicals/'+n,'*'
    return n,'*'
aliases={'bacher-bab':'bacher-bab-1878','bacher-bab-supplement':'bacher-bab-amoraer','bacher-tradenten':'bacher-tradition','bacher-job-targum':'bacher-job','bacher-psalms-targum':'bacher-psalms','bassfreund-fragmententargum':'bassfreund','berliner':'berliner-1879','berliner-massorah':'diemassorah','hoffmann-samuel':'hoffmann-mar','horovitz-berichtigungen':'horovitz-mgwj61','horovitz-komposition':'horovitz-mgwj63','horovitz-politik':'horovitz-mgwj58','horovitz-tradenten':'horovitz-mgwj60','loew-finger':'kaufmann-','loew-kuss':'mgwj65','noeldeke':'noeldeke-syrisch-1898','steinschneider-front':'steinschneider','spanier-tosefta':'spanier-toseftaperiode'}
def match(n):
    if n.startswith('krauss3-'):return 'krauss-archaeologie-3'
    if n=='krauss1':return 'krauss-archaeologie-1'
    if n.startswith('steinschneider-'):return 'steinschneider'
    if n=='berliner-onkelos':return 'targumonkelos02'
    if n.startswith('krauss2-'):return 'krauss-archaeologie-2'
    if n.startswith('zuckermandel-'):return 'zuckermandel-'
    if n.startswith('vogelstein-rieger-'):return 'vogelstein-rieger-rom-'+n[-1]
    return aliases.get(n,n)
def main():
    global OLD
    OLD=json.loads(Path('catalog.json').read_text())['works']
    Path('markdown/ocr').mkdir(parents=True,exist_ok=True)
    sources=[source(p) for p in sorted(Path('ocr').glob('*.txt'))]
    old=['bacher-bab/ocr.txt','berliner/ocr.txt','periodicals/buechler-todesstrafen/ocr.txt','periodicals/horovitz-komposition/ocr.txt','periodicals/horovitz-politik/ocr.txt']+[str(p) for p in sorted(Path('mishnah-panel/txt').glob('*.txt'))]
    for path in old:sources.append(source(Path(path)))
    index=['# OCR in Markdown','','Segments follow form feeds in the OCR. They may include blank pages or multiple pages. They are not printed page numbers. Use the raw files for exact whitespace. [Provenance](../../ocr/README.md)','','| Markdown | Original | Segments |','|---|---|---:|']
    for s in sources:index.append(f"| [{s['id']}]({Path(s['markdown']).name}) | [TXT](../../{s['raw']}) | {s['segments']} |")
    Path('markdown/ocr/README.md').write_text('\n'.join(index)+'\n')
    assert len({s['id'] for s in sources})==len(sources)
    works=[]
    titles=dict(re.findall(r'\[([\w-]+)\]\(export/[^)]+\.docx\) \|.*\| ([^|]+?) \|$',Path('README.md').read_text(),re.M))
    for p in sorted(Path('export').glob('*.docx')):
        n=p.stem
        if n in SELECT:
            root,starts=SELECT[n]
            sections=sorted(str(q) for folder in ['he','review'] for q in Path(root,folder).glob('*.md') if q.name.startswith(starts))
        else:
            root,pat=drafts(n)
            sections=sorted(str(q) for folder in ['he','review'] for q in Path(root,folder).glob(pat+'.md'))
        assert sections or n in {w['id'] for w in OLD if not w['related_files']} or n=='bacher-review-notes' or n in CONTRIB,n
        if n.startswith('krauss2-'):
            lo,hi={'family':(1,147),'agriculture':(148,236),'trades':(249,309),'commerce':(316,416),'pp147-182':(148,182)}[n[8:]]
            sections=[f for f in sections if lo<=int(Path(f).name[1:4])<=hi]
        if n=='bacher-review-notes':sections=['export/bacher-review-notes.md']
        ids=[s['id'] for s in sources if s['id'].startswith(match(n))]
        if n=='buechler-todesstrafen':ids=['buechler-todesstrafen-ocr']
        if n in ['berliner','bacher-bab','horovitz-komposition','horovitz-politik']:ids.append(n+'-ocr')
        if n.startswith('krauss2-'):ids.append('talmudischearch02krau')
        if n in ('krauss1',):ids.append('talmudischearch01krau')
        if n.startswith('krauss3-'):ids.append('talmudischearch03krau')
        if n=='loew-pflanzennamen':ids.append('aramischepflanze00lowi')
        if n not in NO_OCR and not n.startswith('theodor-'):assert ids,n
        assert set(ids)<={s['id'] for s in sources}
        md=Path('markdown/he')/(n+'.md')
        records=Path('records')/(n+'.jsonl')
        rows=[json.loads(line) for line in records.open()]
        notes=[r for r in rows if r['kind']=='footnote']
        text=md.read_text()
        refs=[v for r in rows for v in r['refs']]
        with zipfile.ZipFile(p) as doc:
            expected=doc.read('word/document.xml').count(b'<w:footnoteReference ')
            assert expected==sum('note' in v for v in refs)==len(re.findall(r'^\[\^\d+\]:',text,re.M))+text.count('class="footnote-ref"'),n
            for v in refs:
                if 'image' in v:
                    a=Path(v['image'])
                    assert a.read_bytes()==doc.read('word/media/'+a.name)
                    assert str(a.relative_to('markdown/he')) in text
        assert not (collections.Counter(re.findall('[א-ת]',''.join(r['text'] for r in rows)))-collections.Counter(re.findall('[א-ת]',text))),n
        works.append(dict(id=n,citation=titles[n],language='he',kind='notes' if n=='bacher-review-notes' else 'sample' if n=='krauss2-pp147-182' else 'translation',docx=str(p),markdown=str(md),jsonl=str(records),paragraphs=len(rows)-len(notes),footnotes=len(notes),ocr_ids=ids,related_files=sections,**(dict(contributor=CONTRIB[n],license='none stated; not covered by the project license') if n in CONTRIB else {})))
    dump('catalog.json',dict(schema_version=1,credit='תיקון טבת / Ephraim Meiri and contributors',project_license='CC-BY-4.0',license_scope='Project contributions only',repository='https://github.com/EphraimMeiri/translationWork-public',works=works,ocr=sources,draft_collections=[dict(path='krauss3/he',ocr_ids=['krauss-archaeologie-3','talmudischearch03krau'])],bilingual_excerpts=sorted(str(p) for p in Path('mishnah-panel/out2').glob('*.json')),page_ocr='mishnah-panel/v2_pages.json'))
    links=['# Hebrew editions','', 'Each row follows one Word export. Source links can include multiple scans or article installments. See the [reuse guide](../../REUSE.md). The two Poznański translations, contributed by David Yosef, are not covered by the project license.','','| Edition | Records | OCR in Markdown |','|---|---|---|']
    for w in works:
        key=w['id']
        src=' · '.join(f'[{i}](../ocr/{x}.md)' for i,x in enumerate(w['ocr_ids'],1)) or '—'
        links.append(f'| [{key}]({key}.md) | [JSONL](../../records/{key}.jsonl) | {src} |')
    Path('markdown/he/README.md').write_text('\n'.join(links)+'\n')
    print(len(works),len(sources),sum(w['paragraphs'] for w in works),sum(w['footnotes'] for w in works))
if __name__=='__main__':main()

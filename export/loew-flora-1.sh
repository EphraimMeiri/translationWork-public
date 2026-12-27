#!/bin/bash
# Löw, Die Flora der Juden I (1926/28): all sections in page order; a note marked several times in print stands in full once, then "see above"
cd "$(dirname "$0")/.."
export NOTE='תרגום מכונה מגרמנית של: Immanuel Löw, *Die Flora der Juden*, I: *Kryptogamae. Acanthaceae – Graminaceae*, Wien–Leipzig 1926–1928. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף. המספרים והאותיות המוגבהים הקטנים (¹², ᵃ⁾) אינם הערות: הם מפנים לרשימות המקורות שבתוך הערכים. הנתון ב״…״ הוא לשון המקור; הנתון ב«…» מתורגם מלשונו הגרמנית של לעף ואינו ציטוט. סוגריים מסולסלים { } הם סוגריו המרובעים של לעף; סוגריים מרובעים הם של המתרגם. הסריקה חדה פחות מן הדפוס, ובאותיות דומות (ס/ם, ג/נ, ד/ר, ובסורית ܢ/ܝ) הכריעה לפעמים המילה הידועה. מראי המקום הועתקו מן הדפוס ולא נבדקו במקורות. תיקוני הטעויות של המחבר לכרך זה, הנדפסים בכרך IV (עמ׳ 485–519, 589–591), הוכנסו במקומם ומסומנים; תוספותיו מובאות בתרגום כרך IV בלבד.'
T=loew/flora-1/tmp/build; rm -rf "$T"; mkdir -p "$T"
python3 - "$T" <<'P'
import re,sys,glob
fs=['loew/flora-1/he/front.md']+sorted(glob.glob('loew/flora-1/he/[0-9][0-9][0-9].md'))
S=[]
for f in fs:
    s=open(f,encoding='utf-8').read().strip()
    # a section that goes on in the middle of a page needs no second page mark
    s=re.sub(r'<!-- p\. (\d+), continued -->\n*',lambda m:'' if any(f'<!-- p. {m[1]} -->' in q for q in S) else f'<!-- p. {m[1]} -->\n\n',s)
    S.append(s)
seen={}; extra=[]
def r(m):
    k=m[1]; seen[k]=seen.get(k,0)+1
    if seen[k]==1: return m[0]
    g=re.match(r'p(\d+)\w?-(\d+)',k); n=f'{k}x{seen[k]}'
    extra.append(f'[^{n}]: ראו לעיל, הערה {g[2]} של עמ׳ {g[1]}.'); return f'[^{n}]'
a='\n'.join(l if re.match(r'\[\^[^\]]+\]:',l) else re.sub(r'\[\^([^\]]+)\]',r,l) for l in '\n\n'.join(S).split('\n'))
open(sys.argv[1]+'/all.md','w',encoding='utf-8').write(a+'\n\n'+'\n\n'.join(extra)+'\n')
n=[int(x) for x in re.findall(r'<!-- p\. (\d+) -->',a)]
print('missing pages',sorted(set(range(1,808))-set(n)),'twice',sorted({x for x in n if n.count(x)>1}),'in order',n==sorted(n),'repeated notes',len(extra))
P
OUT="${1:-export/loew-flora-1.docx}"
python3 export/build_docx.py "$OUT" 'הצומח של היהודים, כרך א: Kryptogamae, Acanthaceae – Graminaceae' 'עמנואל לעף' 'תרגום עברי' $T/all.md
# Syriac words get a font that has Syriac letters (Segoe UI Historic comes with Windows; elsewhere Word takes its own)
python3 - "$OUT" <<'P'
import re,sys,zipfile,os
f=sys.argv[1]; tmp=f+'.tmp'; n=0
SYR=re.compile('([\u0700-\u074f][\u0700-\u074f\u0300-\u036f]*(?: +[\u0700-\u074f][\u0700-\u074f\u0300-\u036f]*)*)')
FONT='<w:rFonts w:ascii="Segoe UI Historic" w:hAnsi="Segoe UI Historic" w:cs="Segoe UI Historic"/>'
def run(m):
    global n
    pr,txt=m[1] or '',m[2]
    if not SYR.search(txt): return m[0]
    inner=re.sub(r'^<w:rPr>|</w:rPr>$|^<w:rPr/>$','',pr); out=''
    style=re.match(r'<w:rStyle [^>]*/>',inner); style=style[0] if style else ''
    rest=re.sub(r'<w:rFonts [^>]*/>','',inner[len(style):])
    for k,s in enumerate(SYR.split(txt)):
        if not s: continue
        n+=k%2
        out+=f'<w:r>{"<w:rPr>"+style+FONT+rest+"</w:rPr>" if k%2 else pr}<w:t xml:space="preserve">{s}</w:t></w:r>'
    return out
with zipfile.ZipFile(f) as a, zipfile.ZipFile(tmp,'w',zipfile.ZIP_DEFLATED) as b:
    for i in a.infolist():
        d=a.read(i)
        if i.filename in ('word/document.xml','word/footnotes.xml'):
            d=re.sub(r'<w:r>(<w:rPr>(?:(?!</w:rPr>).)*</w:rPr>|<w:rPr/>)?<w:t(?: [^>]*)?>([^<]*)</w:t></w:r>',run,d.decode(),flags=re.S).encode()
        b.writestr(i,d)
os.replace(tmp,f); print('Syriac runs',n)
P

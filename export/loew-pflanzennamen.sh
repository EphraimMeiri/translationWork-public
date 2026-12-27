#!/bin/bash
# Löw, Aramaeische Pflanzennamen (1881): all sections; a note marked several times in print stands in full once, then "see above"
cd "$(dirname "$0")/.."
export NOTE='תרגום מכונה מגרמנית של: I. Löw, *Aramaeische Pflanzennamen*, Leipzig 1881. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס. התוספות והתיקונים של המחבר (עמ׳ 417–427), של פ׳ אשרסון (עמ׳ 427–429) ושל ה׳ ל׳ פליישר (עמ׳ 489–490) הוכנסו במקומם ומסומנים; ההערות של פליישר מובאות גם במלואן בסוף. גם תוספות המתרגם נתונות בסוגריים מרובעים. סימני הניקוד הסוריים זעירים בסריקה, וקריאתם אינה ודאית בכל מקום. מראי המקום הועתקו מן הדפוס ולא נבדקו במקורות. המפתחות (עמ׳ 439–488) לא נכללו.'
T=loew/pflanzennamen/tmp/build; rm -rf $T; mkdir -p $T
python3 - "$T" loew/pflanzennamen/he/p???.md <<'P'
import re,sys,os
for f in sys.argv[2:]:
    t=open(f,encoding='utf-8').read(); seen={}; extra=[]
    def r(m):
        k=m[1]; seen[k]=seen.get(k,0)+1
        if seen[k]==1: return m[0]
        g=re.match(r'p(\d+)\w?-(\d+)',k); n=f'{k}x{seen[k]}'
        extra.append(f'[^{n}]: ראו לעיל, הערה {g[2]} של עמ׳ {g[1]}.'); return f'[^{n}]'
    t='\n'.join(l if re.match(r'\[\^[^\]]+\]:',l) else re.sub(r'\[\^([^\]]+)\]',r,l) for l in t.split('\n'))
    open(os.path.join(sys.argv[1],os.path.basename(f)),'w',encoding='utf-8').write(t.rstrip()+'\n\n'+'\n\n'.join(extra)+'\n')
P
OUT="${1:-export/loew-pflanzennamen.docx}"
python3 export/build_docx.py "$OUT" 'שמות הצמחים הארמיים' 'עמנואל לעף' 'תרגום עברי' $T/p???.md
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

#!/bin/zsh
set -e
cd "${0:A:h}/.."; H=vogelstein-rieger/he
PARTS=(001 036 061 092 113 140 170 190 210 235 259 280 300 326 350 373 395 417 438 445 452 459 471 483 495)
t=$(mktemp -d); python3 - "$t" $PARTS <<'P'
import sys,re
t,*parts=sys.argv[1:]
for k in parts:
    s=open(f'vogelstein-rieger/he/v1-{k}.md',encoding='utf8').read()
    if k=='001':     # one title is enough: leave out the two title pages
        i=s.index('<!-- p. II -->'); j=s.index('<!-- p. V -->'); s=(s[:i]+s[j:]).replace('<!-- p. I -->\n\n','')   # else the builder joins the motto to the authors' names
    open(f'{t}/{k}.md','w',encoding='utf8').write(s)
P
mkdir $t/p; python3 export/prep.py $t/p $t/*.md; mv $t/p/*.md $t/; rmdir $t/p
export NOTE='תרגום מכונה מגרמנית של: H. Vogelstein, P. Rieger, *Geschichte der Juden in Rom*, כרך I, Berlin 1896, הכרך כולו, עם הנספחים והמפתחות. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה; רק עמודים אחדים הושוו אליה.** מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. הנתון ב״…״ הוא לשון המקור; הנתון ב«…» מתורגם מלשונם הגרמנית של המחברים ואינו ציטוט של לשון המקור. באילן היוחסין בעמ׳ 456–457 חסר חלק מן הסריקה סמוך לכריכה. תיקוני המחברים שבסוף הכרך שולבו במקומם. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/vogelstein-rieger-1.docx}" 'תולדות היהודים ברומא, כרך א' 'הרמן פוגלשטיין ופאול ריגר' 'תרגום עברי' $t/${^PARTS}.md
python3 - "${1:-export/vogelstein-rieger-1.docx}" "$t" <<'P'
import pathlib, re, sys, zipfile
from xml.etree import ElementTree as ET
src = '\n'.join(p.read_text() for p in pathlib.Path(sys.argv[2]).glob('*.md'))
calls = re.findall(r'\[\^([\w-]+)\](?!:)', src)
defs = re.findall(r'^\[\^([\w-]+)\]:', src, re.M)
assert sorted(calls) == sorted(defs) and len(set(calls)) == len(calls)
with zipfile.ZipFile(sys.argv[1]) as z:
    doc, notes = [ET.fromstring(z.read('word/'+k+'.xml')) for k in ('document','footnotes')]
body = ''.join(doc.itertext())
assert '[^' not in body + ''.join(notes.itertext())
assert list(map(int, re.findall(r'\[עמ׳ (\d+)\]', body))) == list(range(1,513))
def ids(root, tag):
    return [n.get('{http://schemas.openxmlformats.org/wordprocessingml/2006/main}id') for n in root.iterfind('.//{*}'+tag)]
refs = ids(doc,'footnoteReference')
assert len(set(refs)) == len(refs) == len(calls)
assert set(refs) == set(ids(notes,'footnote')) - {'0','-1'}
print('Verified pages 1–512 and',len(refs),'Word footnotes')
P

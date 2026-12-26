#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
NOTE='תרגום עברי ראשון בסיוע בינה מלאכותית, ישירות מן המקור הגרמני משנת 1895. הטיוטה טרם נבדקה בקריאה שנייה. לפני ציטוט יש להשוות את נוסח המובאות, הניקוד וההפניות לסריקה.' python3 export/build_docx.py export/bacher-grammar.docx 'ראשית הדקדוק העברי' 'בנימין זאב בכר' 'W. Bacher, Die Anfänge der hebräischen Grammatik (Leipzig 1895)' bacher-grammar/he/p???.md
python3 - <<'PY'
from docx import Document
from docx.shared import Pt
from docx.enum.text import WD_ALIGN_PARAGRAPH as Align
from docx.oxml.ns import qn
import zipfile
from lxml import etree as E
p='export/bacher-grammar.docx'
d=Document(p)
for para in d.paragraphs[1:]:
    if '[עמ׳ 1]' in para.text:break
    para.alignment=Align.CENTER
for para in d.paragraphs:
    if para.text in ['מפתח המונחים הדקדוקיים','תוכן העניינים']:
        para.paragraph_format.keep_with_next=True
    if para.style.name=='Compact':
        para.paragraph_format.space_after=Pt(1)
d.save(p)
with zipfile.ZipFile(p) as z:
    r=E.fromstring(z.read('word/document.xml'))
    f=E.fromstring(z.read('word/footnotes.xml'))
    txt=''.join(t.text or '' for t in r.iter(qn('w:t')))
    ids=[x.get(qn('w:id')) for x in r.iter(qn('w:footnoteReference'))]
    notes=[x.get(qn('w:id')) for x in f.iter(qn('w:footnote')) if not x.get(qn('w:type'))]
    assert ids==notes and len(set(ids))==578 and all(f'[עמ׳ {i}]' in txt for i in range(1,121))
PY

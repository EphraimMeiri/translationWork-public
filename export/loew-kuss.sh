#!/bin/zsh
cd "${0:A:h}/.."
t=$(mktemp -d); python3 - "$t/k.md" <<'P'
import sys,re
s=open('loew/kuss/he/kuss.md',encoding='utf8').read()
s=s.split('## תוכן העניינים',1); s='<!-- p. 253 -->\n\n## תוכן העניינים'+s[1]          # the title block is written by the builder
L=s.split('\n')                                                                          # keep the verse lines
L=[l+'\\' if l.startswith('> ') and i+1<len(L) and re.match(r'> \S',L[i+1]) else l for i,l in enumerate(L)]
open(sys.argv[1],'w',encoding='utf8').write('\n'.join(L))
P
export NOTE='תרגום מכונה מגרמנית של: I. Löw, „Der Kuß“, *Monatsschrift für Geschichte und Wissenschaft des Judentums* 65 (1921), עמ׳ 253–276, 323–349. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה.** מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. הנתון ב״…״ הוא לשון המקור; הנתון ב«…» מתורגם מלשונו הגרמנית של לעף ואינו ציטוט של לשון המקור. הדברים אמורים גם בשיריהם של משוררי ימי הביניים, שלעף הביאם בגרמנית בלבד: הם תורגמו כאן מן הגרמנית ואינם נוסח השירים העברי. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/loew-kuss.docx}" 'הנשיקה' 'עמנואל לעף' 'תרגום עברי' "$t/k.md"

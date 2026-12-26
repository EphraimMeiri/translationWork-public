#!/bin/zsh
set -e
cd "${0:A:h}/.."; H=vogelstein-rieger/he
t=$(mktemp -d); python3 export/prep.py $t $H/v2-[0-9][0-9][0-9].md
python3 - $t/v2-001.md <<'P2'
import sys
p=sys.argv[1]; s=open(p,encoding='utf8').read(); open(p,'w',encoding='utf8').write(s[s.index('<!-- p. V -->'):])   # one title is enough
P2
export NOTE='תרגום מכונה מגרמנית של: H. Vogelstein, P. Rieger, *Geschichte der Juden in Rom*, כרך II (מאת ריגר לבדו), Berlin 1895, הכרך כולו, עם הנספחים ומפתח השמות. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה.** מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. הנתון ב״…״ הוא לשון המקור; הנתון ב«…» מתורגם מלשונו הגרמנית של המחבר ואינו ציטוט של לשון המקור. תיקוני המחברים שבסוף שני הכרכים שולבו במקומם. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/vogelstein-rieger-2.docx}" 'תולדות היהודים ברומא, כרך ב (1420–1870)' 'פאול ריגר' 'תרגום עברי' $t/v2-*.md

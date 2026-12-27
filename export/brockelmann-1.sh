#!/bin/zsh
set -e
cd "${0:A:h}/.."; H=brockelmann/he
t=$(mktemp -d); F=($H/front.md $H/p[0-9][0-9][0-9].md)
python3 export/prep.py $t $F
python3 - $t/front.md <<'P2'
import sys
p=sys.argv[1]; s=open(p,encoding='utf8').read(); open(p,'w',encoding='utf8').write(s[s.index('<!-- p. V -->'):])   # one title is enough
P2
export NOTE='תרגום מכונה מגרמנית של: C. Brockelmann, *Grundriss der vergleichenden Grammatik der semitischen Sprachen*, כרך I: *Laut- und Formenlehre*, Berlin 1908, הכרך כולו: ההקדמה, תוכן העניינים, גוף הספר, המפתח והתוספות. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה.** מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. התעתיקים באותיות לטיניות הם כבמקור; צורות שאין להן אות מתאימה מובאות בתצלום מן הנדפס. התוספות והתיקונים של המחבר נתונים בסוף הכרך, כבנדפס. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/brockelmann-1.docx}" 'יסודות הדקדוק המשווה של הלשונות השמיות, כרך א: תורת ההגה והצורות' 'קרל ברוקלמן' 'תרגום עברי' $t/front.md $t/p*.md
python3 export/fix_note_images.py "${1:-export/brockelmann-1.docx}"

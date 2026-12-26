#!/bin/zsh
# whole part VIII: second-read files (review/) for pp. 316-403; first translation (he/) for pp. 404-423 until a review file exists
cd "${0:A:h}/.."
mkdir -p krauss2/tmp/m
python3 - <<'P'
import re,os
for n in 'p316 p323 p333 p338 p349 p356 p367 p376 p382 p392 p404 p411 p416'.split():
    f=f'krauss2/review/{n}.md'
    if not os.path.exists(f): f=f'krauss2/he/{n}.md'; print('first translation only:',n)
    s=open(f,encoding='utf8').read()
    s=re.sub(r'(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)',r'\2\1',s)
    s=re.sub(r'(?<![\\*])\*(?=[״\u05d0-\u05ea\u0370-\u03ff\u1f00-\u1fff])(?![^*\n]{1,40}[\u0370-\u03ff\u1f00-\u1fff]\*)|(?<=[״I])\*(?![*A-Za-z])',r'\\*',s)   # his asterisks for reconstructed forms
    open(f'krauss2/tmp/m/{n}.md','w',encoding='utf8').write(s)
P
export PRINTED_NOTES=1 NOTE='תרגום מכונה מגרמנית של: S. Krauss, *Talmudische Archäologie*, כרך II, Leipzig 1911, חלק ח, עמ׳ 316–423 (§§209–234). עמ׳ 316–403 נבדקו מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם; עמ׳ 404–423 (§§229–234) הם תרגום ראשון שעדיין לא נבדק בקריאה שנייה. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס, ומספרי ההערות הם מספרי ההערות שבסוף הכרך המקורי; תוספות המתרגם ותיקוני שיבושים נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/krauss2-commerce.docx}" 'ארכאולוגיה תלמודית ב, חלק ח: מסחר ותחבורה (§§209–234)' 'שמואל קרויס' 'תרגום עברי' krauss2/tmp/m/p{316,323,333,338,349,356,367,376,382,392,404,411,416}.md

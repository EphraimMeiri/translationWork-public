#!/bin/zsh
# whole part VII: second-read files, note marks before the punctuation
cd "${0:A:h}/.."
mkdir -p krauss2/tmp/m
python3 - <<'P'
import re
for n in 'p249 p259 p266 p271 p281 p288 p299 p309'.split():
    s=open(f'krauss2/review/{n}.md',encoding='utf8').read()
    s=re.sub(r'(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)',r'\2\1',s)
    s=re.sub(r'(?<![\\*])\*(?=[״\u05d0-\u05ea\u0370-\u03ff\u1f00-\u1fff])(?![^*\n]{1,40}[\u0370-\u03ff\u1f00-\u1fff]\*)|(?<=[״I])\*(?![*A-Za-z])',r'\\*',s)   # his asterisks for reconstructed forms
    open(f'krauss2/tmp/m/{n}.md','w',encoding='utf8').write(s)
P
export PRINTED_NOTES=1 NOTE='תרגום מכונה מגרמנית של: S. Krauss, *Talmudische Archäologie*, כרך II, Leipzig 1911, חלק ז, עמ׳ 248–315 (§§189–208). התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס, ומספרי ההערות הם מספרי ההערות שבסוף הכרך המקורי; תוספות המתרגם ותיקוני שיבושים נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/krauss2-trades.docx}" 'ארכאולוגיה תלמודית ב, חלק ז: מלאכות (§§189–208)' 'שמואל קרויס' 'תרגום עברי' krauss2/tmp/m/p{249,259,266,271,281,288,299,309}.md

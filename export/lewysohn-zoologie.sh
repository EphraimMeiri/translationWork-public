#!/bin/zsh
# L. Lewysohn, Die Zoologie des Talmuds (1858): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered items keep their printed numbers (escaped, so they are not turned into Word lists);
# the title page is replaced by the title block of the Word file
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in 001 031 064 099 126 159 192 218 243 279 311 342 377 382 392; do
  [[ -f lewysohn-zoologie/he/$s.md ]] || { echo "missing $s"; continue; }
  sed -E -e 's/^([0-9]+)([.)]) /\1\\\2 /' -e '1{/^# הזואולוגיה/d;}' -e 's/הערה \*\*\*/הערה \\*\\*\\*/g' -e 's/הערה \*\*/הערה \\*\\*/g' lewysohn-zoologie/he/$s.md > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: L. Lewysohn, *Die Zoologie des Talmuds. Eine umfassende Darstellung der rabbinischen Zoologie, unter steter Vergleichung der Forschungen älterer und neuerer Schriftsteller*, פרנקפורט ע״נ מיין 1858 (הספר כולו, עם המפתחות). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות מובאים לפי הדפוס, ותיקונים נקודתיים מסומנים בסוגריים מרובעים. המחבר מזהה לא פעם את שמות בעלי החיים שבתלמוד שלא כמקובל היום. לכן מילה הנתונה ב״…״ היא תמיד מילת המקור, ומילה בלא מירכאות היא תרגום השם הגרמני, המובא לידה בסוגריים מרובעים; שמות אחדים נשארו בגרמנית. מספרי העמודים שבסוגריים מרובעים הם מספרי הדפוס, ואליהם מכוונים המפתחות. תיקוני המחבר מלוח הטעויות שבעמ׳ 376 הוכנסו במקומם. תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/lewysohn-zoologie.docx}" 'הזואולוגיה של התלמוד' 'לודוויג לוינזון' 'תרגום עברי' "${F[@]}"

#!/bin/zsh
# L. Blau, Studien zum althebräischen Buchwesen I (1902): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered paragraphs keep their printed numbers (escaped, so they are not turned into Word lists)
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in front-001 023 046 070 097 115 142 173 195; do
  sed -E 's/ *<br *\/?> */ /g; s/^([0-9]+)([.)]) /\1\\\2 /' blau-buchwesen/he/$s.md > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: Ludwig Blau, *Studien zum althebräischen Buchwesen und zur biblischen Litteraturgeschichte* (= *Studien zum althebräischen Buchwesen und zur biblischen Litteratur- und Textgeschichte*, חלק א), Strassburg i. E. 1902 (הספר כולו, עם המפתחות). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס, ואליהם מכוונים המפתחות; תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/blau-buchwesen.docx}" 'מחקרים בתולדות הספר העברי בימי קדם ולתולדות ספרות המקרא' 'לודוויג בלאו' 'תרגום עברי' "${F[@]}"

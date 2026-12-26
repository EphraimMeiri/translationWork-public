#!/bin/zsh
# Z. Frankel, Der gerichtliche Beweis nach mosaisch-talmudischem Rechte (1846): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered items keep their printed numbers (escaped, so they are not turned into Word lists);
# the title page is replaced by the title block of the Word file
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in front-001 033 065 097 140 173 205 237 269 301 335 369 403 437 475 507; do
  sed -E -e '/<!-- title page -->/,/^ברלין, 1846/d' -e 's/^([0-9]+)([.)]) /\1\\\2 /' frankel-beweis/he/$s.md > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: Z. Frankel, *Der gerichtliche Beweis nach mosaisch-talmudischem Rechte. Ein Beitrag zur Kenntniss des mosaisch-talmudischen Criminal- und Civilrechts. Nebst einer Untersuchung über die Preussische Gesetzgebung hinsichtlich des Zeugnisses der Juden*, ברלין 1846 (הספר כולו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. התיקונים שבלוח הטעויות שבסוף הספר הוכנסו לגוף התרגום בלא ציון; התוספות נשארו במקומן, אחרי הנספח השני. מספרי העמודים שבסוגריים מרובעים הם מספרי הדפוס. המפתח סודר לפי האלף־בית העברי. תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/frankel-beweis.docx}" 'הראיה המשפטית במשפט המקראי־תלמודי' 'זכריה פרנקל' 'תרגום עברי' "${F[@]}"

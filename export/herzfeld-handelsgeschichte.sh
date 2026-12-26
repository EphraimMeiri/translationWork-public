#!/bin/zsh
# L. Herzfeld, Handelsgeschichte der Juden des Alterthums (1879): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered items keep their printed numbers (escaped, so they are not turned into Word lists);
# the title page is replaced by the title block of the Word file
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in 001 037 067 102 130 171 199 228 259 287 315; do
  if [[ $s == 001 ]]; then sed -n '/<!-- p\. IV -->/,$p' herzfeld-handelsgeschichte/he/$s.md; else cat herzfeld-handelsgeschichte/he/$s.md; fi | sed -E 's/^([0-9]+)([.)]) /\1\\\2 /' > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: L. Herzfeld, *Handelsgeschichte der Juden des Alterthums. Aus den Quellen erforscht und zusammengestellt*, בראונשווייג 1879 (הספר כולו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. המחבר הדפיס את המילים העבריות והארמיות באותיות לטיניות; כאן הן הוחזרו לכתב עברי, ובמקום שהכתיב מסופק הובאה צורתו הלטינית בסוגריים מרובעים. מספרי העמודים שבסוגריים מרובעים הם מספרי הדפוס. תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/herzfeld-handelsgeschichte.docx}" 'תולדות המסחר של היהודים בימי קדם' 'לוי הרצפלד' 'תרגום עברי' "${F[@]}"

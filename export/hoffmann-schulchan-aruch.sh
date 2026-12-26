#!/bin/zsh
# D. Hoffmann, Der Schulchan-Aruch und die Rabbinen (2nd ed., Berlin 1894): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# build_docx.py does not handle <br> inside table cells: build from copies with <br> turned into a dash
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in front-001 023 046 072 109 135 160 182 200 229; do
  sed -E 's/ *<br *\/?> */ — /g' hoffmann-schulchan-aruch/he/$s.md > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: D. Hoffmann, *Der Schulchan-Aruch und die Rabbinen über das Verhältniß der Juden zu Andersgläubigen*, מהדורה שנייה, Berlin 1894 (הספר כולו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. דברי „ראי היהודים“ (Judenspiegel) והמגינים עליו מובאים בתוך „…“ והם דברי מאשימי היהודים, שהמחבר משיב עליהם. מקורות שהמחבר הביא בגרמנית תורגמו מלשונו ונתונים בתוך «…». מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; כותרות הפרקים א–יא שבסוגריים מרובעים לקוחות מתוכן העניינים, ושאר תוספות המתרגם נתונות אף הן בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/hoffmann-schulchan-aruch.docx}" 'השולחן ערוך והרבנים על יחס היהודים לבני דתות אחרות' 'דוד צבי הופמן' 'תרגום עברי' "${F[@]}"

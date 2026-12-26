#!/bin/zsh
# V. Aptowitzer, Das Schriftwort in der rabbinischen Literatur I–V (1906–1915): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered entries keep their printed verse numbers (escaped, so they are not turned into Word lists)
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in 001 021 042 065 091 117 145 171 193 215 243 269 295 327 353 380; do
  sed -E 's/^([0-9]+)([.)]) /\1\\\2 /' aptowitzer-schriftwort/he/$s.md > "$T/$s.md"; F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: V. Aptowitzer, *Das Schriftwort in der rabbinischen Literatur*, חוברות א–ה, 1906–1915 (הספר כולו: מבוא, שמואל, יהושע ושופטים). ההקדמה האנגלית שנוספה בהדפסה החוזרת משנת 1970 לא נכללה. זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. בכל ערך באה תחילה גרסת נוסח המסורה ואחריה חילוף הנוסח. מספרי העמודים שבסוגריים מרובעים הם מספרי ההדפסה החוזרת. המחבר עצמו מפנה לעמודי החוברות המקוריות: בהפניות לחוברת ב יש להוסיף 64 כדי להגיע למספר שכאן, ובהפניות לחוברות ג–ד יש להוסיף 148. תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/aptowitzer-schriftwort.docx}" 'לשון המקרא בספרות חז״ל והרבנים' 'אביגדור אפטוביצר' 'תרגום עברי' "${F[@]}"

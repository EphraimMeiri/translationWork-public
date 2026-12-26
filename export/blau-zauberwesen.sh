#!/bin/zsh
# L. Blau, Das altjüdische Zauberwesen (1898): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# numbered paragraphs keep their printed numbers (escaped, so they are not turned into Word lists)
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in front-001 023 049 073 096 117 146; do
  sed -E 's/ *<br *\/?> */ /g; s/^([0-9]+)([.)]) /\1\\\2 /' blau-zauberwesen/he/$s.md > "$T/$s.md"
  # an empty quotation block between a letter figure and a page mark, or build_docx.py joins the two
  perl -0pi -e 's/\n```\n\n(?=(\[\^[^\n]*\n+)*<!-- p\.)/\n```\n\n>\n\n/g' "$T/$s.md"
  F+=("$T/$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: Ludwig Blau, *Das altjüdische Zauberwesen*, Budapest 1898 (הספר כולו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים. תיקוני המחבר מלוח הטעויות שבסוף הספר (עמ׳ 168) הוכנסו במקומם וסומנו [תיקון המחבר] או [תוספת המחבר]. לפי אחד מהם מספרי הלחשים שבפרק IV 1 קטנים באחד מן הנדפס החל בעמ׳ 66; בהפניות של המחבר נשמר המספר הנדפס ולצידו המספר המתוקן.'
O="${1:-export/blau-zauberwesen.docx}"
python3 export/build_docx.py "$O" 'הכישוף היהודי הקדום' 'לודוויג בלאו' 'תרגום עברי' "${F[@]}"
python3 export/ltr_code.py "$O"

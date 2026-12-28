#!/bin/zsh
# M. Sachs, Beiträge zur Sprach- und Alterthumsforschung I-II (1852, 1854): first translation, not read a second time.
# One Word file per part, because each part has its own page numbers: sachs-beitraege.sh [output folder]
set -e
cd "${0:A:h}/.."
D="${1:-export}"
for p in 1 2; do
  F=()
  for f in sachs-beitraege/$p/he/fm.md sachs-beitraege/$p/he/[0-9]*.md; do [[ $f == *doubts* ]] || F+=("$f"); done
  if [[ $p == 1 ]]; then y=1852; h='חוברת ראשונה'; e='התוספות שבסוף החוברת ובסוף החוברת השנייה'; else y=1854; h='חוברת שנייה'; e='התוספות ולוח הטעויות שבסוף החוברת'; fi
  export NOTE="תרגום מכונה מגרמנית של: Michael Sachs, *Beiträge zur Sprach- und Alterthumsforschung. Aus jüdischen Quellen*, $h, Berlin $y (החוברת כולה). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות והמובאות הועתקו מן הדפוס ולא נבדקו במקורות. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם נתונות בסוגריים מרובעים. $e הוכנסו גם במקומם וסומנו [תוספת המחבר] או [תיקון המחבר]. את המילים הסוריות הדפיס המחבר באותיות עבריות."
  python3 export/build_docx.py "$D/sachs-beitraege-$p.docx" "תרומות לחקר הלשון והעת העתיקה, $h" 'מיכאל זקש' 'תרגום עברי' "${F[@]}"
done

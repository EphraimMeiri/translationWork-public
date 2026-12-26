#!/bin/zsh
# Zuckermandel, Tosefta, Mischna und Boraitha, vol. II (1909): first translation, not read a second time
set -e
cd "${0:A:h}/.."
# build_docx.py does not handle <br>: build from copies with <br> turned into a space
T=$(mktemp -d); trap 'rm -rf "$T"' EXIT
F=()
for s in front sigla 001 042 085 121 147 189 225 267 294 324 357 386 414 439 464 483; do
  sed -E 's/ *<br *\/?> */ /g' zuckermandel/he/v2-$s.md > "$T/v2-$s.md"; F+=("$T/v2-$s.md")
done
export NOTE='תרגום מכונה מגרמנית של: M. S. Zuckermandel, *Tosefta, Mischna und Boraitha in ihrem Verhältnis zueinander*, כרך ב, Frankfurt a. M. 1909 (הכרך כולו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. נספח א (עמ׳ 464–482) כתוב במקור בעברית בידי המחבר, והועתק כלשונו. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים. תיקוני המחבר שבסוף הכרך הוכנסו במקומם וסומנו [תיקון המחבר] או [תוספת המחבר].'
python3 export/build_docx.py "${1:-export/zuckermandel-2.docx}" 'תוספתא, משנה וברייתא ביחסן זו לזו, כרך ב' 'משה שמואל צוקרמנדל' 'תרגום עברי' "${F[@]}"

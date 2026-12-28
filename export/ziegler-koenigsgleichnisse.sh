#!/bin/zsh
# I. Ziegler, Die Königsgleichnisse des Midrasch (1903): first translation, not read a second time. ziegler-koenigsgleichnisse.sh [output folder]
set -e
cd "${0:A:h}/.."
D="${1:-export}"
B=ziegler-koenigsgleichnisse/he
F=($B/fm-1.md $B/fm-2.md)
for f in $B/x*.md $B/[0-9]*.md $B/app-*.md; do [[ $f == *doubts* ]] || F+=("$f"); done
export NOTE='תרגום מכונה מגרמנית של: Ignaz Ziegler, *Die Königsgleichnisse des Midrasch, beleuchtet durch die römische Kaiserzeit*, Breslau 1903. זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות והמובאות הועתקו מן הדפוס ולא נבדקו במקורות. המשלים שבתוך «…» מתורגמים מן הנוסח הגרמני של המחבר ואינם לשון המדרש; לשון המקור מובאת בנספח של הספר (עמ׳ I–CLXXIII), שלא נכלל כאן. המספר הרומי הקטן שלפני כל משל הוא מספרו בפרק. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם נתונות בסוגריים מרובעים.'
python3 export/build_docx.py "$D/ziegler-koenigsgleichnisse.docx" 'משלי המלכים במדרש לאור תקופת הקיסרות הרומית' 'איגנץ ציגלר' 'תרגום עברי' "${F[@]}"

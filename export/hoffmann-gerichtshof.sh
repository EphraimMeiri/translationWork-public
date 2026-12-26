#!/bin/zsh
# D. Hoffmann, Der oberste Gerichtshof in der Stadt des Heiligthums (Berlin 1878): first translation, not read a second time
set -e
cd "${0:A:h}/.."
export NOTE='תרגום מכונה מגרמנית של: D. Hoffmann, *Der oberste Gerichtshof in der Stadt des Heiligthums*, Jahres-Bericht des Rabbiner-Seminars für das orthodoxe Judenthum pro 5638 (1877–1878), Berlin 1878, עמ׳ 3–47 (המחקר כולו, בלי דוח בית המדרש לרבנים שנדפס אחריו). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. תיקוני המחבר שבסוף הספר הוכנסו בגוף התרגום. מקורות שהמחבר הביא בגרמנית תורגמו מלשונו ונתונים בתוך «…». מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס, ותוספות המתרגם נתונות אף הן בסוגריים מרובעים.'
F=(); for s in 003 014 026 037; do F+=(hoffmann-gerichtshof/he/$s.md); done
python3 export/build_docx.py "${1:-export/hoffmann-gerichtshof.docx}" 'בית הדין העליון בעיר הקודש' 'דוד צבי הופמן' 'תרגום עברי' "${F[@]}"

#!/bin/zsh
# Hoffmann, Mar Samuel (1873), whole book: first translation, not read a second time
cd "${0:A:h}/.."
export NOTE='תרגום מכונה מגרמנית של: D. Hoffmann, *Mar Samuel, Rector der jüdischen Akademie zu Nehardea in Babylonien*, Leipzig 1873 (הספר כולו, עמ׳ 1–79). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים. מאמרי חז״ל שהמחבר הביא בגרמנית תורגמו מלשונו ונתונים ב«…».'
python3 export/build_docx.py "${1:-export/hoffmann-samuel.docx}" 'מר שמואל, ראש ישיבת נהרדעא' 'דוד הופמן' 'תרגום עברי' hoffmann-samuel/he/{front,c1,c2,c3,c4,c5,notes}.md

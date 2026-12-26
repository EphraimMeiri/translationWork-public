#!/bin/bash
cd "$(dirname "$0")/.."
export NOTE='תרגום מכונה מגרמנית של: A. Spanier, *Die Toseftaperiode in der tannaitischen Literatur*, Berlin 1922. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים. מראי המקום הועתקו מן הדפוס ולא נבדקו במקורות.'
python3 export/build_docx.py "${1:-export/spanier-tosefta.docx}" 'תקופת התוספתא בספרות התנאית' 'ארתור שפניר' 'תרגום עברי' spanier/tosefta/he/p???.md

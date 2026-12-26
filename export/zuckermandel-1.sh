#!/bin/zsh
# Zuckermandel, Tosefta, Mischna und Boraitha, vol. I (1908): first translation, not read a second time; pp. 108-109 missing from the scan
cd "${0:A:h}/.."
export NOTE='תרגום מכונה מגרמנית של: M. S. Zuckermandel, *Tosefta, Mischna und Boraitha in ihrem Verhältnis zueinander*, כרך א, Frankfurt a. M. 1908 (הכרך כולו, חוץ מעמ׳ 108–109, החסרים בסריקה). זהו תרגום ראשון שעדיין לא נבדק בקריאה שנייה; מראי המקומות הועתקו מן הדפוס ולא נבדקו במקורות. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם והערות על שיבושי דפוס נתונות בסוגריים מרובעים. תיקוני המחבר שבסוף הכרכים הוכנסו במקומם וסומנו [תיקון המחבר] או [תוספת המחבר].'
python3 export/build_docx.py "${1:-export/zuckermandel-1.docx}" 'תוספתא, משנה וברייתא ביחסן זו לזו, כרך א' 'משה שמואל צוקרמנדל' 'תרגום עברי' zuckermandel/he/v1-{front,sigla,001,034,055,086,119,151,172,202,225,250,283,312,342,375,407,445}.md

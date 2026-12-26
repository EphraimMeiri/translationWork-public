#!/bin/zsh
# introduction to Steinschneider, Hebraeische Uebersetzungen (title pages, preface, general remarks), second-read text
cd "${0:A:h}/.."
export NOTE='תרגום מכונה מגרמנית של: M. Steinschneider, *Die hebraeischen Uebersetzungen des Mittelalters und die Juden als Dolmetscher*, Berlin 1893, עמ׳ I–XXIV (ההקדמה וההערות הכלליות). התרגום נבדק פעמיים מול הסריקה בידי קוראים ממוחשבים, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/steinschneider-front.docx}" 'התרגומים העבריים בימי הביניים והיהודים כמתורגמנים: מבוא' 'משה שטיינשניידר' 'תרגום עברי' steinschneider/review/front.md

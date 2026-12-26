#!/bin/zsh
cd "${0:A:h}/.."
mkdir -p periodicals/buechler-todesstrafen/tmp
python3 export/buechler_merge.py || exit 1
export NOTE='תרגום מכונה מגרמנית של: A. Büchler, „Die Todesstrafen der Bibel und der jüdisch-nachbiblischen Zeit“, *Monatsschrift für Geschichte und Wissenschaft des Judentums* 50 (1906), עמ׳ 539–562, 664–706. התרגום נבדק פעמיים מול הסריקה בידי קוראים ממוחשבים, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. הנתון ב״…״ הוא לשון המקור כפי שנדפסה במאמר, פסוק מן המקרא או מילה שהמחבר דן בה; הנתון ב«…» מתורגם מלשונו הגרמנית של המחבר ואינו ציטוט של לשון המקור. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/buechler-todesstrafen.docx}" 'עונשי המיתה במקרא ואצל היהודים בתקופה שלאחר המקרא' 'אברהם ביכלר' 'תרגום עברי' periodicals/buechler-todesstrafen/buechler-todesstrafen.he.md

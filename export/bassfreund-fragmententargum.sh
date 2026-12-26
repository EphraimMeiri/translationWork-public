#!/bin/zsh
# whole article: second-read parts a, b, c
cd "${0:A:h}/.."; B=periodicals/bassfreund-fragmententargum
mkdir -p $B/tmp-export
for n in a b c; do sed 's/\[\*\]/[\\*]/g' $B/review/$n.md > $B/tmp-export/$n.md; done
export NOTE='תרגום מכונה מגרמנית של: J. Bassfreund, „Das Fragmenten-Targum zum Pentateuch, sein Ursprung und Charakter und sein Verhältniss zu den anderen pentateuchischen Targumim“, *Monatsschrift für Geschichte und Wissenschaft des Judentums* 40 (1896), עמ׳ 1–14, 49–67, 97–109, 145–163, 241–252, 353–365, 396–405. התרגום נבדק פעמיים מול הסריקה בידי קוראים ממוחשבים, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף, ואילו בנדפס המספור מתחיל מחדש בכל עמוד. הנתון ב״…״ הוא לשון המקור כפי שנדפסה במאמר, פסוק מן המקרא או מילה שהמחבר דן בה; הנתון ב«…» מתורגם מגרמנית ואינו ציטוט של לשון המקור. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/bassfreund-fragmententargum.docx}" 'תרגום הקטעים לתורה' 'יעקב בספרוינד' 'תרגום עברי' $B/tmp-export/{a,b,c}.md; rm -r $B/tmp-export

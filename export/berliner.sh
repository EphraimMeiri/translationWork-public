#!/bin/zsh
cd "${0:A:h}/.."
NOTE='תרגום מכונה מגרמנית של: A. Berliner, *Beiträge zur hebräischen Grammatik im Talmud und Midrasch*, Berlin 1879. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; תוספות המתרגם ותיקוני שיבושים נתונים בסוגריים מרובעים. הערות השוליים, הממוספרות במקור בכל עמוד מחדש, ממוספרות כאן ברצף.' python3 export/build_docx.py "${1:-export/berliner.docx}" 'תרומות לדקדוק העברי בתלמוד ובמדרש' 'אברהם ברלינר' 'תרגום עברי' berliner/review/b1.md berliner/review/b2.md

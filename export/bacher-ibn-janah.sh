#!/bin/zsh
set -e
cd "${0:A:h}/.."; t=$(mktemp -d)
python3 - $t <<'P'
import re,sys
T=['מחקר ראשון: חייו וחיבוריו של אבולוליד מרואן אבן ג׳נאח (ר׳ יונה) ומקורות פרשנותו למקרא','מחקר שני: השוואת הלשונות העברית־הערבית של אבולוליד מרואן אבן ג׳נאח (ר׳ יונה)','מחקר שלישי: השוואת העברית המקראית לעברית שלאחר המקרא ולארמית אצל אבולוליד מרואן אבן ג׳נאח (ר׳ יונה)','מחקר רביעי: מפרשנות המקרא של אבולוליד מרואן אבן ג׳נאח (ר׳ יונה)']
SRC=['Leben und Werke des Abulwalîd Merwân Ibn Ganâḥ (R. Jona) und die Quellen seiner Schrifterklärung, Budapest 1885','Die hebräisch-arabische Sprachvergleichung des Abulwalîd Merwân Ibn Ganâḥ, Wien 1884','Die hebräisch-neuhebräische und hebräisch-aramäische Sprachvergleichung des Abulwalîd Merwân Ibn Ganâḥ, Wien 1885','Aus der Schrifterklärung des Abulwalîd Merwân Ibn Ganâḥ (R. Jona), Budapest 1889']
F=[['s1-001','s1-026','s1-050','s1-079'],['s2-003','s2-032','s2-055'],['s3-003','s3-022'],['s4-001','s4-030','s4-058','s4-088']]
out=[]
for i in range(4):
    s='\n\n'.join(open(f'bacher-abulwalid/he/{f}.md',encoding='utf8').read().strip() for f in F[i])
    s=re.sub(r'(?m)^# מפרשנות המקרא של אבולוליד.*\n','',s)      # study 4 carries its own title
    s=re.sub(r'(?m)^(#+) ',r'#\1 ',s)
    out.append(f'# {T[i]}\n\n({SRC[i]})\n\n{s}')
open(sys.argv[1]+'/all.md','w',encoding='utf8').write('\n\n<!-- new work -->\n\n'.join(out))
P
export NOTE='תרגום מכונה מגרמנית של ארבעת מחקריו של W. Bacher על אבולוליד מרואן אבן ג׳נאח (ר׳ יונה אבן ג׳נאח), 1884–1889, שנדפסו שוב בכרך אחד: *Vier Abhandlungen über Abulwalîd Ibn Ganâḥ*, Amsterdam 1970. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה.** מספרי העמודים שבסוגריים מרובעים הם מספרי כל מחקר לעצמו; ההערות ממוספרות כאן ברצף. הקיצורים L. (כתאב אללמע), R. (ספר הרקמה), Wb. (המילון, כתאב אלאצול) ו־Op. (החיבורים הקטנים) נשארו כבמקור. תוספות המחבר ותיקוניו הוכנסו במקומותיהם או ניתנו בסוף המחקר. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים.'
python3 export/build_docx.py "${1:-export/bacher-ibn-janah.docx}" 'ארבעה מחקרים על אבולוליד מרואן אבן ג׳נאח' 'בנימין זאב בכר' 'תרגום עברי' $t/all.md

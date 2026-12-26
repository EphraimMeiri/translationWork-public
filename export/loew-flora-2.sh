#!/bin/zsh
# all sections in page order; reports any printed page without a mark
set -e
cd "${0:A:h}/.."; t=$(mktemp -d)
python3 - $t <<'P'
import re,sys,glob,os
fs=[f for f in glob.glob('loew/flora-2/he/*.md') if not f.endswith('.doubts.md')]
key=lambda f:{'front':0,'key':999}.get(os.path.basename(f)[:-3]) if not os.path.basename(f)[0].isdigit() else int(os.path.basename(f)[:-3])
S=[]
for f in sorted(fs,key=key):
    s=open(f,encoding='utf8').read().strip()
    # a section that opens a page keeps its mark; one that goes on in the middle of a page loses it
    s=re.sub(r'<!-- p\. (\d+), continued -->\n*',lambda m:'' if any(f'<!-- p. {m[1]} -->' in q for q in S) else f'<!-- p. {m[1]} -->\n\n',s)
    if f.endswith('front.md'): s=re.sub(r'\A# .*?(?=^לנלדקה)','',s,flags=re.S|re.M)
    S.append(s)
a='\n\n'.join(S); open(sys.argv[1]+'/all.md','w',encoding='utf8').write(a)
n=[int(x) for x in re.findall(r'<!-- p\. (\d+) -->',a)]
print('missing pages',sorted(set(range(1,524))-set(n)),'twice',sorted({x for x in n if n.count(x)>1}),'in order',n==sorted(n))
P
export NOTE='תרגום מכונה מגרמנית של: Immanuel Löw, *Die Flora der Juden*, II: *Iridaceae – Papilionaceae*, Wien–Leipzig 1924. **תרגום ראשון: טרם נבדק בקריאה שנייה מול הסריקה; במקצת הסעיפים לא הושלמה גם ההשוואה המדגמית לסריקה.** מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס; ההערות ממוספרות כאן ברצף. המספרים המוגבהים הקטנים (¹², ⁴⁰) אינם הערות: הם מפנים לרשימת המקורות הממוספרת שבראש כל ערך. הנתון ב״…״ הוא לשון המקור; הנתון ב«…» מתורגם מלשונו הגרמנית של לעף ואינו ציטוט. סוגריים מסולסלים { } הם סוגריו המרובעים של לעף; סוגריים מרובעים הם של המתרגם. התוספות והתיקונים של המחבר (עמ׳ 524–531) הוכנסו במקומותיהם, ככל שאותרו.'
python3 export/build_docx.py "${1:-export/loew-flora-2.docx}" 'הצומח של היהודים, כרך ב: Iridaceae – Papilionaceae' 'עמנואל לעף' 'תרגום עברי' $t/all.md

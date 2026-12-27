#!/bin/bash
# Krauss, Talmudische Archäologie I, whole volume: note marks before the punctuation, his asterisks escaped
cd "$(dirname "$0")/.."
mkdir -p krauss1/tmp/m
python3 - <<'P'
import re,glob,os
for f in sorted(glob.glob('krauss1/he/p???.md')):
    s=open(f,encoding='utf8').read()
    s=re.sub(r'(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)',r'\2\1',s)
    if f.endswith('p000.md'):   # title pages: do not run together
        a,b=s.split('הקדמה',1); a=re.sub(r'(?m)(1910|תלמודית\*\*|הטיפול בגוף)$',r'\1.',a).replace('[עמוד ריק]','[עמוד ריק.]'); s=a+'הקדמה'+b.replace('[עמוד ריק]','[עמוד ריק.]')
    # a note marked several times in print: in full once, then "see above"
    seen={}; extra=[]
    def r(m):
        k=m[1]; seen[k]=seen.get(k,0)+1
        if seen[k]==1: return m[0]
        n=f'{k}x{seen[k]}'; extra.append(f'[^{n}]: ראו לעיל, הערה {k.split("-")[1]}.'); return f'[^{n}]'
    s='\n'.join(l if re.match(r'\[\^[^\]]+\]:',l) else re.sub(r'\[\^([^\]]+)\]',r,l) for l in s.split('\n'))
    s=s.rstrip()+'\n\n'+'\n\n'.join(extra)+'\n'
    open('krauss1/tmp/m/'+os.path.basename(f),'w',encoding='utf8').write(s)
P
export PRINTED_NOTES=1 NOTE='תרגום מכונה מגרמנית של: S. Krauss, *Talmudische Archäologie*, כרך I, Leipzig 1910. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס, ומספרי ההערות הם מספרי ההערות שבסוף הכרך המקורי. התוספות והתיקונים שפרסם המחבר לכרך זה בכרך III, עמ׳ 359–364, הוכנסו במקומם ומסומנים בסוגריים מרובעים; גם תוספות המתרגם והצעות לתיקון שיבושים נתונות בסוגריים מרובעים. מראי המקום הועתקו מן הדפוס. הצעות התיקון למראי מקום במשנה הושוו ברובן לנוסח המשנה; ההצעות לשאר המקורות (תוספתא, תלמוד, מדרש) לא נבדקו במקורות. המפתחות לא תורגמו.'
python3 export/build_docx.py "${1:-export/krauss1.docx}" 'ארכאולוגיה תלמודית, כרך א' 'שמואל קרויס' 'תרגום עברי' krauss1/tmp/m/p???.md

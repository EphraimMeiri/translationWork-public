#!/bin/bash
cd "$(dirname "$0")/.."
export NOTE='תרגום מכונה מגרמנית של: A. Spanier, *Die massoretischen Akzente*, Berlin 1927. התרגום נבדק מול הסריקה בידי קורא שני ממוחשב, ולא בידי אדם. מספרי העמודים שבסוגריים מרובעים הם מספרי הנדפס. תיקוני שיבושים ותוספות המתרגם נתונים בסוגריים מרובעים. הפסוקים ומראי המקום הועתקו מן הדפוס ולא נבדקו במקורות.'
# a note marked several times in print: in full once, then "see above"
T=spanier/akzente/tmp/build; rm -rf $T; mkdir -p $T
python3 - "$T" spanier/akzente/he/p???.md <<'P'
import re,sys,os
for f in sys.argv[2:]:
    t=open(f,encoding='utf-8').read(); seen={}; extra=[]
    def r(m):
        k=m[1]; seen[k]=seen.get(k,0)+1
        if seen[k]==1: return m[0]
        g=re.match(r'p(\d+)-(\d+)',k); n=f'{k}x{seen[k]}'
        extra.append(f'[^{n}]: ראו לעיל, הערה {g[2]} של עמ׳ {g[1]}.'); return f'[^{n}]'
    t=re.sub(r'\[\^([^\]]+)\](?!:)',r,t)
    open(os.path.join(sys.argv[1],os.path.basename(f)),'w',encoding='utf-8').write(t.rstrip()+'\n\n'+'\n\n'.join(extra)+'\n')
P
python3 export/build_docx.py "${1:-export/spanier-akzente.docx}" 'טעמי המסורה' 'ארתור שפניר' 'תרגום עברי' $T/p???.md

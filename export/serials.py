"""Assemble paired periodical installments with volume-specific provenance."""
import argparse
import re
import subprocess
import sys
from articles import ROOT, BERLINER, CALL, DEF, PG, decorate, parse, publish

PAGE="https://sammlungen.ub.uni-frankfurt.de/cm/periodical/pageview/"


def checked(folder,stem,first,last,count):
    base=ROOT/folder
    he=(base/"he"/(stem+".md")).read_text(encoding="utf8").strip()
    de=(base/"de"/(stem+".md")).read_text(encoding="utf8").strip()
    if parse(de,first,last,count,"de") != parse(he,first,last,count,"he"):
        raise ValueError(f"Check bilingual notes in {stem}")
    subprocess.run([sys.executable,"tools/check.py",folder,stem],check=True,cwd=ROOT)
    notes=(base/"he"/(stem+".doubts.md")).read_text(encoding="utf8").strip()
    notes=re.sub(r"^# .+\n+", "", notes)
    notes=re.sub(r"\n+[-] ", "\n\n", notes).removeprefix("- ").replace(chr(96),"")
    if not notes:
        raise ValueError(f"Missing reading log for {stem}")
    return he,notes


def berliner():
    name="berliner-lex"
    title="על המילונאות התלמודית והעברית"
    author=BERLINER+" ודוד צבי הופמן"
    bibl=("A. Berliner and D. Hoffmann, Zur Lexicographie des Talmud, Zur talmudischen Lexikographie, "
          "Lexicographische Notizen, Zur hebräischen Lexicographie. Magazin 7, 9, 13, 20 (1880–1893)")
    parts=[("lex1","על המילונאות התלמודית","א",7,1880,49,58,1,"2573122"),
           ("lex2","על המילונאות התלמודית","ב",9,1882,163,170,5,"2573815"),
           ("notizen","הערות מילוניות","",13,1886,54,56,0,"2574490"),
           ("lex3","על המילונאות העברית","",20,1893,141,149,0,"2576663"),
           ("lex4","על המילונאות העברית","",20,1893,238,248,3,"2576760")]
    body=[f"# {title}",f"מאת {author}."]
    reviews=[]
    links=[]
    for stem,heading,lbl,volume,year,first,last,count,scan in parts:
        he,notes=checked("periodicals/"+name,stem,first,last,count)
        start=f"<!-- p. {first} -->\n\n# {heading}"
        call=""
        if lbl:
            start+=f"\n\n## {lbl}."
            heading+=f" {lbl}"
        if stem=="lex2":
            call="[^p163-star]"
            start+=call
        if stem=="lex4":
            heading+=" (סוף)"
            start+="\n\n(סוף)"
        assert he.startswith(start)
        remaining=he[len(start):].strip()
        if stem=="notizen":
            body.append("<!-- new work -->")  # pp. 54–56 recur in the 1886 article
        label=f"כרך {volume}, עמ׳ {first}–{last}"
        body.extend([f"## {heading} · {year}{call}", f"<!-- p. {first} -->",remaining])
        notes=notes.replace("עמ׳ 53: הערת הכוכבית נשמרה במזהה p53-star.", "עמ׳ 53. הערת הכוכבית נשמרה.")
        notes=re.sub(r"(?m)^(עמ׳ [0-9–]+): ",r"\1. ",notes)
        reviews.extend([f"### {label}",notes])
        links.append(PAGE+scan)
    assert "ד״ר אברהם ברלינר." in body[4] and body[7].endswith("(המשך יבוא.)")
    assert body[11].endswith("ד״ר דוד צבי הופמן.") and body[-1].endswith("א׳ ברלינר.")
    intro=(f"תרגום מכונה ראשון מגרמנית מתוך *Magazin*. שני מאמרי ברלינר על ה״ערוך״ נדפסו בשמות "
           f"[Zur Lexicographie des Talmud]({links[0]}) בכרך 7 (1880), עמ׳ 49–58, "
           f"ו־[Zur talmudischen Lexikographie]({links[1]}) בכרך 9 (1882), עמ׳ 163–170. "
           f"אחריהם מובאת רשימתו של הופמן [Lexicographische Notizen]({links[2]}) מכרך 13 (1886), עמ׳ 54–56. "
           f"בכרך 20 (1893), תחת הכותרת [Zur hebräischen Lexicographie]({links[3]}), נדפסו פתיחה לא חתומה "
           f"והשלמות הופמן, עמ׳ 141–149, ואחריהן [דברי הסיום של ברלינר]({links[4]}), עמ׳ 238–248. "
           "מספרי עמודי המקור ותוספות המתרגם נתונים בסוגריים מרובעים. תשע הערות הכוכבית מוספרו ברצף. "
           "התרגום טרם נבדק בקריאה שנייה. בסופו רוכזו הערות לבדיקה.")
    publish(name,title,author,bibl,DEF.sub(decorate,"\n\n".join(body)),"\n\n".join(reviews),intro,links)


def lerner():
    name="lerner-rabba"
    folder="periodicals/"+name
    title="מבנה בראשית רבה ומקורותיו"
    author="מאיר לרנר"
    volumes="https://sammlungen.ub.uni-frankfurt.de/cm/periodical/titleinfo/"
    links=[volumes+"2572077",volumes+"2572079"]
    bibl="M. Lerner, Anlage des Bereschith Rabba und seine Quellen, Magazin 7–8 (1880–1881)"
    parts=[("v7-p157",7,1880,157,174,27),("v7-p197",7,1880,197,237,70),
           ("v8-p30",8,1881,30,48,52),("v8-p92",8,1881,92,107,33),
           ("v8-p130",8,1881,130,160,60),("v8-p178",8,1881,178,197,46),
           ("v8-errata",8,1881,198,199,0)]
    # tools/check.py flags these two for features of the print: composite
    # notes on 7, p. 236, and the misprinted number 81) on 8, p. 39.
    printed={"v7-p197","v8-p30"}
    body=[f"# {title}[^v7p157-star]",f"מאת {author}."]
    reviews=[]
    for stem,volume,year,first,last,count in parts:
        base=ROOT/folder
        if stem in printed:
            he=(base/"he"/(stem+".md")).read_text(encoding="utf8").strip()
            de=(base/"de"/(stem+".md")).read_text(encoding="utf8").strip()
            if parse(de,first,last,count,"de")!=parse(he,first,last,count,"he"):
                raise ValueError(f"Check bilingual notes in {stem}")
            notes=(base/"he"/(stem+".doubts.md")).read_text(encoding="utf8").strip()
            notes=re.sub(r"^# .+\n+","",notes)
            notes=re.sub(r"\n+[-] ","\n\n",notes).removeprefix("- ").replace(chr(96),"")
        else:
            he,notes=checked(folder,stem,first,last,count)
        # Notes continued on the next printed page become one paragraph.
        he=re.sub(r"\n {4}<!-- fn\.[^>]*-->\n {4}"," ",he)
        he=re.sub(r"(?m)^(\[\^[\w-]+\]:) *<!-- fn\.[^>]*-->\n {4}",r"\1 ",he)
        # The two-column comparison inside the note on 8, pp. 158–159 is
        # set on one line, with // between the columns.
        def flat(m):
            rows=[[c.strip() for c in r.strip().strip("|").split("|")] for r in m[0].strip().splitlines()]
            rows=[r for r in rows if not all(re.fullmatch(r"-+",c) for c in r)]
            return " "+" · ".join(" // ".join(c or "—" for c in r) for r in rows)+". "
        he=re.sub(r"\n+(?: {4}\|[^\n]*\n)+\n* {4}(?=\S)",flat,he)
        he=re.sub(r"[ ]*<!-- (?!p\. \d+ -->)[^>]*-->[ ]*(?=[.,;:)])","",he)
        he=re.sub(r"[ ]*<!-- (?!p\. \d+ -->)[^>]*-->[ ]*"," ",he)
        he=re.sub(r"(?m)^ +$","",he)
        he=re.sub(r"(?m)^(\[\^[\w-]+\]:)[ ]+",r"\1 ",he)
        start=re.match(r"<!-- p\. \d+ -->\s*# [^\n]+\n+(?:מאת [^\n]+\n+)?",he)
        rest=he[start.end():]
        rest=re.sub(r"(?m)^(#{2,4}) ",r"#\1 ",rest)
        # Roman and letter labels at the start of a line are text, not lists.
        rest=re.sub(r"(?m)^(\(?[IVXLC]+|\(?[A-Za-z])([.)])(?=\s)",r"\1\\\2",rest)
        label=f"כרך {volume}, עמ׳ {first}–{last}"
        heading="תיקונים והשלמות" if stem=="v8-errata" else f"{label} · {year}"
        if stem=="v8-p30":
            body.append("<!-- new work -->")  # volume 8 repeats page numbers of volume 7
        body.extend([f"## {heading}",f"<!-- p. {first} -->",rest.strip()])
        reviews.extend([f"### {label}",notes])
    intro=(f"תרגום מכונה ראשון מגרמנית מתוך *Magazin für die Wissenschaft des Judenthums*, "
           f"[כרך 7 (1880)]({links[0]}), עמ׳ 157–174, 197–237, ו[כרך 8 (1881)]({links[1]}), "
           "עמ׳ 30–48, 92–107, 130–160, 178–197, עם ההשלמה לעמ׳ 32 ודפי התיקונים שבסוף הכרך, "
           "שסומנו כאן עמ׳ 198–199. התיקונים לא שולבו בגוף המאמר. "
           "מספרי עמודי המקור ותוספות המתרגם נתונים בסוגריים מרובעים. הערות השוליים מוספרו ברצף, "
           "ובראש כל הערה צוינו הכרך, העמוד ומספר ההערה בדפוס. "
           "התרגום טרם נבדק בקריאה שנייה. בסופו רוכזו הערות לבדיקה.")
    publish(name,title,author,bibl,DEF.sub(decorate,"\n\n".join(body)),"\n\n".join(reviews),intro,links)


if __name__=="__main__":
    jobs={"berliner-lex":berliner,"lerner-rabba":lerner}
    p=argparse.ArgumentParser(description=__doc__)
    p.add_argument("key",choices=jobs)
    jobs[p.parse_args().key]()

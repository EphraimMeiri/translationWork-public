"""Build and compare Word drafts of paired German / Hebrew periodical articles."""
import argparse
import os
from pathlib import Path
import re
import subprocess
import sys
import tempfile
import unicodedata
import zipfile
from lxml import etree as ET
from docx.oxml.ns import qn
from theodor import ROOT, ISSUES, PG, CALL, COMMENT, LINK, compare, format_opening

BACHER = "בנימין זאב בכר"
KRAUSS = "שמואל קרויס"
BERLINER = "אברהם ברלינר"
HOME = "https://sammlungen.ub.uni-frankfurt.de/cm/periodical/titleinfo/"
REGISTRY = {
    "krauss-mekhilta": ("periodicals/avot-mekhilta", "mekhilta", KRAUSS,
        "S. Krauss, Lexikalisches zur Mechilta di R. Simeon ben Jochai, MGWJ 49 (1905)",
        "2886556", 667, 691, 80,
        f"ראו גם את [הערותיו של בנימין זאב בכר, סעיף 4]({HOME}2886712), כרך 50 (1906), עמ׳ 248–249. ההערות תורגמו בקובץ נפרד."),
    "bacher-avot": ("periodicals/avot-mekhilta", "avot", BACHER,
        "W. Bacher, Zwei alte Abothkommentare, MGWJ 49 (1905)",
        "2886555", 641, 666, 54,
        f"השלמות המחבר למאמר נדפסו ב[הערות, סעיפים 1–3]({HOME}2886712), כרך 50 (1906), עמ׳ 248–249, ותורגמו בקובץ נפרד."),
    "bacher-notizen": ("periodicals/avot-mekhilta", "notizen", BACHER,
        "W. Bacher, Notizen, MGWJ 50 (1906)",
        "2886712", 248, 249, 0,
        f"סעיפים 1–3 משלימים את [מאמרו של בכר על פירושי אבות]({HOME}2886555). בסעיף 4 בכר משיב על [מאמרו של שמואל קרויס על מכילתא דרשב״י]({HOME}2886556). שני המאמרים נדפסו בכרך 49 (1905)."),
    "bacher-esther": ("bacher-mgwj", "esther", BACHER,
        "W. Bacher, Eine südarabische Midraschcompilation zu Esther, MGWJ 41 (1897)",
        "2880657", 350, 356, 2, "עמ׳ 351 נושא בדפוס את המספר השגוי 451, שתוקן בכתב יד."),
    "bacher-raschi": ("bacher-mgwj", "raschi", BACHER,
        "W. Bacher, Raschi und Maimuni, MGWJ 49 (1905)",
        "2845952", 1, 11, 1, "ההרצאה נישאה בבודפשט בדצמבר 1904."),
    # source folder, file, author, bibliography, scan ID, first, last, note count, comment
    "bacher-schulwesen": ("periodicals/bacher-schulwesen", "school", BACHER,
        "W. Bacher, Das altjüdische Schulwesen, Jahrbuch für jüdische Geschichte und Literatur 6 (1903)",
        "3112166", 48, 81, 116,
        "ההרצאה נישאה בווינה בינואר 1902. מקומה של הפניה 107 הושלם לפי תוכן ההערה."),
}
DEF = re.compile(r"^\[\^((?:v\d+)?p(\d+)-([\w-]+))\]:[ \t]*(.*)$",re.M)
HEADER = re.compile(r"^\s*(<!-- p\. \d+ -->)\s*# ([^\n]+)\n\s*מאת ([^\n]+)\n+")


def parse(text, first, last, count, lang):
    expected = list(map(str,range(first,last+1)))
    if PG.findall(text) != expected:
        raise ValueError(f"Page sequence in {lang}")
    notes = DEF.findall(text)
    labels = [k for k,_,_,value in notes]
    calls = CALL.findall(DEF.sub("",text))
    predicted = list(labels)
    if (first,last) == (641,666):
        # Avot p. 658 calls 6 before 5. The printed notes are in numerical order.
        i = predicted.index("p658-5")
        assert predicted[i+1]=="p658-6"
        predicted[i:i+2]=["p658-6","p658-5"]
    if (len(labels) != count or len(set(labels)) != len(labels)
            or calls != predicted or any(not t.strip() for *_,t in notes)):
        raise ValueError(f"Check the {len(labels)} notes in {lang}, expected {count}.")
    if not all(page in expected for _,page,_,_ in notes):
        raise ValueError(f"Note location in {lang}")
    return labels, calls


def decorate(m):
    label = "כוכבית" if m[3] == "star" else "הערה "+m[3]
    volume = "כרך "+m[1][1:].split("p")[0]+", " if m[1].startswith("v") else ""
    return f"[^{m[1]}]: **[{volume}עמ׳ {int(m[2])}, {label}]** {m[4]}"


def compare_text(a,b,part):
    a=COMMENT.sub("", LINK.sub(r"\1",a))
    compare(a,b,part)
    def points(text):
        return "".join(c for c in unicodedata.normalize("NFD",text)
                       if "\u0591" <= c <= "\u05ea" or "\u0700" <= c <= "\u074f")
    if points(a)!=points(b):
        raise ValueError(f"Different pointing in {part}")


def validate(path, expected, review, link):
    def visible(node):
        return "".join(n.text or "" for n in node.iter(qn("w:t")))
    with zipfile.ZipFile(path) as zf:
        doc = ET.fromstring(zf.read("word/document.xml"))
        rows = [n for n in doc.find(qn("w:body")) if n.tag in {qn("w:p"), qn("w:tbl")}]
        cut = next(i for i,n in enumerate(rows) if visible(n)==ISSUES)
        assert visible(rows[2]).startswith("תרגום מכונה")
        if not visible(rows[1]).startswith("מאת ") or "[עמ׳" in visible(rows[1]):
            raise ValueError("Article text has joined the byline")
        body = "".join(map(visible, rows[:2]+rows[3:cut]))
        tail = "".join(map(visible,rows[cut+1:]))
        refs = [n.get(qn("w:id")) for n in doc.iter(qn("w:footnoteReference"))]
        notes = DEF.findall(expected)
        main = DEF.sub("",expected)
        marks = re.compile(r"\[עמ׳\s(\d+)\]")
        if marks.findall(body) != PG.findall(main):
            raise ValueError("Page markers missing or out of order")
        compare_text(CALL.sub("",main),marks.sub("",body),"article")
        compare_text(review,tail,"editorial notes")
        assert len(notes)==len(refs)==len(set(refs))
        if notes:
            fn=ET.fromstring(zf.read("word/footnotes.xml"))
            texts={n.get(qn("w:id")):visible(n) for n in fn
                   if n.get(qn("w:type")) in (None,"normal")}
            assert len(notes)==len(texts) and set(texts)==set(refs)
            definitions={k:t for k,_,_,t in notes}
            for ref,key in zip(refs,CALL.findall(main),strict=True):
                compare_text(definitions[key],texts[ref],key)
            body+="".join(texts.values())
        rels=ET.fromstring(zf.read("word/_rels/document.xml.rels"))
        links=link if isinstance(link,(tuple,list)) else [link]
        assert set(links) <= {r.get("Target") for r in rels}
        if any(s in body+tail for s in ("<!--","[^","⟦","⟧","**")):
            raise ValueError("Unprocessed markup")
        print(f"Verified {len(PG.findall(main))} pages, {len(notes)} notes, text with Hebrew pointing, "
              f"source and {len(review.split(chr(10)*2))} editorial paragraphs.")


def build(key):
    folder,stem,author,bibl,scan,first,last,count,comment=REGISTRY[key]
    base=ROOT/folder
    de=(base/"de"/f"{stem}.md").read_text().strip()
    he=(base/"he"/f"{stem}.md").read_text().strip()
    if parse(de,first,last,count,"de") != parse(he,first,last,count,"he"):
        raise ValueError("German and Hebrew note labels differ")
    subprocess.run([sys.executable,"tools/check.py",folder,stem],check=True,cwd=ROOT)
    if key == "bacher-notizen":
        # The short communication has a signature only. Retain it in place.
        assert he.endswith("בודפשט. "+BACHER+".")
        he=he.replace("# הערות\n", "# הערות על פירושי אבות ועל מכילתא דרשב״י\n\nמאת "+BACHER+"\n",1)
    m=HEADER.match(he)
    if not m or re.sub(r" \([A-Za-z .]+\)$","",CALL.sub("",m[3]).strip(". "))!=author:
        raise ValueError(f"Check article heading and author in {stem}")
    title=CALL.sub("",m[2]).strip()
    content=he[m.end():]
    if key in ("bacher-raschi","bacher-esther"):
        # The source link in the opening paragraph gives the same reference.
        assert content.splitlines()[0].startswith("*"+bibl.split(", ")[1]+"*")
        content=content.partition("\n")[2].lstrip()
    # A terminal full stop keeps the common page-joiner from appending
    # the opening paragraph to an unpunctuated byline.
    text=f"# {m[2]}\n\nמאת {m[3].rstrip('.')}.\n\n{m[1]}\n\n"+content
    text=DEF.sub(decorate,text)
    review=(base/"he"/f"{stem}.doubts.md").read_text().strip()
    review=re.sub(r"^# .+\n+", "", review)
    review=re.sub(r"\n+[-] ", "\n\n", review).removeprefix("- ").replace("\x60","")
    if not review:raise ValueError("Missing editorial notes")
    link=HOME+scan
    note_key="הערות השוליים מוספרו ברצף. בראש כל הערה צוינו העמוד ומספר ההערה בדפוס. " if count else ""
    intro=(f"תרגום מכונה ראשון מגרמנית מתוך [{bibl}]({link}), עמ׳ {first}–{last}. {comment} "
           "מספרי העמודים של המקור ותוספות המתרגם נתונים בסוגריים מרובעים. "
           f"{note_key}"
           "התרגום טרם נבדק בקריאה שנייה. בסוף הקובץ רוכזו הערות לבדיקה.")
    publish(key,title,author,bibl,text,review,intro,link)


def publish(key,title,author,bibl,text,review,intro,link):
    with tempfile.TemporaryDirectory() as tmp:
        src=Path(tmp)/"main.md"
        out=src.with_suffix(".docx")
        # Preserve numerical labels, and literal editorial brackets followed by parentheses.
        raw=f"{text}\n\n## {ISSUES}\n\n{review}\n"
        raw=re.sub(r"^(\d+)([.)])(?= )",r"\1\\\2",raw,flags=re.M)
        raw=re.sub(r"^\((\d+)\)(?= )",r"\\(\1\\)",raw,flags=re.M)
        raw=re.sub(r"(\[[\u0591-\u05ff]+\])\((?=[\u0591-\u05ff]+\))",r"\1\\(",raw)
        src.write_text(raw)
        env = {k:v for k,v in os.environ.items() if k not in ("STAR_PAGE_NOTES","PRINTED_NOTES")}
        subprocess.run([sys.executable,"export/build_docx.py",str(out),title,author,bibl,str(src)],
                       check=True,cwd=ROOT,env={**env,"NOTE":intro})
        format_opening(out,key)
        validate(out,text,review,link)
        target=ROOT/"export"/f"{key}.docx"
        target.write_bytes(out.read_bytes())
        print("Saved",target)


if __name__=="__main__":
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument("key",nargs="+",choices=REGISTRY)
    for k in parser.parse_args().key:build(k)

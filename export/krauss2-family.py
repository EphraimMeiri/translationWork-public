"""Build and verify the first Hebrew draft of Krauss II, Familienleben.

Run with python3 (PyMuPDF, python-docx, lxml and pandoc).
The pictures come from the same page images as the translated text.
"""
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile
import os
import re
import subprocess
import sys
import unicodedata

import fitz
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt
from lxml import etree as ET

from steinschneider import (ROOT, DEFINITION, CALL, PAGE, MARK, continuous_notes,
                           dense_notes_layout, isolate_refs, compare)

HE = ROOT / "krauss2/he"
FILES = sorted((p for p in HE.glob("p*.md") if re.fullmatch(r"p\d+(?:-\d+)?",p.stem)
                and int(p.stem[1:4])<147),key=lambda p:tuple(map(int,p.stem[1:].split("-"))))
TITLE = "ארכאולוגיה תלמודית"
AUTHOR = "שמואל קרויס"
PART = "כרך שני · חלק ה, חיי המשפחה"
SOURCE = "S. Krauss, Talmudische Archäologie II, Leipzig 1911"
REVIEW = "הערות לקריאה שנייה"
IMAGES = [
    (19, (.064,.36,.439,.622),7.3),
    (75, (.047,.128,.833,.661),13),
    (78, (.119,.333,.892,.589),14),
    (81, (.089,.141,.862,.77),12),
    (82, (.222,.19,.834,.724),10),
]
PRINT = "https://archive.org/details/talmudischearch02krau"
DATA = "https://doi.org/10.5281/zenodo.24465261"
LICENSE = "https://creativecommons.org/licenses/by/4.0/"
NOTE = ("תרגום מכונה ראשון מגרמנית. התרגום טרם נבדק בקריאה שנייה. "
        f"[{SOURCE}]({PRINT}). "
        "חלק ה, עמ׳ 1–146, §§109–157, והערות המחבר בעמ׳ 424–530. "
        "מספרי העמודים בסוגריים מרובעים הם מספרי הדפוס. הערות השוליים ממוספרות ברצף. "
        "בראש כל הערה מצוינים העמוד שבו התחילה במקור ומספרה שם. "
        "הכפילויות במספור 115 ו־972–973 מוסברות ברשימות שבסוף הקובץ. "
        "הערות משותפות לכמה מספרים מובאות פעם אחת. תוספות המתרגם ניתנו בסוגריים מרובעים. "
        "איורים 30–34 צולמו מעותק הדפוס. בסוף הקובץ מובאות הערות לקריאה שנייה. "
        "לתרגום, לחיפוש ולהשוואה עם הדפוס נעזרנו בתעתיק הגרמני שערך "
        f"Igor Mendel Itkin, [Samuel Krauss – digital edition, v1.3.0, 2026]({DATA}), "
        f"ברישיון [CC BY 4.0]({LICENSE}). הקריאות תוקנו לפי הדפוס ונוספו תרגום עברי והערות בירור.")
PAGES = [str(n) for n in range(1,147)]
# First new definition on each endnote page. Use actual starts where
# headers overlap. In particular, p. 495 says 618–645 but ends with
# 641, and 972a and 973 are both headed 973 in the original.
STARTS = """
1 8 17 25 34 40 54 65 71 81 89 92 97 101 113 121
130 139 148 151 157 178 192 200 214 222 232 247 258 271
279 291 302 310 314 321 326 334 344 351 356 357 360 371
373e 374 379 385 395 405 412 419 424 432 442 448 452 460
474 484 486 490 498 506 514 529 542 554 575 596 604 618
642 659 678 698 712 726 746 757 766 779 794 803 821 843
853 863 872 879 889 898 905 916 923 927 936 942 952 963
967 973 976 983 991 996 1006
""".split()


def sourced_notes(notes):
    assert len(STARTS)==107
    page=423
    out=[]
    for k,t in notes:
        num=k.split("-")[1]
        if num in STARTS:
            page+=1
            assert STARTS[page-424]==num
        assert page>=424
        label={"115a":"115 הראשונה (115a)","115":"115 השנייה",
               "972a":"973 הראשונה (972a)","973":"973 השנייה"}.get(num,num)
        out.append((k,f"**[עמ׳ {page}, הערה {label}]** {t}"))
    assert page==530
    return out


def reader_notes():
    out=["# "+REVIEW, "מספרי הסעיפים וההערות להלן מפנים למהדורה הגרמנית. "
         "לצד המקומות הטעונים בירור הובאו חילופי נוסח ונימוקים לבחירת מונחים בעברית."]
    for i,p in enumerate(FILES,109):
        heading=re.search(r"^## §.*",p.read_text(),re.M)[0]
        assert heading.startswith(f"## §{i}.")
        lines=p.with_suffix(".doubts.md").read_text().splitlines()
        remarks=[]
        for line in lines:
            if not line.strip() or line.startswith("#"):continue
            assert line.startswith("- "),line
            item=line[2:].strip()
            if item.startswith(("מקור התרגום","נקודת המשך")): continue
            remarks.append(item.replace("\x60",""))
        if remarks:out+=[CALL.sub("",heading),*remarks]
    return "\n\n".join(out)


def images():
    with fitz.open(ROOT/"mishnah-panel/v2.pdf") as d:
        for pg,coords,width in IMAGES:
            p=d[pg+13]
            w,h=p.rect.width,p.rect.height
            rect=fitz.Rect(*[a*b for a,b in zip(coords,[w,h,w,h])])
            pix=p.get_pixmap(clip=rect,matrix=fitz.Matrix(3.9,3.9),colorspace=fitz.csGRAY)
            yield pix.tobytes("png"),width


def prepare():
    assert len(FILES)==49
    raw="\n\n".join(p.read_text().strip() for p in FILES)
    assert "[…]" not in raw
    # Indented lines continue numbered lists. Retain the literal numbers.
    raw=re.sub(r"^ {1,7}(?=\S)","",raw,flags=re.M)
    raw=re.sub(r"(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)",r"\2\1",raw)
    raw=re.sub(r"(חלק א|כרך א)\*(?=[, ])",r"\1\\*",raw).replace("״*ערסא״","״\\*ערסא״")
    notes=DEFINITION.findall(raw)
    main=DEFINITION.sub("",raw)
    assert len(notes)==len(set(CALL.findall(main)))==1026
    assert [k for k,_ in notes]==CALL.findall(main)
    assert [k for k,_ in notes if not k[-1].isnumeric()][-1]=="V-1004a"
    assert notes[-1][0]=="V-1014"
    notes=sourced_notes(notes)
    assert list(dict.fromkeys(PAGE.findall(main)))==PAGES
    seen=set()
    def reuse(m):
        if m[1] in seen:return ""
        seen.add(m[1])
        return m[0]
    main=PAGE.sub(reuse,main)
    main=re.sub(r"^(<!-- p\. \d+ -->)\s*\n(#+) ",r"\2 \1",main,flags=re.M)
    def escape(s):
        return re.sub(r"^(\d+)([.)])(?= )",r"\1\\\2",s,flags=re.M)
    main=escape(main)
    review=reader_notes()
    assert not CALL.search(review)
    content=PAGE.sub("",CALL.sub("",main))
    book=f"# {TITLE}\n\n## כרך שני · לייפציג 1911\n\nמאת {AUTHOR}\n\n"+main
    book+="\n\n"+review+"\n\n"+"\n".join(f"[^{k}]: {escape(t)}" for k,t in notes)
    return book,content,notes,review


def format_book(path,pictures,notes):
    doc=Document(path)
    opening,title,part,author=doc.paragraphs[:4]
    assert opening.text.startswith("תרגום מכונה") and TITLE in title.text and AUTHOR in author.text
    author._p.addnext(opening._p)
    continuous_notes(doc)
    title.style="Title"
    for p in doc.paragraphs[:3]:
        p.alignment=WD_ALIGN_PARAGRAPH.CENTER
        p.paragraph_format.keep_with_next=True
    nums=[]
    for p in doc.paragraphs:
        line=p.text.replace("\u00a0"," ").strip()
        if line==REVIEW:p.paragraph_format.page_break_before=True
        if MARK.fullmatch(line):p.paragraph_format.keep_with_next=True
        for r in p.runs:
            if MARK.fullmatch(r.text):r.text=r.text.replace(" ","\u00a0")
        match=re.match(r"^\[איור (\d+):",line)
        if match:
            number=int(match[1])
            nums.append(number)
            src,w=pictures[number-30]
            img=p.insert_paragraph_before()
            inline=img.add_run().add_picture(BytesIO(src),width=Cm(w))._inline
            inline.docPr.set("descr",line.strip("[]"))
            img.alignment=p.alignment=WD_ALIGN_PARAGRAPH.CENTER
            img.paragraph_format.keep_with_next=True
            img.paragraph_format.space_after=Pt(2)
            img.paragraph_format.line_spacing=1
            p.paragraph_format.keep_together=True
            for r in p.runs:
                r.font.size=Pt(10)
                sz=r._r.find(".//"+qn("w:szCs"))
                if sz is not None:sz.set(qn("w:val"),"20")
    assert nums==list(range(30,35)),nums
    # A named Word bookmark on each reference lets a reader jump to a
    # given printed number, e.g. KraussII_V_373a, via the Go To dialog.
    seq=1+max((int(e.get(qn("w:id"))) for e in doc.element.body.iter(qn("w:bookmarkStart"))),default=0)
    calls=list(doc.element.body.iter(qn("w:footnoteReference")))
    assert len(calls)==len(notes)
    for j,((k,_),call) in enumerate(zip(notes,calls),seq):
        start=OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"),str(j))
        start.set(qn("w:name"),"KraussII_"+k.replace("-","_"))
        end=OxmlElement("w:bookmarkEnd")
        end.set(qn("w:id"),str(j))
        call.getparent().addprevious(start)
        call.getparent().addnext(end)
    for rel in doc.part.rels.values():
        if not rel.reltype.endswith("/footnotes"):continue
        fp=rel.target_part
        foot=ET.fromstring(fp.blob)
        isolate_refs(foot)
        dense_notes_layout(foot)
        fp._blob=ET.tostring(foot,xml_declaration=True,encoding="UTF-8",standalone=True)
    isolate_refs(doc.element.body)
    dense_notes_layout(doc.element.body,doc.styles.element)
    doc.save(path)


def check(path,content,notes,pictures,review):
    def txt(root):return "".join(t.text or "" for t in root.iter(qn("w:t")))
    def pointed(a,b,field):
        compare(a,b,field)
        def marks(s):return "".join(c for c in unicodedata.normalize("NFD",s)
                                    if "\u0591"<=c<="\u05ea" or "\u0700"<=c<="\u074f")
        if marks(a)!=marks(b):raise ValueError("Pointed text in "+field)
    with ZipFile(path) as z:
        rels=ET.fromstring(z.read("word/_rels/document.xml.rels"))
        assert set((PRINT,DATA,LICENSE))<={r.get("Target") for r in rels}
        body=ET.fromstring(z.read("word/document.xml")).find(qn("w:body"))
        foot=ET.fromstring(z.read("word/footnotes.xml"))
        assert len(list(foot.iter(qn("w:footnoteRef"))))==1026
        calls=list(body.iter(qn("w:footnoteReference")))
        data={e.get(qn("w:id")):txt(e) for e in foot if e.get(qn("w:type")) in (None,"normal")}
        assert len(calls)==len(data)==len(notes) and set(data)=={c.get(qn("w:id")) for c in calls}
        for (k,t),call in zip(notes,calls):
            marker=call.getparent().getprevious()
            assert marker.get(qn("w:name"))=="KraussII_"+k.replace("-","_")
            assert marker.get(qn("w:id"))==call.getparent().getnext().get(qn("w:id"))
            assert call.get(qn("w:customMarkFollows")) is None
            pointed(t,data[call.get(qn("w:id"))],"note "+k)
        assert len(list(body.iter(qn("w:drawing"))))==len(pictures)
        assert {sha256(pic).digest() for pic,w in pictures}=={
            sha256(z.read(n)).digest() for n in z.namelist() if n.startswith("word/media/")}
        blocks=[e for e in body if e.tag in (qn("w:p"),qn("w:tbl"))]
        assert txt(blocks[3]).startswith("תרגום מכונה")
        cut=next(i for i,e in enumerate(blocks) if txt(e)==REVIEW)
        parts="".join(txt(e) for e in blocks[4:cut])
        assert MARK.findall(parts)==PAGES,[n for n in PAGES if n not in MARK.findall(parts)]
        pointed(content,MARK.sub("",parts),"book")
        pointed(review,"".join(txt(e) for e in blocks[cut:]),"reader notes")
        for e in [body,foot]:
            assert not any(sym in txt(e) for sym in ("<!--","[^","⟦","⟧","[…]"))
        print("Verified 49 sections, 146 page markers, 1,026 notes with printed labels, "
              "five illustration hashes, all Hebrew points and Syriac, credits and reader notes.")


def run():
    with TemporaryDirectory() as t:
        book,content,notes,review=prepare()
        pictures=list(images())
        md=Path(t)/"book.md"
        md.write_text(book)
        out=Path(t)/"book.docx"
        env={k:v for k,v in os.environ.items() if k not in ("STAR_PAGE_NOTES","PRINTED_NOTES")}
        subprocess.run([sys.executable,"export/build_docx.py",str(out),TITLE+" · "+PART,
                        AUTHOR,SOURCE,str(md)],env={**env,"NOTE":NOTE},
                       check=True,cwd=ROOT)
        format_book(out,pictures,notes)
        check(out,content,notes,pictures,review)
        (ROOT/"export/krauss2-family.docx").write_bytes(out.read_bytes())


if __name__=="__main__":run()

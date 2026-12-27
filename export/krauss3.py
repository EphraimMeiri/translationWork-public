"""Build and verify the first Hebrew draft of Krauss III, one part at a time.

Run with python3 export/krauss3.py X (PyMuPDF, python-docx, lxml and pandoc).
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

import csv

HE = ROOT / "krauss3/he"
TITLE = "ארכאולוגיה תלמודית"
AUTHOR = "שמואל קרויס"
SOURCE = "S. Krauss, Talmudische Archäologie III, Leipzig 1912"
REVIEW = "הערות לקריאה שנייה"
PRINT = "https://archive.org/details/talmudischearch03krau"
DATA = "https://doi.org/10.5281/zenodo.24465261"
LICENSE = "https://creativecommons.org/licenses/by/4.0/"
PARTS = {
    "IX": ("society", "ט, חיי החברה", 235,246,1,74,240,273,524),
    "X": ("games", "י, שעשועים", 247,259,75,130,273,299,382),
    "XI": ("writing", "יא, הכתב והספר", 260,281,131,198,300,336,590),
    "XII": ("school", "יב, החינוך ובית הספר", 282,300,199,239,336,358,322),
}
# Printed page of each illustration, crop as fractions of page, width in cm.
FIGURES = {
    "IX": {65: (45, (.351,.405,.817,.575), 10.2)},
    "X": {
        66: (87, (.362,.300,.886,.647), 8.3),
        67: (91, (.303,.318,.869,.650), 10.8),
    },
    "XII": {71: (207, (.096,.117,.796,.646), 10.2)},
}
# First new note on each page, ignoring text continued from a previous page.
# IX-422 is on p. 268 although its running head ends at 421.
# XI-203 is at the top of p. 316 beneath the running head 207–221.
FIRST = {
    "IX": """1 6 19 28 40 53 66b 76 90 107a 120 142 163 190 210 220 234
              252 267 279 292 303 317 337 358 374 388 400 409 423 442 459 472 491""",
    "X": """1 8 21 41 53 73 90 97 107 114 125 140 159 173 194 207 215
             236 250 264 281 295 315 335 348 362 372""",
    "XI": """1 12 26 41 47 56 67 77 92 106 120 139 146 161 179 188 203 222
              239 261 281 299 312 337 357 370 381 405 415 434 457 474 496 511 526 542 558""",
    "XII": """1 3 17 36 45 55 72 82 92 107 120 133 144 158 178 197 215 229
               239 254 268 291 309""",
}
EXTRA = {
    "IX": "הערות 489 ו־490 נדפסו כאחת, ונשמרו יחד. ",
    "X": "מקום ההפניה להערה 147 הושלם לפי תוכנה. ",
    "XI": "",
    "XII": "",
}


def setup(part):
    global KEY, SLUG, PART, FILES, PAGES, COUNT, N1, N2, LABELS, STARTS, IMAGES, NOTE
    KEY=part
    SLUG,name,s1,s2,p1,p2,N1,N2,COUNT=PARTS[part]
    PART=f"כרך שלישי · חלק {name}"
    FILES=[HE/f"s{i}.md" for i in range(s1,s2+1)]
    PAGES=[str(n) for n in range(p1,p2+1)]
    with (HE.parent/"notes.tsv").open() as stream:
        LABELS={r["file"]:[part+"-"+num for num in r["labels"].split(",") if num]
                for r in csv.DictReader(stream,delimiter="\t") if r["part"]==part}
    assert list(LABELS)==[p.stem for p in FILES]
    STARTS=FIRST[part].split()
    assert len(STARTS)==N2-N1+1
    IMAGES=FIGURES[part]
    figs="איורים " + "–".join(map(str,(min(IMAGES),max(IMAGES)))) + " צולמו מעותק הדפוס. " if len(IMAGES)>1 else (
        f"איור {min(IMAGES)} צולם מעותק הדפוס. " if IMAGES else "")
    NOTE = ("תרגום מכונה ראשון מגרמנית. התרגום טרם נבדק בקריאה שנייה. "
            f"[{SOURCE}]({PRINT}). "
            f"חלק {name}, עמ׳ {p1}–{p2}, §§{s1}–{s2}, והערות המחבר בעמ׳ {N1}–{N2}. "
            "מספרי העמודים בסוגריים מרובעים הם מספרי הדפוס. הערות השוליים ממוספרות ברצף. "
            "בראש כל הערה מצוינים העמוד שבו התחילה במקור ומספרה שם. "
            + EXTRA[part] + "תוספות המתרגם ניתנו בסוגריים מרובעים. "
            + figs + "בסוף הקובץ מובאות הערות לקריאה שנייה. "
            "לתרגום, לחיפוש ולהשוואה עם הדפוס נעזרנו בתעתיק הגרמני שערך "
            f"Igor Mendel Itkin, [Samuel Krauss – digital edition, v1.3.0, 2026]({DATA}), "
            f"ברישיון [CC BY 4.0]({LICENSE}). הקריאות תוקנו לפי הדפוס ונוספו תרגום עברי והערות בירור.")


def sourced_notes(notes):
    page=N1-1
    out=[]
    for k,t in notes:
        num=k.split("-")[1]
        if num in STARTS:
            page+=1
            assert STARTS[page-N1]==num
        assert page>=N1
        label="489–490" if k=="IX-490" else num
        out.append((k,f"**[עמ׳ {page}, הערה {label}]** {t}"))
    assert page==N2
    return out


def reader_notes():
    out=["# "+REVIEW, "מספרי הסעיפים וההערות להלן מפנים למהדורה הגרמנית. "
         "לצד המקומות הטעונים בירור הובאו חילופי נוסח ונימוקים לבחירת מונחים בעברית."]
    for i,p in enumerate(FILES,int(FILES[0].stem[1:])):
        heading=re.search(r"^## §.*",p.read_text(),re.M)[0]
        assert heading.startswith(f"## §{i}.")
        lines=p.with_suffix(".doubts.md").read_text().splitlines()
        remarks=[]
        for line in lines:
            if not line.strip() or line.startswith("#"):continue
            assert line.startswith("- "),line
            item=line[2:].strip()
            if item.startswith(("מקור התרגום","נקודת המשך")): continue
            # Leave file boundaries and handover instructions in the
            # source log. Preserve the findings on the very same lines.
            if KEY=="IX" and item.startswith(("§", "הסעיף כולל")):
                item=" ".join(v for v in item.split(". ") if
                              v.startswith(("תוספת המחבר", "הערה ", "ההערות ")))
                if item and not item.endswith("."):item+="."
            if KEY=="XII":
                item=re.sub(r"^.*?נבדקו מול הדפוס\. *","",item)
                item=re.sub(r"(?:^| )(?:(?:ב?ה?סעיף הבא)|עמ׳ 201 מסתיים כאן|עמ׳ 204 גומר|זה סוף הפרק).*$","",item)
                item=item.replace("קראוס","קרויס")
            if not item:continue
            remarks.append(item.replace("\x60",""))
        if remarks:out+=[CALL.sub("",heading),*remarks]
    print(KEY, len([t for t in out[2:] if not t.startswith("## ")]), "reader comments")
    return "\n\n".join(out)


def images():
    with fitz.open(ROOT/"scans/krauss-archaeologie-3.pdf") as d:
        for pg,coords,width in IMAGES.values():
            p=d[pg+11]
            w,h=p.rect.width,p.rect.height
            rect=fitz.Rect(*[a*b for a,b in zip(coords,[w,h,w,h])])
            pix=p.get_pixmap(clip=rect,matrix=fitz.Matrix(3.9,3.9),colorspace=fitz.csGRAY)
            yield pix.tobytes("png"),width


def prepare():
    for p in FILES:
        assert [k for k,_ in DEFINITION.findall(p.read_text())]==LABELS[p.stem],p
    raw="\n\n".join(p.read_text().strip() for p in FILES)
    assert "[…]" not in raw
    # Indented lines continue numbered lists. Retain the literal numbers.
    raw=re.sub(r"^ {1,7}(?=\S)","",raw,flags=re.M)
    raw=re.sub(r"(?<![.\d])([.,;:])((?:\[\^[\w-]+\])+)(?=\s|$|\)|—|–)",r"\2\1",raw)
    raw=re.sub(r"(חלק א|כרך א)\*(?=[, ])",r"\1\\*",raw).replace("״*ערסא״","״\\*ערסא״")
    notes=DEFINITION.findall(raw)
    main=DEFINITION.sub("",raw)
    assert len(notes)==len(set(CALL.findall(main)))==COUNT
    assert [k for k,_ in notes]==CALL.findall(main)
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
    book=f"# {TITLE}\n\n## כרך שלישי · לייפציג 1912\n\nמאת {AUTHOR}\n\n"+main
    book+="\n\n"+review+"\n\n"+"\n".join(f"[^{k}]: {escape(t)}" for k,t in notes)
    # The text-critical variant in IX-68 looks like a Markdown link.
    # Preserve the brackets as well as both readings, also in the appendix.
    book=re.sub(r"(\[[\u0591-\u05ff]+\])\((?=[\u0591-\u05ff]+\))", r"\1\\(", book)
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
            src,w=pictures[list(IMAGES).index(number)]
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
    assert nums==list(IMAGES),nums
    # A named Word bookmark on each reference lets a reader jump to a
    # given printed number, e.g. KraussIII_X_74a, via the Go To dialog.
    seq=1+max((int(e.get(qn("w:id"))) for e in doc.element.body.iter(qn("w:bookmarkStart"))),default=0)
    calls=list(doc.element.body.iter(qn("w:footnoteReference")))
    assert len(calls)==len(notes)
    for j,((k,_),call) in enumerate(zip(notes,calls),seq):
        start=OxmlElement("w:bookmarkStart")
        start.set(qn("w:id"),str(j))
        start.set(qn("w:name"),"KraussIII_"+k.replace("-","_"))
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
        a=re.sub(r"\[([^\]]+)\]\(https?://[^)]+\)",r"\1",a)
        compare(a,b,field)
        def marks(s):return "".join(c for c in unicodedata.normalize("NFD",s)
                                    if "\u0591"<=c<="\u05ea" or "\u0700"<=c<="\u074f")
        if marks(a)!=marks(b):raise ValueError("Pointed text in "+field)
    with ZipFile(path) as z:
        rels=ET.fromstring(z.read("word/_rels/document.xml.rels"))
        assert set((PRINT,DATA,LICENSE))<={r.get("Target") for r in rels}
        body=ET.fromstring(z.read("word/document.xml")).find(qn("w:body"))
        foot=ET.fromstring(z.read("word/footnotes.xml"))
        assert len(list(foot.iter(qn("w:footnoteRef"))))==COUNT
        calls=list(body.iter(qn("w:footnoteReference")))
        data={e.get(qn("w:id")):txt(e) for e in foot if e.get(qn("w:type")) in (None,"normal")}
        assert len(calls)==len(data)==len(notes) and set(data)=={c.get(qn("w:id")) for c in calls}
        for (k,t),call in zip(notes,calls):
            marker=call.getparent().getprevious()
            assert marker.get(qn("w:name"))=="KraussIII_"+k.replace("-","_")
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
        print(KEY, len(FILES), "sections,",len(PAGES),"page markers,",len(notes),"notes with printed labels,",
              len(pictures),"illustration hashes and all pointed Hebrew, source credits and reader notes verified.")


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
        (ROOT/f"export/krauss3-{SLUG}.docx").write_bytes(out.read_bytes())


if __name__=="__main__":
    if len(sys.argv)<2:raise SystemExit("Please specify a part (IX, X, XI, XII).")
    for key in sys.argv[1:]:
        setup(key)
        run()
